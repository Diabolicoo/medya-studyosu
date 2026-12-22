using System.Diagnostics;

namespace MedyaStudyosu.Services;

public sealed class HardwareEncoderService
{
    private readonly ToolLocator _tools;
    private readonly Lazy<Task<IReadOnlyList<string>>> _cache;
    private IReadOnlyList<string>? _resolved;

    private static readonly string[] Candidates =
    {
        "h264_nvenc", "hevc_nvenc",
        "h264_qsv", "hevc_qsv",
        "h264_amf", "hevc_amf",
    };

    public HardwareEncoderService(ToolLocator tools)
    {
        _tools = tools;
        _cache = new Lazy<Task<IReadOnlyList<string>>>(DetectAsync, LazyThreadSafetyMode.ExecutionAndPublication);
    }

    public Task<IReadOnlyList<string>> GetAvailableAsync() => _cache.Value;

    public async Task<string?> ResolveVendorAsync(string? encoderPref, string codec)
    {
        var pref = (encoderPref ?? "cpu").Trim().ToLowerInvariant();
        if (pref is "" or "cpu") return null;

        var available = _resolved ?? await GetAvailableAsync();
        if (available.Count == 0) return null;

        var prefix = string.Equals(codec, "hevc", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(codec, "h265", StringComparison.OrdinalIgnoreCase)
            ? "hevc_"
            : "h264_";

        if (pref == "auto")
        {
            foreach (var vendor in new[] { "nvenc", "qsv", "amf" })
            {
                var name = prefix + vendor;
                if (available.Contains(name, StringComparer.OrdinalIgnoreCase))
                    return name;
            }
            return null;
        }

        if (pref is "nvenc" or "qsv" or "amf")
        {
            var name = prefix + pref;
            return available.Contains(name, StringComparer.OrdinalIgnoreCase) ? name : null;
        }

        return null;
    }

    private async Task<IReadOnlyList<string>> DetectAsync()
    {
        if (!_tools.FfmpegAvailable)
        {
            _resolved = Array.Empty<string>();
            return _resolved;
        }

        var tasks = Candidates.Select(TestEncoderAsync).ToArray();
        var results = await Task.WhenAll(tasks);
        _resolved = results.Where(x => x != null).Cast<string>().ToList();
        return _resolved;
    }

    private async Task<string?> TestEncoderAsync(string encoder)
    {
        Process? proc = null;
        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = _tools.FfmpegPath!,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            var args = new[]
            {
                "-hide_banner", "-loglevel", "error",
                "-f", "lavfi", "-i", "color=c=black:s=256x256:r=30",
                "-frames:v", "5",
                "-c:v", encoder,
                "-f", "null", "-",
            };
            foreach (var a in args) psi.ArgumentList.Add(a);

            proc = Process.Start(psi);
            if (proc == null) return null;

            var stdoutTask = proc.StandardOutput.ReadToEndAsync();
            var stderrTask = proc.StandardError.ReadToEndAsync();

            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(15));
            await proc.WaitForExitAsync(cts.Token);
            _ = await stdoutTask;
            _ = await stderrTask;

            return proc.ExitCode == 0 ? encoder : null;
        }
        catch
        {
            try
            {
                if (proc is { HasExited: false })
                    proc.Kill(entireProcessTree: true);
            }
            catch { }
            return null;
        }
        finally
        {
            proc?.Dispose();
        }
    }
}
