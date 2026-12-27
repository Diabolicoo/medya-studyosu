using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xunit;

namespace MedyaStudyosu.Tests.Infrastructure;

public sealed class ProbeDetails
{
    public string? FormatName { get; init; }
    public double? DurationSec { get; init; }
    public long SizeBytes { get; init; }
    public bool HasVideo { get; init; }
    public bool HasAudio { get; init; }
    public string? VideoCodec { get; init; }
    public string? PixelFormat { get; init; }
    public int? Width { get; init; }
    public int? Height { get; init; }
    public double? RotationDeg { get; init; }
    public int? DisplayWidth { get; init; }
    public int? DisplayHeight { get; init; }
    public double? Fps { get; init; }
    public string? AudioCodec { get; init; }
    public int? SampleRate { get; init; }
    public int? Channels { get; init; }
}

public sealed record VisualQualityMetrics(double Ssim, double PsnrDb);

public sealed class MediaVerifier
{
    private readonly string _ffmpegPath;
    private readonly string _ffprobePath;

    public MediaVerifier(string ffmpegPath, string ffprobePath)
    {
        _ffmpegPath = ffmpegPath;
        _ffprobePath = ffprobePath;
    }

    public void VerifyFileAndSize(string sourcePath, string sourceHashBefore, string outputPath, bool expectSmallerThanSource = false)
    {
        Assert.True(File.Exists(outputPath), $"Output file does not exist: {outputPath}");
        var outSize = new FileInfo(outputPath).Length;
        Assert.True(outSize > 0, $"Output file is empty (0 bytes): {outputPath}");

        if (File.Exists(sourcePath))
        {
            var hashAfter = TestWorkspace.ComputeSha256(sourcePath);
            Assert.Equal(sourceHashBefore, hashAfter);
            if (expectSmallerThanSource)
            {
                var srcSize = new FileInfo(sourcePath).Length;
                Assert.True(outSize < srcSize, $"Expected compressed output ({outSize} B) to be strictly smaller than source ({srcSize} B).");
            }
        }
    }

    public async Task<ProbeDetails> ProbeJsonAsync(string filePath)
    {
        var res = await ProcessRunner.RunAsync(
            _ffprobePath,
            new[] { "-v", "error", "-show_format", "-show_streams", "-of", "json", filePath },
            TimeSpan.FromSeconds(30));

        Assert.False(res.TimedOut, $"ffprobe timed out on: {filePath}");
        Assert.True(res.ExitCode == 0 && !string.IsNullOrWhiteSpace(res.StdOut),
            $"ffprobe failed (code {res.ExitCode}) on '{filePath}': {res.StdErr}");

        using var doc = JsonDocument.Parse(res.StdOut);
        var root = doc.RootElement;

        string? fmtName = null;
        double? duration = null;
        long sizeBytes = 0;

        if (root.TryGetProperty("format", out var fmt))
        {
            if (fmt.TryGetProperty("format_name", out var fn)) fmtName = fn.GetString();
            if (fmt.TryGetProperty("duration", out var durEl) &&
                double.TryParse(durEl.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
                duration = d;
            if (fmt.TryGetProperty("size", out var szEl) &&
                long.TryParse(szEl.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var sz))
                sizeBytes = sz;
        }

        bool hasVideo = false, hasAudio = false;
        string? vCodec = null, pixFmt = null, aCodec = null;
        int? w = null, h = null, sr = null, ch = null;
        double? fps = null, rot = null;

        if (root.TryGetProperty("streams", out var streams) && streams.ValueKind == JsonValueKind.Array)
        {
            foreach (var st in streams.EnumerateArray())
            {
                var type = st.TryGetProperty("codec_type", out var ct) ? ct.GetString() : "";
                var codec = st.TryGetProperty("codec_name", out var cn) ? cn.GetString() : null;
                if (string.Equals(type, "video", StringComparison.OrdinalIgnoreCase) && !hasVideo)
                {
                    hasVideo = true;
                    vCodec = codec;
                    if (st.TryGetProperty("pix_fmt", out var pf)) pixFmt = pf.GetString();
                    if (st.TryGetProperty("width", out var wEl)) w = wEl.GetInt32();
                    if (st.TryGetProperty("height", out var hEl)) h = hEl.GetInt32();
                    if (st.TryGetProperty("avg_frame_rate", out var afr))
                        fps = ParseFraction(afr.GetString());
                    if (fps is null or <= 0 && st.TryGetProperty("r_frame_rate", out var rfr))
                        fps = ParseFraction(rfr.GetString());

                    if (st.TryGetProperty("tags", out var tags) &&
                        tags.TryGetProperty("rotate", out var rtTag) &&
                        double.TryParse(rtTag.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var rDeg))
                    {
                        rot = rDeg;
                    }
                    if (rot == null && st.TryGetProperty("side_data_list", out var sdl) && sdl.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var sd in sdl.EnumerateArray())
                        {
                            if (sd.TryGetProperty("rotation", out var sdRot))
                            {
                                rot = sdRot.ValueKind == JsonValueKind.Number
                                    ? sdRot.GetDouble()
                                    : (double.TryParse(sdRot.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var parsedRot) ? parsedRot : null);
                                if (rot != null) break;
                            }
                        }
                    }
                }
                else if (string.Equals(type, "audio", StringComparison.OrdinalIgnoreCase) && !hasAudio)
                {
                    hasAudio = true;
                    aCodec = codec;
                    if (st.TryGetProperty("sample_rate", out var srEl) &&
                        int.TryParse(srEl.GetString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedSr))
                        sr = parsedSr;
                    if (st.TryGetProperty("channels", out var chEl))
                        ch = chEl.GetInt32();
                }
            }
        }

        int? dispW = w, dispH = h;
        if (w.HasValue && h.HasValue && rot.HasValue)
        {
            var normRot = Math.Abs(Math.Round(rot.Value)) % 180;
            if (Math.Abs(normRot - 90) < 1)
            {
                dispW = h;
                dispH = w;
            }
        }

        return new ProbeDetails
        {
            FormatName = fmtName,
            DurationSec = duration,
            SizeBytes = sizeBytes,
            HasVideo = hasVideo,
            HasAudio = hasAudio,
            VideoCodec = vCodec,
            PixelFormat = pixFmt,
            Width = w,
            Height = h,
            RotationDeg = rot,
            DisplayWidth = dispW,
            DisplayHeight = dispH,
            Fps = fps,
            AudioCodec = aCodec,
            SampleRate = sr,
            Channels = ch,
        };
    }

    public async Task VerifyFullDecodeAsync(string outputPath)
    {
        var res = await ProcessRunner.RunAsync(
            _ffmpegPath,
            new[] { "-nostdin", "-v", "error", "-xerror", "-i", outputPath, "-f", "null", "-" },
            TimeSpan.FromSeconds(45));

        Assert.False(res.TimedOut, $"Full decode timed out on: {outputPath}");
        Assert.True(res.ExitCode == 0, $"Full decode failed (exit {res.ExitCode}) on '{outputPath}': {res.StdErr}");
        Assert.True(string.IsNullOrWhiteSpace(res.StdErr), $"Full decode produced stderr warnings/errors on '{outputPath}': {res.StdErr}");
    }

    public async Task<VisualQualityMetrics> MeasureVisualQualityAsync(string sourcePath, string outputPath, bool isStillImage = false)
    {
        var outProbe = await ProbeJsonAsync(outputPath);
        Assert.True(outProbe.HasVideo, $"Output has no video/image stream: {outputPath}");
        Assert.True(outProbe.DisplayWidth is > 0 && outProbe.DisplayHeight is > 0, $"Invalid output dimensions: {outputPath}");

        var w = outProbe.DisplayWidth!.Value;
        var h = outProbe.DisplayHeight!.Value;

        string filter;
        if (isStillImage)
        {
            filter = $"[0:v]scale={w}:{h}:flags=lanczos,format=yuv444p,split=2[r1][r2];[1:v]scale={w}:{h}:flags=lanczos,format=yuv444p,split=2[d1][d2];[d1][r1]ssim[s];[d2][r2]psnr[p]";
        }
        else
        {
            var fpsVal = outProbe.Fps is > 0 ? outProbe.Fps.Value : 30.0;
            var fpsStr = fpsVal.ToString("0.###", CultureInfo.InvariantCulture);
            filter = $"[0:v]fps={fpsStr},setpts=PTS-STARTPTS,scale={w}:{h}:flags=lanczos,format=yuv420p,split=2[r1][r2];[1:v]fps={fpsStr},setpts=PTS-STARTPTS,scale={w}:{h}:flags=lanczos,format=yuv420p,split=2[d1][d2];[d1][r1]ssim[s];[d2][r2]psnr[p]";
        }

        var args = new List<string>
        {
            "-nostdin", "-hide_banner", "-v", "info",
            "-i", sourcePath,
            "-i", outputPath,
            "-filter_complex", filter,
            "-map", "[s]", "-f", "null", "-",
            "-map", "[p]", "-f", "null", "-",
        };

        var res = await ProcessRunner.RunAsync(_ffmpegPath, args, TimeSpan.FromSeconds(45));
        Assert.False(res.TimedOut, $"SSIM/PSNR check timed out on: {outputPath}");
        Assert.True(res.ExitCode == 0, $"SSIM/PSNR check failed (exit {res.ExitCode}) on '{outputPath}': {res.StdErr}");

        var ssimMatch = Regex.Match(res.StdErr, @"SSIM\s+.*All:([0-9]+(?:\.[0-9]+)?)", RegexOptions.IgnoreCase);
        Assert.True(ssimMatch.Success, $"Could not parse SSIM from FFmpeg stderr:\n{res.StdErr}");
        var ssim = double.Parse(ssimMatch.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture);

        var psnrMatch = Regex.Match(res.StdErr, @"PSNR\s+.*average:(inf|[0-9]+(?:\.[0-9]+)?)", RegexOptions.IgnoreCase);
        Assert.True(psnrMatch.Success, $"Could not parse PSNR from FFmpeg stderr:\n{res.StdErr}");
        var psnrRaw = psnrMatch.Groups[1].Value;
        var psnr = string.Equals(psnrRaw, "inf", StringComparison.OrdinalIgnoreCase)
            ? 99.0
            : double.Parse(psnrRaw, NumberStyles.Any, CultureInfo.InvariantCulture);

        return new VisualQualityMetrics(ssim, psnr);
    }

    public async Task<VisualQualityMetrics> VerifyVisualQualityAsync(string sourcePath, string outputPath, string profileKey, bool isStillImage = false)
    {
        var th = QualityThresholds.Get(profileKey);
        var metrics = await MeasureVisualQualityAsync(sourcePath, outputPath, isStillImage);
        Assert.True(metrics.Ssim >= th.MinSsim,
            $"Visual quality (SSIM) below threshold for profile '{profileKey}': {metrics.Ssim:0.####} < {th.MinSsim:0.####} ({outputPath})");
        Assert.True(metrics.PsnrDb >= th.MinPsnrDb,
            $"Visual quality (PSNR) below threshold for profile '{profileKey}': {metrics.PsnrDb:0.##} dB < {th.MinPsnrDb:0.##} dB ({outputPath})");
        return metrics;
    }

    public async Task<double> MeasureMeanVolumeDbAsync(string outputPath)
    {
        var probe = await ProbeJsonAsync(outputPath);
        Assert.True(probe.HasAudio, $"Expected audio stream in '{outputPath}', but none was found.");

        var res = await ProcessRunner.RunAsync(
            _ffmpegPath,
            new[] { "-nostdin", "-hide_banner", "-v", "info", "-i", outputPath, "-vn", "-af", "volumedetect", "-f", "null", "-" },
            TimeSpan.FromSeconds(30));

        Assert.False(res.TimedOut, $"volumedetect timed out on: {outputPath}");
        Assert.True(res.ExitCode == 0, $"volumedetect failed (exit {res.ExitCode}) on '{outputPath}': {res.StdErr}");

        var m = Regex.Match(res.StdErr, @"mean_volume:\s*(-?inf|-?[0-9]+(?:\.[0-9]+)?)\s*dB", RegexOptions.IgnoreCase);
        Assert.True(m.Success, $"Could not parse mean_volume from FFmpeg stderr:\n{res.StdErr}");
        var raw = m.Groups[1].Value;
        if (raw.Contains("inf", StringComparison.OrdinalIgnoreCase))
            return double.NegativeInfinity;
        return double.Parse(raw, NumberStyles.Any, CultureInfo.InvariantCulture);
    }

    public async Task<double> VerifyAudioIntegrityAsync(string outputPath, double minMeanVolumeDb = -90.0)
    {
        var meanDb = await MeasureMeanVolumeDbAsync(outputPath);
        Assert.True(meanDb > minMeanVolumeDb,
            $"Audio mean_volume too low ({meanDb:0.##} dB <= {minMeanVolumeDb:0.##} dB) in '{outputPath}'.");
        return meanDb;
    }

    private static double? ParseFraction(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        var parts = raw.Split('/');
        if (parts.Length == 2 &&
            double.TryParse(parts[0], NumberStyles.Any, CultureInfo.InvariantCulture, out var num) &&
            double.TryParse(parts[1], NumberStyles.Any, CultureInfo.InvariantCulture, out var den) &&
            den > 0)
        {
            return num / den;
        }
        return double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out var single) ? single : null;
    }
}
