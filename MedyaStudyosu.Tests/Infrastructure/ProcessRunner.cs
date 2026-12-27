using System.Diagnostics;
using System.Text;

namespace MedyaStudyosu.Tests.Infrastructure;

public sealed record ProcessExecutionResult(
    int ExitCode,
    string StdOut,
    string StdErr,
    bool TimedOut);

public static class ProcessRunner
{
    public static async Task<ProcessExecutionResult> RunAsync(
        string executable,
        IReadOnlyList<string> arguments,
        TimeSpan timeout,
        string? workingDirectory = null,
        string? partialOutputToDeleteOnFailure = null,
        CancellationToken cancellationToken = default)
    {
        var psi = new ProcessStartInfo
        {
            FileName = executable,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        if (!string.IsNullOrWhiteSpace(workingDirectory))
            psi.WorkingDirectory = workingDirectory;

        foreach (var arg in arguments)
            psi.ArgumentList.Add(arg);

        using var proc = Process.Start(psi)
            ?? throw new InvalidOperationException($"Failed to start process: {executable}");

        using var timeoutCts = new CancellationTokenSource(timeout);
        using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, timeoutCts.Token);

        var stdoutTask = proc.StandardOutput.ReadToEndAsync();
        var stderrTask = proc.StandardError.ReadToEndAsync();

        try
        {
            await proc.WaitForExitAsync(linkedCts.Token);
            var stdout = await stdoutTask;
            var stderr = await stderrTask;
            return new ProcessExecutionResult(proc.ExitCode, stdout, stderr, TimedOut: false);
        }
        catch (OperationCanceledException)
        {
            try
            {
                if (!proc.HasExited)
                    proc.Kill(entireProcessTree: true);
            }
            catch { }

            try
            {
                await proc.WaitForExitAsync(new CancellationTokenSource(TimeSpan.FromSeconds(5)).Token);
            }
            catch { }

            if (!string.IsNullOrWhiteSpace(partialOutputToDeleteOnFailure))
            {
                try
                {
                    if (File.Exists(partialOutputToDeleteOnFailure))
                        File.Delete(partialOutputToDeleteOnFailure);
                }
                catch { }
            }

            if (timeoutCts.IsCancellationRequested && !cancellationToken.IsCancellationRequested)
                return new ProcessExecutionResult(-1, "", $"Process timed out after {timeout.TotalSeconds:0.##}s and process tree was killed.", TimedOut: true);

            throw;
        }
    }
}
