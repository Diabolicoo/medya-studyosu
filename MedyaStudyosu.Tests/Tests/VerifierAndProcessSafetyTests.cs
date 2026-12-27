using System.Diagnostics;
using MedyaStudyosu.Services;
using MedyaStudyosu.Tests.Infrastructure;
using Xunit;
using Xunit.Sdk;

namespace MedyaStudyosu.Tests.Tests;

[Collection("FfmpegIntegration")]
[Trait("Category", "Integration")]
public sealed class VerifierAndProcessSafetyTests
{
    private readonly TestMediaFixture _fx;

    public VerifierAndProcessSafetyTests(TestMediaFixture fx) => _fx = fx;

    [Fact]
    public async Task VerifierSelfTest_RejectsKnownBadInputs()
    {
        using var ws = new TestWorkspace(_fx, nameof(VerifierSelfTest_RejectsKnownBadInputs));

        // 1. Corrupted, empty, and truncated videos must fail full decode
        await Assert.ThrowsAnyAsync<XunitException>(() => ws.Verifier.VerifyFullDecodeAsync(_fx.CorruptedMp4));
        await Assert.ThrowsAnyAsync<XunitException>(() => ws.Verifier.VerifyFullDecodeAsync(_fx.EmptyMp4));
        await Assert.ThrowsAnyAsync<XunitException>(() => ws.Verifier.VerifyFullDecodeAsync(_fx.TruncatedMp4));

        // 2. Silent WAV (-inf dB) must be rejected by audio integrity check
        var silentWav = Path.Combine(ws.TempRoot, "silent.wav");
        var genSilent = await ProcessRunner.RunAsync(
            _fx.FfmpegPath,
            new[] { "-nostdin", "-hide_banner", "-loglevel", "error", "-y", "-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo", "-t", "1", "-c:a", "pcm_s16le", silentWav },
            TimeSpan.FromSeconds(15));
        Assert.Equal(0, genSilent.ExitCode);
        await Assert.ThrowsAnyAsync<XunitException>(() => ws.Verifier.VerifyAudioIntegrityAsync(silentWav));

        // 3. Inverted image must fail visual quality threshold
        var invertedPng = Path.Combine(ws.TempRoot, "inverted.png");
        var genInv = await ProcessRunner.RunAsync(
            _fx.FfmpegPath,
            new[] { "-nostdin", "-hide_banner", "-loglevel", "error", "-y", "-i", _fx.SampleImagePng, "-vf", "negate", "-frames:v", "1", invertedPng },
            TimeSpan.FromSeconds(15));
        Assert.Equal(0, genInv.ExitCode);
        await Assert.ThrowsAnyAsync<XunitException>(() => ws.Verifier.VerifyVisualQualityAsync(_fx.SampleImagePng, invertedPng, "image_lossy_q80", isStillImage: true));

        // 4. Good file must pass all checks
        await ws.Verifier.VerifyFullDecodeAsync(_fx.SampleVideo3s);
        await ws.Verifier.VerifyAudioIntegrityAsync(_fx.SampleVideo3s);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task ProcessRunner_TimeoutKillsProcessTreeAndDeletesPartialOutput()
    {
        using var ws = new TestWorkspace(_fx, nameof(ProcessRunner_TimeoutKillsProcessTreeAndDeletesPartialOutput));
        var partialOut = Path.Combine(ws.TempRoot, "timeout_partial.mp4");

        var sw = Stopwatch.StartNew();
        var res = await ProcessRunner.RunAsync(
            _fx.FfmpegPath,
            new[]
            {
                "-nostdin", "-hide_banner", "-loglevel", "error", "-y",
                "-f", "lavfi", "-i", "testsrc2=size=1280x720:rate=30:duration=120",
                "-c:v", "libx264", "-preset", "veryslow", "-crf", "16",
                partialOut
            },
            timeout: TimeSpan.FromMilliseconds(1500),
            partialOutputToDeleteOnFailure: partialOut);
        sw.Stop();

        Assert.True(res.TimedOut, "Expected ProcessRunner to report TimedOut=true.");
        Assert.True(sw.Elapsed < TimeSpan.FromSeconds(12), $"Timeout took too long: {sw.Elapsed}");
        Assert.False(File.Exists(partialOut), "Partial output should be deleted on timeout.");

        ws.Succeeded = true;
    }

    [Fact]
    public async Task MediaJobService_EnforcesFfmpegTimeoutAndCleansPartialOutput()
    {
        using var ws = new TestWorkspace(_fx, nameof(MediaJobService_EnforcesFfmpegTimeoutAndCleansPartialOutput), ffmpegTimeout: TimeSpan.FromMilliseconds(1500));
        var (src, _) = await ws.RegisterSourceAsync(_fx.HighBitrateVideo);

        var sw = Stopwatch.StartNew();
        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h265",
            Preset = "slow",
            Crf = 16,
            PlaybackSpeed = 0.25,
            Encoder = "cpu",
        }, waitTimeout: TimeSpan.FromSeconds(20));
        sw.Stop();

        Assert.Equal("failed", job.Status);
        Assert.NotNull(job.Error);
        Assert.Contains("zaman aşımı", job.Error!, StringComparison.OrdinalIgnoreCase);
        Assert.True(sw.Elapsed < TimeSpan.FromSeconds(15), $"Service timeout took too long: {sw.Elapsed}");
        Assert.True(string.IsNullOrEmpty(job.PendingOutputPath) || !File.Exists(job.PendingOutputPath),
            "Partial output file must be deleted after timeout.");

        ws.Succeeded = true;
    }
}
