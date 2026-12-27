using MedyaStudyosu.Services;
using MedyaStudyosu.Tests.Infrastructure;
using Xunit;

namespace MedyaStudyosu.Tests.Tests;

[Collection("FfmpegIntegration")]
[Trait("Category", "Integration")]
public sealed class NegativePathAndCancellationTests
{
    private readonly TestMediaFixture _fx;

    public NegativePathAndCancellationTests(TestMediaFixture fx) => _fx = fx;

    [Theory]
    [InlineData("corrupted.mp4", "video", "mp4_h264")]
    [InlineData("empty.mp4", "video", "mp4_h264")]
    [InlineData("truncated.mp4", "video", "mp4_h264")]
    [InlineData("unsupported.xyz", "video", "mp4_h264")]
    public async Task NegativeInputs_FailGracefullyWithoutPartialOutput(string fileName, string category, string targetFormat)
    {
        using var ws = new TestWorkspace(_fx, $"Neg_{Path.GetFileNameWithoutExtension(fileName)}");
        var path = Path.Combine(_fx.NegativeDir, fileName);
        var (src, hashBefore) = await ws.RegisterSourceAsync(path);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = category,
            TargetFormat = targetFormat,
            Encoder = "cpu",
        });

        Assert.Equal("failed", job.Status);
        Assert.False(string.IsNullOrWhiteSpace(job.Error), "Expected a clear error message.");
        Assert.True(string.IsNullOrEmpty(job.PendingOutputPath) || !File.Exists(job.PendingOutputPath),
            "Partial output must not remain after failure.");
        Assert.Equal(hashBefore, TestWorkspace.ComputeSha256(path));

        ws.Succeeded = true;
    }

    [Fact]
    public void PathValidation_RejectsMissing_SameInOut_And_UnwritableDirectory()
    {
        using var ws = new TestWorkspace(_fx, nameof(PathValidation_RejectsMissing_SameInOut_And_UnwritableDirectory));
        var validSrc = _fx.SampleVideo3s;
        var hashBefore = TestWorkspace.ComputeSha256(validSrc);

        // 1. Non-existent input
        var missing = Path.Combine(ws.TempRoot, "does_not_exist.mp4");
        Assert.Throws<FileNotFoundException>(() =>
            MediaJobService.ValidateInputAndOutputPaths(missing, Path.Combine(ws.TempRoot, "out.mp4")));

        // 2. Output path == input path
        Assert.Throws<InvalidOperationException>(() =>
            MediaJobService.ValidateInputAndOutputPaths(validSrc, validSrc));
        Assert.Equal(hashBefore, TestWorkspace.ComputeSha256(validSrc));

        // 3. Unwritable / invalid output directory (file occupying directory slot)
        var blockerFile = Path.Combine(ws.TempRoot, "not_a_dir");
        File.WriteAllText(blockerFile, "blocker");
        Assert.Throws<InvalidOperationException>(() =>
            MediaJobService.ValidateInputAndOutputPaths(validSrc, Path.Combine(blockerFile, "sub", "out.mp4")));

        ws.Succeeded = true;
    }

    [Fact]
    public async Task ExistingOutputFile_IsPreservedViaUniqueNumbering()
    {
        using var ws = new TestWorkspace(_fx, nameof(ExistingOutputFile_IsPreservedViaUniqueNumbering));
        var existingOut = Path.Combine(ws.Tools.OutputsDir, "sample_3s_studyo.mp4");
        File.WriteAllText(existingOut, "SENTINEL_EXISTING_CONTENT");
        var sentinelHash = TestWorkspace.ComputeSha256(existingOut);

        var (src, _) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);
        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            Encoder = "cpu",
        });

        Assert.True(job.Status == "completed", job.Error);
        Assert.Equal(sentinelHash, TestWorkspace.ComputeSha256(existingOut));
        Assert.NotEqual(Path.GetFullPath(existingOut), Path.GetFullPath(job.OutputPath!));
        Assert.EndsWith("sample_3s_studyo_2.mp4", job.OutputPath!, StringComparison.OrdinalIgnoreCase);
        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task ExtractAudioFromSilentVideo_FailsClearly()
    {
        using var ws = new TestWorkspace(_fx, nameof(ExtractAudioFromSilentVideo_FailsClearly));
        var (src, hash) = await ws.RegisterSourceAsync(_fx.VideoNoAudio);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "audio",
            TargetFormat = "mp3",
            AudioBitrate = "128k",
        });

        Assert.Equal("failed", job.Status);
        Assert.False(string.IsNullOrWhiteSpace(job.Error));
        Assert.True(string.IsNullOrEmpty(job.PendingOutputPath) || !File.Exists(job.PendingOutputPath));
        Assert.Equal(hash, TestWorkspace.ComputeSha256(_fx.VideoNoAudio));

        ws.Succeeded = true;
    }

    [Fact]
    public async Task CancelRunningJob_StopsFfmpegAndDeletesPartialOutput()
    {
        using var ws = new TestWorkspace(_fx, nameof(CancelRunningJob_StopsFfmpegAndDeletesPartialOutput));
        var (src, _) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);

        var ids = ws.JobService.StartJobs(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h265",
            Preset = "slow",
            Crf = 16,
            PlaybackSpeed = 0.25,
            Encoder = "cpu",
        });
        var jobId = ids.Single();
        var job = ws.JobService.GetJob(jobId)!;

        // Wait until FFmpeg is actively running
        var waitStart = DateTime.UtcNow;
        while (job.ActiveProcess == null && job.Status is "queued" or "running" && (DateTime.UtcNow - waitStart).TotalSeconds < 5)
            await Task.Delay(50);

        Assert.True(ws.JobService.CancelJob(jobId), "Expected CancelJob to return true.");
        var finalStatus = await ws.JobService.WaitForJobCompletionAsync(jobId, new CancellationTokenSource(TimeSpan.FromSeconds(10)).Token);
        Assert.Equal("cancelled", finalStatus);
        await Task.Delay(250);
        Assert.True(string.IsNullOrEmpty(job.PendingOutputPath) || !File.Exists(job.PendingOutputPath),
            "Partial output should be deleted after cancellation.");

        ws.Succeeded = true;
    }

    [Fact]
    public async Task SpecialTurkishPathsAndUppercaseExtensions_AndBatch_AllSucceed()
    {
        using var ws = new TestWorkspace(_fx, nameof(SpecialTurkishPathsAndUppercaseExtensions_AndBatch_AllSucceed));

        // Difficult video path
        var (sv, svHash) = await ws.RegisterSourceAsync(_fx.SpecialVideoPath);
        var jv = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { sv.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            Encoder = "cpu",
        });
        Assert.True(jv.Status == "completed", $"Special video failed: {jv.Error}");
        ws.Verifier.VerifyFileAndSize(_fx.SpecialVideoPath, svHash, jv.OutputPath!);
        await ws.Verifier.VerifyFullDecodeAsync(jv.OutputPath!);

        // Difficult audio path
        var (sa, saHash) = await ws.RegisterSourceAsync(_fx.SpecialAudioPath);
        var ja = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { sa.FileId },
            Category = "audio",
            TargetFormat = "mp3",
            AudioBitrate = "128k",
        });
        Assert.True(ja.Status == "completed", $"Special audio failed: {ja.Error}");
        ws.Verifier.VerifyFileAndSize(_fx.SpecialAudioPath, saHash, ja.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(ja.OutputPath!);

        // Batch of 3 difficult uppercase images (.PNG, .TIFF, .GIF)
        var (sp, _) = await ws.RegisterSourceAsync(_fx.SpecialPngPath);
        var (st, _) = await ws.RegisterSourceAsync(_fx.SpecialTiffPath);
        var (sg, _) = await ws.RegisterSourceAsync(_fx.SpecialGifPath);

        var batchIds = ws.JobService.StartJobs(new JobStartRequest
        {
            FileIds = new List<string> { sp.FileId, st.FileId, sg.FileId },
            Category = "image",
            TargetFormat = "webp",
            Quality = 80,
        });
        Assert.Equal(3, batchIds.Count);
        foreach (var bid in batchIds)
        {
            var status = await ws.JobService.WaitForJobCompletionAsync(bid, new CancellationTokenSource(TimeSpan.FromSeconds(45)).Token);
            var bj = ws.JobService.GetJob(bid)!;
            Assert.True(status == "completed", $"Batch image failed ({bj.OriginalName}): {bj.Error}");
            Assert.Equal(100, bj.Progress);
            Assert.True(File.Exists(bj.OutputPath!) && new FileInfo(bj.OutputPath!).Length > 0);
        }

        ws.Succeeded = true;
    }
}
