using System.Diagnostics;
using MedyaStudyosu.Services;
using MedyaStudyosu.Tests.Infrastructure;
using Xunit;
using Xunit.Abstractions;

namespace MedyaStudyosu.Tests.Tests;

[Collection("FfmpegIntegration")]
[Trait("Category", "Integration")]
public sealed class ImageIntegrationTests
{
    private readonly TestMediaFixture _fx;
    private readonly ITestOutputHelper _output;

    public ImageIntegrationTests(TestMediaFixture fx, ITestOutputHelper output)
    {
        _fx = fx;
        _output = output;
    }

    [Theory]
    [InlineData("webp", "image_lossy_q80")]
    [InlineData("jpg", "image_lossy_q80")]
    [InlineData("bmp", "image_lossless")]
    [InlineData("tiff", "image_lossless")]
    [InlineData("avif", "image_lossy_q80")]
    [InlineData("jxl", "image_lossy_q80")]
    public async Task ImageConvert_PngToFormatMatrix_PassesDecodeAndQuality(string targetFmt, string qualityProfile)
    {
        using var ws = new TestWorkspace(_fx, $"ImgConv_{targetFmt}");
        var (src, hash) = await ws.RegisterSourceAsync(_fx.SampleImagePng);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "image",
            TargetFormat = targetFmt,
            Quality = 85,
        });

        Assert.True(job.Status == "completed", $"Image conversion to {targetFmt} failed: {job.Error}");
        ws.Verifier.VerifyFileAndSize(_fx.SampleImagePng, hash, job.OutputPath!);
        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.SampleImagePng, job.OutputPath!, qualityProfile, isStillImage: true);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task ImageConvert_Transparency_And_TargetSizeKb()
    {
        using var ws = new TestWorkspace(_fx, nameof(ImageConvert_Transparency_And_TargetSizeKb));

        // 1. Alpha transparency preserved in PNG & WebP
        var (alphaSrc, alphaHash) = await ws.RegisterSourceAsync(_fx.SampleRgbaAlphaPng);
        var jPng = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { alphaSrc.FileId },
            Category = "image",
            TargetFormat = "png",
        });
        Assert.True(jPng.Status == "completed", jPng.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleRgbaAlphaPng, alphaHash, jPng.OutputPath!);
        var pPng = await ws.Verifier.ProbeJsonAsync(jPng.OutputPath!);
        Assert.Contains("a", pPng.PixelFormat ?? "", StringComparison.OrdinalIgnoreCase);

        var jWebpA = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { alphaSrc.FileId },
            Category = "image",
            TargetFormat = "webp",
            Quality = 85,
        });
        Assert.True(jWebpA.Status == "completed", jWebpA.Error);
        var pWebpA = await ws.Verifier.ProbeJsonAsync(jWebpA.OutputPath!);
        Assert.Contains("a", pWebpA.PixelFormat ?? "", StringComparison.OrdinalIgnoreCase);

        // 2. JPG flattens alpha cleanly
        var jJpg = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { alphaSrc.FileId },
            Category = "image",
            TargetFormat = "jpg",
            Quality = 85,
        });
        Assert.True(jJpg.Status == "completed", jJpg.Error);
        await ws.Verifier.VerifyFullDecodeAsync(jJpg.OutputPath!);

        // 3. ICO conversion
        var (pngSrc, _) = await ws.RegisterSourceAsync(_fx.SampleImagePng);
        var jIco = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { pngSrc.FileId },
            Category = "image",
            TargetFormat = "ico",
        });
        Assert.True(jIco.Status == "completed", jIco.Error);
        Assert.True(new FileInfo(jIco.OutputPath!).Length > 100);

        // 4. Compression strictly smaller: uncompressed noisy PNG -> WebP q=80
        var (bigPng, bigPngHash) = await ws.RegisterSourceAsync(_fx.HighBitrateImagePng);
        var jComp = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { bigPng.FileId },
            Category = "image",
            TargetFormat = "webp",
            Quality = 80,
        });
        Assert.True(jComp.Status == "completed", jComp.Error);
        ws.Verifier.VerifyFileAndSize(_fx.HighBitrateImagePng, bigPngHash, jComp.OutputPath!, expectSmallerThanSource: true);
        await ws.Verifier.VerifyFullDecodeAsync(jComp.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.HighBitrateImagePng, jComp.OutputPath!, "image_lossy_q80", isStillImage: true);

        // 5. TargetSizeKb <= 45 KB
        var (bigJpg, bigJpgHash) = await ws.RegisterSourceAsync(_fx.HighBitrateImageJpg);
        var jKb = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { bigJpg.FileId },
            Category = "image",
            TargetFormat = "jpg",
            TargetSizeKb = 45,
        });
        Assert.True(jKb.Status == "completed", jKb.Error);
        ws.Verifier.VerifyFileAndSize(_fx.HighBitrateImageJpg, bigJpgHash, jKb.OutputPath!, expectSmallerThanSource: true);
        Assert.True(new FileInfo(jKb.OutputPath!).Length <= 46 * 1024, $"Expected <= ~45 KB, got {new FileInfo(jKb.OutputPath!).Length} B");
        await ws.Verifier.VerifyFullDecodeAsync(jKb.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task ImageBatch_20Files_AllComplete_ReportsThroughput()
    {
        using var ws = new TestWorkspace(_fx, nameof(ImageBatch_20Files_AllComplete_ReportsThroughput));
        var fileIds = new List<string>(20);
        for (int i = 0; i < 20; i++)
        {
            var (src, _) = await ws.RegisterSourceAsync(_fx.SampleImageJpg);
            fileIds.Add(src.FileId);
        }

        var sw = Stopwatch.StartNew();
        var jobIds = ws.JobService.StartJobs(new JobStartRequest
        {
            FileIds = fileIds,
            Category = "image",
            TargetFormat = "webp",
            Quality = 80,
        });
        Assert.Equal(20, jobIds.Count);

        using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(120));
        foreach (var id in jobIds)
        {
            var status = await ws.JobService.WaitForJobCompletionAsync(id, cts.Token);
            var job = ws.JobService.GetJob(id)!;
            Assert.True(status == "completed", $"Batch job {id} failed: {job.Error}");
            Assert.NotNull(job.OutputPath);
            Assert.True(File.Exists(job.OutputPath!) && new FileInfo(job.OutputPath!).Length > 0);
        }
        sw.Stop();
        _output.WriteLine($"BATCH20 elapsed_ms={sw.ElapsedMilliseconds}");

        ws.Succeeded = true;
    }

    [Fact]
    public async Task DocumentService_WarmWorkerJob_CancelKillsWorker_AndNextCallRecovers()
    {
        using var ws = new TestWorkspace(_fx, nameof(DocumentService_WarmWorkerJob_CancelKillsWorker_AndNextCallRecovers));
        var cancelOut = Path.Combine(ws.TempRoot, "cancel.png");
        using var cts = new CancellationTokenSource();
        cts.CancelAfter(20);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
            await ws.DocService.RunWorkerJobAsync(new
            {
                action = "image_process",
                inputs = new[] { _fx.HighBitrateImagePng },
                outputPath = cancelOut,
                format = "png",
                quality = 100,
            }, cts.Token, TimeSpan.FromMinutes(2)));

        var health = await ws.DocService.RunWorkerJobAsync(
            new { action = "health" },
            CancellationToken.None,
            TimeSpan.FromSeconds(60));
        Assert.True(health.GetProperty("ok").GetBoolean());

        ws.Succeeded = true;
    }
}
