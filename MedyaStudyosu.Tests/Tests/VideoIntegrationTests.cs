using MedyaStudyosu.Services;
using MedyaStudyosu.Tests.Infrastructure;
using Xunit;

namespace MedyaStudyosu.Tests.Tests;

[Collection("FfmpegIntegration")]
[Trait("Category", "Integration")]
public sealed class VideoIntegrationTests
{
    private readonly TestMediaFixture _fx;

    public VideoIntegrationTests(TestMediaFixture fx) => _fx = fx;

    [Theory]
    [InlineData("mkv", "h264", "aac")]
    [InlineData("webm", "vp9", "opus")]
    [InlineData("mov", "h264", "aac")]
    [InlineData("avi", "mpeg4", "mp3")]
    [InlineData("mp4_h265", "hevc", "aac")]
    public async Task VideoConvert_FormatMatrix_ProducesValidDecodableOutput(string targetFormat, string expectedVCodec, string expectedACodec)
    {
        using var ws = new TestWorkspace(_fx, $"VidConv_{targetFormat}");
        var (src, hash) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);
        var srcProbe = await ws.Verifier.ProbeJsonAsync(_fx.SampleVideo3s);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = targetFormat,
            Preset = "fast",
            Crf = 26,
            Encoder = "cpu",
        });

        Assert.True(job.Status == "completed", $"Job failed: {job.Error}");
        Assert.NotNull(job.OutputPath);

        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, hash, job.OutputPath!);
        var outProbe = await ws.Verifier.ProbeJsonAsync(job.OutputPath!);
        Assert.True(outProbe.HasVideo);
        Assert.True(outProbe.HasAudio);
        Assert.Equal(expectedVCodec, outProbe.VideoCodec);
        Assert.Equal(expectedACodec, outProbe.AudioCodec);
        Assert.Equal("yuv420p", outProbe.PixelFormat);
        Assert.True(Math.Abs((outProbe.DurationSec ?? 0) - (srcProbe.DurationSec ?? 0)) <= 0.2,
            $"Duration drift too large: out={outProbe.DurationSec}, src={srcProbe.DurationSec}");

        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.SampleVideo3s, job.OutputPath!, "video_codec_convert");
        await ws.Verifier.VerifyAudioIntegrityAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task VideoCompress_HighBitrate_Crf26_ReducesSizeAndKeepsQuality()
    {
        using var ws = new TestWorkspace(_fx, nameof(VideoCompress_HighBitrate_Crf26_ReducesSizeAndKeepsQuality));
        var (src, hash) = await ws.RegisterSourceAsync(_fx.HighBitrateVideo);
        var srcProbe = await ws.Verifier.ProbeJsonAsync(_fx.HighBitrateVideo);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            Crf = 26,
            Encoder = "cpu",
        });

        Assert.True(job.Status == "completed", $"Job failed: {job.Error}");
        ws.Verifier.VerifyFileAndSize(_fx.HighBitrateVideo, hash, job.OutputPath!, expectSmallerThanSource: true);

        var outProbe = await ws.Verifier.ProbeJsonAsync(job.OutputPath!);
        Assert.Equal("h264", outProbe.VideoCodec);
        Assert.Equal("yuv420p", outProbe.PixelFormat);
        Assert.Equal(srcProbe.Width, outProbe.Width);
        Assert.Equal(srcProbe.Height, outProbe.Height);
        Assert.True(Math.Abs((outProbe.DurationSec ?? 0) - (srcProbe.DurationSec ?? 0)) <= 0.2);

        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.HighBitrateVideo, job.OutputPath!, "video_crf26");
        await ws.Verifier.VerifyAudioIntegrityAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task VideoCompress_HighBitrate_TargetSizeMb_TwoPass_Works()
    {
        using var ws = new TestWorkspace(_fx, nameof(VideoCompress_HighBitrate_TargetSizeMb_TwoPass_Works));
        var (src, hash) = await ws.RegisterSourceAsync(_fx.HighBitrateVideo);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            TargetSizeMb = 0.6,
            Encoder = "cpu",
        });

        Assert.True(job.Status == "completed", $"Job failed: {job.Error}");
        ws.Verifier.VerifyFileAndSize(_fx.HighBitrateVideo, hash, job.OutputPath!, expectSmallerThanSource: true);
        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.HighBitrateVideo, job.OutputPath!, "video_target_mb");
        await ws.Verifier.VerifyAudioIntegrityAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task VideoSpecial_NoAudio_OddDimensions_And_PortraitRotation()
    {
        using var ws = new TestWorkspace(_fx, nameof(VideoSpecial_NoAudio_OddDimensions_And_PortraitRotation));

        // 1. Video without audio
        var (noAud, noAudHash) = await ws.RegisterSourceAsync(_fx.VideoNoAudio);
        var j1 = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { noAud.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            Crf = 24,
            Encoder = "cpu",
        });
        Assert.True(j1.Status == "completed", j1.Error);
        ws.Verifier.VerifyFileAndSize(_fx.VideoNoAudio, noAudHash, j1.OutputPath!);
        var p1 = await ws.Verifier.ProbeJsonAsync(j1.OutputPath!);
        Assert.True(p1.HasVideo);
        Assert.False(p1.HasAudio);
        await ws.Verifier.VerifyFullDecodeAsync(j1.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.VideoNoAudio, j1.OutputPath!, "video_codec_convert");

        // 2. Odd dimensions 641x361 yuv444p -> even yuv420p
        var (odd, oddHash) = await ws.RegisterSourceAsync(_fx.VideoOdd641x361Yuv444p);
        var j2 = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { odd.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            Crf = 24,
            Encoder = "cpu",
        });
        Assert.True(j2.Status == "completed", j2.Error);
        ws.Verifier.VerifyFileAndSize(_fx.VideoOdd641x361Yuv444p, oddHash, j2.OutputPath!);
        var p2 = await ws.Verifier.ProbeJsonAsync(j2.OutputPath!);
        Assert.Equal("yuv420p", p2.PixelFormat);
        Assert.True(p2.Width % 2 == 0 && p2.Height % 2 == 0, $"Output dimensions must be even, got {p2.Width}x{p2.Height}");
        await ws.Verifier.VerifyFullDecodeAsync(j2.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(j2.OutputPath!);

        // 3. Portrait video with rotation metadata -> effective display orientation must remain portrait (360x640)
        var (rot, rotHash) = await ws.RegisterSourceAsync(_fx.VideoPortraitRotated);
        var j3 = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { rot.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Preset = "fast",
            Crf = 24,
            Encoder = "cpu",
        });
        Assert.True(j3.Status == "completed", j3.Error);
        ws.Verifier.VerifyFileAndSize(_fx.VideoPortraitRotated, rotHash, j3.OutputPath!);
        var p3 = await ws.Verifier.ProbeJsonAsync(j3.OutputPath!);
        Assert.True(p3.DisplayHeight > p3.DisplayWidth,
            $"Portrait orientation was NOT preserved: raw={p3.Width}x{p3.Height}, rot={p3.RotationDeg}, display={p3.DisplayWidth}x{p3.DisplayHeight}");
        await ws.Verifier.VerifyFullDecodeAsync(j3.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(j3.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task VideoFeatures_Trim_Mute_Gif_Webp_Thumb_FramesZip_And_Concat()
    {
        using var ws = new TestWorkspace(_fx, nameof(VideoFeatures_Trim_Mute_Gif_Webp_Thumb_FramesZip_And_Concat));
        var (src, hash) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);

        // Trim + Mute (0.5s .. 2.0s => 1.5s)
        var jTrim = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            StartTime = 0.5,
            EndTime = 2.0,
            Mute = true,
            Preset = "fast",
            Encoder = "cpu",
        });
        Assert.True(jTrim.Status == "completed", jTrim.Error);
        var pTrim = await ws.Verifier.ProbeJsonAsync(jTrim.OutputPath!);
        Assert.False(pTrim.HasAudio);
        Assert.True(Math.Abs((pTrim.DurationSec ?? 0) - 1.5) <= 0.25, $"Expected ~1.5s, got {pTrim.DurationSec}");
        await ws.Verifier.VerifyFullDecodeAsync(jTrim.OutputPath!);

        // Animated GIF
        var jGif = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "gif",
            StartTime = 0,
            EndTime = 1.0,
            Fps = "10",
            Resolution = "360",
        });
        Assert.True(jGif.Status == "completed", jGif.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, hash, jGif.OutputPath!);
        await ws.Verifier.VerifyFullDecodeAsync(jGif.OutputPath!);

        // Animated WebP
        var jWebp = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "webp_anim",
            StartTime = 0,
            EndTime = 1.0,
            Fps = "10",
            Resolution = "360",
            Quality = 75,
        });
        Assert.True(jWebp.Status == "completed", jWebp.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, hash, jWebp.OutputPath!);

        // Thumbnail JPG
        var jThumb = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "thumb_jpg",
            FrameTime = 1.0,
        });
        Assert.True(jThumb.Status == "completed", jThumb.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, hash, jThumb.OutputPath!);
        await ws.Verifier.VerifyFullDecodeAsync(jThumb.OutputPath!);

        // Frames ZIP
        var jFrames = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "frames_zip",
            FrameInterval = 1.0,
        });
        Assert.True(jFrames.Status == "completed", jFrames.Error);
        Assert.EndsWith(".zip", jFrames.OutputPath!, StringComparison.OrdinalIgnoreCase);
        Assert.True(new FileInfo(jFrames.OutputPath!).Length > 1000);

        // Video Concat (2 clips -> ~6.0s)
        var (src2, _) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);
        var jConcat = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId, src2.FileId },
            Category = "video",
            Operation = "video_concat",
            TargetFormat = "mp4",
            Preset = "fast",
            Encoder = "cpu",
        });
        Assert.True(jConcat.Status == "completed", jConcat.Error);
        var pConcat = await ws.Verifier.ProbeJsonAsync(jConcat.OutputPath!);
        Assert.True(Math.Abs((pConcat.DurationSec ?? 0) - 6.0) <= 0.3, $"Expected ~6.0s, got {pConcat.DurationSec}");
        await ws.Verifier.VerifyFullDecodeAsync(jConcat.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(jConcat.OutputPath!);

        ws.Succeeded = true;
    }

    [SkippableTheory]
    [InlineData("nvenc")]
    [InlineData("amf")]
    [InlineData("qsv")]
    public async Task VideoHardwareEncoder_RunsWhenAvailableOrSkipsCleanly(string vendor)
    {
        var encName = $"h264_{vendor}";
        Skip.IfNot(_fx.AvailableHwEncoders.Contains(encName, StringComparer.OrdinalIgnoreCase),
            $"Hardware encoder '{encName}' is not available on this host.");

        using var ws = new TestWorkspace(_fx, $"VidHw_{vendor}");
        var (src, hash) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);

        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Encoder = vendor,
            Crf = 26,
        });

        Assert.True(job.Status == "completed", $"HW job failed ({vendor}): {job.Error}");
        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, hash, job.OutputPath!);
        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);
        await ws.Verifier.VerifyVisualQualityAsync(_fx.SampleVideo3s, job.OutputPath!, "video_codec_convert");
        await ws.Verifier.VerifyAudioIntegrityAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task VideoHardwareEncoder_UnavailableVendorFallsBackToCpuSoftware()
    {
        using var ws = new TestWorkspace(_fx, nameof(VideoHardwareEncoder_UnavailableVendorFallsBackToCpuSoftware));
        var (src, hash) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);

        // Request an unavailable vendor; MediaJobService resolves it to null -> CPU fallback
        var vendor = _fx.AvailableHwEncoders.Contains("h264_qsv", StringComparer.OrdinalIgnoreCase) ? "invalid_vendor" : "qsv";
        var job = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { src.FileId },
            Category = "video",
            TargetFormat = "mp4_h264",
            Encoder = vendor,
            Preset = "fast",
            Crf = 26,
        });

        Assert.True(job.Status == "completed", job.Error);
        ws.Verifier.VerifyFileAndSize(_fx.SampleVideo3s, hash, job.OutputPath!);
        await ws.Verifier.VerifyFullDecodeAsync(job.OutputPath!);

        ws.Succeeded = true;
    }

    [Fact]
    public async Task VideoConcat_SilentAndAudioClip_MergesCleanly_AndRejectsMissingOrEmptyInput()
    {
        using var ws = new TestWorkspace(_fx, nameof(VideoConcat_SilentAndAudioClip_MergesCleanly_AndRejectsMissingOrEmptyInput));

        var (silentClip, silentHash) = await ws.RegisterSourceAsync(_fx.VideoNoAudio);
        var (audioClip, audioHash) = await ws.RegisterSourceAsync(_fx.SampleVideo3s);

        var concatJob = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { silentClip.FileId, audioClip.FileId },
            Category = "video",
            Operation = "video_concat",
            TargetFormat = "mp4",
            Preset = "fast",
            Encoder = "cpu",
        });

        Assert.True(concatJob.Status == "completed", $"Silent+Audio concat failed: {concatJob.Error}");
        Assert.NotNull(concatJob.OutputPath);
        ws.Verifier.VerifyFileAndSize(_fx.VideoNoAudio, silentHash, concatJob.OutputPath!);
        Assert.Equal(audioHash, TestWorkspace.ComputeSha256(_fx.SampleVideo3s));

        var probe = await ws.Verifier.ProbeJsonAsync(concatJob.OutputPath!);
        Assert.True(probe.HasVideo);
        Assert.True(probe.HasAudio);
        var expectedDur = (silentClip.Probe?.DurationSec ?? 0) + (audioClip.Probe?.DurationSec ?? 0);
        Assert.True(Math.Abs((probe.DurationSec ?? 0) - expectedDur) <= 0.35, $"Expected ~{expectedDur}s merged duration, got {probe.DurationSec}");
        await ws.Verifier.VerifyFullDecodeAsync(concatJob.OutputPath!);
        await ws.Verifier.VerifyAudioIntegrityAsync(concatJob.OutputPath!);

        // Verify #6 path validation in RunVideoConcatAsync for 0-byte and missing input files
        var (tempCopy, _) = await ws.RegisterSourceAsync(_fx.SampleVideo3s, copyIntoTemp: true);
        File.WriteAllBytes(tempCopy.StoredPath, Array.Empty<byte>());

        var emptyFailJob = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { audioClip.FileId, tempCopy.FileId },
            Category = "video",
            Operation = "video_concat",
            TargetFormat = "mp4",
            Preset = "fast",
            Encoder = "cpu",
        });
        Assert.Equal("failed", emptyFailJob.Status);
        Assert.Contains("0 bayt", emptyFailJob.Error ?? "", StringComparison.OrdinalIgnoreCase);
        Assert.True(string.IsNullOrEmpty(emptyFailJob.PendingOutputPath) || !File.Exists(emptyFailJob.PendingOutputPath));

        File.Delete(tempCopy.StoredPath);
        var missingFailJob = await ws.RunAndWaitAsync(new JobStartRequest
        {
            FileIds = new List<string> { audioClip.FileId, tempCopy.FileId },
            Category = "video",
            Operation = "video_concat",
            TargetFormat = "mp4",
            Preset = "fast",
            Encoder = "cpu",
        });
        Assert.Equal("failed", missingFailJob.Status);
        Assert.Contains("bulunamadı", missingFailJob.Error ?? "", StringComparison.OrdinalIgnoreCase);
        Assert.True(string.IsNullOrEmpty(missingFailJob.PendingOutputPath) || !File.Exists(missingFailJob.PendingOutputPath));

        ws.Succeeded = true;
    }
}
