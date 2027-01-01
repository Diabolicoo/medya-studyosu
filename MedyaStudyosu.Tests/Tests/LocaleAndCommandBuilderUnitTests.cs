using System.Globalization;
using MedyaStudyosu.Services;
using MedyaStudyosu.Tests.Infrastructure;
using Xunit;

namespace MedyaStudyosu.Tests.Tests;

[Trait("Category", "Unit")]
public sealed class LocaleAndCommandBuilderUnitTests
{
    [Theory]
    [InlineData("tr-TR")]
    [InlineData("en-US")]
    public void CommandBuilders_FormatDecimalsWithInvariantCulture(string cultureName)
    {
        var prev = CultureInfo.CurrentCulture;
        var prevUi = CultureInfo.CurrentUICulture;
        try
        {
            var culture = CultureInfo.GetCultureInfo(cultureName);
            CultureInfo.CurrentCulture = culture;
            CultureInfo.CurrentUICulture = culture;

            // Image FFmpeg command builder
            var imgReq = new JobStartRequest { ScalePercent = 62.5, Quality = 77, Rotate = 90 };
            var imgArgs = MediaJobService.BuildImageFfmpegArgs("in.png", imgReq, "out.jxl", "jxl");
            var imgJoined = string.Join(" ", imgArgs);
            Assert.Contains("0.625", imgJoined);
            Assert.DoesNotContain("0,625", imgJoined);
            Assert.Contains("1.84", imgJoined);
            Assert.DoesNotContain("1,84", imgJoined);

            // Audio FFmpeg command builder
            var audReq = new JobStartRequest
            {
                StartTime = 0.5,
                EndTime = 3.25,
                PlaybackSpeed = 1.5,
                VolumeDb = -3.5,
                FadeIn = 0.25,
                FadeOut = 0.5,
                NormalizeAudio = true,
                AudioBitrate = "128k",
                AudioChannels = "1",
                SampleRate = 22050,
            };
            var audArgs = MediaJobService.BuildAudioFfmpegArgs("in.wav", 5.0, audReq, "mp3", "out.mp3", out var expDur, out _);
            var audJoined = string.Join(" ", audArgs);
            Assert.Contains("-ss 0.5", audJoined);
            Assert.Contains("-t 2.75", audJoined);
            Assert.Contains("atempo=1.5", audJoined);
            Assert.Contains("volume=-3.5dB", audJoined);
            Assert.Contains("afade=t=in:st=0:d=0.25", audJoined);
            Assert.DoesNotContain(",", audArgs.Where(a => a.StartsWith("-ss") || a == "0.5" || a == "2.75"));
            Assert.True(expDur > 1.8 && expDur < 1.9);

            // Video trim + atempo + GPU builder
            var trimArgs = new List<string>();
            MediaJobService.AppendTrimInputArgs(trimArgs, "in.mp4", 1.25, 3.75);
            Assert.Equal(new[] { "-ss", "1.25", "-i", "in.mp4", "-t", "2.5" }, trimArgs);

            var chain = MediaJobService.BuildAtempoChain(3.5);
            Assert.Equal(new[] { "atempo=2", "atempo=1.75" }, chain);

            var dummyFile = new UploadedFileInfo
            {
                FileId = "f1",
                OriginalName = "test.mp4",
                StoredPath = "test.mp4",
                Size = 1000,
                Category = "video",
                Extension = ".mp4",
                Probe = new MediaProbeInfo { Width = 640, Height = 360, DurationSec = 3.0, HasVideo = true, HasAudio = true },
            };
            var (first, second) = MediaJobService.BuildVideoEncodePassArgs(
                "j1", dummyFile, new JobStartRequest { Encoder = "cpu" }, "out.mp4", "mp4", "mp4_h264",
                start: 0.5, end: 2.5, speed: 1.5,
                pre: new List<string> { "setpts=PTS/1.5" },
                post: new List<string> { "scale=trunc(iw/2)*2:trunc(ih/2)*2" },
                wmImgPath: null, wmOpStr: "0.6", preset: "fast", crf: 26, targetVideoKbps: null, hwEnc: null);
            Assert.Null(second);
            Assert.Contains("0.5", first);
            Assert.Contains("2", first);
            Assert.DoesNotContain("0,5", string.Join(" ", first));

            // 2-pass target-size command builder
            var (p1, p2) = MediaJobService.BuildVideoEncodePassArgs(
                "j2", dummyFile, new JobStartRequest { Encoder = "cpu" }, "out.mp4", "mp4", "mp4_h264",
                start: null, end: null, speed: 1.0,
                pre: new List<string>(), post: new List<string> { "scale=trunc(iw/2)*2:trunc(ih/2)*2" },
                wmImgPath: null, wmOpStr: "0.6", preset: "fast", crf: 26, targetVideoKbps: 500, hwEnc: null);
            Assert.NotNull(p2);
            Assert.Contains("1", p1);
            Assert.Contains("2", p2!);

            // AVI builder preserves timestamps without shifting video frames
            var (aviArgs, aviSecond) = MediaJobService.BuildVideoEncodePassArgs(
                "j3", dummyFile, new JobStartRequest { Encoder = "cpu" }, "out.avi", "avi", "avi",
                start: null, end: null, speed: 1.0,
                pre: new List<string>(), post: new List<string> { "scale=trunc(iw/2)*2:trunc(ih/2)*2" },
                wmImgPath: null, wmOpStr: "0.6", preset: "fast", crf: 26, targetVideoKbps: null, hwEnc: null);
            Assert.Null(aviSecond);
            Assert.Contains("-avoid_negative_ts", aviArgs);
            Assert.Contains("disabled", aviArgs);

            // AMF GPU builder uses native NV12 pixel format
            var amfArgs = new List<string>();
            MediaJobService.AppendGpuEncoderArgs(amfArgs, "h264_amf", crf: 26, targetVideoKbps: null, isHevc: false);
            Assert.Contains("-pix_fmt", amfArgs);
            Assert.Contains("nv12", amfArgs);

            // ParseFfprobeJson decimal invariant parsing
            const string sampleJson = """
                {
                  "format": { "duration": "3.1415", "bit_rate": "123456" },
                  "streams": [
                    { "codec_type": "video", "codec_name": "h264", "width": 640, "height": 360, "r_frame_rate": "30000/1001" },
                    { "codec_type": "audio", "codec_name": "aac" }
                  ]
                }
                """;
            var parsed = MediaJobService.ParseFfprobeJson(sampleJson);
            Assert.NotNull(parsed);
            Assert.Equal(3.14, parsed!.DurationSec);
            Assert.Equal(29.97, parsed.Fps);
            Assert.Equal("h264", parsed.VideoCodec);
            Assert.Equal("aac", parsed.AudioCodec);
        }
        finally
        {
            CultureInfo.CurrentCulture = prev;
            CultureInfo.CurrentUICulture = prevUi;
        }
    }

    [Theory]
    [InlineData("tr-TR")]
    [InlineData("en-US")]
    public void ExtensionAndFormatMatching_IsTurkishLocaleSafe(string cultureName)
    {
        var prev = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName);

            Assert.Equal("image", MediaJobService.ClassifyExtension(".GIF"));
            Assert.Equal("image", MediaJobService.ClassifyExtension(".TIFF"));
            Assert.Equal("image", MediaJobService.ClassifyExtension(".AVIF"));
            Assert.Equal("image", MediaJobService.ClassifyExtension(".ICO"));
            Assert.Equal("image", MediaJobService.ClassifyExtension(".JPG"));
            Assert.Equal("video", MediaJobService.ClassifyExtension(".AVI"));
            Assert.Equal("video", MediaJobService.ClassifyExtension(".MKV"));
            Assert.Equal("audio", MediaJobService.ClassifyExtension(".FLAC"));
            Assert.Equal("other", MediaJobService.ClassifyExtension(".XYZ"));

            Assert.Equal("image/gif", MediaJobService.GetMimeType("test.GIF"));
            Assert.Equal("image/tiff", MediaJobService.GetMimeType("test.TIFF"));
            Assert.Equal("video/x-msvideo", MediaJobService.GetMimeType("test.AVI"));
            Assert.Equal("image/avif", MediaJobService.GetMimeType("test.AVIF"));
        }
        finally
        {
            CultureInfo.CurrentCulture = prev;
        }
    }

    [Fact]
    public void ToolLocator_ResolveBinary_RespectsFixedPrecedence()
    {
        var tempRoot = Path.Combine(Path.GetTempPath(), $"MedyaLocTest_{Guid.NewGuid():N}");
        var envDir = Path.Combine(tempRoot, "env_bin");
        var toolsDir = Path.Combine(tempRoot, "tools");
        Directory.CreateDirectory(envDir);
        Directory.CreateDirectory(toolsDir);

        var envExe = Path.Combine(envDir, "dummy_tool.exe");
        var localExe = Path.Combine(toolsDir, "dummy_tool.exe");
        File.WriteAllText(envExe, "env");
        File.WriteAllText(localExe, "local");

        const string envKey = "MEDYA_TEST_DUMMY_BIN";
        try
        {
            // 1. Env override wins over project-local
            Environment.SetEnvironmentVariable(envKey, envExe);
            Assert.Equal(Path.GetFullPath(envExe), ToolLocator.ResolveBinary("dummy_tool.exe", tempRoot, envKey, null));

            // 2. Project-local wins when env is unset
            Environment.SetEnvironmentVariable(envKey, null);
            Assert.Equal(Path.GetFullPath(localExe), ToolLocator.ResolveBinary("dummy_tool.exe", tempRoot, envKey, null));

            // 3. Env accepts directory path containing exe
            Environment.SetEnvironmentVariable(envKey, envDir);
            Assert.Equal(Path.GetFullPath(envExe), ToolLocator.ResolveBinary("dummy_tool.exe", tempRoot, envKey, null));
        }
        finally
        {
            Environment.SetEnvironmentVariable(envKey, null);
            try { Directory.Delete(tempRoot, recursive: true); } catch { }
        }
    }

    [Theory]
    [InlineData("", ".md", "docx", true)]
    [InlineData("", ".docx", "pdf", false)]
    [InlineData("", ".docx", "xlsx", true)]
    [InlineData("", ".DOCX", "XLSX", true)]
    [InlineData("", ".xls", "xlsx", false)]
    [InlineData("", ".pptx", "ppt", false)]
    [InlineData("", ".pdf", "docx", false)]
    [InlineData("", ".pdf", "xlsx", true)]
    [InlineData("", ".tex", "pdf", false)]
    [InlineData("pdf_ocr", ".pdf", "pdf", false)]
    [InlineData("pdf_compress", ".pdf", "pdf", false)]
    [InlineData("pdf_split", ".pdf", "zip", true)]
    [InlineData("", ".csv", "json", true)]
    public void CanUseWarmWorker_RoutesComOcrAndHeavyJobsToColdEngine(string op, string srcExt, string dstFmt, bool expected)
    {
        Assert.Equal(expected, MediaJobService.CanUseWarmWorker(op, srcExt, dstFmt));
    }

    [Fact]
    public async Task RunWithGpuFallbackAsync_HandlesFallbackCancelTimeoutSuccessAndCpuOnly()
    {
        // 1. GPU failure deletes partial file and falls back to CPU
        var partial = Path.GetTempFileName();
        File.WriteAllText(partial, "partial");
        var calls = new List<string?>();
        bool existedAtCpuCall = true;
        var resFail = await MediaJobService.RunWithGpuFallbackAsync(partial, "h264_nvenc", enc =>
        {
            calls.Add(enc);
            if (enc != null) throw new InvalidOperationException("gpu error");
            existedAtCpuCall = File.Exists(partial);
            return Task.CompletedTask;
        });
        Assert.Equal(new string?[] { "h264_nvenc", null }, calls);
        Assert.Equal((null, true), resFail);
        Assert.False(existedAtCpuCall);

        // 2. TimeoutException propagates after 1 call
        calls.Clear();
        await Assert.ThrowsAsync<TimeoutException>(() =>
            MediaJobService.RunWithGpuFallbackAsync(partial, "h264_nvenc", enc =>
            {
                calls.Add(enc);
                throw new TimeoutException("timed out");
            }));
        Assert.Single(calls);

        // 3. OperationCanceledException propagates after 1 call
        calls.Clear();
        await Assert.ThrowsAsync<OperationCanceledException>(() =>
            MediaJobService.RunWithGpuFallbackAsync(partial, "h264_nvenc", enc =>
            {
                calls.Add(enc);
                throw new OperationCanceledException();
            }));
        Assert.Single(calls);

        // 4. AMF success returns ("AMF", false)
        var resAmf = await MediaJobService.RunWithGpuFallbackAsync(partial, "h264_amf", _ => Task.CompletedTask);
        Assert.Equal(("AMF", false), resAmf);

        // 5. Null hwEnc runs CPU once and returns (null, false)
        calls.Clear();
        var resCpu = await MediaJobService.RunWithGpuFallbackAsync(partial, null, enc =>
        {
            calls.Add(enc);
            return Task.CompletedTask;
        });
        Assert.Equal(new string?[] { null }, calls);
        Assert.Equal((null, false), resCpu);
    }

    [Fact]
    public void JobsVersion_IncrementsOnRealChange_AndStaysUnchangedOnNoOp()
    {
        var tempRoot = Path.Combine(Path.GetTempPath(), $"MedyaJobsVerTest_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempRoot);
        try
        {
            var outPath = Path.Combine(tempRoot, "out.webp");
            File.WriteAllText(outPath, "ok");
            var tools = new ToolLocator(customWorkRoot: tempRoot, customProjectRoot: tempRoot);
            var svc = new MediaJobService(tools, new DocumentService(tools), new JobStore(tools), new HardwareEncoderService(tools));

            var v0 = svc.JobsVersion;
            var job = svc.RegisterCompletedDirectJob("a.png", "image", "webp", 10, outPath);
            var v1 = svc.JobsVersion;
            Assert.True(v1 > v0);

            job.Progress = 42.5;
            var v2 = svc.JobsVersion;
            Assert.True(v2 > v1);

            job.Progress = 42.5;
            job.Status = "completed";
            job.Error = null;
            Assert.Equal(v2, svc.JobsVersion);

            Assert.Equal(1, svc.ClearHistory());
            var v3 = svc.JobsVersion;
            Assert.True(v3 > v2);

            Assert.Equal(0, svc.ClearHistory());
            Assert.Equal(v3, svc.JobsVersion);
        }
        finally
        {
            try { Directory.Delete(tempRoot, recursive: true); } catch { }
        }
    }
}
