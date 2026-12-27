using System.Diagnostics;
using MedyaStudyosu.Services;
using Xunit;

namespace MedyaStudyosu.Tests.Infrastructure;

[CollectionDefinition("FfmpegIntegration", DisableParallelization = true)]
public sealed class FfmpegIntegrationCollection : ICollectionFixture<TestMediaFixture>
{
}

public sealed class TestMediaFixture
{
    public string RepoRoot { get; }
    public string TestMediaDir { get; }
    public string SpecialDir { get; }
    public string NegativeDir { get; }
    public string FfmpegPath { get; }
    public string FfprobePath { get; }
    public string PythonPath { get; }
    public IReadOnlyList<string> AvailableHwEncoders { get; }

    public string SampleVideo3s => Path.Combine(TestMediaDir, "sample_3s.mp4");
    public string HighBitrateVideo => Path.Combine(TestMediaDir, "high_bitrate_video.mp4");
    public string VideoNoAudio => Path.Combine(TestMediaDir, "video_no_audio.mp4");
    public string VideoOdd641x361Yuv444p => Path.Combine(TestMediaDir, "video_odd_641x361_yuv444p.mp4");
    public string VideoPortraitRotated => Path.Combine(TestMediaDir, "video_portrait_rotated.mp4");
    public string SampleAudioWav => Path.Combine(TestMediaDir, "sample_audio.wav");
    public string SampleAudioMp3 => Path.Combine(TestMediaDir, "sample_audio.mp3");
    public string HighBitrateAudioWav => Path.Combine(TestMediaDir, "high_bitrate_audio.wav");
    public string HighBitrateAudioMp3 => Path.Combine(TestMediaDir, "high_bitrate_audio.mp3");
    public string SampleImageJpg => Path.Combine(TestMediaDir, "sample_image.jpg");
    public string SampleImagePng => Path.Combine(TestMediaDir, "sample_image.png");
    public string HighBitrateImagePng => Path.Combine(TestMediaDir, "high_bitrate_image.png");
    public string HighBitrateImageJpg => Path.Combine(TestMediaDir, "high_bitrate_image.jpg");
    public string SampleRgbaAlphaPng => Path.Combine(TestMediaDir, "sample_rgba_alpha.png");

    public string SpecialVideoPath { get; }
    public string SpecialAudioPath { get; }
    public string SpecialPngPath { get; }
    public string SpecialTiffPath { get; }
    public string SpecialGifPath { get; }

    public string CorruptedMp4 => Path.Combine(NegativeDir, "corrupted.mp4");
    public string EmptyMp4 => Path.Combine(NegativeDir, "empty.mp4");
    public string TruncatedMp4 => Path.Combine(NegativeDir, "truncated.mp4");
    public string UnsupportedFile => Path.Combine(NegativeDir, "unsupported.xyz");

    public TestMediaFixture()
    {
        RepoRoot = FindRepoRoot();
        TestMediaDir = Path.Combine(RepoRoot, "test_media");
        SpecialDir = Path.Combine(TestMediaDir, "\u00D6zel Klas\u00F6r (\u00C7al\u0131\u015Fma #1)");
        NegativeDir = Path.Combine(TestMediaDir, "negative");

        SpecialVideoPath = Path.Combine(SpecialDir, "T\u00FCrk\u00E7e \u0130\u0131\u015F\u011F\u00F6\u00FC\u00E7 & '\u00D6zel' %50 #1 (Test) [Kopya].mp4");
        SpecialAudioPath = Path.Combine(SpecialDir, "Ses \u0130\u0131\u015F\u011F\u00F6\u00FC\u00E7 & 'Test' %20 #2 (\u00D6rnek) [1].wav");
        SpecialPngPath = Path.Combine(SpecialDir, "G\u00F6rsel \u0130\u0131\u015F\u011F\u00F6\u00FC\u00E7 & 'Foto' %99 #3 (A) [B].PNG");
        SpecialTiffPath = Path.Combine(SpecialDir, "B\u00DCY\u00DCK_HARF_\u00D6RNEK_\u0130I\u015E\u011E\u00D6\u00DC\u00C7.TIFF");
        SpecialGifPath = Path.Combine(SpecialDir, "HAREKETL\u0130_\u00D6RNEK_\u0130I\u015E\u011E\u00D6\u00DC\u00C7.GIF");

        // Resolve binaries through the application's own ToolLocator (fixed precedence: env -> local -> PATH -> WinGet)
        var probeTools = new ToolLocator(customWorkRoot: Path.Combine(Path.GetTempPath(), "MedyaStudyosu_FixtureProbe"), customProjectRoot: RepoRoot);
        if (!probeTools.FfmpegAvailable)
            throw new InvalidOperationException("PREREQUISITE FAILED: ffmpeg.exe not found. Set MEDYA_FFMPEG_PATH, place it in tools\\, or install FFmpeg on PATH.");
        if (!probeTools.FfprobeAvailable)
            throw new InvalidOperationException("PREREQUISITE FAILED: ffprobe.exe not found. Set MEDYA_FFPROBE_PATH, place it in tools\\, or install FFmpeg on PATH.");
        if (!probeTools.DocEngineAvailable)
            throw new InvalidOperationException("PREREQUISITE FAILED: Python document engine (.venv\\Scripts\\python.exe + engine\\doc_engine.py) not found.");

        FfmpegPath = probeTools.FfmpegPath!;
        FfprobePath = probeTools.FfprobePath!;
        PythonPath = probeTools.PythonExePath!;

        VerifyFfmpegCapabilities(FfmpegPath);
        EnsureTestMediaExists();

        var hw = new HardwareEncoderService(probeTools);
        AvailableHwEncoders = hw.GetAvailableAsync().GetAwaiter().GetResult();

        try
        {
            var probeDir = Path.Combine(Path.GetTempPath(), "MedyaStudyosu_FixtureProbe");
            if (Directory.Exists(probeDir)) Directory.Delete(probeDir, recursive: true);
        }
        catch { }
    }

    public static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "MedyaStudyosu.csproj")) &&
                File.Exists(Path.Combine(dir.FullName, "generate_test_media.ps1")))
            {
                return dir.FullName;
            }
            dir = dir.Parent;
        }
        throw new DirectoryNotFoundException("Could not locate MedyaStudyosu repository root containing MedyaStudyosu.csproj and generate_test_media.ps1.");
    }

    private static void VerifyFfmpegCapabilities(string ffmpegPath)
    {
        var encRes = ProcessRunner.RunAsync(ffmpegPath, new[] { "-nostdin", "-hide_banner", "-encoders" }, TimeSpan.FromSeconds(15))
            .GetAwaiter().GetResult();
        if (encRes.ExitCode != 0)
            throw new InvalidOperationException($"PREREQUISITE FAILED: ffmpeg -encoders exited with {encRes.ExitCode}: {encRes.StdErr}");

        var requiredEncoders = new[]
        {
            "libx264", "libx265", "libvpx-vp9", "mpeg4", "libaom-av1", "libjxl",
            "aac", "libmp3lame", "libopus", "libvorbis", "flac", "pcm_s16le",
            "libwebp", "mjpeg", "png", "gif", "bmp", "tiff"
        };
        var missingEnc = requiredEncoders.Where(e => !encRes.StdOut.Contains($" {e} ", StringComparison.Ordinal)).ToList();
        if (missingEnc.Count > 0)
            throw new InvalidOperationException($"PREREQUISITE FAILED: FFmpeg is missing required encoders: {string.Join(", ", missingEnc)}");

        var fltRes = ProcessRunner.RunAsync(ffmpegPath, new[] { "-nostdin", "-hide_banner", "-filters" }, TimeSpan.FromSeconds(15))
            .GetAwaiter().GetResult();
        if (fltRes.ExitCode != 0)
            throw new InvalidOperationException($"PREREQUISITE FAILED: ffmpeg -filters exited with {fltRes.ExitCode}: {fltRes.StdErr}");

        var requiredFilters = new[] { "ssim", "psnr", "volumedetect", "loudnorm", "silenceremove", "palettegen", "paletteuse" };
        var missingFlt = requiredFilters.Where(f => !fltRes.StdOut.Contains($" {f} ", StringComparison.Ordinal)).ToList();
        if (missingFlt.Count > 0)
            throw new InvalidOperationException($"PREREQUISITE FAILED: FFmpeg is missing required filters: {string.Join(", ", missingFlt)}");
    }

    private void EnsureTestMediaExists()
    {
        var required = new[]
        {
            SampleVideo3s, HighBitrateVideo, VideoNoAudio, VideoOdd641x361Yuv444p, VideoPortraitRotated,
            SampleAudioWav, SampleAudioMp3, HighBitrateAudioWav, HighBitrateAudioMp3,
            SampleImageJpg, SampleImagePng, HighBitrateImagePng, HighBitrateImageJpg, SampleRgbaAlphaPng,
            SpecialVideoPath, SpecialAudioPath, SpecialPngPath, SpecialTiffPath, SpecialGifPath,
            CorruptedMp4, EmptyMp4, TruncatedMp4, UnsupportedFile,
        };
        if (required.All(File.Exists))
            return;

        var script = Path.Combine(RepoRoot, "generate_test_media.ps1");
        var res = ProcessRunner.RunAsync(
            "powershell.exe",
            new[] { "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script },
            TimeSpan.FromSeconds(120),
            RepoRoot).GetAwaiter().GetResult();
        if (res.ExitCode != 0)
            throw new InvalidOperationException($"Failed to generate test media via generate_test_media.ps1: {res.StdErr}\n{res.StdOut}");
    }
}
