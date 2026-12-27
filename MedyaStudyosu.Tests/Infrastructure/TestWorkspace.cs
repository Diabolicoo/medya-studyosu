using System.Security.Cryptography;
using MedyaStudyosu.Services;

namespace MedyaStudyosu.Tests.Infrastructure;

public sealed class TestWorkspace : IDisposable
{
    public string TempRoot { get; }
    public ToolLocator Tools { get; }
    public JobStore Store { get; }
    public DocumentService DocService { get; }
    public HardwareEncoderService HwService { get; }
    public MediaJobService JobService { get; }
    public MediaVerifier Verifier { get; }
    public bool Succeeded { get; set; }

    public TestWorkspace(TestMediaFixture fixture, string testName, TimeSpan? ffmpegTimeout = null)
    {
        var safeName = new string(testName.Where(c => char.IsLetterOrDigit(c) || c == '_').ToArray());
        TempRoot = Path.Combine(Path.GetTempPath(), "MedyaStudyosu_Tests", $"{safeName}_{Guid.NewGuid():N}"[..Math.Min(48, safeName.Length + 9)]);
        Directory.CreateDirectory(TempRoot);

        Tools = new ToolLocator(customWorkRoot: TempRoot, customProjectRoot: fixture.RepoRoot);
        Store = new JobStore(Tools);
        DocService = new DocumentService(Tools);
        HwService = new HardwareEncoderService(Tools);
        JobService = new MediaJobService(Tools, DocService, Store, HwService)
        {
            FfmpegTimeout = ffmpegTimeout ?? TimeSpan.FromSeconds(45),
            FfprobeTimeout = TimeSpan.FromSeconds(30),
        };
        Verifier = new MediaVerifier(fixture.FfmpegPath, fixture.FfprobePath);
    }

    public async Task<(UploadedFileInfo FileInfo, string SourceHash)> RegisterSourceAsync(string sourcePath, bool copyIntoTemp = false)
    {
        var origName = Path.GetFileName(sourcePath);
        var ext = Path.GetExtension(origName).ToLowerInvariant();
        var hashBefore = ComputeSha256(sourcePath);
        var actualPath = sourcePath;
        if (copyIntoTemp && File.Exists(sourcePath))
        {
            actualPath = Path.Combine(Tools.TempUploadsDir, $"{Guid.NewGuid():N}{ext}");
            File.Copy(sourcePath, actualPath, overwrite: true);
        }

        var category = MediaJobService.ClassifyExtension(ext);
        MediaProbeInfo? probe = null;
        if (File.Exists(actualPath) && new FileInfo(actualPath).Length > 0 && category is "video" or "audio" or "image")
        {
            probe = await JobService.ProbeMediaAsync(actualPath);
        }

        var info = new UploadedFileInfo
        {
            FileId = Guid.NewGuid().ToString("N")[..12],
            OriginalName = origName,
            StoredPath = actualPath,
            Size = File.Exists(actualPath) ? new FileInfo(actualPath).Length : 0,
            Category = category,
            Extension = ext,
            Probe = probe,
        };
        JobService.RegisterFile(info);
        return (info, hashBefore);
    }

    public async Task<MediaJob> RunAndWaitAsync(JobStartRequest req, TimeSpan? waitTimeout = null)
    {
        var ids = JobService.StartJobs(req);
        if (ids.Count == 0)
            throw new InvalidOperationException("No jobs were started.");

        using var cts = new CancellationTokenSource(waitTimeout ?? TimeSpan.FromSeconds(60));
        await JobService.WaitForJobCompletionAsync(ids[0], cts.Token);
        return JobService.GetJob(ids[0])!;
    }

    public static string ComputeSha256(string filePath)
    {
        if (!File.Exists(filePath)) return "";
        using var fs = File.OpenRead(filePath);
        var hash = SHA256.HashData(fs);
        return Convert.ToHexString(hash);
    }

    public void Dispose()
    {
        try { DocService.Dispose(); } catch { }
        try { Store.Dispose(); } catch { }

        var keepFailed = string.Equals(Environment.GetEnvironmentVariable("MEDYA_TEST_KEEP_FAILED"), "1", StringComparison.Ordinal);
        if (!Succeeded && keepFailed)
            return;

        try
        {
            if (Directory.Exists(TempRoot))
                Directory.Delete(TempRoot, recursive: true);
        }
        catch { }
    }
}
