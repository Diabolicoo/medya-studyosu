using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;

namespace MedyaStudyosu.Services;

public sealed class UploadedFileInfo
{
    public required string FileId { get; init; }
    public required string OriginalName { get; init; }
    public required string StoredPath { get; init; }
    public required long Size { get; init; }
    public required string Category { get; init; } // image | video | audio | pdf | doc | data | latex | subtitle | other
    public required string Extension { get; init; }
    public MediaProbeInfo? Probe { get; set; }
    public DateTime CreatedAt { get; init; } = DateTime.UtcNow;
}

public sealed class MediaProbeInfo
{
    public double? DurationSec { get; set; }
    public int? Width { get; set; }
    public int? Height { get; set; }
    public string? VideoCodec { get; set; }
    public string? AudioCodec { get; set; }
    public double? Fps { get; set; }
    public long? Bitrate { get; set; }
    public bool HasAudio { get; set; }
    public bool HasVideo { get; set; }
}

public sealed class MediaJob
{
    public required string JobId { get; init; }
    public required string FileId { get; init; }
    public required string OriginalName { get; init; }
    public required string Category { get; init; }
    public required string TargetFormat { get; set; }
    public required long OriginalSize { get; init; }
    internal static long _version = 1;
    internal static void BumpVersion() => Interlocked.Increment(ref _version);

    private string _status = "queued"; // queued | running | completed | failed | cancelled
    private double _progress;
    private string _speed = "";
    private long? _outputSize;
    private string? _outputFileName;
    private string? _outputPath;
    private string? _error;
    private string? _engineNote;
    private DateTime? _completedAt;

    public string Status
    {
        get => _status;
        set { if (_status == value) return; _status = value; BumpVersion(); }
    }
    public double Progress
    {
        get => _progress;
        set { if (_progress.Equals(value)) return; _progress = value; BumpVersion(); }
    }
    public string Speed
    {
        get => _speed;
        set { if (_speed == value) return; _speed = value; BumpVersion(); }
    }
    public long? OutputSize
    {
        get => _outputSize;
        set { if (_outputSize == value) return; _outputSize = value; BumpVersion(); }
    }
    public string? OutputFileName
    {
        get => _outputFileName;
        set { if (_outputFileName == value) return; _outputFileName = value; BumpVersion(); }
    }
    public string? OutputPath
    {
        get => _outputPath;
        set { if (_outputPath == value) return; _outputPath = value; BumpVersion(); }
    }
    public string? OutputStem { get; set; }
    public string? Error
    {
        get => _error;
        set { if (_error == value) return; _error = value; BumpVersion(); }
    }
    public string? EngineNote
    {
        get => _engineNote;
        set { if (_engineNote == value) return; _engineNote = value; BumpVersion(); }
    }
    public DateTime CreatedAt { get; init; } = DateTime.UtcNow;
    public DateTime? CompletedAt
    {
        get => _completedAt;
        set { if (_completedAt == value) return; _completedAt = value; BumpVersion(); }
    }

    public double? SavingsPercent
    {
        get
        {
            if (OutputSize == null || OriginalSize <= 0) return null;
            return Math.Round((1.0 - (double)OutputSize.Value / OriginalSize) * 100.0, 1);
        }
    }

    internal CancellationTokenSource Cts { get; } = new();
    internal Process? ActiveProcess { get; set; }
    internal string? PendingOutputPath { get; set; }
    internal bool ExactStem { get; set; }
    internal TaskCompletionSource<string> Completion { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
}

public sealed class JobStartRequest
{
    public List<string> FileIds { get; set; } = new();
    public string Category { get; set; } = "image"; // image | video | audio | doc
    public string TargetFormat { get; set; } = "webp";
    public string? Operation { get; set; } // pdf_compress, pdf_merge, pdf_split, pdf_to_images, images_to_pdf, pdf_protect, pdf_unlock, pdf_stamp, pdf_extract_images, pdf_metadata, pdf_ocr, video_concat, audio_concat
    public int Quality { get; set; } = 80;
    public double? ScalePercent { get; set; }
    public int? MaxWidth { get; set; }
    public int? MaxHeight { get; set; }
    public int Rotate { get; set; }
    public bool StripMetadata { get; set; } = true;
    // Image options
    public int? TargetSizeKb { get; set; }
    public string CropAspect { get; set; } = "original";
    // Video options
    public int Crf { get; set; } = 26;
    public string Preset { get; set; } = "medium";
    public string Resolution { get; set; } = "original"; // original | 1080 | 720 | 480 | 360
    public string Fps { get; set; } = "original";
    public double? StartTime { get; set; }
    public double? EndTime { get; set; }
    public bool Mute { get; set; }
    public string Encoder { get; set; } = "cpu"; // cpu | auto | nvenc | qsv | amf
    public double? TargetSizeMb { get; set; }
    public string AspectRatio { get; set; } = "original";
    public string AspectMode { get; set; } = "crop"; // crop | pad
    public double PlaybackSpeed { get; set; } = 1.0;
    public string? WatermarkFileId { get; set; }
    public string? WatermarkText { get; set; }
    public string WatermarkPosition { get; set; } = "br";
    public double WatermarkOpacity { get; set; } = 0.6;
    public double WatermarkScale { get; set; } = 15.0;
    public string? SubtitleFileId { get; set; }
    public double? FrameTime { get; set; }
    public double FrameInterval { get; set; } = 1.0;
    // Audio options
    public string AudioBitrate { get; set; } = "128k";
    public string AudioChannels { get; set; } = "original"; // original | 2 | 1
    public int? SampleRate { get; set; }
    public bool NormalizeAudio { get; set; }
    public double FadeIn { get; set; }
    public double FadeOut { get; set; }
    public double VolumeDb { get; set; }
    public bool TrimSilence { get; set; }
    // Doc options
    public string CompressMode { get; set; } = "balanced"; // low | balanced | max
    public string? PageRange { get; set; }
    public bool SplitIndividual { get; set; }
    public int Dpi { get; set; } = 180;
    public string? Password { get; set; }
    public string? OwnerPassword { get; set; }
    public bool NumberPages { get; set; }
    public string? NumberFormat { get; set; }
    public string? NumberPosition { get; set; }
    public int NumberStart { get; set; } = 1;
    public string? HeaderText { get; set; }
    public string? FooterText { get; set; }
    public string? MetaTitle { get; set; }
    public string? MetaAuthor { get; set; }
    public string? MetaSubject { get; set; }
    public string? MetaKeywords { get; set; }
    public bool ClearMetadata { get; set; }
    public string? OcrLanguage { get; set; }
    // Common
    public string? RenamePattern { get; set; }
}

public sealed class MediaJobService
{
    private readonly ToolLocator _tools;
    private readonly DocumentService _docService;
    private readonly JobStore _store;
    private readonly HardwareEncoderService _hw;
    private readonly ConcurrentDictionary<string, UploadedFileInfo> _files = new(StringComparer.OrdinalIgnoreCase);
    private readonly ConcurrentDictionary<string, MediaJob> _jobs = new(StringComparer.OrdinalIgnoreCase);
    private readonly SemaphoreSlim _concurrency = new(3, 3);
    private static readonly UTF8Encoding Utf8NoBom = new(false);

    public TimeSpan FfmpegTimeout { get; set; } = TimeSpan.FromMinutes(30);
    public TimeSpan FfprobeTimeout { get; set; } = TimeSpan.FromSeconds(30);

    private static readonly Dictionary<string, (int A, int B)> AspectRatios = new(StringComparer.OrdinalIgnoreCase)
    {
        ["1:1"] = (1, 1),
        ["4:3"] = (4, 3),
        ["3:2"] = (3, 2),
        ["16:9"] = (16, 9),
        ["9:16"] = (9, 16),
        ["4:5"] = (4, 5),
    };

    public MediaJobService(
        ToolLocator tools,
        DocumentService docService,
        JobStore store,
        HardwareEncoderService hw)
    {
        _tools = tools;
        _docService = docService;
        _store = store;
        _hw = hw;

        bool restoredAny = false;
        foreach (var restored in _store.Load())
        {
            restored.Completion.TrySetResult(restored.Status);
            _jobs[restored.JobId] = restored;
            restoredAny = true;
        }
        if (restoredAny) MediaJob.BumpVersion();
    }

    public long JobsVersion => Volatile.Read(ref MediaJob._version);

    public UploadedFileInfo RegisterFile(UploadedFileInfo info)
    {
        _files[info.FileId] = info;
        MediaJob.BumpVersion();
        return info;
    }

    public UploadedFileInfo? GetFile(string fileId) =>
        _files.TryGetValue(fileId, out var f) ? f : null;

    public MediaJob? GetJob(string jobId) =>
        _jobs.TryGetValue(jobId, out var j) ? j : null;

    public IEnumerable<MediaJob> GetAllJobs() =>
        _jobs.Values.OrderByDescending(j => j.CreatedAt);

    public int GetActiveJobCount() =>
        _jobs.Values.Count(j => j.Status is "queued" or "running");

    public async Task<string?> WaitForJobCompletionAsync(string jobId, CancellationToken ct = default)
    {
        if (!_jobs.TryGetValue(jobId, out var job))
            return null;
        if (job.Status is "completed" or "failed" or "cancelled")
            return job.Status;
        return await job.Completion.Task.WaitAsync(ct);
    }

    public bool IsStoredPathRegistered(string fullPath)
    {
        var norm = Path.GetFullPath(fullPath);
        foreach (var f in _files.Values)
        {
            try
            {
                if (string.Equals(Path.GetFullPath(f.StoredPath), norm, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            catch { }
        }
        return false;
    }

    public bool IsFileReferenced(string fullPath)
    {
        var norm = Path.GetFullPath(fullPath);
        foreach (var f in _files.Values)
        {
            try
            {
                if (string.Equals(Path.GetFullPath(f.StoredPath), norm, StringComparison.OrdinalIgnoreCase))
                    return true;
                var name = Path.GetFileName(norm);
                if (name.Equals($"wave_{f.FileId}.png", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            catch { }
        }
        foreach (var j in _jobs.Values)
        {
            if (j.Status is not ("queued" or "running")) continue;
            var name = Path.GetFileName(norm);
            if (name.StartsWith($"wm_{j.JobId}", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith($"ffpass_{j.JobId}", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }
        return false;
    }

    public void PruneStale(TimeSpan age)
    {
        var cutoff = DateTime.UtcNow - age;
        var activeFileIds = _jobs.Values
            .Where(j => j.Status is "queued" or "running")
            .Select(j => j.FileId)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        bool changed = false;
        foreach (var kv in _files.ToArray())
        {
            var f = kv.Value;
            if (f.CreatedAt >= cutoff) continue;
            if (activeFileIds.Contains(f.FileId)) continue;

            if (_files.TryRemove(kv.Key, out _))
            {
                changed = true;
                try
                {
                    if (File.Exists(f.StoredPath) && _tools.IsPathInside(_tools.TempUploadsDir, f.StoredPath))
                        File.Delete(f.StoredPath);
                }
                catch { }
            }
        }

        // Cap finished jobs in memory at 500, dropping oldest
        var finished = _jobs.Values
            .Where(j => j.Status is "completed" or "failed" or "cancelled")
            .OrderByDescending(j => j.CreatedAt)
            .Skip(500)
            .ToList();

        foreach (var old in finished)
        {
            if (_jobs.TryRemove(old.JobId, out _))
                changed = true;
        }
        if (changed) MediaJob.BumpVersion();
    }

    public int ClearHistory()
    {
        int count = 0;
        foreach (var kv in _jobs.ToArray())
        {
            if (kv.Value.Status is "completed" or "failed" or "cancelled")
            {
                if (_jobs.TryRemove(kv.Key, out _))
                    count++;
            }
        }
        if (count > 0) MediaJob.BumpVersion();
        _store.ScheduleSave(GetAllJobs());
        return count;
    }

    public MediaJob RegisterCompletedDirectJob(string originalName, string category, string targetFormat, long originalSize, string outputPath)
    {
        var fi = new FileInfo(outputPath);
        var job = new MediaJob
        {
            JobId = Guid.NewGuid().ToString("N")[..12],
            FileId = "",
            OriginalName = originalName,
            Category = category,
            TargetFormat = targetFormat,
            OriginalSize = originalSize,
            Status = "completed",
            Progress = 100,
            OutputSize = fi.Exists ? fi.Length : 0,
            OutputFileName = Path.GetFileName(outputPath),
            OutputPath = outputPath,
            CompletedAt = DateTime.UtcNow,
        };
        job.Completion.TrySetResult("completed");
        _jobs[job.JobId] = job;
        MediaJob.BumpVersion();
        _store.ScheduleSave(GetAllJobs());
        return job;
    }

    public bool CancelJob(string jobId)
    {
        if (!_jobs.TryGetValue(jobId, out var job))
            return false;
        if (job.Status is not ("queued" or "running"))
            return false;

        job.Status = "cancelled";
        try { job.Cts.Cancel(); } catch { }
        try
        {
            if (job.ActiveProcess is { HasExited: false } p)
                p.Kill(entireProcessTree: true);
        }
        catch { }
        TryDeletePartial(job);
        job.Completion.TrySetResult("cancelled");
        _store.ScheduleSave(GetAllJobs());
        return true;
    }

    public static string ClassifyExtension(string ext)
    {
        var e = ext.TrimStart('.').ToLowerInvariant();
        return e switch
        {
            "jpg" or "jpeg" or "png" or "webp" or "avif" or "jxl" or "bmp" or "tif" or "tiff" or "gif" or "ico" or "heic" => "image",
            "mp4" or "mkv" or "mov" or "avi" or "webm" or "flv" or "wmv" or "m4v" or "ts" => "video",
            "mp3" or "wav" or "flac" or "aac" or "m4a" or "ogg" or "opus" or "wma" => "audio",
            "pdf" => "pdf",
            "tex" or "latex" => "latex",
            "docx" or "doc" or "docm" or "dotx" or "dotm" or "rtf" or "odt" or
            "xlsx" or "xls" or "xlsm" or "xlsb" or "xltx" or "xltm" or "ods" or
            "pptx" or "ppt" or "pptm" or "ppsx" or "pps" or "ppsm" or "potx" or "potm" or "odp" or
            "accdb" or "mdb" or "eml" or "msg" or
            "md" or "markdown" or "txt" or "html" or "htm" => "doc",
            "csv" or "tsv" or "json" or "xml" => "data",
            "srt" or "ass" or "ssa" or "vtt" => "subtitle",
            _ => "other",
        };
    }

    public static string GetMimeType(string filePath)
    {
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext switch
        {
            ".jpg" or ".jpeg" => "image/jpeg",
            ".png" => "image/png",
            ".webp" => "image/webp",
            ".avif" => "image/avif",
            ".jxl" => "image/jxl",
            ".gif" => "image/gif",
            ".bmp" => "image/bmp",
            ".tif" or ".tiff" => "image/tiff",
            ".ico" => "image/x-icon",
            ".svg" => "image/svg+xml",
            ".mp4" or ".m4v" => "video/mp4",
            ".webm" => "video/webm",
            ".mkv" => "video/x-matroska",
            ".mov" => "video/quicktime",
            ".avi" => "video/x-msvideo",
            ".mp3" => "audio/mpeg",
            ".m4a" or ".aac" => "audio/mp4",
            ".wav" => "audio/wav",
            ".ogg" => "audio/ogg",
            ".opus" => "audio/opus",
            ".flac" => "audio/flac",
            ".pdf" => "application/pdf",
            ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ".docm" => "application/vnd.ms-word.document.macroEnabled.12",
            ".dotx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.template",
            ".dotm" => "application/vnd.ms-word.template.macroEnabled.12",
            ".doc" => "application/msword",
            ".rtf" => "application/rtf",
            ".odt" => "application/vnd.oasis.opendocument.text",
            ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ".xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
            ".xlsb" => "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
            ".xltx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
            ".xltm" => "application/vnd.ms-excel.template.macroEnabled.12",
            ".xls" => "application/vnd.ms-excel",
            ".ods" => "application/vnd.oasis.opendocument.spreadsheet",
            ".pptx" => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            ".pptm" => "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
            ".ppsx" => "application/vnd.openxmlformats-officedocument.presentationml.slideshow",
            ".ppsm" => "application/vnd.ms-powerpoint.slideshow.macroEnabled.12",
            ".potx" => "application/vnd.openxmlformats-officedocument.presentationml.template",
            ".potm" => "application/vnd.ms-powerpoint.template.macroEnabled.12",
            ".ppt" or ".pps" => "application/vnd.ms-powerpoint",
            ".odp" => "application/vnd.oasis.opendocument.presentation",
            ".accdb" => "application/msaccess",
            ".mdb" => "application/x-msaccess",
            ".eml" => "message/rfc822",
            ".msg" => "application/vnd.ms-outlook",
            ".zip" => "application/zip",
            ".tex" => "text/plain; charset=utf-8",
            ".txt" or ".md" or ".csv" or ".tsv" => "text/plain; charset=utf-8",
            ".srt" or ".ass" or ".ssa" => "text/plain; charset=utf-8",
            ".vtt" => "text/vtt; charset=utf-8",
            ".html" or ".htm" => "text/html; charset=utf-8",
            ".json" => "application/json; charset=utf-8",
            ".xml" => "application/xml; charset=utf-8",
            _ => "application/octet-stream",
        };
    }

    public async Task<MediaProbeInfo?> ProbeMediaAsync(string filePath)
    {
        if (!_tools.FfprobeAvailable || !File.Exists(filePath))
            return null;

        Process? proc = null;
        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = _tools.FfprobePath!,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            psi.ArgumentList.Add("-v");
            psi.ArgumentList.Add("quiet");
            psi.ArgumentList.Add("-print_format");
            psi.ArgumentList.Add("json");
            psi.ArgumentList.Add("-show_format");
            psi.ArgumentList.Add("-show_streams");
            psi.ArgumentList.Add(filePath);

            proc = Process.Start(psi);
            if (proc == null) return null;

            using var timeoutCts = new CancellationTokenSource(FfprobeTimeout);
            var stdoutTask = proc.StandardOutput.ReadToEndAsync();
            var stderrTask = proc.StandardError.ReadToEndAsync();
            await proc.WaitForExitAsync(timeoutCts.Token);
            var json = await stdoutTask;
            _ = await stderrTask;

            if (proc.ExitCode != 0 || string.IsNullOrWhiteSpace(json))
                return null;

            return ParseFfprobeJson(json);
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

    internal static MediaProbeInfo? ParseFfprobeJson(string json)
    {
        if (string.IsNullOrWhiteSpace(json)) return null;
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        var info = new MediaProbeInfo();

        if (root.TryGetProperty("format", out var fmt))
        {
            if (fmt.TryGetProperty("duration", out var durEl) &&
                double.TryParse(durEl.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var dur))
                info.DurationSec = Math.Round(dur, 2);

            if (fmt.TryGetProperty("bit_rate", out var brEl) &&
                long.TryParse(brEl.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var br))
                info.Bitrate = br;
        }

        if (root.TryGetProperty("streams", out var streams) && streams.ValueKind == JsonValueKind.Array)
        {
            foreach (var st in streams.EnumerateArray())
            {
                var codecType = st.TryGetProperty("codec_type", out var ctEl) ? ctEl.GetString() : "";
                var codecName = st.TryGetProperty("codec_name", out var cnEl) ? cnEl.GetString() : null;
                if (string.Equals(codecType, "video", StringComparison.OrdinalIgnoreCase))
                {
                    info.HasVideo = true;
                    info.VideoCodec ??= codecName;
                    if (st.TryGetProperty("width", out var wEl)) info.Width = wEl.GetInt32();
                    if (st.TryGetProperty("height", out var hEl)) info.Height = hEl.GetInt32();
                    if (st.TryGetProperty("r_frame_rate", out var fpsEl))
                    {
                        var fpsStr = fpsEl.GetString() ?? "";
                        var parts = fpsStr.Split('/');
                        if (parts.Length == 2 &&
                            double.TryParse(parts[0], NumberStyles.Any, CultureInfo.InvariantCulture, out var num) &&
                            double.TryParse(parts[1], NumberStyles.Any, CultureInfo.InvariantCulture, out var den) &&
                            den > 0)
                        {
                            info.Fps = Math.Round(num / den, 2);
                        }
                    }
                }
                else if (string.Equals(codecType, "audio", StringComparison.OrdinalIgnoreCase))
                {
                    info.HasAudio = true;
                    info.AudioCodec ??= codecName;
                }
            }
        }

        return info;
    }

    internal static void ValidateInputAndOutputPaths(string inputPath, string outputPath)
    {
        if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
            throw new FileNotFoundException("Girdi dosyası bulunamadı.", inputPath);

        if (new FileInfo(inputPath).Length <= 0)
            throw new InvalidOperationException("Girdi dosyası boş (0 bayt).");

        if (string.IsNullOrWhiteSpace(outputPath))
            throw new ArgumentException("Çıktı yolu boş olamaz.", nameof(outputPath));

        var normIn = Path.GetFullPath(inputPath);
        var normOut = Path.GetFullPath(outputPath);
        if (string.Equals(normIn, normOut, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Çıktı yolu girdi dosyasıyla aynı olamaz.");

        var parentDir = Path.GetDirectoryName(normOut);
        if (string.IsNullOrWhiteSpace(parentDir))
            throw new InvalidOperationException($"Geçersiz çıktı klasörü: {normOut}");

        try
        {
            Directory.CreateDirectory(parentDir);
            var probeFile = Path.Combine(parentDir, $".write_probe_{Guid.NewGuid():N}");
            using (File.Create(probeFile, 1, FileOptions.DeleteOnClose)) { }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException or ArgumentException)
        {
            throw new InvalidOperationException($"Çıktı klasörüne yazılamıyor: {parentDir}", ex);
        }
    }

    public List<string> StartJobs(JobStartRequest req)
    {
        var started = new List<string>();
        var files = req.FileIds
            .Select(GetFile)
            .Where(f => f != null)
            .Cast<UploadedFileInfo>()
            .ToList();

        if (files.Count == 0)
            return started;

        var op = (req.Operation ?? "").Trim().ToLowerInvariant();
        var cat = (req.Category ?? "image").Trim().ToLowerInvariant();
        var target = (req.TargetFormat ?? "original").Trim().ToLowerInvariant();

        // Multi-file single-output operations: pdf_merge, images_to_pdf, images_to_pptx, video_concat, audio_concat
        bool isImgTabMultiPptx = cat == "image" && target == "pptx" && files.Count > 1;
        bool isDocImagesToPptx = (op == "images_to_pptx") ||
            (cat != "image" && target == "pptx" && files.Count > 1 && files.All(f => f.Category == "image"));
        if (op is "pdf_merge" or "images_to_pdf" or "video_concat" or "audio_concat" ||
            isDocImagesToPptx || isImgTabMultiPptx ||
            (cat == "image" && target == "pdf" && files.Count > 1))
        {
            var totalSize = files.Sum(f => f.Size);
            string label;
            string jobCat;
            string jobTarget;
            if (op == "pdf_merge")
            {
                label = $"Birleştirilmiş PDF ({files.Count} dosya)";
                jobCat = "doc";
                jobTarget = "pdf";
            }
            else if (isDocImagesToPptx)
            {
                label = $"Görsellerden Sunum ({files.Count} slayt)";
                jobCat = "doc";
                jobTarget = "pptx";
                req.Operation = "images_to_pptx";
            }
            else if (isImgTabMultiPptx)
            {
                label = $"Görsellerden Sunum ({files.Count} slayt)";
                jobCat = "image";
                jobTarget = "pptx";
            }
            else if (op == "video_concat")
            {
                label = $"Birleştirilmiş Video ({files.Count} klip)";
                jobCat = "video";
                jobTarget = "mp4";
            }
            else if (op == "audio_concat")
            {
                label = $"Birleştirilmiş Ses ({files.Count} dosya)";
                jobCat = "audio";
                jobTarget = NormalizeAudioExt(target);
            }
            else
            {
                label = $"Görsellerden PDF ({files.Count} resim)";
                jobCat = "image";
                jobTarget = "pdf";
            }

            var job = new MediaJob
            {
                JobId = Guid.NewGuid().ToString("N")[..12],
                FileId = files[0].FileId,
                OriginalName = label,
                Category = jobCat,
                TargetFormat = jobTarget,
                OriginalSize = totalSize,
            };
            if (!string.IsNullOrWhiteSpace(req.RenamePattern))
            {
                var stem0 = Path.GetFileNameWithoutExtension(files[0].OriginalName);
                job.OutputStem = FormatRenamePattern(req.RenamePattern, 0, files.Count, stem0);
                job.ExactStem = true;
            }
            _jobs[job.JobId] = job;
            MediaJob.BumpVersion();
            started.Add(job.JobId);
            _ = Task.Run(() => ExecuteMultiFileJobAsync(job, files, req));
            return started;
        }

        // Standard per-file batch jobs
        var pattern = string.IsNullOrWhiteSpace(req.RenamePattern) ? null : req.RenamePattern.Trim();
        for (int i = 0; i < files.Count; i++)
        {
            var f = files[i];
            var effectiveFmt = target == "original" ? f.Extension.TrimStart('.').ToLowerInvariant() : target;
            if (op is "pdf_compress" or "pdf_protect" or "pdf_unlock" or "pdf_stamp" or "pdf_ocr" or "pdf_metadata")
                effectiveFmt = "pdf";
            else if (op == "pdf_extract_images")
                effectiveFmt = "zip";
            else if (op == "pdf_split")
                effectiveFmt = req.SplitIndividual ? "zip" : "pdf";
            else if (op == "pdf_to_images")
                effectiveFmt = (target is "jpg" or "jpeg") ? "jpg" : "png";

            string? outputStem = null;
            bool exactStem = false;
            if (pattern != null)
            {
                var origStem = Path.GetFileNameWithoutExtension(f.OriginalName);
                outputStem = FormatRenamePattern(pattern, i, files.Count, origStem);
                exactStem = true;
            }

            var job = new MediaJob
            {
                JobId = Guid.NewGuid().ToString("N")[..12],
                FileId = f.FileId,
                OriginalName = f.OriginalName,
                Category = cat,
                TargetFormat = effectiveFmt,
                OriginalSize = f.Size,
                OutputStem = outputStem,
                ExactStem = exactStem,
            };
            _jobs[job.JobId] = job;
            MediaJob.BumpVersion();
            started.Add(job.JobId);
            _ = Task.Run(() => ExecuteSingleJobAsync(job, f, req));
        }

        return started;
    }

    private static string FormatRenamePattern(string pattern, int index, int totalCount, string origStem)
    {
        var pad = Math.Max(2, totalCount.ToString(CultureInfo.InvariantCulture).Length);
        var num = (index + 1).ToString(CultureInfo.InvariantCulture).PadLeft(pad, '0');
        var date = DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        return pattern
            .Replace("{n}", num)
            .Replace("{name}", origStem)
            .Replace("{date}", date);
    }

    private async Task ExecuteMultiFileJobAsync(MediaJob job, List<UploadedFileInfo> files, JobStartRequest req)
    {
        try
        {
            await _concurrency.WaitAsync(job.Cts.Token);
        }
        catch (OperationCanceledException)
        {
            job.Status = "cancelled";
            job.Completion.TrySetResult(job.Status);
            _store.ScheduleSave(GetAllJobs());
            return;
        }

        try
        {
            job.Status = "running";
            job.Progress = 10;
            var op = (req.Operation ?? "").Trim().ToLowerInvariant();
            if (op == "video_concat")
            {
                await RunVideoConcatAsync(job, files, req);
                return;
            }
            if (op == "audio_concat")
            {
                await RunAudioConcatAsync(job, files, req);
                return;
            }

            var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(files[0].OriginalName);
            var isMerge = op == "pdf_merge";
            var isImgPptx = op == "images_to_pptx";
            var isOutPptx = isImgPptx || string.Equals(job.TargetFormat, "pptx", StringComparison.OrdinalIgnoreCase);
            var outExtMulti = isOutPptx ? "pptx" : "pdf";
            var defaultStem = isMerge ? $"{stem}_birlestirilmis" : (isOutPptx ? $"{stem}_sunum" : $"{stem}_paket");
            var outPath = job.ExactStem
                ? _tools.GetUniqueOutputPath(stem, outExtMulti, addSuffix: false)
                : _tools.GetUniqueOutputPath(defaultStem, outExtMulti);
            job.PendingOutputPath = outPath;

            var wmImgPath = !string.IsNullOrWhiteSpace(req.WatermarkFileId)
                ? GetFile(req.WatermarkFileId)?.StoredPath
                : null;

            object payload = (isMerge || isImgPptx)
                ? new
                {
                    action = "doc_convert",
                    operation = isImgPptx ? "images_to_pptx" : "pdf_merge",
                    inputs = files.Select(f => f.StoredPath).ToArray(),
                    outputPath = outPath,
                    targetFormat = outExtMulti,
                }
                : new
                {
                    action = "image_process",
                    inputs = files.Select(f => f.StoredPath).ToArray(),
                    outputPath = outPath,
                    format = outExtMulti,
                    quality = req.Quality,
                    scalePercent = req.ScalePercent,
                    maxWidth = req.MaxWidth,
                    maxHeight = req.MaxHeight,
                    rotate = req.Rotate,
                    stripMetadata = req.StripMetadata,
                    cropAspect = req.CropAspect,
                    watermarkText = req.WatermarkText,
                    watermarkImagePath = wmImgPath,
                    watermarkPosition = req.WatermarkPosition,
                    watermarkOpacity = req.WatermarkOpacity,
                    watermarkScale = req.WatermarkScale,
                };

            var res = await _docService.RunEngineAsync(payload, job.Cts.Token, p => job.ActiveProcess = p);
            FinalizeEngineResult(job, res, outPath);
        }
        catch (OperationCanceledException)
        {
            job.Status = "cancelled";
            TryDeletePartial(job);
        }
        catch (Exception ex)
        {
            if (job.Status != "cancelled")
            {
                job.Status = "failed";
                job.Error = ex.Message;
            }
            TryDeletePartial(job);
        }
        finally
        {
            job.ActiveProcess = null;
            _concurrency.Release();
            job.Completion.TrySetResult(job.Status);
            _store.ScheduleSave(GetAllJobs());
        }
    }

    private async Task ExecuteSingleJobAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req)
    {
        try
        {
            await _concurrency.WaitAsync(job.Cts.Token);
        }
        catch (OperationCanceledException)
        {
            job.Status = "cancelled";
            job.Completion.TrySetResult(job.Status);
            _store.ScheduleSave(GetAllJobs());
            return;
        }

        try
        {
            job.Status = "running";
            job.Progress = 5;
            var cat = (req.Category ?? file.Category).ToLowerInvariant();
            var op = (req.Operation ?? "").ToLowerInvariant();

            if (string.Equals(file.Category, "other", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(ClassifyExtension(file.Extension), "other", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException($"Desteklenmeyen dosya uzantısı: {file.Extension}");
            }

            if (cat == "image" && string.IsNullOrEmpty(op))
            {
                await RunImageJobAsync(job, file, req);
            }
            else if (cat == "video")
            {
                await RunVideoJobAsync(job, file, req);
            }
            else if (cat == "audio")
            {
                await RunAudioJobAsync(job, file, req);
            }
            else
            {
                await RunDocJobAsync(job, file, req);
            }
        }
        catch (OperationCanceledException)
        {
            job.Status = "cancelled";
            TryDeletePartial(job);
        }
        catch (Exception ex)
        {
            if (job.Status != "cancelled")
            {
                job.Status = "failed";
                job.Error = ex.Message;
            }
            TryDeletePartial(job);
        }
        finally
        {
            job.ActiveProcess = null;
            _concurrency.Release();
            job.Completion.TrySetResult(job.Status);
            _store.ScheduleSave(GetAllJobs());
        }
    }

    // -----------------------------------------------------------------------
    // Image Processing
    // -----------------------------------------------------------------------
    private async Task RunImageJobAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req)
    {
        var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(file.OriginalName);
        var fmt = job.TargetFormat.ToLowerInvariant();
        if (fmt == "jpeg") fmt = "jpg";

        string outPath;
        if (fmt == "favicon_pack")
        {
            outPath = job.ExactStem
                ? _tools.GetUniqueOutputPath(stem, "zip", addSuffix: false)
                : _tools.GetUniqueOutputPath($"{stem}_favicon", "zip");
        }
        else
        {
            outPath = _tools.GetUniqueOutputPath(stem, fmt, addSuffix: !job.ExactStem);
        }
        job.PendingOutputPath = outPath;
        ValidateInputAndOutputPaths(file.StoredPath, outPath);

        if (fmt == "jxl")
        {
            await RunImageFfmpegAsync(job, file, req, outPath, "jxl");
            return;
        }

        var wmImgPath = !string.IsNullOrWhiteSpace(req.WatermarkFileId)
            ? GetFile(req.WatermarkFileId)?.StoredPath
            : null;

        job.Progress = 25;
        var res = await _docService.RunWorkerJobAsync(new
        {
            action = "image_process",
            inputs = new[] { file.StoredPath },
            outputPath = outPath,
            format = fmt,
            quality = req.Quality,
            scalePercent = req.ScalePercent,
            maxWidth = req.MaxWidth,
            maxHeight = req.MaxHeight,
            rotate = req.Rotate,
            stripMetadata = req.StripMetadata,
            cropAspect = req.CropAspect,
            targetSizeKb = req.TargetSizeKb,
            watermarkText = req.WatermarkText,
            watermarkImagePath = wmImgPath,
            watermarkPosition = req.WatermarkPosition,
            watermarkOpacity = req.WatermarkOpacity,
            watermarkScale = req.WatermarkScale,
        }, job.Cts.Token, TimeSpan.FromMinutes(10));

        if (res.TryGetProperty("delegateFfmpeg", out var del) && del.ValueKind == JsonValueKind.True)
        {
            await RunImageFfmpegAsync(job, file, req, outPath, fmt);
            return;
        }

        FinalizeEngineResult(job, res, outPath);
    }

    private async Task RunImageFfmpegAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req, string outPath, string fmt)
    {
        if (!_tools.FfmpegAvailable)
            throw new InvalidOperationException("FFmpeg bulunamadı.");

        var args = BuildImageFfmpegArgs(file.StoredPath, req, outPath, fmt);

        if (!string.IsNullOrWhiteSpace(req.WatermarkText) || !string.IsNullOrWhiteSpace(req.WatermarkFileId))
        {
            job.EngineNote = "Filigran bu formatta uygulanmadı";
        }

        await RunFfmpegWithProgressAsync(job, args, outPath, totalDurationSec: 0);
    }

    internal static List<string> BuildImageFfmpegArgs(string inputPath, JobStartRequest req, string outPath, string fmt)
    {
        var args = new List<string> { "-y", "-i", inputPath };
        var vfParts = new List<string>();
        if (req.Rotate == 90) vfParts.Add("transpose=1");
        else if (req.Rotate == 180) vfParts.Add("transpose=2,transpose=2");
        else if (req.Rotate == 270) vfParts.Add("transpose=2");

        if (!string.IsNullOrWhiteSpace(req.CropAspect) && AspectRatios.TryGetValue(req.CropAspect, out var cr))
        {
            vfParts.Add($"crop='min(iw,ih*{cr.A}/{cr.B})':'min(ih,iw*{cr.B}/{cr.A})'");
        }

        if (req.ScalePercent is >= 5 and <= 200 && Math.Abs(req.ScalePercent.Value - 100.0) > 0.05)
        {
            var factor = (req.ScalePercent.Value / 100.0).ToString("0.####", CultureInfo.InvariantCulture);
            vfParts.Add($"scale=trunc(iw*{factor}):trunc(ih*{factor}):flags=lanczos");
        }

        if (req.MaxWidth is > 0 || req.MaxHeight is > 0)
        {
            var mw = req.MaxWidth is > 0 ? req.MaxWidth.Value : 100000;
            var mh = req.MaxHeight is > 0 ? req.MaxHeight.Value : 100000;
            vfParts.Add($"scale='min(iw,{mw})':'min(ih,{mh})':force_original_aspect_ratio=decrease:flags=lanczos");
        }

        if (vfParts.Count > 0)
        {
            args.Add("-vf");
            args.Add(string.Join(",", vfParts));
        }

        if (string.Equals(fmt, "jxl", StringComparison.OrdinalIgnoreCase))
        {
            var dist = Math.Round((100 - Math.Clamp(req.Quality, 1, 100)) * 0.08, 2)
                .ToString("0.##", CultureInfo.InvariantCulture);
            args.AddRange(new[] { "-c:v", "libjxl", "-distance", dist, "-effort", "5" });
        }
        else if (string.Equals(fmt, "avif", StringComparison.OrdinalIgnoreCase))
        {
            var crf = Math.Clamp((int)Math.Round((100 - req.Quality) * 0.63), 1, 63);
            args.AddRange(new[] { "-c:v", "libaom-av1", "-still-picture", "1", "-crf", crf.ToString(CultureInfo.InvariantCulture), "-b:v", "0" });
        }

        if (req.StripMetadata) args.AddRange(new[] { "-map_metadata", "-1" });
        args.Add(outPath);
        return args;
    }

    // -----------------------------------------------------------------------
    // Video Processing
    // -----------------------------------------------------------------------
    private async Task RunVideoJobAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req)
    {
        if (!_tools.FfmpegAvailable)
            throw new InvalidOperationException("FFmpeg bulunamadı.");

        var fmt = job.TargetFormat.ToLowerInvariant();
        var outExt = fmt switch
        {
            "mp4_h264" or "mp4_h265" or "mp4" => "mp4",
            "webm" => "webm",
            "mkv" => "mkv",
            "mov" => "mov",
            "avi" => "avi",
            "gif" => "gif",
            "webp_anim" or "webp" => "webp",
            "thumb_jpg" or "sheet_jpg" => "jpg",
            "frames_zip" => "zip",
            "srt" => "srt",
            _ => "mp4",
        };
        var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(file.OriginalName);
        var outPath = _tools.GetUniqueOutputPath(stem, outExt, addSuffix: !job.ExactStem);
        job.PendingOutputPath = outPath;
        ValidateInputAndOutputPaths(file.StoredPath, outPath);

        if (fmt is "thumb_jpg" or "sheet_jpg" or "frames_zip" or "srt")
        {
            await RunVideoSpecialOutputAsync(job, file, req, outPath, fmt);
            return;
        }

        double? start = req.StartTime is >= 0 ? req.StartTime : null;
        double? end = req.EndTime is > 0 ? req.EndTime : null;
        double speed = Math.Clamp(req.PlaybackSpeed > 0 ? req.PlaybackSpeed : 1.0, 0.25, 4.0);

        double expectedDur = file.Probe?.DurationSec ?? 0;
        if (start != null || end != null)
        {
            var s = start ?? 0;
            var e = end ?? expectedDur;
            if (e > s) expectedDur = e - s;
        }
        if (expectedDur > 0) expectedDur /= speed;

        int? maxH = int.TryParse(req.Resolution, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedH)
            ? parsedH
            : null;
        string scaleExpr = maxH.HasValue
            ? $"scale=-2:'min({maxH.Value},ih)',scale=trunc(iw/2)*2:trunc(ih/2)*2"
            : "scale=trunc(iw/2)*2:trunc(ih/2)*2";
        double? targetFps = double.TryParse(req.Fps, NumberStyles.Any, CultureInfo.InvariantCulture, out var pf) ? pf : null;

        // Pre filters: aspect crop/pad, playback speed
        var pre = new List<string>();
        if (!string.IsNullOrWhiteSpace(req.AspectRatio) && AspectRatios.TryGetValue(req.AspectRatio, out var ar))
        {
            if (string.Equals(req.AspectMode, "pad", StringComparison.OrdinalIgnoreCase))
                pre.Add($"pad='max(iw,ih*{ar.A}/{ar.B})':'max(ih,iw*{ar.B}/{ar.A})':(ow-iw)/2:(oh-ih)/2:black");
            else
                pre.Add($"crop='min(iw,ih*{ar.A}/{ar.B})':'min(ih,iw*{ar.B}/{ar.A})'");
        }
        if (Math.Abs(speed - 1.0) > 0.001)
        {
            pre.Add($"setpts=PTS/{speed.ToString("0.###", CultureInfo.InvariantCulture)}");
        }

        // GIF / Animated WEBP path
        if (fmt is "gif" or "webp_anim" or "webp")
        {
            var wmReq = !string.IsNullOrWhiteSpace(req.WatermarkText) || !string.IsNullOrWhiteSpace(req.WatermarkFileId);
            var subReq = !string.IsNullOrWhiteSpace(req.SubtitleFileId);
            if (wmReq || subReq)
                job.EngineNote = "Filigran/altyazı GIF/WEBP çıktısında uygulanmaz";

            var argsAnim = new List<string> { "-y" };
            AppendTrimInputArgs(argsAnim, file.StoredPath, start, end);
            var prePrefix = pre.Count > 0 ? string.Join(",", pre) + "," : "";

            if (fmt == "gif")
            {
                var gifFps = Math.Clamp(targetFps ?? 12, 5, 30);
                var gifW = maxH switch { 1080 => 960, 720 => 720, 480 => 480, 360 => 360, _ => 540 };
                var filter = $"[0:v]{prePrefix}fps={gifFps.ToString("0.##", CultureInfo.InvariantCulture)},scale='min({gifW},iw)':-1:flags=lanczos,split[s0][s1];[s0]palettegen=max_colors=256:stats_mode=diff[p];[s1][p]paletteuse=dither=bayer:bayer_scale=5";
                argsAnim.AddRange(new[] { "-filter_complex", filter, "-loop", "0", outPath });
            }
            else
            {
                var wFps = Math.Clamp(targetFps ?? 12, 5, 30);
                var wW = maxH switch { 1080 => 960, 720 => 720, 480 => 480, 360 => 360, _ => 640 };
                var q = Math.Clamp(req.Quality, 10, 100);
                argsAnim.AddRange(new[]
                {
                    "-vf", $"{prePrefix}fps={wFps.ToString("0.##", CultureInfo.InvariantCulture)},scale='min({wW},iw)':-1:flags=lanczos",
                    "-c:v", "libwebp", "-lossless", "0", "-compression_level", "4",
                    "-q:v", q.ToString(CultureInfo.InvariantCulture), "-loop", "0", "-an", outPath,
                });
            }
            await RunFfmpegWithProgressAsync(job, argsAnim, outPath, expectedDur);
            return;
        }

        // Post filters: scale, fps, text watermark, subtitles
        var post = new List<string> { scaleExpr };
        if (targetFps.HasValue) post.Add($"fps={targetFps.Value.ToString("0.##", CultureInfo.InvariantCulture)}");

        string? wmTextFilePath = null;
        var wmImgInfo = !string.IsNullOrWhiteSpace(req.WatermarkFileId) ? GetFile(req.WatermarkFileId) : null;
        bool hasImgWm = wmImgInfo != null && File.Exists(wmImgInfo.StoredPath);
        double wmOp = Math.Clamp(req.WatermarkOpacity > 0 ? req.WatermarkOpacity : 0.6, 0.05, 1.0);
        string wmOpStr = wmOp.ToString("0.##", CultureInfo.InvariantCulture);

        try
        {
            if (!hasImgWm && !string.IsNullOrWhiteSpace(req.WatermarkText))
            {
                wmTextFilePath = Path.Combine(_tools.TempUploadsDir, $"wm_{job.JobId}.txt");
                await File.WriteAllTextAsync(wmTextFilePath, req.WatermarkText.Trim(), Utf8NoBom, job.Cts.Token);
                var fontPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "arial.ttf");
                var (dx, dy) = GetDrawtextPosition(req.WatermarkPosition);
                var bgOpStr = (wmOp * 0.4).ToString("0.##", CultureInfo.InvariantCulture);
                post.Add($"drawtext=fontfile='{EscapeFfmpegFilterPath(fontPath)}':textfile='{EscapeFfmpegFilterPath(wmTextFilePath)}':fontcolor=white@{wmOpStr}:fontsize=h/18:box=1:boxcolor=black@{bgOpStr}:boxborderw=8:x={dx}:y={dy}");
            }

            if (!string.IsNullOrWhiteSpace(req.SubtitleFileId))
            {
                var subInfo = GetFile(req.SubtitleFileId);
                if (subInfo != null && File.Exists(subInfo.StoredPath))
                {
                    post.Add($"subtitles='{EscapeFfmpegFilterPath(subInfo.StoredPath)}'");
                }
            }

            var preset = string.IsNullOrWhiteSpace(req.Preset) ? "medium" : req.Preset.ToLowerInvariant();
            if (preset is not ("ultrafast" or "veryfast" or "faster" or "fast" or "medium" or "slow"))
                preset = "medium";
            var crf = Math.Clamp(req.Crf, 16, 42);

            // Calculate target bitrate if TargetSizeMb is set
            int? targetVideoKbps = null;
            if (req.TargetSizeMb is > 0)
            {
                if (expectedDur <= 0)
                    throw new InvalidOperationException("Hedef boyut için video süresi okunamadı.");
                double totalKbit = req.TargetSizeMb.Value * 8388.6 * 0.96;
                int aKbps = req.Mute ? 0 : 128;
                int vKbps = (int)Math.Floor(totalKbit / expectedDur - aKbps);
                if (vKbps < 80)
                {
                    double neededMb = ((80 + aKbps) * expectedDur) / (8388.6 * 0.96);
                    throw new InvalidOperationException($"Hedef boyut bu süre için çok küçük (en az ~{neededMb.ToString("0.0", CultureInfo.InvariantCulture)} MB).");
                }
                targetVideoKbps = vKbps;
            }

            string? hwEnc = null;
            if (fmt is "mp4_h264" or "mp4_h265" or "mp4" or "mkv" or "mov")
            {
                var codec = fmt == "mp4_h265" ? "hevc" : "h264";
                hwEnc = await _hw.ResolveVendorAsync(req.Encoder, codec);
            }

            var (vendor, gpuFailed) = await RunWithGpuFallbackAsync(outPath, hwEnc, enc => RunVideoEncodePassAsync(job, file, req, outPath, outExt, fmt, start, end, speed, expectedDur,
                pre, post, hasImgWm ? wmImgInfo!.StoredPath : null, wmOpStr, preset, crf, targetVideoKbps, enc));
            var targetNote = targetVideoKbps.HasValue
                ? $"Hedef {req.TargetSizeMb!.Value.ToString("0.##", CultureInfo.InvariantCulture)} MB · {targetVideoKbps} kbps"
                : null;
            if (vendor != null)
                job.EngineNote = targetNote != null ? $"{targetNote} · GPU: {vendor}" : $"GPU: {vendor}";
            else if (gpuFailed)
                job.EngineNote = targetNote != null ? $"{targetNote} · GPU başarısız, CPU kullanıldı" : "GPU kodlama başarısız oldu, CPU ile kodlandı";
            else if (targetNote != null)
                job.EngineNote = targetNote;
        }
        finally
        {
            if (wmTextFilePath != null) TryDeleteFile(wmTextFilePath);
            CleanupPassLogs(job.JobId);
        }
    }

    private async Task RunVideoEncodePassAsync(
        MediaJob job,
        UploadedFileInfo file,
        JobStartRequest req,
        string outPath,
        string outExt,
        string fmt,
        double? start,
        double? end,
        double speed,
        double expectedDur,
        List<string> pre,
        List<string> post,
        string? wmImgPath,
        string wmOpStr,
        string preset,
        int crf,
        int? targetVideoKbps,
        string? hwEnc)
    {
        var (firstPass, secondPass) = BuildVideoEncodePassArgs(
            job.JobId, file, req, outPath, outExt, fmt, start, end, speed,
            pre, post, wmImgPath, wmOpStr, preset, crf, targetVideoKbps, hwEnc);

        if (secondPass != null)
        {
            await RunFfmpegWithProgressAsync(job, firstPass, null, expectedDur, progressBase: 0, progressSpan: 50, finalize: false);
            await RunFfmpegWithProgressAsync(job, secondPass, outPath, expectedDur, progressBase: 50, progressSpan: 50, finalize: true);
        }
        else
        {
            await RunFfmpegWithProgressAsync(job, firstPass, outPath, expectedDur);
        }
    }

    internal static (List<string> FirstPass, List<string>? SecondPass) BuildVideoEncodePassArgs(
        string jobId,
        UploadedFileInfo file,
        JobStartRequest req,
        string outPath,
        string outExt,
        string fmt,
        double? start,
        double? end,
        double speed,
        List<string> pre,
        List<string> post,
        string? wmImgPath,
        string wmOpStr,
        string preset,
        int crf,
        int? targetVideoKbps,
        string? hwEnc)
    {
        List<string> BuildBaseArgs()
        {
            var args = new List<string> { "-y" };
            AppendTrimInputArgs(args, file.StoredPath, start, end);
            if (wmImgPath != null)
            {
                args.Add("-i");
                args.Add(wmImgPath);
                int srcW = file.Probe?.Width ?? 1280;
                int srcH = file.Probe?.Height ?? 720;
                int effW = srcW;
                if (!string.IsNullOrWhiteSpace(req.AspectRatio) && AspectRatios.TryGetValue(req.AspectRatio, out var ar))
                {
                    double targetR = ar.A / (double)ar.B;
                    if (string.Equals(req.AspectMode, "pad", StringComparison.OrdinalIgnoreCase))
                        effW = (int)Math.Round(Math.Max(srcW, srcH * targetR));
                    else
                        effW = (int)Math.Round(Math.Min(srcW, srcH * targetR));
                }
                double wmScalePct = Math.Clamp(req.WatermarkScale > 0 ? req.WatermarkScale : 15.0, 3.0, 80.0);
                int wmW = Math.Max(16, (int)Math.Round(effW * wmScalePct / 100.0));
                var ovPos = GetOverlayPosition(req.WatermarkPosition);
                var preStr = pre.Count > 0 ? string.Join(",", pre) : "null";
                var postStr = post.Count > 0 ? string.Join(",", post) : "null";
                var fc = $"[0:v]{preStr}[b];[1:v]scale={wmW}:-1,format=rgba,colorchannelmixer=aa={wmOpStr}[wm];[b][wm]overlay={ovPos}[o];[o]{postStr}[v]";
                args.AddRange(new[] { "-filter_complex", fc, "-map", "[v]" });
                if (!req.Mute) args.AddRange(new[] { "-map", "0:a?" });
            }
            else
            {
                var allVf = new List<string>();
                allVf.AddRange(pre);
                allVf.AddRange(post);
                if (allVf.Count > 0)
                {
                    args.Add("-vf");
                    args.Add(string.Join(",", allVf));
                }
            }
            return args;
        }

        void AppendAudioArgs(List<string> args)
        {
            if (req.Mute)
            {
                args.Add("-an");
                return;
            }
            var atempo = BuildAtempoChain(speed);
            if (atempo.Count > 0)
            {
                args.Add("-af");
                args.Add(string.Join(",", atempo));
            }
            if (string.Equals(fmt, "webm", StringComparison.OrdinalIgnoreCase)) args.AddRange(new[] { "-c:a", "libopus", "-b:a", "128k" });
            else if (string.Equals(fmt, "avi", StringComparison.OrdinalIgnoreCase)) args.AddRange(new[] { "-c:a", "libmp3lame", "-b:a", "128k" });
            else args.AddRange(new[] { "-c:a", "aac", "-b:a", "128k" });
        }

        var fmtNorm = fmt.ToLowerInvariant();
        var extNorm = outExt.ToLowerInvariant();

        // GPU 1-pass
        if (hwEnc != null)
        {
            var args = BuildBaseArgs();
            AppendGpuEncoderArgs(args, hwEnc, crf, targetVideoKbps, fmtNorm == "mp4_h265");
            if (extNorm is "mp4" or "mov") args.AddRange(new[] { "-movflags", "+faststart" });
            AppendAudioArgs(args);
            args.Add(outPath);
            return (args, null);
        }

        // CPU 2-pass for target size
        if (targetVideoKbps.HasValue)
        {
            int v = targetVideoKbps.Value;
            var passLog = $"ffpass_{jobId}";
            var pass1 = BuildBaseArgs();
            var pass2 = BuildBaseArgs();

            if (fmtNorm == "mp4_h265")
            {
                var stats = $"{passLog}.log";
                pass1.AddRange(new[] { "-c:v", "libx265", "-preset", preset, "-b:v", $"{v}k", "-x265-params", $"pass=1:stats={stats}", "-pix_fmt", "yuv420p", "-an", "-f", "null", "NUL" });
                pass2.AddRange(new[] { "-c:v", "libx265", "-preset", preset, "-b:v", $"{v}k", "-x265-params", $"pass=2:stats={stats}", "-pix_fmt", "yuv420p", "-tag:v", "hvc1", "-movflags", "+faststart" });
            }
            else if (fmtNorm == "webm")
            {
                pass1.AddRange(new[] { "-c:v", "libvpx-vp9", "-b:v", $"{v}k", "-pass", "1", "-passlogfile", passLog, "-deadline", "good", "-cpu-used", "2", "-pix_fmt", "yuv420p", "-an", "-f", "null", "NUL" });
                pass2.AddRange(new[] { "-c:v", "libvpx-vp9", "-b:v", $"{v}k", "-pass", "2", "-passlogfile", passLog, "-deadline", "good", "-cpu-used", "2", "-pix_fmt", "yuv420p" });
            }
            else if (fmtNorm == "avi")
            {
                pass1.AddRange(new[] { "-c:v", "mpeg4", "-b:v", $"{v}k", "-pass", "1", "-passlogfile", passLog, "-pix_fmt", "yuv420p", "-an", "-f", "null", "NUL" });
                pass2.AddRange(new[] { "-c:v", "mpeg4", "-b:v", $"{v}k", "-pass", "2", "-passlogfile", passLog, "-pix_fmt", "yuv420p", "-avoid_negative_ts", "disabled" });
            }
            else
            {
                pass1.AddRange(new[] { "-c:v", "libx264", "-preset", preset, "-b:v", $"{v}k", "-pass", "1", "-passlogfile", passLog, "-pix_fmt", "yuv420p", "-an", "-f", "null", "NUL" });
                pass2.AddRange(new[] { "-c:v", "libx264", "-preset", preset, "-b:v", $"{v}k", "-pass", "2", "-passlogfile", passLog, "-pix_fmt", "yuv420p" });
                if (extNorm is "mp4" or "mov") pass2.AddRange(new[] { "-movflags", "+faststart" });
            }

            AppendAudioArgs(pass2);
            pass2.Add(outPath);
            return (pass1, pass2);
        }

        // Standard CPU 1-pass CRF
        var single = BuildBaseArgs();
        if (fmtNorm == "mp4_h265")
        {
            single.AddRange(new[] { "-c:v", "libx265", "-preset", preset, "-crf", crf.ToString(CultureInfo.InvariantCulture), "-pix_fmt", "yuv420p", "-tag:v", "hvc1", "-movflags", "+faststart" });
        }
        else if (fmtNorm == "webm")
        {
            single.AddRange(new[] { "-c:v", "libvpx-vp9", "-crf", Math.Clamp(crf + 4, 18, 46).ToString(CultureInfo.InvariantCulture), "-b:v", "0", "-deadline", "good", "-cpu-used", "2", "-pix_fmt", "yuv420p" });
        }
        else if (fmtNorm == "avi")
        {
            var qscale = Math.Clamp((int)Math.Round((crf - 12) * 0.5), 2, 18);
            single.AddRange(new[] { "-c:v", "mpeg4", "-q:v", qscale.ToString(CultureInfo.InvariantCulture), "-pix_fmt", "yuv420p", "-avoid_negative_ts", "disabled" });
        }
        else
        {
            single.AddRange(new[] { "-c:v", "libx264", "-preset", preset, "-crf", crf.ToString(CultureInfo.InvariantCulture), "-pix_fmt", "yuv420p" });
            if (extNorm is "mp4" or "mov") single.AddRange(new[] { "-movflags", "+faststart" });
        }
        AppendAudioArgs(single);
        single.Add(outPath);
        return (single, null);
    }

    private async Task RunVideoSpecialOutputAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req, string outPath, string fmt)
    {
        double dur = file.Probe?.DurationSec ?? 0;

        if (fmt == "thumb_jpg")
        {
            double t = req.FrameTime is >= 0 ? req.FrameTime.Value : (dur > 0 ? dur / 2.0 : 0);
            var args = new List<string>
            {
                "-y", "-ss", t.ToString("0.###", CultureInfo.InvariantCulture),
                "-i", file.StoredPath,
                "-frames:v", "1", "-q:v", "2",
            };
            if (int.TryParse(req.Resolution, NumberStyles.Integer, CultureInfo.InvariantCulture, out var maxH))
            {
                args.AddRange(new[] { "-vf", $"scale=-2:'min({maxH},ih)'" });
            }
            args.Add(outPath);
            await RunFfmpegWithProgressAsync(job, args, outPath, totalDurationSec: 0);
            return;
        }

        if (fmt == "sheet_jpg")
        {
            double fpsVal = dur > 0 ? 16.0 / dur : 0.1;
            var args = new List<string>
            {
                "-y", "-i", file.StoredPath,
                "-vf", $"fps={fpsVal.ToString("0.######", CultureInfo.InvariantCulture)},scale=480:-2,tile=4x4:padding=4:margin=4",
                "-frames:v", "1", "-q:v", "3",
                outPath,
            };
            await RunFfmpegWithProgressAsync(job, args, outPath, totalDurationSec: dur);
            return;
        }

        if (fmt == "frames_zip")
        {
            double reqInterval = req.FrameInterval > 0 ? req.FrameInterval : 1.0;
            double interval = dur > 0 ? Math.Max(reqInterval, dur / 300.0) : reqInterval;
            double fpsVal = 1.0 / interval;
            var framesDir = Path.Combine(_tools.TempUploadsDir, $"frames_{job.JobId}");
            Directory.CreateDirectory(framesDir);
            try
            {
                var pattern = Path.Combine(framesDir, "kare_%04d.jpg");
                var args = new List<string>
                {
                    "-y", "-i", file.StoredPath,
                    "-vf", $"fps={fpsVal.ToString("0.######", CultureInfo.InvariantCulture)}",
                    "-q:v", "3",
                    pattern,
                };
                await RunFfmpegWithProgressAsync(job, args, null, totalDurationSec: dur, progressBase: 0, progressSpan: 85, finalize: false);

                var files = Directory.GetFiles(framesDir, "*.jpg").OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList();
                if (files.Count == 0)
                    throw new InvalidOperationException("Videodan kare çıkarılamadı.");

                using (var fs = File.Create(outPath))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    foreach (var f in files)
                        zip.CreateEntryFromFile(f, Path.GetFileName(f), CompressionLevel.NoCompression);
                }

                job.EngineNote = $"{files.Count} kare çıkarıldı";
                CompleteJob(job, outPath);
            }
            finally
            {
                try { if (Directory.Exists(framesDir)) Directory.Delete(framesDir, recursive: true); } catch { }
            }
            return;
        }

        if (fmt == "srt")
        {
            var args = new List<string> { "-y", "-i", file.StoredPath, "-map", "0:s:0", "-c:s", "srt", outPath };
            try
            {
                await RunFfmpegWithProgressAsync(job, args, outPath, totalDurationSec: dur);
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch
            {
                throw new InvalidOperationException("Videoda metin tabanlı altyazı akışı bulunamadı.");
            }
        }
    }

    private async Task RunVideoConcatAsync(MediaJob job, List<UploadedFileInfo> files, JobStartRequest req)
    {
        if (!_tools.FfmpegAvailable)
            throw new InvalidOperationException("FFmpeg bulunamadı.");
        if (files.Count < 2)
            throw new InvalidOperationException("Birleştirmek için en az 2 video klip gerekli.");

        foreach (var f in files)
        {
            if (f.Probe == null || f.Probe.DurationSec is not > 0 || f.Probe.Width is not > 0 || f.Probe.Height is not > 0)
                throw new InvalidOperationException($"Klip bilgisi okunamadı: {f.OriginalName}");
        }

        int targetW = (files[0].Probe!.Width!.Value / 2) * 2;
        int targetH = (files[0].Probe!.Height!.Value / 2) * 2;
        if (targetW < 2) targetW = 1280;
        if (targetH < 2) targetH = 720;

        var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(files[0].OriginalName);
        var outPath = job.ExactStem
            ? _tools.GetUniqueOutputPath(stem, "mp4", addSuffix: false)
            : _tools.GetUniqueOutputPath($"{stem}_birlestirilmis", "mp4");
        job.PendingOutputPath = outPath;

        var args = new List<string> { "-y" };
        var fcParts = new List<string>();
        var concatInputs = new StringBuilder();
        double totalDur = 0;

        int nextInputIdx = files.Count;
        var extraNullInputs = new List<(int InputIdx, double Dur)>();

        for (int i = 0; i < files.Count; i++)
        {
            var f = files[i];
            ValidateInputAndOutputPaths(f.StoredPath, outPath);
            args.Add("-i");
            args.Add(f.StoredPath);
            totalDur += f.Probe!.DurationSec!.Value;

            fcParts.Add($"[{i}:v]scale={targetW}:{targetH}:force_original_aspect_ratio=decrease,pad={targetW}:{targetH}:(ow-iw)/2:(oh-ih)/2,setsar=1,fps=30,format=yuv420p[v{i}]");
            if (!req.Mute)
            {
                if (f.Probe.HasAudio)
                {
                    fcParts.Add($"[{i}:a]aresample=48000,aformat=sample_fmts=fltp:channel_layouts=stereo[a{i}]");
                }
                else
                {
                    int nullIdx = nextInputIdx++;
                    extraNullInputs.Add((nullIdx, f.Probe.DurationSec.Value));
                    fcParts.Add($"[{nullIdx}:a]aresample=48000,aformat=sample_fmts=fltp:channel_layouts=stereo[a{i}]");
                }
                concatInputs.Append($"[v{i}][a{i}]");
            }
            else
            {
                concatInputs.Append($"[v{i}]");
            }
        }

        foreach (var (_, dur) in extraNullInputs)
        {
            args.AddRange(new[] { "-f", "lavfi", "-t", dur.ToString("0.###", CultureInfo.InvariantCulture), "-i", "anullsrc=r=48000:cl=stereo" });
        }

        if (req.Mute)
            fcParts.Add($"{concatInputs}concat=n={files.Count}:v=1:a=0[v]");
        else
            fcParts.Add($"{concatInputs}concat=n={files.Count}:v=1:a=1[v][a]");

        args.AddRange(new[] { "-filter_complex", string.Join(";", fcParts), "-map", "[v]" });
        if (!req.Mute) args.AddRange(new[] { "-map", "[a]" });

        var preset = string.IsNullOrWhiteSpace(req.Preset) ? "medium" : req.Preset.ToLowerInvariant();
        if (preset is not ("ultrafast" or "veryfast" or "faster" or "fast" or "medium" or "slow"))
            preset = "medium";
        var crf = Math.Clamp(req.Crf, 16, 42);
        var hwEnc = await _hw.ResolveVendorAsync(req.Encoder, "h264");

        var (vendor, gpuFailed) = await RunWithGpuFallbackAsync(outPath, hwEnc, enc =>
        {
            var a = new List<string>(args);
            if (enc != null)
            {
                AppendGpuEncoderArgs(a, enc, crf, null, isHevc: false);
                a.AddRange(new[] { "-movflags", "+faststart" });
            }
            else
            {
                a.AddRange(new[] { "-c:v", "libx264", "-preset", preset, "-crf", crf.ToString(CultureInfo.InvariantCulture), "-pix_fmt", "yuv420p", "-movflags", "+faststart" });
            }
            if (req.Mute) a.Add("-an");
            else a.AddRange(new[] { "-c:a", "aac", "-b:a", "128k" });
            a.Add(outPath);
            return RunFfmpegWithProgressAsync(job, a, outPath, totalDur);
        });
        if (vendor != null) job.EngineNote = $"GPU: {vendor}";
        else if (gpuFailed) job.EngineNote = "GPU kodlama başarısız oldu, CPU ile kodlandı";
    }

    // -----------------------------------------------------------------------
    // Audio Processing
    // -----------------------------------------------------------------------
    private async Task RunAudioJobAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req)
    {
        if (!_tools.FfmpegAvailable)
            throw new InvalidOperationException("FFmpeg bulunamadı.");

        var outExt = NormalizeAudioExt(job.TargetFormat);
        var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(file.OriginalName);
        var outPath = _tools.GetUniqueOutputPath(stem, outExt, addSuffix: !job.ExactStem);
        job.PendingOutputPath = outPath;
        ValidateInputAndOutputPaths(file.StoredPath, outPath);

        var args = BuildAudioFfmpegArgs(file.StoredPath, file.Probe?.DurationSec, req, outExt, outPath, out var progressDur, out var note);
        if (note != null) job.EngineNote = note;
        await RunFfmpegWithProgressAsync(job, args, outPath, progressDur);
    }

    internal static List<string> BuildAudioFfmpegArgs(
        string inputPath,
        double? probeDurationSec,
        JobStartRequest req,
        string outExt,
        string outPath,
        out double progressDurationSec,
        out string? engineNote)
    {
        engineNote = null;
        var args = new List<string> { "-y" };
        double? start = req.StartTime is >= 0 ? req.StartTime : null;
        double? end = req.EndTime is > 0 ? req.EndTime : null;
        AppendTrimInputArgs(args, inputPath, start, end);

        double expectedDur = probeDurationSec ?? 0;
        if (start != null || end != null)
        {
            var s = start ?? 0;
            var e = end ?? expectedDur;
            if (e > s) expectedDur = e - s;
        }
        double speed = Math.Clamp(req.PlaybackSpeed > 0 ? req.PlaybackSpeed : 1.0, 0.25, 4.0);

        args.Add("-vn");

        var af = new List<string>();
        bool didTrimSilence = false;
        if (req.TrimSilence)
        {
            if (expectedDur > 1800)
            {
                engineNote = "Sessizlik kırpma 30 dk üzeri dosyalarda atlandı";
            }
            else
            {
                af.Add("silenceremove=start_periods=1:start_threshold=-50dB,areverse,silenceremove=start_periods=1:start_threshold=-50dB,areverse");
                didTrimSilence = true;
            }
        }

        af.AddRange(BuildAtempoChain(speed));

        double vol = Math.Clamp(req.VolumeDb, -20.0, 20.0);
        if (Math.Abs(vol) > 0.01)
            af.Add($"volume={vol.ToString("0.##", CultureInfo.InvariantCulture)}dB");

        if (req.NormalizeAudio)
            af.Add("loudnorm");

        if (req.FadeIn > 0)
            af.Add($"afade=t=in:st=0:d={req.FadeIn.ToString("0.###", CultureInfo.InvariantCulture)}");

        if (req.FadeOut > 0)
        {
            if (didTrimSilence)
            {
                af.Add($"areverse,afade=t=in:st=0:d={req.FadeOut.ToString("0.###", CultureInfo.InvariantCulture)},areverse");
            }
            else if (expectedDur > 0)
            {
                double effDur = expectedDur / speed;
                double st = Math.Max(0, effDur - req.FadeOut);
                af.Add($"afade=t=out:st={st.ToString("0.###", CultureInfo.InvariantCulture)}:d={req.FadeOut.ToString("0.###", CultureInfo.InvariantCulture)}");
            }
        }

        if (af.Count > 0)
        {
            args.Add("-af");
            args.Add(string.Join(",", af));
        }

        if (req.AudioChannels is "1" or "2") args.AddRange(new[] { "-ac", req.AudioChannels });
        if (req.SampleRate is > 0) args.AddRange(new[] { "-ar", req.SampleRate.Value.ToString(CultureInfo.InvariantCulture) });

        AppendAudioCodecArgs(args, outExt, req.AudioBitrate);
        args.Add(outPath);

        progressDurationSec = expectedDur > 0 ? expectedDur / speed : 0;
        return args;
    }

    private async Task RunAudioConcatAsync(MediaJob job, List<UploadedFileInfo> files, JobStartRequest req)
    {
        if (!_tools.FfmpegAvailable)
            throw new InvalidOperationException("FFmpeg bulunamadı.");
        if (files.Count < 2)
            throw new InvalidOperationException("Birleştirmek için en az 2 ses dosyası gerekli.");

        var outExt = NormalizeAudioExt(job.TargetFormat);
        var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(files[0].OriginalName);
        var outPath = job.ExactStem
            ? _tools.GetUniqueOutputPath(stem, outExt, addSuffix: false)
            : _tools.GetUniqueOutputPath($"{stem}_birlestirilmis", outExt);
        job.PendingOutputPath = outPath;

        var args = new List<string> { "-y" };
        var fcParts = new List<string>();
        var concatInputs = new StringBuilder();
        double totalDur = 0;

        for (int i = 0; i < files.Count; i++)
        {
            var f = files[i];
            ValidateInputAndOutputPaths(f.StoredPath, outPath);
            args.Add("-i");
            args.Add(f.StoredPath);
            totalDur += f.Probe?.DurationSec ?? 0;
            fcParts.Add($"[{i}:a]aresample=48000,aformat=sample_fmts=fltp:channel_layouts=stereo[a{i}]");
            concatInputs.Append($"[a{i}]");
        }
        fcParts.Add($"{concatInputs}concat=n={files.Count}:v=0:a=1[a]");

        args.AddRange(new[] { "-filter_complex", string.Join(";", fcParts), "-map", "[a]" });
        if (req.AudioChannels is "1" or "2") args.AddRange(new[] { "-ac", req.AudioChannels });
        if (req.SampleRate is > 0) args.AddRange(new[] { "-ar", req.SampleRate.Value.ToString(CultureInfo.InvariantCulture) });

        AppendAudioCodecArgs(args, outExt, req.AudioBitrate);
        args.Add(outPath);
        await RunFfmpegWithProgressAsync(job, args, outPath, totalDur);
    }

    // -----------------------------------------------------------------------
    // Document Processing
    // -----------------------------------------------------------------------
    private async Task RunDocJobAsync(MediaJob job, UploadedFileInfo file, JobStartRequest req)
    {
        var stem = job.OutputStem ?? Path.GetFileNameWithoutExtension(file.OriginalName);
        var op = (req.Operation ?? "").ToLowerInvariant();
        var fmt = job.TargetFormat.ToLowerInvariant();

        string outExt = fmt;
        if (!job.ExactStem)
        {
            switch (op)
            {
                case "pdf_compress": outExt = "pdf"; stem += "_sikistirilmis"; break;
                case "pdf_split": outExt = req.SplitIndividual ? "zip" : "pdf"; stem += "_ayrilmis"; break;
                case "pdf_to_images": outExt = "zip"; stem += "_sayfalar"; break;
                case "pdf_protect": outExt = "pdf"; stem += "_sifreli"; break;
                case "pdf_unlock": outExt = "pdf"; stem += "_sifresiz"; break;
                case "pdf_stamp": outExt = "pdf"; stem += "_damgali"; break;
                case "pdf_ocr": outExt = "pdf"; stem += "_ocr"; break;
                case "pdf_metadata": outExt = "pdf"; stem += "_meta"; break;
                case "pdf_extract_images": outExt = "zip"; stem += "_gorseller"; break;
            }
        }
        else
        {
            if (op is "pdf_compress" or "pdf_protect" or "pdf_unlock" or "pdf_stamp" or "pdf_ocr" or "pdf_metadata")
                outExt = "pdf";
            else if (op is "pdf_extract_images" or "pdf_to_images")
                outExt = "zip";
            else if (op == "pdf_split")
                outExt = req.SplitIndividual ? "zip" : "pdf";
        }

        var outPath = _tools.GetUniqueOutputPath(stem, outExt, addSuffix: !job.ExactStem);
        job.PendingOutputPath = outPath;
        ValidateInputAndOutputPaths(file.StoredPath, outPath);
        job.Progress = 25;

        var payload = new
        {
            action = "doc_convert",
            operation = op,
            inputs = new[] { file.StoredPath },
            outputPath = outPath,
            targetFormat = fmt,
            compressMode = req.CompressMode,
            pageRange = req.PageRange,
            splitIndividual = req.SplitIndividual,
            dpi = req.Dpi,
            password = req.Password,
            ownerPassword = req.OwnerPassword,
            numberPages = req.NumberPages,
            numberFormat = req.NumberFormat,
            numberPosition = req.NumberPosition,
            numberStart = req.NumberStart,
            headerText = req.HeaderText,
            footerText = req.FooterText,
            watermarkText = req.WatermarkText,
            watermarkOpacity = req.WatermarkOpacity,
            metaTitle = req.MetaTitle,
            metaAuthor = req.MetaAuthor,
            metaSubject = req.MetaSubject,
            metaKeywords = req.MetaKeywords,
            clearMetadata = req.ClearMetadata,
            ocrLanguage = req.OcrLanguage,
        };

        var res = CanUseWarmWorker(op, file.Extension, fmt)
            ? await _docService.RunWorkerJobAsync(payload, job.Cts.Token, TimeSpan.FromMinutes(10))
            : await _docService.RunEngineAsync(payload, job.Cts.Token, p => job.ActiveProcess = p);

        FinalizeEngineResult(job, res, outPath);
    }

    // shortcut: allowlist mirrors office_engine COM/OCR/heavy routing (Word/Excel/PowerPoint COM, pdf2docx, OCR, compress, LaTeX); keep in sync if Python routing changes.
    private static readonly HashSet<string> WarmDocOps = new(StringComparer.OrdinalIgnoreCase)
    {
        "pdf_split", "pdf_protect", "pdf_unlock", "pdf_stamp", "pdf_metadata", "pdf_extract_images", "pdf_to_images",
    };
    private static readonly HashSet<string> WarmOfficeSrc = new(StringComparer.OrdinalIgnoreCase)
    {
        "docx", "docm", "dotx", "dotm", "rtf", "odt", "xlsx", "xlsm", "xltx", "xltm", "ods",
        "pptx", "pptm", "ppsx", "ppsm", "potx", "potm", "odp",
    };
    private static readonly HashSet<string> WarmPlainSrc = new(StringComparer.OrdinalIgnoreCase)
    {
        "md", "markdown", "txt", "html", "htm", "csv", "tsv", "json", "xml",
    };

    internal static bool CanUseWarmWorker(string? op, string srcExt, string targetFmt)
    {
        var src = (srcExt ?? "").TrimStart('.').ToLowerInvariant();
        var dst = (targetFmt ?? "").ToLowerInvariant();
        if (!string.IsNullOrEmpty(op)) return WarmDocOps.Contains(op);
        if (dst is "doc" or "ppt") return false;
        if (WarmPlainSrc.Contains(src)) return true;
        if (WarmOfficeSrc.Contains(src)) return dst is not ("pdf" or "png" or "jpg" or "jpeg");
        if (src == "pdf") return dst != "docx";
        return false;
    }

    // Single place for GPU->CPU fallback: cancellation and timeouts propagate; any other GPU failure deletes partial output and re-encodes on CPU.
    internal static async Task<(string? Vendor, bool GpuFailed)> RunWithGpuFallbackAsync(string outPath, string? hwEnc, Func<string?, Task> encode)
    {
        if (hwEnc == null)
        {
            await encode(null);
            return (null, false);
        }
        try
        {
            await encode(hwEnc);
            return (hwEnc.Contains("nvenc") ? "NVENC" : hwEnc.Contains("qsv") ? "QSV" : "AMF", false);
        }
        catch (OperationCanceledException) { throw; }
        catch (TimeoutException) { throw; }
        catch
        {
            TryDeleteFile(outPath);
        }
        await encode(null);
        return (null, true);
    }

    // -----------------------------------------------------------------------
    // FFmpeg Runner & Helpers
    // -----------------------------------------------------------------------
    private async Task RunFfmpegWithProgressAsync(
        MediaJob job,
        List<string> args,
        string? outPath,
        double totalDurationSec,
        double progressBase = 0,
        double progressSpan = 100,
        bool finalize = true)
    {
        var fullArgs = new List<string> { "-nostdin", "-progress", "pipe:1", "-nostats", "-hide_banner" };
        fullArgs.AddRange(args);

        var psi = new ProcessStartInfo
        {
            FileName = _tools.FfmpegPath!,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = _tools.TempUploadsDir,
        };
        foreach (var a in fullArgs)
            psi.ArgumentList.Add(a);

        using var proc = Process.Start(psi)
            ?? throw new InvalidOperationException("FFmpeg başlatılamadı.");

        job.ActiveProcess = proc;

        using var timeoutCts = new CancellationTokenSource(FfmpegTimeout);
        using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(job.Cts.Token, timeoutCts.Token);

        var stderrTask = proc.StandardError.ReadToEndAsync();
        try
        {
            while (await proc.StandardOutput.ReadLineAsync(linkedCts.Token) is { } line)
            {
                linkedCts.Token.ThrowIfCancellationRequested();

                if (line.StartsWith("out_time_us=", StringComparison.Ordinal) && totalDurationSec > 0)
                {
                    var rawUs = line["out_time_us=".Length..].Trim();
                    if (long.TryParse(rawUs, NumberStyles.Integer, CultureInfo.InvariantCulture, out var us))
                    {
                        var currentSec = us / 1_000_000.0;
                        var pct = Math.Clamp(currentSec / totalDurationSec * 100.0, 1.0, 99.0);
                        job.Progress = Math.Round(progressBase + pct * progressSpan / 100.0, 1);
                    }
                }
                else if (line.StartsWith("speed=", StringComparison.Ordinal))
                {
                    job.Speed = line["speed=".Length..].Trim();
                }
                else if (line == "progress=end")
                {
                    job.Progress = Math.Round(progressBase + 99.0 * progressSpan / 100.0, 1);
                }
            }

            await proc.WaitForExitAsync(linkedCts.Token);
        }
        catch (OperationCanceledException)
        {
            try
            {
                if (!proc.HasExited)
                    proc.Kill(entireProcessTree: true);
            }
            catch { }
            if (outPath != null) TryDeleteFile(outPath);
            if (timeoutCts.IsCancellationRequested && !job.Cts.IsCancellationRequested)
                throw new TimeoutException($"FFmpeg işlemi zaman aşımına uğradı ({Math.Max(1, (int)Math.Ceiling(FfmpegTimeout.TotalSeconds))} sn).");
            throw;
        }
        finally
        {
            job.ActiveProcess = null;
        }

        var stderr = await stderrTask;

        if (proc.ExitCode != 0 || (finalize && outPath != null && !File.Exists(outPath)))
        {
            var tail = stderr.Length > 500 ? stderr[^500..] : stderr;
            throw new InvalidOperationException($"FFmpeg hata verdi (kod {proc.ExitCode}): {tail}");
        }

        if (finalize && outPath != null)
        {
            CompleteJob(job, outPath);
        }
    }

    private static void CompleteJob(MediaJob job, string outPath)
    {
        var fi = new FileInfo(outPath);
        job.Progress = 100;
        job.OutputPath = outPath;
        job.OutputFileName = fi.Name;
        job.OutputSize = fi.Exists ? fi.Length : 0;
        job.Status = "completed";
        job.CompletedAt = DateTime.UtcNow;
    }

    private void FinalizeEngineResult(MediaJob job, JsonElement res, string fallbackOutPath)
    {
        var ok = res.TryGetProperty("ok", out var okEl) && okEl.ValueKind == JsonValueKind.True;
        if (!ok)
        {
            var err = res.TryGetProperty("error", out var errEl) ? errEl.GetString() : "Bilinmeyen motor hatası.";
            job.Status = "failed";
            job.Error = err;
            TryDeletePartial(job);
            return;
        }

        var outPath = res.TryGetProperty("outputPath", out var opEl) ? opEl.GetString() ?? fallbackOutPath : fallbackOutPath;
        var fi = new FileInfo(outPath);
        job.Progress = 100;
        job.OutputPath = outPath;
        job.OutputFileName = fi.Name;
        job.OutputSize = fi.Exists ? fi.Length : 0;
        var actualExt = Path.GetExtension(outPath).TrimStart('.').ToLowerInvariant();
        if (!string.IsNullOrEmpty(actualExt))
            job.TargetFormat = actualExt;
        if (res.TryGetProperty("engine", out var engEl) && engEl.ValueKind == JsonValueKind.String)
            job.EngineNote = engEl.GetString();
        job.Status = "completed";
        job.CompletedAt = DateTime.UtcNow;
    }

    private void TryDeletePartial(MediaJob job)
    {
        if (job.Status == "completed" || string.IsNullOrEmpty(job.PendingOutputPath))
            return;
        try
        {
            if (File.Exists(job.PendingOutputPath) && _tools.IsPathInsideOutputs(job.PendingOutputPath))
                File.Delete(job.PendingOutputPath);
        }
        catch { }
    }

    private void CleanupPassLogs(string jobId)
    {
        try
        {
            foreach (var f in Directory.GetFiles(_tools.TempUploadsDir, $"ffpass_{jobId}*"))
                TryDeleteFile(f);
        }
        catch { }
    }

    private static void TryDeleteFile(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { }
    }

    internal static void AppendTrimInputArgs(List<string> args, string inputPath, double? start, double? end)
    {
        if (start is > 0)
        {
            args.Add("-ss");
            args.Add(start.Value.ToString("0.###", CultureInfo.InvariantCulture));
        }
        args.Add("-i");
        args.Add(inputPath);
        if (end != null && (start == null || end > start))
        {
            args.Add("-t");
            args.Add((end.Value - (start ?? 0)).ToString("0.###", CultureInfo.InvariantCulture));
        }
    }

    internal static List<string> BuildAtempoChain(double speed)
    {
        var chain = new List<string>();
        double s = Math.Clamp(speed, 0.25, 4.0);
        if (Math.Abs(s - 1.0) <= 0.001) return chain;
        while (s > 2.0)
        {
            chain.Add("atempo=2");
            s /= 2.0;
        }
        while (s < 0.5)
        {
            chain.Add("atempo=0.5");
            s /= 0.5;
        }
        if (Math.Abs(s - 1.0) > 0.001)
            chain.Add($"atempo={s.ToString("0.###", CultureInfo.InvariantCulture)}");
        return chain;
    }

    internal static void AppendGpuEncoderArgs(List<string> args, string hwEnc, int crf, int? targetVideoKbps, bool isHevc)
    {
        if (hwEnc.Contains("nvenc", StringComparison.OrdinalIgnoreCase))
        {
            args.AddRange(new[] { "-c:v", hwEnc, "-preset", "p5", "-rc", "vbr" });
            if (targetVideoKbps.HasValue)
            {
                int v = targetVideoKbps.Value;
                args.AddRange(new[] { "-b:v", $"{v}k", "-maxrate", $"{(int)(v * 1.5)}k", "-bufsize", $"{v * 2}k" });
            }
            else
            {
                args.AddRange(new[] { "-cq", crf.ToString(CultureInfo.InvariantCulture), "-b:v", "0" });
            }
            args.AddRange(new[] { "-pix_fmt", "yuv420p" });
        }
        else if (hwEnc.Contains("qsv", StringComparison.OrdinalIgnoreCase))
        {
            args.AddRange(new[] { "-c:v", hwEnc, "-preset", "medium" });
            if (targetVideoKbps.HasValue)
            {
                int v = targetVideoKbps.Value;
                args.AddRange(new[] { "-b:v", $"{v}k", "-maxrate", $"{(int)(v * 1.5)}k", "-bufsize", $"{v * 2}k" });
            }
            else
            {
                args.AddRange(new[] { "-global_quality", crf.ToString(CultureInfo.InvariantCulture) });
            }
            args.AddRange(new[] { "-pix_fmt", "nv12" });
        }
        else
        {
            // AMF
            args.AddRange(new[] { "-c:v", hwEnc, "-quality", "balanced" });
            if (targetVideoKbps.HasValue)
            {
                int v = targetVideoKbps.Value;
                args.AddRange(new[] { "-rc", "vbr_peak", "-b:v", $"{v}k", "-maxrate", $"{(int)(v * 1.5)}k", "-bufsize", $"{v * 2}k" });
            }
            else
            {
                args.AddRange(new[] { "-rc", "cqp", "-qp_i", crf.ToString(CultureInfo.InvariantCulture), "-qp_p", crf.ToString(CultureInfo.InvariantCulture) });
            }
            args.AddRange(new[] { "-pix_fmt", "nv12" });
        }

        if (isHevc)
            args.AddRange(new[] { "-tag:v", "hvc1" });
    }

    internal static string NormalizeAudioExt(string fmt)
    {
        var f = (fmt ?? "mp3").ToLowerInvariant();
        if (f == "aac") f = "m4a";
        return f switch
        {
            "mp3" => "mp3",
            "m4a" => "m4a",
            "opus" => "opus",
            "ogg" => "ogg",
            "flac" => "flac",
            "wav" => "wav",
            _ => "mp3",
        };
    }

    internal static void AppendAudioCodecArgs(List<string> args, string outExt, string? bitrate)
    {
        var br = string.IsNullOrWhiteSpace(bitrate) ? "128k" : bitrate;
        switch (outExt)
        {
            case "mp3":
                args.AddRange(new[] { "-c:a", "libmp3lame", "-b:a", br });
                break;
            case "m4a":
                args.AddRange(new[] { "-c:a", "aac", "-b:a", br, "-movflags", "+faststart" });
                break;
            case "opus":
                args.AddRange(new[] { "-c:a", "libopus", "-b:a", br });
                break;
            case "ogg":
                args.AddRange(new[] { "-c:a", "libvorbis", "-b:a", br });
                break;
            case "flac":
                args.AddRange(new[] { "-c:a", "flac" });
                break;
            case "wav":
                args.AddRange(new[] { "-c:a", "pcm_s16le" });
                break;
        }
    }

    internal static string EscapeFfmpegFilterPath(string path) =>
        path.Replace("\\", "/").Replace(":", "\\:").Replace("'", "\\'");

    private static (string X, string Y) GetDrawtextPosition(string? pos) => (pos ?? "br").ToLowerInvariant() switch
    {
        "bl" => ("24", "h-th-24"),
        "tr" => ("w-tw-24", "24"),
        "tl" => ("24", "24"),
        "center" => ("(w-tw)/2", "(h-th)/2"),
        _ => ("w-tw-24", "h-th-24"),
    };

    private static string GetOverlayPosition(string? pos) => (pos ?? "br").ToLowerInvariant() switch
    {
        "bl" => "16:H-h-16",
        "tr" => "W-w-16:16",
        "tl" => "16:16",
        "center" => "(W-w)/2:(H-h)/2",
        _ => "W-w-16:H-h-16",
    };
}
