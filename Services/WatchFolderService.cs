using System.Collections.Concurrent;
using System.Text;
using System.Text.Json;
using System.Threading.Channels;

namespace MedyaStudyosu.Services;

public sealed class WatchConfig
{
    public bool Enabled { get; set; }
    public JobStartRequest? Request { get; set; }
}

public sealed class WatchFolderService : BackgroundService
{
    private readonly ToolLocator _tools;
    private readonly MediaJobService _jobs;
    private readonly string _configPath;
    private readonly object _lock = new();
    private FileSystemWatcher? _watcher;
    private readonly Channel<string> _queue = Channel.CreateUnbounded<string>();
    private readonly ConcurrentDictionary<string, byte> _inFlight = new(StringComparer.OrdinalIgnoreCase);
    private readonly ConcurrentDictionary<string, byte> _failedFingerprints = new(StringComparer.OrdinalIgnoreCase);
    private readonly SemaphoreSlim _watchConcurrency = new(3, 3);
    private WatchConfig _config = new();
    private static readonly UTF8Encoding Utf8NoBom = new(false);
    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = true,
    };

    private static readonly HashSet<string> MultiOps = new(StringComparer.OrdinalIgnoreCase)
    {
        "pdf_merge", "images_to_pdf", "images_to_pptx", "video_concat", "audio_concat",
    };

    private static readonly HashSet<string> TempExts = new(StringComparer.OrdinalIgnoreCase)
    {
        ".tmp", ".crdownload", ".part",
    };

    public WatchFolderService(ToolLocator tools, MediaJobService jobs)
    {
        _tools = tools;
        _jobs = jobs;
        _configPath = Path.Combine(tools.DataDir, "watch.json");
        LoadConfig();
    }

    public bool IsEnabled
    {
        get { lock (_lock) return _config.Enabled; }
    }

    public object GetStatus()
    {
        lock (_lock)
        {
            return new
            {
                ok = true,
                enabled = _config.Enabled,
                folder = _tools.WatchDir,
                processedFolder = _tools.WatchProcessedDir,
                request = _config.Request,
            };
        }
    }

    public (bool ok, string? error) Apply(WatchConfig incoming)
    {
        if (incoming.Enabled)
        {
            if (incoming.Request == null)
                return (false, "İzlenen klasör için işlem ayarları gerekli.");

            var op = (incoming.Request.Operation ?? "").Trim();
            if (MultiOps.Contains(op))
                return (false, "Birleştirme işlemleri izlenen klasörde kullanılamaz.");
        }

        lock (_lock)
        {
            _config = new WatchConfig
            {
                Enabled = incoming.Enabled,
                Request = incoming.Request != null ? CloneRequest(incoming.Request) : _config.Request,
            };
            _failedFingerprints.Clear();
            SaveConfig();
            StopWatcherLocked();
            if (_config.Enabled)
            {
                StartWatcherLocked();
                EnqueueExistingLocked();
            }
        }
        return (true, null);
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        lock (_lock)
        {
            if (_config.Enabled && _config.Request != null)
            {
                StartWatcherLocked();
                EnqueueExistingLocked();
            }
        }

        try
        {
            await foreach (var path in _queue.Reader.ReadAllAsync(stoppingToken))
            {
                var captured = path;
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await ProcessFileAsync(captured, stoppingToken);
                    }
                    catch (OperationCanceledException)
                    {
                        // App shutting down; leave file in Izlenen/ for next run
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[Izlenen Klasor] Hata ({captured}): {ex.Message}");
                    }
                }, stoppingToken);
            }
        }
        catch (OperationCanceledException) { }
        finally
        {
            lock (_lock) { StopWatcherLocked(); }
        }
    }

    private void StartWatcherLocked()
    {
        Directory.CreateDirectory(_tools.WatchDir);
        Directory.CreateDirectory(_tools.WatchProcessedDir);

        _watcher = new FileSystemWatcher(_tools.WatchDir)
        {
            IncludeSubdirectories = false,
            NotifyFilter = NotifyFilters.FileName | NotifyFilters.Size | NotifyFilters.LastWrite,
            EnableRaisingEvents = true,
        };
        _watcher.Created += (_, e) => _queue.Writer.TryWrite(e.FullPath);
        _watcher.Renamed += (_, e) => _queue.Writer.TryWrite(e.FullPath);
    }

    private void StopWatcherLocked()
    {
        if (_watcher != null)
        {
            _watcher.EnableRaisingEvents = false;
            _watcher.Dispose();
            _watcher = null;
        }
    }

    private void EnqueueExistingLocked()
    {
        try
        {
            foreach (var f in Directory.GetFiles(_tools.WatchDir))
                _queue.Writer.TryWrite(f);
        }
        catch { }
    }

    private async Task ProcessFileAsync(string path, CancellationToken ct)
    {
        WatchConfig cfg;
        lock (_lock)
        {
            if (!_config.Enabled || _config.Request == null) return;
            cfg = new WatchConfig
            {
                Enabled = _config.Enabled,
                Request = CloneRequest(_config.Request),
            };
        }

        if (Directory.Exists(path) || !File.Exists(path)) return;
        var fullPath = Path.GetFullPath(path);
        var ext = Path.GetExtension(fullPath).ToLowerInvariant();
        if (TempExts.Contains(ext)) return;

        var fileCategory = MediaJobService.ClassifyExtension(ext);
        var reqCat = (cfg.Request!.Category ?? "image").Trim().ToLowerInvariant();
        if (!IsCategoryAccepted(reqCat, fileCategory)) return;

        if (!_inFlight.TryAdd(fullPath, 0)) return;

        bool slotAcquired = false;
        try
        {
            await _watchConcurrency.WaitAsync(ct);
            slotAcquired = true;

            if (File.Exists(fullPath))
            {
                var preInfo = new FileInfo(fullPath);
                var preFp = $"{fullPath}|{preInfo.LastWriteTimeUtc.Ticks}|{preInfo.Length}";
                if (_failedFingerprints.ContainsKey(preFp)) return;
            }

            var ready = await WaitForStableFileAsync(fullPath, ct);
            if (!ready || !File.Exists(fullPath)) return;

            lock (_lock)
            {
                if (!_config.Enabled || _config.Request == null) return;
                cfg = new WatchConfig
                {
                    Enabled = _config.Enabled,
                    Request = CloneRequest(_config.Request),
                };
            }

            var srcInfo = new FileInfo(fullPath);
            var fingerprint = $"{fullPath}|{srcInfo.LastWriteTimeUtc.Ticks}|{srcInfo.Length}";
            if (_failedFingerprints.ContainsKey(fingerprint)) return;

            var origName = Path.GetFileName(fullPath);
            var fileId = Guid.NewGuid().ToString("N")[..12];
            var storedPath = Path.Combine(_tools.TempUploadsDir, $"{fileId}{ext}");

            File.Copy(fullPath, storedPath, overwrite: true);
            var fi = new FileInfo(storedPath);
            MediaProbeInfo? probe = null;
            if (fileCategory is "video" or "audio" or "image")
            {
                probe = await _jobs.ProbeMediaAsync(storedPath);
            }

            _jobs.RegisterFile(new UploadedFileInfo
            {
                FileId = fileId,
                OriginalName = origName,
                StoredPath = storedPath,
                Size = fi.Length,
                Category = fileCategory,
                Extension = ext,
                Probe = probe,
            });

            var jobReq = CloneRequest(cfg.Request!);
            jobReq.FileIds = new List<string> { fileId };
            var ids = _jobs.StartJobs(jobReq);
            if (ids.Count == 0) return;

            // Wait for job completion BEFORE moving the source file into Islenenler
            var finalStatus = await _jobs.WaitForJobCompletionAsync(ids[0], ct);
            if (finalStatus == "completed")
            {
                if (File.Exists(fullPath))
                {
                    Directory.CreateDirectory(_tools.WatchProcessedDir);
                    var target = GetUniqueProcessedPath(origName);
                    File.Move(fullPath, target);
                }
            }
            else if (finalStatus is "failed" or "cancelled")
            {
                _failedFingerprints.TryAdd(fingerprint, 0);
            }
        }
        finally
        {
            if (slotAcquired)
                _watchConcurrency.Release();
            _inFlight.TryRemove(fullPath, out _);
        }
    }

    private string GetUniqueProcessedPath(string origName)
    {
        var candidate = Path.Combine(_tools.WatchProcessedDir, origName);
        if (!File.Exists(candidate)) return candidate;
        var stem = Path.GetFileNameWithoutExtension(origName);
        var ext = Path.GetExtension(origName);
        for (int i = 2; i < 9999; i++)
        {
            candidate = Path.Combine(_tools.WatchProcessedDir, $"{stem}_{i}{ext}");
            if (!File.Exists(candidate)) return candidate;
        }
        return Path.Combine(_tools.WatchProcessedDir, $"{stem}_{Guid.NewGuid():N}{ext}");
    }

    private static bool IsCategoryAccepted(string reqCat, string fileCat) => reqCat switch
    {
        "image" => fileCat == "image",
        "video" => fileCat == "video",
        "audio" => fileCat is "audio" or "video",
        "doc" => fileCat is "pdf" or "doc" or "data" or "latex" or "image",
        _ => false,
    };

    private static async Task<bool> WaitForStableFileAsync(string path, CancellationToken ct)
    {
        var deadline = DateTime.UtcNow.AddMinutes(2);
        long lastSize = -1;
        int stableCount = 0;

        while (DateTime.UtcNow < deadline && !ct.IsCancellationRequested)
        {
            if (!File.Exists(path)) return false;
            try
            {
                var size = new FileInfo(path).Length;
                if (size > 0 && size == lastSize)
                {
                    using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
                    {
                        _ = fs.Length;
                    }
                    stableCount++;
                    if (stableCount >= 3) return true;
                }
                else
                {
                    lastSize = size;
                    stableCount = 0;
                }
            }
            catch
            {
                stableCount = 0;
            }

            await Task.Delay(TimeSpan.FromSeconds(1), ct);
        }

        return false;
    }

    private void LoadConfig()
    {
        try
        {
            if (!File.Exists(_configPath)) return;
            var json = File.ReadAllText(_configPath, Utf8NoBom);
            var cfg = JsonSerializer.Deserialize<WatchConfig>(json, JsonOpts);
            if (cfg != null) _config = cfg;
        }
        catch { }
    }

    private void SaveConfig()
    {
        try
        {
            var dir = Path.GetDirectoryName(_configPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            var tmp = _configPath + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(_config, JsonOpts), Utf8NoBom);
            File.Move(tmp, _configPath, overwrite: true);
        }
        catch { }
    }

    private static JobStartRequest CloneRequest(JobStartRequest req)
    {
        var json = JsonSerializer.Serialize(req, JsonOpts);
        return JsonSerializer.Deserialize<JobStartRequest>(json, JsonOpts) ?? new JobStartRequest();
    }
}
