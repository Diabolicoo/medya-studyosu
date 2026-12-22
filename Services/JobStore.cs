using System.Text;
using System.Text.Json;

namespace MedyaStudyosu.Services;

public sealed class JobStore : IDisposable
{
    private readonly string _filePath;
    private readonly object _fileLock = new();
    private readonly object _timerLock = new();
    private Timer? _timer;
    private List<JobRecord> _pendingSnapshot = new();
    private bool _dirty;
    private static readonly UTF8Encoding Utf8NoBom = new(false);
    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = true,
    };

    private sealed record JobRecord(
        string JobId,
        string FileId,
        string OriginalName,
        string Category,
        string TargetFormat,
        long OriginalSize,
        string Status,
        double Progress,
        long? OutputSize,
        string? OutputFileName,
        string? OutputPath,
        string? Error,
        string? EngineNote,
        DateTime CreatedAt,
        DateTime? CompletedAt);

    public JobStore(ToolLocator tools)
    {
        _filePath = Path.Combine(tools.DataDir, "jobs.json");
    }

    public List<MediaJob> Load()
    {
        var result = new List<MediaJob>();
        try
        {
            if (!File.Exists(_filePath)) return result;
            var json = File.ReadAllText(_filePath, Utf8NoBom);
            var records = JsonSerializer.Deserialize<List<JobRecord>>(json, JsonOpts);
            if (records == null) return result;

            foreach (var r in records)
            {
                if (r.Status is not ("completed" or "failed" or "cancelled"))
                    continue;
                if (r.Status == "completed" && (string.IsNullOrEmpty(r.OutputPath) || !File.Exists(r.OutputPath)))
                    continue;

                result.Add(new MediaJob
                {
                    JobId = r.JobId,
                    FileId = r.FileId ?? "",
                    OriginalName = r.OriginalName ?? "",
                    Category = r.Category ?? "other",
                    TargetFormat = r.TargetFormat ?? "",
                    OriginalSize = r.OriginalSize,
                    Status = r.Status,
                    Progress = r.Progress,
                    OutputSize = r.OutputSize,
                    OutputFileName = r.OutputFileName,
                    OutputPath = r.OutputPath,
                    Error = r.Error,
                    EngineNote = r.EngineNote,
                    CreatedAt = r.CreatedAt,
                    CompletedAt = r.CompletedAt,
                });
            }
        }
        catch
        {
            // Ignore corrupt history file
        }
        return result;
    }

    public void ScheduleSave(IEnumerable<MediaJob> jobs)
    {
        var snapshot = jobs
            .Where(j => j.Status is "completed" or "failed" or "cancelled")
            .OrderByDescending(j => j.CreatedAt)
            .Take(500)
            .Select(j => new JobRecord(
                j.JobId,
                j.FileId,
                j.OriginalName,
                j.Category,
                j.TargetFormat,
                j.OriginalSize,
                j.Status,
                j.Progress,
                j.OutputSize,
                j.OutputFileName,
                j.OutputPath,
                j.Error,
                j.EngineNote,
                j.CreatedAt,
                j.CompletedAt))
            .ToList();

        lock (_timerLock)
        {
            _pendingSnapshot = snapshot;
            _dirty = true;
            if (_timer == null)
            {
                _timer = new Timer(_ => Flush(), null, TimeSpan.FromSeconds(1), Timeout.InfiniteTimeSpan);
            }
            else
            {
                _timer.Change(TimeSpan.FromSeconds(1), Timeout.InfiniteTimeSpan);
            }
        }
    }

    public void Flush()
    {
        List<JobRecord> toWrite;
        lock (_timerLock)
        {
            if (!_dirty) return;
            _dirty = false;
            toWrite = _pendingSnapshot;
        }

        lock (_fileLock)
        {
            try
            {
                var dir = Path.GetDirectoryName(_filePath);
                if (!string.IsNullOrEmpty(dir))
                    Directory.CreateDirectory(dir);

                var tmp = _filePath + ".tmp";
                var json = JsonSerializer.Serialize(toWrite, JsonOpts);
                File.WriteAllText(tmp, json, Utf8NoBom);
                File.Move(tmp, _filePath, overwrite: true);
            }
            catch
            {
                // Ignore persistence errors
            }
        }
    }

    public void Dispose()
    {
        bool needsFlush;
        lock (_timerLock)
        {
            _timer?.Dispose();
            _timer = null;
            needsFlush = _dirty;
        }
        if (needsFlush)
        {
            Flush();
        }
    }
}
