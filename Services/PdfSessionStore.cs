using System.Collections.Concurrent;

namespace MedyaStudyosu.Services;

public sealed class PdfSession
{
    public required string SessionId { get; init; }
    public required string FileName { get; init; }
    public required string SourcePdfPath { get; init; }
    public required long FileSize { get; init; }
    public required string SessionDir { get; init; }
    public DateTime CreatedAt { get; init; } = DateTime.UtcNow;
}

public sealed class PdfSessionStore
{
    private readonly ToolLocator _tools;
    private readonly ConcurrentDictionary<string, PdfSession> _sessions = new(StringComparer.OrdinalIgnoreCase);

    public PdfSessionStore(ToolLocator tools)
    {
        _tools = tools;
    }

    public void Add(PdfSession session)
    {
        _sessions[session.SessionId] = session;
    }

    public bool TryGet(string sessionId, out PdfSession? session)
    {
        return _sessions.TryGetValue(sessionId, out session);
    }

    public bool IsPathReferenced(string fullPath)
    {
        var normalized = Path.GetFullPath(fullPath);
        foreach (var s in _sessions.Values)
        {
            try
            {
                if (string.Equals(Path.GetFullPath(s.SourcePdfPath), normalized, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            catch { }
        }
        return false;
    }

    public void PruneOlderThan(TimeSpan age, Func<string, bool> isRegisteredUpload)
    {
        var cutoff = DateTime.UtcNow - age;
        foreach (var kv in _sessions.ToArray())
        {
            var s = kv.Value;
            if (s.CreatedAt >= cutoff) continue;

            if (_sessions.TryRemove(kv.Key, out _))
            {
                try
                {
                    if (Directory.Exists(s.SessionDir))
                        Directory.Delete(s.SessionDir, recursive: true);
                }
                catch { }

                try
                {
                    if (File.Exists(s.SourcePdfPath) &&
                        _tools.IsPathInside(_tools.TempUploadsDir, s.SourcePdfPath) &&
                        !isRegisteredUpload(s.SourcePdfPath))
                    {
                        File.Delete(s.SourcePdfPath);
                    }
                }
                catch { }
            }
        }
    }
}
