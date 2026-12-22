namespace MedyaStudyosu.Services;

public sealed class TempCleanupService : BackgroundService
{
    private readonly ToolLocator _tools;
    private readonly MediaJobService _jobs;
    private readonly PdfSessionStore _pdfSessions;

    public TempCleanupService(ToolLocator tools, MediaJobService jobs, PdfSessionStore pdfSessions)
    {
        _tools = tools;
        _jobs = jobs;
        _pdfSessions = pdfSessions;
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                await Task.Delay(TimeSpan.FromMinutes(15), stoppingToken);
            }
            catch (OperationCanceledException)
            {
                break;
            }

            RunCleanup();
        }
    }

    private void RunCleanup()
    {
        try
        {
            var maxAge = TimeSpan.FromHours(6);
            var cutoff6h = DateTime.UtcNow - maxAge;
            var cutoff1h = DateTime.UtcNow - TimeSpan.FromHours(1);

            _jobs.PruneStale(maxAge);
            _pdfSessions.PruneOlderThan(maxAge, _jobs.IsStoredPathRegistered);

            if (Directory.Exists(_tools.TempUploadsDir))
            {
                foreach (var file in Directory.GetFiles(_tools.TempUploadsDir))
                {
                    try
                    {
                        var info = new FileInfo(file);
                        if (info.LastWriteTimeUtc >= cutoff6h) continue;
                        if (_jobs.IsFileReferenced(file) || _pdfSessions.IsPathReferenced(file)) continue;
                        info.Delete();
                    }
                    catch { }
                }
            }

            if (Directory.Exists(_tools.TempEngineDir))
            {
                foreach (var file in Directory.GetFiles(_tools.TempEngineDir))
                {
                    try
                    {
                        var info = new FileInfo(file);
                        if (info.LastWriteTimeUtc < cutoff1h)
                            info.Delete();
                    }
                    catch { }
                }
            }
        }
        catch { }
    }
}
