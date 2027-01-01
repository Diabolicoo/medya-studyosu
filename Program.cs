using System.Diagnostics;
using System.IO.Compression;
using System.Net;
using System.Net.Sockets;
using System.Text.Json;
using MedyaStudyosu.Services;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.Extensions.FileProviders;

// Parse optional CLI flags: --port <int>, --no-browser, --no-tray, --tray, --minimized, --tray-only, --no-window, --browser
int requestedPort = 5180;
bool portExplicit = false;
bool noBrowser = false;
bool noTray = false;
bool forceTray = false;
bool startMinimized = false;
bool noWindow = false;
bool useExternalBrowser = false;
for (int i = 0; i < args.Length; i++)
{
    if (string.Equals(args[i], "--port", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length &&
        int.TryParse(args[i + 1], out var p))
    {
        requestedPort = p;
        portExplicit = true;
        i++;
    }
    else if (string.Equals(args[i], "--no-browser", StringComparison.OrdinalIgnoreCase))
    {
        noBrowser = true;
    }
    else if (string.Equals(args[i], "--no-tray", StringComparison.OrdinalIgnoreCase))
    {
        noTray = true;
    }
    else if (string.Equals(args[i], "--tray", StringComparison.OrdinalIgnoreCase))
    {
        forceTray = true;
    }
    else if (string.Equals(args[i], "--minimized", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(args[i], "--tray-only", StringComparison.OrdinalIgnoreCase))
    {
        startMinimized = true;
    }
    else if (string.Equals(args[i], "--no-window", StringComparison.OrdinalIgnoreCase))
    {
        noWindow = true;
    }
    else if (string.Equals(args[i], "--browser", StringComparison.OrdinalIgnoreCase))
    {
        useExternalBrowser = true;
    }
}

var tools = new ToolLocator();
var instanceUrlFile = Path.Combine(tools.DataDir, "instance.url");

using var singleInstanceMutex = new Mutex(true, "Local\\MedyaStudyosu_SingleInstance", out bool createdNew);
if (!createdNew && !portExplicit)
{
    try
    {
        if (File.Exists(instanceUrlFile))
        {
            var existingUrl = File.ReadAllText(instanceUrlFile).Trim();
            if (!string.IsNullOrEmpty(existingUrl))
            {
                using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(2) };
                var body = await http.GetStringAsync($"{existingUrl.TrimEnd('/')}/api/system/status");
                using var doc = JsonDocument.Parse(body);
                if (doc.RootElement.TryGetProperty("app", out var appEl) && appEl.GetString() == "MedyaStudyosu")
                {
                    Console.WriteLine($"Medya & Belge Stüdyosu zaten çalışıyor: {existingUrl}");
                    if (!noBrowser && !noWindow)
                    {
                        try
                        {
                            using var showReq = new HttpRequestMessage(HttpMethod.Post, $"{existingUrl.TrimEnd('/')}/api/system/show-window");
                            showReq.Headers.TryAddWithoutValidation("Origin", existingUrl.TrimEnd('/'));
                            await http.SendAsync(showReq);
                        }
                        catch
                        {
                            if (useExternalBrowser)
                            {
                                try { Process.Start(new ProcessStartInfo(existingUrl) { UseShellExecute = true }); } catch { }
                            }
                        }
                    }
                    return;
                }
            }
        }
    }
    catch
    {
        // Existing instance didn't answer; continue starting normally
    }
}

if (createdNew)
{
    tools.CleanTempOnStartup();
}

var builder = WebApplication.CreateBuilder(args);
builder.Configuration["AllowedHosts"] = "127.0.0.1;localhost";

int listenPort = portExplicit ? requestedPort : FindFreePort(requestedPort, requestedPort + 25);
string listenUrl = $"http://127.0.0.1:{listenPort}";

builder.WebHost.UseUrls(listenUrl);
builder.WebHost.ConfigureKestrel(opts =>
{
    opts.Limits.MaxRequestBodySize = null; // Allow multi-GB video uploads locally
});
builder.Services.Configure<FormOptions>(opts =>
{
    opts.MultipartBodyLengthLimit = long.MaxValue;
    opts.ValueLengthLimit = int.MaxValue;
});

builder.Services.AddSingleton(tools);
builder.Services.AddSingleton<PdfSessionStore>();
builder.Services.AddSingleton<JobStore>();
builder.Services.AddSingleton<HardwareEncoderService>();
builder.Services.AddSingleton<DocumentService>();
builder.Services.AddSingleton<MediaJobService>();
builder.Services.AddSingleton<WatchFolderService>();
builder.Services.AddHostedService(sp => sp.GetRequiredService<WatchFolderService>());
builder.Services.AddHostedService<TempCleanupService>();

var app = builder.Build();
var docService = app.Services.GetRequiredService<DocumentService>();
var jobService = app.Services.GetRequiredService<MediaJobService>();
var jobStore = app.Services.GetRequiredService<JobStore>();
var pdfSessions = app.Services.GetRequiredService<PdfSessionStore>();
var hwService = app.Services.GetRequiredService<HardwareEncoderService>();
var watchService = app.Services.GetRequiredService<WatchFolderService>();

var allowedOrigins = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
{
    $"http://127.0.0.1:{listenPort}",
    $"http://localhost:{listenPort}",
};

// 1. Global exception handler
app.Use(async (ctx, next) =>
{
    try
    {
        await next();
    }
    catch (OperationCanceledException) when (ctx.RequestAborted.IsCancellationRequested)
    {
        // Client disconnected / cancelled; ignore quietly
    }
    catch (Exception ex)
    {
        if (!ctx.Response.HasStarted)
        {
            ctx.Response.StatusCode = StatusCodes.Status500InternalServerError;
            ctx.Response.ContentType = "application/json; charset=utf-8";
            await ctx.Response.WriteAsync(JsonSerializer.Serialize(new { ok = false, error = ex.Message }));
        }
    }
});

// 2. Origin check for state-changing requests (CSRF protection)
app.Use(async (ctx, next) =>
{
    var method = ctx.Request.Method;
    if (!HttpMethods.IsGet(method) && !HttpMethods.IsHead(method) && !HttpMethods.IsOptions(method))
    {
        var origin = ctx.Request.Headers.Origin.ToString();
        var secFetchSite = ctx.Request.Headers["Sec-Fetch-Site"].ToString();
        bool allowed;
        if (!string.IsNullOrEmpty(origin))
        {
            allowed = allowedOrigins.Contains(origin);
        }
        else
        {
            allowed = string.IsNullOrEmpty(secFetchSite) ||
                      string.Equals(secFetchSite, "same-origin", StringComparison.OrdinalIgnoreCase) ||
                      string.Equals(secFetchSite, "none", StringComparison.OrdinalIgnoreCase);
        }

        if (!allowed)
        {
            ctx.Response.StatusCode = StatusCodes.Status403Forbidden;
            ctx.Response.ContentType = "application/json; charset=utf-8";
            await ctx.Response.WriteAsync(JsonSerializer.Serialize(new
            {
                ok = false,
                error = "Bu istek izin verilmeyen bir kaynaktan geldi.",
            }));
            return;
        }
    }
    await next();
});

// Serve static frontend assets
var staticProvider = new PhysicalFileProvider(tools.WwwRootPath);
app.UseDefaultFiles(new DefaultFilesOptions { FileProvider = staticProvider });
app.UseStaticFiles(new StaticFileOptions { FileProvider = staticProvider });

// ---------------------------------------------------------------------------
// System Status, Watch Folder & Explorer Integration
// ---------------------------------------------------------------------------
app.MapGet("/api/system/status", async (CancellationToken ct) =>
{
    JsonElement? engineHealth = null;
    if (tools.DocEngineAvailable)
    {
        try
        {
            engineHealth = await docService.RunInteractiveAsync(new { action = "health" }, ct, TimeSpan.FromSeconds(20));
        }
        catch
        {
            engineHealth = null;
        }
    }

    var hwEncoders = await hwService.GetAvailableAsync();
    var watchStatus = watchService.GetStatus();
    bool watchEnabled = false;
    try
    {
        using var wdoc = JsonDocument.Parse(JsonSerializer.Serialize(watchStatus));
        if (wdoc.RootElement.TryGetProperty("enabled", out var enEl))
            watchEnabled = enEl.GetBoolean();
    }
    catch { }

    return Results.Ok(new
    {
        ok = true,
        app = "MedyaStudyosu",
        url = listenUrl,
        outputsDir = tools.OutputsDir,
        watchDir = tools.WatchDir,
        ffmpegAvailable = tools.FfmpegAvailable,
        ffprobeAvailable = tools.FfprobeAvailable,
        docEngineAvailable = tools.DocEngineAvailable,
        hwEncoders,
        watch = watchEnabled,
        engineHealth,
    });
});

app.MapPost("/api/system/open-folder", (OpenFolderRequest? req) =>
{
    try
    {
        string targetPath = string.Equals(req?.Target, "watch", StringComparison.OrdinalIgnoreCase)
            ? tools.WatchDir
            : tools.OutputsDir;
        bool selectFile = false;

        if (!string.IsNullOrWhiteSpace(req?.JobId))
        {
            var job = jobService.GetJob(req.JobId);
            if (job?.OutputPath != null && File.Exists(job.OutputPath) && tools.IsPathInsideOutputs(job.OutputPath))
            {
                targetPath = job.OutputPath;
                selectFile = true;
            }
        }

        if (OperatingSystem.IsWindows())
        {
            var psi = new ProcessStartInfo
            {
                FileName = "explorer.exe",
                UseShellExecute = false,
            };
            if (selectFile)
                psi.ArgumentList.Add($"/select,{targetPath}");
            else
                psi.ArgumentList.Add(targetPath);
            Process.Start(psi);
        }
        return Results.Ok(new { ok = true, path = targetPath });
    }
    catch (Exception ex)
    {
        return Results.BadRequest(new { ok = false, error = ex.Message });
    }
});

app.MapGet("/api/watch", () => Results.Ok(watchService.GetStatus()));

app.MapPost("/api/watch", (WatchConfig req) =>
{
    var (ok, error) = watchService.Apply(req);
    if (!ok)
        return Results.BadRequest(new { ok = false, error });
    return Results.Ok(watchService.GetStatus());
});

// ---------------------------------------------------------------------------
// Upload, Preview & Waveform
// ---------------------------------------------------------------------------
app.MapPost("/api/upload", async (HttpRequest request, CancellationToken ct) =>
{
    if (!request.HasFormContentType)
        return Results.BadRequest(new { ok = false, error = "Geçersiz yükleme isteği." });

    var form = await request.ReadFormAsync(ct);
    var uploaded = new List<object>();

    foreach (var file in form.Files)
    {
        if (file.Length <= 0) continue;
        var origName = Path.GetFileName(file.FileName);
        var ext = Path.GetExtension(origName).ToLowerInvariant();
        var fileId = Guid.NewGuid().ToString("N")[..12];
        var storedName = $"{fileId}{ext}";
        var storedPath = Path.Combine(tools.TempUploadsDir, storedName);

        await using (var fs = File.Create(storedPath))
        {
            await file.CopyToAsync(fs, ct);
        }

        var category = MediaJobService.ClassifyExtension(ext);
        MediaProbeInfo? probe = null;
        if (category is "video" or "audio" or "image")
        {
            probe = await jobService.ProbeMediaAsync(storedPath);
        }

        var info = new UploadedFileInfo
        {
            FileId = fileId,
            OriginalName = origName,
            StoredPath = storedPath,
            Size = file.Length,
            Category = category,
            Extension = ext,
            Probe = probe,
        };
        jobService.RegisterFile(info);
        uploaded.Add(MapUploadedFileDto(info));
    }

    return Results.Ok(new { ok = true, files = uploaded });
});

app.MapGet("/api/files/original/{fileId}", (string fileId) =>
{
    var f = jobService.GetFile(fileId);
    if (f == null || !File.Exists(f.StoredPath))
        return Results.NotFound();
    return Results.File(f.StoredPath, MediaJobService.GetMimeType(f.StoredPath), enableRangeProcessing: true);
});

app.MapGet("/api/files/output/{jobId}", (string jobId) =>
{
    var j = jobService.GetJob(jobId);
    if (j?.OutputPath == null || !File.Exists(j.OutputPath))
        return Results.NotFound();
    return Results.File(j.OutputPath, MediaJobService.GetMimeType(j.OutputPath), enableRangeProcessing: true);
});

app.MapGet("/api/files/waveform/{fileId}", async (string fileId, CancellationToken ct) =>
{
    var f = jobService.GetFile(fileId);
    if (f == null || !File.Exists(f.StoredPath) || !tools.FfmpegAvailable)
        return Results.NotFound();

    bool hasAudio = f.Category == "audio" || (f.Category == "video" && f.Probe?.HasAudio == true);
    if (!hasAudio)
        return Results.NotFound();

    var safeId = new string(fileId.Where(char.IsLetterOrDigit).ToArray());
    var wavePath = Path.Combine(tools.TempUploadsDir, $"wave_{safeId}.png");

    if (!File.Exists(wavePath))
    {
        Process? proc = null;
        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = tools.FfmpegPath!,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            var ffArgs = new[]
            {
                "-hide_banner", "-loglevel", "error", "-y",
                "-i", f.StoredPath,
                "-filter_complex", "aformat=channel_layouts=mono,showwavespic=s=1000x120:colors=0x6366f1",
                "-frames:v", "1",
                wavePath,
            };
            foreach (var a in ffArgs) psi.ArgumentList.Add(a);

            proc = Process.Start(psi);
            if (proc == null) return Results.NotFound();

            using var timeoutCts = new CancellationTokenSource(TimeSpan.FromSeconds(60));
            using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(ct, timeoutCts.Token);
            var stdoutTask = proc.StandardOutput.ReadToEndAsync();
            var stderrTask = proc.StandardError.ReadToEndAsync();
            await proc.WaitForExitAsync(linkedCts.Token);
            _ = await stdoutTask;
            _ = await stderrTask;

            if (proc.ExitCode != 0 || !File.Exists(wavePath))
            {
                try { if (File.Exists(wavePath)) File.Delete(wavePath); } catch { }
                return Results.NotFound();
            }
        }
        catch
        {
            try { if (proc is { HasExited: false }) proc.Kill(entireProcessTree: true); } catch { }
            try { if (File.Exists(wavePath)) File.Delete(wavePath); } catch { }
            return Results.NotFound();
        }
        finally
        {
            proc?.Dispose();
        }
    }

    return Results.File(wavePath, "image/png");
});

// ---------------------------------------------------------------------------
// Jobs (Batch Compression, Conversion, History & SSE)
// ---------------------------------------------------------------------------
app.MapPost("/api/jobs/start", (JobStartRequest req) =>
{
    var ids = jobService.StartJobs(req);
    if (ids.Count == 0)
        return Results.BadRequest(new { ok = false, error = "İşlenecek geçerli dosya bulunamadı." });
    return Results.Ok(new { ok = true, jobIds = ids });
});

app.MapGet("/api/jobs", () =>
{
    var list = jobService.GetAllJobs().Select(j => MapJobDto(j, jobService)).ToList();
    return Results.Ok(new { ok = true, jobs = list });
});

app.MapGet("/api/jobs/stream", async (HttpContext ctx, CancellationToken ct) =>
{
    ctx.Response.Headers.ContentType = "text/event-stream; charset=utf-8";
    ctx.Response.Headers.CacheControl = "no-cache";
    ctx.Response.Headers["X-Accel-Buffering"] = "no";

    var webJsonOpts = new JsonSerializerOptions(JsonSerializerDefaults.Web);
    long lastVersion = -1;
    string? lastJson = null;
    var lastPing = DateTime.UtcNow;

    try
    {
        while (!ct.IsCancellationRequested)
        {
            var ver = jobService.JobsVersion;
            if (ver != lastVersion)
            {
                var payload = new { jobs = jobService.GetAllJobs().Select(j => MapJobDto(j, jobService)).ToList() };
                var json = JsonSerializer.Serialize(payload, webJsonOpts);
                lastVersion = ver;

                if (!string.Equals(json, lastJson, StringComparison.Ordinal))
                {
                    await ctx.Response.WriteAsync($"data: {json}\n\n", ct);
                    await ctx.Response.Body.FlushAsync(ct);
                    lastJson = json;
                    lastPing = DateTime.UtcNow;
                }
            }

            if ((DateTime.UtcNow - lastPing).TotalSeconds >= 15)
            {
                await ctx.Response.WriteAsync(": ping\n\n", ct);
                await ctx.Response.Body.FlushAsync(ct);
                lastPing = DateTime.UtcNow;
            }

            await Task.Delay(400, ct);
        }
    }
    catch (OperationCanceledException)
    {
        // Client disconnected cleanly
    }
});

app.MapDelete("/api/jobs/history", () =>
{
    var removed = jobService.ClearHistory();
    return Results.Ok(new { ok = true, removed });
});

app.MapGet("/api/jobs/{jobId}", (string jobId) =>
{
    var j = jobService.GetJob(jobId);
    return j == null ? Results.NotFound() : Results.Ok(MapJobDto(j, jobService));
});

app.MapPost("/api/jobs/{jobId}/cancel", (string jobId) =>
{
    var j = jobService.GetJob(jobId);
    if (j == null)
        return Results.NotFound(new { ok = false, error = "İş bulunamadı." });

    if (!jobService.CancelJob(jobId))
        return Results.BadRequest(new { ok = false, error = "Bu iş zaten bitti." });

    return Results.Ok(new { ok = true });
});

app.MapPost("/api/jobs/{jobId}/reuse", async (string jobId) =>
{
    var j = jobService.GetJob(jobId);
    if (j == null || j.Status != "completed" || string.IsNullOrEmpty(j.OutputPath) || !File.Exists(j.OutputPath))
        return Results.BadRequest(new { ok = false, error = "Tekrar işlenecek tamamlanmış çıktı bulunamadı." });

    var origName = j.OutputFileName ?? Path.GetFileName(j.OutputPath);
    var ext = Path.GetExtension(origName).ToLowerInvariant();
    var category = MediaJobService.ClassifyExtension(ext);
    var fi = new FileInfo(j.OutputPath);

    MediaProbeInfo? probe = null;
    if (category is "video" or "audio" or "image")
    {
        probe = await jobService.ProbeMediaAsync(j.OutputPath);
    }

    var info = new UploadedFileInfo
    {
        FileId = Guid.NewGuid().ToString("N")[..12],
        OriginalName = origName,
        StoredPath = j.OutputPath,
        Size = fi.Length,
        Category = category,
        Extension = ext,
        Probe = probe,
    };
    jobService.RegisterFile(info);
    return Results.Ok(new { ok = true, file = MapUploadedFileDto(info) });
});

app.MapGet("/api/jobs/{jobId}/download", (string jobId) =>
{
    var j = jobService.GetJob(jobId);
    if (j?.OutputPath == null || !File.Exists(j.OutputPath))
        return Results.NotFound();
    var mime = MediaJobService.GetMimeType(j.OutputPath);
    return Results.File(j.OutputPath, mime, fileDownloadName: j.OutputFileName ?? Path.GetFileName(j.OutputPath));
});

app.MapGet("/api/jobs/zip", (string? ids) =>
{
    var list = string.IsNullOrWhiteSpace(ids)
        ? new List<string>()
        : ids.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToList();
    return BuildJobsZipResult(list, tools, jobService);
});

app.MapPost("/api/jobs/zip", (ZipRequest req) =>
{
    return BuildJobsZipResult(req.JobIds ?? new List<string>(), tools, jobService);
});

// ---------------------------------------------------------------------------
// Direct Interactive PDF & LaTeX Studio
// ---------------------------------------------------------------------------
app.MapPost("/api/pdf-editor/open", async (HttpRequest request, CancellationToken ct) =>
{
    string pdfPath;
    string fileName;
    long fileSize;

    if (request.HasFormContentType)
    {
        var form = await request.ReadFormAsync(ct);
        var file = form.Files.FirstOrDefault();
        if (file == null || file.Length == 0)
            return Results.BadRequest(new { ok = false, error = "PDF dosyası seçilmedi." });

        fileName = Path.GetFileName(file.FileName);
        fileSize = file.Length;
        var fileId = Guid.NewGuid().ToString("N")[..12];
        pdfPath = Path.Combine(tools.TempUploadsDir, $"{fileId}.pdf");
        await using var fs = File.Create(pdfPath);
        await file.CopyToAsync(fs, ct);
    }
    else
    {
        var body = await request.ReadFromJsonAsync<OpenPdfByIdRequest>(ct);
        var info = body?.FileId != null ? jobService.GetFile(body.FileId) : null;
        if (info == null || !File.Exists(info.StoredPath))
            return Results.BadRequest(new { ok = false, error = "PDF dosyası bulunamadı." });
        pdfPath = info.StoredPath;
        fileName = info.OriginalName;
        fileSize = info.Size;
    }

    var sessionId = Guid.NewGuid().ToString("N")[..12];
    var sessionDir = Path.Combine(tools.PdfSessionsDir, sessionId);
    Directory.CreateDirectory(sessionDir);

    var inspectRes = await docService.RunEngineAsync(new
    {
        action = "pdf_inspect",
        pdfPath,
        sessionDir,
        dpi = 144,
    }, ct, null, TimeSpan.FromMinutes(5));

    if (!(inspectRes.TryGetProperty("ok", out var okEl) && okEl.ValueKind == JsonValueKind.True))
    {
        var err = inspectRes.TryGetProperty("error", out var errEl) ? errEl.GetString() : "PDF açılamadı.";
        return Results.BadRequest(new { ok = false, error = err });
    }

    pdfSessions.Add(new PdfSession
    {
        SessionId = sessionId,
        FileName = fileName,
        SourcePdfPath = pdfPath,
        FileSize = fileSize,
        SessionDir = sessionDir,
    });

    var pageCount = inspectRes.GetProperty("pageCount").GetInt32();
    var pages = inspectRes.GetProperty("pages");
    return Results.Ok(new
    {
        ok = true,
        sessionId,
        fileName,
        fileSize,
        pageCount,
        pages,
    });
});

app.MapGet("/api/pdf-editor/{sessionId}/page/{pageIndex:int}", (string sessionId, int pageIndex) =>
{
    if (!pdfSessions.TryGet(sessionId, out var sess) || sess == null)
        return Results.NotFound();
    var imgPath = Path.Combine(sess.SessionDir, $"page_{pageIndex}.png");
    if (!File.Exists(imgPath))
        return Results.NotFound();
    return Results.File(imgPath, "image/png");
});

app.MapPost("/api/pdf-editor/{sessionId}/to-latex", async (string sessionId, CancellationToken ct) =>
{
    if (!pdfSessions.TryGet(sessionId, out var sess) || sess == null)
        return Results.NotFound(new { ok = false, error = "PDF oturumu bulunamadı." });

    var stem = Path.GetFileNameWithoutExtension(sess.FileName);
    var outPath = tools.GetUniqueOutputPath(stem, "tex");
    var res = await docService.RunEngineAsync(new
    {
        action = "doc_convert",
        inputs = new[] { sess.SourcePdfPath },
        outputPath = outPath,
        targetFormat = "tex",
    }, ct, null, TimeSpan.FromMinutes(5));

    if (!(res.TryGetProperty("ok", out var okEl) && okEl.ValueKind == JsonValueKind.True))
        return Results.BadRequest(res);

    var texContent = await File.ReadAllTextAsync(outPath, ct);
    return Results.Ok(new
    {
        ok = true,
        fileName = Path.GetFileName(outPath),
        source = texContent,
    });
});

app.MapPost("/api/pdf-editor/{sessionId}/export", async (string sessionId, PdfExportRequest req, CancellationToken ct) =>
{
    if (!pdfSessions.TryGet(sessionId, out var sess) || sess == null)
        return Results.NotFound(new { ok = false, error = "PDF oturumu bulunamadı." });

    var stem = Path.GetFileNameWithoutExtension(sess.FileName);
    var outPath = tools.GetUniqueOutputPath($"{stem}_duzenlenmis", "pdf");

    var res = await docService.RunEngineAsync(new
    {
        action = "pdf_apply_edits",
        sourcePdfPath = sess.SourcePdfPath,
        outputPdfPath = outPath,
        pageOrder = req.PageOrder,
        spanEdits = req.SpanEdits,
        annotations = req.Annotations,
    }, ct, null, TimeSpan.FromMinutes(5));

    if (!(res.TryGetProperty("ok", out var okEl) && okEl.ValueKind == JsonValueKind.True))
    {
        var err = res.TryGetProperty("error", out var errEl) ? errEl.GetString() : "PDF dışa aktarılamadı.";
        return Results.BadRequest(new { ok = false, error = err });
    }

    var job = jobService.RegisterCompletedDirectJob(sess.FileName, "pdf", "pdf", sess.FileSize, outPath);
    return Results.Ok(new
    {
        ok = true,
        jobId = job.JobId,
        outputFileName = job.OutputFileName,
        outputSize = job.OutputSize,
        downloadUrl = $"/api/jobs/{job.JobId}/download",
    });
});

app.MapPost("/api/latex/preview", async (LatexPreviewRequest req, CancellationToken ct) =>
{
    var res = await docService.RunInteractiveAsync(new
    {
        action = "latex_preview",
        latex = req.Latex ?? "",
        fontsize = req.FontSize <= 0 ? 20 : req.FontSize,
        color = string.IsNullOrWhiteSpace(req.Color) ? "#000000" : req.Color,
    }, ct);
    return Results.Ok(res);
});

app.MapPost("/api/latex/compile", async (LatexCompileRequest req, CancellationToken ct) =>
{
    var title = string.IsNullOrWhiteSpace(req.FileName) ? "latex_belge" : Path.GetFileNameWithoutExtension(req.FileName);
    var previewOnly = req.PreviewOnly;
    var outPath = previewOnly ? null : tools.GetUniqueOutputPath(title, "pdf");

    var payload = new
    {
        action = "latex_compile_doc",
        source = req.Source ?? "",
        outputPath = outPath,
        previewOnly,
        bibFiles = req.BibFiles,
    };

    var res = previewOnly
        ? await docService.RunInteractiveAsync(payload, ct)
        : await docService.RunEngineAsync(payload, ct, null, TimeSpan.FromMinutes(4));

    JsonElement? texErrors = res.TryGetProperty("texErrors", out var teEl) ? teEl.Clone() : null;
    string? compilerNote = res.TryGetProperty("compilerNote", out var cnEl) ? cnEl.GetString() : null;
    int? passes = res.TryGetProperty("passes", out var psEl) && psEl.ValueKind == JsonValueKind.Number ? psEl.GetInt32() : null;

    if (!(res.TryGetProperty("ok", out var okEl) && okEl.ValueKind == JsonValueKind.True))
    {
        var err = res.TryGetProperty("error", out var errEl) ? errEl.GetString() : "LaTeX derlenemedi.";
        return Results.BadRequest(new { ok = false, error = err, texErrors, compilerNote, passes });
    }

    var htmlPreview = res.TryGetProperty("html", out var hEl) ? hEl.GetString() : "";
    var compiler = res.TryGetProperty("compiler", out var cEl) ? cEl.GetString() : "builtin-cm";

    if (previewOnly || outPath == null || !File.Exists(outPath))
    {
        return Results.Ok(new { ok = true, html = htmlPreview, compiler, texErrors, compilerNote, passes });
    }

    var job = jobService.RegisterCompletedDirectJob($"{title}.tex", "latex", "pdf", (req.Source ?? "").Length, outPath);
    return Results.Ok(new
    {
        ok = true,
        html = htmlPreview,
        compiler,
        texErrors,
        compilerNote,
        passes,
        jobId = job.JobId,
        outputFileName = job.OutputFileName,
        outputSize = job.OutputSize,
        downloadUrl = $"/api/jobs/{job.JobId}/download",
        pdfUrl = $"/api/files/output/{job.JobId}",
    });
});

// Auto-launch native Desktop window + System Tray on startup (headless only when --no-window or --no-browser --no-tray)
DesktopShellHost? desktopShell = null;

app.MapPost("/api/system/show-window", () =>
{
    desktopShell?.ShowMainWindow();
    return Results.Ok(new { ok = true });
});

app.Lifetime.ApplicationStarted.Register(() =>
{
    if (createdNew || !portExplicit)
    {
        try { File.WriteAllText(instanceUrlFile, listenUrl); } catch { }
    }
    _ = hwService.GetAvailableAsync();

    bool headless = noWindow || (noBrowser && noTray && !forceTray);
    if (useExternalBrowser)
    {
        try
        {
            Process.Start(new ProcessStartInfo(listenUrl) { UseShellExecute = true });
        }
        catch { }
    }
    else if (OperatingSystem.IsWindows() && !headless)
    {
        bool minimized = startMinimized || (noBrowser && forceTray);
        desktopShell = new DesktopShellHost(listenUrl, tools, jobService, watchService, minimized, () => app.Lifetime.StopApplication());
        desktopShell.Start();
    }

    Console.WriteLine("============================================================");
    Console.WriteLine("  Medya & Belge Studyosu baslatildi!");
    Console.WriteLine($"  Adres   : {listenUrl}");
    Console.WriteLine($"  Ciktilar: {tools.OutputsDir}");
    Console.WriteLine($"  Izlenen : {tools.WatchDir}");
    Console.WriteLine($"  FFmpeg  : {(tools.FfmpegAvailable ? "HAZIR" : "BULUNAMADI")}");
    Console.WriteLine($"  Belge/TeX: {(tools.DocEngineAvailable ? "HAZIR" : "BULUNAMADI")}");
    Console.WriteLine("  Mod     : " + (useExternalBrowser ? "Tarayici" : (headless ? "Headless" : "Yerel Masaustu Penceresi")));
    Console.WriteLine("============================================================");
});

app.Lifetime.ApplicationStopping.Register(() =>
{
    try { desktopShell?.Dispose(); } catch { }
    try
    {
        if (File.Exists(instanceUrlFile))
        {
            var cur = File.ReadAllText(instanceUrlFile).Trim();
            if (string.Equals(cur, listenUrl, StringComparison.OrdinalIgnoreCase))
                File.Delete(instanceUrlFile);
        }
    }
    catch { }
    docService.Dispose();
    try { jobStore.Dispose(); } catch { }
});

app.Run();

// ---------------------------------------------------------------------------
// Helpers & DTOs
// ---------------------------------------------------------------------------
static object MapUploadedFileDto(UploadedFileInfo info) => new
{
    fileId = info.FileId,
    originalName = info.OriginalName,
    size = info.Size,
    category = info.Category,
    extension = info.Extension,
    probe = info.Probe,
    previewUrl = $"/api/files/original/{info.FileId}",
};

static object MapJobDto(MediaJob j, MediaJobService jobService)
{
    bool hasOriginal = !string.IsNullOrEmpty(j.FileId) && jobService.GetFile(j.FileId) != null;
    return new
    {
        jobId = j.JobId,
        fileId = j.FileId,
        originalName = j.OriginalName,
        category = j.Category,
        targetFormat = j.TargetFormat,
        originalSize = j.OriginalSize,
        outputSize = j.OutputSize,
        savingsPercent = j.SavingsPercent,
        status = j.Status,
        progress = j.Progress,
        speed = j.Speed,
        outputFileName = j.OutputFileName,
        error = j.Error,
        engineNote = j.EngineNote,
        downloadUrl = j.Status == "completed" ? $"/api/jobs/{j.JobId}/download" : null,
        originalPreviewUrl = hasOriginal ? $"/api/files/original/{j.FileId}" : null,
        outputPreviewUrl = j.Status == "completed" ? $"/api/files/output/{j.JobId}" : null,
    };
}

static IResult BuildJobsZipResult(List<string> jobIds, ToolLocator tools, MediaJobService jobService)
{
    var compressibleExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        ".txt", ".md", ".csv", ".tsv", ".json", ".xml", ".html", ".htm",
        ".tex", ".svg", ".bmp", ".tif", ".tiff", ".wav", ".srt", ".vtt", ".ass",
        ".rtf", ".doc", ".xls", ".ppt", ".eml", ".msg",
    };

    var files = jobIds
        .Select(jobService.GetJob)
        .Where(j => j?.OutputPath != null && File.Exists(j.OutputPath) && j.Status == "completed")
        .Cast<MediaJob>()
        .ToList();

    if (files.Count == 0)
        return Results.BadRequest(new { ok = false, error = "İndirilecek tamamlanmış dosya yok." });

    var zipPath = Path.Combine(tools.TempUploadsDir, $"zip_{Guid.NewGuid():N}.zip");
    try
    {
        using (var fs = File.Create(zipPath))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var j in files)
            {
                var entryName = j.OutputFileName ?? Path.GetFileName(j.OutputPath!);
                var finalName = entryName;
                int idx = 2;
                while (!usedNames.Add(finalName))
                {
                    finalName = $"{Path.GetFileNameWithoutExtension(entryName)}_{idx}{Path.GetExtension(entryName)}";
                    idx++;
                }
                var ext = Path.GetExtension(j.OutputPath!);
                var level = compressibleExts.Contains(ext) ? CompressionLevel.Optimal : CompressionLevel.NoCompression;
                zip.CreateEntryFromFile(j.OutputPath!, finalName, level);
            }
        }

        var stream = new FileStream(
            zipPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.Read | FileShare.Delete,
            65536,
            FileOptions.DeleteOnClose | FileOptions.Asynchronous);

        return Results.File(stream, "application/zip", "MedyaStudyosu_Paket.zip");
    }
    catch
    {
        try { if (File.Exists(zipPath)) File.Delete(zipPath); } catch { }
        throw;
    }
}

static int FindFreePort(int startPort, int endPort)
{
    for (int port = startPort; port <= endPort; port++)
    {
        try
        {
            using var listener = new TcpListener(IPAddress.Loopback, port);
            listener.Start();
            listener.Stop();
            return port;
        }
        catch { }
    }

    using var fallback = new TcpListener(IPAddress.Loopback, 0);
    fallback.Start();
    int osPort = ((IPEndPoint)fallback.LocalEndpoint).Port;
    fallback.Stop();
    return osPort;
}

record OpenFolderRequest(string? JobId, string? Target = "outputs");
record ZipRequest(List<string>? JobIds);
record OpenPdfByIdRequest(string? FileId);
record PdfExportRequest(JsonElement? PageOrder, JsonElement? SpanEdits, JsonElement? Annotations);
record LatexPreviewRequest(string? Latex, double FontSize = 20, string? Color = "#000000");
record BibFile(string Name, string Content);
record LatexCompileRequest(string? Source, string? FileName, bool PreviewOnly = false, List<BibFile>? BibFiles = null);
