using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace MedyaStudyosu.Services;

public sealed class DocumentService : IDisposable
{
    private readonly ToolLocator _tools;
    private static readonly UTF8Encoding Utf8NoBom = new(false);
    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = false,
    };

    private readonly SemaphoreSlim _workerLock = new(1, 1);
    private Process? _worker;
    private readonly StringBuilder _workerErr = new();
    private readonly object _workerErrLock = new();
    private bool _workerDisabled;

    public DocumentService(ToolLocator tools)
    {
        _tools = tools;
    }

    public async Task<JsonElement> RunEngineAsync(
        object payload,
        CancellationToken ct = default,
        Action<Process>? onProcessStarted = null,
        TimeSpan? timeout = null)
    {
        if (!_tools.DocEngineAvailable)
        {
            throw new InvalidOperationException("Python belge/PDF/LaTeX motoru (.venv veya engine/doc_engine.py) bulunamadı.");
        }

        var effectiveTimeout = timeout ?? TimeSpan.FromMinutes(30);
        using var timeoutCts = new CancellationTokenSource(effectiveTimeout);
        using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(ct, timeoutCts.Token);

        var id = Guid.NewGuid().ToString("N");
        var reqPath = Path.Combine(_tools.TempEngineDir, $"req_{id}.json");
        var resPath = Path.Combine(_tools.TempEngineDir, $"res_{id}.json");
        Process? proc = null;

        try
        {
            var json = JsonSerializer.Serialize(payload, JsonOpts);
            await File.WriteAllTextAsync(reqPath, json, Utf8NoBom, linkedCts.Token);

            var psi = new ProcessStartInfo
            {
                FileName = _tools.PythonExePath!,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = _tools.ProjectRoot,
            };
            psi.ArgumentList.Add(_tools.DocEngineScriptPath!);
            psi.ArgumentList.Add("--request");
            psi.ArgumentList.Add(reqPath);
            psi.ArgumentList.Add("--response");
            psi.ArgumentList.Add(resPath);
            psi.Environment["PYTHONUTF8"] = "1";
            psi.Environment["PYTHONIOENCODING"] = "utf-8";

            proc = Process.Start(psi)
                ?? throw new InvalidOperationException("Python motoru başlatılamadı.");

            onProcessStarted?.Invoke(proc);

            var stdoutTask = proc.StandardOutput.ReadToEndAsync();
            var stderrTask = proc.StandardError.ReadToEndAsync();

            try
            {
                await proc.WaitForExitAsync(linkedCts.Token);
            }
            catch (OperationCanceledException)
            {
                KillProcessSafe(proc);
                if (timeoutCts.IsCancellationRequested && !ct.IsCancellationRequested)
                {
                    var mins = Math.Max(1, (int)Math.Ceiling(effectiveTimeout.TotalMinutes));
                    throw new TimeoutException($"Belge motoru zaman aşımına uğradı ({mins} dk).");
                }
                throw;
            }

            var stdout = await stdoutTask;
            var stderr = await stderrTask;

            if (!File.Exists(resPath))
            {
                var msg = string.IsNullOrWhiteSpace(stderr) ? stdout : stderr;
                throw new InvalidOperationException($"Belge motoru yanıt üretmedi (kod {proc.ExitCode}): {msg}");
            }

            var resText = await File.ReadAllTextAsync(resPath, Utf8NoBom, ct);
            using var doc = JsonDocument.Parse(resText);
            return doc.RootElement.Clone();
        }
        finally
        {
            if (proc != null)
            {
                KillProcessSafe(proc);
                proc.Dispose();
            }
            TryDelete(reqPath);
            TryDelete(resPath);
        }
    }

    public Task<JsonElement> RunInteractiveAsync(
        object payload,
        CancellationToken ct = default,
        TimeSpan? timeout = null)
        => RunOnWorkerAsync(payload, ct, timeout ?? TimeSpan.FromSeconds(45), linkCancellation: false);

    // Batch-job path: cancelling ct kills the warm worker (it restarts on the next request); the job is not re-run.
    public Task<JsonElement> RunWorkerJobAsync(object payload, CancellationToken ct, TimeSpan timeout)
        => RunOnWorkerAsync(payload, ct, timeout, linkCancellation: true);

    // shortcut: single shared warm worker; previews may queue behind batch jobs, add a dedicated job worker if that becomes noticeable.
    private async Task<JsonElement> RunOnWorkerAsync(
        object payload,
        CancellationToken ct,
        TimeSpan effectiveTimeout,
        bool linkCancellation)
    {
        if (!_tools.DocEngineAvailable)
        {
            throw new InvalidOperationException("Python belge/PDF/LaTeX motoru (.venv veya engine/doc_engine.py) bulunamadı.");
        }

        if (_workerDisabled)
        {
            return await RunEngineAsync(payload, ct, null, effectiveTimeout);
        }

        await _workerLock.WaitAsync(ct);
        try
        {
            // Skip stale queued requests before touching the worker
            ct.ThrowIfCancellationRequested();

            var line = JsonSerializer.Serialize(payload, JsonOpts);
            for (int attempt = 0; attempt < 2; attempt++)
            {
                Process worker;
                try
                {
                    worker = EnsureWorkerLocked();
                }
                catch
                {
                    _workerDisabled = true;
                    return await RunEngineAsync(payload, ct, null, effectiveTimeout);
                }

                try
                {
                    await worker.StandardInput.WriteLineAsync(line);
                    await worker.StandardInput.FlushAsync();

                    using var timeoutCts = new CancellationTokenSource(effectiveTimeout);
                    using var readCts = linkCancellation
                        ? CancellationTokenSource.CreateLinkedTokenSource(ct, timeoutCts.Token)
                        : null;
                    var responseLine = await worker.StandardOutput.ReadLineAsync((readCts ?? timeoutCts).Token);
                    if (responseLine == null)
                    {
                        KillWorkerLocked();
                        if (attempt == 0) continue;
                        var err = GetWorkerErrTail();
                        throw new InvalidOperationException($"Belge motoru (serve) beklenmedik şekilde kapandı: {err}");
                    }

                    using var doc = JsonDocument.Parse(responseLine);
                    return doc.RootElement.Clone();
                }
                catch (OperationCanceledException)
                {
                    KillWorkerLocked();
                    if (linkCancellation && ct.IsCancellationRequested)
                        throw new OperationCanceledException(ct);
                    throw new TimeoutException($"Belge motoru zaman aşımına uğradı ({Math.Max(1, (int)Math.Ceiling(effectiveTimeout.TotalSeconds))} sn).");
                }
                catch (IOException)
                {
                    KillWorkerLocked();
                    if (attempt == 0) continue;
                    throw;
                }
                catch (ObjectDisposedException)
                {
                    KillWorkerLocked();
                    if (attempt == 0) continue;
                    throw;
                }
                catch (JsonException)
                {
                    KillWorkerLocked();
                    if (attempt == 0) continue;
                    var err = GetWorkerErrTail();
                    throw new InvalidOperationException($"Belge motoru geçersiz JSON yanıtı döndürdü: {err}");
                }
            }

            throw new InvalidOperationException("Belge motoru yanıt vermedi.");
        }
        finally
        {
            _workerLock.Release();
        }
    }

    private Process EnsureWorkerLocked()
    {
        if (_worker is { HasExited: false })
            return _worker;

        KillWorkerLocked();
        lock (_workerErrLock)
        {
            _workerErr.Clear();
        }

        var psi = new ProcessStartInfo
        {
            FileName = _tools.PythonExePath!,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardInputEncoding = Utf8NoBom,
            StandardOutputEncoding = Utf8NoBom,
            StandardErrorEncoding = Utf8NoBom,
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = _tools.ProjectRoot,
        };
        psi.ArgumentList.Add(_tools.DocEngineScriptPath!);
        psi.ArgumentList.Add("--serve");
        psi.Environment["PYTHONUTF8"] = "1";
        psi.Environment["PYTHONIOENCODING"] = "utf-8";

        var proc = Process.Start(psi)
            ?? throw new InvalidOperationException("Python serve işçisi başlatılamadı.");

        proc.ErrorDataReceived += (_, e) =>
        {
            if (e.Data == null) return;
            lock (_workerErrLock)
            {
                _workerErr.AppendLine(e.Data);
                if (_workerErr.Length > 4096)
                {
                    _workerErr.Remove(0, _workerErr.Length - 4096);
                }
            }
        };
        proc.BeginErrorReadLine();
        _worker = proc;
        return proc;
    }

    private string GetWorkerErrTail()
    {
        lock (_workerErrLock)
        {
            return _workerErr.ToString().Trim();
        }
    }

    private void KillWorkerLocked()
    {
        if (_worker == null) return;
        try
        {
            KillProcessSafe(_worker);
            _worker.Dispose();
        }
        catch { }
        _worker = null;
    }

    public void Dispose()
    {
        try
        {
            if (_workerLock.Wait(TimeSpan.FromSeconds(2)))
            {
                try { KillWorkerLocked(); }
                finally { _workerLock.Release(); }
            }
            else
            {
                KillWorkerLocked();
            }
        }
        catch
        {
            KillWorkerLocked();
        }
    }

    private static void KillProcessSafe(Process proc)
    {
        try
        {
            if (!proc.HasExited)
                proc.Kill(entireProcessTree: true);
        }
        catch { }
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch { }
    }
}
