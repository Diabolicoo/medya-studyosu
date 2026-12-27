using System.Diagnostics;
using System.Text.Json;

namespace MedyaStudyosu.Services;

public sealed class ToolLocator
{
    public string ProjectRoot { get; }
    public string WwwRootPath { get; }
    public string OutputsDir { get; }
    public string DataDir { get; }
    public string WatchDir { get; }
    public string WatchProcessedDir { get; }
    public string TempUploadsDir { get; }
    public string PdfSessionsDir { get; }
    public string TempEngineDir { get; }
    public string? FfmpegPath { get; }
    public string? FfprobePath { get; }
    public string? PythonExePath { get; }
    public string? DocEngineScriptPath { get; }

    public bool FfmpegAvailable => !string.IsNullOrEmpty(FfmpegPath) && File.Exists(FfmpegPath);
    public bool FfprobeAvailable => !string.IsNullOrEmpty(FfprobePath) && File.Exists(FfprobePath);
    public bool DocEngineAvailable =>
        !string.IsNullOrEmpty(PythonExePath) && File.Exists(PythonExePath) &&
        !string.IsNullOrEmpty(DocEngineScriptPath) && File.Exists(DocEngineScriptPath);

    public ToolLocator(string? customWorkRoot = null, string? customProjectRoot = null)
    {
        ProjectRoot = !string.IsNullOrWhiteSpace(customProjectRoot)
            ? Path.GetFullPath(customProjectRoot)
            : ResolveProjectRoot();
        var workRoot = !string.IsNullOrWhiteSpace(customWorkRoot)
            ? Path.GetFullPath(customWorkRoot)
            : ProjectRoot;

        WwwRootPath = ResolveSubPath(ProjectRoot, "wwwroot");
        OutputsDir = Path.Combine(workRoot, "Ciktilar");
        DataDir = Path.Combine(workRoot, "data");
        WatchDir = Path.Combine(workRoot, "Izlenen");
        WatchProcessedDir = Path.Combine(WatchDir, "Islenenler");
        TempUploadsDir = Path.Combine(workRoot, "temp_uploads");
        PdfSessionsDir = Path.Combine(TempUploadsDir, "pdf_sessions");
        TempEngineDir = Path.Combine(TempUploadsDir, "engine_ipc");

        Directory.CreateDirectory(OutputsDir);
        Directory.CreateDirectory(DataDir);
        Directory.CreateDirectory(WatchDir);
        Directory.CreateDirectory(WatchProcessedDir);
        Directory.CreateDirectory(TempUploadsDir);
        Directory.CreateDirectory(PdfSessionsDir);
        Directory.CreateDirectory(TempEngineDir);

        FfmpegPath = ResolveBinary("ffmpeg.exe", ProjectRoot, "MEDYA_FFMPEG_PATH", "FFMPEG_PATH");
        FfprobePath = ResolveBinary("ffprobe.exe", ProjectRoot, "MEDYA_FFPROBE_PATH", "FFPROBE_PATH");
        DocEngineScriptPath = ResolveDocEngineScript();
        PythonExePath = FindPythonExecutable(ProjectRoot);
    }

    private static string ResolveProjectRoot()
    {
        var candidates = new[]
        {
            AppContext.BaseDirectory,
            Directory.GetCurrentDirectory(),
            Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..")),
            Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..")),
            Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..")),
        };

        foreach (var dir in candidates)
        {
            if (Directory.Exists(Path.Combine(dir, ".venv")) &&
                File.Exists(Path.Combine(dir, "engine", "doc_engine.py")))
            {
                return Path.GetFullPath(dir);
            }
        }

        foreach (var dir in candidates)
        {
            if (File.Exists(Path.Combine(dir, "engine", "doc_engine.py")) &&
                Directory.Exists(Path.Combine(dir, "wwwroot")))
            {
                return Path.GetFullPath(dir);
            }
        }

        return Path.GetFullPath(AppContext.BaseDirectory);
    }

    private static string ResolveSubPath(string root, string folder)
    {
        var baseDirSub = Path.Combine(AppContext.BaseDirectory, folder);
        if (Directory.Exists(baseDirSub))
            return baseDirSub;
        var rootSub = Path.Combine(root, folder);
        return rootSub;
    }

    private string? ResolveDocEngineScript()
    {
        var paths = new[]
        {
            Path.Combine(ProjectRoot, "engine", "doc_engine.py"),
            Path.Combine(AppContext.BaseDirectory, "engine", "doc_engine.py"),
        };
        return paths.FirstOrDefault(File.Exists);
    }

    private static string? FindPythonExecutable(string projectRoot)
    {
        var venvCandidates = new[]
        {
            Path.Combine(projectRoot, ".venv", "Scripts", "python.exe"),
            Path.Combine(AppContext.BaseDirectory, ".venv", "Scripts", "python.exe"),
            Path.Combine(AppContext.BaseDirectory, "..", ".venv", "Scripts", "python.exe"),
        };
        foreach (var c in venvCandidates)
        {
            if (File.Exists(c))
                return Path.GetFullPath(c);
        }

        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var pyDir = Path.Combine(localAppData, "Python");
        if (Directory.Exists(pyDir))
        {
            var found = Directory.GetFiles(pyDir, "python.exe", SearchOption.AllDirectories)
                .OrderByDescending(x => x, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();
            if (found != null)
                return found;
        }

        var pathPy = FindOnPath("python.exe");
        if (pathPy != null && !pathPy.Contains("WindowsApps", StringComparison.OrdinalIgnoreCase))
            return pathPy;

        return null;
    }

    internal static string? ResolveBinary(string exeName, string projectRoot, string? envPrimary = null, string? envSecondary = null)
    {
        // 1. Environment variable override (accepts full file path or containing directory)
        foreach (var envName in new[] { envPrimary, envSecondary })
        {
            if (string.IsNullOrWhiteSpace(envName)) continue;
            var raw = Environment.GetEnvironmentVariable(envName);
            if (string.IsNullOrWhiteSpace(raw)) continue;
            var trimmed = raw.Trim().Trim('"');
            try
            {
                if (File.Exists(trimmed))
                    return Path.GetFullPath(trimmed);
                var inDir = Path.Combine(trimmed, exeName);
                if (File.Exists(inDir))
                    return Path.GetFullPath(inDir);
            }
            catch { }
        }

        // 2. Project-local directory
        var localCandidates = new[]
        {
            Path.Combine(projectRoot, "tools", exeName),
            Path.Combine(AppContext.BaseDirectory, "tools", exeName),
            Path.Combine(projectRoot, exeName),
        };
        foreach (var c in localCandidates)
        {
            try
            {
                if (File.Exists(c))
                    return Path.GetFullPath(c);
            }
            catch { }
        }

        // 3. PATH
        var onPath = FindOnPath(exeName);
        if (!string.IsNullOrEmpty(onPath))
            return onPath;

        // 4. WinGet Packages fallback (Windows)
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var wingetPkgs = Path.Combine(localAppData, "Microsoft", "WinGet", "Packages");
        if (Directory.Exists(wingetPkgs))
        {
            try
            {
                var dirs = Directory.GetDirectories(wingetPkgs, "*FFmpeg*");
                foreach (var d in dirs)
                {
                    var match = Directory.GetFiles(d, exeName, SearchOption.AllDirectories).FirstOrDefault();
                    if (match != null)
                        return match;
                }
            }
            catch
            {
                // Ignore enumeration errors
            }
        }

        return null;
    }

    private static string? FindOnPath(string exeName)
    {
        var pathEnv = Environment.GetEnvironmentVariable("PATH");
        if (string.IsNullOrWhiteSpace(pathEnv))
            return null;

        foreach (var dir in pathEnv.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries))
        {
            try
            {
                var candidate = Path.Combine(dir.Trim(), exeName);
                if (File.Exists(candidate))
                    return candidate;
            }
            catch
            {
                // Ignore invalid path entries
            }
        }

        return null;
    }

    public void CleanTempOnStartup()
    {
        try
        {
            if (Directory.Exists(TempUploadsDir))
            {
                foreach (var file in Directory.GetFiles(TempUploadsDir))
                {
                    try { File.Delete(file); } catch { }
                }
                foreach (var dir in Directory.GetDirectories(TempUploadsDir))
                {
                    try { Directory.Delete(dir, recursive: true); } catch { }
                }
            }
        }
        catch { }

        Directory.CreateDirectory(TempUploadsDir);
        Directory.CreateDirectory(PdfSessionsDir);
        Directory.CreateDirectory(TempEngineDir);
    }

    public string GetUniqueOutputPath(string stem, string extension, bool addSuffix = true)
    {
        var ext = extension.StartsWith('.') ? extension.ToLowerInvariant() : "." + extension.ToLowerInvariant();
        var invalid = Path.GetInvalidFileNameChars();
        var cleanStem = new string(stem.Select(ch => invalid.Contains(ch) ? '_' : ch).ToArray()).Trim();
        if (string.IsNullOrWhiteSpace(cleanStem))
            cleanStem = "dosya";
        if (cleanStem.Length > 100)
            cleanStem = cleanStem[..100];

        var firstBase = addSuffix ? $"{cleanStem}_studyo" : cleanStem;
        var candidate = Path.Combine(OutputsDir, $"{firstBase}{ext}");
        if (!File.Exists(candidate))
            return candidate;

        for (var i = 2; i < 9999; i++)
        {
            candidate = Path.Combine(OutputsDir, $"{firstBase}_{i}{ext}");
            if (!File.Exists(candidate))
                return candidate;
        }

        return Path.Combine(OutputsDir, $"{cleanStem}_{Guid.NewGuid():N}{ext}");
    }

    public bool IsPathInside(string root, string fullPath)
    {
        var normalizedRoot = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        var normalizedTarget = Path.GetFullPath(fullPath);
        return normalizedTarget.StartsWith(normalizedRoot, StringComparison.OrdinalIgnoreCase);
    }

    public bool IsPathInsideOutputs(string fullPath) => IsPathInside(OutputsDir, fullPath);
}
