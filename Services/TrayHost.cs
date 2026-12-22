using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace MedyaStudyosu.Services;

public sealed class TrayHost : IDisposable
{
    private readonly string _url;
    private readonly ToolLocator _tools;
    private readonly MediaJobService _jobs;
    private readonly Action _onExitRequested;
    private Thread? _thread;
    private TrayAppContext? _context;
    private int _disposed;

    public TrayHost(string url, ToolLocator tools, MediaJobService jobs, Action onExitRequested)
    {
        _url = url;
        _tools = tools;
        _jobs = jobs;
        _onExitRequested = onExitRequested;
    }

    public void Start()
    {
        if (!OperatingSystem.IsWindows()) return;
        if (_thread != null) return;

        var ready = new ManualResetEventSlim(false);
        _thread = new Thread(() =>
        {
            try
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                _context = new TrayAppContext(_url, _tools, _jobs, _onExitRequested);
                ready.Set();
                Application.Run(_context);
            }
            catch
            {
                ready.Set();
            }
        })
        {
            IsBackground = true,
            Name = "MedyaStudyosuTray",
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        ready.Wait(TimeSpan.FromSeconds(3));
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
        try
        {
            _context?.ShutdownFromOutside();
            _thread?.Join(TimeSpan.FromSeconds(2));
        }
        catch { }
    }

    private sealed class TrayAppContext : ApplicationContext
    {
        private readonly string _url;
        private readonly ToolLocator _tools;
        private readonly MediaJobService _jobs;
        private readonly Action _onExitRequested;
        private readonly NotifyIcon _notifyIcon;
        private readonly ContextMenuStrip _menu;
        private readonly Font _boldFont;
        private readonly System.Windows.Forms.Timer _statusTimer;
        private readonly Control _invoker;
        private readonly Icon _icon;
        private bool _ownsIcon;
        private bool _exiting;

        public TrayAppContext(string url, ToolLocator tools, MediaJobService jobs, Action onExitRequested)
        {
            _url = url;
            _tools = tools;
            _jobs = jobs;
            _onExitRequested = onExitRequested;

            _invoker = new Control();
            _ = _invoker.Handle; // Force handle creation on STA thread

            _icon = LoadIcon(tools, out _ownsIcon);

            _menu = new ContextMenuStrip();
            _boldFont = new Font(_menu.Font, FontStyle.Bold);
            var openItem = new ToolStripMenuItem("Arayüzü Aç", null, (_, _) => OpenUrl(_url))
            {
                Font = _boldFont,
            };
            var outItem = new ToolStripMenuItem("Çıktı Klasörünü Aç", null, (_, _) => OpenFolder(_tools.OutputsDir));
            var watchItem = new ToolStripMenuItem("İzlenen Klasörü Aç", null, (_, _) => OpenFolder(_tools.WatchDir));
            var infoItem = new ToolStripMenuItem($"Sunucu: {_url}") { Enabled = false };
            var exitItem = new ToolStripMenuItem("Çıkış (Uygulamayı Kapat)", null, (_, _) => RequestExit());

            _menu.Items.Add(openItem);
            _menu.Items.Add(outItem);
            _menu.Items.Add(watchItem);
            _menu.Items.Add(new ToolStripSeparator());
            _menu.Items.Add(infoItem);
            _menu.Items.Add(new ToolStripSeparator());
            _menu.Items.Add(exitItem);

            _notifyIcon = new NotifyIcon
            {
                Icon = _icon,
                ContextMenuStrip = _menu,
                Text = ClampTooltip("Medya & Belge Stüdyosu — Hazır"),
                Visible = true,
            };
            _notifyIcon.DoubleClick += (_, _) => OpenUrl(_url);

            _statusTimer = new System.Windows.Forms.Timer { Interval = 2000 };
            _statusTimer.Tick += (_, _) => UpdateTooltip();
            _statusTimer.Start();
        }

        private void UpdateTooltip()
        {
            try
            {
                int active = _jobs.GetActiveJobCount();
                string msg = active > 0
                    ? $"Medya Stüdyosu — {active} işlem sürüyor"
                    : "Medya & Belge Stüdyosu — Hazır";
                _notifyIcon.Text = ClampTooltip(msg);
            }
            catch { }
        }

        private static string ClampTooltip(string text) =>
            text.Length > 63 ? text[..63] : text;

        private void RequestExit()
        {
            if (_exiting) return;
            _exiting = true;
            CleanupTray();
            try { _onExitRequested(); } catch { }
            ExitThread();
        }

        public void ShutdownFromOutside()
        {
            if (_invoker.IsDisposed) return;
            try
            {
                if (_invoker.InvokeRequired)
                {
                    _invoker.BeginInvoke(new Action(() =>
                    {
                        if (_exiting) return;
                        _exiting = true;
                        CleanupTray();
                        ExitThread();
                    }));
                }
                else
                {
                    if (_exiting) return;
                    _exiting = true;
                    CleanupTray();
                    ExitThread();
                }
            }
            catch { }
        }

        private void CleanupTray()
        {
            try { _statusTimer.Stop(); _statusTimer.Dispose(); } catch { }
            try { _notifyIcon.Visible = false; _notifyIcon.Dispose(); } catch { }
            try { _menu.Dispose(); } catch { }
            try { _boldFont.Dispose(); } catch { }
            try { _invoker.Dispose(); } catch { }
            if (_ownsIcon)
            {
                try { _icon.Dispose(); } catch { }
            }
        }

        private static Icon LoadIcon(ToolLocator tools, out bool ownsIcon)
        {
            ownsIcon = false;
            var candidates = new[]
            {
                Path.Combine(AppContext.BaseDirectory, "app.ico"),
                Path.Combine(tools.ProjectRoot, "app.ico"),
            };
            foreach (var p in candidates)
            {
                try
                {
                    if (File.Exists(p))
                    {
                        ownsIcon = true;
                        return new Icon(p);
                    }
                }
                catch { }
            }

            try
            {
                var exePath = Environment.ProcessPath;
                if (!string.IsNullOrEmpty(exePath) && File.Exists(exePath))
                {
                    var extracted = Icon.ExtractAssociatedIcon(exePath);
                    if (extracted != null)
                    {
                        ownsIcon = true;
                        return extracted;
                    }
                }
            }
            catch { }

            return SystemIcons.Application;
        }

        private static void OpenUrl(string url)
        {
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
        }

        private static void OpenFolder(string folder)
        {
            try
            {
                Directory.CreateDirectory(folder);
                var psi = new ProcessStartInfo { FileName = "explorer.exe", UseShellExecute = false };
                psi.ArgumentList.Add(folder);
                Process.Start(psi);
            }
            catch { }
        }
    }
}
