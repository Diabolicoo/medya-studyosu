using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace MedyaStudyosu.Services;

public sealed class DesktopShellHost : IDisposable
{
    private readonly string _url;
    private readonly ToolLocator _tools;
    private readonly MediaJobService _jobs;
    private readonly WatchFolderService _watch;
    private readonly bool _startMinimized;
    private readonly Action _onExitRequested;
    private Thread? _thread;
    private ShellAppContext? _context;
    private int _disposed;

    public DesktopShellHost(
        string url,
        ToolLocator tools,
        MediaJobService jobs,
        WatchFolderService watch,
        bool startMinimized,
        Action onExitRequested)
    {
        _url = url;
        _tools = tools;
        _jobs = jobs;
        _watch = watch;
        _startMinimized = startMinimized;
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
                Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
                _context = new ShellAppContext(_url, _tools, _jobs, _watch, _startMinimized, _onExitRequested);
                ready.Set();
                Application.Run(_context);
            }
            catch
            {
                ready.Set();
            }
        })
        {
            IsBackground = false,
            Name = "MedyaStudyosuDesktopUI",
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        ready.Wait(TimeSpan.FromSeconds(5));
    }

    public void ShowMainWindow()
    {
        try
        {
            _context?.ShowAndFocusFromOutside();
        }
        catch { }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
        try
        {
            _context?.ShutdownFromOutside();
            _thread?.Join(TimeSpan.FromSeconds(3));
        }
        catch { }
    }

    private sealed class ShellAppContext : ApplicationContext
    {
        [DllImport("dwmapi.dll", PreserveSig = true)]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly string _url;
        private readonly ToolLocator _tools;
        private readonly MediaJobService _jobs;
        private readonly WatchFolderService _watch;
        private readonly Action _onExitRequested;
        private readonly Form _mainForm;
        private readonly WebView2 _webView;
        private readonly NotifyIcon _notifyIcon;
        private readonly ContextMenuStrip _menu;
        private readonly System.Windows.Forms.Timer _statusTimer;
        private readonly Icon _icon;
        private bool _ownsIcon;
        private bool _forceExit;
        private bool _balloonShown;

        public ShellAppContext(
            string url,
            ToolLocator tools,
            MediaJobService jobs,
            WatchFolderService watch,
            bool startMinimized,
            Action onExitRequested)
        {
            _url = url;
            _tools = tools;
            _jobs = jobs;
            _watch = watch;
            _onExitRequested = onExitRequested;

            _icon = LoadIcon(tools, out _ownsIcon);

            _mainForm = new Form
            {
                Text = "Medya & Belge Stüdyosu",
                Size = new Size(1380, 880),
                MinimumSize = new Size(960, 620),
                StartPosition = FormStartPosition.CenterScreen,
                BackColor = Color.FromArgb(11, 15, 25),
                Icon = _icon,
            };

            _webView = new WebView2
            {
                Dock = DockStyle.Fill,
                DefaultBackgroundColor = Color.FromArgb(255, 11, 15, 25),
            };
            _mainForm.Controls.Add(_webView);

            _mainForm.HandleCreated += (_, _) => ApplyDarkTitleBar(_mainForm.Handle);
            _mainForm.Shown += async (_, _) => await InitWebViewAsync();
            _mainForm.FormClosing += OnFormClosing;

            // Force handle creation so InvokeRequired / BeginInvoke always work
            _ = _mainForm.Handle;

            _menu = new ContextMenuStrip();
            var showItem = new ToolStripMenuItem("Pencereyi Göster", null, (_, _) => ShowAndFocus())
            {
                Font = new Font(_menu.Font, FontStyle.Bold),
            };
            var outItem = new ToolStripMenuItem("Çıktı Klasörünü Aç", null, (_, _) => OpenFolder(_tools.OutputsDir));
            var watchItem = new ToolStripMenuItem("İzlenen Klasörü Aç", null, (_, _) => OpenFolder(_tools.WatchDir));
            var exitItem = new ToolStripMenuItem("Çıkış (Uygulamayı Kapat)", null, (_, _) => RequestExit());

            _menu.Items.Add(showItem);
            _menu.Items.Add(outItem);
            _menu.Items.Add(watchItem);
            _menu.Items.Add(new ToolStripSeparator());
            _menu.Items.Add(exitItem);

            _notifyIcon = new NotifyIcon
            {
                Icon = _icon,
                ContextMenuStrip = _menu,
                Text = ClampTooltip("Medya & Belge Stüdyosu — Hazır"),
                Visible = true,
            };
            _notifyIcon.DoubleClick += (_, _) => ShowAndFocus();

            _statusTimer = new System.Windows.Forms.Timer { Interval = 2000 };
            _statusTimer.Tick += (_, _) => UpdateTooltip();
            _statusTimer.Start();

            if (startMinimized)
            {
                _ = InitWebViewAsync();
            }
            else
            {
                _mainForm.Show();
            }
        }

        private async Task InitWebViewAsync()
        {
            if (_webView.CoreWebView2 != null) return;
            try
            {
                var profileDir = Path.Combine(_tools.DataDir, "webview2_profile");
                Directory.CreateDirectory(profileDir);
                var env = await CoreWebView2Environment.CreateAsync(null, profileDir);
                await _webView.EnsureCoreWebView2Async(env);

                var settings = _webView.CoreWebView2.Settings;
                settings.IsStatusBarEnabled = false;
                settings.AreDefaultContextMenusEnabled = true;

                _webView.CoreWebView2.NewWindowRequested += (_, e) =>
                {
                    e.Handled = true;
                    if (!string.IsNullOrEmpty(e.Uri))
                    {
                        _webView.CoreWebView2?.Navigate(e.Uri);
                    }
                };

                _webView.CoreWebView2.Navigate(_url);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Yerel masaüstü penceresi başlatılamadı (WebView2):\n{ex.Message}",
                    "Medya & Belge Stüdyosu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void OnFormClosing(object? sender, FormClosingEventArgs e)
        {
            if (_forceExit) return;
            if (e.CloseReason == CloseReason.UserClosing)
            {
                if (_jobs.GetActiveJobCount() > 0 || _watch.IsEnabled)
                {
                    e.Cancel = true;
                    _mainForm.Hide();
                    if (!_balloonShown)
                    {
                        _balloonShown = true;
                        try
                        {
                            _notifyIcon.ShowBalloonTip(
                                2500,
                                "Medya & Belge Stüdyosu",
                                "Devam eden işlem veya izlenen klasör aktif olduğu için arka planda çalışıyor.",
                                ToolTipIcon.Info);
                        }
                        catch { }
                    }
                    return;
                }

                e.Cancel = true;
                RequestExit();
            }
        }

        private void ShowAndFocus()
        {
            try
            {
                if (!_mainForm.Visible)
                {
                    _mainForm.Show();
                }
                if (_mainForm.WindowState == FormWindowState.Minimized)
                {
                    _mainForm.WindowState = FormWindowState.Normal;
                }
                _mainForm.BringToFront();
                _mainForm.Activate();
                if (_webView.CoreWebView2 == null)
                {
                    _ = InitWebViewAsync();
                }
            }
            catch { }
        }

        public void ShowAndFocusFromOutside()
        {
            if (_mainForm.IsDisposed) return;
            try
            {
                if (_mainForm.InvokeRequired)
                    _mainForm.BeginInvoke(new Action(ShowAndFocus));
                else
                    ShowAndFocus();
            }
            catch { }
        }

        private void RequestExit()
        {
            if (_forceExit) return;
            _forceExit = true;
            CleanupShell();
            try { _onExitRequested(); } catch { }
            ExitThread();
        }

        public void ShutdownFromOutside()
        {
            if (_mainForm.IsDisposed) return;
            try
            {
                if (_mainForm.InvokeRequired)
                {
                    _mainForm.BeginInvoke(new Action(() =>
                    {
                        if (_forceExit) return;
                        _forceExit = true;
                        CleanupShell();
                        ExitThread();
                    }));
                }
                else
                {
                    if (_forceExit) return;
                    _forceExit = true;
                    CleanupShell();
                    ExitThread();
                }
            }
            catch { }
        }

        private void CleanupShell()
        {
            try { _statusTimer.Stop(); _statusTimer.Dispose(); } catch { }
            try { _notifyIcon.Visible = false; _notifyIcon.Dispose(); } catch { }
            try { _menu.Dispose(); } catch { }
            try { _webView.Dispose(); } catch { }
            try { _mainForm.Close(); _mainForm.Dispose(); } catch { }
            if (_ownsIcon)
            {
                try { _icon.Dispose(); } catch { }
            }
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

        private static void ApplyDarkTitleBar(IntPtr hwnd)
        {
            try
            {
                int dark = 1;
                DwmSetWindowAttribute(hwnd, 20, ref dark, sizeof(int));
            }
            catch { }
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
