using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PptReviewHost
{
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        private static readonly object StdoutLock = new object();
        private static StreamReader _stdinReader;
        private static StreamWriter _stdoutWriter;

        [STAThread]
        private static int Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }
            var utf8NoBom = new UTF8Encoding(false);
            _stdinReader = new StreamReader(Console.OpenStandardInput(), utf8NoBom);
            _stdoutWriter = new StreamWriter(Console.OpenStandardOutput(), utf8NoBom) { AutoFlush = true };

            string uiDir = null;
            string title = "PPT 审阅批注 · 0 端口桌面版";
            int width = 1180;
            int height = 780;
            int autoCloseMs = 0;

            for (int i = 0; i < args.Length; i++)
            {
                if (args[i] == "--ui-dir" && i + 1 < args.Length)
                {
                    uiDir = args[++i];
                }
                else if (args[i] == "--title" && i + 1 < args.Length)
                {
                    title = args[++i];
                }
                else if (args[i] == "--width" && i + 1 < args.Length)
                {
                    int.TryParse(args[++i], out width);
                }
                else if (args[i] == "--height" && i + 1 < args.Length)
                {
                    int.TryParse(args[++i], out height);
                }
                else if (args[i] == "--auto-close-ms" && i + 1 < args.Length)
                {
                    int.TryParse(args[++i], out autoCloseMs);
                }
            }

            if (string.IsNullOrEmpty(uiDir) || !Directory.Exists(uiDir))
            {
                Console.Error.WriteLine("Missing or invalid --ui-dir");
                return 2;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            var form = new ReviewForm(Path.GetFullPath(uiDir), title, width, height, autoCloseMs);
            Application.Run(form);
            return 0;
        }

        internal static void WriteStdoutLine(string line)
        {
            lock (StdoutLock)
            {
                _stdoutWriter.WriteLine(line);
                _stdoutWriter.Flush();
            }
        }

        internal static string ReadStdinLine()
        {
            return _stdinReader.ReadLine();
        }
    }

    internal sealed class ReviewForm : Form
    {
        private readonly string _uiDir;
        private readonly WebView2 _webView;
        private readonly int _autoCloseMs;
        private bool _ready;
        private System.Windows.Forms.Timer _autoCloseTimer;

        public ReviewForm(string uiDir, string title, int width, int height, int autoCloseMs)
        {
            _uiDir = uiDir;
            _autoCloseMs = autoCloseMs;

            Text = title;
            Width = Math.Max(420, width);
            Height = Math.Max(480, height);
            MinimumSize = new Size(340, 420);
            StartPosition = FormStartPosition.CenterScreen;

            _webView = new WebView2
            {
                Dock = DockStyle.Fill
            };
            Controls.Add(_webView);

            Load += OnFormLoad;
            FormClosed += OnFormClosed;
        }

        private async void OnFormLoad(object sender, EventArgs e)
        {
            try
            {
                string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                string profileDir = Path.Combine(localAppData, "ppt-review", "webview2-profile");
                Directory.CreateDirectory(profileDir);

                var env = await CoreWebView2Environment.CreateAsync(null, profileDir);
                await _webView.EnsureCoreWebView2Async(env);

                var core = _webView.CoreWebView2;
                core.Settings.AreDefaultContextMenusEnabled = true;
                core.Settings.AreDevToolsEnabled = true;
                core.Settings.IsStatusBarEnabled = false;
                core.Settings.IsZoomControlEnabled = false;

                // Pure in-process virtual host mapping: ZERO TCP/UDP ports opened!
                core.SetVirtualHostNameToFolderMapping(
                    "pptreview.local",
                    _uiDir,
                    CoreWebView2HostResourceAccessKind.Allow
                );

                core.WebMessageReceived += (s, args) =>
                {
                    try
                    {
                        string raw = args.TryGetWebMessageAsString();
                        if (!string.IsNullOrEmpty(raw))
                        {
                            Program.WriteStdoutLine(raw);
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("WebMessageReceived error: " + ex.Message);
                    }
                };

                _ready = true;
                StartStdinReader();
                Program.WriteStdoutLine("{\"type\":\"host.ready\"}");
                core.Navigate("https://pptreview.local/index.html");

                if (_autoCloseMs > 0)
                {
                    _autoCloseTimer = new System.Windows.Forms.Timer { Interval = _autoCloseMs };
                    _autoCloseTimer.Tick += (s, ev) =>
                    {
                        _autoCloseTimer.Stop();
                        Close();
                    };
                    _autoCloseTimer.Start();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("WebView2 init failed: " + ex);
                MessageBox.Show(
                    "无法初始化 Edge WebView2 窗口：" + ex.Message,
                    "PPT 审阅批注",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                Close();
            }
        }

        private void StartStdinReader()
        {
            var thread = new Thread(() =>
            {
                try
                {
                    string line;
                    while ((line = Program.ReadStdinLine()) != null)
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        string captured = line;
                        if (IsDisposed || !IsHandleCreated) break;
                        try
                        {
                            BeginInvoke((Action)(() =>
                            {
                                if (_ready && !IsDisposed && _webView.CoreWebView2 != null)
                                {
                                    _webView.CoreWebView2.PostWebMessageAsJson(captured);
                                }
                            }));
                        }
                        catch
                        {
                            break;
                        }
                    }
                }
                catch { }
                finally
                {
                    try
                    {
                        if (!IsDisposed && IsHandleCreated)
                        {
                            BeginInvoke((Action)(() => Close()));
                        }
                    }
                    catch { }
                }
            })
            {
                IsBackground = true
            };
            thread.Start();
        }

        private void OnFormClosed(object sender, FormClosedEventArgs e)
        {
            try
            {
                if (_autoCloseTimer != null) _autoCloseTimer.Dispose();
                Program.WriteStdoutLine("{\"type\":\"host.closed\"}");
            }
            catch { }
        }
    }
}
