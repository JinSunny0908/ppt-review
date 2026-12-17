using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace PptReview.OfficeCompanion
{
    internal static class TrayProgram
    {
        private const string MutexName = "Local\\PptReviewOfficeTrayDaemon_v1";

        [STAThread]
        private static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // Fast zero-UI CLI modes for scripting, verification, or Ribbon delegation
            if (args != null && args.Length >= 2)
            {
                string cmd = (args[0] ?? "").Trim().ToLowerInvariant();
                string deckPath = args[1];
                bool includeNotes = true;
                string scope = "comments";
                for (int i = 2; i < args.Length; i++)
                {
                    if (string.Equals(args[i], "--no-notes", StringComparison.OrdinalIgnoreCase))
                        includeNotes = false;
                    else if (string.Equals(args[i], "--scope", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                        scope = (args[++i] ?? "comments").Trim().ToLowerInvariant();
                }

                if (cmd == "--extract" || cmd == "--sync")
                {
                    try
                    {
                        var res = PptNotesExtractor.SyncToCommentsJson(deckPath, includeNotes);
                        try { Console.OutputEncoding = Encoding.UTF8; } catch { }
                        Console.WriteLine(string.Format(
                            "{{\"ok\":true,\"deckPath\":\"{0}\",\"commentsPath\":\"{1}\",\"slides\":{2},\"comments\":{3},\"openComments\":{4},\"notes\":{5},\"openNotes\":{6},\"elapsedMs\":{7}}}",
                            EscapeJson(res.DeckPath),
                            EscapeJson(res.CommentsPath),
                            res.SlideCount,
                            res.TotalComments,
                            res.OpenComments,
                            res.TotalNotes,
                            res.OpenNotes,
                            res.ElapsedMs));
                        return 0;
                    }
                    catch (Exception ex)
                    {
                        try { Console.Error.WriteLine(ex.Message); } catch { }
                        return 1;
                    }
                }

                if (cmd == "--copy-ai")
                {
                    try
                    {
                        var res = PptNotesExtractor.SyncToCommentsJson(deckPath, includeNotes);
                        string prompt = scope == "notes" ? res.PromptNotesOnly : scope == "all" ? res.PromptAll : res.PromptCommentsOnly;
                        int cnt = scope == "notes" ? res.OpenNotes : scope == "all" ? (res.OpenComments + res.OpenNotes) : res.OpenComments;
                        Clipboard.SetText(prompt);
                        try { Console.OutputEncoding = Encoding.UTF8; } catch { }
                        Console.WriteLine("COPIED:" + scope + ":" + cnt);
                        return 0;
                    }
                    catch (Exception ex)
                    {
                        try { Console.Error.WriteLine(ex.Message); } catch { }
                        return 1;
                    }
                }
            }

            bool createdNew;
            using (var mutex = new Mutex(true, MutexName, out createdNew))
            {
                if (!createdNew)
                {
                    // Already running in background tray; exit quietly so clicking Ribbon button never duplicates icon
                    return 0;
                }

                string initialDeck = (args != null && args.Length == 1 && File.Exists(args[0])) ? args[0] : null;
                using (var ctx = new TrayDaemonContext(initialDeck))
                {
                    Application.Run(ctx);
                }
            }
            return 0;
        }

        private static string EscapeJson(string s)
        {
            return (s ?? "").Replace("\\", "\\\\").Replace("\"", "\\\"");
        }
    }

    internal sealed class TrayDaemonContext : ApplicationContext
    {
        private readonly NotifyIcon _trayIcon;
        private readonly ToolStripMenuItem _miStatus;
        private readonly ToolStripMenuItem _miSyncNow;
        private readonly ToolStripMenuItem _miCopyComments;
        private readonly ToolStripMenuItem _miCopyNotes;
        private readonly ToolStripMenuItem _miCopyAll;
        private readonly ToolStripMenuItem _miOpenJson;
        private readonly ToolStripMenuItem _miReveal;
        private readonly ToolStripMenuItem _miOpenStandalone;
        private readonly ToolStripMenuItem _miHotReload;
        private readonly ToolStripMenuItem _miAutoWatch;
        private readonly ToolStripMenuItem _miIncludeNotes;
        private readonly ToolStripMenuItem _miShowBalloon;

        private readonly System.Windows.Forms.Timer _pollTimer;
        private readonly SynchronizationContext _uiCtx;

        private FileSystemWatcher _watcher;
        private System.Threading.Timer _debounceTimer;
        private string _trackedDeckPath;
        private DateTime _lastDeckWriteUtc = DateTime.MinValue;
        private SyncSummary _lastSummary;
        private volatile bool _syncInProgress;

        private bool _autoWatch = true;
        private bool _includeNotes = true;
        private bool _showBalloon = true;

        public TrayDaemonContext(string initialDeck)
        {
            _uiCtx = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();

            var menu = new ContextMenuStrip();
            _miStatus = new ToolStripMenuItem("未检测到已打开的 PowerPoint 演示文稿") { Enabled = false };
            _miSyncNow = new ToolStripMenuItem("立即提取批注与备注（分类刷新）", null, (s, e) => TriggerSyncAsync(true, null)) { Enabled = false };
            _miCopyComments = new ToolStripMenuItem("仅复制「批注」给 AI（默认 · 不改备注）", null, (s, e) => TriggerSyncAsync(true, "comments")) { Enabled = false };
            _miCopyNotes = new ToolStripMenuItem("仅复制「备注」给 AI", null, (s, e) => TriggerSyncAsync(true, "notes")) { Enabled = false };
            _miCopyAll = new ToolStripMenuItem("复制「批注 + 备注」给 AI", null, (s, e) => TriggerSyncAsync(true, "all")) { Enabled = false };
            _miOpenJson = new ToolStripMenuItem("打开批注 JSON", null, (s, e) => OpenJsonFile()) { Enabled = false };
            _miReveal = new ToolStripMenuItem("在文件夹中定位", null, (s, e) => RevealDeck()) { Enabled = false };
            _miOpenStandalone = new ToolStripMenuItem("在独立审阅窗中打开 (ppt-review)", null, (s, e) => LaunchStandaloneReview()) { Enabled = false };
            _miHotReload = new ToolStripMenuItem("安全热重载当前 PPT（AI 改稿后）", null, (s, e) => SafeHotReloadActivePpt()) { Enabled = false };

            _miAutoWatch = new ToolStripMenuItem("保存时自动刷新 (Ctrl+S)") { Checked = _autoWatch, CheckOnClick = true };
            _miAutoWatch.CheckedChanged += (s, e) => { _autoWatch = _miAutoWatch.Checked; };

            _miIncludeNotes = new ToolStripMenuItem("同步提取演讲者备注到独立字段 (notes)") { Checked = _includeNotes, CheckOnClick = true };
            _miIncludeNotes.CheckedChanged += (s, e) =>
            {
                _includeNotes = _miIncludeNotes.Checked;
                if (!string.IsNullOrEmpty(_trackedDeckPath)) TriggerSyncAsync(false, null);
            };

            _miShowBalloon = new ToolStripMenuItem("刷新完成时气泡提醒") { Checked = _showBalloon, CheckOnClick = true };
            _miShowBalloon.CheckedChanged += (s, e) => { _showBalloon = _miShowBalloon.Checked; };

            var miExit = new ToolStripMenuItem("退出后台助手", null, (s, e) => ExitDaemon());

            menu.Items.AddRange(new ToolStripItem[]
            {
                _miStatus,
                new ToolStripSeparator(),
                _miSyncNow,
                _miCopyComments,
                _miCopyNotes,
                _miCopyAll,
                new ToolStripSeparator(),
                _miOpenJson,
                _miReveal,
                _miOpenStandalone,
                _miHotReload,
                new ToolStripSeparator(),
                _miAutoWatch,
                _miIncludeNotes,
                _miShowBalloon,
                new ToolStripSeparator(),
                miExit
            });

            Icon appIcon = null;
            try
            {
                appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { }

            _trayIcon = new NotifyIcon
            {
                Icon = appIcon ?? SystemIcons.Application,
                Text = "PPT Review 后台助手（待机 · 0 端口）",
                ContextMenuStrip = menu,
                Visible = true
            };
            _trayIcon.DoubleClick += (s, e) => TriggerSyncAsync(true, "comments");

            // Low-overhead 3-second active-PowerPoint detector (0% CPU when POWERPNT is not running)
            _pollTimer = new System.Windows.Forms.Timer { Interval = 3000 };
            _pollTimer.Tick += (s, e) => DetectActivePowerPointDeck();
            _pollTimer.Start();

            if (!string.IsNullOrEmpty(initialDeck))
            {
                AttachToDeck(initialDeck, true);
            }
            else
            {
                DetectActivePowerPointDeck();
            }

            if (_showBalloon)
            {
                string msg = string.IsNullOrEmpty(_trackedDeckPath)
                    ? "已在托盘轻量待机。打开正版 PowerPoint 并保存 (Ctrl+S) 将自动提取批注与备注。"
                    : "已自动关联：" + Path.GetFileName(_trackedDeckPath) + "（双击托盘图标可一键复制给 AI）";
                _trayIcon.ShowBalloonTip(2600, "PPT Review 后台助手已启动", msg, ToolTipIcon.Info);
            }
        }

        private void DetectActivePowerPointDeck()
        {
            // Fast process guard: do NOT touch COM / ROT if PowerPoint is not running at all!
            Process[] procs = null;
            try
            {
                procs = Process.GetProcessesByName("POWERPNT");
                if (procs == null || procs.Length == 0)
                {
                    if (!string.IsNullOrEmpty(_trackedDeckPath) && !File.Exists(_trackedDeckPath))
                    {
                        DetachWatcher();
                        _trackedDeckPath = null;
                        UpdateUiState();
                    }
                    return;
                }
            }
            finally
            {
                if (procs != null)
                {
                    foreach (var p in procs) { try { p.Dispose(); } catch { } }
                }
            }

            try
            {
                object appObj = Marshal.GetActiveObject("PowerPoint.Application");
                if (appObj == null) return;
                dynamic app = appObj;
                string fullName = null;
                try
                {
                    dynamic activePres = app.ActivePresentation;
                    if (activePres != null)
                    {
                        fullName = (string)activePres.FullName;
                    }
                }
                catch { }
                finally
                {
                    try { Marshal.ReleaseComObject(appObj); } catch { }
                }

                if (!string.IsNullOrEmpty(fullName) &&
                    fullName.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(fullName))
                {
                    if (!string.Equals(fullName, _trackedDeckPath, StringComparison.OrdinalIgnoreCase))
                    {
                        AttachToDeck(fullName, true);
                    }
                    else if (_autoWatch)
                    {
                        // Backup check in case Save used atomic temp-file swap that missed a write event
                        DateTime writeUtc = File.GetLastWriteTimeUtc(fullName);
                        if (writeUtc > _lastDeckWriteUtc.AddMilliseconds(200))
                        {
                            _lastDeckWriteUtc = writeUtc;
                            TriggerSyncAsync(false, null);
                        }
                    }
                }
            }
            catch
            {
                // PowerPoint may be busy (modal dialog / slideshow / startup) - silently skip this tick
            }
        }

        private void AttachToDeck(string deckPath, bool syncImmediately)
        {
            DetachWatcher();
            _trackedDeckPath = Path.GetFullPath(deckPath);
            try { _lastDeckWriteUtc = File.GetLastWriteTimeUtc(_trackedDeckPath); } catch { }

            string dir = Path.GetDirectoryName(_trackedDeckPath);
            string fileName = Path.GetFileName(_trackedDeckPath);

            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                try
                {
                    _watcher = new FileSystemWatcher(dir)
                    {
                        NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.FileName | NotifyFilters.Size,
                        IncludeSubdirectories = false,
                        EnableRaisingEvents = true
                    };
                    FileSystemEventHandler onFs = (s, e) => OnDirectoryChanged(e.Name, fileName);
                    RenamedEventHandler onRen = (s, e) => OnDirectoryChanged(e.Name, fileName);
                    _watcher.Changed += onFs;
                    _watcher.Created += onFs;
                    _watcher.Renamed += onRen;
                }
                catch { }
            }

            UpdateUiState();
            if (syncImmediately)
            {
                TriggerSyncAsync(false, null);
            }
        }

        private void OnDirectoryChanged(string changedName, string targetFileName)
        {
            if (!_autoWatch || string.IsNullOrEmpty(changedName)) return;
            if (!string.Equals(changedName, targetFileName, StringComparison.OrdinalIgnoreCase)) return;

            if (_debounceTimer == null)
            {
                _debounceTimer = new System.Threading.Timer(_ =>
                {
                    _uiCtx.Post(__ =>
                    {
                        if (!string.IsNullOrEmpty(_trackedDeckPath) && File.Exists(_trackedDeckPath))
                        {
                            try { _lastDeckWriteUtc = File.GetLastWriteTimeUtc(_trackedDeckPath); } catch { }
                            TriggerSyncAsync(false, null);
                        }
                    }, null);
                }, null, 450, Timeout.Infinite);
            }
            else
            {
                _debounceTimer.Change(450, Timeout.Infinite);
            }
        }

        private void DetachWatcher()
        {
            if (_debounceTimer != null)
            {
                try { _debounceTimer.Dispose(); } catch { }
                _debounceTimer = null;
            }
            if (_watcher != null)
            {
                try { _watcher.EnableRaisingEvents = false; _watcher.Dispose(); } catch { }
                _watcher = null;
            }
        }

        private void TriggerSyncAsync(bool userInitiated, string copyScope)
        {
            string deck = _trackedDeckPath;
            if (string.IsNullOrEmpty(deck) || !File.Exists(deck))
            {
                if (userInitiated)
                {
                    _trayIcon.ShowBalloonTip(2200, "PPT Review 后台助手", "未检测到已保存的 .pptx 文件，请先在 PowerPoint 中打开并保存。", ToolTipIcon.Warning);
                }
                return;
            }
            if (_syncInProgress) return;
            _syncInProgress = true;

            bool incNotes = _includeNotes;
            Task.Run(() =>
            {
                try
                {
                    SyncSummary summary = null;
                    Exception lastEx = null;
                    for (int attempt = 0; attempt < 3; attempt++)
                    {
                        try
                        {
                            summary = PptNotesExtractor.SyncToCommentsJson(deck, incNotes);
                            lastEx = null;
                            break;
                        }
                        catch (Exception ex)
                        {
                            lastEx = ex;
                            Thread.Sleep(220);
                        }
                    }
                    if (lastEx != null) throw lastEx;

                    _uiCtx.Post(_ =>
                    {
                        _lastSummary = summary;
                        UpdateUiState();
                        if (!string.IsNullOrEmpty(copyScope) && summary != null)
                        {
                            string prompt = copyScope == "notes" ? summary.PromptNotesOnly : copyScope == "all" ? summary.PromptAll : summary.PromptCommentsOnly;
                            string label = copyScope == "notes"
                                ? string.Format("仅演讲者备注 ({0} 条)", summary.OpenNotes)
                                : copyScope == "all"
                                    ? string.Format("批注 ({0}) + 备注 ({1})", summary.OpenComments, summary.OpenNotes)
                                    : string.Format("仅审阅批注 ({0} 条 · 不改备注)", summary.OpenComments);
                            try { Clipboard.SetText(prompt); } catch { }
                            _trayIcon.ShowBalloonTip(
                                2800,
                                "已复制 AI 修改指令",
                                string.Format("范围：{0}，耗时 {1}ms，可直接粘贴给 AI。", label, summary.ElapsedMs),
                                ToolTipIcon.Info);
                        }
                        else if ((userInitiated || _showBalloon) && summary != null)
                        {
                            _trayIcon.ShowBalloonTip(
                                2200,
                                "批注与备注已分类刷新",
                                string.Format("{0}：批注待处理 {1} 条 · 备注 {2} 条（{3}ms）",
                                    Path.GetFileName(summary.DeckPath), summary.OpenComments, summary.TotalNotes, summary.ElapsedMs),
                                ToolTipIcon.Info);
                        }
                    }, null);
                }
                catch (Exception ex)
                {
                    if (userInitiated)
                    {
                        _uiCtx.Post(_ =>
                        {
                            _trayIcon.ShowBalloonTip(3000, "提取失败", ex.Message, ToolTipIcon.Error);
                        }, null);
                    }
                }
                finally
                {
                    _syncInProgress = false;
                    try { GC.Collect(1, GCCollectionMode.Optimized); } catch { }
                }
            });
        }

        private void UpdateUiState()
        {
            bool hasDeck = !string.IsNullOrEmpty(_trackedDeckPath) && File.Exists(_trackedDeckPath);
            _miSyncNow.Enabled = hasDeck;
            _miCopyComments.Enabled = hasDeck;
            _miCopyNotes.Enabled = hasDeck;
            _miCopyAll.Enabled = hasDeck;
            _miOpenJson.Enabled = hasDeck;
            _miReveal.Enabled = hasDeck;
            _miOpenStandalone.Enabled = hasDeck;
            _miHotReload.Enabled = hasDeck;

            if (!hasDeck)
            {
                _miStatus.Text = "未检测到已打开的 PowerPoint (.pptx)";
                _miCopyComments.Text = "仅复制「批注」给 AI（默认 · 不改备注）";
                _miCopyNotes.Text = "仅复制「备注」给 AI";
                _miCopyAll.Text = "复制「批注 + 备注」给 AI";
                _trayIcon.Text = "PPT Review 后台助手（待机 · 0 端口）";
                return;
            }

            string name = Path.GetFileName(_trackedDeckPath);
            if (_lastSummary != null && string.Equals(_lastSummary.DeckPath, _trackedDeckPath, StringComparison.OrdinalIgnoreCase))
            {
                _miStatus.Text = string.Format("监听中：{0}（批注 {1} · 备注 {2}）",
                    name, _lastSummary.OpenComments, _lastSummary.OpenNotes);
                _miCopyComments.Text = string.Format("仅复制「批注」给 AI（{0} 条 · 不改备注）", _lastSummary.OpenComments);
                _miCopyNotes.Text = string.Format("仅复制「备注」给 AI（{0} 条）", _lastSummary.OpenNotes);
                _miCopyAll.Text = string.Format("复制「批注 + 备注」给 AI（共 {0} 条）", _lastSummary.OpenComments + _lastSummary.OpenNotes);
                string tip = string.Format("PPT Review: {0} (批注{1}/备注{2})", name, _lastSummary.OpenComments, _lastSummary.OpenNotes);
                _trayIcon.Text = tip.Length > 63 ? tip.Substring(0, 60) + "..." : tip;
            }
            else
            {
                _miStatus.Text = "监听中：" + name;
                string tip = "PPT Review: " + name;
                _trayIcon.Text = tip.Length > 63 ? tip.Substring(0, 60) + "..." : tip;
            }
        }

        private void OpenJsonFile()
        {
            if (string.IsNullOrEmpty(_trackedDeckPath)) return;
            string json = PptNotesExtractor.GetCommentsJsonPath(_trackedDeckPath);
            if (!File.Exists(json)) TriggerSyncAsync(false, null);
            if (File.Exists(json))
            {
                try { Process.Start(new ProcessStartInfo(json) { UseShellExecute = true }); } catch { }
            }
        }

        private void RevealDeck()
        {
            if (string.IsNullOrEmpty(_trackedDeckPath)) return;
            string json = PptNotesExtractor.GetCommentsJsonPath(_trackedDeckPath);
            string target = File.Exists(json) ? json : _trackedDeckPath;
            try { Process.Start("explorer.exe", "/select,\"" + target + "\""); } catch { }
        }

        private void LaunchStandaloneReview()
        {
            if (string.IsNullOrEmpty(_trackedDeckPath)) return;
            try
            {
                string userBin = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".local", "bin", "ppt-review.cmd");
                string exe = File.Exists(userBin) ? userBin : "ppt-review";
                Process.Start(new ProcessStartInfo
                {
                    FileName = exe,
                    Arguments = "open \"" + _trackedDeckPath + "\"",
                    UseShellExecute = true,
                    WindowStyle = ProcessWindowStyle.Hidden
                });
            }
            catch (Exception ex)
            {
                _trayIcon.ShowBalloonTip(2600, "打开独立审阅窗失败", ex.Message, ToolTipIcon.Warning);
            }
        }

        private void SafeHotReloadActivePpt()
        {
            if (string.IsNullOrEmpty(_trackedDeckPath)) return;
            try
            {
                object appObj = Marshal.GetActiveObject("PowerPoint.Application");
                if (appObj == null) return;
                dynamic app = appObj;
                try
                {
                    dynamic activePres = app.ActivePresentation;
                    string path = (string)activePres.FullName;
                    if (!string.Equals(path, _trackedDeckPath, StringComparison.OrdinalIgnoreCase)) return;

                    int slideIndex = 1;
                    try { slideIndex = (int)app.ActiveWindow.View.Slide.SlideIndex; } catch { }

                    if (activePres.Saved == 0)
                    {
                        var r = MessageBox.Show(
                            "当前 PowerPoint 有未保存修改，热重载会放弃当前窗口里的未保存改动。\n确定要重新加载磁盘上的最新 PPT 文件吗？",
                            "PPT Review 安全热重载",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question);
                        if (r != DialogResult.Yes) return;
                    }

                    activePres.Close();
                    dynamic reopened = app.Presentations.Open(path, 0, 0, -1);
                    try
                    {
                        int count = (int)reopened.Slides.Count;
                        int target = Math.Max(1, Math.Min(count, slideIndex));
                        app.ActiveWindow.View.GotoSlide(target);
                    }
                    catch { }

                    _trayIcon.ShowBalloonTip(2200, "已重新加载最新 PPT", "已自动回到第 " + slideIndex + " 页。", ToolTipIcon.Info);
                }
                finally
                {
                    try { Marshal.ReleaseComObject(appObj); } catch { }
                }
            }
            catch (Exception ex)
            {
                _trayIcon.ShowBalloonTip(2800, "热重载失败", ex.Message, ToolTipIcon.Warning);
            }
        }

        private void ExitDaemon()
        {
            _pollTimer.Stop();
            DetachWatcher();
            _trayIcon.Visible = false;
            _trayIcon.Dispose();
            ExitThread();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _pollTimer.Dispose(); } catch { }
                DetachWatcher();
                try { _trayIcon.Visible = false; _trayIcon.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
