using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Win32;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PptReviewInstaller
{
    internal static class Bootstrapper
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool SetDllDirectory(string lpPathName);

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        private static string _runtimeDir;

        [STAThread]
        private static int Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }

            _runtimeDir = ExtractWebView2Runtime();
            SetDllDirectory(_runtimeDir);
            AppDomain.CurrentDomain.AssemblyResolve += OnResolveAssembly;

            return RunApp(args);
        }

        private static int RunApp(string[] args)
        {
            return InstallerEntry.Run(args);
        }

        private static string ExtractWebView2Runtime()
        {
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string dir = Path.Combine(localAppData, "ppt-review", "installer-runtime-x86-v040");
            Directory.CreateDirectory(dir);

            string[] files = new[]
            {
                "Microsoft.Web.WebView2.Core.dll",
                "Microsoft.Web.WebView2.WinForms.dll",
                "WebView2Loader.dll"
            };

            Assembly asm = Assembly.GetExecutingAssembly();
            foreach (string file in files)
            {
                string dst = Path.Combine(dir, file);
                using (Stream src = asm.GetManifestResourceStream("PptReview." + file))
                {
                    if (src == null) continue;
                    if (!File.Exists(dst) || new FileInfo(dst).Length != src.Length)
                    {
                        using (FileStream fs = File.Create(dst))
                        {
                            src.CopyTo(fs);
                        }
                    }
                }
            }
            return dir;
        }

        private static Assembly OnResolveAssembly(object sender, ResolveEventArgs args)
        {
            string simpleName = new AssemblyName(args.Name).Name + ".dll";
            string candidate = Path.Combine(_runtimeDir, simpleName);
            if (File.Exists(candidate))
            {
                return Assembly.LoadFrom(candidate);
            }
            return null;
        }
    }

    internal static class InstallerEntry
    {
        public static int Run(string[] args)
        {
            string screenshotOut = null;
            string silentDir = null;
            string guiTestDir = null;
            bool noSystemChanges = false;

            for (int i = 0; i < args.Length; i++)
            {
                if (args[i] == "--screenshot" && i + 1 < args.Length)
                {
                    screenshotOut = args[++i];
                }
                else if (args[i] == "--silent-install" && i + 1 < args.Length)
                {
                    silentDir = args[++i];
                }
                else if (args[i] == "--test-gui-install" && i + 1 < args.Length)
                {
                    guiTestDir = args[++i];
                }
                else if (args[i] == "--no-system-changes")
                {
                    noSystemChanges = true;
                }
            }

            if (!string.IsNullOrEmpty(silentDir))
            {
                try
                {
                    var engine = new InstallEngine();
                    engine.Execute(
                        silentDir,
                        !noSystemChanges,
                        !noSystemChanges,
                        !noSystemChanges,
                        !noSystemChanges,
                        !noSystemChanges,
                        delegate { }
                    );
                    return 0;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine(ex.ToString());
                    return 1;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            var form = new InstallerForm(screenshotOut, guiTestDir);
            Application.Run(form);
            return form.ExitCode;
        }
    }

    internal sealed class InstallerForm : Form
    {
        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;
        private const int CS_DROPSHADOW = 0x00020000;
        private const int DWMWA_WINDOW_CORNER_PREFERENCE = 33;
        private const int DWMWCP_ROUND = 2;

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly WebView2 _webView;
        private readonly JavaScriptSerializer _json = new JavaScriptSerializer { MaxJsonLength = 8 * 1024 * 1024 };
        private readonly string _screenshotOut;
        private readonly string _guiTestDir;
        private bool _ready;
        public int ExitCode { get; private set; }

        public InstallerForm(string screenshotOut, string guiTestDir)
        {
            _screenshotOut = screenshotOut;
            _guiTestDir = guiTestDir;
            Text = "安装 PPT 审阅批注";
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            float dpiScale = 1.0f;
            try
            {
                using (Graphics g = CreateGraphics())
                {
                    if (g.DpiX > 0) dpiScale = g.DpiX / 96.0f;
                }
            }
            catch { }
            ClientSize = new Size((int)Math.Round(660 * dpiScale), (int)Math.Round(608 * dpiScale));
            BackColor = Color.FromArgb(245, 245, 247);

            try
            {
                Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { }

            _webView = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_webView);

            Load += OnFormLoad;
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
                return cp;
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int pref = DWMWCP_ROUND;
                DwmSetWindowAttribute(Handle, DWMWA_WINDOW_CORNER_PREFERENCE, ref pref, sizeof(int));
            }
            catch { }
        }

        private async void OnFormLoad(object sender, EventArgs e)
        {
            try
            {
                string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                string profileDir = Path.Combine(localAppData, "ppt-review", "installer-webview2-profile");
                Directory.CreateDirectory(profileDir);

                var env = await CoreWebView2Environment.CreateAsync(null, profileDir);
                await _webView.EnsureCoreWebView2Async(env);

                var core = _webView.CoreWebView2;
                core.Settings.AreDefaultContextMenusEnabled = false;
                core.Settings.AreDevToolsEnabled = false;
                core.Settings.IsStatusBarEnabled = false;
                core.Settings.IsZoomControlEnabled = false;

                core.WebMessageReceived += OnWebMessage;
                _ready = true;

                string html = ReadEmbeddedText("PptReview.ui.html");
                core.NavigateToString(html);
            }
            catch (Exception ex)
            {
                ExitCode = 1;
                MessageBox.Show(
                    "无法启动 Edge WebView2 安装界面：" + ex.Message,
                    "PPT 审阅批注安装程序",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                Close();
            }
        }

        private void PostJson(object payload)
        {
            if (!_ready || IsDisposed || !IsHandleCreated) return;
            string json = _json.Serialize(payload);
            if (InvokeRequired)
            {
                try
                {
                    BeginInvoke((Action)(() =>
                    {
                        try
                        {
                            if (_ready && !IsDisposed && _webView.CoreWebView2 != null)
                            {
                                _webView.CoreWebView2.PostWebMessageAsJson(json);
                            }
                        }
                        catch { }
                    }));
                }
                catch { }
            }
            else
            {
                try
                {
                    if (_webView.CoreWebView2 != null)
                    {
                        _webView.CoreWebView2.PostWebMessageAsJson(json);
                    }
                }
                catch { }
            }
        }

        private void OnWebMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            Dictionary<string, object> msg;
            try
            {
                string raw = e.TryGetWebMessageAsString();
                msg = _json.Deserialize<Dictionary<string, object>>(raw);
            }
            catch
            {
                return;
            }
            if (msg == null || !msg.ContainsKey("type")) return;
            string type = Convert.ToString(msg["type"]);

            if (type == "ui.ready")
            {
                string defaultDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PPTReview"
                );
                PostJson(new
                {
                    type = "init",
                    installDir = defaultDir,
                    hasNode = !string.IsNullOrEmpty(InstallEngine.FindNode()),
                    hasEmbeddedOfficeCli = InstallEngine.PayloadContainsOfficeCli()
                });

                if (!string.IsNullOrEmpty(_guiTestDir))
                {
                    StartInstallAsync(_guiTestDir, false, false, false, false, false, true);
                }
                else if (!string.IsNullOrEmpty(_screenshotOut))
                {
                    var timer = new System.Windows.Forms.Timer { Interval = 700 };
                    timer.Tick += async (ts, te) =>
                    {
                        timer.Stop();
                        timer.Dispose();
                        try
                        {
                            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(_screenshotOut)));
                            using (FileStream fs = File.Create(_screenshotOut))
                            {
                                await _webView.CoreWebView2.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, fs);
                            }
                        }
                        catch (Exception ex)
                        {
                            ExitCode = 1;
                            Console.Error.WriteLine("Screenshot failed: " + ex);
                        }
                        Close();
                    };
                    timer.Start();
                }
            }
            else if (type == "window.drag")
            {
                ReleaseCapture();
                SendMessage(Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
            }
            else if (type == "window.close")
            {
                Close();
            }
            else if (type == "window.minimize")
            {
                WindowState = FormWindowState.Minimized;
            }
            else if (type == "clipboard.set")
            {
                try
                {
                    string text = msg.ContainsKey("text") ? Convert.ToString(msg["text"]) : "";
                    if (!string.IsNullOrEmpty(text)) Clipboard.SetText(text);
                }
                catch { }
            }
            else if (type == "dir.browse")
            {
                using (var dlg = new FolderBrowserDialog())
                {
                    dlg.Description = "选择 PPT 审阅批注 的安装目录";
                    string cur = msg.ContainsKey("current") ? Convert.ToString(msg["current"]) : "";
                    if (!string.IsNullOrEmpty(cur) && Directory.Exists(cur)) dlg.SelectedPath = cur;
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        string chosen = dlg.SelectedPath;
                        if (!chosen.EndsWith("PPTReview", StringComparison.OrdinalIgnoreCase))
                        {
                            chosen = Path.Combine(chosen, "PPTReview");
                        }
                        PostJson(new { type = "dir.selected", path = chosen });
                    }
                }
            }
            else if (type == "install.start")
            {
                string installDir = msg.ContainsKey("installDir") ? Convert.ToString(msg["installDir"]) : "";
                bool createShortcuts = !msg.ContainsKey("createShortcuts") || Convert.ToBoolean(msg["createShortcuts"]);
                bool installCliMcp = !msg.ContainsKey("installCliMcp") || Convert.ToBoolean(msg["installCliMcp"]);
                bool syncOrca = !msg.ContainsKey("syncOrca") || Convert.ToBoolean(msg["syncOrca"]);
                bool installOffice = !msg.ContainsKey("installOffice") || Convert.ToBoolean(msg["installOffice"]);

                StartInstallAsync(installDir, createShortcuts, installCliMcp, syncOrca, installOffice, true, false);
            }
            else if (type == "app.launch")
            {
                try
                {
                    string exe = msg.ContainsKey("exe") ? Convert.ToString(msg["exe"]) : "";
                    if (!string.IsNullOrEmpty(exe) && File.Exists(exe))
                    {
                        Process.Start(new ProcessStartInfo { FileName = exe, UseShellExecute = true });
                    }
                }
                catch { }
                Close();
            }
        }

        private void StartInstallAsync(
            string installDir,
            bool createShortcuts,
            bool installCliMcp,
            bool syncOrca,
            bool installOffice,
            bool registerUninstall,
            bool closeWhenDone)
        {
            ThreadPool.QueueUserWorkItem(_ =>
            {
                try
                {
                    var engine = new InstallEngine();
                    string launcherExe = engine.Execute(
                        installDir,
                        createShortcuts,
                        installCliMcp,
                        syncOrca,
                        installOffice,
                        registerUninstall,
                        (step, status, percent, detail) =>
                        {
                            PostJson(new
                            {
                                type = "install.progress",
                                step = step,
                                status = status,
                                percent = percent,
                                detail = detail
                            });
                        }
                    );
                    PostJson(new
                    {
                        type = "install.done",
                        installDir = Path.GetFullPath(installDir),
                        launcherExe = launcherExe
                    });
                    if (closeWhenDone)
                    {
                        Thread.Sleep(500);
                        BeginInvoke((Action)(() => Close()));
                    }
                }
                catch (Exception ex)
                {
                    ExitCode = 1;
                    PostJson(new { type = "install.error", message = ex.Message });
                    if (closeWhenDone)
                    {
                        BeginInvoke((Action)(() => Close()));
                    }
                }
            });
        }

        private static string ReadEmbeddedText(string name)
        {
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            {
                if (s == null) throw new InvalidOperationException("Missing embedded resource: " + name);
                using (var r = new StreamReader(s, Encoding.UTF8))
                {
                    return r.ReadToEnd();
                }
            }
        }
    }

    internal sealed class InstallEngine
    {
        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessageTimeout(
            IntPtr hWnd, uint msg, UIntPtr wParam, string lParam, uint flags, uint timeout, out UIntPtr result);

        public static bool PayloadContainsOfficeCli()
        {
            try
            {
                using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("PptReview.payload.zip"))
                {
                    if (s == null) return false;
                    using (var zip = new ZipArchive(s, ZipArchiveMode.Read))
                    {
                        foreach (ZipArchiveEntry e in zip.Entries)
                        {
                            if (e.FullName.EndsWith("officecli.exe", StringComparison.OrdinalIgnoreCase)) return true;
                        }
                    }
                }
            }
            catch { }
            return false;
        }

        public static string FindNode()
        {
            string pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
            foreach (string dir in pathEnv.Split(Path.PathSeparator))
            {
                if (string.IsNullOrWhiteSpace(dir)) continue;
                try
                {
                    string full = Path.Combine(dir.Trim(), "node.exe");
                    if (File.Exists(full)) return full;
                }
                catch { }
            }
            string[] candidates = new[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "nodejs", "node.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "nodejs", "node.exe")
            };
            foreach (string c in candidates)
            {
                if (File.Exists(c)) return c;
            }
            return null;
        }

        public string Execute(
            string installDir,
            bool createShortcuts,
            bool installCliMcp,
            bool syncOrca,
            bool installOffice,
            bool registerUninstall,
            Action<string, string, int, string> onProgress)
        {
            if (string.IsNullOrWhiteSpace(installDir))
            {
                throw new ArgumentException("安装路径不能为空");
            }
            string root = Path.GetFullPath(installDir);
            Directory.CreateDirectory(root);

            // Step 1: Extract embedded payload.zip
            onProgress("extract", "running", 12, "解压中…");
            ExtractPayload(root, (done, total) =>
            {
                int pct = 12 + (int)((done / (double)Math.Max(1, total)) * 43);
                onProgress("extract", "running", pct, done + "/" + total);
            });
            onProgress("extract", "done", 55, "完成");

            string launcherExe = Path.Combine(root, "PPT Review.exe");
            string iconPath = Path.Combine(root, "app.ico");

            // Step 2: Shortcuts
            if (createShortcuts)
            {
                onProgress("shortcuts", "running", 62, "创建中…");
                string desktopLnk = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                    "PPT 审阅批注.lnk"
                );
                CreateShortcut(desktopLnk, launcherExe, root, iconPath, "零端口 PPT 视觉审阅与 AI 批注套件");

                string startDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                    "PPT 审阅批注"
                );
                Directory.CreateDirectory(startDir);
                CreateShortcut(
                    Path.Combine(startDir, "PPT 审阅批注.lnk"),
                    launcherExe,
                    root,
                    iconPath,
                    "零端口 PPT 视觉审阅与 AI 批注套件"
                );
                onProgress("shortcuts", "done", 72, "桌面 + 开始菜单");
            }
            else
            {
                onProgress("shortcuts", "skip", 72, "已跳过");
            }

            // Step 3: Global CLI + stdio MCP shims + User PATH
            if (installCliMcp)
            {
                onProgress("cli", "running", 78, "写入 ~/.local/bin");
                string binDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".local", "bin");
                Directory.CreateDirectory(binDir);
                string cliEntry = Path.Combine(root, "cli", "index.ts");
                string mcpEntry = Path.Combine(root, "mcp", "server.ts");
                File.WriteAllText(
                    Path.Combine(binDir, "ppt-review.cmd"),
                    "@echo off\r\nnode \"" + cliEntry + "\" %*\r\n",
                    new UTF8Encoding(false)
                );
                File.WriteAllText(
                    Path.Combine(binDir, "ppt-review-mcp.cmd"),
                    "@echo off\r\nnode \"" + mcpEntry + "\" %*\r\n",
                    new UTF8Encoding(false)
                );
                EnsureUserPathContains(binDir);
                onProgress("cli", "done", 86, "ppt-review / mcp");
            }
            else
            {
                onProgress("cli", "skip", 86, "已跳过");
            }

            // Step 4: Sync Orca sidebar plugin
            if (syncOrca)
            {
                onProgress("orca", "running", 86, "同步插件…");
                string nodeExe = FindNode();
                string syncScript = Path.Combine(root, "scripts", "sync-orca-plugin.mjs");
                if (!string.IsNullOrEmpty(nodeExe) && File.Exists(syncScript))
                {
                    var psi = new ProcessStartInfo
                    {
                        FileName = nodeExe,
                        Arguments = "\"" + syncScript + "\"",
                        WorkingDirectory = root,
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };
                    using (Process p = Process.Start(psi))
                    {
                        p.WaitForExit(15000);
                    }
                    onProgress("orca", "done", 90, "~/.orca/plugins");
                }
                else
                {
                    onProgress("orca", "skip", 90, "需安装 Node.js");
                }
            }
            else
            {
                onProgress("orca", "skip", 90, "已跳过");
            }

            // Step 5: Official PowerPoint Ribbon Add-in + Lightweight Tray Companion
            if (installOffice)
            {
                onProgress("office", "running", 92, "注册 PPT 菜单栏…");
                string officeScript = Path.Combine(root, "office-addin", "install.ps1");
                if (File.Exists(officeScript))
                {
                    try
                    {
                        var psi = new ProcessStartInfo
                        {
                            FileName = "powershell.exe",
                            Arguments = "-NoProfile -ExecutionPolicy Bypass -File \"" + officeScript + "\"",
                            WorkingDirectory = root,
                            UseShellExecute = false,
                            CreateNoWindow = true
                        };
                        using (Process p = Process.Start(psi))
                        {
                            p.WaitForExit(35000);
                            if (p.ExitCode == 0)
                            {
                                onProgress("office", "done", 96, "PPT 顶部按钮 + 托盘");
                            }
                            else
                            {
                                onProgress("office", "skip", 96, "未检测到 Office");
                            }
                        }
                    }
                    catch
                    {
                        onProgress("office", "skip", 96, "跳过 Office 注册");
                    }
                }
                else
                {
                    onProgress("office", "skip", 96, "已跳过");
                }
            }
            else
            {
                onProgress("office", "skip", 96, "已跳过");
            }

            // Step 6: Uninstaller + Windows Apps registration
            if (registerUninstall)
            {
                onProgress("register", "running", 98, "写入卸载信息");
                string uninstallCmd = Path.Combine(root, "uninstall.cmd");
                WriteUninstaller(root, uninstallCmd);
                RegisterUninstallEntry(root, iconPath, uninstallCmd);
                onProgress("register", "done", 100, "已注册");
            }
            else
            {
                onProgress("register", "skip", 100, "已跳过");
            }

            return launcherExe;
        }

        private static void ExtractPayload(string targetDir, Action<int, int> onItem)
        {
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("PptReview.payload.zip"))
            {
                if (s == null) throw new InvalidOperationException("安装包内缺少 PptReview.payload.zip 资源");
                using (var zip = new ZipArchive(s, ZipArchiveMode.Read))
                {
                    int total = zip.Entries.Count;
                    int done = 0;
                    string fullRoot = Path.GetFullPath(targetDir).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                    foreach (ZipArchiveEntry entry in zip.Entries)
                    {
                        done += 1;
                        if (string.IsNullOrEmpty(entry.Name)) continue;
                        string destPath = Path.GetFullPath(Path.Combine(targetDir, entry.FullName.Replace('/', Path.DirectorySeparatorChar)));
                        if (!destPath.StartsWith(fullRoot, StringComparison.OrdinalIgnoreCase)) continue;
                        Directory.CreateDirectory(Path.GetDirectoryName(destPath));
                        using (Stream inStream = entry.Open())
                        using (FileStream outStream = File.Create(destPath))
                        {
                            inStream.CopyTo(outStream);
                        }
                        if (done % 4 == 0 || done == total) onItem(done, total);
                    }
                }
            }
        }

        private static void CreateShortcut(string lnkPath, string targetExe, string workDir, string iconPath, string description)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null) return;
            object shell = Activator.CreateInstance(shellType);
            try
            {
                object shortcut = shellType.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { lnkPath });
                Type scType = shortcut.GetType();
                scType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetExe });
                scType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workDir });
                scType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { description });
                if (File.Exists(iconPath))
                {
                    scType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { iconPath + ",0" });
                }
                scType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
                Marshal.FinalReleaseComObject(shortcut);
            }
            finally
            {
                Marshal.FinalReleaseComObject(shell);
            }
        }

        private static void EnsureUserPathContains(string dir)
        {
            try
            {
                using (RegistryKey envKey = Registry.CurrentUser.OpenSubKey("Environment", true))
                {
                    if (envKey == null) return;
                    string current = Convert.ToString(envKey.GetValue("Path", "", RegistryValueOptions.DoNotExpandEnvironmentNames)) ?? "";
                    string[] parts = current.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string p in parts)
                    {
                        if (string.Equals(p.Trim().TrimEnd('\\'), dir.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
                        {
                            return;
                        }
                    }
                    string updated = string.IsNullOrWhiteSpace(current) ? dir : current.TrimEnd(';') + ";" + dir;
                    envKey.SetValue("Path", updated, RegistryValueKind.ExpandString);
                    UIntPtr res;
                    SendMessageTimeout((IntPtr)0xffff, 0x001A, UIntPtr.Zero, "Environment", 0x0002, 1000, out res);
                }
            }
            catch { }
        }

        private static void WriteUninstaller(string installDir, string uninstallCmd)
        {
            string script =
                "@echo off\r\n" +
                "setlocal\r\n" +
                "echo 正在卸载 PPT 审阅批注...\r\n" +
                "del /f /q \"%USERPROFILE%\\Desktop\\PPT 审阅批注.lnk\" 2>nul\r\n" +
                "rmdir /s /q \"%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\PPT 审阅批注\" 2>nul\r\n" +
                "del /f /q \"%USERPROFILE%\\.local\\bin\\ppt-review.cmd\" 2>nul\r\n" +
                "del /f /q \"%USERPROFILE%\\.local\\bin\\ppt-review-mcp.cmd\" 2>nul\r\n" +
                "if exist \"" + installDir + "\\office-addin\\uninstall.ps1\" powershell -NoProfile -ExecutionPolicy Bypass -File \"" + installDir + "\\office-addin\\uninstall.ps1\" >nul 2>&1\r\n" +
                "reg delete \"HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\PptReview\" /f >nul 2>&1\r\n" +
                "echo 已移除快捷方式、CLI 命令与注册表项。\r\n" +
                "echo 如需清理程序文件，请关闭本窗口后删除: " + installDir + "\r\n" +
                "pause\r\n";
            File.WriteAllText(uninstallCmd, script, Encoding.Default);
        }

        private static void RegisterUninstallEntry(string installDir, string iconPath, string uninstallCmd)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\PptReview"))
                {
                    if (key == null) return;
                    key.SetValue("DisplayName", "PPT 审阅批注 (Zero-Port · Win x86)");
                    key.SetValue("DisplayVersion", "0.4.0");
                    key.SetValue("Publisher", "JinSunny0908");
                    key.SetValue("InstallLocation", installDir);
                    key.SetValue("UninstallString", "\"" + uninstallCmd + "\"");
                    if (File.Exists(iconPath)) key.SetValue("DisplayIcon", iconPath);
                    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                }
            }
            catch { }
        }
    }
}
