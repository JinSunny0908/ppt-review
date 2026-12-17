using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading.Tasks;
using System.Windows.Forms;
using PptReview.OfficeCompanion;

[assembly: AssemblyTitle("PptReviewRibbonAddin")]
[assembly: AssemblyDescription("Lightweight Microsoft PowerPoint Ribbon Add-in for PPT Review (Zero-Port)")]
[assembly: AssemblyVersion("0.4.0.0")]
[assembly: AssemblyFileVersion("0.4.0.0")]

namespace PptReview.OfficeAddin
{
    // Standard Office COM Add-in interfaces declared inline -> zero VSTO / Office PIA DLL dependency!
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object application,
            int connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnDisconnection(
            int removeMode,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnAddInsUpdate(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnStartupComplete(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnBeginShutdown(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        string GetCustomUI(string ribbonId);
    }

    // PowerPoint EApplication dispinterface (exact DispIds verified from MSPPT.OLB)
    [ComImport]
    [Guid("914934C2-5A91-11CF-8700-00AA0060263B")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IPowerPointEvents
    {
        [DispId(2005)]
        void PresentationSave([MarshalAs(UnmanagedType.IDispatch)] object pres);

        [DispId(2006)]
        void PresentationOpen([MarshalAs(UnmanagedType.IDispatch)] object pres);

        [DispId(2021)]
        void AfterPresentationOpen([MarshalAs(UnmanagedType.IDispatch)] object pres);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IPowerPointEvents))]
    public sealed class PowerPointEventSink : IPowerPointEvents
    {
        private readonly Action<object> _onSave;

        public PowerPointEventSink(Action<object> onSave)
        {
            _onSave = onSave;
        }

        public void PresentationSave(object pres)
        {
            try { if (pres != null) _onSave(pres); } catch { }
        }

        public void PresentationOpen(object pres)
        {
            try { if (pres != null) _onSave(pres); } catch { }
        }

        public void AfterPresentationOpen(object pres)
        {
            try { if (pres != null) _onSave(pres); } catch { }
        }
    }

    [ComVisible(true)]
    [Guid("D8F2A914-7B41-4E53-9C10-5E81B4A20301")]
    [ProgId("PptReview.OfficeRibbon")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _application;
        private IConnectionPoint _connPoint;
        private int _cookie;
        private PowerPointEventSink _sink;
        private bool _autoSyncOnSave = true;
        private volatile bool _inSnapshot;

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            _application = application;
            TryHookApplicationEvents();
        }

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            UnhookApplicationEvents();
            _application = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom)
        {
            UnhookApplicationEvents();
        }

        private void TryHookApplicationEvents()
        {
            try
            {
                var cpc = _application as IConnectionPointContainer;
                if (cpc == null) return;
                Guid iid = new Guid("914934C2-5A91-11CF-8700-00AA0060263B");
                cpc.FindConnectionPoint(ref iid, out _connPoint);
                if (_connPoint != null)
                {
                    _sink = new PowerPointEventSink(OnPresentationSavedAsync);
                    _connPoint.Advise(_sink, out _cookie);
                }
            }
            catch
            {
                // Non-fatal: Ribbon buttons still work even if event hook isn't attached
            }
        }

        private void UnhookApplicationEvents()
        {
            try
            {
                if (_connPoint != null && _cookie != 0)
                {
                    _connPoint.Unadvise(_cookie);
                }
            }
            catch { }
            _cookie = 0;
            _connPoint = null;
            _sink = null;
        }

        private string CreateDetachedSnapshot(dynamic pres)
        {
            string tempSnap = Path.Combine(
                Path.GetTempPath(),
                "ppt-review-ribbon-" + Process.GetCurrentProcess().Id + "-" + Environment.TickCount + ".pptx");
            _inSnapshot = true;
            try
            {
                pres.SaveCopyAs(tempSnap);
            }
            finally
            {
                _inSnapshot = false;
            }
            return tempSnap;
        }

        private void OnPresentationSavedAsync(object presObj)
        {
            if (!_autoSyncOnSave || _inSnapshot || presObj == null) return;
            string deckPath = null;
            try
            {
                dynamic p = presObj;
                deckPath = (string)p.FullName;
            }
            catch { }

            if (string.IsNullOrEmpty(deckPath) ||
                !Path.IsPathRooted(deckPath) ||
                !deckPath.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            // Defer off the PresentationSave callback so SaveCopyAs is never re-entrant!
            Task.Run(async () =>
            {
                await Task.Delay(550).ConfigureAwait(false);
                if (_inSnapshot) return;
                _inSnapshot = true;
                try
                {
                    PptNotesExtractor.SyncToCommentsJson(deckPath, true);
                }
                catch { }
                finally
                {
                    _inSnapshot = false;
                }
            });
        }

        public string GetCustomUI(string ribbonId)
        {
            if (!string.Equals(ribbonId, "Microsoft.PowerPoint.Presentation", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            return
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
                "  <ribbon>" +
                "    <tabs>" +
                "      <tab idMso=\"TabHome\">" +
                "        <group id=\"PptReviewHomeGroup\" label=\"AI 审阅\">" +
                "          <button id=\"BtnHomeSync\" label=\"提取更新\" size=\"large\" imageMso=\"ReviewShowMarkup\"" +
                "                  screentip=\"分别提取批注与备注\"" +
                "                  supertip=\"提取当前 PPT 的审阅批注（含位置/锚点）与演讲者备注，分类写入 .ppt-comments.json\"" +
                "                  onAction=\"OnSyncClick\" />" +
                "          <splitButton id=\"SplitHomeCopyAi\" size=\"large\">" +
                "            <button id=\"BtnHomeCopyAi\" label=\"复制给 AI\" imageMso=\"Copy\"" +
                "                    screentip=\"默认仅复制「审阅批注」给 AI\"" +
                "                    supertip=\"一键复制待处理的审阅批注给 AI（保留各页演讲者备注不动）；点下拉箭头可单独复制备注或全部\"" +
                "                    onAction=\"OnCopyCommentsClick\" />" +
                "            <menu id=\"MenuHomeCopyAi\">" +
                "              <button id=\"MenuHomeCopyComments\" label=\"仅复制批注给 AI（默认 · 不改备注）\" imageMso=\"ReviewNewComment\" onAction=\"OnCopyCommentsClick\" />" +
                "              <button id=\"MenuHomeCopyNotes\" label=\"仅复制演讲者备注给 AI\" imageMso=\"SlideNotesPageView\" onAction=\"OnCopyNotesClick\" />" +
                "              <button id=\"MenuHomeCopyAll\" label=\"复制批注 + 备注给 AI\" imageMso=\"Copy\" onAction=\"OnCopyAllClick\" />" +
                "            </menu>" +
                "          </splitButton>" +
                "          <button id=\"BtnHomeTray\" label=\"后台助手\" size=\"large\" imageMso=\"Refresh\"" +
                "                  screentip=\"启动轻量后台托盘小工具\"" +
                "                  supertip=\"在系统托盘轻量化运行，随 PPT 保存实时刷新并支持安全热重载\"" +
                "                  onAction=\"OnTrayClick\" />" +
                "        </group>" +
                "      </tab>" +
                "      <tab idMso=\"TabReview\">" +
                "        <group id=\"PptReviewRevGroup\" label=\"AI 审阅\">" +
                "          <button id=\"BtnRevSync\" label=\"提取更新\" size=\"large\" imageMso=\"ReviewShowMarkup\"" +
                "                  screentip=\"分别提取批注与备注\" onAction=\"OnSyncClick\" />" +
                "          <splitButton id=\"SplitRevCopyAi\" size=\"large\">" +
                "            <button id=\"BtnRevCopyAi\" label=\"复制给 AI\" imageMso=\"Copy\"" +
                "                    screentip=\"默认仅复制「审阅批注」给 AI\" onAction=\"OnCopyCommentsClick\" />" +
                "            <menu id=\"MenuRevCopyAi\">" +
                "              <button id=\"MenuRevCopyComments\" label=\"仅复制批注给 AI（默认 · 不改备注）\" imageMso=\"ReviewNewComment\" onAction=\"OnCopyCommentsClick\" />" +
                "              <button id=\"MenuRevCopyNotes\" label=\"仅复制演讲者备注给 AI\" imageMso=\"SlideNotesPageView\" onAction=\"OnCopyNotesClick\" />" +
                "              <button id=\"MenuRevCopyAll\" label=\"复制批注 + 备注给 AI\" imageMso=\"Copy\" onAction=\"OnCopyAllClick\" />" +
                "            </menu>" +
                "          </splitButton>" +
                "          <button id=\"BtnRevTray\" label=\"后台助手\" size=\"large\" imageMso=\"Refresh\"" +
                "                  screentip=\"启动轻量后台托盘小工具\" onAction=\"OnTrayClick\" />" +
                "        </group>" +
                "      </tab>" +
                "    </tabs>" +
                "  </ribbon>" +
                "</customUI>";
        }

        private Tuple<string, string> SnapshotActivePresentation()
        {
            if (_application == null) return null;
            dynamic app = _application;
            dynamic pres = null;
            try { pres = app.ActivePresentation; } catch { }
            if (pres == null) return null;

            string fullName = "";
            try { fullName = (string)pres.FullName; } catch { }

            if (string.IsNullOrEmpty(fullName) || !Path.IsPathRooted(fullName))
            {
                MessageBox.Show(
                    "当前演示文稿尚未保存到本地磁盘，请先按 Ctrl+S 保存为 .pptx 文件后再提取。",
                    "PPT Review AI 审阅",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return null;
            }

            if (!fullName.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(
                    "仅支持提取 .pptx 格式演示文稿，请先另存为 .pptx 格式。",
                    "PPT Review AI 审阅",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return null;
            }

            // Detached SaveCopyAs captures even unsaved comments/notes without altering FullName or Saved flag!
            string snapPath = CreateDetachedSnapshot(pres);
            return Tuple.Create(fullName, snapPath);
        }

        public void OnSyncClick(object control)
        {
            string snapPath = null;
            try
            {
                var pair = SnapshotActivePresentation();
                if (pair == null) return;
                snapPath = pair.Item2;

                var summary = PptNotesExtractor.SyncToCommentsJson(pair.Item1, true, snapPath);
                MessageBox.Show(
                    string.Format(
                        "提取完成（耗时 {0} ms，批注与备注已分类保存）：\n\n" +
                        "• 【审阅批注】共 {1} 条（待处理 {2} 条 / 已解决 {3} 条，含坐标与锚定元素）\n" +
                        "• 【演讲者备注】共 {4} 条（待处理 {5} 条 / 已解决 {6} 条）\n\n" +
                        "已刷新：{7}",
                        summary.ElapsedMs,
                        summary.TotalComments,
                        summary.OpenComments,
                        summary.ResolvedComments,
                        summary.TotalNotes,
                        summary.OpenNotes,
                        summary.ResolvedNotes,
                        summary.CommentsPath),
                    "PPT Review · 分类提取成功",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("提取批注失败：" + ex.Message, "PPT Review", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                try { if (!string.IsNullOrEmpty(snapPath) && File.Exists(snapPath)) File.Delete(snapPath); } catch { }
            }
        }

        public void OnCopyCommentsClick(object control)
        {
            CopyByScope("comments");
        }

        public void OnCopyNotesClick(object control)
        {
            CopyByScope("notes");
        }

        public void OnCopyAllClick(object control)
        {
            CopyByScope("all");
        }

        // Backward-compatible alias
        public void OnCopyAiClick(object control)
        {
            CopyByScope("comments");
        }

        private void CopyByScope(string scope)
        {
            string snapPath = null;
            try
            {
                var pair = SnapshotActivePresentation();
                if (pair == null) return;
                snapPath = pair.Item2;

                var summary = PptNotesExtractor.SyncToCommentsJson(pair.Item1, true, snapPath);
                string prompt = scope == "notes" ? summary.PromptNotesOnly : scope == "all" ? summary.PromptAll : summary.PromptCommentsOnly;
                string label = scope == "notes"
                    ? string.Format("仅演讲者备注（{0} 条待处理）", summary.OpenNotes)
                    : scope == "all"
                        ? string.Format("审阅批注 ({0} 条) + 演讲者备注 ({1} 条)", summary.OpenComments, summary.OpenNotes)
                        : string.Format("仅审阅批注（{0} 条待处理 · 保留演讲者备注不动）", summary.OpenComments);

                Clipboard.SetText(prompt);
                MessageBox.Show(
                    string.Format(
                        "已复制 AI 修改指令到剪贴板！\n\n" +
                        "• 发送范围：{0}\n" +
                        "• 批注 JSON：{1}\n\n" +
                        "直接粘贴到 Codex / OpenCode / Antigravity / Orca 即可让 AI 精准改稿。",
                        label,
                        summary.CommentsPath),
                    "PPT Review · 已复制给 AI",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("复制 AI 指令失败：" + ex.Message, "PPT Review", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                try { if (!string.IsNullOrEmpty(snapPath) && File.Exists(snapPath)) File.Delete(snapPath); } catch { }
            }
        }

        public void OnTrayClick(object control)
        {
            try
            {
                string dllDir = Path.GetDirectoryName(typeof(Connect).Assembly.Location) ?? "";
                string trayExe = Path.Combine(dllDir, "ppt-review-tray.exe");
                if (!File.Exists(trayExe))
                {
                    MessageBox.Show("未找到后台助手程序：" + trayExe, "PPT Review", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string deckPath = null;
                try
                {
                    dynamic app = _application;
                    if (app != null && app.ActivePresentation != null)
                    {
                        string p = (string)app.ActivePresentation.FullName;
                        if (!string.IsNullOrEmpty(p) && File.Exists(p)) deckPath = p;
                    }
                }
                catch { }

                Process.Start(new ProcessStartInfo
                {
                    FileName = trayExe,
                    Arguments = string.IsNullOrEmpty(deckPath) ? "" : "\"" + deckPath + "\"",
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show("启动后台助手失败：" + ex.Message, "PPT Review", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
