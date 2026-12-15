using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace PptReviewLauncher
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            string appDir = AppDomain.CurrentDomain.BaseDirectory;
            string cliEntry = Path.Combine(appDir, "cli", "index.ts");
            if (!File.Exists(cliEntry))
            {
                MessageBox.Show(
                    "未找到核心入口文件：" + cliEntry + "\n请重新运行 PPT Review 安装包修复安装。",
                    "PPT 审阅批注",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return 2;
            }

            string nodeExe = FindNode();
            if (string.IsNullOrEmpty(nodeExe))
            {
                MessageBox.Show(
                    "未检测到 Node.js (>= 22.6)。\n请先安装 Node.js 后再启动 PPT 审阅批注。",
                    "PPT 审阅批注",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                return 3;
            }

            var sb = new StringBuilder();
            sb.Append('"').Append(cliEntry).Append('"').Append(" open");
            for (int i = 0; i < args.Length; i++)
            {
                sb.Append(' ').Append(QuoteArg(args[i]));
            }

            var psi = new ProcessStartInfo
            {
                FileName = nodeExe,
                Arguments = sb.ToString(),
                WorkingDirectory = appDir,
                UseShellExecute = false,
                CreateNoWindow = true
            };

            try
            {
                Process.Start(psi);
                return 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "启动 PPT 审阅批注失败：" + ex.Message,
                    "PPT 审阅批注",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return 1;
            }
        }

        private static string QuoteArg(string arg)
        {
            if (string.IsNullOrEmpty(arg)) return "\"\"";
            if (arg.IndexOfAny(new[] { ' ', '\t', '"' }) < 0) return arg;
            return "\"" + arg.Replace("\"", "\\\"") + "\"";
        }

        private static string FindNode()
        {
            string[] candidates = new[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "nodejs", "node.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "nodejs", "node.exe")
            };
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
            foreach (string c in candidates)
            {
                if (File.Exists(c)) return c;
            }
            return null;
        }
    }
}
