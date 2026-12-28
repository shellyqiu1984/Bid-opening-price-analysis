using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace SgccBidAnalyzer
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Log("main start");
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            Log("main exit");
        }

        internal static void Log(string msg)
        {
            try
            {
                File.AppendAllText(@"C:\Users\z390\Documents\deepseek-harness\default-workspace\sgcc-desktop.log",
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + msg + Environment.NewLine);
            }
            catch { }
        }
    }

    internal sealed class MainForm : Form
    {
        private readonly WebView2 webView;
        private readonly Label loading;
        private string appDir;
        private string profileDir;

        public MainForm()
        {
            Program.Log("ctor");
            var exeVer = Assembly.GetExecutingAssembly().GetName().Version;
            Text = "国网投标价格分析系统 · 批量开标分析" +
                (exeVer == null ? "" : "  v" + exeVer.Major + "." + exeVer.Minor);
            Width = 1440;
            Height = 900;
            MinimumSize = new Size(1100, 700);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(244, 247, 251);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            webView = new WebView2();
            webView.Dock = DockStyle.Fill;
            Controls.Add(webView);

            loading = new Label();
            loading.Text = "正在启动…";
            loading.Dock = DockStyle.Fill;
            loading.TextAlign = ContentAlignment.MiddleCenter;
            loading.Font = new Font("Microsoft YaHei UI", 12F);
            loading.ForeColor = Color.FromArgb(90, 105, 125);
            loading.BackColor = Color.FromArgb(244, 247, 251);
            Controls.Add(loading);
            loading.BringToFront();

            Load += MainForm_Load;
        }

        private async void MainForm_Load(object sender, EventArgs e)
        {
            Program.Log("load start");
            try
            {
                Program.Log("extract start");
                appDir = AppFiles.EnsureExtracted();
                Program.Log("extract done " + appDir);
                profileDir = Path.Combine(AppFiles.DataRoot, "WebView2");
                Directory.CreateDirectory(profileDir);

                var env = await CoreWebView2Environment.CreateAsync(null, profileDir, null);
                await webView.EnsureCoreWebView2Async(env);
                var core = webView.CoreWebView2;

                core.Settings.AreDevToolsEnabled = false;
                core.Settings.AreDefaultContextMenusEnabled = false;
                core.Settings.IsStatusBarEnabled = false;
                core.Settings.IsZoomControlEnabled = true;

                core.SetVirtualHostNameToFolderMapping(
                    "sgcc.local", appDir, CoreWebView2HostResourceAccessKind.Allow);
                core.DownloadStarting += Core_DownloadStarting;
                core.NewWindowRequested += Core_NewWindowRequested;
                core.Navigate("https://sgcc.local/batch.html");

                Program.Log("webview ready");
                loading.Visible = false;
                webView.Focus();
            }
            catch (Exception ex)
            {
                Program.Log("load error " + ex.ToString());
                MessageBox.Show(
                    this,
                    "启动失败：" + ex.Message + "\r\n\r\n" +
                    "请确认本机已安装 Microsoft Edge WebView2 运行时。\r\n" +
                    "Windows 10/11 通常已自带；如缺失，请从微软官网安装 WebView2 Runtime 后重试。",
                    "国网投标价格分析系统",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                Close();
            }
        }

        private void Core_DownloadStarting(object sender, CoreWebView2DownloadStartingEventArgs e)
        {
            try
            {
                string suggested = Path.GetFileName(e.ResultFilePath);
                if (string.IsNullOrEmpty(suggested)) suggested = "导出结果.xlsx";

                using (var dlg = new SaveFileDialog())
                {
                    dlg.Title = "保存导出文件";
                    dlg.FileName = suggested;
                    dlg.Filter = "Excel 工作簿 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*";
                    dlg.AddExtension = true;
                    dlg.OverwritePrompt = true;

                    if (dlg.ShowDialog(this) != DialogResult.OK)
                    {
                        e.Cancel = true;
                        e.Handled = true;
                        return;
                    }

                    e.ResultFilePath = dlg.FileName;
                    e.Handled = true;
                }
            }
            catch
            {
                // 出错时交给 WebView2 默认下载处理
            }
        }

        private void Core_NewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
            try { System.Diagnostics.Process.Start(e.Uri); } catch { }
        }
    }

    internal static class AppFiles
    {
        internal static readonly string DataRoot = ResolveDataRoot();

        private static string ResolveDataRoot()
        {
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrEmpty(local))
            {
                string path = Path.Combine(local, "SGCCBidAnalyzer");
                try
                {
                    Directory.CreateDirectory(path);
                    return path;
                }
                catch { }
            }

            string temp = Path.Combine(Path.GetTempPath(), "SGCCBidAnalyzer");
            Directory.CreateDirectory(temp);
            return temp;
        }

        internal static string EnsureExtracted()
        {
            string dir = Path.Combine(DataRoot, "app");
            Directory.CreateDirectory(dir);

            string[] names = { "batch.html", "batch.css", "batch.js", "batch-engine.js", "xlsx-lite.js",
                               "multi.html", "multi.css", "multi.js", "index.html",
                               "win.html", "win.css", "win.js", "stat.html", "stat.js", "pdf-table.js",
                               "vendor/pdf.min.js", "vendor/pdf.worker.min.js" };
            Assembly asm = Assembly.GetExecutingAssembly();

            foreach (string name in names)
            {
                string resource = "SGCC." + name.Replace("/", ".");
                using (Stream input = asm.GetManifestResourceStream(resource))
                {
                    if (input == null)
                        throw new InvalidOperationException("缺少内置文件：" + name);
                    string target = Path.Combine(dir, name.Replace("/", Path.DirectorySeparatorChar.ToString()));
                    Directory.CreateDirectory(Path.GetDirectoryName(target));
                    using (FileStream output = File.Create(target))
                    {
                        input.CopyTo(output);
                    }
                }
            }

            return dir;
        }
    }
}

