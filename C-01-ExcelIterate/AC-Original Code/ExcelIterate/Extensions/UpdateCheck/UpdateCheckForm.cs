using System;
using System.Diagnostics;
using System.Globalization;
using System.Drawing;
using System.IO;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

namespace Excel_Iterate
{
    internal sealed class UpdateCheckForm : Form
    {
        private readonly Version currentVersion;
        private readonly Func<CancellationToken, Task<UpdateRelease>> fetch;
        private CancellationTokenSource cancellation = new CancellationTokenSource();
        private readonly TextBox message = new TextBox
        {
            AccessibleName = "更新信息", Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
            BorderStyle = BorderStyle.None, Dock = DockStyle.Fill
        };
        private readonly RoundedButton download = Ui.Button("前往下载", 115);
        private readonly CheckBox autoCheck = new CheckBox { AutoSize = true, Text = "启动时自动检查更新" };
        private Uri downloadPage;
        private bool autoCheckSaved;

        internal UpdateCheckForm(Version version, Func<CancellationToken, Task<UpdateRelease>> fetchRelease)
        {
            currentVersion = version;
            fetch = fetchRelease;
            Text = "检查更新";
            DialogSizing.Prepare(this, "extension.updateCheck", "update", Ui.Blue);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 4 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(Ui.Label("Excel-Iterate", 11f, true), 0, 0);
            message.BackColor = Ui.Canvas;
            ShowRelease("正在检查更新…", null);
            layout.Controls.Add(message, 0, 1);
            autoCheck.Checked = autoCheckSaved = fetch != null && Connect.AutoCheckForUpdates;
            autoCheck.CheckedChanged += SaveAutoCheck;
            layout.Controls.Add(autoCheck, 0, 2);
            var actions = Ui.ActionBar();
            var close = Ui.Button("关闭", 85);
            close.Click += delegate { Close(); };
            CancelButton = close;
            Ui.StylePrimary(download);
            download.Visible = false;
            download.Click += OpenDownload;
            actions.Controls.AddRange(new Control[] { download, close });
            layout.Controls.Add(actions, 0, 3);
            Controls.Add(layout);
            Shown += Check;
        }

        private async void Check(object sender, EventArgs e)
        {
            if (fetch == null)
            {
                ShowRelease("版本号和更新说明会显示在这里。", null);
                return;
            }
            try
            {
                var release = await fetch(cancellation.Token);
                if (cancellation == null || IsDisposed || Disposing) return;
                bool hasUpdate = release.Version > currentVersion;
                ShowRelease(hasUpdate ? "发现新版本 " + release.Version : "当前版本已是最新。", release);
                downloadPage = release.DownloadPage;
                download.Visible = hasUpdate;
            }
            catch (Exception error)
            {
                if (cancellation == null || IsDisposed || Disposing) return;
                Connect.Log("检查更新失败 [" + UpdateCheckClient.ManifestAddress + "]：" + error);
                string detail;
                if (error is InvalidDataException) detail = error.Message;
                else if (error is OperationCanceledException) detail = "连接官网超时。请确认这台电脑能打开版本接口。";
                else if (error is HttpRequestException) detail = "无法连接官网。请在这台电脑的浏览器中打开版本接口。";
                else if (error is SerializationException || error is XmlException) detail = "官网返回的版本清单格式无法识别。";
                else detail = "暂时无法检查更新，请查看插件日志。";
                ShowRelease(detail + "\r\n" + UpdateCheckClient.ManifestAddress, null);
            }
        }

        private void ShowRelease(string status, UpdateRelease release)
        {
            string date = release == null ? "—" : release.PublishedOn.HasValue
                ? release.PublishedOn.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "未提供";
            string notes = release == null ? "—" : string.IsNullOrEmpty(release.Notes) ? "官网暂无更新说明。" : release.Notes;
            message.Text = status + "\r\n\r\n版本信息\r\n当前版本：" + currentVersion
                + "\r\n最新版本：" + (release == null ? "—" : release.Version.ToString())
                + "\r\n发布日期：" + date + "\r\n\r\n更新说明\r\n" + notes;
        }

        private void SaveAutoCheck(object sender, EventArgs e)
        {
            if (autoCheck.Checked == autoCheckSaved || fetch == null) return;
            try
            {
                Connect.SetAutoCheckForUpdates(autoCheck.Checked);
                autoCheckSaved = autoCheck.Checked;
            }
            catch (Exception error)
            {
                autoCheck.Checked = autoCheckSaved;
                Connect.Log("保存自动检查更新设置失败：" + error.Message);
                message.AppendText("\r\n\r\n无法保存自动检查更新设置。");
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && cancellation != null)
            {
                var pending = cancellation;
                cancellation = null;
                pending.Cancel();
                pending.Dispose();
            }
            base.Dispose(disposing);
        }

        private void OpenDownload(object sender, EventArgs e)
        {
            try
            {
                using (Process.Start(new ProcessStartInfo(downloadPage.AbsoluteUri) { UseShellExecute = true })) { }
                Close();
            }
            catch (Exception error)
            {
                Connect.Log("打开更新下载页失败：" + error.Message);
                message.AppendText("\r\n\r\n无法打开浏览器。请复制这个下载页地址：\r\n" + downloadPage.AbsoluteUri);
            }
        }
    }
}
