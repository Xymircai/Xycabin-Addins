using System;
using System.Diagnostics;
using System.Drawing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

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
        private Uri downloadPage;

        internal UpdateCheckForm(Version version, Func<CancellationToken, Task<UpdateRelease>> fetchRelease)
        {
            currentVersion = version;
            fetch = fetchRelease;
            Text = "检查更新";
            DialogSizing.Prepare(this, "extension.updateCheck", "update", Ui.Blue);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 3 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(Ui.Label("Excel-Iterate  当前版本 " + currentVersion, 11f, true), 0, 0);
            message.BackColor = Ui.Canvas;
            message.Text = "正在检查更新…";
            layout.Controls.Add(message, 0, 1);
            var actions = Ui.ActionBar();
            var close = Ui.Button("关闭", 85);
            close.Click += delegate { Close(); };
            CancelButton = close;
            Ui.StylePrimary(download);
            download.Visible = false;
            download.Click += OpenDownload;
            actions.Controls.AddRange(new Control[] { download, close });
            layout.Controls.Add(actions, 0, 2);
            Controls.Add(layout);
            Shown += Check;
        }

        private async void Check(object sender, EventArgs e)
        {
            if (fetch == null)
            {
                message.Text = "版本号和更新说明会显示在这里。";
                return;
            }
            try
            {
                var release = await fetch(cancellation.Token);
                if (cancellation == null || IsDisposed || Disposing) return;
                if (release.Version <= currentVersion)
                {
                    message.Text = "当前版本已是最新。";
                    return;
                }
                message.Text = "发现新版本 " + release.Version + (release.Notes.Length == 0 ? "" : "\r\n\r\n" + release.Notes);
                downloadPage = release.DownloadPage;
                download.Visible = true;
            }
            catch (Exception error)
            {
                if (cancellation == null || IsDisposed || Disposing) return;
                Connect.Log("检查更新失败：" + error.Message);
                message.Text = "暂时无法检查更新，请稍后重试。";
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
                message.Text = "无法打开浏览器。请复制这个下载页地址：\r\n" + downloadPage.AbsoluteUri;
            }
        }
    }
}
