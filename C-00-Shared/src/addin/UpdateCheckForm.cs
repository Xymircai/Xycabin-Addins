using System;
using System.Diagnostics;
using System.Globalization;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    internal sealed class UpdateCheckForm : Form
    {
        private static readonly Color Tint = Color.FromArgb(237, 244, 255);
        private static readonly Color Ice = Color.FromArgb(216, 233, 255);
        private readonly Version currentVersion;
        private readonly Func<CancellationToken, Task<UpdateRelease>> fetch;
        private CancellationTokenSource cancellation = new CancellationTokenSource();
        private readonly Label status = Caption("updateStatus", "", 10f, false);
        private readonly Label latest = Caption("latestVersion", "—", 13f, true);
        private readonly Label installedDate = Caption("installedOn", "", 9f, false);
        private readonly Label published = Caption("publishedOn", "", 9f, false);
        private DateTime? currentDate;
        private DateTime? latestDate;
        private DateTimeOffset? currentTime;
        private DateTimeOffset? latestTime;
        private readonly Label heading = Caption("notesHeading", "更新说明", 11f, true);
        private readonly TextBox message = new TextBox
        {
            Name = "releaseNotes", AccessibleName = "更新信息", Multiline = true, ReadOnly = true,
            BorderStyle = BorderStyle.None, BackColor = Color.White, Dock = DockStyle.Fill, ScrollBars = ScrollBars.Vertical,
            Margin = Padding.Empty, ForeColor = Ui.BlueDown
        };
        private readonly RoundedButton download = Ui.Button("下载更新", 98);
        private readonly RoundedButton retry = Ui.Button("检查更新", 98);
        private readonly CheckBox autoCheck = new CheckBox { AutoSize = true, Text = "启动时自动检查更新" };
        private readonly LinkLabel skipVersion = new LinkLabel { Name = "skipVersion", AutoSize = true, Text = "跳过此版本", Visible = false, LinkBehavior = LinkBehavior.HoverUnderline };
        private readonly TableLayoutPanel optionsRow = new TableLayoutPanel { ColumnCount = 2, RowCount = 1, Dock = DockStyle.Top, AutoSize = true };
        private Uri downloadPage;
        private Version latestReleaseVersion;
        private bool autoCheckSaved, checking;

        private static Label Caption(string name, string text, float size, bool bold)
        {
            var label = Ui.Label(text, size, bold);
            label.Name = name;
            label.AutoSize = true;
            label.Anchor = AnchorStyles.Left;
            label.Margin = Padding.Empty;
            label.UseMnemonic = false;
            return label;
        }

        internal UpdateCheckForm(Version version, Func<CancellationToken, Task<UpdateRelease>> fetchRelease,
            UpdateRelease initialRelease = null)
        {
            currentVersion = version;
            currentDate = UpdateCheckClient.KnownPublishedOn(version);
            fetch = fetchRelease;
            Text = "检查更新 - " + UpdateCheckClient.ProductName;
            DialogSizing.Prepare(this, "extension.updateCheck", "update", Ui.Blue);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6 };
            layout.SuspendLayout();
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < layout.RowCount; i++)
                layout.RowStyles.Add(new RowStyle(i == 3 ? SizeType.Percent : SizeType.AutoSize, i == 3 ? 100 : 0));

            BackColor = Ui.Canvas;
            var brand = Ui.TaskHeading(UpdateCheckClient.ProductName, status);
            layout.Controls.Add(brand, 0, 0);
            var card = new UiCard { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
            var versions = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, RowCount = 3 };
            versions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            versions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 32));
            versions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            var arrow = new Panel { Dock = DockStyle.Fill, Size = new Size(32, 32), Margin = Padding.Empty };
            arrow.Paint += delegate(object sender, PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TranslateTransform(arrow.Width / 2f, arrow.Height / 2f);
                float scale = g.DpiX / 96f;
                g.ScaleTransform(scale, scale);
                using (var brush = new SolidBrush(Tint)) g.FillEllipse(brush, -14, -14, 28, 28);
                using (var pen = new Pen(Ui.Green, 1.8f) { LineJoin = LineJoin.Round })
                {
                    g.DrawLine(pen, -7, 0, 7, 0);
                    g.DrawLines(pen, new[] { new Point(2, -5), new Point(7, 0), new Point(2, 5) });
                }
            };
            versions.Controls.Add(arrow, 1, 0);
            versions.SetRowSpan(arrow, 3);
            var fields = new[] { Caption("currentVersion", UpdateCheckClient.FormatVersion(version), 13f, true), latest };
            var titles = new[] { "当前版本", "最新版本" };
            for (int i = 0; i < fields.Length; i++)
            {
                var label = Caption("versionCaption" + i, titles[i], 9.5f, false);
                label.Anchor = fields[i].Anchor = AnchorStyles.None;
                label.ForeColor = Ui.InkDim;
                fields[i].AccessibleName = titles[i];
                versions.Controls.Add(label, i * 2, 0);
                fields[i].ForeColor = Ui.BlueDown;
                fields[i].Margin = new Padding(0, 2, 0, 2);
                versions.Controls.Add(fields[i], i * 2, 1);
                var date = i == 0 ? installedDate : published;
                date.AccessibleName = titles[i] + "发布日期";
                date.ForeColor = Ui.InkDim;
                date.Anchor = AnchorStyles.None;
                date.TextAlign = ContentAlignment.MiddleCenter;
                versions.Controls.Add(date, i * 2, 2);
            }
            card.Controls.Add(versions);
            layout.Controls.Add(card, 0, 1);
            versions.SizeChanged += delegate { FormatDates(versions); };
            Ui.SectionMark(heading, Ui.Green);
            layout.Controls.Add(heading, 0, 2);
            var body = new UiCard { Dock = DockStyle.Fill, Margin = Padding.Empty };
            body.Controls.Add(message);
            body.Paint += delegate(object sender, PaintEventArgs e)
            {
                if (!body.ContainsFocus || body.Width < 4 || body.Height < 4) return;
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var border = Ui.RoundRect(new RectangleF(.5f, .5f, body.Width - 1, body.Height - 1), 12f * e.Graphics.DpiX / 96f))
                using (var pen = new Pen(Ui.Blue)) e.Graphics.DrawPath(pen, border);
            };
            message.GotFocus += delegate { body.Invalidate(); };
            message.LostFocus += delegate { body.Invalidate(); };
            layout.Controls.Add(body, 0, 3);

            var actions = new TableLayoutPanel { ColumnCount = 2, RowCount = 1, Dock = DockStyle.Top, AutoSize = true };
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            retry.Name = "retry";
            retry.Click += Check;
            download.Name = "download";
            download.Click += OpenDownload;
            download.AccessibleDescription = "打开 " + UpdateCheckClient.ProductName + " 官网下载页，不会自动安装。";
            var hint = new ToolTip();
            hint.SetToolTip(download, download.AccessibleDescription);
            Disposed += delegate { hint.Dispose(); };
            foreach (var button in new[] { retry, download })
                button.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            actions.Controls.Add(retry, 0, 0);
            actions.Controls.Add(download, 1, 0);
            layout.Controls.Add(actions, 0, 5);
            autoCheck.Name = "autoCheck";
            autoCheck.ForeColor = Ui.BlueDown;
            autoCheck.Anchor = AnchorStyles.Left;
            autoCheck.Checked = autoCheckSaved = fetch == null ? true : Connect.AutoCheckForUpdates;
            autoCheck.CheckedChanged += SaveAutoCheck;
            skipVersion.LinkColor = skipVersion.ActiveLinkColor = Ui.InkDim;
            skipVersion.Anchor = AnchorStyles.Right;
            skipVersion.Margin = new Padding(8, 2, 0, 0);
            skipVersion.LinkClicked += SkipCurrentRelease;
            optionsRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            optionsRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            optionsRow.Controls.Add(autoCheck, 0, 0);
            optionsRow.Controls.Add(skipVersion, 1, 0);
            layout.Controls.Add(optionsRow, 0, 4);
            Controls.Add(layout);

            // Previously saved 470 × 250 windows must still expose the details and both actions.
            EventHandler fit = delegate
            {
                float scale = Math.Max(1f, Font.Height / 20f);
                bool compact = ClientSize.Height < 410 * scale;
                int gap = (int)Math.Round((compact ? 4 : 12) * scale);
                layout.SuspendLayout();
                int side = ClientSize.Width < 485 * scale ? 6 : 2 * gap;
                layout.Padding = new Padding(side, compact ? gap : 2 * gap, side, gap);
                brand.Padding = compact ? new Padding(5, 1, 5, 1) : new Padding(gap + 3, gap, gap + 3, gap);
                brand.Margin = new Padding(0, 0, 0, gap);
                card.Margin = new Padding(0, 0, 0, gap);
                card.Padding = new Padding(gap, gap, gap, gap);
                heading.Margin = new Padding(0, 0, 0, gap / 2);
                body.Padding = compact ? new Padding(8, 3, 6, 3) : new Padding(gap + 6, gap + 2, gap, gap);
                actions.Margin = new Padding(0, gap / 2, 0, 0);
                retry.Margin = new Padding(0, 0, gap / 2, 0);
                download.Margin = new Padding(gap / 2, 0, 0, 0);
                optionsRow.Margin = new Padding(0, gap / 2, 0, 0);
                layout.ResumeLayout(true);
            };
            SizeChanged += fit;
            FontChanged += fit;
            fit(this, EventArgs.Empty);
            Present(initialRelease, null);
            if (initialRelease == null && fetch != null) Shown += Check;
            layout.ResumeLayout(true);
        }

        protected override bool ProcessDialogKey(Keys keyData)
        {
            if (keyData != Keys.Escape) return base.ProcessDialogKey(keyData);
            Close();
            return true;
        }

        private async void Check(object sender, EventArgs e)
        {
            if (fetch == null || checking || cancellation == null) return;
            checking = true;
            Present(null, null);
            try
            {
                var release = await fetch(cancellation.Token);
                if (cancellation != null && !IsDisposed && !Disposing) Present(release, null);
            }
            catch (Exception error)
            {
                if (cancellation == null || IsDisposed || Disposing) return;
                Connect.Log("检查更新失败 [" + UpdateCheckClient.ManifestAddress + "]：" + error);
                string detail;
                if (error is InvalidDataException) detail = error.Message;
                else if (error is OperationCanceledException) detail = "连接官网超时。请检查网络后重试。";
                else if (error is HttpRequestException) detail = "无法连接官网。请检查网络后重试。";
                else if (error is SerializationException || error is XmlException) detail = "官网返回的版本清单格式无法识别。";
                else detail = "暂时无法检查更新，请查看插件日志。";
                Present(null, detail);
            }
            finally { checking = false; }
        }

        private void FormatDates(TableLayoutPanel versions)
        {
            int width = (versions.ClientSize.Width - (int)versions.ColumnStyles[1].Width) / 2;
            foreach (var label in new[] { installedDate, published })
            {
                DateTime? date = label == installedDate ? currentDate : latestDate;
                DateTimeOffset? time = label == installedDate ? currentTime : latestTime;
                string value = time.HasValue ? time.Value.ToString("yyyy/M/d HH:mm:ss", CultureInfo.InvariantCulture)
                    : date.HasValue ? date.Value.ToString("yyyy/M/d", CultureInfo.InvariantCulture)
                    : label == published && latest.Text == "—" ? "—" : "未提供";
                string title = label.AccessibleName + "：";
                bool wrap = TextRenderer.MeasureText(title + "2026/12/28 00:56:01", label.Font).Width > width;
                label.Text = title + (wrap ? Environment.NewLine : "") + value;
            }
        }

        private void Present(UpdateRelease release, string error)
        {
            bool available = release != null && release.Version > currentVersion;
            bool failed = error != null;
            downloadPage = available ? release.DownloadPage : null;
            latestReleaseVersion = available ? release.Version : null;
            if (release != null && fetch != null)
                Connect.SetUpdateBadge(available && !Connect.IsVersionSkipped(release.Version));
            bool skipped = available && Connect.IsVersionSkipped(release.Version);
            status.Text = failed ? "检查更新失败" : available ? (skipped ? "已跳过此版本提醒" : "发现新版本，可前往官网下载") : release != null ? "当前版本已是最新"
                : fetch == null ? "检查更新" : "正在检查更新…";
            latest.Text = release != null ? UpdateCheckClient.FormatVersion(release.Version) : "—";
            latestDate = release == null ? null : release.PublishedOn;
            latestTime = release == null ? null : release.PublishedAt;
            if (release != null)
            {
                var installed = release.PublicationFor(currentVersion);
                if (installed.PublishedOn.HasValue || installed.PublishedAt.HasValue)
                {
                    currentDate = installed.PublishedOn;
                    currentTime = installed.PublishedAt;
                }
            }
            FormatDates((TableLayoutPanel)published.Parent);
            status.ForeColor = failed ? Color.FromArgb(255, 207, 216) : available ? Color.FromArgb(255, 225, 145)
                : release != null ? Color.FromArgb(148, 248, 207) : Ice;
            Ui.EmphasizeTaskButton(download, available);
            Ui.EmphasizeTaskButton(retry, !available);
            latest.ForeColor = available ? Ui.Green : Ui.BlueDown;
            message.Text = failed ? error + "\r\n" + UpdateCheckClient.ManifestAddress
                : release == null ? (fetch == null ? "版本号和更新说明会显示在这里。" : "正在获取官网版本信息…")
                : string.IsNullOrWhiteSpace(release.Notes) ? "官网暂无更新说明。" : release.Notes.Replace("\r\n", "\n").Replace("\n", "\r\n");
            message.Select(0, 0);
            download.Enabled = available;
            skipVersion.Visible = available && fetch != null;
            skipVersion.Enabled = available && fetch != null && !skipped;
            skipVersion.Text = skipped ? "已跳过此版本" : "跳过此版本";
            retry.Enabled = fetch != null && (failed || release != null);
            retry.Text = failed ? "检查更新（重试）" : release == null && fetch != null ? "正在检查…" : "检查更新";
        }

        private void ShowProblem(string detail)
        {
            message.AppendText("\r\n\r\n" + detail);
            message.SelectionStart = message.TextLength;
            message.ScrollToCaret();
        }

        private void SkipCurrentRelease(object sender, LinkLabelLinkClickedEventArgs e)
        {
            if (latestReleaseVersion == null || fetch == null) return;
            try
            {
                Connect.SetSkippedUpdateVersion(latestReleaseVersion);
                skipVersion.Text = "已跳过此版本";
                skipVersion.Enabled = false;
                status.Text = "已跳过此版本提醒";
            }
            catch (Exception error)
            {
                Connect.Log("保存跳过版本设置失败：" + error.Message);
                ShowProblem("无法保存跳过此版本设置。");
            }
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
                ShowProblem("无法保存自动检查更新设置。");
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
                if (downloadPage == null || checking) return;
                using (Process.Start(new ProcessStartInfo(downloadPage.AbsoluteUri) { UseShellExecute = true })) { }
                Close();
            }
            catch (Exception error)
            {
                Connect.Log("打开更新下载页失败：" + error.Message);
                ShowProblem("无法打开浏览器，请复制下载页地址。\r\n" + downloadPage.AbsoluteUri);
            }
        }
    }
}
