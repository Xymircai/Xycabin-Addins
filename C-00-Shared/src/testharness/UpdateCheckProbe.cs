using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Security.Authentication;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
#if WPS_WORD
using WordUpdater;
#else
using Excel_Iterate;
#endif

internal static class UpdateCheckProbe
{
#if WPS_WORD
    private const string ProductSlug = "word";
    private const string OtherSlug = "excel";
    private const string DownloadPath = "/#guide/word/downloads";
    private const string OtherDownloadPath = "/#guide/excel/downloads";
    private const string WebsiteDownloadPage = "https://gyrsmsj.com/#guide/word/downloads";
    private const string WwwDownloadPage = "https://www.gyrsmsj.com/#guide/word/downloads";
    private const string ExpectedNotes = "文字更新详情";
    private const string V1000DateText = "2026/12/13";
    private static readonly DateTime V1000Date = new DateTime(2026, 12, 13);
    private const string V1000OverrideText = "2026-12-14";
    private static readonly DateTime V1000OverrideDate = new DateTime(2026, 12, 14);
#else
    private const string ProductSlug = "excel";
    private const string OtherSlug = "word";
    private const string DownloadPath = "/#guide/excel/downloads";
    private const string OtherDownloadPath = "/#guide/word/downloads";
    private const string WebsiteDownloadPage = "https://gyrsmsj.com/#guide/excel/downloads";
    private const string WwwDownloadPage = "https://www.gyrsmsj.com/#guide/excel/downloads";
    private const string ExpectedNotes = "表格更新详情";
    private const string V1000DateText = "2026/12/12";
    private static readonly DateTime V1000Date = new DateTime(2026, 12, 12);
    private const string V1000OverrideText = "2026-12-13";
    private static readonly DateTime V1000OverrideDate = new DateTime(2026, 12, 13);
#endif
    private static int checks;

    private static void Check(bool condition, string detail)
    {
        if (!condition) throw new InvalidOperationException(detail);
        checks++;
    }

    private static UpdateRelease Read(string json)
    {
        using (var content = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            return UpdateCheckClient.ReadManifest(content);
    }

    private static string ManifestJson(string version, string downloadPage = DownloadPath, int schema = 1,
        string publishedOn = null, string publishedAt = null, string releases = null)
    {
        return @"{""schema"":" + schema + @",""products"":{
            """ + OtherSlug + @""":{""version"":""9.0.0.0"",""download_page"":""" + OtherDownloadPath + @"""},
            """ + ProductSlug + @""":{""version"":""" + version + @""",""download_page"":""" + downloadPage + @""",""notes"":""" + ExpectedNotes + @""""
            + (publishedOn == null ? "" : @",""published_on"":""" + publishedOn + @"""")
            + (publishedAt == null ? "" : @",""published_at"":""" + publishedAt + @"""")
            + (releases == null ? "" : @",""releases"":" + releases) + @"}},
            ""files"":{""resource:" + ProductSlug + @""":{""version"":""8.0.0.0"",""available"":true}}}";
    }

    private sealed class WebsiteHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, HttpResponseMessage> response;

        internal WebsiteHandler(Func<HttpRequestMessage, HttpResponseMessage> response)
        { this.response = response; }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellation)
        {
            if (response != null) return Task.FromResult(response(request));
            Check(request.Method == HttpMethod.Get &&
                request.RequestUri.AbsoluteUri == "https://gyrsmsj.com/update/manifest.json" &&
                request.Headers.UserAgent.Count != 0 &&
                request.Headers.Accept.Any(value => value.MediaType == "application/json"),
                "The update check must request the website manifest.");
            return Task.FromResult(JsonResponse());
        }
    }

    private static HttpResponseMessage JsonResponse()
    {
        return new HttpResponseMessage(HttpStatusCode.OK)
        { Content = new StringContent(ManifestJson("0.9.9.10", publishedOn: "2026-12-10"), Encoding.UTF8, "application/json") };
    }

    private static HttpResponseMessage Redirect(string destination)
    {
        var response = new HttpResponseMessage(HttpStatusCode.MovedPermanently);
        response.Headers.Location = new Uri(destination);
        return response;
    }

    private static UpdateRelease Fetch(Func<HttpRequestMessage, HttpResponseMessage> response = null)
    {
        using (var client = new HttpClient(new WebsiteHandler(response)))
            return UpdateCheckClient.ReadAsync(CancellationToken.None, client).GetAwaiter().GetResult();
    }

    private static void RejectRequest(Func<HttpRequestMessage, HttpResponseMessage> response, string expected)
    {
        try { Fetch(response); }
        catch (InvalidDataException error)
        {
            Check(error.Message.Contains(expected), "Unexpected request diagnostic: " + error.Message);
            return;
        }
        throw new InvalidOperationException("Expected request failure: " + expected);
    }

    private static void Reject(string json, string detail)
    {
        try { Read(json); }
        catch (InvalidDataException) { checks++; return; }
        catch (SerializationException) { checks++; return; }
        throw new InvalidOperationException(detail);
    }

    private static void CheckDialog(Version installed, Func<CancellationToken, Task<UpdateRelease>> fetch,
        string expectedStatus, bool canDownload)
    {
        using (var form = new UpdateCheckForm(installed, fetch))
        {
            form.Opacity = 0;
            form.Show();
            Application.DoEvents();
            Check(form.Controls.Find("download", true).Single().Text == "下载更新" &&
                form.Controls.Find("retry", true).Single().Text.StartsWith("检查更新"), "Keep check and download actions distinct.");
            form.Size = form.MinimumSize;
            Application.DoEvents();
            Func<string, Control> field = name => form.Controls.Find(name, true).Single();
            var status = field("updateStatus");
            var notes = field("releaseNotes");
            var latest = field("latestVersion");
            var date = field("publishedOn");
            var currentDate = field("installedOn");
            var download = field("download");
            var retry = field("retry");
            Check((status.Text + " " + notes.Text).Contains(expectedStatus) && download.Visible && download.Enabled == canDownload,
                "Unexpected update dialog state: " + status.Text + " " + notes.Text);
            Check(field("currentVersion").Text == UpdateCheckClient.FormatVersion(installed) && latest.Visible && date.Visible &&
                field("versionCaption0").Text == "当前版本" && field("versionCaption1").Text == "最新版本"
                && currentDate.Visible && currentDate.Text.StartsWith("当前版本发布日期：") && date.Text.StartsWith("最新版本发布日期：")
                && currentDate.Top >= field("currentVersion").Bottom && date.Top >= latest.Bottom,
                "Each version has its own publication date below the number.");
            if (installed == new Version(0, 9, 9, 8)) Check(currentDate.Text.EndsWith("2026/12/1"), "Use the documented release date.");
            if (installed == new Version(1, 0, 0, 0))
                Check(currentDate.Text.EndsWith(V1000DateText), "An older remote version cannot replace the current release date.");
            if (installed == new Version(1, 0, 1, 0))
                Check(currentDate.Text.EndsWith("2026/12/16"), "Use the 1.0.1 documented release date.");
            if (expectedStatus == "当前版本已是最新" && installed == new Version(0, 9, 9, 10))
                Check(currentDate.Text.EndsWith("2026/12/10"), "Matching versions share the manifest date.");
            if (fetch == null)
                Check(currentDate.Text.EndsWith("未提供") && date.Text.EndsWith("—"), "Unknown dates are not inferred from the local clock.");
            if (canDownload || expectedStatus == "当前版本已是最新")
                Check(latest.Text == "0.9.9.10" && date.Text.EndsWith("2026/12/10") && field("notesHeading").Text == "更新说明"
                    && notes.Text.Contains(ExpectedNotes), "Metadata remains visible regardless of update availability.");
            var autoCheck = (CheckBox)field("autoCheck");
            Check(autoCheck.Text == "启动时自动检查更新" && (fetch != null || autoCheck.Checked), "Auto-check defaults to enabled.");
            var skip = field("skipVersion");
            Check(skip.Visible == (canDownload && fetch != null), "Skip-version action is shown only when a real update is available.");
            Check(retry.Visible && retry.Enabled == (fetch != null) && (fetch != null || !download.Enabled), "Preview is inert and retry is separate from download.");
            var bounds = form.RectangleToScreen(form.ClientRectangle);
            foreach (var item in new[] { status, currentDate, date, latest, notes, autoCheck, skip, retry, download })
                if (item.Visible) Check(bounds.Contains(item.RectangleToScreen(item.ClientRectangle)), "Clipped field: " + item.Name);
            form.Close();
        }
    }

    private static void CheckPreciseDates()
    {
        const string history = @"[{""version"":""1.1.8.0"",""published_on"":""2026-12-23"",""published_at"":""2026-12-23T00:56:01+08:00""},"
            + @"{""version"":""bad"",""published_at"":""2026-12-23T00:56:01+08:00""},"
            + @"{""version"":""1.0.0"",""published_on"":""2026-12-10""}]";
        var precise = Read(ManifestJson("1.1.9", publishedOn: "2026-12-24",
            publishedAt: "2026-12-24T08:09:10+08:00", releases: history));
        var installed = precise.PublicationFor(new Version(1, 1, 8, 0));
        Check(installed.PublishedAt == new DateTimeOffset(2026, 12, 23, 0, 56, 1, TimeSpan.FromHours(8)) &&
            installed.PublishedAt.Value.Offset == TimeSpan.FromHours(8) &&
            precise.PublicationFor(new Version(1, 0, 0, 0)).PublishedOn == new DateTime(2026, 12, 10),
            "Read precise per-version timestamps and retain date-only history.");
        Check(Read(ManifestJson("0.9.9.10", publishedAt: "2026-12-23 00:56:01")).PublishedAt == null,
            "Reject timestamps without an explicit ISO offset without discarding the release.");
        using (var form = new UpdateCheckForm(new Version(1, 1, 8, 0), token => Task.FromResult(precise)))
        {
            form.Opacity = 0;
            form.Show();
            Application.DoEvents();
            form.Size = form.MinimumSize;
            Application.DoEvents();
            var currentDate = form.Controls.Find("installedOn", true).Single();
            var latestDate = form.Controls.Find("publishedOn", true).Single();
            Check(currentDate.Text.EndsWith("2026/12/23 00:56:01") && latestDate.Text.EndsWith("2026/12/24 08:09:10"),
                "Show distinct precise timestamps for the installed and latest versions.");
            var bounds = form.RectangleToScreen(form.ClientRectangle);
            Check(bounds.Contains(currentDate.RectangleToScreen(currentDate.ClientRectangle)) &&
                bounds.Contains(latestDate.RectangleToScreen(latestDate.ClientRectangle)), "Precise timestamps remain inside the minimum dialog.");
            form.Close();
        }
    }

    private static void CheckRetry(UpdateRelease release)
    {
        int calls = 0;
        var response = new TaskCompletionSource<UpdateRelease>();
        using (var form = new UpdateCheckForm(new Version(0, 9, 9, 8), token =>
        {
            if (++calls == 1) throw new HttpRequestException();
            return response.Task;
        }))
        {
            form.Opacity = 0;
            form.Show();
            Application.DoEvents();
            var retry = (Button)form.Controls.Find("retry", true).Single();
            var download = (Button)form.Controls.Find("download", true).Single();
            Check(retry.Visible && retry.Enabled && !download.Enabled, "Network errors offer retry only.");
            retry.PerformClick();
            retry.PerformClick();
            Check(calls == 2 && !retry.Enabled && !download.Enabled, "A pending check cannot be started twice.");
            response.SetResult(release);
            Application.DoEvents();
            Check(retry.Enabled && download.Enabled && form.Controls.Find("latestVersion", true).Single().Text == release.Version.ToString(),
                "A successful retry replaces the error with the new version.");
            form.Close();
        }
        int refresh = 0;
        using (var notice = new UpdateCheckForm(new Version(0, 9, 9, 8),
            token => { refresh++; throw new HttpRequestException(); }, release))
        {
            notice.Opacity = 0;
            notice.Show();
            Application.DoEvents();
            var download = (Button)notice.Controls.Find("download", true).Single();
            Check(refresh == 0 && download.Enabled, "Startup uses the release already fetched.");
            ((Button)notice.Controls.Find("retry", true).Single()).PerformClick();
            Check(refresh == 1 && !download.Enabled && notice.Controls.Find("latestVersion", true).Single().Text == "—"
                && notice.Controls.Find("publishedOn", true).Single().Text.EndsWith("—")
                && notice.Controls.Find("installedOn", true).Single().Text.EndsWith("2026/12/1"),
                "A failed recheck clears the cached version and disables the stale link.");
            notice.Close();
        }
        var late = new TaskCompletionSource<UpdateRelease>();
        CancellationToken pending = CancellationToken.None;
        using (var form = new UpdateCheckForm(release.Version, token => { pending = token; return late.Task; }))
        {
            form.Opacity = 0;
            form.Show();
            Application.DoEvents();
            form.Close();
            Check(pending.IsCancellationRequested, "Close cancels the outstanding request.");
            late.SetResult(release);
            Application.DoEvents();
            Check(form.IsDisposed, "Late completion must not reopen the form.");
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            var ribbon = new XmlDocument();
            ribbon.LoadXml(RibbonConfig.RibbonXml);
            var group = ribbon.SelectSingleNode("//*[@id='grpExtension']");
            var commands = group.ChildNodes.OfType<XmlElement>().Select(x => x.GetAttribute("id")).ToArray();
            var updateIndex = Array.IndexOf(commands, "btnUpdateCheck");
            Check(updateIndex > 0 && commands[updateIndex - 1] == "btnAgentExtension",
                "Update button must be immediately to the right of Agent extension.");
            var button = group.ChildNodes.OfType<XmlElement>().Single(x => x.GetAttribute("id") == "btnUpdateCheck");
            Check(button.GetAttribute("label") == "检查更新" && button.GetAttribute("onAction") == "OnCheckForUpdates",
                "Update button must invoke the check callback.");

            var defaultProtocols = ServicePointManager.SecurityProtocol;
            using (var handler = UpdateCheckClient.CreateHandler())
                Check(handler.SslProtocols == SslProtocols.Tls12 && handler.ServerCertificateCustomValidationCallback == null &&
                    !handler.AllowAutoRedirect && !handler.UseCookies,
                    "The update handler must use TLS 1.2, standard certificate validation, and explicit redirects.");
            Check(ServicePointManager.SecurityProtocol == defaultProtocols, "The update handler must not modify the host's TLS defaults.");

            UpdateRelease release = Fetch();
            int requests = 0;
            var redirected = Fetch(request =>
            {
                requests++;
                if (request.RequestUri.Host == "gyrsmsj.com") return Redirect("https://www.gyrsmsj.com/update/manifest.json");
                return JsonResponse();
            });
            Check(requests == 2 && redirected.DownloadPage.AbsoluteUri == WwwDownloadPage,
                "Follow the official HTTPS redirect and resolve download paths on that host.");
            RejectRequest(request => Redirect("https://other.example.test/update/manifest.json"), "HTTP 301");
            RejectRequest(request => Redirect("https://gyrsmsj.com/login"), "HTTP 301");
            RejectRequest(request => new HttpResponseMessage(HttpStatusCode.NotFound), "HTTP 404");
            RejectRequest(request => new HttpResponseMessage(HttpStatusCode.OK)
                { Content = new StringContent("<html>登录</html>", Encoding.UTF8, "text/html") }, "官网版本接口返回了网页");
            Check(release.Version > new Version(0, 9, 9, 8), "Versions must compare numerically.");
            Check(release.Version == new Version(0, 9, 9, 10), "Use products." + ProductSlug + " and ignore other products and resource listings.");
            Check(release.Version <= new Version(0, 9, 9, 10) && release.Version <= new Version(1, 0, 0, 0),
                "An equal or older release must not offer an update.");
            Check(release.Notes == ExpectedNotes && release.DownloadPage.AbsoluteUri == WebsiteDownloadPage,
                "The notice must preserve release notes and open the download page on the website.");
            Check(release.PublishedOn == new DateTime(2026, 12, 10), "Parse a date from the manifest.");
            Check(Read(ManifestJson("0.9.9.8")).PublishedOn == new DateTime(2026, 12, 1), "Show the official v0.9.9.8 release date for legacy manifests.");
            Check(Read(ManifestJson("0.9.9.10", publishedOn: "2026-02-30")).PublishedOn == null &&
                Read(ManifestJson("0.9.9.10")).PublishedOn == null, "Invalid or missing dates do not discard otherwise valid releases.");
            Check(Read(ManifestJson("1.0.1")).Version == new Version(1, 0, 1, 0) &&
                UpdateCheckClient.FormatVersion(new Version(1, 0, 1, 0)) == "1.0.1" &&
                Read(ManifestJson("1.0.1")).PublishedOn == new DateTime(2026, 12, 16),
                "Parse three-segment versions and map 1.0.1 release date.");
            Reject(ManifestJson("1.0"), "Reject two-segment incomplete versions.");
            Reject(ManifestJson("1.0.0.0.1"), "Reject five-segment versions.");
            Reject(ManifestJson("0.9.9.10", "https://other.example.test/"), "Reject a different download host.");
            Reject(ManifestJson("0.9.9.10", "http://gyrsmsj.com/"), "Reject insecure downloads.");
            Reject(ManifestJson("0.9.9.10", "https://gyrsmsj.com:9443/"), "Reject a different download port.");
            Reject(@"{""schema"":1,""products"":{""" + ProductSlug + @""":{""version"":""0.9.9.10""}}}", "Reject a missing download page.");
            Reject(@"{""schema"":1,""products"":{""" + OtherSlug + @""":{""version"":""9.0.0.0"",""download_page"":""" + OtherDownloadPath + @"""}}}",
                "Reject a manifest that lists only another add-in.");
            Reject(ManifestJson("0.9.9.10", schema: 2), "Reject an unsupported manifest schema.");
            CheckPreciseDates();
            CheckDialog(new Version(0, 9, 9, 8), token => Task.FromResult(release), "发现新版本", true);
            CheckRetry(release);
            CheckDialog(release.Version, token => Task.FromResult(release), "当前版本已是最新", false);
            CheckDialog(new Version(1, 0, 0, 0), token => Task.FromResult(release), "当前版本已是最新", false);
            CheckDialog(new Version(1, 0, 1, 0), token => Task.FromResult(release), "当前版本已是最新", false);
            Check(Read(ManifestJson("1.0.0.0")).PublishedOn == V1000Date, "Use the 1.0 release date without a manifest date.");
            Check(Read(ManifestJson("1.0.0")).PublishedOn == V1000Date, "Accept three-segment 1.0.0 manifest.");
            Check(Read(ManifestJson("1.0.0.0", publishedOn: V1000OverrideText)).PublishedOn == V1000OverrideDate,
                "An explicit publication date overrides the local release record.");
            // Verify default-enabled auto-check, native startup notification hook, ribbon red-dot badge, and skip-version suppression in an isolated registry key.
            string probeReg = @"Software\XyCabin\UpdateCheckProbe-" + Guid.NewGuid().ToString("N");
            Connect.UpdateSettingsKeyOverride = probeReg;
            int notified = 0;
            Connect.StartupNotifierOverride = r => notified++;
            try
            {
                Check(Connect.AutoCheckForUpdates, "Auto-check defaults to enabled when no registry preference exists.");
                var newer = Read(ManifestJson("1.0.2", publishedOn: "2026-12-20"));
                Connect.HandleStartupRelease(newer, new Version(1, 0, 1, 0));
                Check(notified == 1 && UiIcons.UpdateBadgeVisible, "Newer release activates red-dot badge and triggers startup notification.");
                using (var badged = UiIcons.CreateCommandRibbon("btnUpdateCheck", "update", 32, 32))
                {
                    bool hasRedDot = false;
                    for (int y = 0; y < 14 && !hasRedDot; y++)
                        for (int x = 18; x < 32 && !hasRedDot; x++)
                        {
                            var px = badged.GetPixel(x, y);
                            if (px.R > 190 && px.G < 80 && px.B < 90) hasRedDot = true;
                        }
                    Check(hasRedDot, "Ribbon icon renders red notification badge when update is pending.");
                }
                Connect.SetSkippedUpdateVersion(newer.Version);
                Check(Connect.IsVersionSkipped(newer.Version) && !UiIcons.UpdateBadgeVisible, "Skipping version persists and clears ribbon badge.");
                Connect.HandleStartupRelease(newer, new Version(1, 0, 1, 0));
                Check(notified == 1 && !UiIcons.UpdateBadgeVisible, "Skipped version does not re-notify or restore badge.");
                var nextRelease = Read(ManifestJson("1.0.3", publishedOn: "2026-12-25"));
                Connect.HandleStartupRelease(nextRelease, new Version(1, 0, 1, 0));
                Check(notified == 2 && UiIcons.UpdateBadgeVisible, "A newer release after the skipped version notifies again.");
                Connect.SetUpdateBadge(false);
            }
            finally
            {
                Connect.StartupNotifierOverride = null;
                Connect.UpdateSettingsKeyOverride = null;
                Connect.SetUpdateBadge(false);
                try { Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(probeReg, false); } catch { }
            }
            CheckDialog(release.Version, token => { throw new IOException("模拟连接失败"); }, "暂时无法检查更新", false);
            CheckDialog(release.Version, token => { throw new HttpRequestException("模拟网络错误"); }, "无法连接官网", false);
            CheckDialog(release.Version, token => { throw new TaskCanceledException(); }, "连接官网超时", false);
            CheckDialog(release.Version, token => { throw new InvalidDataException("官网版本接口返回 HTTP 404。"); }, "HTTP 404", false);
            CheckDialog(release.Version, null, "版本号和更新说明会显示在这里", false);
            if (args.Length == 1)
            {
                using (var source = File.OpenRead(args[0]))
                {
                    var published = UpdateCheckClient.ReadManifest(source);
                    Check(published.DownloadPage.AbsoluteUri == WebsiteDownloadPage, "The website manifest must point to its " + ProductSlug + " download page.");
                    Console.WriteLine("Website manifest: " + published.Version + " | " + published.DownloadPage);
                }
            }
            Console.WriteLine("PASS: " + checks + " website update and ribbon checks (" + UpdateCheckClient.ProductName + ")");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
