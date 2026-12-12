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
using Excel_Iterate;

internal static class UpdateCheckProbe
{
    private const string WebsiteDownloadPage = "https://gyrsmsj.com/#guide/excel/downloads";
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

    private static string ManifestJson(string version, string downloadPage = "/#guide/excel/downloads", int schema = 1, string publishedOn = null)
    {
        return @"{""schema"":" + schema + @",""products"":{
            ""word"":{""version"":""9.0.0.0"",""download_page"":""/#guide/word/downloads""},
            ""excel"":{""version"":""" + version + @""",""download_page"":""" + downloadPage + @""",""notes"":""表格更新详情"""
            + (publishedOn == null ? "" : @",""published_on"":""" + publishedOn + @"""") + @"}},
            ""files"":{""resource:excel"":{""version"":""8.0.0.0"",""available"":true}}}";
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
            Check(field("currentVersion").Text == installed.ToString() && latest.Visible && date.Visible &&
                field("versionCaption0").Text == "当前版本" && field("versionCaption1").Text == "最新版本"
                && currentDate.Visible && currentDate.Text.StartsWith("当前版本发布日期：") && date.Text.StartsWith("最新版本发布日期：")
                && currentDate.Top >= field("currentVersion").Bottom && date.Top >= latest.Bottom,
                "Each version has its own publication date below the number.");
            if (installed == new Version(0, 9, 9, 8)) Check(currentDate.Text.EndsWith("2026/12/1"), "Use the documented release date.");
            if (installed == new Version(1, 0, 0, 0))
                Check(currentDate.Text.EndsWith("2026/12/12"), "An older remote version cannot replace the current release date.");
            if (expectedStatus == "当前版本已是最新" && installed == new Version(0, 9, 9, 10))
                Check(currentDate.Text.EndsWith("2026/12/10"), "Matching versions share the manifest date.");
            if (fetch == null)
                Check(currentDate.Text.EndsWith("未提供") && date.Text.EndsWith("—"), "Unknown dates are not inferred from the local clock.");
            if (canDownload || expectedStatus == "当前版本已是最新")
                Check(latest.Text == "0.9.9.10" && date.Text.EndsWith("2026/12/10") && field("notesHeading").Text == "更新说明"
                    && notes.Text.Contains("表格更新详情"), "Metadata remains visible regardless of update availability.");
            var autoCheck = (CheckBox)field("autoCheck");
            Check(autoCheck.Text == "启动时自动检查更新" && (fetch != null || !autoCheck.Checked), "The preview checkbox defaults to unchecked.");
            Check(retry.Visible && retry.Enabled == (fetch != null) && (fetch != null || !download.Enabled), "Preview is inert and retry is separate from download.");
            var bounds = form.RectangleToScreen(form.ClientRectangle);
            foreach (var item in new[] { status, currentDate, date, latest, notes, autoCheck, retry, download })
                if (item.Visible) Check(bounds.Contains(item.RectangleToScreen(item.ClientRectangle)), "Clipped field: " + item.Name);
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
            Check(group.ChildNodes.OfType<XmlElement>().Select(x => x.GetAttribute("id")).SequenceEqual(
                new[] { "btnAgentExtension", "btnUpdateCheck" }), "Update button must be to the right of Agent extension.");
            var button = (XmlElement)group.LastChild;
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
            Check(requests == 2 && redirected.DownloadPage.AbsoluteUri == "https://www.gyrsmsj.com/#guide/excel/downloads",
                "Follow the official HTTPS redirect and resolve download paths on that host.");
            RejectRequest(request => Redirect("https://other.example.test/update/manifest.json"), "HTTP 301");
            RejectRequest(request => Redirect("https://gyrsmsj.com/login"), "HTTP 301");
            RejectRequest(request => new HttpResponseMessage(HttpStatusCode.NotFound), "HTTP 404");
            RejectRequest(request => new HttpResponseMessage(HttpStatusCode.OK)
                { Content = new StringContent("<html>登录</html>", Encoding.UTF8, "text/html") }, "官网版本接口返回了网页");
            Check(release.Version > new Version(0, 9, 9, 8), "Versions must compare numerically.");
            Check(release.Version == new Version(0, 9, 9, 10), "Use products.excel and ignore other products and resource listings.");
            Check(release.Version <= new Version(0, 9, 9, 10) && release.Version <= new Version(1, 0, 0, 0),
                "An equal or older release must not offer an update.");
            Check(release.Notes == "表格更新详情" && release.DownloadPage.AbsoluteUri == WebsiteDownloadPage,
                "The notice must preserve release notes and open the download page on the website.");
            Check(release.PublishedOn == new DateTime(2026, 12, 10), "Parse a date from the manifest.");
            Check(Read(ManifestJson("0.9.9.8")).PublishedOn == new DateTime(2026, 12, 1), "Show the official v0.9.9.8 release date for legacy manifests.");
            Check(Read(ManifestJson("0.9.9.10", publishedOn: "2026-02-30")).PublishedOn == null &&
                Read(ManifestJson("0.9.9.10")).PublishedOn == null, "Invalid or missing dates do not discard otherwise valid releases.");
            Reject(ManifestJson("0.9.9"), "Reject incomplete versions.");
            Reject(ManifestJson("0.9.9.10", "https://other.example.test/"), "Reject a different download host.");
            Reject(ManifestJson("0.9.9.10", "http://gyrsmsj.com/"), "Reject insecure downloads.");
            Reject(ManifestJson("0.9.9.10", "https://gyrsmsj.com:9443/"), "Reject a different download port.");
            Reject(@"{""schema"":1,""products"":{""excel"":{""version"":""0.9.9.10""}}}", "Reject a missing download page.");
            Reject(@"{""schema"":1,""products"":{""word"":{""version"":""9.0.0.0"",""download_page"":""/#guide/word/downloads""}}}",
                "Reject a manifest that lists only another add-in.");
            Reject(ManifestJson("0.9.9.10", schema: 2), "Reject an unsupported manifest schema.");
            CheckDialog(new Version(0, 9, 9, 8), token => Task.FromResult(release), "发现新版本", true);
            CheckRetry(release);
            CheckDialog(release.Version, token => Task.FromResult(release), "当前版本已是最新", false);
            CheckDialog(new Version(1, 0, 0, 0), token => Task.FromResult(release), "当前版本已是最新", false);
            Check(Read(ManifestJson("1.0.0.0")).PublishedOn == new DateTime(2026, 12, 12), "Use the 1.0 release date without a manifest date.");
            Check(Read(ManifestJson("1.0.0.0", publishedOn: "2026-12-13")).PublishedOn == new DateTime(2026, 12, 13),
                "An explicit publication date overrides the local release record.");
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
                    Check(published.DownloadPage.AbsoluteUri == WebsiteDownloadPage, "The website manifest must point to its Excel download page.");
                    Console.WriteLine("Website manifest: " + published.Version + " | " + published.DownloadPage);
                }
            }
            Console.WriteLine("PASS: " + checks + " website update and ribbon checks");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
