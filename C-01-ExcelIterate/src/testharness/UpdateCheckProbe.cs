using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using Excel_Iterate;

internal static class UpdateCheckProbe
{
    private const string WebsiteDownloadPage = "https://www.gyrsmsj.com/#guide/excel/downloads";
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

    private static string ManifestJson(string version, string downloadPage = "/#guide/excel/downloads", string product = "excel")
    {
        return @"{""product"":""" + product + @""",""version"":""" + version + @""",""downloadPage"":""" + downloadPage + @""",""notes"":""更新说明""}";
    }

    private sealed class WebsiteHandler : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellation)
        {
            Check(request.Method == HttpMethod.Get &&
                request.RequestUri.AbsoluteUri == "https://www.gyrsmsj.com/updates/excel.json" &&
                request.Headers.UserAgent.Count != 0 &&
                request.Headers.Accept.Any(value => value.MediaType == "application/json"),
                "The update check must request the website manifest.");
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(ManifestJson("0.9.9.10"), Encoding.UTF8, "application/json")
            });
        }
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
            var layout = form.Controls.OfType<TableLayoutPanel>().Single();
            var status = layout.Controls.OfType<TextBox>().Single();
            var download = layout.Controls.OfType<FlowLayoutPanel>().Single().Controls.Cast<Control>()
                .Single(control => control.Text == "前往下载");
            Check(status.Text.Contains(expectedStatus) && download.Visible == canDownload, "Unexpected update dialog state: " + status.Text);
            form.Close();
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

            UpdateRelease release;
            using (var client = new HttpClient(new WebsiteHandler()))
                release = UpdateCheckClient.ReadAsync(CancellationToken.None, client).GetAwaiter().GetResult();
            Check(release.Version > new Version(0, 9, 9, 8), "Versions must compare numerically.");
            Check(release.Version <= new Version(0, 9, 9, 10) && release.Version <= new Version(1, 0, 0, 0),
                "An equal or older release must not offer an update.");
            Check(release.Notes == "更新说明" && release.DownloadPage.AbsoluteUri == WebsiteDownloadPage,
                "The notice must preserve release notes and open the download page on the website.");
            Reject(ManifestJson("0.9.9"), "Reject incomplete versions.");
            Reject(ManifestJson("0.9.9.10", "https://other.example.test/"), "Reject a different download host.");
            Reject(ManifestJson("0.9.9.10", "http://www.gyrsmsj.com/"), "Reject insecure downloads.");
            Reject(ManifestJson("0.9.9.10", "https://www.gyrsmsj.com:9443/"), "Reject a different download port.");
            Reject(@"{""product"":""excel"",""version"":""0.9.9.10""}", "Reject a missing download page.");
            Reject(ManifestJson("0.9.9.10", "/#guide/word/downloads", "word"), "Reject another add-in's version on the same site.");
            CheckDialog(new Version(0, 9, 9, 8), token => Task.FromResult(release), "发现新版本 0.9.9.10", true);
            CheckDialog(release.Version, token => Task.FromResult(release), "当前版本已是最新", false);
            CheckDialog(release.Version, token => { throw new IOException("模拟连接失败"); }, "暂时无法检查更新", false);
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
