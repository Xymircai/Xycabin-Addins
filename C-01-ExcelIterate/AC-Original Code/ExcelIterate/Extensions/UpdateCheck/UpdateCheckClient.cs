using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Threading;
using System.Threading.Tasks;

namespace Excel_Iterate
{
    internal sealed class UpdateRelease
    {
        internal readonly Version Version;
        internal readonly Uri DownloadPage;
        internal readonly string Notes;

        internal UpdateRelease(Version version, Uri downloadPage, string notes)
        {
            Version = version;
            DownloadPage = downloadPage;
            Notes = notes;
        }
    }

    internal static class UpdateCheckClient
    {
        private static readonly Uri ManifestAddress = new Uri("https://www.gyrsmsj.com/updates/excel.json");

        private static readonly HttpClient Client = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false })
        {
            Timeout = TimeSpan.FromSeconds(8), MaxResponseContentBufferSize = 65536
        };

        [DataContract]
        private sealed class Manifest
        {
            [DataMember(Name = "product", IsRequired = true)] internal string Product;
            [DataMember(Name = "version", IsRequired = true)] internal string Version;
            [DataMember(Name = "downloadPage", IsRequired = true)] internal string DownloadPage;
            [DataMember(Name = "notes")] internal string Notes;
        }

        internal static async Task<UpdateRelease> ReadAsync(CancellationToken cancellation, HttpClient client = null)
        {
            using (var request = new HttpRequestMessage(HttpMethod.Get, ManifestAddress))
            {
                request.Headers.CacheControl = new CacheControlHeaderValue { NoCache = true };
                request.Headers.UserAgent.ParseAdd("Excel-Iterate");
                request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
                using (var response = await (client ?? Client).SendAsync(request, cancellation).ConfigureAwait(false))
                {
                    response.EnsureSuccessStatusCode();
                    using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                        return ReadManifest(stream);
                }
            }
        }

        internal static UpdateRelease ReadManifest(Stream stream)
        {
            var data = (Manifest)new DataContractJsonSerializer(typeof(Manifest)).ReadObject(stream);
            if (data == null || data.Product != "excel")
                throw new InvalidDataException("未读到 Excel-Iterate 的版本信息。");
            Version version;
            if (!Version.TryParse(data.Version, out version) || version.Revision < 0 ||
                version.Major > 65534 || version.Minor > 65534 || version.Build > 65534 || version.Revision > 65534)
                throw new InvalidDataException("未读到有效的四段版本号。");

            Uri page;
            if (string.IsNullOrWhiteSpace(data.DownloadPage) || !Uri.TryCreate(ManifestAddress, data.DownloadPage, out page) ||
                page.Scheme != Uri.UriSchemeHttps || page.UserInfo.Length != 0 ||
                !string.Equals(page.IdnHost, ManifestAddress.IdnHost, StringComparison.OrdinalIgnoreCase) || page.Port != ManifestAddress.Port)
                throw new InvalidDataException("下载页须位于更新网站。");
            return new UpdateRelease(version, page, (data.Notes ?? "").Trim());
        }
    }
}
