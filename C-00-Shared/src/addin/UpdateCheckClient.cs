using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;
using System.Threading;
using System.Threading.Tasks;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    internal sealed class UpdatePublication
    {
        internal readonly Version Version;
        internal readonly DateTime? PublishedOn;
        internal readonly DateTimeOffset? PublishedAt;

        internal UpdatePublication(Version version, DateTime? publishedOn, DateTimeOffset? publishedAt)
        {
            Version = version;
            PublishedOn = publishedOn;
            PublishedAt = publishedAt;
        }
    }

    internal sealed class UpdateRelease
    {
        internal readonly Version Version;
        internal readonly Uri DownloadPage;
        internal readonly string Notes;
        internal readonly DateTime? PublishedOn;
        internal readonly DateTimeOffset? PublishedAt;
        internal readonly UpdatePublication[] Publications;

        internal UpdateRelease(Version version, Uri downloadPage, string notes, DateTime? publishedOn,
            DateTimeOffset? publishedAt = null, UpdatePublication[] publications = null)
        {
            Version = version;
            DownloadPage = downloadPage;
            Notes = notes;
            PublishedOn = publishedOn;
            PublishedAt = publishedAt;
            Publications = publications;
        }

        internal UpdatePublication PublicationFor(Version version)
        {
            if (version == Version) return new UpdatePublication(Version, PublishedOn, PublishedAt);
            if (Publications != null)
                foreach (var publication in Publications)
                    if (publication.Version == version) return publication;
            return new UpdatePublication(version, UpdateCheckClient.KnownPublishedOn(version), null);
        }
    }

    internal static class UpdateCheckClient
    {
        internal static readonly Uri ManifestAddress = new Uri("https://gyrsmsj.com/update/manifest.json");
#if WPS_WORD
        internal const string ProductName = "WordUpdater";
#else
        internal const string ProductName = "Excel-Iterate";
#endif

        private static readonly HttpClient Client = new HttpClient(CreateHandler())
        {
            Timeout = TimeSpan.FromSeconds(8), MaxResponseContentBufferSize = 1024 * 1024
        };

        internal static HttpClientHandler CreateHandler()
        {
            return new HttpClientHandler
            {
                AllowAutoRedirect = false,
                UseCookies = false,
                // Select a protocol accepted by the update site even in Office hosts with legacy TLS defaults.
                SslProtocols = SslProtocols.Tls12
            };
        }

        [DataContract]
        private sealed class Manifest
        {
            [DataMember(Name = "schema", IsRequired = true)] internal int Schema;
            [DataMember(Name = "products", IsRequired = true)] internal Products Products;
        }

        [DataContract]
        private sealed class Products
        {
            [DataMember(Name = "excel")] internal Product Excel;
            [DataMember(Name = "word")] internal Product Word;
        }

        [DataContract]
        private sealed class Product
        {
            [DataMember(Name = "version", IsRequired = true)] internal string Version;
            [DataMember(Name = "download_page", IsRequired = true)] internal string DownloadPage;
            [DataMember(Name = "notes")] internal string Notes;
            [DataMember(Name = "published_on")] internal string PublishedOn;
            [DataMember(Name = "published_at")] internal string PublishedAt;
            [DataMember(Name = "releases")] internal Publication[] Releases;
        }

        [DataContract]
        private sealed class Publication
        {
            [DataMember(Name = "version", IsRequired = true)] internal string Version;
            [DataMember(Name = "published_on")] internal string PublishedOn;
            [DataMember(Name = "published_at")] internal string PublishedAt;
        }

        internal static async Task<UpdateRelease> ReadAsync(CancellationToken cancellation, HttpClient client = null)
        {
            var address = ManifestAddress;
            for (int redirects = 0; ; redirects++)
            {
                using (var request = new HttpRequestMessage(HttpMethod.Get, address))
                {
                    request.Headers.CacheControl = new CacheControlHeaderValue { NoCache = true };
                    request.Headers.UserAgent.ParseAdd(ProductName);
                    request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
                    using (var response = await (client ?? Client).SendAsync(request, cancellation).ConfigureAwait(false))
                    {
                        int status = (int)response.StatusCode;
                        if (status == 301 || status == 302 || status == 303 || status == 307 || status == 308)
                        {
                            var location = response.Headers.Location;
                            Uri redirected;
                            if (redirects == 2 || location == null || !Uri.TryCreate(address, location, out redirected) ||
                                !IsWebsiteAddress(redirected) || redirected.AbsolutePath != ManifestAddress.AbsolutePath)
                                throw new InvalidDataException("官网版本接口跳转到了其他地址（HTTP " + status + "）。");
                            address = redirected;
                            continue;
                        }
                        if (!response.IsSuccessStatusCode)
                            throw new InvalidDataException("官网版本接口返回 HTTP " + status + "。");
                        if (response.Content == null)
                            throw new InvalidDataException("官网版本接口返回了空内容。");
                        using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                        {
                            try { return ReadManifest(stream, address); }
                            catch (SerializationException error)
                            {
                                var contentType = response.Content.Headers.ContentType;
                                if (contentType != null && contentType.MediaType == "text/html")
                                    throw new InvalidDataException("官网版本接口返回了网页。请确认访客可以直接读取版本清单。", error);
                                throw;
                            }
                        }
                    }
                }
            }
        }

        internal static string FormatVersion(Version version)
        {
            if (version == null) return "—";
            return version.Revision > 0
                ? version.Major + "." + version.Minor + "." + version.Build + "." + version.Revision
                : version.Major + "." + version.Minor + "." + version.Build;
        }

        // Local release dates by exact version. Manifest dates take precedence when available.
        internal static DateTime? KnownPublishedOn(Version version)
        {
            if (version == null) return null;
#if WPS_WORD
            if (version == new Version(1, 0, 2, 0)) return new DateTime(2026, 12, 16);
            if (version == new Version(1, 0, 1, 0)) return new DateTime(2026, 12, 16);
            if (version == new Version(1, 0, 0, 0)) return new DateTime(2026, 12, 13);
            if (version == new Version(0, 9, 9, 8)) return new DateTime(2026, 12, 1);
#else
            if (version == new Version(1, 0, 2, 0)) return new DateTime(2026, 12, 16);
            if (version == new Version(1, 0, 1, 0)) return new DateTime(2026, 12, 16);
            if (version == new Version(1, 0, 0, 0)) return new DateTime(2026, 12, 12);
            if (version == new Version(0, 9, 9, 8)) return new DateTime(2026, 12, 1);
#endif
            return null;
        }

        private static bool TryParseVersion(string value, out Version version)
        {
            string[] parts = (value ?? "").Trim().Split('.');
            int major = 0, minor = 0, build = 0, revision = 0;
            bool valid = (parts.Length == 3 || parts.Length == 4) &&
                int.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out major) &&
                int.TryParse(parts[1], NumberStyles.None, CultureInfo.InvariantCulture, out minor) &&
                int.TryParse(parts[2], NumberStyles.None, CultureInfo.InvariantCulture, out build) &&
                (parts.Length == 3 || int.TryParse(parts[3], NumberStyles.None, CultureInfo.InvariantCulture, out revision)) &&
                major <= 65534 && minor <= 65534 && build <= 65534 && revision <= 65534;
            version = valid ? new Version(major, minor, build, revision) : null;
            return valid;
        }

        private static DateTime? ParsePublishedOn(string value)
        {
            DateTime date;
            return DateTime.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out date)
                ? date : (DateTime?)null;
        }

        private static DateTimeOffset? ParsePublishedAt(string value)
        {
            DateTimeOffset timestamp;
            return DateTimeOffset.TryParseExact(value, "yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out timestamp) ? timestamp : (DateTimeOffset?)null;
        }

        private static UpdatePublication ReadPublication(Publication data)
        {
            Version version;
            if (data == null || !TryParseVersion(data.Version, out version)) return null;
            var publishedOn = ParsePublishedOn(data.PublishedOn);
            var publishedAt = ParsePublishedAt(data.PublishedAt);
            return publishedOn.HasValue || publishedAt.HasValue
                ? new UpdatePublication(version, publishedOn, publishedAt) : null;
        }

        internal static UpdateRelease ReadManifest(Stream stream, Uri source = null)
        {
            var manifest = (Manifest)new DataContractJsonSerializer(typeof(Manifest)).ReadObject(stream);
            if (manifest == null || manifest.Schema != 1)
                throw new InvalidDataException("未识别官网的更新清单格式。");
#if WPS_WORD
            var data = manifest.Products == null ? null : manifest.Products.Word;
#else
            var data = manifest.Products == null ? null : manifest.Products.Excel;
#endif
            if (data == null)
                throw new InvalidDataException("未读到 " + ProductName + " 的版本信息。");
            Version version;
            if (!TryParseVersion(data.Version, out version))
                throw new InvalidDataException("未读到有效的三段版本号。");

            Uri page;
            if (string.IsNullOrWhiteSpace(data.DownloadPage) || !Uri.TryCreate(source ?? ManifestAddress, data.DownloadPage, out page) ||
                !IsWebsiteAddress(page))
                throw new InvalidDataException("下载页须位于更新网站。");
            DateTime? publishedOn = ParsePublishedOn(data.PublishedOn) ?? KnownPublishedOn(version);
            DateTimeOffset? publishedAt = ParsePublishedAt(data.PublishedAt);
            var publications = new List<UpdatePublication>();
            if (data.Releases != null)
                foreach (var item in data.Releases)
                {
                    var publication = ReadPublication(item);
                    if (publication != null) publications.Add(publication);
                }
            return new UpdateRelease(version, page, (data.Notes ?? "").Trim(), publishedOn, publishedAt,
                publications.ToArray());
        }

        private static bool IsWebsiteAddress(Uri uri)
        {
            return uri.Scheme == Uri.UriSchemeHttps && uri.Port == 443 && uri.UserInfo.Length == 0 &&
                (string.Equals(uri.IdnHost, "gyrsmsj.com", StringComparison.OrdinalIgnoreCase) ||
                 string.Equals(uri.IdnHost, "www.gyrsmsj.com", StringComparison.OrdinalIgnoreCase));
        }
    }
}
