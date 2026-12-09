using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace Excel_Iterate
{
    internal sealed class ExternalLinkInfo
    {
        // SourcePath is the canonical link identity: a file path with the
        // original WPS sheet range suffix, if the relationship carries one.
        internal string OwnerPath, SourcePath, RawTarget, Part, Relationship;
        internal string[] AlternatePaths = new string[0];
        internal string NewPath, Status = "待填写新链接";
        internal string[] HyperlinkCells;
        internal string HyperlinkDirectory, NewHyperlinkTarget;
        internal bool BreakRequested, IsMissingPath;
        internal bool DestinationMissing;
        internal ExternalLinkInfo ValidatedSource;
        internal bool IsWorksheetHyperlink { get { return HyperlinkCells != null; } }
        internal string SourceId { get { return IsWorksheetHyperlink ? RawTarget : SourcePath ?? RawTarget; } }
        internal string ReportTarget { get { return IsWorksheetHyperlink ? "工作表超链接 | " + RawTarget : SourceId; } }
        internal string ReportStatus
        {
            get
            {
                return IsWorksheetHyperlink
                    ? Status + "。C 列填文件路径，跳转本簿填 #'工作表名'!A1，断开填「断开链接」"
                    : Status;
            }
        }
        internal string Key { get { return OwnerPath + "\n" + ReportTarget; } }
        internal string UnavailableReason
        {
            get
            {
                return SourcePath == null && !IsMissingPath && !IsWorksheetHyperlink ? "不支持的网页或非文件链接" : null;
            }
        }
    }
    internal static class XlsxLinkPackage
    {
        private const string DocumentRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string AlternateUrls = "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021";
        internal const string MissingPathSuffix = "/xlExternalLinkPath/xlPathMissing";
        private const string MissingPathStatus = "来源路径待核对（xlPathMissing），可断开或填写新链接";
        private static readonly Regex SheetRangeSuffix = new Regex(
            @"\.xls(?:[xmb])?(?<range>!!![^:\\/]+:!!![^:\\/]+)\z", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        [DllImport("mpr.dll", CharSet = CharSet.Unicode)]
        private static extern int WNetGetConnection(string localName, StringBuilder remoteName, ref int length);

        internal static Func<string, string> DriveToUncForProbe;
        private static readonly ConcurrentDictionary<string, string> DriveUncCache =
            new ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        internal static void ClearPathIdentityCache()
        {
            DriveUncCache.Clear();
        }

        private static string ResolveDriveUnc(string drive)
        {
            if (DriveToUncForProbe != null) return DriveToUncForProbe(drive) ?? "";
            return DriveUncCache.GetOrAdd(drive, QueryDriveUnc);
        }

        private static string QueryDriveUnc(string drive)
        {
            const int NoError = 0;
            const int ErrorMoreData = 234;
            const int ErrorConnectionUnavail = 1201;
            try
            {
                int length = 260;
                StringBuilder buffer = new StringBuilder(length);
                int status = WNetGetConnection(drive, buffer, ref length);
                if (status == ErrorMoreData && length > 0 && length <= 4096)
                {
                    buffer = new StringBuilder(length);
                    status = WNetGetConnection(drive, buffer, ref length);
                }
                if ((status == NoError || status == ErrorConnectionUnavail) && buffer.Length > 2)
                {
                    string unc = buffer.ToString().TrimEnd('\\');
                    if (unc.StartsWith("\\\\", StringComparison.Ordinal)) return unc;
                }
            }
            catch { }
            return "";
        }

        internal static string CanonicalFileIdentity(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return path;
            Group range = SheetRangeSuffix.Match(path).Groups["range"];
            string core = (range.Success ? path.Substring(0, range.Index) : path).Replace('/', '\\');
            if (core.Length >= 2 && core[1] == ':' && char.IsLetter(core[0]))
            {
                string drive = core.Substring(0, 2).ToUpperInvariant();
                string unc = ResolveDriveUnc(drive);
                if (!string.IsNullOrEmpty(unc))
                {
                    string rest = core.Substring(2);
                    if (!rest.StartsWith("\\", StringComparison.Ordinal)) rest = "\\" + rest;
                    return unc.TrimEnd('\\') + rest + range.Value;
                }
            }
            return core + range.Value;
        }

        internal static bool SameFileIdentity(string left, string right)
        {
            if (string.Equals(left, right, StringComparison.OrdinalIgnoreCase)) return true;
            if (string.IsNullOrEmpty(left) || string.IsNullOrEmpty(right)) return false;
            return string.Equals(CanonicalFileIdentity(left), CanonicalFileIdentity(right), StringComparison.OrdinalIgnoreCase);
        }

        internal sealed class CanonicalPathComparer : IEqualityComparer<string>
        {
            internal static readonly CanonicalPathComparer Instance = new CanonicalPathComparer();
            public bool Equals(string x, string y) { return SameFileIdentity(x, y); }
            public int GetHashCode(string obj)
            {
                return obj == null ? 0 : StringComparer.OrdinalIgnoreCase.GetHashCode(CanonicalFileIdentity(obj));
            }
        }

        internal static bool HasSheetRange(string source)
        {
            return source != null && SheetRangeSuffix.IsMatch(source);
        }

        internal static bool IsFullWindowsPath(string path)
        {
            return Regex.IsMatch(path, @"^(?:[A-Za-z]:[\\/]|\\\\[^\\/]+[\\/][^\\/]+)");
        }
        internal static string AbsoluteFileTarget(string target)
        {
            if (string.IsNullOrWhiteSpace(target)) return null;
            Uri uri;
            if (target.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
            {
                if (!Uri.TryCreate(target, UriKind.Absolute, out uri) || !uri.IsFile) return null;
                target = uri.LocalPath;
            }
            return IsFullWindowsPath(target) ? NormalizeFileTarget(null, target) : null;
        }

        private static string NormalizeFileTarget(string owner, string target)
        {
            // Some saved externalLinkPath values carry a WPS 3-D sheet range
            // after the filename. Only normalize the file portion. The
            // suffix distinguishes it from a second link to the same file.
            Group range = SheetRangeSuffix.Match(target).Groups["range"];
            string path = (range.Success ? target.Substring(0, range.Index) : target).Replace('/', '\\');
            try
            {
                if (!IsFullWindowsPath(path))
                {
                    if (owner == null) return null;
                    path = path.StartsWith("\\", StringComparison.Ordinal)
                        ? Path.Combine(Path.GetPathRoot(owner), path.TrimStart('\\'))
                        : Path.Combine(Path.GetDirectoryName(owner), path);
                }
                return Path.GetFullPath(path) + range.Value;
            }
            catch (ArgumentException) { return null; }
            catch (NotSupportedException) { return null; }
            catch (PathTooLongException) { return null; }
        }

        internal static string HostSource(string owner, string name)
        {
            if (name.StartsWith("file:", StringComparison.OrdinalIgnoreCase)) return AbsoluteFileTarget(name);
            // Native LinkSources uses Windows names, including literal percent escapes.
            return name.Contains("://") ? null : NormalizeFileTarget(owner, name);
        }

        internal static string SourceLeaf(string source)
        {
            return source.Substring(Math.Max(source.LastIndexOf('\\'), source.LastIndexOf('/')) + 1);
        }
        internal static string WpsFileUri(string file)
        {
            return UriWithUnicode(new Uri(Path.GetFullPath(file)).AbsoluteUri);
        }

        internal static string UriWithUnicode(string escaped)
        {
            // Decode only UTF-8 non-ASCII byte sequences. Keep ASCII escapes
            // such as %23, %25 and %20: SafeUnescaped would expose # as a URI
            // fragment and lose literal percent sequences in a real filename.
            return System.Text.RegularExpressions.Regex.Replace(escaped, "(?:%[0-9A-Fa-f]{2})+", delegate(System.Text.RegularExpressions.Match match)
            {
                List<byte> bytes = new List<byte>(); for (int i = 0; i < match.Value.Length; i += 3) bytes.Add(Convert.ToByte(match.Value.Substring(i + 1, 2), 16));
                System.Text.StringBuilder text = new System.Text.StringBuilder();
                for (int i = 0; i < bytes.Count; )
                {
                    if (bytes[i] < 128) { text.Append('%').Append(bytes[i++].ToString("X2")); continue; }
                    int end = i; while (end < bytes.Count && bytes[end] >= 128) end++;
                    text.Append(new System.Text.UTF8Encoding(false, true).GetString(bytes.GetRange(i, end - i).ToArray())); i = end;
                }
                return text.ToString();
            });
        }
        internal static string Resolve(string owner, string target)
        {
            if (string.IsNullOrWhiteSpace(target)) return null;
            Uri uri;
            if (Uri.TryCreate(target, UriKind.Absolute, out uri))
            {
                if (!uri.IsFile) return null;
                return NormalizeFileTarget(null, uri.LocalPath);
            }
            // Package relationship targets are URI references; decode here,
            // not on arbitrary user-entered Windows filenames containing '%'.
            return NormalizeFileTarget(owner, Uri.UnescapeDataString(target));
        }
        internal static XmlDocument Load(Stream stream)
        {
            XmlDocument xml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) xml.Load(reader);
            return xml;
        }
        internal static List<ExternalLinkInfo> Scan(string file)
        {
            return ScanRelationships(file, false);
        }
        internal static List<ExternalLinkInfo> ScanReport(string file)
        {
            return DeduplicateReport(ScanReportParts(file));
        }
        internal static List<ExternalLinkInfo> ScanReport(ZipArchive zip, string owner)
        {
            return DeduplicateReport(ScanRelationships(zip, Path.GetFullPath(owner), true));
        }
        private static List<ExternalLinkInfo> DeduplicateReport(List<ExternalLinkInfo> parts)
        {
            return parts
                .GroupBy(link => link.Key, StringComparer.OrdinalIgnoreCase)
                .Select(group => group.FirstOrDefault(link => !link.IsMissingPath) ?? group.First())
                .ToList();
        }
        internal static List<ExternalLinkInfo> ScanReportParts(string file)
        {
            return ScanRelationships(file, true);
        }
        internal static List<ExternalLinkInfo> ScanReportParts(ZipArchive zip, string owner)
        {
            return ScanRelationships(zip, Path.GetFullPath(owner), true);
        }

        private sealed class LinkRelationships
        {
            internal XmlElement Primary;
            internal XmlElement[] Alternates;
        }

        private static bool IsLinkPath(XmlElement relationship)
        {
            string type = relationship.GetAttribute("Type");
            return type.EndsWith("/externalLinkPath", StringComparison.Ordinal) ||
                type.EndsWith(MissingPathSuffix, StringComparison.Ordinal);
        }

        private static IEnumerable<LinkRelationships> LinkGroups(ZipArchive zip, ZipArchiveEntry entry, XmlDocument xml)
        {
            var paths = xml.DocumentElement.ChildNodes.OfType<XmlElement>().Where(IsLinkPath).ToArray();
            if (paths.Length <= 1)
            {
                if (paths.Length == 1) yield return new LinkRelationships { Primary = paths[0], Alternates = new XmlElement[0] };
                yield break;
            }

            // Office can save a preferred relative path and an absolute fallback
            // for the same externalBook. There is still only one formula source.
            string bookPath = "xl/externalLinks/" + entry.Name.Substring(0, entry.Name.Length - ".rels".Length);
            var bookEntry = zip.GetEntry(bookPath);
            if (bookEntry == null) throw new InvalidDataException("外部工作簿关系缺少对应部件：" + bookPath);
            XmlDocument externalLink;
            using (var stream = bookEntry.Open()) externalLink = Load(stream);
            var book = externalLink.DocumentElement.ChildNodes.OfType<XmlElement>().SingleOrDefault(node => node.LocalName == "externalBook");
            if (book == null) throw new InvalidDataException("无法识别外部工作簿的主来源：" + bookPath);
            string primaryId = book.GetAttribute("id", DocumentRelationships);
            var alternateIds = book.GetElementsByTagName("alternateUrls", AlternateUrls).OfType<XmlElement>()
                .SelectMany(node => node.ChildNodes.OfType<XmlElement>())
                .Where(node => node.NamespaceURI == AlternateUrls && (node.LocalName == "absoluteUrl" || node.LocalName == "relativeUrl"))
                .Select(node => node.GetAttribute("id", DocumentRelationships)).ToArray();
            var primary = paths.SingleOrDefault(path => path.GetAttribute("Id") == primaryId);
            var alternates = paths.Where(path => path != primary && alternateIds.Contains(path.GetAttribute("Id"))).ToArray();
            if (primary == null || alternates.Length != paths.Length - 1 || alternates.Length != alternateIds.Length)
                throw new InvalidDataException("外部工作簿的主路径与备用路径无法可靠对应：" + bookPath);
            yield return new LinkRelationships { Primary = primary, Alternates = alternates };
        }

        private static List<ExternalLinkInfo> ScanRelationships(string file, bool includeMissingPaths)
        {
            string owner = Path.GetFullPath(file);
            if (!string.Equals(Path.GetExtension(owner), ".xlsx", StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("本轮仅支持 .xlsx 工作簿。");
            using (FileStream stream = new FileStream(owner, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                return ScanRelationships(zip, owner, includeMissingPaths);
        }

        private static List<ExternalLinkInfo> ScanRelationships(ZipArchive zip, string owner, bool includeMissingPaths)
        {
            if (zip.GetEntry("xl/workbook.xml") == null) throw new InvalidOperationException("不是有效的 xlsx 工作簿。");
            if (zip.Entries.Any(e => e.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase))) throw new InvalidOperationException("工作簿含文档数字签名，请先移除文档签名后再更换链接。");
            List<ExternalLinkInfo> result = new List<ExternalLinkInfo>();
            foreach (ZipArchiveEntry entry in zip.Entries)
            {
                if (!entry.FullName.StartsWith("xl/externalLinks/_rels/", StringComparison.Ordinal) || !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) continue;
                XmlDocument xml; using (Stream input = entry.Open()) xml = Load(input);
                foreach (var group in LinkGroups(zip, entry, xml))
                {
                    XmlElement rel = group.Primary;
                    bool missingPath = rel.GetAttribute("Type").EndsWith(MissingPathSuffix, StringComparison.Ordinal);
                    if (missingPath && !includeMissingPaths) continue;
                    string target = rel.GetAttribute("Target");
                    // xlPathMissing supplies no base path. Preserve the recorded target for display.
                    var link = new ExternalLinkInfo
                    {
                        OwnerPath = owner,
                        SourcePath = missingPath ? null : Resolve(owner, target),
                        RawTarget = target,
                        Part = entry.FullName,
                        Relationship = rel.GetAttribute("Id"),
                        IsMissingPath = missingPath,
                        AlternatePaths = group.Alternates.Select(alternate => Resolve(owner, alternate.GetAttribute("Target"))).ToArray()
                    };
                    link.Status = missingPath ? MissingPathStatus :
                        HasSheetRange(link.SourcePath) ? "包含旧式工作表区间的外链" : link.UnavailableReason ?? link.Status;
                    result.Add(link);
                }
            }
            return result;
        }
        internal static string Hash(string file)
        {
            using (SHA256 hash = SHA256.Create())
            using (FileStream input = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 81920, FileOptions.SequentialScan))
                return BitConverter.ToString(hash.ComputeHash(input)).Replace("-", "");
        }
        internal static string CopyWithHash(string source, string destination)
        {
            byte[] buffer = new byte[81920];
            try
            {
                using (SHA256 hash = SHA256.Create())
                using (FileStream input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 81920, FileOptions.SequentialScan))
                using (FileStream output = new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None, 81920))
                {
                    int read;
                    while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        hash.TransformBlock(buffer, 0, read, null, 0);
                        output.Write(buffer, 0, read);
                    }
                    hash.TransformFinalBlock(buffer, 0, 0);
                    return BitConverter.ToString(hash.Hash).Replace("-", "");
                }
            }
            catch
            {
                try { if (File.Exists(destination)) File.Delete(destination); } catch { }
                throw;
            }
        }
        internal static Dictionary<string, string> EntryHashes(string file)
        {
            Dictionary<string, string> hashes = new Dictionary<string, string>(StringComparer.Ordinal);
            using (FileStream input = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) using (ZipArchive zip = new ZipArchive(input, ZipArchiveMode.Read))
                foreach (ZipArchiveEntry entry in zip.Entries)
                    using (SHA256 hash = SHA256.Create()) using (Stream data = entry.Open()) hashes.Add(entry.FullName, BitConverter.ToString(hash.ComputeHash(data)));
            return hashes;
        }
        internal static void Rewrite(string stage, string owner, IDictionary<string, string> replacements, bool includeMissing = false)
        {
            HashSet<string> changed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (FileStream file = new FileStream(stage, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Update))
            {
                foreach (ZipArchiveEntry entry in zip.Entries.ToArray())
                {
                    if (!entry.FullName.StartsWith("xl/externalLinks/_rels/", StringComparison.Ordinal) || !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) continue;
                    XmlDocument xml; using (Stream input = entry.Open()) xml = Load(input); bool edited = false;
                    foreach (var group in LinkGroups(zip, entry, xml))
                    {
                        XmlElement rel = group.Primary;
                        bool missing = rel.GetAttribute("Type").EndsWith(MissingPathSuffix, StringComparison.Ordinal);
                        if (missing && !includeMissing) continue;
                        string raw = rel.GetAttribute("Target");
                        string key = missing ? raw : Resolve(owner, raw), replacement;
                        if (key != null && replacements.TryGetValue(key, out replacement))
                        {
                            // All relationships are mapped against the ORIGINAL
                            // paths: A->B and B->C do not accidentally become A->C.
                            // WPS decodes percent-encoded non-ASCII file URI bytes
                            // as Latin-1. Match its own OOXML convention: preserve
                            // Unicode while retaining escapes for reserved chars.
                            string target = WpsFileUri(replacement);
                            foreach (XmlElement relationship in new[] { rel }.Concat(group.Alternates))
                            {
                                if (relationship.GetAttribute("Type").EndsWith(MissingPathSuffix, StringComparison.Ordinal))
                                    relationship.SetAttribute("Type", DocumentRelationships + "/externalLinkPath");
                                relationship.SetAttribute("Target", target);
                                relationship.SetAttribute("TargetMode", "External");
                            }
                            edited = true; changed.Add(key);
                        }
                    }
                    if (edited)
                    {
                        string name = entry.FullName; entry.Delete(); ZipArchiveEntry updated = zip.CreateEntry(name, CompressionLevel.Optimal);
                        using (Stream output = updated.Open()) xml.Save(output);
                    }
                }
            }
            if (changed.Count != replacements.Count) throw new InvalidOperationException("外部链接已变化，请重新扫描后填写映射。");
        }
        internal static void VerifyRewrite(string original, string stage, IDictionary<string, string> replacements, bool includeMissing = false)
        {
            Dictionary<string, string> before = EntryHashes(original), after = EntryHashes(stage);
            if (before.Count != after.Count || before.Keys.Any(k => !after.ContainsKey(k))) throw new InvalidOperationException("副本的文件结构核对失败。");
            List<ExternalLinkInfo> expected = ScanRelationships(original, includeMissing), actual = ScanRelationships(stage, includeMissing);
            HashSet<string> changedParts = new HashSet<string>(expected.Where(l => l.UnavailableReason == null && replacements.ContainsKey(l.SourceId)).Select(l => l.Part), StringComparer.Ordinal);
            foreach (string part in before.Keys) if (!changedParts.Contains(part) && before[part] != after[part]) throw new InvalidOperationException("非链接内容发生变化：" + part);
            if (expected.Count != actual.Count) throw new InvalidOperationException("副本链接数量不一致。");
            foreach (ExternalLinkInfo old in expected)
            {
                ExternalLinkInfo now = actual.Single(l => l.Part == old.Part && l.Relationship == old.Relationship);
                string replacement;
                if (old.UnavailableReason == null && replacements.TryGetValue(old.SourceId, out replacement))
                {
                    if (!string.Equals(now.SourcePath, replacement, StringComparison.OrdinalIgnoreCase) ||
                        now.AlternatePaths.Length != old.AlternatePaths.Length ||
                        now.AlternatePaths.Any(path => !string.Equals(path, replacement, StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidOperationException("新链接或备用路径核对失败。");
                }
                else if (now.RawTarget != old.RawTarget || now.IsMissingPath != old.IsMissingPath)
                    throw new InvalidOperationException("未勾选链接发生变化。");
            }
        }
        internal static string Prepare(string original, IDictionary<string, string> replacements)
        {
            foreach (var item in replacements)
            {
                if (!File.Exists(item.Value) || !string.Equals(Path.GetExtension(item.Value), ".xlsx", StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("新链接必须是存在的 xlsx 文件：" + item.Value);
                if (SameFileIdentity(original, item.Value)) throw new InvalidOperationException("新链接不能指向目标工作簿自身。");
                Scan(item.Value); // Validate real OOXML, not merely the extension.
            }
            string stage = LinkTempFileCleanup.StagePath(Path.GetDirectoryName(original));
            try { File.Copy(original, stage); File.SetAttributes(stage, FileAttributes.Normal); Rewrite(stage, original, replacements); VerifyRewrite(original, stage, replacements); return stage; }
            catch { if (File.Exists(stage)) File.Delete(stage); throw; }
        }
        internal static string Commit(string original, string stage, string originalHash)
        { return CommitRecorded(original, stage, originalHash, null); }
        internal static string CommitRecorded(string original, string stage, string originalHash, Action<string> backupReady)
        {
            if (Hash(original) != originalHash) throw new InvalidOperationException("原文件在执行期间发生变化，已停止替换。");
            string folder = Path.Combine(Path.GetDirectoryName(original), "ExcelIterate链接备份"); Directory.CreateDirectory(folder);
            string backup = Path.Combine(folder, Path.GetFileNameWithoutExtension(original) + "-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" + Guid.NewGuid().ToString("N") + ".xlsx");
            File.Copy(original, backup, false);
            if (Hash(backup) != originalHash || Hash(original) != originalHash) throw new InvalidOperationException("备份或原文件核对失败，未替换原文件。备份：" + backup);
            if (backupReady != null) backupReady(backup);
            File.Replace(stage, original, null);
            return backup;
        }
    }
}
