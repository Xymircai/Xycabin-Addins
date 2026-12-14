using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;

namespace Excel_Iterate
{
    internal static class WorksheetHyperlinkPackage
    {
        private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string StrictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly Uri WorkbookPart = new Uri("http://package/xl/workbook.xml");
        private static readonly char[] InvalidPathCharacters = { '<', '>', '"', '|', '?', '*', '\r', '\n', '\t' };
        private static readonly XmlReaderSettings XmlSettings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };

        private sealed class ScannedCellLink
        {
            internal string Cell, Target, Path;
        }

        private sealed class SheetLinks
        {
            internal string Part, RelationshipsPart, RelationshipNamespace;
            internal XmlDocument Sheet, Relationships;
            internal List<CellLink> Links;
        }

        private sealed class CellLink
        {
            internal string Cell, Target, Path;
            internal XmlElement Hyperlink, Relationship;

            internal string FileTarget(string replacement)
            {
                return Relationship == null ? replacement : replacement + Fragment(Target);
            }

            internal string Signature(string target, string location = null)
            {
                return string.Join("\0", Cell, target, location ?? Hyperlink.GetAttribute("location"),
                    Hyperlink.GetAttribute("display"), Hyperlink.GetAttribute("tooltip"));
            }
        }

        private static XmlDocument Part(ZipArchive package, string name)
        {
            var entry = package.GetEntry(name);
            if (entry == null) return null;
            using (var stream = entry.Open()) return XlsxLinkPackage.Load(stream);
        }

        private static bool IsRelationshipNamespace(string ns)
        {
            return ns == Relationships || ns == StrictRelationships;
        }

        private static XmlAttribute RelationshipId(XmlElement element)
        {
            return element.GetAttributeNode("id", Relationships) ?? element.GetAttributeNode("id", StrictRelationships);
        }

        private static bool IsType(XmlElement relationship, string type)
        {
            string value = relationship.GetAttribute("Type");
            return value == Relationships + "/" + type || value == StrictRelationships + "/" + type;
        }

        private static string DirectoryFor(ZipArchive package, string owner)
        {
            var properties = Part(package, "docProps/app.xml");
            var basis = properties == null ? null : properties.DocumentElement.ChildNodes.OfType<XmlElement>()
                .FirstOrDefault(element => element.LocalName == "HyperlinkBase");
            return basis == null || string.IsNullOrWhiteSpace(basis.InnerText)
                ? Path.GetDirectoryName(owner) : XlsxLinkPackage.Resolve(owner, basis.InnerText.Trim());
        }

        private static string FilePath(string directory, string address)
        {
            string path = address.Replace('/', '\\');
            bool full = XlsxLinkPackage.IsFullWindowsPath(path);
            if (string.IsNullOrWhiteSpace(path) || path.IndexOfAny(InvalidPathCharacters) >= 0 ||
                (!full && (directory == null || Path.IsPathRooted(path))) ||
                path.IndexOf(':', full && path[1] == ':' ? 2 : 0) >= 0)
                return null;
            try
            {
                string leaf = Path.GetFileName(path);
                if (string.IsNullOrWhiteSpace(leaf) || leaf == "." || leaf == "..") return null;
                return Path.GetFullPath(full ? path : Path.Combine(directory, path));
            }
            catch (ArgumentException) { return null; }
            catch (NotSupportedException) { return null; }
            catch (PathTooLongException) { return null; }
        }

        private static string Fragment(string address)
        {
            int index = address.IndexOf('#');
            return index < 0 ? "" : address.Substring(index);
        }

        private static string TargetPath(string directory, string address)
        {
            string file = address.Split('#')[0];
            Uri absolute;
            return Uri.TryCreate(file, UriKind.Absolute, out absolute)
                ? (absolute.IsFile ? FilePath(directory, absolute.LocalPath) : null)
                : FilePath(directory, Uri.UnescapeDataString(file));
        }

        internal static string ReplacementPath(string directory, string input, out string target)
        {
            string full = FilePath(directory, input);
            if (full == null)
                throw new InvalidOperationException("工作表超链接请填写有效的文件名、相对路径或完整文件路径：" + input);
            target = XlsxLinkPackage.IsFullWindowsPath(input.Replace('/', '\\')) ? FullPathTarget(directory, full) :
                XlsxLinkPackage.UriWithUnicode(string.Join("/", input.Replace('\\', '/').Split('/').Select(Uri.EscapeDataString)));
            return full;
        }

        private static string FullPathTarget(string directory, string path)
        {
            if (directory == null || !string.Equals(Path.GetPathRoot(directory), Path.GetPathRoot(path), StringComparison.OrdinalIgnoreCase))
                return XlsxLinkPackage.WpsFileUri(path);

            // WPS can insert an extra ".." when saving an absolute file URI
            // on the same drive. Write the correct relative URI up front.
            var basis = new Uri(directory.TrimEnd('\\', '/') + "\\");
            return XlsxLinkPackage.UriWithUnicode(basis.MakeRelativeUri(new Uri(path)).OriginalString);
        }

        private static IEnumerable<XmlElement> WorkbookSheets(ZipArchive package)
        {
            var workbook = Part(package, "xl/workbook.xml").DocumentElement;
            var sheets = workbook["sheets", workbook.NamespaceURI];
            return sheets == null ? Enumerable.Empty<XmlElement>() : sheets.ChildNodes.OfType<XmlElement>();
        }

        private static Dictionary<string, string> WorksheetParts(ZipArchive package)
        {
            var relationships = Part(package, "xl/_rels/workbook.xml.rels");
            if (relationships == null) return new Dictionary<string, string>(StringComparer.Ordinal);
            return relationships.DocumentElement.ChildNodes.OfType<XmlElement>()
                .Where(rel => IsType(rel, "worksheet") && rel.GetAttribute("TargetMode") != "External")
                .ToDictionary(rel => rel.GetAttribute("Id"), rel => rel.GetAttribute("Target"), StringComparer.Ordinal);
        }

        internal static bool TryWorkbookLocation(string owner, string input, out string location)
        {
            location = null;
            if (!input.StartsWith("#", StringComparison.Ordinal) ||
                (!input.StartsWith("#'", StringComparison.Ordinal) && input.IndexOf('!') < 0))
                return false;

            using (var stream = new FileStream(owner, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var package = new ZipArchive(stream, ZipArchiveMode.Read))
                location = "#" + WorkbookLocation(package, input);
            return true;
        }

        private static string WorkbookLocation(ZipArchive package, string input)
        {
            const string format = "本簿跳转请使用 #'工作表名'!A1，末尾填写一个有效的 A1 单元格地址。";
            int separator = input.LastIndexOf('!');
            if (separator <= 1) throw new FormatException(format);
            string name = input.Substring(1, separator - 1).Trim();
            if (name.StartsWith("'", StringComparison.Ordinal))
            {
                if (name.Length < 3 || !name.EndsWith("'", StringComparison.Ordinal)) throw new FormatException(format);
                name = name.Substring(1, name.Length - 2).Replace("''", "'");
            }
            int[] cell;
            try { cell = CellAddress.Coordinates(input.Substring(separator + 1)); }
            catch (FormatException) { throw new FormatException(format); }

            var sheet = WorkbookSheets(package).FirstOrDefault(element =>
                string.Equals(element.GetAttribute("name"), name, StringComparison.OrdinalIgnoreCase));
            var id = sheet == null ? null : RelationshipId(sheet);
            if (id == null || !WorksheetParts(package).ContainsKey(id.Value))
                throw new InvalidOperationException("链接所在工作簿中找不到目标工作表：" + name);
            string state = sheet.GetAttribute("state");
            if (state == "hidden" || state == "veryHidden")
                throw new InvalidOperationException("目标工作表已隐藏，请先取消隐藏：" + name);
            return WorkbookUi.Quote(sheet.GetAttribute("name")) + "!" + CellAddress.Name(cell[0], cell[1]);
        }

        private static IEnumerable<SheetLinks> ReadSheets(ZipArchive package, string directory)
        {
            var parts = WorksheetParts(package);
            if (parts.Count == 0) yield break;
            foreach (var sheet in WorkbookSheets(package))
            {
                var id = RelationshipId(sheet);
                string relativePart;
                if (id == null || !parts.TryGetValue(id.Value, out relativePart)) continue;
                var partUri = new Uri(WorkbookPart, relativePart);
                if (partUri.GetLeftPart(UriPartial.Authority) != WorkbookPart.GetLeftPart(UriPartial.Authority)) continue;
                string part = Uri.UnescapeDataString(partUri.AbsolutePath.TrimStart('/'));
                int slash = part.LastIndexOf('/') + 1;
                string relPart = part.Substring(0, slash) + "_rels/" + part.Substring(slash) + ".rels";
                var relationships = Part(package, relPart);
                var targets = relationships == null ? new Dictionary<string, XmlElement>(StringComparer.Ordinal) :
                    relationships.DocumentElement.ChildNodes.OfType<XmlElement>()
                        .Where(rel => IsType(rel, "hyperlink") && rel.GetAttribute("TargetMode") == "External")
                        .ToDictionary(rel => rel.GetAttribute("Id"), rel => rel, StringComparer.Ordinal);
                var worksheet = Part(package, part);
                if (worksheet == null) throw new IOException("超链接所在的工作表部件缺失：" + part);
                var hyperlinks = worksheet.DocumentElement["hyperlinks", worksheet.DocumentElement.NamespaceURI];
                if (hyperlinks == null) continue;

                string name = WorkbookUi.Quote(sheet.GetAttribute("name")) + "!";
                var links = new List<CellLink>();
                foreach (var hyperlink in hyperlinks.ChildNodes.OfType<XmlElement>())
                {
                    string reference = hyperlink.GetAttribute("ref");
                    if (hyperlink.LocalName != "hyperlink" || reference.Length == 0) continue;
                    var relationId = RelationshipId(hyperlink);
                    if (relationId == null)
                    {
                        string location = hyperlink.GetAttribute("location");
                        if (!string.IsNullOrWhiteSpace(location))
                            links.Add(new CellLink { Cell = name + reference, Target = "#" + location.TrimStart('#'),
                                Hyperlink = hyperlink });
                        continue;
                    }
                    XmlElement relation;
                    if (!targets.TryGetValue(relationId.Value, out relation)) continue;
                    string address = relation.GetAttribute("Target");
                    string path = TargetPath(directory, address);
                    if (path != null)
                        links.Add(new CellLink { Cell = name + reference, Target = address, Path = path,
                            Hyperlink = hyperlink, Relationship = relation });
                }
                if (links.Count != 0)
                    yield return new SheetLinks { Part = part, RelationshipsPart = relPart, RelationshipNamespace = id.NamespaceURI,
                        Sheet = worksheet, Relationships = relationships, Links = links };
            }
        }

        private static IEnumerable<ScannedCellLink> ScanSheetHyperlinks(ZipArchive package, string directory)
        {
            var parts = WorksheetParts(package);
            if (parts.Count == 0) yield break;
            foreach (var sheet in WorkbookSheets(package))
            {
                var id = RelationshipId(sheet);
                string relativePart;
                if (id == null || !parts.TryGetValue(id.Value, out relativePart)) continue;
                var partUri = new Uri(WorkbookPart, relativePart);
                if (partUri.GetLeftPart(UriPartial.Authority) != WorkbookPart.GetLeftPart(UriPartial.Authority)) continue;
                string part = Uri.UnescapeDataString(partUri.AbsolutePath.TrimStart('/'));
                var entry = package.GetEntry(part);
                if (entry == null) throw new IOException("超链接所在的工作表部件缺失：" + part);
                int slash = part.LastIndexOf('/') + 1;
                string relPart = part.Substring(0, slash) + "_rels/" + part.Substring(slash) + ".rels";
                var relationships = Part(package, relPart);
                var targets = relationships == null ? new Dictionary<string, string>(StringComparer.Ordinal) :
                    relationships.DocumentElement.ChildNodes.OfType<XmlElement>()
                        .Where(rel => IsType(rel, "hyperlink") && rel.GetAttribute("TargetMode") == "External")
                        .ToDictionary(rel => rel.GetAttribute("Id"), rel => rel.GetAttribute("Target"), StringComparer.Ordinal);
                string name = WorkbookUi.Quote(sheet.GetAttribute("name")) + "!";
                var found = new List<ScannedCellLink>();
                using (var stream = entry.Open())
                using (var reader = XmlReader.Create(stream, XmlSettings))
                {
                    string rootNs = null;
                    bool hasNode = reader.Read();
                    while (hasNode)
                    {
                        if (reader.NodeType == XmlNodeType.Element)
                        {
                            if (reader.Depth == 0)
                            {
                                rootNs = reader.NamespaceURI;
                                hasNode = reader.Read();
                                continue;
                            }
                            if (reader.Depth == 1)
                            {
                                if (reader.LocalName == "hyperlinks" && reader.NamespaceURI == rootNs)
                                {
                                    if (!reader.IsEmptyElement)
                                    {
                                        while (reader.Read() && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == 1))
                                        {
                                            if (reader.NodeType != XmlNodeType.Element || reader.Depth != 2 || reader.LocalName != "hyperlink")
                                                continue;
                                            string reference = reader.GetAttribute("ref") ?? "";
                                            if (reference.Length == 0) continue;
                                            string relationId = reader.GetAttribute("id", Relationships) ?? reader.GetAttribute("id", StrictRelationships);
                                            if (relationId == null)
                                            {
                                                string location = reader.GetAttribute("location");
                                                if (!string.IsNullOrWhiteSpace(location))
                                                    found.Add(new ScannedCellLink { Cell = name + reference, Target = "#" + location.TrimStart('#') });
                                                continue;
                                            }
                                            string address;
                                            if (!targets.TryGetValue(relationId, out address)) continue;
                                            string path = TargetPath(directory, address);
                                            if (path != null)
                                                found.Add(new ScannedCellLink { Cell = name + reference, Target = address, Path = path });
                                        }
                                    }
                                    break;
                                }
                                reader.Skip();
                                hasNode = !reader.EOF;
                                continue;
                            }
                        }
                        hasNode = reader.Read();
                    }
                }
                foreach (var item in found) yield return item;
            }
        }

        internal static List<ExternalLinkInfo> Scan(string owner)
        {
            using (var stream = new FileStream(owner, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var package = new ZipArchive(stream, ZipArchiveMode.Read))
                return Scan(package, owner);
        }

        internal static List<ExternalLinkInfo> Scan(ZipArchive package, string owner)
        {
            string directory = DirectoryFor(package, owner);
            return ScanSheetHyperlinks(package, directory)
                .GroupBy(link => link.Target, StringComparer.OrdinalIgnoreCase).Select(group =>
                {
                    var cells = group.Select(link => link.Cell).OrderBy(cell => cell, StringComparer.Ordinal).ToArray();
                    return new ExternalLinkInfo { OwnerPath = owner, SourcePath = group.First().Path, RawTarget = group.Key,
                        HyperlinkCells = cells, HyperlinkDirectory = directory, Status = cells.Length + " 处单元格超链接" };
                }).ToList();
        }

        private static void Store(ZipArchive package, string part, XmlDocument document)
        {
            var entry = package.GetEntry(part);
            if (entry != null) entry.Delete();
            using (var stream = package.CreateEntry(part, CompressionLevel.Optimal).Open()) document.Save(stream);
        }

        private static XmlElement AddRelationship(SheetLinks sheet, HashSet<string> ids, XmlElement original)
        {
            if (sheet.Relationships == null)
            {
                sheet.Relationships = new XmlDocument { XmlResolver = null };
                sheet.Relationships.AppendChild(sheet.Relationships.CreateElement("Relationships", PackageRelationships));
            }
            var root = sheet.Relationships.DocumentElement;
            var relation = original == null ? sheet.Relationships.CreateElement(root.Prefix, "Relationship", root.NamespaceURI)
                : (XmlElement)original.CloneNode(true);
            int index = 1;
            while (!ids.Add("rId" + index)) index++;
            relation.SetAttribute("Id", "rId" + index);
            relation.SetAttribute("Type", sheet.RelationshipNamespace + "/hyperlink");
            relation.SetAttribute("TargetMode", "External");
            root.AppendChild(relation);
            return relation;
        }

        private static void RewriteSheet(ZipArchive package, SheetLinks sheet, Dictionary<string, LinkChange> changes)
        {
            var selected = sheet.Links.Where(link => changes.ContainsKey(link.Target))
                .GroupBy(link => new { link.Relationship, link.Target }).ToList();
            if (selected.Count == 0) return;
            var references = sheet.Sheet.SelectNodes("//@*").OfType<XmlAttribute>()
                .Where(attr => IsRelationshipNamespace(attr.NamespaceURI)).ToLookup(attr => attr.Value);
            var ids = new HashSet<string>(StringComparer.Ordinal);
            if (sheet.Relationships != null)
                ids.UnionWith(sheet.Relationships.DocumentElement.ChildNodes.OfType<XmlElement>()
                    .Select(rel => rel.GetAttribute("Id")));
            var hyperlinks = selected[0].First().Hyperlink.ParentNode;
            bool sheetChanged = false, relationshipsChanged = false;
            foreach (var group in selected)
            {
                var relation = group.Key.Relationship;
                var change = changes[group.Key.Target];
                bool shared = relation != null && references[relation.GetAttribute("Id")].Count() != group.Count();
                if ((change.Action == LinkAction.Break || change.TargetsWorkbookLocation) && relation != null && !shared)
                {
                    relation.ParentNode.RemoveChild(relation);
                    relationshipsChanged = true;
                }
                if (change.Action == LinkAction.Break)
                {
                    foreach (var link in group) hyperlinks.RemoveChild(link.Hyperlink);
                    sheetChanged = true;
                }
                else if (change.TargetsWorkbookLocation)
                {
                    foreach (var link in group)
                    {
                        var id = RelationshipId(link.Hyperlink);
                        if (id != null) link.Hyperlink.RemoveAttributeNode(id);
                        link.Hyperlink.SetAttribute("location", change.NewHyperlinkTarget.Substring(1));
                    }
                    sheetChanged = true;
                }
                else
                {
                    if (relation == null || shared)
                    {
                        relation = AddRelationship(sheet, ids, relation);
                        foreach (var link in group)
                        {
                            var id = RelationshipId(link.Hyperlink);
                            if (id == null)
                            {
                                id = sheet.Sheet.CreateAttribute("r", "id", sheet.RelationshipNamespace);
                                link.Hyperlink.Attributes.Append(id);
                                link.Hyperlink.RemoveAttribute("location");
                            }
                            id.Value = relation.GetAttribute("Id");
                        }
                        sheetChanged = true;
                    }
                    relation.SetAttribute("Target", group.First().FileTarget(change.NewHyperlinkTarget));
                    relationshipsChanged = true;
                }
            }
            if (sheetChanged)
            {
                if (!hyperlinks.ChildNodes.OfType<XmlElement>().Any()) hyperlinks.ParentNode.RemoveChild(hyperlinks);
                Store(package, sheet.Part, sheet.Sheet);
            }
            if (relationshipsChanged) Store(package, sheet.RelationshipsPart, sheet.Relationships);
        }

        internal static void Rewrite(string stage, string owner, IEnumerable<LinkChange> instructions)
        {
            var changes = instructions.ToDictionary(change => change.Old, StringComparer.OrdinalIgnoreCase);
            if (changes.Count == 0) return;
            List<string> expected = new List<string>();
            using (var stream = new FileStream(stage, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var package = new ZipArchive(stream, ZipArchiveMode.Update))
            {
                string directory = DirectoryFor(package, owner);
                var sheets = ReadSheets(package, directory).ToList();
                var links = sheets.SelectMany(sheet => sheet.Links).ToLookup(link => link.Target, StringComparer.OrdinalIgnoreCase);
                var activeChanges = new Dictionary<string, LinkChange>(StringComparer.OrdinalIgnoreCase);
                foreach (var change in changes.Values)
                {
                    string matchedKey = change.Old;
                    if (!links[matchedKey].Any() && !change.Old.StartsWith("#", StringComparison.Ordinal))
                    {
                        // WPS may normalize an absolute same-drive file:/// hyperlink
                        // URI to a relative path when saving an earlier formula link step.
                        string oldPath = TargetPath(directory, change.Old);
                        string oldFrag = Fragment(change.Old);
                        if (oldPath != null)
                        {
                            var normalized = links.Where(group =>
                                !changes.ContainsKey(group.Key) && !activeChanges.ContainsKey(group.Key) &&
                                XlsxLinkPackage.SameFileIdentity(group.First().Path, oldPath) &&
                                string.Equals(Fragment(group.Key), oldFrag, StringComparison.OrdinalIgnoreCase) &&
                                group.Select(link => link.Cell).OrderBy(cell => cell, StringComparer.Ordinal)
                                    .SequenceEqual(change.HyperlinkCells, StringComparer.Ordinal)).ToList();
                            if (normalized.Count == 1) matchedKey = normalized[0].Key;
                        }
                    }
                    if (!links[matchedKey].Select(link => link.Cell).OrderBy(cell => cell, StringComparer.Ordinal)
                        .SequenceEqual(change.HyperlinkCells, StringComparer.Ordinal))
                        throw new IOException("单元格超链接的位置已变化，请重新扫描：" + change.Old);
                    if (change.TargetsWorkbookLocation)
                    {
                        if (WorkbookLocation(package, change.NewHyperlinkTarget) != change.NewHyperlinkTarget.Substring(1))
                            throw new IOException("目标工作表名称已变化，请重新扫描：" + change.NewHyperlinkTarget);
                    }
                    else if (change.Action == LinkAction.Replace &&
                        !string.Equals(TargetPath(directory, change.NewHyperlinkTarget), change.New, StringComparison.OrdinalIgnoreCase))
                        throw new IOException("工作表超链接的相对路径基准已变化，请重新扫描：" + change.Old);
                    activeChanges.Add(matchedKey, change);
                }
                foreach (var link in links.SelectMany(group => group))
                {
                    LinkChange change;
                    if (!activeChanges.TryGetValue(link.Target, out change)) expected.Add(link.Signature(link.Target));
                    else if (change.TargetsWorkbookLocation)
                        expected.Add(link.Signature(change.NewHyperlinkTarget, change.NewHyperlinkTarget.Substring(1)));
                    else if (change.Action == LinkAction.Replace)
                        expected.Add(link.Signature(link.FileTarget(change.NewHyperlinkTarget), link.Relationship == null ? "" : null));
                }
                foreach (var sheet in sheets) RewriteSheet(package, sheet, activeChanges);
            }
            using (var stream = new FileStream(stage, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var package = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                var actual = ReadSheets(package, DirectoryFor(package, owner)).SelectMany(sheet => sheet.Links)
                    .Select(link => link.Signature(link.Target)).OrderBy(value => value, StringComparer.Ordinal);
                if (!expected.OrderBy(value => value, StringComparer.Ordinal).SequenceEqual(actual, StringComparer.Ordinal))
                    throw new IOException("保存后的单元格超链接与预期不一致，暂存文件未提交。");
            }
        }
    }
}
