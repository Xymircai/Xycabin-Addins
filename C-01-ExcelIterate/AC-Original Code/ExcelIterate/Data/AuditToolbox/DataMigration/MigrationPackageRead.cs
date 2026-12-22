using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Xml;

namespace Excel_Iterate
{
    // Streaming OOXML reader and post-save verifier for .xlsx/.xlsm PasteLinks.
    // Falls back to MigrationBulkUnavailableException on encrypted containers or
    // unexpected XML constructs so the COM bulk/cell path can handle them safely.
    internal static class MigrationPackageRead
    {
        private static readonly string[] MainNs = {
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "http://purl.oclc.org/ooxml/spreadsheetml/main"
        };
        private static readonly string[] RelNs = {
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "http://purl.oclc.org/ooxml/officeDocument/relationships"
        };

        internal sealed class SourceLinkSummary
        {
            internal MigrationRangeSnapshot Snapshot;
            internal int NonEmptyCells;
            internal int FormulaCells;
        }

        internal sealed class TargetAreaInspection
        {
            internal int Overwritten;
            internal readonly List<int> TextFormatOffsets = new List<int>();
            internal readonly List<MigrationArea> Merges = new List<MigrationArea>();
        }

        internal sealed class PasteLinkVerifyEntry
        {
            internal MigrationTarget Target;
            internal string SourcePath;
            internal string SourceSheet;
            internal MigrationArea SourceArea;
            internal bool[,] Followers;
            internal List<MigrationArea> ExpectedMerges;
            internal List<MigrationArea> CoveredBy;
        }

        private sealed class SheetEntry
        {
            internal string Name = "", RelId = "", State = "", Part = "";
            internal bool IsWorksheet;
        }

        private sealed class ExternalLinkEntry
        {
            internal int Index;
            internal string ResolvedPath = "";
            internal bool IsMissingPath;
        }

        private sealed class WorkbookMeta
        {
            internal bool ProtectStructure;
            internal readonly List<SheetEntry> Sheets = new List<SheetEntry>();
            internal readonly List<MigrationName> DefinedNames = new List<MigrationName>();
            internal readonly List<ExternalLinkEntry> ExternalLinks = new List<ExternalLinkEntry>();
            internal readonly Dictionary<int, ExternalLinkEntry> ExternalByIndex = new Dictionary<int, ExternalLinkEntry>();
            internal readonly HashSet<string> ExternalLinkSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            internal SheetEntry FindWorksheet(string sheetName)
            {
                foreach (var sheet in Sheets)
                    if (sheet.IsWorksheet && string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                        return sheet;
                return null;
            }
        }

        internal sealed class ColSpec
        {
            internal int Min, Max;
            internal double Width;
            internal bool HasWidth;
            internal int Style;
            internal bool HasStyle;
        }

        private sealed class SharedFormulaSpec
        {
            internal int BaseRow, BaseCol;
            internal string Text;
        }

        internal sealed class CachedTargetPackage
        {
            internal string Path = "", Fingerprint = "", SheetName = "";
            internal bool ProtectStructure, ProtectContents;
            internal double DefaultRowHeight = 15.0, DefaultColWidth = 8.43;
            internal bool HasDefaultRowHeight, HasDefaultColWidth;
            internal readonly HashSet<string> SheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            internal List<MigrationName> DefinedNames = new List<MigrationName>();
            internal HashSet<string> ExternalLinkSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            internal Dictionary<int, string> ExternalByIndex = new Dictionary<int, string>();
            internal Dictionary<string, string> MacroParts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            internal readonly List<MigrationArea> TableAreas = new List<MigrationArea>();
            internal readonly List<MigrationArea> ArrayAreas = new List<MigrationArea>();
            internal readonly List<MigrationArea> Merges = new List<MigrationArea>();
            internal readonly HashSet<long> Occupied = new HashSet<long>();
            internal readonly HashSet<long> CmCells = new HashSet<long>();
            internal bool HasDynamicArrayMetadata;
            internal readonly HashSet<int> TextXfIds = new HashSet<int>();
            internal readonly Dictionary<long, int> CellStyles = new Dictionary<long, int>();
            internal readonly Dictionary<int, int> RowStyles = new Dictionary<int, int>();
            internal readonly List<ColSpec> Columns = new List<ColSpec>();
            internal readonly Dictionary<int, double> RowHeights = new Dictionary<int, double>();
            internal readonly Dictionary<int, double> ColWidths = new Dictionary<int, double>();

            internal double EffectiveRowHeight(int row)
            {
                double h;
                return RowHeights.TryGetValue(row, out h) ? h : DefaultRowHeight;
            }

            internal double EffectiveColWidth(int col)
            {
                double w;
                return ColWidths.TryGetValue(col, out w) ? w : DefaultColWidth;
            }

            private int EffectiveStyle(int row, int col)
            {
                int style;
                if (CellStyles.TryGetValue(CellKey(row, col), out style)) return style;
                if (RowStyles.TryGetValue(row, out style)) return style;
                for (int i = Columns.Count - 1; i >= 0; i--)
                    if (Columns[i].HasStyle && col >= Columns[i].Min && col <= Columns[i].Max)
                        return Columns[i].Style;
                return 0;
            }

            internal TargetAreaInspection InspectArea(MigrationArea targetArea, CancellationToken cancellation)
            {
                cancellation.ThrowIfCancellationRequested();
                if (ProtectContents || ProtectStructure)
                    throw new InvalidOperationException("目标工作表或工作簿结构受保护。");
                foreach (var table in TableAreas)
                    if (Overlaps(targetArea, table))
                        throw new InvalidOperationException("区域与结构化表重叠，首版暂不复制此类区域。");
                foreach (var arr in ArrayAreas)
                    if (Overlaps(targetArea, arr))
                        throw new InvalidOperationException("区域包含数组公式。");
                if (CmCells.Count > 0)
                {
                    foreach (long key in CmCells)
                    {
                        int r = (int)(key / 20000), c = (int)(key % 20000);
                        if (r >= targetArea.Row && r < targetArea.Row + targetArea.Rows &&
                            c >= targetArea.Column && c < targetArea.Column + targetArea.Columns)
                        {
                            if (HasDynamicArrayMetadata) throw new InvalidOperationException("区域包含动态溢出公式。");
                            throw new MigrationBulkUnavailableException("目标包含单元格元数据，回退 COM 核对溢出公式。");
                        }
                    }
                }
                var inspection = new TargetAreaInspection();
                var followers = new bool[targetArea.Rows, targetArea.Columns];
                MigrationArea offending = null;
                foreach (var merge in Merges)
                {
                    if (!Overlaps(targetArea, merge)) continue;
                    if (!targetArea.Contains(merge))
                    {
                        if (offending == null || merge.Row < offending.Row || (merge.Row == offending.Row && merge.Column < offending.Column))
                            offending = merge;
                        continue;
                    }
                    inspection.Merges.Add(merge);
                    for (int r = 0; r < merge.Rows; r++)
                        for (int c = 0; c < merge.Columns; c++)
                        {
                            if (r == 0 && c == 0) continue;
                            followers[merge.Row + r - targetArea.Row, merge.Column + c - targetArea.Column] = true;
                        }
                }
                if (offending != null)
                    throw new InvalidOperationException("区域边界切断合并单元格：" + offending.Address);
                inspection.Merges.Sort(CompareAreas);

                int overwritten = 0;
                bool checkTextFmt = TextXfIds.Count > 0;
                for (int r = 0; r < targetArea.Rows; r++)
                {
                    if ((r & 255) == 0) cancellation.ThrowIfCancellationRequested();
                    int sheetRow = targetArea.Row + r;
                    for (int c = 0; c < targetArea.Columns; c++)
                    {
                        int sheetCol = targetArea.Column + c;
                        if (!followers[r, c] && Occupied.Contains(CellKey(sheetRow, sheetCol)))
                            overwritten++;
                        if (checkTextFmt && TextXfIds.Contains(EffectiveStyle(sheetRow, sheetCol)))
                            inspection.TextFormatOffsets.Add(r * targetArea.Columns + c);
                    }
                }
                inspection.Overwritten = overwritten;
                return inspection;
            }
        }

        private static long CellKey(int row, int col) { return (long)row * 20000 + col; }

        private static XmlReaderSettings ReaderSettings()
        {
            return new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreWhitespace = false,
                CloseInput = true,
                MaxCharactersInDocument = 64L * 1024 * 1024
            };
        }

        private static bool IsMain(XmlReader xml, string localName)
        {
            return xml.NodeType == XmlNodeType.Element && xml.LocalName == localName &&
                (xml.NamespaceURI == MainNs[0] || xml.NamespaceURI == MainNs[1]);
        }

        private static string RelAttr(XmlReader xml, string localName)
        {
            return xml.GetAttribute(localName, RelNs[0]) ?? xml.GetAttribute(localName, RelNs[1]);
        }

        private static bool IsTrue(string value)
        {
            return string.Equals(value, "1", StringComparison.Ordinal) || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static int CompareAreas(MigrationArea a, MigrationArea b)
        {
            if (a.Row != b.Row) return a.Row.CompareTo(b.Row);
            return a.Column.CompareTo(b.Column);
        }

        private static bool Overlaps(MigrationArea a, MigrationArea b)
        {
            return a.Row < b.Row + b.Rows && b.Row < a.Row + a.Rows &&
                a.Column < b.Column + b.Columns && b.Column < a.Column + a.Columns;
        }

        private static bool ParseCellRef(string reference, out int row, out int col)
        {
            row = 0; col = 0;
            if (string.IsNullOrEmpty(reference)) return false;
            int i = 0, len = reference.Length;
            while (i < len)
            {
                char ch = reference[i];
                if (ch >= 'A' && ch <= 'Z') { col = col * 26 + (ch - 'A' + 1); i++; }
                else if (ch >= 'a' && ch <= 'z') { col = col * 26 + (ch - 'a' + 1); i++; }
                else break;
            }
            if (col < 1 || col > 16384 || i >= len) return false;
            while (i < len)
            {
                char ch = reference[i];
                if (ch >= '0' && ch <= '9') { row = row * 10 + (ch - '0'); i++; if (row > 1048576) return false; }
                else return false;
            }
            return row >= 1 && row <= 1048576;
        }

        private static string ResolvePart(string basePart, string target)
        {
            if (string.IsNullOrEmpty(target)) return "";
            string clean = target.Replace('\\', '/');
            var uri = new Uri(new Uri("http://package/" + basePart.TrimStart('/')), clean);
            return Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/'));
        }

        internal static bool IsOpenXmlWorkbook(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            string ext = Path.GetExtension(path);
            if (!ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) && !ext.Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
                return false;
            try
            {
                if (!File.Exists(path)) return false;
                using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    if (stream.ReadByte() != 'P' || stream.ReadByte() != 'K') return false;
                    stream.Position = 0;
                    using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                        return zip.GetEntry("xl/workbook.xml") != null && zip.GetEntry("xl/_rels/workbook.xml.rels") != null;
                }
            }
            catch { return false; }
        }

        private static Dictionary<string, KeyValuePair<string, string>> ReadRels(ZipArchive zip, string relsPath)
        {
            var map = new Dictionary<string, KeyValuePair<string, string>>(StringComparer.Ordinal);
            var entry = zip.GetEntry(relsPath);
            if (entry == null) return map;
            using (var xml = XmlReader.Create(entry.Open(), ReaderSettings()))
            {
                while (xml.Read())
                {
                    if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "Relationship")
                    {
                        string id = xml.GetAttribute("Id");
                        string target = xml.GetAttribute("Target") ?? "";
                        string type = xml.GetAttribute("Type") ?? "";
                        if (!string.IsNullOrEmpty(id))
                            map[id] = new KeyValuePair<string, string>(target, type);
                    }
                }
            }
            return map;
        }

        private static WorkbookMeta ReadWorkbookMeta(ZipArchive zip, string ownerPath, bool readNamesAndLinks, CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            var wbEntry = zip.GetEntry("xl/workbook.xml");
            if (wbEntry == null) throw new MigrationBulkUnavailableException("工作簿缺少 xl/workbook.xml。");
            var rels = ReadRels(zip, "xl/_rels/workbook.xml.rels");
            var meta = new WorkbookMeta();
            var rawNames = new List<Tuple<string, int, bool, string>>();
            var extRefRelIds = new List<string>();

            using (var xml = XmlReader.Create(wbEntry.Open(), ReaderSettings()))
            {
                bool advanced = false;
                while (advanced || xml.Read())
                {
                    advanced = false;
                    if (IsMain(xml, "workbookProtection"))
                    {
                        if (IsTrue(xml.GetAttribute("lockStructure"))) meta.ProtectStructure = true;
                    }
                    else if (IsMain(xml, "sheet"))
                    {
                        string name = xml.GetAttribute("name") ?? "";
                        string state = xml.GetAttribute("state") ?? "";
                        string rid = RelAttr(xml, "id") ?? "";
                        KeyValuePair<string, string> rel;
                        string part = ""; bool isWs = false;
                        if (rels.TryGetValue(rid, out rel))
                        {
                            part = ResolvePart("xl/workbook.xml", rel.Key);
                            isWs = rel.Value.EndsWith("/worksheet", StringComparison.Ordinal);
                        }
                        meta.Sheets.Add(new SheetEntry { Name = name, RelId = rid, State = state, Part = part, IsWorksheet = isWs });
                    }
                    else if (readNamesAndLinks && IsMain(xml, "definedName"))
                    {
                        string name = xml.GetAttribute("name") ?? "";
                        int localId = -1;
                        string localAttr = xml.GetAttribute("localSheetId");
                        if (!string.IsNullOrEmpty(localAttr)) int.TryParse(localAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out localId);
                        bool visible = !IsTrue(xml.GetAttribute("hidden"));
                        bool empty = xml.IsEmptyElement;
                        string formula = empty ? "" : xml.ReadElementContentAsString();
                        if (!empty) advanced = true;
                        rawNames.Add(Tuple.Create(name, localId, visible, formula));
                    }
                    else if (readNamesAndLinks && IsMain(xml, "externalReference"))
                    {
                        string rid = RelAttr(xml, "id");
                        if (!string.IsNullOrEmpty(rid)) extRefRelIds.Add(rid);
                    }
                }
            }

            if (readNamesAndLinks)
            {
                foreach (var item in rawNames)
                {
                    string scope = item.Item2 >= 0 && item.Item2 < meta.Sheets.Count ? meta.Sheets[item.Item2].Name : "";
                    string formula = item.Item4 ?? "";
                    if (formula.Length > 0 && formula[0] != '=') formula = "=" + formula;
                    meta.DefinedNames.Add(new MigrationName { Scope = scope, Name = item.Item1, Formula = formula, Visible = item.Item3 });
                }

                string ownerFull = Path.GetFullPath(ownerPath);
                for (int i = 0; i < extRefRelIds.Count; i++)
                {
                    cancellation.ThrowIfCancellationRequested();
                    int index = i + 1;
                    KeyValuePair<string, string> rel;
                    if (!rels.TryGetValue(extRefRelIds[i], out rel)) continue;
                    string linkPart = ResolvePart("xl/workbook.xml", rel.Key);
                    string linkDir = linkPart.Substring(0, linkPart.LastIndexOf('/') + 1);
                    string linkFile = linkPart.Substring(linkPart.LastIndexOf('/') + 1);
                    string linkRelsPath = linkDir + "_rels/" + linkFile + ".rels";
                    var linkRels = ReadRels(zip, linkRelsPath);
                    string primaryId = null;
                    var linkEntry = zip.GetEntry(linkPart);
                    if (linkEntry != null && linkRels.Count > 1)
                    {
                        using (var xml = XmlReader.Create(linkEntry.Open(), ReaderSettings()))
                        {
                            while (xml.Read())
                                if (IsMain(xml, "externalBook")) { primaryId = RelAttr(xml, "id"); break; }
                        }
                    }
                    KeyValuePair<string, string> chosen = default(KeyValuePair<string, string>);
                    bool found = false;
                    if (!string.IsNullOrEmpty(primaryId) && linkRels.TryGetValue(primaryId, out chosen))
                        found = true;
                    else
                    {
                        foreach (var pair in linkRels)
                        {
                            if (pair.Value.Value.EndsWith("/externalLinkPath", StringComparison.Ordinal) ||
                                pair.Value.Value.EndsWith(XlsxLinkPackage.MissingPathSuffix, StringComparison.Ordinal))
                            { chosen = pair.Value; found = true; break; }
                        }
                    }
                    if (!found) continue;
                    string rawTarget = chosen.Key ?? "";
                    bool isMissing = chosen.Value.EndsWith(XlsxLinkPackage.MissingPathSuffix, StringComparison.Ordinal);
                    if (!isMissing && rawTarget.IndexOf("://", StringComparison.Ordinal) >= 0 &&
                        !rawTarget.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("首版暂不复制网络 URL 外链。");
                    string resolved = XlsxLinkPackage.Resolve(ownerFull, rawTarget);
                    if (string.IsNullOrEmpty(resolved))
                        resolved = Path.GetFullPath(Path.Combine(Path.GetDirectoryName(ownerFull), Uri.UnescapeDataString(rawTarget)));
                    var extEntry = new ExternalLinkEntry { Index = index, ResolvedPath = resolved, IsMissingPath = isMissing };
                    meta.ExternalLinks.Add(extEntry);
                    meta.ExternalByIndex[index] = extEntry;
                    meta.ExternalLinkSet.Add(resolved);
                }
            }
            return meta;
        }

        private static List<MigrationArea> ReadTableAreas(ZipArchive zip, string sheetPart, List<string> tableRelIds)
        {
            var result = new List<MigrationArea>();
            if (tableRelIds.Count == 0) return result;
            string dir = sheetPart.Substring(0, sheetPart.LastIndexOf('/') + 1);
            string file = sheetPart.Substring(sheetPart.LastIndexOf('/') + 1);
            var sheetRels = ReadRels(zip, dir + "_rels/" + file + ".rels");
            foreach (string rid in tableRelIds)
            {
                KeyValuePair<string, string> rel;
                if (!sheetRels.TryGetValue(rid, out rel)) continue;
                string tablePart = ResolvePart(sheetPart, rel.Key);
                var tableEntry = zip.GetEntry(tablePart);
                if (tableEntry == null) continue;
                using (var xml = XmlReader.Create(tableEntry.Open(), ReaderSettings()))
                {
                    while (xml.Read())
                    {
                        if (IsMain(xml, "table"))
                        {
                            string reference = xml.GetAttribute("ref");
                            if (!string.IsNullOrEmpty(reference))
                            {
                                try { result.Add(MigrationArea.Parse(reference)); }
                                catch { }
                            }
                            break;
                        }
                    }
                }
            }
            return result;
        }

        private static HashSet<int> ReadTextXfIds(ZipArchive zip, CancellationToken cancellation)
        {
            var textNumFmts = new HashSet<int> { 49 };
            var textXfs = new HashSet<int>();
            var entry = zip.GetEntry("xl/styles.xml");
            if (entry == null) return textXfs;
            bool inCellXfs = false;
            int xfIndex = 0;
            using (var xml = XmlReader.Create(entry.Open(), ReaderSettings()))
            {
                while (xml.Read())
                {
                    if (xml.NodeType == XmlNodeType.Element)
                    {
                        if (IsMain(xml, "numFmt"))
                        {
                            int id;
                            if (xml.GetAttribute("formatCode") == "@" &&
                                int.TryParse(xml.GetAttribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out id))
                                textNumFmts.Add(id);
                        }
                        else if (IsMain(xml, "cellXfs"))
                        {
                            inCellXfs = !xml.IsEmptyElement;
                            xfIndex = 0;
                        }
                        else if (inCellXfs && IsMain(xml, "xf"))
                        {
                            int nfid = 0;
                            string attr = xml.GetAttribute("numFmtId");
                            if (!string.IsNullOrEmpty(attr)) int.TryParse(attr, NumberStyles.Integer, CultureInfo.InvariantCulture, out nfid);
                            if (textNumFmts.Contains(nfid)) textXfs.Add(xfIndex);
                            xfIndex++;
                            if ((xfIndex & 1023) == 0) cancellation.ThrowIfCancellationRequested();
                        }
                    }
                    else if (xml.NodeType == XmlNodeType.EndElement && xml.LocalName == "cellXfs")
                    {
                        inCellXfs = false;
                    }
                }
            }
            return textXfs;
        }

        private static Dictionary<string, string> ReadMacroFingerprints(ZipArchive zip)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in zip.Entries)
            {
                if (entry.FullName.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) < 0) continue;
                using (var stream = entry.Open())
                using (var sha = SHA256.Create())
                    result[entry.FullName] = BitConverter.ToString(sha.ComputeHash(stream));
            }
            return result;
        }

        private static bool HasDynamicArrayMetadata(ZipArchive zip)
        {
            var entry = zip.GetEntry("xl/metadata.xml");
            if (entry == null) return false;
            using (var reader = new StreamReader(entry.Open()))
            {
                string content = reader.ReadToEnd();
                return content.IndexOf("XLDAPR", StringComparison.OrdinalIgnoreCase) >= 0;
            }
        }

        internal static SourceLinkSummary ReadSourceForLinks(string path, string sheetName, MigrationArea area, CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            area.Check(1048576, 16384);
            using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (stream.ReadByte() != 'P' || stream.ReadByte() != 'K')
                    throw new MigrationBulkUnavailableException("源文件不是未加密 OOXML 工作簿。");
                stream.Position = 0;
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    var meta = ReadWorkbookMeta(zip, path, false, cancellation);
                    var sheet = meta.FindWorksheet(sheetName);
                    if (sheet == null) throw new InvalidOperationException("找不到源工作表：" + sheetName);
                    var sheetEntry = zip.GetEntry(sheet.Part);
                    if (sheetEntry == null) throw new MigrationBulkUnavailableException("源工作表内容部件缺失。");

                    var occupied = new bool[area.Rows, area.Columns];
                    var formulas = new bool[area.Rows, area.Columns];
                    var snapshot = new MigrationRangeSnapshot { Followers = new bool[area.Rows, area.Columns] };
                    var tableRelIds = new List<string>();
                    MigrationArea offending = null;
                    int endRow = area.Row + area.Rows - 1, endCol = area.Column + area.Columns - 1;
                    int curRow = 0, curCol = 0, rowsSeen = 0;

                    using (var xml = XmlReader.Create(sheetEntry.Open(), ReaderSettings()))
                    {
                        bool advanced = false;
                        while (advanced || xml.Read())
                        {
                            advanced = false;
                            if (xml.NodeType != XmlNodeType.Element) continue;
                            if (IsMain(xml, "row"))
                            {
                                int r;
                                curRow = int.TryParse(xml.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out r) ? r : curRow + 1;
                                curCol = 0;
                                if ((++rowsSeen & 255) == 0) cancellation.ThrowIfCancellationRequested();
                                if (curRow < area.Row || curRow > endRow)
                                {
                                    if (!xml.IsEmptyElement) { xml.Skip(); advanced = true; }
                                }
                            }
                            else if (IsMain(xml, "c"))
                            {
                                string reference = xml.GetAttribute("r");
                                int r, c;
                                if (!string.IsNullOrEmpty(reference) && ParseCellRef(reference, out r, out c)) { curRow = r; curCol = c; }
                                else { curCol++; r = curRow; c = curCol; }
                                if (r < area.Row || r > endRow || c < area.Column || c > endCol)
                                {
                                    if (!xml.IsEmptyElement) { xml.Skip(); advanced = true; }
                                    continue;
                                }
                                if (xml.IsEmptyElement) continue;
                                string type = xml.GetAttribute("t") ?? "";
                                int depth = xml.Depth;
                                bool hasF = false, hasV = false;
                                bool innerAdvanced = false;
                                while (innerAdvanced || xml.Read())
                                {
                                    innerAdvanced = false;
                                    if (xml.NodeType == XmlNodeType.EndElement && xml.Depth == depth) break;
                                    if (xml.NodeType != XmlNodeType.Element) continue;
                                    if (IsMain(xml, "f"))
                                    {
                                        hasF = true;
                                        if (!xml.IsEmptyElement) { xml.Skip(); innerAdvanced = true; }
                                    }
                                    else if (IsMain(xml, "v"))
                                    {
                                        bool vEmpty = xml.IsEmptyElement;
                                        string v = vEmpty ? "" : xml.ReadElementContentAsString();
                                        if (!vEmpty) innerAdvanced = true;
                                        if (v.Length > 0 || type == "s" || type == "str") hasV = true;
                                    }
                                    else if (IsMain(xml, "is"))
                                    {
                                        hasV = true;
                                        if (!xml.IsEmptyElement) { xml.Skip(); innerAdvanced = true; }
                                    }
                                }
                                int dr = r - area.Row, dc = c - area.Column;
                                if (hasF) formulas[dr, dc] = true;
                                if (hasF || hasV) occupied[dr, dc] = true;
                            }
                            else if (IsMain(xml, "mergeCell"))
                            {
                                string mref = xml.GetAttribute("ref");
                                if (string.IsNullOrEmpty(mref)) continue;
                                var merge = MigrationArea.Parse(mref);
                                if (!Overlaps(area, merge)) continue;
                                if (!area.Contains(merge))
                                {
                                    if (offending == null || merge.Row < offending.Row || (merge.Row == offending.Row && merge.Column < offending.Column))
                                        offending = merge;
                                    continue;
                                }
                                snapshot.Merges.Add(merge);
                                for (int mr = 0; mr < merge.Rows; mr++)
                                    for (int mc = 0; mc < merge.Columns; mc++)
                                    {
                                        if (mr == 0 && mc == 0) continue;
                                        snapshot.Followers[merge.Row + mr - area.Row, merge.Column + mc - area.Column] = true;
                                    }
                            }
                            else if (IsMain(xml, "tablePart"))
                            {
                                string rid = RelAttr(xml, "id");
                                if (!string.IsNullOrEmpty(rid)) tableRelIds.Add(rid);
                            }
                        }
                    }

                    foreach (var table in ReadTableAreas(zip, sheet.Part, tableRelIds))
                        if (Overlaps(area, table))
                            throw new InvalidOperationException("区域与结构化表重叠，首版暂不复制此类区域。");
                    if (offending != null)
                        throw new InvalidOperationException("区域边界切断合并单元格：" + offending.Address);
                    snapshot.Merges.Sort(CompareAreas);

                    int nonEmpty = 0, formulaCount = 0;
                    for (int r = 0; r < area.Rows; r++)
                        for (int c = 0; c < area.Columns; c++)
                        {
                            if (snapshot.Followers[r, c]) continue;
                            if (formulas[r, c]) formulaCount++;
                            if (formulas[r, c] || occupied[r, c]) nonEmpty++;
                        }
                    return new SourceLinkSummary { Snapshot = snapshot, NonEmptyCells = nonEmpty, FormulaCells = formulaCount };
                }
            }
        }

        internal static CachedTargetPackage LoadTargetPackage(string path, string fingerprint, string sheetName, CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (stream.ReadByte() != 'P' || stream.ReadByte() != 'K')
                    throw new MigrationBulkUnavailableException("目标文件不是未加密 OOXML 工作簿。");
                stream.Position = 0;
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    var meta = ReadWorkbookMeta(zip, path, true, cancellation);
                    var sheet = meta.FindWorksheet(sheetName);
                    if (sheet == null) throw new InvalidOperationException("找不到目标工作表：" + sheetName);
                    var sheetEntry = zip.GetEntry(sheet.Part);
                    if (sheetEntry == null) throw new MigrationBulkUnavailableException("目标工作表内容部件缺失。");

                    var cached = new CachedTargetPackage
                    {
                        Path = Path.GetFullPath(path),
                        Fingerprint = fingerprint,
                        SheetName = sheet.Name,
                        ProtectStructure = meta.ProtectStructure,
                        DefinedNames = meta.DefinedNames,
                        ExternalLinkSet = meta.ExternalLinkSet,
                        MacroParts = ReadMacroFingerprints(zip)
                    };
                    foreach (var s in meta.Sheets) if (s.IsWorksheet) cached.SheetNames.Add(s.Name);
                    foreach (var pair in meta.ExternalByIndex) cached.ExternalByIndex[pair.Key] = pair.Value.ResolvedPath;
                    foreach (int xf in ReadTextXfIds(zip, cancellation)) cached.TextXfIds.Add(xf);

                    var tableRelIds = new List<string>();
                    int curRow = 0, curCol = 0, rowsSeen = 0;
                    bool trackStyles = cached.TextXfIds.Count > 0;

                    using (var xml = XmlReader.Create(sheetEntry.Open(), ReaderSettings()))
                    {
                        bool advanced = false;
                        while (advanced || xml.Read())
                        {
                            advanced = false;
                            if (xml.NodeType != XmlNodeType.Element) continue;
                            if (IsMain(xml, "sheetFormatPr"))
                            {
                                double d;
                                if (double.TryParse(xml.GetAttribute("defaultRowHeight"), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                                { cached.DefaultRowHeight = d; cached.HasDefaultRowHeight = true; }
                                if (double.TryParse(xml.GetAttribute("defaultColWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                                { cached.DefaultColWidth = d; cached.HasDefaultColWidth = true; }
                            }
                            else if (IsMain(xml, "col"))
                            {
                                int min, max, style = 0; double width = 0;
                                if (int.TryParse(xml.GetAttribute("min"), NumberStyles.Integer, CultureInfo.InvariantCulture, out min) &&
                                    int.TryParse(xml.GetAttribute("max"), NumberStyles.Integer, CultureInfo.InvariantCulture, out max))
                                {
                                    bool hasW = double.TryParse(xml.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out width);
                                    bool hasS = int.TryParse(xml.GetAttribute("style"), NumberStyles.Integer, CultureInfo.InvariantCulture, out style);
                                    cached.Columns.Add(new ColSpec { Min = min, Max = max, Width = width, HasWidth = hasW, Style = style, HasStyle = hasS });
                                    if (hasW)
                                    {
                                        int limit = Math.Min(max, 16384);
                                        if (limit - min <= 512)
                                            for (int c = min; c <= limit; c++) cached.ColWidths[c] = width;
                                    }
                                }
                            }
                            else if (IsMain(xml, "row"))
                            {
                                int r;
                                curRow = int.TryParse(xml.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out r) ? r : curRow + 1;
                                curCol = 0;
                                if ((++rowsSeen & 255) == 0) cancellation.ThrowIfCancellationRequested();
                                double ht;
                                if (IsTrue(xml.GetAttribute("customHeight")) &&
                                    double.TryParse(xml.GetAttribute("ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out ht))
                                    cached.RowHeights[curRow] = ht;
                                if (trackStyles)
                                {
                                    int rs;
                                    if (int.TryParse(xml.GetAttribute("s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out rs))
                                        cached.RowStyles[curRow] = rs;
                                }
                            }
                            else if (IsMain(xml, "c"))
                            {
                                string reference = xml.GetAttribute("r");
                                int r, c;
                                if (!string.IsNullOrEmpty(reference) && ParseCellRef(reference, out r, out c)) { curRow = r; curCol = c; }
                                else { curCol++; r = curRow; c = curCol; }
                                long key = CellKey(r, c);
                                if (trackStyles)
                                {
                                    int cs;
                                    if (int.TryParse(xml.GetAttribute("s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out cs))
                                        cached.CellStyles[key] = cs;
                                }
                                if (!string.IsNullOrEmpty(xml.GetAttribute("cm")))
                                    cached.CmCells.Add(key);
                                if (xml.IsEmptyElement) continue;
                                string type = xml.GetAttribute("t") ?? "";
                                int depth = xml.Depth;
                                bool hasF = false, hasV = false;
                                bool innerAdvanced = false;
                                while (innerAdvanced || xml.Read())
                                {
                                    innerAdvanced = false;
                                    if (xml.NodeType == XmlNodeType.EndElement && xml.Depth == depth) break;
                                    if (xml.NodeType != XmlNodeType.Element) continue;
                                    if (IsMain(xml, "f"))
                                    {
                                        hasF = true;
                                        if (string.Equals(xml.GetAttribute("t"), "array", StringComparison.OrdinalIgnoreCase))
                                        {
                                            string aref = xml.GetAttribute("ref");
                                            cached.ArrayAreas.Add(!string.IsNullOrEmpty(aref) ? MigrationArea.Parse(aref) : new MigrationArea { Row = r, Column = c, Rows = 1, Columns = 1 });
                                        }
                                        if (!xml.IsEmptyElement) { xml.Skip(); innerAdvanced = true; }
                                    }
                                    else if (IsMain(xml, "v"))
                                    {
                                        bool vEmpty = xml.IsEmptyElement;
                                        string v = vEmpty ? "" : xml.ReadElementContentAsString();
                                        if (!vEmpty) innerAdvanced = true;
                                        if (v.Length > 0 || type == "s" || type == "str") hasV = true;
                                    }
                                    else if (IsMain(xml, "is"))
                                    {
                                        hasV = true;
                                        if (!xml.IsEmptyElement) { xml.Skip(); innerAdvanced = true; }
                                    }
                                }
                                if (hasF || hasV) cached.Occupied.Add(key);
                            }
                            else if (IsMain(xml, "sheetProtection"))
                            {
                                if (IsTrue(xml.GetAttribute("sheet"))) cached.ProtectContents = true;
                            }
                            else if (IsMain(xml, "mergeCell"))
                            {
                                string mref = xml.GetAttribute("ref");
                                if (!string.IsNullOrEmpty(mref))
                                {
                                    try { cached.Merges.Add(MigrationArea.Parse(mref)); }
                                    catch { }
                                }
                            }
                            else if (IsMain(xml, "tablePart"))
                            {
                                string rid = RelAttr(xml, "id");
                                if (!string.IsNullOrEmpty(rid)) tableRelIds.Add(rid);
                            }
                        }
                    }

                    // Populate column widths for wide <col> ranges only on lookup if needed:
                    // also expand any <col> up to 16384 lazily via helper? Keep explicit Columns list!
                    foreach (var col in cached.Columns)
                    {
                        if (!col.HasWidth) continue;
                        if (col.Max - col.Min > 512)
                        {
                            // Store in Columns; EffectiveColWidth below also checks Columns fallback.
                        }
                    }
                    cached.TableAreas.AddRange(ReadTableAreas(zip, sheet.Part, tableRelIds));
                    if (cached.CmCells.Count > 0) cached.HasDynamicArrayMetadata = HasDynamicArrayMetadata(zip);
                    return cached;
                }
            }
        }

        private static double LookupColWidth(List<ColSpec> cols, Dictionary<int, double> map, int col, double defaultWidth)
        {
            double w;
            if (map.TryGetValue(col, out w)) return w;
            for (int i = cols.Count - 1; i >= 0; i--)
                if (cols[i].HasWidth && col >= cols[i].Min && col <= cols[i].Max) return cols[i].Width;
            return defaultWidth;
        }

        // Verify external links and defined names apples-to-apples (OOXML before
        // vs OOXML after), avoiding COM vs OOXML built-in name differences such
        // as _xlnm._FilterDatabase / _xlnm.Print_Area when worksheet check falls back to COM.
        internal static void VerifySavedNamesAndLinks(
            string stagePath,
            string originalTargetPath,
            CachedTargetPackage before,
            IEnumerable<string> expectedSourcePaths,
            CancellationToken cancellation,
            IEnumerable<MigrationName> addedNames = null,
            IEnumerable<string> allowedExtraLinks = null)
        {
            cancellation.ThrowIfCancellationRequested();
            using (var stream = File.Open(stagePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (stream.ReadByte() != 'P' || stream.ReadByte() != 'K')
                    throw new MigrationBulkUnavailableException("保存副本不是 OOXML 包。");
                stream.Position = 0;
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    var actualMeta = ReadWorkbookMeta(zip, originalTargetPath, true, cancellation);
                    VerifyExternalLinksAndNames(actualMeta, before, originalTargetPath, expectedSourcePaths, cancellation, addedNames, allowedExtraLinks);
                }
            }
        }

        private static void VerifyExternalLinksAndNames(
            WorkbookMeta actualMeta,
            CachedTargetPackage before,
            string originalTargetPath,
            IEnumerable<string> expectedSourcePaths,
            CancellationToken cancellation,
            IEnumerable<MigrationName> addedNames = null,
            IEnumerable<string> allowedExtraLinks = null)
        {
            var requiredSources = expectedSourcePaths == null
                ? new List<string>()
                : expectedSourcePaths.Select(p => Path.GetFullPath(p)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var allowedLinks = new HashSet<string>(before.ExternalLinkSet, StringComparer.OrdinalIgnoreCase);
            foreach (string src in requiredSources) allowedLinks.Add(src);
            if (allowedExtraLinks != null)
                foreach (string extra in allowedExtraLinks)
                    if (!string.IsNullOrEmpty(extra)) allowedLinks.Add(Path.GetFullPath(extra));
            foreach (string link in actualMeta.ExternalLinkSet)
                if (!allowedLinks.Contains(link))
                    throw new IOException("副本产生了未计划的外部链接：" + link);
            foreach (string src in requiredSources)
                if (!actualMeta.ExternalLinkSet.Contains(src))
                    throw new IOException("保存重开后缺少计划中的源工作簿链接。");
            VerifyDefinedNames(before, actualMeta, originalTargetPath, cancellation, addedNames);
        }

        // Verify a saved & closed .xlsx/.xlsm stage workbook for PasteLinks
        // without reopening it in WPS: checks external links, defined names,
        // merges, row heights / column widths, and every target cell's formula.
        internal static void VerifySavedPasteLinks(
            string stagePath,
            string originalTargetPath,
            Dictionary<string, CachedTargetPackage> beforeBySheet,
            List<PasteLinkVerifyEntry> entries,
            CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            if (entries == null || entries.Count == 0) return;
            var firstBefore = beforeBySheet.Values.First();

            using (var stream = File.Open(stagePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (stream.ReadByte() != 'P' || stream.ReadByte() != 'K')
                    throw new MigrationBulkUnavailableException("保存副本不是 OOXML 包。");
                stream.Position = 0;
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    var actualMeta = ReadWorkbookMeta(zip, originalTargetPath, true, cancellation);

                    // 1 & 2. Verify external links and defined names.
                    VerifyExternalLinksAndNames(actualMeta, firstBefore, originalTargetPath, entries.Select(e => e.SourcePath), cancellation);

                    // 3. Verify each worksheet's cells, merges, row heights and column widths.
                    foreach (var sheetGroup in entries.GroupBy(e => e.Target.Sheet, StringComparer.OrdinalIgnoreCase))
                    {
                        cancellation.ThrowIfCancellationRequested();
                        string sheetName = sheetGroup.Key;
                        CachedTargetPackage before;
                        if (!beforeBySheet.TryGetValue(sheetName, out before))
                            throw new MigrationBulkUnavailableException("缺少写前工作表快照：" + sheetName);
                        var sheet = actualMeta.FindWorksheet(sheetName);
                        if (sheet == null) throw new IOException("保存后缺少目标工作表：" + sheetName);
                        var sheetEntry = zip.GetEntry(sheet.Part);
                        if (sheetEntry == null) throw new IOException("保存后目标工作表内容缺失：" + sheetName);

                        VerifyWorksheetPasteLinks(sheetEntry, before, actualMeta, sheetGroup.ToList(), cancellation);
                    }
                }
            }
        }

        private static void VerifyDefinedNames(CachedTargetPackage before, WorkbookMeta actualMeta, string targetPath, CancellationToken cancellation, IEnumerable<MigrationName> addedNames = null)
        {
            var actualByKey = new Dictionary<string, MigrationName>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in actualMeta.DefinedNames) actualByKey[n.Key] = n;
            var expectedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            MigrationFormulaContext beforeCtx = null, actualCtx = null;
            var expectedList = addedNames == null ? before.DefinedNames : before.DefinedNames.Concat(addedNames).ToList();

            foreach (var expected in expectedList)
            {
                cancellation.ThrowIfCancellationRequested();
                expectedKeys.Add(expected.Key);
                MigrationName found;
                if (!actualByKey.TryGetValue(expected.Key, out found) || found.Visible != expected.Visible)
                    throw new IOException("保存重开后名称核对失败：" + expected.Name);
                if (string.Equals(found.Formula, expected.Formula, StringComparison.Ordinal)) continue;
                string expNorm = ExpandIndexedLinks(expected.Formula, before.ExternalByIndex);
                string actNorm = ExpandIndexedLinks(found.Formula, actualMeta.ExternalByIndex.ToDictionary(p => p.Key, p => p.Value.ResolvedPath));
                if (string.Equals(expNorm, actNorm, StringComparison.Ordinal)) continue;
                if (beforeCtx == null)
                {
                    HashSet<string> amb1, amb2;
                    var sheets = new HashSet<string>(actualMeta.Sheets.Select(s => s.Name), StringComparer.OrdinalIgnoreCase);
                    beforeCtx = new MigrationFormulaContext { SourcePath = targetPath, TargetSheets = sheets, Names = before.DefinedNames, ExternalFiles = DataMigrationHost.MapExternalFiles(before.ExternalLinkSet, out amb1), AmbiguousFiles = amb1 };
                    actualCtx = new MigrationFormulaContext { SourcePath = targetPath, TargetSheets = sheets, Names = actualMeta.DefinedNames, ExternalFiles = DataMigrationHost.MapExternalFiles(actualMeta.ExternalLinkSet, out amb2), AmbiguousFiles = amb2 };
                }
                try
                {
                    string c1 = DataMigrationEngine.ComparisonFormula(expNorm, beforeCtx);
                    string c2 = DataMigrationEngine.ComparisonFormula(actNorm, actualCtx);
                    if (string.Equals(c1, c2, StringComparison.Ordinal)) continue;
                }
                catch
                {
                    // Exotic defined name formula syntax changed spelling on save:
                    // fall back to COM reopen verification instead of false-failing.
                    throw new MigrationBulkUnavailableException("定义名称语义变化需 COM 复核：" + expected.Name);
                }
                throw new IOException("保存重开后名称核对失败：" + expected.Name);
            }
            foreach (var actual in actualMeta.DefinedNames)
                if (!expectedKeys.Contains(actual.Key))
                    throw new IOException("副本产生了未计划的名称：" + actual.Name);
        }

        private static string ExpandIndexedLinks(string formula, Dictionary<int, string> byIndex)
        {
            if (string.IsNullOrEmpty(formula) || formula.IndexOf('[') < 0 || byIndex.Count == 0) return formula ?? "";
            var sb = new System.Text.StringBuilder(formula.Length + 32);
            int i = 0;
            bool inQuotes = false;
            while (i < formula.Length)
            {
                char ch = formula[i];
                if (ch == '"') { inQuotes = !inQuotes; sb.Append(ch); i++; continue; }
                if (!inQuotes && ch == '[')
                {
                    int close = formula.IndexOf(']', i + 1);
                    int idx;
                    string resolved;
                    if (close > i + 1 && int.TryParse(formula.Substring(i + 1, close - i - 1), NumberStyles.Integer, CultureInfo.InvariantCulture, out idx) &&
                        byIndex.TryGetValue(idx, out resolved))
                    {
                        sb.Append(Path.GetDirectoryName(resolved)).Append("\\[").Append(Path.GetFileName(resolved)).Append(']');
                        i = close + 1;
                        continue;
                    }
                }
                sb.Append(ch); i++;
            }
            return sb.ToString();
        }

        private static void VerifyWorksheetPasteLinks(
            ZipArchiveEntry sheetEntry,
            CachedTargetPackage before,
            WorkbookMeta actualMeta,
            List<PasteLinkVerifyEntry> entries,
            CancellationToken cancellation)
        {
            int count = entries.Count;
            var seen = new bool[count][,];
            var minRow = int.MaxValue; var maxRow = 0;
            var minCol = int.MaxValue; var maxCol = 0;
            var actualMerges = new List<MigrationArea>[count];
            var expectedPathFull = new string[count];
            for (int i = 0; i < count; i++)
            {
                var a = entries[i].Target.Area;
                seen[i] = new bool[a.Rows, a.Columns];
                actualMerges[i] = new List<MigrationArea>();
                expectedPathFull[i] = Path.GetFullPath(entries[i].SourcePath);
                if (a.Row < minRow) minRow = a.Row;
                if (a.Row + a.Rows - 1 > maxRow) maxRow = a.Row + a.Rows - 1;
                if (a.Column < minCol) minCol = a.Column;
                if (a.Column + a.Columns - 1 > maxCol) maxCol = a.Column + a.Columns - 1;
            }

            double actualDefaultRowHeight = before.DefaultRowHeight;
            double actualDefaultColWidth = before.DefaultColWidth;
            var actualCols = new List<ColSpec>();
            var actualColWidthMap = new Dictionary<int, double>();
            var actualRowHeights = new Dictionary<int, double>();
            var sharedFormulas = new Dictionary<int, SharedFormulaSpec>();

            int curRow = 0, curCol = 0, rowsSeen = 0;
            using (var xml = XmlReader.Create(sheetEntry.Open(), ReaderSettings()))
            {
                bool advanced = false;
                while (advanced || xml.Read())
                {
                    advanced = false;
                    if (xml.NodeType != XmlNodeType.Element) continue;
                    if (IsMain(xml, "sheetFormatPr"))
                    {
                        double d;
                        if (double.TryParse(xml.GetAttribute("defaultRowHeight"), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                            actualDefaultRowHeight = d;
                        if (double.TryParse(xml.GetAttribute("defaultColWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                            actualDefaultColWidth = d;
                    }
                    else if (IsMain(xml, "col"))
                    {
                        int min, max; double width = 0;
                        if (int.TryParse(xml.GetAttribute("min"), NumberStyles.Integer, CultureInfo.InvariantCulture, out min) &&
                            int.TryParse(xml.GetAttribute("max"), NumberStyles.Integer, CultureInfo.InvariantCulture, out max) &&
                            double.TryParse(xml.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out width))
                        {
                            actualCols.Add(new ColSpec { Min = min, Max = max, Width = width, HasWidth = true });
                            int limit = Math.Min(max, 16384);
                            if (limit - min <= 512)
                                for (int c = min; c <= limit; c++) actualColWidthMap[c] = width;
                        }
                    }
                    else if (IsMain(xml, "row"))
                    {
                        int r;
                        curRow = int.TryParse(xml.GetAttribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out r) ? r : curRow + 1;
                        curCol = 0;
                        if ((++rowsSeen & 255) == 0) cancellation.ThrowIfCancellationRequested();
                        if (curRow < minRow || curRow > maxRow)
                        {
                            if (!xml.IsEmptyElement) { xml.Skip(); advanced = true; }
                            continue;
                        }
                        double ht;
                        if (IsTrue(xml.GetAttribute("customHeight")) &&
                            double.TryParse(xml.GetAttribute("ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out ht))
                            actualRowHeights[curRow] = ht;
                    }
                    else if (IsMain(xml, "c"))
                    {
                        string reference = xml.GetAttribute("r");
                        int r, c;
                        if (!string.IsNullOrEmpty(reference) && ParseCellRef(reference, out r, out c)) { curRow = r; curCol = c; }
                        else { curCol++; r = curRow; c = curCol; }
                        if (r < minRow || r > maxRow || c < minCol || c > maxCol)
                        {
                            if (!xml.IsEmptyElement) { xml.Skip(); advanced = true; }
                            continue;
                        }
                        if (xml.IsEmptyElement) continue;
                        string type = xml.GetAttribute("t") ?? "";
                        int depth = xml.Depth;
                        bool hasF = false, hasV = false;
                        string fText = null, fType = null;
                        int sharedIndex = -1;
                        bool innerAdvanced = false;
                        while (innerAdvanced || xml.Read())
                        {
                            innerAdvanced = false;
                            if (xml.NodeType == XmlNodeType.EndElement && xml.Depth == depth) break;
                            if (xml.NodeType != XmlNodeType.Element) continue;
                            if (IsMain(xml, "f"))
                            {
                                hasF = true;
                                fType = xml.GetAttribute("t");
                                string siAttr = xml.GetAttribute("si");
                                if (!string.IsNullOrEmpty(siAttr)) int.TryParse(siAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out sharedIndex);
                                bool fEmpty = xml.IsEmptyElement;
                                fText = fEmpty ? "" : xml.ReadElementContentAsString();
                                if (!fEmpty) innerAdvanced = true;
                                if (string.Equals(fType, "shared", StringComparison.OrdinalIgnoreCase) && sharedIndex >= 0 && !string.IsNullOrEmpty(fText))
                                    sharedFormulas[sharedIndex] = new SharedFormulaSpec { BaseRow = r, BaseCol = c, Text = fText };
                            }
                            else if (IsMain(xml, "v"))
                            {
                                bool vEmpty = xml.IsEmptyElement;
                                string v = vEmpty ? "" : xml.ReadElementContentAsString();
                                if (!vEmpty) innerAdvanced = true;
                                if (v.Length > 0 || type == "s" || type == "str") hasV = true;
                            }
                            else if (IsMain(xml, "is"))
                            {
                                hasV = true;
                                if (!xml.IsEmptyElement) { xml.Skip(); innerAdvanced = true; }
                            }
                        }

                        if (hasF && string.Equals(fType, "shared", StringComparison.OrdinalIgnoreCase) && string.IsNullOrEmpty(fText))
                        {
                            SharedFormulaSpec baseSpec;
                            if (sharedIndex < 0 || !sharedFormulas.TryGetValue(sharedIndex, out baseSpec))
                                throw new MigrationBulkUnavailableException("保存副本包含无法本地展开的共享公式。");
                            // Since PasteLinks writes absolute $col$row refs, only accept if base formula has no relative refs; otherwise COM recheck.
                            throw new MigrationBulkUnavailableException("保存副本包含共享外链公式，转交 COM 复核。");
                        }

                        for (int idx = 0; idx < count; idx++)
                        {
                            var entry = entries[idx];
                            var area = entry.Target.Area;
                            if (r < area.Row || r >= area.Row + area.Rows || c < area.Column || c >= area.Column + area.Columns) continue;
                            if (IsCovered(entry.CoveredBy, r, c)) continue;
                            int dr = r - area.Row, dc = c - area.Column;
                            if (entry.Followers[dr, dc])
                            {
                                if (hasF || hasV)
                                    throw new IOException(CellAddress.Name(r, c) + " 保存重开后内容核对失败。");
                                seen[idx][dr, dc] = true;
                                continue;
                            }
                            if (!hasF || !MatchesPasteLinkFormula(fText, actualMeta, expectedPathFull[idx], entry.SourceSheet, entry.SourceArea.Row + dr, entry.SourceArea.Column + dc))
                                throw new IOException(CellAddress.Name(r, c) + " 保存重开后内容核对失败。");
                            seen[idx][dr, dc] = true;
                        }
                    }
                    else if (IsMain(xml, "mergeCell"))
                    {
                        string mref = xml.GetAttribute("ref");
                        if (string.IsNullOrEmpty(mref)) continue;
                        var merge = MigrationArea.Parse(mref);
                        for (int idx = 0; idx < count; idx++)
                        {
                            var area = entries[idx].Target.Area;
                            if (!Overlaps(area, merge)) continue;
                            if (!area.Contains(merge))
                                throw new IOException("保存重开后合并结构核对失败。");
                            actualMerges[idx].Add(merge);
                        }
                    }
                }
            }

            // Ensure every non-follower, non-covered target cell was present and verified.
            for (int idx = 0; idx < count; idx++)
            {
                cancellation.ThrowIfCancellationRequested();
                var entry = entries[idx];
                var area = entry.Target.Area;
                for (int dr = 0; dr < area.Rows; dr++)
                    for (int dc = 0; dc < area.Columns; dc++)
                    {
                        if (entry.Followers[dr, dc] || seen[idx][dr, dc]) continue;
                        int r = area.Row + dr, c = area.Column + dc;
                        if (IsCovered(entry.CoveredBy, r, c)) continue;
                        throw new IOException(CellAddress.Name(r, c) + " 保存重开后内容核对失败。");
                    }

                // Verify merges for entries not covered by later overlapping writes.
                if (entry.CoveredBy == null || entry.CoveredBy.Count == 0)
                {
                    var expected = entry.ExpectedMerges.Select(m => m.Address).OrderBy(x => x, StringComparer.Ordinal).ToArray();
                    var actual = actualMerges[idx].Select(m => m.Address).OrderBy(x => x, StringComparer.Ordinal).ToArray();
                    if (!expected.SequenceEqual(actual, StringComparer.Ordinal))
                        throw new IOException("保存重开后合并结构核对失败。");
                }

                // Verify OOXML row heights and column widths did not drift on save.
                // Excel-vs-WPS re-serialization can shift OOXML width/height metrics slightly
                // even when COM RowHeight/ColumnWidth are unchanged, so hand off >0.1 drift
                // to COM VerifyLinkBlock instead of false-failing.
                for (int dr = 0; dr < area.Rows; dr++)
                {
                    int r = area.Row + dr;
                    double expH = before.EffectiveRowHeight(r);
                    double actH;
                    if (!actualRowHeights.TryGetValue(r, out actH)) actH = actualDefaultRowHeight;
                    if (Math.Abs(actH - expH) > 0.1)
                        throw new MigrationBulkUnavailableException(CellAddress.Name(r, area.Column) + " OOXML 行高存在差异（" + actH + " vs " + expH + "），转交 COM 复核。");
                }
                for (int dc = 0; dc < area.Columns; dc++)
                {
                    int c = area.Column + dc;
                    double expW = LookupColWidth(before.Columns, before.ColWidths, c, before.DefaultColWidth);
                    double actW = LookupColWidth(actualCols, actualColWidthMap, c, actualDefaultColWidth);
                    if (Math.Abs(actW - expW) > 0.1)
                        throw new MigrationBulkUnavailableException(CellAddress.Name(area.Row, c) + " OOXML 列宽存在差异（" + actW + " vs " + expW + "），转交 COM 复核。");
                }
            }
        }

        private static bool IsCovered(List<MigrationArea> coveredBy, int row, int col)
        {
            if (coveredBy == null || coveredBy.Count == 0) return false;
            for (int i = 0; i < coveredBy.Count; i++)
            {
                var a = coveredBy[i];
                if (row >= a.Row && row < a.Row + a.Rows && col >= a.Column && col < a.Column + a.Columns) return true;
            }
            return false;
        }

        // Fast exact matcher for OOXML PasteLink formulas:
        //   [N]Sheet!$D$2   or   '[N]Sheet Name'!$D$2   or   'C:\dir\[file.xlsx]Sheet'!$D$2
        private static bool MatchesPasteLinkFormula(string formula, WorkbookMeta actualMeta, string expectedSourceFullPath, string expectedSheet, int expectedRow, int expectedCol)
        {
            if (string.IsNullOrEmpty(formula)) return false;
            formula = formula.Trim();
            if (formula.Length == 0) return false;
            int start = formula[0] == '=' ? 1 : 0;
            int bang = formula.LastIndexOf('!');
            if (bang <= start || bang >= formula.Length - 1) return false;

            // Check exact double-locked coordinate: $<COL>$<ROW>
            string expectedCell = "$" + CellAddress.ColumnLetters(expectedCol) + "$" + expectedRow.ToString(CultureInfo.InvariantCulture);
            if (!string.Equals(formula.Substring(bang + 1), expectedCell, StringComparison.OrdinalIgnoreCase))
                return false;

            string qualifier = formula.Substring(start, bang - start);
            if (qualifier.Length >= 2 && qualifier[0] == '\'' && qualifier[qualifier.Length - 1] == '\'')
                qualifier = qualifier.Substring(1, qualifier.Length - 2).Replace("''", "'");

            int left = qualifier.IndexOf('[');
            int right = qualifier.IndexOf(']', left + 1);
            if (left < 0 || right <= left + 1 || right >= qualifier.Length - 1) return false;

            string sheet = qualifier.Substring(right + 1);
            if (!string.Equals(sheet, expectedSheet, StringComparison.OrdinalIgnoreCase)) return false;

            string bookToken = qualifier.Substring(left + 1, right - left - 1);
            int extIndex;
            if (left == 0 && int.TryParse(bookToken, NumberStyles.Integer, CultureInfo.InvariantCulture, out extIndex))
            {
                ExternalLinkEntry ext;
                return actualMeta.ExternalByIndex.TryGetValue(extIndex, out ext) &&
                    string.Equals(ext.ResolvedPath, expectedSourceFullPath, StringComparison.OrdinalIgnoreCase);
            }

            string dir = qualifier.Substring(0, left);
            if (dir.Length == 0)
                return string.Equals(bookToken, Path.GetFileName(expectedSourceFullPath), StringComparison.OrdinalIgnoreCase);
            try
            {
                string combined = Path.GetFullPath(Path.Combine(dir, bookToken));
                return string.Equals(combined, expectedSourceFullPath, StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }
    }
}
