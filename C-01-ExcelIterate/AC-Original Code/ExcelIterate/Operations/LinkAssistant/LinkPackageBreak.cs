using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace Excel_Iterate
{
    internal sealed class LinkPackageNeedsHostException : IOException
    {
        internal LinkPackageNeedsHostException(string message) : base(message) { }
    }

    internal sealed partial class LinkNameAnalysis
    {
        // The staged package contains the last saved cell values. Materialize
        // only those that can be represented without recalculating the sheet.
        internal static void BreakPackage(string stage, string ownerPath, HashSet<string> selected,
            IEnumerable<LinkDefinedName> removed)
        {
            var before = ReadAt(stage, ownerPath);
            var removedKeys = new HashSet<string>(removed.Select(name => name.Key), StringComparer.OrdinalIgnoreCase);
            var removedIndices = new HashSet<int>(before.sources.Where(item => selected.Contains(item.Value)).Select(item => item.Key));
            if (!selected.SetEquals(removedIndices.Select(index => before.sources[index])))
                throw new LinkPackageNeedsHostException("工作簿外部引用编号无法完整对应所选来源。");
            var newIndices = before.sources.Keys.OrderBy(index => index).Where(index => !removedIndices.Contains(index))
                .Select((oldIndex, position) => new { oldIndex, position }).ToDictionary(item => item.oldIndex, item => item.position + 1);

            using (var file = File.Open(stage, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
            {
                var workbook = Document(zip, "xl/workbook.xml");
                var root = workbook.DocumentElement;
                var references = Children(root, "externalReferences").Single();
                var relationships = Document(zip, "xl/_rels/workbook.xml.rels");
                var byId = relationships.DocumentElement.ChildNodes.OfType<XmlElement>()
                    .ToDictionary(node => node.GetAttribute("Id"), StringComparer.Ordinal);
                var deleted = new HashSet<string>(StringComparer.Ordinal);
                var entries = Children(references, "externalReference").ToArray();
                for (int i = 0; i < entries.Length; i++)
                {
                    if (!removedIndices.Contains(i + 1)) continue;
                    XmlElement relation = byId[RelId(entries[i])];
                    string part = PartPath(relation.GetAttribute("Target"));
                    deleted.Add(part);
                    int split = part.LastIndexOf('/') + 1;
                    deleted.Add(part.Substring(0, split) + "_rels/" + part.Substring(split) + ".rels");
                    relation.ParentNode.RemoveChild(relation);
                    references.RemoveChild(entries[i]);
                }
                if (references.ChildNodes.OfType<XmlElement>().Count() == 0) root.RemoveChild(references);
                if (relationships.DocumentElement.ChildNodes.OfType<XmlElement>()
                    .Any(node => deleted.Contains(PartPath(node.GetAttribute("Target")))))
                    throw new LinkPackageNeedsHostException("外部链接部件仍有其他工作簿关系。");

                var indexMap = new FormulaIndexMap(before, selected, newIndices);
                var names = Children(root, "definedNames").SingleOrDefault();
                if (names != null)
                {
                    var sheets = Children(root, "sheets").SelectMany(node => Children(node, "sheet")).ToArray();
                    foreach (var name in Children(names, "definedName").ToArray())
                    {
                        string sheet = name.HasAttribute("localSheetId")
                            ? sheets[int.Parse(name.GetAttribute("localSheetId"), CultureInfo.InvariantCulture)].GetAttribute("name") : "";
                        if (removedKeys.Contains(sheet + "\n" + name.GetAttribute("name"))) names.RemoveChild(name);
                        else name.InnerText = indexMap.Rewrite(name.InnerText);
                    }
                    if (!Children(names, "definedName").Any()) root.RemoveChild(names);
                }

                foreach (ZipArchiveEntry entry in zip.Entries.ToArray())
                {
                    if (entry.FullName.StartsWith("xl/externalLinks/", StringComparison.Ordinal) || entry.FullName == "xl/workbook.xml" ||
                        !entry.FullName.StartsWith("xl/", StringComparison.Ordinal) ||
                        !(entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || entry.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase)) ||
                        IsFormulaFreePart(entry.FullName))
                        continue;
                    XmlDocument doc;
                    using (var stream = entry.Open()) doc = XlsxLinkPackage.Load(stream);
                    if (indexMap.RewriteDocument(doc, before.sheetParts.ContainsKey(entry.FullName)))
                        Store(zip, entry.FullName, doc);
                }

                // The calculation chain is derived from the old formula cells.
                foreach (var relation in byId.Values.Where(node => node.GetAttribute("Type").EndsWith("/calcChain", StringComparison.Ordinal)))
                {
                    deleted.Add(PartPath(relation.GetAttribute("Target")));
                    relation.ParentNode.RemoveChild(relation);
                }
                foreach (string part in deleted)
                {
                    var entry = zip.GetEntry(part);
                    if (entry != null) entry.Delete();
                }
                XmlDocument types = Document(zip, "[Content_Types].xml");
                foreach (var node in Children(types.DocumentElement, "Override").ToArray())
                    if (deleted.Contains(node.GetAttribute("PartName").TrimStart('/'))) node.ParentNode.RemoveChild(node);
                Store(zip, "[Content_Types].xml", types);
                Store(zip, "xl/workbook.xml", workbook);
                Store(zip, "xl/_rels/workbook.xml.rels", relationships);
            }
            var after = ReadAt(stage, ownerPath);
            before.VerifyBreaks(after, selected, removed);
            before.VerifyValidations(after, new List<LinkDataValidation>());
        }

        private static void Store(ZipArchive zip, string part, XmlDocument document)
        {
            zip.GetEntry(part).Delete();
            using (var stream = zip.CreateEntry(part, CompressionLevel.Optimal).Open()) document.Save(stream);
        }

        private sealed class FormulaIndexMap
        {
            private static readonly Regex Index = new Regex(@"^'?\[(?<index>[0-9]+)\]", RegexOptions.Compiled);
            private readonly LinkNameAnalysis before;
            private readonly HashSet<string> selected;
            private readonly Dictionary<int, int> indices;

            internal FormulaIndexMap(LinkNameAnalysis before, HashSet<string> selected, Dictionary<int, int> indices)
            {
                this.before = before;
                this.selected = selected;
                this.indices = indices;
            }

            internal string Rewrite(string formula)
            {
                bool unused;
                return Rewrite(formula, false, out unused);
            }

            private string Rewrite(string formula, bool isCell, out bool materialize)
            {
                materialize = false;
                if (formula.IndexOf('[') < 0) return formula;
                StringBuilder rewritten = null;
                bool hasUnselected = false;
                foreach (Match prefix in Prefix.Matches(MaskStrings(formula)).Cast<Match>().Reverse())
                {
                    string source, sheet;
                    if (!before.SourcePrefix(formula.Substring(prefix.Index, prefix.Length), out source, out sheet)) continue;
                    if (selected.Contains(source))
                    {
                        if (!isCell) throw new LinkPackageNeedsHostException("所选来源仍被公式对象使用，需要宿主处理。");
                        materialize = true;
                    }
                    else hasUnselected = true;
                    var index = Index.Match(prefix.Value).Groups["index"];
                    int oldIndex, newIndex;
                    if (!index.Success || !int.TryParse(index.Value, out oldIndex) ||
                        !indices.TryGetValue(oldIndex, out newIndex) || oldIndex == newIndex) continue;
                    if (rewritten == null) rewritten = new StringBuilder(formula);
                    rewritten.Remove(prefix.Index + index.Index, index.Length);
                    rewritten.Insert(prefix.Index + index.Index, newIndex.ToString(CultureInfo.InvariantCulture));
                }
                if (materialize && hasUnselected)
                    throw new LinkPackageNeedsHostException("单元格公式同时引用断链范围内外的来源。");
                return rewritten == null ? formula : rewritten.ToString();
            }

            internal bool RewriteDocument(XmlDocument doc, bool worksheet)
            {
                bool changed = false;
                foreach (var element in doc.SelectNodes("//*").OfType<XmlElement>().ToArray())
                {
                    string tag = element.LocalName.ToLowerInvariant();
                    if (IsFormulaElement(tag) && !element.ChildNodes.OfType<XmlElement>().Any())
                    {
                        var parent = element.ParentNode as XmlElement;
                        bool isCell = worksheet && tag == "f" && parent != null && parent.LocalName == "c" &&
                            element.NamespaceURI == parent.NamespaceURI;
                        bool materialize;
                        string text = Rewrite(element.InnerText, isCell, out materialize);
                        if (materialize)
                        {
                            FreezeCell(element, parent);
                            changed = true;
                        }
                        else if (text != element.InnerText) { element.InnerText = text; changed = true; }
                    }
                    foreach (XmlAttribute attribute in element.Attributes)
                    {
                        if (!IsFormulaAttribute(attribute, tag)) continue;
                        string value = Rewrite(attribute.Value);
                        if (value != attribute.Value) { attribute.Value = value; changed = true; }
                    }
                }
                return changed;
            }

            private static void FreezeCell(XmlElement formula, XmlElement cell)
            {
                string kind = formula.GetAttribute("t"), type = cell.GetAttribute("t");
                XmlElement value = Children(cell, "v").SingleOrDefault();
                if ((kind.Length != 0 && kind != "normal") || value == null ||
                    (type != "str" && value.InnerText.Length == 0) ||
                    (type.Length != 0 && !new[] { "n", "str", "b", "e", "s", "d" }.Contains(type)))
                    throw new LinkPackageNeedsHostException("单元格 " + cell.GetAttribute("r") + " 的公式或保存值需要宿主处理。");
                cell.RemoveChild(formula);
                if (type != "str") return;
                // A formula string cache (t=str) becomes an ordinary inline string.
                var doc = cell.OwnerDocument;
                var inline = doc.CreateElement(cell.Prefix, "is", cell.NamespaceURI);
                var text = doc.CreateElement(cell.Prefix, "t", cell.NamespaceURI);
                var space = doc.CreateAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace");
                space.Value = "preserve";
                text.Attributes.Append(space);
                text.InnerText = value.InnerText;
                inline.AppendChild(text);
                cell.ReplaceChild(inline, value);
                cell.SetAttribute("t", "inlineStr");
            }
        }
    }
}
