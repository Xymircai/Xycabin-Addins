using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Xml;

namespace WordUpdater
{
    internal static class TableFormatService
    {
        private static readonly string LibraryPath = Path.Combine(Environment.GetFolderPath(
            Environment.SpecialFolder.LocalApplicationData), typeof(Connect).Assembly.GetName().Name, "TableTemplates.json");

        internal static TableLibrary Load()
        {
            if (!File.Exists(LibraryPath)) return TableLibrary.Defaults();
            try
            {
                var library = TableJson.Read<TableLibrary>(LibraryPath);
                library.Validate();
                return library;
            }
            catch (Exception error)
            {
                throw new InvalidDataException("无法读取表格方案库，原文件已保留。请检查 " + LibraryPath + "\r\n" + error.Message, error);
            }
        }

        internal static void Save(TableLibrary library)
        {
            library.Validate();
            TableJson.Write(LibraryPath, library);
        }

        // Snapshot the style on the host thread. Only plain managed options enter the UI STA.
        internal static void Manage(object app)
        {
            var library = Load();
            TableTemplate sampled = null;
            string issue = "请先将光标放入要吸取样式的表格。";
            try
            {
                using (var refs = new OfficeObjects())
                {
                    dynamic selection = refs.Keep(((dynamic)app).Selection);
                    dynamic tables = refs.Keep(selection.Tables);
                    if ((int)tables.Count > 0) sampled = TableFormatEngine.Sample(refs.Item(tables, 1));
                }
            }
            catch (Exception ex) { issue = "无法吸取当前表格样式。\r\n" + ex.Message; }
            var apply = HostDialogService.ShowIsolatedResult<bool>(null,
                () => new TableFormatForm(library, sampled, issue),
                form => ((TableFormatForm)form).ApplyAfterSave, false);
            if (apply) Apply(app, library.ActiveId);
        }

        // Non-contiguous selection is rendered by WPS, but some versions expose
        // only the last range to automation. Keep a short-lived, single-use receipt.
        private sealed class Receipt
        {
            internal WeakReference Document;
            internal int Start, End, Story, Count;
            internal DateTime Time;
        }
        [ThreadStatic] private static Receipt all;

        internal static void RememberSelected(object app, int selected)
        {
            all = null;
            if (selected < 2) return;
            try
            {
                dynamic host = app, doc = host.ActiveDocument;
                using (var refs = new OfficeObjects())
                {
                    dynamic sel = refs.Keep(host.Selection), tables = refs.Keep(doc.Tables);
                    if (selected != (int)tables.Count || (int)sel.Start >= (int)sel.End) return;
                    all = new Receipt { Document = new WeakReference((object)doc), Start = (int)sel.Start,
                        End = (int)sel.End, Story = (int)sel.StoryType, Time = DateTime.UtcNow, Count = selected };
                }
            }
            catch (Exception) { all = null; } // Never infer a wider selection on missing host data.
        }

        internal static void Apply(object app, string id)
        {
            var library = Load();
            if (id != null && id != library.ActiveId)
            {
                if (!library.Items.Any(t => t.Id == id)) throw new InvalidOperationException("方案已变化，请重新展开表格格式菜单。");
                library.ActiveId = id;
                Save(library);
            }
            dynamic host = app;
            var receipt = all;
            all = null;
            if ((int)host.Documents.Count == 0) throw new InvalidOperationException("请先打开要设置表格格式的文档。");
            using (var refs = new OfficeObjects())
            {
                dynamic doc = refs.Keep(host.ActiveDocument), sel = refs.Keep(host.Selection);
                if ((bool)doc.ReadOnly) throw new InvalidOperationException("当前文档为只读，请先切换至可编辑的文档。");
                dynamic tables = refs.Keep(sel.Tables);
                int count = (int)tables.Count;
                if (count == 0 || (receipt != null && ReferenceEquals(receipt.Document.Target, (object)doc)
                    && count < receipt.Count && (DateTime.UtcNow - receipt.Time).TotalSeconds < 120
                    && (int)sel.Start == receipt.Start && (int)sel.End == receipt.End && (int)sel.StoryType == receipt.Story))
                {
                    dynamic body = refs.Keep(doc.Tables);
                    int total = (int)body.Count;
                    if (total == 0) throw new InvalidOperationException("当前文档正文中没有表格。");
                    bool remembered = count > 0 && receipt.Count == total;
                    if (count == 0 || remembered)
                    {
                        // A last-range-only host cannot distinguish a new manual
                        // selection with identical endpoints. Always ask in that case.
                        string reason = remembered ? "已执行「全选表格」，当前宿主仅返回部分选区。" : "当前选区中没有表格。";
                        if (UiDialog.Show(reason + "\r\n是否将「" + library.Active.Name + "」应用到全文全部 " + total + " 张正文表格？",
                            "表格格式", MessageBoxButtons.OKCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2)
                            != DialogResult.OK) return;
                        if (!ReferenceEquals((object)host.ActiveDocument, (object)doc) || total != (int)body.Count)
                            throw new InvalidOperationException("文档或表格已变化，请重新选择。");
                        tables = body;
                        count = total;
                    }
                }
                int done = 0;
                var warnings = new HashSet<string>();
                using (WordHostStateScope.Enter(app))
                using (WordEdit.BeginUndo(app, "表格格式"))
                {
                    for (int i = 1; i <= count; i++)
                    {
                        using (var target = new OfficeObjects())
                        {
                            try
                            {
                                TableFormatEngine.Format(target.Item(tables, i), library.Active, warnings);
                                done++;
                            }
                            catch (Exception error)
                            {
                                if (warnings.Count < 5) warnings.Add("第 " + i + " 张表未完整应用：" + error.Message);
                            }
                        }
                    }
                }
                string message = "「" + library.Active.Name + "」已应用 " + done + " / " + count + " 张表格。";
                try { host.StatusBar = message; }
                catch (Exception) { /* StatusBar is optional on WPS. */ }
                if (warnings.Count > 0) UiDialog.Show(message + "\r\n" + string.Join("\r\n", warnings), "表格格式",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else if (DialogPopups.ShouldShow("btnTableFormat"))
                    UiDialog.Show(message, "表格格式", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        internal static void Export(string path, TableTemplate item)
        {
            if (string.Equals(Path.GetFullPath(path), LibraryPath, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请选择方案库以外的文件。");
            item.Validate();
            TableJson.Write(path, item);
        }
    }

    // Scope only COM properties acquired here. The caller owns passed-in objects.
    internal sealed class OfficeObjects : IDisposable
    {
        private readonly List<object> values = new List<object>();
        internal dynamic Keep(object value) { if (value != null) values.Add(value); return value; }
        internal dynamic Item(object collection, int index) { return Keep(WordComCollection.Item(collection, index)); }
        public void Dispose()
        {
            for (int i = values.Count - 1; i >= 0; i--) WordEdit.Release(values[i]);
            values.Clear();
        }
    }

    internal static class TableFormatEngine
    {
        private const float Cm = 72f / 2.54f;
        private const int Auto = -16777216;
        private static int WordColor(int rgb)
        {
            return rgb < 0 ? Auto : ColorTranslator.ToWin32(TableTemplate.Rgb(rgb));
        }
        private static int Rgb(int word, int fallback)
        {
            return word < 0 || word == 9999999 ? fallback : ColorTranslator.FromWin32(word).ToArgb() & 0xFFFFFF;
        }

        // Physical row collections are inaccessible for vertically merged cells.
        // Inspect the parent table, including explicit repeated heading rows.
        internal static int DetectHeader(string xml)
        {
            var doc = new XmlDocument { XmlResolver = null };
            using (var text = new StringReader(xml))
            using (var reader = XmlReader.Create(text, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                doc.Load(reader);
            var ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            var rows = doc.SelectNodes("(//w:tbl)[1]/w:tr", ns);
            int count = 1;
            for (int i = 0; i < rows.Count; i++)
            {
                var row = rows[i];
                if (row.SelectSingleNode("w:trPr/w:tblHeader[not(@w:val='0' or @w:val='false' or @w:val='off')]", ns) != null)
                    count = Math.Max(count, i + 1);
                if (i >= count) break;
                if (row.SelectSingleNode("w:tc/w:tcPr/w:gridSpan[number(@w:val)>1]|w:tc/w:tcPr/w:hMerge", ns) != null ||
                    (i + 1 < rows.Count && rows[i+1].SelectSingleNode("w:tc/w:tcPr/w:vMerge[not(@w:val='restart')]", ns) != null))
                    count = Math.Min(rows.Count, i + 2);
            }
            return count;
        }

        private static int AutoHeader(dynamic range, dynamic rows)
        {
            try { return DetectHeader((string)range.WordOpenXML); }
            catch (Exception)
            {
                using (var refs = new OfficeObjects())
                {
                    int headings = 0;
                    try
                    {
                        int count = (int)rows.Count;
                        while (headings < count && (int)refs.Item(rows, headings + 1).HeadingFormat != 0) headings++;
                        if (headings == 0 && count > 1 &&
                            refs.Keep(refs.Item(rows, 1).Cells).Count < refs.Keep(refs.Item(rows, 2).Cells).Count) return 2;
                    }
                    catch (Exception) { /* Vertically merged tables may not expose Rows.Item. */ }
                    return Math.Max(1, headings);
                }
            }
        }

        private static void Edge(dynamic borders, int side, TableBorder edge)
        {
            using (var refs = new OfficeObjects())
            {
                dynamic border = refs.Item(borders, side);
                border.LineStyle = edge.Style;
                if (edge.Style == 0) return;
                border.LineWidth = edge.Width;
                border.Color = WordColor(edge.Color);
            }
        }

        private static void Paragraph(dynamic paragraph, TableTemplate t)
        {
            if (t.Lines)
            {
                paragraph.LineUnitBefore = t.Before;
                paragraph.LineUnitAfter = t.After;
            }
            else
            {
                paragraph.SpaceBefore = t.Before;
                paragraph.SpaceAfter = t.After;
            }
            paragraph.LineSpacingRule = t.LineRule;
            if (t.LineRule >= 3) paragraph.LineSpacing = t.Spacing * (t.LineRule == 5 ? 12 : 1);
        }

        private static string Text(dynamic range)
        {
            return ((string)range.Text ?? "").Trim(' ', '\t', '\r', '\n', '\a', '\u3000');
        }

        internal static void Format(object table, TableTemplate t, HashSet<string> warnings)
        {
            dynamic tbl = table;
            using (var refs = new OfficeObjects())
            {
                dynamic range = refs.Keep(tbl.Range), rows = refs.Keep(tbl.Rows), cells = refs.Keep(range.Cells);
                dynamic nested = refs.Keep(range.Tables);
                if ((int)nested.Count > 1) throw new InvalidOperationException("包含嵌套表格，已跳过以保护子表。");
                int n = (int)cells.Count, rowCount = (int)rows.Count;
                int head = Math.Min(rowCount, t.HeaderMode == 0 ? 1 : t.HeaderMode == 2 ? t.HeaderRows : AutoHeader(range, rows));
                var summaries = new Dictionary<int, int>();
                var indices = new HashSet<int>();
                // Read the labels before writing so a summary need not be in column one.
                for (int i = 1; i <= n; i++)
                using (var read = new OfficeObjects())
                {
                    dynamic cell = read.Item(cells, i);
                    int r = (int)cell.RowIndex;
                    string text = Text(read.Keep(cell.Range));
                    if (r <= head)
                    {
                        if (text == "序号" || text == "编号" || text == "序") indices.Add((int)cell.ColumnIndex);
                    }
                    else if (!summaries.ContainsKey(r))
                    {
                        int kind = t.Summary(text);
                        if (kind != 0) summaries.Add(r, kind);
                    }
                }

                tbl.TopPadding = t.Top * Cm;
                tbl.BottomPadding = t.Bottom * Cm;
                tbl.LeftPadding = t.Left * Cm;
                tbl.RightPadding = t.Right * Cm;
                dynamic font = refs.Keep(range.Font);
                font.NameFarEast = t.Chinese;
                font.NameAscii = t.Latin;
                font.NameOther = t.Latin;
                font.Size = t.Size;
                Paragraph(refs.Keep(range.ParagraphFormat), t);
                rows.AllowBreakAcrossPages = t.KeepRows ? 0 : -1;
                rows.HeightRule = t.MinHeight == 0 ? 0 : 1;
                if (t.MinHeight > 0) rows.Height = t.MinHeight * Cm;
                try
                {
                    rows.HeadingFormat = 0;
                    if (t.Repeat)
                        for (int i = 1; i <= head; i++) refs.Item(rows, i).HeadingFormat = -1;
                }
                catch (Exception)
                {
                    warnings.Add("部分表格含纵向合并或不支持设置重复标题行，请核对跨页表头。");
                }
                dynamic borders = refs.Keep(tbl.Borders);
                for (int k = 0; k < 6; k++)
                    if (k != 4 || rowCount > 1) Edge(borders, -k-1, t.Edges[k]);

                for (int i = 1; i <= n; i++)
                using (var jump = new OfficeObjects())
                {
                    dynamic cell = jump.Item(cells, i), part = jump.Keep(cell.Range);
                    int r = (int)cell.RowIndex, c = (int)cell.ColumnIndex, kind;
                    summaries.TryGetValue(r, out kind);
                    string text = Text(part);
                    bool header = r <= head, label = kind > 0 && t.Summary(text) > 0;
                    int align = t.Alignment(header, c == 1, label, TableTemplate.Numeric(text));
                    jump.Keep(part.ParagraphFormat).Alignment = !header && !label && t.CenterIndex && indices.Contains(c)
                        ? 1 : t.Horizontal[align];
                    cell.VerticalAlignment = t.Vertical[align];
                    dynamic style = jump.Keep(part.Font), fill = jump.Keep(cell.Shading);
                    style.Bold = t.Bold(header, kind, label) ? -1 : 0;
                    style.Underline = t.Underline(kind, label) == 2 ? 3 : t.Underline(kind, label);
                    style.Color = header ? WordColor(t.HeadInk) : Auto;
                    fill.Texture = 0;
                    fill.ForegroundPatternColor = Auto;
                    fill.BackgroundPatternColor = WordColor(header ? t.HeadFill : (r - head) % 2 == 0 ? t.Stripe : -1);
                    if (r != head && c != 1 && kind == 0) continue;
                    dynamic edges = jump.Keep(cell.Borders);
                    if (r == head && t.Edges[6].Style != 0) Edge(edges, -3, t.Edges[6]);
                    if (c == 1 && t.Edges[7].Style != 0) Edge(edges, -4, t.Edges[7]);
                    if (kind == 0) continue;
                    int start = kind == 1 ? 8 : 10;
                    if (t.Edges[start].Style != 0) Edge(edges, -1, t.Edges[start]);
                    if (t.Edges[start+1].Style != 0) Edge(edges, -3, t.Edges[start+1]);
                }
                tbl.AutoFitBehavior(t.WidthMode == 3 ? 1 : t.WidthMode);
                if (t.WidthMode == 3)
                {
                    tbl.AllowAutoFit = false;
                    dynamic columns = refs.Keep(tbl.Columns);
                    int count = (int)columns.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic column = refs.Item(columns, i);
                        if ((float)column.Width > t.MaxWidth * Cm) column.SetWidth(t.MaxWidth * Cm, 0);
                    }
                }
            }
        }


        private static void ReadEdge(dynamic borders, int side, TableBorder edge)
        {
            using (var refs = new OfficeObjects())
            {
                dynamic border = refs.Item(borders, side);
                int style = (int)border.LineStyle;
                edge.Style = TableBorder.Styles.Contains(style) ? style : 0;
                if (edge.Style == 0) return;
                int width = (int)border.LineWidth;
                if (TableBorder.Widths.Contains(width)) edge.Width = width;
                edge.Color = Rgb((int)border.Color, 0);
            }
        }

        // Sample a representative body run and a header run separately. Mixed or
        // unsupported Word properties leave the corresponding preset value intact.
        internal static TableTemplate Sample(object table)
        {
            var t = new TableTemplate { Name = "当前表格样式", HeaderMode = 2 };
            t.Preset(3);
            dynamic tbl = table;
            using (var refs = new OfficeObjects())
            {
                dynamic range = refs.Keep(tbl.Range), rows = refs.Keep(tbl.Rows), cells = refs.Keep(range.Cells);
                t.HeaderRows = Math.Min(50, AutoHeader(range, rows));
                t.Top = CmValue((float)tbl.TopPadding, t.Top, 5);
                t.Bottom = CmValue((float)tbl.BottomPadding, t.Bottom, 5);
                t.Left = CmValue((float)tbl.LeftPadding, t.Left, 5);
                t.Right = CmValue((float)tbl.RightPadding, t.Right, 5);
                t.WidthMode = !(bool)tbl.AllowAutoFit ? 0 : (int)tbl.PreferredWidthType == 2 ? 2 : 1;
                t.KeepRows = (int)rows.AllowBreakAcrossPages == 0;
                t.MinHeight = CmValue((float)rows.Height, t.MinHeight, 55);
                try { t.Repeat = (int)refs.Item(rows, 1).HeadingFormat != 0; }
                catch (Exception) { t.Repeat = false; }
                dynamic borders = refs.Keep(tbl.Borders);
                for (int j = 0; j < 6; j++) ReadEdge(borders, -j-1, t.Edges[j]);

                int count = (int)cells.Count;
                bool body = false;
                var seen = new HashSet<int>();
                var summaries = new Dictionary<int, int>();
                // A bounded sample avoids scanning thousands of rows on dialog open.
                for (int i = 1; i <= Math.Min(count, 120); i++)
                using (var read = new OfficeObjects())
                {
                    dynamic cell = read.Item(cells, i), part = read.Keep(cell.Range), font = read.Keep(part.Font);
                    dynamic paragraph = read.Keep(part.ParagraphFormat), edges = read.Keep(cell.Borders);
                    int r = (int)cell.RowIndex, c = (int)cell.ColumnIndex, kind;
                    string text = Text(part);
                    bool header = r <= t.HeaderRows, numeric = TableTemplate.Numeric(text);
                    int label = header ? 0 : t.Summary(text);
                    if (label != 0) summaries[r] = label;
                    summaries.TryGetValue(r, out kind);
                    int align = t.Alignment(header, c == 1, label > 0, numeric);
                    if (seen.Add(align))
                    {
                        int h = (int)paragraph.Alignment, v = (int)cell.VerticalAlignment;
                        if (h >= 0 && h <= 3) t.Horizontal[align] = h;
                        if (v == 0 || v == 1 || v == 3) t.Vertical[align] = v;
                    }
                    if (i == 1)
                    {
                        t.HeadInk = Rgb((int)font.Color, 0);
                        t.HeadFill = Rgb((int)read.Keep(cell.Shading).BackgroundPatternColor, -1);
                        t.BoldHead = (int)font.Bold == -1;
                    }
                    if (r == t.HeaderRows && c == 1) ReadEdge(edges, -3, t.Edges[6]);
                    if (r == t.HeaderRows + 1 && c == 1) ReadEdge(edges, -4, t.Edges[7]);
                    if (r == t.HeaderRows + 2 && c == 1 && kind == 0)
                        t.Stripe = Rgb((int)read.Keep(cell.Shading).BackgroundPatternColor, -1);
                    if (!body && (!header || i == count))
                    {
                        body = true;
                        string cn = (string)font.NameFarEast, en = (string)font.NameAscii;
                        if (TableTemplate.SafeText(cn, 64)) t.Chinese = cn;
                        if (TableTemplate.SafeText(en, 64)) t.Latin = en;
                        float size = (float)font.Size, before = (float)paragraph.SpaceBefore, after = (float)paragraph.SpaceAfter;
                        if (size >= 5 && size <= 96) t.Size = size;
                        if (before >= 0 && before <= 100) t.Before = before;
                        if (after >= 0 && after <= 100) t.After = after;
                        int rule = (int)paragraph.LineSpacingRule;
                        if (rule >= 0 && rule <= 5) t.LineRule = rule;
                        float spacing = (float)paragraph.LineSpacing / (t.LineRule == 5 ? 12 : 1);
                        if (spacing >= .1f && spacing <= 200) t.Spacing = spacing;
                    }
                    if (kind == 0) continue;
                    if (label > 0)
                    {
                        t.IncludeBold = (int)font.Bold == -1;
                        t.IncludeLine = (int)font.Underline > 0;
                    }
                    if (!numeric || !seen.Add(kind + 10)) continue;
                    int line = (int)font.Underline;
                    int underline = line == 3 ? 2 : line == 1 ? 1 : 0;
                    bool bold = (int)font.Bold == -1;
                    if (kind == 1) { t.TotalLine = underline; t.BoldTotal = bold; }
                    else { t.SubLine = underline; t.BoldSub = bold; }
                    int start = kind == 1 ? 8 : 10;
                    ReadEdge(edges, -1, t.Edges[start]);
                    ReadEdge(edges, -3, t.Edges[start+1]);
                }
            }
            t.Validate();
            return t;
        }

        private static float CmValue(float points, float fallback, float max)
        {
            float value = (float)Math.Round(points / Cm, 2);
            return value >= 0 && value <= max ? value : fallback;
        }
    }
}
