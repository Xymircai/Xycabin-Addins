using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace WordUpdater.Tools
{
    public static class TableFormatProbe
    {
        private static int checks;
        private static void Check(bool ok, string note)
        {
            if (!ok) throw new InvalidOperationException(note);
            checks++;
        }

        [STAThread]
        public static int Main(string[] args)
        {
            try
            {
                var lib = TableLibrary.Defaults();
                lib.Validate();
                Check(lib.Items.Count == 3 && lib.ActiveId == TableLibrary.Defaults().ActiveId, "preset keys");
                var item = lib.Active.Copy();
                item.Edges[0].Style = 7;
                Check(item.Id != lib.ActiveId && lib.Active.Edges[0].Style == 1, "deep copy");
                lib.Add(item);
                Check(lib.Items.Count == 4 && item.Name.EndsWith("(2)"), "name collision");
                var restored = TableJson.Decode<TableLibrary>(TableJson.Encode(lib));
                restored.Validate();
                Check(restored.Active.Id == item.Id && restored.Active.Edges[0].Style == 7, "JSON round trip");
                bool rejected = false;
                item.HeadInk = -1;
                try { lib.Validate(); }
                catch (InvalidDataException) { rejected = true; }
                Check(rejected, "invalid color");
                foreach (var s in new[] { "1,234.56", "(1,234.56)", "-88", "（8.2）", "+1", "5.10%", "1,234.56万", "—", "-" })
                    Check(TableTemplate.Numeric(s), "number "+s);
                foreach (var s in new[] { "", "项目", "ABC125", "1,23", "2026-12-29" })
                    Check(!TableTemplate.Numeric(s), "classification "+s);
                item = restored.Active;
                Check(item.Summary("收入合 计") == 1 && item.Summary("总计") == 1 && item.Summary("小计") == 2, "totals");
                item.Totals = "汇总、累计";
                Check(item.Summary("汇 总") == 1 && item.Summary("合计") == 0, "custom keywords");
                Check(item.Alignment(true, true, false, false) == 1, "header priority");
                item.ColumnFirst = true;
                Check(item.Alignment(true, true, false, false) == 0 && item.Alignment(false, false, false, true) == 3, "column priority");
                const string xml = "<w:tbl xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:tr><w:tc><w:tcPr>";
                const string end = "</w:tcPr></w:tc></w:tr><w:tr/><w:tr/></w:tbl>";
                Check(TableFormatEngine.DetectHeader(xml + end) == 1, "one row");
                Check(TableFormatEngine.DetectHeader(xml + "<w:gridSpan w:val='2'/>" + end) == 2, "merged row");
                Check(TableFormatEngine.DetectHeader(xml + end.Replace("<w:tr/><w:tr/>",
                    "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr></w:tc></w:tr><w:tr/>")) == 2, "vertical merge");
                Preview(restored);
                FormatAndSample();
                using (var form = new TableFormatForm(restored))
                {
                    Check(form.Controls.Find("templateList", true).OfType<ListBox>().Single().Items.Count == 4, "plan count");
                    Check(form.Controls.Find("module4", true).OfType<Button>().Count() == 1, "five modules");
                    Check(form.MinimizeBox && form.ShowInTaskbar && !form.TopMost, "window chrome");
                    var choices = DialogFormatting.Walk(form).OfType<ComboBox>()
                        .Where(c => c.DropDownStyle == ComboBoxStyle.DropDownList).ToList();
                    Check(choices.Count >= 40 && choices.All(c => c.SelectedIndex >= 0 &&
                        !string.IsNullOrEmpty(c.Text)), "all preset selectors initialized");
                    var width = choices.Single(c => c.Items.Contains("适应页面宽度"));
                    Check(width.SelectedIndex == restored.Active.WidthMode && width.Text == "适应页面宽度", "width choice");
                    width.SelectedIndex = 1;
                    Check(restored.Active.WidthMode == 1, "UI to model");
                    form.Controls.Find("templateList", true).OfType<ListBox>().Single().SelectedIndex = 0;
                    Check(width.SelectedIndex == 2 && width.Text == "适应页面宽度", "model to UI after switch");
                }
                Console.WriteLine("TableFormatProbe PASS (" + checks + " checks)");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("TableFormatProbe FAIL " + ex);
                return 1;
            }
        }

        // The production engine runs against the late-bound Word contract.
        // No document, host installation, user library or disk state is required.
        public sealed class Slots<T> where T : new()
        {
            private readonly T[] items;
            public Slots(int size) { items = Enumerable.Range(0, size).Select(i => new T()).ToArray(); }
            public int Count { get { return items.Length; } }
            public T this[int i] { get { return items[Math.Abs(i) - 1]; } }
            public int AllowBreakAcrossPages, HeadingFormat, HeightRule;
            public float Height;
        }
        public sealed class Style
        {
            public int Alignment, Bold, Underline, Color, LineStyle, LineWidth, HeadingFormat, Texture,
                ForegroundPatternColor, BackgroundPatternColor, LineSpacingRule;
            public float Size = 10.5f, LineSpacing = 18, SpaceBefore, SpaceAfter, LineUnitBefore, LineUnitAfter;
            public string NameFarEast = "宋体", NameAscii = "Arial", NameOther;
        }
        public sealed class Cell
        {
            public int RowIndex, ColumnIndex, VerticalAlignment;
            public Area Range = new Area();
            public Slots<Style> Borders = new Slots<Style>(4);
            public Style Shading = new Style();
        }
        public sealed class Area
        {
            public string Text, WordOpenXML = "<w:tbl xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:tr/></w:tbl>";
            public Slots<Cell> Cells;
            public Slots<Style> Tables = new Slots<Style>(1);
            public Style Font = new Style(), ParagraphFormat = new Style();
        }
        public sealed class Table
        {
            public Area Range = new Area { Cells = new Slots<Cell>(15) };
            public Slots<Style> Rows = new Slots<Style>(5), Borders = new Slots<Style>(6);
            public float TopPadding, LeftPadding, BottomPadding, RightPadding;
            public bool AllowAutoFit;
            public int PreferredWidthType;
            public void AutoFitBehavior(int mode) { PreferredWidthType = mode; AllowAutoFit = mode != 0; }
        }
        private static void FormatAndSample()
        {
            var texts = new[] { "序号", "项目", "本期金额", "01", "收入", "10,017.50", "02", "支出",
                "(600.00)", "", "小 计", "9,417.50", "", "合计", "9,417.50" };
            var table = new Table();
            var cells = table.Range.Cells;
            for (int i = 0; i < texts.Length; i++)
            {
                var cell = cells[i+1];
                cell.RowIndex = i / 3 + 1;
                cell.ColumnIndex = i % 3 + 1;
                cell.Range.Text = texts[i] + "\r\a";
            }
            var warnings = new HashSet<string>();
            var t = TableLibrary.Defaults().Items[1];
            t.Horizontal[0] = 2;
            t.Edges[8].Style = 7;
            t.Edges[8].Width = 8;
            TableFormatEngine.Format(table, t, warnings);
            Check(warnings.Count == 0 && table.Rows[1].HeadingFormat == -1 && table.Rows.AllowBreakAcrossPages == 0, "pagination");
            Check(Math.Abs(table.LeftPadding * 2.54 / 72 - t.Left) < .001 && table.PreferredWidthType == 2, "sizing");
            Check(cells[1].Range.Font.Bold == -1 && cells[4].Range.ParagraphFormat.Alignment == 1, "header and index");
            Check(cells[5].Range.ParagraphFormat.Alignment == 0 && cells[9].Range.ParagraphFormat.Alignment == 2, "text and number");
            Check(cells[12].Range.Font.Underline == 1 && cells[15].Range.Font.Underline == 3 &&
                cells[14].Range.Font.Underline == 0 && cells[14].Range.Font.Bold == -1, "summary rules");
            Check(cells[15].Borders[-1].LineStyle == 7 && cells[14].Borders[-1].LineWidth == 8, "special edges");
            Check(cells[6].Range.Text == "10,017.50\r\a" && cells[9].Range.Text == "(600.00)\r\a", "no content changes");
            var captured = TableFormatEngine.Sample(table);
            Check(captured.HeadFill == t.HeadFill && captured.Stripe == t.Stripe && captured.HeadInk == t.HeadInk, "sampled colors");
            Check(captured.Left == t.Left && captured.Repeat && captured.TotalLine == 2 && captured.Edges[8].Style == 7, "sampled style");
            table.Range.Tables = new Slots<Style>(2);
            t.Left = 4;
            bool stopped = false;
            try { TableFormatEngine.Format(table, t, warnings); }
            catch (InvalidOperationException) { stopped = true; }
            Check(stopped && table.LeftPadding < 10, "nested table protection");
        }

        private static void Preview(TableLibrary library)
        {
            foreach (int dpi in new[] { 96, 120, 144, 192 })
            using (var bitmap = new Bitmap(4 * dpi, 5 * dpi))
            {
                bitmap.SetResolution(dpi, dpi);
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    foreach (var t in library.Items)
                    {
                        graphics.Clear(Color.White);
                        TablePreview.Render(graphics, new Rectangle(Point.Empty, bitmap.Size), t);
                        int pixels = 0;
                        for (int x = 0; x < bitmap.Width; x += 4)
                            for (int y = 0; y < bitmap.Height; y += 2)
                                if (bitmap.GetPixel(x,y).ToArgb() != Color.White.ToArgb()) pixels++;
                        Check(pixels > 60, "preview " + t.Name + " " + dpi);
                    }
                }
            }
        }
    }
}
