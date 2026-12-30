using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

namespace WordUpdater
{
    // The preview draws sample values only. It shares the classification and
    // style rules with the Word renderer, but never creates or reads a document.
    internal sealed class TablePreview : Control
    {
        internal TableTemplate Template;
        internal TablePreview()
        {
            DoubleBuffered = true;
            ResizeRedraw = true;
            BackColor = Color.White;
            AccessibleName = "财务表示例";
        }

        private static Font Typeface(string face, float pt, bool bold)
        {
            var style = bold ? FontStyle.Bold : FontStyle.Regular;
            try { return new Font(face, pt, style, GraphicsUnit.Point); }
            catch (ArgumentException) { return Ui.MakeFont(pt, style, null); }
        }

        private static void Stroke(Graphics g, TableBorder edge, float x, float y, float endX, float endY, float dpi)
        {
            if (edge.Style == 0) return;
            float width = Math.Max(1, edge.Width * dpi / 6);
            using (var pen = new Pen(TableTemplate.Rgb(edge.Color), edge.Style == 7 ? Math.Max(1, width / 3) : width))
            {
                switch (edge.Style)
                {
                    case 2: pen.DashStyle = DashStyle.Dot; break;
                    case 3: case 4: pen.DashStyle = DashStyle.Dash; break;
                    case 5: pen.DashStyle = DashStyle.DashDot; break;
                    case 6: pen.DashStyle = DashStyle.DashDotDot; break;
                    case 7:
                        float offset = pen.Width + dpi;
                        g.DrawLine(pen, x == endX ? x - offset : x, y == endY ? y - offset : y,
                            x == endX ? x - offset : endX, y == endY ? y - offset : endY);
                        break;
                }
                g.DrawLine(pen, x, y, endX, endY);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (Template != null) Render(e.Graphics, ClientRectangle, Template);
        }

        internal static void Render(Graphics g, Rectangle area, TableTemplate t)
        {
            float dpi = g.DpiX / 96f;
            if (area.Width < 96*dpi || area.Height < 132*dpi) return;
            float px = g.DpiX / 72f, cm = g.DpiX / 2.54f;
            float width = area.Width - 24*dpi;
            float max = t.WidthMode == 3 ? t.MaxWidth * cm : width;
            width = Math.Min(width * (t.WidthMode == 1 ? .92f : 1), Math.Max(width * .65f, max * 4));
            float left = (area.Width - width) / 2;
            float[] x = { left, left + width*.15f, left + width*.43f, left + width*.72f, left + width };
            int headers = t.HeaderMode == 2 ? Math.Min(3, t.HeaderRows) : 1;
            string total = TableTemplate.Keywords(t.Totals).FirstOrDefault() ?? "合计";
            string sub = TableTemplate.Keywords(t.Subtotals).FirstOrDefault() ?? "小计";
            var sample = new[] {
                new[]{ "序号", "项目", "本期金额", "上期金额" },
                new[]{ "01", "主营收入", "36,000.00", "32,000.00" },
                new[]{ "02", "其他收入", "2,820.00", "1,620.00" },
                new[]{ "", sub, "38,820.00", "33,620.00" },
                new[]{ "03", "减免调整", "(120.00)", "—" },
                new[]{ "", total, "38,700.00", "33,620.00" },
                new[]{ "", "同比增长", "15.11%", "—" }
            };
            float unit = t.Lines ? t.Size * 1.2f : 1;
            float line = t.LineRule <= 2 ? t.Size * 1.2f * (1 + .5f * t.LineRule)
                : t.LineRule == 3 ? Math.Max(t.Size * 1.2f, t.Spacing)
                : t.LineRule == 5 ? t.Size * 1.2f * t.Spacing : t.Spacing;
            float height = Math.Max(t.MinHeight * cm, (t.Top + t.Bottom) * cm + ((t.Before + t.After) * unit + line) * px);
            int n = sample.Length;
            float row = Math.Min((area.Height - 114*dpi) / n, Math.Max(21*dpi, height * 1.35f));
            float y = Math.Min(85*dpi, (area.Height - row*n - 38*dpi) / 2);
            float fontSize = Math.Max(5, Math.Min(Math.Min(t.Size, 11.5f * width/(360*dpi)), row / (1.5f*px)));
            using (var title = Ui.MakeFont(12, FontStyle.Bold, null))
            using (var label = Ui.MakeFont(9, FontStyle.Regular, null))
            using (var cn = Typeface(t.Chinese, fontSize, false))
            using (var cnBold = Typeface(t.Chinese, fontSize, true))
            using (var en = Typeface(t.Latin, fontSize, false))
            using (var enBold = Typeface(t.Latin, fontSize, true))
            using (var ink = new SolidBrush(Ui.Ink))
            using (var muted = new SolidBrush(Ui.InkDim))
            using (var fmt = new StringFormat { FormatFlags = StringFormatFlags.NoWrap, Trimming = StringTrimming.EllipsisCharacter })
            {
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                g.DrawString("营业收入明细表", title, ink, new RectangleF(0, y - 44*dpi, area.Width, 34*dpi), fmt);
                int[] kinds = new int[n];
                for (int r = 0; r < n; r++)
                {
                    float top = y + row*r;
                    bool head = r < headers;
                    int kind = kinds[r] = head ? 0 : t.Summary(sample[r][1]);
                    int fill = head ? t.HeadFill : (r - headers) % 2 == 1 ? t.Stripe : -1;
                    if (fill >= 0)
                        using (var bg = new SolidBrush(TableTemplate.Rgb(fill))) g.FillRectangle(bg, left, top, width, row);
                    using (var foreground = new SolidBrush(head ? TableTemplate.Rgb(t.HeadInk) : Color.Black))
                    for (int c = 0; c < 4; c++)
                    {
                        string value = sample[r][c];
                        if (value.Length == 0) continue;
                        bool numeric = TableTemplate.Numeric(value), isLabel = kind > 0 && c == 1;
                        bool bold = t.Bold(head, kind, isLabel);
                        Font font = numeric ? (bold ? enBold : en) : (bold ? cnBold : cn);
                        int align = t.Alignment(head, c == 0, isLabel, numeric);
                        int h = !head && c == 0 && t.CenterIndex ? 1 : t.Horizontal[align];
                        float cellWidth = x[c+1] - x[c];
                        float padL = Math.Min(cellWidth*.13f, t.Left * cm), padR = Math.Min(cellWidth*.13f, t.Right * cm);
                        float padT = Math.Min(row*.3f, t.Top * cm + t.Before * unit * px);
                        float padB = Math.Min(row*.3f, t.Bottom * cm + t.After * unit * px);
                        var box = new RectangleF(x[c] + padL, top + padT, cellWidth - padL - padR, row - padT - padB);
                        fmt.Alignment = h == 1 ? StringAlignment.Center : h == 2 ? StringAlignment.Far : StringAlignment.Near;
                        fmt.LineAlignment = t.Vertical[align] == 1 ? StringAlignment.Center : t.Vertical[align] == 3 ? StringAlignment.Far : StringAlignment.Near;
                        g.DrawString(value, font, foreground, box, fmt);
                        int lines = t.Underline(kind, isLabel);
                        if (lines == 0) continue;
                        SizeF size = g.MeasureString(value, font);
                        float length = Math.Min(size.Width, box.Width);
                        float start = box.Left + (box.Width - length) * (h == 1 ? .5f : h == 2 ? 1 : 0);
                        float baseline = box.Top + size.Height + (box.Height - size.Height) *
                            (t.Vertical[align] == 1 ? .5f : t.Vertical[align] == 3 ? 1 : 0);
                        baseline = Math.Min(baseline, top + row - 4*dpi);
                        using (var pen = new Pen(foreground.Color, dpi))
                            for (int i = 0; i < lines; i++) g.DrawLine(pen, start, baseline+i*2*dpi, start+length, baseline+i*2*dpi);
                    }
                }
                g.SmoothingMode = SmoothingMode.AntiAlias;
                float bottom = y + n * row;
                for (int r = 0; r <= n; r++)
                {
                    int edge = r == 0 ? 0 : r == n ? 2 : 4;
                    if (r == headers && t.Edges[6].Style > 0) edge = 6;
                    if (r > 0 && kinds[r-1] > 0 && t.Edges[7 + 2*kinds[r-1]].Style > 0) edge = 7 + 2*kinds[r-1];
                    if (r < n && kinds[r] > 0 && t.Edges[6 + 2*kinds[r]].Style > 0) edge = 6 + 2*kinds[r];
                    Stroke(g, t.Edges[edge], left, y + r*row, left+width, y + r*row, dpi);
                }
                for (int c = 0; c <= 4; c++)
                {
                    int edge = c == 0 ? 1 : c == 4 ? 3 : c == 1 && t.Edges[7].Style > 0 ? 7 : 5;
                    Stroke(g, t.Edges[edge], x[c], y, x[c], bottom, dpi);
                }
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                g.DrawString(t.Name + "  ·  " + t.Size + " 磅", label, muted,
                    new RectangleF(0, bottom + 9*dpi, area.Width, 25*dpi), fmt);
            }
        }
    }
}
