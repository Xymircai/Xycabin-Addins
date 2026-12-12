using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace Excel_Iterate
{
    // Keep task-specific enablement and click handlers in the owning window.
    internal static class ExcelTaskUi
    {
        internal static readonly Color Header = Color.FromArgb(18, 56, 123);
        internal static readonly Color Accent = Color.FromArgb(29, 88, 205);
        internal static readonly Color Ice = Color.FromArgb(216, 233, 255);
        internal static readonly Color Tint = Color.FromArgb(237, 244, 255);
        internal static readonly Color Muted = Color.FromArgb(63, 91, 139);

        internal static readonly Color Red = Color.FromArgb(196, 32, 55);
        internal static readonly Color Canvas = Color.FromArgb(243, 247, 255);

        internal static TableLayoutPanel SplitBar(Control left, Control right)
        {
            var bar = new TableLayoutPanel { Dock = DockStyle.Top, Margin = Padding.Empty,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 2, RowCount = 1 };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            // WinForms otherwise sizes the AutoSize column to a single wrapped button.
            if (right is FlowLayoutPanel) ((FlowLayoutPanel)right).WrapContents = false;
            if (left is FlowLayoutPanel) ((FlowLayoutPanel)left).WrapContents = false;
            left.Dock = right.Dock = DockStyle.None;
            left.Anchor = AnchorStyles.Left;
            right.Anchor = AnchorStyles.Right;
            bar.Controls.Add(left, 0, 0);
            bar.Controls.Add(right, 1, 0);
            return bar;
        }

        internal static TableLayoutPanel Heading(string title, Label note)
        {
            var caption = Ui.Label(title, 13f, true);
            caption.AutoSize = note.AutoSize = true;
            caption.ForeColor = Color.White;
            note.ForeColor = Ice;
            caption.UseMnemonic = note.UseMnemonic = false;
            var bar = SplitBar(caption, note);
            bar.BackColor = Header;
            bar.Padding = new Padding(15, 10, 15, 10);
            bar.Margin = new Padding(0, 0, 0, 8);
            return bar;
        }

        internal static void Emphasize(RoundedButton button, bool primary)
        {
            button.BaseColor = primary ? Accent : Color.White;
            button.HoverColor = primary ? Color.FromArgb(21, 73, 181) : Tint;
            button.DownColor = primary ? Header : Color.FromArgb(214, 230, 255);
            button.ForeColor = primary ? Color.White : Accent;
            button.BorderColor = primary ? Color.Empty : Color.FromArgb(179, 205, 247);
            button.Invalidate();
        }

        // Paint below the column headings. No synthetic rows enter the workbook plan.
        internal static void EmptyGrid(DataGridView grid, string instruction)
        {
            grid.AccessibleDescription = instruction;
            grid.Paint += delegate(object sender, PaintEventArgs e)
            {
                if (grid.RowCount != 0) return;
                int y = grid.ColumnHeadersVisible ? grid.ColumnHeadersHeight + 2 : 2;
                var area = new Rectangle(8, y, grid.ClientSize.Width - 16, grid.ClientSize.Height - y - 8);
                if (area.Width < 90 || area.Height < grid.Font.Height) return;
                var g = e.Graphics;
                int icon = Ui.Px(grid, 30);
                if (area.Height >= icon + grid.Font.Height * 3)
                {
                    var state = g.Save();
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TranslateTransform(grid.ClientSize.Width / 2f - icon / 2f,
                        area.Top + (area.Height - icon - grid.Font.Height - 10) / 2f);
                    g.ScaleTransform(icon / 30f, icon / 30f);
                    using (var pen = new Pen(Color.FromArgb(81, 132, 211), 1.5f))
                    using (var brush = new SolidBrush(Tint))
                    using (var paper = Ui.RoundRect(new RectangleF(2, 3, 26, 24), 4))
                    {
                        g.FillPath(brush, paper);
                        g.DrawPath(pen, paper);
                        g.DrawLine(pen, 2, 10, 28, 10);
                        g.DrawLine(pen, 10, 10, 10, 27);
                        g.DrawLine(pen, 2, 18, 28, 18);
                    }
                    g.Restore(state);
                    area.Y += icon + 10;
                    area.Height -= icon + 10;
                }
                TextRenderer.DrawText(g, instruction, grid.Font, area, Muted,
                    TextFormatFlags.NoPrefix | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                    TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
            };
        }
    }
}
