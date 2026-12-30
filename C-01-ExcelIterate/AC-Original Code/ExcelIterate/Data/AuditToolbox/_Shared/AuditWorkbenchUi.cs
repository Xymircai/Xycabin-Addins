using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace Excel_Iterate
{
    // =====================================================================
    // 审计工具箱统一工作台视觉组件库（C# 5 兼容）
    // 覆盖：表头匹配合并、往来抵消、收入成本抵消、批量复制数据、批量生成过程表全系窗口
    // =====================================================================

    internal sealed class AuditWorkbenchBanner : AppleSurface
    {
        private readonly string glyphKind;
        private readonly Label titleLabel;
        private readonly Label subtitleLabel;
        private readonly TableLayoutPanel textStack;
        internal readonly AppleStepPills Steps;
        internal readonly AppleStatusBadge Status;
        private readonly TableLayoutPanel rightCluster;
        private Control accessoryControl;

        internal AuditWorkbenchBanner(string title, string subtitle, string iconGlyph, params string[] stepLabels)
        {
            glyphKind = iconGlyph ?? "workflow";
            CornerRadius = 10;
            BackColor = ApplePalette.Header;
            SurfaceBorder = Color.FromArgb(46, 94, 182);
            Margin = new Padding(0, 0, 0, 8);
            Dock = DockStyle.Top;

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.Transparent,
                Margin = Padding.Empty
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            textStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = ApplePalette.Header,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = Padding.Empty
            };
            textStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            textStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            textStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            titleLabel = new Label
            {
                Text = title ?? "",
                Font = Ui.MakeFont(13f, FontStyle.Bold, null),
                ForeColor = Color.White,
                AutoSize = true,
                Dock = DockStyle.Top,
                AutoEllipsis = true,
                UseMnemonic = false,
                BackColor = ApplePalette.Header,
                Margin = new Padding(0, 0, 0, 3)
            };
            subtitleLabel = new Label
            {
                Text = subtitle ?? "",
                Font = Ui.MakeFont(9f, FontStyle.Regular, null),
                ForeColor = Color.FromArgb(210, 230, 255),
                AutoSize = true,
                Dock = DockStyle.Top,
                AutoEllipsis = true,
                UseMnemonic = false,
                BackColor = ApplePalette.Header,
                Margin = Padding.Empty
            };
            textStack.Controls.Add(titleLabel, 0, 0);
            textStack.Controls.Add(subtitleLabel, 0, 1);

            rightCluster = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 1,
                Anchor = AnchorStyles.Right,
                BackColor = ApplePalette.Header,
                Margin = Padding.Empty
            };
            rightCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rightCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rightCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rightCluster.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            Steps = new AppleStepPills(stepLabels);
            Steps.Anchor = AnchorStyles.Right;
            Steps.BackColor = ApplePalette.Header;
            Status = new AppleStatusBadge();
            Status.Anchor = AnchorStyles.Right;
            Status.BackColor = ApplePalette.Header;
            if (stepLabels != null && stepLabels.Length > 0) rightCluster.Controls.Add(Steps, 0, 0);
            rightCluster.Controls.Add(Status, 1, 0);

            grid.BackColor = ApplePalette.Header;
            grid.Controls.Add(textStack, 0, 0);
            grid.Controls.Add(rightCluster, 1, 0);
            Controls.Add(grid);

            ApplyBannerMetrics();
            titleLabel.FontChanged += delegate { ApplyBannerMetrics(); };
            subtitleLabel.FontChanged += delegate { ApplyBannerMetrics(); };
            Status.SizeChanged += delegate { UpdateStepVisibility(); };
            HandleCreated += delegate { ApplyBannerMetrics(); };
            SizeChanged += delegate { UpdateStepVisibility(); };
        }

        internal string TitleText
        {
            get { return titleLabel.Text; }
            set { titleLabel.Text = value ?? ""; }
        }

        internal string SubtitleText
        {
            get { return subtitleLabel.Text; }
            set { subtitleLabel.Text = value ?? ""; }
        }

        internal void AttachAccessory(Control accessory)
        {
            if (accessory == null) return;
            accessoryControl = accessory;
            accessory.Anchor = AnchorStyles.Right;
            if (accessory is RoundedButton) BatchFormStyle.Secondary((RoundedButton)accessory);
            if (accessory is RoundedButton && !(accessory is ApplePresetButton))
            {
                RoundedButton rb = (RoundedButton)accessory;
                float s = ApplePalette.DeviceScale(this);
                rb.Size = new Size((int)Math.Round(42 * s), (int)Math.Round(28 * s));
                rb.MinimumSize = rb.Size;
                rb.Radius = rb.Height / 2;
            }
            rightCluster.Controls.Add(accessory, 2, 0);
            ApplyBannerMetrics();
            PerformLayout();
        }

        private void ApplyBannerMetrics()
        {
            float s = ApplePalette.DeviceScale(this);
            Padding = new Padding((int)Math.Round(66 * s), (int)Math.Round(7 * s), (int)Math.Round(16 * s), (int)Math.Round(7 * s));
            Steps.Margin = new Padding((int)Math.Round(6 * s), 0, (int)Math.Round(8 * s), 0);
            Status.Margin = new Padding(0, 0, accessoryControl != null ? (int)Math.Round(8 * s) : (int)Math.Round(2 * s), 0);
            ApplePresetButton presetBtn = accessoryControl as ApplePresetButton;
            if (presetBtn != null) presetBtn.MeasureSelf();
            if (accessoryControl != null) accessoryControl.Margin = new Padding(0, 0, (int)Math.Round(2 * s), 0);
            int textH = titleLabel.PreferredHeight + subtitleLabel.PreferredHeight + (int)Math.Round(16 * s);
            int rightH = Math.Max(Status.Height, accessoryControl != null ? accessoryControl.Height : 0) + (int)Math.Round(16 * s);
            int minH = Math.Max((int)Math.Round(62 * s), Math.Max(textH + (int)(4 * s), rightH));
            if (Height != minH) Height = minH;
            UpdateStepVisibility();
        }

        private void UpdateStepVisibility()
        {
            if (Steps != null && Steps.StepsCount > 0 && ClientSize.Width > 0)
            {
                float s = ApplePalette.DeviceScale(this);
                int neededWithoutSteps = Status.Width + (accessoryControl != null ? accessoryControl.Width + (int)Math.Round(12 * s) : 0) + (int)Math.Round(335 * s);
                Steps.Visible = ClientSize.Width >= neededWithoutSteps + Steps.Width;
            }
            int textAvail = Math.Max(80, ClientSize.Width - Padding.Horizontal - rightCluster.PreferredSize.Width - 12);
            titleLabel.MaximumSize = new Size(textAvail, titleLabel.PreferredHeight + 4);
            subtitleLabel.MaximumSize = new Size(textAvail, subtitleLabel.PreferredHeight + 4);
        }

        private Color TileColor()
        {
            if (glyphKind == "merge") return Color.FromArgb(63, 108, 218);
            if (glyphKind == "receivable") return Color.FromArgb(24, 118, 210);
            if (glyphKind == "revenuecost") return Color.FromArgb(14, 134, 178);
            if (glyphKind == "migration") return Color.FromArgb(42, 112, 214);
            return Color.FromArgb(0, 132, 110);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            float box = 38f * scale;
            float bx = 15f * scale;
            float by = (Height - box) / 2f;
            RectangleF iconRect = new RectangleF(bx, by, box, box);
            Color baseTile = TileColor();
            Color topTile = ApplePalette.Lerp(baseTile, Color.White, 0.18f);
            using (GraphicsPath badgePath = Ui.RoundRect(iconRect, 9f * scale))
            using (LinearGradientBrush tile = new LinearGradientBrush(
                new RectangleF(iconRect.X, iconRect.Y - 1f, iconRect.Width, iconRect.Height + 2f),
                topTile, baseTile, LinearGradientMode.Vertical))
            using (Pen rim = new Pen(Color.FromArgb(90, 255, 255, 255), 1f))
            {
                g.FillPath(tile, badgePath);
                g.DrawPath(rim, badgePath);
            }
            DrawGlyph(g, iconRect, scale * 1.22f);
        }

        private void DrawGlyph(Graphics g, RectangleF r, float s)
        {
            using (Pen pen = new Pen(Color.White, Math.Max(1.45f, 1.55f * s)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                float cx = r.X + r.Width / 2f;
                float cy = r.Y + r.Height / 2f;
                if (glyphKind == "merge")
                {
                    g.DrawRectangle(pen, cx - 7.5f * s, cy - 6.5f * s, 5.5f * s, 4.5f * s);
                    g.DrawRectangle(pen, cx + 2f * s, cy - 6.5f * s, 5.5f * s, 4.5f * s);
                    g.DrawLine(pen, cx - 4.7f * s, cy - 2f * s, cx, cy + 1.5f * s);
                    g.DrawLine(pen, cx + 4.7f * s, cy - 2f * s, cx, cy + 1.5f * s);
                    g.DrawRectangle(pen, cx - 6f * s, cy + 1.8f * s, 12f * s, 5.2f * s);
                    g.DrawLine(pen, cx - 2f * s, cy + 1.8f * s, cx - 2f * s, cy + 7f * s);
                    g.DrawLine(pen, cx + 2f * s, cy + 1.8f * s, cx + 2f * s, cy + 7f * s);
                }
                else if (glyphKind == "receivable")
                {
                    g.DrawLine(pen, cx - 6.5f * s, cy - 3.2f * s, cx + 6.5f * s, cy - 3.2f * s);
                    g.DrawLines(pen, new PointF[] { new PointF(cx + 3.2f * s, cy - 6.2f * s), new PointF(cx + 6.8f * s, cy - 3.2f * s), new PointF(cx + 3.2f * s, cy - 0.2f * s) });
                    g.DrawLine(pen, cx + 6.5f * s, cy + 3.2f * s, cx - 6.5f * s, cy + 3.2f * s);
                    g.DrawLines(pen, new PointF[] { new PointF(cx - 3.2f * s, cy + 0.2f * s), new PointF(cx - 6.8f * s, cy + 3.2f * s), new PointF(cx - 3.2f * s, cy + 6.2f * s) });
                }
                else if (glyphKind == "revenuecost")
                {
                    g.DrawRectangle(pen, cx - 7f * s, cy - 5.5f * s, 4.2f * s, 11.5f * s);
                    g.DrawRectangle(pen, cx - 1.5f * s, cy - 2f * s, 4.2f * s, 8f * s);
                    g.DrawLine(pen, cx + 4.5f * s, cy - 4.5f * s, cx + 7.5f * s, cy - 4.5f * s);
                    g.DrawLine(pen, cx + 6f * s, cy - 6f * s, cx + 6f * s, cy + 5.5f * s);
                    g.DrawLines(pen, new PointF[] { new PointF(cx + 4.2f * s, cy + 3.5f * s), new PointF(cx + 6f * s, cy + 5.8f * s), new PointF(cx + 7.8f * s, cy + 3.5f * s) });
                }
                else if (glyphKind == "migration")
                {
                    RectangleF leftCard = new RectangleF(cx - 7.8f * s, cy - 5.5f * s, 6.2f * s, 9f * s);
                    RectangleF rightCard = new RectangleF(cx + 1.6f * s, cy - 3.5f * s, 6.2f * s, 9f * s);
                    using (GraphicsPath lp = Ui.RoundRect(leftCard, 1.6f * s)) g.DrawPath(pen, lp);
                    using (GraphicsPath rp = Ui.RoundRect(rightCard, 1.6f * s)) g.DrawPath(pen, rp);
                    g.DrawLine(pen, cx - 1.2f * s, cy, cx + 1.2f * s, cy);
                }
                else if (glyphKind == "template")
                {
                    RectangleF doc = new RectangleF(cx - 5.5f * s, cy - 7f * s, 11f * s, 14f * s);
                    using (GraphicsPath dp = Ui.RoundRect(doc, 2f * s)) g.DrawPath(pen, dp);
                    g.DrawLine(pen, doc.X + 2.5f * s, cy - 2f * s, doc.Right - 2.5f * s, cy - 2f * s);
                    g.DrawLine(pen, doc.X + 2.5f * s, cy + 1.5f * s, doc.Right - 2.5f * s, cy + 1.5f * s);
                    g.DrawLine(pen, doc.X + 2.5f * s, cy + 5f * s, cx + 1f * s, cy + 5f * s);
                }
                else if (glyphKind == "consolidated")
                {
                    g.DrawRectangle(pen, cx - 3f * s, cy - 7.5f * s, 6f * s, 4.5f * s);
                    g.DrawLine(pen, cx, cy - 3f * s, cx, cy + 0.5f * s);
                    g.DrawLine(pen, cx - 5.5f * s, cy + 0.5f * s, cx + 5.5f * s, cy + 0.5f * s);
                    g.DrawRectangle(pen, cx - 8f * s, cy + 2.5f * s, 5f * s, 4.5f * s);
                    g.DrawRectangle(pen, cx + 3f * s, cy + 2.5f * s, 5f * s, 4.5f * s);
                }
                else if (glyphKind == "summary")
                {
                    g.DrawArc(pen, cx - 7.5f * s, cy - 4f * s, 8f * s, 8f * s, 90f, 180f);
                    g.DrawArc(pen, cx - 0.5f * s, cy - 4f * s, 8f * s, 8f * s, 270f, 180f);
                    g.DrawLine(pen, cx - 3.5f * s, cy, cx + 3.5f * s, cy);
                }
                else if (glyphKind == "notes")
                {
                    RectangleF grid = new RectangleF(cx - 6.5f * s, cy - 6.5f * s, 13f * s, 13f * s);
                    using (GraphicsPath gp = Ui.RoundRect(grid, 2.2f * s)) g.DrawPath(pen, gp);
                    g.DrawLine(pen, grid.X, cy - 1.5f * s, grid.Right, cy - 1.5f * s);
                    g.DrawLine(pen, cx - 1.5f * s, grid.Y, cx - 1.5f * s, grid.Bottom);
                }
                else
                {
                    PointF[] top = new PointF[] { new PointF(cx, cy - 7f * s), new PointF(cx + 7f * s, cy - 3.2f * s), new PointF(cx, cy + 0.6f * s), new PointF(cx - 7f * s, cy - 3.2f * s) };
                    g.DrawPolygon(pen, top);
                    g.DrawLines(pen, new PointF[] { new PointF(cx - 7f * s, cy + 0.6f * s), new PointF(cx, cy + 4.2f * s), new PointF(cx + 7f * s, cy + 0.6f * s) });
                    g.DrawLines(pen, new PointF[] { new PointF(cx - 7f * s, cy + 3.8f * s), new PointF(cx, cy + 7.4f * s), new PointF(cx + 7f * s, cy + 3.8f * s) });
                }
            }
        }
    }

    internal sealed class AuditWorkbenchTabs : Control
    {
        private readonly List<string> titles = new List<string>();
        private readonly List<int> counts = new List<int>();
        private readonly List<Control> boundPages = new List<Control>();
        private Font regularFont = Ui.MakeFont(9.6f, FontStyle.Regular, null);
        private Font boldFont = Ui.MakeFont(9.6f, FontStyle.Bold, null);
        private Font badgeFont = Ui.MakeFont(8.4f, FontStyle.Bold, null);
        private int selectedIndex;
        private int hoverIndex = -1;
        private string summaryText = "";
        private Color summaryInk = ApplePalette.InkSecondary;

        internal event Action SelectedIndexChanged;

        internal AuditWorkbenchTabs(string accessibleName = "工作台视图")
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = ApplePalette.Canvas;
            Dock = DockStyle.Top;
            Height = 40;
            Margin = new Padding(0, 0, 0, 6);
            AccessibleRole = AccessibleRole.PageTabList;
            AccessibleName = accessibleName;
            TabStop = true;
        }

        internal int TabCount { get { return titles.Count; } }

        internal int SelectedIndex
        {
            get { return selectedIndex; }
            set
            {
                if (titles.Count == 0) return;
                int clamped = Math.Max(0, Math.Min(titles.Count - 1, value));
                bool changed = clamped != selectedIndex;
                selectedIndex = clamped;
                SyncBoundPages();
                Invalidate();
                if (changed && SelectedIndexChanged != null) SelectedIndexChanged();
            }
        }

        internal int AddTab(string title, Control page = null)
        {
            titles.Add(title ?? "");
            counts.Add(-1);
            boundPages.Add(page);
            SyncBoundPages();
            Invalidate();
            return titles.Count - 1;
        }

        internal void SetBadge(int index, int count)
        {
            if (index < 0 || index >= counts.Count) return;
            if (counts[index] == count) return;
            counts[index] = count;
            Invalidate();
        }

        internal void SetSummary(string text, Color? color = null)
        {
            string safe = text ?? "";
            Color targetColor = color ?? ApplePalette.InkSecondary;
            if (summaryText == safe && summaryInk == targetColor) return;
            summaryText = safe;
            summaryInk = targetColor;
            Invalidate();
        }

        internal static Panel CreatePageHost(out Panel host, params Control[] pages)
        {
            host = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = Padding.Empty,
                Padding = Padding.Empty,
                BackColor = ApplePalette.Canvas
            };
            if (pages != null)
            {
                for (int i = pages.Length - 1; i >= 0; i--)
                {
                    if (pages[i] == null) continue;
                    pages[i].Size = new Size(1120, 460);
                    pages[i].Dock = DockStyle.Fill;
                    host.Controls.Add(pages[i]);
                }
            }
            return host;
        }

        private void SyncBoundPages()
        {
            for (int i = 0; i < boundPages.Count; i++)
            {
                Control page = boundPages[i];
                if (page == null) continue;
                bool show = i == selectedIndex;
                if (page.Visible != show) page.Visible = show;
                if (show) page.BringToFront();
            }
        }

        private int Px(int logical, Graphics g)
        {
            return (int)Math.Round(logical * (g != null ? g.DpiX / 96f : ApplePalette.DeviceScale(this)));
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            using (Graphics g = CreateGraphics())
                Height = Math.Max(Px(38, g), boldFont.Height + Px(18, g));
            SyncBoundPages();
        }

        private List<Rectangle> ComputeTabs(Graphics g, out Rectangle trackRect)
        {
            List<Rectangle> rects = new List<Rectangle>();
            int pad = Px(4, g);
            int x = pad;
            int itemH = Math.Max(18, Height - pad * 2);
            for (int i = 0; i < titles.Count; i++)
            {
                int textW = TextRenderer.MeasureText(g, titles[i], boldFont, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Width;
                int w = textW + Px(26, g);
                if (counts[i] >= 0)
                {
                    string cText = counts[i].ToString(CultureInfo.InvariantCulture);
                    int bw = TextRenderer.MeasureText(g, cText, badgeFont, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width + Px(12, g);
                    w += Math.Max(bw, badgeFont.Height + Px(4, g)) + Px(6, g);
                }
                rects.Add(new Rectangle(x, pad, w, itemH));
                x += w + Px(4, g);
            }
            int trackW = Math.Max(Px(80, g), x);
            trackRect = new Rectangle(0, 0, Math.Min(Width - 1, trackW), Math.Max(10, Height - 1));
            return rects;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color outer = Parent != null ? Parent.BackColor : ApplePalette.Canvas;
            g.Clear(outer);
            if (titles.Count == 0) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Rectangle trackRect;
            List<Rectangle> tabs = ComputeTabs(g, out trackRect);
            using (GraphicsPath trackPath = Ui.RoundRect(new RectangleF(trackRect.X + 0.5f, trackRect.Y + 0.5f, trackRect.Width - 1f, trackRect.Height - 1f), Px(9, g)))
            using (SolidBrush trackFill = new SolidBrush(Color.FromArgb(229, 238, 253)))
            using (Pen trackPen = new Pen(Color.FromArgb(197, 215, 244), 1f))
            {
                g.FillPath(trackFill, trackPath);
                g.DrawPath(trackPen, trackPath);
            }

            for (int i = 0; i < tabs.Count; i++)
            {
                Rectangle tab = tabs[i];
                bool active = i == selectedIndex;
                bool hot = i == hoverIndex && !active;

                if (active || hot)
                {
                    RectangleF pillRect = new RectangleF(tab.X, tab.Y, tab.Width, tab.Height);
                    using (GraphicsPath pillPath = Ui.RoundRect(pillRect, Px(7, g)))
                    {
                        if (active)
                        {
                            using (SolidBrush pillFill = new SolidBrush(ApplePalette.Header))
                                g.FillPath(pillFill, pillPath);
                        }
                        else
                        {
                            using (SolidBrush hoverFill = new SolidBrush(Color.FromArgb(244, 248, 255)))
                            using (Pen hoverPen = new Pen(Color.FromArgb(204, 221, 248), 1f))
                            {
                                g.FillPath(hoverFill, pillPath);
                                g.DrawPath(hoverPen, pillPath);
                            }
                        }
                    }
                }

                Font labelFont = active ? boldFont : regularFont;
                Color labelInk = active ? Color.White : (hot ? ApplePalette.Accent : ApplePalette.Ink);
                int textW = TextRenderer.MeasureText(g, titles[i], boldFont, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Width;
                int textX = tab.Left + Px(13, g);
                Rectangle textRect = new Rectangle(textX, tab.Top, textW + Px(4, g), tab.Height);
                TextRenderer.DrawText(g, titles[i], labelFont, textRect, labelInk,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);

                if (counts[i] >= 0)
                {
                    string countStr = counts[i].ToString(CultureInfo.InvariantCulture);
                    int cw = TextRenderer.MeasureText(g, countStr, badgeFont, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width + Px(11, g);
                    int ch = badgeFont.Height + Px(3, g);
                    int bw = Math.Max(cw, ch);
                    Rectangle badgeRect = new Rectangle(textX + textW + Px(6, g), tab.Top + (tab.Height - ch) / 2, bw, ch);
                    using (GraphicsPath badgePath = Ui.RoundRect(badgeRect, ch / 2f))
                    using (SolidBrush badgeFill = new SolidBrush(active ? Color.White : Color.FromArgb(211, 226, 251)))
                        g.FillPath(badgeFill, badgePath);
                    TextRenderer.DrawText(g, countStr, badgeFont, badgeRect, active ? Ui.Blue : ApplePalette.Ink,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
                }

                if (active && Focused && ShowFocusCues)
                    ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(tab, -3, -3), Color.White, ApplePalette.Header);
            }

            if (!string.IsNullOrEmpty(summaryText))
            {
                int summaryLeft = trackRect.Right + Px(12, g);
                int avail = Width - summaryLeft - Px(4, g);
                if (avail >= Px(100, g))
                {
                    Rectangle sumRect = new Rectangle(summaryLeft, 0, avail, Height);
                    TextRenderer.DrawText(g, summaryText, regularFont, sumRect, summaryInk,
                        TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
            }
        }

        protected override bool IsInputKey(Keys keyData)
        {
            Keys key = keyData & Keys.KeyCode;
            return key == Keys.Left || key == Keys.Right || key == Keys.Home || key == Keys.End || base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.Modifiers != Keys.None || titles.Count == 0) return;
            if (e.KeyCode == Keys.Left) SelectedIndex = Math.Max(0, selectedIndex - 1);
            else if (e.KeyCode == Keys.Right) SelectedIndex = Math.Min(titles.Count - 1, selectedIndex + 1);
            else if (e.KeyCode == Keys.Home) SelectedIndex = 0;
            else if (e.KeyCode == Keys.End) SelectedIndex = titles.Count - 1;
            else return;
            e.Handled = true;
        }

        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hit = -1;
            using (Graphics g = CreateGraphics())
            {
                Rectangle track;
                List<Rectangle> tabs = ComputeTabs(g, out track);
                for (int i = 0; i < tabs.Count; i++)
                    if (tabs[i].Contains(e.Location)) { hit = i; break; }
            }
            Cursor = hit >= 0 ? Cursors.Hand : Cursors.Default;
            if (hit != hoverIndex) { hoverIndex = hit; Invalidate(); }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (hoverIndex != -1) { hoverIndex = -1; Invalidate(); }
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left) return;
            Focus();
            using (Graphics g = CreateGraphics())
            {
                Rectangle track;
                List<Rectangle> tabs = ComputeTabs(g, out track);
                for (int i = 0; i < tabs.Count; i++)
                {
                    if (tabs[i].Contains(e.Location))
                    {
                        SelectedIndex = i;
                        break;
                    }
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                regularFont.Dispose();
                boldFont.Dispose();
                badgeFont.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    internal static class AuditWorkbenchCards
    {
        internal static AppleSurface SectionCard(string title, Control body, Color? markColor, params Control[] headerActions)
        {
            AppleSurface card = new AppleSurface
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 8, 12, 8),
                Margin = Padding.Empty
            };
            TableLayoutPanel stack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Color.White,
                Margin = Padding.Empty
            };
            stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            stack.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            Label caption = Ui.Label(title ?? "", 9.8f, true);
            caption.AutoSize = true;
            caption.Dock = DockStyle.None;
            caption.Anchor = AnchorStyles.Left;
            Ui.SectionMark(caption, markColor ?? Ui.Blue);

            Control headerControl;
            if (headerActions != null && headerActions.Length > 0)
            {
                FlowLayoutPanel tools = Ui.ActionBar();
                tools.BackColor = Color.White;
                tools.Padding = Padding.Empty;
                tools.WrapContents = false;
                for (int i = 0; i < headerActions.Length; i++)
                {
                    if (headerActions[i] == null) continue;
                    headerActions[i].Margin = new Padding(6, 0, 0, 0);
                    tools.Controls.Add(headerActions[i]);
                }
                TableLayoutPanel bar = ExcelTaskUi.SplitBar(caption, tools);
                bar.BackColor = Color.White;
                bar.Margin = new Padding(0, 0, 0, 6);
                headerControl = bar;
            }
            else
            {
                caption.Margin = new Padding(0, 2, 0, 6);
                headerControl = caption;
            }

            body.Dock = DockStyle.Fill;
            body.Margin = Padding.Empty;
            stack.Controls.Add(headerControl, 0, 0);
            stack.Controls.Add(body, 0, 1);
            card.Controls.Add(stack);
            return card;
        }
    }

    internal static class AuditGridHelper
    {
        internal static void StyleGrid(DataGridView grid, string emptyInstruction, params string[] statusColumns)
        {
            if (grid == null) return;
            Ui.StyleGrid(grid);
            AppleGridEnhancer.Attach(grid, statusColumns);
            if (!string.IsNullOrEmpty(emptyInstruction))
                ExcelTaskUi.EmptyGrid(grid, emptyInstruction);
            grid.EditingControlShowing += delegate(object sender, DataGridViewEditingControlShowingEventArgs e)
            {
                TextBox box = e.Control as TextBox;
                if (box == null || grid.CurrentCell == null) return;
                DataGridViewContentAlignment align = grid.CurrentCell.InheritedStyle.Alignment;
                if (align == DataGridViewContentAlignment.MiddleRight || align == DataGridViewContentAlignment.TopRight || align == DataGridViewContentAlignment.BottomRight)
                    box.TextAlign = HorizontalAlignment.Right;
                else if (align == DataGridViewContentAlignment.MiddleLeft || align == DataGridViewContentAlignment.TopLeft || align == DataGridViewContentAlignment.BottomLeft)
                    box.TextAlign = HorizontalAlignment.Left;
                else
                    box.TextAlign = HorizontalAlignment.Center;
            };
        }

        internal static void CenterNonMoneyColumns(DataGridView grid)
        {
            if (grid == null) return;
            foreach (DataGridViewColumn col in grid.Columns)
            {
                if (col.DefaultCellStyle.Alignment == DataGridViewContentAlignment.MiddleRight) continue;
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            }
        }
    }
}
