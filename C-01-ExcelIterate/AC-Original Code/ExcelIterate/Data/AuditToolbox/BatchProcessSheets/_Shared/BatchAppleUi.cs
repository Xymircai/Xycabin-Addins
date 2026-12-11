using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.CompilerServices;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal enum AppleTone
    {
        Neutral = 0,
        Active = 1,
        Ready = 2,
        Warning = 3,
        Danger = 4
    }

    internal static class ApplePalette
    {
        internal static readonly Color Canvas = Color.FromArgb(245, 245, 247);
        internal static readonly Color Card = Color.White;
        internal static readonly Color SubtleFill = Color.FromArgb(248, 248, 250);
        internal static readonly Color Hairline = Color.FromArgb(229, 229, 234);
        internal static readonly Color HairlineStrong = Color.FromArgb(210, 210, 215);
        internal static readonly Color RowDivider = Color.FromArgb(240, 240, 245);
        internal static readonly Color FocusRing = Color.FromArgb(134, 183, 254);

        internal static readonly Color Accent = Color.FromArgb(0, 113, 227);
        internal static readonly Color AccentHover = Color.FromArgb(0, 122, 245);
        internal static readonly Color AccentDown = Color.FromArgb(0, 93, 190);

        internal static readonly Color TintBack = Color.FromArgb(235, 243, 254);
        internal static readonly Color TintHover = Color.FromArgb(220, 235, 254);
        internal static readonly Color TintDown = Color.FromArgb(199, 222, 252);
        internal static readonly Color TintBorder = Color.FromArgb(202, 223, 250);
        internal static readonly Color TintInk = Color.FromArgb(0, 102, 204);

        internal static readonly Color SecondaryBack = Color.White;
        internal static readonly Color SecondaryHover = Color.FromArgb(245, 246, 250);
        internal static readonly Color SecondaryDown = Color.FromArgb(235, 237, 242);
        internal static readonly Color SecondaryBorder = Color.FromArgb(212, 212, 218);

        internal static readonly Color Ink = Color.FromArgb(29, 29, 31);
        internal static readonly Color InkSecondary = Color.FromArgb(110, 110, 115);
        internal static readonly Color InkTertiary = Color.FromArgb(134, 134, 139);

        internal static readonly Color SwitchOff = Color.FromArgb(226, 226, 232);
        internal static readonly Color SwitchOffHover = Color.FromArgb(212, 212, 220);
        internal static readonly Color SwitchGreen = Color.FromArgb(48, 209, 88);

        internal static readonly Color ReadyBack = Color.FromArgb(234, 251, 240);
        internal static readonly Color ReadyBorder = Color.FromArgb(195, 238, 210);
        internal static readonly Color ReadyInk = Color.FromArgb(21, 127, 40);
        internal static readonly Color ReadyDot = Color.FromArgb(40, 205, 65);

        internal static readonly Color ActiveBack = Color.FromArgb(235, 243, 254);
        internal static readonly Color ActiveBorder = Color.FromArgb(198, 221, 252);
        internal static readonly Color ActiveInk = Color.FromArgb(0, 102, 204);
        internal static readonly Color ActiveDot = Color.FromArgb(0, 113, 227);

        internal static readonly Color WarnBack = Color.FromArgb(255, 246, 229);
        internal static readonly Color WarnBorder = Color.FromArgb(250, 223, 175);
        internal static readonly Color WarnInk = Color.FromArgb(168, 90, 0);
        internal static readonly Color WarnDot = Color.FromArgb(255, 159, 10);

        internal static readonly Color DangerBack = Color.FromArgb(255, 240, 239);
        internal static readonly Color DangerBorder = Color.FromArgb(250, 205, 202);
        internal static readonly Color DangerInk = Color.FromArgb(201, 42, 34);
        internal static readonly Color DangerDot = Color.FromArgb(255, 59, 48);

        internal static readonly Color NeutralBack = Color.FromArgb(242, 242, 247);
        internal static readonly Color NeutralBorder = Color.FromArgb(226, 226, 234);
        internal static readonly Color NeutralInk = Color.FromArgb(99, 99, 102);
        internal static readonly Color NeutralDot = Color.FromArgb(142, 142, 147);

        internal static readonly Color GridHover = Color.FromArgb(244, 248, 255);
        internal static readonly Color GridHeader = Color.FromArgb(248, 248, 251);
        internal static readonly Color GridSelectBack = Color.FromArgb(232, 242, 255);
        internal static readonly Color GridSelectInk = Color.FromArgb(0, 81, 168);

        internal static Color Lerp(Color from, Color to, float t)
        {
            if (t <= 0f) return from;
            if (t >= 1f) return to;
            int a = from.A + (int)Math.Round((to.A - from.A) * t);
            int r = from.R + (int)Math.Round((to.R - from.R) * t);
            int g = from.G + (int)Math.Round((to.G - from.G) * t);
            int b = from.B + (int)Math.Round((to.B - from.B) * t);
            return Color.FromArgb(ClampByte(a), ClampByte(r), ClampByte(g), ClampByte(b));
        }

        private static int ClampByte(int value)
        {
            return value < 0 ? 0 : (value > 255 ? 255 : value);
        }

        internal static float Scale(Graphics g)
        {
            return g == null ? 1f : g.DpiX / 96f;
        }

        private static readonly Lazy<float> SystemScale = new Lazy<float>(delegate
        {
            try
            {
                using (Graphics graphics = Graphics.FromHwnd(IntPtr.Zero)) return Scale(graphics);
            }
            catch (System.Runtime.InteropServices.ExternalException) { return 1f; }
        });
        private static bool windowDpiAvailable = true;

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr window);

        internal static float DeviceScale(Control control)
        {
            if (windowDpiAvailable && control != null && control.IsHandleCreated)
            {
                try
                {
                    uint dpi = GetDpiForWindow(control.Handle);
                    if (dpi != 0) return dpi / 96f;
                }
                catch (EntryPointNotFoundException) { windowDpiAvailable = false; }
            }
            return SystemScale.Value;
        }

        internal static bool CanAnimate(Control control)
        {
            if (control == null || control.IsDisposed || !control.IsHandleCreated || !control.Visible) return false;
            if (DialogPreviewFactory.IsConstructing) return false;
            Form form = control.FindForm();
            if (form == null || form.IsDisposed || Ui.IsInertPreview(form) || form.Opacity <= 0.01) return false;
            return true;
        }
    }

    internal class AppleButton : RoundedButton
    {
        private readonly Timer anim = new Timer { Interval = 16 };
        private bool hovered;
        private bool pressed;
        private float hoverMix;
        private float pressMix;
        private Color shownFill;
        private Color shownFore;
        private Color shownBorder;
        private bool colorInitialized;

        internal AppleButton()
        {
            Radius = 10;
            Font = Ui.MakeFont(9.5f, FontStyle.Regular, Font);
            DisabledBackColor = Color.FromArgb(238, 238, 243);
            DisabledForeColor = Color.FromArgb(152, 152, 158);
            anim.Tick += delegate { StepAnimation(); };
            Disposed += delegate { anim.Stop(); anim.Dispose(); };
        }

        internal void SyncThemeTransition()
        {
            if (ApplePalette.CanAnimate(this)) StartAnim();
            else SnapColors();
            Invalidate();
        }

        private Color DesiredFill()
        {
            if (!Enabled) return DisabledBackColor;
            Color target = BaseColor;
            if (hoverMix > 0.001f) target = ApplePalette.Lerp(target, HoverColor, hoverMix);
            if (pressMix > 0.001f) target = ApplePalette.Lerp(target, DownColor, pressMix);
            return target;
        }

        private Color DesiredFore()
        {
            return Enabled ? ForeColor : DisabledForeColor;
        }

        private Color DesiredBorder()
        {
            if (!Enabled) return Color.FromArgb(226, 226, 232);
            if (BorderColor == Color.Empty) return Color.Transparent;
            return hoverMix > 0.01f ? ApplePalette.Lerp(BorderColor, Color.FromArgb(182, 198, 224), hoverMix * 0.6f) : BorderColor;
        }

        private void SnapColors()
        {
            shownFill = DesiredFill();
            shownFore = DesiredFore();
            shownBorder = DesiredBorder();
            colorInitialized = true;
        }

        private void StartAnim()
        {
            if (!colorInitialized) SnapColors();
            if (!anim.Enabled && ApplePalette.CanAnimate(this)) anim.Start();
        }

        private void StepAnimation()
        {
            if (IsDisposed || !ApplePalette.CanAnimate(this))
            {
                hoverMix = hovered ? 1f : 0f;
                pressMix = pressed ? 1f : 0f;
                SnapColors();
                anim.Stop();
                if (!IsDisposed) Invalidate();
                return;
            }
            float targetHover = hovered ? 1f : 0f;
            float targetPress = pressed ? 1f : 0f;
            hoverMix = MoveTowards(hoverMix, targetHover, 0.24f);
            pressMix = MoveTowards(pressMix, targetPress, 0.34f);
            Color wantFill = DesiredFill();
            Color wantFore = DesiredFore();
            Color wantBorder = DesiredBorder();
            shownFill = ApplePalette.Lerp(shownFill, wantFill, 0.32f);
            shownFore = ApplePalette.Lerp(shownFore, wantFore, 0.32f);
            shownBorder = ApplePalette.Lerp(shownBorder, wantBorder, 0.32f);
            bool settled = Math.Abs(hoverMix - targetHover) < 0.02f
                && Math.Abs(pressMix - targetPress) < 0.02f
                && ColorClose(shownFill, wantFill)
                && ColorClose(shownFore, wantFore);
            if (settled)
            {
                hoverMix = targetHover;
                pressMix = targetPress;
                shownFill = wantFill;
                shownFore = wantFore;
                shownBorder = wantBorder;
                anim.Stop();
            }
            Invalidate();
        }

        private static float MoveTowards(float current, float target, float factor)
        {
            float diff = target - current;
            return Math.Abs(diff) < 0.015f ? target : current + diff * factor;
        }

        private static bool ColorClose(Color a, Color b)
        {
            return Math.Abs(a.R - b.R) <= 2 && Math.Abs(a.G - b.G) <= 2 && Math.Abs(a.B - b.B) <= 2 && Math.Abs(a.A - b.A) <= 2;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            hovered = true;
            base.OnMouseEnter(e);
            if (ApplePalette.CanAnimate(this)) StartAnim(); else { hoverMix = 1f; SnapColors(); Invalidate(); }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            hovered = false;
            pressed = false;
            base.OnMouseLeave(e);
            if (ApplePalette.CanAnimate(this)) StartAnim(); else { hoverMix = 0f; pressMix = 0f; SnapColors(); Invalidate(); }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) pressed = true;
            base.OnMouseDown(e);
            if (ApplePalette.CanAnimate(this)) StartAnim(); else { pressMix = pressed ? 1f : 0f; SnapColors(); Invalidate(); }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            pressed = false;
            base.OnMouseUp(e);
            if (ApplePalette.CanAnimate(this)) StartAnim(); else { pressMix = 0f; SnapColors(); Invalidate(); }
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            pressed = false;
            base.OnEnabledChanged(e);
            if (ApplePalette.CanAnimate(this)) StartAnim(); else { SnapColors(); Invalidate(); }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color bg = ApplePalette.Canvas;
            for (Control p = Parent; p != null; p = p.Parent)
            {
                if (p.BackColor.A == 255) { bg = p.BackColor; break; }
            }
            using (SolidBrush clear = new SolidBrush(bg)) g.FillRectangle(clear, ClientRectangle);
            if (!colorInitialized || !anim.Enabled) SnapColors();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            float inset = 1f + pressMix * 0.9f * scale;
            RectangleF bounds = new RectangleF(inset, inset, Math.Max(4f, Width - 1f - inset * 2f), Math.Max(4f, Height - 1f - inset * 2f));
            float radius = Radius * scale;

            if (Enabled && pressMix < 0.6f && bounds.Height > 10f)
            {
                RectangleF shadowRect = new RectangleF(bounds.X, bounds.Y + 1f * scale, bounds.Width, bounds.Height);
                using (GraphicsPath shadowPath = Ui.RoundRect(shadowRect, radius))
                using (SolidBrush shadow = new SolidBrush(Color.FromArgb(14, 15, 23, 42)))
                    g.FillPath(shadow, shadowPath);
            }

            using (GraphicsPath path = Ui.RoundRect(bounds, radius))
            {
                using (SolidBrush fill = new SolidBrush(shownFill))
                    g.FillPath(fill, path);

                bool isPrimary = Enabled && shownFill.GetBrightness() < 0.62f;
                if (isPrimary && bounds.Height > 8f)
                {
                    using (LinearGradientBrush sheen = new LinearGradientBrush(
                        new RectangleF(bounds.X, bounds.Y, bounds.Width, bounds.Height * 0.55f),
                        Color.FromArgb(34, 255, 255, 255), Color.FromArgb(0, 255, 255, 255), LinearGradientMode.Vertical))
                    {
                        Region prev = g.Clip;
                        g.SetClip(path, CombineMode.Intersect);
                        g.FillRectangle(sheen, bounds.X, bounds.Y, bounds.Width, bounds.Height * 0.55f);
                        g.Clip = prev;
                    }
                }

                if (shownBorder.A > 0)
                {
                    using (Pen pen = new Pen(shownBorder, 1f))
                        g.DrawPath(pen, path);
                }

                if (ShowFocusRect && Focused && ShowFocusCues)
                {
                    RectangleF focusBounds = new RectangleF(bounds.X + 2.5f * scale, bounds.Y + 2.5f * scale, Math.Max(2f, bounds.Width - 5f * scale), Math.Max(2f, bounds.Height - 5f * scale));
                    using (GraphicsPath focusPath = Ui.RoundRect(focusBounds, Math.Max(3f, radius - 2.5f * scale)))
                    using (Pen focusPen = new Pen(isPrimary ? Color.FromArgb(190, 255, 255, 255) : ApplePalette.FocusRing, 1.5f * scale))
                        g.DrawPath(focusPen, focusPath);
                }
            }

            Rectangle textRect = new Rectangle(
                (int)Math.Round(bounds.X + 3f * scale),
                (int)Math.Round(bounds.Y + pressMix * 0.5f * scale),
                Math.Max(2, (int)Math.Round(bounds.Width - 6f * scale)),
                Math.Max(2, (int)Math.Round(bounds.Height)));
            TextRenderer.DrawText(g, Text, Font, textRect, shownFore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }
    }

    internal sealed class ApplePresetButton : AppleButton
    {
        internal ApplePresetButton()
        {
            Text = "预设";
            Font = Ui.MakeFont(9f, FontStyle.Bold, null);
            Radius = 14;
            MeasureSelf();
        }

        internal void MeasureSelf()
        {
            float scale = ApplePalette.DeviceScale(this);
            Font f = Font ?? SystemFonts.MessageBoxFont;
            Size textSize = TextRenderer.MeasureText(Text ?? "预设", f, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            int iconSpace = (int)Math.Round(20 * scale);
            int w = iconSpace + textSize.Width + (int)Math.Round(18 * scale);
            int h = Math.Max((int)Math.Round(28 * scale), textSize.Height + (int)Math.Round(10 * scale));
            MinimumSize = new Size(w, h);
            Size = new Size(w, h);
            Radius = Math.Max(8, h / 2);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            MeasureSelf();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            MeasureSelf();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color bg = ApplePalette.Canvas;
            for (Control p = Parent; p != null; p = p.Parent)
            {
                if (p.BackColor.A == 255) { bg = p.BackColor; break; }
            }
            using (SolidBrush clear = new SolidBrush(bg)) g.FillRectangle(clear, ClientRectangle);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            RectangleF bounds = new RectangleF(1f, 1f, Math.Max(6f, Width - 2.5f), Math.Max(6f, Height - 2.5f));
            float radius = bounds.Height / 2f;

            bool hover = ClientRectangle.Contains(PointToClient(Cursor.Position));
            Color fill = !Enabled ? DisabledBackColor : (hover ? ApplePalette.TintBack : BaseColor);
            Color border = !Enabled ? Color.FromArgb(226, 226, 232) : (hover ? ApplePalette.TintBorder : (BorderColor == Color.Empty ? ApplePalette.NeutralBorder : BorderColor));
            Color ink = !Enabled ? DisabledForeColor : (hover ? ApplePalette.TintInk : ForeColor);

            using (GraphicsPath path = Ui.RoundRect(bounds, radius))
            using (SolidBrush fillBrush = new SolidBrush(fill))
            using (Pen borderPen = new Pen(border, 1f))
            {
                g.FillPath(fillBrush, path);
                g.DrawPath(borderPen, path);
            }

            float gearCx = bounds.X + 13.5f * scale;
            float gearCy = bounds.Y + bounds.Height / 2f;
            DrawGearIcon(g, gearCx, gearCy, scale, ink);

            int textLeft = (int)Math.Round(gearCx + 7.5f * scale);
            Rectangle textRect = new Rectangle(textLeft, 0, Math.Max(4, Width - textLeft - (int)Math.Round(7f * scale)), Height);
            TextRenderer.DrawText(g, Text, Font, textRect, ink,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }

        private static void DrawGearIcon(Graphics g, float cx, float cy, float scale, Color color)
        {
            float outerR = 5.4f * scale;
            float bodyR = 3.9f * scale;
            float innerR = 1.7f * scale;
            using (Pen toothPen = new Pen(color, Math.Max(1.3f, 1.5f * scale)))
            using (Pen ringPen = new Pen(color, Math.Max(1.2f, 1.35f * scale)))
            {
                toothPen.StartCap = LineCap.Round;
                toothPen.EndCap = LineCap.Round;
                for (int i = 0; i < 8; i++)
                {
                    double angle = i * Math.PI / 4.0;
                    float cos = (float)Math.Cos(angle);
                    float sin = (float)Math.Sin(angle);
                    g.DrawLine(toothPen, cx + cos * (bodyR - 0.5f * scale), cy + sin * (bodyR - 0.5f * scale), cx + cos * outerR, cy + sin * outerR);
                }
                g.DrawEllipse(ringPen, cx - bodyR, cy - bodyR, bodyR * 2f, bodyR * 2f);
                using (SolidBrush centerClear = new SolidBrush(Color.White))
                    g.FillEllipse(centerClear, cx - innerR, cy - innerR, innerR * 2f, innerR * 2f);
                g.DrawEllipse(ringPen, cx - innerR, cy - innerR, innerR * 2f, innerR * 2f);
            }
        }
    }

    internal sealed class AppleToggle : CheckBox
    {
        private readonly Timer anim = new Timer { Interval = 16 };
        private float position;
        private float pressStretch;
        private bool hovered;
        private bool mouseDown;
        internal bool UseSuccessAccent;

        internal AppleToggle()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Hand;
            ForeColor = ApplePalette.Ink;
            BackColor = Color.White;
            Margin = new Padding(4, 5, 10, 5);
            anim.Tick += delegate { Step(); };
            Disposed += delegate { anim.Stop(); anim.Dispose(); };
        }

        protected override void OnCheckedChanged(EventArgs e)
        {
            base.OnCheckedChanged(e);
            float target = Checked ? 1f : 0f;
            if (ApplePalette.CanAnimate(this))
            {
                if (!anim.Enabled) anim.Start();
            }
            else
            {
                position = target;
                Invalidate();
            }
        }

        protected override void OnMouseEnter(EventArgs e) { hovered = true; base.OnMouseEnter(e); Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { hovered = false; mouseDown = false; StartIfNeeded(); base.OnMouseLeave(e); Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) { mouseDown = true; StartIfNeeded(); } base.OnMouseDown(e); Invalidate(); }
        protected override void OnMouseUp(MouseEventArgs e) { mouseDown = false; StartIfNeeded(); base.OnMouseUp(e); Invalidate(); }

        private void StartIfNeeded()
        {
            if (ApplePalette.CanAnimate(this)) { if (!anim.Enabled) anim.Start(); }
            else { pressStretch = mouseDown ? 1f : 0f; position = Checked ? 1f : 0f; }
        }

        private void Step()
        {
            float target = Checked ? 1f : 0f;
            float targetPress = mouseDown ? 1f : 0f;
            if (!ApplePalette.CanAnimate(this))
            {
                position = target;
                pressStretch = targetPress;
                anim.Stop();
                if (!IsDisposed) Invalidate();
                return;
            }
            position += (target - position) * 0.28f;
            pressStretch += (targetPress - pressStretch) * 0.35f;
            if (Math.Abs(target - position) < 0.015f && Math.Abs(targetPress - pressStretch) < 0.02f)
            {
                position = target;
                pressStretch = targetPress;
                anim.Stop();
            }
            Invalidate();
        }

        private Font measuredFont;
        private string measuredText;
        private Size singleLine;
        private int measuredWrapWidth;
        private Size wrappedText;

        public override Size GetPreferredSize(Size proposedSize)
        {
            Font font = Font;
            float dpiScale = ApplePalette.DeviceScale(this);
            int switchW = (int)Math.Round(34 * dpiScale);
            int switchH = (int)Math.Round(20 * dpiScale);
            if (string.IsNullOrEmpty(Text)) return new Size(switchW + Padding.Horizontal + 4, switchH + Padding.Vertical + 4);
            int gap = (int)Math.Round(7 * dpiScale);
            int limitW = MaximumSize.Width > 0 ? MaximumSize.Width : (proposedSize.Width > 0 && proposedSize.Width < 16000 ? proposedSize.Width : 0);
            int maxTextW = limitW > switchW + gap + 16 ? limitW - switchW - gap - Padding.Horizontal - (int)Math.Round(8 * dpiScale) : 0;
            if (!ReferenceEquals(measuredFont, font) || measuredText != Text)
            {
                measuredFont = font;
                measuredText = Text;
                singleLine = TextRenderer.MeasureText(Text, font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                measuredWrapWidth = 0;
            }
            Size textSize = singleLine;
            if (maxTextW > 0 && singleLine.Width > maxTextW)
            {
                if (measuredWrapWidth != maxTextW)
                {
                    wrappedText = TextRenderer.MeasureText(Text, font, new Size(maxTextW, 0),
                        TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPrefix);
                    measuredWrapWidth = maxTextW;
                }
                textSize = wrappedText;
            }
            int width = switchW + gap + textSize.Width + Padding.Horizontal + (int)Math.Round(8 * dpiScale);
            int height = Math.Max(switchH, textSize.Height + (int)Math.Round(4 * dpiScale)) + Padding.Vertical + (int)Math.Round(4 * dpiScale);
            return new Size(width, height);
        }

        protected override void OnPaintBackground(PaintEventArgs pevent) { }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (!anim.Enabled) position = Checked ? 1f : 0f;
            Graphics g = e.Graphics;
            Color bg = ApplePalette.Canvas;
            for (Control p = Parent; p != null; p = p.Parent)
            {
                if (p.BackColor.A == 255) { bg = p.BackColor; break; }
            }
            using (SolidBrush clear = new SolidBrush(bg)) g.FillRectangle(clear, ClientRectangle);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);

            float trackW = 32f * scale;
            float trackH = 18f * scale;
            float trackX = Padding.Left + 1f * scale;
            float trackY = Math.Max(1f, (Height - trackH) / 2f);
            RectangleF trackRect = new RectangleF(trackX, trackY, trackW, trackH);

            Color activeColor = UseSuccessAccent ? ApplePalette.SwitchGreen : ApplePalette.Accent;
            Color offColor = hovered && Enabled ? ApplePalette.SwitchOffHover : ApplePalette.SwitchOff;
            Color trackColor = !Enabled
                ? ApplePalette.Lerp(Color.FromArgb(236, 236, 240), Color.FromArgb(176, 210, 248), position)
                : ApplePalette.Lerp(offColor, activeColor, position);

            using (GraphicsPath trackPath = Ui.RoundRect(trackRect, trackH / 2f))
            using (SolidBrush brush = new SolidBrush(trackColor))
                g.FillPath(brush, trackPath);

            float pad = 2f * scale;
            float knobBase = trackH - pad * 2f;
            float stretch = pressStretch * 3f * scale;
            float knobW = knobBase + stretch;
            float travel = trackW - pad * 2f - knobW;
            float knobX = trackX + pad + travel * position;
            float knobY = trackY + pad;

            RectangleF shadowRect = new RectangleF(knobX, knobY + 0.8f * scale, knobW, knobBase);
            using (GraphicsPath shadowPath = Ui.RoundRect(shadowRect, knobBase / 2f))
            using (SolidBrush shadow = new SolidBrush(Color.FromArgb(36, 0, 0, 0)))
                g.FillPath(shadow, shadowPath);

            RectangleF knobRect = new RectangleF(knobX, knobY, knobW, knobBase);
            using (GraphicsPath knobPath = Ui.RoundRect(knobRect, knobBase / 2f))
            using (SolidBrush knobBrush = new SolidBrush(Enabled ? Color.White : Color.FromArgb(250, 250, 252)))
                g.FillPath(knobBrush, knobPath);

            if (Focused && ShowFocusCues)
            {
                RectangleF focusRect = new RectangleF(trackX - 1.5f * scale, trackY - 1.5f * scale, trackW + 3f * scale, trackH + 3f * scale);
                using (GraphicsPath focusPath = Ui.RoundRect(focusRect, focusRect.Height / 2f))
                using (Pen pen = new Pen(ApplePalette.FocusRing, 1.5f * scale))
                    g.DrawPath(pen, focusPath);
            }

            if (!string.IsNullOrEmpty(Text))
            {
                int textLeft = (int)Math.Round(trackX + trackW + 7f * scale);
                Rectangle textRect = new Rectangle(textLeft, 0, Math.Max(4, Width - textLeft - Padding.Right), Height);
                Size oneLine = TextRenderer.MeasureText(g, Text, Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                TextFormatFlags flags = oneLine.Width > textRect.Width
                    ? (TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPrefix)
                    : (TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPrefix);
                TextRenderer.DrawText(g, Text, Font, textRect, Enabled ? ForeColor : ApplePalette.InkTertiary, flags);
            }
        }
    }

    internal sealed class AppleMotionBar : UiProgressBar
    {
        private readonly Timer anim = new Timer { Interval = 24 };
        private float displayFraction;
        private float shimmerPhase;
        private bool active;
        private bool indeterminate;

        internal bool Active
        {
            get { return active; }
            set
            {
                if (active == value) return;
                active = value;
                SyncTimer();
                Invalidate();
            }
        }

        internal bool Indeterminate
        {
            get { return indeterminate; }
            set
            {
                if (indeterminate == value) return;
                indeterminate = value;
                SyncTimer();
                Invalidate();
            }
        }

        internal AppleMotionBar()
        {
            ForeColor = Ui.Blue;
            Height = 10;
            anim.Tick += delegate { Step(); };
            VisibleChanged += delegate { SyncTimer(); };
            Disposed += delegate { anim.Stop(); anim.Dispose(); };
        }

        private float TargetFraction()
        {
            return Maximum > Minimum ? Math.Max(0f, Math.Min(1f, (float)(Value - Minimum) / (Maximum - Minimum))) : 0f;
        }

        protected override void WndProc(ref Message message)
        {
            base.WndProc(ref message);
            if (message.Msg == 0x0402)
            {
                float target = TargetFraction();
                if (target <= 0.0001f || !ApplePalette.CanAnimate(this))
                {
                    displayFraction = target;
                    Invalidate();
                }
                else
                {
                    SyncTimer();
                    Invalidate();
                }
            }
        }

        private void SyncTimer()
        {
            if (IsDisposed) return;
            float target = TargetFraction();
            bool needMotion = (active || indeterminate || Math.Abs(displayFraction - target) > 0.004f) && ApplePalette.CanAnimate(this);
            if (needMotion)
            {
                if (!anim.Enabled) anim.Start();
            }
            else
            {
                displayFraction = target;
                anim.Stop();
            }
        }

        private void Step()
        {
            if (IsDisposed || !ApplePalette.CanAnimate(this))
            {
                displayFraction = TargetFraction();
                anim.Stop();
                if (!IsDisposed) Invalidate();
                return;
            }
            float target = TargetFraction();
            if (target < displayFraction - 0.25f) displayFraction = target;
            else displayFraction += (target - displayFraction) * 0.26f;
            if (Math.Abs(target - displayFraction) < 0.003f) displayFraction = target;
            shimmerPhase += 0.032f;
            if (shimmerPhase > 1f) shimmerPhase -= 1f;
            if (!active && !indeterminate && Math.Abs(target - displayFraction) < 0.003f) anim.Stop();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color bg = ApplePalette.Canvas;
            for (Control p = Parent; p != null; p = p.Parent)
            {
                if (p.BackColor.A == 255) { bg = p.BackColor; break; }
            }
            g.Clear(bg);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            float barH = Math.Min(Math.Max(6f * scale, 8f * scale), Math.Max(4f, Height - 1f));
            RectangleF track = new RectangleF(0.5f, (Height - barH) / 2f, Math.Max(4f, Width - 1f), barH);
            using (GraphicsPath trackPath = Ui.RoundRect(track, barH / 2f))
            using (SolidBrush trackBrush = new SolidBrush(Color.FromArgb(230, 232, 239)))
                g.FillPath(trackBrush, trackPath);

            float ratio = anim.Enabled ? displayFraction : TargetFraction();
            if (indeterminate)
            {
                float segW = Math.Max(barH * 2.5f, track.Width * 0.28f);
                float segX = track.X + (track.Width + segW) * shimmerPhase - segW;
                RectangleF clipBand = new RectangleF(Math.Max(track.X, segX), track.Y, Math.Min(track.Right, segX + segW) - Math.Max(track.X, segX), barH);
                if (clipBand.Width > 2f)
                {
                    using (GraphicsPath trackPath = Ui.RoundRect(track, barH / 2f))
                    {
                        Region old = g.Clip;
                        g.SetClip(trackPath, CombineMode.Intersect);
                        using (GraphicsPath segPath = Ui.RoundRect(clipBand, barH / 2f))
                        using (SolidBrush fillBrush = new SolidBrush(ForeColor))
                            g.FillPath(fillBrush, segPath);
                        g.Clip = old;
                    }
                }
                return;
            }

            if (ratio > 0.001f || (active && track.Width > 20f))
            {
                float shown = ratio > 0.001f ? Math.Max(barH, track.Width * ratio) : (active ? Math.Min(track.Width * 0.12f, barH * 2.4f) : 0f);
                if (shown > 0.5f)
                {
                    RectangleF fillRect = new RectangleF(track.X, track.Y, Math.Min(track.Width, shown), barH);
                    Color topTint = ApplePalette.Lerp(ForeColor, Color.White, 0.16f);
                    using (GraphicsPath fillPath = Ui.RoundRect(fillRect, barH / 2f))
                    using (LinearGradientBrush fillBrush = new LinearGradientBrush(
                        new RectangleF(fillRect.X, fillRect.Y - 1f, fillRect.Width, fillRect.Height + 2f),
                        topTint, ForeColor, LinearGradientMode.Vertical))
                    {
                        g.FillPath(fillBrush, fillPath);
                        if (active && fillRect.Width > barH * 1.8f)
                        {
                            float bandW = Math.Max(28f * scale, fillRect.Width * 0.34f);
                            float bandX = fillRect.X + (fillRect.Width + bandW) * shimmerPhase - bandW;
                            Region old = g.Clip;
                            g.SetClip(fillPath, CombineMode.Intersect);
                            using (LinearGradientBrush shimmer = new LinearGradientBrush(
                                new RectangleF(bandX, fillRect.Y, bandW, fillRect.Height),
                                Color.FromArgb(0, 255, 255, 255), Color.FromArgb(88, 255, 255, 255), LinearGradientMode.Horizontal))
                            {
                                ColorBlend blend = new ColorBlend(3);
                                blend.Colors = new Color[] { Color.FromArgb(0, 255, 255, 255), Color.FromArgb(92, 255, 255, 255), Color.FromArgb(0, 255, 255, 255) };
                                blend.Positions = new float[] { 0f, 0.5f, 1f };
                                shimmer.InterpolationColors = blend;
                                g.FillRectangle(shimmer, bandX, fillRect.Y, bandW, fillRect.Height);
                            }
                            g.Clip = old;
                        }
                    }
                }
            }
        }
    }

    internal class AppleSurface : Panel
    {
        private readonly Timer focusAnim = new Timer { Interval = 20 };
        private float focusMix;
        private bool childFocused;
        internal int CornerRadius = 12;
        internal Color SurfaceBorder = ApplePalette.Hairline;

        internal AppleSurface()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            Padding = new Padding(12, 10, 12, 10);
            Margin = new Padding(0, 0, 0, 8);
            focusAnim.Tick += delegate { StepFocus(); };
            ControlAdded += delegate(object s, ControlEventArgs e) { HookFocus(e.Control); };
            Disposed += delegate { focusAnim.Stop(); focusAnim.Dispose(); };
        }

        private void HookFocus(Control root)
        {
            if (root == null) return;
            root.Enter += delegate { UpdateFocusState(); };
            root.Leave += delegate { UpdateFocusState(); };
            root.ControlAdded += delegate(object s, ControlEventArgs e) { HookFocus(e.Control); };
            foreach (Control child in root.Controls) HookFocus(child);
        }

        private void UpdateFocusState()
        {
            if (IsDisposed) return;
            bool now = ContainsFocus;
            if (now == childFocused) return;
            childFocused = now;
            if (ApplePalette.CanAnimate(this))
            {
                if (!focusAnim.Enabled) focusAnim.Start();
            }
            else
            {
                focusMix = childFocused ? 1f : 0f;
                Invalidate();
            }
        }

        private void StepFocus()
        {
            if (IsDisposed || !ApplePalette.CanAnimate(this))
            {
                focusMix = childFocused ? 1f : 0f;
                focusAnim.Stop();
                if (!IsDisposed) Invalidate();
                return;
            }
            float target = childFocused ? 1f : 0f;
            focusMix += (target - focusMix) * 0.25f;
            if (Math.Abs(target - focusMix) < 0.02f)
            {
                focusMix = target;
                focusAnim.Stop();
            }
            Invalidate();
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color outer = Parent != null ? Parent.BackColor : ApplePalette.Canvas;
            g.Clear(outer);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            float r = CornerRadius * scale;

            if (Width > 6 && Height > 6)
            {
                RectangleF shadowRect = new RectangleF(1f, 2f * scale, Width - 2f, Height - 2f * scale - 0.5f);
                using (GraphicsPath shadowPath = Ui.RoundRect(shadowRect, r))
                using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(10, 15, 23, 42)))
                    g.FillPath(shadowBrush, shadowPath);
            }

            RectangleF cardRect = new RectangleF(0.5f, 0.5f, Math.Max(2f, Width - 1.5f), Math.Max(2f, Height - 2f));
            Color border = ApplePalette.Lerp(SurfaceBorder, ApplePalette.FocusRing, focusMix * 0.75f);
            using (GraphicsPath path = Ui.RoundRect(cardRect, r))
            using (SolidBrush fill = new SolidBrush(BackColor))
            using (Pen pen = new Pen(border, 1f))
            {
                g.FillPath(fill, path);
                g.DrawPath(pen, path);
            }
        }
    }

    internal sealed class AppleInsetScrollPanel : Panel
    {
        private TableLayoutPanel trackedTable;

        internal AppleInsetScrollPanel()
        {
            DoubleBuffered = true;
            ResizeRedraw = true;
            AutoScroll = true;
            BackColor = Color.White;
            Padding = new Padding(10, 4, 10, 4);
            Margin = new Padding(0, 0, 0, 8);
        }

        internal void TrackRows(TableLayoutPanel table)
        {
            trackedTable = table;
            if (table != null)
            {
                table.BackColor = Color.White;
                table.Layout += delegate { Invalidate(); };
            }
            Scroll += delegate { Invalidate(); };
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            if (trackedTable != null && trackedTable.Visible && trackedTable.RowCount > 1)
            {
                int[] heights = trackedTable.GetRowHeights();
                int y = trackedTable.Top;
                int left = Math.Max(12, trackedTable.Left + (int)Math.Round(6 * scale));
                int right = Math.Min(ClientSize.Width - 12, trackedTable.Right - (int)Math.Round(6 * scale));
                if (right > left + 20)
                {
                    using (Pen divider = new Pen(ApplePalette.RowDivider, 1f))
                    {
                        for (int i = 0; i < heights.Length - 1; i++)
                        {
                            y += heights[i];
                            if (y >= 4 && y <= ClientSize.Height - 4)
                                g.DrawLine(divider, left, y, right, y);
                        }
                    }
                }
            }
            using (Pen frame = new Pen(ApplePalette.Hairline, 1f))
                g.DrawRectangle(frame, 0, 0, Math.Max(1, ClientSize.Width - 1), Math.Max(1, ClientSize.Height - 1));
        }
    }

    internal sealed class AppleStatusBadge : Control
    {
        private readonly Timer pulseTimer = new Timer { Interval = 45 };
        private AppleTone tone = AppleTone.Neutral;
        private float pulsePhase;
        private Color backColor = ApplePalette.NeutralBack;
        private Color borderColor = ApplePalette.NeutralBorder;
        private Color inkColor = ApplePalette.NeutralInk;
        private Color dotColor = ApplePalette.NeutralDot;

        internal AppleStatusBadge()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Ui.MakeFont(9f, FontStyle.Bold, null);
            BackColor = Color.White;
            Text = "就绪";
            Size = new Size(92, 28);
            Margin = new Padding(6, 0, 0, 0);
            pulseTimer.Tick += delegate { StepPulse(); };
            VisibleChanged += delegate { SyncPulse(); };
            Disposed += delegate { pulseTimer.Stop(); pulseTimer.Dispose(); };
        }

        internal void SetStatus(string label, AppleTone nextTone)
        {
            string safe = string.IsNullOrEmpty(label) ? "就绪" : label;
            if (Text == safe && tone == nextTone) return;
            tone = nextTone;
            Text = safe;
            ApplyToneTarget(false);
            MeasureSelf();
            SyncPulse();
            Invalidate();
        }

        private void ApplyToneTarget(bool blend)
        {
            Color tb, tbr, ti, td;
            switch (tone)
            {
                case AppleTone.Active:
                    tb = ApplePalette.ActiveBack; tbr = ApplePalette.ActiveBorder; ti = ApplePalette.ActiveInk; td = ApplePalette.ActiveDot; break;
                case AppleTone.Ready:
                    tb = ApplePalette.ReadyBack; tbr = ApplePalette.ReadyBorder; ti = ApplePalette.ReadyInk; td = ApplePalette.ReadyDot; break;
                case AppleTone.Warning:
                    tb = ApplePalette.WarnBack; tbr = ApplePalette.WarnBorder; ti = ApplePalette.WarnInk; td = ApplePalette.WarnDot; break;
                case AppleTone.Danger:
                    tb = ApplePalette.DangerBack; tbr = ApplePalette.DangerBorder; ti = ApplePalette.DangerInk; td = ApplePalette.DangerDot; break;
                default:
                    tb = ApplePalette.NeutralBack; tbr = ApplePalette.NeutralBorder; ti = ApplePalette.NeutralInk; td = ApplePalette.NeutralDot; break;
            }
            if (!blend)
            {
                backColor = tb; borderColor = tbr; inkColor = ti; dotColor = td;
            }
            else
            {
                backColor = ApplePalette.Lerp(backColor, tb, 0.35f);
                borderColor = ApplePalette.Lerp(borderColor, tbr, 0.35f);
                inkColor = ApplePalette.Lerp(inkColor, ti, 0.35f);
                dotColor = ApplePalette.Lerp(dotColor, td, 0.35f);
            }
        }

        private void MeasureSelf()
        {
            float scale = ApplePalette.DeviceScale(this);
            Size sz = TextRenderer.MeasureText(Text ?? "", Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            int w = Math.Max((int)Math.Round(76 * scale), Math.Min((int)Math.Round(240 * scale), sz.Width + (int)Math.Round(34 * scale)));
            int h = Math.Max((int)Math.Round(28 * scale), sz.Height + (int)Math.Round(10 * scale));
            if (Width != w || Height != h) Size = new Size(w, h);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            MeasureSelf();
            SyncPulse();
        }

        private void SyncPulse()
        {
            if (IsDisposed) return;
            if (tone == AppleTone.Active && ApplePalette.CanAnimate(this))
            {
                if (!pulseTimer.Enabled) pulseTimer.Start();
            }
            else
            {
                pulsePhase = 0f;
                pulseTimer.Stop();
            }
        }

        private void StepPulse()
        {
            if (IsDisposed || tone != AppleTone.Active || !ApplePalette.CanAnimate(this))
            {
                pulseTimer.Stop();
                if (!IsDisposed) Invalidate();
                return;
            }
            pulsePhase += 0.14f;
            if (pulsePhase > (float)(Math.PI * 2.0)) pulsePhase -= (float)(Math.PI * 2.0);
            Invalidate();
        }

        protected override void OnPaintBackground(PaintEventArgs pevent) { }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Color outer = Parent != null ? Parent.BackColor : Color.White;
            g.Clear(outer);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);

            RectangleF pill = new RectangleF(0.5f, 1f, Math.Max(4f, Width - 1.5f), Math.Max(4f, Height - 2.5f));
            using (GraphicsPath path = Ui.RoundRect(pill, pill.Height / 2f))
            using (SolidBrush fill = new SolidBrush(backColor))
            using (Pen border = new Pen(borderColor, 1f))
            {
                g.FillPath(fill, path);
                g.DrawPath(border, path);
            }

            float dotR = 3.5f * scale;
            float dotCx = pill.X + 11f * scale;
            float dotCy = pill.Y + pill.Height / 2f;
            if (tone == AppleTone.Active)
            {
                float wave = 0.5f + 0.5f * (float)Math.Sin(pulsePhase);
                float haloR = dotR + (1.5f + wave * 2.8f) * scale;
                int alpha = 30 + (int)(55 * wave);
                using (SolidBrush halo = new SolidBrush(Color.FromArgb(alpha, dotColor)))
                    g.FillEllipse(halo, dotCx - haloR, dotCy - haloR, haloR * 2f, haloR * 2f);
            }
            using (SolidBrush dot = new SolidBrush(dotColor))
                g.FillEllipse(dot, dotCx - dotR, dotCy - dotR, dotR * 2f, dotR * 2f);

            int textX = (int)Math.Round(dotCx + dotR + 5f * scale);
            Rectangle textRect = new Rectangle(textX, 0, Math.Max(4, Width - textX - (int)Math.Round(8f * scale)), Height);
            TextRenderer.DrawText(g, Text, Font, textRect, inkColor,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }
    }

    internal sealed class AppleStepPills : Control
    {
        private readonly string[] steps;
        private readonly Timer slideTimer = new Timer { Interval = 16 };
        private int activeIndex;
        private float slidePosition;
        private int hoverIndex = -1;
        internal Action<int> StepClicked;
        internal Func<int, bool> CanClickStep;

        internal AppleStepPills(params string[] labels)
        {
            steps = labels ?? new string[0];
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Ui.MakeFont(8.8f, FontStyle.Bold, null);
            BackColor = Color.White;
            Margin = new Padding(8, 0, 4, 0);
            slideTimer.Tick += delegate { StepSlide(); };
            Disposed += delegate { slideTimer.Stop(); slideTimer.Dispose(); };
            MeasureSelf();
        }

        internal int StepsCount
        {
            get { return steps.Length; }
        }

        internal int ActiveIndex
        {
            get { return activeIndex; }
            set
            {
                int clamped = steps.Length == 0 ? 0 : Math.Max(0, Math.Min(steps.Length - 1, value));
                if (activeIndex == clamped && Math.Abs(slidePosition - clamped) < 0.01f) return;
                activeIndex = clamped;
                if (ApplePalette.CanAnimate(this))
                {
                    if (!slideTimer.Enabled) slideTimer.Start();
                }
                else
                {
                    slidePosition = clamped;
                    Invalidate();
                }
            }
        }

        private void MeasureSelf()
        {
            if (steps.Length == 0) { Size = new Size(0, 0); Visible = false; return; }
            float scale = ApplePalette.DeviceScale(this);
            int segWidth = 0;
            for (int i = 0; i < steps.Length; i++)
            {
                Size sz = TextRenderer.MeasureText((i + 1) + ". " + steps[i], Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                segWidth = Math.Max(segWidth, sz.Width + (int)Math.Round(24 * scale));
            }
            int w = segWidth * steps.Length + (int)Math.Round(8 * scale);
            int h = Math.Max((int)Math.Round(28 * scale), TextRenderer.MeasureText("测", Font).Height + (int)Math.Round(10 * scale));
            Size = new Size(w, h);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            MeasureSelf();
        }

        private void StepSlide()
        {
            if (IsDisposed || !ApplePalette.CanAnimate(this))
            {
                slidePosition = activeIndex;
                slideTimer.Stop();
                if (!IsDisposed) Invalidate();
                return;
            }
            slidePosition += (activeIndex - slidePosition) * 0.28f;
            if (Math.Abs(activeIndex - slidePosition) < 0.012f)
            {
                slidePosition = activeIndex;
                slideTimer.Stop();
            }
            Invalidate();
        }

        private int HitSegment(int x)
        {
            if (steps.Length == 0 || Width <= 6) return -1;
            int idx = (x - 3) * steps.Length / Math.Max(1, Width - 6);
            return idx >= 0 && idx < steps.Length ? idx : -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int idx = HitSegment(e.X);
            bool clickable = idx >= 0 && StepClicked != null && (CanClickStep == null || CanClickStep(idx));
            Cursor = clickable ? Cursors.Hand : Cursors.Default;
            if (hoverIndex != idx) { hoverIndex = idx; Invalidate(); }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (hoverIndex != -1) { hoverIndex = -1; Invalidate(); }
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left || StepClicked == null) return;
            int idx = HitSegment(e.X);
            if (idx >= 0 && (CanClickStep == null || CanClickStep(idx))) StepClicked(idx);
        }

        protected override void OnPaintBackground(PaintEventArgs pevent) { }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (steps.Length == 0) return;
            if (!slideTimer.Enabled) slidePosition = activeIndex;
            Graphics g = e.Graphics;
            Color outer = Parent != null ? Parent.BackColor : Color.White;
            g.Clear(outer);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);

            RectangleF track = new RectangleF(0.5f, 1f, Math.Max(6f, Width - 1.5f), Math.Max(6f, Height - 2.5f));
            using (GraphicsPath trackPath = Ui.RoundRect(track, track.Height / 2f))
            using (SolidBrush trackFill = new SolidBrush(Color.FromArgb(240, 241, 246)))
            using (Pen trackPen = new Pen(Color.FromArgb(228, 229, 236), 1f))
            {
                g.FillPath(trackFill, trackPath);
                g.DrawPath(trackPen, trackPath);
            }

            float pad = 2.5f * scale;
            float segW = (track.Width - pad * 2f) / steps.Length;
            float segH = track.Height - pad * 2f;
            float pillX = track.X + pad + segW * slidePosition;
            RectangleF activePill = new RectangleF(pillX, track.Y + pad, Math.Max(6f, segW), Math.Max(6f, segH));

            RectangleF shadowPill = new RectangleF(activePill.X, activePill.Y + 0.8f * scale, activePill.Width, activePill.Height);
            using (GraphicsPath sp = Ui.RoundRect(shadowPill, segH / 2f))
            using (SolidBrush sb = new SolidBrush(Color.FromArgb(22, 0, 0, 0)))
                g.FillPath(sb, sp);

            using (GraphicsPath ap = Ui.RoundRect(activePill, segH / 2f))
            using (SolidBrush ab = new SolidBrush(Color.White))
            using (Pen border = new Pen(Color.FromArgb(220, 224, 235), 1f))
            {
                g.FillPath(ab, ap);
                g.DrawPath(border, ap);
            }

            for (int i = 0; i < steps.Length; i++)
            {
                Rectangle cell = new Rectangle(
                    (int)Math.Round(track.X + pad + segW * i),
                    (int)Math.Round(track.Y + pad),
                    Math.Max(4, (int)Math.Round(segW)),
                    Math.Max(4, (int)Math.Round(segH)));
                bool isCurrent = i == activeIndex;
                bool isCompleted = i < activeIndex;
                string prefix = isCompleted ? "✓ " : (i + 1) + ". ";
                Color ink = isCurrent ? ApplePalette.Accent : (isCompleted ? ApplePalette.ReadyInk : (i == hoverIndex && StepClicked != null ? ApplePalette.Ink : ApplePalette.InkSecondary));
                TextRenderer.DrawText(g, prefix + steps[i], Font, cell, ink,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            }
        }
    }

    internal sealed class AppleBanner : AppleSurface
    {
        private readonly string glyphKind;
        private readonly Label titleLabel;
        private readonly Label subtitleLabel;
        private readonly TableLayoutPanel textStack;
        internal readonly AppleStepPills Steps;
        internal readonly AppleStatusBadge Status;
        private readonly TableLayoutPanel rightCluster;
        private Control accessoryControl;

        internal AppleBanner(string title, string subtitle, string iconGlyph, params string[] stepLabels)
        {
            glyphKind = iconGlyph ?? "workflow";
            CornerRadius = 12;
            Margin = new Padding(0, 0, 0, 8);
            Dock = DockStyle.Top;

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.White,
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
                BackColor = Color.White,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = Padding.Empty
            };
            textStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            textStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            textStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            titleLabel = new Label
            {
                Text = title ?? "",
                Font = Ui.MakeFont(10.5f, FontStyle.Bold, null),
                ForeColor = ApplePalette.Ink,
                AutoSize = true,
                Dock = DockStyle.Top,
                AutoEllipsis = true,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 0, 1)
            };
            subtitleLabel = new Label
            {
                Text = subtitle ?? "",
                Font = Ui.MakeFont(8.5f, FontStyle.Regular, null),
                ForeColor = ApplePalette.InkSecondary,
                AutoSize = true,
                Dock = DockStyle.Top,
                AutoEllipsis = true,
                BackColor = Color.White,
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
                BackColor = Color.White,
                Margin = Padding.Empty
            };
            rightCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rightCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rightCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            rightCluster.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            Steps = new AppleStepPills(stepLabels);
            Steps.Anchor = AnchorStyles.Right;
            Status = new AppleStatusBadge();
            Status.Anchor = AnchorStyles.Right;
            if (stepLabels != null && stepLabels.Length > 0) rightCluster.Controls.Add(Steps, 0, 0);
            rightCluster.Controls.Add(Status, 1, 0);

            grid.Controls.Add(textStack, 0, 0);
            grid.Controls.Add(rightCluster, 1, 0);
            Controls.Add(grid);

            ApplyBannerMetrics();
            HandleCreated += delegate { ApplyBannerMetrics(); };
            SizeChanged += delegate { UpdateStepVisibility(); };
        }

        private void ApplyBannerMetrics()
        {
            float s = ApplePalette.DeviceScale(this);
            Padding = new Padding((int)Math.Round(46 * s), (int)Math.Round(6 * s), (int)Math.Round(12 * s), (int)Math.Round(6 * s));
            Steps.Margin = new Padding((int)Math.Round(6 * s), 0, (int)Math.Round(8 * s), 0);
            Status.Margin = new Padding(0, 0, accessoryControl != null ? (int)Math.Round(8 * s) : (int)Math.Round(2 * s), 0);
            var presetBtn = accessoryControl as ApplePresetButton;
            if (presetBtn != null) presetBtn.MeasureSelf();
            if (accessoryControl != null) accessoryControl.Margin = new Padding(0, 0, (int)Math.Round(2 * s), 0);
            int textH = titleLabel.PreferredHeight + subtitleLabel.PreferredHeight + (int)Math.Round(14 * s);
            int rightH = Math.Max(Status.Height, accessoryControl != null ? accessoryControl.Height : 0) + (int)Math.Round(14 * s);
            int minH = Math.Max((int)Math.Round(46 * s), Math.Max(textH, rightH));
            if (Height < minH) Height = minH;
            UpdateStepVisibility();
        }

        private void UpdateStepVisibility()
        {
            if (Steps != null && Steps.StepsCount > 0 && ClientSize.Width > 0)
            {
                float s = ApplePalette.DeviceScale(this);
                int neededWithoutSteps = Status.Width + (accessoryControl != null ? accessoryControl.Width + (int)Math.Round(12 * s) : 0) + (int)Math.Round(260 * s);
                Steps.Visible = ClientSize.Width >= neededWithoutSteps + Steps.Width;
            }
            int textAvail = Math.Max(80, ClientSize.Width - Padding.Horizontal - rightCluster.PreferredSize.Width - 12);
            titleLabel.MaximumSize = new Size(textAvail, titleLabel.PreferredHeight + 4);
            subtitleLabel.MaximumSize = new Size(textAvail, subtitleLabel.PreferredHeight + 4);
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
            BatchFormStyle.Secondary(accessory as RoundedButton ?? new RoundedButton());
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

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = ApplePalette.Scale(g);
            float box = 30f * scale;
            float bx = 10f * scale;
            float by = (Height - box) / 2f;
            RectangleF iconRect = new RectangleF(bx, by, box, box);
            using (GraphicsPath badgePath = Ui.RoundRect(iconRect, 8.5f * scale))
            using (LinearGradientBrush grad = new LinearGradientBrush(
                iconRect, Color.FromArgb(28, 142, 255), ApplePalette.Accent, LinearGradientMode.ForwardDiagonal))
            {
                g.FillPath(grad, badgePath);
            }
            DrawGlyph(g, iconRect, scale);
        }

        private void DrawGlyph(Graphics g, RectangleF r, float s)
        {
            using (Pen pen = new Pen(Color.White, Math.Max(1.4f, 1.6f * s)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                float cx = r.X + r.Width / 2f;
                float cy = r.Y + r.Height / 2f;
                if (glyphKind == "template")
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

    internal static class AppleGridEnhancer
    {
        private sealed class HoverState
        {
            internal int HoveredRow = -1;
            internal HashSet<string> StatusColumns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        }

        private static readonly ConditionalWeakTable<DataGridView, HoverState> states = new ConditionalWeakTable<DataGridView, HoverState>();

        internal static void Attach(DataGridView grid, params string[] statusColumns)
        {
            if (grid == null) return;
            HoverState existing;
            if (states.TryGetValue(grid, out existing))
            {
                if (statusColumns != null) foreach (string c in statusColumns) if (!string.IsNullOrEmpty(c)) existing.StatusColumns.Add(c);
                return;
            }
            HoverState state = new HoverState();
            if (statusColumns != null) foreach (string c in statusColumns) if (!string.IsNullOrEmpty(c)) state.StatusColumns.Add(c);
            states.Add(grid, state);

            grid.ColumnHeadersDefaultCellStyle.BackColor = ApplePalette.GridHeader;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = ApplePalette.GridHeader;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(81, 81, 86);
            grid.DefaultCellStyle.SelectionBackColor = ApplePalette.GridSelectBack;
            grid.DefaultCellStyle.SelectionForeColor = ApplePalette.GridSelectInk;
            grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(250, 250, 252);
            grid.GridColor = ApplePalette.RowDivider;

            grid.CellMouseEnter += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex == state.HoveredRow) return;
                int old = state.HoveredRow;
                state.HoveredRow = e.RowIndex;
                if (old >= 0 && old < grid.RowCount) grid.InvalidateRow(old);
                if (e.RowIndex >= 0 && e.RowIndex < grid.RowCount) grid.InvalidateRow(e.RowIndex);
            };
            grid.CellMouseLeave += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (state.HoveredRow < 0) return;
                int old = state.HoveredRow;
                state.HoveredRow = -1;
                if (old >= 0 && old < grid.RowCount) grid.InvalidateRow(old);
            };
            grid.MouseLeave += delegate
            {
                if (state.HoveredRow < 0) return;
                int old = state.HoveredRow;
                state.HoveredRow = -1;
                if (old >= 0 && old < grid.RowCount) grid.InvalidateRow(old);
            };
            grid.RowsRemoved += delegate { state.HoveredRow = -1; };

            grid.RowPrePaint += delegate(object sender, DataGridViewRowPrePaintEventArgs e)
            {
                if (e.RowIndex < 0 || e.RowIndex >= grid.RowCount) return;
                DataGridViewRow row = grid.Rows[e.RowIndex];
                if (row.Selected) return;
                Color target = e.RowIndex == state.HoveredRow
                    ? ApplePalette.GridHover
                    : (e.RowIndex % 2 == 1 ? Color.FromArgb(250, 250, 252) : Color.White);
                if (row.DefaultCellStyle.BackColor != target)
                    row.DefaultCellStyle.BackColor = target;
            };

            grid.CellPainting += delegate(object sender, DataGridViewCellPaintingEventArgs e)
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 0 || e.ColumnIndex >= grid.Columns.Count) return;
                DataGridViewColumn col = grid.Columns[e.ColumnIndex];
                if (col is DataGridViewComboBoxColumn || col is DataGridViewCheckBoxColumn) return;
                bool isStatus = state.StatusColumns.Contains(col.Name) || state.StatusColumns.Contains(col.HeaderText);
                if (!isStatus) return;
                string raw = Convert.ToString(e.FormattedValue ?? "").Trim();
                if (raw.Length == 0 || raw == "—") return;

                AppleTone tone;
                if (!ClassifyStatus(raw, out tone)) return;

                e.PaintBackground(e.CellBounds, (e.State & DataGridViewElementStates.Selected) != 0);
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                float scale = ApplePalette.Scale(g);

                Color pillBack, pillBorder, pillInk;
                switch (tone)
                {
                    case AppleTone.Ready:
                        pillBack = ApplePalette.ReadyBack; pillBorder = ApplePalette.ReadyBorder; pillInk = ApplePalette.ReadyInk; break;
                    case AppleTone.Active:
                        pillBack = ApplePalette.ActiveBack; pillBorder = ApplePalette.ActiveBorder; pillInk = ApplePalette.ActiveInk; break;
                    case AppleTone.Warning:
                        pillBack = ApplePalette.WarnBack; pillBorder = ApplePalette.WarnBorder; pillInk = ApplePalette.WarnInk; break;
                    case AppleTone.Danger:
                        pillBack = ApplePalette.DangerBack; pillBorder = ApplePalette.DangerBorder; pillInk = ApplePalette.DangerInk; break;
                    default:
                        pillBack = ApplePalette.NeutralBack; pillBorder = ApplePalette.NeutralBorder; pillInk = ApplePalette.NeutralInk; break;
                }

                Font badgeFont = Ui.MakeFont(8.8f, FontStyle.Bold, e.CellStyle.Font ?? grid.Font);
                try
                {
                    Size measured = TextRenderer.MeasureText(g, raw, badgeFont, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                    int maxPillW = Math.Max(28, e.CellBounds.Width - (int)Math.Round(12 * scale));
                    int pillW = Math.Min(maxPillW, measured.Width + (int)Math.Round(18 * scale));
                    int pillH = Math.Min(Math.Max(18, e.CellBounds.Height - (int)Math.Round(8 * scale)), (int)Math.Round(22 * scale));
                    float px = e.CellBounds.X + (int)Math.Round(6 * scale);
                    float py = e.CellBounds.Y + (e.CellBounds.Height - pillH) / 2f;
                    RectangleF rect = new RectangleF(px, py, pillW, pillH);

                    using (GraphicsPath path = Ui.RoundRect(rect, pillH / 2f))
                    using (SolidBrush brush = new SolidBrush(pillBack))
                    using (Pen pen = new Pen(pillBorder, 1f))
                    {
                        g.FillPath(brush, path);
                        g.DrawPath(pen, path);
                    }

                    Rectangle textRect = new Rectangle(
                        (int)Math.Round(rect.X + 7f * scale),
                        (int)Math.Round(rect.Y),
                        Math.Max(4, (int)Math.Round(rect.Width - 14f * scale)),
                        Math.Max(4, (int)Math.Round(rect.Height)));
                    TextRenderer.DrawText(g, raw, badgeFont, textRect, pillInk,
                        TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
                }
                finally
                {
                    badgeFont.Dispose();
                }
                e.Handled = true;
            };
        }

        private static bool ClassifyStatus(string text, out AppleTone tone)
        {
            if (text.StartsWith("通过", StringComparison.Ordinal) ||
                text == "已生成" || text == "已交付" || text == "已输出" || text == "预检通过" ||
                text.StartsWith("完成", StringComparison.Ordinal) || text == "合并")
            {
                tone = text == "合并" ? AppleTone.Active : AppleTone.Ready;
                return true;
            }
            if (text == "单体")
            {
                tone = AppleTone.Neutral;
                return true;
            }
            if (text.StartsWith("阻止", StringComparison.Ordinal) ||
                text.StartsWith("失败", StringComparison.Ordinal) ||
                text.StartsWith("未找到", StringComparison.Ordinal) ||
                text.StartsWith("已停止", StringComparison.Ordinal) ||
                text.StartsWith("中止", StringComparison.Ordinal) ||
                text.Contains("重复") || text.Contains("错误"))
            {
                tone = AppleTone.Danger;
                return true;
            }
            if (text.StartsWith("正在", StringComparison.Ordinal) ||
                text == "执行中" || text == "预检中")
            {
                tone = AppleTone.Active;
                return true;
            }
            if (text.StartsWith("待", StringComparison.Ordinal) ||
                text == "等待" || text == "已还原" || text.StartsWith("已有文件", StringComparison.Ordinal) ||
                text.StartsWith("已取消", StringComparison.Ordinal) || text.Contains("警告"))
            {
                tone = text.Contains("警告") || text.StartsWith("已有文件", StringComparison.Ordinal) ? AppleTone.Warning : AppleTone.Neutral;
                return true;
            }
            tone = AppleTone.Neutral;
            return false;
        }
    }
}
