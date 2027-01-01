using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    public partial class Connect
    {
        internal static void PresentAccountWindow(Form form)
        {
            IntPtr handle = GetHostWindowHandle();
            Ui.Present(form, handle == IntPtr.Zero ? null : new WindowWrapper(handle));
        }
    }

    // Run Ribbon callbacks on the host STA. Each host performs its own background
    // startup check for the usage ledger.
    internal static class AddinAccount
    {
        private static volatile AddinLocalState current;
        private static AddinLocalState local;
        private static Action refresh;
        private static System.Windows.Forms.Timer timer;
        private static CancellationTokenSource lifetime;
        private static Task<bool> checking;
        private static string checkingGeneration, blockedGeneration;
        private static DateTime nextCheck, stamp;
        private static bool started, unlocked, readFailed;
        private static AddinAccountForm window;
        internal static AddinAccountService Service { get; private set; }
        internal static bool Offline { get; private set; }
        internal static bool IsLoggedIn
        {
            get { var state = current; return state != null && state.CanUse(DateTime.UtcNow); }
        }
        internal static string Tooltip
        {
            get
            {
                var state = current;
                if (state == null || !state.CanUse(DateTime.UtcNow)) return "未登录，使用官网账号登录两款加载项";
                return state.DisplayName + (Offline ? " · 已登录，离线使用中" : " · 已登录");
            }
        }
        internal static void Start(Action invalidate)
        {
            if (timer != null) return;
            refresh = invalidate;
            lifetime = new CancellationTokenSource();
            timer = new System.Windows.Forms.Timer { Interval = 1000 };
            timer.Tick += delegate { Poll(); };
            timer.Start();
            Poll();
        }
        internal static void Stop()
        {
            if (timer != null) { timer.Dispose(); timer = null; }
            if (lifetime != null) { lifetime.Cancel(); lifetime.Dispose(); lifetime = null; }
            if (window != null) window.Close();
            current = local = null;
            checking = null;
            checkingGeneration = blockedGeneration = null;
            Service = null;
            refresh = null;
            Offline = started = unlocked = readFailed = false;
        }
        private static void BeginCheck(bool startup)
        {
            var token = lifetime.Token;
            var service = Service;
            var state = local;
            checkingGeneration = state.Generation;
            nextCheck = DateTime.UtcNow.AddMinutes(60);
            checking = Task.Run(() => service.CheckAsync(state, startup, token));
        }
        internal static void Retry()
        {
            if (checking == null && local != null && local.SignedIn) BeginCheck(false);
        }
        internal static void Poll(bool force = false)
        {
            if (timer == null) return;
            try
            {
                if (Service == null)
                    Service = new AddinAccountService(AddinAccountStore.Open(), AddinAccountHttp.Send);
                var previous = local;
                bool completed = checking != null && checking.IsCompleted;
                var modified = Service.Store.LastWrite;
                if (force || completed || previous == null || modified != stamp)
                {
                    local = Service.Store.Load();
                    stamp = modified;
                    readFailed = false;
                }
                string warning = null;
                if (previous == null || previous.Generation != local.Generation)
                {
                    if (previous != null && previous.SignedIn && local.Revoked)
                        warning = "该设备的登录已失效，请重新登录。";
                    Offline = false;
                    nextCheck = DateTime.UtcNow.AddMinutes(60);
                    blockedGeneration = null;
                    if (previous == null && local.SignedIn && (checking == null || checkingGeneration == local.Generation))
                    {
                        // A remembered login is usable only after an online response or
                        // an actual connectivity failure within the offline grace period.
                        blockedGeneration = local.Generation;
                        if (checking == null) BeginCheck(!started);
                    }
                    started = true;
                }
                if (completed)
                {
                    var error = checking.IsFaulted ? checking.Exception.GetBaseException() : null;
                    bool same = checkingGeneration == local.Generation;
                    if (same)
                    {
                        Offline = error == null && !checking.IsCanceled && !checking.Result;
                        blockedGeneration = error == null && !checking.IsCanceled ? null : local.Generation;
                        if (error != null || checking.IsCanceled)
                            warning = error is AddinAccountError ? error.Message : "无法读取登录状态，请重新联网校验。";
                    }
                    else if (warning != null && error is AddinAccountError) warning = error.Message;
                    checking = null;
                    checkingGeneration = null;
                }
                var old = current;
                current = blockedGeneration == local.Generation ? null : local;
                if (current != null && current.SignedIn && !IsLoggedIn && (unlocked || old == null || completed))
                    warning = "登录校验已过期，请联网后点击「登录账号」重新校验。";
                if (checking == null && local.SignedIn && DateTime.UtcNow >= nextCheck)
                    BeginCheck(false);
                if (old != current || unlocked != IsLoggedIn || completed)
                {
                    unlocked = IsLoggedIn;
                    if (window != null) window.Synchronize(local);
                    refresh();
                }
                if (warning != null) UiDialog.Show(warning, "加载项账号", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch (Exception error)
            {
                // A missing profile or unreadable local state must not crash the WPS startup path.
                current = local = null;
                if (unlocked)
                {
                    unlocked = false;
                    try { refresh(); } catch (Exception) { }
                }
                if (!readFailed || force) Connect.Log("登录状态暂不可用 " + error.GetType().Name);
                readFailed = true;
            }
        }
        internal static void Show()
        {
            try
            {
                Poll(true);
                if (local == null) throw new AddinAccountError("无法读取本机设备或保存登录，请检查 Windows 用户目录。");
                if (window != null && !window.IsDisposed) { Ui.Raise(window); return; }
                window = new AddinAccountForm(false);
                window.FormClosed += delegate { window = null; };
                Connect.PresentAccountWindow(window);
            }
            catch (Exception error)
            {
                Connect.Log("账号窗口打开失败 " + error.GetType().Name);
                UiDialog.Show(error is AddinAccountError ? error.Message : "无法打开账号窗口，请重试。",
                    "加载项账号", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }

    // Ice-blue palette and GDI+ helpers for the FinAxis account window.
    // Field surfaces use #FEFFFF rather than pure white so Ui.BindEditors leaves them alone.
    internal static class AccountPalette
    {
        internal static readonly Color PageBg = Color.FromArgb(243, 247, 255);
        internal static readonly Color FieldBg = Color.FromArgb(254, 255, 255);
        internal static readonly Color SoftBg = Color.FromArgb(237, 243, 252);
        internal static readonly Color Line = Color.FromArgb(216, 228, 246);
        internal static readonly Color LineHover = Color.FromArgb(168, 192, 232);
        internal static readonly Color Accent = Color.FromArgb(37, 99, 235);
        internal static readonly Color AccentDeep = Color.FromArgb(29, 88, 205);
        internal static readonly Color PrimaryTop = Color.FromArgb(47, 111, 237);
        internal static readonly Color PrimaryBottom = Color.FromArgb(29, 88, 205);
        internal static readonly Color Ink = Color.FromArgb(18, 35, 71);
        internal static readonly Color Ink2 = Color.FromArgb(77, 98, 133);
        internal static readonly Color Ink3 = Color.FromArgb(132, 150, 181);
        internal static readonly Color Mint = Color.FromArgb(16, 155, 113);
        internal static readonly Color Amber = Color.FromArgb(200, 120, 0);
        internal static readonly Color Danger = Color.FromArgb(217, 58, 85);

        internal static readonly bool MotionEnabled = ReadMotionSetting();
        private static readonly Dictionary<string, Font> SharedFonts = new Dictionary<string, Font>();

        private static bool ReadMotionSetting()
        {
            try
            {
                bool enabled = true;
                return SystemParametersInfo(0x103E, 0, ref enabled, 0) ? enabled : true;
            }
            catch (Exception) { return true; }
        }

        [DllImport("user32.dll")]
        private static extern bool SystemParametersInfo(int action, int param, ref bool value, int flags);

        // Shared font instances for drawing only; callers never dispose them.
        internal static Font Font(float size, FontStyle style)
        {
            string key = size.ToString("0.##", CultureInfo.InvariantCulture) + ":" + ((int)style).ToString(CultureInfo.InvariantCulture);
            lock (SharedFonts)
            {
                Font f;
                if (!SharedFonts.TryGetValue(key, out f))
                {
                    f = Ui.MakeFont(size, style, null);
                    SharedFonts[key] = f;
                }
                return f;
            }
        }

        internal static float Lerp(float a, float b, float t) { return a + (b - a) * Math.Max(0f, Math.Min(1f, t)); }
        internal static Color Mix(Color a, Color b, float t)
        {
            t = Math.Max(0f, Math.Min(1f, t));
            return Color.FromArgb((int)Math.Round(Lerp(a.A, b.A, t)),
                (int)Math.Round(Lerp(a.R, b.R, t)), (int)Math.Round(Lerp(a.G, b.G, t)), (int)Math.Round(Lerp(a.B, b.B, t)));
        }
        internal static Color Alpha(Color c, float alpha)
        { return Color.FromArgb((int)Math.Round(255f * Math.Max(0f, Math.Min(1f, alpha))), c.R, c.G, c.B); }

        internal static float EaseOutCubic(float t)
        { t = Math.Max(0f, Math.Min(1f, t)); float u = 1f - t; return 1f - u * u * u; }
        internal static float EaseOutBack(float t)
        {
            t = Math.Max(0f, Math.Min(1f, t));
            float c1 = 1.70158f, c3 = c1 + 1f, u = t - 1f;
            return 1f + c3 * u * u * u + c1 * u * u;
        }
        internal static float ShakeOffset(float progress, float amplitude)
        {
            if (progress <= 0f || progress >= 1f) return 0f;
            return (float)(-amplitude * Math.Exp(-6.5 * progress) * Math.Sin(progress * 22.0));
        }

        internal static GraphicsPath RoundPath(RectangleF r, float radius)
        {
            var path = new GraphicsPath();
            float d = Math.Min(radius * 2f, Math.Min(r.Width, r.Height));
            if (d <= 0.5f) { path.AddRectangle(r); path.CloseFigure(); return path; }
            path.AddArc(r.Left, r.Top, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        internal static void FillRound(Graphics g, RectangleF r, float radius, Color color)
        {
            if (r.Width <= 0 || r.Height <= 0) return;
            using (var path = RoundPath(r, radius))
            using (var brush = new SolidBrush(color)) g.FillPath(brush, path);
        }

        internal static void StrokeRound(Graphics g, RectangleF r, float radius, Color color, float width)
        {
            if (r.Width <= 0 || r.Height <= 0) return;
            using (var path = RoundPath(r, radius))
            using (var pen = new Pen(color, Math.Max(0.6f, width))) { pen.LineJoin = LineJoin.Round; g.DrawPath(pen, path); }
        }

        internal static void DrawCheck(Graphics g, RectangleF box, Color color, float thickness, float progress)
        {
            if (progress <= 0.01f) return;
            PointF a = new PointF(box.Left + box.Width * 0.22f, box.Top + box.Height * 0.52f);
            PointF b = new PointF(box.Left + box.Width * 0.43f, box.Top + box.Height * 0.72f);
            PointF c = new PointF(box.Left + box.Width * 0.79f, box.Top + box.Height * 0.29f);
            using (var pen = new Pen(color, thickness) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                float first = Math.Min(1f, progress / 0.42f);
                if (first > 0f)
                    g.DrawLine(pen, a, PointF.Add(a, new SizeF((b.X - a.X) * first, (b.Y - a.Y) * first)));
                float second = Math.Max(0f, Math.Min(1f, (progress - 0.42f) / 0.58f));
                if (second > 0f)
                    g.DrawLine(pen, b, PointF.Add(b, new SizeF((c.X - b.X) * second, (c.Y - b.Y) * second)));
            }
        }

        internal static void DrawEye(Graphics g, RectangleF box, float openT, Color color)
        {
            using (var pen = new Pen(color, Math.Max(1.4f, box.Width * 0.08f)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                float cx = box.Left + box.Width / 2f, cy = box.Top + box.Height / 2f;
                if (openT > 0.05f)
                {
                    float halfW = box.Width * 0.44f, halfH = box.Height * 0.30f * openT;
                    using (var path = new GraphicsPath())
                    {
                        path.AddBezier(new PointF(cx - halfW, cy), new PointF(cx - halfW * 0.45f, cy - halfH * 1.5f),
                            new PointF(cx + halfW * 0.45f, cy - halfH * 1.5f), new PointF(cx + halfW, cy));
                        path.AddBezier(new PointF(cx + halfW, cy), new PointF(cx + halfW * 0.45f, cy + halfH * 1.5f),
                            new PointF(cx - halfW * 0.45f, cy + halfH * 1.5f), new PointF(cx - halfW, cy));
                        g.DrawPath(pen, path);
                    }
                    if (openT > 0.45f)
                    {
                        float r = box.Width * 0.13f * openT;
                        using (var brush = new SolidBrush(Alpha(color, (openT - 0.45f) / 0.55f)))
                            g.FillEllipse(brush, cx - r, cy - r, r * 2f, r * 2f);
                    }
                }
                float closedA = 1f - openT;
                if (closedA > 0.03f)
                {
                    using (var lp = new Pen(Alpha(color, closedA), pen.Width) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    {
                        using (var path = new GraphicsPath())
                        {
                            float w = box.Width * 0.42f;
                            path.AddBezier(new PointF(cx - w, cy - box.Height * 0.08f), new PointF(cx - w * 0.4f, cy + box.Height * 0.32f),
                                new PointF(cx + w * 0.4f, cy + box.Height * 0.32f), new PointF(cx + w, cy - box.Height * 0.08f));
                            g.DrawPath(lp, path);
                        }
                        float lx = box.Width * 0.26f, ly = box.Height * 0.14f;
                        g.DrawLine(lp, cx - lx, cy + ly * 0.7f, cx - lx * 1.15f, cy + ly * 1.5f);
                        g.DrawLine(lp, cx, cy + ly, cx, cy + ly * 1.8f);
                        g.DrawLine(lp, cx + lx, cy + ly * 0.7f, cx + lx * 1.15f, cy + ly * 1.5f);
                    }
                }
            }
        }

        internal static GraphicsPath StarPath(float cx, float cy, float outer, float inner)
        {
            var p = new GraphicsPath();
            p.AddBezier(new PointF(cx, cy - outer), new PointF(cx + (outer - inner) * 0.28f, cy - inner * 0.95f),
                new PointF(cx + inner * 0.32f, cy - inner * 0.32f), new PointF(cx + outer * 0.88f, cy));
            p.AddBezier(new PointF(cx + outer * 0.88f, cy), new PointF(cx + inner * 0.32f, cy + inner * 0.32f),
                new PointF(cx + (outer - inner) * 0.28f, cy + inner * 0.95f), new PointF(cx, cy + outer));
            p.AddBezier(new PointF(cx, cy + outer), new PointF(cx - (outer - inner) * 0.28f, cy + inner * 0.95f),
                new PointF(cx - inner * 0.32f, cy + inner * 0.32f), new PointF(cx - outer * 0.88f, cy));
            p.AddBezier(new PointF(cx - outer * 0.88f, cy), new PointF(cx - inner * 0.32f, cy - inner * 0.32f),
                new PointF(cx - (outer - inner) * 0.28f, cy - inner * 0.95f), new PointF(cx, cy - outer));
            p.CloseFigure();
            return p;
        }

        internal static void DrawBrandMark(Graphics g, RectangleF dest)
        {
            float u = dest.Width / 64f;
            GraphicsState state = g.Save();
            try
            {
                g.TranslateTransform(dest.Left, dest.Top);
                g.ScaleTransform(u, u);
                RectangleF full = new RectangleF(0, 0, 64, 64);
                using (var path = RoundPath(full, 16f))
                using (var grad = new LinearGradientBrush(new PointF(0, 0), new PointF(54, 64), Color.FromArgb(88, 138, 255), Color.FromArgb(21, 31, 97)))
                {
                    grad.InterpolationColors = new ColorBlend(3)
                    {
                        Colors = new[] { Color.FromArgb(88, 138, 255), Color.FromArgb(48, 77, 199), Color.FromArgb(21, 31, 97) },
                        Positions = new[] { 0f, 0.56f, 1f }
                    };
                    g.FillPath(grad, path);
                }
                StrokeRound(g, new RectangleF(1.5f, 1.5f, 61, 61), 14.5f, Color.FromArgb(56, 255, 255, 255), 1.5f);
                using (var cross = new Pen(Color.FromArgb(140, 255, 255, 255), 1.8f))
                {
                    g.DrawLine(cross, 32, 6, 32, 58);
                    g.DrawLine(cross, 7, 32, 57, 32);
                }
                GraphicsState saved = g.Save();
                g.TranslateTransform(31.5f, 32f);
                g.RotateTransform(-38f);
                using (var orbit = new Pen(Color.FromArgb(205, 255, 255, 255), 3.3f))
                    g.DrawEllipse(orbit, -24f, -10.5f, 48f, 21f);
                g.Restore(saved);
                using (var white = new SolidBrush(Color.White))
                {
                    g.FillEllipse(white, 50f - 3.5f, 17.2f - 3.5f, 7f, 7f);
                    using (var star = StarPath(32, 32, 17f, 4.2f)) g.FillPath(white, star);
                }
            }
            finally { g.Restore(state); }
        }

        internal static Icon CreateBrandIcon()
        {
            int[] sizes = { 16, 32, 48 };
            var pngs = new List<byte[]>();
            foreach (int size in sizes)
            {
                using (var bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb))
                {
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.Clear(Color.Transparent);
                        DrawBrandMark(g, new RectangleF(0, 0, size, size));
                    }
                    using (var ms = new MemoryStream()) { bmp.Save(ms, ImageFormat.Png); pngs.Add(ms.ToArray()); }
                }
            }
            using (var ms = new MemoryStream())
            using (var w = new BinaryWriter(ms))
            {
                w.Write((ushort)0); w.Write((ushort)1); w.Write((ushort)pngs.Count);
                int offset = 6 + 16 * pngs.Count;
                for (int i = 0; i < pngs.Count; i++)
                {
                    int sz = sizes[i];
                    w.Write((byte)(sz >= 256 ? 0 : sz)); w.Write((byte)(sz >= 256 ? 0 : sz));
                    w.Write((byte)0); w.Write((byte)0); w.Write((ushort)1); w.Write((ushort)32);
                    w.Write(pngs[i].Length); w.Write(offset); offset += pngs[i].Length;
                }
                foreach (byte[] bytes in pngs) w.Write(bytes);
                ms.Position = 0;
                using (var icon = new Icon(ms)) return (Icon)icon.Clone();
            }
        }
    }

    internal sealed class FinAxisBrandMark : Control
    {
        internal FinAxisBrandMark()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            TabStop = false;
            Size = new Size(40, 40);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.Clear(Parent != null ? Parent.BackColor : BackColor);
            float side = Math.Min(Width, Height);
            AccountPalette.DrawBrandMark(e.Graphics, new RectangleF((Width - side) / 2f, (Height - side) / 2f, side, side));
        }
    }

    // Rounded field with floating label, focus halo, eye toggle and error shake.
    internal sealed class FloatingInputField : Control
    {
        internal readonly TextBox Input;
        private readonly string labelText;
        private readonly bool passwordMode;
        private bool showPassword, eyeHover, fieldHover, hasError;
        private float labelT, focusT, hoverT, eyeT, errLineT, eyeTarget;
        private int shakeHomeLeft, shakeElapsed;
        private bool shaking;
        private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 15 };
        private readonly Stopwatch clock = new Stopwatch();
        private long lastTickMs;

        internal event EventHandler ValueChangedByUser;

        internal string Value
        {
            get { return Input.Text; }
            set { Input.Text = value; UpdateLabelTarget(false); }
        }

        internal FloatingInputField(string label, bool isPassword)
        {
            labelText = label;
            passwordMode = isPassword;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            Cursor = Cursors.IBeam;
            Size = new Size(322, 60);

            Input = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = AccountPalette.FieldBg,
                ForeColor = AccountPalette.Ink,
                Font = AccountPalette.Font(10.5f, FontStyle.Regular),
                MaxLength = isPassword ? 1024 : 254,
                UseSystemPasswordChar = isPassword,
                AccessibleName = label,
                ImeMode = ImeMode.On
            };
            Input.GotFocus += delegate { UpdateLabelTarget(true); };
            Input.LostFocus += delegate { UpdateLabelTarget(true); };
            Input.TextChanged += delegate
            {
                if (hasError) ClearError();
                UpdateLabelTarget(true);
                var handler = ValueChangedByUser;
                if (handler != null) handler(this, EventArgs.Empty);
            };
            Controls.Add(Input);
            timer.Tick += OnTick;
            PositionInput();
        }

        private bool focused { get { return Input.Focused; } }
        private float focusTarget() { return focused && !hasError ? 1f : 0f; }
        private float labelTarget() { return focused || Input.TextLength > 0 ? 1f : 0f; }

        private void UpdateLabelTarget(bool animate)
        {
            if (!AccountPalette.MotionEnabled || !animate)
            {
                labelT = labelTarget(); focusT = focusTarget(); errLineT = hasError ? 1f : 0f; eyeT = eyeTarget;
                Invalidate();
                return;
            }
            StartTimer();
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }
        private RectangleF InnerRect
        {
            get
            {
                int m = P(4);
                return new RectangleF(m, m, Math.Max(20, Width - 2 * m), Math.Max(20, Height - 2 * m));
            }
        }
        private Rectangle EyeRect
        {
            get
            {
                int size = P(34);
                RectangleF inner = InnerRect;
                return new Rectangle((int)(inner.Right - P(8) - size), (int)(inner.Top + (inner.Height - size) / 2), size, size);
            }
        }

        private void PositionInput()
        {
            if (Input == null) return;
            RectangleF inner = InnerRect;
            int eyeSpace = passwordMode ? P(44) : 0;
            int x = (int)Math.Round(inner.Left + P(15));
            int y = (int)Math.Round(inner.Top + P(27));
            int w = (int)Math.Round(inner.Width - P(30) - eyeSpace);
            int h = Math.Max(P(18), (int)Math.Round(inner.Bottom - P(5) - y));
            Input.SetBounds(x, y, Math.Max(40, w), h);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            PositionInput();
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled) return;
            if (passwordMode && EyeRect.Contains(e.Location)) { ToggleEye(); return; }
            Input.Focus();
        }
        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); fieldHover = true; StartTimer(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); fieldHover = false; eyeHover = false; StartTimer(); }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            bool insideEye = passwordMode && EyeRect.Contains(e.Location);
            if (insideEye != eyeHover) { eyeHover = insideEye; Cursor = insideEye ? Cursors.Hand : Cursors.IBeam; Invalidate(); }
        }

        private void ToggleEye()
        {
            showPassword = !showPassword;
            Input.UseSystemPasswordChar = !showPassword;
            eyeTarget = showPassword ? 1f : 0f;
            Input.Focus();
            if (!AccountPalette.MotionEnabled) eyeT = eyeTarget;
            StartTimer();
        }

        internal void ClearError()
        {
            hasError = false;
            UpdateLabelTarget(true);
            StartTimer();
        }

        internal void ShowError(bool shake, bool clearText)
        {
            hasError = true;
            if (clearText) Input.Clear();
            if (shake && AccountPalette.MotionEnabled)
            {
                if (!shaking) { shakeHomeLeft = Left; }
                shaking = true;
                shakeElapsed = 0;
                clock.Restart();
                lastTickMs = 0;
            }
            if (!AccountPalette.MotionEnabled) errLineT = 1f;
            StartTimer();
            Invalidate();
        }

        // Immediate visual states for inert previews and deterministic screenshots.
        internal void SetVisualState(bool hasValueFocus, bool error)
        {
            timer.Stop();
            shaking = false;
            hasError = error;
            labelT = hasValueFocus || Input.TextLength > 0 ? 1f : 0f;
            focusT = hasValueFocus && !error ? 1f : 0f;
            hoverT = hasValueFocus ? 1f : 0f;
            eyeT = eyeTarget;
            errLineT = error ? 1f : 0f;
            PositionInput();
            Invalidate();
        }

        private void StartTimer()
        {
            if (AccountPalette.MotionEnabled)
            {
                if (!timer.Enabled) { clock.Start(); lastTickMs = clock.ElapsedMilliseconds; timer.Start(); }
            }
            else
            {
                labelT = labelTarget(); focusT = focusTarget(); errLineT = hasError ? 1f : 0f; eyeT = eyeTarget;
                timer.Stop(); Invalidate();
            }
        }

        private void OnTick(object sender, EventArgs e)
        {
            long now = clock.ElapsedMilliseconds;
            float dt = Math.Min(0.05f, Math.Max(0.001f, (now - lastTickMs) / 1000f));
            lastTickMs = now;

            float lt = labelTarget();
            labelT = Approach(labelT, lt, dt, 0.20f);
            float ft = focusTarget();
            focusT = Approach(focusT, ft, dt, 0.18f);
            float ht = fieldHover || focused ? 1f : 0f;
            hoverT = Approach(hoverT, ht, dt, 0.16f);
            eyeT = Approach(eyeT, eyeTarget, dt, 0.24f);
            errLineT = Approach(errLineT, hasError ? 1f : 0f, dt, 0.32f);

            if (shaking)
            {
                shakeElapsed += (int)Math.Max(1f, dt * 1000f);
                float p = shakeElapsed / 450f;
                if (p >= 1f)
                {
                    shaking = false;
                    Left = shakeHomeLeft;
                    PositionInput();
                }
                else
                {
                    int dx = (int)Math.Round(AccountPalette.ShakeOffset(p, 7.5f));
                    Left = shakeHomeLeft + dx;
                }
            }

            bool settled = Math.Abs(labelT - lt) < 0.004f && Math.Abs(focusT - ft) < 0.004f &&
                Math.Abs(hoverT - ht) < 0.004f && Math.Abs(eyeT - eyeTarget) < 0.004f &&
                Math.Abs(errLineT - (hasError ? 1f : 0f)) < 0.01f && !shaking;
            if (settled)
            {
                labelT = lt; focusT = ft; hoverT = ht; eyeT = eyeTarget; errLineT = hasError ? 1f : 0f;
                timer.Stop();
            }
            Invalidate();
        }

        private static float Approach(float current, float target, float dt, float duration)
        {
            if (Math.Abs(target - current) < 0.002f) return target;
            float next = current + Math.Sign(target - current) * (dt / duration);
            return (target > current) ? Math.Min(target, next) : Math.Max(target, next);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);

            RectangleF inner = InnerRect;
            if (focusT > 0.01f && !hasError)
                AccountPalette.FillRound(g, RectangleF.Inflate(inner, P(4) * focusT, P(4) * focusT), P(15), AccountPalette.Alpha(AccountPalette.Accent, 0.13f * focusT));

            Color bg = hasError ? AccountPalette.Mix(AccountPalette.FieldBg, AccountPalette.Danger, 0.035f) : AccountPalette.FieldBg;
            AccountPalette.FillRound(g, inner, P(12), bg);

            Color borderColor = hasError ? AccountPalette.Mix(AccountPalette.Line, AccountPalette.Danger, 0.75f) :
                focusT > 0.5f ? AccountPalette.Accent : AccountPalette.Mix(AccountPalette.Line, AccountPalette.LineHover, hoverT);
            AccountPalette.StrokeRound(g, inner, P(12), borderColor, focusT > 0.5f && !hasError ? 1.5f : 1f);

            float t = AccountPalette.EaseOutCubic(labelT);
            float fontSize = AccountPalette.Lerp(10.2f, 8.8f, t);
            float topOffset = AccountPalette.Lerp(9.5f, 5.5f, t);
            Color labelColor = hasError ? AccountPalette.Danger : focused ? AccountPalette.Accent : AccountPalette.Mix(AccountPalette.Ink3, AccountPalette.Ink2, t);
            using (var brush = new SolidBrush(labelColor))
            using (var format = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap, LineAlignment = StringAlignment.Center })
                g.DrawString(labelText, AccountPalette.Font(fontSize, FontStyle.Regular), brush,
                    new RectangleF(inner.Left + P(15), inner.Top + P(topOffset), inner.Width - P(30) - (passwordMode ? P(34) : 0), P(19)), format);

            if (errLineT > 0.01f)
            {
                float margin = P(12);
                float w = (inner.Width - 2 * margin) * AccountPalette.EaseOutCubic(errLineT);
                if (w > 2)
                    AccountPalette.FillRound(g, new RectangleF(inner.Left + margin, inner.Bottom - P(1.5f), w, P(2f)), P(1), AccountPalette.Danger);
            }

            if (passwordMode)
            {
                Rectangle er = EyeRect;
                RectangleF box = new RectangleF(er.Left, er.Top, er.Width, er.Height);
                if (eyeHover && Enabled)
                    AccountPalette.FillRound(g, box, P(9), AccountPalette.SoftBg);
                float es = P(19);
                Color eyeColor = eyeHover && Enabled ? AccountPalette.Ink : AccountPalette.Ink3;
                AccountPalette.DrawEye(g, new RectangleF(er.Left + (er.Width - es) / 2f, er.Top + (er.Height - es) / 2f, es, es), eyeT, eyeColor);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { timer.Stop(); timer.Dispose(); }
            base.Dispose(disposing);
        }
    }

    // Six-box one-time passcode input with paste, keyboard navigation and merge-to-check animation.
    internal sealed class OtpCodeInput : Control
    {
        private readonly char[] digits = new char[6];
        private readonly float[] pop = new float[6];
        private int activeIndex, errorClearRemaining;
        private bool hasFocus, busy, errorState, successState, shakeActive, errorClearPending;
        private float mergeT, mergeElapsed, shakeT;
        private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 16 };
        private readonly Stopwatch clock = new Stopwatch();
        private long lastMs;

        internal event EventHandler CodeCompleted;
        internal string Value { get { return new string(digits).TrimEnd('\0'); } }

        internal OtpCodeInput()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            TabStop = true;
            ImeMode = ImeMode.Disable;
            Size = new Size(322, 62);
            AccessibleName = "6 位邮箱验证码";
            Cursor = Cursors.IBeam;
            for (int i = 0; i < 6; i++) { digits[i] = '\0'; pop[i] = 1f; }
            timer.Tick += OnTick;
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }
        private float ScaleNow() { return Ui.ScaleOf(this); }

        internal void ResetCode()
        {
            for (int i = 0; i < 6; i++) { digits[i] = '\0'; pop[i] = 1f; }
            activeIndex = 0;
            busy = false; errorState = false; successState = false;
            mergeT = 0f; mergeElapsed = 0f; shakeT = 0f; shakeActive = false; errorClearPending = false;
            Enabled = true;
            timer.Stop();
            Invalidate();
        }

        internal void SetCode(string code, bool popLast)
        {
            for (int i = 0; i < 6; i++) { digits[i] = '\0'; pop[i] = 1f; }
            string clean = OnlyDigits(code);
            for (int i = 0; i < clean.Length && i < 6; i++) { digits[i] = clean[i]; pop[i] = 1f; }
            if (popLast && clean.Length > 0)
            {
                int lastIdx = Math.Min(5, clean.Length - 1);
                pop[lastIdx] = AccountPalette.MotionEnabled ? 0f : 1f;
            }
            activeIndex = FirstEmpty();
            if (activeIndex < 0) activeIndex = 5;
            if (popLast && AccountPalette.MotionEnabled) StartTimer();
            Invalidate();
        }

        internal void SetDemoState(string mode)
        {
            timer.Stop();
            busy = false; errorState = false; successState = false; mergeT = 0f; shakeT = 0f; shakeActive = false; errorClearPending = false;
            for (int i = 0; i < 6; i++) pop[i] = 1f;
            if (mode == "busy")
            {
                SetCode("482915", false);
                busy = true; activeIndex = -1;
                mergeElapsed = 180;
            }
            else if (mode == "error")
            {
                SetCode("390128", false);
                errorState = true; shakeT = 0.22f; activeIndex = -1;
            }
            else if (mode == "merge")
            {
                SetCode("482915", false);
                successState = true; mergeT = 1f; mergeElapsed = 900; activeIndex = -1;
            }
            else if (mode == "partial")
            {
                SetCode("482", false);
                activeIndex = 3; hasFocus = true;
            }
            else
            {
                activeIndex = 0;
            }
            Invalidate();
        }

        private static string OnlyDigits(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var chars = new List<char>();
            foreach (char c in s) if (c >= '0' && c <= '9') chars.Add(c);
            return new string(chars.ToArray());
        }

        private int FirstEmpty()
        {
            for (int i = 0; i < 6; i++) if (digits[i] == '\0') return i;
            return -1;
        }

        internal void SetBusy(bool value)
        {
            busy = value;
            errorState = false;
            if (value) { activeIndex = -1; mergeElapsed = 0f; }
            else if (!successState) { int e = FirstEmpty(); activeIndex = e < 0 ? 0 : e; }
            if (AccountPalette.MotionEnabled) StartTimer();
            else { timer.Stop(); Invalidate(); }
        }

        internal void ShowError(int clearAfterMs)
        {
            busy = false;
            errorState = true;
            shakeActive = AccountPalette.MotionEnabled;
            shakeT = 0f;
            errorClearPending = true;
            errorClearRemaining = AccountPalette.MotionEnabled ? clearAfterMs : 120;
            activeIndex = -1;
            StartTimer();
            Invalidate();
        }

        internal void PlaySuccess()
        {
            busy = false; errorState = false; successState = true;
            mergeT = 0f; mergeElapsed = 0f; activeIndex = -1;
            if (!AccountPalette.MotionEnabled) { mergeT = 1f; mergeElapsed = 900; }
            StartTimer();
            Invalidate();
        }

        private void StartTimer()
        {
            if (!AccountPalette.MotionEnabled)
            {
                if (successState) { mergeT = 1f; mergeElapsed = 900; }
                timer.Stop(); Invalidate(); return;
            }
            if (!timer.Enabled)
            {
                clock.Restart(); lastMs = 0;
                timer.Start();
            }
        }

        protected override void OnGotFocus(EventArgs e)
        {
            base.OnGotFocus(e);
            hasFocus = true;
            if (activeIndex < 0 && !busy && !successState) { int empty = FirstEmpty(); activeIndex = empty < 0 ? 0 : empty; }
            if (AccountPalette.MotionEnabled) StartTimer();
            Invalidate();
        }
        protected override void OnLostFocus(EventArgs e)
        {
            base.OnLostFocus(e);
            hasFocus = false;
            if (!timer.Enabled) Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (busy || successState || !Enabled) return;
            Focus();
            activeIndex = BoxIndexAt(e.X);
            Invalidate();
        }

        private RectangleF BoxRect(int i)
        {
            float s = ScaleNow();
            float bw = 44f * s, bh = 54f * s, gap = 10f * s;
            float total = 6 * bw + 5 * gap;
            float startX = (Width - total) / 2f;
            return new RectangleF(startX + i * (bw + gap), P(4), bw, bh);
        }

        private int BoxIndexAt(int x)
        {
            int best = 0;
            float dist = float.MaxValue;
            for (int i = 0; i < 6; i++)
            {
                RectangleF r = BoxRect(i);
                if (r.Contains(x, r.Top + r.Height / 2)) return i;
                float d = Math.Abs(r.Left + r.Width / 2 - x);
                if (d < dist) { dist = d; best = i; }
            }
            return best;
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.V) || keyData == (Keys.Shift | Keys.Insert)) { PasteText(); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void PasteText()
        {
            if (busy || successState || !Enabled) return;
            string text = null;
            try { if (Clipboard.ContainsText()) text = Clipboard.GetText(TextDataFormat.Text); } catch (Exception) { }
            FillDigits(OnlyDigits(text), activeIndex < 0 ? 0 : activeIndex);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (busy || successState || !Enabled) return;
            if (e.KeyCode == Keys.Back)
            {
                e.SuppressKeyPress = true;
                int i = activeIndex < 0 ? 5 : activeIndex;
                if (digits[i] != '\0') { digits[i] = '\0'; pop[i] = 1f; activeIndex = i; }
                else if (i > 0) { digits[i - 1] = '\0'; pop[i - 1] = 1f; activeIndex = i - 1; }
                errorState = false;
                Invalidate();
            }
            else if (e.KeyCode == Keys.Left && !e.Control)
            { e.SuppressKeyPress = true; activeIndex = Math.Max(0, (activeIndex < 0 ? 1 : activeIndex) - 1); Invalidate(); }
            else if (e.KeyCode == Keys.Right && !e.Control)
            { e.SuppressKeyPress = true; activeIndex = Math.Min(5, (activeIndex < 0 ? -1 : activeIndex) + 1); Invalidate(); }
            else if (e.KeyCode == Keys.Delete)
            {
                e.SuppressKeyPress = true;
                int i = activeIndex < 0 ? 0 : activeIndex;
                digits[i] = '\0'; pop[i] = 1f; Invalidate();
            }
            else if (e.KeyCode == Keys.Home)
            { e.SuppressKeyPress = true; activeIndex = 0; Invalidate(); }
            else if (e.KeyCode == Keys.End)
            { e.SuppressKeyPress = true; activeIndex = 5; Invalidate(); }
        }

        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);
            if (char.IsControl(e.KeyChar)) return;
            e.Handled = true;
            if (busy || successState || !Enabled) return;
            if (e.KeyChar < '0' || e.KeyChar > '9') return;
            int start = activeIndex < 0 ? 0 : activeIndex;
            FillDigits(e.KeyChar.ToString(), start);
        }

        private void FillDigits(string clean, int startIndex)
        {
            if (clean.Length == 0) return;
            int idx = Math.Max(0, startIndex);
            if (clean.Length >= 6) idx = 0;
            errorState = false;
            for (int k = 0; k < clean.Length && idx + k < 6; k++)
            {
                int slot = idx + k;
                digits[slot] = clean[k];
                pop[slot] = AccountPalette.MotionEnabled ? 0f : 1f;
            }
            int next = FirstEmpty();
            if (next < 0)
            {
                activeIndex = -1;
                StartTimer();
                Invalidate();
                var handler = CodeCompleted;
                if (handler != null) handler(this, EventArgs.Empty);
                return;
            }
            activeIndex = next;
            StartTimer();
            Invalidate();
        }

        private void OnTick(object sender, EventArgs e)
        {
            long now = clock.ElapsedMilliseconds;
            float dt = Math.Min(0.05f, Math.Max(0.001f, (now - lastMs) / 1000f));
            lastMs = now;
            bool popRunning = false;
            for (int i = 0; i < 6; i++)
            {
                if (pop[i] < 1f)
                {
                    pop[i] = Math.Min(1f, pop[i] + dt / 0.42f);
                    popRunning = true;
                }
            }
            if (shakeActive)
            {
                shakeT += dt / 0.45f;
                if (shakeT >= 1f) { shakeActive = false; shakeT = 0f; }
            }
            if (errorClearPending)
            {
                errorClearRemaining -= (int)Math.Max(1, dt * 1000f);
                if (errorClearRemaining <= 0)
                {
                    errorClearPending = false; errorState = false;
                    for (int i = 0; i < 6; i++) { digits[i] = '\0'; pop[i] = 1f; }
                    activeIndex = 0;
                    if (Visible && Enabled) Focus();
                }
            }
            if (successState && mergeT < 1f)
            {
                mergeElapsed += dt * 1000f;
                mergeT = Math.Min(1f, mergeElapsed / 600f);
            }
            else if (busy && AccountPalette.MotionEnabled)
            {
                mergeElapsed += dt * 1000f;
            }

            bool keep = popRunning || busy || shakeActive || errorClearPending || (successState && mergeT < 1f) || (hasFocus && activeIndex >= 0);
            if (!keep) timer.Stop();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);

            float shakeX = shakeActive ? AccountPalette.ShakeOffset(shakeT, 8f) : 0f;
            float centerX = Width / 2f, centerY = Height / 2f;

            for (int i = 0; i < 6; i++)
            {
                RectangleF r = BoxRect(i);
                float localMerge = 0f;
                float alpha = 1f;
                if (successState)
                {
                    float delay = Math.Abs(2.5f - i) * 36f;
                    localMerge = AccountPalette.MotionEnabled ? AccountPalette.EaseOutCubic(Math.Max(0f, Math.Min(1f, (mergeElapsed - delay) / 340f))) : 1f;
                }
                RectangleF drawRect = r;
                if (localMerge > 0f)
                {
                    float w = r.Width * AccountPalette.Lerp(1f, 0.35f, localMerge);
                    float h = r.Height * AccountPalette.Lerp(1f, 0.35f, localMerge);
                    float cx = AccountPalette.Lerp(r.Left + r.Width / 2f, centerX, localMerge);
                    drawRect = new RectangleF(cx - w / 2f, r.Top + (r.Height - h) / 2f, w, h);
                    alpha = 1f - localMerge;
                }

                if (busy && AccountPalette.MotionEnabled)
                {
                    float phase = (mergeElapsed % 800f) / 800f * (float)(2 * Math.PI) - i * 0.62f;
                    drawRect.Y -= 4f * ScaleNow() * (float)Math.Pow(Math.Max(0f, Math.Sin(phase)), 1.6);
                }
                drawRect.X += shakeX;

                bool active = i == activeIndex && (hasFocus || busy || shakeActive) && !successState && !busy;
                if (active && !errorState)
                    AccountPalette.FillRound(g, RectangleF.Inflate(drawRect, P(4), P(4)), P(15), AccountPalette.Alpha(AccountPalette.Accent, 0.13f));

                Color fill = localMerge > 0.05f ? AccountPalette.Mix(AccountPalette.FieldBg, AccountPalette.Mint, localMerge) :
                    errorState ? AccountPalette.Mix(AccountPalette.FieldBg, AccountPalette.Danger, 0.07f) : AccountPalette.FieldBg;
                if (alpha > 0.02f)
                    AccountPalette.FillRound(g, drawRect, P(12), fill);

                if (alpha > 0.05f)
                {
                    Color border = localMerge > 0.1f ? AccountPalette.Alpha(AccountPalette.Mint, alpha) :
                        errorState ? AccountPalette.Danger :
                        active ? AccountPalette.Accent :
                        digits[i] != '\0' ? AccountPalette.LineHover : AccountPalette.Line;
                    AccountPalette.StrokeRound(g, drawRect, P(12), border, active ? 1.6f : 1f);
                }

                if (digits[i] != '\0' && localMerge < 0.25f)
                {
                    float p = AccountPalette.EaseOutBack(pop[i]);
                    float scale = AccountPalette.Lerp(0.45f, 1f, p);
                    float size = 15f * scale;
                    if (size > 2f)
                    {
                        using (var brush = new SolidBrush(errorState ? AccountPalette.Danger : AccountPalette.Ink))
                        using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                            g.DrawString(digits[i].ToString(), AccountPalette.Font(size, FontStyle.Bold), brush,
                                new RectangleF(drawRect.Left - drawRect.Width * 0.25f, drawRect.Top, drawRect.Width * 1.5f, drawRect.Height), fmt);
                    }
                }
                else if (active && digits[i] == '\0' && (!AccountPalette.MotionEnabled || (Environment.TickCount / 530) % 2 == 0))
                {
                    AccountPalette.FillRound(g, new RectangleF(drawRect.Left + drawRect.Width / 2f - P(7), drawRect.Bottom - P(12), P(14), P(2)), P(1), AccountPalette.Accent);
                }
            }

            if (successState && (!AccountPalette.MotionEnabled || mergeElapsed >= 120f))
            {
                float t = AccountPalette.MotionEnabled ? Math.Max(0f, Math.Min(1f, (mergeElapsed - 120f) / 360f)) : 1f;
                float scale = AccountPalette.Lerp(0.2f, 1f, AccountPalette.EaseOutBack(t));
                float d = P(58) * scale;
                if (d > 1f)
                {
                    using (var brush = new SolidBrush(AccountPalette.Mint))
                        g.FillEllipse(brush, centerX - d / 2f + shakeX, centerY - d / 2f, d, d);
                    float ckT = AccountPalette.MotionEnabled ? Math.Max(0f, Math.Min(1f, (mergeElapsed - 300f) / 300f)) : 1f;
                    AccountPalette.DrawCheck(g, new RectangleF(centerX - d * 0.32f + shakeX, centerY - d * 0.32f, d * 0.64f, d * 0.64f), Color.White, P(3.2f), ckT);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { timer.Stop(); timer.Dispose(); }
            base.Dispose(disposing);
        }
    }

    internal enum MorphButtonState { Normal, Busy, Success }

    // Primary CTA that morphs from a rounded bar into a loading ring and mint check badge.
    internal sealed class MorphActionButton : Control
    {
        private string caption = "登录";
        private MorphButtonState state = MorphButtonState.Normal;
        private float morphT, okT, elapsedMs;
        private bool hovered, pressed;
        private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 16 };
        private readonly Stopwatch clock = new Stopwatch();
        private long lastMs;

        internal MorphButtonState State { get { return state; } }

        internal MorphActionButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = AccountPalette.PageBg;
            TabStop = true;
            Size = new Size(322, 52);
            Cursor = Cursors.Hand;
            AccessibleRole = AccessibleRole.PushButton;
            timer.Tick += OnTick;
        }

        public override string Text
        {
            get { return caption; }
            set { caption = value ?? ""; AccessibleName = caption; Invalidate(); }
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        internal void SetState(MorphButtonState next)
        {
            if (state == next) return;
            state = next;
            if (next == MorphButtonState.Success) okT = 0f;
            if (!AccountPalette.MotionEnabled)
            {
                morphT = next == MorphButtonState.Normal ? 0f : 1f;
                okT = next == MorphButtonState.Success ? 1f : 0f;
                timer.Stop(); Invalidate(); return;
            }
            clock.Restart(); lastMs = 0;
            if (!timer.Enabled) timer.Start();
            Invalidate();
        }

        internal void SetDemoState(MorphButtonState next, float morphProgress, float elapsed)
        {
            timer.Stop();
            state = next; morphT = morphProgress; okT = next == MorphButtonState.Success ? 1f : 0f; elapsedMs = elapsed;
            Invalidate();
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); hovered = true; Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); hovered = false; pressed = false; Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (state == MorphButtonState.Normal && e.Button == MouseButtons.Left) { pressed = true; Invalidate(); } }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            bool wasPressed = pressed; pressed = false;
            Invalidate();
            if (wasPressed && state == MorphButtonState.Normal && Enabled && ClientRectangle.Contains(e.Location)) OnClick(e);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (state == MorphButtonState.Normal && (e.KeyCode == Keys.Space || e.KeyCode == Keys.Enter)) { e.SuppressKeyPress = true; OnClick(e); }
        }

        private void OnTick(object sender, EventArgs e)
        {
            long now = clock.ElapsedMilliseconds;
            float dt = Math.Min(0.05f, Math.Max(0.001f, (now - lastMs) / 1000f));
            lastMs = now;
            elapsedMs += dt * 1000f;
            float targetMorph = state == MorphButtonState.Normal ? 0f : 1f;
            morphT = Approach(morphT, targetMorph, dt, 0.36f);
            if (state == MorphButtonState.Success) okT = Math.Min(1f, okT + dt / 0.38f);
            bool keep = Math.Abs(morphT - targetMorph) > 0.002f || state == MorphButtonState.Busy || (state == MorphButtonState.Success && okT < 1f);
            if (!keep) { morphT = targetMorph; timer.Stop(); }
            Invalidate();
        }

        private static float Approach(float c, float t, float dt, float dur)
        {
            if (Math.Abs(t - c) < 0.002f) return t;
            float n = c + Math.Sign(t - c) * (dt / dur);
            return t > c ? Math.Min(t, n) : Math.Max(t, n);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);

            RectangleF full = new RectangleF(P(4), P(3), Math.Max(20, Width - 2 * P(4)), P(46));
            float h = full.Height;
            float w = AccountPalette.Lerp(full.Width, h, morphT);
            float radius = Math.Min(AccountPalette.Lerp(P(14), h / 2f, morphT), Math.Min(w, h) / 2f);
            float cx = full.Left + full.Width / 2f;
            RectangleF rect = new RectangleF(cx - w / 2f, full.Y, w, h);

            if (state == MorphButtonState.Normal && Enabled)
            {
                if (pressed) rect = RectangleF.Inflate(rect, -rect.Width * 0.012f, -rect.Height * 0.03f);
                else if (hovered && morphT < 0.05f) rect.Y -= P(1);
            }

            Color top = state == MorphButtonState.Success ? AccountPalette.Mint : AccountPalette.PrimaryTop;
            Color bottom = state == MorphButtonState.Success ? Color.FromArgb(13, 135, 98) : AccountPalette.PrimaryBottom;
            if (hovered && state == MorphButtonState.Normal && Enabled && !pressed)
            { top = Color.FromArgb(61, 124, 245); bottom = Color.FromArgb(35, 97, 218); }
            if (!Enabled) { top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.45f); bottom = AccountPalette.Mix(bottom, AccountPalette.PageBg, 0.45f); }

            using (var path = AccountPalette.RoundPath(rect, radius))
            using (var grad = new LinearGradientBrush(rect, top, bottom, LinearGradientMode.Vertical)) g.FillPath(grad, path);

            if (morphT < 0.98f)
            {
                using (var brush = new SolidBrush(AccountPalette.Alpha(Color.White, (1f - morphT) * (Enabled ? 1f : 0.8f))))
                using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                    g.DrawString(caption, AccountPalette.Font(10.5f, FontStyle.Bold), brush, rect, fmt);
            }

            if (morphT > 0.35f)
            {
                float alpha = Math.Min(1f, (morphT - 0.35f) / 0.65f);
                if (state == MorphButtonState.Busy || (state == MorphButtonState.Success && morphT < 1f))
                {
                    float r = h * 0.22f;
                    using (var pen = new Pen(AccountPalette.Alpha(Color.White, alpha), P(2.6f)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    {
                        float start = (elapsedMs * 360f / 700f) % 360f;
                        g.DrawArc(pen, cx - r, rect.Top + rect.Height / 2f - r, r * 2f, r * 2f, start, 270f);
                    }
                }
                if (state == MorphButtonState.Success && okT > 0f)
                {
                    float boxSide = h * 0.56f;
                    AccountPalette.DrawCheck(g, new RectangleF(cx - boxSide / 2f, rect.Top + (h - boxSide) / 2f, boxSide, boxSide), Color.White, P(3f), okT);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { timer.Stop(); timer.Dispose(); }
            base.Dispose(disposing);
        }
    }

    // Current-account avatar badge, display name and online/offline status capsule.
    internal sealed class AccountProfileCard : Control
    {
        private string displayName = "", statusText = "已登录";
        private bool offline;

        internal AccountProfileCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            Size = new Size(322, 108);
        }

        internal void SetProfile(string name, bool isOffline)
        {
            displayName = string.IsNullOrWhiteSpace(name) ? "当前账号" : name;
            offline = isOffline;
            statusText = isOffline ? "离线使用中" : "在线 · 已验证";
            Invalidate();
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            int m = P(4);
            RectangleF card = new RectangleF(m, P(3), Width - 2 * m, Height - P(6));
            AccountPalette.FillRound(g, new RectangleF(card.X, card.Y + P(2), card.Width, card.Height), P(15), Color.FromArgb(12, 30, 70, 150));
            AccountPalette.FillRound(g, card, P(15), AccountPalette.FieldBg);
            AccountPalette.StrokeRound(g, card, P(15), AccountPalette.Line, 1f);

            float side = P(48), ax = card.Left + P(18), ay = card.Top + (card.Height - side) / 2f;
            using (var halo = new SolidBrush(AccountPalette.SoftBg))
                g.FillEllipse(halo, ax - P(5), ay - P(5), side + P(10), side + P(10));
            RectangleF av = new RectangleF(ax, ay, side, side);
            using (var grad = new LinearGradientBrush(av, Color.FromArgb(94, 155, 255), Color.FromArgb(37, 99, 235), LinearGradientMode.ForwardDiagonal))
                g.FillEllipse(grad, av);
            string initial = string.IsNullOrEmpty(displayName) ? "F" : displayName.Substring(0, 1).ToUpperInvariant();
            using (var wb = new SolidBrush(Color.White))
            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                g.DrawString(initial, AccountPalette.Font(16f, FontStyle.Bold), wb, av, fmt);

            float tx = ax + side + P(16);
            float tw = Math.Max(20, card.Right - tx - P(14));
            using (var brush = new SolidBrush(AccountPalette.Ink))
            using (var fmt = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap, LineAlignment = StringAlignment.Center })
                g.DrawString(displayName, AccountPalette.Font(11.5f, FontStyle.Bold), brush, new RectangleF(tx, card.Top + P(18), tw, P(26)), fmt);

            Color tone = offline ? AccountPalette.Amber : AccountPalette.Mint;
            Color pillBg = offline ? Color.FromArgb(255, 244, 226) : Color.FromArgb(232, 247, 241);
            float textWidth = g.MeasureString(statusText, AccountPalette.Font(8.5f, FontStyle.Regular)).Width;
            float pillW = P(16) + P(10) + textWidth + P(10), pillH = P(23);
            RectangleF pill = new RectangleF(tx, card.Top + P(50), pillW, pillH);
            AccountPalette.FillRound(g, pill, pillH / 2f, pillBg);
            using (var dot = new SolidBrush(tone))
                g.FillEllipse(dot, pill.Left + P(9), pill.Top + (pillH - P(6)) / 2f, P(6), P(6));
            using (var brush = new SolidBrush(tone))
            using (var fmt = new StringFormat { LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
                g.DrawString(statusText, AccountPalette.Font(8.5f, FontStyle.Regular), brush, new RectangleF(pill.Left + P(20), pill.Top, pillW - P(20), pillH), fmt);
        }
    }

    // Four-row key/value detail card with soft dividers.
    internal sealed class AccountInfoCard : Control
    {
        private readonly string[] keys = { "本机", "最近校验", "信任到期", "离线可用至" };
        private readonly string[] values = { "—", "—", "—", "—" };

        internal AccountInfoCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            for (int i = 0; i < 4; i++) values[i] = "—";
            Size = new Size(322, 150);
        }

        internal void SetValues(string machine, string checkedAt, string trustUntil, string offlineUntil)
        {
            values[0] = machine; values[1] = checkedAt; values[2] = trustUntil; values[3] = offlineUntil;
            Invalidate();
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            int m = P(4);
            RectangleF card = new RectangleF(m, P(2), Width - 2 * m, Height - P(4));
            AccountPalette.FillRound(g, card, P(14), AccountPalette.FieldBg);
            AccountPalette.StrokeRound(g, card, P(14), AccountPalette.Line, 1f);

            float rowH = (card.Height - P(14)) / 4f;
            for (int i = 0; i < 4; i++)
            {
                float ry = card.Top + P(7) + i * rowH;
                if (i > 0)
                    using (var pen = new Pen(Color.FromArgb(234, 240, 250), 1f))
                        g.DrawLine(pen, card.Left + P(16), ry, card.Right - P(16), ry);
                using (var kb = new SolidBrush(AccountPalette.Ink2))
                using (var fmt = new StringFormat { LineAlignment = StringAlignment.Center })
                    g.DrawString(keys[i], AccountPalette.Font(9.5f, FontStyle.Regular), kb, new RectangleF(card.Left + P(18), ry, P(86), rowH), fmt);
                using (var vb = new SolidBrush(AccountPalette.Ink))
                using (var fmt = new StringFormat { LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
                    g.DrawString(values[i], AccountPalette.Font(9.5f, FontStyle.Regular), vb, new RectangleF(card.Left + P(106), ry, Math.Max(20, card.Width - P(124)), rowH), fmt);
            }
        }
    }

    // Rounded outline or primary button for account view paired actions.
    internal sealed class AccountSoftButton : Control
    {
        private string caption = "";
        private bool hover, pressed, isPrimary, dangerTone;
        private readonly System.Windows.Forms.Timer animTimer = new System.Windows.Forms.Timer { Interval = 20 };
        private float hoverT;

        internal AccountSoftButton(bool primary, bool danger)
        {
            isPrimary = primary; dangerTone = danger;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            TabStop = true;
            Cursor = Cursors.Hand;
            AccessibleRole = AccessibleRole.PushButton;
            animTimer.Tick += delegate
            {
                float target = hover && Enabled ? 1f : 0f;
                if (Math.Abs(target - hoverT) < 0.03f) { hoverT = target; animTimer.Stop(); }
                else hoverT += (target - hoverT) * 0.3f;
                Invalidate();
            };
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        public override string Text
        {
            get { return caption; }
            set { caption = value ?? ""; AccessibleName = caption; Invalidate(); }
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); hover = true; animTimer.Start(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); hover = false; pressed = false; animTimer.Start(); }
        protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (Enabled) { pressed = true; Invalidate(); } }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            bool fire = pressed && Enabled && ClientRectangle.Contains(e.Location);
            pressed = false; Invalidate();
            if (fire) OnClick(e);
        }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            RectangleF r = new RectangleF(P(2), P(3), Width - P(4), Height - P(6));
            if (pressed) r = RectangleF.Inflate(r, -r.Width * 0.01f, -r.Height * 0.025f);

            if (isPrimary)
            {
                Color top = hover ? Color.FromArgb(61, 124, 245) : AccountPalette.PrimaryTop;
                Color bottom = hover ? Color.FromArgb(35, 97, 218) : AccountPalette.PrimaryBottom;
                if (!Enabled) { top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.45f); bottom = AccountPalette.Mix(bottom, AccountPalette.PageBg, 0.45f); }
                using (var path = AccountPalette.RoundPath(r, P(12)))
                using (var grad = new LinearGradientBrush(r, top, bottom, LinearGradientMode.Vertical)) g.FillPath(grad, path);
            }
            else
            {
                Color fill = dangerTone && hoverT > 0.05f ? AccountPalette.Mix(AccountPalette.FieldBg, Color.FromArgb(253, 240, 243), hoverT) : hover ? AccountPalette.SoftBg : AccountPalette.FieldBg;
                AccountPalette.FillRound(g, r, P(12), fill);
                Color border = dangerTone ? AccountPalette.Mix(AccountPalette.Line, Color.FromArgb(230, 130, 148), hoverT) : AccountPalette.Mix(AccountPalette.Line, AccountPalette.LineHover, hoverT);
                AccountPalette.StrokeRound(g, r, P(12), border, 1f);
            }
            Color fg = isPrimary ? Color.White : dangerTone ? AccountPalette.Mix(AccountPalette.Ink, AccountPalette.Danger, hoverT) : AccountPalette.Ink;
            using (var brush = new SolidBrush(fg))
            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                g.DrawString(caption, AccountPalette.Font(10f, FontStyle.Bold), brush, r, fmt);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { animTimer.Stop(); animTimer.Dispose(); }
            base.Dispose(disposing);
        }
    }

    // Lightweight text action with hover underline.
    internal sealed class AccountLinkButton : Control
    {
        private string caption = "";
        private bool hover;
        private readonly bool accentStyle;
        private readonly float fontSize;

        internal AccountLinkButton(bool accent, float size)
        {
            accentStyle = accent; fontSize = size;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            TabStop = true;
            Cursor = Cursors.Hand;
            Size = new Size(120, 28);
        }

        public override string Text
        {
            get { return caption; }
            set { caption = value ?? ""; AccessibleName = caption; Invalidate(); }
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); hover = true; Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); hover = false; Invalidate(); }
        protected override void OnMouseUp(MouseEventArgs e) { base.OnMouseUp(e); if (Enabled && ClientRectangle.Contains(e.Location)) OnClick(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            Color color = !Enabled ? AccountPalette.Ink3 : accentStyle ? (hover ? AccountPalette.AccentDeep : AccountPalette.Accent) : (hover ? AccountPalette.Accent : AccountPalette.Ink2);
            using (var brush = new SolidBrush(color))
            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                Font f = AccountPalette.Font(fontSize, hover && Enabled ? FontStyle.Underline : FontStyle.Regular);
                g.DrawString(caption, f, brush, new RectangleF(0, 0, Width, Height), fmt);
            }
        }
    }

    // Rounded info banner for the verification view.
    internal sealed class AccountVerifyBanner : Control
    {
        private string line1 = "", line2 = "";
        internal AccountVerifyBanner()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            Size = new Size(322, 56);
        }
        internal void SetText(string first, string second) { line1 = first; line2 = second; Invalidate(); }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            int m = P(4);
            RectangleF r = new RectangleF(m, 0, Width - 2 * m, Height);
            AccountPalette.FillRound(g, r, P(12), AccountPalette.SoftBg);
            AccountPalette.FillRound(g, new RectangleF(r.Left + P(14), r.Top + P(14), P(4), r.Height - P(28)), P(2), AccountPalette.Accent);
            using (var b1 = new SolidBrush(AccountPalette.Ink2))
            using (var b2 = new SolidBrush(AccountPalette.Ink))
            using (var fmt = new StringFormat { LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
            {
                g.DrawString(line1, AccountPalette.Font(9f, FontStyle.Regular), b1, new RectangleF(r.Left + P(28), r.Top + P(5), r.Width - P(40), P(22)), fmt);
                g.DrawString(line2, AccountPalette.Font(9.5f, FontStyle.Bold), b2, new RectangleF(r.Left + P(28), r.Top + P(26), r.Width - P(40), P(24)), fmt);
            }
        }
    }

    internal sealed class AddinAccountForm : Form
    {
        private readonly bool preview;
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private AddinLocalState state;
        private AddinReply challenge;
        private bool managing, busy, renderedActive, previewOffline, layoutReady;

        private readonly Panel headerArea = new Panel();
        private readonly FinAxisBrandMark brandMark = new FinAxisBrandMark();
        private readonly Label titleLabel = new Label();
        private readonly Label subtitleLabel = new Label();

        private readonly Panel loginView = new Panel();
        private readonly FloatingInputField identifierField = new FloatingInputField("用户名或绑定邮箱", false);
        private readonly FloatingInputField passwordField = new FloatingInputField("密码", true);
        private readonly Label loginMessage = new Label();
        private readonly MorphActionButton primaryButton = new MorphActionButton();
        private readonly AccountLinkButton loginSecondary = new AccountLinkButton(false, 9.5f);

        private readonly Panel verifyView = new Panel();
        private readonly AccountVerifyBanner verifyBanner = new AccountVerifyBanner();
        private readonly OtpCodeInput otp = new OtpCodeInput();
        private readonly Label verifyMessage = new Label();
        private readonly MorphActionButton verifyPrimary = new MorphActionButton();
        private readonly AccountLinkButton verifySecondary = new AccountLinkButton(false, 9.5f);

        private readonly Panel accountView = new Panel();
        private readonly AccountProfileCard profileCard = new AccountProfileCard();
        private readonly AccountInfoCard infoCard = new AccountInfoCard();
        private readonly AccountSoftButton logoutButton = new AccountSoftButton(false, true);
        private readonly AccountSoftButton switchButton = new AccountSoftButton(true, false);
        private readonly Label accountHint = new Label();

        private readonly Panel bottomLinks = new Panel();
        private readonly AccountLinkButton registerLink;
        private readonly AccountLinkButton resetLink;
        private Icon brandIcon;
        private readonly System.Windows.Forms.Timer closeTimer = new System.Windows.Forms.Timer { Interval = 550 };
        private bool closeAfterSuccess;

        internal AddinAccountForm(bool preview)
        {
            this.preview = preview;
            DialogSizing.Prepare(this, "AddinAccount", "mail", AccountPalette.Accent);
            BackColor = AccountPalette.PageBg;
            ForeColor = AccountPalette.Ink;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Ui.CloseOnEscape(this);
            UiWindowChrome.SetCaptionColor(this, AccountPalette.PageBg);
            try { brandIcon = AccountPalette.CreateBrandIcon(); Icon = brandIcon; } catch (Exception) { }

            Text = "登录账号";
            SetupLabel(titleLabel, 15f, FontStyle.Bold, AccountPalette.Ink);
            SetupLabel(subtitleLabel, 9.5f, FontStyle.Regular, AccountPalette.Ink2);
            headerArea.Controls.Add(brandMark);
            headerArea.Controls.Add(titleLabel);
            headerArea.Controls.Add(subtitleLabel);
            headerArea.BackColor = AccountPalette.PageBg;

            ConfigureMessage(loginMessage);
            loginView.BackColor = AccountPalette.PageBg;
            loginView.Controls.Add(identifierField);
            loginView.Controls.Add(passwordField);
            loginView.Controls.Add(loginMessage);
            loginView.Controls.Add(primaryButton);
            loginView.Controls.Add(loginSecondary);

            ConfigureMessage(verifyMessage);
            verifyPrimary.Text = "验证并登录";
            verifySecondary.Text = "返回登录";
            verifyView.BackColor = AccountPalette.PageBg;
            verifyView.Controls.Add(verifyBanner);
            verifyView.Controls.Add(otp);
            verifyView.Controls.Add(verifyMessage);
            verifyView.Controls.Add(verifyPrimary);
            verifyView.Controls.Add(verifySecondary);

            ConfigureMessage(accountHint);
            logoutButton.Text = "退出登录";
            switchButton.Text = "切换账号";
            accountView.BackColor = AccountPalette.PageBg;
            accountView.Controls.Add(profileCard);
            accountView.Controls.Add(infoCard);
            accountView.Controls.Add(logoutButton);
            accountView.Controls.Add(switchButton);
            accountView.Controls.Add(accountHint);

            registerLink = new AccountLinkButton(true, 9f) { Text = "前往官网注册" };
            resetLink = new AccountLinkButton(true, 9f) { Text = "找回密码" };
            bottomLinks.BackColor = AccountPalette.PageBg;
            bottomLinks.Controls.Add(registerLink);
            bottomLinks.Controls.Add(resetLink);

            Controls.Add(headerArea);
            Controls.Add(loginView);
            Controls.Add(verifyView);
            Controls.Add(accountView);
            Controls.Add(bottomLinks);

            primaryButton.Click += Submit;
            loginSecondary.Click += Other;
            verifyPrimary.Click += Submit;
            verifySecondary.Click += Other;
            switchButton.Click += Submit;
            logoutButton.Click += Other;
            otp.CodeCompleted += delegate { if (!preview && !busy && challenge != null && !managing) Submit(otp, EventArgs.Empty); };
            registerLink.Click += delegate { OpenWebsite("register"); };
            resetLink.Click += delegate { OpenWebsite("reset"); };

            closeTimer.Tick += delegate
            {
                closeTimer.Stop();
                if (!IsDisposed && !Disposing) { AddinAccount.Poll(true); Close(); }
            };

            bool enabled = !preview;
            primaryButton.Enabled = verifyPrimary.Enabled = loginSecondary.Enabled = verifySecondary.Enabled = enabled;
            logoutButton.Enabled = switchButton.Enabled = registerLink.Enabled = resetLink.Enabled = enabled;

            try
            {
                state = preview ? new AddinLocalState() :
                    AddinAccount.Service != null ? AddinAccount.Service.Store.Load() : new AddinLocalState();
            }
            catch (Exception) { state = new AddinLocalState(); }
            if (state == null) state = new AddinLocalState();
            layoutReady = true;
            Render(!preview && AddinAccount.IsLoggedIn);
        }

        private static void SetupLabel(Label label, float size, FontStyle style, Color color)
        {
            label.Font = AccountPalette.Font(size, style);
            label.ForeColor = color;
            label.BackColor = Color.Transparent;
            label.TextAlign = ContentAlignment.MiddleLeft;
            label.AutoEllipsis = true;
            label.AutoSize = false;
            label.Margin = Padding.Empty;
        }

        private static void ConfigureMessage(Label label)
        {
            SetupLabel(label, 8.8f, FontStyle.Regular, AccountPalette.Ink2);
            label.TextAlign = ContentAlignment.TopLeft;
        }

        private void OpenWebsite(string target)
        {
            if (preview) return;
            try
            {
                using (Process.Start(new ProcessStartInfo("https://www.gyrsmsj.com/?auth=" + target) { UseShellExecute = true })) { }
            }
            catch (Exception) { Notice("无法打开浏览器，请访问 www.gyrsmsj.com。", true); }
        }

        private void Notice(string text, bool error = false)
        {
            if (managing) accountHint.Text = text;
            else if (challenge != null)
            {
                verifyMessage.Text = text;
                verifyMessage.ForeColor = error ? AccountPalette.Danger : AccountPalette.Ink2;
            }
            else
            {
                loginMessage.Text = text;
                loginMessage.ForeColor = error ? AccountPalette.Danger : AccountPalette.Ink2;
            }
        }

        private static string Stamp(DateTime time) { return time.ToLocalTime().ToString("yyyy-MM-dd HH:mm"); }

        private void Render(bool showAccount)
        {
            managing = showAccount;
            bool verify = challenge != null;
            bool active = !preview && AddinAccount.IsLoggedIn;
            renderedActive = active;

            string title = managing ? "当前账号" : verify ? "新设备验证" : active ? "切换账号" : "登录账号";
            Text = title;
            titleLabel.Text = title;
            subtitleLabel.Text = managing ? "管理当前设备的登录状态与设备信任" :
                verify ? "安全验证后，本设备 45 天内免重复验证" :
                active ? "新账号登录成功后才会退出原账号" : "使用官网账号登录，两款加载项共享登录状态";

            loginView.Visible = !managing && !verify;
            verifyView.Visible = verify;
            accountView.Visible = managing;
            bottomLinks.Visible = !managing;

            primaryButton.Text = "登录账号";
            loginSecondary.Visible = active || state.SignedIn;
            loginSecondary.Text = active ? "返回当前账号" : "联网复核";
            verifyPrimary.Text = "验证并登录";
            verifyPrimary.Visible = true;
            verifySecondary.Text = "返回登录";

            identifierField.Input.Clear();
            passwordField.Input.Clear();
            passwordField.ClearError();
            identifierField.ClearError();

            if (managing)
            {
                DateTime until;
                string trust = DateTime.TryParse(state.TrustUntil, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out until)
                    ? (until.ToUniversalTime() > DateTime.UtcNow ? Stamp(until) : "下次登录需验证") : "未提供";
                DateTime checkedAt = state.VerifiedTicks > 0 ? new DateTime(state.VerifiedTicks, DateTimeKind.Utc) : DateTime.UtcNow;
                bool offline = preview ? previewOffline : AddinAccount.Offline;
                profileCard.SetProfile(state.DisplayName, offline);
                infoCard.SetValues(Environment.MachineName, Stamp(checkedAt), trust, Stamp(checkedAt.AddDays(7)));
                accountHint.Text = (offline ? "离线使用中。" : "已登录。") + "切换或退出同步两款加载项并保留信任。";
                accountHint.ForeColor = AccountPalette.Ink2;
            }
            else if (verify)
            {
                otp.ResetCode();
                string masked = challenge != null ? challenge.MaskedEmail : "";
                verifyBanner.SetText("验证码已发送至（10 分钟内有效）", string.IsNullOrEmpty(masked) ? "绑定邮箱" : masked);
                verifyMessage.Text = "也可返回登录页重新发送验证码。";
                verifyMessage.ForeColor = AccountPalette.Ink2;
            }
            else
            {
                Notice(active ? "输入新账号的登录信息完成切换。" :
                    state.SignedIn ? "已记住本机账号。请联网复核，或输入账号和密码重新登录。" :
                    "新设备首次登录需验证邮箱，两款加载项共享登录状态。");
                loginMessage.ForeColor = AccountPalette.Ink2;
            }

            LayoutContent();
            if (!preview && IsHandleCreated)
            {
                try
                {
                    BeginInvoke((MethodInvoker)delegate
                    {
                        if (IsDisposed || Disposing) return;
                        if (managing) switchButton.Focus();
                        else if (verify) otp.Focus();
                        else identifierField.Input.Focus();
                    });
                }
                catch (InvalidOperationException) { }
            }
        }

        private void LayoutContent()
        {
            if (!layoutReady || titleLabel == null || brandMark == null || registerLink == null || resetLink == null) return;
            float s = DialogSizing.Scale(this);
            if (s <= 0.1f) s = 1f;
            int visualW = (int)Math.Round(314 * s);
            int wrapW = (int)Math.Round(322 * s);
            Func<double, int> L = delegate(double v) { return (int)Math.Round(v * s); };

            SuspendLayout();
            int innerLeft = (ClientSize.Width - visualW) / 2;
            int wrapLeft = innerLeft - L(4);

            int headerTop = L(24);
            brandMark.SetBounds(innerLeft, headerTop, L(40), L(40));
            int textLeft = innerLeft + L(52);
            titleLabel.SetBounds(textLeft, headerTop - L(2), Math.Max(40, ClientSize.Width - textLeft - L(24)), L(28));
            subtitleLabel.SetBounds(textLeft, headerTop + L(25), Math.Max(40, ClientSize.Width - textLeft - L(24)), L(22));
            headerArea.Bounds = new Rectangle(0, 0, ClientSize.Width, headerTop + L(62));

            int bodyTop = headerTop + L(70);
            int bottomY = Math.Max(bodyTop + L(260), ClientSize.Height - L(50));
            bottomLinks.SetBounds(wrapLeft, bottomY, wrapW, L(28));
            int linkW = (wrapW - L(8)) / 2;
            registerLink.SetBounds(L(4), 0, linkW, L(28));
            resetLink.SetBounds(linkW + L(4), 0, wrapW - linkW - L(8), L(28));

            loginView.SetBounds(0, bodyTop, ClientSize.Width, Math.Max(L(255), bottomLinks.Top - bodyTop - L(8)));
            identifierField.SetBounds(wrapLeft, L(0), wrapW, L(60));
            passwordField.SetBounds(wrapLeft, L(62), wrapW, L(60));
            loginMessage.SetBounds(innerLeft + L(2), L(124), visualW - L(4), L(38));
            primaryButton.SetBounds(wrapLeft, L(166), wrapW, L(52));
            loginSecondary.SetBounds(wrapLeft, L(222), wrapW, L(28));

            verifyView.SetBounds(0, bodyTop, ClientSize.Width, Math.Max(L(265), bottomLinks.Top - bodyTop - L(8)));
            verifyBanner.SetBounds(wrapLeft, L(0), wrapW, L(56));
            otp.SetBounds(wrapLeft, L(68), wrapW, L(62));
            verifyMessage.SetBounds(innerLeft + L(2), L(134), visualW - L(4), L(36));
            verifyPrimary.SetBounds(wrapLeft, L(176), wrapW, L(52));
            verifySecondary.SetBounds(wrapLeft, L(232), wrapW, L(28));

            int accTop = headerTop + L(66);
            accountView.SetBounds(0, accTop, ClientSize.Width, Math.Max(L(310), ClientSize.Height - accTop - L(16)));
            profileCard.SetBounds(wrapLeft, 0, wrapW, L(94));
            infoCard.SetBounds(wrapLeft, L(102), wrapW, L(128));
            int btnRowTop = accountView.Height - L(56);
            int halfBtn = (wrapW - L(20)) / 2;
            logoutButton.SetBounds(wrapLeft + L(4), btnRowTop, halfBtn - L(4), L(50));
            switchButton.SetBounds(wrapLeft + L(10) + halfBtn, btnRowTop, halfBtn - L(4), L(50));
            accountHint.SetBounds(innerLeft + L(2), btnRowTop - L(28), visualW - L(4), L(22));
            ResumeLayout(true);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutContent();
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Enter && !managing && !busy && !closeAfterSuccess)
            {
                Submit(this, EventArgs.Empty);
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        internal void Synchronize(AddinLocalState next)
        {
            if (preview || busy || IsDisposed || Disposing || next == null) return;
            bool changed = state == null || next.Generation != state.Generation;
            state = next;
            if (changed || managing || renderedActive != AddinAccount.IsLoggedIn)
            {
                challenge = null;
                Render(AddinAccount.IsLoggedIn);
            }
            else if (!renderedActive && state.SignedIn && challenge == null)
                Notice("未能完成联网校验，请检查网络或重新登录。", true);
        }

        private void Busy(bool value)
        {
            busy = value;
            identifierField.Input.Enabled = passwordField.Input.Enabled = !value;
            loginSecondary.Enabled = verifySecondary.Enabled = !value;
            logoutButton.Enabled = switchButton.Enabled = !value;
            otp.Enabled = !value;
            if (value)
            {
                primaryButton.SetState(MorphButtonState.Busy);
                verifyPrimary.SetState(MorphButtonState.Busy);
                otp.SetBusy(true);
            }
            else
            {
                primaryButton.SetState(MorphButtonState.Normal);
                verifyPrimary.SetState(MorphButtonState.Normal);
                otp.SetBusy(false);
            }
        }

        // WPS can install a non-WinForms SynchronizationContext. Always return through
        // this window's own handle before touching controls or invalidating the Ribbon.
        private async void CompleteAsync<T>(Task<T> request, Func<T, bool> accept, bool celebrate)
        {
            T response = default(T);
            Exception failure = null;
            try { response = await request.ConfigureAwait(false); }
            catch (Exception error) { failure = error; }
            if (lifetime.IsCancellationRequested) return;
            try
            {
                BeginInvoke((MethodInvoker)delegate
                {
                    if (IsDisposed || Disposing || lifetime.IsCancellationRequested) return;
                    if (failure != null)
                    {
                        Busy(false);
                        try { Report(failure); } catch (Exception error) { Notice(error.Message, true); }
                        return;
                    }
                    try
                    {
                        bool finished = accept(response);
                        if (finished && celebrate)
                        {
                            closeAfterSuccess = true;
                            bool isVerify = challenge != null;
                            primaryButton.SetState(MorphButtonState.Success);
                            if (isVerify)
                            {
                                otp.PlaySuccess();
                                verifyPrimary.Visible = false;
                                verifyMessage.Text = "验证成功";
                                verifyMessage.ForeColor = AccountPalette.Mint;
                            }
                            else
                            {
                                loginSecondary.Visible = false;
                                loginMessage.Text = "登录成功";
                                loginMessage.ForeColor = AccountPalette.Mint;
                            }
                            AddinAccount.Poll(true);
                            closeTimer.Interval = AccountPalette.MotionEnabled ? (isVerify ? 680 : 580) : 120;
                            closeTimer.Start();
                        }
                        else if (finished) Close();
                        else Busy(false);
                    }
                    catch (Exception error) { Busy(false); Report(error); }
                });
            }
            catch (InvalidOperationException) { /* The host closed the window. */ }
        }

        private void Submit(object sender, EventArgs args)
        {
            if (preview || busy || closeAfterSuccess) return;
            if (managing) { identifierField.Input.Clear(); Render(false); return; }

            if (challenge == null)
            {
                string id = identifierField.Value, pw = passwordField.Value;
                bool idBad = String.IsNullOrWhiteSpace(id), pwBad = String.IsNullOrWhiteSpace(pw);
                if (idBad || pwBad)
                {
                    if (idBad) identifierField.ShowError(true, false);
                    if (pwBad) passwordField.ShowError(true, false);
                    Notice("请输入用户名或绑定邮箱和密码。尚未设置密码时，请先前往官网完善账号。", true);
                    if (idBad) identifierField.Input.Focus(); else passwordField.Input.Focus();
                    return;
                }
                if (pw.Length > 256)
                {
                    passwordField.ShowError(true, false);
                    Notice("密码长度不能超过 256 个字符。", true);
                    passwordField.Input.Focus();
                    return;
                }
            }
            else if (!System.Text.RegularExpressions.Regex.IsMatch(otp.Value ?? "", @"\A[0-9]{6}\z"))
            {
                Notice("请输入邮件中的 6 位数字验证码。", true);
                otp.Focus();
                return;
            }

            Busy(true);
            Notice(challenge == null ? "正在核对账号…" : "正在验证新设备…");
            string codeValue = challenge == null ? "" : otp.Value;
            var request = AddinAccount.Service.LoginAsync(state, identifierField.Value, passwordField.Value,
                challenge == null ? null : challenge.Challenge, codeValue, lifetime.Token);
            passwordField.Input.Clear();
            CompleteAsync(request, reply =>
            {
                if (reply.DeviceRequired)
                {
                    challenge = reply;
                    Render(false);
                    return false;
                }
                return true;
            }, true);
        }

        private void Other(object sender, EventArgs args)
        {
            if (preview || busy || closeAfterSuccess) return;
            if (challenge != null) { challenge = null; Render(false); return; }
            if (!managing)
            {
                if (AddinAccount.IsLoggedIn) Render(true);
                else { Notice("正在联网复核…"); AddinAccount.Retry(); }
                return;
            }
            Busy(true);
            accountHint.Text = "正在退出登录…";
            var logout = AddinAccount.Service.LogoutAsync(state);
            AddinAccount.Poll(true);
            CompleteAsync(logout, completed =>
            {
                if (completed) return true;
                state = AddinAccount.Service.Store.Load();
                Render(false);
                Notice("本机已退出，尚未确认官网是否同步。联网后可在官网「我的设备」中核对并退出该设备。", true);
                return false;
            }, false);
        }

        private void Report(Exception error)
        {
            if (IsDisposed || Disposing || lifetime.IsCancellationRequested) return;
            var accountError = error as AddinAccountError;
            if (accountError != null)
            {
                if (accountError.Status == 409 && challenge != null) { challenge = null; Render(false); }
                Notice(error.Message, true);
            }
            else if (error is OperationCanceledException || error is HttpRequestException)
                Notice("暂时无法连接官网，请检查网络后重试。", true);
            else Notice("无法完成操作，请检查 Windows 用户目录和网络连接。", true);

            if (managing) return;
            if (challenge != null)
            {
                otp.Enabled = true;
                otp.ShowError(650);
            }
            else
            {
                passwordField.ShowError(true, true);
                passwordField.Input.Focus();
            }
        }

        // Deterministic states for screenshot review. No timers or network calls run in preview mode.
        internal void ShowVisualDemo(string mode)
        {
            closeTimer.Stop();
            closeAfterSuccess = false;
            previewOffline = false;
            state = new AddinLocalState { Username = "zhangsan", Nickname = "张审计", Token = "preview-token",
                VerifiedTicks = DateTime.UtcNow.AddMinutes(-12).Ticks,
                TrustUntil = DateTime.UtcNow.AddDays(45).ToString("o", CultureInfo.InvariantCulture) };

            primaryButton.Enabled = verifyPrimary.Enabled = true;
            loginSecondary.Enabled = verifySecondary.Enabled = true;
            logoutButton.Enabled = switchButton.Enabled = registerLink.Enabled = resetLink.Enabled = true;
            verifyPrimary.Visible = true;
            identifierField.Input.Enabled = passwordField.Input.Enabled = true;
            identifierField.Value = "";
            passwordField.Value = "";
            identifierField.SetVisualState(false, false);
            passwordField.SetVisualState(false, false);
            primaryButton.SetDemoState(MorphButtonState.Normal, 0f, 0f);
            verifyPrimary.SetDemoState(MorphButtonState.Normal, 0f, 0f);

            if (mode == "login" || mode == "login-error" || mode == "login-busy" || mode == "login-success")
            {
                challenge = null;
                state = new AddinLocalState();
                Render(false);
                if (mode == "login-error")
                {
                    identifierField.Value = "zhangsan@example.com";
                    identifierField.SetVisualState(false, false);
                    passwordField.SetVisualState(false, true);
                    loginMessage.Text = "密码不正确，请检查后重试。";
                    loginMessage.ForeColor = AccountPalette.Danger;
                }
                else if (mode == "login-busy")
                {
                    identifierField.Value = "zhangsan@example.com";
                    identifierField.SetVisualState(true, false);
                    passwordField.SetVisualState(true, false);
                    primaryButton.SetDemoState(MorphButtonState.Busy, 1f, 320f);
                    loginMessage.Text = "正在核对账号…";
                }
                else if (mode == "login-success")
                {
                    identifierField.Value = "zhangsan@example.com";
                    identifierField.SetVisualState(false, false);
                    passwordField.SetVisualState(false, false);
                    primaryButton.SetDemoState(MorphButtonState.Success, 1f, 900f);
                    loginSecondary.Visible = false;
                    loginMessage.Text = "登录成功";
                    loginMessage.ForeColor = AccountPalette.Mint;
                }
            }
            else if (mode == "switch")
            {
                challenge = null;
                Render(false);
                titleLabel.Text = "切换账号";
                Text = "切换账号";
                subtitleLabel.Text = "新账号登录成功后才会退出原账号";
                loginSecondary.Visible = true;
                loginSecondary.Text = "返回当前账号";
                Notice("输入新账号的登录信息完成切换。");
            }
            else if (mode.StartsWith("verify", StringComparison.Ordinal))
            {
                challenge = new AddinReply { DeviceRequired = true, Challenge = "preview", MaskedEmail = "zh***@qq.com", Ok = true };
                Render(false);
                verifyBanner.SetText("验证码已发送至（10 分钟内有效）", "zh***@qq.com");
                if (mode == "verify-error")
                {
                    otp.SetDemoState("error");
                    verifyMessage.Text = "验证码不正确，请重新输入。";
                    verifyMessage.ForeColor = AccountPalette.Danger;
                }
                else if (mode == "verify-busy")
                {
                    otp.SetDemoState("busy");
                    verifyPrimary.SetDemoState(MorphButtonState.Busy, 1f, 320f);
                    verifyMessage.Text = "正在验证新设备…";
                }
                else if (mode == "verify-success")
                {
                    otp.SetDemoState("merge");
                    verifyPrimary.Visible = false;
                    verifyMessage.Text = "验证成功";
                    verifyMessage.ForeColor = AccountPalette.Mint;
                }
                else if (mode == "verify") otp.SetDemoState("partial");
                else otp.SetDemoState("empty");
            }
            else if (mode == "account-online" || mode == "account-offline")
            {
                challenge = null;
                previewOffline = mode == "account-offline";
                Render(true);
            }
            LayoutContent();
            Invalidate(true);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                closeTimer.Stop(); closeTimer.Dispose();
                try { if (!lifetime.IsCancellationRequested) lifetime.Cancel(); } catch (Exception) { }
                lifetime.Dispose();
                if (brandIcon != null) { brandIcon.Dispose(); brandIcon = null; }
            }
            base.Dispose(disposing);
        }
    }
}
