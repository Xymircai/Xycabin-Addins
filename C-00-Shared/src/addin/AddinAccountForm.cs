using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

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

    // Shared per-user appearance choice (motion preset + brand mark) for both add-ins.
    internal static class AccountWindowPreferences
    {
        internal const string DefaultMotion = "orbit-beam";
        internal const string DefaultBrand = "ribbon";
        internal static string RootOverride;

        private static readonly string[] Motions = { "orbit-beam", "aurora-particles", "pure-sheen", "static" };
        private static readonly string[] Brands = { "axis", "ribbon", "prism" };

        internal static bool ValidMotion(string value) { return Array.IndexOf(Motions, value) >= 0; }
        internal static bool ValidBrand(string value) { return Array.IndexOf(Brands, value) >= 0; }

        private static string PathForUser
        {
            get
            {
                string root = RootOverride ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "XyCabin");
                return Path.Combine(root, "addin-window-prefs.v1.xml");
            }
        }

        internal static void Load(out string motion, out string brand)
        {
            motion = DefaultMotion;
            brand = DefaultBrand;
            try
            {
                string path = PathForUser;
                if (!File.Exists(path)) return;
                var doc = new XmlDocument();
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 16384 }))
                    doc.Load(reader);
                if (doc.DocumentElement == null || doc.DocumentElement.Name != "AddinWindowPrefs") return;
                string m = doc.DocumentElement.GetAttribute("motion");
                string b = doc.DocumentElement.GetAttribute("brand");
                if (ValidMotion(m)) motion = m;
                if (ValidBrand(b)) brand = b;
            }
            catch (Exception) { }
        }

        internal static void Save(string motion, string brand)
        {
            if (!ValidMotion(motion)) motion = DefaultMotion;
            if (!ValidBrand(brand)) brand = DefaultBrand;
            try
            {
                string path = PathForUser;
                string dir = Path.GetDirectoryName(path);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    using (var writer = XmlWriter.Create(temp, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false }))
                    {
                        writer.WriteStartElement("AddinWindowPrefs");
                        writer.WriteAttributeString("version", "1");
                        writer.WriteAttributeString("motion", motion);
                        writer.WriteAttributeString("brand", brand);
                        writer.WriteEndElement();
                    }
                    for (int attempt = 1; ; attempt++)
                    {
                        try
                        {
                            if (File.Exists(path)) File.Replace(temp, path, null);
                            else File.Move(temp, path);
                            break;
                        }
                        catch (IOException)
                        {
                            if (attempt >= 3 || !File.Exists(temp)) throw;
                            Thread.Sleep(30 * attempt);
                        }
                    }
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
            catch (Exception) { }
        }
    }

    internal enum AccountBrandKind { Axis, Ribbon, Prism }
    internal enum MorphButtonState { Normal, Busy, Success }

    // Precision palette, typography (native GDI ClearType via TextRenderer) and vector helpers.
    // Input surfaces use #FEFFFF rather than pure white so Ui.BindEditors preserves them.
    internal static class AccountPalette
    {
        internal static readonly Color PageBg = Color.FromArgb(245, 249, 255);
        internal static readonly Color FieldBg = Color.FromArgb(254, 255, 255);
        internal static readonly Color ErrorBg = Color.FromArgb(255, 249, 250);
        internal static readonly Color Line = Color.FromArgb(196, 212, 236);
        internal static readonly Color LineHover = Color.FromArgb(146, 178, 226);
        internal static readonly Color Accent = Color.FromArgb(37, 99, 235);
        internal static readonly Color PrimaryTop = Color.FromArgb(50, 116, 242);
        internal static readonly Color PrimaryBottom = Color.FromArgb(29, 88, 205);
        internal static readonly Color PrimaryHoverTop = Color.FromArgb(63, 128, 250);
        internal static readonly Color PrimaryHoverBottom = Color.FromArgb(35, 97, 218);
        internal static readonly Color Ink = Color.FromArgb(18, 35, 71);
        internal static readonly Color Ink2 = Color.FromArgb(83, 104, 136);
        internal static readonly Color Ink3 = Color.FromArgb(125, 145, 178);
        internal static readonly Color LabelInk = Color.FromArgb(84, 106, 140);
        internal static readonly Color Mint = Color.FromArgb(15, 155, 113);
        internal static readonly Color MintTop = Color.FromArgb(22, 171, 125);
        internal static readonly Color MintDeep = Color.FromArgb(13, 137, 99);
        internal static readonly Color MintText = Color.FromArgb(14, 143, 105);
        internal static readonly Color Amber = Color.FromArgb(190, 114, 0);
        internal static readonly Color Danger = Color.FromArgb(217, 58, 85);
        internal static readonly Color DangerDeep = Color.FromArgb(207, 46, 75);
        internal static readonly Color SecondaryInk = Color.FromArgb(31, 60, 112);
        internal static readonly Color SecondaryHoverInk = Color.FromArgb(21, 49, 102);
        internal static readonly Color IconBlue = Color.FromArgb(47, 101, 216);

        internal static readonly bool MotionEnabled = ReadMotionSetting();
        private static readonly Dictionary<string, Font> SharedFonts = new Dictionary<string, Font>();
        private const TextFormatFlags TextBaseFlags =
            TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.PreserveGraphicsClipping;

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

        // Shared non-disposed fonts keyed by exact point size & style.
        internal static Font PxFont(float cssPx, FontStyle style)
        {
            float pt = (float)Math.Round(cssPx * 0.75f * 4f) / 4f; // quantize to 0.25pt
            string key = pt.ToString("0.##", CultureInfo.InvariantCulture) + ":" + ((int)style).ToString(CultureInfo.InvariantCulture);
            lock (SharedFonts)
            {
                Font f;
                if (!SharedFonts.TryGetValue(key, out f))
                {
                    f = Ui.MakeFont(pt, style, null);
                    SharedFonts[key] = f;
                }
                return f;
            }
        }

        internal static float Clamp01(float v) { return v < 0f ? 0f : (v > 1f ? 1f : v); }
        internal static float Lerp(float a, float b, float t) { return a + (b - a) * Clamp01(t); }
        internal static Color Mix(Color a, Color b, float t)
        {
            t = Clamp01(t);
            return Color.FromArgb(
                (int)Math.Round(a.A + (b.A - a.A) * t),
                (int)Math.Round(a.R + (b.R - a.R) * t),
                (int)Math.Round(a.G + (b.G - a.G) * t),
                (int)Math.Round(a.B + (b.B - a.B) * t));
        }
        internal static Color Alpha(Color c, float alpha)
        { return Color.FromArgb((int)Math.Round(255f * Clamp01(alpha)), c.R, c.G, c.B); }
        internal static Color Rgba(int r, int g, int b, float alpha)
        { return Color.FromArgb((int)Math.Round(255f * Clamp01(alpha)), r, g, b); }

        internal static float EaseOutCubic(float t)
        { t = Clamp01(t); float u = 1f - t; return 1f - u * u * u; }
        internal static float EaseInOutCubic(float t)
        { t = Clamp01(t); return t < 0.5f ? 4f * t * t * t : 1f - (float)Math.Pow(-2f * t + 2f, 3) / 2f; }
        internal static float EaseOutBack(float t)
        {
            t = Clamp01(t);
            float c1 = 1.70158f, c3 = c1 + 1f, u = t - 1f;
            return 1f + c3 * u * u * u + c1 * u * u;
        }
        internal static float SmoothStep(float t)
        { t = Clamp01(t); return t * t * (3f - 2f * t); }
        internal static float Approach(float current, float target, float dt, float duration)
        {
            if (Math.Abs(target - current) < 0.002f) return target;
            float step = dt / Math.Max(0.01f, duration);
            return target > current ? Math.Min(target, current + step) : Math.Max(target, current - step);
        }
        internal static float ShakeOffset(float progress, float amplitude)
        {
            if (progress <= 0f || progress >= 1f) return 0f;
            return (float)(-amplitude * Math.Exp(-6.2 * progress) * Math.Sin(progress * 23.0));
        }

        internal static GraphicsPath RoundPath(RectangleF r, float radius)
        {
            var path = new GraphicsPath();
            float maxR = Math.Min(r.Width, r.Height) * 0.5f;
            float rad = Math.Max(0f, Math.Min(radius, maxR));
            float d = rad * 2f;
            if (d <= 0.5f) { path.AddRectangle(r); path.CloseFigure(); return path; }
            path.AddArc(r.Left, r.Top, d, d, 180f, 90f);
            path.AddArc(r.Right - d, r.Top, d, d, 270f, 90f);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0f, 90f);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        internal static void FillRound(Graphics g, RectangleF r, float radius, Color color)
        {
            if (r.Width <= 0.5f || r.Height <= 0.5f || color.A == 0) return;
            using (var path = RoundPath(r, radius))
            using (var brush = new SolidBrush(color))
                g.FillPath(brush, path);
        }

        internal static void StrokeRound(Graphics g, RectangleF r, float radius, Color color, float width)
        {
            if (r.Width <= 0.5f || r.Height <= 0.5f || color.A == 0) return;
            using (var path = RoundPath(r, radius))
            using (var pen = new Pen(color, Math.Max(0.75f, width)) { LineJoin = LineJoin.Round })
                g.DrawPath(pen, path);
        }

        internal static void FillRoundGradientV(Graphics g, RectangleF r, float radius, Color top, Color bottom)
        {
            if (r.Width <= 0.5f || r.Height <= 0.5f) return;
            using (var path = RoundPath(r, radius))
            using (var grad = new LinearGradientBrush(new RectangleF(r.X, r.Y - 1f, r.Width, r.Height + 2f), top, bottom, 90f))
                g.FillPath(grad, path);
        }

        // Smooth multi-layer ambient drop shadow without stepped bands.
        internal static void DrawSoftShadow(Graphics g, RectangleF rect, float radius, Color color, float spread, float offsetY, float maxAlpha)
        {
            if (rect.Width <= 1f || rect.Height <= 1f || maxAlpha <= 0.002f) return;
            const int layers = 3;
            for (int i = layers; i >= 1; i--)
            {
                float t = i / (float)layers;
                float expand = spread * t;
                float yOff = offsetY * (0.45f + 0.55f * t);
                float a = maxAlpha * (1f - t * 0.68f) * (1f / layers) * 1.40f;
                RectangleF sr = new RectangleF(rect.X - expand * 0.55f, rect.Y + yOff - expand * 0.25f, rect.Width + expand * 1.1f, rect.Height + expand * 0.85f);
                FillRound(g, sr, radius + expand * 0.45f, Alpha(color, a));
            }
        }

        // Outer soft focus/error halo (painted outside the field border on the unified canvas).
        internal static void DrawOuterHalo(Graphics g, RectangleF rect, float radius, Color color, float spread, float maxAlpha)
        {
            if (maxAlpha <= 0.002f || spread <= 0.2f) return;
            const int rings = 3;
            for (int i = rings; i >= 1; i--)
            {
                float t = i / (float)rings;
                float pad = spread * t;
                float a = maxAlpha * (1f - t * 0.62f) * 0.58f;
                RectangleF hr = RectangleF.Inflate(rect, pad, pad);
                FillRound(g, hr, radius + pad, Alpha(color, a));
            }
        }

        // Crisp native GDI ClearType text measurement & rendering.
        internal static int MeasureTextWidth(Graphics g, string text, Font font)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            return TextRenderer.MeasureText(g, text, font, new Size(int.MaxValue, int.MaxValue), TextBaseFlags).Width;
        }

        internal static void DrawText(Graphics g, string text, Font font, Color color, RectangleF rect, HorizontalAlignment align, bool ellipsis)
        {
            if (string.IsNullOrEmpty(text) || rect.Width <= 1f || rect.Height <= 1f) return;
            Rectangle r = new Rectangle(
                (int)Math.Round(rect.X),
                (int)Math.Round(rect.Y),
                Math.Max(1, (int)Math.Round(rect.Width)),
                Math.Max(1, (int)Math.Round(rect.Height)));
            TextFormatFlags flags = TextBaseFlags | TextFormatFlags.VerticalCenter;
            if (align == HorizontalAlignment.Center) flags |= TextFormatFlags.HorizontalCenter;
            else if (align == HorizontalAlignment.Right) flags |= TextFormatFlags.Right;
            else flags |= TextFormatFlags.Left;
            if (ellipsis) flags |= TextFormatFlags.EndEllipsis;
            Color opaque = Color.FromArgb(255, color.R, color.G, color.B);
            TextRenderer.DrawText(g, text, font, r, opaque, flags);
        }

        // Used only during transient alpha/scale animations (button morph fade or OTP digit pop).
        internal static void DrawAnimatedText(Graphics g, string text, Font font, Color color, RectangleF rect, StringAlignment align)
        {
            if (string.IsNullOrEmpty(text) || rect.Width <= 1f || rect.Height <= 1f || color.A == 0) return;
            TextRenderingHint prev = g.TextRenderingHint;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            try
            {
                using (var brush = new SolidBrush(color))
                using (var fmt = new StringFormat(StringFormat.GenericTypographic))
                {
                    fmt.Alignment = align;
                    fmt.LineAlignment = StringAlignment.Center;
                    fmt.FormatFlags |= StringFormatFlags.NoWrap;
                    g.DrawString(text, font, brush, rect, fmt);
                }
            }
            finally { g.TextRenderingHint = prev; }
        }

        internal static void DrawCheck(Graphics g, RectangleF box, Color color, float thickness, float progress)
        {
            if (progress <= 0.01f) return;
            PointF a = new PointF(box.Left + box.Width * 0.18f, box.Top + box.Height * 0.52f);
            PointF b = new PointF(box.Left + box.Width * 0.42f, box.Top + box.Height * 0.76f);
            PointF c = new PointF(box.Left + box.Width * 0.82f, box.Top + box.Height * 0.26f);
            using (var pen = new Pen(color, thickness) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                float first = Math.Min(1f, progress / 0.42f);
                if (first > 0f)
                    g.DrawLine(pen, a, new PointF(a.X + (b.X - a.X) * first, a.Y + (b.Y - a.Y) * first));
                float second = Clamp01((progress - 0.42f) / 0.58f);
                if (second > 0f)
                    g.DrawLine(pen, b, new PointF(b.X + (c.X - b.X) * second, b.Y + (c.Y - b.Y) * second));
            }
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
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.Clear(Color.Transparent);
                        BrandArt.Draw(g, new RectangleF(0, 0, size, size), AccountBrandKind.Ribbon, 1.35f, 0f, false, 1f);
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

    internal sealed class AccountHostTheme
    {
        internal readonly string Key;
        internal readonly Color Aura1, Aura2, Aura3, Border, BeamA, BeamB, BeamTail, SweepA, SweepB;
        internal readonly Color Particle1, Particle2, Particle3;
        internal readonly Color SecHoverBorder, SecHoverGlow;

        private AccountHostTheme(string key, Color aura1, Color aura2, Color aura3, Color border,
            Color beamA, Color beamB, Color beamTail, Color sweepA, Color sweepB,
            Color particle1, Color particle2, Color particle3, Color secHoverBorder, Color secHoverGlow)
        {
            Key = key;
            Aura1 = aura1; Aura2 = aura2; Aura3 = aura3; Border = border;
            BeamA = beamA; BeamB = beamB; BeamTail = beamTail; SweepA = sweepA; SweepB = sweepB;
            Particle1 = particle1; Particle2 = particle2; Particle3 = particle3;
            SecHoverBorder = secHoverBorder; SecHoverGlow = secHoverGlow;
        }

        internal static readonly AccountHostTheme Excel = new AccountHostTheme(
            "excel",
            AccountPalette.Rgba(16, 176, 128, 0.25f),
            AccountPalette.Rgba(42, 196, 184, 0.20f),
            AccountPalette.Rgba(106, 182, 255, 0.16f),
            AccountPalette.Rgba(18, 146, 110, 0.26f),
            Color.FromArgb(16, 184, 134), Color.FromArgb(56, 136, 246), Color.FromArgb(52, 211, 153),
            Color.FromArgb(16, 186, 138), Color.FromArgb(56, 158, 246),
            Color.FromArgb(16, 168, 122), Color.FromArgb(42, 162, 198), Color.FromArgb(96, 152, 248),
            AccountPalette.Rgba(16, 145, 106, 0.42f), Color.FromArgb(16, 155, 113));

        internal static readonly AccountHostTheme Word = new AccountHostTheme(
            "word",
            AccountPalette.Rgba(59, 118, 246, 0.31f),
            AccountPalette.Rgba(104, 108, 244, 0.25f),
            AccountPalette.Rgba(120, 194, 255, 0.21f),
            AccountPalette.Rgba(56, 110, 232, 0.28f),
            Color.FromArgb(62, 124, 252), Color.FromArgb(122, 110, 248), Color.FromArgb(129, 140, 248),
            Color.FromArgb(48, 126, 250), Color.FromArgb(114, 120, 252),
            Color.FromArgb(59, 118, 246), Color.FromArgb(108, 116, 242), Color.FromArgb(96, 152, 248),
            AccountPalette.Rgba(56, 108, 232, 0.44f), Color.FromArgb(59, 118, 246));

        internal static AccountHostTheme Current
        {
            get
            {
#if WPS_WORD
                return Word;
#else
                return Excel;
#endif
            }
        }
    }

    // 2x supersampled vector artwork matching the three official XyCabin dynamic brands.
    internal static class BrandArt
    {
        private sealed class PathSampler
        {
            internal readonly PointF[] Points;
            internal readonly float[] Cumulative;
            internal readonly float Total;

            internal PathSampler(GraphicsPath source)
            {
                using (var flat = (GraphicsPath)source.Clone())
                {
                    flat.Flatten(null, 0.15f);
                    var list = new List<PointF>();
                    foreach (PointF p in flat.PathPoints)
                    {
                        if (list.Count == 0 || Dist(list[list.Count - 1], p) > 0.01f) list.Add(p);
                    }
                    if (list.Count > 1 && Dist(list[0], list[list.Count - 1]) > 0.01f) list.Add(list[0]);
                    Points = list.ToArray();
                    Cumulative = new float[Points.Length];
                    float total = 0f;
                    for (int i = 1; i < Points.Length; i++)
                    {
                        total += Dist(Points[i - 1], Points[i]);
                        Cumulative[i] = total;
                    }
                    Total = Math.Max(0.001f, total);
                }
            }

            private static float Dist(PointF a, PointF b)
            {
                float dx = a.X - b.X, dy = a.Y - b.Y;
                return (float)Math.Sqrt(dx * dx + dy * dy);
            }

            internal PointF At(float distance)
            {
                float d = ((distance % Total) + Total) % Total;
                int lo = 1, hi = Points.Length - 1;
                while (lo < hi)
                {
                    int mid = (lo + hi) >> 1;
                    if (Cumulative[mid] < d) lo = mid + 1; else hi = mid;
                }
                int i = lo;
                float span = Cumulative[i] - Cumulative[i - 1];
                float t = span > 0.0001f ? (d - Cumulative[i - 1]) / span : 0f;
                return new PointF(
                    Points[i - 1].X + (Points[i].X - Points[i - 1].X) * t,
                    Points[i - 1].Y + (Points[i].Y - Points[i - 1].Y) * t);
            }
        }

        private static readonly PathSampler OrbitSampler, RibbonSampler, DiamondSampler;
        [ThreadStatic] private static Dictionary<long, Bitmap> ssaaPool;

        static BrandArt()
        {
            using (var o = BuildOrbit()) OrbitSampler = new PathSampler(o);
            using (var r = BuildRibbon()) RibbonSampler = new PathSampler(r);
            using (var d = BuildDiamond()) DiamondSampler = new PathSampler(d);
        }

        private static GraphicsPath BuildStar()
        {
            var p = new GraphicsPath();
            p.AddBezier(32f, 15f, 34f, 27f, 36f, 29f, 46f, 32f);
            p.AddBezier(46f, 32f, 36f, 35f, 34f, 37f, 32f, 49f);
            p.AddBezier(32f, 49f, 30f, 37f, 28f, 35f, 18f, 32f);
            p.AddBezier(18f, 32f, 28f, 29f, 30f, 27f, 32f, 15f);
            p.CloseFigure();
            return p;
        }
        private static GraphicsPath BuildOrbit()
        {
            var p = new GraphicsPath();
            p.AddBezier(9f, 46f, 3f, 37f, 44f, 8f, 54f, 18f);
            p.AddBezier(54f, 18f, 64f, 28f, 20f, 61f, 9f, 46f);
            p.CloseFigure();
            return p;
        }
        private static GraphicsPath BuildRibbon()
        {
            var p = new GraphicsPath();
            p.AddBezier(32f, 32f, 26f, 24f, 22f, 20f, 17f, 20f);
            p.AddBezier(17f, 20f, 4f, 20f, 4f, 44f, 17f, 44f);
            p.AddBezier(17f, 44f, 27f, 44f, 37f, 20f, 47f, 20f);
            p.AddBezier(47f, 20f, 60f, 20f, 60f, 44f, 47f, 44f);
            p.AddBezier(47f, 44f, 42f, 44f, 38f, 40f, 32f, 32f);
            p.CloseFigure();
            return p;
        }
        private static GraphicsPath BuildDiamond()
        {
            var p = new GraphicsPath();
            p.AddPolygon(new[] { new PointF(32f, 6f), new PointF(57f, 30f), new PointF(32f, 57f), new PointF(7f, 30f) });
            p.CloseFigure();
            return p;
        }
        private static GraphicsPath BuildPolygon(float[] coords)
        {
            var pts = new PointF[coords.Length / 2];
            for (int i = 0; i < pts.Length; i++) pts[i] = new PointF(coords[i * 2], coords[i * 2 + 1]);
            var p = new GraphicsPath();
            p.AddPolygon(pts);
            p.CloseFigure();
            return p;
        }

        private static Color White(float a) { return AccountPalette.Rgba(255, 255, 255, a); }
        private static float Pulse(float t, float period) { return 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * t / period); }

        // Smooth tapered comet trace with non-overlapping flat segments and soft glow.
        private static void DrawSmoothTrace(Graphics g, PathSampler geo, float headProgress, float coreWidth, float maxAlpha, float arcFraction, float hoverBoost)
        {
            const int steps = 26;
            float arcLen = geo.Total * arcFraction;
            float headDist = headProgress * geo.Total;
            float stepLen = arcLen / steps;
            float glowBoost = 1f + 0.35f * hoverBoost;

            using (var glowPen = new Pen(Color.White, coreWidth * 1.9f) { StartCap = LineCap.Flat, EndCap = LineCap.Flat, LineJoin = LineJoin.Round })
            using (var corePen = new Pen(Color.White, coreWidth) { StartCap = LineCap.Flat, EndCap = LineCap.Flat, LineJoin = LineJoin.Round })
            {
                for (int i = 0; i < steps; i++)
                {
                    float u = (i + 0.5f) / steps;
                    float env = (float)Math.Pow(Math.Sin(Math.PI * Math.Pow(u, 0.72)), 1.25);
                    if (env < 0.02f) continue;
                    PointF p0 = geo.At(headDist - arcLen + i * stepLen);
                    PointF p1 = geo.At(headDist - arcLen + (i + 1.08f) * stepLen);
                    glowPen.Color = White(Math.Min(1f, env * maxAlpha * 0.32f * glowBoost));
                    g.DrawLine(glowPen, p0, p1);
                    corePen.Color = White(Math.Min(1f, env * maxAlpha));
                    g.DrawLine(corePen, p0, p1);
                }
            }
            PointF tip = geo.At(headDist - arcLen * 0.14f);
            float r = coreWidth * 0.56f;
            using (var tipBrush = new SolidBrush(White(Math.Min(1f, maxAlpha))))
                g.FillEllipse(tipBrush, tip.X - r, tip.Y - r, r * 2f, r * 2f);
        }

        private static Bitmap AcquireScratch(int w, int h)
        {
            if (ssaaPool == null) ssaaPool = new Dictionary<long, Bitmap>();
            long key = ((long)w << 32) | (uint)h;
            Bitmap bmp;
            if (!ssaaPool.TryGetValue(key, out bmp))
            {
                if (ssaaPool.Count >= 8)
                {
                    foreach (Bitmap old in ssaaPool.Values) old.Dispose();
                    ssaaPool.Clear();
                }
                bmp = new Bitmap(w, h, PixelFormat.Format32bppPArgb);
                ssaaPool[key] = bmp;
            }
            return bmp;
        }

        internal static void Draw(Graphics g, RectangleF dest, AccountBrandKind kind, float tracePhase, float breatheTime, float hoverT, bool drawShadow, float dpiScale)
        {
            if (dest.Width <= 1f || dest.Height <= 1f) return;
            if (SystemInformation.HighContrast)
            {
                AccountPalette.FillRound(g, dest, dest.Width * 0.25f, SystemColors.Highlight);
                using (var star = BuildStar())
                {
                    GraphicsState st = g.Save();
                    try
                    {
                        g.TranslateTransform(dest.Left, dest.Top);
                        g.ScaleTransform(dest.Width / 64f, dest.Height / 64f);
                        using (var b = new SolidBrush(SystemColors.Window)) g.FillPath(b, star);
                    }
                    finally { g.Restore(st); }
                }
                return;
            }

            if (drawShadow)
                AccountPalette.DrawSoftShadow(g, dest, dest.Width * 0.25f, Color.FromArgb(31, 78, 198), 7f * dpiScale, 3.8f * dpiScale, 0.26f);

            int sw = Math.Max(32, Math.Min(256, (int)Math.Ceiling(dest.Width * 2f)));
            int sh = Math.Max(32, Math.Min(256, (int)Math.Ceiling(dest.Height * 2f)));
            Bitmap scratch = AcquireScratch(sw, sh);
            using (Graphics sg = Graphics.FromImage(scratch))
            {
                sg.Clear(Color.Transparent);
                sg.SmoothingMode = SmoothingMode.HighQuality;
                sg.CompositingQuality = CompositingQuality.HighQuality;
                sg.PixelOffsetMode = PixelOffsetMode.HighQuality;
                sg.ScaleTransform(sw / 64f, sh / 64f);
                DrawBadge64(sg, kind, tracePhase, breatheTime, hoverT);
            }
            InterpolationMode prevInterp = g.InterpolationMode;
            CompositingQuality prevComp = g.CompositingQuality;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.CompositingQuality = CompositingQuality.HighQuality;
            try { g.DrawImage(scratch, dest, new RectangleF(0, 0, sw, sh), GraphicsUnit.Pixel); }
            finally { g.InterpolationMode = prevInterp; g.CompositingQuality = prevComp; }
        }

        // Overload for static icon creation.
        internal static void Draw(Graphics g, RectangleF dest, AccountBrandKind kind, float time, float hoverT, bool drawShadow, float dpiScale)
        {
            Draw(g, dest, kind, time / 2.4f, time, hoverT, drawShadow, dpiScale);
        }

        private static void DrawBadge64(Graphics g, AccountBrandKind kind, float tracePhase, float breatheTime, float hoverT)
        {
            using (var clip = AccountPalette.RoundPath(new RectangleF(0.4f, 0.4f, 63.2f, 63.2f), 15.8f))
            {
                g.SetClip(clip, CombineMode.Replace);
                using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), Color.FromArgb(88, 138, 255), Color.FromArgb(21, 31, 97), 50f))
                {
                    grad.InterpolationColors = new ColorBlend(3)
                    {
                        Colors = new[] { Color.FromArgb(88, 138, 255), Color.FromArgb(48, 77, 199), Color.FromArgb(21, 31, 97) },
                        Positions = new[] { 0f, 0.56f, 1f }
                    };
                    g.FillPath(grad, clip);
                }
                // Delicate top glass gloss sheen
                using (var gloss = new LinearGradientBrush(new RectangleF(0, 0, 64, 28), White(0.16f), White(0f), 90f))
                    g.FillRectangle(gloss, 0f, 0f, 64f, 28f);

                using (var rim = AccountPalette.RoundPath(new RectangleF(1.5f, 1.5f, 61f, 61f), 14.5f))
                using (var pen = new Pen(White(0.26f), 1.4f))
                    g.DrawPath(pen, rim);

                DrawShape64(g, kind, tracePhase, breatheTime, hoverT);
                g.ResetClip();
            }
        }

        private static void DrawShape64(Graphics g, AccountBrandKind kind, float tracePhase, float breatheTime, float hoverT)
        {
            Color lightMid = White(0.42f);
            Color lightEdge = White(0.96f);
            float tracePulse = AccountPalette.Lerp(0.76f, 1f, Pulse(breatheTime, 2.4f));

            if (kind == AccountBrandKind.Ribbon)
            {
                float axisAlpha = AccountPalette.Lerp(0.46f, 0.88f, Pulse(breatheTime, 3.2f)) * 0.62f;
                using (var pen = new Pen(White(axisAlpha), 2.0f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawLine(pen, 24f, 55f, 40f, 9f);

                using (var ribbon = BuildRibbon())
                using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), lightEdge, lightEdge, 37f))
                {
                    grad.InterpolationColors = new ColorBlend(3)
                    {
                        Colors = new[] { lightEdge, lightMid, lightEdge },
                        Positions = new[] { 0f, 0.55f, 1f }
                    };
                    using (var pen = new Pen(grad, 6.0f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                        g.DrawPath(pen, ribbon);
                }
                using (var under = new GraphicsPath())
                {
                    under.AddBezier(25f, 39f, 29.67f, 34.33f, 34.33f, 29.67f, 39f, 25f);
                    using (var pen = new Pen(Color.FromArgb(110, 16, 24, 50), 9.0f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        g.DrawPath(pen, under);
                }
                using (var over = new GraphicsPath())
                {
                    over.AddBezier(23f, 41f, 29f, 36f, 35f, 28f, 41f, 23f);
                    using (var pen = new Pen(White(0.96f), 6.0f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        g.DrawPath(pen, over);
                }
                DrawSmoothTrace(g, RibbonSampler, tracePhase, 4.4f, 0.96f * tracePulse, 0.14f, hoverT);
            }
            else if (kind == AccountBrandKind.Prism)
            {
                using (var diamond = BuildDiamond())
                {
                    using (var fill = new SolidBrush(White(0.14f))) g.FillPath(fill, diamond);
                    using (var pen = new Pen(White(0.94f), 2.4f) { LineJoin = LineJoin.Round }) g.DrawPath(pen, diamond);
                }
                using (var top = BuildPolygon(new[] { 32f, 6f, 7f, 30f, 32f, 21f, 57f, 30f }))
                using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), White(0.96f), White(0.45f), 37f))
                    g.FillPath(grad, top);
                using (var bottom = BuildPolygon(new[] { 32f, 57f, 7f, 30f, 32f, 40f, 57f, 30f }))
                using (var fill = new SolidBrush(White(0.48f)))
                    g.FillPath(fill, bottom);

                float breathe = AccountPalette.Lerp(0.82f, 1f, Pulse(breatheTime, 3.2f));
                GraphicsState st = g.Save();
                try
                {
                    g.TranslateTransform(32f, 32f);
                    if (hoverT > 0.001f) g.RotateTransform(45f * AccountPalette.EaseOutCubic(hoverT));
                    g.TranslateTransform(-32f, -32f);
                    using (var inner = BuildPolygon(new[] { 32f, 13f, 49f, 31f, 32f, 49f, 15f, 31f }))
                    {
                        using (var fill = new SolidBrush(Color.FromArgb((int)(96 * breathe), 16, 24, 50))) g.FillPath(fill, inner);
                        using (var pen = new Pen(White(0.95f * breathe), 1.6f) { LineJoin = LineJoin.Round }) g.DrawPath(pen, inner);
                    }
                    using (var star = BuildStar())
                    {
                        using (var glow = new Pen(White((0.30f + 0.22f * hoverT) * breathe), 2.8f) { LineJoin = LineJoin.Round }) g.DrawPath(glow, star);
                        using (var fill = new SolidBrush(White(breathe))) g.FillPath(fill, star);
                    }
                }
                finally { g.Restore(st); }
                DrawSmoothTrace(g, DiamondSampler, tracePhase, 3.0f, 0.94f * tracePulse, 0.14f, hoverT);
            }
            else
            {
                using (var pen = new Pen(White(0.55f), 1.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawLine(pen, 32f, 6f, 32f, 58f);
                    g.DrawLine(pen, 7f, 32f, 57f, 32f);
                }
                using (var orbit = BuildOrbit())
                using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), lightEdge, lightEdge, 37f))
                {
                    grad.InterpolationColors = new ColorBlend(3)
                    {
                        Colors = new[] { lightEdge, lightMid, lightEdge },
                        Positions = new[] { 0f, 0.55f, 1f }
                    };
                    using (var pen = new Pen(grad, 3.3f) { LineJoin = LineJoin.Round }) g.DrawPath(pen, orbit);
                }
                DrawSmoothTrace(g, OrbitSampler, tracePhase, 3.2f, 0.95f * tracePulse, 0.14f, hoverT);

                float nodeP = Pulse(breatheTime, 2.4f);
                float nodeR = 3.5f * AccountPalette.Lerp(0.92f, 1.16f, nodeP);
                using (var halo = new SolidBrush(White(0.28f * nodeP)))
                    g.FillEllipse(halo, 50f - nodeR * 1.75f, 17.2f - nodeR * 1.75f, nodeR * 3.5f, nodeR * 3.5f);
                using (var node = new SolidBrush(White(AccountPalette.Lerp(0.80f, 1f, nodeP))))
                    g.FillEllipse(node, 50f - nodeR, 17.2f - nodeR, nodeR * 2f, nodeR * 2f);

                float breathe = AccountPalette.Lerp(0.82f, 1f, Pulse(breatheTime, 3.2f));
                GraphicsState st = g.Save();
                try
                {
                    g.TranslateTransform(32f, 32f);
                    if (hoverT > 0.001f) g.RotateTransform(24f * AccountPalette.EaseOutCubic(hoverT));
                    g.TranslateTransform(-32f, -32f);
                    using (var star = BuildStar())
                    {
                        using (var glow = new Pen(White((0.30f + 0.22f * hoverT) * breathe), 2.8f) { LineJoin = LineJoin.Round }) g.DrawPath(glow, star);
                        using (var fill = new SolidBrush(White(breathe))) g.FillPath(fill, star);
                    }
                }
                finally { g.Restore(st); }
            }
        }

        internal static string Key(AccountBrandKind kind)
        { return kind == AccountBrandKind.Axis ? "axis" : kind == AccountBrandKind.Prism ? "prism" : "ribbon"; }
        internal static AccountBrandKind Parse(string key)
        { return key == "axis" ? AccountBrandKind.Axis : key == "prism" ? AccountBrandKind.Prism : AccountBrandKind.Ribbon; }
        internal static AccountBrandKind Next(AccountBrandKind kind)
        { return kind == AccountBrandKind.Axis ? AccountBrandKind.Ribbon : kind == AccountBrandKind.Ribbon ? AccountBrandKind.Prism : AccountBrandKind.Axis; }
    }

    internal enum AccountGlyph
    {
        None, UserPlus, Key, ArrowLeft, Refresh, Sparkle, Close, Check,
        MotionOrbit, MotionSparkle, MotionSheen, MotionStatic
    }

    // Crisp vector UI icons drawn in 24x24 normalized coordinates.
    internal static class AccountGlyphs
    {
        private static GraphicsPath Star24()
        {
            var p = new GraphicsPath();
            p.AddBezier(12f, 2.5f, 13.1f, 8.1f, 15.9f, 10.9f, 21.5f, 12f);
            p.AddBezier(21.5f, 12f, 15.9f, 13.1f, 13.1f, 15.9f, 12f, 21.5f);
            p.AddBezier(12f, 21.5f, 10.9f, 15.9f, 8.1f, 13.1f, 2.5f, 12f);
            p.AddBezier(2.5f, 12f, 8.1f, 10.9f, 10.9f, 8.1f, 12f, 2.5f);
            p.CloseFigure();
            return p;
        }

        internal static void Draw(Graphics g, RectangleF dest, AccountGlyph glyph, Color color, float stroke)
        {
            if (glyph == AccountGlyph.None || dest.Width <= 0.5f || dest.Height <= 0.5f) return;
            GraphicsState st = g.Save();
            try
            {
                g.SmoothingMode = SmoothingMode.HighQuality;
                float side = Math.Min(dest.Width, dest.Height);
                float sc = side / 24f;
                g.TranslateTransform(dest.Left + (dest.Width - side) * 0.5f, dest.Top + (dest.Height - side) * 0.5f);
                g.ScaleTransform(sc, sc);
                using (var pen = new Pen(color, stroke) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                using (var fill = new SolidBrush(color))
                {
                    switch (glyph)
                    {
                        case AccountGlyph.UserPlus:
                            g.DrawEllipse(pen, 5f, 3.5f, 7f, 7f);
                            using (var body = new GraphicsPath())
                            {
                                body.AddLine(15f, 21f, 15f, 19f);
                                body.AddBezier(15f, 19f, 15f, 16.8f, 13.2f, 15f, 11f, 15f);
                                body.AddLine(11f, 15f, 6f, 15f);
                                body.AddBezier(6f, 15f, 3.8f, 15f, 2f, 16.8f, 2f, 19f);
                                body.AddLine(2f, 19f, 2f, 21f);
                                g.DrawPath(pen, body);
                            }
                            g.DrawLine(pen, 19f, 8f, 19f, 14f);
                            g.DrawLine(pen, 16f, 11f, 22f, 11f);
                            break;
                        case AccountGlyph.Key:
                            g.DrawEllipse(pen, 4f, 11f, 8f, 8f);
                            g.DrawLine(pen, 10.9f, 12.1f, 20f, 3f);
                            g.DrawLine(pen, 17f, 6f, 20f, 9f);
                            g.DrawLine(pen, 14.5f, 8.5f, 17f, 11f);
                            break;
                        case AccountGlyph.ArrowLeft:
                            g.DrawLine(pen, 19f, 12f, 5f, 12f);
                            g.DrawLine(pen, 11f, 6f, 5f, 12f);
                            g.DrawLine(pen, 5f, 12f, 11f, 18f);
                            break;
                        case AccountGlyph.Refresh:
                            g.DrawArc(pen, 3f, 3f, 18f, 18f, -55f, 305f);
                            g.DrawLine(pen, 21f, 3f, 21f, 9f);
                            g.DrawLine(pen, 21f, 9f, 15f, 9f);
                            break;
                        case AccountGlyph.Sparkle:
                            using (var star = Star24()) g.FillPath(fill, star);
                            using (var dot = new SolidBrush(AccountPalette.Alpha(color, 0.72f)))
                                g.FillEllipse(dot, 17.1f, 3.9f, 3f, 3f);
                            break;
                        case AccountGlyph.MotionSparkle:
                            using (var p = new GraphicsPath())
                            {
                                p.AddLines(new[]
                                {
                                    new PointF(12f, 3f), new PointF(13.8f, 8.2f), new PointF(19f, 10f), new PointF(13.8f, 11.8f),
                                    new PointF(12f, 17f), new PointF(10.2f, 11.8f), new PointF(5f, 10f), new PointF(10.2f, 8.2f)
                                });
                                p.CloseFigure();
                                g.DrawPath(pen, p);
                            }
                            g.FillEllipse(fill, 17.5f, 16.5f, 3f, 3f);
                            break;
                        case AccountGlyph.Close:
                            g.DrawLine(pen, 3.2f, 3.2f, 20.8f, 20.8f);
                            g.DrawLine(pen, 20.8f, 3.2f, 3.2f, 20.8f);
                            break;
                        case AccountGlyph.Check:
                            g.DrawLine(pen, 5f, 12.5f, 9.5f, 17f);
                            g.DrawLine(pen, 9.5f, 17f, 19f, 7.5f);
                            break;
                        case AccountGlyph.MotionOrbit:
                            GraphicsState rot = g.Save();
                            try
                            {
                                g.TranslateTransform(12f, 12f);
                                g.RotateTransform(-35f);
                                g.TranslateTransform(-12f, -12f);
                                g.DrawEllipse(pen, 3f, 7.8f, 18f, 8.4f);
                            }
                            finally { g.Restore(rot); }
                            g.FillEllipse(fill, 15.7f, 5.7f, 3.6f, 3.6f);
                            break;
                        case AccountGlyph.MotionSheen:
                            using (var rect = AccountPalette.RoundPath(new RectangleF(4f, 4f, 16f, 16f), 4f)) g.DrawPath(pen, rect);
                            g.DrawLine(pen, 8f, 4f, 13f, 4f);
                            break;
                        case AccountGlyph.MotionStatic:
                            g.DrawEllipse(pen, 5f, 5f, 14f, 14f);
                            g.DrawLine(pen, 9.5f, 9.5f, 14.5f, 14.5f);
                            break;
                    }
                }
            }
            finally { g.Restore(st); }
        }

        internal static void DrawEye(Graphics g, RectangleF box, float openT, Color color)
        {
            if (box.Width <= 0.5f || box.Height <= 0.5f) return;
            float open = AccountPalette.Clamp01(openT);
            float closed = 1f - open;
            GraphicsState st = g.Save();
            try
            {
                g.SmoothingMode = SmoothingMode.HighQuality;
                float side = Math.Min(box.Width, box.Height);
                float sc = side / 24f;
                g.TranslateTransform(box.Left + (box.Width - side) * 0.5f, box.Top + (box.Height - side) * 0.5f);
                g.ScaleTransform(sc, sc);
                if (open > 0.04f)
                {
                    using (var pen = new Pen(AccountPalette.Alpha(color, open), 1.85f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                    using (var eye = new GraphicsPath())
                    {
                        eye.AddBezier(2.5f, 12f, 5.2f, 6.8f, 18.8f, 6.8f, 21.5f, 12f);
                        eye.AddBezier(21.5f, 12f, 18.8f, 17.2f, 5.2f, 17.2f, 2.5f, 12f);
                        eye.CloseFigure();
                        g.DrawPath(pen, eye);
                        if (open > 0.40f)
                        {
                            using (var pupil = new SolidBrush(AccountPalette.Alpha(color, open)))
                                g.FillEllipse(pupil, 9.2f, 9.2f, 5.6f, 5.6f);
                        }
                    }
                }
                if (closed > 0.04f)
                {
                    using (var pen = new Pen(AccountPalette.Alpha(color, closed), 1.85f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                    using (var lash = new GraphicsPath())
                    {
                        lash.AddBezier(3f, 10.5f, 6.2f, 15.2f, 17.8f, 15.2f, 21f, 10.5f);
                        g.DrawPath(pen, lash);
                        g.DrawLine(pen, 7.2f, 13.6f, 5.8f, 16.6f);
                        g.DrawLine(pen, 12f, 14.5f, 12f, 17.8f);
                        g.DrawLine(pen, 16.8f, 13.6f, 18.2f, 16.6f);
                    }
                }
            }
            finally { g.Restore(st); }
        }
    }

    // Unified single-pass frosted glass backdrop, Gaussian aurora, radial-gradient stardust and liquid perimeter beam.
    internal sealed class AccountScene
    {
        private sealed class Particle
        {
            internal float X, Y, R, Vx, Vy, Phase, Speed, BaseAlpha;
            internal int ToneIndex;
            internal bool Star;
        }

        private static readonly Dictionary<string, Bitmap> AuroraCache = new Dictionary<string, Bitmap>();
        private static readonly Dictionary<string, Bitmap> GlowSpriteCache = new Dictionary<string, Bitmap>();

        private readonly AccountHostTheme theme = AccountHostTheme.Current;
        private readonly List<Particle> orbitParticles = new List<Particle>();
        private readonly List<Particle> auroraParticles = new List<Particle>();
        private bool particlesBuilt;

        internal float Time = 1.45f;
        internal string Motion = AccountWindowPreferences.DefaultMotion;
        internal int Width = 364;
        internal int Height = 336;
        internal float Scale = 1f;
        internal float WindowCornerLogical = 8.5f;

        internal void SetGeometry(int width, int height, float scale, float cornerLogical)
        {
            Width = Math.Max(1, width);
            Height = Math.Max(1, height);
            Scale = scale <= 0.1f ? 1f : scale;
            WindowCornerLogical = cornerLogical;
        }

        private static float SeededRand(ref int state)
        {
            long s = state % 2147483647L;
            if (s <= 0) s += 2147483646L;
            s = (s * 16807L) % 2147483647L;
            state = (int)s;
            return (float)((s - 1) / 2147483646.0);
        }

        private void BuildParticles()
        {
            if (particlesBuilt) return;
            particlesBuilt = true;
            int seed = 202703;
            for (int i = 0; i < 20; i++)
            {
                bool isStar = i < 7;
                var p = new Particle();
                p.X = 12f + SeededRand(ref seed) * 340f;
                p.Y = 12f + SeededRand(ref seed) * 312f;
                p.R = isStar ? (2.5f + SeededRand(ref seed) * 1.9f) : (1.1f + SeededRand(ref seed) * 1.7f);
                p.Vx = (SeededRand(ref seed) - 0.5f) * (isStar ? 3.4f : 5.4f);
                p.Vy = -(2.2f + SeededRand(ref seed) * (isStar ? 3.6f : 5.2f));
                p.Phase = SeededRand(ref seed) * (float)(Math.PI * 2.0);
                p.Speed = isStar ? (1.15f + SeededRand(ref seed) * 1.15f) : (0.85f + SeededRand(ref seed) * 0.9f);
                p.BaseAlpha = isStar ? (0.36f + SeededRand(ref seed) * 0.30f) : (0.24f + SeededRand(ref seed) * 0.28f);
                p.Star = isStar;
                float tone = SeededRand(ref seed);
                p.ToneIndex = tone < 0.48f ? 0 : tone < 0.80f ? 1 : 2;
                orbitParticles.Add(p);
            }
            seed = 202701;
            for (int i = 0; i < 14; i++)
            {
                var p = new Particle();
                p.X = 12f + SeededRand(ref seed) * 340f;
                p.Y = 12f + SeededRand(ref seed) * 312f;
                p.R = 1.2f + SeededRand(ref seed) * 1.9f;
                p.Vx = (SeededRand(ref seed) - 0.5f) * 4.2f;
                p.Vy = -(3.0f + SeededRand(ref seed) * 5.0f);
                p.Phase = SeededRand(ref seed) * (float)(Math.PI * 2.0);
                p.Speed = 0.75f + SeededRand(ref seed) * 0.9f;
                p.BaseAlpha = 0.24f + SeededRand(ref seed) * 0.28f;
                p.Star = false;
                float tone = SeededRand(ref seed);
                p.ToneIndex = tone < 0.48f ? 0 : tone < 0.80f ? 1 : 2;
                auroraParticles.Add(p);
            }
        }

        internal void Advance(float dt)
        {
            if (Motion == "static" || !AccountPalette.MotionEnabled) return;
            Time += dt;
            if (Motion == "orbit-beam" || Motion == "aurora-particles")
            {
                BuildParticles();
                List<Particle> list = Motion == "orbit-beam" ? orbitParticles : auroraParticles;
                for (int i = 0; i < list.Count; i++)
                {
                    Particle p = list[i];
                    p.X += (p.Vx + (float)Math.Sin(Time * 0.75 + p.Phase) * 2.3f) * dt;
                    p.Y += p.Vy * dt;
                    if (p.Y < -8f) { p.Y = 342f; p.X = 12f + (((p.X + 73f) % 340f) + 340f) % 340f; }
                    if (p.X < -8f) p.X = 370f;
                    if (p.X > 370f) p.X = -6f;
                }
            }
        }

        // Smooth 5-stop Gaussian radial-gradient sprite (Positions[0]=outer edge, Positions[last]=center).
        private static Bitmap BuildGaussianSprite(int size, Color color, float centerBoost)
        {
            var bmp = new Bitmap(size, size, PixelFormat.Format32bppPArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.HighQuality;
                using (var path = new GraphicsPath())
                {
                    path.AddEllipse(1, 1, size - 2, size - 2);
                    using (var brush = new PathGradientBrush(path))
                    {
                        float peak = Math.Min(1f, (color.A / 255f) * centerBoost);
                        brush.InterpolationColors = new ColorBlend(5)
                        {
                            Colors = new[]
                            {
                                AccountPalette.Rgba(color.R, color.G, color.B, 0f),
                                AccountPalette.Rgba(color.R, color.G, color.B, peak * 0.08f),
                                AccountPalette.Rgba(color.R, color.G, color.B, peak * 0.30f),
                                AccountPalette.Rgba(color.R, color.G, color.B, peak * 0.70f),
                                AccountPalette.Rgba(color.R, color.G, color.B, peak)
                            },
                            Positions = new[] { 0f, 0.26f, 0.52f, 0.78f, 1f }
                        };
                        g.FillPath(brush, path);
                    }
                }
            }
            return bmp;
        }

        private static Bitmap GetAuroraSprite(string key, Color color)
        {
            lock (AuroraCache)
            {
                Bitmap bmp;
                if (!AuroraCache.TryGetValue(key, out bmp))
                {
                    bmp = BuildGaussianSprite(220, color, 1.30f);
                    AuroraCache[key] = bmp;
                }
                return bmp;
            }
        }

        private static Bitmap GetParticleSprite(string key, Color rgb)
        {
            lock (GlowSpriteCache)
            {
                Bitmap bmp;
                if (!GlowSpriteCache.TryGetValue(key, out bmp))
                {
                    bmp = BuildGaussianSprite(64, Color.FromArgb(255, rgb.R, rgb.G, rgb.B), 1f);
                    GlowSpriteCache[key] = bmp;
                }
                return bmp;
            }
        }

        private static void BlobPose(float time, float duration, float[] tx, float[] ty, float[] sc, out float dx, out float dy, out float scale)
        {
            float u = (time / duration) % 2f;
            float p = u > 1f ? 2f - u : u;
            if (tx.Length == 2)
            {
                float e = AccountPalette.SmoothStep(p);
                dx = AccountPalette.Lerp(tx[0], tx[1], e);
                dy = AccountPalette.Lerp(ty[0], ty[1], e);
                scale = AccountPalette.Lerp(sc[0], sc[1], e);
                return;
            }
            float t = p * 2f;
            if (t <= 1f)
            {
                float e = AccountPalette.SmoothStep(t);
                dx = AccountPalette.Lerp(tx[0], tx[1], e);
                dy = AccountPalette.Lerp(ty[0], ty[1], e);
                scale = AccountPalette.Lerp(sc[0], sc[1], e);
            }
            else
            {
                float e = AccountPalette.SmoothStep(t - 1f);
                dx = AccountPalette.Lerp(tx[1], tx[2], e);
                dy = AccountPalette.Lerp(ty[1], ty[2], e);
                scale = AccountPalette.Lerp(sc[1], sc[2], e);
            }
        }

        private void DrawBlob(Graphics g, string key, Color color, RectangleF baseRect, float dx, float dy, float blobScale)
        {
            float cx = baseRect.Left + baseRect.Width * 0.5f + dx * Scale;
            float cy = baseRect.Top + baseRect.Height * 0.5f + dy * Scale;
            float w = baseRect.Width * blobScale;
            float h = baseRect.Height * blobScale;
            Bitmap bmp = GetAuroraSprite(key, color);
            g.DrawImage(bmp, new RectangleF(cx - w * 0.5f, cy - h * 0.5f, w, h));
        }

        internal void PaintBackdrop(Graphics g)
        {
            if (Width <= 0 || Height <= 0) return;
            if (SystemInformation.HighContrast)
            {
                g.Clear(SystemColors.Window);
                return;
            }
            var rect = new RectangleF(0, 0, Width, Height);
            using (var baseBrush = new LinearGradientBrush(rect, Color.FromArgb(254, 255, 255), Color.FromArgb(239, 246, 254), 68f))
            {
                baseBrush.InterpolationColors = new ColorBlend(3)
                {
                    Colors = new[] { Color.FromArgb(254, 255, 255), Color.FromArgb(247, 251, 255), Color.FromArgb(239, 246, 254) },
                    Positions = new[] { 0f, 0.52f, 1f }
                };
                g.FillRectangle(baseBrush, rect);
            }

            float s = Scale;
            float dx, dy, sc;
            BlobPose(Time, 12.5f, new[] { 0f, 24f, 10f }, new[] { 0f, 16f, 26f }, new[] { 1f, 1.08f, 0.96f }, out dx, out dy, out sc);
            DrawBlob(g, theme.Key + "0", theme.Aura1, new RectangleF(-78f * s, -84f * s, 260f * s, 215f * s), dx, dy, sc);

            BlobPose(Time, 14.5f, new[] { 0f, -26f, -12f }, new[] { 0f, -18f, -26f }, new[] { 1f, 1.08f, 0.95f }, out dx, out dy, out sc);
            DrawBlob(g, theme.Key + "1", theme.Aura2, new RectangleF(Width - 180f * s, Height - 122f * s, 270f * s, 224f * s), dx, dy, sc);

            BlobPose(Time, 10.8f, new[] { 0f, -20f }, new[] { 0f, 20f }, new[] { 0.96f, 1.07f }, out dx, out dy, out sc);
            DrawBlob(g, theme.Key + "2", theme.Aura3, new RectangleF(Width - 156f * s, -48f * s, 200f * s, 168f * s), dx, dy, sc);

            // Soft frosted white veil preserving ultra-crisp text contrast
            using (var veil = new LinearGradientBrush(rect, Color.FromArgb(86, 255, 255, 255), Color.FromArgb(56, 248, 252, 255), 90f))
            {
                veil.InterpolationColors = new ColorBlend(3)
                {
                    Colors = new[] { Color.FromArgb(86, 255, 255, 255), Color.FromArgb(30, 255, 255, 255), Color.FromArgb(56, 248, 252, 255) },
                    Positions = new[] { 0f, 0.48f, 1f }
                };
                g.FillRectangle(veil, rect);
            }
        }

        private Color ToneColor(int index)
        {
            return index == 0 ? theme.Particle1 : index == 1 ? theme.Particle2 : theme.Particle3;
        }

        private static void DrawMicroStar(Graphics g, float cx, float cy, float outer, Color color, float alpha)
        {
            float inner = outer * 0.24f;
            using (var path = new GraphicsPath())
            {
                path.AddBezier(cx, cy - outer, cx + inner * 0.5f, cy - inner * 0.5f, cx + inner * 0.5f, cy - inner * 0.5f, cx + outer, cy);
                path.AddBezier(cx + outer, cy, cx + inner * 0.5f, cy + inner * 0.5f, cx + inner * 0.5f, cy + inner * 0.5f, cx, cy + outer);
                path.AddBezier(cx, cy + outer, cx - inner * 0.5f, cy + inner * 0.5f, cx - inner * 0.5f, cy + inner * 0.5f, cx - outer, cy);
                path.AddBezier(cx - outer, cy, cx - inner * 0.5f, cy - inner * 0.5f, cx - inner * 0.5f, cy - inner * 0.5f, cx, cy - outer);
                path.CloseFigure();
                using (var brush = new SolidBrush(AccountPalette.Alpha(color, alpha)))
                    g.FillPath(brush, path);
            }
            float coreR = Math.Max(0.75f, outer * 0.22f);
            using (var wb = new SolidBrush(AccountPalette.Rgba(255, 255, 255, Math.Min(1f, alpha * 0.85f))))
                g.FillEllipse(wb, cx - coreR, cy - coreR, coreR * 2f, coreR * 2f);
        }

        internal void PaintParticles(Graphics g, float masterOpacity)
        {
            if (SystemInformation.HighContrast || masterOpacity <= 0.01f) return;
            if (Motion != "orbit-beam" && Motion != "aurora-particles") return;
            BuildParticles();
            List<Particle> list = Motion == "orbit-beam" ? orbitParticles : auroraParticles;
            float sx = Width / 364f;
            float sy = Height / 336f;
            float s = Scale;

            using (var ia = new ImageAttributes())
            {
                var cm = new ColorMatrix();
                for (int i = 0; i < list.Count; i++)
                {
                    Particle p = list[i];
                    float twinkle = 0.52f + 0.48f * (float)Math.Sin(Time * p.Speed * 1.95 + p.Phase);
                    float alpha = p.BaseAlpha * twinkle * masterOpacity;
                    if (alpha <= 0.006f) continue;

                    Color tone = ToneColor(p.ToneIndex);
                    Bitmap sprite = GetParticleSprite(theme.Key + ":p" + p.ToneIndex, tone);
                    float cx = p.X * sx;
                    float cy = p.Y * sy;
                    float radius = p.R * s;

                    if (p.Star)
                    {
                        float haloR = radius * 2.5f;
                        cm.Matrix33 = Math.Min(1f, alpha * 0.58f);
                        ia.SetColorMatrix(cm, ColorMatrixFlag.Default, ColorAdjustType.Bitmap);
                        g.DrawImage(sprite,
                            new Rectangle((int)Math.Round(cx - haloR), (int)Math.Round(cy - haloR), Math.Max(2, (int)Math.Round(haloR * 2f)), Math.Max(2, (int)Math.Round(haloR * 2f))),
                            0, 0, sprite.Width, sprite.Height, GraphicsUnit.Pixel, ia);
                        DrawMicroStar(g, cx, cy, radius * (0.86f + 0.24f * twinkle), tone, Math.Min(0.88f, alpha * 1.32f));
                    }
                    else
                    {
                        float glowR = radius * 2.7f;
                        cm.Matrix33 = Math.Min(1f, alpha);
                        ia.SetColorMatrix(cm, ColorMatrixFlag.Default, ColorAdjustType.Bitmap);
                        g.DrawImage(sprite,
                            new Rectangle((int)Math.Round(cx - glowR), (int)Math.Round(cy - glowR), Math.Max(2, (int)Math.Round(glowR * 2f)), Math.Max(2, (int)Math.Round(glowR * 2f))),
                            0, 0, sprite.Width, sprite.Height, GraphicsUnit.Pixel, ia);
                    }
                }
            }
        }

        private struct BorderMetrics
        {
            internal float Bx, By, Bw, Bh, Br, LTop, LSide, LArc, Perimeter;
        }

        private BorderMetrics GetBorderMetrics()
        {
            float s = Scale;
            float inset = 1.35f * s;
            float r = Math.Max(2f, WindowCornerLogical * s - inset * 0.65f);
            var m = new BorderMetrics();
            m.Bx = inset;
            m.By = inset;
            m.Bw = Math.Max(10f, Width - 2f * inset);
            m.Bh = Math.Max(10f, Height - 2f * inset);
            m.Br = Math.Min(r, Math.Min(m.Bw, m.Bh) * 0.45f);
            m.LTop = Math.Max(0f, m.Bw - 2f * m.Br);
            m.LSide = Math.Max(0f, m.Bh - 2f * m.Br);
            m.LArc = (float)(Math.PI * 0.5) * m.Br;
            m.Perimeter = 2f * m.LTop + 2f * m.LSide + 4f * m.LArc;
            return m;
        }

        private static PointF PointOnBorder(BorderMetrics m, float distance)
        {
            float s = ((distance % m.Perimeter) + m.Perimeter) % m.Perimeter;
            if (s < m.LTop) return new PointF(m.Bx + m.Br + s, m.By);
            s -= m.LTop;
            if (s < m.LArc)
            {
                double a = -Math.PI * 0.5 + s / m.Br;
                return new PointF(m.Bx + m.Bw - m.Br + (float)Math.Cos(a) * m.Br, m.By + m.Br + (float)Math.Sin(a) * m.Br);
            }
            s -= m.LArc;
            if (s < m.LSide) return new PointF(m.Bx + m.Bw, m.By + m.Br + s);
            s -= m.LSide;
            if (s < m.LArc)
            {
                double a = s / m.Br;
                return new PointF(m.Bx + m.Bw - m.Br + (float)Math.Cos(a) * m.Br, m.By + m.Bh - m.Br + (float)Math.Sin(a) * m.Br);
            }
            s -= m.LArc;
            if (s < m.LTop) return new PointF(m.Bx + m.Bw - m.Br - s, m.By + m.Bh);
            s -= m.LTop;
            if (s < m.LArc)
            {
                double a = Math.PI * 0.5 + s / m.Br;
                return new PointF(m.Bx + m.Br + (float)Math.Cos(a) * m.Br, m.By + m.Bh - m.Br + (float)Math.Sin(a) * m.Br);
            }
            s -= m.LArc;
            if (s < m.LSide) return new PointF(m.Bx, m.By + m.Bh - m.Br - s);
            s -= m.LSide;
            double a2 = Math.PI + s / m.Br;
            return new PointF(m.Bx + m.Br + (float)Math.Cos(a2) * m.Br, m.By + m.Br + (float)Math.Sin(a2) * m.Br);
        }

        // Continuous single-path perimeter light comet (zero segment seams, hardware-smooth gradient).
        private void StrokePerimeterComet(Graphics g, BorderMetrics m, float headDist, float arcLen,
            Color tail, Color head, float coreW, float auraW, float bloomW, float maxAlpha, bool whiteTip)
        {
            const int steps = 40;
            float startDist = headDist - arcLen;
            var pts = new PointF[steps + 1];
            for (int i = 0; i <= steps; i++)
                pts[i] = PointOnBorder(m, startDist + arcLen * i / steps);

            PointF pTail = pts[0];
            PointF pHead = pts[steps];
            float dx = pHead.X - pTail.X, dy = pHead.Y - pTail.Y;
            if (dx * dx + dy * dy < 4f) return;

            Color mid = AccountPalette.Mix(tail, head, 0.58f);
            Color nearHead = AccountPalette.Mix(tail, head, 0.86f);
            float glowW = (auraW + bloomW) * 0.52f;

            using (var path = new GraphicsPath())
            {
                path.AddLines(pts);

                // Soft luminous outer glow (single continuous stroke, zero seams)
                using (var glowGrad = new LinearGradientBrush(pTail, pHead, Color.Transparent, Color.Transparent))
                {
                    glowGrad.InterpolationColors = new ColorBlend(6)
                    {
                        Colors = new[]
                        {
                            AccountPalette.Alpha(tail, 0f),
                            AccountPalette.Alpha(tail, maxAlpha * 0.14f),
                            AccountPalette.Alpha(mid, maxAlpha * 0.34f),
                            AccountPalette.Alpha(nearHead, maxAlpha * 0.32f),
                            AccountPalette.Alpha(head, maxAlpha * 0.14f),
                            AccountPalette.Alpha(head, 0f)
                        },
                        Positions = new[] { 0f, 0.22f, 0.54f, 0.78f, 0.92f, 1f }
                    };
                    using (var pen = new Pen(glowGrad, glowW) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                        g.DrawPath(pen, path);
                }

                // Crisp satin jewel core (single continuous stroke, zero seams)
                using (var coreGrad = new LinearGradientBrush(pTail, pHead, Color.Transparent, Color.Transparent))
                {
                    coreGrad.InterpolationColors = new ColorBlend(6)
                    {
                        Colors = new[]
                        {
                            AccountPalette.Alpha(tail, 0f),
                            AccountPalette.Alpha(tail, maxAlpha * 0.36f),
                            AccountPalette.Alpha(mid, maxAlpha * 0.92f),
                            AccountPalette.Alpha(nearHead, maxAlpha * 0.88f),
                            AccountPalette.Alpha(head, maxAlpha * 0.38f),
                            AccountPalette.Alpha(head, 0f)
                        },
                        Positions = new[] { 0f, 0.22f, 0.56f, 0.80f, 0.93f, 1f }
                    };
                    using (var pen = new Pen(coreGrad, coreW) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                        g.DrawPath(pen, path);
                }
            }

            // Pearlescent pure-white leading tip along the front 44% of the comet
            if (whiteTip)
            {
                const int tipSteps = 18;
                float tipStart = startDist + arcLen * 0.52f;
                float tipLen = arcLen * 0.44f;
                var tipPts = new PointF[tipSteps + 1];
                for (int i = 0; i <= tipSteps; i++)
                    tipPts[i] = PointOnBorder(m, tipStart + tipLen * i / tipSteps);
                PointF t0 = tipPts[0], t1 = tipPts[tipSteps];
                float tdx = t1.X - t0.X, tdy = t1.Y - t0.Y;
                if (tdx * tdx + tdy * tdy >= 4f)
                {
                    using (var tipPath = new GraphicsPath())
                    {
                        tipPath.AddLines(tipPts);
                        using (var tipGrad = new LinearGradientBrush(t0, t1, Color.Transparent, Color.Transparent))
                        {
                            tipGrad.InterpolationColors = new ColorBlend(5)
                            {
                                Colors = new[]
                                {
                                    AccountPalette.Rgba(255, 255, 255, 0f),
                                    AccountPalette.Rgba(255, 255, 255, maxAlpha * 0.72f),
                                    AccountPalette.Rgba(255, 255, 255, maxAlpha * 0.94f),
                                    AccountPalette.Rgba(255, 255, 255, maxAlpha * 0.55f),
                                    AccountPalette.Rgba(255, 255, 255, 0f)
                                },
                                Positions = new[] { 0f, 0.30f, 0.56f, 0.80f, 1f }
                            };
                            using (var pen = new Pen(tipGrad, Math.Max(0.95f, coreW * 0.62f)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                                g.DrawPath(pen, tipPath);
                        }
                    }
                }
            }
        }

        internal void PaintChromeAndBeam(Graphics g, bool motionActive)
        {
            float s = Scale;
            float cornerR = WindowCornerLogical * s;
            if (SystemInformation.HighContrast)
            {
                AccountPalette.StrokeRound(g, new RectangleF(0.5f, 0.5f, Width - 1f, Height - 1f), cornerR, SystemColors.WindowText, Math.Max(1f, s));
                return;
            }

            // Clip perimeter beam cleanly inside the rounded window glass so bloom radiates inward.
            using (var winClip = AccountPalette.RoundPath(new RectangleF(0.4f, 0.4f, Width - 0.8f, Height - 0.8f), cornerR))
            {
                GraphicsState st = g.Save();
                try
                {
                    g.SetClip(winClip, CombineMode.Intersect);

                    // Top static specular glass rim
                    float specInset = Math.Max(14f * s, cornerR + 4f * s);
                    float specW = Math.Max(4f, Width - 2f * specInset);
                    using (var spec = new LinearGradientBrush(new RectangleF(specInset, 0.5f, specW, 2f * s), Color.Transparent, Color.Transparent, 0f))
                    {
                        spec.InterpolationColors = new ColorBlend(4)
                        {
                            Colors = new[]
                            {
                                Color.FromArgb(0, 255, 255, 255),
                                Color.FromArgb(245, 255, 255, 255),
                                Color.FromArgb(245, 255, 255, 255),
                                Color.FromArgb(0, 255, 255, 255)
                            },
                            Positions = new[] { 0f, 0.25f, 0.75f, 1f }
                        };
                        using (var pen = new Pen(spec, Math.Max(1.2f, 1.3f * s)))
                            g.DrawLine(pen, specInset, 0.9f * s, Width - specInset, 0.9f * s);
                    }

                    // 4-side animated perimeter border beam
                    if (motionActive && Motion != "static")
                    {
                        BorderMetrics m = GetBorderMetrics();
                        if (Motion == "aurora-particles")
                        {
                            float head = ((Time / 2.85f) % 1f) * m.Perimeter;
                            StrokePerimeterComet(g, m, head, m.Perimeter * 0.23f, theme.SweepA, theme.SweepB,
                                1.65f * s, 3.2f * s, 5.8f * s, 0.95f, true);
                            StrokePerimeterComet(g, m, head + m.Perimeter * 0.5f, m.Perimeter * 0.13f, theme.SweepA, theme.SweepB,
                                1.15f * s, 2.3f * s, 4.2f * s, 0.60f, true);
                        }
                        else
                        {
                            float head = ((Time / 6.2f) % 1f) * m.Perimeter;
                            StrokePerimeterComet(g, m, head, m.Perimeter * 0.21f, theme.BeamA, theme.BeamB,
                                1.45f * s, 2.8f * s, 5.0f * s, 0.88f, true);
                            StrokePerimeterComet(g, m, head + m.Perimeter * 0.5f, m.Perimeter * 0.11f, theme.BeamTail, theme.BeamB,
                                1.05f * s, 2.0f * s, 3.6f * s, 0.48f, false);
                        }
                    }
                }
                finally { g.Restore(st); }
            }

            // Crisp inner white specular bevel + ultra-fine outer host-tinted hairline border
            float hairline = Math.Max(1f, 0.85f * s);
            AccountPalette.StrokeRound(g, new RectangleF(1.3f * s, 1.3f * s, Width - 2.6f * s, Height - 2.6f * s),
                Math.Max(1f, cornerR - 1.1f * s), AccountPalette.Rgba(255, 255, 255, 0.72f), hairline);
            AccountPalette.StrokeRound(g, new RectangleF(0.5f, 0.5f, Width - 1f, Height - 1f),
                cornerR, theme.Border, hairline);
        }
    }

    internal sealed class AddinAccountForm : Form
    {
        private enum HitTarget
        {
            None, Brand, CtxPill, MotionBtn, CloseBtn,
            IdField, PwField, EyeBtn, PrimaryBtn, RegisterBtn, ResetBtn,
            OtpArea, VerifyPrimaryBtn, VerifyBackBtn,
            LogoutBtn, SwitchBtn,
            PopoverBg, PopoverMotion0, PopoverMotion1, PopoverMotion2, PopoverMotion3,
            PopoverBrand0, PopoverBrand1, PopoverBrand2
        }

        private enum FocusSlot
        {
            None, Identifier, Password, Primary, Register, Reset,
            Otp, VerifyPrimary, VerifyBack, Logout, Switch
        }

        private static readonly string[] MotionKeys = { "orbit-beam", "aurora-particles", "pure-sheen", "static" };
        private static readonly string[] MotionNames = { "星轨流光 · 默认", "极光粒子流光", "纯净流光动效", "纯静态" };
        private static readonly string[] MotionDescs = { "边框流光 · 星尘 · 卫星绕行", "四侧快速扫光 · 极光轻粒子", "仅圆角边框光带 · 零粒子", "静态背景 · 品牌保持动态" };
        private static readonly AccountBrandKind[] BrandOrder = { AccountBrandKind.Axis, AccountBrandKind.Ribbon, AccountBrandKind.Prism };
        private static readonly string[] BrandLabels = { "星枢双轴", "莫比乌斯", "棱晶轴心" };
        private static readonly string[] InfoKeys = { "本机", "最近校验", "信任到期", "离线可用至" };

        private readonly bool preview;
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private AddinLocalState state;
        private AddinReply challenge;
        private bool managing, busy, renderedActive, previewOffline, previewActive, layoutReady, closeAfterSuccess;
        private bool loginVisible, verifyVisible, accountVisible;

        // Motion & brand state (defaults: 莫比乌斯轴环 + 星轨流光)
        private string motionPreset = AccountWindowPreferences.DefaultMotion;
        private AccountBrandKind brandKind = AccountBrandKind.Ribbon;
        private readonly AccountScene scene = new AccountScene();
        private readonly System.Windows.Forms.Timer frameTimer = new System.Windows.Forms.Timer { Interval = 15 };
        private readonly System.Windows.Forms.Timer closeTimer = new System.Windows.Forms.Timer { Interval = 560 };
        private long lastStamp;
        private bool frameRunning;
        private float animTime = 1.45f;
        private float brandTracePhase = 1.45f / 2.4f;
        private float brandHoverT, brandSpeedBoost = 1f;
        private float particleOpacity = 1f;
        private bool inputFocused;

        // Native inputs (only 2 child HWNDs for authentic Windows IME, caret & accessibility)
        private readonly TextBox idInput;
        private readonly TextBox pwInput;
        private bool showPassword;
        private float idLabelT, idFocusT, idHoverT, idErrT, idShakeT;
        private float pwLabelT, pwFocusT, pwHoverT, pwErrT, pwShakeT, eyeOpenT, eyeHoverT;
        private bool idHasError, pwHasError, idShaking, pwShaking;

        // Primary morph button state (shared for login & verify)
        private string primaryCaption = "立即登录";
        private MorphButtonState primaryState = MorphButtonState.Normal;
        private float primaryMorphT, primaryOkT, primaryBusyMs, primaryHoverT;
        private MorphButtonState verifyPrimaryState = MorphButtonState.Normal;
        private float verifyPrimaryMorphT, verifyPrimaryOkT, verifyPrimaryBusyMs, verifyPrimaryHoverT;
        private bool verifyPrimaryVisible = true;

        // OTP 6-digit state
        private readonly char[] otpDigits = new char[6];
        private readonly float[] otpPop = new float[6];
        private int otpActiveIndex = 0;
        private bool otpFocused, otpBusy, otpError, otpSuccess, otpShaking, otpClearPending;
        private float otpShakeT, otpMergeT, otpElapsedMs;
        private int otpClearRemainMs;
        private string verifyEmailLine1 = "验证码已发送至（10 分钟内有效）";
        private string verifyEmailLine2 = "绑定邮箱";

        // Current account view data
        private string profileName = "当前账号";
        private bool profileOffline;
        private readonly string[] infoValues = { "—", "—", "—", "—" };
        private string accountHintText = "";
        private bool accountHintError;

        // Header & status state
        private string titleText = "登录账号";
        private string subtitleText = "使用官网账号，两款加载项共享登录";
        private string statusText = "";
        private int statusTone; // 0 normal, 1 error, 2 success
        private bool ctxPillVisible, ctxPillIsBack;
        private string ctxPillText = "";

        // Popover & hover/press states
        private bool popoverOpen;
        private float popoverT;
        private HitTarget hoverTarget = HitTarget.None;
        private HitTarget pressedTarget = HitTarget.None;
        private FocusSlot focusSlot = FocusSlot.None;
        private bool showKeyboardFocus;
        private readonly Dictionary<HitTarget, float> hoverAmounts = new Dictionary<HitTarget, float>();
        private Icon windowIcon;

        // Cached float layout rects (recomputed on resize/DPI/state change)
        private float scaleValue = 1f;
        private bool dwmRoundedCorners;
        private RectangleF brandRect, titleRect, subtitleRect, ctxPillRect, motionRect, closeRect;
        private RectangleF idFieldRect, pwFieldRect, eyeRect, statusRect, primaryRect, registerRect, resetRect;
        private RectangleF verifyBannerRect, otpStageRect, verifyPrimaryRect, verifyBackRect;
        private RectangleF profileCardRect, infoCardRect, accountHintRect, logoutRect, switchRect;
        private RectangleF popoverRect;
        private readonly RectangleF[] popMotionRects = new RectangleF[4];
        private readonly RectangleF[] popBrandRects = new RectangleF[3];

        internal string MotionPreset { get { return motionPreset; } }
        internal AccountBrandKind BrandKind { get { return brandKind; } }
        internal bool MotionActive { get { return AccountPalette.MotionEnabled && !SystemInformation.HighContrast && motionPreset != "static"; } }
        internal AccountHostTheme HostTheme { get { return AccountHostTheme.Current; } }

        private float WindowCornerLogical
        {
            get { return dwmRoundedCorners ? 8f : 10f; }
        }

        internal AddinAccountForm(bool preview)
        {
            this.preview = preview;
            for (int i = 0; i < 6; i++) { otpDigits[i] = '\0'; otpPop[i] = 1f; }

            DialogSizing.Prepare(this, "AddinAccount", "mail", AccountPalette.Accent);
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DoubleBuffered = true;
            BackColor = AccountPalette.PageBg;
            ForeColor = AccountPalette.Ink;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            KeyPreview = true;
            Ui.CloseOnEscape(this);
            UiWindowChrome.SetCaptionColor(this, AccountPalette.PageBg);
            try { windowIcon = AccountPalette.CreateBrandIcon(); Icon = windowIcon; } catch (Exception) { }

            string loadedMotion, loadedBrand;
            if (preview)
            {
                loadedMotion = AccountWindowPreferences.DefaultMotion;
                loadedBrand = AccountWindowPreferences.DefaultBrand;
            }
            else AccountWindowPreferences.Load(out loadedMotion, out loadedBrand);
            motionPreset = loadedMotion;
            brandKind = BrandArt.Parse(loadedBrand);
            scene.Motion = motionPreset;
            scene.Time = 1.45f;

            idInput = CreateInput(false, "用户名或绑定邮箱");
            pwInput = CreateInput(true, "密码");
            Controls.Add(idInput);
            Controls.Add(pwInput);

            closeTimer.Tick += delegate
            {
                closeTimer.Stop();
                if (!IsDisposed && !Disposing) { AddinAccount.Poll(true); Close(); }
            };
            frameTimer.Tick += OnFrameTick;

            try
            {
                state = preview ? new AddinLocalState() :
                    AddinAccount.Service != null ? AddinAccount.Service.Store.Load() : new AddinLocalState();
            }
            catch (Exception) { state = new AddinLocalState(); }
            if (state == null) state = new AddinLocalState();

            layoutReady = true;
            if (preview)
            {
                idInput.TabStop = false;
                pwInput.TabStop = false;
            }
            Render(!preview && AddinAccount.IsLoggedIn);
        }

        private TextBox CreateInput(bool isPassword, string accessibleName)
        {
            var tb = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = AccountPalette.FieldBg,
                ForeColor = AccountPalette.Ink,
                Font = AccountPalette.PxFont(13.5f, FontStyle.Regular),
                MaxLength = isPassword ? 1024 : 254,
                UseSystemPasswordChar = isPassword,
                AccessibleName = accessibleName,
                ImeMode = isPassword ? ImeMode.Disable : ImeMode.On,
                TabStop = false,
                Visible = false
            };
            tb.ReadOnlyChanged += delegate { SyncInputBackColors(); };
            tb.GotFocus += delegate
            {
                showKeyboardFocus = false;
                focusSlot = isPassword ? FocusSlot.Password : FocusSlot.Identifier;
                ClosePopover();
                SetInputFocus(true);
                Invalidate();
            };
            tb.LostFocus += delegate
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke((MethodInvoker)delegate
                    {
                        if (IsDisposed || Disposing) return;
                        SyncNativeInputVisibility();
                        RefreshInputFocus();
                    });
            };
            tb.TextChanged += delegate
            {
                if (isPassword && pwHasError) { pwHasError = false; SyncInputBackColors(); }
                if (!isPassword && idHasError) { idHasError = false; SyncInputBackColors(); }
                SyncNativeInputVisibility();
                OnFieldUserEdit();
                Invalidate();
            };
            tb.MouseDown += delegate { ClosePopover(); };
            return tb;
        }

        private void SyncInputBackColors()
        {
            Color idWanted = idHasError ? AccountPalette.ErrorBg : AccountPalette.FieldBg;
            Color pwWanted = pwHasError ? AccountPalette.ErrorBg : AccountPalette.FieldBg;
            if (idInput.BackColor != idWanted) idInput.BackColor = idWanted;
            if (pwInput.BackColor != pwWanted) pwInput.BackColor = pwWanted;
        }

        private void SyncNativeInputVisibility()
        {
            bool canShow = loginVisible && !popoverOpen && popoverT < 0.02f;
            // Hide empty unfocused TextBox so the centered floating placeholder is never clipped at the bottom.
            // Assign unconditionally because Control.Visible getter returns false before the parent Form is shown.
            bool showId = canShow && (idInput.Focused || idInput.TextLength > 0);
            bool showPw = canShow && (pwInput.Focused || pwInput.TextLength > 0);
            idInput.Visible = showId;
            pwInput.Visible = showPw;
        }

        private void FocusNativeInput(TextBox tb)
        {
            if (tb == null || !loginVisible || busy || popoverOpen) return;
            if (!tb.Visible) tb.Visible = true;
            tb.Focus();
            Invalidate();
        }

        private void OnFieldUserEdit()
        {
            if (managing || challenge != null) return;
            if (statusTone == 1)
            {
                Notice(renderedActive ? "输入新账号的登录信息完成切换" :
                    state != null && state.SignedIn ? "已记住本机账号，可点击右上角「联网复核」或重新登录" :
                    "新设备首次登录需验证邮箱");
            }
        }

        private void SetInputFocus(bool focused)
        {
            inputFocused = focused;
            if (IsHandleCreated) Invalidate();
        }

        private void RefreshInputFocus()
        {
            if (IsDisposed || Disposing) return;
            bool focused = (loginVisible && (idInput.Focused || pwInput.Focused)) || (verifyVisible && otpFocused);
            SetInputFocus(focused);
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
            if (managing)
            {
                accountHintError = error;
                accountHintText = text ?? "";
                if (IsHandleCreated) Invalidate();
                return;
            }
            statusText = text ?? "";
            statusTone = error ? 1 : 0;
            if (IsHandleCreated) Invalidate();
        }

        private void SetStatus(string text, int tone)
        {
            statusText = text ?? "";
            statusTone = tone;
            if (IsHandleCreated) Invalidate();
        }

        private static string Stamp(DateTime time) { return time.ToLocalTime().ToString("yyyy-MM-dd HH:mm"); }

        internal void ApplyMotionPreset(string key, bool persist)
        {
            if (!AccountWindowPreferences.ValidMotion(key) || key == motionPreset) return;
            motionPreset = key;
            scene.Motion = key;
            if (persist && !preview) AccountWindowPreferences.Save(motionPreset, BrandArt.Key(brandKind));
            if (!preview) StartAnimationIfNeeded();
            Invalidate();
        }

        internal void ApplyBrand(AccountBrandKind kind, bool persist)
        {
            brandKind = kind;
            if (persist && !preview) AccountWindowPreferences.Save(motionPreset, BrandArt.Key(brandKind));
            Invalidate();
        }

        private void OpenPopover()
        {
            if (popoverOpen) return;
            popoverOpen = true;
            if (idInput.Focused || pwInput.Focused) ActiveControl = null;
            SyncNativeInputVisibility();
            if (!AccountPalette.MotionEnabled || preview) popoverT = 1f;
            Invalidate();
        }

        private void ClosePopover()
        {
            if (!popoverOpen) return;
            popoverOpen = false;
            if (!AccountPalette.MotionEnabled || preview)
            {
                popoverT = 0f;
                SyncNativeInputVisibility();
            }
            Invalidate();
        }

        private void TogglePopover()
        {
            if (popoverOpen) ClosePopover(); else OpenPopover();
        }

        private void TogglePasswordEye()
        {
            showPassword = !showPassword;
            pwInput.UseSystemPasswordChar = !showPassword;
            if (!AccountPalette.MotionEnabled) eyeOpenT = showPassword ? 1f : 0f;
            if (loginVisible && !busy && !popoverOpen) FocusNativeInput(pwInput);
            Invalidate();
        }

        private void Render(bool showAccount)
        {
            managing = showAccount;
            bool verify = challenge != null;
            bool active = preview ? previewActive : AddinAccount.IsLoggedIn;
            renderedActive = active;

            titleText = managing ? "当前账号" : verify ? "新设备验证" : active ? "切换账号" : "登录账号";
            subtitleText = managing ? "管理当前设备的登录状态与设备信任" :
                verify ? "安全验证后，本设备 45 天内免重复验证" :
                active ? "新账号登录成功后才会退出原账号" : "使用官网账号，两款加载项共享登录";
            Text = titleText;

            loginVisible = !managing && !verify;
            verifyVisible = verify;
            accountVisible = managing;

            primaryCaption = active ? "登录并切换" : "立即登录";
            primaryState = MorphButtonState.Normal;
            primaryMorphT = 0f; primaryOkT = 0f;
            verifyPrimaryState = MorphButtonState.Normal;
            verifyPrimaryMorphT = 0f; verifyPrimaryOkT = 0f;
            verifyPrimaryVisible = true;

            bool remembered = !preview && state != null && state.SignedIn && !active;
            if (active && !managing && !verify)
            {
                ctxPillVisible = true; ctxPillIsBack = true; ctxPillText = "返回";
            }
            else if (remembered && loginVisible)
            {
                ctxPillVisible = true; ctxPillIsBack = false; ctxPillText = "联网复核";
            }
            else
            {
                ctxPillVisible = false; ctxPillIsBack = false; ctxPillText = "";
            }

            idInput.Clear();
            pwInput.Clear();
            idHasError = pwHasError = idShaking = pwShaking = false;
            idErrT = pwErrT = idShakeT = pwShakeT = 0f;
            SyncInputBackColors();
            SyncNativeInputVisibility();
            ImeMode = verifyVisible ? ImeMode.Disable : ImeMode.NoControl;

            if (managing)
            {
                DateTime until;
                string trust = DateTime.TryParse(state.TrustUntil, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out until)
                    ? (until.ToUniversalTime() > DateTime.UtcNow ? Stamp(until) : "下次登录需验证") : "未提供";
                DateTime checkedAt = state.VerifiedTicks > 0 ? new DateTime(state.VerifiedTicks, DateTimeKind.Utc) : DateTime.UtcNow;
                bool offline = preview ? previewOffline : AddinAccount.Offline;
                profileName = string.IsNullOrWhiteSpace(state.DisplayName) ? "当前账号" : state.DisplayName;
                profileOffline = offline;
                infoValues[0] = Environment.MachineName;
                infoValues[1] = Stamp(checkedAt);
                infoValues[2] = trust;
                infoValues[3] = Stamp(checkedAt.AddDays(7));
                accountHintError = false;
                accountHintText = (offline ? "离线使用中。" : "已登录。") + "切换或退出同步两款加载项并保留信任。";
                SetStatus("", 0);
                focusSlot = FocusSlot.Switch;
            }
            else if (verify)
            {
                ResetOtp();
                string masked = challenge != null ? challenge.MaskedEmail : "";
                verifyEmailLine1 = "验证码已发送至（10 分钟内有效）";
                verifyEmailLine2 = string.IsNullOrEmpty(masked) ? "绑定邮箱" : masked;
                Notice("也可返回登录页重新发送验证码。");
                otpFocused = !preview;
                focusSlot = FocusSlot.Otp;
            }
            else
            {
                otpFocused = false;
                Notice(active ? "输入新账号的登录信息完成切换" :
                    remembered ? "已记住本机账号，可点击右上角「联网复核」或重新登录" :
                    "新设备首次登录需验证邮箱");
                focusSlot = FocusSlot.Identifier;
            }

            LayoutContent();
            if (!preview && IsHandleCreated)
            {
                try
                {
                    BeginInvoke((MethodInvoker)delegate
                    {
                        if (IsDisposed || Disposing) return;
                        if (loginVisible) FocusNativeInput(idInput);
                        else { ActiveControl = null; RefreshInputFocus(); }
                    });
                }
                catch (InvalidOperationException) { }
            }
        }

        private void LayoutContent()
        {
            if (!layoutReady) return;
            float s = DialogSizing.Scale(this);
            if (s <= 0.1f) s = 1f;
            scaleValue = s;

            int W = ClientSize.Width, H = ClientSize.Height;
            scene.SetGeometry(W, H, s, WindowCornerLogical);
            scene.Motion = motionPreset;

            float padX = 20f * s;
            float padTop = 18f * s;
            float padBottom = 18f * s;
            float innerW = Math.Max(60f, W - 2f * padX);
            float headerTop = padTop;
            float headerH = 42f * s;
            float bodyTop = headerTop + headerH + 14f * s;
            float bodyH = Math.Max(244f * s, H - bodyTop - padBottom);

            // Header layout
            float badgeSide = 38f * s;
            brandRect = new RectangleF(padX, headerTop + (headerH - badgeSide) * 0.5f, badgeSide, badgeSide);

            float actSide = 25f * s;
            float actTop = padTop - 5f * s;
            closeRect = new RectangleF(W - padX + 6f * s - actSide, actTop, actSide, actSide);
            motionRect = new RectangleF(closeRect.Left - 4f * s - actSide, actTop, actSide, actSide);

            ctxPillRect = RectangleF.Empty;
            if (ctxPillVisible)
            {
                using (Graphics g = IsHandleCreated ? CreateGraphics() : Graphics.FromHwnd(IntPtr.Zero))
                {
                    int tw = AccountPalette.MeasureTextWidth(g, ctxPillText, AccountPalette.PxFont(11f, FontStyle.Bold));
                    float pillW = 9f * s + 11.5f * s + 4.5f * s + tw + 9f * s;
                    ctxPillRect = new RectangleF(motionRect.Left - 4f * s - pillW, actTop, pillW, actSide);
                }
            }

            float textLeft = padX + badgeSide + 11f * s;
            float titleRight = (ctxPillVisible ? ctxPillRect.Left : motionRect.Left) - 8f * s;
            float subRight = motionRect.Left - 6f * s;
            titleRect = new RectangleF(textLeft, headerTop - 1f * s, Math.Max(30f, titleRight - textLeft), 23f * s);
            subtitleRect = new RectangleF(textLeft, headerTop + 22f * s, Math.Max(30f, subRight - textLeft), 18f * s);

            // Login / Switch view (exact 244px body)
            idFieldRect = new RectangleF(padX, bodyTop, innerW, 52f * s);
            pwFieldRect = new RectangleF(padX, bodyTop + 62f * s, innerW, 52f * s);
            float eyeSide = 32f * s;
            eyeRect = new RectangleF(pwFieldRect.Right - 6f * s - eyeSide, pwFieldRect.Top + (pwFieldRect.Height - eyeSide) * 0.5f, eyeSide, eyeSide);

            statusRect = new RectangleF(padX + 2f * s, bodyTop + 123f * s, innerW - 4f * s, 18f * s);
            float secH = 38f * s;
            float secTop = bodyTop + bodyH - secH;
            float primaryH = 44f * s;
            float primaryTop = secTop - 11f * s - primaryH;
            primaryRect = new RectangleF(padX, primaryTop, innerW, primaryH);

            float halfGap = 10f * s;
            float halfW = (innerW - halfGap) * 0.5f;
            registerRect = new RectangleF(padX, secTop, halfW, secH);
            resetRect = new RectangleF(padX + halfW + halfGap, secTop, innerW - halfW - halfGap, secH);

            // Verify view (exact 244px body)
            verifyBannerRect = new RectangleF(padX, bodyTop, innerW, 50f * s);
            otpStageRect = new RectangleF(padX, bodyTop + 61f * s, innerW, 52f * s);
            verifyBackRect = new RectangleF(padX, bodyTop + bodyH - secH, innerW, secH);
            verifyPrimaryRect = new RectangleF(padX, verifyBackRect.Top - 11f * s - primaryH, innerW, primaryH);

            // Account view (exact 244px body)
            profileCardRect = new RectangleF(padX, bodyTop, innerW, 60f * s);
            infoCardRect = new RectangleF(padX, bodyTop + 68f * s, innerW, 108f * s);
            float accActTop = bodyTop + bodyH - secH;
            accountHintRect = new RectangleF(padX + 2f * s, accActTop - 22f * s, innerW - 4f * s, 16f * s);
            logoutRect = new RectangleF(padX, accActTop, halfW, secH);
            switchRect = new RectangleF(padX + halfW + halfGap, accActTop, innerW - halfW - halfGap, secH);

            // In-window popover anchored beneath top-right controls
            float popW = 208f * s;
            float popH = 264f * s;
            float popX = Math.Max(8f * s, W - padX - popW);
            float popY = padTop + 26f * s;
            popoverRect = new RectangleF(popX, popY, popW, popH);
            for (int i = 0; i < 4; i++)
                popMotionRects[i] = new RectangleF(popX + 6f * s, popY + 30f * s + i * 39f * s, popW - 12f * s, 37f * s);
            float bGap = 5f * s;
            float bW = (popW - 12f * s - 2f * bGap) / 3f;
            for (int i = 0; i < 3; i++)
                popBrandRects[i] = new RectangleF(popX + 6f * s + i * (bW + bGap), popY + 213f * s, bW, 44f * s);

            PositionNativeInputs();
            Invalidate();
        }

        private void PositionNativeInputs()
        {
            PositionOneInput(idInput, idFieldRect, false, idShaking ? AccountPalette.ShakeOffset(idShakeT, 6.5f * scaleValue) : 0f);
            PositionOneInput(pwInput, pwFieldRect, true, pwShaking ? AccountPalette.ShakeOffset(pwShakeT, 6.5f * scaleValue) : 0f);
        }

        private void PositionOneInput(TextBox tb, RectangleF field, bool hasEye, float shakeDx)
        {
            if (tb == null || field.Width <= 20f) return;
            float s = scaleValue;
            int padLeft = (int)Math.Round(14f * s);
            int padRight = (int)Math.Round((hasEye ? 42f : 14f) * s);
            int h = Math.Max(16, tb.PreferredHeight);
            int minTop = (int)Math.Round(field.Top + 22f * s);
            int desiredTop = (int)Math.Round(field.Bottom - 6f * s - h);
            int y = Math.Max(minTop, desiredTop);
            int x = (int)Math.Round(field.Left + shakeDx) + padLeft;
            int w = Math.Max(30, (int)Math.Round(field.Width) - padLeft - padRight);
            if (tb.Left != x || tb.Top != y || tb.Width != w || tb.Height != h)
                tb.SetBounds(x, y, w, h);
        }

        protected override void SetClientSizeCore(int x, int y)
        {
            if (x <= 0 || y <= 0) return;
            SetBoundsCore(Left, Top, x, y, BoundsSpecified.Size);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateWin10Region();
            LayoutContent();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            ApplyDwmGlassAttributes();
            UpdateWin10Region();
        }

        private void ApplyDwmGlassAttributes()
        {
            if (!IsHandleCreated || SystemInformation.HighContrast) return;
            // DWMWA_WINDOW_CORNER_PREFERENCE (33) returns S_OK on Windows 11 regardless of host OS manifest.
            bool ok = TryDwmSet(33, 2); // DWMWCP_ROUND: hardware-antialiased 8 DIP rounded corners + drop shadow
            dwmRoundedCorners = ok;
            if (ok)
            {
                int borderNone = unchecked((int)0xFFFFFFFE); // DWMWA_COLOR_NONE: let our luminous glass rim own the edge
                TryDwmSet(34, borderNone);
                if (Region != null) { Region = null; }
            }
            scene.SetGeometry(ClientSize.Width, ClientSize.Height, scaleValue, WindowCornerLogical);
        }

        private bool TryDwmSet(int attr, int value)
        {
            try { return DwmSetWindowAttribute(Handle, attr, ref value, sizeof(int)) == 0; }
            catch (Exception) { return false; }
        }

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateRoundRectRgn(int left, int top, int right, int bottom, int widthEllipse, int heightEllipse);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr obj);

        private void UpdateWin10Region()
        {
            if (!IsHandleCreated || Width <= 0 || Height <= 0) return;
            // On Win11 DWM renders smooth hardware-antialiased rounded corners natively without a 1-bit GDI Region.
            if (dwmRoundedCorners) return;
            IntPtr hrgn = IntPtr.Zero;
            try
            {
                int d = (int)Math.Round(WindowCornerLogical * 2f * scaleValue);
                hrgn = CreateRoundRectRgn(0, 0, Width + 1, Height + 1, d, d);
                if (hrgn != IntPtr.Zero) Region = Region.FromHrgn(hrgn);
            }
            catch (Exception) { }
            finally { if (hrgn != IntPtr.Zero) DeleteObject(hrgn); }
        }

        // =========================================================================
        // UNIFIED SINGLE-PASS 60 FPS PAINT PIPELINE
        // =========================================================================

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // All layers are painted atomically in OnPaint to eliminate double-work & seams.
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.CompositingQuality = CompositingQuality.Default;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.InterpolationMode = InterpolationMode.Bilinear;

            // Layer 0-2: Frosted glass base + Gaussian aurora + frost veil
            scene.PaintBackdrop(g);

            // Layer 3: Radial-gradient stardust & bokeh particles across entire canvas
            scene.PaintParticles(g, particleOpacity);

            // Layer 4: Compact unified header (2x SSAA animated brand + ClearType title + top-right actions)
            PaintHeader(g);

            // Layer 5: Active view content (exact 244px logical height)
            if (loginVisible) PaintLoginView(g);
            else if (verifyVisible) PaintVerifyView(g);
            else if (accountVisible) PaintAccountView(g);

            // Layer 6: Top glass specular rim + 4-side perimeter beam + outer glass hairline
            scene.PaintChromeAndBeam(g, MotionActive);

            // Layer 7: Floating frosted motion/brand popover (always above rim & beam)
            if (popoverT > 0.005f) PaintPopover(g);
            base.OnPaint(e);
        }

        private float HoverOf(HitTarget target)
        {
            float v;
            return hoverAmounts.TryGetValue(target, out v) ? v : 0f;
        }

        private void PaintHeader(Graphics g)
        {
            float s = scaleValue;
            float scaleBoost = 1f + 0.035f * AccountPalette.EaseOutCubic(brandHoverT);
            float bw = brandRect.Width * scaleBoost;
            float bh = brandRect.Height * scaleBoost;
            RectangleF drawBrand = new RectangleF(
                brandRect.Left + (brandRect.Width - bw) * 0.5f,
                brandRect.Top + (brandRect.Height - bh) * 0.5f,
                bw, bh);
            BrandArt.Draw(g, drawBrand, brandKind, brandTracePhase, animTime, brandHoverT, true, s);

            AccountPalette.DrawText(g, titleText, AccountPalette.PxFont(17f, FontStyle.Bold),
                SystemInformation.HighContrast ? SystemColors.WindowText : AccountPalette.Ink,
                titleRect, HorizontalAlignment.Left, true);
            AccountPalette.DrawText(g, subtitleText, AccountPalette.PxFont(11.5f, FontStyle.Regular),
                SystemInformation.HighContrast ? SystemColors.GrayText : AccountPalette.Ink2,
                subtitleRect, HorizontalAlignment.Left, true);

            if (ctxPillVisible && ctxPillRect.Width > 0f) PaintContextPill(g);
            PaintMotionButton(g);
            PaintCloseButton(g);
        }

        private void PaintContextPill(Graphics g)
        {
            float s = scaleValue;
            float hv = AccountPalette.EaseOutCubic(HoverOf(HitTarget.CtxPill));
            bool pressed = pressedTarget == HitTarget.CtxPill;
            RectangleF r = ctxPillRect;
            if (pressed) r.Y += 0.5f * s;
            else if (hv > 0.01f) r.Y -= 0.6f * s * hv;
            float rad = r.Height * 0.5f;

            AccountPalette.DrawSoftShadow(g, r, rad, Color.FromArgb(20, 46, 94), 3.5f * s, 1.8f * s, 0.09f + 0.05f * hv);
            Color top = AccountPalette.Mix(AccountPalette.Rgba(255, 255, 255, 0.88f), Color.White, hv);
            Color bot = AccountPalette.Mix(AccountPalette.Rgba(242, 247, 255, 0.74f), AccountPalette.Rgba(246, 250, 255, 0.96f), hv);
            AccountPalette.FillRoundGradientV(g, r, rad, top, bot);
            Color border = AccountPalette.Mix(AccountPalette.Rgba(186, 206, 236, 0.78f), HostTheme.SecHoverBorder, hv);
            AccountPalette.StrokeRound(g, r, rad, border, Math.Max(1f, 0.85f * s));

            float iconSize = 11.5f * s;
            AccountGlyphs.Draw(g, new RectangleF(r.Left + 8.5f * s, r.Top + (r.Height - iconSize) * 0.5f, iconSize, iconSize),
                ctxPillIsBack ? AccountGlyph.ArrowLeft : AccountGlyph.Refresh, AccountPalette.IconBlue, 2.2f);
            Color fg = AccountPalette.Mix(Color.FromArgb(41, 70, 122), Color.FromArgb(22, 51, 104), hv);
            AccountPalette.DrawText(g, ctxPillText, AccountPalette.PxFont(11f, FontStyle.Bold), fg,
                new RectangleF(r.Left + 8.5f * s + iconSize + 4f * s, r.Top, r.Width - 22f * s, r.Height),
                HorizontalAlignment.Left, false);
        }

        private void PaintMotionButton(Graphics g)
        {
            float s = scaleValue;
            float hv = AccountPalette.EaseOutCubic(HoverOf(HitTarget.MotionBtn));
            float openT = AccountPalette.EaseOutCubic(popoverT);
            float active = Math.Max(hv, openT);
            float rad = 8f * s;

            if (active > 0.01f)
            {
                Color bg = openT > hv
                    ? AccountPalette.Rgba(235, 243, 255, 0.90f * openT)
                    : AccountPalette.Rgba(255, 255, 255, 0.80f * hv);
                Color border = openT > hv
                    ? AccountPalette.Rgba(59, 118, 246, 0.30f * openT)
                    : AccountPalette.Rgba(190, 208, 236, 0.72f * hv);
                AccountPalette.FillRound(g, motionRect, rad, bg);
                AccountPalette.StrokeRound(g, motionRect, rad, border, Math.Max(1f, 0.85f * s));
            }
            Color iconColor = openT > 0.4f ? AccountPalette.Accent
                : AccountPalette.Mix(Color.FromArgb(79, 100, 136), AccountPalette.Accent, hv);
            float icon = 14f * s;
            AccountGlyphs.Draw(g,
                new RectangleF(motionRect.Left + (motionRect.Width - icon) * 0.5f, motionRect.Top + (motionRect.Height - icon) * 0.5f, icon, icon),
                AccountGlyph.Sparkle, iconColor, 1.5f);
        }

        private void PaintCloseButton(Graphics g)
        {
            float s = scaleValue;
            float hv = AccountPalette.EaseOutCubic(HoverOf(HitTarget.CloseBtn));
            float rad = 8f * s;
            if (hv > 0.01f)
                AccountPalette.FillRound(g, closeRect, rad, AccountPalette.Alpha(Color.FromArgb(196, 43, 28), hv));
            Color fg = AccountPalette.Mix(Color.FromArgb(79, 100, 136), Color.White, hv);
            float icon = 10f * s;
            AccountGlyphs.Draw(g,
                new RectangleF(closeRect.Left + (closeRect.Width - icon) * 0.5f, closeRect.Top + (closeRect.Height - icon) * 0.5f, icon, icon),
                AccountGlyph.Close, fg, 2.7f);
        }

        private void PaintLoginView(Graphics g)
        {
            PaintFloatingField(g, idFieldRect, "用户名或绑定邮箱", idInput, false,
                idLabelT, idFocusT, idHoverT, idErrT, idHasError, idShaking ? AccountPalette.ShakeOffset(idShakeT, 6.5f * scaleValue) : 0f);
            PaintFloatingField(g, pwFieldRect, "密码", pwInput, true,
                pwLabelT, pwFocusT, pwHoverT, pwErrT, pwHasError, pwShaking ? AccountPalette.ShakeOffset(pwShakeT, 6.5f * scaleValue) : 0f);

            PaintStatusLine(g, statusRect, statusText, statusTone);

            PaintMorphButton(g, primaryRect, primaryCaption, primaryState, primaryMorphT, primaryOkT, primaryBusyMs,
                primaryHoverT, pressedTarget == HitTarget.PrimaryBtn, !busy,
                showKeyboardFocus && focusSlot == FocusSlot.Primary);

            PaintGlassSecondaryButton(g, registerRect, "前往官网注册", AccountGlyph.UserPlus, false,
                HoverOf(HitTarget.RegisterBtn), pressedTarget == HitTarget.RegisterBtn, !busy,
                showKeyboardFocus && focusSlot == FocusSlot.Register);
            PaintGlassSecondaryButton(g, resetRect, "找回密码", AccountGlyph.Key, false,
                HoverOf(HitTarget.ResetBtn), pressedTarget == HitTarget.ResetBtn, !busy,
                showKeyboardFocus && focusSlot == FocusSlot.Reset);
        }

        private void PaintFloatingField(Graphics g, RectangleF baseRect, string label, TextBox input, bool isPassword,
            float labelT, float focusT, float hoverT, float errLineT, bool hasError, float shakeDx)
        {
            float s = scaleValue;
            RectangleF rect = new RectangleF(baseRect.X + shakeDx, baseRect.Y, baseRect.Width, baseRect.Height);
            float rad = 12f * s;
            float focus = AccountPalette.EaseOutCubic(focusT);

            // Outer soft halo (authentic CSS box-shadow glow outside border)
            if (hasError)
                AccountPalette.DrawOuterHalo(g, rect, rad, AccountPalette.Danger, 3.6f * s * Math.Max(0.4f, errLineT), 0.17f);
            else if (focus > 0.01f)
                AccountPalette.DrawOuterHalo(g, rect, rad, AccountPalette.Accent, 3.6f * s * focus, 0.18f * focus);

            // Solid opaque #FEFFFF / #FFF9FA fill matching native TextBox BackColor seamlessly
            Color fill = hasError ? AccountPalette.ErrorBg : AccountPalette.FieldBg;
            AccountPalette.FillRound(g, rect, rad, fill);

            // Crisp uniform rounded hairline border (no abrupt bottom bar colliding with rounded corners)
            Color border = hasError ? AccountPalette.Alpha(AccountPalette.Danger, 0.90f)
                : focus > 0.02f ? AccountPalette.Mix(AccountPalette.LineHover, AccountPalette.Accent, focus)
                : AccountPalette.Mix(AccountPalette.Rgba(196, 212, 236, 0.90f), AccountPalette.LineHover, hoverT);
            float bw = (focus > 0.4f || hasError) ? Math.Max(1.25f, 1.25f * s) : Math.Max(1f, 0.9f * s);
            AccountPalette.StrokeRound(g, rect, rad, border, bw);

            // Smooth floating label (ClearType crisp at every step)
            float t = AccountPalette.EaseOutCubic(labelT);
            float fontPx = AccountPalette.Lerp(13f, 10.5f, t);
            float yRest = rect.Top + (rect.Height - 19f * s) * 0.5f;
            float yLifted = rect.Top + 6.5f * s;
            float labelY = AccountPalette.Lerp(yRest, yLifted, t);
            Color labelColor = hasError ? AccountPalette.Danger
                : focus > 0.4f ? AccountPalette.Accent
                : AccountPalette.Mix(AccountPalette.Ink3, AccountPalette.LabelInk, t);
            float labelW = rect.Width - 28f * s - (isPassword ? 34f * s : 0f);
            AccountPalette.DrawText(g, label, AccountPalette.PxFont(fontPx, FontStyle.Regular), labelColor,
                new RectangleF(rect.Left + 14f * s, labelY, Math.Max(20f, labelW), 19f * s),
                HorizontalAlignment.Left, true);

            // When native TextBox is hidden beneath the open popover, paint its text directly so translucent popover composites over it cleanly!
            if (!input.Visible && input.TextLength > 0)
            {
                string display = isPassword && !showPassword ? new string('●', Math.Min(input.TextLength, 16)) : input.Text;
                float textTop = rect.Bottom - 26f * s;
                AccountPalette.DrawText(g, display, AccountPalette.PxFont(13.5f, FontStyle.Regular), AccountPalette.Ink,
                    new RectangleF(rect.Left + 14f * s, textTop, Math.Max(20f, labelW), 22f * s),
                    HorizontalAlignment.Left, true);
            }

            // Password reveal eye icon
            if (isPassword)
            {
                RectangleF er = new RectangleF(eyeRect.X + shakeDx, eyeRect.Y, eyeRect.Width, eyeRect.Height);
                float ehv = AccountPalette.EaseOutCubic(eyeHoverT);
                if (ehv > 0.01f && !busy)
                    AccountPalette.FillRound(g, er, 8f * s, AccountPalette.Rgba(226, 236, 252, 0.78f * ehv));
                float iconSide = 18f * s;
                Color eyeColor = AccountPalette.Mix(AccountPalette.Ink3, AccountPalette.Ink, ehv);
                AccountGlyphs.DrawEye(g,
                    new RectangleF(er.Left + (er.Width - iconSide) * 0.5f, er.Top + (er.Height - iconSide) * 0.5f, iconSide, iconSide),
                    eyeOpenT, eyeColor);
            }
        }

        private void PaintStatusLine(Graphics g, RectangleF rect, string text, int tone)
        {
            if (string.IsNullOrEmpty(text)) return;
            Color color = tone == 1 ? AccountPalette.Danger : tone == 2 ? AccountPalette.MintText : AccountPalette.Ink2;
            FontStyle style = tone == 2 ? FontStyle.Bold : FontStyle.Regular;
            AccountPalette.DrawText(g, text, AccountPalette.PxFont(11.5f, style), color, rect, HorizontalAlignment.Left, true);
        }

        private void PaintMorphButton(Graphics g, RectangleF full, string caption, MorphButtonState state,
            float morphT, float okT, float busyMs, float hoverT, bool pressed, bool enabled, bool keyboardFocus)
        {
            float s = scaleValue;
            float m = AccountPalette.EaseInOutCubic(morphT);
            float h = full.Height;
            float w = AccountPalette.Lerp(full.Width, h, m);
            float rad = Math.Min(AccountPalette.Lerp(12f * s, h * 0.5f, m), Math.Min(w, h) * 0.5f);
            float cx = full.Left + full.Width * 0.5f;
            RectangleF r = new RectangleF(cx - w * 0.5f, full.Y, w, h);

            float hv = AccountPalette.EaseOutCubic(hoverT);
            if (state == MorphButtonState.Normal && enabled)
            {
                if (pressed) r = RectangleF.Inflate(r, -1.5f * s, -0.8f * s);
                else if (hv > 0.01f && m < 0.05f) r.Y -= 1.0f * s * hv;
            }

            Color top, bot, shadowCol;
            if (state == MorphButtonState.Success)
            {
                top = AccountPalette.MintTop; bot = AccountPalette.MintDeep; shadowCol = AccountPalette.Mint;
            }
            else
            {
                top = AccountPalette.Mix(AccountPalette.PrimaryTop, AccountPalette.PrimaryHoverTop, pressed ? 0f : hv);
                bot = AccountPalette.Mix(AccountPalette.PrimaryBottom, AccountPalette.PrimaryHoverBottom, pressed ? 0f : hv);
                shadowCol = Color.FromArgb(29, 88, 205);
            }
            if (!enabled && state == MorphButtonState.Normal)
            {
                top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.42f);
                bot = AccountPalette.Mix(bot, AccountPalette.PageBg, 0.42f);
            }

            // Lush ambient blue/mint elevation shadow beneath the CTA
            AccountPalette.DrawSoftShadow(g, r, rad, shadowCol, (6.5f + 2f * hv) * s, (3.2f + 0.8f * hv) * s, enabled ? (0.28f + 0.06f * hv) : 0.12f);

            using (var path = AccountPalette.RoundPath(r, rad))
            {
                using (var grad = new LinearGradientBrush(new RectangleF(r.X, r.Y - 1f, r.Width, r.Height + 2f), top, bot, 90f))
                    g.FillPath(grad, path);

                // Periodic diagonal silk glass sheen across the primary button
                if (m < 0.08f && state == MorphButtonState.Normal && MotionActive)
                {
                    float period = motionPreset == "aurora-particles" ? 3.9f : 5.2f;
                    float u = (scene.Time % period) / period;
                    if (u > 0.64f)
                    {
                        float q = (u - 0.64f) / 0.36f;
                        float env = q < 0.18f ? q / 0.18f : (q > 0.84f ? (1f - q) / 0.16f : 1f);
                        float bandW = r.Width * 0.42f;
                        float sxLeft = AccountPalette.Lerp(r.Left - bandW * 1.2f, r.Right + bandW * 0.35f, q);
                        float skew = (float)Math.Tan(18.0 * Math.PI / 180.0) * r.Height * 1.2f;
                        using (var band = new GraphicsPath())
                        {
                            band.AddPolygon(new[]
                            {
                                new PointF(sxLeft, r.Top - 2f),
                                new PointF(sxLeft + bandW, r.Top - 2f),
                                new PointF(sxLeft + bandW - skew, r.Bottom + 2f),
                                new PointF(sxLeft - skew, r.Bottom + 2f)
                            });
                            band.CloseFigure();
                            GraphicsState st = g.Save();
                            try
                            {
                                g.SetClip(path, CombineMode.Intersect);
                                using (var sheen = new LinearGradientBrush(new RectangleF(sxLeft - skew, r.Top, bandW + skew, r.Height), Color.Transparent, Color.Transparent, 0f))
                                {
                                    sheen.InterpolationColors = new ColorBlend(5)
                                    {
                                        Colors = new[]
                                        {
                                            Color.FromArgb(0, 255, 255, 255),
                                            AccountPalette.Rgba(255, 255, 255, 0.08f * env),
                                            AccountPalette.Rgba(255, 255, 255, 0.32f * env),
                                            AccountPalette.Rgba(255, 255, 255, 0.08f * env),
                                            Color.FromArgb(0, 255, 255, 255)
                                        },
                                        Positions = new[] { 0f, 0.30f, 0.50f, 0.70f, 1f }
                                    };
                                    g.FillPath(sheen, band);
                                }
                            }
                            finally { g.Restore(st); }
                        }
                    }
                }

                // Soft inner glass top specular bevel clipped cleanly to button shape
                GraphicsState rimSt = g.Save();
                try
                {
                    g.SetClip(path, CombineMode.Intersect);
                    using (var innerRim = AccountPalette.RoundPath(RectangleF.Inflate(r, -0.6f, -0.6f), Math.Max(1f, rad - 0.6f)))
                    using (var rimBrush = new LinearGradientBrush(new RectangleF(r.X, r.Y, r.Width, r.Height * 0.45f),
                        AccountPalette.Rgba(255, 255, 255, 0.36f), AccountPalette.Rgba(255, 255, 255, 0f), 90f))
                    using (var pen = new Pen(rimBrush, Math.Max(1f, 0.9f * s)))
                        g.DrawPath(pen, innerRim);
                }
                finally { g.Restore(rimSt); }
            }

            if (keyboardFocus && state == MorphButtonState.Normal)
                AccountPalette.StrokeRound(g, RectangleF.Inflate(r, 2f * s, 2f * s), rad + 2f * s, AccountPalette.Alpha(AccountPalette.Accent, 0.55f), 1.4f * s);

            // Button text: razor-sharp ClearType TextRenderer when settled, smooth fade during morph
            if (m < 0.02f)
            {
                AccountPalette.DrawText(g, caption, AccountPalette.PxFont(14f, FontStyle.Bold), Color.White, r, HorizontalAlignment.Center, false);
            }
            else if (m < 0.60f)
            {
                float alpha = 1f - m / 0.60f;
                AccountPalette.DrawAnimatedText(g, caption, AccountPalette.PxFont(14f, FontStyle.Bold),
                    AccountPalette.Rgba(255, 255, 255, alpha), r, StringAlignment.Center);
            }

            // Busy spinner & Success checkmark
            if (m > 0.45f)
            {
                float alpha = AccountPalette.Clamp01((m - 0.45f) / 0.55f);
                if (state == MorphButtonState.Busy || (state == MorphButtonState.Success && m < 0.98f))
                {
                    float sr = 10f * s;
                    float cy = r.Top + r.Height * 0.5f;
                    using (var track = new Pen(AccountPalette.Rgba(255, 255, 255, 0.28f * alpha), 2.4f * s))
                        g.DrawEllipse(track, cx - sr, cy - sr, sr * 2f, sr * 2f);
                    using (var arc = new Pen(AccountPalette.Rgba(255, 255, 255, alpha), 2.4f * s) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        g.DrawArc(arc, cx - sr, cy - sr, sr * 2f, sr * 2f, (busyMs * 360f / 720f) % 360f, 115f);
                }
                if (state == MorphButtonState.Success && okT > 0.01f)
                {
                    float box = 22f * s;
                    AccountPalette.DrawCheck(g, new RectangleF(cx - box * 0.52f, r.Top + (r.Height - box) * 0.5f, box * 1.04f, box),
                        Color.White, 2.8f * s, AccountPalette.EaseOutCubic(okT));
                }
            }
        }

        private void PaintGlassSecondaryButton(Graphics g, RectangleF baseRect, string caption, AccountGlyph icon,
            bool isDanger, float hoverT, bool pressed, bool enabled, bool keyboardFocus)
        {
            float s = scaleValue;
            float hv = AccountPalette.EaseOutCubic(hoverT);
            RectangleF r = baseRect;
            if (enabled)
            {
                if (pressed) r = RectangleF.Inflate(r, -1f * s, -0.5f * s);
                else if (hv > 0.01f) r.Y -= 0.9f * s * hv;
            }
            float rad = 11f * s;

            // Soft outer elevation / host hover glow
            if (hv > 0.02f && enabled)
                AccountPalette.DrawSoftShadow(g, r, rad, isDanger ? AccountPalette.Danger : HostTheme.SecHoverGlow, 5f * s, 2.5f * s, 0.16f * hv);
            else
                AccountPalette.DrawSoftShadow(g, r, rad, Color.FromArgb(20, 46, 94), 3.5f * s, 1.8f * s, 0.08f);

            Color top = AccountPalette.Rgba(255, 255, 255, 0.88f);
            Color bot = AccountPalette.Rgba(241, 246, 255, 0.72f);
            Color border = AccountPalette.Rgba(190, 208, 236, 0.82f);
            if (isDanger && hv > 0.01f)
            {
                top = AccountPalette.Mix(top, AccountPalette.Rgba(255, 243, 245, 0.96f), hv);
                bot = AccountPalette.Mix(bot, AccountPalette.Rgba(253, 234, 238, 0.88f), hv);
                border = AccountPalette.Mix(border, AccountPalette.Rgba(226, 118, 138, 0.78f), hv);
            }
            else if (hv > 0.01f)
            {
                top = AccountPalette.Mix(top, AccountPalette.Rgba(255, 255, 255, 0.98f), hv);
                bot = AccountPalette.Mix(bot, AccountPalette.Rgba(246, 250, 255, 0.92f), hv);
                border = AccountPalette.Mix(border, HostTheme.SecHoverBorder, hv);
            }
            if (!enabled)
            {
                top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.35f);
                bot = AccountPalette.Mix(bot, AccountPalette.PageBg, 0.35f);
            }

            AccountPalette.FillRoundGradientV(g, r, rad, top, bot);
            AccountPalette.StrokeRound(g, RectangleF.Inflate(r, -0.8f, -0.8f), Math.Max(1f, rad - 0.8f), AccountPalette.Rgba(255, 255, 255, 0.92f), Math.Max(1f, 0.8f * s));
            AccountPalette.StrokeRound(g, r, rad, border, Math.Max(1f, 0.88f * s));

            if (keyboardFocus && enabled)
                AccountPalette.StrokeRound(g, RectangleF.Inflate(r, 1.8f * s, 1.8f * s), rad + 1.8f * s, AccountPalette.Alpha(AccountPalette.Accent, 0.50f), 1.3f * s);

            Color fg = isDanger
                ? AccountPalette.Mix(Color.FromArgb(33, 54, 92), AccountPalette.DangerDeep, hv)
                : AccountPalette.Mix(AccountPalette.SecondaryInk, AccountPalette.SecondaryHoverInk, hv);
            if (!enabled) fg = AccountPalette.Mix(fg, AccountPalette.PageBg, 0.40f);

            Font font = AccountPalette.PxFont(icon == AccountGlyph.None ? 13f : 12.5f, FontStyle.Bold);
            if (icon != AccountGlyph.None)
            {
                int textW = AccountPalette.MeasureTextWidth(g, caption, font);
                float iconSide = 14f * s;
                float gap = 6f * s;
                float totalW = iconSide + gap + textW;
                float startX = r.Left + (r.Width - totalW) * 0.5f;
                Color icoCol = enabled ? AccountPalette.IconBlue : AccountPalette.Mix(AccountPalette.IconBlue, AccountPalette.PageBg, 0.40f);
                AccountGlyphs.Draw(g, new RectangleF(startX, r.Top + (r.Height - iconSide) * 0.5f, iconSide, iconSide), icon, icoCol, 1.9f);
                AccountPalette.DrawText(g, caption, font, fg,
                    new RectangleF(startX + iconSide + gap, r.Top, textW + 4f * s, r.Height),
                    HorizontalAlignment.Left, false);
            }
            else
            {
                AccountPalette.DrawText(g, caption, font, fg, r, HorizontalAlignment.Center, false);
            }
        }

        private void PaintPrimaryCompactButton(Graphics g, RectangleF baseRect, string caption, float hoverT, bool pressed, bool enabled, bool keyboardFocus)
        {
            float s = scaleValue;
            float hv = AccountPalette.EaseOutCubic(hoverT);
            RectangleF r = baseRect;
            if (enabled)
            {
                if (pressed) r = RectangleF.Inflate(r, -1f * s, -0.5f * s);
                else if (hv > 0.01f) r.Y -= 0.9f * s * hv;
            }
            float rad = 11f * s;
            Color top = AccountPalette.Mix(AccountPalette.PrimaryTop, AccountPalette.PrimaryHoverTop, pressed ? 0f : hv);
            Color bot = AccountPalette.Mix(AccountPalette.PrimaryBottom, AccountPalette.PrimaryHoverBottom, pressed ? 0f : hv);
            if (!enabled) { top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.40f); bot = AccountPalette.Mix(bot, AccountPalette.PageBg, 0.40f); }

            AccountPalette.DrawSoftShadow(g, r, rad, Color.FromArgb(29, 88, 205), (5.5f + 1.5f * hv) * s, 2.8f * s, enabled ? (0.26f + 0.06f * hv) : 0.10f);
            AccountPalette.FillRoundGradientV(g, r, rad, top, bot);
            using (var path = AccountPalette.RoundPath(r, rad))
            {
                GraphicsState st = g.Save();
                try
                {
                    g.SetClip(path, CombineMode.Intersect);
                    using (var inner = AccountPalette.RoundPath(RectangleF.Inflate(r, -0.6f, -0.6f), Math.Max(1f, rad - 0.6f)))
                    using (var gb = new LinearGradientBrush(new RectangleF(r.X, r.Y, r.Width, r.Height * 0.45f),
                        AccountPalette.Rgba(255, 255, 255, 0.34f), AccountPalette.Rgba(255, 255, 255, 0f), 90f))
                    using (var pen = new Pen(gb, Math.Max(1f, 0.85f * s)))
                        g.DrawPath(pen, inner);
                }
                finally { g.Restore(st); }
            }
            if (keyboardFocus && enabled)
                AccountPalette.StrokeRound(g, RectangleF.Inflate(r, 1.8f * s, 1.8f * s), rad + 1.8f * s, AccountPalette.Alpha(AccountPalette.Accent, 0.55f), 1.3f * s);
            AccountPalette.DrawText(g, caption, AccountPalette.PxFont(13f, FontStyle.Bold), Color.White, r, HorizontalAlignment.Center, false);
        }

        // =========================================================================
        // VERIFY VIEW (EMAIL BANNER + 6-BOX OTP + VERIFY CTA + BACK BUTTON)
        // =========================================================================

        private void PaintVerifyView(Graphics g)
        {
            float s = scaleValue;

            // Frosted verify banner with breathing left accent bar
            float brad = 12f * s;
            AccountPalette.FillRoundGradientV(g, verifyBannerRect, brad,
                AccountPalette.Rgba(238, 245, 255, 0.82f), AccountPalette.Rgba(232, 241, 254, 0.64f));
            AccountPalette.StrokeRound(g, RectangleF.Inflate(verifyBannerRect, -0.7f, -0.7f), brad - 0.7f,
                AccountPalette.Rgba(255, 255, 255, 0.88f), Math.Max(1f, 0.8f * s));
            AccountPalette.StrokeRound(g, verifyBannerRect, brad, AccountPalette.Rgba(196, 214, 242, 0.76f), Math.Max(1f, 0.85f * s));

            float breathe = MotionActive ? (0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * scene.Time / 3.2f)) : 0.4f;
            RectangleF bar = new RectangleF(verifyBannerRect.Left + 10f * s, verifyBannerRect.Top + 10f * s, 3.5f * s, verifyBannerRect.Height - 20f * s);
            if (MotionActive)
                AccountPalette.DrawOuterHalo(g, bar, bar.Width * 0.5f, Color.FromArgb(59, 130, 246), 3.5f * s, 0.30f * breathe);
            AccountPalette.FillRoundGradientV(g, bar, bar.Width * 0.5f,
                AccountPalette.Alpha(Color.FromArgb(59, 130, 246), 0.74f + 0.26f * breathe),
                AccountPalette.Alpha(Color.FromArgb(29, 88, 205), 0.74f + 0.26f * breathe));

            AccountPalette.DrawText(g, verifyEmailLine1, AccountPalette.PxFont(11f, FontStyle.Regular), AccountPalette.Ink2,
                new RectangleF(verifyBannerRect.Left + 21f * s, verifyBannerRect.Top + 7f * s, verifyBannerRect.Width - 32f * s, 16f * s),
                HorizontalAlignment.Left, true);
            AccountPalette.DrawText(g, verifyEmailLine2, AccountPalette.PxFont(13f, FontStyle.Bold), AccountPalette.Ink,
                new RectangleF(verifyBannerRect.Left + 21f * s, verifyBannerRect.Top + 25f * s, verifyBannerRect.Width - 32f * s, 18f * s),
                HorizontalAlignment.Left, true);

            PaintOtpStage(g);
            if (otpSuccess && !verifyPrimaryVisible)
            {
                // Center success message neatly under the merged checkmark orb
                RectangleF centeredStatus = new RectangleF(verifyBannerRect.Left, otpStageRect.Bottom + 24f * s, verifyBannerRect.Width, 22f * s);
                AccountPalette.DrawText(g, statusText, AccountPalette.PxFont(13f, FontStyle.Bold), AccountPalette.MintText,
                    centeredStatus, HorizontalAlignment.Center, true);
            }
            else
            {
                PaintStatusLine(g, statusRect, statusText, statusTone);
            }

            if (verifyPrimaryVisible)
                PaintMorphButton(g, verifyPrimaryRect, "验证并登录", verifyPrimaryState, verifyPrimaryMorphT, verifyPrimaryOkT, verifyPrimaryBusyMs,
                    verifyPrimaryHoverT, pressedTarget == HitTarget.VerifyPrimaryBtn, !busy,
                    showKeyboardFocus && focusSlot == FocusSlot.VerifyPrimary);

            PaintGlassSecondaryButton(g, verifyBackRect, "返回登录", AccountGlyph.ArrowLeft, false,
                HoverOf(HitTarget.VerifyBackBtn), pressedTarget == HitTarget.VerifyBackBtn, !busy,
                showKeyboardFocus && focusSlot == FocusSlot.VerifyBack);
        }

        private RectangleF OtpBoxRect(int index)
        {
            float s = scaleValue;
            float gap = 8f * s;
            float bw = (otpStageRect.Width - 5f * gap) / 6f;
            float bh = Math.Min(50f * s, otpStageRect.Height);
            return new RectangleF(otpStageRect.Left + index * (bw + gap), otpStageRect.Top + (otpStageRect.Height - bh) * 0.5f, bw, bh);
        }

        private void PaintOtpStage(Graphics g)
        {
            float s = scaleValue;
            float shakeX = otpShaking ? AccountPalette.ShakeOffset(otpShakeT, 7.5f * s) : 0f;
            float cxStage = otpStageRect.Left + otpStageRect.Width * 0.5f;
            float cyStage = otpStageRect.Top + otpStageRect.Height * 0.5f;
            float pulse = MotionActive ? (0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * scene.Time / 2.4f)) : 0.35f;
            int firstEmpty = FirstEmptyOtp();

            for (int i = 0; i < 6; i++)
            {
                RectangleF baseBox = OtpBoxRect(i);
                float localMerge = 0f;
                float alpha = 1f;
                if (otpSuccess)
                {
                    float delay = Math.Abs(2.5f - i) * 35f;
                    localMerge = AccountPalette.MotionEnabled
                        ? AccountPalette.EaseOutCubic(AccountPalette.Clamp01((otpElapsedMs - delay) / 320f))
                        : 1f;
                }
                RectangleF r = baseBox;
                if (localMerge > 0.001f)
                {
                    float nw = baseBox.Width * AccountPalette.Lerp(1f, 0.35f, localMerge);
                    float nh = baseBox.Height * AccountPalette.Lerp(1f, 0.35f, localMerge);
                    float nx = AccountPalette.Lerp(baseBox.Left + baseBox.Width * 0.5f, cxStage, localMerge);
                    r = new RectangleF(nx - nw * 0.5f, baseBox.Top + (baseBox.Height - nh) * 0.5f, nw, nh);
                    alpha = 1f - localMerge;
                }
                if (otpBusy && AccountPalette.MotionEnabled)
                {
                    float phase = (otpElapsedMs % 800f) / 800f * (float)(2.0 * Math.PI) - i * 0.62f;
                    r.Y -= 3.8f * s * (float)Math.Pow(Math.Max(0f, Math.Sin(phase)), 1.6);
                }
                r.X += shakeX;

                bool isActive = i == otpActiveIndex && !otpSuccess && !otpBusy && !otpError;
                bool isNextPulse = !otpSuccess && !otpBusy && !otpError && i == firstEmpty && (!otpFocused || isActive);
                if (isActive && otpFocused && !otpSuccess) r.Y -= 1.0f * s;

                float rad = 10f * s;
                if (alpha > 0.04f)
                {
                    if (otpError)
                        AccountPalette.DrawOuterHalo(g, r, rad, AccountPalette.Danger, 3f * s, 0.14f * alpha);
                    else if (isActive && otpFocused)
                        AccountPalette.DrawOuterHalo(g, r, rad, AccountPalette.Accent, 3.5f * s, 0.18f * alpha);
                    else if (isNextPulse && MotionActive)
                        AccountPalette.DrawOuterHalo(g, r, rad, AccountPalette.Accent, (1.5f + 2.8f * pulse) * s, (0.08f + 0.12f * pulse) * alpha);

                    Color fill = localMerge > 0.05f ? AccountPalette.Mix(AccountPalette.FieldBg, AccountPalette.Mint, localMerge)
                        : otpError ? AccountPalette.ErrorBg : AccountPalette.FieldBg;
                    AccountPalette.FillRound(g, r, rad, AccountPalette.Alpha(fill, alpha));

                    Color border = localMerge > 0.1f ? AccountPalette.Alpha(AccountPalette.Mint, alpha)
                        : otpError ? AccountPalette.Danger
                        : (isActive && otpFocused) ? AccountPalette.Accent
                        : isNextPulse ? AccountPalette.Rgba(59, 118, 246, 0.68f)
                        : otpDigits[i] != '\0' ? AccountPalette.Rgba(132, 168, 228, 0.96f)
                        : AccountPalette.Rgba(194, 211, 236, 0.90f);
                    float bw = (otpError || (isActive && otpFocused)) ? Math.Max(1.25f, 1.2f * s) : Math.Max(1f, 0.9f * s);
                    AccountPalette.StrokeRound(g, r, rad, AccountPalette.Alpha(border, alpha), bw);
                }

                if (otpDigits[i] != '\0' && localMerge < 0.25f)
                {
                    Color ink = otpError ? AccountPalette.Danger : AccountPalette.Ink;
                    if (otpPop[i] >= 0.98f && localMerge < 0.01f)
                    {
                        AccountPalette.DrawText(g, otpDigits[i].ToString(), AccountPalette.PxFont(19f, FontStyle.Bold), ink, r, HorizontalAlignment.Center, false);
                    }
                    else
                    {
                        float p = AccountPalette.EaseOutBack(otpPop[i]);
                        float sz = Math.Max(4f, 19f * AccountPalette.Lerp(0.45f, 1f, p));
                        AccountPalette.DrawAnimatedText(g, otpDigits[i].ToString(), AccountPalette.PxFont(sz, FontStyle.Bold),
                            AccountPalette.Alpha(ink, alpha), r, StringAlignment.Center);
                    }
                }
                else if (isActive && otpFocused && otpDigits[i] == '\0' && (!AccountPalette.MotionEnabled || (Environment.TickCount / 530) % 2 == 0))
                {
                    AccountPalette.FillRound(g,
                        new RectangleF(r.Left + r.Width * 0.5f - 7.5f * s, r.Bottom - 12f * s, 15f * s, 2.2f * s),
                        1.1f * s, AccountPalette.Accent);
                }
            }

            // Merged mint-green success orb with animated check (vertically balanced between banner & back button)
            if (otpSuccess && (!AccountPalette.MotionEnabled || otpElapsedMs >= 110f))
            {
                float t = AccountPalette.MotionEnabled ? AccountPalette.Clamp01((otpElapsedMs - 110f) / 360f) : 1f;
                float d = 50f * s * AccountPalette.Lerp(0.25f, 1f, AccountPalette.EaseOutBack(t));
                float orbCy = cyStage + 12f * s;
                if (d > 2f)
                {
                    RectangleF orb = new RectangleF(cxStage - d * 0.5f + shakeX, orbCy - d * 0.5f, d, d);
                    AccountPalette.DrawSoftShadow(g, orb, d * 0.5f, AccountPalette.Mint, 6f * s, 3f * s, 0.30f);
                    AccountPalette.FillRoundGradientV(g, orb, d * 0.5f, AccountPalette.MintTop, AccountPalette.MintDeep);
                    float ckT = AccountPalette.MotionEnabled ? AccountPalette.Clamp01((otpElapsedMs - 260f) / 300f) : 1f;
                    AccountPalette.DrawCheck(g, new RectangleF(cxStage - d * 0.27f + shakeX, orbCy - d * 0.27f, d * 0.54f, d * 0.54f),
                        Color.White, 2.9f * s, AccountPalette.EaseOutCubic(ckT));
                }
            }
        }

        // =========================================================================
        // CURRENT ACCOUNT VIEW (PROFILE SUB-GLASS + 4-ROW INFO + DUAL ACTIONS)
        // =========================================================================

        private void PaintSubGlassCard(Graphics g, RectangleF r)
        {
            float s = scaleValue;
            float rad = 13f * s;
            AccountPalette.FillRoundGradientV(g, r, rad,
                AccountPalette.Rgba(241, 246, 255, 0.76f), AccountPalette.Rgba(236, 243, 253, 0.58f));
            AccountPalette.StrokeRound(g, RectangleF.Inflate(r, -0.7f, -0.7f), rad - 0.7f,
                AccountPalette.Rgba(255, 255, 255, 0.90f), Math.Max(1f, 0.8f * s));
            AccountPalette.StrokeRound(g, r, rad, AccountPalette.Rgba(202, 218, 242, 0.74f), Math.Max(1f, 0.85f * s));
        }

        private void PaintAccountView(Graphics g)
        {
            float s = scaleValue;

            // Profile card (60px logical tall, 38px avatar cleanly centered with generous breathing room)
            PaintSubGlassCard(g, profileCardRect);
            float avSide = 38f * s;
            float ax = profileCardRect.Left + 14f * s;
            float ay = profileCardRect.Top + (profileCardRect.Height - avSide) * 0.5f;

            // Breathing outward blue ring glow
            if (MotionActive)
            {
                float ringP = 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * scene.Time / 3.6f);
                float grow = (1.8f + 2.2f * ringP) * s;
                using (var pen = new Pen(AccountPalette.Rgba(59, 130, 246, 0.24f + 0.34f * ringP), Math.Max(1.1f, 1.35f * s)))
                    g.DrawEllipse(pen, ax - grow, ay - grow, avSide + 2f * grow, avSide + 2f * grow);
            }

            RectangleF ringRect = new RectangleF(ax, ay, avSide, avSide);
            AccountPalette.DrawSoftShadow(g, ringRect, avSide * 0.5f, AccountPalette.Accent, 4f * s, 1.8f * s, 0.16f);
            using (var wb = new SolidBrush(AccountPalette.Rgba(255, 255, 255, 0.92f)))
                g.FillEllipse(wb, ringRect);

            float pad = 3f * s;
            RectangleF avCore = new RectangleF(ax + pad, ay + pad, avSide - 2f * pad, avSide - 2f * pad);
            using (var path = new GraphicsPath())
            {
                path.AddEllipse(avCore);
                using (var grad = new LinearGradientBrush(avCore, Color.FromArgb(94, 155, 255), Color.FromArgb(37, 99, 235), 45f))
                    g.FillPath(grad, path);
            }
            string initial = string.IsNullOrEmpty(profileName) ? "F" : profileName.Substring(0, 1).ToUpperInvariant();
            AccountPalette.DrawText(g, initial, AccountPalette.PxFont(15f, FontStyle.Bold), Color.White, avCore, HorizontalAlignment.Center, false);

            float tx = ax + avSide + 12f * s;
            float tw = Math.Max(20f, profileCardRect.Right - tx - 12f * s);
            float blockTop = profileCardRect.Top + (profileCardRect.Height - 42f * s) * 0.5f;
            AccountPalette.DrawText(g, profileName, AccountPalette.PxFont(14f, FontStyle.Bold), AccountPalette.Ink,
                new RectangleF(tx, blockTop, tw, 18f * s), HorizontalAlignment.Left, true);

            // Status capsule with animated ripple/breathe dot
            string pillText = profileOffline ? "离线使用中" : "在线 · 已验证";
            Color tone = profileOffline ? AccountPalette.Amber : AccountPalette.MintText;
            Color pillBg = profileOffline ? AccountPalette.Rgba(255, 243, 222, 0.95f) : AccountPalette.Rgba(226, 248, 240, 0.95f);
            Color pillBorder = profileOffline ? AccountPalette.Rgba(200, 120, 0, 0.22f) : AccountPalette.Rgba(16, 155, 113, 0.20f);
            Font pillFont = AccountPalette.PxFont(11f, FontStyle.Bold);
            int pTextW = AccountPalette.MeasureTextWidth(g, pillText, pillFont);
            float pillH = 21f * s;
            float pillW = 9f * s + 6f * s + 6f * s + pTextW + 9f * s;
            RectangleF pill = new RectangleF(tx, blockTop + 21f * s, pillW, pillH);
            AccountPalette.FillRound(g, pill, pillH * 0.5f, pillBg);
            AccountPalette.StrokeRound(g, pill, pillH * 0.5f, pillBorder, Math.Max(1f, 0.85f * s));

            float dotCx = pill.Left + 12f * s;
            float dotCy = pill.Top + pillH * 0.5f;
            float dotR = 3f * s;
            if (MotionActive)
            {
                if (!profileOffline)
                {
                    float u = (scene.Time % 2.4f) / 2.4f;
                    float rip = AccountPalette.EaseOutCubic(Math.Min(1f, u / 0.78f));
                    float rScale = AccountPalette.Lerp(0.8f, 2.3f, rip);
                    float rAlpha = u < 0.78f ? 0.48f * (1f - rip) : 0f;
                    if (rAlpha > 0.01f)
                        using (var rb = new SolidBrush(AccountPalette.Alpha(tone, rAlpha)))
                            g.FillEllipse(rb, dotCx - dotR * rScale, dotCy - dotR * rScale, dotR * 2f * rScale, dotR * 2f * rScale);
                }
                else
                {
                    float br = 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * scene.Time / 3.2f);
                    float rScale = AccountPalette.Lerp(1.0f, 1.85f, br);
                    using (var rb = new SolidBrush(AccountPalette.Alpha(tone, AccountPalette.Lerp(0.10f, 0.34f, br))))
                        g.FillEllipse(rb, dotCx - dotR * rScale, dotCy - dotR * rScale, dotR * 2f * rScale, dotR * 2f * rScale);
                }
            }
            using (var db = new SolidBrush(tone))
                g.FillEllipse(db, dotCx - dotR, dotCy - dotR, dotR * 2f, dotR * 2f);
            AccountPalette.DrawText(g, pillText, pillFont, tone,
                new RectangleF(pill.Left + 20.5f * s, pill.Top, pTextW + 4f * s, pillH),
                HorizontalAlignment.Left, false);

            // 4-row info card (108px logical tall)
            PaintSubGlassCard(g, infoCardRect);
            float padX = 13f * s, padY = 3f * s;
            float rowH = (infoCardRect.Height - 2f * padY) / 4f;
            Font rowFont = AccountPalette.PxFont(12f, FontStyle.Regular);
            Color keyColor = Color.FromArgb(91, 112, 145);
            for (int i = 0; i < 4; i++)
            {
                float ry = infoCardRect.Top + padY + i * rowH;
                if (i > 0)
                {
                    using (var pen = new Pen(AccountPalette.Rgba(196, 212, 236, 0.52f), Math.Max(1f, 0.8f * s)))
                        g.DrawLine(pen, infoCardRect.Left + padX, ry, infoCardRect.Right - padX, ry);
                }
                AccountPalette.DrawText(g, InfoKeys[i], rowFont, keyColor,
                    new RectangleF(infoCardRect.Left + padX, ry, 84f * s, rowH), HorizontalAlignment.Left, false);
                AccountPalette.DrawText(g, infoValues[i], rowFont, AccountPalette.Ink,
                    new RectangleF(infoCardRect.Left + padX + 84f * s, ry, Math.Max(20f, infoCardRect.Width - 2f * padX - 84f * s), rowH),
                    HorizontalAlignment.Right, true);
            }

            // Bottom hint
            AccountPalette.DrawText(g, accountHintText, AccountPalette.PxFont(11f, FontStyle.Regular),
                accountHintError ? AccountPalette.Danger : keyColor, accountHintRect, HorizontalAlignment.Left, true);

            // Bottom paired actions
            PaintGlassSecondaryButton(g, logoutRect, "退出登录", AccountGlyph.None, true,
                HoverOf(HitTarget.LogoutBtn), pressedTarget == HitTarget.LogoutBtn, !busy,
                showKeyboardFocus && focusSlot == FocusSlot.Logout);
            PaintPrimaryCompactButton(g, switchRect, "切换账号",
                HoverOf(HitTarget.SwitchBtn), pressedTarget == HitTarget.SwitchBtn, !busy,
                showKeyboardFocus && focusSlot == FocusSlot.Switch);
        }

        // =========================================================================
        // FLOATING FROSTED GLASS POPOVER (4 MOTION PRESETS + 3 LIVE BRANDS)
        // =========================================================================

        private void PaintPopover(Graphics g)
        {
            float s = scaleValue;
            float t = AccountPalette.EaseOutCubic(popoverT);
            float dy = (1f - t) * -6f * s;
            RectangleF panel = new RectangleF(popoverRect.X, popoverRect.Y + dy, popoverRect.Width, popoverRect.Height);
            float rad = 13f * s;

            // Velvety multi-layer elevation shadow (unclipped on unified canvas!)
            AccountPalette.DrawSoftShadow(g, panel, rad, Color.FromArgb(15, 34, 68), 11f * s, 5.5f * s, 0.22f * t);

            AccountPalette.FillRoundGradientV(g, panel, rad,
                AccountPalette.Rgba(255, 255, 255, 0.985f * t), AccountPalette.Rgba(246, 250, 255, 0.975f * t));
            AccountPalette.StrokeRound(g, RectangleF.Inflate(panel, -0.7f, -0.7f), rad - 0.7f,
                AccountPalette.Rgba(255, 255, 255, t), Math.Max(1f, 0.85f * s));
            AccountPalette.StrokeRound(g, panel, rad, AccountPalette.Rgba(196, 214, 242, 0.90f * t), Math.Max(1f, 0.9f * s));

            if (t < 0.25f) return;

            Color headInk = Color.FromArgb(107, 127, 158);
            Font headFont = AccountPalette.PxFont(10.5f, FontStyle.Regular);
            AccountPalette.DrawText(g, "动效风格", headFont, headInk,
                new RectangleF(panel.Left + 12f * s, panel.Top + 6f * s, 84f * s, 16f * s), HorizontalAlignment.Left, false);
            AccountPalette.DrawText(g, "双端共享记忆", headFont, headInk,
                new RectangleF(panel.Right - 96f * s, panel.Top + 6f * s, 84f * s, 16f * s), HorizontalAlignment.Right, false);
            using (var div = new Pen(AccountPalette.Rgba(208, 222, 242, 0.65f * t), Math.Max(1f, 0.8f * s)))
                g.DrawLine(div, panel.Left + 8f * s, panel.Top + 25f * s, panel.Right - 8f * s, panel.Top + 25f * s);

            Font nameFont = AccountPalette.PxFont(11.8f, FontStyle.Bold);
            Font descFont = AccountPalette.PxFont(9.8f, FontStyle.Regular);
            for (int i = 0; i < 4; i++)
            {
                RectangleF r = new RectangleF(popMotionRects[i].X, popMotionRects[i].Y + dy, popMotionRects[i].Width, popMotionRects[i].Height);
                bool active = MotionKeys[i] == motionPreset;
                HitTarget target = (HitTarget)((int)HitTarget.PopoverMotion0 + i);
                float hv = HoverOf(target);

                if (active)
                    AccountPalette.FillRound(g, r, 8f * s, AccountPalette.Rgba(37, 99, 235, 0.11f * t));
                else if (hv > 0.01f)
                    AccountPalette.FillRound(g, r, 8f * s, AccountPalette.Rgba(232, 241, 255, 0.80f * hv * t));

                float icoSide = 22f * s;
                RectangleF ico = new RectangleF(r.Left + 7f * s, r.Top + (r.Height - icoSide) * 0.5f, icoSide, icoSide);
                AccountPalette.FillRound(g, ico, 6f * s, active ? AccountPalette.Alpha(AccountPalette.Accent, t) : AccountPalette.Rgba(238, 244, 254, 0.96f * t));
                AccountPalette.StrokeRound(g, ico, 6f * s, active ? AccountPalette.Alpha(AccountPalette.Accent, t) : AccountPalette.Rgba(196, 214, 242, 0.80f * t), Math.Max(1f, 0.8f * s));

                AccountGlyph mg = i == 0 ? AccountGlyph.MotionOrbit : i == 1 ? AccountGlyph.MotionSparkle : i == 2 ? AccountGlyph.MotionSheen : AccountGlyph.MotionStatic;
                float gSide = 12f * s;
                AccountGlyphs.Draw(g, new RectangleF(ico.Left + (icoSide - gSide) * 0.5f, ico.Top + (icoSide - gSide) * 0.5f, gSide, gSide),
                    mg, active ? Color.White : AccountPalette.IconBlue, 1.9f);

                float tx = ico.Right + 8f * s;
                float tw = r.Right - tx - (active ? 22f * s : 8f * s);
                AccountPalette.DrawText(g, MotionNames[i], nameFont, Color.FromArgb(24, 43, 80),
                    new RectangleF(tx, r.Top + 3.5f * s, Math.Max(10f, tw), 16f * s), HorizontalAlignment.Left, true);
                AccountPalette.DrawText(g, MotionDescs[i], descFont, Color.FromArgb(102, 123, 155),
                    new RectangleF(tx, r.Top + 19.5f * s, Math.Max(10f, r.Right - tx - 8f * s), 14f * s), HorizontalAlignment.Left, true);

                if (active)
                {
                    float ck = 13f * s;
                    AccountGlyphs.Draw(g, new RectangleF(r.Right - ck - 7f * s, r.Top + (r.Height - ck) * 0.5f, ck, ck),
                        AccountGlyph.Check, AccountPalette.Accent, 2.5f);
                }
            }

            // Dynamic brand selector section
            float sepY = panel.Top + 189f * s;
            using (var div = new Pen(AccountPalette.Rgba(208, 222, 242, 0.65f * t), Math.Max(1f, 0.8f * s)))
                g.DrawLine(div, panel.Left + 8f * s, sepY, panel.Right - 8f * s, sepY);

            Font bHeadFont = AccountPalette.PxFont(10f, FontStyle.Regular);
            AccountPalette.DrawText(g, "动态品牌徽标", bHeadFont, headInk,
                new RectangleF(panel.Left + 12f * s, sepY + 4f * s, 96f * s, 15f * s), HorizontalAlignment.Left, false);
            AccountPalette.DrawText(g, "三版可选", bHeadFont, headInk,
                new RectangleF(panel.Right - 72f * s, sepY + 4f * s, 60f * s, 15f * s), HorizontalAlignment.Right, false);

            for (int i = 0; i < 3; i++)
            {
                RectangleF r = new RectangleF(popBrandRects[i].X, popBrandRects[i].Y + dy, popBrandRects[i].Width, popBrandRects[i].Height);
                bool active = BrandOrder[i] == brandKind;
                HitTarget target = (HitTarget)((int)HitTarget.PopoverBrand0 + i);
                float hv = HoverOf(target);

                Color bg = active ? AccountPalette.Rgba(37, 99, 235, 0.12f * t)
                    : AccountPalette.Mix(AccountPalette.Rgba(242, 246, 254, 0.76f * t), AccountPalette.Rgba(230, 240, 255, 0.94f * t), hv);
                AccountPalette.FillRound(g, r, 8f * s, bg);
                if (active)
                    AccountPalette.StrokeRound(g, r, 8f * s, AccountPalette.Rgba(37, 99, 235, 0.45f * t), Math.Max(1f, 0.9f * s));

                float thumb = 22f * s;
                BrandArt.Draw(g, new RectangleF(r.Left + (r.Width - thumb) * 0.5f, r.Top + 4f * s, thumb, thumb),
                    BrandOrder[i], brandTracePhase, animTime, hv, false, s);
                Color lblColor = active ? Color.FromArgb(29, 78, 216) : Color.FromArgb(58, 81, 120);
                AccountPalette.DrawText(g, BrandLabels[i], AccountPalette.PxFont(9.5f, active ? FontStyle.Bold : FontStyle.Regular),
                    lblColor, new RectangleF(r.Left, r.Top + 28f * s, r.Width, 14f * s), HorizontalAlignment.Center, true);
            }
        }

        // =========================================================================
        // 60 FPS ANIMATION LOOP (TRUE STOPWATCH DELTA + ZERO IDLE CPU)
        // =========================================================================

        private void StartAnimationIfNeeded()
        {
            if (preview || IsDisposed || Disposing) return;
            if (!AccountPalette.MotionEnabled || SystemInformation.HighContrast) return;
            if (frameRunning) return;
            frameRunning = true;
            lastStamp = Stopwatch.GetTimestamp();
            frameTimer.Start();
        }

        private void StopAnimation()
        {
            frameTimer.Stop();
            frameRunning = false;
        }

        private void OnFrameTick(object sender, EventArgs e)
        {
            if (IsDisposed || Disposing || !Visible) return;
            long now = Stopwatch.GetTimestamp();
            float dt = lastStamp == 0 ? 0.016f : (float)((now - lastStamp) / (double)Stopwatch.Frequency);
            lastStamp = now;
            dt = Math.Max(0.001f, Math.Min(0.05f, dt));

            // Permanent animated brand mark across ALL 4 motion presets (including static!)
            animTime += dt;
            float brandHoverTarget = hoverTarget == HitTarget.Brand ? 1f : 0f;
            brandHoverT = AccountPalette.Approach(brandHoverT, brandHoverTarget, dt, 0.22f);
            float boostTarget = hoverTarget == HitTarget.Brand ? 1.65f : 1.0f;
            brandSpeedBoost = AccountPalette.Approach(brandSpeedBoost, boostTarget, dt, 0.22f);
            brandTracePhase += dt * brandSpeedBoost / 2.4f;
            if (brandTracePhase > 1000f) brandTracePhase -= 1000f;

            // Background scene (aurora, particles, border beam) advances when not in static mode
            if (MotionActive)
            {
                scene.Motion = motionPreset;
                scene.Advance(dt);
            }

            // Smooth particle fade on input focus
            float pTarget = inputFocused ? 0.16f : 1.0f;
            particleOpacity = AccountPalette.Approach(particleOpacity, pTarget, dt, 0.30f);

            // Popover entrance/exit transition
            float popTarget = popoverOpen ? 1f : 0f;
            float prevPop = popoverT;
            popoverT = AccountPalette.Approach(popoverT, popTarget, dt, 0.16f);
            if (prevPop >= 0.02f && popoverT < 0.02f && !popoverOpen) SyncNativeInputVisibility();

            // Hover transitions for interactive targets
            StepHover(HitTarget.CtxPill, dt, 0.15f);
            StepHover(HitTarget.MotionBtn, dt, 0.14f);
            StepHover(HitTarget.CloseBtn, dt, 0.14f);
            StepHover(HitTarget.RegisterBtn, dt, 0.16f);
            StepHover(HitTarget.ResetBtn, dt, 0.16f);
            StepHover(HitTarget.VerifyBackBtn, dt, 0.16f);
            StepHover(HitTarget.LogoutBtn, dt, 0.17f);
            StepHover(HitTarget.SwitchBtn, dt, 0.16f);
            for (int i = 0; i < 4; i++) StepHover((HitTarget)((int)HitTarget.PopoverMotion0 + i), dt, 0.12f);
            for (int i = 0; i < 3; i++) StepHover((HitTarget)((int)HitTarget.PopoverBrand0 + i), dt, 0.14f);

            // Login field animations
            bool idFoc = loginVisible && idInput.Focused;
            bool pwFoc = loginVisible && pwInput.Focused;
            idLabelT = AccountPalette.Approach(idLabelT, (idFoc || idInput.TextLength > 0) ? 1f : 0f, dt, 0.18f);
            idFocusT = AccountPalette.Approach(idFocusT, (idFoc && !idHasError) ? 1f : 0f, dt, 0.17f);
            idHoverT = AccountPalette.Approach(idHoverT, (hoverTarget == HitTarget.IdField || idFoc) ? 1f : 0f, dt, 0.15f);
            idErrT = AccountPalette.Approach(idErrT, idHasError ? 1f : 0f, dt, 0.28f);

            pwLabelT = AccountPalette.Approach(pwLabelT, (pwFoc || pwInput.TextLength > 0) ? 1f : 0f, dt, 0.18f);
            pwFocusT = AccountPalette.Approach(pwFocusT, (pwFoc && !pwHasError) ? 1f : 0f, dt, 0.17f);
            pwHoverT = AccountPalette.Approach(pwHoverT, (hoverTarget == HitTarget.PwField || hoverTarget == HitTarget.EyeBtn || pwFoc) ? 1f : 0f, dt, 0.15f);
            pwErrT = AccountPalette.Approach(pwErrT, pwHasError ? 1f : 0f, dt, 0.28f);
            eyeOpenT = AccountPalette.Approach(eyeOpenT, showPassword ? 1f : 0f, dt, 0.22f);
            eyeHoverT = AccountPalette.Approach(eyeHoverT, hoverTarget == HitTarget.EyeBtn ? 1f : 0f, dt, 0.14f);

            bool movedInput = false;
            if (idShaking)
            {
                idShakeT += dt / 0.42f;
                if (idShakeT >= 1f) { idShaking = false; idShakeT = 0f; }
                movedInput = true;
            }
            if (pwShaking)
            {
                pwShakeT += dt / 0.42f;
                if (pwShakeT >= 1f) { pwShaking = false; pwShakeT = 0f; }
                movedInput = true;
            }
            if (movedInput) PositionNativeInputs();

            // Primary morph button animations
            primaryHoverT = AccountPalette.Approach(primaryHoverT, hoverTarget == HitTarget.PrimaryBtn ? 1f : 0f, dt, 0.16f);
            primaryMorphT = AccountPalette.Approach(primaryMorphT, primaryState == MorphButtonState.Normal ? 0f : 1f, dt, 0.34f);
            if (primaryState == MorphButtonState.Busy) primaryBusyMs += dt * 1000f;
            if (primaryState == MorphButtonState.Success) primaryOkT = Math.Min(1f, primaryOkT + dt / 0.36f);

            verifyPrimaryHoverT = AccountPalette.Approach(verifyPrimaryHoverT, hoverTarget == HitTarget.VerifyPrimaryBtn ? 1f : 0f, dt, 0.16f);
            verifyPrimaryMorphT = AccountPalette.Approach(verifyPrimaryMorphT, verifyPrimaryState == MorphButtonState.Normal ? 0f : 1f, dt, 0.34f);
            if (verifyPrimaryState == MorphButtonState.Busy) verifyPrimaryBusyMs += dt * 1000f;
            if (verifyPrimaryState == MorphButtonState.Success) verifyPrimaryOkT = Math.Min(1f, verifyPrimaryOkT + dt / 0.36f);

            // OTP animations
            for (int i = 0; i < 6; i++)
                if (otpPop[i] < 1f) otpPop[i] = Math.Min(1f, otpPop[i] + dt / 0.38f);
            if (otpShaking)
            {
                otpShakeT += dt / 0.42f;
                if (otpShakeT >= 1f) { otpShaking = false; otpShakeT = 0f; }
            }
            if (otpClearPending)
            {
                otpClearRemainMs -= (int)Math.Max(1f, dt * 1000f);
                if (otpClearRemainMs <= 0)
                {
                    otpClearPending = false; otpError = false;
                    for (int i = 0; i < 6; i++) { otpDigits[i] = '\0'; otpPop[i] = 1f; }
                    otpActiveIndex = 0;
                    otpFocused = true;
                }
            }
            if (otpSuccess && otpMergeT < 1f)
            {
                otpElapsedMs += dt * 1000f;
                otpMergeT = Math.Min(1f, otpElapsedMs / 600f);
            }
            else if (otpBusy)
            {
                otpElapsedMs += dt * 1000f;
            }

            Invalidate();
        }

        private void StepHover(HitTarget target, float dt, float duration)
        {
            float cur = HoverOf(target);
            float goal = hoverTarget == target ? 1f : 0f;
            float next = AccountPalette.Approach(cur, goal, dt, duration);
            hoverAmounts[target] = next;
        }

        // =========================================================================
        // HIT TESTING, MOUSE, DRAG/RESIZE & KEYBOARD NAVIGATION
        // =========================================================================

        private HitTarget HitTest(Point p)
        {
            if (popoverOpen && popoverT > 0.2f)
            {
                for (int i = 0; i < 4; i++) if (popMotionRects[i].Contains(p)) return (HitTarget)((int)HitTarget.PopoverMotion0 + i);
                for (int i = 0; i < 3; i++) if (popBrandRects[i].Contains(p)) return (HitTarget)((int)HitTarget.PopoverBrand0 + i);
                if (popoverRect.Contains(p)) return HitTarget.PopoverBg;
            }

            if (closeRect.Contains(p)) return HitTarget.CloseBtn;
            if (motionRect.Contains(p)) return HitTarget.MotionBtn;
            if (ctxPillVisible && ctxPillRect.Contains(p)) return HitTarget.CtxPill;
            if (brandRect.Contains(p)) return HitTarget.Brand;

            if (loginVisible)
            {
                if (eyeRect.Contains(p)) return HitTarget.EyeBtn;
                if (idFieldRect.Contains(p)) return HitTarget.IdField;
                if (pwFieldRect.Contains(p)) return HitTarget.PwField;
                if (primaryRect.Contains(p)) return HitTarget.PrimaryBtn;
                if (registerRect.Contains(p)) return HitTarget.RegisterBtn;
                if (resetRect.Contains(p)) return HitTarget.ResetBtn;
            }
            else if (verifyVisible)
            {
                if (otpStageRect.Contains(p)) return HitTarget.OtpArea;
                if (verifyPrimaryVisible && verifyPrimaryRect.Contains(p)) return HitTarget.VerifyPrimaryBtn;
                if (verifyBackRect.Contains(p)) return HitTarget.VerifyBackBtn;
            }
            else if (accountVisible)
            {
                if (logoutRect.Contains(p)) return HitTarget.LogoutBtn;
                if (switchRect.Contains(p)) return HitTarget.SwitchBtn;
            }
            return HitTarget.None;
        }

        private Cursor CursorFor(HitTarget target)
        {
            if (target == HitTarget.IdField || target == HitTarget.PwField || target == HitTarget.OtpArea) return Cursors.IBeam;
            if (target == HitTarget.None || target == HitTarget.PopoverBg) return Cursors.Default;
            return Cursors.Hand;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            HitTarget hit = HitTest(e.Location);
            if (hit != hoverTarget)
            {
                hoverTarget = hit;
                Cursor = CursorFor(hit);
                if (!frameRunning) Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (hoverTarget != HitTarget.None)
            {
                hoverTarget = HitTarget.None;
                Cursor = Cursors.Default;
                if (!frameRunning) Invalidate();
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            showKeyboardFocus = false;
            HitTarget hit = HitTest(e.Location);
            pressedTarget = hit;

            bool insidePopover = hit == HitTarget.PopoverBg ||
                (hit >= HitTarget.PopoverMotion0 && hit <= HitTarget.PopoverBrand2) ||
                hit == HitTarget.MotionBtn;
            if (popoverOpen && !insidePopover) ClosePopover();

            if (hit == HitTarget.IdField && loginVisible && !busy) { FocusNativeInput(idInput); }
            else if (hit == HitTarget.PwField && loginVisible && !busy) { FocusNativeInput(pwInput); }
            else if (hit == HitTarget.OtpArea && verifyVisible && !otpBusy && !otpSuccess && !busy)
            {
                otpFocused = true;
                focusSlot = FocusSlot.Otp;
                otpActiveIndex = OtpIndexAt(e.X);
                SetInputFocus(true);
            }
            else if (verifyVisible && hit != HitTarget.OtpArea)
            {
                otpFocused = false;
                RefreshInputFocus();
            }
            Invalidate();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            HitTarget hit = HitTest(e.Location);
            HitTarget pressed = pressedTarget;
            pressedTarget = HitTarget.None;
            Invalidate();
            if (pressed == HitTarget.None || pressed != hit) return;

            switch (pressed)
            {
                case HitTarget.CloseBtn:
                    ClosePopover();
                    Close();
                    break;
                case HitTarget.MotionBtn:
                    TogglePopover();
                    break;
                case HitTarget.CtxPill:
                    ContextPillClicked();
                    break;
                case HitTarget.Brand:
                    if (!busy) { ClosePopover(); ApplyBrand(BrandArt.Next(brandKind), true); }
                    break;
                case HitTarget.EyeBtn:
                    if (!busy) TogglePasswordEye();
                    break;
                case HitTarget.PrimaryBtn:
                case HitTarget.VerifyPrimaryBtn:
                case HitTarget.SwitchBtn:
                    Submit(this, EventArgs.Empty);
                    break;
                case HitTarget.RegisterBtn:
                    if (!busy) { ClosePopover(); OpenWebsite("register"); }
                    break;
                case HitTarget.ResetBtn:
                    if (!busy) { ClosePopover(); OpenWebsite("reset"); }
                    break;
                case HitTarget.VerifyBackBtn:
                case HitTarget.LogoutBtn:
                    Other(pressed == HitTarget.VerifyBackBtn);
                    break;
                case HitTarget.PopoverMotion0:
                case HitTarget.PopoverMotion1:
                case HitTarget.PopoverMotion2:
                case HitTarget.PopoverMotion3:
                    ApplyMotionPreset(MotionKeys[(int)pressed - (int)HitTarget.PopoverMotion0], true);
                    ClosePopover();
                    break;
                case HitTarget.PopoverBrand0:
                case HitTarget.PopoverBrand1:
                case HitTarget.PopoverBrand2:
                    ApplyBrand(BrandOrder[(int)pressed - (int)HitTarget.PopoverBrand0], true);
                    break;
            }
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_NCCALCSIZE = 0x0083;
            const int WM_NCHITTEST = 0x0084;
            const int WM_SETTINGCHANGE = 0x001A;
            const int WM_THEMECHANGED = 0x031A;
            const int WM_DWMCOMPOSITIONCHANGED = 0x031E;
            const int WM_DPICHANGED = 0x02E0;

            if (m.Msg == WM_NCCALCSIZE && m.WParam != IntPtr.Zero)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            if (m.Msg == WM_NCHITTEST)
            {
                base.WndProc(ref m);
                long lp = m.LParam.ToInt64();
                int sx = unchecked((short)(lp & 0xFFFF));
                int sy = unchecked((short)((lp >> 16) & 0xFFFF));
                Point p = PointToClient(new Point(sx, sy));
                int b = (int)Math.Round(6f * scaleValue);
                bool left = p.X < b, right = p.X >= ClientSize.Width - b;
                bool top = p.Y < b, bottom = p.Y >= ClientSize.Height - b;
                if (left && top) { m.Result = (IntPtr)13; return; }
                if (right && top) { m.Result = (IntPtr)14; return; }
                if (left && bottom) { m.Result = (IntPtr)16; return; }
                if (right && bottom) { m.Result = (IntPtr)17; return; }
                if (left) { m.Result = (IntPtr)10; return; }
                if (right) { m.Result = (IntPtr)11; return; }
                if (top) { m.Result = (IntPtr)12; return; }
                if (bottom) { m.Result = (IntPtr)15; return; }
                if (HitTest(p) != HitTarget.None)
                {
                    m.Result = (IntPtr)1;
                    return;
                }
                if (p.Y >= 0 && p.Y < 58f * scaleValue && p.X >= 0 && p.X < ClientSize.Width && !popoverOpen)
                {
                    m.Result = (IntPtr)2; // HTCAPTION: draggable header strip
                    return;
                }
                m.Result = (IntPtr)1;
                return;
            }
            base.WndProc(ref m);
            if (m.Msg == WM_SETTINGCHANGE || m.Msg == WM_THEMECHANGED || m.Msg == WM_DWMCOMPOSITIONCHANGED || m.Msg == WM_DPICHANGED)
                ApplyDwmGlassAttributes();
        }

        // =========================================================================
        // KEYBOARD NAVIGATION & OTP INPUT HANDLING
        // =========================================================================

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape && popoverOpen)
            {
                ClosePopover();
                return true;
            }
            if ((keyData == Keys.Tab || keyData == (Keys.Shift | Keys.Tab)) && !preview)
            {
                CycleFocus(keyData == (Keys.Shift | Keys.Tab));
                return true;
            }
            if (verifyVisible && !preview && (keyData == (Keys.Control | Keys.V) || keyData == (Keys.Shift | Keys.Insert)))
            {
                PasteOtp();
                return true;
            }
            if (keyData == Keys.Enter && !preview && !busy && !closeAfterSuccess)
            {
                if (ActivateFocusedSlot()) return true;
                if (!managing) { Submit(this, EventArgs.Empty); return true; }
            }
            if (keyData == Keys.Space && !preview && !busy && !closeAfterSuccess && !idInput.Focused && !pwInput.Focused && !otpFocused)
            {
                if (ActivateFocusedSlot()) return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void CycleFocus(bool backward)
        {
            FocusSlot[] order = loginVisible
                ? new[] { FocusSlot.Identifier, FocusSlot.Password, FocusSlot.Primary, FocusSlot.Register, FocusSlot.Reset }
                : verifyVisible
                    ? new[] { FocusSlot.Otp, FocusSlot.VerifyPrimary, FocusSlot.VerifyBack }
                    : new[] { FocusSlot.Logout, FocusSlot.Switch };
            int idx = Array.IndexOf(order, focusSlot);
            int next = idx < 0 ? 0 : (idx + (backward ? order.Length - 1 : 1)) % order.Length;
            focusSlot = order[next];
            showKeyboardFocus = true;

            if (focusSlot == FocusSlot.Identifier) { otpFocused = false; FocusNativeInput(idInput); }
            else if (focusSlot == FocusSlot.Password) { otpFocused = false; FocusNativeInput(pwInput); }
            else if (focusSlot == FocusSlot.Otp) { ActiveControl = null; otpFocused = true; SetInputFocus(true); }
            else { ActiveControl = null; otpFocused = false; RefreshInputFocus(); }
            Invalidate();
        }

        private bool ActivateFocusedSlot()
        {
            if (focusSlot == FocusSlot.Register) { OpenWebsite("register"); return true; }
            if (focusSlot == FocusSlot.Reset) { OpenWebsite("reset"); return true; }
            if (focusSlot == FocusSlot.VerifyBack) { Other(true); return true; }
            if (focusSlot == FocusSlot.Logout) { Other(false); return true; }
            if (focusSlot == FocusSlot.Switch || focusSlot == FocusSlot.Primary || focusSlot == FocusSlot.VerifyPrimary)
            {
                Submit(this, EventArgs.Empty);
                return true;
            }
            return false;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (!verifyVisible || preview || otpBusy || otpSuccess || busy) return;
            if (e.KeyCode == Keys.Back)
            {
                e.SuppressKeyPress = true;
                int i = otpActiveIndex < 0 ? 5 : otpActiveIndex;
                if (otpDigits[i] != '\0') { otpDigits[i] = '\0'; otpPop[i] = 1f; otpActiveIndex = i; }
                else if (i > 0) { otpDigits[i - 1] = '\0'; otpPop[i - 1] = 1f; otpActiveIndex = i - 1; }
                otpError = false;
                Invalidate();
            }
            else if (e.KeyCode == Keys.Left && !e.Control)
            { e.SuppressKeyPress = true; otpActiveIndex = Math.Max(0, (otpActiveIndex < 0 ? 1 : otpActiveIndex) - 1); Invalidate(); }
            else if (e.KeyCode == Keys.Right && !e.Control)
            { e.SuppressKeyPress = true; otpActiveIndex = Math.Min(5, (otpActiveIndex < 0 ? -1 : otpActiveIndex) + 1); Invalidate(); }
            else if (e.KeyCode == Keys.Delete)
            { e.SuppressKeyPress = true; int i = otpActiveIndex < 0 ? 0 : otpActiveIndex; otpDigits[i] = '\0'; otpPop[i] = 1f; Invalidate(); }
            else if (e.KeyCode == Keys.Home) { e.SuppressKeyPress = true; otpActiveIndex = 0; Invalidate(); }
            else if (e.KeyCode == Keys.End) { e.SuppressKeyPress = true; otpActiveIndex = 5; Invalidate(); }
        }

        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);
            if (!verifyVisible || preview || otpBusy || otpSuccess || busy || char.IsControl(e.KeyChar)) return;
            e.Handled = true;
            if (e.KeyChar < '0' || e.KeyChar > '9') return;
            otpFocused = true;
            FillOtpDigits(e.KeyChar.ToString(), otpActiveIndex < 0 ? 0 : otpActiveIndex);
        }

        private string OtpValue { get { return new string(otpDigits).TrimEnd('\0'); } }

        private int FirstEmptyOtp()
        {
            for (int i = 0; i < 6; i++) if (otpDigits[i] == '\0') return i;
            return -1;
        }

        private int OtpIndexAt(int x)
        {
            int best = 0; float bestDist = float.MaxValue;
            for (int i = 0; i < 6; i++)
            {
                RectangleF r = OtpBoxRect(i);
                if (x >= r.Left && x <= r.Right) return i;
                float d = Math.Abs(r.Left + r.Width * 0.5f - x);
                if (d < bestDist) { bestDist = d; best = i; }
            }
            return best;
        }

        private static string OnlyDigits(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            var sb = new StringBuilder(6);
            foreach (char c in text) if (c >= '0' && c <= '9') sb.Append(c);
            return sb.ToString();
        }

        private void ResetOtp()
        {
            for (int i = 0; i < 6; i++) { otpDigits[i] = '\0'; otpPop[i] = 1f; }
            otpActiveIndex = 0;
            otpBusy = otpError = otpSuccess = otpShaking = otpClearPending = false;
            otpShakeT = otpMergeT = otpElapsedMs = 0f;
            otpClearRemainMs = 0;
        }

        private void PasteOtp()
        {
            if (otpBusy || otpSuccess || busy) return;
            string text = null;
            try { if (Clipboard.ContainsText()) text = Clipboard.GetText(TextDataFormat.Text); } catch (Exception) { }
            FillOtpDigits(OnlyDigits(text), otpActiveIndex < 0 ? 0 : otpActiveIndex);
        }

        private void FillOtpDigits(string clean, int startIndex)
        {
            if (string.IsNullOrEmpty(clean)) return;
            int idx = clean.Length >= 6 ? 0 : Math.Max(0, startIndex);
            otpError = false;
            for (int k = 0; k < clean.Length && idx + k < 6; k++)
            {
                int slot = idx + k;
                otpDigits[slot] = clean[k];
                otpPop[slot] = AccountPalette.MotionEnabled ? 0f : 1f;
            }
            int next = FirstEmptyOtp();
            if (next < 0)
            {
                otpActiveIndex = -1;
                Invalidate();
                if (!preview && !busy && challenge != null && !managing) Submit(this, EventArgs.Empty);
                return;
            }
            otpActiveIndex = next;
            Invalidate();
        }

        // =========================================================================
        // ACCOUNT WORKFLOWS (LOGIN, SWITCH, VERIFY, LOGOUT, RECHECK)
        // =========================================================================

        private void ContextPillClicked()
        {
            if (ctxPillIsBack)
            {
                if (!preview && !busy) Render(true);
                else if (preview) previewActive = false;
                return;
            }
            if (preview || busy || closeAfterSuccess) return;
            if (AddinAccount.IsLoggedIn) { Render(true); return; }
            Notice("正在联网复核…");
            AddinAccount.Retry();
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

        private void SetBusy(bool value)
        {
            busy = value;
            idInput.Enabled = pwInput.Enabled = !value;
            if (value)
            {
                primaryState = MorphButtonState.Busy;
                verifyPrimaryState = MorphButtonState.Busy;
                otpBusy = true; otpError = false; otpActiveIndex = -1; otpElapsedMs = 0f;
                if (!AccountPalette.MotionEnabled) { primaryMorphT = 1f; verifyPrimaryMorphT = 1f; }
            }
            else
            {
                primaryState = MorphButtonState.Normal;
                verifyPrimaryState = MorphButtonState.Normal;
                otpBusy = false;
                if (!otpSuccess) { int e = FirstEmptyOtp(); otpActiveIndex = e < 0 ? 0 : e; }
                if (!AccountPalette.MotionEnabled) { primaryMorphT = 0f; verifyPrimaryMorphT = 0f; }
            }
            Invalidate();
        }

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
                        SetBusy(false);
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
                            if (isVerify)
                            {
                                otpBusy = false; otpError = false; otpSuccess = true;
                                otpMergeT = AccountPalette.MotionEnabled ? 0f : 1f;
                                otpElapsedMs = AccountPalette.MotionEnabled ? 0f : 900f;
                                verifyPrimaryVisible = false;
                                SetStatus("验证成功", 2);
                            }
                            else
                            {
                                primaryState = MorphButtonState.Success;
                                primaryOkT = AccountPalette.MotionEnabled ? 0f : 1f;
                                if (!AccountPalette.MotionEnabled) primaryMorphT = 1f;
                                SetStatus(renderedActive ? "切换成功" : "登录成功", 2);
                            }
                            AddinAccount.Poll(true);
                            closeTimer.Interval = AccountPalette.MotionEnabled ? (isVerify ? 680 : 580) : 120;
                            closeTimer.Start();
                            Invalidate();
                        }
                        else if (finished) Close();
                        else SetBusy(false);
                    }
                    catch (Exception error) { SetBusy(false); Report(error); }
                });
            }
            catch (InvalidOperationException) { }
        }

        private void Submit(object sender, EventArgs args)
        {
            if (preview || busy || closeAfterSuccess) return;
            if (managing) { idInput.Clear(); Render(false); return; }

            if (challenge == null)
            {
                string id = idInput.Text, pw = pwInput.Text;
                bool idBad = string.IsNullOrWhiteSpace(id), pwBad = string.IsNullOrWhiteSpace(pw);
                if (idBad || pwBad)
                {
                    if (idBad) TriggerFieldError(true, false);
                    if (pwBad) TriggerFieldError(false, false);
                    Notice("请输入用户名或绑定邮箱和密码。", true);
                    if (idBad) FocusNativeInput(idInput); else FocusNativeInput(pwInput);
                    return;
                }
                if (pw.Length > 256)
                {
                    TriggerFieldError(false, false);
                    Notice("密码长度不能超过 256 个字符。", true);
                    FocusNativeInput(pwInput);
                    return;
                }
            }
            else if (!Regex.IsMatch(OtpValue ?? "", @"\A[0-9]{6}\z"))
            {
                otpError = true;
                if (AccountPalette.MotionEnabled) { otpShaking = true; otpShakeT = 0f; }
                Notice("请输入邮件中的 6 位数字验证码。", true);
                otpFocused = true;
                Invalidate();
                return;
            }

            SetBusy(true);
            Notice(challenge == null ? "正在核对账号…" : "正在验证新设备…");
            string codeValue = challenge == null ? "" : OtpValue;
            var request = AddinAccount.Service.LoginAsync(state, idInput.Text, pwInput.Text,
                challenge == null ? null : challenge.Challenge, codeValue, lifetime.Token);
            pwInput.Clear();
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

        private void TriggerFieldError(bool isId, bool clearText)
        {
            if (isId)
            {
                idHasError = true;
                if (clearText) idInput.Clear();
                if (AccountPalette.MotionEnabled) { idShaking = true; idShakeT = 0f; } else idErrT = 1f;
            }
            else
            {
                pwHasError = true;
                if (clearText) pwInput.Clear();
                if (AccountPalette.MotionEnabled) { pwShaking = true; pwShakeT = 0f; } else pwErrT = 1f;
            }
            SyncInputBackColors();
            Invalidate();
        }

        private void Other(bool isVerifyBack)
        {
            if (preview || busy || closeAfterSuccess) return;
            if (isVerifyBack)
            {
                if (challenge != null) { challenge = null; Render(false); }
                return;
            }
            if (!managing) return;
            SetBusy(true);
            accountHintError = false;
            accountHintText = "正在退出登录…";
            Invalidate();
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
                otpBusy = false; otpError = true;
                otpShaking = AccountPalette.MotionEnabled; otpShakeT = 0f;
                otpClearPending = true; otpClearRemainMs = AccountPalette.MotionEnabled ? 650 : 120;
                otpActiveIndex = -1;
                Invalidate();
            }
            else
            {
                TriggerFieldError(false, true);
                FocusNativeInput(pwInput);
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            ApplyDwmGlassAttributes();
            SyncNativeInputVisibility();
            if (preview) ActiveControl = null;
            else
            {
                StartAnimationIfNeeded();
                RefreshInputFocus();
                if (IsHandleCreated)
                {
                    try
                    {
                        BeginInvoke((MethodInvoker)delegate
                        {
                            if (IsDisposed || Disposing) return;
                            if (loginVisible) FocusNativeInput(idInput);
                            else if (verifyVisible) { ActiveControl = null; otpFocused = true; SetInputFocus(true); }
                        });
                    }
                    catch (InvalidOperationException) { }
                }
            }
        }

        protected override void OnActivated(EventArgs e)
        {
            base.OnActivated(e);
            if (!preview) StartAnimationIfNeeded();
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (!preview)
            {
                StopAnimation();
                ClosePopover();
            }
        }

        // Deterministic visual states for UiPreviewProbe & high-DPI screenshot inspection.
        internal void ShowVisualDemo(string mode)
        {
            closeTimer.Stop(); closeAfterSuccess = false;
            previewOffline = false; previewActive = false;
            StopAnimation();
            popoverOpen = false; popoverT = 0f;
            hoverTarget = pressedTarget = HitTarget.None;
            hoverAmounts.Clear();
            showKeyboardFocus = false;
            inputFocused = false;
            particleOpacity = 1f;
            scene.Motion = motionPreset;
            scene.Time = 1.45f;
            animTime = 1.45f;
            brandTracePhase = 1.45f / 2.4f;
            brandHoverT = 0f; brandSpeedBoost = 1f;

            state = new AddinLocalState
            {
                Username = "张审计", Nickname = "张审计", Token = "preview-token",
                VerifiedTicks = DateTime.UtcNow.AddMinutes(-12).Ticks,
                TrustUntil = DateTime.UtcNow.AddDays(45).ToString("o", CultureInfo.InvariantCulture)
            };

            busy = false;
            idInput.Enabled = pwInput.Enabled = true;
            idInput.Text = ""; pwInput.Text = "";
            idHasError = pwHasError = idShaking = pwShaking = false;
            idLabelT = idFocusT = idHoverT = idErrT = idShakeT = 0f;
            pwLabelT = pwFocusT = pwHoverT = pwErrT = pwShakeT = eyeOpenT = eyeHoverT = 0f;
            primaryState = MorphButtonState.Normal; primaryMorphT = 0f; primaryOkT = 0f; primaryBusyMs = 0f;
            verifyPrimaryState = MorphButtonState.Normal; verifyPrimaryMorphT = 0f; verifyPrimaryOkT = 0f; verifyPrimaryBusyMs = 0f;
            verifyPrimaryVisible = true;
            ResetOtp();

            if (mode == "login" || mode == "login-error" || mode == "login-busy" || mode == "login-success")
            {
                challenge = null;
                state = new AddinLocalState();
                Render(false);
                if (mode == "login-error")
                {
                    idInput.Text = "zhangsan@example.com"; idLabelT = 1f;
                    pwInput.Text = "preview-pass"; pwLabelT = 1f; pwHasError = true; pwErrT = 1f;
                    SyncInputBackColors();
                    SetStatus("密码不正确，请检查后重试。", 1);
                }
                else if (mode == "login-busy")
                {
                    idInput.Text = "zhangsan@example.com"; idLabelT = 1f;
                    pwInput.Text = "preview-pass"; pwLabelT = 1f;
                    primaryState = MorphButtonState.Busy; primaryMorphT = 1f; primaryBusyMs = 280f;
                    SetStatus("正在核对账号…", 0);
                }
                else if (mode == "login-success")
                {
                    idInput.Text = "zhangsan@example.com"; idLabelT = 1f;
                    pwInput.Text = "preview-pass"; pwLabelT = 1f;
                    primaryState = MorphButtonState.Success; primaryMorphT = 1f; primaryOkT = 1f;
                    SetStatus("登录成功", 2);
                }
            }
            else if (mode == "switch")
            {
                challenge = null;
                previewActive = true;
                Render(false);
                SetStatus("输入新账号的登录信息完成切换", 0);
            }
            else if (mode.StartsWith("verify", StringComparison.Ordinal))
            {
                challenge = new AddinReply { DeviceRequired = true, Challenge = "preview", MaskedEmail = "zh***@qq.com", Ok = true };
                Render(false);
                verifyEmailLine2 = "zh***@qq.com";
                if (mode == "verify-error")
                {
                    SetDemoOtp("390128"); otpError = true; otpActiveIndex = -1; otpFocused = false;
                    SetStatus("验证码不正确，请重新输入。", 1);
                }
                else if (mode == "verify-busy")
                {
                    SetDemoOtp("482915"); otpBusy = true; otpElapsedMs = 180f; otpActiveIndex = -1; otpFocused = false;
                    verifyPrimaryState = MorphButtonState.Busy; verifyPrimaryMorphT = 1f; verifyPrimaryBusyMs = 280f;
                    SetStatus("正在验证新设备…", 0);
                }
                else if (mode == "verify-success")
                {
                    SetDemoOtp("482915"); otpSuccess = true; otpMergeT = 1f; otpElapsedMs = 900f; otpActiveIndex = -1; otpFocused = false;
                    verifyPrimaryVisible = false;
                    SetStatus("验证成功", 2);
                }
                else
                {
                    SetDemoOtp("482"); otpActiveIndex = 3; otpFocused = true;
                }
            }
            else if (mode == "account-online" || mode == "account-offline")
            {
                challenge = null;
                previewOffline = mode == "account-offline";
                Render(true);
            }
            else if (mode == "login-recheck")
            {
                challenge = null;
                previewActive = false;
                Render(false);
                ctxPillVisible = true; ctxPillIsBack = false; ctxPillText = "联网复核";
                SetStatus("已记住本机账号，可点击右上角「联网复核」或重新登录", 0);
            }
            else if (mode == "menu")
            {
                challenge = null;
                state = new AddinLocalState();
                Render(false);
                popoverOpen = true; popoverT = 1f;
                SyncNativeInputVisibility();
            }

            SyncInputBackColors();
            SyncNativeInputVisibility();
            LayoutContent();
            Invalidate();
        }

        private void SetDemoOtp(string digits)
        {
            ResetOtp();
            for (int i = 0; i < digits.Length && i < 6; i++) { otpDigits[i] = digits[i]; otpPop[i] = 1f; }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                StopAnimation();
                frameTimer.Dispose();
                closeTimer.Stop(); closeTimer.Dispose();
                try { if (!lifetime.IsCancellationRequested) lifetime.Cancel(); } catch (Exception) { }
                lifetime.Dispose();
                if (windowIcon != null) { windowIcon.Dispose(); windowIcon = null; }
            }
            base.Dispose(disposing);
        }
    }
}
