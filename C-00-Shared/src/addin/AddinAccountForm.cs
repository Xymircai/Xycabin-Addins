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
using System.Text;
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

        internal static bool ValidMotion(string value)
        {
            return Array.IndexOf(Motions, value) >= 0;
        }
        internal static bool ValidBrand(string value)
        {
            return Array.IndexOf(Brands, value) >= 0;
        }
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

    internal enum AccountMotionKind { OrbitBeam, AuroraParticles, PureSheen, Static }
    internal enum AccountBrandKind { Axis, Ribbon, Prism }

    // Ice-glass palette and GDI+ helpers for the FinAxis account window.
    // Field surfaces use #FEFFFF rather than pure white so Ui.BindEditors leaves them alone.
    internal static class AccountPalette
    {
        internal static readonly Color PageBg = Color.FromArgb(244, 248, 254);
        internal static readonly Color FieldBg = Color.FromArgb(254, 255, 255);
        internal static readonly Color ErrorBg = Color.FromArgb(255, 249, 250);
        internal static readonly Color SoftBg = Color.FromArgb(238, 244, 254);
        internal static readonly Color Line = Color.FromArgb(196, 212, 236);
        internal static readonly Color LineHover = Color.FromArgb(146, 178, 226);
        internal static readonly Color LineSoft = Color.FromArgb(190, 208, 236);
        internal static readonly Color Accent = Color.FromArgb(37, 99, 235);
        internal static readonly Color AccentDeep = Color.FromArgb(29, 88, 205);
        internal static readonly Color PrimaryTop = Color.FromArgb(50, 116, 242);
        internal static readonly Color PrimaryBottom = Color.FromArgb(29, 88, 205);
        internal static readonly Color PrimaryHoverTop = Color.FromArgb(63, 128, 250);
        internal static readonly Color PrimaryHoverBottom = Color.FromArgb(35, 97, 218);
        internal static readonly Color Ink = Color.FromArgb(18, 35, 71);
        internal static readonly Color Ink2 = Color.FromArgb(83, 104, 136);
        internal static readonly Color Ink3 = Color.FromArgb(125, 145, 178);
        internal static readonly Color LabelInk = Color.FromArgb(84, 106, 140);
        internal static readonly Color Mint = Color.FromArgb(15, 155, 113);
        internal static readonly Color MintDeep = Color.FromArgb(13, 137, 99);
        internal static readonly Color MintText = Color.FromArgb(14, 143, 105);
        internal static readonly Color Amber = Color.FromArgb(190, 114, 0);
        internal static readonly Color Danger = Color.FromArgb(217, 58, 85);
        internal static readonly Color DangerDeep = Color.FromArgb(207, 46, 75);
        internal static readonly Color SecondaryInk = Color.FromArgb(31, 60, 112);
        internal static readonly Color IconBlue = Color.FromArgb(47, 101, 216);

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
        // CSS px sizes converted to points at 96 DPI.
        internal static Font PxFont(float pixels, FontStyle style)
        {
            return Font(pixels * 0.75f, style);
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
        internal static Color Rgba(int r, int g, int b, float alpha)
        { return Color.FromArgb((int)Math.Round(255f * Math.Max(0f, Math.Min(1f, alpha))), r, g, b); }

        internal static float EaseOutCubic(float t)
        { t = Math.Max(0f, Math.Min(1f, t)); float u = 1f - t; return 1f - u * u * u; }
        internal static float EaseOutBack(float t)
        {
            t = Math.Max(0f, Math.Min(1f, t));
            float c1 = 1.70158f, c3 = c1 + 1f, u = t - 1f;
            return 1f + c3 * u * u * u + c1 * u * u;
        }
        internal static float SmoothStep(float t)
        { t = Math.Max(0f, Math.Min(1f, t)); return t * t * (3f - 2f * t); }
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

        internal static void FillRoundGradientV(Graphics g, RectangleF r, float radius, Color top, Color bottom)
        {
            if (r.Width <= 0 || r.Height <= 0) return;
            using (var path = RoundPath(r, radius))
            using (var grad = new LinearGradientBrush(new RectangleF(r.X, r.Y - 1f, r.Width, r.Height + 2f), top, bottom, 90f))
                g.FillPath(grad, path);
        }

        internal static void FillRoundGradient(Graphics g, RectangleF r, float radius, Color c1, Color c2, Color c3, float angle, float midPos)
        {
            if (r.Width <= 0 || r.Height <= 0) return;
            using (var path = RoundPath(r, radius))
            using (var grad = new LinearGradientBrush(r, c1, c3, angle))
            {
                grad.InterpolationColors = new ColorBlend(3)
                {
                    Colors = new[] { c1, c2, c3 },
                    Positions = new[] { 0f, midPos, 1f }
                };
                g.FillPath(grad, path);
            }
        }

        internal static void DrawInsetHighlight(Graphics g, RectangleF r, float radius, Color color, float width)
        {
            if (r.Width <= 0 || r.Height <= 0) return;
            using (var path = RoundPath(r, radius))
            using (var pen = new Pen(color, Math.Max(0.6f, width))) { pen.LineJoin = LineJoin.Round; g.DrawPath(pen, path); }
        }

        internal static float MeasureWidth(Graphics g, string text, Font font)
        {
            if (string.IsNullOrEmpty(text)) return 0f;
            return g.MeasureString(text, font, 4096, StringFormat.GenericTypographic).Width;
        }

        internal static StringFormat TextFormat(StringAlignment align, StringAlignment line, bool ellipsis)
        {
            var format = new StringFormat(StringFormat.GenericTypographic);
            format.Alignment = align;
            format.LineAlignment = line;
            format.FormatFlags |= StringFormatFlags.NoWrap;
            format.Trimming = ellipsis ? StringTrimming.EllipsisCharacter : StringTrimming.None;
            return format;
        }

        internal static void DrawText(Graphics g, string text, Font font, Color color, RectangleF rect, StringAlignment align, StringAlignment line, bool ellipsis)
        {
            if (string.IsNullOrEmpty(text) || rect.Width <= 0 || rect.Height <= 0) return;
            using (var brush = new SolidBrush(color))
            using (var format = TextFormat(align, line, ellipsis))
                g.DrawString(text, font, brush, rect, format);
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
                    g.DrawLine(pen, a, PointF.Add(a, new SizeF((b.X - a.X) * first, (b.Y - a.Y) * first)));
                float second = Math.Max(0f, Math.Min(1f, (progress - 0.42f) / 0.58f));
                if (second > 0f)
                    g.DrawLine(pen, b, PointF.Add(b, new SizeF((c.X - b.X) * second, (c.Y - b.Y) * second)));
            }
        }

        internal static GraphicsPath StarPath(float cx, float cy, float outer, float inner)
        {
            // Matches the official XyCabin 4-point star: M32 15 C34 27 36 29 46 32 ...
            float k = outer / 17f;
            var p = new GraphicsPath();
            p.AddBezier(new PointF(cx, cy - 17f * k), new PointF(cx + 2f * k, cy - 5f * k), new PointF(cx + 4f * k, cy - 3f * k), new PointF(cx + 14f * k, cy));
            p.AddBezier(new PointF(cx + 14f * k, cy), new PointF(cx + 4f * k, cy + 3f * k), new PointF(cx + 2f * k, cy + 5f * k), new PointF(cx, cy + 17f * k));
            p.AddBezier(new PointF(cx, cy + 17f * k), new PointF(cx - 2f * k, cy + 5f * k), new PointF(cx - 4f * k, cy + 3f * k), new PointF(cx - 14f * k, cy));
            p.AddBezier(new PointF(cx - 14f * k, cy), new PointF(cx - 4f * k, cy - 3f * k), new PointF(cx - 2f * k, cy - 5f * k), new PointF(cx, cy - 17f * k));
            p.CloseFigure();
            return p;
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
        internal readonly Color Aura1, Aura2, Aura3, Border, BeamA, BeamB, BeamTail, SecHoverBorder, SecHoverGlow;
        internal readonly Color Particle1, Particle2, Particle3;
        internal readonly Color BadgeLight;

        private AccountHostTheme(Color aura1, Color aura2, Color aura3, Color border,
            Color beamA, Color beamB, Color beamTail, Color particle1, Color particle2, Color particle3, Color badgeLight)
        {
            Aura1 = aura1; Aura2 = aura2; Aura3 = aura3; Border = border;
            BeamA = beamA; BeamB = beamB; BeamTail = beamTail;
            Particle1 = particle1; Particle2 = particle2; Particle3 = particle3;
            BadgeLight = badgeLight;
            SecHoverBorder = Color.FromArgb(255, particle1.R, particle1.G, particle1.B);
            SecHoverGlow = Color.FromArgb(255, particle1.R, particle1.G, particle1.B);
        }

        internal static readonly AccountHostTheme Excel = new AccountHostTheme(
            AccountPalette.Rgba(16, 174, 126, 0.23f),
            AccountPalette.Rgba(45, 192, 180, 0.18f),
            AccountPalette.Rgba(112, 184, 255, 0.14f),
            AccountPalette.Rgba(18, 146, 110, 0.24f),
            Color.FromArgb(16, 184, 134), Color.FromArgb(56, 136, 246), Color.FromArgb(52, 211, 153),
            Color.FromArgb(16, 168, 122), Color.FromArgb(42, 162, 198), Color.FromArgb(96, 152, 248),
            Color.FromArgb(16, 155, 113));

        internal static readonly AccountHostTheme Word = new AccountHostTheme(
            AccountPalette.Rgba(59, 118, 246, 0.23f),
            AccountPalette.Rgba(104, 108, 244, 0.18f),
            AccountPalette.Rgba(124, 196, 255, 0.14f),
            AccountPalette.Rgba(56, 110, 232, 0.26f),
            Color.FromArgb(62, 124, 252), Color.FromArgb(122, 110, 248), Color.FromArgb(129, 140, 248),
            Color.FromArgb(59, 118, 246), Color.FromArgb(108, 116, 242), Color.FromArgb(96, 152, 248),
            Color.FromArgb(37, 99, 235));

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

    // Vector artwork for the three official XyCabin dynamic brand marks.
    internal static class BrandArt
    {
        private sealed class Geometry
        {
            internal readonly PointF[] Points;
            internal readonly float[] Cumulative;
            internal readonly float Total;
            internal Geometry(GraphicsPath source)
            {
                using (var flat = (GraphicsPath)source.Clone())
                {
                    flat.Flatten(null, 0.25f);
                    var list = new List<PointF>();
                    foreach (PointF p in flat.PathPoints)
                    {
                        if (list.Count == 0 || Distance(list[list.Count - 1], p) > 0.01f) list.Add(p);
                    }
                    if (list.Count > 1 && Distance(list[0], list[list.Count - 1]) > 0.01f) list.Add(list[0]);
                    Points = list.ToArray();
                    Cumulative = new float[Points.Length];
                    float total = 0f;
                    for (int i = 1; i < Points.Length; i++)
                    {
                        total += Distance(Points[i - 1], Points[i]);
                        Cumulative[i] = total;
                    }
                    Total = Math.Max(0.001f, total);
                }
            }
            private static float Distance(PointF a, PointF b)
            {
                float dx = a.X - b.X, dy = a.Y - b.Y;
                return (float)Math.Sqrt(dx * dx + dy * dy);
            }
            internal PointF PointAt(float distance)
            {
                float d = distance % Total;
                if (d < 0f) d += Total;
                for (int i = 1; i < Points.Length; i++)
                {
                    if (Cumulative[i] >= d)
                    {
                        float span = Cumulative[i] - Cumulative[i - 1];
                        float t = span > 0.0001f ? (d - Cumulative[i - 1]) / span : 0f;
                        return new PointF(AccountPalette.Lerp(Points[i - 1].X, Points[i].X, t),
                            AccountPalette.Lerp(Points[i - 1].Y, Points[i].Y, t));
                    }
                }
                return Points.Length > 0 ? Points[Points.Length - 1] : PointF.Empty;
            }
        }

        private static readonly Geometry OrbitGeo, RibbonGeo, DiamondGeo;
        private static readonly object sync = new object();

        static BrandArt()
        {
            OrbitGeo = new Geometry(BuildOrbit());
            RibbonGeo = new Geometry(BuildRibbon());
            DiamondGeo = new Geometry(BuildDiamond());
        }

        private static GraphicsPath BuildStar()
        {
            var path = new GraphicsPath();
            path.AddBezier(32, 15, 34, 27, 36, 29, 46, 32);
            path.AddBezier(46, 32, 36, 35, 34, 37, 32, 49);
            path.AddBezier(32, 49, 30, 37, 28, 35, 18, 32);
            path.AddBezier(18, 32, 28, 29, 30, 27, 32, 15);
            path.CloseFigure();
            return path;
        }
        private static GraphicsPath BuildOrbit()
        {
            var path = new GraphicsPath();
            path.AddBezier(9, 46, 3, 37, 44, 8, 54, 18);
            path.AddBezier(54, 18, 64, 28, 20, 61, 9, 46);
            path.CloseFigure();
            return path;
        }
        private static GraphicsPath BuildRibbon()
        {
            var path = new GraphicsPath();
            path.AddBezier(32, 32, 26, 24, 22, 20, 17, 20);
            path.AddBezier(17, 20, 4, 20, 4, 44, 17, 44);
            path.AddBezier(17, 44, 27, 44, 37, 20, 47, 20);
            path.AddBezier(47, 20, 60, 20, 60, 44, 47, 44);
            path.AddBezier(47, 44, 42, 44, 38, 40, 32, 32);
            path.CloseFigure();
            return path;
        }
        private static GraphicsPath BuildDiamond()
        {
            var path = new GraphicsPath();
            path.AddPolygon(new[] { new PointF(32, 6), new PointF(57, 30), new PointF(32, 57), new PointF(7, 30) });
            path.CloseFigure();
            return path;
        }
        private static GraphicsPath BuildLightStrokePath()
        {
            var path = new GraphicsPath();
            path.AddBezier(25, 39, 29.667f, 34.333f, 34.333f, 29.667f, 39, 25);
            return path;
        }
        private static GraphicsPath BuildRibbonHighlight()
        {
            var path = new GraphicsPath();
            path.AddBezier(23, 41, 29, 36, 35, 28, 41, 23);
            return path;
        }
        private static GraphicsPath BuildPolygon(float[] coords)
        {
            var pts = new PointF[coords.Length / 2];
            for (int i = 0; i < pts.Length; i++) pts[i] = new PointF(coords[i * 2], coords[i * 2 + 1]);
            var path = new GraphicsPath();
            path.AddPolygon(pts);
            path.CloseFigure();
            return path;
        }

        private static Color White(float alpha)
        {
            return Color.FromArgb((int)Math.Round(255f * Math.Max(0f, Math.Min(1f, alpha))), 255, 255, 255);
        }

        private static float Pulse(float time, float period)
        {
            return 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * time / period);
        }

        private static void DrawTrace(Graphics g, Geometry geo, float progress, float width, float alpha, float dashFraction)
        {
            int samples = 22;
            float len = geo.Total * dashFraction;
            using (var path = new GraphicsPath())
            {
                for (int i = 0; i <= samples; i++)
                {
                    PointF p = geo.PointAt(progress * geo.Total + len * i / samples);
                    if (i == 0) path.StartFigure();
                    else
                    {
                        PointF prev = geo.PointAt(progress * geo.Total + len * (i - 1) / samples);
                        path.AddLine(prev, p);
                    }
                }
                using (var glow = new Pen(White(alpha * 0.28f), width * 2.5f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                    g.DrawPath(glow, path);
                using (var core = new Pen(White(alpha), width) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                    g.DrawPath(core, path);
            }
        }

        internal static void Draw(Graphics g, RectangleF dest, AccountBrandKind kind, float time, float hoverT, bool drawShadow, float dpiScale)
        {
            if (dest.Width <= 0 || dest.Height <= 0) return;
            if (SystemInformation.HighContrast)
            {
                using (var path = AccountPalette.RoundPath(dest, dest.Width * 0.25f))
                using (var b = new SolidBrush(SystemColors.Highlight))
                    g.FillPath(b, path);
                using (var star = AccountPalette.StarPath(dest.Left + dest.Width / 2f, dest.Top + dest.Height / 2f, dest.Width * 0.27f, dest.Width * 0.07f))
                using (var b = new SolidBrush(SystemColors.Window))
                    g.FillPath(b, star);
                return;
            }
            if (drawShadow)
            {
                for (int i = 3; i >= 1; i--)
                {
                    float grow = i * 1.1f * dpiScale;
                    float alpha = (i == 1 ? 0.13f : i == 2 ? 0.08f : 0.05f);
                    AccountPalette.FillRound(g,
                        new RectangleF(dest.Left - grow * 0.4f, dest.Top + dest.Height * 0.08f + grow * 0.4f, dest.Width + grow * 0.8f, dest.Height + grow * 0.8f),
                        dest.Width * 0.27f, AccountPalette.Rgba(31, 78, 198, alpha));
                }
            }
            GraphicsState state = g.Save();
            try
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TranslateTransform(dest.Left, dest.Top);
                float sx = dest.Width / 64f, sy = dest.Height / 64f;
                g.ScaleTransform(sx, sy);
                using (var clip = AccountPalette.RoundPath(new RectangleF(0, 0, 64, 64), 16f))
                {
                    g.SetClip(clip, CombineMode.Intersect);
                    using (var bg = AccountPalette.RoundPath(new RectangleF(0, 0, 64, 64), 16f))
                    using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), Color.FromArgb(88, 138, 255), Color.FromArgb(21, 31, 97), 58f))
                    {
                        grad.InterpolationColors = new ColorBlend(3)
                        {
                            Colors = new[] { Color.FromArgb(88, 138, 255), Color.FromArgb(48, 77, 199), Color.FromArgb(21, 31, 97) },
                            Positions = new[] { 0f, 0.56f, 1f }
                        };
                        g.FillPath(grad, bg);
                    }
                    using (var rim = AccountPalette.RoundPath(new RectangleF(1.5f, 1.5f, 61, 61), 14.5f))
                    using (var pen = new Pen(White(0.24f), 1.5f)) g.DrawPath(pen, rim);

                    DrawShape(g, kind, time, hoverT);
                }
            }
            finally { g.Restore(state); }
        }

        private static void DrawShape(Graphics g, AccountBrandKind kind, float time, float hoverT)
        {
            Color lightMid = White(0.42f);
            Color lightEdge = White(0.94f);
            if (kind == AccountBrandKind.Ribbon)
            {
                float axisAlpha = AccountPalette.Lerp(0.48f, 0.88f, Pulse(time, 3.2f)) * 0.6f;
                using (var pen = new Pen(White(axisAlpha), 2f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawLine(pen, 24f, 55f, 40f, 9f);
                using (var ribbon = BuildRibbon())
                {
                    using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), lightEdge, lightEdge, 28f))
                    {
                        grad.InterpolationColors = new ColorBlend(3)
                        {
                            Colors = new[] { lightEdge, lightMid, lightEdge },
                            Positions = new[] { 0f, 0.55f, 1f }
                        };
                        using (var pen = new Pen(grad, 6f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                            g.DrawPath(pen, ribbon);
                    }
                    using (var shadow = BuildLightStrokePath())
                    using (var pen = new Pen(Color.FromArgb(102, 16, 24, 50), 9f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        g.DrawPath(pen, shadow);
                    using (var highlight = BuildRibbonHighlight())
                    using (var pen = new Pen(White(0.92f), 6f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        g.DrawPath(pen, highlight);
                }
                float fade = AccountPalette.Lerp(0.68f, 1f, 0.5f + 0.5f * (float)Math.Sin(2.0 * Math.PI * time / 2.4));
                float progress = (time / 2.4f) % 1f;
                DrawTrace(g, RibbonGeo, progress, 3.0f, 0.92f * fade, 0.11f);
            }
            else if (kind == AccountBrandKind.Prism)
            {
                using (var diamond = BuildDiamond())
                {
                    using (var fill = new SolidBrush(White(0.14f))) g.FillPath(fill, diamond);
                    using (var pen = new Pen(White(0.95f), 2.5f) { LineJoin = LineJoin.Round }) g.DrawPath(pen, diamond);
                }
                using (var top = BuildPolygon(new[] { 32f, 6f, 7f, 30f, 32f, 21f, 57f, 30f }))
                using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), White(0.98f), White(0.45f), 35f))
                    g.FillPath(grad, top);
                using (var bottom = BuildPolygon(new[] { 32f, 57f, 7f, 30f, 32f, 40f, 57f, 30f }))
                using (var fill = new SolidBrush(White(0.50f))) g.FillPath(fill, bottom);

                float breathe = AccountPalette.Lerp(0.80f, 1f, Pulse(time, 3.2f));
                GraphicsState coreState = g.Save();
                try
                {
                    g.TranslateTransform(32f, 32f);
                    if (hoverT > 0.001f) g.RotateTransform(45f * hoverT);
                    g.TranslateTransform(-32f, -32f);
                    using (var inner = BuildPolygon(new[] { 32f, 13f, 49f, 31f, 32f, 49f, 15f, 31f }))
                    {
                        using (var fill = new SolidBrush(Color.FromArgb((int)(94 * breathe), 16, 24, 50))) g.FillPath(fill, inner);
                        using (var pen = new Pen(White(0.95f * breathe), 1.6f) { LineJoin = LineJoin.Round }) g.DrawPath(pen, inner);
                    }
                    using (var star = BuildStar())
                    {
                        using (var glow = new Pen(White(0.35f * breathe), 3f) { LineJoin = LineJoin.Round }) g.DrawPath(glow, star);
                        using (var fill = new SolidBrush(White(breathe))) g.FillPath(fill, star);
                    }
                }
                finally { g.Restore(coreState); }
                float fade = AccountPalette.Lerp(0.68f, 1f, 0.5f + 0.5f * (float)Math.Sin(2.0 * Math.PI * time / 2.4));
                float progress = (time / 2.4f) % 1f;
                DrawTrace(g, DiamondGeo, progress, 2.4f, 0.88f * fade, 0.11f);
            }
            else
            {
                using (var pen = new Pen(White(0.55f), 1.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawLine(pen, 32f, 6f, 32f, 58f);
                    g.DrawLine(pen, 7f, 32f, 57f, 32f);
                }
                using (var orbit = BuildOrbit())
                using (var grad = new LinearGradientBrush(new RectangleF(0, 0, 64, 64), lightEdge, lightEdge, 28f))
                {
                    grad.InterpolationColors = new ColorBlend(3)
                    {
                        Colors = new[] { lightEdge, lightMid, lightEdge },
                        Positions = new[] { 0f, 0.55f, 1f }
                    };
                    using (var pen = new Pen(grad, 3.3f) { LineJoin = LineJoin.Round }) g.DrawPath(pen, orbit);
                }
                float fade = AccountPalette.Lerp(0.68f, 1f, 0.5f + 0.5f * (float)Math.Sin(2.0 * Math.PI * time / 2.4));
                float progress = (time / 2.4f) % 1f;
                DrawTrace(g, OrbitGeo, progress, 2.6f, 0.88f * fade, 0.11f);

                float nodePulse = Pulse(time, 2.4f);
                float nodeScale = AccountPalette.Lerp(0.92f, 1.16f, nodePulse);
                using (var node = new SolidBrush(White(AccountPalette.Lerp(0.78f, 1f, nodePulse))))
                    g.FillEllipse(node, 50f - 3.5f * nodeScale, 17.2f - 3.5f * nodeScale, 7f * nodeScale, 7f * nodeScale);

                float breathe = AccountPalette.Lerp(0.80f, 1f, Pulse(time, 3.2f));
                GraphicsState coreState = g.Save();
                try
                {
                    g.TranslateTransform(32f, 32f);
                    if (hoverT > 0.001f) g.RotateTransform(24f * hoverT);
                    g.TranslateTransform(-32f, -32f);
                    using (var star = BuildStar())
                    {
                        using (var glow = new Pen(White(0.35f * breathe), 3f) { LineJoin = LineJoin.Round }) g.DrawPath(glow, star);
                        using (var fill = new SolidBrush(White(breathe))) g.FillPath(fill, star);
                    }
                }
                finally { g.Restore(coreState); }
            }
        }

        internal static string Key(AccountBrandKind kind)
        {
            return kind == AccountBrandKind.Axis ? "axis" : kind == AccountBrandKind.Prism ? "prism" : "ribbon";
        }
        internal static AccountBrandKind Parse(string key)
        {
            if (key == "axis") return AccountBrandKind.Axis;
            if (key == "prism") return AccountBrandKind.Prism;
            return AccountBrandKind.Ribbon;
        }
        internal static AccountBrandKind Next(AccountBrandKind kind)
        {
            if (kind == AccountBrandKind.Axis) return AccountBrandKind.Ribbon;
            if (kind == AccountBrandKind.Ribbon) return AccountBrandKind.Prism;
            return AccountBrandKind.Axis;
        }
        internal static string DisplayName(AccountBrandKind kind)
        {
            return kind == AccountBrandKind.Axis ? "星枢双轴" : kind == AccountBrandKind.Prism ? "棱晶轴心" : "莫比乌斯轴环";
        }
        internal static string ShortName(AccountBrandKind kind)
        {
            return kind == AccountBrandKind.Axis ? "星枢双轴" : kind == AccountBrandKind.Prism ? "棱晶轴心" : "莫比乌斯";
        }
    }

    internal enum AccountGlyph
    {
        None, UserPlus, Key, ArrowLeft, Refresh, Sparkle, Close, Check,
        MotionOrbit, MotionSparkle, MotionSheen, MotionStatic, Eye
    }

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
            if (glyph == AccountGlyph.None || dest.Width <= 0 || dest.Height <= 0) return;
            GraphicsState state = g.Save();
            try
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                float side = Math.Min(dest.Width, dest.Height);
                float scale = side / 24f;
                g.TranslateTransform(dest.Left + (dest.Width - side) / 2f, dest.Top + (dest.Height - side) / 2f);
                g.ScaleTransform(scale, scale);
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
                        case AccountGlyph.MotionSparkle:
                            using (var star = Star24()) g.FillPath(fill, star);
                            g.FillEllipse(fill, 17.1f, 3.9f, 3f, 3f);
                            break;
                        case AccountGlyph.Close:
                            g.DrawLine(pen, 3f, 3f, 21f, 21f);
                            g.DrawLine(pen, 21f, 3f, 3f, 21f);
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
                        case AccountGlyph.Eye:
                            break;
                    }
                }
            }
            finally { g.Restore(state); }
        }

        internal static void DrawEye(Graphics g, RectangleF box, float openT, Color color)
        {
            if (box.Width <= 0 || box.Height <= 0) return;
            float open = Math.Max(0f, Math.Min(1f, openT));
            float closed = 1f - open;
            GraphicsState state = g.Save();
            try
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                float side = Math.Min(box.Width, box.Height);
                float scale = side / 24f;
                g.TranslateTransform(box.Left + (box.Width - side) / 2f, box.Top + (box.Height - side) / 2f);
                g.ScaleTransform(scale, scale);
                using (var pen = new Pen(color, 1.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                {
                    if (open > 0.04f)
                    {
                        Color c = AccountPalette.Alpha(color, open);
                        using (var openPen = new Pen(c, 1.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                        using (var eye = new GraphicsPath())
                        {
                            eye.AddBezier(2.5f, 12f, 5.2f, 6.8f, 18.8f, 6.8f, 21.5f, 12f);
                            eye.AddBezier(21.5f, 12f, 18.8f, 17.2f, 5.2f, 17.2f, 2.5f, 12f);
                            eye.CloseFigure();
                            g.DrawPath(openPen, eye);
                            if (open > 0.45f)
                            {
                                using (var pupil = new SolidBrush(AccountPalette.Alpha(color, open)))
                                    g.FillEllipse(pupil, 9.2f, 9.2f, 5.6f, 5.6f);
                            }
                        }
                    }
                    if (closed > 0.03f)
                    {
                        using (var closedPen = new Pen(AccountPalette.Alpha(color, closed), 1.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                        using (var eye = new GraphicsPath())
                        {
                            eye.AddBezier(3f, 10.5f, 6.2f, 15.2f, 17.8f, 15.2f, 21f, 10.5f);
                            g.DrawPath(closedPen, eye);
                            g.DrawLine(closedPen, 7.2f, 13.6f, 5.8f, 16.6f);
                            g.DrawLine(closedPen, 12f, 14.5f, 12f, 17.8f);
                            g.DrawLine(closedPen, 16.8f, 13.6f, 18.2f, 16.6f);
                        }
                    }
                }
            }
            finally { g.Restore(state); }
        }
    }

    // Renders the single-layer frosted glass window backdrop, aurora, stardust and perimeter beam.
    internal sealed class AccountScene
    {
        private sealed class Particle
        {
            internal float X, Y, R, Vx, Vy, Phase, Speed, BaseAlpha, Tone;
            internal bool Star;
        }

        private static readonly Dictionary<string, Bitmap> BlobCache = new Dictionary<string, Bitmap>();
        private readonly AccountHostTheme theme;
        private readonly List<Particle> orbitParticles = new List<Particle>();
        private readonly List<Particle> auroraParticles = new List<Particle>();
        private bool particlesBuilt;

        internal float Time = 1.45f;
        internal string Motion = "orbit-beam";
        internal bool InputFocused;
        internal int Width = 364;
        internal int Height = 336;
        internal float Scale = 1f;

        internal AccountScene()
        {
            theme = AccountHostTheme.Current;
        }

        internal void SetGeometry(int width, int height, float scale)
        {
            Width = Math.Max(1, width);
            Height = Math.Max(1, height);
            Scale = scale <= 0.1f ? 1f : scale;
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
                p.X = 10f + SeededRand(ref seed) * 344f;
                p.Y = 10f + SeededRand(ref seed) * 316f;
                p.R = isStar ? (2.6f + SeededRand(ref seed) * 2.2f) : (1.1f + SeededRand(ref seed) * 1.9f);
                float rv = SeededRand(ref seed);
                p.Vx = (rv - 0.5f) * (isStar ? 3.5f : 5.8f);
                float rv2 = SeededRand(ref seed);
                p.Vy = -(2.2f + rv2 * (isStar ? 3.8f : 5.5f));
                p.Phase = SeededRand(ref seed) * (float)(Math.PI * 2.0);
                p.Speed = isStar ? (1.1f + SeededRand(ref seed) * 1.2f) : (0.8f + SeededRand(ref seed) * 0.9f);
                p.BaseAlpha = isStar ? (0.28f + SeededRand(ref seed) * 0.28f) : (0.16f + SeededRand(ref seed) * 0.22f);
                p.Star = isStar;
                p.Tone = SeededRand(ref seed);
                orbitParticles.Add(p);
            }
            seed = 202701;
            for (int i = 0; i < 14; i++)
            {
                var p = new Particle();
                p.X = 10f + SeededRand(ref seed) * 344f;
                p.Y = 10f + SeededRand(ref seed) * 316f;
                p.R = 1.2f + SeededRand(ref seed) * 2.1f;
                float rv = SeededRand(ref seed);
                p.Vx = (rv - 0.5f) * 4.2f;
                p.Vy = -(3.0f + SeededRand(ref seed) * 5.2f);
                p.Phase = SeededRand(ref seed) * (float)(Math.PI * 2.0);
                p.Speed = 0.7f + SeededRand(ref seed) * 0.9f;
                p.BaseAlpha = 0.16f + SeededRand(ref seed) * 0.24f;
                p.Star = false;
                p.Tone = SeededRand(ref seed);
                auroraParticles.Add(p);
            }
        }

        internal void Advance(float dt)
        {
            if (Motion == "static" || !AccountPalette.MotionEnabled) return;
            if (Motion == "orbit-beam" || Motion == "aurora-particles")
            {
                BuildParticles();
                List<Particle> list = Motion == "orbit-beam" ? orbitParticles : auroraParticles;
                for (int i = 0; i < list.Count; i++)
                {
                    Particle p = list[i];
                    p.X += (p.Vx + (float)Math.Sin(Time * 0.7 + p.Phase) * 2.2f) * dt;
                    p.Y += p.Vy * dt;
                    if (p.Y < -8f) { p.Y = 342f; p.X = 10f + ((p.X + 73f) % 344f + 344f) % 344f; }
                    if (p.X < -8f) p.X = 370f;
                    if (p.X > 370f) p.X = -6f;
                }
            }
        }

        private static Bitmap BlobBitmap(string key, Color color)
        {
            Bitmap bmp;
            lock (BlobCache)
            {
                if (BlobCache.TryGetValue(key, out bmp)) return bmp;
            }
            bmp = new Bitmap(160, 160, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                using (var path = new GraphicsPath())
                {
                    path.AddEllipse(2, 2, 156, 156);
                    using (var brush = new PathGradientBrush(path))
                    {
                        brush.CenterColor = Color.FromArgb(Math.Min(255, (int)Math.Round(color.A * 1.35f)), color.R, color.G, color.B);
                        brush.SurroundColors = new[] { Color.FromArgb(0, color.R, color.G, color.B) };
                        g.FillPath(brush, path);
                    }
                }
            }
            lock (BlobCache) { BlobCache[key] = bmp; }
            return bmp;
        }

        private static void BlobPose(float time, float duration, bool alternate, float[] tx, float[] ty, float[] sc, out float dx, out float dy, out float scale)
        {
            float u = (time / duration) % (alternate ? 2f : 1f);
            float p = alternate && u > 1f ? 2f - u : u;
            p = Math.Max(0f, Math.Min(1f, p));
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

        private void DrawBlob(Graphics g, string key, Color color, RectangleF baseRect, float dx, float dy, float scale)
        {
            float s = Scale;
            float cx = baseRect.Left + baseRect.Width / 2f + dx * s;
            float cy = baseRect.Top + baseRect.Height / 2f + dy * s;
            float w = baseRect.Width * scale;
            float h = baseRect.Height * scale;
            Bitmap bmp = BlobBitmap(key, color);
            g.InterpolationMode = InterpolationMode.HighQualityBilinear;
            g.DrawImage(bmp, new RectangleF(cx - w / 2f, cy - h / 2f, w, h));
        }

        private void DrawAurora(Graphics g)
        {
            float s = Scale;
            bool word = AccountHostTheme.Current.BadgeLight == AccountHostTheme.Word.BadgeLight;
            string prefix = word ? "w" : "e";
            float dx, dy, sc;
            BlobPose(Time, 12.5f, true, new[] { 0f, 22f, 10f }, new[] { 0f, 14f, 24f }, new[] { 1f, 1.07f, 0.96f }, out dx, out dy, out sc);
            DrawBlob(g, prefix + "0", theme.Aura1,
                new RectangleF(-68f * s, -78f * s, 230f * s, 190f * s), dx, dy, sc);
            BlobPose(Time, 14.5f, true, new[] { 0f, -24f, -12f }, new[] { 0f, -16f, -24f }, new[] { 1f, 1.08f, 0.95f }, out dx, out dy, out sc);
            DrawBlob(g, prefix + "1", theme.Aura2,
                new RectangleF(Width - 168f * s, Height - 114f * s, 240f * s, 200f * s), dx, dy, sc);
            BlobPose(Time, 10.8f, true, new[] { 0f, -18f }, new[] { 0f, 18f }, new[] { 0.96f, 1.06f }, out dx, out dy, out sc);
            DrawBlob(g, prefix + "2", theme.Aura3,
                new RectangleF(Width - 147f * s, -42f * s, 175f * s, 145f * s), dx, dy, sc);
        }

        private Color ParticleColor(Particle p)
        {
            if (p.Tone < 0.48f) return theme.Particle1;
            if (p.Tone < 0.80f) return theme.Particle2;
            return theme.Particle3;
        }

        private void DrawStar(Graphics g, PointF center, float outer, Color color, float alpha)
        {
            float inner = outer * 0.28f;
            using (var path = new GraphicsPath())
            {
                path.AddBezier(center.X, center.Y - outer, center.X + inner * 0.5f, center.Y - inner * 0.5f, center.X + inner * 0.5f, center.Y - inner * 0.5f, center.X + outer, center.Y);
                path.AddBezier(center.X + outer, center.Y, center.X + inner * 0.5f, center.Y + inner * 0.5f, center.X + inner * 0.5f, center.Y + inner * 0.5f, center.X, center.Y + outer);
                path.AddBezier(center.X, center.Y + outer, center.X - inner * 0.5f, center.Y + inner * 0.5f, center.X - inner * 0.5f, center.Y + inner * 0.5f, center.X - outer, center.Y);
                path.AddBezier(center.X - outer, center.Y, center.X - inner * 0.5f, center.Y - inner * 0.5f, center.X - inner * 0.5f, center.Y - inner * 0.5f, center.X, center.Y - outer);
                path.CloseFigure();
                using (var brush = new SolidBrush(AccountPalette.Alpha(color, Math.Min(1f, alpha)))) g.FillPath(brush, path);
            }
        }

        private void DrawParticles(Graphics g)
        {
            if (Motion != "orbit-beam" && Motion != "aurora-particles") return;
            BuildParticles();
            List<Particle> list = Motion == "orbit-beam" ? orbitParticles : auroraParticles;
            float opacity = InputFocused ? 0.16f : 1f;
            float s = Scale;
            for (int i = 0; i < list.Count; i++)
            {
                Particle p = list[i];
                float twinkle = 0.55f + 0.45f * (float)Math.Sin(Time * p.Speed * 1.9 + p.Phase);
                float alpha = p.BaseAlpha * twinkle * opacity;
                if (alpha <= 0.002f) continue;
                Color tone = ParticleColor(p);
                PointF center = new PointF(p.X * s, p.Y * s);
                float radius = p.R * s;
                if (p.Star)
                {
                    using (var halo = new SolidBrush(AccountPalette.Alpha(tone, alpha * 0.30f)))
                        g.FillEllipse(halo, center.X - radius * 2.4f, center.Y - radius * 2.4f, radius * 4.8f, radius * 4.8f);
                    DrawStar(g, center, radius * (0.85f + 0.25f * twinkle), tone, Math.Min(0.82f, alpha * 1.35f));
                }
                else
                {
                    using (var halo = new SolidBrush(AccountPalette.Alpha(tone, alpha * 0.28f)))
                        g.FillEllipse(halo, center.X - radius * 2.8f, center.Y - radius * 2.8f, radius * 5.6f, radius * 5.6f);
                    using (var core = new SolidBrush(AccountPalette.Alpha(tone, alpha)))
                        g.FillEllipse(core, center.X - radius, center.Y - radius, radius * 2f, radius * 2f);
                }
            }
        }

        private struct BorderMetrics
        {
            internal float Bx, By, Bw, Bh, Br, LTop, LSide, LArc, Perimeter;
        }

        private BorderMetrics Metrics
        {
            get
            {
                float s = Scale;
                var m = new BorderMetrics();
                m.Bx = 1.25f * s; m.By = 1.25f * s;
                m.Bw = Width - 2.5f * s; m.Bh = Height - 2.5f * s;
                m.Br = 15.2f * s;
                m.LTop = m.Bw - 2f * m.Br;
                m.LSide = m.Bh - 2f * m.Br;
                m.LArc = (float)(Math.PI / 2.0) * m.Br;
                m.Perimeter = 2f * m.LTop + 2f * m.LSide + 4f * m.LArc;
                return m;
            }
        }

        private static PointF PointOnBorder(BorderMetrics m, float distance)
        {
            float s = ((distance % m.Perimeter) + m.Perimeter) % m.Perimeter;
            if (s < m.LTop) return new PointF(m.Bx + m.Br + s, m.By);
            s -= m.LTop;
            if (s < m.LArc)
            {
                double a = -Math.PI / 2.0 + s / m.Br;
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
                double a = Math.PI / 2.0 + s / m.Br;
                return new PointF(m.Bx + m.Br + (float)Math.Cos(a) * m.Br, m.By + m.Bh - m.Br + (float)Math.Sin(a) * m.Br);
            }
            s -= m.LArc;
            if (s < m.LSide) return new PointF(m.Bx, m.By + m.Bh - m.Br - s);
            s -= m.LSide;
            double a2 = Math.PI + s / m.Br;
            return new PointF(m.Bx + m.Br + (float)Math.Cos(a2) * m.Br, m.By + m.Br + (float)Math.Sin(a2) * m.Br);
        }

        private static Color LerpColor(Color a, Color b, float t)
        {
            t = Math.Max(0f, Math.Min(1f, t));
            return Color.FromArgb((int)Math.Round(a.R + (b.R - a.R) * t), (int)Math.Round(a.G + (b.G - a.G) * t), (int)Math.Round(a.B + (b.B - a.B) * t));
        }

        private void StrokePerimeterArc(Graphics g, float headDist, float arcLen, Color tail, Color head, float coreWidth, float glowWidth, float maxAlpha, bool whiteTip)
        {
            BorderMetrics m = Metrics;
            int steps = 32;
            float stepLen = arcLen / steps;
            using (var glowPen = new Pen(Color.White, glowWidth) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            using (var corePen = new Pen(Color.White, coreWidth) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            using (var tipPen = new Pen(Color.White, Math.Max(1.1f * Scale, coreWidth * 0.62f)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                for (int i = 0; i < steps; i++)
                {
                    float u0 = i / (float)steps;
                    float u1 = (i + 1) / (float)steps;
                    float uMid = (u0 + u1) * 0.5f;
                    float env = (float)Math.Pow(Math.Sin(Math.PI * Math.Pow(uMid, 0.72)), 1.35);
                    if (env < 0.015f) continue;
                    PointF p0 = PointOnBorder(m, headDist - arcLen + i * stepLen);
                    PointF p1 = PointOnBorder(m, headDist - arcLen + (i + 1) * stepLen);
                    Color rgb = LerpColor(tail, head, uMid);
                    glowPen.Color = AccountPalette.Alpha(rgb, env * maxAlpha * 0.34f);
                    g.DrawLine(glowPen, p0, p1);
                    corePen.Color = AccountPalette.Alpha(rgb, env * maxAlpha);
                    g.DrawLine(corePen, p0, p1);
                    if (whiteTip && uMid > 0.55f)
                    {
                        float wEnv = (float)Math.Sin(((uMid - 0.55f) / 0.45f) * Math.PI);
                        tipPen.Color = Color.FromArgb((int)Math.Round(255f * Math.Max(0f, Math.Min(1f, wEnv * maxAlpha * 0.92f))), 255, 255, 255);
                        g.DrawLine(tipPen, p0, p1);
                    }
                }
            }
        }

        private void DrawBorderEffects(Graphics g)
        {
            if (Motion == "static") return;
            BorderMetrics m = Metrics;
            if (Motion == "aurora-particles")
            {
                float period = 2.85f;
                float head = ((Time / period) % 1f) * m.Perimeter;
                Color shoulder = theme.Particle1;
                Color coreColor = theme.Particle2;
                StrokePerimeterArc(g, head, m.Perimeter * 0.23f, shoulder, coreColor, 2.2f * Scale, 6.8f * Scale, 0.96f, true);
                StrokePerimeterArc(g, head + m.Perimeter * 0.5f, m.Perimeter * 0.12f, shoulder, coreColor, 1.45f * Scale, 4.6f * Scale, 0.56f, true);
            }
            else
            {
                float period = 6.2f;
                float head = ((Time / period) % 1f) * m.Perimeter;
                StrokePerimeterArc(g, head, m.Perimeter * 0.21f, theme.BeamA, theme.BeamB, 1.85f * Scale, 5.6f * Scale, 0.88f, true);
                StrokePerimeterArc(g, head + m.Perimeter * 0.5f, m.Perimeter * 0.11f, theme.BeamTail, theme.BeamB, 1.25f * Scale, 4.0f * Scale, 0.48f, false);
            }
        }

        private void DrawChrome(Graphics g)
        {
            if (SystemInformation.HighContrast) return;
            float s = Scale;
            using (var spec = new LinearGradientBrush(new RectangleF(20f * s, 0.6f * s, Math.Max(1f, Width - 40f * s), 1.6f * s), Color.Transparent, Color.Transparent, 0f))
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
                    Positions = new[] { 0f, 0.28f, 0.72f, 1f }
                };
                using (var pen = new Pen(spec, 1.5f * s)) g.DrawLine(pen, 20f * s, 0.85f * s, Width - 20f * s, 0.85f * s);
            }
            using (var path = AccountPalette.RoundPath(new RectangleF(0.5f * s, 0.5f * s, Width - 1f * s, Height - 1f * s), 15.5f * s))
            {
                using (var innerPath = AccountPalette.RoundPath(new RectangleF(1.5f * s, 1.5f * s, Width - 3f * s, Height - 3f * s), 14.5f * s))
                using (var innerPen = new Pen(AccountPalette.Rgba(255, 255, 255, 0.55f), 1f * s)) { innerPen.LineJoin = LineJoin.Round; g.DrawPath(innerPen, innerPath); }
                using (var pen = new Pen(theme.Border, 1.05f * s)) { pen.LineJoin = LineJoin.Round; g.DrawPath(pen, path); }
            }
        }

        internal void Paint(Graphics g, bool includeBorderFx, bool includeParticles)
        {
            if (Width <= 0 || Height <= 0) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            if (SystemInformation.HighContrast)
            {
                g.Clear(SystemColors.Window);
                return;
            }
            var rect = new Rectangle(0, 0, Width, Height);
            using (var baseBrush = new LinearGradientBrush(new RectangleF(0, 0, Width, Height),
                Color.FromArgb(253, 254, 255), Color.FromArgb(243, 248, 255), 68f))
            {
                baseBrush.InterpolationColors = new ColorBlend(3)
                {
                    Colors = new[] { Color.FromArgb(253, 254, 255), Color.FromArgb(248, 251, 255), Color.FromArgb(242, 247, 255) },
                    Positions = new[] { 0f, 0.52f, 1f }
                };
                g.FillRectangle(baseBrush, rect);
            }
            DrawAurora(g);
            using (var veil = new LinearGradientBrush(new RectangleF(0, 0, Width, Height), Color.FromArgb(92, 255, 255, 255), Color.FromArgb(61, 248, 252, 255), 90f))
            {
                veil.InterpolationColors = new ColorBlend(3)
                {
                    Colors = new[]
                    {
                        Color.FromArgb(92, 255, 255, 255),
                        Color.FromArgb(36, 255, 255, 255),
                        Color.FromArgb(61, 248, 252, 255)
                    },
                    Positions = new[] { 0f, 0.48f, 1f }
                };
                g.FillRectangle(veil, rect);
            }
            if (includeParticles) DrawParticles(g);
            if (includeBorderFx)
            {
                DrawBorderEffects(g);
                DrawChrome(g);
            }
        }
    }

    internal sealed class AccountBrandMark : Control
    {
        private float time = 1.45f;
        private float tracePhase;
        private float hoverT, hoverTarget;
        private float boost = 1f, boostTarget = 1f;
        private bool previewFrozen;

        internal AccountBrandMark()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            TabStop = false;
            Cursor = Cursors.Hand;
            AccessibleRole = AccessibleRole.PushButton;
            AccessibleName = "网站品牌徽标，点击切换三版动态品牌";
        }

        internal void SetPreviewPose(float previewTime, float hoverValue)
        {
            previewFrozen = true;
            time = previewTime;
            tracePhase = (previewTime / 2.4f) % 1f;
            hoverT = hoverValue;
            hoverTarget = hoverValue;
            boost = boostTarget = 1f;
            Invalidate();
        }

        internal void Advance(float dt)
        {
            if (!previewFrozen)
            {
                time += dt;
                boost += (boostTarget - boost) * Math.Min(1f, dt / 0.22f);
                tracePhase += dt * Math.Max(1f, boost) / 2.4f;
                if (tracePhase > 1000f) tracePhase -= 1000f;
                hoverT += (hoverTarget - hoverT) * Math.Min(1f, dt / 0.22f);
            }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            hoverTarget = 1f; boostTarget = 1.65f;
            Invalidate();
        }
        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            hoverTarget = 0f; boostTarget = 1f;
            Invalidate();
        }

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);
            BrandArt.Draw(g, new RectangleF(P(3), P(3), Width - P(6), Height - P(6)), owner != null ? owner.BrandKind : AccountBrandKind.Ribbon,
                time, hoverT, true, Ui.ScaleOf(this));
        }
    }

    // Rounded glass input with floating label, focus halo, eye toggle and error shake.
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
            TabStop = false;
            Cursor = Cursors.IBeam;
            Size = new Size(324, 52);

            Input = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = AccountPalette.FieldBg,
                ForeColor = AccountPalette.Ink,
                Font = AccountPalette.PxFont(13.5f, FontStyle.Regular),
                MaxLength = isPassword ? 1024 : 254,
                UseSystemPasswordChar = isPassword,
                AccessibleName = label,
                ImeMode = ImeMode.On
            };
            Input.GotFocus += delegate { UpdateLabelTarget(true); Invalidate(); };
            Input.LostFocus += delegate { UpdateLabelTarget(true); Invalidate(); };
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

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        private void ApplyInputBackColor()
        {
            Color wanted = hasError ? AccountPalette.ErrorBg : AccountPalette.FieldBg;
            if (Input.BackColor != wanted) Input.BackColor = wanted;
        }

        private void UpdateLabelTarget(bool animate)
        {
            if (!AccountPalette.MotionEnabled || !animate)
            {
                labelT = labelTarget(); focusT = focusTarget(); errLineT = hasError ? 1f : 0f; eyeT = eyeTarget;
                ApplyInputBackColor();
                Invalidate();
                return;
            }
            StartTimer();
        }

        private RectangleF FieldRect
        {
            get { return new RectangleF(0.5f, 0.5f, Math.Max(20f, Width - 1f), Math.Max(20f, Height - 1f)); }
        }
        private Rectangle EyeRect
        {
            get
            {
                int size = P(32);
                return new Rectangle(Width - P(6) - size, (Height - size) / 2, size, size);
            }
        }

        private void PositionInput()
        {
            if (Input == null) return;
            RectangleF inner = FieldRect;
            int eyeSpace = passwordMode ? P(40) : 0;
            int x = (int)Math.Round(inner.Left + P(14));
            int h = Input.PreferredHeight;
            int y = (int)Math.Round(inner.Bottom - P(4) - h);
            int w = Math.Max(P(40), (int)Math.Round(inner.Width - P(28) - eyeSpace));
            Input.SetBounds(x, Math.Max(0, y), w, h);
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
            ApplyInputBackColor();
            UpdateLabelTarget(true);
            StartTimer();
        }

        internal void ShowError(bool shake, bool clearText)
        {
            hasError = true;
            ApplyInputBackColor();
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
            ApplyInputBackColor();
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
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            int s = P(1);
            RectangleF rect = FieldRect;
            float radius = 12f * s;
            float focus = friendEase(focusT);

            // Soft focus halo painted just inside the rounded border (keeps rounded clipping intact).
            Color bg = hasError
                ? AccountPalette.ErrorBg
                : Color.FromArgb(245, 254, 255, 255);
            AccountPalette.FillRound(g, rect, radius, bg);

            if (hasError)
            {
                AccountPalette.StrokeRound(g, RectangleF.Inflate(rect, -2.2f * s, -2.2f * s), Math.Max(1f, radius - 2.2f * s), AccountPalette.Alpha(AccountPalette.Danger, 0.10f), 1.8f * s);
            }

            Color borderColor = hasError ? AccountPalette.Alpha(AccountPalette.Danger, 0.85f) :
                focus > 0.5f ? AccountPalette.Accent :
                AccountPalette.Alpha(AccountPalette.Mix(AccountPalette.Line, AccountPalette.LineHover, hoverT), 0.92f);
            float borderWidth = (focus > 0.5f && !hasError) || hasError ? 1.15f * s : 1f * s;
            AccountPalette.StrokeRound(g, rect, radius, borderColor, borderWidth);

            if (focus > 0.01f && !hasError)
            {
                RectangleF ring = RectangleF.Inflate(rect, -2.5f * s, -2.5f * s);
                AccountPalette.StrokeRound(g, ring, Math.Max(1f, radius - 2.5f * s), AccountPalette.Alpha(AccountPalette.Accent, 0.16f * focus), 1.6f * s);
            }

            if (errLineT > 0.01f)
            {
                float margin = 12f * s;
                float w = (rect.Width - 2f * margin) * AccountPalette.EaseOutCubic(errLineT);
                if (w > 2f)
                    AccountPalette.FillRound(g, new RectangleF(rect.Left + margin, rect.Bottom - 2.1f * s, w, 2f * s), 1f * s, AccountPalette.Danger);
            }

            float t = AccountPalette.EaseOutCubic(labelT);
            float fontSize = AccountPalette.Lerp(13f, 10.5f, t);
            float topOffset = AccountPalette.Lerp(15.5f, 6.2f, t);
            Color labelColor = hasError ? AccountPalette.Danger : focused ? AccountPalette.Accent : AccountPalette.Mix(AccountPalette.Ink3, AccountPalette.LabelInk, t);
            RectangleF labelBox = new RectangleF(rect.Left + 14f * s, rect.Top + (topOffset - 2f) * s, rect.Width - 28f * s - (passwordMode ? 34f * s : 0f), 20f * s);
            if (Input != null && Input.Top > 0)
            {
                float maxBottom = rect.Top + Input.Top - 1f * s;
                if (labelBox.Bottom > maxBottom)
                {
                    float height = Math.Max(12f * s, maxBottom - labelBox.Top);
                    labelBox = new RectangleF(labelBox.Left, labelBox.Top, labelBox.Width, height);
                }
            }
            using (var fmt = AccountPalette.TextFormat(StringAlignment.Near, StringAlignment.Center, true))
            using (var brush = new SolidBrush(labelColor))
            {
                fmt.FormatFlags |= StringFormatFlags.NoClip;
                Font labelFont = AccountPalette.PxFont(fontSize, FontStyle.Regular);
                float lineHeight = labelFont.GetHeight(g);
                float drawTop = labelBox.Top + (labelBox.Height - lineHeight) / 2f;
                g.DrawString(labelText, labelFont, brush,
                    new RectangleF(labelBox.Left, drawTop, labelBox.Width, lineHeight + 2f), fmt);
            }

            if (passwordMode)
            {
                Rectangle er = EyeRect;
                RectangleF box = new RectangleF(er.Left, er.Top, er.Width, er.Height);
                if (eyeHover && Enabled)
                    AccountPalette.FillRound(g, box, 8f * s, AccountPalette.Rgba(226, 236, 252, 0.72f));
                float es = 18f * s;
                Color eyeColor = eyeHover && Enabled ? AccountPalette.Ink : AccountPalette.Ink3;
                AccountGlyphs.DrawEye(g, new RectangleF(er.Left + (er.Width - es) / 2f, er.Top + (er.Height - es) / 2f, es, es), eyeT, eyeColor);
            }
        }

        private static float friendEase(float t) { return AccountPalette.EaseOutCubic(t); }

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
            Size = new Size(324, 52);
            AccessibleName = "6 位邮箱验证码";
            Cursor = Cursors.IBeam;
            for (int i = 0; i < 6; i++) { digits[i] = '\0'; pop[i] = 1f; }
            timer.Tick += OnTick;
        }

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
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
            hasFocus = false;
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
            float gap = 8f * s;
            float bw = (Width - 5f * gap) / 6f;
            float bh = Math.Min(50f * s, Math.Max(20f, Height - 2f * s));
            float total = 6f * bw + 5f * gap;
            float startX = (Width - total) / 2f;
            return new RectangleF(startX + i * (bw + gap), (Height - bh) / 2f, bw, bh);
        }

        private int BoxIndexAt(int x)
        {
            int best = 0;
            float dist = float.MaxValue;
            for (int i = 0; i < 6; i++)
            {
                RectangleF r = BoxRect(i);
                if (r.Contains(x, r.Top + r.Height / 2f)) return i;
                float d = Math.Abs(r.Left + r.Width / 2f - x);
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

        private float PulseTime()
        {
            var owner = OwnerForm;
            if (owner == null || !owner.MotionActive) return 1.2f;
            return owner.FxTime % 2.4f;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            float s = ScaleNow();
            float shakeX = shakeActive ? AccountPalette.ShakeOffset(shakeT, 8f) : 0f;
            float centerX = Width / 2f, centerY = Height / 2f;
            float pulse = 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * PulseTime() / 2.4f);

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
                    drawRect.Y -= 4f * s * (float)Math.Pow(Math.Max(0f, Math.Sin(phase)), 1.6);
                }
                drawRect.X += shakeX;

                bool active = i == activeIndex && !successState && !busy && !errorState;
                bool pulseCell = active && digits[i] == '\0' && !errorState;
                if (pulseCell)
                    AccountPalette.FillRound(g, RectangleF.Inflate(drawRect, 4f * s, 4f * s), 16f * s, AccountPalette.Alpha(AccountPalette.Accent, 0.10f + 0.07f * pulse));
                if (active && hasFocus)
                    AccountPalette.FillRound(g, RectangleF.Inflate(drawRect, 4f * s, 4f * s), 16f * s, AccountPalette.Alpha(AccountPalette.Accent, 0.12f));
                if (errorState && alpha > 0.05f)
                    AccountPalette.FillRound(g, RectangleF.Inflate(drawRect, 3f * s, 3f * s), 15f * s, AccountPalette.Alpha(AccountPalette.Danger, 0.10f));

                Color fill = localMerge > 0.05f ? AccountPalette.Mix(AccountPalette.FieldBg, AccountPalette.Mint, localMerge) :
                    errorState ? AccountPalette.ErrorBg : Color.FromArgb(245, 254, 255, 255);
                if (alpha > 0.02f)
                    AccountPalette.FillRound(g, drawRect, 12f * s, fill);

                if (alpha > 0.05f)
                {
                    Color border = localMerge > 0.1f ? AccountPalette.Alpha(AccountPalette.Mint, alpha) :
                        errorState ? AccountPalette.Danger :
                        active ? AccountPalette.Accent :
                        digits[i] != '\0' ? AccountPalette.Alpha(Color.FromArgb(132, 168, 228), 0.95f) : AccountPalette.Alpha(AccountPalette.Line, 0.92f);
                    if (pulseCell) border = AccountPalette.Alpha(Color.FromArgb(59, 118, 246), 0.65f);
                    AccountPalette.StrokeRound(g, drawRect, 12f * s, border, active || errorState ? 1.55f * s : 1f * s);
                    if (active && hasFocus)
                        AccountPalette.StrokeRound(g, RectangleF.Inflate(drawRect, -2.2f * s, -2.2f * s), 10f * s, AccountPalette.Alpha(AccountPalette.Accent, 0.18f), 1.6f * s);
                }

                if (digits[i] != '\0' && localMerge < 0.25f)
                {
                    float p = AccountPalette.EaseOutBack(pop[i]);
                    float scale = AccountPalette.Lerp(0.45f, 1f, p);
                    float size = 19f * scale;
                    if (size > 2f)
                    {
                        using (var brush = new SolidBrush(errorState ? AccountPalette.Danger : AccountPalette.Ink))
                        using (var fmt = AccountPalette.TextFormat(StringAlignment.Center, StringAlignment.Center, false))
                            g.DrawString(digits[i].ToString(), AccountPalette.PxFont(size, FontStyle.Bold), brush,
                                new RectangleF(drawRect.Left - drawRect.Width * 0.25f, drawRect.Top - 1f * s, drawRect.Width * 1.5f, drawRect.Height + 2f * s), fmt);
                    }
                }
                else if (active && digits[i] == '\0' && (!AccountPalette.MotionEnabled || (Environment.TickCount / 530) % 2 == 0))
                {
                    AccountPalette.FillRound(g, new RectangleF(drawRect.Left + drawRect.Width / 2f - 8f * s, drawRect.Bottom - 13f * s, 16f * s, 2.4f * s), 1.2f * s, AccountPalette.Accent);
                }
            }

            if (successState && (!AccountPalette.MotionEnabled || mergeElapsed >= 120f))
            {
                float t = AccountPalette.MotionEnabled ? Math.Max(0f, Math.Min(1f, (mergeElapsed - 120f) / 360f)) : 1f;
                float scale = AccountPalette.Lerp(0.2f, 1f, AccountPalette.EaseOutBack(t));
                float d = 48f * s * scale;
                if (d > 1f)
                {
                    RectangleF orb = new RectangleF(centerX - d / 2f + shakeX, centerY - d / 2f, d, d);
                    using (var path = AccountPalette.RoundPath(orb, d / 2f))
                    using (var grad = new LinearGradientBrush(orb, Color.FromArgb(22, 171, 125), Color.FromArgb(13, 137, 99), LinearGradientMode.Vertical))
                    {
                        AccountPalette.FillRound(g, new RectangleF(orb.X, orb.Y + 3f * s, orb.Width, orb.Height), d / 2f, AccountPalette.Rgba(16, 155, 113, 0.26f));
                        g.FillPath(grad, path);
                    }
                    float ckT = AccountPalette.MotionEnabled ? Math.Max(0f, Math.Min(1f, (mergeElapsed - 300f) / 300f)) : 1f;
                    AccountPalette.DrawCheck(g, new RectangleF(centerX - d * 0.28f + shakeX, centerY - d * 0.30f, d * 0.58f, d * 0.58f), Color.White, 3f * s, ckT);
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
            Size = new Size(324, 44);
            Cursor = Cursors.Hand;
            AccessibleRole = AccessibleRole.PushButton;
            timer.Tick += OnTick;
        }

        public override string Text
        {
            get { return caption; }
            set { caption = value ?? ""; AccessibleName = caption; Invalidate(); }
        }

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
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
        protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (state == MorphButtonState.Normal && e.Button == MouseButtons.Left) { pressed = true; Focus(); Invalidate(); } }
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
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            int s = P(1);
            RectangleF full = new RectangleF(0.5f, 0.5f, Math.Max(20f, Width - 1f), Math.Max(20f, Height - 1f));
            float h = full.Height;
            float w = AccountPalette.Lerp(full.Width, h, morphT);
            float radius = Math.Min(AccountPalette.Lerp(12f * s, h / 2f, morphT), Math.Min(w, h) / 2f);
            float cx = full.Left + full.Width / 2f;
            RectangleF rect = new RectangleF(cx - w / 2f, full.Y, w, h);

            if (state == MorphButtonState.Normal && Enabled)
            {
                if (pressed) rect = RectangleF.Inflate(rect, -rect.Width * 0.012f, -rect.Height * 0.03f);
                else if (hovered && morphT < 0.05f) rect.Y -= P(0.6f);
            }

            Color top = state == MorphButtonState.Success ? Color.FromArgb(22, 171, 125) : AccountPalette.PrimaryTop;
            Color bottom = state == MorphButtonState.Success ? AccountPalette.MintDeep : AccountPalette.PrimaryBottom;
            if (hovered && state == MorphButtonState.Normal && Enabled && !pressed)
            { top = AccountPalette.PrimaryHoverTop; bottom = AccountPalette.PrimaryHoverBottom; }
            if (!Enabled) { top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.45f); bottom = AccountPalette.Mix(bottom, AccountPalette.PageBg, 0.45f); }

            using (var path = AccountPalette.RoundPath(rect, radius))
            {
                if (state == MorphButtonState.Normal && Enabled)
                    AccountPalette.FillRound(g, new RectangleF(rect.X, rect.Y + 3f * s, rect.Width, rect.Height), radius, AccountPalette.Rgba(29, 88, 205, 0.10f));
                using (var grad = new LinearGradientBrush(new RectangleF(rect.X, rect.Y - 1f, rect.Width, rect.Height + 2f), top, bottom, 90f))
                    g.FillPath(grad, path);

                if (morphT < 0.98f && owner != null && owner.MotionActive && state == MorphButtonState.Normal && Enabled)
                {
                    float period = owner.MotionPreset == "aurora-particles" ? 3.9f : 5.2f;
                    float u = (owner.AnimTime % period) / period;
                    if (u > 0.66f)
                    {
                        float q = (u - 0.66f) / 0.34f;
                        float left = AccountPalette.Lerp(-0.65f * w, 1.28f * w, q);
                        float alpha = q < 0.18f ? q / 0.18f : (q > 0.88f ? (1f - q) / 0.12f : 1f);
                        float bandW = w * 0.44f;
                        float bandH = h * 1.2f;
                        float skew = (float)Math.Tan(18.0 * Math.PI / 180.0) * bandH;
                        using (var band = new GraphicsPath())
                        {
                            band.AddPolygon(new[]
                            {
                                new PointF(left, full.Y - 0.1f * h),
                                new PointF(left + bandW, full.Y - 0.1f * h),
                                new PointF(left + bandW - skew, full.Y - 0.1f * h + bandH),
                                new PointF(left - skew, full.Y - 0.1f * h + bandH)
                            });
                            band.CloseFigure();
                            GraphicsState cs = g.Save();
                            try
                            {
                                g.SetClip(path, CombineMode.Intersect);
                                using (var sheen = new LinearGradientBrush(new RectangleF(left - bandW * 0.5f, full.Y, bandW * 2f, h), Color.Transparent, Color.Transparent, 0f))
                                {
                                    sheen.InterpolationColors = new ColorBlend(5)
                                    {
                                        Colors = new[]
                                        {
                                            Color.FromArgb(0, 255, 255, 255),
                                            Color.FromArgb((int)(20 * alpha), 255, 255, 255),
                                            Color.FromArgb((int)(82 * alpha), 255, 255, 255),
                                            Color.FromArgb((int)(20 * alpha), 255, 255, 255),
                                            Color.FromArgb(0, 255, 255, 255)
                                        },
                                        Positions = new[] { 0f, 0.32f, 0.5f, 0.68f, 1f }
                                    };
                                    g.FillPath(sheen, band);
                                }
                            }
                            finally { g.Restore(cs); }
                        }
                    }
                }

                using (var rim = new Pen(AccountPalette.Rgba(255, 255, 255, 0.32f), 1f * s))
                {
                    g.DrawLine(rim, rect.Left + radius * 0.7f, rect.Top + 1.2f * s, rect.Right - radius * 0.7f, rect.Top + 1.2f * s);
                }
            }

            if (morphT < 0.98f)
            {
                using (var brush = new SolidBrush(AccountPalette.Alpha(Color.White, (1f - morphT) * (Enabled ? 1f : 0.8f))))
                using (var fmt = AccountPalette.TextFormat(StringAlignment.Center, StringAlignment.Center, false))
                    g.DrawString(caption, AccountPalette.PxFont(14f, FontStyle.Bold), brush, new RectangleF(rect.Left, rect.Top - 0.5f * s, rect.Width, rect.Height), fmt);
            }

            if (morphT > 0.35f)
            {
                float alpha = Math.Min(1f, (morphT - 0.35f) / 0.65f);
                if (state == MorphButtonState.Busy || (state == MorphButtonState.Success && morphT < 1f))
                {
                    float r = h * 0.225f;
                    using (var pen = new Pen(AccountPalette.Alpha(Color.White, alpha), 2.5f * s) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    {
                        float start = (elapsedMs * 360f / 720f) % 360f;
                        g.DrawArc(pen, cx - r, rect.Top + rect.Height / 2f - r, r * 2f, r * 2f, start, 270f);
                    }
                }
                if (state == MorphButtonState.Success && okT > 0f)
                {
                    float boxSide = h * 0.56f;
                    AccountPalette.DrawCheck(g, new RectangleF(cx - boxSide * 0.55f, rect.Top + (h - boxSide) / 2f, boxSide * 1.1f, boxSide), Color.White, 3f * s, okT);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { timer.Stop(); timer.Dispose(); }
            base.Dispose(disposing);
        }
    }

    // Current-account frosted block, avatar badge, display name and online/offline status capsule.
    internal sealed class AccountProfileCard : Control
    {
        private string displayName = "", statusText = "已登录";
        private bool offline;

        internal AccountProfileCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            Size = new Size(324, 60);
        }

        internal void SetProfile(string name, bool isOffline)
        {
            displayName = string.IsNullOrWhiteSpace(name) ? "当前账号" : name;
            offline = isOffline;
            statusText = isOffline ? "离线使用中" : "在线 · 已验证";
            Invalidate();
        }

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            int s = P(1);
            RectangleF card = new RectangleF(0.5f, 0.5f, Math.Max(20f, Width - 1f), Math.Max(20f, Height - 1f));
            using (var path = AccountPalette.RoundPath(card, 13f * s))
            using (var grad = new LinearGradientBrush(new RectangleF(card.X, card.Y - 1f, card.Width, card.Height + 2f),
                AccountPalette.Rgba(241, 246, 255, 0.74f), AccountPalette.Rgba(236, 243, 253, 0.56f), 90f))
                g.FillPath(grad, path);
            AccountPalette.StrokeRound(g, card, 13f * s, AccountPalette.Rgba(202, 218, 242, 0.70f), 1f * s);
            AccountPalette.DrawInsetHighlight(g, RectangleF.Inflate(card, -0.5f * s, -0.5f * s), 12.5f * s, AccountPalette.Rgba(255, 255, 255, 0.90f), 1f * s);

            float side = 42f * s;
            float ax = card.Left + 13f * s, ay = card.Top + (card.Height - side) / 2f;
            float fx = owner != null ? owner.FxTime : 0f;
            bool motion = owner != null && owner.MotionActive;
            float ringPulse = motion ? 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * fx / 3.6f) : 0.35f;
            using (var ring = AccountPalette.RoundPath(new RectangleF(ax - 2f * s, ay - 2f * s, side + 4f * s, side + 4f * s), side / 2f + 2f * s))
            using (var pen = new Pen(AccountPalette.Alpha(Color.FromArgb(59, 130, 246), 0.26f + 0.34f * ringPulse), 1.5f * s))
                g.DrawPath(pen, ring);

            RectangleF ringRect = new RectangleF(ax, ay, side, side);
            using (var ringPath = AccountPalette.RoundPath(ringRect, side / 2f))
            using (var ringFill = new SolidBrush(AccountPalette.Rgba(255, 255, 255, 0.88f))) g.FillPath(ringFill, ringPath);
            float core = side - 6f * s;
            RectangleF av = new RectangleF(ax + 3f * s, ay + 3f * s, core, core);
            using (var avPath = AccountPalette.RoundPath(av, core / 2f))
            using (var grad = new LinearGradientBrush(av, Color.FromArgb(94, 155, 255), Color.FromArgb(37, 99, 235), 45f))
                g.FillPath(grad, avPath);
            string initial = string.IsNullOrEmpty(displayName) ? "F" : displayName.Substring(0, 1).ToUpperInvariant();
            using (var wb = new SolidBrush(Color.White))
            using (var fmt = AccountPalette.TextFormat(StringAlignment.Center, StringAlignment.Center, false))
                g.DrawString(initial, AccountPalette.PxFont(15f, FontStyle.Bold), wb, new RectangleF(av.Left, av.Top - 0.5f * s, av.Width, av.Height + 1f * s), fmt);

            float tx = ax + side + 12f * s;
            float tw = Math.Max(20f, card.Right - tx - 12f * s);
            float blockH = 17f * s + 3f * s + 21f * s;
            float blockTop = card.Top + (card.Height - blockH) / 2f;
            AccountPalette.DrawText(g, displayName, AccountPalette.PxFont(14f, FontStyle.Bold), AccountPalette.Ink,
                new RectangleF(tx, blockTop - 1f * s, tw, 19f * s), StringAlignment.Near, StringAlignment.Center, true);

            Color tone = offline ? AccountPalette.Amber : AccountPalette.MintText;
            Color pillBg = offline ? AccountPalette.Rgba(255, 243, 222, 0.95f) : AccountPalette.Rgba(226, 248, 240, 0.94f);
            Color pillBorder = offline ? AccountPalette.Rgba(200, 120, 0, 0.20f) : AccountPalette.Rgba(16, 155, 113, 0.18f);
            Font pillFont = AccountPalette.PxFont(11f, FontStyle.Bold);
            float textWidth = AccountPalette.MeasureWidth(g, statusText, pillFont);
            float pillW = 9f * s + 6f * s + 5f * s + textWidth + 9f * s;
            float pillH = 21f * s;
            RectangleF pill = new RectangleF(tx, blockTop + 20f * s, pillW, pillH);
            AccountPalette.FillRound(g, pill, pillH / 2f, pillBg);
            AccountPalette.StrokeRound(g, pill, pillH / 2f, pillBorder, 1f * s);
            float dotX = pill.Left + 9f * s + 3f * s, dotY = pill.Top + pillH / 2f;
            if (!offline)
            {
                float ripple = motion ? (fx % 2.4f) / 2.4f : 0.25f;
                float rippleScale = 0.5f + 1.65f * ripple;
                float rAlpha = Math.Max(0f, 0.48f * (1f - ripple));
                using (var rb = new SolidBrush(AccountPalette.Alpha(tone, rAlpha)))
                    g.FillEllipse(rb, dotX - 3f * s * rippleScale, dotY - 3f * s * rippleScale, 6f * s * rippleScale, 6f * s * rippleScale);
            }
            else
            {
                float breathe = motion ? 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * fx / 3.2f) : 0.25f;
                float scale = AccountPalette.Lerp(0.85f, 1.55f, breathe);
                using (var rb = new SolidBrush(AccountPalette.Alpha(tone, AccountPalette.Lerp(0.10f, 0.34f, breathe))))
                    g.FillEllipse(rb, dotX - 3f * s * scale, dotY - 3f * s * scale, 6f * s * scale, 6f * s * scale);
            }
            using (var dot = new SolidBrush(tone))
                g.FillEllipse(dot, dotX - 3f * s, dotY - 3f * s, 6f * s, 6f * s);
            AccountPalette.DrawText(g, statusText, pillFont, tone,
                new RectangleF(pill.Left + 20f * s, pill.Top - 0.5f * s, pillW - 22f * s, pillH + 1f * s), StringAlignment.Near, StringAlignment.Center, false);
        }
    }

    // Four-row key/value frosted detail block with soft dividers.
    internal sealed class AccountInfoCard : Control
    {
        private readonly string[] keys = { "本机", "最近校验", "信任到期", "离线可用至" };
        private readonly string[] values = { "—", "—", "—", "—" };

        internal AccountInfoCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = AccountPalette.PageBg;
            for (int i = 0; i < 4; i++) values[i] = "—";
            Size = new Size(324, 108);
        }

        internal void SetValues(string machine, string checkedAt, string trustUntil, string offlineUntil)
        {
            values[0] = machine; values[1] = checkedAt; values[2] = trustUntil; values[3] = offlineUntil;
            Invalidate();
        }

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            int s = P(1);
            RectangleF card = new RectangleF(0.5f, 0.5f, Math.Max(20f, Width - 1f), Math.Max(20f, Height - 1f));
            using (var path = AccountPalette.RoundPath(card, 13f * s))
            using (var grad = new LinearGradientBrush(new RectangleF(card.X, card.Y - 1f, card.Width, card.Height + 2f),
                AccountPalette.Rgba(241, 246, 255, 0.74f), AccountPalette.Rgba(236, 243, 253, 0.56f), 90f))
                g.FillPath(grad, path);
            AccountPalette.StrokeRound(g, card, 13f * s, AccountPalette.Rgba(202, 218, 242, 0.70f), 1f * s);
            AccountPalette.DrawInsetHighlight(g, RectangleF.Inflate(card, -0.5f * s, -0.5f * s), 12.5f * s, AccountPalette.Rgba(255, 255, 255, 0.90f), 1f * s);

            float padX = 13f * s, padY = 3f * s;
            float innerH = card.Height - 2f * padY;
            float rowH = innerH / 4f;
            Font rowFont = AccountPalette.PxFont(12f, FontStyle.Regular);
            for (int i = 0; i < 4; i++)
            {
                float ry = card.Top + padY + i * rowH;
                if (i > 0)
                {
                    using (var pen = new Pen(AccountPalette.Rgba(196, 212, 236, 0.45f), 1f * s))
                        g.DrawLine(pen, card.Left + padX, ry, card.Right - padX, ry);
                }
                AccountPalette.DrawText(g, keys[i], rowFont, Color.FromArgb(91, 112, 145),
                    new RectangleF(card.Left + padX, ry, 86f * s, rowH), StringAlignment.Near, StringAlignment.Center, false);
                AccountPalette.DrawText(g, values[i], rowFont, AccountPalette.Ink,
                    new RectangleF(card.Left + padX + 86f * s, ry, Math.Max(20f, card.Width - 2f * padX - 86f * s), rowH), StringAlignment.Far, StringAlignment.Center, true);
            }
        }
    }

    internal enum AccountActionStyle { Glass, Primary, Danger }
    internal enum AccountActionIcon { None, UserPlus, Key, ArrowLeft }

    // Frosted glass secondary / primary / danger action button.
    internal sealed class AccountActionButton : Control
    {
        private readonly AccountActionStyle style;
        private readonly AccountActionIcon icon;
        private string caption = "";
        private bool hover, pressed;
        private float hoverT;
        private readonly System.Windows.Forms.Timer animTimer = new System.Windows.Forms.Timer { Interval = 20 };

        internal AccountActionButton(AccountActionStyle style, AccountActionIcon icon)
        {
            this.style = style; this.icon = icon;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = AccountPalette.PageBg;
            TabStop = true;
            Cursor = Cursors.Hand;
            AccessibleRole = AccessibleRole.PushButton;
            animTimer.Tick += delegate
            {
                float target = hover && Enabled ? 1f : 0f;
                if (Math.Abs(target - hoverT) < 0.03f) { hoverT = target; animTimer.Stop(); }
                else hoverT += (target - hoverT) * 0.32f;
                Invalidate();
            };
        }

        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        public override string Text
        {
            get { return caption; }
            set { caption = value ?? ""; AccessibleName = caption; Invalidate(); }
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); hover = true; animTimer.Start(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); hover = false; pressed = false; animTimer.Start(); }
        protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (Enabled && e.Button == MouseButtons.Left) { pressed = true; Focus(); Invalidate(); } }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            bool fire = pressed && Enabled && ClientRectangle.Contains(e.Location);
            pressed = false; Invalidate();
            if (fire) OnClick(e);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (Enabled && (e.KeyCode == Keys.Space || e.KeyCode == Keys.Enter)) { e.SuppressKeyPress = true; OnClick(e); }
        }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            int s = P(1);
            RectangleF rect = new RectangleF(0.5f, 0.5f, Math.Max(20f, Width - 1f), Math.Max(20f, Height - 1f));
            if (pressed) rect = RectangleF.Inflate(rect, -rect.Width * 0.006f, -rect.Height * 0.02f);
            float radius = 11f * s;
            Color hostHoverBorder = owner != null ? owner.HostTheme.SecHoverBorder : AccountPalette.Accent;
            Color hostHoverGlow = owner != null ? owner.HostTheme.SecHoverGlow : AccountPalette.Accent;
            float hv = AccountPalette.EaseOutCubic(hoverT);

            if (style == AccountActionStyle.Primary)
            {
                Color top = Color.FromArgb(50, 116, 242), bottom = Color.FromArgb(29, 88, 205);
                if (hv > 0f)
                {
                    top = AccountPalette.Mix(top, AccountPalette.PrimaryHoverTop, hv);
                    bottom = AccountPalette.Mix(bottom, AccountPalette.PrimaryHoverBottom, hv);
                }
                if (!Enabled) { top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.45f); bottom = AccountPalette.Mix(bottom, AccountPalette.PageBg, 0.45f); }
                AccountPalette.FillRound(g, new RectangleF(rect.X, rect.Y + 2f * s, rect.Width, rect.Height), radius, AccountPalette.Rgba(29, 88, 205, 0.10f));
                AccountPalette.FillRoundGradientV(g, rect, radius, top, bottom);
                using (var rim = new Pen(AccountPalette.Rgba(255, 255, 255, 0.34f), 1f * s))
                    g.DrawLine(rim, rect.Left + radius * 0.6f, rect.Top + 1.2f * s, rect.Right - radius * 0.6f, rect.Top + 1.2f * s);
            }
            else
            {
                Color top = AccountPalette.Rgba(255, 255, 255, 0.88f);
                Color bottom = AccountPalette.Rgba(241, 246, 255, 0.70f);
                Color border = AccountPalette.Rgba(190, 208, 236, 0.80f);
                if (style == AccountActionStyle.Danger && hv > 0.02f)
                {
                    top = AccountPalette.Mix(top, AccountPalette.Rgba(255, 243, 245, 0.96f), hv);
                    bottom = AccountPalette.Mix(bottom, AccountPalette.Rgba(253, 234, 238, 0.88f), hv);
                    border = AccountPalette.Mix(border, AccountPalette.Rgba(226, 118, 138, 0.75f), hv);
                }
                else if (hv > 0.02f)
                {
                    top = AccountPalette.Mix(top, AccountPalette.Rgba(255, 255, 255, 0.98f), hv);
                    bottom = AccountPalette.Mix(bottom, AccountPalette.Rgba(246, 250, 255, 0.90f), hv);
                    border = AccountPalette.Mix(border, AccountPalette.Alpha(hostHoverBorder, 0.42f), hv);
                }
                if (!Enabled) { top = AccountPalette.Mix(top, AccountPalette.PageBg, 0.40f); bottom = AccountPalette.Mix(bottom, AccountPalette.PageBg, 0.40f); border = AccountPalette.Mix(border, AccountPalette.PageBg, 0.40f); }
                if (hv > 0.02f)
                    AccountPalette.FillRound(g, new RectangleF(rect.X, rect.Y + 3f * s, rect.Width, rect.Height * 0.7f), radius, AccountPalette.Alpha(hostHoverGlow, 0.11f * hv));
                using (var path = AccountPalette.RoundPath(rect, radius))
                using (var grad = new LinearGradientBrush(new RectangleF(rect.X, rect.Y - 1f, rect.Width, rect.Height + 2f), top, bottom, 90f))
                    g.FillPath(grad, path);
                AccountPalette.StrokeRound(g, rect, radius, border, 1f * s);
                AccountPalette.DrawInsetHighlight(g, RectangleF.Inflate(rect, -0.5f * s, -0.5f * s), Math.Max(1f, radius - 0.5f * s), AccountPalette.Rgba(255, 255, 255, 0.92f), 1f * s);
            }

            if (IsFocusOutline && Enabled)
            {
                Color focusColor = style == AccountActionStyle.Primary ? AccountPalette.Alpha(Color.White, 0.65f) : AccountPalette.Alpha(AccountPalette.Accent, 0.45f);
                AccountPalette.StrokeRound(g, RectangleF.Inflate(rect, -2f * s, -2f * s), radius + 1f * s, focusColor, 1.4f * s);
            }

            Color fg = style == AccountActionStyle.Primary ? Color.White :
                style == AccountActionStyle.Danger ? AccountPalette.Mix(AccountPalette.Ink, AccountPalette.DangerDeep, hv) :
                AccountPalette.Mix(AccountPalette.SecondaryInk, Color.FromArgb(21, 49, 102), hv);
            if (!Enabled) fg = AccountPalette.Mix(fg, AccountPalette.PageBg, 0.45f);

            AccountActionIcon drawIcon = icon;
            if (drawIcon == AccountActionIcon.ArrowLeft && style != AccountActionStyle.Glass) drawIcon = icon;
            Font font = AccountPalette.PxFont(style == AccountActionStyle.Glass ? 12.5f : 13f, FontStyle.Bold);
            float textW = AccountPalette.MeasureWidth(g, caption, font);
            if (drawIcon != AccountActionIcon.None)
            {
                float iconSize = 14f * s, gap = 6f * s;
                float total = iconSize + gap + textW;
                float startX = rect.Left + (rect.Width - total) / 2f;
                Color iconColor = style == AccountActionStyle.Primary ? Color.White : AccountPalette.IconBlue;
                if (!Enabled) iconColor = AccountPalette.Mix(iconColor, AccountPalette.PageBg, 0.45f);
                AccountGlyph glyph = drawIcon == AccountActionIcon.UserPlus ? AccountGlyph.UserPlus :
                    drawIcon == AccountActionIcon.Key ? AccountGlyph.Key : AccountGlyph.ArrowLeft;
                AccountGlyphs.Draw(g, new RectangleF(startX, rect.Top + (rect.Height - iconSize) / 2f, iconSize, iconSize), glyph, iconColor, 1.9f);
                AccountPalette.DrawText(g, caption, font, fg,
                    new RectangleF(startX + iconSize + gap, rect.Top - 0.5f * s, Math.Max(10f, rect.Right - (startX + iconSize + gap) - 2f * s), rect.Height + 1f * s),
                    StringAlignment.Near, StringAlignment.Center, false);
            }
            else
            {
                AccountPalette.DrawText(g, caption, font, fg, new RectangleF(rect.Left, rect.Top - 0.5f * s, rect.Width, rect.Height + 1f * s), StringAlignment.Center, StringAlignment.Center, false);
            }
        }

        private bool IsFocusOutline { get { return Focused && ShowFocusCues; } }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { animTimer.Stop(); animTimer.Dispose(); }
            base.Dispose(disposing);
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
            Size = new Size(324, 50);
        }
        internal void SetText(string first, string second) { line1 = first; line2 = second; Invalidate(); }
        private AddinAccountForm OwnerForm { get { return Parent as AddinAccountForm; } }
        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var owner = OwnerForm;
            if (owner != null) owner.PaintSceneBehind(this, g, false);
            else g.Clear(AccountPalette.PageBg);

            int s = P(1);
            RectangleF r = new RectangleF(0.5f, 0.5f, Math.Max(20f, Width - 1f), Math.Max(20f, Height - 1f));
            using (var path = AccountPalette.RoundPath(r, 12f * s))
            using (var grad = new LinearGradientBrush(new RectangleF(r.X, r.Y - 1f, r.Width, r.Height + 2f),
                AccountPalette.Rgba(238, 245, 255, 0.82f), AccountPalette.Rgba(232, 241, 254, 0.64f), 90f))
                g.FillPath(grad, path);
            AccountPalette.StrokeRound(g, r, 12f * s, AccountPalette.Rgba(196, 214, 242, 0.74f), 1f * s);
            AccountPalette.DrawInsetHighlight(g, RectangleF.Inflate(r, -0.5f * s, -0.5f * s), 11.5f * s, AccountPalette.Rgba(255, 255, 255, 0.88f), 1f * s);

            float fx = owner != null ? owner.FxTime : 0f;
            bool motion = owner != null && owner.MotionActive;
            float breathe = motion ? 0.5f - 0.5f * (float)Math.Cos(2.0 * Math.PI * fx / 3.2f) : 0.35f;
            float barX = r.Left + 10f * s, barY = r.Top + 10f * s, barW = 3.5f * s, barH = r.Height - 20f * s;
            if (motion)
                AccountPalette.FillRound(g, new RectangleF(barX - 4f * s, barY, barW + 8f * s, barH), 4f * s, AccountPalette.Rgba(59, 130, 246, 0.12f * breathe));
            AccountPalette.FillRoundGradientV(g, new RectangleF(barX, barY, barW, barH), barW / 2f,
                AccountPalette.Alpha(Color.FromArgb(59, 130, 246), 0.72f + 0.28f * breathe), AccountPalette.Alpha(Color.FromArgb(29, 88, 205), 0.72f + 0.28f * breathe));

            AccountPalette.DrawText(g, line1, AccountPalette.PxFont(11f, FontStyle.Regular), AccountPalette.Ink2,
                new RectangleF(r.Left + 21f * s, r.Top + 6f * s, r.Width - 32f * s, 17f * s), StringAlignment.Near, StringAlignment.Center, true);
            AccountPalette.DrawText(g, line2, AccountPalette.PxFont(13f, FontStyle.Bold), AccountPalette.Ink,
                new RectangleF(r.Left + 21f * s, r.Top + 25f * s, r.Width - 32f * s, 19f * s), StringAlignment.Near, StringAlignment.Center, true);
        }
    }

    // In-window frosted glass popover combining 4 motion presets and 3 dynamic brand marks.
    internal sealed class AccountMotionPopover : Control
    {
        private static readonly string[] MotionKeys = { "orbit-beam", "aurora-particles", "pure-sheen", "static" };
        private static readonly string[] MotionNames = { "星轨流光 · 默认", "极光粒子流光", "纯净流光动效", "纯静态" };
        private static readonly string[] MotionDescs = { "边框流光 · 星尘 · 卫星绕行", "四侧快速扫光 · 极光轻粒子", "仅圆角边框光带 · 零粒子", "静态背景 · 品牌保持动态" };
        private static readonly AccountBrandKind[] BrandKinds = { AccountBrandKind.Axis, AccountBrandKind.Ribbon, AccountBrandKind.Prism };
        private static readonly string[] BrandLabels = { "星枢双轴", "莫比乌斯", "棱晶轴心" };

        private readonly AddinAccountForm owner;
        private RectangleF panelRect;
        private readonly RectangleF[] itemRects = new RectangleF[4];
        private readonly RectangleF[] brandRects = new RectangleF[3];
        private int hoverMotion = -1, hoverBrand = -1, pressedKind, pressedIndex;

        internal AccountMotionPopover(AddinAccountForm owner)
        {
            this.owner = owner;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = AccountPalette.PageBg;
            TabStop = false;
            AccessibleName = "动效与动态品牌设置";
            AccessibleRole = AccessibleRole.MenuPopup;
        }

        private int P(double v) { return (int)Math.Round(v * Ui.ScaleOf(this)); }

        internal void UpdateLayout()
        {
            float s = Ui.ScaleOf(this);
            panelRect = new RectangleF(P(10), P(10), P(206), P(258));
            for (int i = 0; i < 4; i++)
                itemRects[i] = new RectangleF(P(16), P(38) + i * P(39), P(194), P(39));
            float colW = P(62);
            float startX = P(16);
            for (int i = 0; i < 3; i++)
                brandRects[i] = new RectangleF(startX + i * (colW + P(4)), P(219), colW, P(43));
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateLayout();
        }

        private int HitMotion(Point p)
        {
            for (int i = 0; i < 4; i++) if (itemRects[i].Contains(p)) return i;
            return -1;
        }
        private int HitBrand(Point p)
        {
            for (int i = 0; i < 3; i++) if (brandRects[i].Contains(p)) return i;
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int m = HitMotion(e.Location), b = HitBrand(e.Location);
            if (m != hoverMotion || b != hoverBrand)
            {
                hoverMotion = m; hoverBrand = b;
                Cursor = (m >= 0 || b >= 0) ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }
        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            hoverMotion = hoverBrand = -1;
            Cursor = Cursors.Default;
            Invalidate();
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            int m = HitMotion(e.Location), b = HitBrand(e.Location);
            if (m >= 0) { pressedKind = 1; pressedIndex = m; }
            else if (b >= 0) { pressedKind = 2; pressedIndex = b; }
            else pressedKind = 0;
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            int kind = pressedKind, index = pressedIndex;
            pressedKind = 0;
            if (kind == 1 && HitMotion(e.Location) == index)
            {
                owner.ApplyMotionPreset(MotionKeys[index], true);
                owner.CloseMotionPopover();
            }
            else if (kind == 2 && HitBrand(e.Location) == index) owner.ApplyBrand(BrandKinds[index], true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (owner == null) return;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            owner.PaintSceneBehind(this, g, true);

            int s = P(1);
            RectangleF panel = panelRect;
            for (int i = 3; i >= 1; i--)
            {
                float grow = i * 2f * s;
                AccountPalette.FillRound(g, new RectangleF(panel.X - grow * 0.4f, panel.Y + grow + 1f * s, panel.Width + grow * 0.8f, panel.Height + grow * 0.8f),
                    13f * s, AccountPalette.Rgba(15, 34, 68, 0.05f));
            }
            using (var path = AccountPalette.RoundPath(panel, 13f * s))
            using (var grad = new LinearGradientBrush(new RectangleF(panel.X, panel.Y - 1f, panel.Width, panel.Height + 2f),
                AccountPalette.Rgba(255, 255, 255, 0.97f), AccountPalette.Rgba(246, 250, 255, 0.95f), 80f))
                g.FillPath(grad, path);
            AccountPalette.StrokeRound(g, panel, 13f * s, AccountPalette.Rgba(196, 214, 242, 0.86f), 1f * s);
            AccountPalette.DrawInsetHighlight(g, RectangleF.Inflate(panel, -0.5f * s, -0.5f * s), 12.5f * s, Color.FromArgb(255, 255, 255), 1f * s);

            // Section header
            AccountPalette.DrawText(g, "动效风格", AccountPalette.PxFont(10.5f, FontStyle.Bold), Color.FromArgb(107, 127, 158),
                new RectangleF(panel.Left + 13f * s, panel.Top + 7f * s, 90f * s, 16f * s), StringAlignment.Near, StringAlignment.Center, false);
            AccountPalette.DrawText(g, "双端共享记忆", AccountPalette.PxFont(10.5f, FontStyle.Bold), Color.FromArgb(107, 127, 158),
                new RectangleF(panel.Right - 103f * s, panel.Top + 7f * s, 90f * s, 16f * s), StringAlignment.Far, StringAlignment.Center, false);
            using (var pen = new Pen(AccountPalette.Rgba(208, 222, 242, 0.55f), 1f * s))
                g.DrawLine(pen, panel.Left + 7f * s, panel.Top + 26f * s, panel.Right - 7f * s, panel.Top + 26f * s);

            string activeMotion = owner.MotionPreset;
            Font itemNameFont = AccountPalette.PxFont(11.8f, FontStyle.Bold);
            Font itemDescFont = AccountPalette.PxFont(9.8f, FontStyle.Regular);
            for (int i = 0; i < 4; i++)
            {
                RectangleF r = itemRects[i];
                bool active = MotionKeys[i] == activeMotion;
                if (active)
                    AccountPalette.FillRound(g, r, 8f * s, AccountPalette.Rgba(37, 99, 235, 0.10f));
                else if (hoverMotion == i)
                    AccountPalette.FillRound(g, r, 8f * s, AccountPalette.Rgba(232, 241, 255, 0.72f));
                RectangleF ico = new RectangleF(r.Left + 7f * s, r.Top + (r.Height - 22f * s) / 2f, 22f * s, 22f * s);
                AccountPalette.FillRound(g, ico, 6f * s, active ? AccountPalette.Accent : AccountPalette.Rgba(238, 244, 254, 0.95f));
                AccountPalette.StrokeRound(g, ico, 6f * s, active ? AccountPalette.Accent : AccountPalette.Rgba(196, 214, 242, 0.75f), 1f * s);
                AccountGlyph mg = i == 0 ? AccountGlyph.MotionOrbit : i == 1 ? AccountGlyph.MotionSparkle : i == 2 ? AccountGlyph.MotionSheen : AccountGlyph.MotionStatic;
                AccountGlyphs.Draw(g, new RectangleF(ico.Left + 5f * s, ico.Top + 5f * s, 12f * s, 12f * s), mg, active ? Color.White : AccountPalette.IconBlue, 1.9f);
                float tx = ico.Right + 8f * s;
                AccountPalette.DrawText(g, MotionNames[i], itemNameFont, Color.FromArgb(24, 43, 80),
                    new RectangleF(tx, r.Top + 4f * s, r.Right - tx - 25f * s, 16f * s), StringAlignment.Near, StringAlignment.Center, true);
                AccountPalette.DrawText(g, MotionDescs[i], itemDescFont, Color.FromArgb(102, 123, 155),
                    new RectangleF(tx, r.Top + 19f * s, r.Right - tx - 12f * s, 14f * s), StringAlignment.Near, StringAlignment.Center, true);
                if (active)
                    AccountGlyphs.Draw(g, new RectangleF(r.Right - 20f * s, r.Top + (r.Height - 13f * s) / 2f, 13f * s, 13f * s), AccountGlyph.Check, AccountPalette.Accent, 2.6f);
            }

            // Brand section
            using (var pen = new Pen(AccountPalette.Rgba(208, 222, 242, 0.60f), 1f * s))
                g.DrawLine(pen, panel.Left + 7f * s, panel.Top + 188f * s, panel.Right - 7f * s, panel.Top + 188f * s);
            AccountPalette.DrawText(g, "动态品牌徽标", AccountPalette.PxFont(10f, FontStyle.Bold), Color.FromArgb(107, 127, 158),
                new RectangleF(panel.Left + 13f * s, panel.Top + 191f * s, 100f * s, 14f * s), StringAlignment.Near, StringAlignment.Center, false);
            AccountPalette.DrawText(g, "三版可选", AccountPalette.PxFont(10f, FontStyle.Bold), Color.FromArgb(107, 127, 158),
                new RectangleF(panel.Right - 78f * s, panel.Top + 191f * s, 65f * s, 14f * s), StringAlignment.Far, StringAlignment.Center, false);
            AccountBrandKind activeBrand = owner.BrandKind;
            for (int i = 0; i < 3; i++)
            {
                RectangleF r = brandRects[i];
                bool active = BrandKinds[i] == activeBrand;
                Color bg = active ? AccountPalette.Rgba(37, 99, 235, 0.11f) :
                    hoverBrand == i ? AccountPalette.Rgba(230, 240, 255, 0.88f) : AccountPalette.Rgba(242, 246, 254, 0.72f);
                AccountPalette.FillRound(g, r, 8f * s, bg);
                if (active) AccountPalette.StrokeRound(g, r, 8f * s, AccountPalette.Rgba(37, 99, 235, 0.42f), 1f * s);
                float thumb = 22f * s;
                BrandArt.Draw(g, new RectangleF(r.Left + (r.Width - thumb) / 2f, r.Top + 4f * s, thumb, thumb), BrandKinds[i], owner.AnimTime, 0f, false, Ui.ScaleOf(this));
                Color labelColor = active ? Color.FromArgb(29, 78, 216) : Color.FromArgb(58, 81, 120);
                AccountPalette.DrawText(g, BrandLabels[i], AccountPalette.PxFont(9.5f, active ? FontStyle.Bold : FontStyle.Regular), labelColor,
                    new RectangleF(r.Left, r.Top + 28f * s, r.Width, 13f * s), StringAlignment.Center, StringAlignment.Center, true);
            }
        }
    }

    internal sealed class AddinAccountForm : Form
    {
        private readonly bool preview;
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private AddinLocalState state;
        private AddinReply challenge;
        private bool managing, busy, renderedActive, previewOffline, previewActive, layoutReady;
        private bool frameTimerRunning;

        private string motionPreset = AccountWindowPreferences.DefaultMotion;
        private AccountBrandKind brandKind = AccountBrandKind.Ribbon;
        private float animTime = 1.45f;
        private bool inputFocused;
        private readonly AccountScene scene = new AccountScene();
        private readonly System.Windows.Forms.Timer frameTimer = new System.Windows.Forms.Timer { Interval = 33 };
        private readonly Stopwatch frameClock = new Stopwatch();
        private long lastFrameMs;

        private readonly AccountBrandMark brandMark = new AccountBrandMark();
        private readonly FloatingInputField identifierField = new FloatingInputField("用户名或绑定邮箱", false);
        private readonly FloatingInputField passwordField = new FloatingInputField("密码", true);
        private readonly Label loginMessage = new Label();
        private readonly MorphActionButton primaryButton = new MorphActionButton();
        private readonly AccountActionButton registerButton = new AccountActionButton(AccountActionStyle.Glass, AccountActionIcon.UserPlus);
        private readonly AccountActionButton resetButton = new AccountActionButton(AccountActionStyle.Glass, AccountActionIcon.Key);

        private readonly AccountVerifyBanner verifyBanner = new AccountVerifyBanner();
        private readonly OtpCodeInput otp = new OtpCodeInput();
        private readonly Label verifyMessage = new Label();
        private readonly MorphActionButton verifyPrimary = new MorphActionButton();
        private readonly AccountActionButton verifyBackButton = new AccountActionButton(AccountActionStyle.Glass, AccountActionIcon.ArrowLeft);

        private readonly AccountProfileCard profileCard = new AccountProfileCard();
        private readonly AccountInfoCard infoCard = new AccountInfoCard();
        private readonly AccountActionButton logoutButton = new AccountActionButton(AccountActionStyle.Danger, AccountActionIcon.None);
        private readonly AccountActionButton switchButton = new AccountActionButton(AccountActionStyle.Primary, AccountActionIcon.None);
        private readonly Label accountHint = new Label();
        private readonly AccountMotionPopover popover;
        private Icon brandIcon;
        private readonly System.Windows.Forms.Timer closeTimer = new System.Windows.Forms.Timer { Interval = 550 };
        private bool closeAfterSuccess;

        private bool loginVisible, verifyVisible, accountVisible;
        private string statusText = "";
        private int statusTone; // 0 normal, 1 error, 2 success
        private bool accountHintError;
        private bool contextPillVisible, contextPillIsBack;
        private string contextPillText = "返回";
        private RectangleF ctxPillRect, motionRect, closeRect, statusRect, accountHintRect;
        private RectangleF titleRect, subtitleRect;
        private float scaleValue = 1f;
        private int hoverAction; // 1 ctx, 2 motion, 3 close
        private int pressedAction;

        internal string MotionPreset { get { return motionPreset; } }
        internal AccountBrandKind BrandKind { get { return brandKind; } }
        internal float AnimTime { get { return animTime; } }
        internal float FxTime { get { return scene.Time; } }
        internal bool MotionActive { get { return AccountPalette.MotionEnabled && !SystemInformation.HighContrast && motionPreset != "static"; } }
        internal AccountHostTheme HostTheme { get { return AccountHostTheme.Current; } }

        internal AddinAccountForm(bool preview)
        {
            this.preview = preview;
            DialogSizing.Prepare(this, "AddinAccount", "mail", AccountPalette.Accent);
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DoubleBuffered = true;
            BackColor = AccountPalette.PageBg;
            ForeColor = AccountPalette.Ink;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Ui.CloseOnEscape(this);
            UiWindowChrome.SetCaptionColor(this, AccountPalette.PageBg);
            try { brandIcon = AccountPalette.CreateBrandIcon(); Icon = brandIcon; } catch (Exception) { }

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
            animTime = 1.45f;
            popover = new AccountMotionPopover(this);

            ConfigureMessage(loginMessage);
            ConfigureMessage(verifyMessage);
            ConfigureMessage(accountHint);
            verifyPrimary.Text = "验证并登录";
            verifyBackButton.Text = "返回登录";
            primaryButton.Text = "立即登录";
            registerButton.Text = "前往官网注册";
            resetButton.Text = "找回密码";
            logoutButton.Text = "退出登录";
            switchButton.Text = "切换账号";

            Controls.Add(brandMark);
            Controls.Add(identifierField);
            Controls.Add(passwordField);
            Controls.Add(loginMessage);
            Controls.Add(primaryButton);
            Controls.Add(registerButton);
            Controls.Add(resetButton);
            Controls.Add(verifyBanner);
            Controls.Add(otp);
            Controls.Add(verifyMessage);
            Controls.Add(verifyPrimary);
            Controls.Add(verifyBackButton);
            Controls.Add(profileCard);
            Controls.Add(infoCard);
            Controls.Add(logoutButton);
            Controls.Add(switchButton);
            Controls.Add(accountHint);
            Controls.Add(popover);
            popover.Visible = false;

            brandMark.Click += delegate { if (!busy) { PopoverClose(); ApplyBrand(BrandArt.Next(brandKind), true); } };
            primaryButton.Click += Submit;
            verifyPrimary.Click += Submit;
            switchButton.Click += Submit;
            logoutButton.Click += Other;
            verifyBackButton.Click += Other;
            otp.CodeCompleted += delegate { if (!preview && !busy && challenge != null && !managing) Submit(otp, EventArgs.Empty); };
            registerButton.Click += delegate { PopoverClose(); OpenWebsite("register"); };
            resetButton.Click += delegate { PopoverClose(); OpenWebsite("reset"); };
            identifierField.ValueChangedByUser += delegate { OnFieldUserEdit(); };
            passwordField.ValueChangedByUser += delegate { OnFieldUserEdit(); };

            identifierField.Input.Enter += delegate { SetInputFocus(true); };
            identifierField.Input.Leave += delegate { BeginInvoke((MethodInvoker)delegate { RefreshInputFocus(); }); };
            passwordField.Input.Enter += delegate { SetInputFocus(true); };
            passwordField.Input.Leave += delegate { BeginInvoke((MethodInvoker)delegate { RefreshInputFocus(); }); };
            otp.GotFocus += delegate { SetInputFocus(true); };
            otp.LostFocus += delegate { BeginInvoke((MethodInvoker)delegate { RefreshInputFocus(); }); };

            foreach (Control control in new Control[] { identifierField, passwordField, primaryButton, registerButton, resetButton,
                verifyBanner, otp, verifyPrimary, verifyBackButton, profileCard, infoCard, logoutButton, switchButton, brandMark })
            {
                control.MouseDown += delegate { PopoverClose(); };
            }

            closeTimer.Tick += delegate
            {
                closeTimer.Stop();
                if (!IsDisposed && !Disposing) { AddinAccount.Poll(true); Close(); }
            };
            frameTimer.Tick += OnFrameTick;

            bool enabled = !preview;
            primaryButton.Enabled = verifyPrimary.Enabled = registerButton.Enabled = resetButton.Enabled = verifyBackButton.Enabled = enabled;
            logoutButton.Enabled = switchButton.Enabled = enabled;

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
                brandMark.SetPreviewPose(1.45f, 0f);
                SetPreviewInertTabStops();
            }
            Render(!preview && AddinAccount.IsLoggedIn);
        }

        private void SetPreviewInertTabStops()
        {
            foreach (Control control in Controls)
            {
                control.TabStop = false;
                if (control is FloatingInputField)
                {
                    ((FloatingInputField)control).Input.TabStop = false;
                }
            }
        }

        private static void ConfigureMessage(Label label)
        {
            label.Font = AccountPalette.PxFont(11.5f, FontStyle.Regular);
            label.ForeColor = AccountPalette.Ink2;
            label.BackColor = Color.Transparent;
            label.TextAlign = ContentAlignment.MiddleLeft;
            label.AutoEllipsis = true;
            label.AutoSize = false;
            label.Margin = Padding.Empty;
            label.Visible = false;
            label.TabStop = false;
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
            if (inputFocused == focused) return;
            inputFocused = focused;
            scene.InputFocused = focused;
            if (IsHandleCreated) Invalidate();
        }
        private void RefreshInputFocus()
        {
            if (IsDisposed || Disposing) return;
            bool focused = identifierField.Input.Focused || passwordField.Input.Focused || otp.Focused;
            SetInputFocus(focused);
        }

        internal void PaintSceneBehind(Control child, Graphics g, bool includeParticles)
        {
            if (child == null) return;
            int ox = 0, oy = 0;
            Control c = child;
            while (c != null && c != this) { ox += c.Left; oy += c.Top; c = c.Parent; }
            GraphicsState state = g.Save();
            try
            {
                g.TranslateTransform(-ox, -oy);
                scene.Paint(g, false, includeParticles);
            }
            finally { g.Restore(state); }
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
                accountHint.Text = text ?? "";
                if (IsHandleCreated) Invalidate();
                return;
            }
            statusText = text ?? "";
            statusTone = error ? 1 : 0;
            if (challenge != null)
            {
                verifyMessage.Text = statusText;
                verifyMessage.ForeColor = error ? AccountPalette.Danger : AccountPalette.Ink2;
            }
            else
            {
                loginMessage.Text = statusText;
                loginMessage.ForeColor = error ? AccountPalette.Danger : AccountPalette.Ink2;
            }
            if (IsHandleCreated) Invalidate();
        }

        private void SetStatus(string text, int tone)
        {
            statusText = text ?? "";
            statusTone = tone;
            if (IsHandleCreated) Invalidate();
        }

        private static string Stamp(DateTime time) { return time.ToLocalTime().ToString("yyyy-MM-dd HH:mm"); }

        private void ApplyHostTheme()
        {
            // Host glow is chosen at compile time per add-in. Kept as a hook for future hosts.
        }

        internal void ApplyMotionPreset(string key, bool persist)
        {
            if (!AccountWindowPreferences.ValidMotion(key) || key == motionPreset) return;
            motionPreset = key;
            scene.Motion = key;
            if (persist && !preview)
                AccountWindowPreferences.Save(motionPreset, BrandArt.Key(brandKind));
            if (!preview) StartAnimationIfNeeded();
            Invalidate(true);
            foreach (Control c in Controls) c.Invalidate();
        }

        internal void ApplyBrand(AccountBrandKind kind, bool persist)
        {
            brandKind = kind;
            brandMark.Invalidate();
            if (popover.Visible) popover.Invalidate();
            if (persist && !preview)
                AccountWindowPreferences.Save(motionPreset, BrandArt.Key(brandKind));
        }

        private void PopoverOpen()
        {
            if (popover.Visible) return;
            popover.Visible = true;
            popover.BringToFront();
            popover.UpdateLayout();
            popover.Invalidate();
            Invalidate();
        }
        private void PopoverClose()
        {
            if (!popover.Visible) return;
            popover.Visible = false;
            Invalidate();
        }
        internal void CloseMotionPopover() { PopoverClose(); }
        private void PopoverToggle()
        {
            if (popover.Visible) PopoverClose(); else PopoverOpen();
        }

        private void Render(bool showAccount)
        {
            managing = showAccount;
            bool verify = challenge != null;
            bool active = preview ? previewActive : AddinAccount.IsLoggedIn;
            renderedActive = active;

            string title = managing ? "当前账号" : verify ? "新设备验证" : active ? "切换账号" : "登录账号";
            string subtitle = managing ? "管理当前设备的登录状态与设备信任" :
                verify ? "安全验证后，本设备 45 天内免重复验证" :
                active ? "新账号登录成功后才会退出原账号" : "使用官网账号，两款加载项共享登录";
            Text = title;
            titleLabelText = title;
            subtitleLabelText = subtitle;

            loginVisible = !managing && !verify;
            verifyVisible = verify;
            accountVisible = managing;
            bool showLogin = loginVisible;
            identifierField.Visible = passwordField.Visible = primaryButton.Visible = registerButton.Visible = resetButton.Visible = showLogin;
            verifyBanner.Visible = otp.Visible = verifyPrimary.Visible = verifyBackButton.Visible = verifyVisible;
            profileCard.Visible = infoCard.Visible = logoutButton.Visible = switchButton.Visible = accountVisible;
            loginMessage.Visible = verifyMessage.Visible = accountHint.Visible = false;

            primaryButton.Text = active ? "登录并切换" : "立即登录";
            verifyPrimary.Text = "验证并登录";
            verifyPrimary.Visible = verifyVisible;
            verifyBackButton.Text = "返回登录";

            bool remembered = !preview && state != null && state.SignedIn && !active;
            if (active && !managing && !verify)
            {
                contextPillVisible = true; contextPillIsBack = true; contextPillText = "返回";
            }
            else if (remembered && showLogin)
            {
                contextPillVisible = true; contextPillIsBack = false; contextPillText = "联网复核";
            }
            else
            {
                contextPillVisible = false; contextPillIsBack = false; contextPillText = "";
            }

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
                accountHintError = false;
                accountHint.Text = (offline ? "离线使用中。" : "已登录。") + "切换或退出同步两款加载项并保留信任。";
                SetStatus("", 0);
            }
            else if (verify)
            {
                otp.ResetCode();
                string masked = challenge != null ? challenge.MaskedEmail : "";
                verifyBanner.SetText("验证码已发送至（10 分钟内有效）", string.IsNullOrEmpty(masked) ? "绑定邮箱" : masked);
                Notice("也可返回登录页重新发送验证码。");
            }
            else
            {
                Notice(active ? "输入新账号的登录信息完成切换" :
                    remembered ? "已记住本机账号，可点击右上角「联网复核」或重新登录" :
                    "新设备首次登录需验证邮箱");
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

        private string titleLabelText = "";
        private string subtitleLabelText = "";

        private void LayoutContent()
        {
            if (!layoutReady || popover == null) return;
            float s = DialogSizing.Scale(this);
            if (s <= 0.1f) s = 1f;
            scaleValue = s;
            Func<double, int> L = delegate(double v) { return (int)Math.Round(v * s); };
            int W = ClientSize.Width, H = ClientSize.Height;
            scene.SetGeometry(W, H, s);
            scene.Motion = motionPreset;

            int padX = L(20), padTop = L(18), padBottom = L(18);
            int innerW = Math.Max(40, W - 2 * padX);
            int headerTop = padTop;
            int headerH = L(42);
            int bodyTop = headerTop + headerH + L(14);
            int bodyH = Math.Max(L(244), H - bodyTop - padBottom);

            brandMark.SetBounds(padX - L(3), headerTop + (headerH - L(38)) / 2 - L(3), L(44), L(44));

            int closeSize = L(26);
            int actionTop = padTop - L(4);
            closeRect = new RectangleF(W - padX + L(6) - closeSize, actionTop, closeSize, closeSize);
            motionRect = new RectangleF(closeRect.Left - L(4) - closeSize, actionTop, closeSize, closeSize);

            using (var g = Graphics.FromHwnd(IntPtr.Zero))
            {
                ctxPillRect = RectangleF.Empty;
                if (contextPillVisible)
                {
                    Font pillFont = AccountPalette.PxFont(11f, FontStyle.Bold);
                    float textW = AccountPalette.MeasureWidth(g, contextPillText, pillFont);
                    int pillW = L(9) + L(12) + L(4) + (int)Math.Ceiling(textW) + L(9) + L(1);
                    ctxPillRect = new RectangleF(motionRect.Left - L(4) - pillW, actionTop, pillW, closeSize);
                }
            }
            int textLeft = padX + L(38) + L(11);
            int textRight = (contextPillVisible ? (int)ctxPillRect.Left : (int)motionRect.Left) - L(8);
            titleRect = new RectangleF(textLeft, headerTop - L(1), Math.Max(30, textRight - textLeft), L(24));
            subtitleRect = new RectangleF(textLeft, headerTop + L(22), Math.Max(30, (int)motionRect.Left - L(4) - textLeft), L(18));

            // Login / switch view
            identifierField.SetBounds(padX, bodyTop, innerW, L(52));
            passwordField.SetBounds(padX, bodyTop + L(62), innerW, L(52));
            statusRect = new RectangleF(padX + L(2), bodyTop + L(123), innerW - L(4), L(18));
            int secTop = bodyTop + bodyH - L(38);
            int primaryTop = secTop - L(11) - L(44);
            primaryButton.SetBounds(padX, primaryTop, innerW, L(44));
            int halfGap = L(10);
            int halfW = (innerW - halfGap) / 2;
            registerButton.SetBounds(padX, secTop, halfW, L(38));
            resetButton.SetBounds(padX + halfW + halfGap, secTop, innerW - halfW - halfGap, L(38));

            // Verify view
            verifyBanner.SetBounds(padX, bodyTop, innerW, L(50));
            otp.SetBounds(padX, bodyTop + L(61), innerW, L(52));
            int backTop = bodyTop + bodyH - L(38);
            int verifyPrimaryTop = backTop - L(11) - L(44);
            verifyPrimary.SetBounds(padX, verifyPrimaryTop, innerW, L(44));
            verifyBackButton.SetBounds(padX, backTop, innerW, L(38));

            // Account view
            profileCard.SetBounds(padX, bodyTop, innerW, L(60));
            infoCard.SetBounds(padX, bodyTop + L(68), innerW, L(108));
            int actionsTop = bodyTop + bodyH - L(38);
            logoutButton.SetBounds(padX, actionsTop, halfW, L(38));
            switchButton.SetBounds(padX + halfW + halfGap, actionsTop, innerW - halfW - halfGap, L(38));
            accountHintRect = new RectangleF(padX + L(2), actionsTop - L(22), innerW - L(4), L(16));

            // Popover panel anchored under the top-right action cluster.
            int panelLeft = W - L(40) - L(206);
            int panelTop = padTop + L(26);
            popover.SetBounds(panelLeft - L(10), panelTop - L(10), L(226), L(278));
            popover.UpdateLayout();

            if (loginVisible) identifierField.Invalidate();
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateWindowShape();
            LayoutContent();
        }

        protected override void SetClientSizeCore(int x, int y)
        {
            // The frameless single-layer window has no non-client frame; avoid WinForms
            // inflating the outer bounds by the legacy caption metrics.
            if (x <= 0 || y <= 0) return;
            SetBoundsCore(Left, Top, x, y, BoundsSpecified.Size);
        }

        private void UpdateWindowShape()
        {
            if (!IsHandleCreated || Width <= 0 || Height <= 0) return;
            bool roundedRegion = preview || Environment.OSVersion.Version.Build < 22000;
            if (!roundedRegion) return;
            try
            {
                using (var path = AccountPalette.RoundPath(new RectangleF(0, 0, Width, Height), 16f * scaleValue))
                    Region = new Region(path);
            }
            catch (Exception) { }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            UpdateWindowShape();
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            scene.Paint(e.Graphics, true, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            if (SystemInformation.HighContrast)
            {
                // Keep essential text readable in high contrast mode.
            }
            if (!string.IsNullOrEmpty(titleLabelText))
                AccountPalette.DrawText(g, titleLabelText, AccountPalette.PxFont(17f, FontStyle.Bold), AccountPalette.Ink, titleRect, StringAlignment.Near, StringAlignment.Center, true);
            if (!string.IsNullOrEmpty(subtitleLabelText))
                AccountPalette.DrawText(g, subtitleLabelText, AccountPalette.PxFont(11.5f, FontStyle.Regular), AccountPalette.Ink2, subtitleRect, StringAlignment.Near, StringAlignment.Center, true);

            if (contextPillVisible && ctxPillRect.Width > 0)
                PaintContextPill(g);
            PaintMotionButton(g);
            PaintCloseButton(g);

            if ((loginVisible || verifyVisible) && !string.IsNullOrEmpty(statusText))
            {
                Color tone = statusTone == 1 ? AccountPalette.Danger : statusTone == 2 ? AccountPalette.MintText : AccountPalette.Ink2;
                AccountPalette.DrawText(g, statusText, AccountPalette.PxFont(11.5f, statusTone == 2 ? FontStyle.Bold : FontStyle.Regular), tone,
                    new RectangleF(statusRect.X, statusRect.Y - L(1), statusRect.Width, statusRect.Height + L(2)), StringAlignment.Near, StringAlignment.Center, true);
            }
            if (accountVisible)
            {
                Color hintColor = accountHintError ? AccountPalette.Danger : Color.FromArgb(91, 112, 145);
                string hint = accountHint != null && !string.IsNullOrEmpty(accountHint.Text) ? accountHint.Text : "";
                AccountPalette.DrawText(g, hint, AccountPalette.PxFont(11f, FontStyle.Regular), hintColor,
                    new RectangleF(accountHintRect.X, accountHintRect.Y - L(1), accountHintRect.Width, accountHintRect.Height + L(2)), StringAlignment.Near, StringAlignment.Center, true);
            }
        }

        private int L(float v) { return (int)Math.Round(v * scaleValue); }

        private void PaintContextPill(Graphics g)
        {
            bool hover = hoverAction == 1;
            bool press = pressedAction == 1;
            RectangleF r = ctxPillRect;
            if (press) r = RectangleF.Inflate(r, 0f, -L(0.5f));
            AccountPalette.FillRound(g, new RectangleF(r.X, r.Y + L(1.5f), r.Width, r.Height), r.Height / 2f, AccountPalette.Rgba(20, 46, 94, 0.05f));
            using (var path = AccountPalette.RoundPath(r, r.Height / 2f))
            using (var grad = new LinearGradientBrush(new RectangleF(r.X, r.Y - 1, r.Width, r.Height + 2),
                hover ? Color.FromArgb(255, 255, 255, 255) : AccountPalette.Rgba(255, 255, 255, 0.88f),
                hover ? AccountPalette.Rgba(246, 250, 255, 0.98f) : AccountPalette.Rgba(242, 247, 255, 0.72f), 90f))
                g.FillPath(grad, path);
            Color border = hover ? AccountPalette.Alpha(HostTheme.SecHoverBorder, 0.42f) : AccountPalette.Rgba(186, 206, 236, 0.78f);
            AccountPalette.StrokeRound(g, r, r.Height / 2f, border, 1f * L(1));
            AccountPalette.DrawInsetHighlight(g, RectangleF.Inflate(r, -L(0.5f), -L(0.5f)), r.Height / 2f - L(0.5f), AccountPalette.Rgba(255, 255, 255, 0.96f), 1f * L(1));
            float iconSize = L(12);
            AccountGlyphs.Draw(g, new RectangleF(r.Left + L(9), r.Top + (r.Height - iconSize) / 2f, iconSize, iconSize),
                contextPillIsBack ? AccountGlyph.ArrowLeft : AccountGlyph.Refresh, AccountPalette.IconBlue, 2.2f);
            AccountPalette.DrawText(g, contextPillText, AccountPalette.PxFont(11f, FontStyle.Bold), hover ? Color.FromArgb(22, 51, 104) : Color.FromArgb(41, 70, 122),
                new RectangleF(r.Left + L(9) + L(12) + L(4), r.Top - L(0.5f), r.Width - L(9) - L(12) - L(4) - L(6), r.Height + L(1)), StringAlignment.Near, StringAlignment.Center, false);
        }

        private void PaintMotionButton(Graphics g)
        {
            RectangleF r = motionRect;
            bool hover = hoverAction == 2;
            bool open = popover != null && popover.Visible;
            if (open || hover)
            {
                AccountPalette.FillRound(g, r, L(8), open ? AccountPalette.Rgba(235, 243, 255, 0.88f) : AccountPalette.Rgba(255, 255, 255, 0.76f));
                AccountPalette.StrokeRound(g, r, L(8), open ? AccountPalette.Rgba(59, 118, 246, 0.28f) : AccountPalette.Rgba(190, 208, 236, 0.70f), 1f * L(1));
            }
            Color iconColor = open ? AccountPalette.Accent : hover ? Color.FromArgb(22, 51, 104) : Color.FromArgb(79, 100, 136);
            float icon = L(14);
            AccountGlyphs.Draw(g, new RectangleF(r.Left + (r.Width - icon) / 2f, r.Top + (r.Height - icon) / 2f, icon, icon), AccountGlyph.Sparkle, iconColor, 1f);
        }

        private void PaintCloseButton(Graphics g)
        {
            RectangleF r = closeRect;
            bool hover = hoverAction == 3;
            if (hover)
            {
                AccountPalette.FillRound(g, r, L(8), Color.FromArgb(196, 43, 28));
                AccountPalette.StrokeRound(g, r, L(8), Color.FromArgb(196, 43, 28), 1f * L(1));
            }
            Color iconColor = hover ? Color.White : Color.FromArgb(79, 100, 136);
            float icon = L(10);
            AccountGlyphs.Draw(g, new RectangleF(r.Left + (r.Width - icon) / 2f, r.Top + (r.Height - icon) / 2f, icon, icon), AccountGlyph.Close, iconColor, 3f);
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

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape && popover != null && popover.Visible)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                PopoverClose();
                return;
            }
            base.OnKeyDown(e);
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_NCCALCSIZE = 0x0083;
            const int WM_NCHITTEST = 0x0084;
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
                int b = L(6);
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
                if (HitAction(p) != 0 || (popover != null && popover.Visible && popover.Bounds.Contains(p)))
                {
                    m.Result = (IntPtr)1;
                    return;
                }
                if (p.Y < L(58) && p.Y >= 0 && p.X >= 0 && p.X < ClientSize.Width && !(popover != null && popover.Visible))
                {
                    m.Result = (IntPtr)2; // HTCAPTION
                    return;
                }
                m.Result = (IntPtr)1;
                return;
            }
            base.WndProc(ref m);
        }

        private int HitAction(Point p)
        {
            if (closeRect.Contains(p)) return 3;
            if (motionRect.Contains(p)) return 2;
            if (contextPillVisible && ctxPillRect.Contains(p)) return 1;
            return 0;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int hit = HitAction(e.Location);
            if (hit != hoverAction)
            {
                hoverAction = hit;
                Cursor = hit != 0 ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }
        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (hoverAction != 0) { hoverAction = 0; Cursor = Cursors.Default; Invalidate(); }
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            int hit = HitAction(e.Location);
            pressedAction = hit;
            if (hit == 0) PopoverClose();
            Invalidate();
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            int hit = HitAction(e.Location);
            int pressed = pressedAction;
            pressedAction = 0;
            Invalidate();
            if (pressed == 0 || pressed != hit) return;
            if (pressed == 3) { PopoverClose(); Close(); }
            else if (pressed == 2) PopoverToggle();
            else if (pressed == 1) ContextPillClicked();
        }

        private void ContextPillClicked()
        {
            if (contextPillIsBack)
            {
                if (!preview && !busy) Render(true);
                else if (preview) previewActive = false;
                return;
            }
            if (preview) return;
            if (busy || closeAfterSuccess) return;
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

        private void Busy(bool value)
        {
            busy = value;
            identifierField.Input.Enabled = passwordField.Input.Enabled = !value;
            registerButton.Enabled = resetButton.Enabled = verifyBackButton.Enabled = !value;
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
                            if (isVerify)
                            {
                                otp.PlaySuccess();
                                verifyPrimary.Visible = false;
                                SetStatus("验证成功", 2);
                            }
                            else
                            {
                                primaryButton.SetState(MorphButtonState.Success);
                                SetStatus(renderedActive ? "切换成功" : "登录成功", 2);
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
                    if (idBad) { identifierField.ShowError(true, false); }
                    if (pwBad) { passwordField.ShowError(true, false); }
                    Notice("请输入用户名或绑定邮箱和密码。", true);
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
            if (sender == verifyBackButton)
            {
                if (challenge != null) { challenge = null; Render(false); return; }
            }
            if (!managing) return;
            Busy(true);
            accountHintError = false;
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

        private void StartAnimationIfNeeded()
        {
            if (preview || IsDisposed || Disposing) return;
            if (!AccountPalette.MotionEnabled || SystemInformation.HighContrast) return;
            if (frameTimerRunning) return;
            frameTimerRunning = true;
            frameClock.Restart();
            lastFrameMs = 0;
            frameTimer.Start();
        }
        private void StopAnimation()
        {
            frameTimer.Stop();
            frameTimerRunning = false;
        }

        private void OnFrameTick(object sender, EventArgs e)
        {
            if (IsDisposed || Disposing || !Visible) return;
            long now = frameClock.ElapsedMilliseconds;
            float dt = lastFrameMs == 0 ? 0.016f : (float)Math.Min(0.05, Math.Max(0.001, (now - lastFrameMs) / 1000.0));
            lastFrameMs = now;
            animTime += dt;
            brandMark.Advance(dt);
            brandMark.Invalidate();
            if (popover != null && popover.Visible) popover.Invalidate();
            if (MotionActive)
            {
                scene.Time += dt;
                scene.Advance(dt);
                scene.Motion = motionPreset;
                Invalidate();
                if (loginVisible)
                {
                    if (primaryButton.Visible) primaryButton.Invalidate();
                }
                if (verifyVisible)
                {
                    verifyBanner.Invalidate();
                    otp.Invalidate();
                    if (verifyPrimary.Visible) verifyPrimary.Invalidate();
                }
                if (accountVisible)
                {
                    profileCard.Invalidate();
                }
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (preview)
            {
                ActiveControl = null;
            }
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
                            if (managing) switchButton.Focus();
                            else if (challenge != null) otp.Focus();
                            else identifierField.Input.Focus();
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
                PopoverClose();
            }
        }

        // Deterministic states for screenshot review. No timers or network calls run in preview mode.
        internal void ShowVisualDemo(string mode)
        {
            closeTimer.Stop(); closeAfterSuccess = false; previewOffline = false; previewActive = false;
            StopAnimation();
            PopoverClose();
            hoverAction = pressedAction = 0;
            inputFocused = false; scene.InputFocused = false;
            scene.Motion = motionPreset;
            scene.Time = 1.45f;
            animTime = 1.45f;
            brandMark.SetPreviewPose(1.45f, 0f);

            state = new AddinLocalState
            {
                Username = "张审计", Nickname = "张审计", Token = "preview-token",
                VerifiedTicks = DateTime.UtcNow.AddMinutes(-12).Ticks,
                TrustUntil = DateTime.UtcNow.AddDays(45).ToString("o", CultureInfo.InvariantCulture)
            };

            primaryButton.Enabled = verifyPrimary.Enabled = true;
            registerButton.Enabled = resetButton.Enabled = verifyBackButton.Enabled = true;
            logoutButton.Enabled = switchButton.Enabled = true;
            identifierField.Enabled = passwordField.Enabled = true;
            identifierField.Input.Enabled = passwordField.Input.Enabled = true;
            otp.Enabled = true;
            verifyPrimary.Visible = true;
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
                if (mode == "login")
                {
                    identifierField.Value = "";
                    passwordField.Value = "";
                    identifierField.SetVisualState(false, false);
                    passwordField.SetVisualState(false, false);
                }
                else if (mode == "login-error")
                {
                    identifierField.Value = "zhangsan@example.com";
                    identifierField.SetVisualState(false, false);
                    passwordField.Value = "preview-pass";
                    passwordField.SetVisualState(false, true);
                    SetStatus("密码不正确，请检查后重试。", 1);
                }
                else if (mode == "login-busy")
                {
                    identifierField.Value = "zhangsan@example.com";
                    passwordField.Value = "preview-pass";
                    identifierField.SetVisualState(false, false);
                    passwordField.SetVisualState(false, false);
                    primaryButton.SetDemoState(MorphButtonState.Busy, 1f, 320f);
                    SetStatus("正在核对账号…", 0);
                }
                else if (mode == "login-success")
                {
                    identifierField.Value = "zhangsan@example.com";
                    passwordField.Value = "preview-pass";
                    identifierField.SetVisualState(false, false);
                    passwordField.SetVisualState(false, false);
                    primaryButton.SetDemoState(MorphButtonState.Success, 1f, 900f);
                    SetStatus("登录成功", 2);
                }
            }
            else if (mode == "switch")
            {
                challenge = null;
                previewActive = true;
                Render(false);
                identifierField.Value = "";
                passwordField.Value = "";
                identifierField.SetVisualState(false, false);
                passwordField.SetVisualState(false, false);
                SetStatus("输入新账号的登录信息完成切换", 0);
            }
            else if (mode.StartsWith("verify", StringComparison.Ordinal))
            {
                challenge = new AddinReply { DeviceRequired = true, Challenge = "preview", MaskedEmail = "zh***@qq.com", Ok = true };
                Render(false);
                verifyBanner.SetText("验证码已发送至（10 分钟内有效）", "zh***@qq.com");
                if (mode == "verify-error")
                {
                    otp.SetDemoState("error");
                    SetStatus("验证码不正确，请重新输入。", 1);
                }
                else if (mode == "verify-busy")
                {
                    otp.SetDemoState("busy");
                    verifyPrimary.SetDemoState(MorphButtonState.Busy, 1f, 320f);
                    SetStatus("正在验证新设备…", 0);
                }
                else if (mode == "verify-success")
                {
                    otp.SetDemoState("merge");
                    verifyPrimary.Visible = false;
                    SetStatus("验证成功", 2);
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
            else if (mode == "login-recheck")
            {
                challenge = null;
                state = new AddinLocalState
                {
                    Username = "张审计", Nickname = "张审计", Token = "preview-token",
                    VerifiedTicks = DateTime.UtcNow.AddMinutes(-12).Ticks,
                    TrustUntil = DateTime.UtcNow.AddDays(45).ToString("o", CultureInfo.InvariantCulture)
                };
                previewActive = false;
                RenderInPreviewRecheck();
            }
            else if (mode == "menu")
            {
                // Show the default login view with the motion/brand popover open.
                challenge = null;
                state = new AddinLocalState();
                Render(false);
                identifierField.Value = "";
                passwordField.Value = "";
                identifierField.SetVisualState(false, false);
                passwordField.SetVisualState(false, false);
                PopoverOpen();
            }
            LayoutContent();
            Invalidate(true);
            foreach (Control c in Controls) c.Invalidate();
        }

        private void RenderInPreviewRecheck()
        {
            // Preview-only remembered session state so the "联网复核" capsule can be reviewed.
            managing = false;
            challenge = null;
            previewActive = false;
            renderedActive = false;
            Text = "登录账号";
            titleLabelText = "登录账号";
            subtitleLabelText = "使用官网账号，两款加载项共享登录";
            loginVisible = true; verifyVisible = false; accountVisible = false;
            identifierField.Visible = passwordField.Visible = primaryButton.Visible = registerButton.Visible = resetButton.Visible = true;
            verifyBanner.Visible = otp.Visible = verifyPrimary.Visible = verifyBackButton.Visible = false;
            profileCard.Visible = infoCard.Visible = logoutButton.Visible = switchButton.Visible = false;
            loginMessage.Visible = verifyMessage.Visible = accountHint.Visible = false;
            primaryButton.Text = "立即登录";
            identifierField.Input.Clear(); passwordField.Input.Clear();
            passwordField.ClearError(); identifierField.ClearError();
            contextPillVisible = true; contextPillIsBack = false; contextPillText = "联网复核";
            SetStatus("已记住本机账号，可点击右上角「联网复核」或重新登录", 0);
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
                if (brandIcon != null) { brandIcon.Dispose(); brandIcon = null; }
            }
            base.Dispose(disposing);
        }
    }
}
