using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    internal sealed class PdfToolRequest
    {
        internal string Mode, Output, Text, Ranges, Name, Scope, Color = "808080", Layout = "center";
        internal string[] Files, Folders;
        internal decimal Opacity, Size, Angle;
        internal XmlDocument ToXml()
        {
            var doc = new XmlDocument(); var root = doc.CreateElement("PdfJob"); doc.AppendChild(root);
            root.SetAttribute("mode", Mode); root.SetAttribute("output", Path.GetFullPath(Output));
            root.SetAttribute("name", Name ?? ""); root.SetAttribute("color", Color); root.SetAttribute("layout", Layout);
            root.SetAttribute("text", Text ?? ""); root.SetAttribute("ranges", Ranges ?? "");
            root.SetAttribute("opacity", Opacity.ToString(CultureInfo.InvariantCulture));
            root.SetAttribute("size", Size.ToString(CultureInfo.InvariantCulture)); root.SetAttribute("angle", Angle.ToString(CultureInfo.InvariantCulture));
            for (int i = 0; i < Files.Length; i++) { var child = doc.CreateElement("File"); child.InnerText = Path.GetFullPath(Files[i]); if (Folders != null && i < Folders.Length) child.SetAttribute("folder", Folders[i] ?? ""); root.AppendChild(child); }
            return doc;
        }
    }
    internal static class PdfWorkerBridge
    {
        internal static string CacheRootOverride;
        internal static bool ForceAppDomainForTest;
        private static readonly object gate = new object();
        private static string Digest(byte[] data) { using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", ""); }
        private static string Extract()
        {
            using (var stream = typeof(PdfWorkerBridge).Assembly.GetManifestResourceStream("WpsShared.PdfWorker.zip"))
            {
                if (stream == null) throw new InvalidOperationException("PDF 工具未打包，请重新构建加载项。");
                byte[] bytes; using (var copy = new MemoryStream()) { stream.CopyTo(copy); bytes = copy.ToArray(); }
                string folder = Path.Combine(CacheRootOverride ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "XyCabin", "PdfWorker"), Digest(bytes));
                lock (gate)
                {
                    Directory.CreateDirectory(folder);
                    using (var input = new MemoryStream(bytes)) using (var archive = new ZipArchive(input, ZipArchiveMode.Read))
                    foreach (var entry in archive.Entries)
                    {
                        if (entry.FullName != Path.GetFileName(entry.FullName)) throw new InvalidDataException("PDF 工具包含无效路径。");
                        string target = Path.Combine(folder, entry.FullName); byte[] contents;
                        using (var source = entry.Open()) using (var copy = new MemoryStream()) { source.CopyTo(copy); contents = copy.ToArray(); }
                        if (File.Exists(target) && Digest(File.ReadAllBytes(target)) == Digest(contents)) continue;
                        string temp = target + "." + Guid.NewGuid().ToString("N") + ".tmp";
                        try { File.WriteAllBytes(temp, contents); if (File.Exists(target)) File.Replace(temp, target, null); else File.Move(temp, target); }
                        finally { try { if (File.Exists(temp)) File.Delete(temp); } catch (Exception cleanup) { Trace.WriteLine("PDF 缓存临时文件清理失败：" + temp + "：" + cleanup); } }
                    }
                }
                return Path.Combine(folder, "PdfWorker.exe");
            }
        }
        private static void BridgeLog(string request, string line)
        {
            try { File.AppendAllText(request + ".bridge.log", DateTime.UtcNow.ToString("o") + " " + line + Environment.NewLine); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        private static bool IsLaunchAccessDenied(Exception error)
        {
            if (error is UnauthorizedAccessException) return true;
            var win32 = error as Win32Exception;
            return win32 != null && (win32.NativeErrorCode == 5 || win32.NativeErrorCode == 1260 || win32.NativeErrorCode == 225);
        }
        private static void PollProgress(string request, Func<bool> cancelled, Action<string, int, int, string> progress)
        {
            if (cancelled() && !File.Exists(request + ".cancel"))
            {
                try { File.WriteAllText(request + ".cancel", "cancel"); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
            string sample = request + ".cancel.progress";
            if (progress == null || !File.Exists(sample)) return;
            try
            {
                string[] fields = File.ReadAllText(sample).Split('\t');
                int done, total;
                if (fields.Length == 4 && int.TryParse(fields[1], out done) && int.TryParse(fields[2], out total))
                    progress(fields[0], done, total, fields[3]);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        private static int RunProcessWorker(ProcessStartInfo start, string request, Func<bool> cancelled, Action<string, int, int, string> progress)
        {
            using (var process = Process.Start(start))
            {
                if (process == null) throw new InvalidOperationException("未能启动 PDF 处理进程。");
                BridgeLog(request, "worker pid=" + process.Id);
                while (!process.WaitForExit(150)) PollProgress(request, cancelled, progress);
                return process.ExitCode;
            }
        }
        // Fallback when the Office/WPS host or endpoint security blocks CreateProcess(UseShellExecute=false/true)
        // with ERROR_ACCESS_DENIED. Loads PdfWorker.exe and its binding-redirect config inside a disposable
        // secondary AppDomain on an isolated STA thread so PdfSharp assemblies never enter WPS's AppDomain.
        private static int RunIsolatedAppDomain(string executable, string request, Func<bool> cancelled, Action<string, int, int, string> progress)
        {
            string workerDir = Path.GetDirectoryName(executable);
            var setup = new AppDomainSetup
            {
                ApplicationBase = workerDir,
                PrivateBinPath = workerDir,
                ConfigurationFile = executable + ".config",
                DisallowBindingRedirects = false
            };
            AppDomain domain = AppDomain.CreateDomain("XyPdfWorker-" + Guid.NewGuid().ToString("N"), null, setup);
            int code = -1;
            Exception failure = null;
            try
            {
                var thread = new Thread((ThreadStart)delegate
                {
                    try { code = domain.ExecuteAssembly(executable, new[] { request }); }
                    catch (Exception error) { failure = error; }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                while (!thread.Join(150)) PollProgress(request, cancelled, progress);
                if (failure != null) throw new InvalidOperationException("PDF 隔离域执行失败：" + failure.Message, failure);
                return code;
            }
            finally
            {
                try { AppDomain.Unload(domain); }
                catch (Exception error) { BridgeLog(request, "appdomain unload warning: " + error.GetType().Name + ": " + error.Message); }
            }
        }
        internal static string Run(PdfToolRequest job, Func<bool> cancelled, Action<string,int,int,string> progress = null, Action<int> exited = null)
        {
            string executable = Extract();
            string folder = Path.Combine(Path.GetTempPath(), "ExcelIterate-PDF-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(folder);
            string request = Path.Combine(folder, "request.xml"); job.ToXml().Save(request);
            BridgeLog(request, "starting worker exe=" + executable);
            try
            {
                if (cancelled()) return "已取消，未开始处理。";
                int exitCode;
                if (ForceAppDomainForTest)
                {
                    BridgeLog(request, "mode=appdomain-forced");
                    exitCode = RunIsolatedAppDomain(executable, request, cancelled, progress);
                }
                else
                {
                    var direct = new ProcessStartInfo(executable, "\"" + request + "\"") { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = Path.GetDirectoryName(executable) };
                    try
                    {
                        exitCode = RunProcessWorker(direct, request, cancelled, progress);
                    }
                    catch (Exception directError)
                    {
                        var win32 = directError as Win32Exception;
                        BridgeLog(request, "direct start failed: " + directError.GetType().Name + " native=" + (win32 == null ? 0 : win32.NativeErrorCode) + " hr=0x" + directError.HResult.ToString("X8") + " msg=" + directError.Message);
                        if (!IsLaunchAccessDenied(directError)) throw;
                        // Skip UseShellExecute (which fails with native=5 under WPS policy and can flash Windows Terminal);
                        // run silently in an isolated AppDomain directly.
                        BridgeLog(request, "fallback=isolated-appdomain");
                        exitCode = RunIsolatedAppDomain(executable, request, cancelled, progress);
                    }
                }
                if (exited != null) exited(exitCode);
                if (!File.Exists(request + ".result")) throw new InvalidOperationException("PDF 工具未返回结果，退出码：" + exitCode);
                var result = new XmlDocument { XmlResolver = null };
                using (var reader = XmlReader.Create(request + ".result", new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) result.Load(reader);
                var text = new StringBuilder(); int success = result.SelectNodes("/Result/Success").Count, failed = result.SelectNodes("/Result/Failure").Count;
                text.AppendLine((exitCode == 4 ? "批次已暂停。" : "") + "已生成 " + success + " 个 PDF，失败 " + failed + " 项。" + (exitCode == 3 ? "已取消。" : ""));
                foreach (XmlElement line in result.DocumentElement.ChildNodes) text.AppendLine((line.Name == "Success" ? "已保存：" : "提示：") + line.InnerText);
                text.AppendLine("诊断记录：" + folder);
                return text.ToString();
            }
            finally { Trace.WriteLine("PDF 诊断记录保留：" + folder); }
        }
    }
    // Scheme D (Frosted Sky Minimal) segmented glass tabs preserving TabControl semantics.
    internal sealed class FrostedSkyTabs : TabControl
    {
        private int hover = -1;
        private bool keyboard;
        internal FrostedSkyTabs()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DrawMode = TabDrawMode.OwnerDrawFixed;
            SizeMode = TabSizeMode.Fixed;
            Font = Ui.MakeFont(12f, FontStyle.Bold, null);
            Cursor = Cursors.Hand;
        }
        // Suppress the empty TabPage body strip so no default system-gray band appears beneath the glass tabs.
        public override Rectangle DisplayRectangle { get { return Rectangle.Empty; } }
        internal void UpdateTabMetrics()
        {
            int maxW = Ui.Px(this, 108);
            int maxH = Ui.Px(this, 36);
            foreach (TabPage page in TabPages)
            {
                page.BackColor = Ui.Canvas;
                Size measured = TextRenderer.MeasureText(page.Text ?? "", Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                maxW = Math.Max(maxW, measured.Width + Ui.Px(this, 42));
                maxH = Math.Max(maxH, measured.Height + Ui.Px(this, 18));
            }
            if (ItemSize.Width != maxW || ItemSize.Height != maxH) ItemSize = new Size(maxW, maxH);
            int pad = Math.Max(4, Ui.Px(this, 5));
            int tabBottom = TabCount > 0 && IsHandleCreated ? GetTabRect(0).Bottom : maxH + Ui.Px(this, 3);
            int stripHeight = Math.Max(maxH + pad * 2, tabBottom + pad);
            if (MinimumSize.Height != stripHeight) MinimumSize = new Size(0, stripHeight);
            if (Height != stripHeight) Height = stripHeight;
            Invalidate();
        }
        protected override void OnFontChanged(EventArgs e) { base.OnFontChanged(e); UpdateTabMetrics(); }
        protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); UpdateTabMetrics(); }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int next = -1;
            for (int i = 0; i < TabCount; i++) if (GetTabRect(i).Contains(e.Location)) { next = i; break; }
            if (hover != next) { hover = next; Invalidate(); }
        }
        protected override void OnMouseLeave(EventArgs e) { hover = -1; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { keyboard = false; base.OnMouseDown(e); Invalidate(); }
        protected override void OnEnter(EventArgs e) { keyboard = MouseButtons == MouseButtons.None; base.OnEnter(e); Invalidate(); }
        protected override void OnLeave(EventArgs e) { keyboard = false; base.OnLeave(e); Invalidate(); }
        protected override void OnKeyDown(KeyEventArgs e) { keyboard = true; base.OnKeyDown(e); Invalidate(); }
        protected override void OnSelectedIndexChanged(EventArgs e) { base.OnSelectedIndexChanged(e); Invalidate(); }
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            bool contrast = SystemInformation.HighContrast;
            g.Clear(contrast ? SystemColors.Window : Ui.Canvas);
            if (TabCount == 0) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = g.DpiX / 96f;
            Rectangle first = GetTabRect(0), last = GetTabRect(TabCount - 1);
            int pad = Math.Max(3, (int)Math.Round(4 * scale));
            var tray = new RectangleF(Math.Max(0, first.Left - pad), Math.Max(0, first.Top - pad),
                Math.Min(Width - 1, last.Right - first.Left + pad * 2), Math.Min(Height - 1, first.Height + pad * 2));
            if (tray.Width > 6 && tray.Height > 6)
            {
                using (var trayPath = Ui.RoundRect(tray, 10f * scale))
                using (var trayFill = new SolidBrush(contrast ? SystemColors.Window : Color.FromArgb(234, 241, 253)))
                using (var trayEdge = new Pen(contrast ? SystemColors.WindowText : Color.FromArgb(203, 221, 247)))
                {
                    g.FillPath(trayFill, trayPath);
                    g.DrawPath(trayEdge, trayPath);
                }
            }
            for (int i = 0; i < TabCount; i++)
            {
                Rectangle raw = GetTabRect(i);
                int inset = Math.Max(2, (int)Math.Round(2 * scale));
                Rectangle bounds = Rectangle.Inflate(raw, -inset, -1);
                if (bounds.Width < 6 || bounds.Height < 6) continue;
                bool selected = i == SelectedIndex;
                bool hovered = i == hover && Enabled;
                float radius = 8f * scale;
                Color ink;
                if (contrast)
                {
                    Color back = selected ? SystemColors.Highlight : SystemColors.Window;
                    ink = selected ? SystemColors.HighlightText : SystemColors.WindowText;
                    using (var p = Ui.RoundRect(bounds, radius))
                    using (var b = new SolidBrush(back)) g.FillPath(b, p);
                }
                else if (selected)
                {
                    ink = Color.White;
                    if (Enabled)
                    {
                        var shadow = new RectangleF(bounds.X, bounds.Y + Math.Max(1f, scale), bounds.Width, bounds.Height);
                        using (var sp = Ui.RoundRect(shadow, radius))
                        using (var sb = new SolidBrush(Color.FromArgb(40, 29, 88, 205))) g.FillPath(sb, sp);
                    }
                    using (var path = Ui.RoundRect(bounds, radius))
                    {
                        Color top = Enabled ? Color.FromArgb(60, 130, 246) : Color.FromArgb(148, 178, 226);
                        Color mid = Enabled ? Color.FromArgb(36, 99, 223) : Color.FromArgb(132, 165, 218);
                        Color bottom = Enabled ? Color.FromArgb(29, 86, 201) : Color.FromArgb(120, 154, 210);
                        using (var fill = new LinearGradientBrush(bounds, top, bottom, 90f))
                        {
                            fill.InterpolationColors = new ColorBlend
                            {
                                Colors = new[] { top, mid, bottom },
                                Positions = new[] { 0f, 0.6f, 1f }
                            };
                            g.FillPath(fill, path);
                        }
                        var saved = g.Save();
                        g.SetClip(path);
                        var sheen = new RectangleF(bounds.X, bounds.Y, bounds.Width, Math.Max(4f, bounds.Height * 0.45f));
                        using (var gloss = new LinearGradientBrush(sheen, Color.FromArgb(56, 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                            g.FillRectangle(gloss, sheen);
                        g.Restore(saved);
                        var inner = new RectangleF(bounds.X + 1f, bounds.Y + 1f, bounds.Width - 2f, bounds.Height - 2f);
                        if (inner.Width > 2 && inner.Height > 2)
                            using (var ip = Ui.RoundRect(inner, Math.Max(1f, radius - 1f)))
                            using (var rim = new Pen(Color.FromArgb(100, 255, 255, 255))) g.DrawPath(rim, ip);
                        using (var edge = new Pen(Enabled ? Color.FromArgb(26, 77, 181) : Color.FromArgb(140, 170, 218)))
                            g.DrawPath(edge, path);
                    }
                }
                else
                {
                    ink = !Enabled ? Ui.DisabledInk : hovered ? Ui.Blue : Color.FromArgb(54, 86, 140);
                    if (hovered)
                    {
                        using (var path = Ui.RoundRect(bounds, radius))
                        using (var fill = new SolidBrush(Color.FromArgb(218, 255, 255, 255)))
                            g.FillPath(fill, path);
                    }
                }
                TextRenderer.DrawText(g, TabPages[i].Text, Font, bounds, ink,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                if (selected && Focused && (keyboard || contrast) && bounds.Width > 10 && bounds.Height > 10)
                    using (var ring = Ui.RoundRect(Rectangle.Inflate(bounds, -3, -3), Math.Max(2f, radius - 3f)))
                    using (var pen = new Pen(ink, Math.Max(1f, scale))) g.DrawPath(pen, ring);
            }
        }
    }
    internal sealed class PdfToolsForm : Form, IDialogDefaultLayout
    {
        internal static string PreferencesRootOverride;
        private string mode;
        private readonly bool conversionWindow;
        private readonly UiTaskProgress progress = new UiTaskProgress { Name = "pdfTaskProgress" };
        private readonly PdfFileSelection selection = new PdfFileSelection();
        private readonly ListBox files = new ListBox { Name = "pdfFiles", Dock = DockStyle.Fill, HorizontalScrollbar = true, SelectionMode = SelectionMode.MultiExtended };
        private readonly TextBox output = new TextBox { Name = "pdfOutput", Anchor = AnchorStyles.Left | AnchorStyles.Right, ReadOnly = false };
        private readonly RoundedButton browseOutput = Ui.Button("浏览…", 88);
        private string lastOutputDirectory;
        private readonly TextBox watermark = new TextBox { Name = "watermarkText", Text = "内部资料", Width = 180, MaxLength = 200 };
        private readonly TextBox ranges = new TextBox { Name = "pdfRanges", Width = 200 }, currentRanges = new TextBox { Name = "currentPdfRanges", Width = 160 };
        private readonly NumericUpDown opacity = Number("watermarkOpacity", 1, 100, 20), size = Number("watermarkSize", 8, 144, 48), angle = Number("watermarkAngle", -180, 180, -35);
        private readonly ComboBox layoutChoice = Choice("watermarkLayout", new[] { "居中", "平铺" });
        private readonly ComboBox scope = Choice("currentScope", CurrentScopes());
        private readonly ComboBox conversion = Choice("conversionOutput", new[] { "分别输出 PDF", "转换后合并为一个 PDF" });
        private readonly TextBox log = new TextBox { Name = "pdfLog", Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false };
        private readonly UiToggleSwitch recursive = new UiToggleSwitch { Name = "pdfRecursive", Text = "包含子文件夹" };
        private readonly CheckBox preserve = new UiCheckOption { Name = "pdfPreserveFolders", Text = "保留来源子目录结构", AutoSize = true, Checked = true };
        private readonly FlowLayoutPanel toolbar = Ui.ActionBar(), options = Ui.ActionBar(), extensionsBar = Ui.ActionBar();
        private Label sourceCaption;
        private readonly FrostedSkyTabs tabs = new FrostedSkyTabs { Name = "pdfModes", Dock = DockStyle.Top };
        private readonly List<Control> editing = new List<Control>();
        private readonly List<RoundedButton> glassButtons = new List<RoundedButton>();
        private readonly RoundedButton run = Ui.Button("开始处理", 124), cancel = Ui.Button("取消处理", 114), openButton = Ui.Button("打开输出目录", 142), colorButton = Ui.Button("水印颜色…", 124);
        private readonly HashSet<string> selectedExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool hasExtensionPreference, building, preview;
        private string currentName = "当前文档（执行时绑定）";
        private int watermarkColor = 0x808080;
        private volatile bool cancellation;
        private bool working;
        internal Func<PdfToolRequest, string> ExportCurrent;
        internal Action CloseCurrent;
        internal Func<string> BindCurrent;
        internal string Mode { get { return mode; } }
        public Size MeasureDefaultClient() { PerformLayout(); return new Size(DialogSizing.LogicalClient(this).Width, 700); }
        private static string[] CurrentScopes()
        {
#if WPS_WORD
            return new[] { "整篇文档", "指定页码范围" };
#else
            return new[] { "整个工作簿", "打开窗口时的工作表", "打开窗口时的选中区域" };
#endif
        }
        private static ComboBox Choice(string name, string[] values)
        { var box = new ComboBox { Name = name, Width = 220, DropDownStyle = ComboBoxStyle.DropDownList }; box.Items.AddRange(values); box.SelectedIndex = 0; return box; }
        private static NumericUpDown Number(string name, int min, int max, int value)
        { return new UiNumber { Name = name, Minimum = min, Maximum = max, Value = value, Width = 66 }; }
        internal void SetCurrentSource(string name) { currentName = name; RefreshFiles(); }
        internal void ShowCurrentError(string message) { log.Text = "当前文档未绑定：" + message + "\r\n仍可切换到批量文件。"; }
        internal void SetPreview()
        {
            preview = true;
            selection.Sources.Add(new PdfSource { Path = conversionWindow ? @"C:\示例资料\年度报告.docx" : @"C:\示例资料\年度报告.pdf", Folder = "示例资料" });
            selection.Sources.Add(new PdfSource { Path = conversionWindow ? @"C:\示例资料\附件.xlsx" : @"C:\示例资料\报告附件.pdf", Folder = "示例资料" });
            currentName = @"C:\示例资料\当前文档";
            selectedExtensions.Clear(); hasExtensionPreference = false; RebuildExtensions(); RefreshFiles();
            log.Text = "尺寸预览：不读取或处理文件。\r\n保留源文件，同名自动编号。";
        }
        internal static string Title(string value) { return value == "current" || value == "convert" ? "转为 PDF" : "编辑 PDF"; }
        internal void SelectMode(string operation)
        {
            if (working) return;
            int index = conversionWindow ? (operation == "current" ? 0 : 1) : operation == "split" ? 1 : operation == "merge" ? 2 : 0;
            tabs.SelectedIndex = index;
        }
        internal PdfToolsForm(string operation)
        {
            mode = operation; conversionWindow = mode == "current" || mode == "convert"; Text = Title(mode);
            // Keep legacy IDs and their independent preview/size customizations.
            DialogSizing.Prepare(this, "file.pdf." + operation, "document", Ui.Blue);
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 9 };
            root.SuspendLayout();
            for (int i = 0; i < 9; i++) root.RowStyles.Add(new RowStyle(i == 3 || i == 6 ? SizeType.Percent : SizeType.AutoSize, i == 3 ? 55 : i == 6 ? 45 : 0));
            foreach (string name in conversionWindow ? new[] { "当前文档", "批量文件" } : new[] { "添加水印", "拆分", "合并" })
                tabs.TabPages.Add(new TabPage(name) { BackColor = Ui.Canvas });
            tabs.SelectedIndex = conversionWindow ? (mode == "current" ? 0 : 1) : mode == "split" ? 1 : mode == "merge" ? 2 : 0;
            tabs.Margin = new Padding(0, 0, 0, 8); root.Controls.Add(tabs, 0, 0); editing.Add(tabs);
            toolbar.AutoSize = true;
            AddButton(toolbar, "添加文件", AddFiles, 124); AddButton(toolbar, "添加文件夹", AddFolder, 140);
            var fileMenu = new ContextMenuStrip();
            fileMenu.Items.Add("复制完整路径", null, delegate { try { if (files.SelectedItem is PdfSource) Clipboard.SetText(((PdfSource)files.SelectedItem).Path); } catch (Exception e) { log.AppendText(e.Message + "\r\n"); } });
            fileMenu.Items.Add("按名称排序", null, delegate { if (!working) { selection.Sources.Sort((a, b) => StringComparer.OrdinalIgnoreCase.Compare(a.Path, b.Path)); RefreshFiles(); } });
            fileMenu.Items.Add(new ToolStripSeparator());
            fileMenu.Items.Add("上移", null, delegate { if (!working) MoveFile(-1); });
            fileMenu.Items.Add("下移", null, delegate { if (!working) MoveFile(1); });
            fileMenu.Items.Add("移除所选", null, delegate { if (!working) { foreach (var item in files.SelectedItems.Cast<PdfSource>().ToArray()) selection.Remove(item); RebuildExtensions(); RefreshFiles(); } });
            fileMenu.Items.Add("清空列表", null, delegate { if (!working) { selection.Clear(); RebuildExtensions(); RefreshFiles(); } });
            files.ContextMenuStrip = fileMenu; Disposed += delegate { fileMenu.Dispose(); };
            recursive.Margin = new Padding(8, 0, 8, 8);
            toolbar.Controls.Add(recursive); root.Controls.Add(toolbar, 0, 1); editing.Add(toolbar);
            extensionsBar.AutoSize = true; root.Controls.Add(extensionsBar, 0, 2); editing.Add(extensionsBar);
            root.Controls.Add(CompactCard(files, "来源文件", out sourceCaption), 0, 3); editing.Add(files);
            var destination = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, ColumnCount = 3, Padding = new Padding(0, 4, 0, 4) };
            destination.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            destination.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            destination.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var outputLabel = Ui.Label("本次输出目录", 10, false);
            outputLabel.AutoSize = true; outputLabel.AutoEllipsis = false; outputLabel.Dock = DockStyle.None; outputLabel.Anchor = AnchorStyles.Left; outputLabel.Margin = new Padding(0, 0, 8, 0);
            output.Margin = new Padding(0, 2, 8, 2);
            Ui.SetCueBanner(output, "每次处理时选择目录");
            browseOutput.Name = "pdfBrowseOutput";
            browseOutput.Margin = new Padding(0, 2, 0, 2);
            Ui.StyleFrostedGlass(browseOutput, false);
            browseOutput.Font = Ui.MakeFont(9.5f, FontStyle.Bold, browseOutput.Font);
            browseOutput.Click += delegate { PickOutputFolder(); };
            destination.Controls.Add(outputLabel, 0, 0);
            destination.Controls.Add(output, 1, 0);
            destination.Controls.Add(browseOutput, 2, 0);
            Ui.AlignRow(destination);
            root.Controls.Add(destination, 0, 4);
            editing.Add(output); editing.Add(browseOutput);
            options.AutoSize = true; root.Controls.Add(options, 0, 5); editing.Add(options);
            Label resultCaption;
            root.Controls.Add(CompactCard(log, "处理结果（保留源文件，同名自动编号）", out resultCaption), 0, 6);
            var actions = Ui.ActionBar(); actions.AutoSize = true;
            Ui.StyleFrostedGlass(run, true); Ui.StyleFrostedGlass(cancel, false); Ui.StyleFrostedGlass(openButton, false); Ui.StyleFrostedGlass(colorButton, false);
            glassButtons.Add(run); glassButtons.Add(cancel); glassButtons.Add(openButton); glassButtons.Add(colorButton);
            cancel.Enabled = false;
            run.Click += delegate { Start(); }; cancel.Click += delegate { cancellation = true; cancel.Enabled = false; log.AppendText("正在取消，等待当前处理结束…\r\n"); };
            openButton.Click += delegate { OpenOutputFolder(); };
            actions.Controls.Add(run); actions.Controls.Add(cancel); actions.Controls.Add(openButton); root.Controls.Add(progress, 0, 7); root.Controls.Add(actions, 0, 8);
            LoadPreferences();
            tabs.Selecting += delegate(object sender, TabControlCancelEventArgs e) { if (working) e.Cancel = true; };
            tabs.SelectedIndexChanged += delegate {
                mode = conversionWindow ? (tabs.SelectedIndex == 0 ? "current" : "convert") : new[] { "watermark", "split", "merge" }[tabs.SelectedIndex];
                log.Text = mode == "current" ? "当前文档：点击开始后保存并导出绑定文档。" : "已切换任务，请点击开始执行。";
                if (mode == "current" && ExportCurrent == null && BindCurrent != null) try { SetCurrentSource(BindCurrent()); } catch (Exception e) { log.Text = "绑定当前文档失败：" + e.Message; }
                RenderMode();
            };
            recursive.CheckedChanged += delegate { if (!building && selection.Inputs.Count > 0) Scan(); };
            conversion.SelectedIndexChanged += delegate { preserve.Visible = conversion.SelectedIndex == 0; };
            scope.SelectedIndexChanged += delegate { currentRanges.Enabled = scope.SelectedIndex == 1; };
            colorButton.Click += delegate { int? value = HostDialogService.PickColor(this, watermarkColor); if (value.HasValue) { watermarkColor = value.Value; colorButton.Text = "颜色 #" + watermarkColor.ToString("X6"); FitControls(); } };
            FormClosing += delegate(object sender, FormClosingEventArgs e) { if (working) { cancellation = true; if (e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; log.AppendText("正在取消，请等待处理结束后关闭窗口。\r\n"); } } else SavePreferences(); };
            Disposed += delegate { cancellation = true; if (CloseCurrent != null) { CloseCurrent(); CloseCurrent = null; } };
            KeyPreview = true; KeyDown += delegate(object sender, KeyEventArgs e) { if (e.KeyCode == Keys.Escape) { if (working) cancellation = true; else Close(); e.Handled = true; } };
            Load += delegate { FitControls(); };
            Shown += delegate { if (!log.IsDisposed) { log.SelectionStart = 0; log.SelectionLength = 0; } };
            FontChanged += delegate { FitControls(); };
            DpiChanged += delegate { FitControls(); };
            foreach (Control item in new Control[] { run, cancel, openButton, colorButton, browseOutput, recursive, conversion, scope, layoutChoice })
                item.FontChanged += delegate { FitControls(); };
            RenderMode();
            root.ResumeLayout(false);
            Controls.Add(root);
        }
        private void PickOutputFolder()
        {
            if (working) return;
            string selected = HostDialogService.Folder(this, "选择 PDF 输出目录", true);
            if (!string.IsNullOrEmpty(selected))
            {
                output.Text = selected;
                lastOutputDirectory = selected;
            }
        }
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern int SHParseDisplayName(string pszName, IntPtr pbc, out IntPtr ppidl, uint sfgaoIn, out uint psfgaoOut);
        [DllImport("shell32.dll")]
        private static extern int SHOpenFolderAndSelectItems(IntPtr pidlFolder, uint cidl, IntPtr apidl, uint dwFlags);
        [DllImport("shell32.dll")]
        private static extern void ILFree(IntPtr pidl);

        internal static bool TryParseFolderPidl(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder)) return false;
            IntPtr pidl = IntPtr.Zero;
            try
            {
                uint attrs;
                return SHParseDisplayName(Path.GetFullPath(folder), IntPtr.Zero, out pidl, 0, out attrs) == 0 && pidl != IntPtr.Zero;
            }
            catch { return false; }
            finally { if (pidl != IntPtr.Zero) ILFree(pidl); }
        }

        // Open output folder via out-of-process Windows Shell RPC/COM (no child process creation from WPS),
        // falling back to Process.Start only if both shell services are unavailable.
        internal static bool OpenFolderInExplorer(string folder, out string error)
        {
            error = null;
            string fullPath = Path.GetFullPath(folder);
            IntPtr pidl = IntPtr.Zero;
            try
            {
                uint attrs;
                if (SHParseDisplayName(fullPath, IntPtr.Zero, out pidl, 0, out attrs) == 0 && pidl != IntPtr.Zero)
                {
                    if (SHOpenFolderAndSelectItems(pidl, 0, IntPtr.Zero, 0) == 0) return true;
                }
            }
            catch (Exception ex) { error = ex.Message; }
            finally { if (pidl != IntPtr.Zero) ILFree(pidl); }

            object shell = null;
            try
            {
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType != null)
                {
                    shell = Activator.CreateInstance(shellType);
                    ((dynamic)shell).Open(fullPath);
                    return true;
                }
            }
            catch (Exception ex) { error = ex.Message; }
            finally { if (shell != null && Marshal.IsComObject(shell)) Marshal.ReleaseComObject(shell); }

            try
            {
                Process.Start(new ProcessStartInfo(fullPath) { UseShellExecute = true });
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private void OpenOutputFolder()
        {
            try
            {
                string folder = (output.Text ?? "").Trim();
                if (folder.Length == 0 || !Directory.Exists(folder)) folder = lastOutputDirectory;
                if (!string.IsNullOrEmpty(folder) && Directory.Exists(folder))
                {
                    string openError;
                    if (!OpenFolderInExplorer(folder, out openError))
                        log.AppendText("无法自动打开输出目录（" + openError + "），请手动打开：" + folder + "\r\n");
                }
                else
                    log.AppendText("尚未选择或生成输出目录。\r\n");
            }
            catch (Exception e) { log.AppendText(e.Message + "\r\n"); }
        }
        private void RenderMode()
        {
            options.SuspendLayout();
            // Reparent retained input controls before disposing their old wrappers.
            foreach (Control control in new Control[] { watermark, opacity, size, angle, layoutChoice, colorButton, ranges, scope, currentRanges, conversion, preserve }) if (control.Parent != null) control.Parent.Controls.Remove(control);
            foreach (Control old in options.Controls.Cast<Control>().ToArray()) old.Dispose();
            options.Controls.Clear();
            toolbar.Visible = extensionsBar.Visible = mode != "current";
            if (mode == "current")
            {
                options.Controls.Add(Ui.Grip(scope, "导出范围"));
#if WPS_WORD
                options.Controls.Add(Ui.Grip(currentRanges, "页码（如 1-3,5）")); currentRanges.Enabled = scope.SelectedIndex == 1;
#endif
            }
            else if (mode == "convert")
            { options.Controls.Add(conversion); options.Controls.Add(preserve); preserve.Visible = conversion.SelectedIndex == 0; }
            else if (mode == "watermark")
            {
                options.Controls.Add(Ui.Grip(watermark, "文字")); options.Controls.Add(Ui.Grip(opacity, "不透明度 %")); options.Controls.Add(Ui.Grip(size, "字号")); options.Controls.Add(Ui.Grip(angle, "角度 °")); options.Controls.Add(layoutChoice); options.Controls.Add(colorButton); options.Controls.Add(preserve); preserve.Visible = true;
            }
            else if (mode == "split") { options.Controls.Add(Ui.Grip(ranges, "拆分范围（如 1-3,4-6，留空逐页）")); options.Controls.Add(preserve); preserve.Visible = true; }
            options.ResumeLayout(true); FitControls(); RefreshFiles();
        }
        private void FitControls()
        {
            if (IsDisposed) return;
            tabs.UpdateTabMetrics();
            int alignedHeight = 0;
            foreach (var button in glassButtons)
            {
                if (button.IsDisposed) continue;
                Ui.FitButtonWidth(button, 110, 28);
                float scale = Ui.EffectiveScale(button, 10.5f);
                int btnHeight = Math.Max((int)Math.Round(38 * scale), button.Font.Height + (int)Math.Round(16 * scale));
                if (!button.InlineEditor && button.Height < btnHeight) button.Height = btnHeight;
                if (button.Parent == toolbar) alignedHeight = Math.Max(alignedHeight, button.Height);
            }
            if (alignedHeight > 0) recursive.SyncMetrics(alignedHeight);
            Ui.FitButtonWidth(browseOutput, 88, 24);
            Ui.FitComboWidth(conversion, 200);
            Ui.FitComboWidth(scope, 180);
            Ui.FitComboWidth(layoutChoice, 104);
        }
        private void AddButton(FlowLayoutPanel bar, string text, Action action, int width = 110)
        {
            var button = Ui.Button(text, width);
            button.Margin = new Padding(0, 0, 8, 8);
            Ui.StyleFrostedGlass(button, false);
            button.TextAlign = ContentAlignment.MiddleCenter;
            button.AutoEllipsis = false;
            button.FontChanged += delegate { FitControls(); };
            glassButtons.Add(button);
            button.Click += delegate { action(); }; bar.Controls.Add(button);
        }
        private static Control CompactCard(Control content, string title, out Label caption)
        {
            var card = Ui.Card(content, title, Ui.Blue); card.Padding = new Padding(8); card.Margin = new Padding(0, 0, 0, 6);
            var table = (TableLayoutPanel)card.Controls[0];
            table.RowStyles[0].Height = 28;
            caption = table.GetControlFromPosition(0, 0) as Label;
            return card;
        }
        private void AddFiles()
        {
            string[] paths = HostDialogService.OpenFiles(this, "所有文件 (*.*)|*.*");
            if (paths == null || paths.Length == 0) return;
            foreach (string path in paths) selection.AddInput(path);
            Scan();
        }
        private void AddFolder()
        { string path = HostDialogService.Folder(this, "选择来源文件夹", false); if (path != null) { selection.AddInput(path); Scan(); } }
        private void Scan()
        {
            if (working || preview || DialogPreviewFactory.IsPreview(this)) return;
            bool include = recursive.Checked; SetWorking(true); progress.Begin("扫描文件夹"); cancellation = false; log.Text = "正在扫描…\r\n";
            // Native Office/WPS message loops may have no WinForms synchronization context.
            // Create the handle here on the owner thread before starting asynchronous work.
            IntPtr ownerHandle = Handle;
            var worker = new BackgroundWorker();
            worker.DoWork += delegate(object sender, DoWorkEventArgs e) { var warnings = new List<string>(); var result = selection.Scan(include, () => cancellation, warnings); e.Result = new object[] { result, warnings }; };
            worker.RunWorkerCompleted += delegate(object sender, RunWorkerCompletedEventArgs e)
            {
                worker.Dispose(); CompleteOnUi(delegate {
                if (e.Error == null && !cancellation)
                { var result = (object[])e.Result; selection.Commit((List<PdfSource>)result[0]); log.Text = string.Join("\r\n", (List<string>)result[1]); RebuildExtensions(); }
                else log.Text = e.Error is OperationCanceledException || cancellation ? "扫描已取消，保留上次清单。" : "扫描失败：" + e.Error.Message;
                progress.End(e.Error != null || cancellation ? "扫描已停止" : "扫描完成", e.Error != null || cancellation);
                SetWorking(false); RefreshFiles();
                });
            };
            worker.RunWorkerAsync();
        }
        private void CompleteOnUi(Action completion)
        {
            if (IsDisposed || Disposing || !IsHandleCreated) return;
            try
            {
                BeginInvoke(new MethodInvoker(delegate {
                    if (IsDisposed || Disposing) return;
                    try { completion(); }
                    catch (Exception error)
                    {
                        Trace.WriteLine("PDF 界面更新失败：" + error);
                        log.Text = "界面更新失败：" + error.Message;
                        SetWorking(false);
                    }
                }));
            }
            catch (InvalidOperationException error)
            {
                // A queued completion may race with window disposal or host shutdown.
                if (!IsDisposed && !Disposing && IsHandleCreated) Trace.WriteLine("PDF 回调投递失败：" + error);
            }
        }
        private void RebuildExtensions()
        {
            building = true;
            foreach (Control control in extensionsBar.Controls.Cast<Control>().ToArray()) control.Dispose();
            extensionsBar.Controls.Clear();
            foreach (var group in selection.Sources.GroupBy(s => Path.GetExtension(s.Path).ToLowerInvariant()).OrderBy(g => g.Key))
            {
                string ext = group.Key; bool supported = PdfFileSelection.Supported("file" + ext, conversionWindow);
                if (!hasExtensionPreference && supported) selectedExtensions.Add(ext);
                var check = new UiCheckOption { AutoSize = true, Text = (ext.Length == 0 ? "无后缀" : ext.TrimStart('.')) + "（" + group.Count() + "）" + (supported ? "" : " 不支持"), Checked = supported && selectedExtensions.Contains(ext), Enabled = supported, Tag = ext };
                check.CheckedChanged += delegate { if (building) return; hasExtensionPreference = true; if (check.Checked) selectedExtensions.Add(ext); else selectedExtensions.Remove(ext); RefreshFiles(); };
                extensionsBar.Controls.Add(check);
            }
            building = false;
        }
        private void RefreshFiles()
        {
            string[] selected = files.SelectedItems.Cast<object>().OfType<PdfSource>().Select(s => s.Path).ToArray();
            files.BeginUpdate(); files.Items.Clear();
            if (mode == "current") files.Items.Add(currentName);
            else foreach (var source in selection.Tasks(selectedExtensions, conversionWindow)) files.Items.Add(source);
            for (int i = 0; i < files.Items.Count; i++) { var source = files.Items[i] as PdfSource; if (source != null && selected.Contains(source.Path, StringComparer.OrdinalIgnoreCase)) files.SetSelected(i, true); }
            files.EndUpdate();
            if (sourceCaption != null)
                sourceCaption.Text = mode == "current"
                    ? "来源文件"
                    : "来源文件（共 " + selection.Sources.Count + " 项，参与 " + files.Items.Count + " 项；右键排序或移除）";
            run.Enabled = !working && (mode == "current" || files.Items.Count >= (mode == "merge" ? 2 : 1));
        }
        private void MoveFile(int direction)
        {
            if (files.SelectedIndices.Count != 1) return;
            int index = files.SelectedIndex, target = index + direction;
            if (target < 0 || target >= files.Items.Count) return;
            var source = (PdfSource)files.Items[index]; var neighbor = (PdfSource)files.Items[target];
            int a = selection.Sources.IndexOf(source), b = selection.Sources.IndexOf(neighbor);
            selection.Sources[a] = neighbor; selection.Sources[b] = source; RefreshFiles(); files.SelectedItem = source;
        }
        private void SetWorking(bool value)
        { working = value; foreach (var control in editing) control.Enabled = !value; cancel.Enabled = value; RefreshFiles(); }
        private string PreferencesPath { get { return Path.Combine(PreferencesRootOverride ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "XyCabin"), typeof(PdfToolsForm).Namespace, "pdf-" + (conversionWindow ? "convert" : "edit") + "-preferences.xml"); } }
        private void LoadPreferences()
        {
            if (DialogPreviewFactory.IsConstructing) return;
            try
            {
                if (!File.Exists(PreferencesPath)) return;
                var xml = new XmlDocument { XmlResolver = null };
                using (var reader = XmlReader.Create(PreferencesPath, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) xml.Load(reader);
                if (xml.DocumentElement.Name != "PdfPreferences" || xml.DocumentElement.GetAttribute("version") != "1") return;
                recursive.Checked = xml.DocumentElement.GetAttribute("recursive") == "true"; preserve.Checked = xml.DocumentElement.GetAttribute("preserve") != "false";
                hasExtensionPreference = xml.DocumentElement.GetAttribute("extensionsSet") == "true";
                foreach (XmlElement item in xml.SelectNodes("/PdfPreferences/Extension")) selectedExtensions.Add(item.InnerText);
            }
            catch (Exception e) { log.Text = "偏好读取失败，使用默认值：" + e.Message; }
        }
        private void SavePreferences()
        {
            if (preview || DialogPreviewFactory.IsPreview(this)) return;
            string temp = PreferencesPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(PreferencesPath));
                var xml = new XmlDocument(); var root = xml.CreateElement("PdfPreferences"); xml.AppendChild(root);
                root.SetAttribute("version", "1"); root.SetAttribute("recursive", recursive.Checked ? "true" : "false"); root.SetAttribute("preserve", preserve.Checked ? "true" : "false"); root.SetAttribute("extensionsSet", hasExtensionPreference ? "true" : "false");
                foreach (string ext in selectedExtensions.OrderBy(s => s)) { var item = xml.CreateElement("Extension"); item.InnerText = ext; root.AppendChild(item); }
                xml.Save(temp); if (File.Exists(PreferencesPath)) File.Replace(temp, PreferencesPath, null); else File.Move(temp, PreferencesPath);
            }
            catch (Exception e) { System.Diagnostics.Trace.WriteLine("PDF 偏好保存失败：" + e); }
            finally { try { if (File.Exists(temp)) File.Delete(temp); } catch (Exception e) { System.Diagnostics.Trace.WriteLine(e); } }
        }
        private void Start()
        {
            if (working || preview || DialogPreviewFactory.IsPreview(this)) return;
            if (mode == "current" && ExportCurrent == null)
            {
                try { if (BindCurrent != null) SetCurrentSource(BindCurrent()); }
                catch (Exception e) { log.Text = "绑定当前文档失败：" + e.Message; return; }
                if (ExportCurrent == null) { log.Text = "请从 Word／Excel 加载项打开；当前入口未绑定用户文档。"; return; }
            }
            var tasks = selection.Tasks(selectedExtensions, conversionWindow);
            if (mode != "current" && tasks.Length < (mode == "merge" ? 2 : 1)) { log.Text = "没有足够的参与文件，请检查后缀筛选。"; return; }
            if (mode == "watermark" && string.IsNullOrWhiteSpace(watermark.Text)) { log.Text = "请输入水印文字。"; return; }
#if WPS_WORD
            if (mode == "current" && scope.SelectedIndex == 1 && string.IsNullOrWhiteSpace(currentRanges.Text)) { log.Text = "请输入要导出的页码范围。"; return; }
#endif
            string configured = (output.Text ?? "").Trim();
            string selected;
            if (configured.Length > 0)
            {
                if (!Directory.Exists(configured))
                {
                    log.Text = "输出目录不存在，请重新点击“浏览…”选择或清空后在执行时选择：" + configured;
                    return;
                }
                selected = Path.GetFullPath(configured);
            }
            else
            {
                selected = HostDialogService.Folder(this, "选择本次 PDF 输出文件夹", true);
                if (selected == null) return;
            }
            lastOutputDirectory = selected;
            selection.OutputFolders.Add(selected);
            var request = new PdfToolRequest { Mode = mode == "convert" && conversion.SelectedIndex == 1 ? "convertmerge" : mode, Files = tasks.Select(s => s.Path).ToArray(), Folders = preserve.Checked && mode != "current" && mode != "merge" && !(mode == "convert" && conversion.SelectedIndex == 1) ? tasks.Select(s => s.Folder).ToArray() : null, Output = selected, Text = watermark.Text, Ranges = mode == "current" ? currentRanges.Text : ranges.Text, Opacity = opacity.Value, Size = size.Value, Angle = angle.Value, Color = watermarkColor.ToString("X6"), Layout = layoutChoice.SelectedIndex == 1 ? "tile" : "center" };
#if WPS_WORD
            request.Scope = "document"; if (mode == "current" && scope.SelectedIndex == 0) request.Ranges = "";
#else
            request.Scope = new[] { "book", "sheet", "selection" }[scope.SelectedIndex];
#endif
            SetWorking(true); cancellation = false; log.Text = "正在处理，请稍候…\r\n"; string scratch = null;
            int exitCode = -1;
            progress.Begin(mode == "current" ? "导出当前文档" : "准备 PDF 文件");
            IntPtr ownerHandle = Handle;
            try
            {
                if (mode == "current")
                {
                    scratch = ExportCurrent(request);
                    if (request.Mode != "publish" || request.Files == null || request.Files.Length != 1 ||
                        !string.Equals(Path.GetExtension(request.Files[0]), ".pdf", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("当前文档未生成有效的 PDF，已停止；请重新打开导出窗口。");
                }
            }
            catch (Exception error) { progress.End("未完成导出", true); SetWorking(false); log.Text = "已停止：" + error.Message; return; }
            var worker = new BackgroundWorker();
            worker.DoWork += delegate(object sender, DoWorkEventArgs e)
            {
                string cleanup = "";
                try { e.Result = PdfWorkerBridge.Run(request, () => cancellation, progress.Report, code => exitCode = code); }
                finally { if (scratch != null) try { Directory.Delete(scratch, true); } catch (Exception error) { cleanup = "临时目录清理失败：" + scratch + "：" + error.Message; System.Diagnostics.Trace.WriteLine(cleanup); } }
                if (cleanup.Length > 0) e.Result = Convert.ToString(e.Result) + "\r\n" + cleanup;
            };
            worker.RunWorkerCompleted += delegate(object sender, RunWorkerCompletedEventArgs e)
            {
                worker.Dispose(); CompleteOnUi(delegate {
                bool stopped = exitCode != 0 || e.Error != null;
                progress.End(!stopped ? "PDF 处理完成" : cancellation || exitCode == 3 ? "已取消" : "请核对处理结果", stopped);
                if (e.Error != null) Connect.Log("PDF 处理异常：" + e.Error);
                log.Text = e.Error == null ? Convert.ToString(e.Result) : "处理失败：" + e.Error.Message;
                foreach (string line in log.Lines) if (line.StartsWith("已保存：")) selection.Generated.Add(line.Substring(4));
                SetWorking(false);
                });
            };
            worker.RunWorkerAsync();
        }
    }
}
