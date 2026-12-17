using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;

// Offline production-form and embedded-worker test. Does not connect to Office/WPS.
internal static class PdfToolsProbe
{
    private const BindingFlags Any = BindingFlags.Static | BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic;
    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            Application.EnableVisualStyles();
            Assembly assembly = Assembly.LoadFrom(Path.GetFullPath(args[0]));
            string output = Path.GetFullPath(args[1]); Directory.CreateDirectory(output);
            string ns = assembly.GetType("WordUpdater.PdfToolsForm", false) != null ? "WordUpdater" : "Excel_Iterate";
            Type factory = assembly.GetType(ns + ".DialogPreviewFactory", true);
            foreach (string mode in new[] { "current", "convert", "watermark", "split", "merge" })
            {
                string id = "file.pdf." + mode;
                using (var form = (Form)factory.GetMethod("CreateProgramDefault", Any).Invoke(null, new object[] { id }))
                {
                    if (!form.ShowInTaskbar) throw new Exception("Unexpected tool window style: " + id);
                    form.StartPosition = FormStartPosition.Manual; form.Location = new Point(-20000, -20000);
                    form.Show(); Application.DoEvents(); form.PerformLayout();
                    var tabs = (TabControl)form.Controls.Find("pdfModes", true).Single();
                    if (tabs.TabCount != (mode == "current" || mode == "convert" ? 2 : 3)) throw new Exception("Incorrect mode tabs");
                    if (tabs.Height < 40) throw new Exception("Frosted tabs height too small: " + tabs.Height);
                    var toolbar = (FlowLayoutPanel)assembly.GetType(ns + ".PdfToolsForm").GetField("toolbar", Any).GetValue(form);
                    string[] removed = { "移除", "清空", "上移", "下移" };
                    foreach (Control item in toolbar.Controls)
                        if (item is Button && removed.Contains(item.Text)) throw new Exception("Removed toolbar button still present: " + item.Text);
                    var toggle = form.Controls.Find("pdfRecursive", true).Single();
                    if (toggle.GetType().Name != "UiToggleSwitch") throw new Exception("Expected UiToggleSwitch for pdfRecursive, got: " + toggle.GetType().Name);
                    if (mode != "current")
                    {
                        var addFile = toolbar.Controls.OfType<Button>().First();
                        int deltaY = Math.Abs((addFile.Top + addFile.Height / 2) - (toggle.Top + toggle.Height / 2));
                        if (deltaY > 2) throw new Exception("Toggle switch not vertically aligned with toolbar buttons: deltaY=" + deltaY);
                    }
                    var browse = form.Controls.Find("pdfBrowseOutput", true).OfType<Button>().Single();
                    if (!browse.Visible || browse.Text != "浏览…") throw new Exception("Output folder browse control invalid");
                    using (var liveForm = (Form)Activator.CreateInstance(assembly.GetType(ns + ".PdfToolsForm", true), Any, null, new object[] { mode }, null))
                    {
                        var liveOutput = liveForm.Controls.Find("pdfOutput", true).OfType<TextBox>().Single();
                        var liveBrowse = liveForm.Controls.Find("pdfBrowseOutput", true).OfType<Button>().Single();
                        if (liveOutput.ReadOnly || !liveBrowse.Enabled || liveBrowse.Text != "浏览…")
                            throw new Exception("Live PdfToolsForm output folder control invalid");
                    }
                    if (assembly.GetType(ns + ".PdfToolsForm").GetField("hint", Any) != null) throw new Exception("Redundant top hint field still exists");
                    foreach (ComboBox combo in new[] { "conversionOutput", "currentScope", "watermarkLayout" }.SelectMany(n => form.Controls.Find(n, true)).OfType<ComboBox>())
                    {
                        int maxItem = combo.Items.Cast<object>().Max(v => TextRenderer.MeasureText(combo.GetItemText(v), combo.Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width);
                        if (combo.Width < maxItem + SystemInformation.VerticalScrollBarWidth + 8) throw new Exception("ComboBox clipped: " + combo.Name + " width=" + combo.Width + " text=" + maxItem);
                    }
                    var ranges = (TextBox)assembly.GetType(ns + ".PdfToolsForm").GetField("ranges", Any).GetValue(form);
                    ranges.Text = "1-3";
                    int original = tabs.SelectedIndex;
                    for (int i = 0; i < tabs.TabCount; i++) { tabs.SelectedIndex = i; Application.DoEvents(); }
                    tabs.SelectedIndex = original; Application.DoEvents();
                    if (ranges.Text != "1-3" || ranges.IsDisposed) throw new Exception("Tab switch discarded split settings");
                    var type = form.GetType();
                    type.GetMethod("SetWorking", Any).Invoke(form, new object[] { true });
                    tabs.SelectedIndex = (original + 1) % tabs.TabCount;
                    if (tabs.SelectedIndex != original) throw new Exception("Mode switched while busy");
                    type.GetMethod("SetWorking", Any).Invoke(form, new object[] { false });
                    foreach (Size size in new[] { new Size(960, 700), new Size(800, 600) })
                    {
                        form.ClientSize = size; form.PerformLayout(); Application.DoEvents();
                        using (var image = new Bitmap(form.Width, form.Height)) { form.DrawToBitmap(image, new Rectangle(Point.Empty, image.Size)); image.Save(Path.Combine(output, mode + "-" + size.Width + ".png")); }
                    }
                }
            }
            if (args.Length > 2 && args[2] == "--render-only")
            { Console.WriteLine("PASS: five production previews, retained tab settings and busy-switch guards. SKIP: bridge extraction (render-only)."); return 0; }
            // Exercise extraction and the real child process, including dependency redirects.
            string input = Path.Combine(output, "bridge image.png");
            using (var bitmap = new Bitmap(80, 120)) { using (var g = Graphics.FromImage(bitmap)) g.Clear(Color.CornflowerBlue); bitmap.Save(input); }
            Type bridgeType = assembly.GetType(ns + ".PdfWorkerBridge", true);
            bridgeType.GetField("CacheRootOverride", Any).SetValue(null, Path.Combine(Path.GetTempPath(), "PdfProbeCache-" + Guid.NewGuid().ToString("N").Substring(0, 8)));
            string extractedExe = (string)bridgeType.GetMethod("Extract", Any).Invoke(null, null);
            byte[] pe = File.ReadAllBytes(extractedExe);
            int peOffset = BitConverter.ToInt32(pe, 0x3C);
            ushort subsystem = BitConverter.ToUInt16(pe, peOffset + 0x5C);
            if (subsystem != 2) throw new Exception("PdfWorker.exe must be GUI subsystem (/target:winexe, 2) to prevent console flash, got: " + subsystem);
            bool pidlOk = (bool)assembly.GetType(ns + ".PdfToolsForm", true).GetMethod("TryParseFolderPidl", Any).Invoke(null, new object[] { output });
            if (!pidlOk) throw new Exception("SHParseDisplayName failed on output directory: " + output);
            Type requestType = assembly.GetType(ns + ".PdfToolRequest", true);
            object request = Activator.CreateInstance(requestType, true);
            requestType.GetField("Mode", Any).SetValue(request, "convert");
            requestType.GetField("Output", Any).SetValue(request, output);
            requestType.GetField("Files", Any).SetValue(request, new[] { input });
            string report = (string)bridgeType.GetMethod("Run", Any).Invoke(null, new object[] { request, new Func<bool>(() => false), null, null });
            if (!WpsShared.SourcePaths.GetFiles(output, "bridge image*.pdf").Any()) throw new Exception(report);
            // Also verify the isolated AppDomain fallback path used when WPS/security denies CreateProcess.
            string fallbackDir = Path.Combine(output, "appdomain-fallback"); Directory.CreateDirectory(fallbackDir);
            requestType.GetField("Output", Any).SetValue(request, fallbackDir);
            bridgeType.GetField("ForceAppDomainForTest", Any).SetValue(null, true);
            try
            {
                string fallbackReport = (string)bridgeType.GetMethod("Run", Any).Invoke(null, new object[] { request, new Func<bool>(() => false), null, null });
                if (!WpsShared.SourcePaths.GetFiles(fallbackDir, "bridge image*.pdf").Any()) throw new Exception(fallbackReport);
            }
            finally { bridgeType.GetField("ForceAppDomainForTest", Any).SetValue(null, false); }
            Console.WriteLine("PASS: five production previews at default/minimum sizes; embedded worker extraction, out-of-process and isolated AppDomain image conversion.");
            return 0;
        }
        catch (Exception error) { Console.WriteLine(error); return 1; }
    }
}
