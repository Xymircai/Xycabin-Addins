using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

// Opt-in production-session regression on copies. Works with the preserved old
// DLL as a red test; no ribbon click or installation is performed.
internal static class NameLinksLiveProbe
{
    private static readonly BindingFlags Hidden = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static;
    private static Assembly assembly;
    private static int checks;
    private static object Get(object value, string name) { return value.GetType().GetField(name, Hidden).GetValue(value); }
    // A resolved batch either recycles its protection/stage copies or keeps them
    // with an explicit "未清理" warning when the recycle bin refuses the item.
    private static bool CopiesResolved(object engine, string directory)
    {
        string[] leftovers = Directory.EnumerateFiles(directory, ".EI_LinkBackup_*.xlsx")
            .Concat(Directory.EnumerateFiles(directory, ".EI_LinkStage_*.xlsx")).ToArray();
        if (leftovers.Length == 0) return true;
        object operations = Get(engine, "Operations");
        string log = Convert.ToString(operations.GetType().GetProperty("Text", Hidden).GetValue(operations, null));
        return log.Contains("临时文件清理完成") && log.Contains("临时文件未清理");
    }
    private static object Call(object value, string name, params object[] args) { return value.GetType().GetMethod(name, Hidden).Invoke(value, args); }
    private static object Package(string name, params object[] args) { return assembly.GetType("Excel_Iterate.XlsxLinkPackage").GetMethod(name, Hidden).Invoke(null, args); }
    private static string Hash(string path) { return (string)Package("Hash", path); }
    private static List<object> Links(string path) { return ((IEnumerable)Package("Scan", path)).Cast<object>().ToList(); }
    private static List<object> ReportLinks(string path)
    { return ((IEnumerable)Package("ScanReportParts", path)).Cast<object>().ToList(); }
    private static string SourceId(object link)
    { return (string)Get(link, "SourcePath") ?? (string)Get(link, "RawTarget"); }
    private static bool First(string path) { return path != null && path.EndsWith("\\11资产1", StringComparison.OrdinalIgnoreCase); }
    private static bool Second(string path) { return path != null && path.Contains("私有云") && path.EndsWith("\\Worksheet in 5440 Stock Breakdown", StringComparison.OrdinalIgnoreCase); }
    private static bool AddressNameSource(string path) { return path != null && path.EndsWith("\\审核2.XLS", StringComparison.OrdinalIgnoreCase); }
    private static void Check(bool value, string text) { if (!value) throw new InvalidOperationException(text); checks++; Console.WriteLine("PASS: " + text); }
    private static XmlDocument Xml(ZipArchive zip, string part)
    { var doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null }; using (var stream = zip.GetEntry(part).Open()) doc.Load(stream); return doc; }
    private static string Style(XmlDocument styles, string id, bool baseStyle = false)
    {
        var root = styles.DocumentElement.ChildNodes.OfType<XmlElement>().ToDictionary(n => n.LocalName);
        int index = string.IsNullOrEmpty(id) ? 0 : int.Parse(id);
        var xf = (XmlElement)root[baseStyle ? "cellStyleXfs" : "cellXfs"].ChildNodes.OfType<XmlElement>().ElementAt(index).CloneNode(true);
        foreach (string attr in new[] { "fontId", "fillId", "borderId" })
            if (xf.HasAttribute(attr)) xf.SetAttribute(attr, root[attr == "fontId" ? "fonts" : attr == "fillId" ? "fills" : "borders"].ChildNodes.OfType<XmlElement>().ElementAt(int.Parse(xf.GetAttribute(attr))).OuterXml);
        if (!baseStyle && xf.HasAttribute("xfId")) xf.SetAttribute("xfId", Style(styles, xf.GetAttribute("xfId"), true));
        XmlElement formats;
        if (root.TryGetValue("numFmts", out formats))
        {
            var custom = formats.ChildNodes.OfType<XmlElement>().FirstOrDefault(n => n.GetAttribute("numFmtId") == xf.GetAttribute("numFmtId"));
            if (custom != null) xf.SetAttribute("numFmtId", custom.GetAttribute("formatCode"));
        }
        return xf.OuterXml;
    }
    private static string Signature(string path, bool skipReport)
    {
        Type type = assembly.GetType("Excel_Iterate.LinkNameAnalysis", false);
        object analysis = type == null ? null : type.GetMethod("Read", Hidden).Invoke(null, new object[] { path });
        Func<string, string> semantic = text => analysis == null ? text : (string)Call(analysis, "Semantic", text);
        var result = new StringBuilder();
        using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
        {
            var strings = new List<string>();
            if (zip.GetEntry("xl/sharedStrings.xml") != null)
                foreach (XmlElement si in Xml(zip, "xl/sharedStrings.xml").DocumentElement.ChildNodes.OfType<XmlElement>()) strings.Add(si.OuterXml);
            var styles = Xml(zip, "xl/styles.xml"); var usedStyles = new Dictionary<string, string>();
            Func<string, string> style = id => { id = string.IsNullOrEmpty(id) ? "0" : id; string text; if (!usedStyles.TryGetValue(id, out text)) using (var sha = SHA256.Create()) usedStyles[id] = text = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(Style(styles, id)))); return text; };
            string reportPart = null;
            if (skipReport)
            {
                var workbook = Xml(zip, "xl/workbook.xml"); var rels = Xml(zip, "xl/_rels/workbook.xml.rels");
                var report = workbook.SelectNodes("//*[local-name()='sheet']").Cast<XmlElement>().Single(n => n.GetAttribute("name") == "外部链接");
                string id = report.Attributes.Cast<XmlAttribute>().Single(a => a.LocalName == "id").Value;
                string target = rels.DocumentElement.ChildNodes.OfType<XmlElement>().Single(n => n.GetAttribute("Id") == id).GetAttribute("Target");
                reportPart = target.StartsWith("/") ? target.TrimStart('/') : "xl/" + target;
            }
            foreach (var part in zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal)).OrderBy(e => e.FullName, StringComparer.Ordinal))
            {
                if (part.FullName == reportPart) continue;
                result.Append(part.FullName);
                foreach (XmlElement cell in Xml(zip, part.FullName).SelectNodes("//*[local-name()='c']"))
                {
                    result.Append('|').Append(cell.GetAttribute("r")).Append(':').Append(style(cell.GetAttribute("s"))).Append(':').Append(cell.GetAttribute("t"));
                    foreach (XmlElement node in cell.ChildNodes.OfType<XmlElement>())
                    {
                        string text = node.InnerText;
                        if (node.LocalName == "f") text = semantic(text);
                        else if (node.LocalName == "v" && cell.GetAttribute("t") == "s") text = strings[int.Parse(text)];
                        result.Append('/').Append(node.LocalName).Append(':').Append(text);
                    }
                }
                var sheet = Xml(zip, part.FullName);
                foreach (XmlElement row in sheet.SelectNodes("//*[local-name()='row']"))
                { var attrs = row.Attributes.Cast<XmlAttribute>().Select(a => a.LocalName + "=" + (a.LocalName == "s" ? style(a.Value) : a.Value)); result.Append("row:").Append(string.Join(";", attrs)); }
                foreach (XmlElement node in sheet.DocumentElement.ChildNodes.OfType<XmlElement>().Where(n => new[] { "cols", "mergeCells", "sheetFormatPr" }.Contains(n.LocalName)))
                {
                    var copy = (XmlElement)node.CloneNode(true);
                    foreach (XmlElement col in copy.SelectNodes(".//*[local-name()='col']")) if (col.HasAttribute("style")) col.SetAttribute("style", style(col.GetAttribute("style")));
                    result.Append(copy.OuterXml);
                }
            }
            foreach (XmlElement color in styles.DocumentElement.ChildNodes.OfType<XmlElement>().Where(n => n.LocalName == "colors")) result.Append(color.OuterXml);
            if (zip.GetEntry("xl/theme/theme1.xml") != null) result.Append(Xml(zip, "xl/theme/theme1.xml").OuterXml);
        }
        return result.ToString();
    }
    private static void Track(ProbeSession session)
    { foreach (string file in WpsShared.SourcePaths.GetFiles(session.DirectoryPath)) if (Path.GetFileName(file).StartsWith(".EI_", StringComparison.Ordinal)) session.TrackFile(file); }
    private static void Case(ProbeSession session, object application, string input, int number, bool first, bool second, bool closed, bool sameReport = false, bool addressName = false)
    {
        using (var refs = session.References())
        {
            dynamic app = application, books = refs.Take(app.Workbooks);
            string target = session.CopyInput(input, "target-" + number + ".xlsx");
            object targetBook = books.Open(target, 0, false); bool targetClosed = false;
            session.Own(targetBook, () => { if (!targetClosed) ((dynamic)targetBook).Close(false); });
            ((dynamic)targetBook).Save();
            if (closed) { ((dynamic)targetBook).Close(false); targetClosed = true; }
            object receiver = sameReport ? targetBook : books.Add();
            if (!sameReport) { session.Own(receiver, () => ((dynamic)receiver).Close(false)); string report = session.Output("report-" + number + ".xlsx"); ((dynamic)receiver).SaveAs(report, 51); }
            ((dynamic)receiver).Activate();
            Type sessionType = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
            object engine = Activator.CreateInstance(sessionType, Hidden, null, new[] { application }, null);
            int count = (int)Call(engine, "Scan", (object)new[] { target });
            var rows = ((IEnumerable)Get(engine, "Links")).Cast<object>().ToList();
            var selected = rows.Where(r => (first && First((string)Get(r, "SourcePath"))) || (second && Second((string)Get(r, "SourcePath"))) || (addressName && AddressNameSource((string)Get(r, "SourcePath")))).ToList();
            Check(selected.Count == (first && second ? 2 : 1), "scan identifies the exact requested source paths");
            if (assembly.GetType("Excel_Iterate.LinkNameAnalysis", false) != null)
            {
                Check(selected.All(r => ((string)Get(r, "Status")).Contains("仅名称管理器定义引用")), "scan explains name-only links in the existing status column");
                Check(selected.All(r => ((string)Get(r, "Status")).Contains(AddressNameSource((string)Get(r, "SourcePath")) ? "（2 个名称）" : First((string)Get(r, "SourcePath")) ? "（5 个名称）" : "（44 个名称）")), "the sample's exact scoped name-definition counts are reported");
            }
            var beforeSources = new HashSet<string>(Links(target).Select(l => (string)Get(l, "SourcePath")), StringComparer.OrdinalIgnoreCase);
            dynamic sheets = refs.Take(((dynamic)receiver).Worksheets), sheet = refs.Take(sheets.Item("外部链接"));
            string command = (string)sessionType.GetField("BreakCommand", Hidden).GetRawConstantValue();
            for (int row = 2; row <= count + 1; row++)
            {
                dynamic old = refs.Take(sheet.Range["B" + row]); string path = Convert.ToString(old.Value2);
                if (selected.Any(r => string.Equals((string)Get(r, "SourcePath"), path, StringComparison.OrdinalIgnoreCase)))
                { dynamic edit = refs.Take(sheet.Range["C" + row]); edit.Value2 = command; }
            }
            ((dynamic)receiver).Save();
            string beforeContent = Signature(target, sameReport);
            Call(engine, "Execute", new Action<string>(Console.WriteLine));
            object batch = Get(engine, "Batch"); Track(session); Console.WriteLine(Get(batch, "UserLog"));
            Console.WriteLine("CASE=" + number + " closed=" + closed + " first=" + first + " second=" + second + " addressName=" + addressName + " STATE=" + Get(batch, "State"));
            var expected = new HashSet<string>(beforeSources, StringComparer.OrdinalIgnoreCase);
            foreach (object row in selected) expected.Remove((string)Get(row, "SourcePath"));
            Check(expected.SetEquals(new HashSet<string>(Links(target).Select(l => (string)Get(l, "SourcePath")), StringComparer.OrdinalIgnoreCase)), "selected name-only sources disappear and all other source paths remain");
            Check(Signature(target, sameReport) == beforeContent, "all data-sheet cell values, formulas, applied styles, row/column sizes and merged cells are preserved");
            if (!targetClosed) { ((dynamic)targetBook).Close(false); targetClosed = true; }
            object reopened = books.Open(target, 0, false); bool reopenedClosed = false;
            session.Own(reopened, () => { if (!reopenedClosed) ((dynamic)reopened).Close(false); });
            Check(expected.SetEquals(new HashSet<string>(Links(target).Select(l => (string)Get(l, "SourcePath")), StringComparer.OrdinalIgnoreCase)), "reopening does not recreate the broken sources");
            ((dynamic)reopened).Close(false); reopenedClosed = true;
            Check((string)Get(batch, "State") == "Completed" && CopiesResolved(engine, session.DirectoryPath),
                "successful break leaves the result saved and resolves the protection copies");
        }
    }
    private static void MissingBreakCase(ProbeSession session, object application, string input, bool allMissing, int run = 0)
    {
        using (var refs = session.References())
        {
            dynamic app = application, books = refs.Take((object)app.Workbooks);
            string suffix = run == 0 ? "" : "-" + run;
            string target = session.CopyInput(input, (allMissing ? "all-missing-links" : "single-missing-link") + suffix + ".xlsx");
            object receiver = allMissing ? books.Add() : books.Open(target, 0, false);
            bool receiverOpen = true;
            session.Own(receiver, () => { if (receiverOpen) ((dynamic)receiver).Close(false); });
            if (allMissing) ((dynamic)receiver).SaveAs(session.Output("break-report" + suffix + ".xlsx"), 51);
            ((dynamic)receiver).Activate();

            Type sessionType = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
            object engine = Activator.CreateInstance(sessionType, Hidden, null, new[] { application }, null);
            int count = (int)Call(engine, "Scan", (object)new[] { target });
            var rows = ((IEnumerable)Get(engine, "Links")).Cast<object>().ToList();
            var selected = new HashSet<string>(rows.Where(row => (bool)Get(row, "IsMissingPath") &&
                (allMissing || string.Equals(SourceId(row), "审核2.XLS", StringComparison.OrdinalIgnoreCase)))
                .Select(SourceId), StringComparer.OrdinalIgnoreCase);
            Check(count == 28 && selected.Count == (allMissing ? 5 : 1), "actual sample and selected missing-path rows scanned");

            dynamic sheets = refs.Take((object)((dynamic)receiver).Worksheets), sheet = refs.Take((object)sheets.Item("外部链接"));
            string command = (string)sessionType.GetField("BreakCommand", Hidden).GetRawConstantValue();
            int commands = 0;
            for (int row = 2; row <= count + 1; row++)
            {
                dynamic source = refs.Take((object)sheet.Range["B" + row]);
                if (!selected.Contains(Convert.ToString(source.Value2))) continue;
                dynamic edit = refs.Take((object)sheet.Range["C" + row]);
                edit.Value2 = command;
                commands++;
            }
            if (run == 0) ((dynamic)receiver).Save();
            var before = ReportLinks(target);
            Check(commands == selected.Count && selected.IsSubsetOf(before.Where(row => (bool)Get(row, "IsMissingPath")).Select(SourceId)),
                "C-column commands target records still marked xlPathMissing on disk");
            Type nameType = assembly.GetType("Excel_Iterate.LinkNameAnalysis", true);
            object beforeNames = nameType.GetMethod("Read", BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, new object[] { target });
            var selectedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string source in selected)
                foreach (object definition in (IEnumerable)Call(beforeNames, "Plan", Package("Resolve", target, source)))
                    selectedNames.Add(NameIdentity(definition));
            if (!allMissing)
                Check(selectedNames.SetEquals(new[] { "\nY", "原始报表差异\nY" }), "exactly the workbook and worksheet Y definitions belong to 审核2.XLS");
            string data = Signature(target, !allMissing);
            var expected = new HashSet<string>(before.Select(SourceId), StringComparer.OrdinalIgnoreCase);
            expected.ExceptWith(selected);
            Console.WriteLine("MISSING_CASE=" + (allMissing ? "all" : "single") + " SOURCES=" + selected.Count + " NAMES=" + selectedNames.Count);
            string result = run == 0
                ? (string)Call(engine, "Execute", new Action<string>(Console.WriteLine))
                : TimedExecute(engine, allMissing ? "break-five" : "break-single", run);
            object batch = Get(engine, "Batch");
            Track(session);
            Console.WriteLine(Get(batch, "UserLog"));
            Check((string)Get(batch, "State") == "Completed" && result.Contains("成功" + selected.Count + "条"),
                "requested sources were successfully disconnected through the production session");
            Check(expected.SetEquals(ReportLinks(target).Select(SourceId)), "only the selected saved external relationships disappear");
            Check(data == Signature(target, !allMissing), "other data sheets preserve values, formulas and applied formats");

            ((dynamic)receiver).Close(false);
            receiverOpen = false;
            object reopened = books.Open(target, 0, true);
            bool reopenedOpen = true;
            session.Own(reopened, () => { if (reopenedOpen) ((dynamic)reopened).Close(false); });
            Check(expected.SetEquals(ReportLinks(target).Select(SourceId)), "the selected relationships stay removed after reopen");
            var afterNames = (IEnumerable)Get(nameType.GetMethod("Read", BindingFlags.Static | BindingFlags.NonPublic)
                .Invoke(null, new object[] { target }), "Names");
            Check(!afterNames.Cast<object>().Any(definition => selectedNames.Contains(NameIdentity(definition))),
                "the matching named definitions stay removed after reopen");
            ((dynamic)reopened).Close(false);
            reopenedOpen = false;
            Check(CopiesResolved(engine, session.DirectoryPath),
                "successful execution resolves its temporary protection copies");
        }
    }

    private static string TimedExecute(object engine, string scenario, int run)
    {
        Console.WriteLine("BENCH_START case=" + scenario + " run=" + run);
        var watch = Stopwatch.StartNew();
        string result = (string)Call(engine, "Execute", new Action<string>(_ => Thread.Sleep(20)));
        watch.Stop();
        object operations = Get(engine, "Operations");
        string diagnostics = (string)operations.GetType().GetProperty("DiagnosticText", Hidden).GetValue(operations, null);
        foreach (string line in diagnostics.Split('\n').Where(line => line.Contains("  耗时："))) Console.WriteLine(line.TrimEnd('\r'));
        Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "BENCH case={0} run={1} elapsed_ms={2:F1}",
            scenario, run, watch.Elapsed.TotalMilliseconds));
        return result;
    }

    private static Action OwnBook(ProbeSession session, object workbook)
    {
        bool open = true;
        Action close = () =>
        {
            if (!open) return;
            ((dynamic)workbook).Close(false);
            open = false;
        };
        session.Own(workbook, close);
        return close;
    }

    private static void ReplacementSample(ProbeSession session, object application, out string target, out string source, out string destination)
    {
        target = session.Output("replace-seed.xlsx");
        source = session.Output("old-source.xlsx");
        destination = session.Output("new-source.xlsx");
        using (var refs = session.References())
        {
            dynamic books = refs.Take((object)((dynamic)application).Workbooks);
            object oldBook = books.Add(), newBook = books.Add(), linkBook = books.Add();
            Action closeOld = OwnBook(session, oldBook), closeNew = OwnBook(session, newBook), closeLink = OwnBook(session, linkBook);
            dynamic oldSheet = FirstSheet(oldBook, refs), newSheet = FirstSheet(newBook, refs), linkSheet = FirstSheet(linkBook, refs);
            dynamic oldValue = refs.Take((object)oldSheet.Range["A1"]), newValue = refs.Take((object)newSheet.Range["A1"]);
            oldValue.Value2 = 125.0; newValue.Value2 = 125.0;
            ((dynamic)oldBook).SaveAs(source, 51);
            ((dynamic)newBook).SaveAs(destination, 51);
            dynamic external = refs.Take((object)linkSheet.Range["A1"]), local = refs.Take((object)linkSheet.Range["B1"]);
            external.Formula = "='[" + Path.GetFileName(source) + "]" + Convert.ToString(oldSheet.Name) + "'!$A$1";
            local.Formula = "=7+4";
            ((dynamic)linkBook).SaveAs(target, 51);
            closeLink(); closeNew(); closeOld();
            Check(string.Equals(SourceId(ReportLinks(target).Single()), source, StringComparison.OrdinalIgnoreCase),
                "replacement benchmark seed contains the expected real WPS external formula");
        }
    }

    private static object FirstSheet(object book, ProbeReferences refs)
    {
        dynamic sheets = refs.Take((object)((dynamic)book).Worksheets);
        return refs.Take((object)sheets.Item(1));
    }

    private static void ReplacementCase(ProbeSession session, object application, string seed, string source,
        string destination, bool closed, bool missing, int run)
    {
        string scenario = missing ? "replace-missing" : closed ? "replace-closed" : "replace-open";
        string target = session.CopyInput(seed, scenario + "-" + run + ".xlsx");
        using (var refs = session.References())
        {
            dynamic books = refs.Take((object)((dynamic)application).Workbooks);
            object receiver = closed ? books.Add() : books.Open(target, 0, false);
            Action closeReceiver = OwnBook(session, receiver);
            if (closed) ((dynamic)receiver).SaveAs(session.Output(scenario + "-report-" + run + ".xlsx"), 51);
            ((dynamic)receiver).Activate();
            Type sessionType = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
            object engine = Activator.CreateInstance(sessionType, Hidden, null, new[] { application }, null);
            Check((int)Call(engine, "Scan", (object)new[] { target }) == 1, "replacement scan reports the saved source");
            Type nameType = assembly.GetType("Excel_Iterate.LinkNameAnalysis", true);
            var read = nameType.GetMethod("Read", BindingFlags.Static | BindingFlags.NonPublic);
            object before = read.Invoke(null, new object[] { target });

            dynamic sheets = refs.Take((object)((dynamic)receiver).Worksheets), sheet = refs.Take((object)sheets.Item("外部链接"));
            dynamic edit = refs.Take((object)sheet.Range["C2"]), status = refs.Take((object)sheet.Range["D2"]);
            edit.Value2 = destination;
            string result = TimedExecute(engine, scenario, run);
            Track(session);
            string statusText = Convert.ToString(status.Value2);
            Check(result.Contains("成功1条，跳过0条，失败0条") &&
                statusText.Contains(missing ? "目标文件当前缺失" : "已替换"), "replacement auto-saves the expected report outcome");
            closeReceiver();
            object reopened = books.Open(target, 0, true);
            Action closeReopened = OwnBook(session, reopened);
            object link = ReportLinks(target).Single();
            string saved = (string)Get(link, "SourcePath") ?? (string)Package("AbsoluteFileTarget", Get(link, "RawTarget"));
            Check(string.Equals(saved, destination, StringComparison.OrdinalIgnoreCase), "reloaded relationship points to the requested destination");
            Call(before, "VerifyReplacement", read.Invoke(null, new object[] { target }), source, destination);
            dynamic data = FirstSheet(reopened, refs), local = refs.Take((object)data.Range["B1"]);
            Check(Convert.ToString(local.Formula) == "=7+4" && Convert.ToDouble(local.Value2) == 11.0,
                "replacement preserves unrelated formula and value");
            closeReopened();
            Check(!File.Exists(destination) || !missing, "missing destination remains absent");
        }
    }

    private static void Benchmark(ProbeSession session, object app, string input)
    {
        string seed, source, destination;
        ReplacementSample(session, app, out seed, out source, out destination);
        string missing = Path.Combine(session.DirectoryPath, "missing-benchmark-source.xlsx");
        for (int run = 1; run <= 3; run++)
        {
            MissingBreakCase(session, app, input, false, run);
            MissingBreakCase(session, app, input, true, run);
            ReplacementCase(session, app, seed, source, destination, false, false, run);
            ReplacementCase(session, app, seed, source, destination, true, false, run);
            ReplacementCase(session, app, seed, source, missing, false, true, run);
        }
    }

    private static void ForegroundIsolation(ProbeSession session, object application, string input)
    {
        string seed, source, destination;
        ReplacementSample(session, application, out seed, out source, out destination);
        string replace = session.CopyInput(seed, "background-replace.xlsx");
        string broken = session.CopyInput(input, "background-break.xlsx");
        string missing = Path.Combine(session.DirectoryPath, "background-missing-destination.xlsx");
        string report = session.Output("background-report.xlsx"), other = session.Output("other-open-workbook.xlsx");
        string before = Signature(broken, false);
        var expected = new HashSet<string>(ReportLinks(broken).Select(SourceId), StringComparer.OrdinalIgnoreCase);
        Check(expected.Count == 28 && expected.Remove("审核2.XLS"), "background break fixture includes the intended missing-path link");

        using (var refs = session.References())
        {
            dynamic app = application, books = refs.Take((object)app.Workbooks);
            object receiver = books.Add(), unrelated = books.Add();
            Action closeReport = OwnBook(session, receiver), closeOther = OwnBook(session, unrelated);
            ((dynamic)unrelated).SaveAs(other, 51);
            ((dynamic)receiver).SaveAs(report, 51);
            ((dynamic)receiver).Activate();
            Type sessionType = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
            object engine = Activator.CreateInstance(sessionType, Hidden, null, new[] { application }, null);
            int count = (int)Call(engine, "Scan", (object)new[] { broken, replace, other });
            Check(count == 29, "one report queues a native break and a native replacement in closed workbooks");
            dynamic sheets = refs.Take((object)((dynamic)receiver).Worksheets), sheet = refs.Take((object)sheets.Item("外部链接"));
            dynamic table = refs.Take((object)sheet.Range["A1:C" + (count + 1)]);
            Array rows = (Array)table.Value2;
            int row0 = rows.GetLowerBound(0), col0 = rows.GetLowerBound(1), commands = 0;
            for (int i = 1; i <= count; i++)
            {
                string owner = Convert.ToString(rows.GetValue(row0 + i, col0));
                string old = Convert.ToString(rows.GetValue(row0 + i, col0 + 1));
                string action = owner == replace && old == source ? missing : owner == broken && old == "审核2.XLS" ? "断开链接" : null;
                if (action == null) continue;
                dynamic edit = refs.Take((object)sheet.Range["C" + (i + 1)]);
                edit.Value2 = action;
                commands++;
            }
            Check(commands == 2, "exactly two report commands are queued for the closed targets");
            ((dynamic)unrelated).Activate();
            dynamic mySheet = FirstSheet(unrelated, refs), cell = refs.Take((object)mySheet.Range["B2"]);
            string unrelatedHash = Hash(other);
            cell.Value2 = "unsaved foreground work";
            int ticks = 0;
            double maxTickMs = 0;
            bool events = Convert.ToBoolean(app.EnableEvents), screen = Convert.ToBoolean(app.ScreenUpdating);
            var visible = new HashSet<int>();
            var steps = (IEnumerable<string>)Call(engine, "Steps", new Func<bool>(() => false));
            using (var iterator = steps.GetEnumerator())
            {
                while (true)
                {
                    var watch = Stopwatch.StartNew();
                    if (!iterator.MoveNext()) break;
                    maxTickMs = Math.Max(maxTickMs, watch.Elapsed.TotalMilliseconds);
                    using (var tick = session.References())
                    {
                        dynamic active = tick.Take((object)app.ActiveWorkbook), current = tick.Take((object)app.Workbooks);
                        if (Convert.ToString(active.FullName) != other || Convert.ToInt32(current.Count) != 2)
                            throw new InvalidOperationException("foreground workbook collection or focus changed at step " + iterator.Current);
                        if (Convert.ToBoolean(app.EnableEvents) != events || Convert.ToBoolean(app.ScreenUpdating) != screen)
                            throw new InvalidOperationException("foreground application settings changed during closed-workbook execution");
                    }
                    if (iterator.Current.StartsWith("正在后台处理：", StringComparison.Ordinal))
                    {
                        cell.Value2 = ++ticks;
                        if (Convert.ToInt32(cell.Value2) != ticks) throw new InvalidOperationException("foreground workbook edit failed during the worker step");
                        foreach (string name in new[] { "et", "ket" })
                            foreach (Process process in Process.GetProcessesByName(name))
                                using (process) try { if (process.MainWindowHandle != IntPtr.Zero) visible.Add(process.Id); } catch (InvalidOperationException) { }
                    }
                    Thread.Sleep(20);
                }
            }
            Track(session);
            object batch = Get(engine, "Batch");
            Console.WriteLine(Get(batch, "UserLog"));
            string diagnostics = (string)Get(engine, "Operations").GetType().GetProperty("DiagnosticText", Hidden)
                .GetValue(Get(engine, "Operations"), null);
            var workers = Regex.Matches(diagnostics, "后台表格进程：(\\d+)").Cast<Match>().Select(item => int.Parse(item.Groups[1].Value)).ToList();
            Check(workers.Count == 1 && !visible.Contains(workers[0]), "both targets use the same owned process with no sampled visible main window");
            bool stopped;
            try { using (Process worker = Process.GetProcessById(workers[0])) stopped = worker.WaitForExit(4000); }
            catch (ArgumentException) { stopped = true; }
            Check(stopped, "the owned process exits after its final workbook is closed");
            Check(ticks > 0 && !Convert.ToBoolean(((dynamic)unrelated).Saved) && Hash(other) == unrelatedHash,
                "foreground remains usable and its edits stay unsaved");
            using (var tick = session.References())
            {
                dynamic active = tick.Take((object)app.ActiveWorkbook);
                Check(Convert.ToString(active.FullName) == other && Convert.ToInt32(cell.Value2) == ticks,
                    "writing the report does not activate it or overwrite the unrelated workbook");
            }
            Check((string)Get(batch, "State") == "Completed" && ((string)Get(batch, "LastSummary")).Contains("成功2条"),
                "both background operations are committed and reported");
            Check(expected.SetEquals(ReportLinks(broken).Select(SourceId)) && Signature(broken, false) == before,
                "break preserves unrelated links, data, formulas and styles");
            var saved = ReportLinks(replace).Single();
            Check(string.Equals((string)Get(saved, "SourcePath") ?? (string)Package("AbsoluteFileTarget", Get(saved, "RawTarget")),
                missing, StringComparison.OrdinalIgnoreCase), "the background replacement is saved to the requested missing target");
            Check(!Directory.EnumerateFiles(session.DirectoryPath, ".EI_LinkStage_*.xlsx").Any(),
                "successful execution removes its staging files");
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "FOREGROUND_EDITS={0} MAX_TICK_MS={1:F1}", ticks, maxTickMs));
            closeReport();
            closeOther();
        }
    }

    private static string[] LocalNames(string workbook)
    {
        Type type = assembly.GetType("Excel_Iterate.LinkNameAnalysis", true);
        object analysis = type.GetMethod("Read", BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, new object[] { workbook });
        return ((IEnumerable)Get(analysis, "Names")).Cast<object>()
            .Where(name => !((IEnumerable)Get(name, "Sources")).Cast<object>().Any())
            .Select(name => NameIdentity(name) + "\n" + (string)Call(analysis, "Semantic", Get(name, "Formula")))
            .OrderBy(name => name, StringComparer.Ordinal).ToArray();
    }

    private static void TestFolderBreak(ProbeSession session, object application, string first, string second)
    {
        string[] targets = new[] { first, second }.Select(input => session.CopyInput(input, Path.GetFileName(input))).ToArray();
        var expected = targets.Select(LocalNames).ToArray();
        int links = targets.Sum(target => ReportLinks(target).Count);
        Check(links > 0 && expected.All(names => names.Length > 0), "folder fixtures contain external links and independent defined names");

        using (var refs = session.References())
        {
            dynamic books = refs.Take((object)((dynamic)application).Workbooks);
            object receiver = books.Add();
            Action close = OwnBook(session, receiver);
            ((dynamic)receiver).SaveAs(session.Output("folder-break-report.xlsx"), 51);
            ((dynamic)receiver).Activate();
            Type type = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
            object engine = Activator.CreateInstance(type, Hidden, null, new[] { application }, null);
            type.GetField("ScanFolder", Hidden).SetValue(engine, session.DirectoryPath);
            var method = assembly.GetType("Excel_Iterate.LinkScanSelection", true).GetMethod("FolderCandidates", Hidden);
            var candidates = (string[])method.Invoke(null, new object[] { session.DirectoryPath, 0 });
            Check((int)Call(engine, "Scan", (object)candidates) == links, "folder scan uses the production filter and finds the expected total");
            dynamic sheets = refs.Take((object)((dynamic)receiver).Worksheets), sheet = refs.Take((object)sheets.Item("外部链接"));
            dynamic input = refs.Take((object)sheet.Range["C2:C" + (links + 1)]);
            input.Value2 = "断开链接";
            string result = (string)Call(engine, "Execute", new Action<string>(Console.WriteLine));
            Track(session);
            object batch = Get(engine, "Batch");
            Console.WriteLine(Get(batch, "UserLog"));
            if ((string)Get(batch, "State") != "Completed")
            {
                object operations = Get(engine, "Operations");
                Console.WriteLine(operations.GetType().GetProperty("DiagnosticText", Hidden).GetValue(operations, null));
            }
            Check((string)Get(batch, "State") == "Completed" && result.Contains("成功" + links + "条"),
                "all commands in the folder batch succeed and save");
            for (int i = 0; i < targets.Length; i++)
            {
                Check(ReportLinks(targets[i]).Count == 0 &&
                      expected[i].SequenceEqual(LocalNames(targets[i]), StringComparer.Ordinal),
                    "saved workbook preserves all independent names and removes the intended links: " + Path.GetFileName(targets[i]));
            }
            Check(CopiesResolved(engine, session.DirectoryPath),
                "successful folder processing resolves its workbook copies");
            Console.WriteLine("FOLDER_BREAK_LINKS=" + links);
            close();
        }
    }

    private static string NameIdentity(object definition)
    { return ((string)Get(definition, "Sheet") ?? "") + "\n" + (string)Get(definition, "Name"); }

    private static void TestReportRows(ProbeSession session, object application, string input)
    {
        string target, source, destination;
        ReplacementSample(session, application, out target, out source, out destination);
        string reportPath = session.CopyInput(input, "report-with-old-rows.xlsx");
        using (var refs = session.References())
        {
            dynamic books = refs.Take((object)((dynamic)application).Workbooks);
            object receiver = books.Open(reportPath, 0, false);
            Action close = OwnBook(session, receiver);
            ((dynamic)receiver).Activate();
            Type type = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
            object engine = Activator.CreateInstance(type, Hidden, null, new[] { application }, null);
            Check((int)Call(engine, "Scan", (object)new[] { target }) == 1, "current report contains one external-source row");
            dynamic sheets = refs.Take((object)((dynamic)receiver).Worksheets);
            dynamic sheet = refs.Take((object)sheets.Item("外部链接"));
            dynamic distant = refs.Take((object)sheet.Range["A142:D142"]);
            distant.RowHeight = 32;
            dynamic fill = refs.Take((object)distant.Interior);
            fill.Color = 0xDCF4FF;
            Check((int)Call(engine, "Scan", (object)new[] { target }) == 1, "rescan reuses the existing report");
            dynamic used = refs.Take((object)sheet.UsedRange), usedRows = refs.Take((object)used.Rows);
            int usedCount = Convert.ToInt32(usedRows.Count);
            Console.WriteLine("REPORT_ROWS=2 WPS_USED_ROWS=" + usedCount);
            Check(usedCount > 2, "WPS still reports the old used extent after scanning again");

            dynamic command = refs.Take((object)sheet.Range["C2"]);
            command.Value2 = destination;
            Check(((IDictionary)Call(engine, "ReadMappings")).Count == 1, "empty rows with old formatting pass report validation");
            dynamic extra = refs.Take((object)sheet.Range["C142"]);
            extra.Formula = "=REPT(\"\",1)";
            string before = Hash(target);
            bool rejected = false;
            try { Call(engine, "Execute", new Action<string>(Console.WriteLine)); }
            catch (TargetInvocationException error)
            {
                rejected = error.InnerException is InvalidOperationException &&
                    error.InnerException.Message.Contains("清单第 3 行起的 A:D 列还有内容");
            }
            Check(rejected && Hash(target) == before, "a formula below the report is refused even if it displays an empty string");
            extra.Clear();

            string result = (string)Call(engine, "Execute", new Action<string>(Console.WriteLine));
            dynamic status = refs.Take((object)sheet.Range["D2"]);
            Check(result.Contains("成功1条") && SourceId(ReportLinks(target).Single()) == destination,
                "the intended link is replaced after clearing the extra content");
            Check(Convert.ToString(status.Value2).Contains("已替换") && (bool)((dynamic)receiver).Saved,
                "status is written to the correct report row and saved");
            Track(session);
            close();
        }
    }

    private static string ReportFilterAddress(object sheet, ProbeReferences refs)
    {
        dynamic report = sheet;
        if (!(bool)report.AutoFilterMode) return null;
        dynamic filter = refs.Take((object)report.AutoFilter), range = refs.Take((object)filter.Range);
        return ((string)range.Address).Replace("$", "");
    }

    private static void TestWindowScope(ProbeSession session, object application)
    {
        string reportPath, source, destination;
        ReplacementSample(session, application, out reportPath, out source, out destination);
        string otherTab = session.CopyInput(reportPath, "same-window.xlsx");
        string readOnlyTab = session.CopyInput(reportPath, "read-only.xlsx");
        string hiddenTab = session.CopyInput(reportPath, "hidden.xlsx");
        string otherWindow = session.CopyInput(reportPath, "other-window.xlsx");
        Type type = assembly.GetType("Excel_Iterate.LinkAssistantSession", true);
        Type formType = assembly.GetType("Excel_Iterate.LinkAssistantForm", true);
        Type hostType = assembly.GetType("Excel_Iterate.HiddenWorkbookApplication", true);
        using (var otherHost = (IDisposable)Activator.CreateInstance(hostType, Hidden, null, new[] { application }, null))
        using (var refs = session.References())
        {
            dynamic separate = hostType.GetProperty("Application", Hidden).GetValue(otherHost, null);
            dynamic separateBooks = refs.Take((object)separate.Workbooks);
            refs.Take((object)separateBooks.Open(otherWindow, 0, true));

            dynamic books = refs.Take((object)((dynamic)application).Workbooks);
            object receiver = books.Open(reportPath, 0, false), sibling = books.Open(otherTab, 0, false);
            object readOnly = books.Open(readOnlyTab, 0, true), hidden = books.Open(hiddenTab, 0, false);
            Action closeReceiver = OwnBook(session, receiver), closeSibling = OwnBook(session, sibling);
            Action closeReadOnly = OwnBook(session, readOnly);
            OwnBook(session, hidden);
            OwnBook(session, (object)books.Add());
            dynamic windows = refs.Take((object)((dynamic)hidden).Windows), hide = refs.Take((object)windows.Item(1));
            hide.Visible = false;
            refs.Take((object)((dynamic)sibling).NewWindow());

            ((dynamic)receiver).Activate();
            object engine = Activator.CreateInstance(type, Hidden, null, new[] { application }, null);
            ((dynamic)sibling).Activate();
            using (var form = (System.Windows.Forms.Form)Activator.CreateInstance(formType, Hidden, null, new[] { engine }, null))
            {
                var current = (System.Windows.Forms.RadioButton)Get(form, "Current");
                var window = (System.Windows.Forms.RadioButton)Get(form, "CurrentWindow");
                var browse = (System.Windows.Forms.Button)Get(form, "Browse");
                Check(window.Text == "当前窗口活动工作簿" &&
                    window.Parent.Controls.GetChildIndex(window) == current.Parent.Controls.GetChildIndex(current) + 1,
                    "the new radio button is directly after the current workbook option");
                window.Checked = true;
                Check(!browse.Enabled, "the current window mode needs no file picker");
                foreach (string step in (IEnumerable<string>)Call(form, "ScanSteps")) Console.WriteLine(step);
                object batch = Get(engine, "Batch");
                var owners = (List<string>)Get(batch, "Owners");
                var expected = new HashSet<string>(new[] { reportPath, otherTab, readOnlyTab }, StringComparer.OrdinalIgnoreCase);
                Check(owners.Count == expected.Count && expected.SetEquals(owners) && (bool)Get(batch, "ScopeWindow"),
                    "window scan includes all three saved tabs, including the read-only tab, and excludes hidden, unsaved and separate windows");
                dynamic sheets = refs.Take((object)((dynamic)receiver).Worksheets), sheet = refs.Take((object)sheets.Item("外部链接"));
                dynamic ownerCells = refs.Take((object)sheet.Range["A2:A4"]);
                var values = ((Array)ownerCells.Value2).Cast<object>().Select(Convert.ToString);
                Check(expected.SetEquals(values), "links from all requested tabs are collected in the original report workbook");
                Check(ReportFilterAddress((object)sheet, refs) == "A1:D4", "all four headers have a filter over the exact report range");

                dynamic table = refs.Take((object)sheet.Range["A1:D4"]);
                table.AutoFilter(1, reportPath);
                Check((bool)sheet.FilterMode, "a header dropdown filter applies criteria in WPS");
                closeSibling();
                closeReadOnly();
                foreach (string step in (IEnumerable<string>)Call(form, "ScanSteps")) Console.WriteLine(step);
                batch = Get(engine, "Batch");
                Check(((List<string>)Get(batch, "Owners")).SequenceEqual(new[] { reportPath }) &&
                    ReportFilterAddress((object)sheet, refs) == "A1:D2" && !(bool)sheet.FilterMode,
                    "rescan recomputes the open tabs and resets the old criteria to the new report range");
            }
            closeReceiver();
            object reopened = books.Open(reportPath, 0, false);
            Action closeReopened = OwnBook(session, reopened);
            ((dynamic)reopened).Activate();
            object restored = Activator.CreateInstance(type, Hidden, null, new[] { application }, null);
            using (var form = (System.Windows.Forms.Form)Activator.CreateInstance(formType, Hidden, null, new[] { restored }, null))
            {
                dynamic sheets = refs.Take((object)((dynamic)reopened).Worksheets), sheet = refs.Take((object)sheets.Item("外部链接"));
                Check(((System.Windows.Forms.RadioButton)Get(form, "CurrentWindow")).Checked &&
                    ReportFilterAddress((object)sheet, refs) == "A1:D2", "the scope and header filters survive saving and reopening");
            }
            Track(session);
            closeReopened();
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        Console.OutputEncoding = new UTF8Encoding(false);
        bool missingBreak = args.Length == 2 && args[1] == "--missing-break";
        bool benchmark = args.Length == 2 && args[1] == "--benchmark";
        bool foreground = args.Length == 2 && args[1] == "--background";
        bool folder = args.Length == 3 && args[1] == "--folder-break";
        bool reportRows = args.Length == 2 && args[1] == "--report-rows";
        bool windowScope = args.Length == 2 && args[1] == "--window-scope";
        bool isolated = missingBreak || benchmark || foreground || folder || reportRows || windowScope;
        if (!folder && (args.Length < 1 || args.Length > 2 || (args.Length == 2 && args[1] != "--y-only" && !isolated)))
        {
            Console.WriteLine("Usage: NameLinksLiveProbe original.xlsx [--y-only|--missing-break|--benchmark|--background|--report-rows|--window-scope|--folder-break second.xlsx] (only temporary copies are modified)");
            return 2;
        }
        assembly = Assembly.LoadFrom(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Excel_Iterate.dll"));
        string input = Path.GetFullPath(args[0]), before = Hash(input);
        using (var session = new ProbeSession("name-links-live"))
        {
            try
            {
                object app = isolated
                    ? session.Take(ProbeSession.Connect(new[] { "KET.Application" }, false, id => null,
                        id => { Type type = Type.GetTypeFromProgID(id); return type == null ? null : Activator.CreateInstance(type); }, Console.WriteLine))
                    : session.Take(ProbeSession.Connect(new[] { "KET.Application", "Excel.Application" }, false));
                if (app == null) return session.Finish(2);
                dynamic host = app;
                if (isolated)
                {
                    using (var refs = session.References())
                    {
                        dynamic books = refs.Take((object)host.Workbooks);
                        if ((int)books.Count != 0)
                        {
                            Console.WriteLine("SKIP: isolated empty WPS session unavailable.");
                            return session.Finish(2);
                        }
                    }
                    session.Override(() => (object)host.Visible, v => host.Visible = v, false, "Visible");
                }
                session.Override(() => (object)host.DisplayAlerts, v => host.DisplayAlerts = v, false, "DisplayAlerts");
                session.Override(() => (object)host.ScreenUpdating, v => host.ScreenUpdating = v, false, "ScreenUpdating");
                session.Override(() => (object)host.EnableEvents, v => host.EnableEvents = v, false, "EnableEvents");
                if (windowScope)
                {
                    Console.WriteLine("WPS_VERSION=" + Convert.ToString(host.Version));
                    TestWindowScope(session, app);
                    Console.WriteLine("LinkWindowScopeLiveProbe: " + checks + " PASS");
                    return session.Finish(0);
                }
                if (reportRows)
                {
                    Console.WriteLine("WPS_VERSION=" + Convert.ToString(host.Version));
                    TestReportRows(session, app, input);
                    Check(Hash(input) == before, "the supplied original workbook remains unchanged");
                    Console.WriteLine("LinkReportRowsLiveProbe: " + checks + " PASS");
                    return session.Finish(0);
                }
                if (folder)
                {
                    string second = Path.GetFullPath(args[2]), secondBefore = Hash(second);
                    Console.WriteLine("WPS_VERSION=" + Convert.ToString(host.Version));
                    TestFolderBreak(session, app, input, second);
                    Check(Hash(input) == before && Hash(second) == secondBefore, "the supplied source workbooks remain unchanged");
                    Console.WriteLine("LinkAssistantFolderBreakProbe: " + checks + " PASS");
                    return session.Finish(0);
                }
                if (foreground)
                {
                    Console.WriteLine("WPS_VERSION=" + Convert.ToString(host.Version));
                    ForegroundIsolation(session, app, input);
                    Check(Hash(input) == before, "the supplied original workbook remains unchanged");
                    Console.WriteLine("LinkAssistantBackgroundProbe: " + checks + " PASS");
                    return session.Finish(0);
                }
                if (benchmark)
                {
                    Console.WriteLine("WPS_VERSION=" + Convert.ToString(host.Version));
                    Benchmark(session, app, input);
                    Check(Hash(input) == before, "the supplied original workbook remains unchanged");
                    Console.WriteLine("LinkAssistantBenchmark: " + checks + " PASS");
                    return session.Finish(0);
                }
                if (missingBreak)
                {
                    MissingBreakCase(session, app, input, false);
                    MissingBreakCase(session, app, input, true);
                    Check(Hash(input) == before, "the supplied original workbook remains unchanged");
                    Console.WriteLine("MissingPathBreakLiveProbe: " + checks + " PASS");
                    return session.Finish(0);
                }
                if (args.Length == 1)
                {
                    Case(session, app, input, 1, true, false, false); Case(session, app, input, 2, false, true, false);
                    Case(session, app, input, 3, true, true, false); Case(session, app, input, 4, true, true, true);
                    Case(session, app, input, 5, true, true, false, true);
                }
                Case(session, app, input, 6, false, false, false, false, true);
                Check(Hash(input) == before, "the supplied original workbook remains unchanged");
                Console.WriteLine("NameLinksLiveProbe: " + checks + " PASS"); return session.Finish(0);
            }
            catch (Exception error) { Track(session); session.Fail(error.ToString()); return session.Finish(1); }
        }
    }
}
