using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using Excel_Iterate;

partial class WorkbookToolsProbe
{
    private static void SheetToolsChecks()
    {
        var xml = new XmlDocument { XmlResolver = null };
        xml.LoadXml(RibbonConfig.RibbonXml);
        Func<string, XmlElement> node = id => (XmlElement)xml.SelectSingleNode("//*[@id='" + id + "']");
        Check(node("grpFeedback") == null && (node("btnFeedback").ParentNode as XmlElement).GetAttribute("id") == "grpAgentOperations" &&
            node("btnFeedback").PreviousSibling == node("menuAgentExperiments"), "feedback moved after Agent experiments");
        Check(node("btnFeedback").GetAttribute("screentip") == "开发者邮箱：2783935558@qq.com；若有建议，欢迎来信" &&
            !node("btnFeedback").HasAttribute("supertip") && RibbonConfig.GetUrl("btnFeedback") == "https://wx.mail.qq.com",
            "feedback copy and existing webmail target");
        Check(xml.SelectNodes("//*[@screentip or @supertip]").Cast<XmlElement>()
            .All(e => e.GetAttribute("id") == "btnFeedback"), "only feedback keeps a hover tip");
        Check(node("btnAboutAuthor").PreviousSibling == node("btnUpdateCheck") &&
            RibbonConfig.GetUrl("btnAboutAuthor") == "https://www.gyrsmsj.com", "author link beside update check");
        Check(node("menuWorkbookTools").PreviousSibling == node("btnLinkAssistant") &&
            node("menuWorkbookTools").ChildNodes.OfType<XmlElement>().Select(child => child.GetAttribute("id")).SequenceEqual(
                new[] { "btnGenerateDirectory", "btnSaveSheetsAs", "btnRenameSheets" }) &&
            node("btnRenameSheets").GetAttribute("label") == "命名簿表", "workbook menu order and captions");

        string[] names = { "A1", "A2", "A3", "B", "C", "D" };
        Check(SaveSheetsAs.Matching(names, "a").SequenceEqual(names.Take(3)), "field matching ignores case and preserves order");
        Check(SaveSheetsAs.Matching(names, "").Length == 0 && SaveSheetsAs.Matching(names, "*").Length == 0,
            "blank fields and literal wildcard text have no matches");
        var snapshots = new[] {
            SheetSample("first", new[] { "Common", "Partial", "Only", "Other" }, new[] { "Chart" }),
            SheetSample("second", new[] { "common", "Partial" }, new string[0]),
            SheetSample("third", new[] { "Common" }, new string[0])
        };
        var groups = RenameSheetPlan.Groups(snapshots).ToDictionary(group => group.OldName, StringComparer.OrdinalIgnoreCase);
        Check(groups["common"].Books.Length == 3 && groups["Partial"].Books.Length == 2 && groups["Only"].Books.Length == 1,
            "shared, partial and unique names count distinct books");
        var draft = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            { { "Common", "Common new" }, { "Only", "Other" }, { "Other", "Only" }, { "Partial", "" } };
        var plans = RenameSheetPlan.Build(snapshots, draft);
        Check(plans.Length == 3 && plans[0].Changes.Length == 3 && plans[1].Changes.Length == 1 &&
            plans[1].Changes[0].OldName == "common" && plans[2].Changes.Length == 1, "blank and swap drafts match across books");
        foreach (string rejected in new[] { "Chart", "Partial", "a/b", "'Name", "History", new string('字', 32) })
        {
            bool failed = false;
            try { RenameSheetPlan.Build(snapshots, new Dictionary<string, string> { { "Only", rejected } }); }
            catch (InvalidOperationException) { failed = true; }
            Check(failed, "invalid or colliding name is blocked: " + rejected);
        }
        Check(RenameSheetPlan.Build(snapshots, new Dictionary<string, string> { { "Only", "ONLY" } })[0].Changes.Length == 1,
            "case-only rename is effective");

        string root = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sheet-tools-fixtures-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string path = Path.Combine(root, "save-failure.xlsx");
        string lockFile = Path.Combine(root, "~$lock.xlsx");
        string nativeFile = Path.Combine(root, "native.et");
        try
        {
            File.WriteAllText(path, "original");
            File.WriteAllText(lockFile, "");
            File.WriteAllText(nativeFile, "");
            Check(WorkbookToolSources.FolderFiles(root).SequenceEqual(new[] { nativeFile, path }), "folder filters temporary files and includes WPS books");

            var app = new RenameProbeApplication(new RenameProbeWorkbook(path, "A", "B"));
            using (var targets = new WorkbookToolSources(app))
            {
                var host = new RenameSheetsHost(targets, root);
                var request = new Dictionary<string, string> { { "A", "B" }, { "B", "A" } };
                var plan = RenameSheetPlan.Build(new[] { host.Scan(targets.Current) }, request).Single();
                host.Preflight(plan);
                bool failed = false;
                try { host.Apply(plan); }
                catch (IOException error) { failed = error.Message.Contains("simulated save failure"); }
                Check(failed && WorkbookToolSources.Names(app.ActiveWorkbook, true).SequenceEqual(new[] { "A", "B" }) &&
                    File.ReadAllText(path) == "original", "failed save restores swapped names and original bytes");
                Check(app.EnableEvents && app.ScreenUpdating && !Directory.EnumerateFiles(root, "workbook-*").Any(),
                    "rollback restores host settings and removes verified disposable backup");
                File.WriteAllText(path, "concurrent update");
                bool stale = false;
                try { host.Preflight(plan); }
                catch (IOException) { stale = true; }
                Check(stale, "preflight rejects changed disk version");
            }
        }
        finally
        {
            File.Delete(path);
            File.Delete(lockFile);
            File.Delete(nativeFile);
            if (!Directory.EnumerateFileSystemEntries(root).Any()) Directory.Delete(root);
        }
    }

    private static RenameSheetSnapshot SheetSample(string book, string[] names, string[] otherTabs)
    {
        return new RenameSheetSnapshot(new WorkbookToolBook(book, book, null, null, true), names, names.Concat(otherTabs).ToArray(),
            null, null, false);
    }
}

public sealed class RenameProbeApplication
{
    public RenameProbeWorkbook ActiveWorkbook { get; private set; }
    public RenameProbeApplication(RenameProbeWorkbook book) { ActiveWorkbook = book; ScreenUpdating = EnableEvents = true; }
    public RenameProbeApplication Workbooks { get { return this; } }
    public int Count { get { return 1; } }
    public object Item(int index) { return ActiveWorkbook; }
    public bool ScreenUpdating { get; set; }
    public bool EnableEvents { get; set; }
}

public sealed class RenameProbeWorkbook
{
    public string FullName { get; private set; }
    public string Name { get { return System.IO.Path.GetFileName(FullName); } }
    public string Path { get { return System.IO.Path.GetDirectoryName(FullName); } }
    public bool ReadOnly { get { return false; } }
    public bool ProtectStructure { get { return false; } }
    public RenameProbeWorkbook Sheets { get { return this; } }
    public RenameProbeWorkbook Worksheets { get { return this; } }
    private readonly Sheet[] sheets;
    public int Count { get { return sheets.Length; } }
    public RenameProbeWorkbook(string path, params string[] names)
    { FullName = path; sheets = names.Select(name => new Sheet { Name = name }).ToArray(); }
    public object Item(int i) { return sheets[i - 1]; }
    public object Item(string name) { return sheets.Single(item => item.Name == name); }
    public void Save() { throw new IOException("simulated save failure"); }
    public sealed class Sheet
    {
        public string Name { get; set; }
    }
}
