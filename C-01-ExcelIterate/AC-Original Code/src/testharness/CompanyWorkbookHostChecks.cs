using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Excel_Iterate;

// Public managed objects exercise the same late-bound calls without starting a host.
public sealed class CompanyPickRange
{
    public object Parent { get; set; } public int Row { get; set; } public int Column { get; set; }
    public bool MergeCells { get; set; }
    public CompanyFakeCount Areas { get { return new CompanyFakeCount { Count = 1 }; } }
    public CompanyFakeCount Rows { get { return new CompanyFakeCount { Count = 1 }; } }
    public CompanyFakeCount Columns { get { return new CompanyFakeCount { Count = 1 }; } }
}
public sealed class CompanyFakeCell
{
    public int Row { get; set; }
    public CompanyFakeEnd End { get; set; }
    public object Value2 { get; set; }
    public object NumberFormat { get; set; }
    public bool MergeCells { get; set; }
    public bool HasArray { get; set; }
    public bool HasFormula { get { return false; } }
}
public sealed class CompanyFakeEnd
{
    private readonly CompanyFakeCells cells;
    private readonly int column;
    public CompanyFakeEnd(CompanyFakeCells cells, int column) { this.cells = cells; this.column = column; }
    public CompanyFakeCell this[int direction] { get { return new CompanyFakeCell { Row = cells.LastRow(column) }; } }
}
public sealed class CompanyFakeRanges
{
    private readonly CompanyFakeCells cells;
    public CompanyFakeRanges(CompanyFakeCells cells) { this.cells = cells; }
    public CompanyFakeCell this[string address]
    {
        get
        {
            var match = System.Text.RegularExpressions.Regex.Match(address, @"^([A-Z]+)(\d+):([A-Z]+)(\d+)$");
            int column = 0; foreach (char letter in match.Groups[1].Value) column = column * 26 + letter - 'A' + 1;
            int lastColumn = 0; foreach (char letter in match.Groups[3].Value) lastColumn = lastColumn * 26 + letter - 'A' + 1;
            int first = int.Parse(match.Groups[2].Value), last = int.Parse(match.Groups[4].Value);
            object[,] values = new object[last - first + 1, lastColumn - column + 1];
            for (int row = first; row <= last; row++)
                for (int c = column; c <= lastColumn; c++) values[row - first, c - column] = cells.Item(row, c).Value2;
            cells.RangeReads++;
            return new CompanyFakeCell { Value2 = values };
        }
    }
}
public sealed class CompanyFakeCells
{
    public int RangeReads;
    private readonly Dictionary<string, CompanyFakeCell> data = new Dictionary<string, CompanyFakeCell>();
    public CompanyFakeCell Item(int row, int column)
    {
        string key = row + ":" + column;
        if (!data.ContainsKey(key)) data[key] = new CompanyFakeCell { NumberFormat = "0.00", Row = row, End = new CompanyFakeEnd(this, column) };
        return data[key];
    }
    public int LastRow(int column)
    {
        return data.Where(pair => pair.Key.EndsWith(":" + column) && pair.Value.Value2 != null)
            .Select(pair => pair.Value.Row).DefaultIfEmpty(1).Max();
    }
    public int LastColumn()
    {
        return data.Where(pair => pair.Value.Value2 != null).Select(pair => int.Parse(pair.Key.Split(':')[1])).DefaultIfEmpty(3).Max();
    }
}
public sealed class CompanyFakeCount { public int Count { get; set; } }
public sealed class CompanyFakeUsed
{
    public int ColumnCount = 3;
    public int Row { get { return 1; } }
    public CompanyFakeCount Rows { get { return new CompanyFakeCount { Count = 5 }; } }
    public int Column { get { return 1; } }
    public CompanyFakeCount Columns { get { return new CompanyFakeCount { Count = ColumnCount }; } }
}
public sealed class CompanyFakeSheet
{
    public object Parent { get; set; }
    public string Name { get; set; }
    public bool ProtectContents { get { return false; } }
    public CompanyFakeCount Rows { get { return new CompanyFakeCount { Count = 65536 }; } }
    public CompanyFakeCount Columns { get { return new CompanyFakeCount { Count = 256 }; } }
    public void Activate() { }
    public CompanyFakeUsed UsedRange { get { return new CompanyFakeUsed { ColumnCount = Cells.LastColumn() }; } }
    public CompanyFakeCells Cells { get; private set; }
    public CompanyFakeRanges Range { get { return new CompanyFakeRanges(Cells); } }
    public CompanyFakeSheet() { Cells = new CompanyFakeCells(); }
}
public sealed class CompanyFakeSheets
{
    public readonly CompanyFakeSheet Source = new CompanyFakeSheet { Name = "source" }, Lead = new CompanyFakeSheet { Name = "lead" };
    public int Count { get { return 2; } }
    public CompanyFakeSheet Item(object key) { return Convert.ToString(key) == "1" || Convert.ToString(key) == "source" ? Source : Lead; }
}
public sealed class CompanyFakeWindow { public bool Visible { get; set; } public CompanyFakeWindow() { Visible = true; } }
public sealed class CompanyFakeWindows
{
    public readonly CompanyFakeWindow Window = new CompanyFakeWindow();
    public int Count { get { return 1; } }
    public CompanyFakeWindow Item(int index) { return Window; }
}
public sealed class CompanyFakeBook
{
    public int FileFormat { get; set; }
    public string Path { get; set; }
    public string Name { get; set; }
    public string FullName { get; set; }
    public string MemoryContents = "unsaved edits";
    public int Copies;
    public void SaveCopyAs(string path) { Copies++; File.WriteAllText(path, MemoryContents); }
    public readonly CompanyFakeWindows Windows = new CompanyFakeWindows();
    public CompanyFakeSheets Worksheets { get; private set; }
    public bool ReadOnly { get; set; }
    public bool Closed, FailSave;
    public int Saved;
    public CompanyFakeBook() { Worksheets = new CompanyFakeSheets(); Worksheets.Source.Parent = Worksheets.Lead.Parent = this; }
    public void Save() { if (FailSave) throw new IOException("injected save failure"); Saved++; }
    public void Close(bool save) { Closed = true; }
    public void Activate() { if (Closed) throw new InvalidOperationException("cannot activate closed book"); }
}
public sealed class CompanyFakeBooks
{
    public bool UseCompanyHeaders;
    public bool UseSixColumnLead;
    public int CorruptIdentityColumn;
    public CompanyFakeBook LastSelection;
    public readonly CompanyFakeBook Template = new CompanyFakeBook();
    public readonly Dictionary<string, CompanyFakeBook> Outputs = new Dictionary<string, CompanyFakeBook>();
    public bool FailSave;
    public CompanyFakeBook Open(string path, int links, bool readOnly)
    {
        if (Path.GetFileName(path).StartsWith(".company-select-", StringComparison.Ordinal))
        {
            LastSelection = new CompanyFakeBook { ReadOnly = readOnly };
            return LastSelection;
        }
        if (!Path.GetFileName(path).StartsWith(".company-", StringComparison.Ordinal)) return Template;
        bool existing = Outputs.ContainsKey(path);
        if (!existing) Outputs[path] = new CompanyFakeBook();
        var book = Outputs[path]; book.ReadOnly = readOnly; book.Closed = false; book.FailSave = FailSave;
        book.Worksheets.Lead.Cells.Item(1, 2).Value2 = UseCompanyHeaders ? "公司简称" : "code";
        book.Worksheets.Lead.Cells.Item(1, 3).Value2 = UseCompanyHeaders ? "公司全称" : "full";
        if (UseCompanyHeaders)
        {
            book.Worksheets.Lead.Cells.Item(1, 1).Value2 = "序号";
            book.Worksheets.Lead.Cells.Item(1, 4).Value2 = "文件名称";
            book.Worksheets.Lead.Cells.Item(3, 1).Value2 = "其他行";
        }
        if (readOnly && CorruptIdentityColumn > 0) book.Worksheets.Lead.Cells.Item(2, CorruptIdentityColumn).Value2 = "旧模板内容";
        if (UseSixColumnLead)
        {
            string[] headers = { "时点", "期间", "序号", "公司简称", "公司全称", "文件名称" };
            for (int i = 0; i < headers.Length; i++) book.Worksheets.Lead.Cells.Item(1, i + 1).Value2 = headers[i];
            if (!existing)
            {
                book.Worksheets.Lead.Cells.Item(2, 1).Value2 = new DateTime(2028, 12, 31).ToOADate();
                book.Worksheets.Lead.Cells.Item(2, 1).NumberFormat = "yyyy/mm/dd";
                book.Worksheets.Lead.Cells.Item(2, 2).Value2 = "2028年度";
                book.Worksheets.Lead.Cells.Item(3, 3).Value2 = "其他行";
            }
        }
        return book;
    }
}
public sealed class CompanyFakeApp
{
    public CompanyFakeBooks Workbooks { get; private set; }
    public object ActiveWorkbook { get; set; }
    public object ActiveSheet { get { return null; } }
    public bool DisplayAlerts { get; set; }
    public bool EnableEvents { get; set; }
    public bool ScreenUpdating { get; set; }
    public bool AskToUpdateLinks { get; set; }
    public int AutomationSecurity { get; set; }
    public CompanyFakeApp() { Workbooks = new CompanyFakeBooks(); DisplayAlerts = EnableEvents = ScreenUpdating = AskToUpdateLinks = true; AutomationSecurity = 2; }
}
internal static class CompanyWorkbookHostChecks
{
    private static void FixedLeadTemplate(string folder, Action<bool, string> check)
    {
        var app = new CompanyFakeApp(); app.Workbooks.UseSixColumnLead = true;
        var parentApp = new CompanyFakeApp();
        string[] headers = { "时点", "期间", "序号", "公司简称", "公司全称", "文件名称" };
        for (int i = 0; i < headers.Length; i++)
        {
            app.Workbooks.Template.Worksheets.Lead.Cells.Item(1, i + 1).Value2 = headers[i];
            parentApp.Workbooks.Template.Worksheets.Lead.Cells.Item(1, i + 1).Value2 = headers[i];
        }
        for (int row = 2; row <= 3; row++)
        {
            var cells = parentApp.Workbooks.Template.Worksheets.Lead.Cells;
            cells.Item(row, 3).Value2 = "01-0" + row + "-";
            cells.Item(row, 4).Value2 = "简称" + row;
            cells.Item(row, 5).Value2 = "公司全称" + row;
            cells.Item(row, 6).Value2 = "！fixed-company-" + row + ".xlsx";
        }
        string templatePath = Path.Combine(folder, "six-column-template.xlsx"), parentPath = Path.Combine(folder, "six-column-parent.xlsx");
        File.WriteAllText(templatePath, "template"); File.WriteAllText(parentPath, "parent");
        using (var host = new CompanyWorkbookHost(app, templatePath))
        using (var parent = new CompanyWorkbookHost(parentApp, parentPath))
        using (var form = new CompanyWorkbookForm())
        {
            var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
            Func<string, object> field = name => typeof(CompanyWorkbookForm).GetField(name, flags).GetValue(form);
            form.OpenTemplate = path => path == templatePath ? host : parent;
            try
            {
                typeof(CompanyWorkbookForm).GetMethod("LoadTemplate", flags).Invoke(form, new object[] { templatePath });
                form.LoadParent(parentPath);
                ((System.Windows.Forms.NumericUpDown)field("first")).Value = 2;
                ((System.Windows.Forms.NumericUpDown)field("last")).Value = 3;
                ((System.Windows.Forms.TextBox)field("output")).Text = folder;
                var build = typeof(CompanyWorkbookForm).GetMethod("BuildRequest", flags);
                var request = (CompanyWorkbookRequest)build.Invoke(form, new object[] { false });
                check(request.UpdateStructureFields && request.TargetHeaderRow == 1 && request.TargetRow == 2,
                    "six-column template enables four-field writing at row two in ordinary list mode");
                check(!((System.Windows.Forms.NumericUpDown)field("leadRow")).Enabled && request.NameField == "文件名称" && request.CodeField == "公司简称",
                    "fixed Lead controls and parent field defaults match the supplied template");
                var preset = form.CapturePreset();
                preset.Name = "fixed-lead-fixture";
                preset.Values.Remove("parentWorkbook");
                preset.Values["targetRow"] = "9"; preset.Values["targetHeader"] = "4";
                preset.Values["targetCode"] = "序号"; preset.Values["update"] = "False";
                form.ApplyPreset(preset);
                var restored = (CompanyWorkbookRequest)build.Invoke(form, new object[] { false });
                check(restored.UpdateLead && restored.UpdateStructureFields && restored.TargetRow == 2 && restored.TargetHeaderRow == 1 && restored.TargetCodeField == "公司简称",
                    "legacy preset write positions and copy-only setting normalize to the fixed Lead template");
                form.StructureMode.Checked = true;
                var structure = (CompanyWorkbookRequest)build.Invoke(form, new object[] { false });
                check(structure.UpdateStructureFields && structure.TargetRow == 2, "architecture mode uses the same fixed Lead row");
                form.StructureMode.Checked = false;
                var rows = host.Preview(request, delegate { }, parent);
                check(rows.Count == 2 && rows[0].Sequence == "01-02-" && rows[1].Sequence == "01-03-", "ordinary parent Lead reading retains each company sequence");
                foreach (var row in rows) host.Generate(request, row, CompanyWorkbookHost.UpdateLead);
                foreach (var row in rows)
                {
                    var output = app.Workbooks.Outputs.Values.Single(book => Convert.ToString(book.Worksheets.Lead.Cells.Item(2, 6).Value2) == Path.GetFileName(row.OutputPath)).Worksheets.Lead.Cells;
                    check(Convert.ToString(output.Item(2, 3).Value2) == row.Sequence && Convert.ToString(output.Item(2, 4).Value2) == row.Code && Convert.ToString(output.Item(2, 5).Value2) == row.FullName,
                        "C2 through F2 contain the current company identity " + row.Row);
                    check(Convert.ToDouble(output.Item(2, 1).Value2) == new DateTime(2028, 12, 31).ToOADate() && Convert.ToString(output.Item(2, 2).Value2) == "2028年度" && Convert.ToString(output.Item(2, 1).NumberFormat) == "yyyy/mm/dd" && Convert.ToString(output.Item(3, 3).Value2) == "其他行",
                        "date, period, date formatting and other rows survive generation " + row.Row);
                }
            }
            finally
            {
                typeof(CompanyWorkbookForm).GetField("host", flags).SetValue(form, null);
                typeof(CompanyWorkbookForm).GetField("parentHost", flags).SetValue(form, null);
            }
        }
    }
    private static void StructureLeadFields(string folder, Action<bool, string> check, Action<Action, string> reject)
    {
        var app = new CompanyFakeApp(); app.Workbooks.UseCompanyHeaders = true;
        var cells = app.Workbooks.Template.Worksheets.Lead.Cells;
        string[] headers = { "序号", "公司简称", "公司全称", "文件名称" };
        for (int i = 0; i < headers.Length; i++) cells.Item(1, i + 1).Value2 = headers[i];
        string template = Path.Combine(folder, "four-field-template.xlsx"); File.WriteAllText(template, "fixture");
        var task = new CompanyStructureTask { Row = 2, Sequence = "01-", ShortName = "合肥高新控股",
            FullName = "合肥高新控股集团有限公司", FileName = "！01-合肥高新控股集团有限公司.xlsx" };
        var request = new CompanyWorkbookRequest { TargetSheet = "lead", TargetHeaderRow = 1, TargetRow = 2,
            TargetCodeField = "公司简称", TargetNameField = "公司全称", Output = folder, UpdateLead = true, UpdateStructureFields = true };
        using (var host = new CompanyWorkbookHost(app, template))
        {
            var records = host.PreviewStructure(request, CompanyStructureTasks.Records(new[] { task }), false, false);
            host.Generate(request, records[0], CompanyWorkbookHost.UpdateLead);
            var output = app.Workbooks.Outputs.Values.Single().Worksheets.Lead.Cells;
            check(Convert.ToString(output.Item(2, 1).Value2) == "01-" && Convert.ToString(output.Item(2, 4).Value2) == task.FileName,
                "architecture generation updates Lead sequence and exact filename including the full-width exclamation mark");
            check(Convert.ToString(output.Item(2, 2).Value2) == task.ShortName && Convert.ToString(output.Item(2, 3).Value2) == task.FullName,
                "architecture generation writes company short and full names in the same Lead row");
            check(Convert.ToString(output.Item(3, 1).Value2) == "其他行" && Convert.ToString(output.Item(2, 1).NumberFormat) == "0.00",
                "four-field writing preserves other rows and cell formatting");
            foreach (int column in new[] { 1, 4 })
            {
                string title = headers[column - 1]; cells.Item(1, column).Value2 = "";
                reject(delegate { host.ValidateStructureTarget(request); }, "missing Lead identity header blocks preflight column " + column);
                cells.Item(1, column).Value2 = title;
                cells.Item(2, column).MergeCells = true;
                reject(delegate { host.ValidateStructureTarget(request); }, "merged Lead identity cell blocks preflight column " + column);
                cells.Item(2, column).MergeCells = false;
                task.FileName = "corrupt-identity-" + column + ".xlsx";
                var row = host.PreviewStructure(request, CompanyStructureTasks.Records(new[] { task }), false, false)[0];
                app.Workbooks.CorruptIdentityColumn = column;
                reject(delegate { host.Generate(request, row, CompanyWorkbookHost.UpdateLead); }, "saved Lead identity mismatch blocks publication column " + column);
                check(!File.Exists(row.OutputPath), "mismatched Lead identity has no published output column " + column);
                app.Workbooks.CorruptIdentityColumn = 0;
            }
            cells.Item(1, 4).Value2 = "过程表文件名称";
            host.ValidateStructureTarget(request);
            check(true, "Lead filename header also accepts the architecture field name");
        }
    }
    internal static void Run(string folder, Action<bool, string> check, Action<Action, string> reject)
    {
        StructureLeadFields(folder, check, reject);
        FixedLeadTemplate(folder, check);
        var currentApp = new CompanyFakeApp();
        reject(delegate { CompanyWorkbookHost.FromCurrent(currentApp); }, "current template requires open workbook");
        var original = new CompanyFakeBook { FileFormat = 51, Path = "", Name = "Book1" };
        currentApp.ActiveWorkbook = original;
        using (var currentHost = CompanyWorkbookHost.FromCurrent(currentApp))
        {
            check(File.ReadAllText(currentHost.Snapshot) == "unsaved edits", "current template includes in-memory contents");
            check(original.Copies == 1 && original.Saved == 0 && !original.Closed, "snapshot does not save or close original");
            check(currentHost.TemplateSource == "Book1.xlsx", "unsaved current workbook gets supported template suffix");
        }
        check(!original.Closed && original.Windows.Window.Visible, "disposing snapshot leaves current workbook open and visible");
        original.FileFormat = 52;
        reject(delegate { CompanyWorkbookHost.FromCurrent(currentApp); }, "macro format cannot silently lose macros");
        var fiveColumnApp = new CompanyFakeApp();
        var fiveCells = fiveColumnApp.Workbooks.Template.Worksheets.Source.Cells;
        string[] titles = { "序号", "公司简称", "级次", "公司全称", "过程表文件名称" };
        for (int c = 0; c < titles.Length; c++) fiveCells.Item(1, c + 1).Value2 = titles[c];
        object[] parentData = { "03-", "甲集团", "1级", "甲集团有限公司", "甲集团.xlsx" };
        object[] childData = { "03-01-", "乙公司", "2级", "乙公司有限公司", "乙公司.xlsx" };
        for (int c = 0; c < titles.Length; c++)
        {
            fiveCells.Item(2, c + 1).Value2 = parentData[c];
            fiveCells.Item(4, c + 1).Value2 = childData[c];
        }
        fiveCells.Item(10000, 6).Value2 = "模板之外的备注";
        string fiveColumnFile = Path.Combine(folder, "five-column-structure.xlsx"); File.WriteAllText(fiveColumnFile, "fixture");
        using (var picker = new CompanyStructurePicker { SimpleMode = true, OpenSource = path => new CompanyWorkbookHost(fiveColumnApp, path) })
        {
            picker.LoadSource(fiveColumnFile);
            var all = picker.All();
            check(all.Count == 2 && all[0].Row == 2 && all[1].Row == 4, "five-column template reads the first data row and skips blank rows");
            check(all[1].ShortName == "乙公司" && all[1].FullName == "乙公司有限公司" && all[1].Level == "2级" && all[1].FileName == "乙公司.xlsx",
                "five-column template pairs short name, level, full name and filename correctly");
            check(picker.Selected().Count == 1 && picker.Selected()[0].Sequence == "03-01-", "five-column template selects leaf companies");
            check(all.All(task => task.ParentFullName == "") && fiveCells.RangeReads == 6,
                "five-column template reads one header and five data ranges without consuming extra columns");
            check(picker.Configuration()["structureFirst"] == "2" && picker.Configuration()["structureFile"] == "E", "five-column preset captures actual template mapping");
        }
        var legacyHeaders = new Dictionary<string, int> { { "序号", 1 }, { "简称", 3 }, { "级次", 4 }, { "公司名称", 5 }, { "过程表文件名称", 7 } };
        var legacyColumns = CompanyStructureColumns.FromHeaders(legacyHeaders);
        check(legacyColumns.FirstRow == 3 && legacyColumns.FileName == 7 && legacyColumns.ParentName == 6, "legacy architecture layout remains readable");
        reject(delegate { CompanyStructureColumns.FromHeaders(new Dictionary<string, int> { { "序号", 1 } }); }, "incomplete architecture headers report an explicit format error");
        var architectureApp=new CompanyFakeApp();var ac=architectureApp.Workbooks.Template.Worksheets.Source.Cells;
        ac.Item(3,1).Value2="03-";ac.Item(3,2).Value2="父简称";ac.Item(3,3).Value2="父全称";ac.Item(3,4).Value2="03-父（合并）.xls";ac.Item(3,5).Value2="1级";
        ac.Item(4,1).Value2="03-01-";ac.Item(4,2).Value2="子简称";ac.Item(4,3).Value2="子全称";ac.Item(4,4).Value2="03-01-子.xls";ac.Item(4,5).Value2="2级";
        var ah=architectureApp.Workbooks.Template.Worksheets.Lead.Cells;ah.Item(1,2).Value2="code";ah.Item(1,3).Value2="full";
        string architectureFile=Path.Combine(folder,"structure-template.xls");File.WriteAllText(architectureFile,"fixture");
        using(var architectureHost=new CompanyWorkbookHost(architectureApp,architectureFile))
        {
            var tasks=architectureHost.StructureRows("source",new CompanyStructureColumns{Sequence=1,ShortName=2,FullName=3,FileName=4,Level=5});CompanyStructureTasks.Classify(tasks,false);
            check(ac.RangeReads == 6, "architecture loads each selected column in one range call");
            check(tasks.Count==2&&!tasks[0].Leaf&&tasks[1].Leaf,"architecture reader pairs fields by original row");
            var external=new CompanyWorkbookRequest{TargetSheet="lead",TargetHeaderRow=1,TargetRow=3,TargetCodeField="code",TargetNameField="full",Output=folder,UpdateLead=true};
            var rows=architectureHost.PreviewStructure(external,CompanyStructureTasks.Records(new[]{tasks[1]}),false,false);
            check(Path.GetFileName(rows[0].OutputPath)=="03-01-子.xls","external tasks preserve exact filename without duplicate suffix");
            architectureHost.Generate(external,rows[0],CompanyWorkbookHost.UpdateLead);
            check(File.Exists(rows[0].OutputPath),"external tasks generate without a source summary sheet or source fields");
            var empty=new CompanyWorkbookRecord{Row=5,Name="empty-short.xls",Code="",FullName="完整全称"};
            reject(delegate{architectureHost.PreviewStructure(external,new[]{empty},false,false);},"missing architecture short name is explicit validation error");
            check(architectureHost.PreviewStructure(external,new[]{empty},false,true).Count==1,"empty short name requires explicit policy");
            int blockedCount=0;string blockedReason=null;
            var valid=new CompanyWorkbookRecord{Row=6,Name="valid-short.xls",Code="有效简称",FullName="有效全称"};
            var mixed=architectureHost.PreviewStructure(external,new[]{empty,valid},false,false,delegate(CompanyWorkbookRecord row,string reason){blockedCount++;blockedReason=reason;});
            check(mixed.Count==1&&mixed[0].Name==valid.Name&&blockedCount==1&&blockedReason.Contains("简称为空"),"missing short name blocks only that item and keeps valid tasks");
            int duplicateBlocks=0;
            var same=new CompanyWorkbookRecord{Row=7,Name="duplicate.xls",Code="甲",FullName="甲全称"};
            var same2=new CompanyWorkbookRecord{Row=8,Name="duplicate.xls",Code="乙",FullName="乙全称"};
            var unique=architectureHost.PreviewStructure(external,new[]{same,same2,valid},false,false,delegate(CompanyWorkbookRecord row,string reason){duplicateBlocks++;});
            check(unique.Count==1&&duplicateBlocks==2,"duplicate filenames block every conflicting item without picking first");
            reject(delegate{architectureHost.PreviewStructure(external,new[]{new CompanyWorkbookRecord{Row=6,Name="wrong.xlsx",Code="简称",FullName="全称"}},false,false);},"template format mismatch cannot silently rename architecture output");
            for (int row = 5; row <= 1004; row++)
            {
                ac.Item(row, 1).Value2 = row.ToString();
                ac.Item(row, 3).Value2 = "批量公司" + row;
            }
            ac.RangeReads = 0;
            var bulkTasks = architectureHost.StructureRows("source", new CompanyStructureColumns { Sequence = 1, ShortName = 2, FullName = 3, FileName = 4, Level = 5 });
            check(bulkTasks.Count == 1002 && bulkTasks.Last().Row == 1004 && ac.RangeReads == 6,
                "a thousand more architecture records still use six range reads and preserve source row numbers");
        }
        var request = new CompanyWorkbookRequest { SourceSheet = "source", TargetSheet = "lead", NameField = "name", CodeField = "code", FullNameField = "full", TargetCodeField = "code", TargetNameField = "full", Output = folder, HeaderRow = 1, FirstRow = 3, LastRow = 5, TargetHeaderRow = 1, TargetRow = 8, UpdateLead = true };
        var app = new CompanyFakeApp(); var cells = app.Workbooks.Template.Worksheets.Source.Cells;
        cells.Item(1, 1).Value2 = "name"; cells.Item(1, 2).Value2 = "code"; cells.Item(1, 3).Value2 = "full";
        for (int row = 3; row <= 5; row++) { cells.Item(row, 1).Value2 = "Fixture" + row + ".xlsx"; cells.Item(row, 2).Value2 = "=literal" + row; cells.Item(row, 3).Value2 = "Full" + row; }
        var lead = app.Workbooks.Template.Worksheets.Lead.Cells; lead.Item(1, 2).Value2 = "code"; lead.Item(1, 3).Value2 = "full";
        byte[] bytes = new byte[] { 1, 2, 3, 99, 0 }; string template = Path.Combine(folder, "template.xls"); File.WriteAllBytes(template, bytes);
        // A separate workbook process may keep a writer handle while permitting reads.
        using (File.Open(template, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
        using (var sharedHost = new CompanyWorkbookHost(new CompanyFakeApp(), template))
        {
            check(File.ReadAllBytes(sharedHost.Snapshot).SequenceEqual(bytes),
                "template holding a shared writer handle can be snapshotted");
        }
        string snapshot;
        using (var host = new CompanyWorkbookHost(app, template))
        {
            snapshot = host.Snapshot;
            var parentApp = new CompanyFakeApp();
            var parentCells = parentApp.Workbooks.Template.Worksheets.Lead.Cells;
            parentCells.Item(1, 1).Value2 = "name"; parentCells.Item(1, 2).Value2 = "code"; parentCells.Item(1, 3).Value2 = "full";
            parentCells.Item(3, 1).Value2 = "FromParent.xlsx";
            parentCells.Item(3, 2).Value2 = "P01"; parentCells.Item(3, 3).Value2 = "Parent company";
            string parentPath = Path.Combine(folder, "parent.xlsx"); File.WriteAllText(parentPath, "parent fixture");
            using (var parent = new CompanyWorkbookHost(parentApp, parentPath))
            {
                var parentRequest = new CompanyWorkbookRequest { SourceSheet = "lead", HeaderRow = 1, FirstRow = 3, LastRow = 3,
                    NameField = "name", CodeField = "code", FullNameField = "full", TargetSheet = "lead", TargetHeaderRow = 1,
                    TargetRow = 8, TargetCodeField = "code", TargetNameField = "full", UpdateLead = true, Output = folder };
                var parentRows = host.Preview(parentRequest, delegate { }, parent);
                check(parentRows.Count == 1 && parentRows[0].Code == "P01" && parentRows[0].FullName == "Parent company",
                    "company records come from parent Lead instead of template contents");
                check(Path.GetFileName(parentRows[0].OutputPath) == "FromParent.xls", "output format comes from template when parent uses a different format");
                host.Generate(parentRequest, parentRows[0], CompanyWorkbookHost.UpdateLead);
                check(app.Workbooks.Outputs.Values.Any(book => Convert.ToString(book.Worksheets.Lead.Cells.Item(8, 2).Value2) == "P01"),
                    "generated template receives parent Lead values");
                app.Workbooks.Outputs.Clear();
                using (var parentForm = new CompanyWorkbookForm())
                {
                    parentForm.OpenTemplate = delegate { return parent; };
                    parentForm.LoadParent(parentPath);
                    var field = typeof(CompanyWorkbookForm).GetField("source", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                    var choice = (System.Windows.Forms.ComboBox)field.GetValue(parentForm);
                    check(choice.Items.Count == 1 && choice.Text == "lead", "parent selection defaults source to Lead without template source sheets");
                    typeof(CompanyWorkbookForm).GetField("parentHost", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic).SetValue(parentForm, null);
                }
            }
            check(!app.Workbooks.Template.Windows.Window.Visible, "background template reader stays hidden");
            cells.Item(2, 1).Value2 = "newname"; cells.Item(2, 2).Value2 = "newcode"; cells.Item(2, 3).Value2 = "newfull";
            using (var form = new CompanyWorkbookForm())
            {
                var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                Func<string, object> field = delegate(string key) { return typeof(CompanyWorkbookForm).GetField(key, flags).GetValue(form); };
                typeof(CompanyWorkbookForm).GetField("host", flags).SetValue(form, host);
                typeof(CompanyWorkbookForm).GetField("parentHost", flags).SetValue(form, host);
                ((System.Windows.Forms.TextBox)field("template")).Text = host.TemplateSource;
                try
                {
                    var sourceChoice = (System.Windows.Forms.ComboBox)field("source"); sourceChoice.Items.AddRange(new object[] { "source", "lead" }); sourceChoice.SelectedIndex = 0;
                    var targetChoice = (System.Windows.Forms.ComboBox)field("target"); targetChoice.Items.AddRange(new object[] { "source", "lead" }); targetChoice.SelectedIndex = 1;
                    ((System.Windows.Forms.NumericUpDown)field("first")).Value = 50; ((System.Windows.Forms.NumericUpDown)field("last")).Value = 80;
                    form.ApplyPicked("data", new CompanyWorkbookSelection { Sheet = "source", Row = 3, LastRow = 9, Column = 1 });
                    var built = (CompanyWorkbookRequest)typeof(CompanyWorkbookForm).GetMethod("BuildRequest", flags).Invoke(form, new object[] { false });
                    check(built.FirstRow == 3 && built.LastRow == 9, "new selected interval replaces previously typed row numbers");
                    form.ApplyPicked("code", new CompanyWorkbookSelection { Sheet = "source", Row = 2, LastRow = 2, Column = 2, Field = "newcode" });
                    built = (CompanyWorkbookRequest)typeof(CompanyWorkbookForm).GetMethod("BuildRequest", flags).Invoke(form, new object[] { false });
                    check(built.HeaderRow == 2 && built.CodeField == "newcode" && built.FirstRow == 0 && built.LastRow == 0, "new field selection replaces header and field rather than retaining old manual values");
                    form.ApplyPicked("code", new CompanyWorkbookSelection { Sheet = "lead", Row = 1, LastRow = 1, Column = 2, Field = "code" });
                    built = (CompanyWorkbookRequest)typeof(CompanyWorkbookForm).GetMethod("BuildRequest", flags).Invoke(form, new object[] { false });
                    check(built.SourceSheet == "lead" && built.HeaderRow == 1 && built.CodeField == "code", "new field can replace old sheet context inside snapshot");
                    ((System.Windows.Forms.NumericUpDown)field("leadRow")).Value = 99;
                    form.ApplyPicked("leadRow", new CompanyWorkbookSelection { Sheet = "lead", Row = 8, LastRow = 8, Column = 2 });
                    check(((System.Windows.Forms.NumericUpDown)field("leadRow")).Value == 8 && ((System.Windows.Forms.NumericUpDown)field("leadRow")).Text == "8", "selected target row replaces displayed and stored previous values");
                    var preset = form.CapturePreset(); preset.Name = "fixture";
                    ((System.Windows.Forms.NumericUpDown)field("first")).Value = 50;
                    preset.Values["stripSuffix"] = "False";
                    form.ApplyPreset(preset);
                    check(!form.CapturePreset().Values.ContainsKey("stripSuffix"), "legacy suffix setting is ignored and excluded from new presets");
                    check(((System.Windows.Forms.NumericUpDown)field("first")).Value == decimal.Parse(preset.Values["first"]), "company preset restores configured rows");
                    check(typeof(CompanyWorkbookForm).GetField("confirmed", flags) == null,
                        "company window omits the manual confirmation switch");
                    preset.Values["naming"] = "missing-field";
                    reject(delegate { form.ApplyPreset(preset); }, "company preset missing header rejected before apply");
                    string before = form.CapturePreset().Values["first"];
                    var invalidTemplateApp = new CompanyFakeApp();
                    preset.Context = Path.Combine(folder, "relocated-template.xls");
                    File.Copy(template, preset.Context);
                    form.OpenTemplate = delegate(string path) { return new CompanyWorkbookHost(invalidTemplateApp, path); };
                    reject(delegate { form.ApplyPreset(preset); }, "new preset template is validated before replacing current reader");
                    check(invalidTemplateApp.Workbooks.Template.Closed && !app.Workbooks.Template.Closed, "invalid candidate closes its own read copy and retains old reader");
                    check(form.CapturePreset().Values["first"] == before && ReferenceEquals(typeof(CompanyWorkbookForm).GetField("host", flags).GetValue(form), host), "failed relocated preset leaves old parameters and binding unchanged");
                }
                finally { typeof(CompanyWorkbookForm).GetField("host", flags).SetValue(form, null); typeof(CompanyWorkbookForm).GetField("parentHost", flags).SetValue(form, null); }
            }
            var stages = new List<string>();
            var selected = host.Pick("sourceHeader", request, delegate(object b) { check(stages.Count == 3 && stages[2] == null, "preparation ends before native selection"); return new CompanyPickRange { Parent = ((CompanyFakeBook)b).Worksheets.Source, Row = 1, Column = 1 }; }, stages.Add);
            check(selected.Sheet == "source" && selected.Row == 1 && app.Workbooks.LastSelection.ReadOnly && app.Workbooks.LastSelection.Closed && app.Workbooks.LastSelection.Saved == 0, "snapshot picker returns header coordinates and closes only its readonly copy without saving");
            selected = host.Pick("code", request, delegate(object b) { return new CompanyPickRange { Parent = ((CompanyFakeBook)b).Worksheets.Source, Row = 1, Column = 2 }; });
            check(selected.Field == "code" && !app.Workbooks.Template.Closed, "field picker resolves column from immutable reader headers");
            check(host.Pick("data", request, delegate { return false; }) == null && app.Workbooks.LastSelection.Closed, "native cancellation closes selection copy and preserves reader");
            var otherSheet = host.Pick("code", request, delegate(object b) { return new CompanyPickRange { Parent = ((CompanyFakeBook)b).Worksheets.Lead, Row = 1, Column = 2 }; });
            check(otherSheet.Sheet == "lead" && otherSheet.Field == "code", "field picker can replace old sheet context within the same snapshot");
            reject(delegate { host.Pick("data", request, delegate(object b) { return new CompanyPickRange { Parent = ((CompanyFakeBook)b).Worksheets.Lead, Row = 3, Column = 2 }; }); }, "data still requires configured source sheet");
            reject(delegate { host.Pick("code", request, delegate { return new CompanyPickRange { Parent = app.Workbooks.Template.Worksheets.Source, Row = 1, Column = 2 }; }); }, "original or other workbook selection rejected");
            check(Directory.GetFiles(Path.GetDirectoryName(snapshot), ".company-select-*").Length == 0 && app.DisplayAlerts && app.ScreenUpdating && app.EnableEvents, "picker cancellation and invalid selections clean temporary files and restore host settings");
            var rows = host.Preview(request, delegate { }); check(rows.Count == 3 && rows[0].Row == 3, "custom start row");
            check(Path.GetFileName(rows[0].OutputPath) == "Fixture3.xls" && rows[0].Name == "Fixture3.xlsx" && app.Workbooks.Outputs.Count == 0, "real preview pipeline normalizes names without generating workbooks");
            cells.Item(1, 3).Value2 = "code"; reject(delegate { host.Headers("source", 1); }, "duplicate header"); cells.Item(1, 3).Value2 = "full";
            cells.Item(4, 1).Value2 = "Fixture3"; reject(delegate { host.Preview(request, delegate { }); }, "duplicate company"); cells.Item(4, 1).Value2 = "Fixture4";
            cells.Item(4, 2).Value2 = ""; reject(delegate { host.Preview(request, delegate { }); }, "empty code"); cells.Item(4, 2).Value2 = "=literal4";
            lead.Item(8, 2).MergeCells = true; reject(delegate { host.Preview(request, delegate { }); }, "merged target"); lead.Item(8, 2).MergeCells = false;
            foreach (var row in rows) host.Generate(request, row, CompanyWorkbookHost.UpdateLead);
            check(app.Workbooks.Outputs.Count == 3 && app.Workbooks.Outputs.Values.All(b => b.Closed && b.Saved == 1), "owned books saved closed");
            check(app.Workbooks.Outputs.Values.Select(b => Convert.ToString(b.Worksheets.Lead.Cells.Item(8, 2).Value2)).Distinct().Count() == 3, "per-row association");
            check(app.Workbooks.Outputs.Values.All(b => Convert.ToString(b.Worksheets.Lead.Cells.Item(8, 2).NumberFormat) == "0.00" && b.Worksheets.Lead.Cells.Item(7, 2).Value2 == null), "format and other rows preserved");
            request.UpdateLead = false; var copy = new CompanyWorkbookRecord { Row = 3, Name = "Copy", OutputPath = Path.Combine(folder, "Copy.xls") };
            host.Generate(request, copy, null); check(File.ReadAllBytes(copy.OutputPath).SequenceEqual(bytes), "copy-only byte preservation");
            request.UpdateLead = true; app.Workbooks.FailSave = true;
            string failedPath = Path.Combine(folder, "Failure.xls");
            try { host.Generate(request, new CompanyWorkbookRecord { OutputPath = failedPath, Code = "failed", FullName = "failed" }, CompanyWorkbookHost.UpdateLead); throw new Exception("expected save failure"); } catch (IOException) { check(true, "save fault observed"); }
            check(!File.Exists(failedPath) && Directory.GetFiles(folder, ".company-*").Length == 0 && app.Workbooks.Outputs.Values.All(b => b.Closed), "failed output closed unpublished cleaned");
            check(app.DisplayAlerts && app.EnableEvents && app.ScreenUpdating && app.AskToUpdateLinks && app.AutomationSecurity == 2, "settings restored after failure");
            request.UpdateLead = false;
            try { host.Generate(request, copy, null); throw new Exception("expected collision"); } catch (IOException) { check(File.ReadAllBytes(copy.OutputPath).SequenceEqual(bytes), "publish race refuses overwrite"); }
            app.ActiveWorkbook = app.Workbooks.Template;
        }
        check(!File.Exists(snapshot) && app.Workbooks.Template.Closed && File.ReadAllBytes(template).SequenceEqual(bytes), "snapshot cleaned original unchanged");
    }
}
