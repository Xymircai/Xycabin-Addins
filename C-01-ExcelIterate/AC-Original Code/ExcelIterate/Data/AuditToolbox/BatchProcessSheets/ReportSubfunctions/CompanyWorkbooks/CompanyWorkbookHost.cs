using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Excel_Iterate
{
    internal sealed class CompanyWorkbookStateException : InvalidOperationException
    {
        internal CompanyWorkbookStateException(string message) : base(message) { }
    }
    // All COM operations stay on the host STA. Only disk snapshots are opened.
    internal sealed class CompanyWorkbookHost : IDisposable
    {
        private readonly object app;
        private readonly ComBag held = new ComBag();
        private object book;
        private readonly string folder;
        internal readonly string Snapshot;
        internal readonly string TemplateSource;
        internal readonly List<string> Sheets = new List<string>();
        internal CompanyWorkbookHost(object application, string template) : this(application, template, null) { }
        internal static CompanyWorkbookHost FromOpenOrDisk(object application, string path)
        {
            string full = Path.GetFullPath(path);
            using (var refs = new ComBag())
            {
                dynamic books = refs.Own(((dynamic)application).Workbooks);
                for (int i = 1; i <= Convert.ToInt32(books.Count); i++)
                {
                    dynamic current = refs.Own(books.Item(i));
                    if (string.Equals(Convert.ToString(current.FullName), full, StringComparison.OrdinalIgnoreCase)) return new CompanyWorkbookHost(application, full, (object)current);
                }
            }
            return new CompanyWorkbookHost(application, full);
        }
        internal static CompanyWorkbookHost FromCurrent(object application)
        {
            using (var refs = new ComBag())
            {
                dynamic current = refs.Own(((dynamic)application).ActiveWorkbook);
                if (current == null) throw new InvalidOperationException("请先打开需要作为模板的工作簿。");
                int format = Convert.ToInt32(current.FileFormat);
                string extension = format == 51 ? ".xlsx" : (format == 56 || format == -4143) ? ".xls" : null;
                if (extension == null) throw new InvalidOperationException("当前工作簿格式暂不支持，请使用 .xlsx 或 .xls 模板；不会自动转换或丢弃宏。");
                string path = Convert.ToString(current.Path);
                string name = Convert.ToString(current.Name);
                string source = string.IsNullOrEmpty(path) ? name + extension : Convert.ToString(current.FullName);
                return new CompanyWorkbookHost(application, source, (object)current);
            }
        }
        private CompanyWorkbookHost(object application, string template, object current)
        {
            app = application;
            TemplateSource = template;
            string extension = Path.GetExtension(template).ToLowerInvariant();
            if (extension != ".xlsx" && extension != ".xls") throw new InvalidOperationException("模板仅支持 .xlsx 和 .xls。");
            folder = Path.Combine(Path.GetTempPath(), "ExcelIterate-Company-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            Snapshot = Path.Combine(folder, Path.GetFileName(template));
            try
            {
                // SaveCopyAs snapshots in-memory edits without saving or closing the original.
                if (current != null) ((dynamic)current).SaveCopyAs(Snapshot);
                else SummaryFileBatch.CopyInputSnapshot(template, Snapshot);
                string reading = Path.Combine(folder, "read-" + Guid.NewGuid().ToString("N") + extension);
                File.Copy(Snapshot, reading, false);
                using (var quiet = new CompanyWorkbookQuiet(app))
                {
                    dynamic books = held.Own(((dynamic)app).Workbooks);
                    book = held.Own(books.Open(reading, 0, true));
                    if (book == null) throw new InvalidOperationException("无法打开模板读取副本。");
                    MigrationWindowScope.SetOwnedVisible(book, false);
                    using (var bag = new ComBag())
                    {
                        dynamic sheets = bag.Own(((dynamic)book).Worksheets);
                        for (int i = 1; i <= Convert.ToInt32(sheets.Count); i++)
                            using (var one = new ComBag()) Sheets.Add(Convert.ToString(((dynamic)one.Own(sheets.Item(i))).Name));
                    }
                }
            }
            catch { Dispose(); throw; }
        }
        private object Sheet(string name, ComBag bag)
        {
            if (!Sheets.Contains(name)) throw new InvalidOperationException("工作表不存在：" + name);
            dynamic sheets = bag.Own(((dynamic)book).Worksheets);
            return bag.Own(sheets.Item(name));
        }
        internal List<string[]> ReportRows(string name,int[] columns)
        {
            var result=new List<string[]>();using(var bag=new ComBag())
            {dynamic sheet=Sheet(name,bag),used=bag.Own(sheet.UsedRange),rows=bag.Own(used.Rows);int last=Convert.ToInt32(used.Row)+Convert.ToInt32(rows.Count)-1;if(last>100000)throw new InvalidOperationException("架构表超过十万行，请整理实际数据范围。");object cells=bag.Own(sheet.Cells);
             for(int r=1;r<=last;r++)result.Add(new[]{r.ToString(),Read(cells,r,columns[0]),Read(cells,r,columns[1]),Read(cells,r,columns[2]),Read(cells,r,columns[3])});}return result;
        }
        internal int ReportLastRow(string name,int column)
        {
            using(var bag=new ComBag())
            {dynamic sheet=Sheet(name,bag),cells=bag.Own(sheet.Cells),rows=bag.Own(sheet.Rows),bottom=bag.Own(cells.Item(Convert.ToInt32(rows.Count),column)),last=bag.Own(bottom.End[-4162]);return Convert.ToInt32(last.Row);}
        }
        internal void ValidateReportArea(string name,MigrationArea area)
        {
            using(var bag=new ComBag()){dynamic sheet=Sheet(name,bag),range=bag.Own(sheet.Range[area.Address]);object merge=range.MergeCells,array=range.HasArray;
            if(Convert.ToBoolean(sheet.ProtectContents)||merge==null||merge==DBNull.Value||Convert.ToBoolean(merge)||array==null||array==DBNull.Value||Convert.ToBoolean(array))throw new InvalidOperationException("Lead写入位置受保护或含合并、数组公式："+area.Address);}
        }
        internal Dictionary<string, int> Headers(string name, int row)
        {
            using (var bag = new ComBag()) return HeadersOn(Sheet(name, bag), row);
        }
        internal bool HasFixedLeadTemplate()
        {
            string lead = Sheets.FirstOrDefault(name => string.Equals(name, "Lead", StringComparison.OrdinalIgnoreCase));
            if (lead == null) return false;
            var headers = Headers(lead, 1);
            return new[] { "时点", "期间", "序号", "公司简称", "公司全称", "文件名称" }.All(headers.ContainsKey);
        }
        internal List<CompanyStructureTask> StructureRows(string name, CompanyStructureColumns columns)
        {
            var result = new List<CompanyStructureTask>();
            var selected = new List<int> { columns.Sequence, columns.ShortName, columns.FullName, columns.FileName, columns.Level };
            if (columns.ParentName != 0) selected.Add(columns.ParentName);
            if (columns.FirstRow < 1 || selected.Any(c => c < 1 || c > 16384) || selected.Distinct().Count() != selected.Count) throw new InvalidOperationException("架构表的来源列须有效且互不重复。");
            using (var bag = new ComBag())
            {
                int last = selected.Max(column => ReportLastRow(name, column));
                if ((long)last - columns.FirstRow > 100000) throw new InvalidOperationException("架构表范围过大，请整理实际数据范围。");
                if (last >= columns.FirstRow)
                {
                    dynamic sheet = Sheet(name, bag);
                    int count = last - columns.FirstRow + 1;
                    var values = new object[selected.Count];
                    for (int c = 0; c < selected.Count; c++)
                    {
                        string letter = SummaryColumns.Letter(selected[c]);
                        dynamic range = bag.Own(sheet.Range[letter + columns.FirstRow + ":" + letter + last]);
                        values[c] = range.Value2;
                    }
                    for (int i = 0; i < count; i++)
                    {
                        try
                        {
                            string[] row = Array.ConvertAll(values, value => CompanyWorkbookRules.Text(SummaryArrays.Pick(value, i, count, 0, 1)));
                            if (string.IsNullOrWhiteSpace(row[1]) && string.IsNullOrWhiteSpace(row[2]) && string.IsNullOrWhiteSpace(row[3])) continue;
                            result.Add(new CompanyStructureTask { Row = columns.FirstRow + i, Sequence = row[0], ShortName = row[1], FullName = row[2], FileName = row[3], Level = row[4], ParentFullName = row.Length > 5 ? row[5] : "" });
                        }
                        catch (Exception error) { throw new InvalidOperationException("架构表第" + (columns.FirstRow + i) + "行：" + error.Message, error); }
                    }
                }
            }
            if (result.Count == 0) throw new InvalidOperationException("所选架构表范围没有公司任务。");
            return result;
        }
        internal List<CompanyWorkbookRecord> PreviewStructure(CompanyWorkbookRequest request, IList<CompanyWorkbookRecord> rows, bool namesOnly, bool allowEmptyShortName, Action<CompanyWorkbookRecord,string> blocked = null)
        {
            if (!Directory.Exists(request.Output)) throw new InvalidOperationException("请选择已存在的输出文件夹。");
            if (!namesOnly)
            {
                ValidateStructureTarget(request);
            }
            var duplicates = new HashSet<string>(rows.GroupBy(r=>r.Name,StringComparer.OrdinalIgnoreCase).Where(g=>g.Count()>1).Select(g=>g.Key),StringComparer.OrdinalIgnoreCase);
            var valid = new List<CompanyWorkbookRecord>();
            foreach (var row in rows)
            {
                try
                {
                    string file = CompanyWorkbookRules.FileName(row.Name);
                    if (!string.Equals(Path.GetExtension(file),Path.GetExtension(Snapshot),StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("过程表文件名后缀须与模板一致，不会自动修改架构表中的文件名。");
                    if (duplicates.Contains(file)) throw new InvalidOperationException("过程表文件名称重复："+file);
                    if (string.IsNullOrWhiteSpace(row.FullName)) throw new InvalidOperationException("公司全称为空。");
                    if (request.UpdateStructureFields && string.IsNullOrWhiteSpace(row.Sequence)) throw new InvalidOperationException("序号为空。");
                    if (!allowEmptyShortName && string.IsNullOrWhiteSpace(row.Code)) throw new InvalidOperationException("简称为空，请补齐架构表后重新读取。");
                    row.OutputPath = Path.Combine(Path.GetFullPath(request.Output),file);
                    if(row.OutputPath.Length>=240)throw new InvalidOperationException("输出路径过长。");
                    if(File.Exists(row.OutputPath)||Directory.Exists(row.OutputPath))throw new InvalidOperationException("同名输出已存在，不会覆盖："+row.OutputPath);
                    valid.Add(row);
                }
                catch(Exception error){if(blocked!=null)blocked(row,error.Message);else throw new InvalidOperationException("架构表第"+row.Row+"行："+error.Message,error);}
            }
            if(rows.Count==0)throw new InvalidOperationException("请勾选需要生成的公司。");
            if(valid.Count==0)throw new InvalidOperationException("没有通过预检的架构任务；请查看任务状态和运行日志，修正后重新读取。");
            return valid;
        }
        internal void ValidateStructureTarget(CompanyWorkbookRequest request)
        {
            if (!request.UpdateLead || request.TargetHeaderRow < 1 || request.TargetRow <= request.TargetHeaderRow || string.IsNullOrWhiteSpace(request.TargetSheet) || string.IsNullOrWhiteSpace(request.TargetCodeField) || string.IsNullOrWhiteSpace(request.TargetNameField)) throw new InvalidOperationException("请选择模板中简称、全称的目标字段、表头行及写入行。");
            using(var bag=new ComBag())CheckTarget(Sheet(request.TargetSheet,bag),request);
        }
        internal CompanyWorkbookSelection Pick(string kind, CompanyWorkbookRequest request, Func<object, object> picker = null, Action<string> preparation = null)
        {
            bool target = kind == "targetHeader" || kind == "targetCode" || kind == "targetName" || kind == "leadRow";
            bool sheetPicker = kind == "sourceHeader" || kind == "targetHeader";
            bool fieldPicker = kind == "naming" || kind == "code" || kind == "full" || kind == "targetCode" || kind == "targetName";
            string expected = target ? request.TargetSheet : request.SourceSheet;
            int header = target ? request.TargetHeaderRow : request.HeaderRow;
            if (!sheetPicker && !fieldPicker && !Sheets.Contains(expected)) throw new InvalidOperationException("请先选择来源或目标工作表及表头行。");
            string path = Path.Combine(folder, ".company-select-" + Guid.NewGuid().ToString("N") + Path.GetExtension(Snapshot));
            object selectionBook = null;
            using (var refs = new ComBag())
            using (var quiet = new CompanyWorkbookQuiet(app))
            {
                try
                {
                    if (preparation != null) preparation("正在复制选区副本");
                    File.Copy(Snapshot, path, false);
                    dynamic books = refs.Own(((dynamic)app).Workbooks);
                    if (preparation != null) preparation("正在通过宿主打开只读副本，大模板可能需要数秒");
                    selectionBook = refs.Own(books.Open(path, 0, true));
                    if (selectionBook == null) throw new InvalidOperationException("无法打开模板选区副本。");
                    if (picker == null)
                    {
                        dynamic windows = refs.Own(((dynamic)selectionBook).Windows);
                        dynamic window = refs.Own(windows.Item(1)); window.Visible = true;
                        ((dynamic)selectionBook).Activate();
                        if (Sheets.Contains(expected))
                        {
                            dynamic sheets = refs.Own(((dynamic)selectionBook).Worksheets);
                            dynamic initialSheet = refs.Own(sheets.Item(expected)); initialSheet.Activate();
                        }
                        ((dynamic)app).ScreenUpdating = true;
                    }
                    if (preparation != null) preparation(null);
                    object chosen = picker != null ? picker(selectionBook) : DataMigrationHost.PickNativeRange(app,
                        sheetPicker ? "请切换到所需工作表，选择一个表头单元格。此副本只用于取坐标，取消保留原设置。" : kind == "data" ? "请选择连续公司数据行，不含表头；所选列不限制实际读取字段。" : kind == "leadRow" ? "请选择目标表中待更新数据行的一个单元格。" : "请选择所需字段的实际表头单元格；将替换旧工作表、表头行及字段。",
                        "单体模板生成 · 临时只读副本选区", Type.Missing);
                    if (chosen == null || chosen is bool) return null;
                    chosen = refs.Own(chosen);
                    dynamic chosenSheet = refs.Own(((dynamic)chosen).Parent);
                    string name = Convert.ToString(chosenSheet.Name);
                    if (!Sheets.Contains(name)) throw new InvalidOperationException("请选择模板中的工作表。");
                    object expectedSheet;
                    if (sheetPicker || fieldPicker) expectedSheet = chosenSheet;
                    else
                    {
                        dynamic sheets = refs.Own(((dynamic)selectionBook).Worksheets);
                        expectedSheet = refs.Own(sheets.Item(expected));
                    }
                    var area = DataMigrationHost.ReadCoordinates(chosen, selectionBook, expectedSheet);
                    CompanyWorkbookSelectionRules.Validate(kind, area.Row, area.Column, area.Rows, area.Columns, ((dynamic)chosen).MergeCells, header);
                    var result = new CompanyWorkbookSelection { Sheet = name, Row = area.Row, Column = area.Column, LastRow = area.Row + area.Rows - 1 };
                    if (sheetPicker) Headers(name, area.Row);
                    else if (kind != "data" && kind != "leadRow")
                    {
                        foreach (var field in Headers(name, area.Row)) if (field.Value == area.Column) result.Field = field.Key;
                        if (result.Field == null) throw new InvalidOperationException("所选表头为空或不是可用字段，请重新选择。");
                    }
                    return result;
                }
                finally
                {
                    try { if (selectionBook != null) { quiet.ExcludeClosingBook(selectionBook); ((dynamic)selectionBook).Close(false); } }
                    finally { if (File.Exists(path)) File.Delete(path); }
                }
            }
        }
        internal static Dictionary<string, int> HeadersOn(object sheet, int row)
        {
            using (var bag = new ComBag())
            {
                dynamic s = sheet;
                dynamic allRows = bag.Own(s.Rows);
                if (row < 1 || row > Convert.ToInt32(allRows.Count)) throw new InvalidOperationException("表头行超出工作表范围。");
                dynamic used = bag.Own(s.UsedRange);
                dynamic columns = bag.Own(used.Columns);
                int last = Convert.ToInt32(used.Column) + Convert.ToInt32(columns.Count) - 1;
                dynamic range = bag.Own(s.Range["A" + row + ":" + SummaryColumns.Letter(last) + row]);
                object values = range.Value2;
                var result = new Dictionary<string, int>(StringComparer.Ordinal);
                for (int c = 1; c <= last; c++)
                    {
                        string raw = CompanyWorkbookRules.Text(SummaryArrays.Pick(values, 0, 1, c - 1, last)), value = raw.Trim();
                        if (value.Length == 0) continue;
                        if (result.ContainsKey(value)) throw new InvalidOperationException("工作表「" + Convert.ToString(s.Name) + "」第 " + row + " 行表头重复：" + value);
                        result.Add(value, c);
                    }
                if (result.Count == 0) throw new InvalidOperationException("所选表头行没有字段。");
                return result;
            }
        }
        private static string Read(object cells, int row, int column)
        {
            using (var bag = new ComBag())
                return CompanyWorkbookRules.Text(((dynamic)bag.Own(((dynamic)cells).Item(row, column))).Value2);
        }
        internal List<CompanyWorkbookRecord> Preview(CompanyWorkbookRequest request, Action<string> log, CompanyWorkbookHost sourceHost = null)
        {
            request.Validate();
            var source = sourceHost ?? this;
            var headers = source.Headers(request.SourceSheet, request.HeaderRow);
            int name = CompanyWorkbookRules.Column(headers, request.NameField);
            int code = request.UpdateLead ? CompanyWorkbookRules.Column(headers, request.CodeField) : 0;
            int full = request.UpdateLead ? CompanyWorkbookRules.Column(headers, request.FullNameField) : 0;
            int sequence = request.UpdateStructureFields ? CompanyWorkbookRules.Column(headers, "序号") : 0;
            if (request.UpdateLead)
            {
                using (var bag = new ComBag()) CheckTarget(Sheet(request.TargetSheet, bag), request);
            }
            var result = new List<CompanyWorkbookRecord>();
            using (var bag = new ComBag())
            {
                dynamic sheet = source.Sheet(request.SourceSheet, bag);
                dynamic allRows = bag.Own(sheet.Rows);
                if (request.LastRow > Convert.ToInt32(allRows.Count)) throw new InvalidOperationException("来源结束行超出工作表范围。");
                if (request.LastRow - request.FirstRow > 100000) throw new InvalidOperationException("单批最多读取 100001 行，请缩小范围。");
                object cells = bag.Own(sheet.Cells);
                for (int row = request.FirstRow; row <= request.LastRow; row++)
                {
                    if (log != null && (row == request.FirstRow || (row - request.FirstRow) % 100 == 0))
                        log("正在读取来源数据：第 " + row + " 行 / " + request.LastRow + " 行。");
                    try
                    {
                        string n = Read(cells, row, name);
                        string c = code == 0 ? "" : Read(cells, row, code), f = full == 0 ? "" : Read(cells, row, full);
                        if (string.IsNullOrWhiteSpace(n) && string.IsNullOrWhiteSpace(c) && string.IsNullOrWhiteSpace(f))
                        { log("跳过来源第 " + row + " 行：所选字段全空。"); continue; }
                        if (request.UpdateLead && (string.IsNullOrWhiteSpace(c) || string.IsNullOrWhiteSpace(f)))
                            throw new InvalidOperationException("来源编码或全称为空。");
                        if (c != c.Trim() || f != f.Trim()) log("提示：第 " + row + " 行编码/全称含前后空格，写入时保留原值。");
                        string number = sequence == 0 ? "" : Read(cells, row, sequence);
                        if (sequence != 0 && string.IsNullOrWhiteSpace(number)) throw new InvalidOperationException("来源序号为空。");
                        result.Add(new CompanyWorkbookRecord { Row = row, Name = n, Code = c, FullName = f, Sequence = number });
                    }
                    catch (Exception error) { throw new InvalidOperationException("来源表「" + request.SourceSheet + "」第 " + row + " 行：" + error.Message, error); }
                }
            }
            CompanyWorkbookRules.ValidateRecords(result, request.Output, Path.GetExtension(Snapshot), request.RemoveTailCharacters);
            // Check write access without touching existing outputs.
            string probe = Path.Combine(request.Output, ".company-write-" + Guid.NewGuid().ToString("N"));
            using (var file = new FileStream(probe, FileMode.CreateNew, FileAccess.Write)) { }
            File.Delete(probe);
            return result;
        }
        private static int[] LeadColumns(IDictionary<string, int> headers, CompanyWorkbookRequest request)
        {
            var fields = new List<string> { request.TargetCodeField, request.TargetNameField };
            if (request.UpdateStructureFields)
            {
                fields.Add("序号");
                fields.Add(headers.ContainsKey("文件名称") ? "文件名称" : "过程表文件名称");
            }
            int[] columns = fields.Select(field => CompanyWorkbookRules.Column(headers, field)).ToArray();
            if (columns.Distinct().Count() != columns.Length) throw new InvalidOperationException("Lead 目标字段不能指向同一列。");
            return columns;
        }
        private static string[] LeadValues(CompanyWorkbookRequest request, CompanyWorkbookRecord record)
        {
            if (request.UpdateStructureFields)
                return new[] { record.Code, record.FullName, record.Sequence, Path.GetFileName(record.OutputPath) };
            return new[] { record.Code, record.FullName };
        }
        private static void CheckTarget(object sheet, CompanyWorkbookRequest request)
        {
            var headers = HeadersOn(sheet, request.TargetHeaderRow);
            int[] columns = LeadColumns(headers, request);
            using (var bag = new ComBag())
            {
                dynamic s = sheet;
                dynamic rows = bag.Own(s.Rows);
                if (request.TargetRow > Convert.ToInt32(rows.Count)) throw new InvalidOperationException("Lead 写入行超出工作表范围。");
                if (Convert.ToBoolean(s.ProtectContents)) throw new InvalidOperationException("目标工作表受保护，请先在模板中解除保护。");
                dynamic cells = bag.Own(s.Cells);
                foreach (int column in columns)
                {
                    dynamic cell = bag.Own(cells.Item(request.TargetRow, column));
                    if (Convert.ToBoolean(cell.MergeCells) || Convert.ToBoolean(cell.HasArray))
                        throw new InvalidOperationException("目标第 " + request.TargetRow + " 行包含合并单元格或数组公式，请选择独立数据单元格。");
                }
            }
        }
        // The update delegate is separate from the copy/publish transaction for future rules.
        internal static void UpdateLead(object outputBook, CompanyWorkbookRequest request, CompanyWorkbookRecord record)
        {
            using (var bag = new ComBag())
            {
                dynamic sheets = bag.Own(((dynamic)outputBook).Worksheets);
                dynamic sheet = bag.Own(sheets.Item(request.TargetSheet));
                CheckTarget(sheet, request);
                var headers = HeadersOn(sheet, request.TargetHeaderRow);
                dynamic cells = bag.Own(sheet.Cells);
                int[] columns = LeadColumns(headers, request);
                string[] values = LeadValues(request, record);
                for (int i = 0; i < columns.Length; i++)
                    WriteText(bag.Own(cells.Item(request.TargetRow, columns[i])), values[i]);
            }
        }
        internal static void WriteText(object cell, string value)
        {
            dynamic c = cell;
            object format = c.NumberFormat;
            try { c.NumberFormat = "@"; c.Value2 = value; }
            finally { c.NumberFormat = format; }
            if (Convert.ToBoolean(c.HasFormula) || CompanyWorkbookRules.Text(c.Value2) != value)
                throw new InvalidOperationException("目标字段写入后核验不一致。");
        }
        internal void Generate(CompanyWorkbookRequest request, CompanyWorkbookRecord record, Action<object, CompanyWorkbookRequest, CompanyWorkbookRecord> update, Action<string> progress = null, Action<object,CompanyWorkbookRequest,CompanyWorkbookRecord> verifyOutput = null)
        {
            string stage = Path.Combine(request.Output, ".company-" + Guid.NewGuid().ToString("N") + Path.GetExtension(Snapshot));
            object outputBook = null;
            bool closed = false;
            using (var bag = new ComBag())
            {
                try
                {
                    if (progress != null) progress("复制模板：" + Path.GetFileName(record.OutputPath));
                    File.Copy(Snapshot, stage, false);
                    File.SetAttributes(stage, FileAttributes.Normal);
                    if (request.UpdateLead)
                    {
                        using (var quiet = new CompanyWorkbookQuiet(app))
                        {
                            dynamic books = bag.Own(((dynamic)app).Workbooks);
                            if (progress != null) progress("打开副本并更新 Lead：" + Path.GetFileName(record.OutputPath));
                            outputBook = bag.Own(books.Open(stage, 0, false));
                            if (outputBook == null || Convert.ToBoolean(((dynamic)outputBook).ReadOnly)) throw new InvalidOperationException("输出副本无法以可写方式打开。");
                            update(outputBook, request, record);
                            if (progress != null) progress("保存工作簿：" + Path.GetFileName(record.OutputPath));
                            MigrationWindowScope.SetOwnedVisible(outputBook,true);
                            ((dynamic)outputBook).Save();
                            ((dynamic)outputBook).Close(false); closed = true;
                            if (progress != null) progress("重新打开并核验字段与工作表：" + Path.GetFileName(record.OutputPath));
                            outputBook = bag.Own(books.Open(stage, 0, true)); closed = false;
                            using (var verify = new ComBag())
                            {
                                dynamic sheets = verify.Own(((dynamic)outputBook).Worksheets);
                                if (Convert.ToInt32(sheets.Count) != Sheets.Count) throw new InvalidOperationException("保存后工作表数量发生变化。");
                                for (int i = 1; i <= Sheets.Count; i++)
                                    if (Convert.ToString(((dynamic)verify.Own(sheets.Item(i))).Name) != Sheets[i - 1])
                                        throw new InvalidOperationException("保存后工作表名称或顺序发生变化。");
                                if(verifyOutput!=null)verifyOutput(outputBook,request,record);
                                else {
                                dynamic sheet = verify.Own(sheets.Item(request.TargetSheet));
                                var headers = HeadersOn(sheet, request.TargetHeaderRow);
                                object cells = verify.Own(sheet.Cells);
                                int[] columns = LeadColumns(headers, request);
                                string[] values = LeadValues(request, record);
                                for (int i = 0; i < columns.Length; i++)
                                    if (Read(cells, request.TargetRow, columns[i]) != values[i])
                                        throw new InvalidOperationException("保存后重开核验 Lead 字段失败，列：" + SummaryColumns.Letter(columns[i]));
                                }
                            }
                            ((dynamic)outputBook).Close(false); closed = true;
                        }
                    }
                    if (progress != null) progress("发布文件：" + Path.GetFileName(record.OutputPath));
                    File.Move(stage, record.OutputPath); // Atomic no-overwrite publication.
                }
                finally
                {
                    if (outputBook != null && !closed)
                    {
                        using (var quiet = new CompanyWorkbookQuiet(app))
                        { quiet.ExcludeClosingBook(outputBook); ((dynamic)outputBook).Close(false); }
                    }
                    if (File.Exists(stage)) File.Delete(stage);
                }
            }
        }
        public void Dispose()
        {
            try
            {
                if (book != null) using (var quiet = new CompanyWorkbookQuiet(app))
                { quiet.ExcludeClosingBook(book); ((dynamic)book).Close(false); book = null; }
            }
            finally
            {
                held.Dispose();
                if (book == null && Directory.Exists(folder)) Directory.Delete(folder, true);
            }
        }
    }
    internal sealed class CompanyWorkbookQuiet : IDisposable
    {
        private readonly dynamic app;
        private readonly List<Action> restore = new List<Action>();
        private readonly ComBag held = new ComBag();
        private object activeBook, activeSheet;
        internal void ExcludeClosingBook(object closingBook)
        {
            // A session-owned active book may be the only open workbook.
            // It must not be activated after we have just closed it.
            if (ReferenceEquals(activeBook, closingBook)) activeBook = activeSheet = null;
        }
        internal CompanyWorkbookQuiet(object application)
        {
            app = application;
            // Capture all required settings before changing any setting.
            bool alerts = Convert.ToBoolean(app.DisplayAlerts), events = Convert.ToBoolean(app.EnableEvents), screen = Convert.ToBoolean(app.ScreenUpdating), ask = Convert.ToBoolean(app.AskToUpdateLinks);
            object security = app.AutomationSecurity;
            try
            {
                activeBook = held.Own(app.ActiveWorkbook);
                activeSheet = held.Own(app.ActiveSheet);
                restore.Add(delegate { app.DisplayAlerts = alerts; }); app.DisplayAlerts = false;
                restore.Add(delegate { app.EnableEvents = events; }); app.EnableEvents = false;
                restore.Add(delegate { app.ScreenUpdating = screen; }); app.ScreenUpdating = false;
                restore.Add(delegate { app.AskToUpdateLinks = ask; }); app.AskToUpdateLinks = false;
                restore.Add(delegate { app.AutomationSecurity = (dynamic)security; }); app.AutomationSecurity = 3;
            }
            catch { Dispose(); throw; }
        }
        public void Dispose()
        {
            var failures = new List<string>();
            // Restore the user's context while our event suppression is still active.
            try { if (activeBook != null) ((dynamic)activeBook).Activate(); if (activeSheet != null) ((dynamic)activeSheet).Activate(); }
            catch (Exception error) { failures.Add("活动窗口：" + error.Message); }
            for (int i = restore.Count - 1; i >= 0; i--) try { restore[i](); } catch (Exception error) { failures.Add(error.Message); }
            restore.Clear();
            held.Dispose(); activeBook = activeSheet = null;
            if (failures.Count > 0) throw new CompanyWorkbookStateException("恢复宿主状态失败：" + string.Join("；", failures.ToArray()));
        }
    }
}
