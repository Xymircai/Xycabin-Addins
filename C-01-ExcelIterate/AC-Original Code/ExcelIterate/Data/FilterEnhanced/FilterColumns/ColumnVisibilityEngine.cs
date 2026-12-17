using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;

namespace Excel_Iterate
{
    internal sealed class ColumnChoice
    {
        internal int Number;
        internal string Letter, Header, Display;
        internal bool Matches(string keyword, bool contains)
        {
            string text = (Display ?? Header ?? "").Trim();
            string term = (keyword ?? "").Trim();
            return term.Length == 0 || (contains ? text.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0
                : string.Equals(text, term, StringComparison.OrdinalIgnoreCase));
        }
        internal bool OriginalHidden, Visible;
    }
    // Only columns and one header row are retained. Never expand an entire
    // column selection into a rectangular array of cell values.
    internal sealed class ColumnScope
    {
        internal readonly int First, Count, Row;
        internal string Columns { get { return CellAddress.ColumnLetters(First) + ":" + CellAddress.ColumnLetters(First + Count - 1); } }
        internal ColumnScope(int first, int count, int row)
        {
            if (first < 1 || count < 1 || count > 16384 || first > 16385 - count || row < 1 || row > 1048576)
                throw new ArgumentException("列范围应在 A 到 XFD 之间，表头行应在 1 到 1048576 之间。");
            First = first; Count = count; Row = row;
        }
        internal static ColumnScope Parse(string address, int row)
        {
            var parts = (address ?? "").Trim().Split(':');
            if (parts.Length != 2) throw new FormatException("请输入连续列范围，例如 A:P 或 A3:P3。");
            string left = parts[0].Trim(), right = parts[1].Trim();
            const string letters = @"^\$?[A-Za-z]{1,3}$";
            if (System.Text.RegularExpressions.Regex.IsMatch(left, letters) && System.Text.RegularExpressions.Regex.IsMatch(right, letters))
            {
                int start = CellAddress.ColumnNumber(left);
                return new ColumnScope(start, CellAddress.ColumnNumber(right) - start + 1, row);
            }
            int[] a = CellAddress.Coordinates(left), b = CellAddress.Coordinates(right);
            if (a[0] > b[0]) throw new FormatException("请按从左上到右下的顺序填写范围。");
            return new ColumnScope(a[1], b[1] - a[1] + 1, a[0]);
        }
    }

    internal interface IColumnVisibilityHost : IDisposable
    {
        IList<ColumnChoice> Collect();
        void Recheck();
        bool ReadHidden(int column);
        void WriteHidden(int column, bool hidden);
        bool EnableEvents { get; set; }
        bool ScreenUpdating { get; set; }
    }
    internal interface IBatchColumnVisibilityHost : IColumnVisibilityHost
    {
        void WriteHiddenBatch(IList<ColumnChoice> changes, List<ColumnChoice> attempted);
    }
    internal static class ColumnVisibilityEngine
    {
        internal static FormulaCommandResult Apply(IColumnVisibilityHost host, IList<ColumnChoice> choices, string recoveryDirectory, bool recordUndo = false)
        {
            FormulaCommandResult result = new FormulaCommandResult();
            List<ColumnChoice> attempted = new List<ColumnChoice>();
            bool captured = false, events = false, screen = false;
            WorksheetEditBatch undo = null;
            try
            {
                IList<ColumnChoice> original = host.Collect();
                if (choices.Count != original.Count) throw new InvalidOperationException("列清单已变化，请重新打开窗口。");
                bool anyVisible = false;
                List<ColumnChoice> changes = new List<ColumnChoice>();
                for (int i = 0; i < choices.Count; i++)
                {
                    if (choices[i].Number != original[i].Number || choices[i].OriginalHidden != original[i].OriginalHidden)
                        throw new InvalidOperationException("列身份或快照不一致，请重新打开窗口。");
                    anyVisible |= choices[i].Visible;
                    if (!choices[i].Visible != choices[i].OriginalHidden) changes.Add(choices[i]);
                }
                if (!anyVisible) throw new InvalidOperationException("请至少保留一列勾选。");
                var com = host as ComColumnVisibilityHost;
                events = host.EnableEvents; screen = host.ScreenUpdating; captured = true;
                host.EnableEvents = false; host.ScreenUpdating = false;
                if (host.EnableEvents || host.ScreenUpdating) throw new InvalidOperationException("无法关闭事件或屏幕刷新，未修改列。");
                host.Recheck(); // Single bulk recheck after suppressing events/redraw covers headers, visibility, bounds and protection.
                if (recordUndo && com != null && changes.Count > 0) undo = com.CaptureUndo(changes);
                if (changes.Count > 0)
                {
                    var batchHost = host as IBatchColumnVisibilityHost;
                    if (batchHost != null)
                    {
                        batchHost.WriteHiddenBatch(changes, attempted);
                    }
                    else
                    {
                        foreach (ColumnChoice choice in changes)
                        {
                            bool target = !choice.Visible;
                            if (host.ReadHidden(choice.Number) != choice.OriginalHidden) throw new InvalidOperationException(choice.Letter + " 列状态已变化。");
                            attempted.Add(choice);
                            host.WriteHidden(choice.Number, target);
                            if (host.ReadHidden(choice.Number) != target) throw new InvalidOperationException(choice.Letter + " 列写入核对失败。");
                        }
                    }
                }
                result.Changed = attempted.Count;
                result.Undo = undo; undo = null;
                result.Details = result.Changed == 0 ? "列显示状态无需修改。" : "已修改 " + result.Changed + " 列的显示状态。";
            }
            catch (Exception ex)
            {
                result.Failed = true; result.Changed = 0;
                result.Details = "按列筛选未完成：" + ex.Message;
                List<string> failures = new List<string>();
                for (int i = attempted.Count - 1; i >= 0; i--)
                {
                    ColumnChoice column = attempted[i]; string writeError = null;
                    try { host.WriteHidden(column.Number, column.OriginalHidden); } catch (Exception error) { writeError = error.Message; }
                    try { if (host.ReadHidden(column.Number) != column.OriginalHidden) throw new InvalidOperationException("原状态核对失败"); }
                    catch (Exception error) { failures.Add(column.Letter + " 列；原隐藏状态：" + column.OriginalHidden + "；" + writeError + "；" + error.Message); }
                }
                if (failures.Count == 0) result.Details += attempted.Count == 0 ? "\r\n本批未修改任何列。" : "\r\n本批已尝试修改的列均已还原并核对。";
                else
                {
                    result.RollbackIncomplete = true;
                    result.Details += "\r\n\r\n以下列未能确认还原：\r\n" + string.Join("\r\n", failures);
                    try
                    {
                        Directory.CreateDirectory(recoveryDirectory);
                        result.RecoveryLog = Path.Combine(recoveryDirectory, "ColumnRecovery-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" + Guid.NewGuid().ToString("N") + ".txt");
                        File.WriteAllText(result.RecoveryLog, result.Details, System.Text.Encoding.UTF8);
                        result.Details += "\r\n恢复日志：" + result.RecoveryLog;
                    }
                    catch (Exception error) { result.Details += "\r\n日志保存失败：" + error.Message + "。请复制本窗口详情。"; }
                }
            }
            finally
            {
                if (undo != null) undo.Dispose();
                if (captured)
                {
                    try { host.ScreenUpdating = screen; if (host.ScreenUpdating != screen) throw new Exception("恢复核对失败"); }
                    catch (Exception ex) { result.Failed = true; result.Details += "\r\n屏幕刷新恢复失败：" + ex.Message; }
                    try { host.EnableEvents = events; if (host.EnableEvents != events) throw new Exception("恢复核对失败"); }
                    catch (Exception ex) { result.Failed = true; result.Details += "\r\n事件恢复失败：" + ex.Message; }
                }
            }
            return result;
        }
    }

    // Bound to the opening selection; all calls run on the host's UI thread.
    internal sealed class ComColumnVisibilityHost : IBatchColumnVisibilityHost
    {
        private readonly object app;
        private object sheet;
        private WorksheetIdentity identity;
        private int row, firstColumn, count, anchorRow, anchorColumn;
        private string tableSignature;
        internal string RangeDescription { get; private set; }
        private IList<ColumnChoice> collected;
        private readonly List<string> signatures = new List<string>();
        private readonly List<string> cachedFormulas = new List<string>();
        private bool disposed, explicitScope;
        private List<ColumnChoice> reading;
        private const int BulkChunkSize = 256;
        internal int ReadCount { get { return reading == null ? 0 : reading.Count; } }
        internal bool HasSnapshot { get { return collected != null; } }
        internal ComColumnVisibilityHost(object application) { app = application; }
        private static void Release(object value) { if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value); }
        public bool EnableEvents { get { return ComFormulaHost.Boolean(((dynamic)app).EnableEvents, "EnableEvents"); } set { ((dynamic)app).EnableEvents = value; } }
        public bool ScreenUpdating { get { return ComFormulaHost.Boolean(((dynamic)app).ScreenUpdating, "ScreenUpdating"); } set { ((dynamic)app).ScreenUpdating = value; } }
        private void CheckSheetGroup()
        {
            object window = ((dynamic)app).ActiveWindow, sheets = null;
            try { if (window == null) throw new InvalidOperationException("请先打开工作簿。"); sheets = ((dynamic)window).SelectedSheets; if (Convert.ToInt32(((dynamic)sheets).Count) != 1) throw new InvalidOperationException("请先取消工作表组合选择。"); }
            finally { Release(sheets); Release(window); }
        }
        private void CheckProtection()
        { CheckProtection(sheet); }
        private static void CheckProtection(object sheet)
        {
            if (!ComFormulaHost.Boolean(((dynamic)sheet).ProtectContents, "ProtectContents")) return;
            object protection = ((dynamic)sheet).Protection;
            try { if (!ComFormulaHost.Boolean(((dynamic)protection).AllowFormattingColumns, "AllowFormattingColumns")) throw new InvalidOperationException("工作表保护不允许设置列格式，请先取消保护。"); }
            finally { Release(protection); }
        }
        private static bool Missing(Exception ex)
        {
            COMException com = ex as COMException;
            return ex is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException || (com != null && (com.ErrorCode == unchecked((int)0x80020003) || com.ErrorCode == unchecked((int)0x80020006)));
        }
        private static int Size(object range, bool columns)
        {
            object items = columns ? ((dynamic)range).Columns : ((dynamic)range).Rows;
            try { return Convert.ToInt32(((dynamic)items).Count); } finally { Release(items); }
        }
        private bool Contains(object range)
        {
            int r = Convert.ToInt32(((dynamic)range).Row), c = Convert.ToInt32(((dynamic)range).Column);
            return anchorRow >= r && anchorRow < r + Size(range, false) && anchorColumn >= c && anchorColumn < c + Size(range, true);
        }
        private string Resolve(out int headerRow, out int start, out int width)
        {
            using (ComBag bag = new ComBag())
            {
                object range = null, headers = null, tables = null; string kind = "连续区域", name = "";
                try { tables = bag.Own(((dynamic)sheet).ListObjects); } catch (Exception ex) { if (!Missing(ex)) throw; }
                if (tables != null)
                    for (int i = 1; i <= Convert.ToInt32(((dynamic)tables).Count); i++)
                    {
                        object table = bag.Own(((dynamic)tables).Item(i)), candidate = bag.Own(((dynamic)table).Range);
                        if (!Contains(candidate)) continue;
                        range = candidate; headers = bag.Own(((dynamic)table).HeaderRowRange);
                        if (headers == null) throw new InvalidOperationException("该正式表格没有可读取的表头行。");
                        kind = "正式表格"; name = Convert.ToString(((dynamic)table).Name); break;
                    }
                if (range == null)
                {
                    object filter = null;
                    try { filter = bag.Own(((dynamic)sheet).AutoFilter); } catch (Exception ex) { if (!Missing(ex)) throw; }
                    if (filter != null)
                    {
                        object candidate = bag.Own(((dynamic)filter).Range);
                        if (candidate != null && Contains(candidate)) { range = candidate; kind = "自动筛选"; }
                    }
                }
                if (range == null)
                {
                    object cell = bag.Own(((dynamic)sheet).Range[CellAddress.Name(anchorRow, anchorColumn)]);
                    range = bag.Own(((dynamic)cell).CurrentRegion);
                }
                int r = Convert.ToInt32(((dynamic)range).Row), height = Size(range, false);
                start = Convert.ToInt32(((dynamic)range).Column); width = Size(range, true);
                headerRow = headers == null ? r : Convert.ToInt32(((dynamic)headers).Row);
                if (start < 1 || width < 1 || start + width - 1 > 16384 || height < 1 || !Contains(range)) throw new InvalidOperationException("无法识别有效表格，请重新选择表格中的单元格。");
                if (kind == "连续区域" && height == 1 && width == 1 && ((dynamic)range).Value2 == null) throw new InvalidOperationException("所选单元格不在有效数据区域内，请重新选择。");
                string address = CellAddress.Name(r, start) + ":" + CellAddress.Name(r + height - 1, start + width - 1);
                RangeDescription = kind + "：" + address;
                return kind + "|" + name + "|" + address + "|" + headerRow;
            }
        }
        private void Bind()
        {
            if (disposed) throw new ObjectDisposedException("ComColumnVisibilityHost");
            CheckSheetGroup();
            object active = ((dynamic)app).ActiveSheet;
            try
            {
                if (active == null) throw new InvalidOperationException("请先选中工作表。");
                if (identity == null)
                {
                    identity = WorksheetIdentity.Capture(active);
                    sheet = active; active = null;
                }
                else if (!identity.Matches(active)) throw new InvalidOperationException("请返回打开筛选时的工作表。");
            }
            finally { Release(active); }
            CheckProtection();
        }
        private ColumnScope FromRange(object range, bool opening)
        {
            if (range == null) throw new InvalidOperationException("请先选择工作表中的单元格。");
            using (var bag = new ComBag())
            {
                object selected = bag.Own(((dynamic)range).Worksheet);
                if (!identity.Matches(selected)) throw new InvalidOperationException("仅可选取当前工作表中的列。");
                object areas = bag.Own(((dynamic)range).Areas);
                if (Convert.ToInt32(((dynamic)areas).Count) != 1) throw new InvalidOperationException("请选择一个连续区域。");
                int width = Size(range, true), height = Size(range, false);
                int start = Convert.ToInt32(((dynamic)range).Column), top = Convert.ToInt32(((dynamic)range).Row);
                if (opening && width == 1 && height == 1) return null;
                int maxColumns=16384, maxRows=1048576;
                // Legacy workbooks may expose the smaller .xls grid. Limit
                // the extra COM calls to possible whole-row/column selections.
                if (width == 256 || height == 65536)
                {
                    try { maxColumns=Size(sheet,true); maxRows=Size(sheet,false); }
                    catch (Exception error) { if (!Missing(error)) throw; }
                }
                if (opening && width == maxColumns) return null;
                if (height == maxRows)
                {
                    int ignored, length;
                    try { Resolve(out top, out ignored, out length); }
                    catch (InvalidOperationException) { top = 1; }
                }
                return new ColumnScope(start, width, top);
            }
        }
        internal ColumnScope Pick(string address)
        {
            Bind();
            object picked = null;
            try
            {
                picked = ((dynamic)app).InputBox("请选择连续列或表头区域。多行区域以首行为表头。", "按列筛选 · 选择区域",
                    address, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8);
                if (picked == null || picked is bool) return null;
                Bind();
                return FromRange(picked, false);
            }
            finally { Release(picked); }
        }
        internal ColumnScope StartRead(ColumnScope scope, bool preferSelection)
        {
            reading = null; collected = null; signatures.Clear(); cachedFormulas.Clear();
            Bind();
            if (scope == null)
            {
                using (var bag = new ComBag())
                {
                    try
                    {
                        object cell = bag.Own(((dynamic)app).ActiveCell);
                        if (cell == null || !identity.Matches(bag.Own(((dynamic)cell).Worksheet)))
                            throw new InvalidOperationException("请先选中当前工作表中的单元格。");
                        anchorRow = Convert.ToInt32(((dynamic)cell).Row); anchorColumn = Convert.ToInt32(((dynamic)cell).Column);
                        if (preferSelection) scope = FromRange(bag.Own(((dynamic)app).Selection), true);
                    }
                    catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException ex)
                    { throw new InvalidOperationException("请选择单元格，或手动输入列范围。", ex); }
                }
            }
            explicitScope = scope != null;
            if (explicitScope)
            {
                row = scope.Row; firstColumn = scope.First; count = scope.Count;
                RangeDescription = scope.Columns + " · 第 " + row + " 行";
            }
            else
            {
                tableSignature = Resolve(out row, out firstColumn, out count);
                scope = new ColumnScope(firstColumn, count, row);
            }
            reading = new List<ColumnChoice>(count);
            return scope;
        }
        // Read header values/formulas/merge state and column hidden flags in bulk chunks to avoid O(N) COM round-trips.
        internal IList<ColumnChoice> ReadSlice(int milliseconds)
        {
            if (reading == null) throw new InvalidOperationException("请重新读取表头。");
            var clock = System.Diagnostics.Stopwatch.StartNew();
            while (reading.Count < count)
            {
                int offset = reading.Count;
                int chunk = milliseconds <= 0 ? 1 : Math.Min(BulkChunkSize, count - offset);
                int startCol = firstColumn + offset;
                string[] headers, sigs, displays, formulas;
                ReadHeadersChunk(startCol, chunk, out headers, out sigs, out displays, out formulas);
                bool[] hidden = new bool[chunk];
                ReadHiddenRange(startCol, chunk, hidden, 0);
                for (int i = 0; i < chunk; i++)
                {
                    int c = startCol + i;
                    signatures.Add(sigs[i]);
                    cachedFormulas.Add(formulas[i]);
                    reading.Add(new ColumnChoice
                    {
                        Number = c, Letter = CellAddress.ColumnLetters(c),
                        Header = headers[i], Display = displays[i],
                        OriginalHidden = hidden[i], Visible = !hidden[i]
                    });
                }
                if (reading.Count < count && clock.ElapsedMilliseconds >= milliseconds) return null;
            }
            Bind();
            collected = reading; reading = null;
            return collected;
        }
        public IList<ColumnChoice> Collect()
        {
            if (disposed) throw new ObjectDisposedException("ComColumnVisibilityHost");
            if (collected != null) return collected;
            if (reading == null) StartRead(null, false);
            return ReadSlice(int.MaxValue);
        }
        private static object ExtractRowCell(object raw, int expectedCount, int index)
        {
            if (expectedCount == 1) return raw;
            Array arr = raw as Array;
            if (arr == null) return raw;
            int rBase = arr.GetLowerBound(0), cBase = arr.GetLowerBound(1);
            return arr.GetValue(rBase, cBase + index);
        }
        private static string BuildSignature(object value, object formula, string text)
        {
            return (value == null ? "null" : value.GetType().FullName + ":" + Convert.ToString(value, CultureInfo.InvariantCulture))
                + "\n" + Convert.ToString(formula, CultureInfo.InvariantCulture) + "\n" + text;
        }
        private void ReadHeadersChunk(int startCol, int chunk, out string[] headers, out string[] sigs, out string[] displays, out string[] formulas)
        {
            headers = new string[chunk];
            sigs = new string[chunk];
            displays = new string[chunk];
            formulas = new string[chunk];
            string addr = chunk == 1
                ? CellAddress.Name(row, startCol)
                : CellAddress.Name(row, startCol) + ":" + CellAddress.Name(row, startCol + chunk - 1);
            object range = ((dynamic)sheet).Range[addr];
            object rawValues, rawFormulas, mergeAll;
            try
            {
                rawValues = ((dynamic)range).Value2;
                rawFormulas = ((dynamic)range).Formula;
                mergeAll = ((dynamic)range).MergeCells;
            }
            finally { Release(range); }
            bool hasMerge = !(mergeAll is bool && !(bool)mergeAll);
            for (int i = 0; i < chunk; i++)
            {
                object value = ExtractRowCell(rawValues, chunk, i);
                object formula = ExtractRowCell(rawFormulas, chunk, i);
                if (!hasMerge && (value == null || value is string))
                {
                    string display = value == null ? "" : (string)value;
                    string text = display.Length == 0 ? "（空标题）" : display;
                    displays[i] = display;
                    headers[i] = text;
                    formulas[i] = Convert.ToString(formula, CultureInfo.InvariantCulture) ?? "";
                    sigs[i] = BuildSignature(value, formula, text);
                }
                else
                {
                    Header(startCol + i, out headers[i], out sigs[i], out displays[i], out formulas[i]);
                }
            }
        }
        private void Header(int column, out string text, out string signature, out string display, out string formulaText)
        {
            object cell = ((dynamic)sheet).Range[CellAddress.Name(row, column)], merge = null, anchor = null;
            try
            {
                dynamic source = cell; string annotation = "";
                if (ComFormulaHost.Boolean(source.MergeCells, "MergeCells"))
                {
                    merge = source.MergeArea;
                    int r = Convert.ToInt32(((dynamic)merge).Row), c = Convert.ToInt32(((dynamic)merge).Column);
                    anchor = ((dynamic)sheet).Range[CellAddress.Name(r, c)]; source = anchor;
                    string address = ((dynamic)merge).Address as string;
                    if (address == null) throw new InvalidOperationException("无法读取合并标题区域。");
                    annotation = " [合并 " + address + "]";
                }
                object value = source.Value2, formula = source.Formula;
                display = source.Text as string;
                if (display == null) throw new InvalidOperationException("无法可靠读取标题显示内容。");
                text = (display.Length == 0 ? "（空标题）" : display) + annotation;
                formulaText = Convert.ToString(formula, CultureInfo.InvariantCulture) ?? "";
                signature = BuildSignature(value, formula, text);
            }
            finally { Release(anchor); Release(merge); Release(cell); }
        }
        private void ReadHiddenRange(int startCol, int len, bool[] output, int offset)
        {
            if (len <= 0) return;
            if (len == 1)
            {
                output[offset] = ReadHidden(startCol);
                return;
            }
            string addr = CellAddress.Name(1, startCol) + ":" + CellAddress.Name(1, startCol + len - 1);
            object range = ((dynamic)sheet).Range[addr], entire = null;
            object raw;
            try
            {
                entire = ((dynamic)range).EntireColumn;
                raw = ((dynamic)entire).Hidden;
            }
            finally { Release(entire); Release(range); }
            if (raw is bool)
            {
                bool uniform = (bool)raw;
                for (int i = 0; i < len; i++) output[offset + i] = uniform;
                return;
            }
            if (raw == null || raw == DBNull.Value)
            {
                int half = len / 2;
                ReadHiddenRange(startCol, half, output, offset);
                ReadHiddenRange(startCol + half, len - half, output, offset + half);
                return;
            }
            throw new InvalidOperationException("无法可靠读取 整列 Hidden 属性。");
        }
        internal IList<ColumnChoice> ApplySnapshot(IList<ColumnChoice> applied)
        {
            var byNumber = new Dictionary<int, bool>(applied.Count);
            for (int i = 0; i < applied.Count; i++) byNumber[applied[i].Number] = applied[i].Visible;
            var current = new List<ColumnChoice>(collected.Count);
            for (int i = 0; i < collected.Count; i++)
            {
                ColumnChoice choice = collected[i];
                bool visible;
                bool h = byNumber.TryGetValue(choice.Number, out visible) ? !visible : choice.OriginalHidden;
                current.Add(new ColumnChoice { Number = choice.Number, Letter = choice.Letter, Header = choice.Header, Display = choice.Display,
                    OriginalHidden = h, Visible = !h });
            }
            collected = current;
            return collected;
        }
        internal IList<ColumnChoice> RefreshVisibility()
        {
            bool[] hidden = new bool[count];
            ReadHiddenRange(firstColumn, count, hidden, 0);
            var current = new List<ColumnChoice>(collected.Count);
            for (int i = 0; i < collected.Count; i++)
            {
                ColumnChoice choice = collected[i];
                bool h = hidden[i];
                current.Add(new ColumnChoice { Number = choice.Number, Letter = choice.Letter, Header = choice.Header, Display = choice.Display,
                    OriginalHidden = h, Visible = !h });
            }
            collected = current;
            return current;
        }
        public void Recheck()
        {
            if (disposed || collected == null) throw new InvalidOperationException("窗口快照不可用。");
            Bind();
            if (!explicitScope)
            {
                int start, width, headerRow;
                string current = Resolve(out headerRow, out start, out width);
                if (current != tableSignature || headerRow != row || start != firstColumn || width != count)
                    throw new InvalidOperationException("表格范围已变化，请重新读取表头。");
            }
            bool[] hidden = new bool[count];
            ReadHiddenRange(firstColumn, count, hidden, 0);
            for (int offset = 0; offset < count; offset += BulkChunkSize)
            {
                int chunk = Math.Min(BulkChunkSize, count - offset);
                string[] headers, sigs, displays, formulas;
                ReadHeadersChunk(firstColumn + offset, chunk, out headers, out sigs, out displays, out formulas);
                for (int i = 0; i < chunk; i++)
                {
                    int idx = offset + i;
                    if (sigs[i] != signatures[idx] || hidden[idx] != collected[idx].OriginalHidden)
                        throw new InvalidOperationException(collected[idx].Letter + " 列标题或显示状态已变化，请重新读取表头。");
                }
            }
        }
        public void WriteHiddenBatch(IList<ColumnChoice> changes, List<ColumnChoice> attempted)
        {
            if (changes == null || changes.Count == 0) return;
            foreach (bool target in new[] { true, false })
            {
                var group = new List<ColumnChoice>();
                for (int i = 0; i < changes.Count; i++)
                    if (!changes[i].Visible == target) group.Add(changes[i]);
                if (group.Count == 0) continue;
                group.Sort((a, b) => a.Number.CompareTo(b.Number));
                var runs = new List<KeyValuePair<int, int>>();
                var runMembers = new List<List<ColumnChoice>>();
                int runStart = group[0].Number, runEnd = runStart;
                var currentMembers = new List<ColumnChoice> { group[0] };
                for (int i = 1; i < group.Count; i++)
                {
                    if (group[i].Number == runEnd + 1)
                    {
                        runEnd = group[i].Number;
                        currentMembers.Add(group[i]);
                    }
                    else
                    {
                        runs.Add(new KeyValuePair<int, int>(runStart, runEnd));
                        runMembers.Add(currentMembers);
                        runStart = runEnd = group[i].Number;
                        currentMembers = new List<ColumnChoice> { group[i] };
                    }
                }
                runs.Add(new KeyValuePair<int, int>(runStart, runEnd));
                runMembers.Add(currentMembers);

                // Pack runs into comma-separated multi-area ranges (<=220 chars) so WPS performs one layout reflow per batch.
                int rIdx = 0;
                while (rIdx < runs.Count)
                {
                    var batchAddresses = new List<string>();
                    var batchMembers = new List<ColumnChoice>();
                    int length = 0;
                    while (rIdx < runs.Count)
                    {
                        var pair = runs[rIdx];
                        string token = pair.Key == pair.Value
                            ? CellAddress.Name(1, pair.Key)
                            : CellAddress.Name(1, pair.Key) + ":" + CellAddress.Name(1, pair.Value);
                        int added = batchAddresses.Count == 0 ? token.Length : token.Length + 1;
                        if (batchAddresses.Count > 0 && length + added > 220) break;
                        batchAddresses.Add(token);
                        batchMembers.AddRange(runMembers[rIdx]);
                        length += added;
                        rIdx++;
                    }
                    attempted.AddRange(batchMembers);
                    string address = string.Join(",", batchAddresses.ToArray());
                    bool verifiedMulti = false;
                    if (batchAddresses.Count > 1)
                    {
                        try
                        {
                            object range = ((dynamic)sheet).Range[address], entire = null;
                            try
                            {
                                entire = ((dynamic)range).EntireColumn;
                                ((dynamic)entire).Hidden = target;
                                object check = ((dynamic)entire).Hidden;
                                verifiedMulti = check is bool && (bool)check == target;
                            }
                            finally { Release(entire); Release(range); }
                        }
                        catch (COMException) { verifiedMulti = false; }
                    }
                    if (!verifiedMulti)
                    {
                        foreach (string runAddr in batchAddresses)
                        {
                            object range = ((dynamic)sheet).Range[runAddr], entire = null;
                            try
                            {
                                entire = ((dynamic)range).EntireColumn;
                                ((dynamic)entire).Hidden = target;
                                object check = ((dynamic)entire).Hidden;
                                if (!(check is bool) || (bool)check != target)
                                    throw new InvalidOperationException(runAddr + " 列写入核对失败。");
                            }
                            finally { Release(entire); Release(range); }
                        }
                    }
                }
            }
        }
        public bool ReadHidden(int column)
        { return ReadHidden(sheet, column); }
        private static bool ReadHidden(object sheet, int column)
        {
            object cell = ((dynamic)sheet).Range[CellAddress.Name(1, column)], entire = null;
            try { entire = ((dynamic)cell).EntireColumn; return ComFormulaHost.Boolean(((dynamic)entire).Hidden, "整列 Hidden"); }
            finally { Release(entire); Release(cell); }
        }
        public void WriteHidden(int column, bool hidden)
        { WriteHidden(sheet, column, hidden); }
        private static void WriteHidden(object sheet, int column, bool hidden)
        {
            object cell = ((dynamic)sheet).Range[CellAddress.Name(1, column)], entire = null;
            try { entire = ((dynamic)cell).EntireColumn; ((dynamic)entire).Hidden = hidden; }
            finally { Release(entire); Release(cell); }
        }
        internal WorksheetEditBatch CaptureUndo(IList<ColumnChoice> choices)
        {
            var batch = new WorksheetEditBatch("按列筛选");
            try
            {
                WorksheetChangeSet target = null;
                foreach (var choice in choices)
                {
                    if (choice.OriginalHidden == !choice.Visible) continue;
                    if (target == null) target = batch.AddSheet(sheet);
                    int idx = choice.Number - firstColumn;
                    string cached = (idx >= 0 && idx < cachedFormulas.Count) ? cachedFormulas[idx] : null;
                    target.Changes.Add(new ColumnHiddenChange(sheet, row, choice, cached));
                }
                if (target != null) return batch;
            }
            catch { batch.Dispose(); throw; }
            batch.Dispose();
            return null;
        }
        private sealed class ColumnHiddenChange : IWorksheetChange
        {
            private readonly int number;
            private readonly bool original;
            private readonly string headerFormula;
            public string Address { get; private set; }

            internal ColumnHiddenChange(object sheet, int row, ColumnChoice choice, string cachedFormula = null)
            {
                number = choice.Number; original = choice.OriginalHidden;
                Address = CellAddress.Name(row, number);
                headerFormula = cachedFormula ?? ReadHeader(sheet);
            }
            private string ReadHeader(object sheet)
            {
                object cell = ((dynamic)sheet).Range[Address];
                try { return Convert.ToString((object)((dynamic)cell).Formula, CultureInfo.InvariantCulture); }
                finally { Release(cell); }
            }
            public void Check(object sheet, bool after)
            {
                CheckProtection(sheet);
                if (ReadHeader(sheet) != headerFormula || ReadHidden(sheet, number) != (after ? !original : original))
                    throw new InvalidOperationException("列标题或显示状态已变化。");
            }
            public void Write(object sheet, bool after) { WriteHidden(sheet, number, after ? !original : original); }
            public string DescribeBefore() { return "原隐藏状态：" + original; }
        }
        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            try { if (identity != null) identity.Dispose(); }
            finally { identity = null; Release(sheet); sheet = null; collected = null; reading = null; }
        }
    }
}
