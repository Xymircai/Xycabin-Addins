using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace Excel_Iterate
{
    internal sealed partial class ComConversionHost : IBatchTextAccess, IConversionCalculationControl, IBatchFormulaSyntax
    {
        private const int ScanBlockCells = 16384;
        private BatchSheetTextAccess batchAccess;
        private BatchSheetTextAccess Batch { get { if (batchAccess == null) batchAccess = new BatchSheetTextAccess(worksheet); return batchAccess; } }
        public int Calculation { get { return Convert.ToInt32(((dynamic)application).Calculation); } set { ((dynamic)application).Calculation = value; } }
        private sealed class BatchComCell : IConversionCell, IBatchTextPosition
        {
            private readonly ComConversionHost owner;
            public string Address { get; private set; }
            public string LocalAddress { get; private set; }
            public ConversionCellState Original { get; private set; }
            internal BatchComCell(ComConversionHost host, string address, ConversionCellState state)
            { owner = host; LocalAddress = address; Address = host.Description + "\r\n单元格：" + address; Original = state; }
            public void CheckWritable() { owner.CheckWritableRange(LocalAddress); }
            public ConversionCellState Read() { return owner.ReadTextRange(LocalAddress, false, false)[LocalAddress]; }
            public void Write(ConversionCellState state)
            {
                var point = ConversionRangeAddress.Coordinates(LocalAddress);
                var change = new BatchEditChange { Cell = this, LocalAddress = LocalAddress, Row = point[0], Column = point[1], Before = Original, After = state };
                owner.WriteTextBlock(BatchEditBlock.Create(new[] { change }, false)[0]);
            }
        }
        private IDictionary<string, ConversionCellState> ReadTextRange(string address, bool display, bool skipMerged)
        { return Batch.ReadTextRange(address, display, skipMerged); }
        private void CheckWritableRange(string address) { Batch.CheckWritableRange(address); }
        public void CheckTextBlocks(IList<BatchEditBlock> blocks, bool compareResults) { Batch.CheckTextBlocks(blocks, compareResults); }
        public void WriteTextBlock(BatchEditBlock block) { Batch.WriteTextBlock(block); }
        private static string BlockName(int top, int left, int bottom, int right)
        {
            string first = CellAddress.Name(top, left), last = CellAddress.Name(bottom, right);
            return first == last ? first : first + ":" + last;
        }
        private static string[] SplitScanBlock(int top, int left, int bottom, int right)
        {
            if (bottom - top >= right - left)
            {
                int middle = (top + bottom) / 2;
                return new[] { BlockName(top, left, middle, right), BlockName(middle + 1, left, bottom, right) };
            }
            else
            {
                int middle = (left + right) / 2;
                return new[] { BlockName(top, left, bottom, middle), BlockName(top, middle + 1, bottom, right) };
            }
        }
        private static bool IsBlankValue(object value) { return value == null || Convert.IsDBNull(value); }
        private static bool IsMergedFollower(object cell)
        {
            if (!Boolean((object)((dynamic)cell).MergeCells, "MergeCells")) return false;
            object area = ((dynamic)cell).MergeArea;
            try
            {
                return Convert.ToInt32(((dynamic)cell).Row) != Convert.ToInt32(((dynamic)area).Row) || Convert.ToInt32(((dynamic)cell).Column) != Convert.ToInt32(((dynamic)area).Column);
            }
            finally { Release(area); }
        }
        private int[] UsedRangeBounds()
        {
            object used = null, rows = null, columns = null;
            try
            {
                used = ((dynamic)worksheet).UsedRange; if (used == null) return null; dynamic u = used;
                int top = Convert.ToInt32(u.Row), left = Convert.ToInt32(u.Column);
                rows = u.Rows; columns = u.Columns;
                int height = Convert.ToInt32(((dynamic)rows).Count), width = Convert.ToInt32(((dynamic)columns).Count);
                if (height <= 0 || width <= 0 || top < 1 || left < 1) return null;
                return new[] { top, left, Math.Min(1048576, top + height - 1), Math.Min(16384, left + width - 1) };
            }
            catch { return null; }
            finally { Release(columns); Release(rows); Release(used); }
        }
        public IList<IConversionCell> CollectTextEdit(BatchTextScan scan)
        {
            RecheckScope(); var result = new List<IConversionCell>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase); int[] used = UsedRangeBounds();
            foreach (var area in ConversionRangeAddress.Areas(Address))
            {
                int top = area[0], left = area[1], bottom = area[2], right = area[3];
                if (used != null)
                {
                    top = Math.Max(top, used[0]); left = Math.Max(left, used[1]);
                    bottom = Math.Min(bottom, used[2]); right = Math.Min(right, used[3]);
                }
                if (top > bottom || left > right) continue;
                foreach (string blockAddress in ConversionRangeAddress.BlockAddresses(BlockName(top, left, bottom, right), ScanBlockCells))
                    CollectScanBlock(blockAddress, scan, result, seen);
            }
            return result;
        }
        private void CollectScanBlock(string address, BatchTextScan scan, IList<IConversionCell> result, HashSet<string> seen)
        {
            string[] ends = address.Split(':'); int[] a = ConversionRangeAddress.Coordinates(ends[0]), b = ConversionRangeAddress.Coordinates(ends[ends.Length - 1]);
            int top = Math.Min(a[0], b[0]), bottom = Math.Max(a[0], b[0]), left = Math.Min(a[1], b[1]), right = Math.Max(a[1], b[1]);
            object range = null;
            try
            {
                range = ((dynamic)worksheet).Range[address]; dynamic r = range;
                object formulaValue = r.HasFormula;
                if (!(formulaValue is bool))
                {
                    if (top == bottom && left == right) formulaValue = Boolean((object)((dynamic)range).HasFormula, "HasFormula");
                    else { foreach (string part in SplitScanBlock(top, left, bottom, right)) CollectScanBlock(part, scan, result, seen); return; }
                }
                bool formula = (bool)formulaValue;
                if (formula && scan.ConstantsOnly) return;
                if (!formula && scan.FormulasOnly) return;
                object formats = r.NumberFormat, merged = r.MergeCells, values = r.Value2;
                object formulas = formula ? Batch.FormulaValues(range) : null;
                for (int row = top; row <= bottom; row++) for (int column = left; column <= right; column++)
                {
                    object value = BatchSheetTextAccess.Element(values, row - top, column - left);
                    if (!formula && IsBlankValue(value)) continue;
                    string name = CellAddress.Name(row, column);
                    if (!seen.Add(name)) continue;
                    object cell = null;
                    try
                    {
                        if (!(merged is bool) || (bool)merged)
                        {
                            cell = ((dynamic)worksheet).Range[name];
                            if (IsMergedFollower(cell)) continue;
                        }
                        string numberFormat = formats as string;
                        if (numberFormat == null)
                        {
                            if (cell == null) cell = ((dynamic)worksheet).Range[name];
                            numberFormat = ((dynamic)cell).NumberFormat as string;
                            if (numberFormat == null) throw new InvalidOperationException(name + " 无法读取数字格式。");
                        }
                        var state = new ConversionCellState { IsFormula = formula, Value = value, NumberFormat = numberFormat, Display = "" };
                        if (formula)
                        {
                            state.Formula = BatchSheetTextAccess.Element(formulas, row - top, column - left) as string;
                            if (state.Formula == null) throw new InvalidOperationException(name + " 无法读取公式原文。");
                        }
                        else if (scan.NeedsDisplay)
                        {
                            // Plain General/Text strings display as their stored value; other formats still use the host's formatted text.
                            string plain = value as string;
                            if (plain != null && (numberFormat == "General" || numberFormat == "@")) state.Display = plain;
                            else
                            {
                                if (cell == null) cell = ((dynamic)worksheet).Range[name];
                                state.Display = ((dynamic)cell).Text as string;
                                if (state.Display == null) throw new InvalidOperationException(name + " 无法读取显示文字。");
                            }
                        }
                        result.Add(new BatchComCell(this, name, state));
                    }
                    finally { Release(cell); }
                }
            }
            finally { Release(range); }
        }
        public IList<BatchEditChange> ValidateFormulaSyntax(IList<BatchEditChange> candidates)
        {
            var invalid = new List<BatchEditChange>(); if (candidates.Count == 0) return invalid;
            object sourceBook = null, sheets = null, copy = null, copySheets = null, selected = null, validationSheet = null;
            object oldSelection = null, oldActive = null; bool alertsSet = false, securitySet = false, linksSet = false;
            object alerts = null, security = null, links = null;
            object books = null; var existingBooks = new List<object>();
            try
            {
                RecheckScope(); dynamic a = application; oldSelection = a.Selection; oldActive = a.ActiveSheet;
                alerts = a.DisplayAlerts; alertsSet = true; a.DisplayAlerts = false;
                try { security = a.AutomationSecurity; securitySet = true; a.AutomationSecurity = 3; } catch (Exception error) { if (!Missing(error)) throw; }
                try { links = a.AskToUpdateLinks; linksSet = true; a.AskToUpdateLinks = false; } catch (Exception error) { if (!Missing(error)) throw; }
                sourceBook = ((dynamic)worksheet).Parent; sheets = ((dynamic)sourceBook).Worksheets;
                books = a.Workbooks;
                for (int i = 1; i <= Convert.ToInt32(((dynamic)books).Count); i++) existingBooks.Add(((dynamic)books).Item(i));
                try { ((dynamic)sheets).Copy(); }
                finally
                {
                    // A failing Copy can still create a workbook. Close only an object
                    // absent from the pre-call inventory, never a pre-existing user book.
                    selected = a.ActiveWorkbook;
                    if (selected != null && !existingBooks.Any(book => WorksheetIdentity.SameObject(book, selected))) { copy = selected; selected = null; }
                }
                if (copy == null) throw new InvalidOperationException("无法创建隔离公式预检工作簿，原区域未写入。");
                copySheets = ((dynamic)copy).Worksheets;
                VerifyCopiedContext(sheets, copySheets, sourceBook, copy, candidates);
                object windows = ((dynamic)copy).Windows;
                try
                {
                    for (int i = 1; i <= Convert.ToInt32(((dynamic)windows).Count); i++)
                    {
                        object window = ((dynamic)windows).Item(i);
                        try { ((dynamic)window).Visible = false; if (Boolean((object)((dynamic)window).Visible, "Visible")) throw new InvalidOperationException("无法隐藏自建公式预检窗口。"); }
                        finally { Release(window); }
                    }
                }
                finally { Release(windows); }
                validationSheet = ((dynamic)copySheets).Item(identity.Name);
                ValidateFormulaCandidates(new BatchSheetTextAccess(validationSheet), candidates, invalid);
            }
            finally
            {
                var errors = new List<string>();
                Release(validationSheet); Release(copySheets); Release(sheets); Release(sourceBook); Release(selected);
                try { if (copy != null) ((dynamic)copy).Close(false); } catch (Exception error) { errors.Add("关闭自建预检工作簿失败：" + error.Message); }
                finally { Release(copy); }
                foreach (var existing in existingBooks) Release(existing); Release(books);
                try { if (oldActive != null) ((dynamic)oldActive).Activate(); if (oldSelection != null) ((dynamic)oldSelection).Select(); } catch (Exception error) { errors.Add("恢复原选区失败：" + error.Message); }
                finally { Release(oldSelection); Release(oldActive); }
                try { if (securitySet) ((dynamic)application).AutomationSecurity = Convert.ToInt32(security); } catch (Exception error) { errors.Add(error.Message); }
                try { if (linksSet) ((dynamic)application).AskToUpdateLinks = Boolean(links, "AskToUpdateLinks"); } catch (Exception error) { errors.Add(error.Message); }
                try { if (alertsSet) ((dynamic)application).DisplayAlerts = Boolean(alerts, "DisplayAlerts"); } catch (Exception error) { errors.Add(error.Message); }
                if (errors.Count > 0) throw new InvalidOperationException(string.Join("；", errors.ToArray()));
            }
            RecheckScope(); return invalid;
        }
        private static void ValidateFormulaCandidates(BatchSheetTextAccess access, IList<BatchEditChange> candidates, IList<BatchEditChange> invalid)
        {
            foreach (var block in BatchEditBlock.Create(candidates, false)) ValidateFormulaBlock(access, block, invalid);
        }
        private static void ValidateFormulaBlock(BatchSheetTextAccess access, BatchEditBlock block, IList<BatchEditChange> invalid)
        {
            try { access.WriteTextBlock(block); }
            catch (FormulaInputRejectedException)
            {
                if (block.Changes.Count == 1) { invalid.Add(block.Changes[0]); return; }
                int half = block.Changes.Count / 2;
                ValidateFormulaCandidates(access, block.Changes.Take(half).ToList(), invalid);
                ValidateFormulaCandidates(access, block.Changes.Skip(half).ToList(), invalid);
                return;
            }
            var states = access.ReadTextRange(block.Address, false, false);
            foreach (var change in block.Changes)
            {
                ConversionCellState actual;
                if (!states.TryGetValue(change.LocalAddress, out actual) || !actual.IsFormula) invalid.Add(change);
            }
        }
        private static void VerifyCopiedContext(object sourceSheets, object copySheets, object sourceBook, object copy, IList<BatchEditChange> candidates)
        {
            int count = Convert.ToInt32(((dynamic)sourceSheets).Count);
            if (Convert.ToInt32(((dynamic)copySheets).Count) != count) throw new InvalidOperationException("隔离预检的工作表上下文不完整。");
            for (int i = 1; i <= count; i++)
            {
                object original = ((dynamic)sourceSheets).Item(i), cloned = ((dynamic)copySheets).Item(i);
                try { if ((string)((dynamic)original).Name != (string)((dynamic)cloned).Name) throw new InvalidOperationException("隔离预检的工作表名称不一致。"); }
                finally { Release(original); Release(cloned); }
            }
            object names = null, copiedNames = null;
            try
            {
                names = ((dynamic)sourceBook).Names; copiedNames = ((dynamic)copy).Names;
                for (int i = 1; i <= Convert.ToInt32(((dynamic)names).Count); i++)
                {
                    object name = ((dynamic)names).Item(i), cloned = null;
                    try { string key = ((dynamic)name).Name; cloned = ((dynamic)copiedNames).Item(key); if (cloned == null) throw new InvalidOperationException("隔离预检缺少名称：" + key); }
                    finally { Release(name); Release(cloned); }
                }
            }
            finally { Release(names); Release(copiedNames); }
            if (!candidates.Any(c => c.After.Formula.IndexOf('[') >= 0)) return;
            for (int i = 1; i <= count; i++)
            {
                object original = ((dynamic)sourceSheets).Item(i), cloned = ((dynamic)copySheets).Item(i), tables = null, copiedTables = null;
                try
                {
                    tables = ((dynamic)original).ListObjects; copiedTables = ((dynamic)cloned).ListObjects;
                    if (Convert.ToInt32(((dynamic)tables).Count) != Convert.ToInt32(((dynamic)copiedTables).Count)) throw new InvalidOperationException("隔离预检的表格上下文不完整。");
                    for (int j = 1; j <= Convert.ToInt32(((dynamic)tables).Count); j++)
                    { object table = ((dynamic)tables).Item(j), other = null; try { other = ((dynamic)copiedTables).Item((string)((dynamic)table).Name); if (other == null) throw new InvalidOperationException("隔离预检缺少结构化表格。"); } finally { Release(table); Release(other); } }
                }
                finally { Release(original); Release(cloned); Release(tables); Release(copiedTables); }
            }
        }
    }
    internal sealed class BatchSheetTextAccess
    {
        private readonly object worksheet;
        private bool formula2 = true, formula2Array = true;
        internal BatchSheetTextAccess(object worksheet) { this.worksheet = worksheet; }
        internal static object Element(object value, int row, int column)
        { var array = value as Array; return array == null ? value : array.GetValue(row + array.GetLowerBound(0), column + array.GetLowerBound(1)); }
        private static bool Missing(Exception error)
        {
            var com = error as COMException;
            return error is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException || error is MissingMemberException || com != null && (com.ErrorCode == unchecked((int)0x80020003) || com.ErrorCode == unchecked((int)0x80020006));
        }
        internal object FormulaValues(object range)
        {
            try { return formula2 ? ((dynamic)range).Formula2 : ((dynamic)range).Formula; }
            catch (Exception error) { if (!formula2 || !Missing(error)) throw; formula2 = false; return ((dynamic)range).Formula; }
        }
        internal IDictionary<string, ConversionCellState> ReadTextRange(string address, bool display, bool skipMerged)
        {
            object range = null; var states = new Dictionary<string, ConversionCellState>(StringComparer.OrdinalIgnoreCase);
            try
            {
                range = ((dynamic)worksheet).Range[address]; dynamic r = range;
                object values = r.Value2, formats = r.NumberFormat, hasFormula = r.HasFormula;
                object formulas = FormulaValues(range);
                object merged = skipMerged ? r.MergeCells : (object)false;
                string[] ends = address.Split(':');
                int[] first = ConversionRangeAddress.Coordinates(ends[0]), last = ConversionRangeAddress.Coordinates(ends[ends.Length - 1]);
                for (int row = first[0]; row <= last[0]; row++) for (int column = first[1]; column <= last[1]; column++)
                {
                    string name = CellAddress.Name(row, column); object cell = null;
                    try
                    {
                        bool formula;
                        if (hasFormula is bool) formula = (bool)hasFormula;
                        else { cell = ((dynamic)worksheet).Range[name]; formula = ComConversionHost.Boolean((object)((dynamic)cell).HasFormula, "HasFormula"); }
                        if (!(merged is bool) || (bool)merged)
                        {
                            if (cell == null) cell = ((dynamic)worksheet).Range[name];
                            if (ComConversionHost.Boolean((object)((dynamic)cell).MergeCells, "MergeCells"))
                            {
                                object area = ((dynamic)cell).MergeArea;
                                try { if (Convert.ToInt32(((dynamic)cell).Row) != Convert.ToInt32(((dynamic)area).Row) || Convert.ToInt32(((dynamic)cell).Column) != Convert.ToInt32(((dynamic)area).Column)) continue; }
                                finally { ComConversionHost.Release(area); }
                            }
                        }
                        string numberFormat = formats as string;
                        if (numberFormat == null) { if (cell == null) cell = ((dynamic)worksheet).Range[name]; numberFormat = ((dynamic)cell).NumberFormat as string; }
                        if (numberFormat == null) throw new InvalidOperationException(name + " 无法读取数字格式。");
                        var state = new ConversionCellState { IsFormula = formula, Value = Element(values, row - first[0], column - first[1]), NumberFormat = numberFormat, Display = "" };
                        if (formula) { state.Formula = Element(formulas, row - first[0], column - first[1]) as string; if (state.Formula == null) throw new InvalidOperationException(name + " 无法读取公式原文。"); }
                        else if (display) { if (cell == null) cell = ((dynamic)worksheet).Range[name]; state.Display = ((dynamic)cell).Text as string; if (state.Display == null) throw new InvalidOperationException(name + " 无法读取显示文字。"); }
                        states.Add(name, state);
                    }
                    finally { ComConversionHost.Release(cell); }
                }
            }
            finally { ComConversionHost.Release(range); }
            return states;
        }
        internal void CheckWritableRange(string address)
        {
            object range = null;
            try
            {
                range = ((dynamic)worksheet).Range[address]; dynamic r = range;
                object arrays = r.HasArray, spills = r.HasSpill;
                bool protectedSheet = ComConversionHost.Boolean((object)((dynamic)worksheet).ProtectContents, "ProtectContents");
                object locked = protectedSheet ? r.Locked : (object)false;
                if (arrays is bool && !(bool)arrays && spills is bool && !(bool)spills && locked is bool && !(bool)locked) return;
                foreach (string name in ConversionRangeAddress.Cells(address))
                {
                    object cell = ((dynamic)worksheet).Range[name];
                    try
                    {
                        if (ComConversionHost.Boolean((object)((dynamic)cell).HasArray, "HasArray")) throw new InvalidOperationException(name + " 属于数组公式。");
                        if (ComConversionHost.Boolean((object)((dynamic)cell).HasSpill, "HasSpill")) throw new InvalidOperationException(name + " 属于动态溢出区域。");
                        if (protectedSheet && ComConversionHost.Boolean((object)((dynamic)cell).Locked, "Locked")) throw new InvalidOperationException(name + " 受保护且已锁定。");
                    }
                    finally { ComConversionHost.Release(cell); }
                }
            }
            finally { ComConversionHost.Release(range); }
        }
        internal void CheckMergeAnchors(BatchEditBlock block)
        {
            object range = null;
            try
            {
                range = ((dynamic)worksheet).Range[block.Address];
                object merged = ((dynamic)range).MergeCells;
                if (merged is bool && !(bool)merged) return;
                foreach (var change in block.Changes)
                {
                    object cell = ((dynamic)worksheet).Range[change.LocalAddress];
                    try
                    {
                        if (!ComConversionHost.Boolean((object)((dynamic)cell).MergeCells, "MergeCells")) continue;
                        object area = ((dynamic)cell).MergeArea;
                        try
                        {
                            if (Convert.ToInt32(((dynamic)cell).Row) != Convert.ToInt32(((dynamic)area).Row) || Convert.ToInt32(((dynamic)cell).Column) != Convert.ToInt32(((dynamic)area).Column))
                                throw new InvalidOperationException(change.LocalAddress + " 目标已位于合并单元格内部。");
                        }
                        finally { ComConversionHost.Release(area); }
                    }
                    finally { ComConversionHost.Release(cell); }
                }
            }
            finally { ComConversionHost.Release(range); }
        }
        internal void CheckTextBlocks(IList<BatchEditBlock> blocks, bool compareResults)
        {
            foreach (var block in blocks)
            {
                CheckMergeAnchors(block);
                CheckWritableRange(block.Address); var current = ReadTextRange(block.Address, false, false);
                foreach (var change in block.Changes)
                {
                    var expected = block.State(change); var actual = current[change.LocalAddress];
                    if (!expected.Matches(actual, compareResults, !block.Restore)) throw new InvalidOperationException(change.LocalAddress + " 内容、公式或格式核验失败。");
                    if (!block.Restore && expected.IsFormula) expected.Formula = actual.Formula;
                }
            }
        }
        internal void WriteTextBlock(BatchEditBlock block)
        {
            object range = null;
            try
            {
                range = ((dynamic)worksheet).Range[block.Address]; dynamic r = range;
                bool single = block.Changes.Count == 1 && block.Top == block.Bottom && block.Left == block.Right;
                var data = new object[block.Bottom - block.Top + 1, block.Right - block.Left + 1];
                object payload = null;
                foreach (var change in block.Changes)
                {
                    var state = block.State(change);
                    object value = block.IsFormula ? (object)state.Formula : block.QuoteText ? "'" + (string)state.Value : state.Value;
                    if (single) payload = value; else data[change.Row - block.Top, change.Column - block.Left] = value;
                }
                if (!single) payload = data;
                if (block.IsFormula)
                {
                    r.NumberFormat = "General";
                    try
                    {
                        if (single)
                        {
                            string expression = (string)payload;
                            try { if (formula2) r.Formula2 = expression; else r.Formula = expression; }
                            catch (Exception error) { if (!formula2 || !Missing(error)) throw; formula2 = false; r.Formula = expression; }
                        }
                        else
                        {
                            try { if (formula2Array) r.Formula2 = payload; else r.Formula = payload; }
                            catch (Exception error)
                            {
                                var com = error as COMException;
                                bool arrayUnsupported = com != null && com.ErrorCode == unchecked((int)0x8fe3000c);
                                if (!arrayUnsupported && (!formula2Array || !Missing(error))) throw;
                                formula2Array = false; r.Formula = payload;
                            }
                        }
                    }
                    catch (COMException error) { if (BatchTextEditEngine.IsSyntaxRejection(error)) throw new FormulaInputRejectedException(error); throw; }
                }
                else if (block.QuoteText)
                {
                    r.NumberFormat = "General";
                    if (single) r.Formula = (string)payload; else r.Formula = payload;
                }
                else
                {
                    r.NumberFormat = "@"; r.Value2 = payload;
                    if (block.Changes.Any(c => block.State(c).Value is string && ((string)block.State(c).Value).StartsWith("'", StringComparison.Ordinal)))
                    {
                        object actual = r.Value2; bool escaped = false;
                        foreach (var change in block.Changes)
                        {
                            string expected = block.State(change).Value as string;
                            if (expected == null || !expected.StartsWith("'", StringComparison.Ordinal)) continue;
                            int row = change.Row - block.Top, column = change.Column - block.Left;
                            if (Element(actual, row, column) as string == expected.Substring(1)) { if (single) payload = "'" + expected; else data[row, column] = "'" + expected; escaped = true; }
                        }
                        if (escaped) r.Value2 = payload;
                    }
                }
                r.NumberFormat = block.NumberFormat;
            }
            finally { ComConversionHost.Release(range); }
        }
    }
}
