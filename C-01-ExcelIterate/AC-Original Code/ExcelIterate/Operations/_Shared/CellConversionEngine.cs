using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace Excel_Iterate
{
    internal enum CellConversionKind { TextFilter, ReferenceStyle, FormulaAsText, ResultAsText, ValuesOnly, RestoreTextFormula, BatchInsertTrimDelete }
    internal enum ReferenceStyle { Absolute, RelativeColumnAbsoluteRow, AbsoluteColumnRelativeRow, Relative }
    internal sealed class ConversionRequest
    {
        internal CellConversionKind Kind;
        internal string Address;
        internal bool Extract = true;
        internal CellCharacterKinds Kinds = CellCharacterKinds.Chinese;
        internal ReferenceStyle Style = ReferenceStyle.Relative;
        internal BatchTextEditOptions TextEdit;
        internal void Validate()
        {
            if (Kind < CellConversionKind.TextFilter || Kind > CellConversionKind.BatchInsertTrimDelete) throw new ArgumentException("转换命令无效。");
            if (Kind == CellConversionKind.TextFilter && (Kinds == CellCharacterKinds.None || (Kinds & ~CellCharacterKinds.All) != 0)) throw new ArgumentException("请至少勾选一种字符类型。");
            if (Kind == CellConversionKind.ReferenceStyle && (Style < ReferenceStyle.Absolute || Style > ReferenceStyle.Relative)) throw new ArgumentException("请选择有效引用方式。");
            if (Kind == CellConversionKind.BatchInsertTrimDelete) { if (TextEdit == null) throw new ArgumentException("请设置插入、截取或删除参数。"); TextEdit.Validate(); }
        }
    }
    internal sealed class ConversionCellState
    {
        internal bool IsFormula;
        internal string Formula, NumberFormat, Display;
        internal object Value;
        internal ConversionCellState Copy() { return (ConversionCellState)MemberwiseClone(); }
        internal static bool SameValue(object a, object b)
        {
            var ea = a as ErrorWrapper; var eb = b as ErrorWrapper;
            if (ea != null || eb != null) return ea != null && eb != null && ea.ErrorCode == eb.ErrorCode;
            return a == null ? b == null : b != null && a.GetType() == b.GetType() && a.Equals(b);
        }
        internal static bool SameFormula(string expected, string actual)
        {
            if (expected == actual) return true;
            if (expected == null || actual == null || expected.Length != actual.Length) return false;
            bool literal = false;
            for (int i = 0; i < expected.Length; i++)
            {
                char a = expected[i], b = actual[i];
                if (a == '"' || b == '"') { if (a != b) return false; literal = !literal; }
                else if (literal ? a != b : char.ToUpperInvariant(a) != char.ToUpperInvariant(b)) return false;
            }
            return true;
        }
        internal bool Matches(ConversionCellState actual, bool compareResult, bool allowFormulaCase = false, bool compareFormat = true)
        {
            return actual != null && IsFormula == actual.IsFormula && (!compareFormat || NumberFormat == actual.NumberFormat) &&
                (IsFormula ? (allowFormulaCase ? SameFormula(Formula, actual.Formula) : Formula == actual.Formula) && (!compareResult || SameValue(Value, actual.Value)) : SameValue(Value, actual.Value));
        }
        internal string Describe()
        { return "公式：" + (IsFormula ? Formula : "无") + "；值类型：" + (Value == null ? "空白" : Value.GetType().FullName) + "；原值：" + (Value is ErrorWrapper ? ((ErrorWrapper)Value).ErrorCode.ToString(CultureInfo.InvariantCulture) : System.Convert.ToString(Value, CultureInfo.InvariantCulture)) + "；数字格式：" + NumberFormat; }
    }
    internal interface IConversionCell
    {
        string Address { get; }
        ConversionCellState Original { get; }
        void CheckWritable();
        ConversionCellState Read();
        void Write(ConversionCellState state);
    }
    internal interface IConversionHost : IDisposable
    {
        IList<IConversionCell> Collect();
        void RecheckScope();
        void Calculate(IList<IConversionCell> targets);
        bool EnableEvents { get; set; }
        bool ScreenUpdating { get; set; }
    }
    internal sealed class CellConversionResult
    {
        internal int Changed;
        internal int FormulasKept, FormulasAsText, PlainResults;
        internal bool Cancelled;
        internal string Timings;
        internal bool Failed, RollbackIncomplete;
        internal string Details, RecoveryLog;
        internal WorksheetEditBatch Undo;
    }
    // Only a rejection at the formula setter is eligible for a literal-text retry.
    internal sealed class FormulaInputRejectedException : Exception
    { internal FormulaInputRejectedException(Exception error) : base("宿主不接受修改后的公式表达式。", error) { } }
    internal static class CellConversionEngine
    {
        internal const int MaximumCellTextLength = 32767;
        private sealed class Change { internal IConversionCell Cell; internal ConversionCellState Before, After; }
        internal static ConversionCellState Transform(ConversionCellState original, ConversionRequest request)
        {
            request.Validate(); var next = original.Copy();
            if (request.Kind == CellConversionKind.BatchInsertTrimDelete) return BatchTextEdit.TransformState(original, request.TextEdit);
            if (request.Kind == CellConversionKind.ReferenceStyle)
            { if (!original.IsFormula) return null; next.Formula = ReferenceStyleConverter.Convert(original.Formula, request.Style); return next; }
            if (request.Kind == CellConversionKind.FormulaAsText)
            { if (!original.IsFormula) return null; next.IsFormula = false; next.Value = original.Formula; next.Formula = null; return next; }
            if (request.Kind == CellConversionKind.RestoreTextFormula)
            {
                string expression = original.Value as string;
                if (original.IsFormula || expression == null || !expression.StartsWith("=", StringComparison.Ordinal)) return null;
                next.IsFormula = true; next.Formula = expression;
                if (next.NumberFormat == "@") next.NumberFormat = "General";
                return next;
            }
            if (request.Kind == CellConversionKind.ValuesOnly)
            { if (!original.IsFormula) return null; next.IsFormula = false; next.Formula = null; if (next.Value is string && ((string)next.Value).Length == 0) next.Value = null; return next; }
            if (request.Kind == CellConversionKind.TextFilter && original.Value == null && !original.IsFormula) return null;
            string text = original.Display ?? "";
            if (IsNumeric(original.Value) && text.Trim().Length > 0 && text.Trim().Trim('#').Length == 0)
                throw new InvalidOperationException("数值显示为 ####，请先调宽该列后重试。");
            if (request.Kind == CellConversionKind.TextFilter) text = CellCharacterClassifier.Filter(text, request.Kinds, request.Extract);
            next.IsFormula = false; next.Formula = null; next.NumberFormat = "@"; next.Value = text.Length == 0 ? null : (object)text; return next;
        }
        internal static bool IsNumeric(object value)
        {
            if (value is int && ((uint)(int)value & 0xffff0000u) == 0x800a0000u || value is uint && ((uint)value & 0xffff0000u) == 0x800a0000u) return false;
            return value is double || value is float || value is decimal || value is int || value is long || value is short || value is byte || value is uint || value is ulong || value is ushort || value is sbyte;
        }
        private static string KindLabel(ConversionRequest request)
        {
            return request.Kind == CellConversionKind.TextFilter ? "文本提取与过滤" :
                request.Kind == CellConversionKind.ReferenceStyle ? "相对-绝对转换" : "公式-数值转换";
        }

        private static string DescribeFailure(BatchEditChange change, string writeError, string verifyError)
        {
            return change.LocalAddress + "：" + writeError + "；" + verifyError + "\r\n" + change.Before.Describe();
        }

        /// <summary>
        /// COM 宿主分块路径：复用 BatchComCell/BatchEditBlock 的整块数组读写，
        /// 避免为大选区按单元格创建并持有 COM Range，也不再受 10 万格硬上限限制。
        /// </summary>
        private static CellConversionResult RunBlocks(IConversionHost host, IBatchTextAccess access,
            ConversionRequest request, string recoveryDirectory, bool recordUndo, bool ownsHost)
        {
            var result = new CellConversionResult();
            var changes = new List<BatchEditChange>();
            var attempted = new List<BatchEditChange>();
            WorksheetEditBatch undo = null;
            ConversionApplicationState scope = null;
            var clock = Stopwatch.StartNew(); long read = 0, build = 0, write = 0, verify = 0, restore = 0;
            try
            {
                request.Validate();
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var cell in access.CollectTextEdit(BatchTextScan.For(request.Kind)))
                {
                    if (!seen.Add(cell.Address)) continue;
                    var position = cell as IBatchTextPosition;
                    string localAddress = position == null ? cell.Address : position.LocalAddress;
                    ConversionCellState next;
                    try { next = Transform(cell.Original, request); }
                    catch (Exception error) { throw new InvalidOperationException(cell.Address + "：" + error.Message, error); }
                    if (next == null || next.Matches(cell.Original, false)) continue;
                    int[] point = ConversionRangeAddress.Coordinates(localAddress);
                    changes.Add(new BatchEditChange
                    {
                        Cell = cell, LocalAddress = localAddress, Row = point[0], Column = point[1],
                        Before = cell.Original, After = next,
                        // 保持原适配器对字符串结果使用隐藏单引号前缀公式写入的语义。
                        ConfirmedText = next.Value is string
                    });
                }
                read = clock.ElapsedMilliseconds;
                host.RecheckScope();
                if (changes.Count == 0) { result.Details = "当前选区没有需要转换的单元格。"; return result; }
                long at = clock.ElapsedMilliseconds;
                var originals = BatchEditBlock.Create(changes, true);
                build = clock.ElapsedMilliseconds - at;
                scope = new ConversionApplicationState(host);
                host.RecheckScope();
                at = clock.ElapsedMilliseconds; access.CheckTextBlocks(originals, true); verify += clock.ElapsedMilliseconds - at;
                at = clock.ElapsedMilliseconds;
                var writeBlocks = BatchEditBlock.Create(changes, false);
                build += clock.ElapsedMilliseconds - at;
                var com = host as ComConversionHost;
                if (recordUndo && com != null)
                {
                    undo = new WorksheetEditBatch(KindLabel(request));
                    var target = com.CaptureUndoTarget(undo);
                    foreach (var block in writeBlocks)
                        target.Changes.Add(new CellBlockContentChange(new[] { block }, BatchEditBlock.Create(block.Changes, true)));
                }
                var formulaCells = new List<IConversionCell>();
                foreach (var block in writeBlocks)
                {
                    host.RecheckScope();
                    attempted.AddRange(block.Changes);
                    at = clock.ElapsedMilliseconds; access.WriteTextBlock(block); write += clock.ElapsedMilliseconds - at;
                    at = clock.ElapsedMilliseconds; access.CheckTextBlocks(new[] { block }, false); verify += clock.ElapsedMilliseconds - at;
                    foreach (var change in block.Changes)
                        if (change.After.IsFormula) formulaCells.Add(change.Cell);
                }
                if (request.Kind == CellConversionKind.RestoreTextFormula)
                {
                    host.RecheckScope();
                    at = clock.ElapsedMilliseconds;
                    if (formulaCells.Count > 0) host.Calculate(formulaCells);
                    verify += clock.ElapsedMilliseconds - at;
                    at = clock.ElapsedMilliseconds;
                    foreach (var block in writeBlocks) access.CheckTextBlocks(new[] { block }, false);
                    verify += clock.ElapsedMilliseconds - at;
                }
                result.Changed = changes.Count;
                result.Details = "已转换 " + result.Changed + " 个单元格。";
                result.Undo = undo; undo = null;
            }
            catch (Exception error)
            {
                result.Failed = true; result.Changed = 0; result.Details = "转换未完成：" + error.Message;
                var failures = new List<string>();
                if (attempted.Count > 0)
                {
                    var restoreBlocks = BatchEditBlock.Create(attempted, true);
                    for (int i = restoreBlocks.Count - 1; i >= 0; i--)
                    {
                        var block = restoreBlocks[i]; string writeError = "";
                        try { access.WriteTextBlock(block); } catch (Exception rollback) { writeError = rollback.Message; }
                        try { access.CheckTextBlocks(new[] { block }, false); }
                        catch (Exception rollback)
                        {
                            string detail = block.Address + "：" + writeError + "；" + rollback.Message;
                            foreach (var change in block.Changes) detail += "\r\n" + change.LocalAddress + " " + change.Before.Describe();
                            failures.Add(detail);
                        }
                    }
                }
                result.RollbackIncomplete = failures.Count > 0;
                if (failures.Count == 0)
                    result.Details += attempted.Count == 0 ? "\r\n本批未写入任何单元格。" : "\r\n本批已尝试的内容及格式均已还原并核对。";
                else
                {
                    result.Details += "\r\n以下区域需手工恢复：\r\n" + string.Join("\r\n", failures.ToArray());
                    try
                    {
                        Directory.CreateDirectory(recoveryDirectory);
                        result.RecoveryLog = Path.Combine(recoveryDirectory, "ConversionRecovery-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" + Guid.NewGuid().ToString("N") + ".txt");
                        File.WriteAllText(result.RecoveryLog, result.Details, Encoding.UTF8);
                        result.Details += "\r\n恢复日志：" + result.RecoveryLog;
                    }
                    catch (Exception ex) { result.Details += "\r\n恢复日志保存失败，请复制本窗口详情：" + ex.Message; }
                }
            }
            finally
            {
                if (undo != null) undo.Dispose();
                var cleanup = new List<string>();
                if (scope != null)
                {
                    long at = clock.ElapsedMilliseconds;
                    try { scope.Dispose(); scope = null; }
                    catch (Exception ex) { cleanup.Add(ex.Message); }
                    restore += clock.ElapsedMilliseconds - at;
                }
                if (ownsHost)
                    try { host.Dispose(); } catch (Exception ex) { cleanup.Add("临时引用释放失败：" + ex.Message); }
                if (cleanup.Count > 0) { result.Failed = true; result.Details += "\r\n" + string.Join("\r\n", cleanup.ToArray()); }
                result.Timings = string.Format(CultureInfo.InvariantCulture, "read={0}ms; build={1}ms; write={2}ms; verify={3}ms; restore_calculation={4}ms; total={5}ms", read, build, write, verify, restore, clock.ElapsedMilliseconds);
            }
            return result;
        }

        internal static CellConversionResult Run(IConversionHost host, ConversionRequest request, string recoveryDirectory, Func<BatchSyntaxReport, bool> confirm = null, bool recordUndo = false, bool ownsHost = true)
        {
            if (request.Kind == CellConversionKind.BatchInsertTrimDelete) return BatchTextEditEngine.Run(host, request, recoveryDirectory, confirm, recordUndo, ownsHost);
            if (host is IBatchTextAccess) return RunBlocks(host, (IBatchTextAccess)host, request, recoveryDirectory, recordUndo, ownsHost);
            var result = new CellConversionResult(); var changes = new List<Change>(); var attempted = new List<Change>();
            WorksheetEditBatch undo = null;
            bool captured = false, events = false, screen = false;
            try
            {
                request.Validate(); var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var cell in host.Collect())
                {
                    if (!seen.Add(cell.Address)) continue;
                    ConversionCellState next;
                    try { next = Transform(cell.Original, request); }
                    catch (Exception error) { throw new InvalidOperationException(cell.Address + "：" + error.Message, error); }
                    if (next != null && !next.Matches(cell.Original, false)) changes.Add(new Change { Cell = cell, Before = cell.Original, After = next });
                }
                host.RecheckScope();
                foreach (var change in changes) change.Cell.CheckWritable();
                if (changes.Count == 0) { result.Details = "当前选区没有需要转换的单元格。"; return result; }
                events = host.EnableEvents; screen = host.ScreenUpdating; captured = true;
                host.EnableEvents = false; host.ScreenUpdating = false;
                if (host.EnableEvents || host.ScreenUpdating) throw new InvalidOperationException("宿主未接受事件或屏幕刷新设置。");
                host.RecheckScope();
                // Verify all cached results BEFORE writes; later results may recalculate as this batch changes predecessors.
                foreach (var change in changes)
                {
                    change.Cell.CheckWritable();
                    if (!change.Before.Matches(change.Cell.Read(), true)) throw new InvalidOperationException(change.Cell.Address + " 的内容、结果或格式已改变，请重新执行。");
                }
                var com = host as ComConversionHost;
                if (recordUndo && com != null)
                {
                    string label = request.Kind == CellConversionKind.TextFilter ? "文本提取与过滤" :
                        request.Kind == CellConversionKind.ReferenceStyle ? "相对-绝对转换" : "公式-数值转换";
                    undo = new WorksheetEditBatch(label);
                    var target = com.CaptureUndoTarget(undo);
                    foreach (var change in changes)
                        target.Changes.Add(new CellContentChange(((IBatchTextPosition)change.Cell).LocalAddress,
                            change.Before, change.After, change.Before.NumberFormat != change.After.NumberFormat));
                }
                foreach (var change in changes)
                {
                    change.Cell.CheckWritable();
                    if (!change.Before.Matches(change.Cell.Read(), false)) throw new InvalidOperationException(change.Cell.Address + " 的内容或格式已改变。");
                    attempted.Add(change);
                    change.Cell.Write(change.After);
                    var written = change.Cell.Read(); bool restoring = request.Kind == CellConversionKind.RestoreTextFormula;
                    if (!change.After.Matches(written, false, restoring)) throw new InvalidOperationException(change.Cell.Address + " 写入核验失败。");
                    if (restoring) change.After.Formula = written.Formula; // Accept host function/name casing; literal strings remain exact.
                    change.Cell.CheckWritable();
                }
                if (request.Kind == CellConversionKind.RestoreTextFormula)
                {
                    host.RecheckScope();
                    var targets = new List<IConversionCell>(); foreach (var change in changes) if (change.After.IsFormula) targets.Add(change.Cell);
                    if (targets.Count > 0) host.Calculate(targets);
                    foreach (var change in changes)
                    {
                        change.Cell.CheckWritable();
                        if (!change.After.Matches(change.Cell.Read(), false)) throw new InvalidOperationException(change.Cell.Address + " 计算后公式或格式核验失败。");
                    }
                }
                result.Changed = changes.Count; result.Details = "已转换 " + result.Changed + " 个单元格。";
                result.Undo = undo; undo = null;
            }
            catch (Exception error)
            {
                result.Failed = true; result.Changed = 0; result.Details = "转换未完成：" + error.Message;
                var failures = new List<string>();
                for (int i = attempted.Count - 1; i >= 0; i--)
                {
                    var change = attempted[i]; string writeError = "";
                    try { change.Cell.Write(change.Before); } catch (Exception ex) { writeError = ex.Message; }
                    try { if (!change.Before.Matches(change.Cell.Read(), false)) throw new InvalidOperationException("原内容或数字格式未恢复"); }
                    catch (Exception ex) { failures.Add(change.Cell.Address + "\r\n" + change.Before.Describe() + "\r\n" + writeError + "；" + ex.Message); }
                }
                result.RollbackIncomplete = failures.Count > 0;
                if (result.RollbackIncomplete)
                {
                    result.Details += "\r\n以下单元格需手工恢复：\r\n" + string.Join("\r\n", failures);
                    try
                    {
                        Directory.CreateDirectory(recoveryDirectory);
                        result.RecoveryLog = Path.Combine(recoveryDirectory, "ConversionRecovery-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" + Guid.NewGuid().ToString("N") + ".txt");
                        File.WriteAllText(result.RecoveryLog, result.Details, Encoding.UTF8); result.Details += "\r\n恢复日志：" + result.RecoveryLog;
                    }
                    catch (Exception ex) { result.Details += "\r\n恢复日志保存失败，请复制本窗口详情：" + ex.Message; }
                }
                else result.Details += attempted.Count == 0 ? "\r\n本批未写入任何单元格。" : "\r\n本批已尝试的内容及格式均已还原并核对。";
            }
            finally
            {
                if (undo != null) undo.Dispose();
                var cleanup = new List<string>();
                if (captured)
                {
                    try { host.ScreenUpdating = screen; if (host.ScreenUpdating != screen) throw new InvalidOperationException("核验失败"); } catch (Exception ex) { cleanup.Add("屏幕刷新恢复失败：" + ex.Message); }
                    try { host.EnableEvents = events; if (host.EnableEvents != events) throw new InvalidOperationException("核验失败"); } catch (Exception ex) { cleanup.Add("事件恢复失败：" + ex.Message); }
                }
                if (ownsHost)
                    try { host.Dispose(); } catch (Exception ex) { cleanup.Add("临时引用释放失败：" + ex.Message); }
                if (cleanup.Count > 0) { result.Failed = true; result.Details += "\r\n" + string.Join("\r\n", cleanup); }
            }
            return result;
        }
    }
}
