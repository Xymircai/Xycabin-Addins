using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;

namespace Excel_Iterate
{
    // The host returned something other than the arrays and tri-state flags
    // the bulk reader expects (for example a one-dimensional column array of
    // another shape, or a property this WPS build does not implement).
    // Callers catch this and run the original cell-by-cell path instead.
    internal sealed class MigrationBulkUnavailableException : Exception
    {
        internal MigrationBulkUnavailableException(string message) : base(message) { }
    }

    internal sealed class MigrationRangeSnapshot
    {
        internal object[,] Values;
        internal bool[,] IsFormula;
        internal string[,] Formulas;
        internal bool[,] Followers;
        internal readonly List<MigrationArea> Merges = new List<MigrationArea>();
    }

    // Bulk reads for the migration window. Every method either returns data
    // that matches the cell-by-cell reading rules or throws
    // MigrationBulkUnavailableException so the caller can fall back. Blocking
    // problems (array formulas, a merge cut by the area border) are thrown as
    // the same InvalidOperationException messages as the cell-by-cell path.
    internal static class MigrationRangeReader
    {
        private const int MergeCallBudget = 8192;
        private const int FormatCallBudget = 8192;

        private static T Host<T>(Func<T> read)
        {
            try { return read(); }
            catch (OperationCanceledException) { throw; }
            catch (MigrationBulkUnavailableException) { throw; }
            catch (Exception error) { throw new MigrationBulkUnavailableException(error.Message); }
        }

        private static bool? TriState(object value)
        {
            if (value is bool) return (bool)value;
            if (value == null || value is DBNull) return null;
            throw new MigrationBulkUnavailableException("宿主返回了非三态值。");
        }

        private static object[,] Matrix(object raw, int rows, int cols)
        {
            var result = new object[rows, cols];
            if (rows == 1 && cols == 1 && !(raw is Array))
            {
                result[0, 0] = raw is DBNull ? null : raw;
                return result;
            }
            Array array = raw as Array;
            if (array == null) throw new MigrationBulkUnavailableException("整块读取未返回数组。");
            if (array.Rank == 1)
            {
                int length = array.Length, lower = array.GetLowerBound(0);
                if (cols == 1 && length == rows)
                {
                    for (int r = 0; r < rows; r++) result[r, 0] = array.GetValue(lower + r);
                    return result;
                }
                if (rows == 1 && length == cols)
                {
                    for (int c = 0; c < cols; c++) result[0, c] = array.GetValue(lower + c);
                    return result;
                }
                throw new MigrationBulkUnavailableException("整块读取的一维数组形状不符。");
            }
            if (array.Rank != 2) throw new MigrationBulkUnavailableException("整块读取返回了非二维数组。");
            int height = array.GetLength(0), width = array.GetLength(1);
            if (height != rows || width != cols) throw new MigrationBulkUnavailableException("整块读取的数组尺寸不符。");
            int rowLower = array.GetLowerBound(0), columnLower = array.GetLowerBound(1);
            for (int r = 0; r < rows; r++)
                for (int c = 0; c < cols; c++) result[r, c] = array.GetValue(rowLower + r, columnLower + c);
            return result;
        }

        private static object ReadFormulas(object range)
        {
            dynamic r = range;
            try { return r.Formula2; }
            catch (Exception error)
            {
                if (!ComFormulaHost.Missing(error)) throw;
                return r.Formula;
            }
        }

        private static MigrationArea ReadArea(object value)
        {
            using (var bag = new ComBag())
            {
                dynamic range = bag.Own(value);
                dynamic rows = bag.Own(range.Rows), columns = bag.Own(range.Columns);
                return new MigrationArea { Row = Convert.ToInt32(range.Row), Column = Convert.ToInt32(range.Column), Rows = Convert.ToInt32(rows.Count), Columns = Convert.ToInt32(columns.Count) };
            }
        }

        // True when every external link target currently exists on disk. A
        // workbook with a missing link may return corrupted multi-cell arrays
        // in the same WPS session, so it keeps the reliable cell-by-cell path.
        internal static bool LinksHealthy(IEnumerable<string> links)
        {
            if (links == null) return false;
            foreach (string path in links)
            {
                try { if (!File.Exists(path)) return false; }
                catch { return false; }
            }
            return true;
        }

        internal static void RejectArrays(object sheet, MigrationArea area, CancellationToken cancellation = default(CancellationToken))
        {
            cancellation.ThrowIfCancellationRequested();
            using (var bag = new ComBag())
            {
                dynamic range = bag.Own(((dynamic)sheet).Range[area.Address]);
                bool? array = ReadFlag(range, "HasArray", true);
                if (array == null)
                {
                    // Some hosts return DBNull for a multi-column range; check
                    // one column at a time, where the scalar bool is reliable.
                    for (int c = 0; c < area.Columns; c++)
                    {
                        cancellation.ThrowIfCancellationRequested();
                        MigrationArea column = new MigrationArea { Row = area.Row, Column = area.Column + c, Rows = area.Rows, Columns = 1 };
                        using (var one = new ComBag())
                        {
                            dynamic piece = one.Own(((dynamic)sheet).Range[column.Address]);
                            bool? part = ReadFlag(piece, "HasArray", true);
                            if (part == null) throw new MigrationBulkUnavailableException("区域数组状态无法识别，回退逐格核对。");
                            if (part == true) throw new InvalidOperationException("区域包含数组公式。");
                        }
                    }
                    array = false;
                }
                if (array == true) throw new InvalidOperationException("区域包含数组公式。");
                bool? spill = ReadFlag(range, "HasSpill", false);
                if (spill == null)
                {
                    for (int c = 0; c < area.Columns; c++)
                    {
                        cancellation.ThrowIfCancellationRequested();
                        MigrationArea column = new MigrationArea { Row = area.Row, Column = area.Column + c, Rows = area.Rows, Columns = 1 };
                        using (var one = new ComBag())
                        {
                            dynamic piece = one.Own(((dynamic)sheet).Range[column.Address]);
                            bool? part = ReadFlag(piece, "HasSpill", false);
                            if (part == null) throw new MigrationBulkUnavailableException("区域溢出状态无法识别，回退逐格核对。");
                            if (part == true) throw new InvalidOperationException("区域包含动态溢出公式。");
                        }
                    }
                    return;
                }
                if (spill == true) throw new InvalidOperationException("区域包含动态溢出公式。");
            }
        }

        // true/false when the host reports a bool, null when it reports DBNull;
        // a property the host does not implement is treated as false when
        // allowed (HasSpill on older builds), otherwise the bulk path backs off.
        private static bool? ReadFlag(object range, string name, bool required)
        {
            object value;
            try
            {
                if (name == "HasArray") value = ((dynamic)range).HasArray;
                else value = ((dynamic)range).HasSpill;
            }
            catch (Exception error)
            {
                if (!required && ComFormulaHost.Missing(error)) return false;
                if (ComFormulaHost.Missing(error)) throw new MigrationBulkUnavailableException("宿主不提供 " + name + "。");
                throw new MigrationBulkUnavailableException(error.Message);
            }
            if (value is bool) return (bool)value;
            if (value == null || value is DBNull) return null;
            throw new MigrationBulkUnavailableException("宿主返回了非布尔 " + name + "。");
        }

        internal static MigrationRangeSnapshot Read(object sheet, MigrationArea area, bool needFormulaMask, bool needFormulaText, CancellationToken cancellation = default(CancellationToken))
        {
            cancellation.ThrowIfCancellationRequested();
            var snapshot = NewSnapshot(area, needFormulaMask, needFormulaText);
            using (var bag = new ComBag())
            {
                dynamic range = bag.Own(((dynamic)sheet).Range[area.Address]);
                object rawValues = Host(delegate { return (object)range.Value2; });
                snapshot.Values = Matrix(rawValues, area.Rows, area.Columns);
                if (needFormulaMask)
                {
                    cancellation.ThrowIfCancellationRequested();
                    object rawFormulas = Host(delegate { return ReadFormulas((object)range); });
                    object[,] formulas = Matrix(rawFormulas, area.Rows, area.Columns);
                    FillFormulaMask(sheet, area, snapshot.Values, formulas, needFormulaText, snapshot.IsFormula, snapshot.Formulas, cancellation);
                }
                ReadMerges(sheet, area, (object)range, snapshot, cancellation);
            }
            return snapshot;
        }

        // Merged areas and followers only: the value/formula arrays are not
        // read, so workbooks with stale external links keep the fast paste-link
        // precheck (their multi-cell value arrays may be unreliable in WPS).
        internal static MigrationRangeSnapshot ReadMergesOnly(object sheet, MigrationArea area, CancellationToken cancellation = default(CancellationToken))
        {
            cancellation.ThrowIfCancellationRequested();
            var snapshot = NewSnapshot(area, false, false);
            using (var bag = new ComBag())
            {
                dynamic range = bag.Own(((dynamic)sheet).Range[area.Address]);
                ReadMerges(sheet, area, (object)range, snapshot, cancellation);
            }
            return snapshot;
        }

        private static MigrationRangeSnapshot NewSnapshot(MigrationArea area, bool needFormulaMask, bool needFormulaText)
        {
            return new MigrationRangeSnapshot
            {
                Values = needFormulaMask ? new object[area.Rows, area.Columns] : null,
                IsFormula = new bool[area.Rows, area.Columns],
                Formulas = needFormulaText ? new string[area.Rows, area.Columns] : null,
                Followers = new bool[area.Rows, area.Columns]
            };
        }

        private static void FillFormulaMask(object sheet, MigrationArea area, object[,] values, object[,] formulas, bool needFormulaText, bool[,] mask, string[,] texts, CancellationToken cancellation)
        {
            for (int r = 0; r < area.Rows; r++)
            {
                if ((r & 63) == 0) cancellation.ThrowIfCancellationRequested();
                for (int c = 0; c < area.Columns; c++)
                {
                    string text = formulas[r, c] as string;
                    bool candidate = text != null && text.StartsWith("=", StringComparison.Ordinal);
                    if (candidate)
                    {
                        // Formula arrays also return text constants as
                        // strings. A constant that starts with '=' has a
                        // string value starting with '=' too; confirm only
                        // those rare cells with single-cell HasFormula.
                        string valueText = values[r, c] as string;
                        if (valueText != null && valueText.StartsWith("=", StringComparison.Ordinal))
                        {
                            cancellation.ThrowIfCancellationRequested();
                            int row = area.Row + r, column = area.Column + c;
                            candidate = Host(delegate
                            {
                                using (var one = new ComBag())
                                {
                                    dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(row, column)]);
                                    return ComFormulaHost.Boolean(cell.HasFormula, "HasFormula");
                                }
                            });
                        }
                    }
                    mask[r, c] = candidate;
                    if (candidate && needFormulaText) texts[r, c] = text;
                }
            }
        }

        // Non-empty cell count through WorksheetFunction.CountA (one call),
        // independent of multi-cell value arrays. Followers of merged areas are
        // excluded by subtracting their own CountA when asked.
        internal static int CountNonEmpty(object app, object sheet, MigrationArea area, MigrationRangeSnapshot snapshot, bool excludeFollowers, CancellationToken cancellation = default(CancellationToken))
        {
            cancellation.ThrowIfCancellationRequested();
            using (var bag = new ComBag())
            {
                dynamic range = bag.Own(((dynamic)sheet).Range[area.Address]);
                int total = Host(delegate { return Convert.ToInt32(((dynamic)app).WorksheetFunction.CountA((object)range)); });
                if (excludeFollowers)
                    foreach (MigrationArea merge in snapshot.Merges)
                        for (int r = 0; r < merge.Rows; r++)
                        {
                            cancellation.ThrowIfCancellationRequested();
                            int firstColumn = r == 0 ? 1 : 0;
                            if (firstColumn >= merge.Columns) continue;
                            string from = CellAddress.Name(merge.Row + r, merge.Column + firstColumn), to = CellAddress.Name(merge.Row + r, merge.Column + merge.Columns - 1);
                            total -= Host(delegate
                            {
                                using (var one = new ComBag())
                                {
                                    dynamic part = one.Own(((dynamic)sheet).Range[from == to ? from : from + ":" + to]);
                                    return Convert.ToInt32(((dynamic)app).WorksheetFunction.CountA((object)part));
                                }
                            });
                        }
                return total;
            }
        }

        // Formula cells excluding merged followers: SpecialCells(xlCellTypeFormulas)
        // returns the ranges directly; if that is unavailable the formula array
        // is used only for this statistic, so a stale-link read cannot corrupt
        // any written data or the empty-source decision.
        internal static int CountFormulas(object sheet, MigrationArea area, MigrationRangeSnapshot snapshot, CancellationToken cancellation = default(CancellationToken))
        {
            cancellation.ThrowIfCancellationRequested();
            try
            {
                using (var bag = new ComBag())
                {
                    dynamic range = bag.Own(((dynamic)sheet).Range[area.Address]);
                    object raw = Host(delegate { return (object)range.SpecialCells(-4123); });
                    var mask = new bool[area.Rows, area.Columns];
                    using (var refs = new ComBag())
                    {
                        dynamic special = refs.Own(raw);
                        dynamic areas = refs.Own(special.Areas);
                        int count = Convert.ToInt32(areas.Count);
                        for (int i = 1; i <= count; i++) using (var one = new ComBag())
                        {
                            if ((i & 31) == 0) cancellation.ThrowIfCancellationRequested();
                            dynamic piece = one.Own(MergeWorkbookGateway.GetItem((object)areas, i));
                            MigrationArea part = ReadArea((object)piece);
                            int top = Math.Max(part.Row, area.Row), left = Math.Max(part.Column, area.Column);
                            int bottom = Math.Min(part.Row + part.Rows - 1, area.Row + area.Rows - 1), right = Math.Min(part.Column + part.Columns - 1, area.Column + area.Columns - 1);
                            for (int r = top; r <= bottom; r++) for (int c = left; c <= right; c++) mask[r - area.Row, c - area.Column] = true;
                        }
                    }
                    int total = 0;
                    for (int r = 0; r < area.Rows; r++) for (int c = 0; c < area.Columns; c++) if (mask[r, c] && !snapshot.Followers[r, c]) total++;
                    return total;
                }
            }
            catch (MigrationBulkUnavailableException) { return CountFormulasFromMatrix(sheet, area, snapshot, cancellation); }
        }

        private static int CountFormulasFromMatrix(object sheet, MigrationArea area, MigrationRangeSnapshot snapshot, CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            using (var bag = new ComBag())
            {
                dynamic range = bag.Own(((dynamic)sheet).Range[area.Address]);
                object rawValues = Host(delegate { return (object)range.Value2; });
                object[,] values = Matrix(rawValues, area.Rows, area.Columns);
                object rawFormulas = Host(delegate { return ReadFormulas((object)range); });
                object[,] formulas = Matrix(rawFormulas, area.Rows, area.Columns);
                var mask = new bool[area.Rows, area.Columns];
                FillFormulaMask(sheet, area, values, formulas, false, mask, null, cancellation);
                int total = 0;
                for (int r = 0; r < area.Rows; r++) for (int c = 0; c < area.Columns; c++) if (mask[r, c] && !snapshot.Followers[r, c]) total++;
                return total;
            }
        }

        private static void ReadMerges(object sheet, MigrationArea area, object range, MigrationRangeSnapshot snapshot, CancellationToken cancellation)
        {
            var found = new Dictionary<string, MigrationArea>(StringComparer.Ordinal);
            MigrationArea offending = null;
            int calls = 0;
            var pending = new Stack<MigrationArea>();
            pending.Push(area);
            while (pending.Count > 0)
            {
                cancellation.ThrowIfCancellationRequested();
                MigrationArea sub = pending.Pop();
                if (++calls > MergeCallBudget) throw new MigrationBulkUnavailableException("合并区过多，回退逐格核对。");
                object state;
                if (sub.Address == area.Address) state = Host(delegate { return (object)((dynamic)range).MergeCells; });
                else state = Host(delegate
                {
                    using (var bag = new ComBag())
                    {
                        dynamic piece = bag.Own(((dynamic)sheet).Range[sub.Address]);
                        return (object)piece.MergeCells;
                    }
                });
                bool? merged = TriState(state);
                if (merged == false) continue;
                if (merged == true || (sub.Rows == 1 && sub.Columns == 1))
                {
                    if (merged == null) throw new MigrationBulkUnavailableException("单格合并状态无法识别。");
                    // Query MergeArea on the single top-left cell: in WPS/Excel,
                    // a range covering adjacent merges returns MergeCells==true
                    // while multi-cell MergeArea throws or drops the other merges.
                    MigrationArea merge = Host(delegate
                    {
                        using (var bag = new ComBag())
                        {
                            dynamic topLeft = bag.Own(((dynamic)sheet).Range[CellAddress.Name(sub.Row, sub.Column)]);
                            dynamic mergedArea = bag.Own(topLeft.MergeArea);
                            return ReadArea(mergedArea);
                        }
                    });
                    if (merge.Row > sub.Row || merge.Column > sub.Column ||
                        merge.Row + merge.Rows <= sub.Row || merge.Column + merge.Columns <= sub.Column)
                        throw new MigrationBulkUnavailableException("合并区域坐标异常。");
                    if (!area.Contains(merge))
                    {
                        if (offending == null || merge.Row < offending.Row || (merge.Row == offending.Row && merge.Column < offending.Column)) offending = merge;
                    }
                    else if (!found.ContainsKey(merge.Address))
                    {
                        found[merge.Address] = merge;
                        for (int r = 0; r < merge.Rows; r++)
                            for (int c = 0; c < merge.Columns; c++)
                            {
                                if (r == 0 && c == 0) continue;
                                snapshot.Followers[merge.Row + r - area.Row, merge.Column + c - area.Column] = true;
                            }
                    }
                    if (!merge.Contains(sub))
                    {
                        int subEndRow = sub.Row + sub.Rows - 1, subEndCol = sub.Column + sub.Columns - 1;
                        int coverEndRow = Math.Min(subEndRow, merge.Row + merge.Rows - 1);
                        int coverEndCol = Math.Min(subEndCol, merge.Column + merge.Columns - 1);
                        if (coverEndCol < subEndCol)
                            pending.Push(new MigrationArea { Row = sub.Row, Column = coverEndCol + 1, Rows = coverEndRow - sub.Row + 1, Columns = subEndCol - coverEndCol });
                        if (coverEndRow < subEndRow)
                            pending.Push(new MigrationArea { Row = coverEndRow + 1, Column = sub.Column, Rows = subEndRow - coverEndRow, Columns = sub.Columns });
                    }
                    continue;
                }
                // Mixed range: split along its longer side until the merged
                // pieces or unmerged rectangles can be told apart.
                if (sub.Rows >= sub.Columns && sub.Rows > 1)
                {
                    int top = sub.Rows / 2;
                    pending.Push(new MigrationArea { Row = sub.Row, Column = sub.Column, Rows = top, Columns = sub.Columns });
                    pending.Push(new MigrationArea { Row = sub.Row + top, Column = sub.Column, Rows = sub.Rows - top, Columns = sub.Columns });
                }
                else if (sub.Columns > 1)
                {
                    int left = sub.Columns / 2;
                    pending.Push(new MigrationArea { Row = sub.Row, Column = sub.Column, Rows = sub.Rows, Columns = left });
                    pending.Push(new MigrationArea { Row = sub.Row, Column = sub.Column + left, Rows = sub.Rows, Columns = sub.Columns - left });
                }
            }
            if (offending != null) throw new InvalidOperationException("区域边界切断合并单元格：" + offending.Address);
            var merges = new List<MigrationArea>(found.Values);
            merges.Sort(delegate(MigrationArea a, MigrationArea b)
            {
                if (a.Row != b.Row) return a.Row.CompareTo(b.Row);
                return a.Column.CompareTo(b.Column);
            });
            snapshot.Merges.AddRange(merges);
        }

        // Read row heights via tri-state range bisection (most audit sheets have
        // long runs of uniform row height, cutting thousands of COM calls to ~200).
        internal static double[] ReadRowHeights(object sheet, MigrationArea area, CancellationToken cancellation = default(CancellationToken))
        {
            var heights = new double[area.Rows];
            var pending = new Stack<KeyValuePair<int, int>>();
            pending.Push(new KeyValuePair<int, int>(0, area.Rows));
            while (pending.Count > 0)
            {
                cancellation.ThrowIfCancellationRequested();
                var seg = pending.Pop();
                int start = seg.Key, count = seg.Value;
                string from = CellAddress.Name(area.Row + start, area.Column);
                string address = count == 1 ? from : from + ":" + CellAddress.Name(area.Row + start + count - 1, area.Column);
                object raw = Host(delegate
                {
                    using (var bag = new ComBag())
                    {
                        dynamic piece = bag.Own(((dynamic)sheet).Range[address]);
                        return (object)piece.RowHeight;
                    }
                });
                if (raw != null && !(raw is DBNull))
                {
                    double height = Convert.ToDouble(raw);
                    for (int i = 0; i < count; i++) heights[start + i] = height;
                    continue;
                }
                if (count == 1) throw new MigrationBulkUnavailableException("单行行高无法识别。");
                int top = count / 2;
                pending.Push(new KeyValuePair<int, int>(start + top, count - top));
                pending.Push(new KeyValuePair<int, int>(start, top));
            }
            return heights;
        }

        internal static double[] ReadColumnWidths(object sheet, MigrationArea area, CancellationToken cancellation = default(CancellationToken))
        {
            var widths = new double[area.Columns];
            for (int c = 0; c < area.Columns; c++)
            {
                cancellation.ThrowIfCancellationRequested();
                int column = area.Column + c;
                widths[c] = Host(delegate
                {
                    using (var bag = new ComBag())
                    {
                        dynamic cell = bag.Own(((dynamic)sheet).Range[CellAddress.Name(area.Row, column)]);
                        return Convert.ToDouble(cell.ColumnWidth);
                    }
                });
            }
            return widths;
        }

        // Offsets (row * columns + column) of target cells whose number
        // format is "@": a formula assigned to them is stored as text by WPS
        // unless the format is switched to General first, as WriteCell does.
        internal static List<int> TextFormatCells(object sheet, MigrationArea area, CancellationToken cancellation = default(CancellationToken))
        {
            var result = new List<int>();
            int calls = 0;
            var pending = new Stack<MigrationArea>();
            pending.Push(area);
            while (pending.Count > 0)
            {
                cancellation.ThrowIfCancellationRequested();
                MigrationArea sub = pending.Pop();
                if (++calls > FormatCallBudget) throw new MigrationBulkUnavailableException("格式不一的区域过大，回退逐格写入。");
                object format = Host(delegate
                {
                    using (var bag = new ComBag())
                    {
                        dynamic piece = bag.Own(((dynamic)sheet).Range[sub.Address]);
                        return (object)piece.NumberFormat;
                    }
                });
                string text = format as string;
                if (text != null)
                {
                    if (text.Length == 0) throw new MigrationBulkUnavailableException("数字格式为空，回退逐格写入。");
                    if (text == "@")
                        for (int r = 0; r < sub.Rows; r++)
                            for (int c = 0; c < sub.Columns; c++)
                                result.Add((sub.Row + r - area.Row) * area.Columns + sub.Column + c - area.Column);
                    continue;
                }
                if (format != null && !(format is DBNull)) throw new MigrationBulkUnavailableException("数字格式返回值无法识别。");
                if (sub.Rows == 1 && sub.Columns == 1) throw new MigrationBulkUnavailableException("单格数字格式无法识别。");
                // Split columns first because spreadsheet formats are typically uniform per column.
                if (sub.Columns > 1)
                {
                    int left = sub.Columns / 2;
                    pending.Push(new MigrationArea { Row = sub.Row, Column = sub.Column + left, Rows = sub.Rows, Columns = sub.Columns - left });
                    pending.Push(new MigrationArea { Row = sub.Row, Column = sub.Column, Rows = sub.Rows, Columns = left });
                }
                else
                {
                    int top = sub.Rows / 2;
                    pending.Push(new MigrationArea { Row = sub.Row + top, Column = sub.Column, Rows = sub.Rows - top, Columns = sub.Columns });
                    pending.Push(new MigrationArea { Row = sub.Row, Column = sub.Column, Rows = top, Columns = sub.Columns });
                }
            }
            result.Sort();
            return result;
        }
    }
}
