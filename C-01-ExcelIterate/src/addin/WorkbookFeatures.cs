using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class ComBag : IDisposable
    {
        private readonly List<object> references = new List<object>();
        internal object Own(object value) { if (value != null) references.Add(value); return value; }

        /// <summary>
        /// 把引用移出本袋：调用方将长期持有它，本袋 Dispose 时不得 Release。
        /// 用于「方法内取到、但要返回给上层继续用」的 COM 引用（Workbook / Worksheet）。
        /// 少了这一步，返回的引用会在 using 结束时被 Release，之后再碰就是
        /// “COM 对象与其基础 RCW 分开后就不能再使用”。
        /// </summary>
        internal object Detach(object value)
        {
            if (value != null)
                for (int i = references.Count - 1; i >= 0; i--)
                    if (ReferenceEquals(references[i], value)) { references.RemoveAt(i); break; }
            return value;
        }

        public void Dispose()
        {
            List<string> errors = new List<string>();
            for (int i = references.Count - 1; i >= 0; i--)
                try { if (Marshal.IsComObject(references[i])) Marshal.ReleaseComObject(references[i]); } catch (Exception ex) { errors.Add(ex.Message); }
            references.Clear();
            if (errors.Count != 0) throw new InvalidOperationException("引用释放失败：" + string.Join("；", errors));
        }
    }
    internal sealed class HostQuiet : IDisposable
    {
        private readonly object app;
        private readonly bool events, screen;
        private bool disposed;
        internal HostQuiet(object application)
        {
            app = application;
            events = ComFormulaHost.Boolean(((dynamic)app).EnableEvents, "EnableEvents");
            screen = ComFormulaHost.Boolean(((dynamic)app).ScreenUpdating, "ScreenUpdating");
            try { ((dynamic)app).EnableEvents = false; ((dynamic)app).ScreenUpdating = false;
                if (ComFormulaHost.Boolean(((dynamic)app).EnableEvents, "EnableEvents") || ComFormulaHost.Boolean(((dynamic)app).ScreenUpdating, "ScreenUpdating")) throw new InvalidOperationException("宿主未接受暂停事件或刷新。"); }
            catch { Dispose(); throw; }
        }
        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            List<string> errors = new List<string>();
            try { ((dynamic)app).ScreenUpdating = screen; if (ComFormulaHost.Boolean(((dynamic)app).ScreenUpdating, "ScreenUpdating") != screen) throw new Exception("读回不一致"); } catch (Exception ex) { errors.Add("刷新恢复：" + ex.Message); }
            try { ((dynamic)app).EnableEvents = events; if (ComFormulaHost.Boolean(((dynamic)app).EnableEvents, "EnableEvents") != events) throw new Exception("读回不一致"); } catch (Exception ex) { errors.Add("事件恢复：" + ex.Message); }
            if (errors.Count != 0) throw new InvalidOperationException(string.Join("；", errors));
        }
    }
    internal static class WorkbookUi
    {
        // 「最适应列宽」：宿主 AutoFit 会加单元格内边距并把宽度向上取整到字符
        // 单位，长文本右侧因此留白。这里把 build/<batch>/measure-columnwidth.ps1
        // 的量化方法直接做进加载项：逐列观测宿主 AutoFit 的像素留白
        // (columnPx - maxPx)、真实 DPI 与 255 上限，再按实际渲染文字宽回写。
        // 脚本产出的 matrix.csv / analysis.md 只用于复核，不再是运行前提。
        internal static bool PreciseWidthEnabled = true;
        internal static double PreciseMarginPixels = 8.0;
        internal static double MinimumMarginPixels = 4.0;
        internal static double ArrowPixels = 0.0;
        internal static Func<object, double> HostUnitPoints = null;
        internal static Func<string, double, bool, double> MeasureTextPixels = null;
        internal static Func<double> HostDpi = null;
        internal static Func<object, double> HostColumnPoints = null;
        internal static void ResetWidthFitSeams()
        {
            PreciseWidthEnabled = true; PreciseMarginPixels = 8.0;
            MinimumMarginPixels = 4.0; ArrowPixels = 0.0;
            HostUnitPoints = null; MeasureTextPixels = null;
            HostDpi = null; HostColumnPoints = null;
        }
        private static double DefaultHostUnitPoints(object columnRange)
        {
            dynamic column = columnRange;
            double units = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
            double points = Convert.ToDouble(column.Width, CultureInfo.InvariantCulture);
            if (units <= 0 || points <= 0) throw new InvalidOperationException("无法标定输出列宽单位。");
            return points / units;
        }
        // Read the real host font size instead of assuming 10 pt: FitOutput is
        // also used by callers whose headers use a larger font.
        private static double CellFontSize(object sheet, int row, int column, double fallback)
        {
            try
            {
                using (ComBag one = new ComBag())
                {
                    dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(row, column)]);
                    dynamic font = one.Own(cell.Font);
                    double size = Convert.ToDouble((object)font.Size, CultureInfo.InvariantCulture);
                    return size > 0 && size < 200 ? size : fallback;
                }
            }
            catch { return fallback; }
        }
        private static double DefaultMeasureTextPixels(string text, double size, bool bold)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            using (Bitmap bitmap = new Bitmap(1, 1))
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (Font font = new Font("Microsoft YaHei UI", (float)size,
                bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Point))
                return TextRenderer.MeasureText(graphics, text, font, Size.Empty,
                    TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width;
        }
        // measure-columnwidth.ps1 converts the host column width with
        // columnPx = Range.Width(points) * dpi / 72. Same conversion here.
        private static double DefaultHostDpi()
        {
            using (Bitmap bitmap = new Bitmap(1, 1))
            using (Graphics graphics = Graphics.FromImage(bitmap))
                return graphics.DpiX > 0 ? graphics.DpiX : 96.0;
        }
        private static double DefaultHostColumnPoints(object columnRange)
        {
            return Convert.ToDouble(((dynamic)columnRange).Width, CultureInfo.InvariantCulture);
        }
        // Script rule: pick the smallest observed marginPx that still shows
        // noTrunc=true, plus 2 px, bounded by the conservative default and a
        // hard floor. Offline fixtures and hosts that expose no Range.Width
        // produce no observation, so the verified default is kept unchanged.
        private static double BestFitMarginPixels(double[] observed)
        {
            double smallest = double.PositiveInfinity;
            for (int i = 0; i < observed.Length; i++)
                if (!double.IsNaN(observed[i]) && observed[i] >= 0 && observed[i] < smallest)
                    smallest = observed[i];
            if (double.IsInfinity(smallest)) return PreciseMarginPixels;
            return Math.Min(PreciseMarginPixels,
                Math.Max(MinimumMarginPixels, smallest + 2.0));
        }
        // One target ColumnWidth per output column, or null when the host cannot
        // be measured. Any failure silently falls back to the host AutoFit result.
        // The observation loop mirrors measure-columnwidth.ps1: per column it
        // reads unitPoints, host pixel width, hit255 and the AutoFit padding.
        private static double[] PreciseTargets(object sheet, object output, int startColumn, int columns, int rows)
        {
            try
            {
                Array data = ((dynamic)output).Value2 as Array;
                if (data == null || data.Rank != 2) return null;
                double dpi = HostDpi != null ? HostDpi() : DefaultHostDpi();
                if (dpi <= 0 || double.IsNaN(dpi) || double.IsInfinity(dpi)) return null;
                bool hasFilter = false;
                try { hasFilter = ComFormulaHost.Boolean(((dynamic)sheet).AutoFilterMode, "AutoFilterMode"); } catch { }
                double[] targets = new double[columns];
                double[] maxWidths = new double[columns];
                double[] units = new double[columns];
                double[] observed = new double[columns];
                for (int i = 0; i < columns; i++)
                {
                    int column = startColumn + i;
                    targets[i] = 255; maxWidths[i] = -1; observed[i] = double.NaN;
                    string format = null;
                    try
                    {
                        using (ComBag one = new ComBag())
                        {
                            object body = one.Own(((dynamic)sheet).Range[CellAddress.Name(2, column) + ":" + CellAddress.Name(Math.Max(2, rows), column)]);
                            format = Convert.ToString(((dynamic)body).NumberFormat, CultureInfo.InvariantCulture);
                        }
                    }
                    catch { }
                    if (!string.IsNullOrEmpty(format) && format != "@" && format != "General")
                        continue; // numeric/accounting columns keep the host AutoFit width
                    double headerSize = CellFontSize(sheet, 1, column, 10);
                    double bodySize = rows > 1 ? CellFontSize(sheet, 2, column, headerSize) : headerSize;
                    double maxPixels = 0;
                    for (int r = 1; r <= rows; r++)
                    {
                        object value = data.GetValue(data.GetLowerBound(0) + r - 1, data.GetLowerBound(1) + i);
                        string text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
                        double size = r == 1 ? headerSize : bodySize;
                        double pixels = MeasureTextPixels != null
                            ? MeasureTextPixels(text, size, r == 1)
                            : DefaultMeasureTextPixels(text, size, r == 1);
                        if (pixels > maxPixels) maxPixels = pixels;
                    }
                    maxWidths[i] = maxPixels;
                    using (ComBag one = new ComBag())
                    {
                        object firstColumn = one.Own(((dynamic)sheet).Range[CellAddress.Name(1, column)]);
                        units[i] = HostUnitPoints != null ? HostUnitPoints(firstColumn) : DefaultHostUnitPoints(firstColumn);
                        // columnPx = Width(points) * dpi / 72; marginPx = columnPx - maxPx.
                        // Capped columns are excluded: their AutoFit width is clipped.
                        try
                        {
                            double hostWidth = Convert.ToDouble(((dynamic)firstColumn).ColumnWidth, CultureInfo.InvariantCulture);
                            double points = HostColumnPoints != null ? HostColumnPoints(firstColumn) : DefaultHostColumnPoints(firstColumn);
                            if (points > 0 && hostWidth > 0 && hostWidth < 255)
                                observed[i] = points * dpi / 72.0 - maxPixels;
                        }
                        catch { observed[i] = double.NaN; }
                    }
                }
                double margin = BestFitMarginPixels(observed);
                for (int i = 0; i < columns; i++)
                {
                    if (maxWidths[i] < 0) { targets[i] = 255; continue; }
                    if (units[i] <= 0 || double.IsNaN(units[i]) || double.IsInfinity(units[i])) return null;
                    double need = maxWidths[i] + margin + (hasFilter ? ArrowPixels : 0);
                    double width = need * 72.0 / dpi / units[i];
                    targets[i] = Math.Min(255, Math.Max(1, width));
                }
                return targets;
            }
            catch { return null; }
        }
        internal static string Quote(string name) { return "'" + name.Replace("'", "''") + "'"; }
        internal static string UniqueName(string basis, IEnumerable<string> existing)
        {
            HashSet<string> names = new HashSet<string>(existing, StringComparer.OrdinalIgnoreCase);
            if (!names.Contains(basis)) return basis;
            for (int i = 2; ; i++) { string suffix = "(" + i + ")"; string name = basis.Substring(0, Math.Min(basis.Length, 31 - suffix.Length)) + suffix; if (!names.Contains(name)) return name; }
        }
        internal static object NewSheet(object workbook, string basis, ComBag bag, bool first)
        {
            if (ComFormulaHost.Boolean(((dynamic)workbook).ProtectStructure, "ProtectStructure")) throw new InvalidOperationException("工作簿结构受到保护，不能新增工作表。");
            dynamic sheets = bag.Own(((dynamic)workbook).Sheets); List<string> names = new List<string>();
            for (int i = 1; i <= Convert.ToInt32(sheets.Count); i++) { using (ComBag item = new ComBag()) { dynamic s = item.Own(sheets.Item(i)); names.Add((string)s.Name); } }
            dynamic worksheets = bag.Own(((dynamic)workbook).Worksheets);
            object anchor = bag.Own(sheets.Item(first ? 1 : Convert.ToInt32(sheets.Count)));
            dynamic result = bag.Own(first ? worksheets.Add(anchor, Type.Missing, 1, Type.Missing) : worksheets.Add(Type.Missing, anchor, 1, Type.Missing));
            try { result.Name = UniqueName(basis, names); return result; }
            catch { object app = bag.Own(((dynamic)workbook).Application); DeleteSheet(app, (object)result); throw; }
        }
        internal static void DeleteSheet(object app, object sheet)
        {
            bool alerts = ComFormulaHost.Boolean(((dynamic)app).DisplayAlerts, "DisplayAlerts");
            try { ((dynamic)app).DisplayAlerts = false; ((dynamic)sheet).Delete(); }
            finally { ((dynamic)app).DisplayAlerts = alerts; }
        }
        internal static void StyleHeader(object sheet, int startColumn, int columns)
        { StyleHeader(sheet, 1, startColumn, columns); }

        /// <summary>表头行样式（row 为表头所在行，抵消分录可从任意起始单元格写起）。</summary>
        internal static void StyleHeader(object sheet, int row, int startColumn, int columns)
        {
            using (ComBag bag = new ComBag())
            {
                string first = CellAddress.Name(row, startColumn);
                string last = CellAddress.Name(row, startColumn + columns - 1);
                dynamic header = bag.Own(((dynamic)sheet).Range[first + ":" + last]);
                dynamic headFont = bag.Own(header.Font), fill = bag.Own(header.Interior);
                headFont.Bold = true; headFont.Color = 0x473224; fill.Color = 0xFBEFF0; header.RowHeight = 26;
                header.HorizontalAlignment = -4108; header.VerticalAlignment = -4108; header.WrapText = false;
            }
        }
        internal static void Center(object range)
        {
            ((dynamic)range).HorizontalAlignment = -4108;
            ((dynamic)range).VerticalAlignment = -4108;
        }
        private static bool PositiveHeight(object value)
        {
            if (value == null) return false;
            double height = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            return !double.IsNaN(height) && !double.IsInfinity(height) && height > 0;
        }
        // Hidden rows can report zero rather than their latent stored height.
        // The caller owns the row reference and has already captured Hidden.
        internal static object ReadRowHeight(object row, bool hidden)
        {
            object height = ((dynamic)row).RowHeight;
            if (PositiveHeight(height)) return height;
            if (!hidden) throw new InvalidOperationException("无法读取有效行高，未开始格式适配。");
            Exception failure = null;
            try
            {
                ((dynamic)row).Hidden = false;
                if (ComFormulaHost.Boolean(((dynamic)row).Hidden, "Hidden")) throw new InvalidOperationException("宿主未接受临时显露输出行。");
                height = ((dynamic)row).RowHeight;
                if (!PositiveHeight(height)) throw new InvalidOperationException("临时显露后仍无法读取有效行高。");
            }
            catch (Exception ex) { failure = ex; }
            finally
            {
                try
                {
                    ((dynamic)row).Hidden = true;
                    if (!ComFormulaHost.Boolean(((dynamic)row).Hidden, "Hidden")) throw new InvalidOperationException("隐藏状态读回不一致");
                }
                catch (Exception ex) { throw new InvalidOperationException("读取隐藏行高后未能恢复原隐藏状态：" + ex.Message + (failure == null ? "" : "；原始失败：" + failure.Message), failure ?? ex); }
            }
            if (failure != null) throw new InvalidOperationException("读取隐藏行高失败：" + failure.Message, failure);
            return height;
        }
        internal static void ClearSheet(object sheet)
        {
            using (ComBag bag = new ComBag())
            {
                try { ((dynamic)sheet).AutoFilterMode = false; } catch {}
                dynamic cells = bag.Own(((dynamic)sheet).Cells); cells.Clear();
            }
        }
        internal static object EnsureSheet(object workbook, string basis, ComBag bag, bool first)
        {
            dynamic worksheets = bag.Own(((dynamic)workbook).Worksheets);
            for (int i = 1; i <= Convert.ToInt32(worksheets.Count); i++)
            {
                dynamic existing = bag.Own(worksheets.Item(i));
                if (string.Equals(Convert.ToString(existing.Name), basis, StringComparison.OrdinalIgnoreCase))
                {
                    ClearSheet((object)existing);
                    return existing;
                }
            }
            return NewSheet(workbook, basis, bag, first);
        }
        internal static void StyleTable(object sheet, int columns, int rows)
        {
            using (ComBag bag = new ComBag())
            {
                string last = CellAddress.Name(1, columns).TrimEnd('1');
                dynamic data = bag.Own(((dynamic)sheet).Range["A1:" + last + Math.Max(1, rows)]);
                dynamic font = bag.Own(data.Font); font.Name = "Microsoft YaHei UI"; font.Size = 10;
            }
            StyleHeader(sheet, 1, columns);
        }
        // Fits only the product-owned output rectangle, after values, number
        // formats, hyperlinks and fonts are final. Hidden rows are temporarily
        // exposed for measurement without changing the filter or its criteria.
        internal static void FitOutput(object sheet, int startColumn, int columns, int rows)
        {
            if (startColumn < 1 || columns < 1 || rows < 1) throw new ArgumentOutOfRangeException("输出区域必须包含表头。");
            using (ComBag bag = new ComBag())
            {
                string address = CellAddress.Name(1, startColumn) + ":" + CellAddress.Name(rows, startColumn + columns - 1);
                dynamic output = bag.Own(((dynamic)sheet).Range[address]);
                // Complete all snapshots before changing visibility or formats.
                var before = new OutputFormatSnapshot(sheet, (object)output, startColumn, columns, rows);
                Exception failure = null;
                var restoration = new List<string>();
                try
                {
                    try
                    {
                    foreach (int r in before.HiddenRows) using (ComBag one = new ComBag())
                    {
                        dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(r, startColumn)]);
                        dynamic row = one.Own(cell.EntireRow); row.Hidden = false;
                        if (ComFormulaHost.Boolean((object)row.Hidden, "Hidden")) throw new InvalidOperationException("宿主未接受临时显露输出行。");
                    }
                    StyleHeader(sheet, startColumn, columns);
                    output.WrapText = false;
                    dynamic widths = bag.Own(output.Columns); widths.AutoFit();
                    double[] precise = PreciseWidthEnabled ? PreciseTargets(sheet, (object)output, startColumn, columns, rows) : null;
                    bool wrapped = false;
                    for (int c = startColumn; c < startColumn + columns; c++) using (ComBag one = new ComBag())
                    {
                        dynamic column = one.Own(((dynamic)sheet).Range[CellAddress.Name(1, c) + ":" + CellAddress.Name(rows, c)]);
                        double width = Convert.ToDouble((object)column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (double.IsNaN(width) || double.IsInfinity(width) || width <= 0) throw new InvalidOperationException("无法读回有效输出列宽。");
                        // Tighten the host AutoFit width to the measured rendered text
                        // width. A host that cannot be calibrated keeps AutoFit only.
                        if (precise != null)
                        {
                            double tight = Math.Min(width, precise[c - startColumn]);
                            if (tight > 0 && tight < width) column.ColumnWidth = tight;
                        }
                        // Excel-compatible hosts cap ColumnWidth at 255. Keep the
                        // header on one line; wrap only the data at that limit.
                        if (rows > 1 && width >= 255)
                        {
                            dynamic body = one.Own(((dynamic)sheet).Range[CellAddress.Name(2, c) + ":" + CellAddress.Name(rows, c)]);
                            body.WrapText = true; wrapped = true;
                        }
                    }
                    if (wrapped)
                    {
                        dynamic body = bag.Own(((dynamic)sheet).Range[CellAddress.Name(2, startColumn) + ":" + CellAddress.Name(rows, startColumn + columns - 1)]);
                        dynamic heights = bag.Own(body.Rows); heights.AutoFit();
                    }
                    dynamic header = bag.Own(((dynamic)sheet).Range[CellAddress.Name(1, startColumn) + ":" + CellAddress.Name(1, startColumn + columns - 1)]);
                    dynamic headerRows = bag.Own(header.Rows); headerRows.AutoFit();
                    object headerHeight = header.RowHeight;
                    if (!PositiveHeight(headerHeight)) throw new InvalidOperationException("无法读回有效表头行高。");
                    if (Convert.ToDouble(headerHeight, CultureInfo.InvariantCulture) < 26) header.RowHeight = 26;
                    }
                    catch (Exception ex) { failure = ex; }
                }
                finally
                {
                    if (failure != null) before.Restore(sheet, (object)output, restoration);
                    int previousErrors = restoration.Count;
                    foreach (int r in before.HiddenRows)
                    {
                        try { using (ComBag one = new ComBag())
                        {
                            dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(r, startColumn)]);
                            dynamic row = one.Own(cell.EntireRow); row.Hidden = true;
                            if (!ComFormulaHost.Boolean((object)row.Hidden, "Hidden")) throw new InvalidOperationException("隐藏状态读回不一致");
                        } }
                        catch (Exception ex) { restoration.Add("第" + r + "行：" + ex.Message); }
                    }
                    // Visibility is part of the same format transaction. A failed
                    // finally restore must undo successful measurement as well.
                    // Retain the initial row diagnostic even if the retry works.
                    if (failure == null && restoration.Count > previousErrors)
                    {
                        failure = new InvalidOperationException("隐藏状态恢复失败，已尝试回滚输出格式。");
                        before.Restore(sheet, (object)output, restoration);
                        foreach (int r in before.HiddenRows)
                        {
                            try { using (ComBag one = new ComBag())
                            {
                                dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(r, startColumn)]);
                                dynamic row = one.Own(cell.EntireRow); row.Hidden = true;
                                if (!ComFormulaHost.Boolean((object)row.Hidden, "Hidden")) throw new InvalidOperationException("隐藏状态读回不一致");
                            } }
                            catch (Exception ex) { restoration.Add("第" + r + "行再次恢复：" + ex.Message); }
                        }
                    }
                }
                if (restoration.Count != 0) throw new InvalidOperationException("输出格式测量后原状态未完整恢复：" + string.Join("；", restoration) + (failure == null ? "" : "；原始失败：" + failure.Message), failure);
                if (failure != null) throw new InvalidOperationException("输出格式适配失败：" + failure.Message, failure);
            }
        }
        private sealed class OutputFormatSnapshot
        {
            private readonly int first, columns, rows;
            private readonly object uniformWrap;
            private readonly bool[,] cellWrap;
            private readonly object[] widths, heights, bold, fontColor, fillColor, horizontal, vertical;
            internal readonly List<int> HiddenRows = new List<int>();
            internal OutputFormatSnapshot(object sheet, object output, int first, int columns, int rows)
            {
                this.first = first; this.columns = columns; this.rows = rows;
                widths = new object[columns]; heights = new object[rows]; bold = new object[columns];
                fontColor = new object[columns]; fillColor = new object[columns]; horizontal = new object[columns]; vertical = new object[columns];
                uniformWrap = ((dynamic)output).WrapText;
                if (!(uniformWrap is bool)) cellWrap = new bool[rows, columns];
                for (int r = 1; r <= rows; r++) using (ComBag one = new ComBag())
                {
                    dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(r, first)]);
                    dynamic row = one.Own(cell.EntireRow);
                    if (ComFormulaHost.Boolean((object)row.Hidden, "Hidden")) HiddenRows.Add(r);
                }
                var hiddenSet = new HashSet<int>(HiddenRows);
                for (int r = 1; r <= rows; r++) using (ComBag one = new ComBag())
                {
                    dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(r, first)]);
                    object row = one.Own(cell.EntireRow); heights[r - 1] = ReadRowHeight(row, hiddenSet.Contains(r));
                }
                for (int c = 0; c < columns; c++) using (ComBag one = new ComBag())
                {
                    dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(1, first + c)]);
                    widths[c] = cell.ColumnWidth;
                    dynamic font = one.Own(cell.Font), fill = one.Own(cell.Interior);
                    bold[c] = font.Bold; fontColor[c] = font.Color; fillColor[c] = fill.Color;
                    horizontal[c] = cell.HorizontalAlignment; vertical[c] = cell.VerticalAlignment;
                }
                if (cellWrap != null) for (int r = 0; r < rows; r++) for (int c = 0; c < columns; c++) using (ComBag one = new ComBag())
                {
                    dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(r + 1, first + c)]);
                    cellWrap[r, c] = ComFormulaHost.Boolean((object)cell.WrapText, "WrapText");
                }
            }
            private static void Attempt(Action action, string label, List<string> errors)
            { try { action(); } catch (Exception ex) { errors.Add(label + "：" + ex.Message); } }
            internal void Restore(object sheet, object output, List<string> errors)
            {
                if (cellWrap == null) Attempt(delegate { ((dynamic)output).WrapText = uniformWrap; }, "换行", errors);
                else for (int r = 0; r < rows; r++) for (int c = 0; c < columns; c++)
                {
                    int rr = r, cc = c;
                    Attempt(delegate { using (ComBag one = new ComBag())
                    { dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(rr + 1, first + cc)]); cell.WrapText = cellWrap[rr, cc]; } }, "换行" + CellAddress.Name(r + 1, first + c), errors);
                }
                for (int c = 0; c < columns; c++)
                {
                    int cc = c;
                    Attempt(delegate { using (ComBag one = new ComBag())
                    {
                        dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(1, first + cc)]);
                        cell.ColumnWidth = widths[cc];
                    } }, "列宽" + (first + c), errors);
                    Attempt(delegate { using (ComBag one = new ComBag())
                    {
                        dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(1, first + cc)]);
                        Attempt(delegate { cell.HorizontalAlignment = horizontal[cc]; }, "表头水平对齐" + (first + cc), errors);
                        Attempt(delegate { cell.VerticalAlignment = vertical[cc]; }, "表头垂直对齐" + (first + cc), errors);
                        Attempt(delegate { dynamic font = one.Own(cell.Font);
                            Attempt(delegate { font.Bold = bold[cc]; }, "表头粗体" + (first + cc), errors);
                            Attempt(delegate { font.Color = fontColor[cc]; }, "表头字色" + (first + cc), errors);
                        }, "表头字体引用" + (first + cc), errors);
                        Attempt(delegate { dynamic fill = one.Own(cell.Interior);fill.Color = fillColor[cc]; }, "表头底色" + (first + cc), errors);
                    } }, "列及表头" + (first + c), errors);
                }
                for (int r = 0; r < rows; r++)
                {
                    int rr = r;
                    Attempt(delegate { using (ComBag one = new ComBag())
                    { dynamic cell = one.Own(((dynamic)sheet).Range[CellAddress.Name(rr + 1, first)]); dynamic row = one.Own(cell.EntireRow); row.RowHeight = heights[rr]; } }, "行高" + (r + 1), errors);
                }
            }
        }
    }

}
