using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace Excel_Iterate
{
    // 功能：Excel-Iterate → 操作 → 链接助手 → 单元格路径清单
    // 模仿「审计工具箱 → 批量复制数据 → 从单元格导入」：把清单工作簿某个
    // 单元格区域里的每一格文本，逐个识别为具体工作簿完整路径。
    //
    // 本文件的 LinkPathArea / LinkPathList 是纯逻辑，不接触宿主，离线探针可直接验证；
    // LinkPathWorkbook 承担 COM 侧「已打开则复用、未打开则只读打开、用完只关自己打开的」。

    internal sealed class LinkPathArea
    {
        internal int Row, Column, Rows, Columns;
        internal string Address { get { return Name(Row, Column) + ":" + Name(Row + Rows - 1, Column + Columns - 1); } }

        internal static string Name(int row, int column)
        {
            string letters = "";
            int n = column;
            while (n > 0)
            {
                int rest = (n - 1) % 26;
                letters = (char)('A' + rest) + letters;
                n = (n - 1) / 26;
            }
            return letters + row.ToString(CultureInfo.InvariantCulture);
        }

        internal static int ColumnNumber(string letters)
        {
            int value = 0;
            foreach (char c in letters) value = value * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
            return value;
        }

        // 接受 A3:A79、$A$3:$A$79、A3、A1：B2，以及框选回填的「工作表名!A3:A79」。
        internal static LinkPathArea Parse(string text)
        {
            string input = (text ?? "").Trim().Replace('：', ':');
            int bang = input.LastIndexOf('!');
            if (bang >= 0) input = input.Substring(bang + 1).Trim();
            Match m = Regex.Match(input, @"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)(?::\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))?$");
            if (!m.Success) throw new InvalidOperationException("请输入单个矩形区域，例如 A1:B2，或起始单元格 A1。");
            int row, lastRow;
            int column = ColumnNumber(m.Groups[1].Value);
            if (!int.TryParse(m.Groups[2].Value, NumberStyles.None, CultureInfo.InvariantCulture, out row))
                throw new InvalidOperationException("行号超出范围。");
            int lastColumn = m.Groups[3].Success ? ColumnNumber(m.Groups[3].Value) : column;
            if (!m.Groups[4].Success) lastRow = row;
            else if (!int.TryParse(m.Groups[4].Value, NumberStyles.None, CultureInfo.InvariantCulture, out lastRow))
                throw new InvalidOperationException("行号超出范围。");
            int startRow = Math.Min(row, lastRow), endRow = Math.Max(row, lastRow);
            int startCol = Math.Min(column, lastColumn), endCol = Math.Max(column, lastColumn);
            var area = new LinkPathArea { Row = startRow, Column = startCol, Rows = endRow - startRow + 1, Columns = endCol - startCol + 1 };
            area.Check(1048576, 16384);
            return area;
        }

        internal void Check(int maxRow, int maxColumn)
        {
            if (Row < 1 || Column < 1 || Rows < 1 || Columns < 1 ||
                (long)Row + Rows - 1 > maxRow || (long)Column + Columns - 1 > maxColumn)
                throw new InvalidOperationException("区域超出工作表实际行列边界。");
        }
    }

    internal sealed class LinkPathCell
    {
        internal string Address, Text, Error, Path;
        internal bool Skipped, IsError;
        internal bool Ready { get { return Path != null && Error.Length == 0; } }
    }

    internal sealed class LinkPathSelection
    {
        internal string Workbook, Sheet, Address;
    }

    internal static class LinkPathList
    {
        internal const string ScopeHint = "链接助手仅扫描 .xlsx 工作簿。";

        // 逐格展开区域取值。Value2 在单格时是标量、多格时是二维 object[,]；
        // WPS 与 Excel 的下标起点也可能不同，一律用 GetLowerBound 定位。
        internal static List<LinkPathCell> Cells(object values, LinkPathArea area, string sheet)
        {
            var result = new List<LinkPathCell>();
            long total = (long)area.Rows * area.Columns;
            Array matrix = values as Array;
            for (int row = 0; row < area.Rows; row++)
                for (int col = 0; col < area.Columns; col++)
                {
                    object value = null;
                    if (matrix != null && matrix.Rank == 2)
                        value = matrix.GetValue(matrix.GetLowerBound(0) + row, matrix.GetLowerBound(1) + col);
                    else if (matrix != null && matrix.Rank == 1)
                        value = matrix.GetValue(matrix.GetLowerBound(0) + row * area.Columns + col);
                    else if (total == 1) value = values;
                    bool isError = value is ErrorWrapper;
                    string text = isError ? "（单元格错误值）" : Convert.ToString(value, CultureInfo.InvariantCulture);
                    result.Add(new LinkPathCell
                    {
                        Address = sheet + "!" + LinkPathArea.Name(area.Row + row, area.Column + col),
                        Text = text ?? "", Error = "", IsError = isError
                    });
                }
            return result;
        }

        internal static string Normalize(string text)
        {
            string value = (text ?? "").Trim().Trim('\uFEFF', '\u200B', '\u00A0');
            if (value.Length >= 2 && ((value[0] == '"' && value[value.Length - 1] == '"') ||
                                      (value[0] == '\'' && value[value.Length - 1] == '\'')))
                value = value.Substring(1, value.Length - 2).Trim();
            return value;
        }

        private static bool IsFullWindowsPath(string path)
        {
            if (path.StartsWith(@"\\", StringComparison.Ordinal)) return true;
            return path.Length >= 3 && char.IsLetter(path[0]) && path[1] == ':' && (path[2] == '\\' || path[2] == '/');
        }

        // 把一格文本转换为「具体工作簿」：去引号 → 完整路径 → 规范化 → 类型与可读性核对。
        internal static void Validate(IEnumerable<LinkPathCell> cells)
        {
            foreach (LinkPathCell cell in cells)
            {
                cell.Path = null; cell.Error = "";
                try
                {
                    string path = Normalize(cell.Text);
                    if (path.Length == 0) throw new InvalidDataException("单元格为空");
                    if (!IsFullWindowsPath(path)) throw new InvalidDataException("需要工作簿的完整文件路径");
                    path = Path.GetFullPath(path);
                    if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException(ScopeHint);
                    if (Directory.Exists(path)) throw new InvalidDataException("路径指向文件夹");
                    if (!File.Exists(path)) throw new InvalidDataException("找不到文件（盘符或共享位置不可访问）");
                    if ((File.GetAttributes(path) & FileAttributes.Directory) != 0)
                        throw new InvalidDataException("路径指向文件夹");
                    using (FileStream stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    { if (stream.Length < 2) throw new InvalidDataException("文件为空，不是有效工作簿"); }
                    cell.Path = path;
                }
                catch (FileNotFoundException) { cell.Error = "找不到文件"; }
                catch (DirectoryNotFoundException) { cell.Error = "找不到文件所在目录"; }
                catch (DriveNotFoundException) { cell.Error = "盘符不可用"; }
                catch (UnauthorizedAccessException) { cell.Error = "没有读取权限"; }
                catch (Exception error) { cell.Error = error.Message; }
            }
        }
    }

    /// <summary>清单工作簿的短生命周期宿主会话。每次操作独立开关，绝不关闭用户已打开的工作簿。</summary>
    internal sealed class LinkPathWorkbook : IDisposable
    {
        private readonly object app;
        private object book;
        private bool openedByUs, disposed;
        internal string FullPath { get; private set; }

        internal LinkPathWorkbook(object application, string path)
        {
            if (application == null) throw new InvalidOperationException("离线预览不能读取工作簿，请在 WPS 表格中使用。");
            app = application;
            string raw = (path ?? "").Trim().Trim('"');
            if (raw.Length == 0) throw new InvalidOperationException("请选择或输入工作簿路径。");
            string full = null;
            try { if (Path.IsPathRooted(raw)) full = Path.GetFullPath(raw); }
            catch { throw new InvalidOperationException("清单工作簿路径无效：" + path); }
            using (var bag = new ComBag())
            {
                dynamic books = bag.Own(((dynamic)app).Workbooks);
                int count = Convert.ToInt32(books.Count);
                for (int i = 1; i <= count; i++)
                {
                    object candidate = bag.Own(books.Item(i));
                    string fullName = "", shortName = "";
                    try { fullName = Convert.ToString(((dynamic)candidate).FullName) ?? ""; }
                    catch { }
                    try { shortName = Convert.ToString(((dynamic)candidate).Name) ?? ""; }
                    catch { }
                    if ((full != null && string.Equals(fullName, full, StringComparison.OrdinalIgnoreCase)) ||
                        string.Equals(fullName, raw, StringComparison.OrdinalIgnoreCase) ||
                        (full == null && string.Equals(shortName, raw, StringComparison.OrdinalIgnoreCase)))
                    {
                        FullPath = fullName.Length > 0 ? fullName : shortName;
                        book = bag.Detach(candidate);
                        break;
                    }
                }
                if (book == null)
                {
                    if (full == null) throw new InvalidOperationException("清单工作簿路径无效：" + path);
                    if (!File.Exists(full)) throw new InvalidOperationException("找不到清单工作簿：" + full);
                    FullPath = full;
                    dynamic a = (dynamic)app;
                    bool alerts = ComFormulaHost.Boolean(a.DisplayAlerts, "DisplayAlerts");
                    bool ask = ComFormulaHost.Boolean(a.AskToUpdateLinks, "AskToUpdateLinks");
                    object opened;
                    try
                    {
                        a.DisplayAlerts = false; a.AskToUpdateLinks = false;
                        opened = bag.Own(books.Open(full, 0, true)); // 0 = 不更新链接；只读
                    }
                    finally { a.AskToUpdateLinks = ask; a.DisplayAlerts = alerts; }
                    if (opened == null) throw new InvalidOperationException("无法打开清单工作簿：" + full);
                    book = bag.Detach(opened);
                    openedByUs = true;
                }
            }
        }

        private static void AddDistinctWorkbook(List<string> paths, object workbookObj)
        {
            if (workbookObj == null) return;
            string name = "";
            try { name = Convert.ToString(((dynamic)workbookObj).FullName) ?? ""; }
            catch { }
            if (string.IsNullOrWhiteSpace(name))
            {
                try { name = Convert.ToString(((dynamic)workbookObj).Name) ?? ""; }
                catch { }
            }
            if (string.IsNullOrWhiteSpace(name)) return;
            foreach (string existing in paths)
                if (string.Equals(existing, name, StringComparison.OrdinalIgnoreCase)) return;
            paths.Add(name);
        }

        internal static List<string> OpenWorkbooks(object application)
        {
            var paths = new List<string>();
            if (application == null) return paths;
            using (var bag = new ComBag())
            {
                try
                {
                    object active = bag.Own(((dynamic)application).ActiveWorkbook);
                    AddDistinctWorkbook(paths, active);
                }
                catch { }
                dynamic books = bag.Own(((dynamic)application).Workbooks);
                for (int i = 1; i <= Convert.ToInt32(books.Count); i++)
                using (var one = new ComBag())
                {
                    object item = one.Own(books.Item(i));
                    AddDistinctWorkbook(paths, item);
                }
            }
            return paths;
        }

        internal List<string> SheetNames()
        {
            var names = new List<string>();
            using (var bag = new ComBag())
            {
                dynamic sheets = bag.Own(((dynamic)book).Worksheets);
                for (int i = 1; i <= Convert.ToInt32(sheets.Count); i++)
                using (var one = new ComBag())
                {
                    dynamic sheet = one.Own(sheets.Item(i));
                    int visible = -1;
                    try { visible = Convert.ToInt32(sheet.Visible); }
                    catch { }
                    if (visible != 0 && visible != 2) names.Add(Convert.ToString(sheet.Name));
                }
            }
            return names;
        }

        private object FindSheet(ComBag bag, string sheetName)
        {
            dynamic sheets = bag.Own(((dynamic)book).Worksheets);
            for (int i = 1; i <= Convert.ToInt32(sheets.Count); i++)
            {
                object sheet = bag.Own(sheets.Item(i));
                if (string.Equals(Convert.ToString(((dynamic)sheet).Name), sheetName, StringComparison.OrdinalIgnoreCase)) return sheet;
            }
            throw new InvalidOperationException("找不到工作表「" + sheetName + "」。");
        }

        internal List<LinkPathCell> ReadCells(string sheetName, string address)
        {
            if (string.IsNullOrWhiteSpace(sheetName)) throw new InvalidOperationException("请选择工作表。");
            LinkPathArea area = LinkPathArea.Parse(address);
            const int ChunkCells = 16384;
            int rowsPerChunk = Math.Max(1, ChunkCells / Math.Max(1, area.Columns));
            var result = new List<LinkPathCell>();
            using (var bag = new ComBag())
            {
                object sheet = FindSheet(bag, sheetName);
                for (int offset = 0; offset < area.Rows; offset += rowsPerChunk)
                {
                    int height = Math.Min(rowsPerChunk, area.Rows - offset);
                    LinkPathArea part = new LinkPathArea
                    {
                        Row = area.Row + offset, Column = area.Column, Rows = height, Columns = area.Columns
                    };
                    using (var chunk = new ComBag())
                    {
                        dynamic range = chunk.Own(((dynamic)sheet).Range[part.Address]);
                        object values = range.Value2;
                        result.AddRange(LinkPathList.Cells(values, part, sheetName));
                    }
                }
                return result;
            }
        }

        internal List<LinkPathCell> Read(string sheetName, string address)
        {
            if (string.IsNullOrWhiteSpace(sheetName)) throw new InvalidOperationException("请选择清单工作表。");
            List<LinkPathCell> cells = ReadCells(sheetName, address);
            LinkPathList.Validate(cells);
            return cells;
        }

        // 「在表中框选」：借宿主 InputBox(type=8) 让用户用鼠标选区域；只回填纯地址。
        // 调用方负责隐藏/恢复本功能窗体，避免抢焦点。
        internal string PickRange(string sheetName, string address)
        {
            return PickRange(sheetName, address, "选择路径单元格区域");
        }

        internal string PickRange(string sheetName, string address, string dialogTitlePrefix)
        {
            using (var bag = new ComBag())
            {
                object sheet = FindSheet(bag, sheetName);
                ((dynamic)book).Activate();
                ((dynamic)sheet).Activate();
                string initial;
                try { initial = LinkPathArea.Parse(address ?? "A1").Address; }
                catch { initial = "A1"; }
                try { dynamic current = bag.Own(((dynamic)sheet).Range[initial]); current.Select(); }
                catch { }
                object chosen = ((dynamic)app).InputBox(
                    "请用鼠标框选“" + sheetName + "”中的连续单元格区域，确定后回填地址；取消保留原地址。",
                    (dialogTitlePrefix ?? "选择单元格区域") + " · " + Path.GetFileName(FullPath),
                    initial, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8);
                if (chosen == null || chosen is bool) return null;
                dynamic range = bag.Own(chosen);
                dynamic owner = bag.Own(range.Parent);
                if (!string.Equals(Convert.ToString(owner.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请选择工作表「" + sheetName + "」中的单元格区域。");
                dynamic areas = bag.Own(range.Areas);
                if (Convert.ToInt32(areas.Count) != 1)
                    throw new InvalidOperationException("只支持一个连续矩形区域，请不要按 Ctrl 选择多个区域。");
                return CleanAddress(Convert.ToString(range.Address));
            }
        }

        // 「使用当前选区」：读出宿主当前 Range 所属工作簿、工作表与区域地址。
        internal LinkPathSelection CurrentSelection()
        {
            return CurrentSelection(app);
        }

        internal static LinkPathSelection CurrentSelection(object application)
        {
            if (application == null) throw new InvalidOperationException("离线预览不能读取工作簿，请在 WPS 表格中使用。");
            using (var bag = new ComBag())
            {
                dynamic selection = bag.Own(((dynamic)application).Selection);
                if (selection == null || selection is bool) throw new InvalidOperationException("请先在工作表中框选目标单元格区域。");
                try
                {
                    dynamic areas = bag.Own(selection.Areas);
                    if (Convert.ToInt32(areas.Count) != 1)
                        throw new InvalidOperationException("只支持一个连续矩形区域，请不要按 Ctrl 选择多个区域。");
                }
                catch (InvalidOperationException) { throw; }
                catch { }
                dynamic sheet = bag.Own(selection.Parent), parent = bag.Own(sheet.Parent);
                string workbookName = "";
                try { workbookName = Convert.ToString(parent.FullName) ?? ""; }
                catch { }
                if (string.IsNullOrWhiteSpace(workbookName))
                {
                    try { workbookName = Convert.ToString(parent.Name) ?? ""; }
                    catch { }
                }
                return new LinkPathSelection
                {
                    Workbook = workbookName,
                    Sheet = Convert.ToString(sheet.Name),
                    Address = CleanAddress(Convert.ToString(selection.Address))
                };
            }
        }

        internal static string CleanAddress(string raw)
        {
            string text = (raw ?? "").Replace("$", "");
            int bang = text.LastIndexOf('!');
            if (bang >= 0) text = text.Substring(bang + 1);
            return text.Trim();
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            if (book == null) return;
            try { if (openedByUs) ((dynamic)book).Close(false); }
            catch { }
            finally
            {
                try { if (book != null && Marshal.IsComObject(book)) Marshal.ReleaseComObject(book); }
                catch { }
                book = null;
            }
        }
    }
}
