using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace Excel_Iterate
{
    internal sealed class MigrationPathCell
    {
        internal string Address, Text, Error;
        internal bool Skipped;
        internal MigrationBook Book;
        internal bool Ready { get { return Book != null && Error.Length == 0; } }
    }

    internal sealed class MigrationPathRange
    {
        internal string Workbook, Sheet, Address;
    }

    internal static class MigrationPathList
    {
        internal static List<MigrationPathCell> Cells(object values, MigrationArea area, string sheet)
        {
            var result = new List<MigrationPathCell>();
            var matrix = values as Array;
            for (int row = 0; row < area.Rows; row++)
                for (int col = 0; col < area.Columns; col++)
                {
                    object value = matrix == null ? values : matrix.GetValue(matrix.GetLowerBound(0) + row, matrix.GetLowerBound(1) + col);
                    string text = value is ErrorWrapper ? "（单元格错误值）" : Convert.ToString(value);
                    result.Add(new MigrationPathCell { Address = sheet + "!" + CellAddress.Name(area.Row + row, area.Column + col), Text = text, Error = "" });
                }
            return result;
        }

        internal static void Validate(IEnumerable<MigrationPathCell> cells, Func<string, List<string>> sheets)
        {
            var known = new Dictionary<string, MigrationBook>(StringComparer.OrdinalIgnoreCase);
            foreach (var cell in cells)
            {
                cell.Book = null; cell.Error = "";
                try
                {
                    string path = (cell.Text ?? "").Trim();
                    if (path.Length >= 2 && path[0] == '"' && path[path.Length - 1] == '"') path = path.Substring(1, path.Length - 2);
                    if (path.Length == 0) throw new InvalidDataException("单元格为空");
                    if (!(path.StartsWith(@"\\", StringComparison.Ordinal) || (path.Length >= 3 && char.IsLetter(path[0]) && path[1] == ':' && (path[2] == '\\' || path[2] == '/'))))
                        throw new InvalidDataException("需要工作簿的完整文件路径");
                    path = Path.GetFullPath(path);
                    if (!DataMigrationEngine.SupportedFile(path)) throw new InvalidDataException("文件类型不支持，请选择 xlsx、xlsm、xls 或 et");
                    MigrationBook book;
                    if (!known.TryGetValue(path, out book))
                    {
                        book = new MigrationBook { Path = path }; known.Add(path, book);
                        try
                        {
                            if ((File.GetAttributes(path) & FileAttributes.Directory) != 0) throw new InvalidDataException("路径指向文件夹");
                            book.Sheets.AddRange(sheets(path));
                            if (book.Sheets.Count == 0) throw new InvalidDataException("没有可用工作表");
                        }
                        catch (FileNotFoundException) { book.Error = "找不到文件"; }
                        catch (DirectoryNotFoundException) { book.Error = Directory.Exists(Path.GetPathRoot(path)) ? "找不到文件所在目录" : "盘符或共享位置不可访问"; }
                        catch (DriveNotFoundException) { book.Error = "盘符不可用"; }
                        catch (UnauthorizedAccessException) { book.Error = "没有读取权限"; }
                        catch (Exception error) { book.Error = error.Message; }
                    }
                    cell.Book = book; cell.Error = book.Error;
                }
                catch (Exception error) { cell.Error = error.Message; }
            }
        }
    }

    internal sealed partial class DataMigrationHost
    {
        internal List<string> ManifestWorkbooks()
        {
            Check();
            var paths = new List<string>();
            using (var bag = new ComBag())
            {
                dynamic books = bag.Own(((dynamic)app).Workbooks);
                for (int i = 1; i <= Convert.ToInt32(books.Count); i++) using (var item = new ComBag())
                { dynamic book = item.Own(books.Item(i)); paths.Add(Convert.ToString(book.FullName)); }
            }
            return paths;
        }

        internal MigrationPathRange CurrentManifest()
        {
            Check();
            using (var bag = new ComBag())
            {
                dynamic selection = bag.Own(((dynamic)app).Selection);
                if (selection == null) throw new InvalidOperationException("请先在清单工作表中框选路径单元格。");
                dynamic sheet = bag.Own(selection.Parent), book = bag.Own(sheet.Parent);
                string address = SourceRangeAddress(selection, book, sheet);
                return new MigrationPathRange { Workbook = Convert.ToString(book.FullName), Sheet = Convert.ToString(sheet.Name), Address = address };
            }
        }

        private T WithManifest<T>(string path, string sheetName, bool interactive, Func<MergeWorkbookHandle, T> read)
        {
            Check();
            using (var bag = new ComBag())
            {
                dynamic books = bag.Own(((dynamic)app).Workbooks);
                for (int i = 1; i <= Convert.ToInt32(books.Count); i++) using (var item = new ComBag())
                {
                    dynamic book = item.Own(books.Item(i));
                    if (!string.Equals(Convert.ToString(book.FullName), path, StringComparison.OrdinalIgnoreCase)) continue;
                    object sheet = null;
                    if (!string.IsNullOrEmpty(sheetName))
                    { dynamic sheets = item.Own(book.Worksheets); sheet = item.Own(sheets.Item(sheetName)); }
                    return read(new MergeWorkbookHandle { Book = book, Sheet = sheet, Path = path });
                }
            }
            CheckFile(path);
            return read(ResolveOriginal(path, sheetName, null, interactive));
        }

        internal List<string> ManifestSheets(string path)
        {
            if (File.Exists(path) && !ManifestWorkbooks().Contains(path, StringComparer.OrdinalIgnoreCase)) return Sheets(path);
            return WithManifest(path, "", false, handle =>
            {
                var names = new List<string>();
                using (var bag = new ComBag())
                {
                    dynamic sheets = bag.Own(((dynamic)handle.Book).Worksheets);
                    for (int i = 1; i <= Convert.ToInt32(sheets.Count); i++) using (var item = new ComBag())
                    { dynamic sheet = item.Own(sheets.Item(i)); if (Convert.ToInt32(sheet.Visible) != 2) names.Add(Convert.ToString(sheet.Name)); }
                }
                return names;
            });
        }

        internal List<MigrationPathCell> ReadManifest(string path, string sheet, string address)
        {
            var area = MigrationArea.Parse(address);
            if ((long)area.Rows * area.Columns > int.MaxValue)
                throw new InvalidOperationException("选区单元格数超过预览表可以显示的行数。");
            return WithManifest(path, sheet, false, handle =>
            {
                var cells = new List<MigrationPathCell>();
                int rowsPerRead = Math.Max(1, 16384 / area.Columns);
                for (int offset = 0; offset < area.Rows; offset += rowsPerRead)
                {
                    var block = new MigrationArea { Row = area.Row + offset, Column = area.Column,
                        Rows = Math.Min(rowsPerRead, area.Rows - offset), Columns = area.Columns };
                    using (var bag = new ComBag())
                    {
                        dynamic range = bag.Own(((dynamic)handle.Sheet).Range[block.Address]);
                        object values = range.Value2;
                        cells.AddRange(MigrationPathList.Cells(values, block, sheet));
                    }
                }
                return cells;
            });
        }

        internal string PickManifest(string path, string sheet, string address)
        {
            return WithManifest(path, sheet, true, handle =>
                PickFromWorkbook(handle, path, sheet, address, null, "清单路径", null));
        }
    }
}
