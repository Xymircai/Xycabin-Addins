using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Excel_Iterate
{
    public partial class Connect
    {
        private static bool BeginWorkbookTool()
        {
            if (_busy) return false;
            _busy = true;
            return true;
        }

        private static void EndWorkbookTool() { _busy = false; }
    }

    internal sealed class WorkbookToolBook
    {
        internal readonly string Name, FullName, FilePath;
        internal readonly object OpenIdentity;
        internal readonly bool HasSavedLocation;

        internal WorkbookToolBook(string name, string fullName, string filePath, object openIdentity, bool hasSavedLocation)
        {
            Name = name;
            FullName = fullName;
            FilePath = filePath;
            OpenIdentity = openIdentity;
            HasSavedLocation = hasSavedLocation;
        }

        public override string ToString() { return FullName; }
    }

    internal sealed class WorkbookToolSources : IDisposable
    {
        internal const string FileFilter = "工作簿 (*.xlsx;*.xls;*.xlsm;*.xlsb;*.et)|*.xlsx;*.xls;*.xlsm;*.xlsb;*.et";
        private static readonly HashSet<string> Extensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            { ".xlsx", ".xls", ".xlsm", ".xlsb", ".et" };
        private readonly ComBag held = new ComBag();
        internal readonly object Application;
        internal readonly WorkbookToolBook Current;
        internal readonly List<WorkbookToolBook> Open = new List<WorkbookToolBook>();

        internal WorkbookToolSources(object application)
        {
            Application = application;
            try
            {
                using (var refs = new ComBag())
                {
                    dynamic host = application;
                    dynamic books = refs.Own((object)host.Workbooks);
                    int count = (int)books.Count;
                    object active = count == 0 ? null : refs.Own((object)host.ActiveWorkbook);
                    for (int i = 1; i <= count; i++)
                    {
                        object book = refs.Own((object)books.Item(i));
                        var item = Describe(book);
                        held.Own(refs.Detach(book));
                        Open.Add(item);
                        if (WorksheetIdentity.SameObject(active, book)) Current = item;
                    }
                }
            }
            catch { held.Dispose(); throw; }
        }

        private static WorkbookToolBook Describe(dynamic book)
        {
            string name = Convert.ToString(book.Name);
            string fullName = Convert.ToString(book.FullName);
            bool savedLocation = !string.IsNullOrEmpty(Convert.ToString(book.Path));
            string path = savedLocation && Path.IsPathRooted(fullName) ? Path.GetFullPath(fullName) : null;
            return new WorkbookToolBook(name, fullName, path, book, savedLocation);
        }

        internal static string[] FolderFiles(string folder)
        {
            return Directory.EnumerateFiles(folder).Where(IsWorkbookFile).Select(Path.GetFullPath)
                .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToArray();
        }

        private static bool IsWorkbookFile(string path)
        {
            return Extensions.Contains(Path.GetExtension(path)) &&
                !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);
        }

        internal WorkbookToolBook FromFile(string filename)
        {
            string path = Path.GetFullPath(filename);
            if (!IsWorkbookFile(path) || !File.Exists(path))
                throw new IOException("无法读取所选工作簿：" + path);
            using (var refs = new ComBag())
            {
                dynamic books = refs.Own(((dynamic)Application).Workbooks);
                for (int i = 1; i <= (int)books.Count; i++)
                {
                    object book = refs.Own((object)books.Item(i));
                    var item = Describe(book);
                    if (!SameText(item.FilePath, path)) continue;
                    var known = Open.Find(existing => WorksheetIdentity.SameObject(existing.OpenIdentity, book) &&
                        SameText(existing.FullName, item.FullName));
                    if (known != null) return known;
                    held.Own(refs.Detach(book));
                    return item;
                }
            }
            return new WorkbookToolBook(Path.GetFileName(path), path, path, null, true);
        }

        internal static bool SameText(string left, string right)
        { return string.Equals(left, right, StringComparison.OrdinalIgnoreCase); }

        internal T Use<T>(WorkbookToolBook target, bool readOnly, Func<object, T> action)
        {
            if (target == null) throw new InvalidOperationException("请先选择工作簿。");
            using (var quiet = new HostQuiet(Application))
            using (var refs = new ComBag())
            {
                dynamic host = Application;
                dynamic books = refs.Own((object)host.Workbooks);
                var beforeOpen = new List<object>();
                for (int i = 1; i <= (int)books.Count; i++)
                {
                    object book = refs.Own((object)books.Item(i));
                    beforeOpen.Add(book);
                    var item = Describe(book);
                    if (target.OpenIdentity != null && WorksheetIdentity.SameObject(target.OpenIdentity, book))
                    {
                        if (!SameText(target.FullName, item.FullName))
                            throw new InvalidOperationException("工作簿路径已变化，请重新选择。");
                        return action(book);
                    }
                    if (target.OpenIdentity == null && (SameText(target.FilePath, item.FilePath) || SameText(target.Name, item.Name)))
                        throw new InvalidOperationException("目标簿或同名工作簿现在已打开，请重新选择范围：" + target.FullName);
                }
                if (target.OpenIdentity != null)
                    throw new InvalidOperationException("所选工作簿已关闭，请重新选择：" + target.FullName);

                object window = beforeOpen.Count == 0 ? null : refs.Own((object)host.ActiveWindow);
                object opened = null;
                bool owned = false;
                try
                {
                    int security = (int)host.AutomationSecurity;
                    bool alerts = (bool)host.DisplayAlerts;
                    try
                    {
                        host.AutomationSecurity = 3;
                        if ((int)host.AutomationSecurity != 3) throw new InvalidOperationException("无法为打开文件禁用宏。");
                        host.DisplayAlerts = false;
                        opened = refs.Own((object)books.Open(Filename: target.FilePath, UpdateLinks: 0, ReadOnly: readOnly,
                            Password: "", WriteResPassword: "", IgnoreReadOnlyRecommended: true, AddToMru: false));
                        owned = opened != null && !beforeOpen.Any(book => WorksheetIdentity.SameObject(book, opened));
                    }
                    finally
                    {
                        try { host.DisplayAlerts = alerts; }
                        finally { host.AutomationSecurity = security; }
                    }
                    if (!owned || !SameText(Describe((dynamic)opened).FilePath, target.FilePath))
                        throw new IOException("宿主打开的工作簿与所选文件不符：" + target.FilePath);
                    return action(opened);
                }
                finally
                {
                    try { if (owned) ((dynamic)opened).Close(false); }
                    finally
                    {
                        if (window != null)
                            try { ((dynamic)window).Activate(); }
                            catch (Exception error) { UiDiagnostics.Record("workbook-tools-window", error); }
                    }
                }
            }
        }

        internal static string[] Names(object workbook, bool worksheetsOnly)
        {
            using (var refs = new ComBag())
            {
                dynamic book = workbook;
                dynamic sheets = refs.Own(worksheetsOnly ? (object)book.Worksheets : (object)book.Sheets);
                var names = new string[(int)sheets.Count];
                for (int i = 0; i < names.Length; i++)
                {
                    using (var item = new ComBag())
                    {
                        dynamic sheet = item.Own((object)sheets.Item(i + 1));
                        names[i] = (string)sheet.Name;
                    }
                }
                return names;
            }
        }

        public void Dispose() { held.Dispose(); }
    }

    internal static class WorkbookToolUi
    {
        internal static TableLayoutPanel Card(UiCard card, int columns, int rows)
        {
            var table = new TableLayoutPanel { ColumnCount = columns, RowCount = rows, Dock = DockStyle.Fill, Margin = Padding.Empty };
            card.Dock = DockStyle.Fill;
            card.Controls.Add(table);
            return table;
        }

        internal static Label Heading(string text)
        {
            var label = Ui.Label(text, 10, true);
            label.AutoSize = true;
            label.ForeColor = ExcelTaskUi.Header;
            Ui.SectionMark(label, Ui.Blue);
            return label;
        }

        internal static RoundedButton Button(string label, int width, bool primary)
        {
            var button = Ui.Button(label, width);
            ExcelTaskUi.Emphasize(button, primary);
            return button;
        }

        internal static FlowLayoutPanel Actions(params Control[] buttons)
        {
            var area = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = false,
                FlowDirection = FlowDirection.RightToLeft };
            area.Controls.AddRange(buttons);
            return area;
        }

        internal static RadioButton Scope(string text, bool selected)
        {
            var button = new UiRadioOption { Text = text, AccessibleName = text, Checked = selected, AutoSize = true,
                Appearance = Appearance.Button, FlatStyle = FlatStyle.Flat, TextAlign = System.Drawing.ContentAlignment.MiddleCenter,
                Font = Ui.MakeFont(10, System.Drawing.FontStyle.Bold, null), Padding = new Padding(9, 3, 9, 3) };
            Action style = delegate
            {
                button.BackColor = button.Checked ? ExcelTaskUi.Ice : ExcelTaskUi.Tint;
                button.ForeColor = button.Enabled ? ExcelTaskUi.Header : ExcelTaskUi.Muted;
                button.FlatAppearance.BorderColor = button.Checked ? Ui.Blue : ExcelTaskUi.Ice;
            };
            button.CheckedChanged += delegate { style(); };
            button.EnabledChanged += delegate { style(); };
            style();
            return button;
        }
    }
}
