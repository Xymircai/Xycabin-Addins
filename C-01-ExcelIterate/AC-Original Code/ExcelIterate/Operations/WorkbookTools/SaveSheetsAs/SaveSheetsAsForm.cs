using System;
using System.Linq;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class SaveSheetsAsForm : Form
    {
        private readonly WorkbookToolSources sources;
        private readonly Func<bool> begin;
        private readonly Action end;
        private readonly ComboBox workbooks = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill,
            AccessibleName = "源工作簿", Name = "saveSheetsSource" };
        private readonly CheckedListBox checks = new CheckedListBox { CheckOnClick = true, IntegralHeight = false, HorizontalScrollbar = true,
            Dock = DockStyle.Fill, AccessibleName = "可勾选工作表", Name = "saveSheetsChecks" };
        private readonly TextBox field = new TextBox { Dock = DockStyle.Fill, AccessibleName = "表名包含的文字", Name = "saveSheetsField" };
        private readonly ListBox matches = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false, HorizontalScrollbar = true,
            AccessibleName = "匹配的工作表", Name = "saveSheetsMatches" };
        private readonly CheckBox all = new UiCheckOption { Text = "全选", AutoSize = true };
        private readonly RoundedButton saveChecks = WorkbookToolUi.Button("另存所选", 108, true);
        private readonly RoundedButton saveMatches = WorkbookToolUi.Button("另存匹配", 108, true);
        private readonly Label status = Ui.Label("", 9, true);
        private string[] names = new string[0], found = new string[0];

        internal SaveSheetsAsForm(WorkbookToolSources sources, Func<bool> begin, Action end)
        {
            this.sources = sources;
            this.begin = begin;
            this.end = end;
            Text = "另存簿表";
            BackColor = ExcelTaskUi.Canvas;
            DialogSizing.Prepare(this, "workbooks.saveSheetsAs", "table", Ui.Blue);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(16) };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var sourceCard = new UiCard { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 0, 0, 10) };
            var source = WorkbookToolUi.Card(sourceCard, 4, 1);
            source.AutoSize = true;
            source.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            source.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            source.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            source.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var label = Ui.Label("源工作簿", 10, true);
            label.AutoSize = true;
            label.Anchor = AnchorStyles.Left;
            workbooks.Dock = DockStyle.None;
            workbooks.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            var refresh = WorkbookToolUi.Button("刷新", 76, false);
            var browse = WorkbookToolUi.Button("选择文件…", 110, false);
            source.Controls.Add(label, 0, 0);
            source.Controls.Add(workbooks, 1, 0);
            source.Controls.Add(refresh, 2, 0);
            source.Controls.Add(browse, 3, 0);
            layout.Controls.Add(sourceCard, 0, 0);

            var sections = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
            sections.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            sections.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            var checkedCard = new UiCard { Margin = new Padding(0, 0, 5, 0) };
            var fieldCard = new UiCard { Margin = new Padding(5, 0, 0, 0) };
            var checklist = WorkbookToolUi.Card(checkedCard, 1, 4);
            var fieldList = WorkbookToolUi.Card(fieldCard, 1, 4);
            foreach (TableLayoutPanel table in new[] { checklist, fieldList })
            {
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                table.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            }
            checklist.Controls.Add(WorkbookToolUi.Heading("以勾选另存"), 0, 0);
            checklist.Controls.Add(all, 0, 1);
            checklist.Controls.Add(checks, 0, 2);
            checklist.Controls.Add(WorkbookToolUi.Actions(saveChecks), 0, 3);
            var fieldRow = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Top, Margin = Padding.Empty };
            fieldRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            fieldRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var fieldLabel = Ui.Label("表名包含", 9, false);
            fieldLabel.Anchor = AnchorStyles.Left;
            fieldLabel.AutoSize = true;
            fieldRow.Controls.Add(fieldLabel, 0, 0);
            fieldRow.Controls.Add(field, 1, 0);
            fieldList.Controls.Add(WorkbookToolUi.Heading("按字段另存"), 0, 0);
            fieldList.Controls.Add(fieldRow, 0, 1);
            fieldList.Controls.Add(matches, 0, 2);
            fieldList.Controls.Add(WorkbookToolUi.Actions(saveMatches), 0, 3);
            sections.Controls.Add(checkedCard, 0, 0);
            sections.Controls.Add(fieldCard, 1, 0);
            layout.Controls.Add(sections, 0, 1);

            status.AutoSize = true;
            status.ForeColor = Ui.Blue;
            status.Margin = new Padding(0, 8, 0, 0);
            layout.Controls.Add(status, 0, 2);
            layout.Resize += delegate { status.MaximumSize = new System.Drawing.Size(Math.Max(1, layout.ClientSize.Width - layout.Padding.Horizontal), 0); };
            Controls.Add(layout);

            workbooks.SelectedIndexChanged += delegate { if (sources != null) ReadSource(); };
            refresh.Click += delegate { if (sources != null) ReadSource(); };
            browse.Click += delegate
            {
                string[] selected = HostDialogService.OpenFiles(this, WorkbookToolSources.FileFilter, "选择源工作簿", false, "");
                if (selected.Length == 0) return;
                try
                {
                    WorkbookToolBook book = sources.FromFile(selected[0]);
                    int index = workbooks.Items.Cast<WorkbookToolBook>().ToList().FindIndex(existing =>
                    {
                        return WorkbookToolSources.SameText(existing.FullName, book.FullName) &&
                            (ReferenceEquals(existing.OpenIdentity, book.OpenIdentity) ||
                                WorksheetIdentity.SameObject(existing.OpenIdentity, book.OpenIdentity));
                    });
                    if (index < 0) index = workbooks.Items.Add(book);
                    if (workbooks.SelectedIndex == index) ReadSource(); else workbooks.SelectedIndex = index;
                }
                catch (Exception error) { ShowError(error); }
            };
            all.Click += delegate
            {
                checks.BeginUpdate();
                try { for (int i = 0; i < checks.Items.Count; i++) checks.SetItemChecked(i, all.Checked); }
                finally { checks.EndUpdate(); }
                RefreshActions();
            };
            checks.ItemCheck += delegate { if (IsHandleCreated) BeginInvoke((MethodInvoker)RefreshActions); };
            field.TextChanged += delegate { RefreshMatches(); };
            saveChecks.Click += delegate { RunCopy(checks.CheckedItems.Cast<string>().ToArray()); };
            saveMatches.Click += delegate { RunCopy(found); };

            if (sources == null)
            {
                browse.Enabled = refresh.Enabled = false;
                workbooks.Items.Add("示例工作簿.xlsx");
                workbooks.SelectedIndex = 0;
                ShowNames(new[] { "A1", "A2", "A3", "B", "C", "D" });
                checks.SetItemChecked(0, true);
                field.Text = "A";
            }
            else
            {
                workbooks.Items.AddRange(sources.Open.ToArray());
                Ui.AfterFirstPaint(this, delegate
                {
                    if (workbooks.SelectedIndex >= 0) return;
                    if (sources.Current != null) workbooks.SelectedItem = sources.Current;
                    else if (workbooks.Items.Count > 0) workbooks.SelectedIndex = 0;
                });
            }
            RefreshActions();
        }

        private void ReadSource()
        {
            ShowNames(new string[0]);
            var book = workbooks.SelectedItem as WorkbookToolBook;
            if (book == null) return;
            try { ShowNames(sources.Use(book, true, value => WorkbookToolSources.Names(value, true))); }
            catch (Exception error) { ShowError(error); }
        }

        private void ShowNames(string[] value)
        {
            names = value;
            checks.Items.Clear();
            checks.Items.AddRange(names);
            RefreshMatches();
        }

        private void RefreshMatches()
        {
            found = SaveSheetsAs.Matching(names, field.Text);
            matches.Items.Clear();
            matches.Items.AddRange(found);
            RefreshActions();
        }

        private void RefreshActions()
        {
            if (IsDisposed || Disposing) return;
            int checkedCount = checks.CheckedItems.Count;
            all.Enabled = names.Length > 0;
            all.Checked = checkedCount > 0 && checkedCount == names.Length;
            saveChecks.Enabled = sources != null && checkedCount > 0;
            saveMatches.Enabled = sources != null && found.Length > 0;
            status.ForeColor = Ui.Blue;
            status.Text = names.Length == 0 ? "请选择包含工作表的源工作簿。" :
                string.Format("共 {0} 张工作表，已勾选 {1} 张，字段匹配 {2} 张。", names.Length, checkedCount, found.Length);
        }

        private void RunCopy(string[] picked)
        {
            if (sources == null || !begin()) return;
            try
            {
                int count = SaveSheetsAs.Copy(sources, (WorkbookToolBook)workbooks.SelectedItem, names, picked);
                status.Text = "已在新工作簿打开 " + count + " 张工作表。";
            }
            catch (Exception error) { ShowError(error); }
            finally { end(); }
        }

        private void ShowError(Exception error)
        {
            UiDiagnostics.Record("save-sheets", error);
            status.ForeColor = Ui.Danger;
            status.Text = error.Message;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && !IsDisposed && sources != null)
                try { sources.Dispose(); }
                catch (Exception error) { UiDiagnostics.Record("save-sheets-dispose", error); }
            base.Dispose(disposing);
        }
    }
}
