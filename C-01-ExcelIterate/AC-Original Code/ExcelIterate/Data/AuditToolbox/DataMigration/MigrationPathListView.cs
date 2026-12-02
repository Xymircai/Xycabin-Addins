using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace Excel_Iterate
{
    // Lives inside the migration window so all workbook operations stay on its host STA.
    internal sealed class MigrationPathListView : UserControl
    {
        private readonly Func<DataMigrationHost> connect;
        private readonly ComboBox workbook = new ComboBox { Name = "pathListWorkbook", Dock = DockStyle.Fill };
        private readonly ComboBox sheet = new ComboBox { Name = "pathListSheet", Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly TextBox address = new TextBox { Name = "pathListAddress", Dock = DockStyle.Fill };
        private readonly ResultGrid grid = new ResultGrid { Name = "pathListPreview", Dock = DockStyle.Fill, RowHeadersVisible = false, AllowUserToAddRows = false, AllowUserToDeleteRows = false };
        private readonly Label status = new Label { AutoSize = true, ForeColor = Ui.InkDim, Anchor = AnchorStyles.Left };
        private readonly RoundedButton accept = Ui.Button("导入清单", 110);
        private List<MigrationPathCell> cells = new List<MigrationPathCell>();
        private string loadedBook;
        private bool filling;
        internal event Action<string, List<MigrationPathCell>> Accepted;
        internal event Action Cancelled;

        internal MigrationPathListView(Func<DataMigrationHost> connect, string role)
        {
            this.connect = connect;
            Name = "migrationPathList"; Dock = DockStyle.Fill; BackColor = Ui.Canvas;
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 4 };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var fields = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3 };
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var browse = Ui.Button("浏览清单…", 124); var current = Ui.Button("使用当前选区", 124); var pick = Ui.Button("在表中框选…", 124);
            AddField(fields, "清单工作簿", workbook, browse); AddField(fields, "工作表", sheet, current); AddField(fields, "路径单元格区域", address, pick);
            var heading = Ui.Label("从单元格导入" + role + "工作簿", 13, true);
            heading.AutoSize = true; root.Controls.Add(heading, 0, 0); root.Controls.Add(fields, 0, 1);
            grid.Columns.Add("cell", "来源单元格"); grid.Columns.Add("path", "工作簿完整路径"); grid.Columns.Add("state", "状态");
            grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "skip", HeaderText = "跳过本对" });
            grid.Columns["cell"].ReadOnly = grid.Columns["state"].ReadOnly = true;
            grid.Columns["cell"].Width = 150; grid.Columns["state"].Width = 220; grid.Columns["skip"].Width = 100;
            grid.Columns["path"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            foreach (DataGridViewColumn column in grid.Columns) column.SortMode = DataGridViewColumnSortMode.NotSortable;
            Ui.StyleGrid(grid); root.Controls.Add(grid, 0, 2);
            var actions = Ui.ActionBar();
            var preview = Ui.Button("读取并核对", 115); var retry = Ui.Button("重试路径", 100); var skip = Ui.Button("跳过全部异常", 135); var back = Ui.Button("取消", 90);
            preview.Name = "pathListRead"; retry.Name = "pathListRetry"; skip.Name = "pathListSkipErrors"; accept.Name = "pathListAccept"; current.Name = "pathListCurrent"; back.Name = "pathListCancel";
            Ui.StylePrimary(accept); actions.Controls.AddRange(new Control[] { preview, retry, skip, accept, back, status }); root.Controls.Add(actions, 0, 3); Controls.Add(root);
            workbook.TextChanged += delegate { if (!filling) { loadedBook = null; sheet.Items.Clear(); ResetPreview(); } };
            workbook.SelectionChangeCommitted += delegate { Attempt(LoadSheets); };
            workbook.Leave += delegate { if (!filling && BookPath.Length > 0 && loadedBook != BookPath) Attempt(LoadSheets); };
            sheet.SelectedIndexChanged += delegate { if (!filling) ResetPreview(); };
            address.TextChanged += delegate { if (!filling) ResetPreview(); };
            browse.Click += delegate { Attempt(delegate { var files = HostDialogService.OpenFiles(FindForm(), "工作簿 (*.xlsx;*.xlsm;*.xls;*.et)|*.xlsx;*.xlsm;*.xls;*.et"); if (files.Length == 1) { workbook.Text = files[0]; LoadSheets(); } }); };
            current.Click += delegate { Attempt(UseCurrent); };
            pick.Click += delegate { Attempt(Pick); };
            preview.Click += delegate { Attempt(Read); };
            retry.Click += delegate { Attempt(delegate { grid.EndEdit(); if (cells.Count == 0) Read(); else ValidatePaths(); }); };
            skip.Click += delegate { grid.EndEdit(); foreach (var cell in cells.Where(c => !c.Ready)) cell.Skipped = true; Render(); };
            grid.CurrentCellDirtyStateChanged += delegate { if (grid.IsCurrentCellDirty && grid.CurrentCell is DataGridViewCheckBoxCell) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            grid.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (filling || e.RowIndex < 0 || e.RowIndex >= cells.Count) return;
                var item = cells[e.RowIndex]; var row = grid.Rows[e.RowIndex];
                if (grid.Columns[e.ColumnIndex].Name == "skip") item.Skipped = Convert.ToBoolean(row.Cells["skip"].Value);
                else if (grid.Columns[e.ColumnIndex].Name == "path")
                {
                    item.Text = Convert.ToString(row.Cells["path"].Value); item.Book = null; item.Error = "路径已修改，点击重试路径"; item.Skipped = false;
                    filling = true; try { row.Cells["skip"].Value = false; } finally { filling = false; }
                }
                else return;
                SetRowState(row, item); Summary();
            };
            accept.Click += delegate { grid.EndEdit(); if (CanAccept && Accepted != null) Accepted(BookPath, cells); };
            back.Click += delegate { if (Cancelled != null) Cancelled(); };
            ResetPreview();
        }

        private static void AddField(TableLayoutPanel panel, string label, Control field, Control button)
        {
            int row = panel.RowCount++;
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            panel.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, row);
            field.Anchor = AnchorStyles.Left | AnchorStyles.Right; field.Dock = DockStyle.None;
            panel.Controls.Add(field, 1, row); panel.Controls.Add(button, 2, row);
        }

        internal void Initialize()
        {
            Attempt(delegate
            {
                using (var host = connect()) workbook.Items.AddRange(host.ManifestWorkbooks().Cast<object>().ToArray());
            });
        }
        private string BookPath { get { return workbook.Text.Trim().Trim('"'); } }
        private bool CanAccept { get { return cells.Count > 0 && cells.All(c => c.Ready || c.Skipped); } }
        private void Attempt(Action action)
        { try { action(); } catch (Exception error) { status.Text = error.Message; } }
        private void ResetPreview()
        { cells.Clear(); grid.Rows.Clear(); accept.Enabled = false; status.Text = "选择工作表并填写路径区域，例如 A3:A79。"; }

        private void LoadSheets()
        {
            if (BookPath.Length == 0) throw new InvalidOperationException("请选择或粘贴清单工作簿的完整路径。");
            List<string> names;
            using (var host = connect()) names = host.ManifestSheets(BookPath);
            sheet.Items.Clear(); sheet.Items.AddRange(names.Cast<object>().ToArray());
            if (names.Count > 0) sheet.SelectedIndex = 0;
            loadedBook = BookPath;
        }
        private void UseCurrent()
        {
            MigrationPathRange source;
            using (var host = connect()) source = host.CurrentManifest();
            workbook.Text = source.Workbook; LoadSheets(); sheet.SelectedItem = source.Sheet; address.Text = source.Address; Read();
        }
        private void Pick()
        {
            if (loadedBook != BookPath) LoadSheets();
            if (sheet.SelectedIndex < 0) throw new InvalidOperationException("请选择清单工作表。");
            var form = FindForm(); string chosen;
            form.Hide();
            try { using (var host = connect()) chosen = host.PickManifest(BookPath, sheet.Text, address.Text); }
            finally { form.Show(); form.Activate(); }
            if (chosen != null) { address.Text = chosen; Read(); }
        }
        private void Read()
        {
            if (loadedBook != BookPath) LoadSheets();
            ResetPreview();
            using (var host = connect())
            {
                cells = host.ReadManifest(BookPath, sheet.Text, address.Text);
                MigrationPathList.Validate(cells, host.Sheets);
            }
            Render();
        }
        private void ValidatePaths()
        {
            using (var host = connect()) MigrationPathList.Validate(cells, host.Sheets);
            Render();
        }
        private static void SetRowState(DataGridViewRow row, MigrationPathCell item)
        {
            string state = item.Ready ? "可用" : item.Error;
            row.Cells["state"].Value = item.Skipped ? "已跳过 · " + state : state;
            row.Cells["state"].ToolTipText = state;
            row.Cells["state"].Style.ForeColor = item.Skipped ? Ui.InkDim : item.Ready ? Ui.Ink : Ui.Danger;
        }
        private void Render()
        {
            filling = true; grid.SuspendLayout();
            try
            {
                grid.Rows.Clear();
                foreach (var item in cells)
                {
                    int index = grid.Rows.Add(item.Address, item.Text, null, item.Skipped);
                    SetRowState(grid.Rows[index], item);
                }
            }
            finally { grid.ResumeLayout(); filling = false; }
            Summary();
        }
        private void Summary()
        {
            accept.Enabled = CanAccept;
            status.Text = "共 " + cells.Count + " 格，可用 " + cells.Count(c => c.Ready && !c.Skipped)
                + "，待处理 " + cells.Count(c => !c.Ready && !c.Skipped) + "，跳过 " + cells.Count(c => c.Skipped) + "。";
        }
    }
}
