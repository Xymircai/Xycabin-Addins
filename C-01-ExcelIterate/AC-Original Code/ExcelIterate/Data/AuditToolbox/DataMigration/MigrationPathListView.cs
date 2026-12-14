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
        private readonly RoundedButton accept = Ui.Button("导入链接清单", 132);
        private readonly RoundedButton skip = Ui.Button("跳过异常区域", 135);
        private List<MigrationPathCell> cells = new List<MigrationPathCell>();
        private string loadedBook;
        private bool filling;
        internal event Action<string, List<MigrationPathCell>> Accepted;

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
            AddField(fields, "指定清单工作簿", workbook, browse); AddField(fields, "指定清单工作表", sheet, current); AddField(fields, "路径单元格区域", address, pick);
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
            var retry = Ui.Button("再次读取区域", 124);
            retry.Name = "pathListRetry"; skip.Name = "pathListSkipErrors"; accept.Name = "pathListAccept"; current.Name = "pathListCurrent";
            Ui.StylePrimary(accept); StyleWarning(skip);
            actions.Controls.AddRange(new Control[] { retry, skip, accept, status }); root.Controls.Add(actions, 0, 3); Controls.Add(root);
            workbook.TextChanged += delegate { if (!filling) { loadedBook = null; sheet.Items.Clear(); ResetPreview(); } };
            workbook.SelectionChangeCommitted += delegate { Attempt(LoadSheets); };
            workbook.Leave += delegate { if (!filling && BookPath.Length > 0 && loadedBook != BookPath) Attempt(LoadSheets); };
            sheet.SelectedIndexChanged += delegate { if (!filling) { ResetPreview(); if (CanRead) Attempt(Read); } };
            address.TextChanged += delegate { if (!filling) ResetPreview(); };
            // 三项齐备后离开区域输入框即自动读取；已有预览时不重复读取，避免冲掉手工改正。
            address.Leave += delegate { if (!filling && CanRead && cells.Count == 0) Attempt(Read); };
            browse.Click += delegate { Attempt(delegate { var files = HostDialogService.OpenFiles(FindForm(), "工作簿 (*.xlsx;*.xlsm;*.xls;*.et)|*.xlsx;*.xlsm;*.xls;*.et"); if (files.Length == 1) { workbook.Text = files[0]; LoadSheets(); } }); };
            current.Click += delegate { Attempt(UseCurrent); };
            pick.Click += delegate { Attempt(Pick); };
            // 清单工作簿里的工作表内容被改动后，用本按钮重新读取最新值。
            retry.Click += delegate { Attempt(delegate { grid.EndEdit(); Read(); }); };
            skip.Click += delegate { grid.EndEdit(); foreach (var cell in cells.Where(c => !c.Ready)) cell.Skipped = true; Render(); };
            grid.CurrentCellDirtyStateChanged += delegate { if (grid.IsCurrentCellDirty && grid.CurrentCell is DataGridViewCheckBoxCell) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            grid.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (filling || e.RowIndex < 0 || e.RowIndex >= cells.Count) return;
                var item = cells[e.RowIndex]; var row = grid.Rows[e.RowIndex];
                if (grid.Columns[e.ColumnIndex].Name == "skip") item.Skipped = Convert.ToBoolean(row.Cells["skip"].Value);
                else if (grid.Columns[e.ColumnIndex].Name == "path")
                {
                    // 手工改正路径后即时重新核对，不再依赖单独的「重试路径」按钮。
                    item.Text = Convert.ToString(row.Cells["path"].Value); item.Skipped = false;
                    Attempt(delegate { using (var host = connect()) MigrationPathList.Validate(new[] { item }, host.Sheets); });
                    filling = true; try { row.Cells["skip"].Value = false; } finally { filling = false; }
                }
                else return;
                SetRowState(row, item); Summary();
            };
            accept.Click += delegate
            {
                grid.EndEdit();
                // 地址框还没失焦时补一次自动读取，保证导入使用的是最新预览。
                if (cells.Count == 0 && CanRead) Attempt(Read);
                if (CanAccept && Accepted != null) Accepted(BookPath, cells);
            };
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

        // 「跳过异常区域」沿用链接助手的浅红警示三态；禁用态由 RoundedButton 自带
        // DisabledBackColor / DisabledForeColor 自动灰显。
        private static void StyleWarning(RoundedButton button)
        {
            button.BaseColor = Color.FromArgb(255, 226, 226);
            button.HoverColor = Color.FromArgb(253, 210, 210);
            button.DownColor = Color.FromArgb(248, 193, 193);
            button.ForeColor = Ui.DangerDown;
            button.BorderColor = Color.FromArgb(240, 188, 188);
        }

        internal void Initialize()
        {
            Attempt(delegate
            {
                using (var host = connect()) workbook.Items.AddRange(host.ManifestWorkbooks().Cast<object>().ToArray());
            });
        }
        private string BookPath { get { return workbook.Text.Trim().Trim('"'); } }
        private bool CanRead { get { return BookPath.Length > 0 && sheet.SelectedIndex >= 0 && address.Text.Trim().Length > 0; } }
        private bool CanAccept { get { return cells.Count > 0 && cells.All(c => c.Ready || c.Skipped); } }
        private void Attempt(Action action)
        { try { action(); } catch (Exception error) { status.Text = error.Message; } }
        private void ResetPreview()
        {
            cells.Clear(); grid.Rows.Clear(); accept.Enabled = false; skip.Enabled = false;
            status.Text = "选择指定清单工作簿、指定清单工作表并填写路径区域，例如 A3:A79；填写后自动读取核对。";
        }

        private void LoadSheets()
        {
            if (BookPath.Length == 0) throw new InvalidOperationException("请选择或粘贴清单工作簿的完整路径。");
            List<string> names;
            using (var host = connect()) names = host.ManifestSheets(BookPath);
            // 重建工作表下拉时屏蔽 SelectedIndexChanged，否则自动读取会在 loadedBook
            // 尚未落地前递归回到 LoadSheets。
            filling = true;
            try
            {
                sheet.Items.Clear(); sheet.Items.AddRange(names.Cast<object>().ToArray());
                if (names.Count > 0) sheet.SelectedIndex = 0;
            }
            finally { filling = false; }
            loadedBook = BookPath;
            ResetPreview();
        }
        private void UseCurrent()
        {
            MigrationPathRange source;
            using (var host = connect()) source = host.CurrentManifest();
            workbook.Text = source.Workbook; LoadSheets();
            filling = true; try { sheet.SelectedItem = source.Sheet; } finally { filling = false; }
            address.Text = source.Address; Read();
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
            // 只有仍存在未处理的异常单元格时才允许「跳过异常区域」；无异常时灰显禁用。
            skip.Enabled = cells.Any(c => !c.Ready && !c.Skipped);
            status.Text = "共 " + cells.Count + " 格，可用 " + cells.Count(c => c.Ready && !c.Skipped)
                + "，待处理 " + cells.Count(c => !c.Ready && !c.Skipped) + "，跳过 " + cells.Count(c => c.Skipped) + "。";
        }
    }
}
