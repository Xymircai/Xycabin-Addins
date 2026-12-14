using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Excel_Iterate
{
    // 功能：Excel-Iterate → 操作 → 链接助手 → 单元格路径清单
    // 界面形态对齐「批量复制数据 → 从单元格导入」的 MigrationPathListView：
    // 指定清单工作簿 / 指定清单工作表 / 路径单元格区域 + 逐格预览。
    // 三项齐备即自动读取核对，不设「读取并核对」；「再次读取区域」重新读取清单工作簿的最新内容。
    // 这里用 UserControl 嵌入 LinkAssistantForm，不新增 Form（R-26 弹窗登记链不变）。
    internal sealed class LinkPathListView : UserControl
    {
        private readonly Func<LinkPathWorkbook> connect;
        private readonly Func<object> application;
        private readonly ComboBox workbook = new ComboBox { Name = "linkPathListWorkbook", Dock = DockStyle.Fill };
        private readonly ComboBox sheet = new ComboBox { Name = "linkPathListSheet", Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly TextBox address = new TextBox { Name = "linkPathListAddress", Dock = DockStyle.Fill };
        private readonly ResultGrid grid = new ResultGrid
        {
            Name = "linkPathListPreview", Dock = DockStyle.Fill,
            RowHeadersVisible = false, AllowUserToAddRows = false, AllowUserToDeleteRows = false
        };
        private readonly Label status = new Label { AutoSize = true, ForeColor = Ui.InkDim, Anchor = AnchorStyles.Left };
        private readonly RoundedButton accept = Ui.Button("导入链接清单", 132);
        private readonly RoundedButton skip = Ui.Button("跳过异常区域", 135);
        private readonly List<LinkPathCell> cells = new List<LinkPathCell>();
        private string loadedBook;
        private bool filling;

        internal event Action<string, string[]> Accepted;

        internal LinkPathListView(Func<LinkPathWorkbook> connect, Func<object> application)
        {
            this.connect = connect;
            this.application = application;
            Name = "linkPathList"; Dock = DockStyle.None; BackColor = Color.White;
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 4 };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var fields = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3 };
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var browse = Ui.Button("浏览清单…", 124);
            var current = Ui.Button("使用当前选区", 124);
            var pick = Ui.Button("在表中框选…", 124);
            AddField(fields, "指定清单工作簿", workbook, browse);
            AddField(fields, "指定清单工作表", sheet, current);
            AddField(fields, "路径单元格区域", address, pick);
            var heading = Ui.Label("从单元格导入工作簿 · 逐格识别路径", 12, true);
            heading.AutoSize = true;
            heading.ForeColor = ExcelTaskUi.Header;
            foreach (var button in new[] { browse, current, pick }) ExcelTaskUi.Emphasize(button, false);
            root.Controls.Add(heading, 0, 0); root.Controls.Add(fields, 0, 1);

            grid.Columns.Add("cell", "来源单元格");
            grid.Columns.Add("path", "工作簿完整路径");
            grid.Columns.Add("state", "状态");
            grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "skip", HeaderText = "跳过本对" });
            grid.Columns["cell"].ReadOnly = true; grid.Columns["state"].ReadOnly = true;
            grid.Columns["cell"].Width = 160; grid.Columns["state"].Width = 230; grid.Columns["skip"].Width = 110;
            grid.Columns["path"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            foreach (DataGridViewColumn column in grid.Columns) column.SortMode = DataGridViewColumnSortMode.NotSortable;
            Ui.StyleGrid(grid);
            grid.ColumnHeadersDefaultCellStyle.BackColor = ExcelTaskUi.Tint;
            grid.Columns["path"].MinimumWidth = 155;
            ExcelTaskUi.EmptyGrid(grid, "填写区域后自动读取，可双击修改路径。");
            root.Controls.Add(grid, 0, 2);

            var actions = Ui.ActionBar();
            var retry = Ui.Button("再次读取区域", 124);
            retry.Name = "linkPathListRetry";
            skip.Name = "linkPathListSkipErrors"; accept.Name = "linkPathListAccept";
            current.Name = "linkPathListCurrent"; pick.Name = "linkPathListPick";
            browse.Name = "linkPathListBrowse";
            Ui.StylePrimary(accept);
            StyleWarning(skip);
            ExcelTaskUi.Emphasize(retry, false);
            actions.BackColor = Color.White;
            actions.Controls.AddRange(new Control[] { retry, skip, accept, status });
            root.ClientSizeChanged += delegate
            {
                int width = Math.Max(120, root.ClientSize.Width - root.Padding.Horizontal - 16);
                status.MaximumSize = new Size(width, 0);
                actions.MaximumSize = new Size(width + 8, 0);
            };
            root.Controls.Add(actions, 0, 3);
            Controls.Add(root);

            workbook.TextChanged += delegate { if (!filling) { loadedBook = null; sheet.Items.Clear(); ResetPreview(); } };
            workbook.SelectionChangeCommitted += delegate { Attempt(LoadSheets); };
            workbook.Leave += delegate { if (!filling && BookPath.Length > 0 && loadedBook != BookPath) Attempt(LoadSheets); };
            sheet.SelectedIndexChanged += delegate { if (!filling) { ResetPreview(); if (CanRead) Attempt(Read); } };
            address.TextChanged += delegate { if (!filling) ResetPreview(); };
            // 三项齐备后离开区域输入框即自动读取；已有预览时不重复读取，避免冲掉手工改正。
            // 区域文本一旦改动，TextChanged 已清空预览，因此改地址后仍会重新读取。
            address.Leave += delegate { if (!filling && CanRead && cells.Count == 0) Attempt(Read); };
            browse.Click += delegate { Browse(); };
            current.Click += delegate { Attempt(UseCurrent); };
            pick.Click += delegate { Attempt(Pick); };
            // 清单工作簿里的工作表内容被改动后，用本按钮重新读取最新值。
            retry.Click += delegate { Attempt(delegate { grid.EndEdit(); Read(); }); };
            skip.Click += delegate { grid.EndEdit(); foreach (var cell in cells.Where(c => !c.Ready)) cell.Skipped = true; Render(); };
            grid.CurrentCellDirtyStateChanged += delegate
            { if (grid.IsCurrentCellDirty && grid.CurrentCell is DataGridViewCheckBoxCell) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            grid.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (filling || e.RowIndex < 0 || e.RowIndex >= cells.Count) return;
                var item = cells[e.RowIndex]; var row = grid.Rows[e.RowIndex];
                if (grid.Columns[e.ColumnIndex].Name == "skip") item.Skipped = Convert.ToBoolean(row.Cells["skip"].Value);
                else if (grid.Columns[e.ColumnIndex].Name == "path")
                {
                    // 手工改正路径后即时重新核对，不再依赖单独的「重试路径」按钮。
                    item.Text = Convert.ToString(row.Cells["path"].Value);
                    item.Skipped = false;
                    LinkPathList.Validate(new[] { item });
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
                if (!CanAccept) return;
                string[] paths = AcceptedPaths();
                if (paths.Length == 0) { status.Text = "没有可导入的工作簿；请核对路径或恢复被跳过的单元格。"; return; }
                if (Accepted != null) Accepted(SummaryText(), paths);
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

        // 「跳过异常区域」用项目警示色 Ui.Danger 派生的浅红三态；禁用态由 RoundedButton
        // 自带的 DisabledBackColor / DisabledForeColor 自动灰显，不另设颜色。
        private static void StyleWarning(RoundedButton button)
        {
            button.BaseColor = Color.FromArgb(255, 226, 226);
            button.HoverColor = Color.FromArgb(253, 210, 210);
            button.DownColor = Color.FromArgb(248, 193, 193);
            button.ForeColor = Ui.DangerDown;
            button.BorderColor = Color.FromArgb(240, 188, 188);
        }

        private LinkPathWorkbook Host()
        {
            LinkPathWorkbook host = connect();
            if (host == null) throw new InvalidOperationException("离线预览不能读取工作簿，请在 WPS 表格中使用。");
            return host;
        }
        internal string BookPath { get { return workbook.Text.Trim().Trim('"'); } }
        private bool CanRead { get { return BookPath.Length > 0 && sheet.SelectedIndex >= 0 && address.Text.Trim().Length > 0; } }
        private bool CanAccept { get { return cells.Count > 0 && cells.All(c => c.Ready || c.Skipped); } }
        private string[] AcceptedPaths()
        {
            return cells.Where(c => c.Ready && !c.Skipped).Select(c => c.Path)
                .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }
        private string SummaryText()
        {
            int count = AcceptedPaths().Length;
            return Path.GetFileName(BookPath) + "!" + sheet.Text + "!" + address.Text.Trim() + " → " + count + " 个工作簿";
        }
        private void Attempt(Action action)
        { try { action(); } catch (Exception error) { status.Text = error.Message; } }

        // 只列已打开工作簿供下拉选择；离线预览时 application() 返回 null，直接给空列表。
        internal void Initialize()
        {
            Attempt(delegate
            {
                var names = LinkPathWorkbook.OpenWorkbooks(application == null ? null : application());
                workbook.Items.Clear(); workbook.Items.AddRange(names.Cast<object>().ToArray());
                if (workbook.Items.Count > 0 && BookPath.Length == 0) workbook.SelectedIndex = 0;
            });
        }

        internal void Browse()
        {
            string[] files = HostDialogService.OpenFiles(FindForm(),
                "工作簿 (*.xlsx;*.xlsm;*.xls;*.et)|*.xlsx;*.xlsm;*.xls;*.et",
                "选择预填文件路径的清单工作簿", false, "");
            if (files.Length != 1) return;
            Attempt(delegate { workbook.Text = files[0]; LoadSheets(); });
        }

        private void ResetPreview()
        {
            cells.Clear(); grid.Rows.Clear(); accept.Enabled = false; skip.Enabled = false;
            status.Text = "填写路径区域（如 A3:A79）后将自动核对。";
        }

        private void LoadSheets()
        {
            if (BookPath.Length == 0) throw new InvalidOperationException("请选择或粘贴清单工作簿的完整路径。");
            List<string> names;
            using (var host = Host()) names = host.SheetNames();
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
            LinkPathSelection source;
            using (var host = Host()) source = host.CurrentSelection();
            workbook.Text = source.Workbook;
            LoadSheets();
            filling = true;
            try { sheet.SelectedItem = source.Sheet; } finally { filling = false; }
            if (sheet.SelectedIndex < 0) throw new InvalidOperationException("当前选区不在清单工作簿的可见工作表中：" + source.Sheet);
            address.Text = source.Address;
            Read();
        }

        private void Pick()
        {
            if (loadedBook != BookPath) LoadSheets();
            if (sheet.SelectedIndex < 0) throw new InvalidOperationException("请选择清单工作表。");
            Form form = FindForm(); string chosen;
            if (form != null) form.Hide();
            try { using (var host = Host()) chosen = host.PickRange(sheet.Text, address.Text); }
            finally { if (form != null) { form.Show(); form.Activate(); } }
            if (chosen != null) { address.Text = chosen; Read(); }
        }

        private void Read()
        {
            if (loadedBook != BookPath) LoadSheets();
            if (sheet.SelectedIndex < 0) throw new InvalidOperationException("请选择清单工作表。");
            ResetPreview();
            List<LinkPathCell> read;
            using (var host = Host()) read = host.Read(sheet.Text, address.Text);
            cells.Clear(); cells.AddRange(read);
            Render();
        }

        private static void SetRowState(DataGridViewRow row, LinkPathCell item)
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
                + "，待处理 " + cells.Count(c => !c.Ready && !c.Skipped)
                + "，跳过 " + cells.Count(c => c.Skipped) + "。";
        }
    }
}
