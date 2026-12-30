using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Xml;

namespace Excel_Iterate
{
    // =====================================================================
    // 合并抵消（往来抵消 / 收入成本抵消）—— 统一工作台界面
    //
    // 纪律同 MergeHeadersForm：只做参数收集与结果呈现，一切 COM 通过事件
    // 抛回 Connect 在 Ribbon 宿主线程执行（不继承 FileToolForm，不开后台
    // STA——跨线程调 WPS COM 是项目红线）。
    //
    // 一个窗体类服务两个功能区按钮（elimination.receivable /
    // elimination.revenuecost），用 EliminationKind 区分标题、提示与业务。
    // =====================================================================

    /// <summary>从界面收集的抵消请求（纯数据，不含 COM）。</summary>
    internal sealed class EliminationRequest
    {
        internal EliminationKind Kind = EliminationKind.Receivable;
        internal string Path = "";
        internal string SheetName = "";
        internal int HeaderRow = 2;
        internal List<EliminationColumn> Columns = new List<EliminationColumn>();
        internal string TargetSheetItem = EliminationGateway.NewSheetItem;
        /// <summary>「差异表」目标（下拉项：新建或指定工作表名；往来抵消与收入成本抵消共用）。</summary>
        internal string DiffSheetItem = EliminationGateway.NewSheetItem;
        internal string StartCell = "A1";
        /// <summary>界面层就能发现的输入错误（表头行/起始单元格非法）；null 表示通过。</summary>
        internal string Error = null;

        /// <summary>降级：写静态数值而非活公式。</summary>
        internal bool StaticValues;
        /// <summary>引用整列（$O:$O）；关闭则限定源数据区。</summary>
        internal bool FullColumnRefs = true;
        /// <summary>首行写 SUBTOTAL 合计。</summary>
        internal bool TotalRow = true;
        /// <summary>自动探测表头行（源表首行是汇总行时下移一行）。</summary>
        internal bool AutoHeader = true;
        /// <summary>每个交易对之间空几行（0=不空行；默认每主体对之间空 1 行）。</summary>
        internal int GapRows = 1;

        internal EliminationRequest Copy()
        {
            var copy = (EliminationRequest)MemberwiseClone();
            copy.Columns = new List<EliminationColumn>();
            foreach (var column in Columns)
                copy.Columns.Add(new EliminationColumn { Number = column.Number, Letter = column.Letter, Header = column.Header, Role = column.Role });
            return copy;
        }
    }

    internal sealed class EliminationForm : Form, IDialogDefaultLayout
    {
        // ---- 来源区 ----
        private readonly TextBox sourcePath = new TextBox { Width = 240, Name = "sourceWorkbook" };
        private readonly ComboBox sourceSheet = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = 165, Name = "sourceSheetBox" };
        private readonly TextBox headerRow = new TextBox { Width = 54, Text = "2", Name = "headerRowBox" };

        // ---- 目标区（双表输出：差异表 + 结果表） ----
        private readonly ComboBox diffSheet = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = 165, Name = "diffSheetBox" };
        private readonly ComboBox targetSheet = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = 165, Name = "targetSheetBox" };
        private readonly TextBox startCell = new TextBox { Width = 68, Text = "A1", Name = "startCellBox" };
        private readonly CheckBox fullColumnRefs = new UiCheckOption { Text = "引用整列", AutoSize = true, Checked = true, Name = "fullColumnRefsBox" };
        private readonly CheckBox totalRow = new UiCheckOption { Text = "首行合计", AutoSize = true, Checked = true, Name = "totalRowBox" };
        private readonly NumericUpDown gapRows = new UiNumber { Width = 56, Minimum = 0, Maximum = 20, Value = 1, Name = "gapRowsBox" };

        private readonly AuditWorkbenchBanner banner;
        private readonly AuditWorkbenchTabs tabs;
        private readonly Label hint = Ui.Label("", 9, false);
        private readonly RichTextBox logView = new RichTextBox
        { ReadOnly = true, WordWrap = true, ScrollBars = RichTextBoxScrollBars.Vertical, Dock = DockStyle.Fill, BorderStyle = BorderStyle.None, BackColor = Color.White };
        private readonly UiTaskProgress progress = new UiTaskProgress { Name = "auditProgress" };
        private readonly TableLayoutPanel root;

        /// <summary>列映射左半区（源表前半列）。字段名保持 Map 不变且最先入控件树（grids[0]）。</summary>
        internal readonly ResultGrid Map = new ResultGrid();
        /// <summary>列映射右半区（源表后半列）。</summary>
        internal readonly ResultGrid MapRight = new ResultGrid();
        /// <summary>抵消差异表预览网格（往来 15 列 / 收入成本 12 列）。</summary>
        internal readonly ResultGrid DiffEntries = new ResultGrid();
        /// <summary>抵消结果矩阵底稿预览网格。</summary>
        internal readonly ResultGrid Entries = new ResultGrid();

        private readonly SplitContainer mapSplit;
        internal readonly RoundedButton Preview, Execute, Stop, Confirm, CopyLog;

        private readonly EliminationKind kind;
        private EliminationResult preview;
        private EliminationDiffTable previewDiff;
        private EliminationMatrix previewMatrix;
        private EliminationScopeSet previewScopes;
        private object[][] virtualValues;
        private EliminationMatrix displayMatrix;
        private bool busy;
        private bool canUndo;
        internal Action CancelPreview;

        internal event Action PreviewRequested;
        internal event Action ExecuteRequested;
        internal event Action UndoRequested;
        internal event Action ConfirmRequested;
        internal event Action<string> SheetsRequested;

        internal EliminationForm(EliminationKind kind)
        {
            this.kind = kind;
            Entries.CellValueNeeded += delegate(object sender, DataGridViewCellValueEventArgs cell)
            {
                if (virtualValues == null || displayMatrix == null || cell.RowIndex < 0 || cell.RowIndex >= virtualValues.Length) return;
                var values = virtualValues[cell.RowIndex];
                if (values == null) virtualValues[cell.RowIndex] = values = PreviewValues(displayMatrix.Rows[cell.RowIndex], displayMatrix);
                if (cell.ColumnIndex >= 0 && cell.ColumnIndex < values.Length) cell.Value = values[cell.ColumnIndex];
            };
            Entries.RowHeightInfoNeeded += delegate(object sender, DataGridViewRowHeightInfoNeededEventArgs row)
            { if (Entries.VirtualMode) row.Height = Entries.RowTemplate.Height; };

            bool receivable = kind == EliminationKind.Receivable;
            Text = receivable ? "往来抵消" : "收入成本抵消";
            DialogSizing.Prepare(this,
                receivable ? "elimination.receivable" : "elimination.revenuecost",
                "table", Ui.Blue, FormWindowState.Maximized);
            BatchFormStyle.ApplyCanvas(this);
            BatchFormStyle.Paths(this, sourcePath);
            BatchFormStyle.StyleLog(logView);
            KeyPreview = true;

            banner = receivable
                ? new AuditWorkbenchBanner("往来抵消",
                    "按（核算主体 × 对方单位 × 年度）双向合计后以小抵大，联动坏账冲回、多层级合并与原表回写。",
                    "receivable", "来源与映射", "差异与底稿预检", "写入与确认")
                : new AuditWorkbenchBanner("收入成本抵消",
                    "按（销售方 → 采购方 × 年度）双向配对以小抵大，联动未实现内部交易损益、多层级合并与原表回写。",
                    "revenuecost", "来源与映射", "差异与底稿预检", "写入与确认");
            banner.Status.SetStatus("待选来源", AppleTone.Neutral);

            root = new BufferedTableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                Padding = new Padding(14, 10, 14, 10),
                BackColor = ApplePalette.Canvas
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // 0 Banner
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // 1 Top side-by-side config cards
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // 2 Segmented tabs + workspace pages
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // 3 Progress bar
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // 4 Split footer

            // ---- 顶部双栏配置卡片 ----
            TableLayoutPanel configGrid = new BufferedTableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 8),
                BackColor = ApplePalette.Canvas
            };
            configGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 46f));
            configGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 54f));
            configGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel sourceRow = new BufferedFlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Name = "sourceRow", BackColor = Color.White };
            RoundedButton pickSource = BatchFormStyle.Button("选择来源…", 104);
            pickSource.Name = "pickSourceButton";
            Ui.FitButtonWidth(pickSource, 104);
            pickSource.Click += delegate { PickFile(); };
            sourceRow.Controls.Add(Ui.Grip(sourcePath, "来源工作簿"));
            sourceRow.Controls.Add(Ui.Grip(pickSource, (Control)null));
            sourceRow.Controls.Add(Ui.Grip(sourceSheet, "工作表"));
            sourceRow.Controls.Add(Ui.Grip(headerRow, "表头行"));

            FlowLayoutPanel targetRow = new BufferedFlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Name = "targetRow", BackColor = Color.White };
            targetRow.Controls.Add(Ui.Grip(diffSheet, "差异表"));
            targetRow.Controls.Add(Ui.Grip(targetSheet, "结果表"));
            targetRow.Controls.Add(Ui.Grip(startCell, "起始格"));
            targetRow.Controls.Add(Ui.Grip(gapRows, "组间空行"));
            targetRow.Controls.Add(Ui.Grip(totalRow, (Control)null));
            targetRow.Controls.Add(Ui.Grip(fullColumnRefs, (Control)null));

            EventHandler invalidate = delegate { InvalidatePreview(); };
            fullColumnRefs.CheckedChanged += invalidate;
            totalRow.CheckedChanged += invalidate;
            gapRows.ValueChanged += invalidate;

            FieldRowCard sourceCard = new FieldRowCard("来源工作簿与表头", sourceRow, Ui.Blue)
            {
                AutoSize = true,
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 8, 12, 8),
                Margin = new Padding(0, 0, 6, 0)
            };
            FieldRowCard targetCard = new FieldRowCard("双表输出目标与底稿选项", targetRow, Ui.Lake)
            {
                AutoSize = true,
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 8, 12, 8),
                Margin = new Padding(6, 0, 0, 0)
            };
            configGrid.Controls.Add(sourceCard, 0, 0);
            configGrid.Controls.Add(targetCard, 1, 0);

            hint.ForeColor = ApplePalette.InkSecondary;
            hint.Text = receivable
                ? "口径：双向主体对以小抵大产出「往来抵消差异」与「往来抵消结果」；映射层级列后自动按集团多层级输出。"
                : "口径：销售方收入与采购方成本双向配对以小抵大，产出「收入抵消差异」与「收入抵消结果」；支持层级合并与抵消金额回写。";

            // ---- 四个工作台标签页（Map 必须最先入树作为 grids[0]） ----
            BuildMapGrid(Map);
            BuildMapGrid(MapRight);
            BuildDiffGrid();
            BuildResultGrid(null);

            mapSplit = new GuidedSplitContainer
            {
                Dock = DockStyle.Fill,
                Margin = Padding.Empty,
                Padding = Padding.Empty,
                SplitterWidth = 8,
                BackColor = Color.White,
                Name = "mapSplit"
            };
            mapSplit.Panel1.Controls.Add(Map);
            mapSplit.Panel2.Controls.Add(MapRight);

            AppleSurface mapPageCard = AuditWorkbenchCards.SectionCard(
                "列角色映射（自动识别表头角色，单击下拉可改选；映射层级列即启用多层级输出，映射合并抵消金额列即回写源表）",
                mapSplit, Ui.Blue);
            AppleSurface diffPageCard = AuditWorkbenchCards.SectionCard(
                receivable ? "往来抵消差异表预览（15 列双向核对明细）" : "收入抵消差异表预览（12 列销售方收入 vs 采购方成本双向核对明细）",
                DiffEntries, Ui.Lake);
            AppleSurface entriesPageCard = AuditWorkbenchCards.SectionCard(
                receivable ? "往来抵消结果矩阵底稿预览" : "收入抵消结果矩阵底稿预览（自动配平借方收入、贷方成本与存货未实现损益）",
                Entries, Ui.Green);
            AppleSurface logPageCard = AuditWorkbenchCards.SectionCard(
                "预检校验报告与执行日志", logView, Ui.Indigo);

            tabs = new AuditWorkbenchTabs("合并抵消工作台视图");
            Panel pageHost;
            AuditWorkbenchTabs.CreatePageHost(out pageHost, mapPageCard, diffPageCard, entriesPageCard, logPageCard);
            tabs.AddTab("列角色映射", mapPageCard);
            tabs.AddTab("抵消差异预览", diffPageCard);
            tabs.AddTab("抵消结果底稿", entriesPageCard);
            tabs.AddTab("校验与执行日志", logPageCard);
            tabs.SetSummary(hint.Text, ApplePalette.InkSecondary);

            TableLayoutPanel workspace = new BufferedTableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Margin = new Padding(0, 0, 0, 6),
                BackColor = ApplePalette.Canvas
            };
            workspace.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            workspace.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            workspace.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            workspace.Controls.Add(tabs, 0, 0);
            workspace.Controls.Add(pageHost, 0, 1);

            // ---- 底部按钮栏（左辅右主） ----
            Preview = BatchFormStyle.ActionButton("读取表头并预检", 146);
            Execute = BatchFormStyle.ActionButton("执行写入", 114);
            Stop = BatchFormStyle.ActionButton("取消操作", 106);
            Confirm = BatchFormStyle.ActionButton("确认操作", 106);
            CopyLog = BatchFormStyle.ActionButton("复制日志", 102);

            FlowLayoutPanel leftTools = Ui.ActionBar();
            leftTools.BackColor = ApplePalette.Canvas;
            leftTools.Controls.Add(CopyLog);

            ToolTip tip = new ToolTip();
            tip.SetToolTip(fullColumnRefs, "勾选（默认）：汇总引用整列，源表新增行自动纳入；取消：限定当前数据区。");
            tip.SetToolTip(Preview, "读取来源表头、按角色读取数据并计算差异表与抵消底稿（Ctrl+Shift+P）");
            tip.SetToolTip(Execute, "将差异表与结果表写入目标工作簿，并在配置时回写原表（Ctrl+Shift+W）");
            tip.SetToolTip(Stop, "还原：新建表整表删除；已存在表及原表回写列按写入前快照恢复");
            tip.SetToolTip(Confirm, "确认本次结果，结束可还原状态（同目录备份文件保留）");
            Disposed += delegate { tip.Dispose(); };

            Preview.Click += delegate { if (PreviewRequested != null) PreviewRequested(); };
            Execute.Click += delegate { if (ExecuteRequested != null) ExecuteRequested(); };
            Stop.Click += delegate
            {
                if (busy)
                {
                    if (CancelPreview != null) { CancelPreview(); return; }
                    UiDialog.Show(this, "正在处理，请等待当前步骤结束。", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (UndoRequested != null) UndoRequested();
            };
            Confirm.Click += delegate
            {
                if (UiDialog.Show(this, "确认后本批不再提供还原；程序生成的备份文件保留在目标工作簿同目录，可自行取用或删除。",
                    "确认操作", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.OK) return;
                canUndo = false;
                if (ConfirmRequested != null) ConfirmRequested();
                AppendLog("已确认；本批不再提供还原。");
                RefreshActions();
            };
            CopyLog.Click += delegate
            { try { Clipboard.SetDataObject(logView.Text, true); } catch (Exception ex) { AppendLog("复制失败：" + ex.Message); } };

            root.Controls.Add(banner, 0, 0);
            root.Controls.Add(configGrid, 0, 1);
            root.Controls.Add(workspace, 0, 2);
            root.Controls.Add(progress, 0, 3);
            root.Controls.Add(BatchFormStyle.Footer(leftTools, Stop, Confirm, Preview, Execute), 0, 4);
            Controls.Add(root);

            RefreshActions();
            FitDynamicWidths();
        }

        internal void ClearPreview()
        {
            preview = null;
            previewDiff = null;
            previewMatrix = null;
            previewScopes = null;
            DiffEntries.Rows.Clear();
            Entries.Rows.Clear();
            Entries.VirtualMode = false;
            virtualValues = null;
            displayMatrix = null;
            UpdateBadges();
            RefreshActions();
        }

        private sealed class FieldRowCard : AppleSurface
        {
            private readonly FlowLayoutPanel fields;
            private readonly Label caption;

            internal FieldRowCard(string title, FlowLayoutPanel row, Color accent)
            {
                fields = row;
                TableLayoutPanel stack = new TableLayoutPanel
                {
                    Dock = DockStyle.Top,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    ColumnCount = 1,
                    RowCount = 2,
                    BackColor = Color.White,
                    Margin = Padding.Empty
                };
                stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                caption = Ui.Label(title, 9.6f, true);
                caption.AutoSize = true;
                caption.Dock = DockStyle.Top;
                caption.Margin = new Padding(0, 0, 0, 5);
                Ui.SectionMark(caption, accent);

                stack.Controls.Add(caption, 0, 0);
                stack.Controls.Add(row, 0, 1);
                Controls.Add(stack);
            }

            public override Size GetPreferredSize(Size proposedSize)
            {
                int width = proposedSize.Width > 0 && proposedSize.Width < int.MaxValue ? proposedSize.Width : Width;
                int inner = Math.Max(1, width - Padding.Horizontal);
                Size rowSize = fields.GetPreferredSize(new Size(inner, 0));
                int capH = caption.PreferredHeight + caption.Margin.Vertical;
                return new Size(width, capH + rowSize.Height + Padding.Vertical + 4);
            }
        }

        // ------------------------ 网格构造 ------------------------

        private void BuildMapGrid(ResultGrid grid)
        {
            grid.Dock = DockStyle.Fill;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.RowHeadersVisible = false;
            grid.MultiSelect = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.AutoGenerateColumns = false;
            grid.ScrollBars = ScrollBars.Both;
            grid.RowTemplate.Height = 30;
            grid.EnableHeadersVisualStyles = false;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            grid.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            grid.ShowCellToolTips = true;

            DataGridViewTextBoxColumn colLetter = MakeColumn(grid, "letter", "列", 58, 90, true);
            colLetter.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            DataGridViewTextBoxColumn colHeader = MakeColumn(grid, "header", "表头列名", 160, 260, true);
            colHeader.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            DataGridViewComboBoxColumn role = new DataGridViewComboBoxColumn
            {
                Name = "role",
                HeaderText = "角色（列含义）",
                Width = 160,
                SortMode = DataGridViewColumnSortMode.NotSortable
            };
            role.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            foreach (EliminationRole item in MatrixRoleList.For(kind))
                role.Items.Add(EliminationEngine.RoleText(item));
            grid.Columns.Add(role);
            grid.Columns[grid.Columns.Count - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;

            grid.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };
            grid.CellValueChanged += delegate { UpdateBadges(); InvalidatePreview(); };
            HookComboOneClick(grid);
            AuditGridHelper.StyleGrid(grid, "点击“读取表头并预检”载入源表列头与自动匹配角色。");
        }

        private static void HookComboOneClick(ResultGrid grid)
        {
            grid.CellClick += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 0 || grid.ReadOnly) return;
                if (!(grid.Columns[e.ColumnIndex] is DataGridViewComboBoxColumn)) return;
                grid.CurrentCell = grid.Rows[e.RowIndex].Cells[e.ColumnIndex];
                grid.BeginEdit(true);
                DataGridViewComboBoxEditingControl combo = grid.EditingControl as DataGridViewComboBoxEditingControl;
                if (combo != null) combo.DroppedDown = true;
            };
        }

        private void BuildDiffGrid()
        {
            DiffEntries.Dock = DockStyle.Fill;
            DiffEntries.AllowUserToAddRows = false;
            DiffEntries.AllowUserToDeleteRows = false;
            DiffEntries.AllowUserToResizeRows = false;
            DiffEntries.RowHeadersVisible = false;
            DiffEntries.MultiSelect = false;
            DiffEntries.ReadOnly = true;
            DiffEntries.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            DiffEntries.AutoGenerateColumns = false;
            DiffEntries.ScrollBars = ScrollBars.Both;
            DiffEntries.RowTemplate.Height = 30;
            DiffEntries.EnableHeadersVisualStyles = false;
            DiffEntries.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            DiffEntries.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            DiffEntries.ShowCellToolTips = true;
            DiffEntries.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };

            string[] headers = kind == EliminationKind.RevenueCost
                ? EliminationDiffTable.RevenueHeaders
                : EliminationDiffTable.Headers;
            int[] moneyIndices = kind == EliminationKind.RevenueCost
                ? new int[] { 4, 5, 6, 7, 9, 10 }
                : new int[] { 6, 7, 8, 9, 10, 11, 12, 13 };
            HashSet<int> moneySet = new HashSet<int>(moneyIndices);

            for (int i = 0; i < headers.Length; i++)
            {
                bool isMoney = moneySet.Contains(i);
                bool isLast = i == headers.Length - 1;
                int w = i == 0 ? 64 : (isMoney ? 122 : (isLast ? 210 : 128));
                int cap = isLast ? 0 : (isMoney ? 180 : 240);
                DataGridViewTextBoxColumn col = MakeColumn(DiffEntries, "d" + i, headers[i], w, cap, true);
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                if (isMoney)
                {
                    col.DefaultCellStyle.Format = "#,##0.00";
                }
            }
            DiffEntries.Columns[DiffEntries.Columns.Count - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            AuditGridHelper.StyleGrid(DiffEntries, "预检通过后，在此查看双向配对金额、以小抵大抵消额与差异核对备注。");
        }

        private void BuildEntriesBase()
        {
            Entries.Dock = DockStyle.Fill;
            Entries.AllowUserToAddRows = false;
            Entries.AllowUserToDeleteRows = false;
            Entries.AllowUserToResizeRows = false;
            Entries.RowHeadersVisible = false;
            Entries.MultiSelect = false;
            Entries.ReadOnly = true;
            Entries.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            Entries.AutoGenerateColumns = false;
            Entries.ScrollBars = ScrollBars.Both;
            Entries.RowTemplate.Height = 30;
            Entries.EnableHeadersVisualStyles = false;
            Entries.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            Entries.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            Entries.ShowCellToolTips = true;
            Entries.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };
        }

        private void BuildEntriesGrid()
        {
            BuildEntriesBase();
            Entries.Columns.Clear();
            MakeColumn(Entries, "index", EliminationGateway.EntryHeaders[0], 80, 100, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "summary", EliminationGateway.EntryHeaders[1], 220, 340, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "direction", EliminationGateway.EntryHeaders[2], 60, 80, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "account", EliminationGateway.EntryHeaders[3], 140, 200, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            DataGridViewTextBoxColumn amount = new DataGridViewTextBoxColumn
            { Name = "amount", HeaderText = EliminationGateway.EntryHeaders[4], Width = 120, SortMode = DataGridViewColumnSortMode.NotSortable };
            amount.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            amount.DefaultCellStyle.Format = "#,##0.00";
            Entries.Columns.Add(amount);
            MakeColumn(Entries, "note", EliminationGateway.EntryHeaders[5], 260, 0, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            Entries.Columns[Entries.Columns.Count - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            AuditGridHelper.StyleGrid(Entries, "预检通过后，在此核对自动生成的抵消分录与借贷平衡。");
        }

        private void BuildResultGrid(EliminationMatrix matrix)
        {
            BuildEntriesBase();
            Entries.Columns.Clear();
            MakeColumn(Entries, "entity", "核算主体", 130, 190, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "customer", "明细【客商】", 140, 210, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "note", "备注", 200, 320, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "adjust", "调整事项", 115, 160, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            MakeColumn(Entries, "account", "会计科目", 115, 160, true).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            IList<string> years = (matrix != null && matrix.Years != null && matrix.Years.Count > 0)
                ? matrix.Years
                : (matrix == null ? new string[] { "本期" } : (IList<string>)new string[0]);

            for (int i = 0; i < years.Count; i++)
            {
                string yr = years[i];
                DataGridViewTextBoxColumn debitCol = MakeColumn(Entries, "yd" + i, yr + "·借方", 132, 200, true);
                debitCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                debitCol.DefaultCellStyle.Format = "#,##0.00";

                DataGridViewTextBoxColumn creditCol = MakeColumn(Entries, "yc" + i, yr + "·贷方", 132, 0, true);
                creditCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                creditCol.DefaultCellStyle.Format = "#,##0.00";
            }
            Entries.Columns[Entries.Columns.Count - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            AuditGridHelper.StyleGrid(Entries, "预检通过后，在此核对各年度借贷抵消分录矩阵底稿。");
        }

        private static DataGridViewTextBoxColumn MakeColumn(DataGridView grid, string name, string header, int width, int cap, bool notSortable)
        {
            DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn();
            column.Name = name;
            column.HeaderText = header;
            column.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            column.MinimumWidth = 50;
            if (notSortable) column.SortMode = DataGridViewColumnSortMode.NotSortable;
            Font headerFont = grid.ColumnHeadersDefaultCellStyle.Font ?? grid.Font;
            int needed = TextRenderer.MeasureText(header, headerFont).Width + 32;
            column.Width = Math.Max(width, needed);
            if (cap > 0) column.Tag = Math.Max(cap, needed);
            grid.Columns.Add(column);
            return column;
        }

        // ------------------------ 数据与请求 ------------------------

        internal EliminationRequest BuildRequest()
        {
            EliminationRequest request = new EliminationRequest();
            request.Kind = kind;
            request.Path = sourcePath.Text == null ? "" : sourcePath.Text.Trim();
            string sheet = Convert.ToString(sourceSheet.Text) ?? "";
            bool exactSheet = false;
            foreach (object item in sourceSheet.Items)
            {
                if (string.Equals(Convert.ToString(item), sheet, StringComparison.Ordinal)) { exactSheet = true; break; }
            }
            if (!exactSheet && sheet.Length > 0)
            {
                string wanted = sheet.Trim();
                foreach (object item in sourceSheet.Items)
                {
                    string name = Convert.ToString(item);
                    if (!string.IsNullOrEmpty(name) && string.Equals(name.Trim(), wanted, StringComparison.OrdinalIgnoreCase))
                    { sheet = name; break; }
                }
            }
            request.SheetName = sheet;
            int header;
            if (!int.TryParse(headerRow.Text == null ? "" : headerRow.Text.Trim(),
                    NumberStyles.None, CultureInfo.InvariantCulture, out header) || header < 1)
                request.Error = "表头行须为不小于 1 的整数。";
            else request.HeaderRow = header;

            request.TargetSheetItem = Convert.ToString(targetSheet.Text);
            if (string.IsNullOrEmpty(request.TargetSheetItem)) request.TargetSheetItem = EliminationGateway.NewSheetItem;
            request.DiffSheetItem = Convert.ToString(diffSheet.Text);
            if (string.IsNullOrEmpty(request.DiffSheetItem)) request.DiffSheetItem = EliminationGateway.NewSheetItem;

            request.StartCell = startCell.Text == null ? "" : startCell.Text.Trim();
            if (request.StartCell.Length == 0) request.StartCell = "A1";
            request.StaticValues = true;
            request.FullColumnRefs = fullColumnRefs.Checked;
            request.TotalRow = totalRow.Checked;
            request.GapRows = (int)gapRows.Value;
            request.AutoHeader = true;

            foreach (ResultGrid grid in new[] { Map, MapRight })
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    EliminationColumn column = row.Tag as EliminationColumn;
                    if (column == null) continue;
                    column.Role = RoleFromText(Convert.ToString(row.Cells["role"].Value));
                    request.Columns.Add(column);
                }
            }
            return request;
        }

        internal List<EliminationColumn> CollectColumns()
        {
            List<EliminationColumn> columns = new List<EliminationColumn>();
            foreach (ResultGrid grid in new[] { Map, MapRight })
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    EliminationColumn column = row.Tag as EliminationColumn;
                    if (column == null) continue;
                    column.Role = RoleFromText(Convert.ToString(row.Cells["role"].Value));
                    columns.Add(column);
                }
            }
            return columns;
        }

        internal void PersistMapping()
        {
            try
            {
                string path = sourcePath.Text == null ? "" : sourcePath.Text.Trim();
                if (string.IsNullOrEmpty(path)) return;
                List<EliminationColumn> columns = CollectColumns();
                if (columns.Count == 0) return;
                EliminationMapStore.Save(EliminationMapStore.Key(kind, path), columns);
            }
            catch { }
        }

        private EliminationRole RoleFromText(string text)
        {
            if (string.IsNullOrEmpty(text)) return EliminationRole.Ignore;
            foreach (EliminationRole role in MatrixRoleList.For(kind))
                if (EliminationEngine.RoleText(role) == text) return role;
            return EliminationRole.Ignore;
        }

        internal static class MatrixRoleList
        {
            internal static EliminationRole[] For(EliminationKind kind)
            {
                if (kind == EliminationKind.Receivable)
                    return new[]
                    {
                        EliminationRole.Ignore, EliminationRole.Entity, EliminationRole.Counterparty,
                        EliminationRole.Account, EliminationRole.Amount, EliminationRole.Deadline,
                        EliminationRole.Condition, EliminationRole.BadDebt, EliminationRole.Hierarchy,
                        EliminationRole.CounterpartyHierarchy, EliminationRole.MergedOffsetAmount
                    };
                return new[]
                {
                    EliminationRole.Ignore, EliminationRole.Entity, EliminationRole.Counterparty,
                    EliminationRole.Year, EliminationRole.Condition,
                    EliminationRole.Revenue, EliminationRole.Cost,
                    EliminationRole.UnsoldRatio, EliminationRole.UnrealizedProfit,
                    EliminationRole.Hierarchy, EliminationRole.CounterpartyHierarchy,
                    EliminationRole.MergedOffsetAmount
                };
            }
        }

        internal static class EliminationMapStore
        {
            private static readonly Dictionary<string, Dictionary<string, string>> Memory =
                new Dictionary<string, Dictionary<string, string>>(StringComparer.Ordinal);

            internal static string Key(EliminationKind kind, string path)
            {
                return (path ?? "") + "|" + kind;
            }

            internal static Dictionary<string, string> Load(string key)
            {
                Dictionary<string, string> map;
                return Memory.TryGetValue(key, out map) ? map : null;
            }

            internal static void Save(string key, List<EliminationColumn> columns)
            {
                if (columns == null) return;
                Dictionary<string, string> mine = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (EliminationColumn column in columns)
                    mine[column.Letter] = EliminationEngine.RoleText(column.Role);
                if (mine.Count == 0) return;
                Memory[key] = mine;
            }

            internal static void ClearFile(string path)
            {
                if (string.IsNullOrEmpty(path)) return;
                string prefix = path + "|";
                List<string> remove = new List<string>();
                foreach (string key in Memory.Keys)
                    if (key.StartsWith(prefix, StringComparison.Ordinal)) remove.Add(key);
                foreach (string key in remove) Memory.Remove(key);
            }

            internal static void CleanupExcept(HashSet<string> openPaths)
            {
                if (openPaths == null) return;
                List<string> remove = new List<string>();
                foreach (string key in Memory.Keys)
                {
                    int sep = key.IndexOf('|');
                    if (sep < 0) continue;
                    if (!openPaths.Contains(key.Substring(0, sep))) remove.Add(key);
                }
                foreach (string key in remove) Memory.Remove(key);
            }
        }

        private void PickFile()
        {
            if (busy || canUndo) return;
            if (DialogPreviewFactory.IsConstructing) return;
            string[] selected = HostDialogService.OpenFiles(this);
            if (selected == null || selected.Length == 0) return;
            sourcePath.Text = selected[0];
            sourceSheet.Items.Clear();
            sourceSheet.Text = "";
            targetSheet.Items.Clear();
            targetSheet.Text = EliminationGateway.NewSheetItem;
            diffSheet.Items.Clear();
            diffSheet.Text = EliminationGateway.NewSheetItem;
            ClearPreview();
            Map.Rows.Clear();
            MapRight.Rows.Clear();
            tabs.SelectedIndex = 0;
            UpdateBadges();
            if (SheetsRequested != null) SheetsRequested(selected[0]);
        }

        internal void SetSourceAfterFirstPaint(string path, string sheet)
        {
            Ui.AfterFirstPaint(this, delegate
            {
                if (busy || canUndo || sourcePath.TextLength != 0 || sourceSheet.Text.Length != 0) return;
                SetSource(path, sheet);
                if (!IsDisposed && IsHandleCreated && sourceSheet.Items.Count == 0)
                    BeginInvoke(new Action(delegate { RetryEmptySheets(path); }));
            });
        }

        internal void SetSource(string path, string sheet)
        {
            if (IsDisposed) return;
            sourcePath.Text = path ?? "";
            if (!string.IsNullOrEmpty(sheet)) sourceSheet.Text = sheet;
            if (!string.IsNullOrEmpty(path)) banner.Status.SetStatus("待预检", AppleTone.Neutral);
            if (SheetsRequested != null) SheetsRequested(path);
        }

        private void RetryEmptySheets(string path)
        {
            if (IsDisposed || Disposing || busy || canUndo || string.IsNullOrWhiteSpace(path)
                || sourcePath.Text != path || sourceSheet.Items.Count != 0 || SheetsRequested == null) return;
            AppendLog("来源工作表下拉为空，正在重新读取…");
            SheetsRequested(path.Trim());
        }

        internal void SetSheets(List<string> names, string error)
        {
            if (IsDisposed) return;
            if (!string.IsNullOrEmpty(error)) { AppendLog("读取工作表失败：" + error); return; }
            string keepSource = Convert.ToString(sourceSheet.Text);
            string keepTarget = Convert.ToString(targetSheet.Text);
            string keepDiff = Convert.ToString(diffSheet.Text);
            sourceSheet.Items.Clear();
            if (names != null) foreach (string name in names) sourceSheet.Items.Add(name);
            if (names != null && names.Count > 0)
                sourceSheet.Text = names.Contains(keepSource) ? keepSource : names[0];

            targetSheet.Items.Clear();
            if (names != null) foreach (string name in names) targetSheet.Items.Add(name);
            targetSheet.Items.Add(EliminationGateway.NewSheetItem);
            bool keep = keepTarget == EliminationGateway.NewSheetItem
                || (names != null && names.Contains(keepTarget));
            targetSheet.Text = keep && !string.IsNullOrEmpty(keepTarget)
                ? keepTarget : EliminationGateway.NewSheetItem;

            diffSheet.Items.Clear();
            if (names != null) foreach (string name in names) diffSheet.Items.Add(name);
            diffSheet.Items.Add(EliminationGateway.NewSheetItem);
            bool keepD = keepDiff == EliminationGateway.NewSheetItem
                || (names != null && names.Contains(keepDiff));
            diffSheet.Text = keepD && !string.IsNullOrEmpty(keepDiff)
                ? keepDiff : EliminationGateway.NewSheetItem;

            FitDynamicWidths();
            RefreshActions();
        }

        internal void SetHeaders(List<EliminationColumn> columns, int dataRows, string error)
        {
            if (IsDisposed) return;
            Map.Rows.Clear();
            MapRight.Rows.Clear();
            if (!string.IsNullOrEmpty(error))
            {
                SetLog("读取表头失败：" + error);
                tabs.SelectedIndex = 3;
                banner.Status.SetStatus("读取表头失败", AppleTone.Danger);
                UpdateBadges();
                return;
            }
            if (columns == null || columns.Count == 0)
            {
                SetLog("表头行没有可识别的列。");
                tabs.SelectedIndex = 3;
                banner.Status.SetStatus("未识别到表头", AppleTone.Warning);
                UpdateBadges();
                return;
            }

            int half = (columns.Count + 1) / 2;
            string key = EliminationMapStore.Key(kind, sourcePath.Text);
            Dictionary<string, string> saved = EliminationMapStore.Load(key);
            for (int i = 0; i < columns.Count; i++)
            {
                EliminationColumn column = columns[i];
                if (saved != null)
                {
                    string roleText;
                    if (saved.TryGetValue(column.Letter, out roleText))
                        column.Role = RoleFromText(roleText);
                }
                ResultGrid grid = i < half ? Map : MapRight;
                int index = grid.Rows.Add(column.Letter, column.Header, EliminationEngine.RoleText(column.Role));
                grid.Rows[index].Tag = column;
            }
            Ui.AutoFitColumns(Map);
            Ui.AutoFitColumns(MapRight);
            tabs.SelectedIndex = 0;
            banner.Steps.ActiveIndex = 0;
            banner.Status.SetStatus("已读入 " + columns.Count + " 列", AppleTone.Active);
            UpdateBadges();

            if (saved != null)
            {
                SetLog("已自动载入上次保存的列映射配置（同一文件+业务）。\r\n"
                    + "请核对各列角色是否正确；如需调整，改完角色后再次点击「读取表头并预检」。\r\n");
            }
            else
            {
                SetLog("已读入 " + columns.Count + " 列表头；数据区 " + dataRows + " 行。"
                    + "请核对或补齐各列角色，确认后再次点击「读取表头并预检」生成差异表与抵消底稿。");
            }
        }

        internal void SetPreviewDiff(EliminationDiffTable diff)
        {
            if (IsDisposed) return;
            previewDiff = diff;
            PopulateDiffGrid(diff);
            UpdateBadges();
        }

        private static decimal AmountVal(MatrixAmount a)
        {
            return a == null ? 0m : a.Value;
        }

        private void PopulateDiffGrid(EliminationDiffTable diff)
        {
            DiffEntries.Rows.Clear();
            if (diff == null || diff.Rows == null || diff.Rows.Count == 0) return;
            List<DataGridViewRow> batch = new List<DataGridViewRow>(diff.Rows.Count);
            bool rev = diff.Kind == EliminationKind.RevenueCost || kind == EliminationKind.RevenueCost;
            for (int i = 0; i < diff.Rows.Count; i++)
            {
                EliminationDiffRow r = diff.Rows[i];
                object[] cells = rev
                    ? new object[]
                    {
                        r.Index, r.Year, r.Creditor, r.Debtor,
                        AmountVal(r.Asset), AmountVal(r.Liability), AmountVal(r.Offset), AmountVal(r.Difference),
                        string.IsNullOrEmpty(r.RatioDisplay) ? "—" : r.RatioDisplay,
                        AmountVal(r.Unrealized), AmountVal(r.OffsetCost), r.Note
                    }
                    : new object[]
                    {
                        r.Index, r.Year, r.Creditor, r.Debtor,
                        r.AssetAccount, r.LiabilityAccount,
                        AmountVal(r.CreditorAsset), AmountVal(r.CreditorLiability), AmountVal(r.Asset),
                        AmountVal(r.DebtorAsset), AmountVal(r.DebtorLiability), AmountVal(r.Liability),
                        AmountVal(r.Offset), AmountVal(r.Difference), r.Note
                    };
                DataGridViewRow gridRow = new DataGridViewRow();
                gridRow.CreateCells(DiffEntries, cells);
                gridRow.Tag = r;
                batch.Add(gridRow);
            }
            DiffEntries.SuspendLayout();
            try { DiffEntries.Rows.AddRange(batch.ToArray()); }
            finally { DiffEntries.ResumeLayout(false); }
            Ui.AutoFitColumns(DiffEntries);
        }

        internal void SetPreview(EliminationResult result)
        {
            if (IsDisposed) return;
            preview = result;
            BuildEntriesGrid();
            Entries.Rows.Clear();
            if (result == null) { UpdateBadges(); RefreshActions(); return; }

            foreach (EliminationEntry entry in result.Entries)
                foreach (EliminationLine line in entry.Lines)
                    Entries.Rows.Add(entry.Index, entry.Summary, line.IsDebit ? "借" : "贷",
                        line.Account, line.Amount, line.Note);

            StringBuilder text = new StringBuilder();
            foreach (string error in result.Errors) text.AppendLine("阻断：" + error);
            for (int i = 0; i < result.Warnings.Count && i < 30; i++)
                text.AppendLine("提示：" + result.Warnings[i]);
            if (result.Warnings.Count > 30)
                text.AppendLine("…等共 " + result.Warnings.Count + " 条提示");
            if (result.Errors.Count == 0)
            {
                text.AppendLine("共 " + result.Entries.Count + " 条分录；总借 "
                    + result.TotalDebit.ToString("0.00", CultureInfo.InvariantCulture)
                    + "、总贷 " + result.TotalCredit.ToString("0.00", CultureInfo.InvariantCulture)
                    + (result.Balanced ? "（借贷平衡）" : "（⚠ 借贷不平，请检查）"));
                if (result.SkippedRows > 0) text.AppendLine("跳过 " + result.SkippedRows + " 行（原因见上方提示）。");
                if (result.Entries.Count > 0) text.AppendLine("请点「执行写入」。");
                else text.AppendLine("没有可写入的分录。");
            }
            SetLog(text.ToString());
            tabs.SelectedIndex = result.Errors.Count > 0 ? 3 : 2;
            UpdateBadges();
            RefreshActions();
        }

        internal void SetPreviewScopes(EliminationScopeSet set)
        {
            if (IsDisposed) return;
            EliminationMatrix combined = new EliminationMatrix();
            List<string> years = new List<string>();
            if (set != null)
            {
                foreach (EliminationScopeResult scope in set.Scopes)
                {
                    if (scope.Matrix == null) continue;
                    combined.Rows.AddRange(scope.Matrix.Rows);
                    combined.Errors.AddRange(scope.Matrix.Errors);
                    combined.Warnings.AddRange(scope.Matrix.Warnings);
                    foreach (string year in scope.Matrix.Years)
                        if (!years.Contains(year)) years.Add(year);
                }
                years.Sort(EliminationDiffBuilder.CompareYearDesc);
                combined.Years = years;
                combined.Columns = EliminationMatrixBuilder.BuildColumns(years, 1);
                combined.Errors.InsertRange(0, set.Errors);
                combined.Warnings.InsertRange(0, set.Warnings);
                combined.GroupCount = 0;
                combined.TemplateCount = 0;
            }
            SetPreviewMatrix(combined);
            previewScopes = set;
            if (set != null && set.GroupSummaryDiff != null)
                SetPreviewDiff(set.GroupSummaryDiff);

            string summaryBase = EliminationGateway.GroupSummarySheetNameFor(kind);
            string resultBase = EliminationGateway.MatrixSheetNameFor(kind);
            string diffBase = EliminationGateway.DiffSheetNameFor(kind);

            StringBuilder text = new StringBuilder();
            if (set != null)
            {
                text.AppendLine("层级合并模式：将新建输出工作簿，执行时选择保存位置；共 1 张" + summaryBase + " + "
                    + set.Scopes.Count + " 个合并报表、应生成 " + (1 + set.Scopes.Count * 2) + " 张工作表。");
                foreach (string error in set.Errors) text.AppendLine("阻断：" + error);
                int shownWarnings = 0;
                foreach (string warning in set.Warnings)
                {
                    if (shownWarnings++ >= 30) { text.AppendLine("…等共 " + set.Warnings.Count + " 条提示"); break; }
                    text.AppendLine("提示：" + warning);
                }
                List<string> usedNames = new List<string>();
                string summaryName = ScopeSheetCandidate(summaryBase, usedNames);
                text.AppendLine("[" + summaryName + "] 全部有效主体差异表 "
                    + (set.GroupSummaryDiff == null ? 0 : set.GroupSummaryDiff.Rows.Count) + " 行（仅差异表）");
                foreach (EliminationScopeResult scope in set.Scopes)
                {
                    string resultName = ScopeSheetCandidate(scope.SheetPrefix + resultBase, usedNames);
                    string diffName = ScopeSheetCandidate(scope.SheetPrefix + diffBase, usedNames);
                    int showMembers = Math.Min(scope.Members.Count, 6);
                    string memberText = showMembers > 0
                        ? string.Join("、", scope.Members.GetRange(0, showMembers).ToArray()) + (scope.Members.Count > showMembers ? " 等" : "")
                        : "无";
                    text.AppendLine("[" + scope.ReportName + "] 代表主体 " + scope.ScopeEntity + "；成员 " + scope.Members.Count
                        + " 个（" + memberText + "）；结果表 " + scope.Matrix.Rows.Count
                        + " 行" + (scope.Matrix.Rows.Count > 0 ? (scope.Matrix.Balanced ? "（借贷平衡）" : "（⚠ 借贷不平）") : "")
                        + "；差异表 " + scope.Diff.Rows.Count + " 行；工作表：" + resultName + "、" + diffName);
                }
                if (set.Errors.Count == 0 && set.Scopes.Count > 0)
                    text.AppendLine("请点「执行写入」，并在弹出的保存对话框中选择新工作簿保存位置。");
                else text.AppendLine("请修正上方阻断后重新预检。");
            }
            SetLog(text.ToString());
            if (set != null && set.Errors.Count > 0)
            {
                tabs.SelectedIndex = 3;
                banner.Status.SetStatus("存在阻断", AppleTone.Danger);
            }
            else if (set != null && set.Scopes.Count > 0)
            {
                tabs.SelectedIndex = 2;
                banner.Steps.ActiveIndex = 1;
                banner.Status.SetStatus("层级预检 · " + set.Scopes.Count + " 组报表", AppleTone.Ready);
            }
            UpdateBadges();
            RefreshActions();
        }

        internal static string ScopeSheetCandidate(string basis, IList<string> used)
        {
            string name = (basis ?? "").Trim();
            if (name.Length > 31)
            {
                int split = name.LastIndexOf('-');
                if (split > 0)
                {
                    string suffix = name.Substring(split);
                    if (suffix.Length < 31)
                    {
                        int prefixLength = Math.Min(split, 31 - suffix.Length);
                        name = name.Substring(0, prefixLength).TrimEnd() + suffix;
                    }
                    else name = name.Substring(0, 31);
                }
                else name = name.Substring(0, 31);
            }
            if (used == null) return name;
            string unique = WorkbookUi.UniqueName(name, used);
            used.Add(unique);
            return unique;
        }

        internal void SetPreviewMatrix(EliminationMatrix matrix)
        {
            if (IsDisposed) return;
            previewScopes = null;
            Entries.Rows.Clear();
            Entries.VirtualMode = false;
            virtualValues = null;
            previewMatrix = matrix;
            displayMatrix = matrix;
            BuildResultGrid(matrix);
            Entries.Rows.Clear();
            if (matrix == null) { UpdateBadges(); RefreshActions(); return; }

            if (matrix.Rows.Count >= 5000)
            {
                var handle = Entries.Handle;
                virtualValues = new object[matrix.Rows.Count][];
                Entries.VirtualMode = true;
                Entries.RowCount = matrix.Rows.Count;
            }
            else
            {
                var batch = new List<DataGridViewRow>();
                foreach (MatrixRow row in matrix.Rows)
                {
                    var display = new DataGridViewRow();
                    display.CreateCells(Entries, PreviewValues(row, matrix));
                    display.Tag = row;
                    batch.Add(display);
                }
                Entries.SuspendLayout();
                try { if (batch.Count > 0) Entries.Rows.AddRange(batch.ToArray()); }
                finally { Entries.ResumeLayout(false); }
            }
            Ui.AutoFitColumns(Entries);

            StringBuilder text = new StringBuilder();
            foreach (string error in matrix.Errors) text.AppendLine("阻断：" + error);
            int shown = Math.Min(matrix.Warnings.Count, 30);
            for (int i = 0; i < shown; i++) text.AppendLine("提示：" + matrix.Warnings[i]);
            if (matrix.Warnings.Count > 30) text.AppendLine("…等共 " + matrix.Warnings.Count + " 条提示");
            if (matrix.Errors.Count == 0)
            {
                text.AppendLine("交易对 " + matrix.GroupCount + " 组 × 年度 " + matrix.Years.Count
                    + " 个 → 结果底稿 " + matrix.Rows.Count + " 行"
                    + (previewDiff != null ? "、差异表 " + previewDiff.Rows.Count + " 行" : "")
                    + (matrix.Balanced ? "（借贷平衡）" : "（⚠ 借贷不平，请检查）"));
                if (matrix.Years.Count > 0) text.AppendLine("年度：" + string.Join("、", matrix.Years.ToArray()));
                if (matrix.SkippedRows > 0) text.AppendLine("跳过 " + matrix.SkippedRows + " 行（原因见上方提示）。");
                if (matrix.FilteredRows > 0) text.AppendLine("条件列筛掉 " + matrix.FilteredRows + " 行。");
                if (matrix.Rows.Count > 0) text.AppendLine("请核对「抵消差异预览」与「抵消结果底稿」，确认后点「执行写入」。");
                else text.AppendLine("没有可写入的抵消分录（差异表如有配对仍可在差异预览中查看）。");
            }
            SetLog(text.ToString());

            if (matrix.Errors.Count > 0)
            {
                tabs.SelectedIndex = 3;
                banner.Status.SetStatus("存在阻断", AppleTone.Danger);
            }
            else if (matrix.Rows.Count > 0)
            {
                tabs.SelectedIndex = 2;
                banner.Steps.ActiveIndex = 1;
                banner.Status.SetStatus(matrix.Balanced ? "预检就绪 · 借贷平衡" : "借贷不平 · 请核查",
                    matrix.Balanced ? AppleTone.Ready : AppleTone.Warning);
                tabs.SetSummary("配对 " + matrix.GroupCount + " 组 · 年度 " + matrix.Years.Count + " 个 · " + (matrix.Balanced ? "借贷平衡" : "借贷不平"),
                    matrix.Balanced ? ApplePalette.ReadyInk : ApplePalette.WarnInk);
            }
            else if (previewDiff != null && previewDiff.Rows.Count > 0)
            {
                tabs.SelectedIndex = 1;
                banner.Steps.ActiveIndex = 1;
                banner.Status.SetStatus("无非零抵消分录", AppleTone.Warning);
            }
            UpdateBadges();
            RefreshActions();
        }

        private static object[] PreviewValues(MatrixRow row, EliminationMatrix matrix)
        {
            int yearCount = (matrix != null && matrix.Years != null) ? matrix.Years.Count : 0;
            object[] values = new object[5 + yearCount * 2];
            values[0] = row.Entity;
            values[1] = row.Customer;
            values[2] = row.Note;
            values[3] = row.Adjustment;
            values[4] = row.Account;
            for (int i = 0; i < yearCount; i++)
            {
                string year = matrix.Years[i];
                MatrixAmount amount;
                if (row.Debit.TryGetValue(year, out amount)) values[5 + i * 2] = amount.Value;
                if (row.Credit.TryGetValue(year, out amount)) values[5 + i * 2 + 1] = amount.Value;
            }
            return values;
        }

        internal void SetHeaderRow(int row)
        { headerRow.Text = row.ToString(CultureInfo.InvariantCulture); }

        private void InvalidatePreview()
        {
            bool had = HasWritePreview();
            preview = null;
            previewDiff = null;
            previewMatrix = null;
            previewScopes = null;
            if (had && !busy && !canUndo)
            {
                banner.Steps.ActiveIndex = 0;
                banner.Status.SetStatus("需重新预检", AppleTone.Warning);
            }
            UpdateBadges();
            RefreshActions();
        }

        private bool HasWritePreview()
        {
            if (previewScopes != null) return previewScopes.Errors.Count == 0 && previewScopes.Scopes.Count > 0;
            return previewMatrix != null && previewMatrix.Rows.Count > 0 && previewMatrix.Errors.Count == 0;
        }

        private void UpdateBadges()
        {
            if (tabs == null) return;
            int mapped = 0;
            foreach (ResultGrid g in new[] { Map, MapRight })
            {
                foreach (DataGridViewRow row in g.Rows)
                {
                    string roleText = Convert.ToString(row.Cells["role"].Value);
                    if (!string.IsNullOrEmpty(roleText) && roleText != EliminationEngine.RoleText(EliminationRole.Ignore))
                        mapped++;
                }
            }
            int totalCols = MapRowCount;
            tabs.SetBadge(0, mapped > 0 ? mapped : (totalCols > 0 ? totalCols : -1));
            tabs.SetBadge(1, DiffEntries.Rows.Count > 0 ? DiffEntries.Rows.Count : -1);
            int entryRows = Entries.VirtualMode ? Entries.RowCount : Entries.Rows.Count;
            tabs.SetBadge(2, entryRows > 0 ? entryRows : -1);
            int alerts = 0;
            if (previewScopes != null) alerts = previewScopes.Errors.Count + previewScopes.Warnings.Count;
            else if (previewMatrix != null) alerts = previewMatrix.Errors.Count + previewMatrix.Warnings.Count;
            else if (preview != null) alerts = preview.Errors.Count + preview.Warnings.Count;
            tabs.SetBadge(3, alerts > 0 ? alerts : -1);
        }

        internal void SetStatus(string text)
        {
            if (IsDisposed) return;
            if (!InvokeRequired)
            {
                hint.Text = text;
                tabs.SetSummary(text, ApplePalette.InkSecondary);
                if (busy) progress.Report(text, 0, 0, "");
                return;
            }
            if (IsHandleCreated) BeginInvoke((MethodInvoker)delegate
            {
                if (!IsDisposed) { hint.Text = text; tabs.SetSummary(text, ApplePalette.InkSecondary); }
            });
        }

        internal void AppendLog(string text)
        {
            if (IsDisposed) return;
            if (!IsHandleCreated) { pendingLog.AppendLine(DateTime.Now.ToString("HH:mm:ss") + "  " + text); return; }
            BeginInvoke((MethodInvoker)delegate
            { logView.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + text + "\r\n"); });
        }

        private readonly StringBuilder pendingLog = new StringBuilder();

        internal void SetLog(string text)
        { logView.Clear(); logView.AppendText(text ?? ""); }

        internal void SetBusy(bool value)
        {
            busy = value;
            RefreshActions();
            if (value)
            {
                banner.Status.SetStatus("正在处理", AppleTone.Active);
                progress.Begin("准备处理");
            }
            else
            {
                progress.End("本次操作结束", false);
                progress.Clear();
            }
        }

        internal void ReportProgress(string stage, int completed, int total, string item)
        {
            progress.Report(stage, completed, total, item);
        }

        internal void MarkUndone()
        {
            canUndo = false;
            preview = null;
            previewDiff = null;
            previewMatrix = null;
            previewScopes = null;
            DiffEntries.Rows.Clear();
            Entries.Rows.Clear();
            Entries.VirtualMode = false;
            virtualValues = null;
            displayMatrix = null;
            banner.Steps.ActiveIndex = 0;
            banner.Status.SetStatus("已还原", AppleTone.Neutral);
            UpdateBadges();
            RefreshActions();
        }

        internal bool IsBusy { get { return busy; } }
        internal bool CanUndo { get { return canUndo; } }
        internal EliminationKind Kind { get { return kind; } }
        internal int MapRowCount { get { return Map.Rows.Count + MapRight.Rows.Count; } }

        private void CenterMapSplitter()
        {
            if (mapSplit == null) return;
            int width = mapSplit.Width;
            if (width <= 0) return;
            int want = 160;
            if (width >= want * 2 + mapSplit.SplitterWidth)
            {
                try { mapSplit.Panel1MinSize = want; mapSplit.Panel2MinSize = want; } catch { }
            }
            int min = mapSplit.Panel1MinSize;
            int max = width - mapSplit.Panel2MinSize - mapSplit.SplitterWidth;
            if (max <= min) return;
            int distance = width / 2;
            if (distance < min) distance = min;
            if (distance > max) distance = max;
            try { mapSplit.SplitterDistance = distance; } catch { }
        }

        private void FitDynamicWidths()
        {
            if (IsDisposed) return;
            Ui.FitComboWidth(sourceSheet, 165);
            Ui.FitComboWidth(targetSheet, 165);
            Ui.FitComboWidth(diffSheet, 165);
            Ui.FitButtonWidth(Preview, 146, 24);
            Ui.FitButtonWidth(Execute, 114, 24);
            Ui.FitButtonWidth(Stop, 106, 24);
            Ui.FitButtonWidth(Confirm, 106, 24);
            Ui.FitButtonWidth(CopyLog, 102, 24);
        }

        private void RefreshActions()
        {
            bool idle = !busy && !canUndo;
            sourcePath.Enabled = idle;
            sourceSheet.Enabled = idle;
            headerRow.Enabled = idle;
            targetSheet.Enabled = idle;
            diffSheet.Enabled = idle;
            startCell.Enabled = idle;
            fullColumnRefs.Enabled = totalRow.Enabled = gapRows.Enabled = idle;
            MapRight.ReadOnly = Map.ReadOnly = !idle;
            Preview.Enabled = idle;
            Execute.Enabled = idle && HasWritePreview();
            Stop.Enabled = busy || canUndo;
            Confirm.Enabled = !busy && canUndo;
            CopyLog.Enabled = true;

            if (canUndo && !busy)
            {
                BatchFormStyle.Primary(Confirm);
                BatchFormStyle.DangerSoft(Stop);
                BatchFormStyle.Secondary(Preview);
                BatchFormStyle.Secondary(Execute);
                banner.Steps.ActiveIndex = 2;
                banner.Status.SetStatus("已写入 · 可还原", AppleTone.Warning);
            }
            else
            {
                BatchFormStyle.Secondary(Confirm);
                if (busy) BatchFormStyle.DangerSoft(Stop); else BatchFormStyle.Secondary(Stop);
                BatchFormStyle.Highlight(Preview, Execute, Execute.Enabled);
            }
        }

        internal void MarkWritten()
        {
            canUndo = true;
            RefreshActions();
        }

        public Size MeasureDefaultClient()
        {
            root.PerformLayout();
            return new Size(DialogSizing.LogicalClient(this).Width, 680);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { e.Handled = true; e.SuppressKeyPress = true; Close(); }
            if (e.Control && e.Shift && e.KeyCode == Keys.P) { e.Handled = true; if (Preview.Enabled && PreviewRequested != null) PreviewRequested(); }
            if (e.Control && e.Shift && e.KeyCode == Keys.W) { e.Handled = true; if (Execute.Enabled && ExecuteRequested != null) ExecuteRequested(); }
            if (e.Control && e.Shift && e.KeyCode == Keys.C) { e.Handled = true; try { Clipboard.SetDataObject(logView.Text, true); } catch { } }
            base.OnKeyDown(e);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (busy)
            {
                if (CancelPreview != null) { CancelPreview(); base.OnFormClosing(e); return; }
                e.Cancel = true;
                AppendLog("正在处理，请等待当前步骤结束再关闭。");
                return;
            }
            if (canUndo)
                AppendLog("本批仍可还原；如需保留现场，请关闭前先点「取消操作」或「确认操作」。");
            base.OnFormClosing(e);
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            FitDynamicWidths();
            CenterMapSplitter();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (pendingLog.Length > 0)
            {
                logView.AppendText(pendingLog.ToString());
                pendingLog.Length = 0;
            }
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            CenterMapSplitter();
            RetryEmptySheets(sourcePath.Text);
            FitDynamicWidths();
        }
    }
}
