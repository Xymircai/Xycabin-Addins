using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Windows.Forms;

namespace Excel_Iterate
{
    // =====================================================================
    // 跨工作簿表头匹配合并 —— 统一工作台界面
    //
    // 只做参数收集与结果呈现；一切 COM 通过事件抛回 Connect，在 Ribbon
    // 宿主线程执行（不继承 FileToolForm —— 跨线程调 WPS COM 是项目红线）。
    // =====================================================================

    internal sealed class MergeHeadersForm : Form, IDialogDefaultLayout
    {
        private readonly TextBox targetPath = new TextBox { Width = 250, Name = "targetWorkbook" };
        private readonly ComboBox targetSheet = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, Width = 165, Name = "targetSheetBox" };
        private readonly TextBox targetHeaderRow = new TextBox { Width = 56, Text = "1", Name = "targetHeaderRowBox" };
        private readonly Label missingLabel = new Label();
        private readonly Label hint = Ui.Label("", 9, false);
        private readonly RichTextBox logView = new RichTextBox
        { ReadOnly = true, WordWrap = true, ScrollBars = RichTextBoxScrollBars.Vertical, Dock = DockStyle.Fill, BorderStyle = BorderStyle.None, BackColor = Color.White };
        private readonly UiTaskProgress progress = new UiTaskProgress { Name = "auditProgress" };
        private readonly AuditWorkbenchBanner banner;
        private readonly AuditWorkbenchTabs tabs;
        private readonly TableLayoutPanel root;

        internal readonly ResultGrid Sources = new ResultGrid();
        internal readonly ResultGrid Map = new ResultGrid();
        internal readonly ResultGrid Samples = new ResultGrid();
        internal readonly RoundedButton Preview, Execute, Stop, Confirm, CopyLog;
        private readonly RoundedButton addSource, removeSource, pickTarget;

        private MergeMatchResult match;
        private bool busy;
        private bool canUndo;
        private bool missingAcknowledged;

        internal event Action PreviewRequested;
        internal event Action ExecuteRequested;
        internal event Action UndoRequested;
        internal event Action ConfirmRequested;
        internal event Action<string> TargetSheetsRequested;
        internal event Action<string> SourceSheetsRequested;

        internal MergeHeadersForm()
        {
            Text = "跨工作簿表头匹配合并";
            DialogSizing.Prepare(this, "merge.headers", "table", Ui.Blue);
            BatchFormStyle.ApplyCanvas(this);
            BatchFormStyle.Paths(this, targetPath);
            BatchFormStyle.StyleLog(logView);
            KeyPreview = true;

            banner = new AuditWorkbenchBanner(
                "跨工作簿表头匹配合并",
                "按表头列名智能对齐多份来源工作簿，自动追加数据行并重写平移公式与跨表引用。",
                "merge", "目标与来源", "映射与公式预检", "合并与确认");
            banner.Status.SetStatus("待添加来源", AppleTone.Neutral);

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
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 186)); // 1 Side-by-side Target & Sources cards
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // 2 Segmented Tabs + Pages
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // 3 Progress
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // 4 Split Footer

            // ---- 顶部双栏卡片：左 = 目标工作簿配置，右 = 来源工作簿清单 ----
            TableLayoutPanel topSplit = new BufferedTableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 8),
                BackColor = ApplePalette.Canvas
            };
            topSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 43f));
            topSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 57f));
            topSplit.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            pickTarget = BatchFormStyle.Button("选择目标…", 104);
            pickTarget.Name = "pickTargetButton";
            Ui.FitButtonWidth(pickTarget, 104);
            pickTarget.Click += delegate { PickFile(false); };

            FlowLayoutPanel targetFields = new BufferedFlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                WrapContents = true,
                Name = "targetRow",
                BackColor = Color.White,
                Margin = Padding.Empty
            };
            targetFields.Controls.Add(Ui.Grip(targetPath, "目标工作簿"));
            targetFields.Controls.Add(Ui.Grip(pickTarget, (Control)null));
            targetFields.Controls.Add(Ui.Grip(targetSheet, "工作表"));
            targetFields.Controls.Add(Ui.Grip(targetHeaderRow, "表头行"));

            hint.ForeColor = ApplePalette.InkSecondary;
            hint.AutoSize = true;
            hint.Dock = DockStyle.Top;
            hint.Margin = new Padding(3, 6, 3, 2);
            hint.Text = "将来源同名列追加至目标已有数据下方；表头行默认第 1 行。";

            missingLabel.AutoSize = true;
            missingLabel.Dock = DockStyle.Top;
            missingLabel.ForeColor = ApplePalette.DangerInk;
            missingLabel.BackColor = ApplePalette.DangerBack;
            missingLabel.Padding = new Padding(6, 3, 6, 3);
            missingLabel.Margin = new Padding(3, 4, 3, 0);
            missingLabel.Font = Ui.MakeFont(8.8f, FontStyle.Bold, Font);
            missingLabel.Visible = false;

            Panel targetBody = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.White };
            TableLayoutPanel targetStack = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Color.White,
                Margin = Padding.Empty
            };
            targetStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            targetStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            targetStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            targetStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            targetStack.Controls.Add(targetFields, 0, 0);
            targetStack.Controls.Add(hint, 0, 1);
            targetStack.Controls.Add(missingLabel, 0, 2);
            targetBody.Controls.Add(targetStack);
            targetBody.ClientSizeChanged += delegate
            {
                int w = Math.Max(120, targetBody.ClientSize.Width - 10);
                hint.MaximumSize = new Size(w, 0);
                missingLabel.MaximumSize = new Size(w, 0);
            };

            AppleSurface targetCard = AuditWorkbenchCards.SectionCard("目标工作簿配置", targetBody, Ui.Blue);
            targetCard.Margin = new Padding(0, 0, 6, 0);

            addSource = BatchFormStyle.Button("＋ 添加来源…", 118);
            removeSource = BatchFormStyle.ActionButton("移除选中", 96);
            addSource.Name = "addSourceButton";
            removeSource.Name = "removeSourceButton";
            Ui.FitButtonWidth(addSource, 118);
            Ui.FitButtonWidth(removeSource, 96);
            addSource.Click += delegate { PickFile(true); };
            removeSource.Click += delegate { RemoveSelectedSource(); };

            BuildSourcesGrid();
            AppleSurface sourceCard = AuditWorkbenchCards.SectionCard("来源工作簿清单", Sources, Ui.Lake, addSource, removeSource);
            sourceCard.Margin = new Padding(6, 0, 0, 0);

            topSplit.Controls.Add(targetCard, 0, 0);
            topSplit.Controls.Add(sourceCard, 1, 0);

            // ---- 下部工作台分段标签页 ----
            BuildMapGrid();
            BuildSamplesGrid();

            AppleSurface mapCard = AuditWorkbenchCards.SectionCard("同名列映射与起始写入行核对", Map, Ui.Blue);
            AppleSurface sampleCard = AuditWorkbenchCards.SectionCard("公式平移与跨表引用重写样本（最多展示前 50 条）", Samples, Ui.Green);
            AppleSurface logCard = AuditWorkbenchCards.SectionCard("预检诊断与合并执行报告", logView, Ui.Indigo);

            tabs = new AuditWorkbenchTabs("表头匹配合并工作台视图");
            Panel pageHost;
            AuditWorkbenchTabs.CreatePageHost(out pageHost, mapCard, sampleCard, logCard);
            tabs.AddTab("列映射预览", mapCard);
            tabs.AddTab("公式重写样本", sampleCard);
            tabs.AddTab("预检与合并报告", logCard);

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
            Execute = BatchFormStyle.ActionButton("执行合并", 114);
            Stop = BatchFormStyle.ActionButton("取消操作", 106);
            Confirm = BatchFormStyle.ActionButton("确认操作", 106);
            CopyLog = BatchFormStyle.ActionButton("复制日志", 102);

            FlowLayoutPanel leftTools = Ui.ActionBar();
            leftTools.BackColor = ApplePalette.Canvas;
            leftTools.Controls.Add(CopyLog);

            ToolTip tip = new ToolTip();
            tip.SetToolTip(Preview, "读取目标与来源的表头并生成匹配结果（Ctrl+Shift+P）");
            tip.SetToolTip(Execute, "按匹配结果追加写入目标工作簿（Ctrl+Shift+W）");
            tip.SetToolTip(Stop, "用写入前的快照还原目标工作表");
            tip.SetToolTip(Confirm, "确认本次结果，结束可还原状态（文件备份保留）");
            Disposed += delegate { tip.Dispose(); };

            Preview.Click += delegate { if (PreviewRequested != null) PreviewRequested(); };
            Execute.Click += delegate { if (ExecuteRequested != null) ExecuteRequested(); };
            Stop.Click += delegate
            {
                if (busy)
                {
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

            root.HandleCreated += delegate
            {
                root.RowStyles[1].Height = Ui.Px(root, 186);
            };
            root.Controls.Add(banner, 0, 0);
            root.Controls.Add(topSplit, 0, 1);
            root.Controls.Add(workspace, 0, 2);
            root.Controls.Add(progress, 0, 3);
            root.Controls.Add(BatchFormStyle.Footer(leftTools, Stop, Confirm, Preview, Execute), 0, 4);
            Controls.Add(root);

            RefreshActions();
        }

        // ------------------------ 网格 ------------------------

        private void BuildSourcesGrid()
        {
            Sources.Dock = DockStyle.Fill;
            Sources.AllowUserToAddRows = false;
            Sources.AllowUserToDeleteRows = false;
            Sources.AllowUserToResizeRows = false;
            Sources.RowHeadersVisible = false;
            Sources.MultiSelect = false;
            Sources.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            Sources.AutoGenerateColumns = false;
            Sources.ScrollBars = ScrollBars.Both;
            Sources.RowTemplate.Height = 30;
            Sources.EnableHeadersVisualStyles = false;
            Sources.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            Sources.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            Sources.ShowCellToolTips = true;

            DataGridViewTextBoxColumn wbCol = new DataGridViewTextBoxColumn { Name = "workbook", HeaderText = "来源工作簿", ReadOnly = true, Width = 175, SortMode = DataGridViewColumnSortMode.NotSortable };
            wbCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            DataGridViewComboBoxColumn sheetCol = new DataGridViewComboBoxColumn { Name = "sheet", HeaderText = "工作表", Width = 130, SortMode = DataGridViewColumnSortMode.NotSortable };
            sheetCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            DataGridViewTextBoxColumn hrCol = new DataGridViewTextBoxColumn { Name = "headerRow", HeaderText = "表头行", Width = 72, SortMode = DataGridViewColumnSortMode.NotSortable };
            hrCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            DataGridViewTextBoxColumn stCol = new DataGridViewTextBoxColumn { Name = "status", HeaderText = "状态", ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, MinimumWidth = 140, SortMode = DataGridViewColumnSortMode.NotSortable };
            stCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            Sources.Columns.Add(wbCol);
            Sources.Columns.Add(sheetCol);
            Sources.Columns.Add(hrCol);
            Sources.Columns.Add(stCol);
            Sources.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };
            AuditGridHelper.StyleGrid(Sources, "点击右上角“＋ 添加来源…”选择一份或多份待合并工作簿。", "status");
        }

        private void BuildMapGrid()
        {
            Map.Dock = DockStyle.Fill;
            Map.AllowUserToAddRows = false;
            Map.AllowUserToDeleteRows = false;
            Map.AllowUserToResizeRows = false;
            Map.RowHeadersVisible = false;
            Map.MultiSelect = false;
            Map.ReadOnly = true;
            Map.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            Map.AutoGenerateColumns = false;
            Map.ScrollBars = ScrollBars.Both;
            Map.RowTemplate.Height = 30;
            Map.EnableHeadersVisualStyles = false;
            Map.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            Map.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            Map.ShowCellToolTips = true;

            MakeColumn(Map, "source", "来源工作簿", 170, 300);
            MakeColumn(Map, "sheet", "工作表", 120, 200);
            MakeColumn(Map, "header", "表头列名", 150, 260);
            MakeColumn(Map, "srcCol", "源列", 64, 100);
            MakeColumn(Map, "tgtCol", "目标列", 68, 100);
            MakeColumn(Map, "mapping", "映射", 104, 150);
            MakeColumn(Map, "rows", "行数", 68, 100);
            MakeColumn(Map, "startRow", "写入起始行", 100, 140);
            MakeColumn(Map, "status", "状态", 160, 0);
            Map.Columns[Map.Columns.Count - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Map.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };
            AuditGridHelper.CenterNonMoneyColumns(Map);
            AuditGridHelper.StyleGrid(Map, "添加来源工作簿后点击“读取表头并预检”，在此核对同名列对齐关系。", "status");
        }

        private void BuildSamplesGrid()
        {
            Samples.Dock = DockStyle.Fill;
            Samples.AllowUserToAddRows = false;
            Samples.AllowUserToDeleteRows = false;
            Samples.RowHeadersVisible = false;
            Samples.MultiSelect = false;
            Samples.ReadOnly = true;
            Samples.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            Samples.AutoGenerateColumns = false;
            Samples.ScrollBars = ScrollBars.Both;
            Samples.RowTemplate.Height = 30;
            Samples.EnableHeadersVisualStyles = false;
            Samples.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            Samples.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            Samples.ShowCellToolTips = true;

            MakeColumn(Samples, "source", "来源", 150, 260);
            MakeColumn(Samples, "cell", "源单元格", 96, 140);
            MakeColumn(Samples, "before", "原公式", 240, 420);
            MakeColumn(Samples, "after", "新公式", 240, 420);
            MakeColumn(Samples, "note", "备注", 160, 0);
            Samples.Columns[Samples.Columns.Count - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Samples.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; };
            AuditGridHelper.CenterNonMoneyColumns(Samples);
            AuditGridHelper.StyleGrid(Samples, "当来源包含公式时，预检或合并后在此展示重写前后的公式对照样本。");
        }

        private static void MakeColumn(DataGridView grid, string name, string header, int width, int cap)
        {
            DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn();
            column.Name = name;
            column.HeaderText = header;
            column.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            column.MinimumWidth = 50;
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
            Font headerFont = grid.ColumnHeadersDefaultCellStyle.Font ?? grid.Font;
            int needed = TextRenderer.MeasureText(header, headerFont).Width + 32;
            column.Width = Math.Max(width, needed);
            if (cap > 0) column.Tag = Math.Max(cap, needed);
            grid.Columns.Add(column);
        }

        // ------------------------ 数据 ------------------------

        internal MergeRequest BuildRequest()
        {
            MergeRequest request = new MergeRequest();
            request.Target.Path = targetPath.Text.Trim();
            request.Target.DisplayName = MergeWorkbookSpec.Display(request.Target.Path);
            request.Target.SheetName = targetSheet.Text.Trim();
            int headerRow;
            if (!int.TryParse(targetHeaderRow.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out headerRow)) headerRow = 1;
            request.Target.HeaderRow = headerRow;
            if (request.Target.SheetNames.Count == 0 && targetSheet.Items.Count > 0)
                foreach (object item in targetSheet.Items) request.Target.SheetNames.Add(Convert.ToString(item));

            foreach (DataGridViewRow row in Sources.Rows)
            {
                MergeWorkbookSpec spec = row.Tag as MergeWorkbookSpec;
                if (spec == null) continue;
                string sheetName = Convert.ToString(row.Cells["sheet"].Value);
                spec.SheetName = sheetName == null ? "" : sheetName.Trim();
                int sourceRow;
                if (!int.TryParse(Convert.ToString(row.Cells["headerRow"].Value), NumberStyles.None, CultureInfo.InvariantCulture, out sourceRow)) sourceRow = 1;
                spec.HeaderRow = sourceRow;
                request.Sources.Add(spec);
            }
            return request;
        }

        private void PickFile(bool asSource)
        {
            if (busy || canUndo) return;
            if (DialogPreviewFactory.IsConstructing) return;
            string[] selected = HostDialogService.OpenFiles(this);
            if (selected == null || selected.Length == 0) return;
            foreach (string path in selected)
            {
                if (!asSource)
                {
                    targetPath.Text = path;
                    targetSheet.Items.Clear();
                    targetSheet.Text = "";
                    if (TargetSheetsRequested != null) TargetSheetsRequested(path);
                    continue;
                }
                if (AddSource(path)) continue;
            }
        }

        private bool AddSource(string path)
        {
            foreach (DataGridViewRow existing in Sources.Rows)
            {
                MergeWorkbookSpec current = existing.Tag as MergeWorkbookSpec;
                if (current == null) continue;
                if (string.Equals(current.Path, path, StringComparison.OrdinalIgnoreCase)) return false;
            }
            MergeWorkbookSpec spec = new MergeWorkbookSpec();
            spec.Path = path;
            spec.DisplayName = MergeWorkbookSpec.Display(path);
            spec.HeaderRow = 1;
            int index = Sources.Rows.Add(spec.DisplayName, "", "1", "正在读取工作表…");
            Sources.Rows[index].Tag = spec;
            banner.Status.SetStatus("已选 " + Sources.Rows.Count + " 个来源", AppleTone.Neutral);
            if (SourceSheetsRequested != null) SourceSheetsRequested(path);
            return true;
        }

        internal void SetSourceSheets(string path, List<string> names, string error)
        {
            if (IsDisposed) return;
            foreach (DataGridViewRow row in Sources.Rows)
            {
                MergeWorkbookSpec spec = row.Tag as MergeWorkbookSpec;
                if (spec == null || !string.Equals(spec.Path, path, StringComparison.OrdinalIgnoreCase)) continue;
                if (!string.IsNullOrEmpty(error))
                {
                    row.Cells["status"].Value = "失败：" + error;
                    return;
                }
                spec.SheetNames.Clear();
                if (names != null) spec.SheetNames.AddRange(names);
                DataGridViewComboBoxCell cell = row.Cells["sheet"] as DataGridViewComboBoxCell;
                if (cell != null)
                {
                    cell.Items.Clear();
                    foreach (string name in spec.SheetNames) cell.Items.Add(name);
                    row.Cells["sheet"].Value = spec.SheetNames.Count > 0 ? spec.SheetNames[0] : "";
                }
                row.Cells["status"].Value = spec.SheetNames.Count == 0 ? "无可见工作表" : "待预检";
                return;
            }
        }

        internal bool IsCurrentTarget(string path) { return !busy && targetPath.Text == path; }

        internal void SetTarget(string path, string sheet)
        {
            if (IsDisposed) return;
            targetPath.Text = path == null ? "" : path;
            if (!string.IsNullOrEmpty(sheet)) targetSheet.Text = sheet;
        }

        internal void SetTargetSheets(List<string> names, string error)
        {
            if (IsDisposed) return;
            if (!string.IsNullOrEmpty(error)) { AppendLog("读取目标工作簿的工作表失败：" + error); return; }
            targetSheet.Items.Clear();
            if (names == null) return;
            foreach (string name in names) targetSheet.Items.Add(name);
            if (targetSheet.Items.Count > 0) targetSheet.Text = Convert.ToString(targetSheet.Items[0]);
            Ui.FitComboWidth(targetSheet, 165);
        }

        private void RemoveSelectedSource()
        {
            if (busy || canUndo) return;
            if (Sources.SelectedRows.Count == 0) return;
            Sources.Rows.Remove(Sources.SelectedRows[0]);
            match = null;
            missingAcknowledged = false;
            missingLabel.Visible = false;
            Map.Rows.Clear();
            Samples.Rows.Clear();
            UpdateBadges();
            banner.Steps.ActiveIndex = 0;
            banner.Status.SetStatus(Sources.Rows.Count > 0 ? "待预检" : "待添加来源", AppleTone.Neutral);
            RefreshActions();
        }

        internal void SetMatch(MergeRequest request, MergeMatchResult result)
        {
            match = result;
            missingAcknowledged = result != null && !result.HasMissing;

            if (targetSheet.Items.Count == 0 || request.Target.SheetNames.Count > 0)
            {
                targetSheet.Items.Clear();
                foreach (string name in request.Target.SheetNames) targetSheet.Items.Add(name);
                if (!string.IsNullOrEmpty(request.Target.SheetName)) targetSheet.Text = request.Target.SheetName;
            }
            foreach (DataGridViewRow row in Sources.Rows)
            {
                MergeWorkbookSpec spec = row.Tag as MergeWorkbookSpec;
                if (spec == null) continue;
                DataGridViewComboBoxCell cell = row.Cells["sheet"] as DataGridViewComboBoxCell;
                if (cell == null || spec.SheetNames.Count == 0) continue;
                cell.Items.Clear();
                foreach (string name in spec.SheetNames) cell.Items.Add(name);
            }

            Map.Rows.Clear();
            Samples.Rows.Clear();
            if (result == null) { UpdateBadges(); RefreshActions(); return; }

            for (int i = 0; i < result.Sources.Count && i < request.Sources.Count; i++)
            {
                MergeSourcePlan plan = result.Sources[i];
                MergeWorkbookSpec spec = request.Sources[i];
                Sources.Rows[i].Cells["status"].Value = plan.Maps.Count + " 列匹配 / " + plan.Missing.Count + " 列缺失";
                foreach (MergeColumnMap map in plan.Maps)
                {
                    int index = Map.Rows.Add(spec.DisplayName, plan.SheetName, map.Header, map.SourceLetter,
                        map.TargetLetter, map.SourceLetter + " → " + map.TargetLetter,
                        map.RowCount, map.TargetStartRow, plan.StartRowsDiffer ? "警告：起始行不同" : "通过 · 待写入");
                    Map.Rows[index].Tag = map;
                }
                foreach (string missing in plan.Missing)
                    Map.Rows.Add(spec.DisplayName, plan.SheetName, missing, "", "", "", 0, 0, "警告：目标缺失");
            }
            Ui.AutoFitColumns(Map);

            if (result.HasMissing)
            {
                missingLabel.Text = "⚠ " + MergePlanText.MissingText(result).Replace("\r\n", " ").Trim();
                missingLabel.Visible = true;
            }
            else missingLabel.Visible = false;

            StringBuilder text = new StringBuilder();
            foreach (string blocking in result.Blocking) text.AppendLine("阻断：" + blocking);
            foreach (string warning in result.Warnings) text.AppendLine("提示：" + warning);
            if (result.Blocking.Count == 0)
                text.AppendLine("预检完成：" + result.MappedColumns + " 列匹配、"
                    + result.TotalCells + " 个单元格待写入。请点「执行合并」。");
            SetLog(text.ToString());

            if (result.Blocking.Count > 0)
            {
                tabs.SelectedIndex = 2;
                banner.Status.SetStatus("存在阻断", AppleTone.Danger);
            }
            else
            {
                tabs.SelectedIndex = 0;
                banner.Steps.ActiveIndex = 1;
                banner.Status.SetStatus("匹配 " + result.MappedColumns + " 列", result.HasMissing ? AppleTone.Warning : AppleTone.Ready);
                tabs.SetSummary("匹配 " + result.MappedColumns + " 列 · 待写入 " + result.TotalCells + " 格", ApplePalette.ReadyInk);
            }
            UpdateBadges();
            RefreshActions();
        }

        internal void SetReport(MergeReport report)
        {
            if (report == null) return;
            Samples.Rows.Clear();
            foreach (MergeRewriteSample sample in report.Samples)
            {
                if (Samples.Rows.Count >= 50) break;
                Samples.Rows.Add(sample.Source, sample.Cell, sample.Before, sample.After, sample.Note);
            }
            Ui.AutoFitColumns(Samples);
            SetLog(MergePlanText.ReportText(report, MergeWorkbookSpec.Display(targetPath.Text.Trim())));
            if (report.BackupPath.Length > 0) canUndo = true;
            tabs.SelectedIndex = Samples.Rows.Count > 0 ? 1 : 2;
            UpdateBadges();
            RefreshActions();
        }

        internal void SetSamples(List<MergeRewriteSample> samples)
        {
            Samples.Rows.Clear();
            if (samples == null) { UpdateBadges(); return; }
            foreach (MergeRewriteSample sample in samples)
            {
                if (Samples.Rows.Count >= 50) break;
                Samples.Rows.Add(sample.Source, sample.Cell, sample.Before, sample.After, sample.Note);
            }
            Ui.AutoFitColumns(Samples);
            UpdateBadges();
        }

        private void UpdateBadges()
        {
            if (tabs == null) return;
            tabs.SetBadge(0, Map.Rows.Count > 0 ? Map.Rows.Count : -1);
            tabs.SetBadge(1, Samples.Rows.Count > 0 ? Samples.Rows.Count : -1);
            int alerts = match != null ? (match.Blocking.Count + match.Warnings.Count) : 0;
            tabs.SetBadge(2, alerts > 0 ? alerts : -1);
        }

        internal void SetStatus(string text)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { BeginInvoke((MethodInvoker)delegate { SetStatus(text); }); return; }
            hint.Text = text;
            tabs.SetSummary(text, ApplePalette.InkSecondary);
            if (busy) progress.Report(text, 0, 0, "");
        }

        internal void AppendLog(string text)
        {
            if (IsDisposed || !IsHandleCreated) return;
            BeginInvoke((MethodInvoker)delegate
            { logView.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + text + "\r\n"); });
        }

        internal void SetLog(string text)
        { logView.Clear(); logView.AppendText(text ?? ""); }

        internal void SetBusy(bool value)
        {
            busy = value;
            RefreshActions();
            if (value)
            {
                banner.Status.SetStatus("正在合并", AppleTone.Active);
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
            banner.Steps.ActiveIndex = 0;
            banner.Status.SetStatus("已还原", AppleTone.Neutral);
            RefreshActions();
        }

        internal bool IsBusy { get { return busy; } }
        internal bool CanUndo { get { return canUndo; } }
        internal MergeMatchResult Match { get { return match; } }
        internal bool MissingAcknowledged
        {
            get { return missingAcknowledged; }
            set { missingAcknowledged = value; RefreshActions(); }
        }

        private void RefreshActions()
        {
            bool idle = !busy && !canUndo;
            targetPath.Enabled = targetSheet.Enabled = targetHeaderRow.Enabled = idle;
            pickTarget.Enabled = addSource.Enabled = removeSource.Enabled = idle;
            Sources.ReadOnly = !idle;
            Preview.Enabled = idle;
            Execute.Enabled = idle && match != null && match.Blocking.Count == 0
                && match.MappedColumns > 0 && missingAcknowledged;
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
                banner.Status.SetStatus("已合并 · 可还原", AppleTone.Warning);
            }
            else
            {
                BatchFormStyle.Secondary(Confirm);
                if (busy) BatchFormStyle.DangerSoft(Stop); else BatchFormStyle.Secondary(Stop);
                BatchFormStyle.Highlight(Preview, Execute, Execute.Enabled);
            }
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
                e.Cancel = true;
                AppendLog("正在处理，请等待当前步骤结束再关闭。");
                return;
            }
            if (canUndo)
                AppendLog("本批仍可还原；如需保留现场，请关闭前先点「取消操作」或「确认操作」。");
            base.OnFormClosing(e);
        }
    }
}
