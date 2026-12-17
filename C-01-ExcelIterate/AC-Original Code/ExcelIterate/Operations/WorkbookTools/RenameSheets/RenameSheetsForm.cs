using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class RenameSheetsForm : Form
    {
        private readonly WorkbookToolSources sources;
        private readonly RenameSheetsHost host;
        private readonly Func<bool> begin;
        private readonly Action end;
        private readonly RadioButton current = WorkbookToolUi.Scope("当前工作簿", true);
        private readonly RadioButton open = WorkbookToolUi.Scope("已打开工作簿", false);
        private readonly RadioButton files = WorkbookToolUi.Scope("选择工作簿", false);
        private readonly RadioButton folder = WorkbookToolUi.Scope("选择文件夹", false);
        private readonly TextBox location = new TextBox { Dock = DockStyle.Fill, ReadOnly = true, AccessibleName = "选定范围" };
        private readonly CheckedListBox openList = new CheckedListBox { Dock = DockStyle.Fill, CheckOnClick = true, IntegralHeight = false,
            HorizontalScrollbar = true, AccessibleName = "勾选已打开的工作簿" };
        private readonly RoundedButton browse = WorkbookToolUi.Button("选择…", 100, false);
        private readonly RoundedButton scan = WorkbookToolUi.Button("扫描工作表", 112, false);
        private readonly RoundedButton apply = WorkbookToolUi.Button("应用并保存", 122, true);
        private readonly RoundedButton stop = WorkbookToolUi.Button("停止", 78, false);
        private readonly DataGridView grid = new DataGridView { Name = "renameSheetsGrid", Dock = DockStyle.Fill,
            AllowUserToAddRows = false, AllowUserToDeleteRows = false, RowHeadersVisible = false, MultiSelect = false,
            AccessibleName = "工作表命名预览" };
        private readonly ListBox results = new ListBox { Dock = DockStyle.Fill, HorizontalScrollbar = true,
            IntegralHeight = false, AccessibleName = "逐簿处理结果" };
        private readonly Label status = Ui.Label("", 9, true);
        private readonly Timer timer = new Timer { Interval = 20 };
        private readonly TableLayoutPanel scope;
        private readonly TableLayoutPanel preview;
        private IEnumerator<string> steps;
        private bool cancelRequested, closeAfter, scanValid;
        private string[] selectedFiles = new string[0];
        private string selectedFolder;
        private List<RenameSheetSnapshot> snapshots = new List<RenameSheetSnapshot>();

        internal RenameSheetsForm(WorkbookToolSources sources, RenameSheetsHost host, Func<bool> begin, Action end)
        {
            this.sources = sources;
            this.host = host;
            this.begin = begin;
            this.end = end;
            Text = "命名簿表";
            BackColor = ExcelTaskUi.Canvas;
            DialogSizing.Prepare(this, "workbooks.renameSheets", "table", Ui.Blue);
            var layout = new TableLayoutPanel { ColumnCount = 1, RowCount = 4, Dock = DockStyle.Fill, Padding = new Padding(16) };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var sourceCard = new UiCard { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 0, 0, 10) };
            scope = WorkbookToolUi.Card(sourceCard, 1, 3);
            scope.AutoSize = true;
            scope.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            scope.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            scope.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
            var scopeButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, Margin = Padding.Empty };
            scopeButtons.Controls.AddRange(new Control[] { current, open, files, folder });
            scope.Controls.Add(scopeButtons, 0, 0);
            var pathRow = new TableLayoutPanel { ColumnCount = 3, AutoSize = true, Dock = DockStyle.Top, Margin = new Padding(0, 6, 0, 0) };
            pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var pathLabel = Ui.Label("扫描范围", 9, false);
            pathLabel.AutoSize = true;
            pathLabel.Anchor = AnchorStyles.Left;
            location.Dock = DockStyle.None;
            location.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            location.BackColor = ExcelTaskUi.Tint;
            pathRow.Controls.Add(pathLabel, 0, 0);
            pathRow.Controls.Add(location, 1, 0);
            pathRow.Controls.Add(browse, 2, 0);
            scope.Controls.Add(pathRow, 0, 1);
            scope.Controls.Add(openList, 0, 2);
            layout.Controls.Add(sourceCard, 0, 0);

            var previewCard = new UiCard { Margin = Padding.Empty };
            preview = WorkbookToolUi.Card(previewCard, 1, 4);
            preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            preview.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            preview.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
            preview.Controls.Add(WorkbookToolUi.Heading("工作表名称预览"), 0, 0);
            var instructions = Ui.Label("填写新表名后应用，同名表一起改。留空保留原名。应用时也会保存目标簿已有的编辑。", 9, false);
            instructions.AutoSize = true;
            instructions.ForeColor = ExcelTaskUi.Muted;
            preview.Controls.Add(instructions, 0, 1);
            preview.Controls.Add(grid, 0, 2);
            results.Visible = false;
            preview.Controls.Add(results, 0, 3);
            layout.Controls.Add(previewCard, 0, 1);
            var actions = WorkbookToolUi.Actions(apply, scan, stop);
            status.AutoSize = true;
            status.Margin = new Padding(0, 8, 0, 2);
            layout.Controls.Add(status, 0, 2);
            layout.Controls.Add(actions, 0, 3);
            layout.Resize += delegate
            {
                int width = Math.Max(1, layout.ClientSize.Width - layout.Padding.Horizontal);
                status.MaximumSize = new Size(width, 0);
                instructions.MaximumSize = new Size(Math.Max(1, width - previewCard.Padding.Horizontal), 0);
            };
            Controls.Add(layout);

            Ui.StyleGrid(grid);
            grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            AddColumn("old", "原工作表名", 23, true);
            AddColumn("scope", "出现范围", 20, true);
            AddColumn("books", "所在工作簿", 34, true);
            AddColumn("new", "新工作表名", 23, false);
            ExcelTaskUi.EmptyGrid(grid, "选择范围后扫描工作表。");
            grid.CellValueChanged += delegate { RefreshButtons(); };
            grid.CellClick += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 0 || grid.ReadOnly) return;
                var column = grid.Columns[e.ColumnIndex];
                if (column == null || column.Name != "new" || column.ReadOnly) return;
                var cell = grid.Rows[e.RowIndex].Cells[e.ColumnIndex];
                if (cell.ReadOnly) return;
                if (grid.CurrentCell != cell) grid.CurrentCell = cell;
                if (!grid.IsCurrentCellInEditMode) grid.BeginEdit(true);
            };
            timer.Tick += delegate { Advance(); };
            foreach (var option in new[] { current, open, files, folder })
                option.CheckedChanged += delegate { if (option.Checked) ChangeScope(); };
            openList.ItemCheck += delegate
            {
                if (IsHandleCreated) BeginInvoke((MethodInvoker)delegate { if (!IsDisposed) ChangeScope(); });
            };
            browse.Click += delegate { Browse(); };
            scan.Click += delegate { StartScan(); };
            apply.Click += delegate { StartApply(); };
            stop.Click += delegate { RequestStop(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (steps == null) return;
                e.Cancel = true;
                closeAfter = true;
                RequestStop();
            };
            if (sources != null) openList.Items.AddRange(sources.Open.ToArray());
            ChangeScope();
            if (sources == null)
            {
                Populate(new[]
                {
                    Sample("样例一.xlsx", "A1", "共用", "部分"),
                    Sample("样例二.xlsx", "B", "共用", "部分"),
                    Sample("样例三.xlsx", "D", "共用")
                });
                location.Text = "示例工作簿";
                SetStatus("已扫描 3 个工作簿。");
            }
        }

        private static RenameSheetSnapshot Sample(string title, params string[] names)
        { return new RenameSheetSnapshot(new WorkbookToolBook(title, title, null, null, true), names, names, null, null, false); }

        private void AddColumn(string key, string label, int weight, bool readOnly)
        {
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = key, HeaderText = label, FillWeight = weight,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, ReadOnly = readOnly, SortMode = DataGridViewColumnSortMode.NotSortable });
        }

        private void ChangeScope()
        {
            openList.Visible = open.Checked;
            scope.RowStyles[2].Height = open.Checked ? Ui.Px(this, 74) : 0;
            browse.Enabled = sources != null && steps == null && (files.Checked || folder.Checked);
            location.Text = current.Checked ? (sources != null && sources.Current != null ? sources.Current.FullName : "") :
                open.Checked ? "已选择 " + openList.CheckedItems.Count + " 个工作簿" :
                files.Checked ? string.Join("；", selectedFiles) : selectedFolder ?? "";
            scanValid = false;
            grid.Rows.Clear();
            ClearResults();
            SetStatus("请选择范围并扫描工作表。");
            RefreshButtons();
        }

        private void Browse()
        {
            if (files.Checked)
            {
                var chosen = HostDialogService.OpenFiles(this, WorkbookToolSources.FileFilter, "选择要命名的工作簿", true, "");
                if (chosen.Length == 0) return;
                selectedFiles = chosen;
            }
            else
            {
                string chosen = HostDialogService.Folder(this, "选择要扫描的文件夹（仅本层）", false);
                if (chosen == null) return;
                selectedFolder = chosen;
            }
            ChangeScope();
        }

        private WorkbookToolBook[] Targets()
        {
            if (current.Checked) return sources.Current == null ? new WorkbookToolBook[0] : new[] { sources.Current };
            if (open.Checked) return openList.CheckedItems.Cast<WorkbookToolBook>().ToArray();
            var paths = files.Checked ? selectedFiles : WorkbookToolSources.FolderFiles(selectedFolder);
            return paths.Distinct(StringComparer.OrdinalIgnoreCase).Select(sources.FromFile).ToArray();
        }

        private void StartScan()
        {
            try
            {
                var targets = Targets();
                if (targets.Length == 0) throw new InvalidOperationException("所选范围内没有工作簿。");
                Start(ScanBooks(targets));
            }
            catch (Exception error) { ReportError(error); }
        }

        private IEnumerable<string> ScanBooks(WorkbookToolBook[] targets)
        {
            scanValid = false;
            snapshots.Clear();
            grid.Rows.Clear();
            ClearResults();
            foreach (var target in targets)
            {
                yield return "正在扫描 " + target.Name + "…";
                if (cancelRequested) { SetStatus("扫描已停止。"); yield break; }
                try { snapshots.Add(host.Scan(target)); }
                catch (Exception error)
                {
                    AddResult("扫描失败 · " + target.FullName + " · " + error.Message);
                    UiDiagnostics.Record("rename-sheets-scan", error);
                }
            }
            Populate(snapshots);
            scanValid = snapshots.Count == targets.Length;
            SetStatus(scanValid ? "已扫描 " + snapshots.Count + " 个工作簿。请填写新表名。" :
                "部分工作簿扫描失败，请查看结果并调整范围后重试。", !scanValid);
        }

        private void Populate(IEnumerable<RenameSheetSnapshot> source)
        {
            var books = source.ToArray();
            grid.Rows.Clear();
            foreach (var group in RenameSheetPlan.Groups(books))
            {
                int rowIndex = grid.Rows.Add(group.OldName, group.Scope(books.Length), string.Join("、", group.Books.Select(book => book.Name)), "");
                grid.Rows[rowIndex].Cells["books"].ToolTipText = string.Join(Environment.NewLine, group.Books.Select(book => book.FullName));
            }
            Ui.AutoFitColumns(grid);
        }

        private void StartApply()
        {
            try
            {
                if (!scanValid || !grid.EndEdit()) return;
                var draft = grid.Rows.Cast<DataGridViewRow>().ToDictionary(row => Convert.ToString(row.Cells["old"].Value),
                    row => Convert.ToString(row.Cells["new"].Value), StringComparer.OrdinalIgnoreCase);
                var plans = RenameSheetPlan.Build(snapshots, draft);
                if (plans.Length == 0) { SetStatus("请填写至少一个不同的新工作表名。"); return; }
                if (ChooseFirstSavePaths(plans)) Start(ApplyBooks(plans));
            }
            catch (Exception error) { ReportError(error); }
        }

        private bool ChooseFirstSavePaths(IEnumerable<RenameSheetPlan> plans)
        {
            var chosen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var plan in plans.Where(item => !item.Snapshot.Source.HasSavedLocation))
            {
                var book = plan.Snapshot.Source;
                bool macro = plan.Snapshot.MacroWorkbook;
                string filter = macro ? "启用宏的 Excel 工作簿 (*.xlsm)|*.xlsm" :
                    "Excel 工作簿 (*.xlsx)|*.xlsx|启用宏的 Excel 工作簿 (*.xlsm)|*.xlsm";
                string path = HostDialogService.SaveFile(this, "首次保存 " + book.Name, filter, book.Name + (macro ? ".xlsm" : ".xlsx"));
                if (path == null) { SetStatus("已取消选择保存路径。"); return false; }
                string suffix = Path.GetExtension(path);
                bool xlsm = WorkbookToolSources.SameText(suffix, ".xlsm");
                if (!xlsm && (macro || !WorkbookToolSources.SameText(suffix, ".xlsx")))
                    throw new IOException("请选择与工作簿相符的 .xlsx 或 .xlsm 格式。");
                path = Path.GetFullPath(path);
                RenameSheetsHost.CheckFirstSavePath(path);
                if (!chosen.Add(path)) throw new IOException("多个工作簿选择了相同的保存路径：" + path);
                plan.FirstSavePath = path;
                plan.FirstSaveFormat = xlsm ? 52 : 51;
            }
            return true;
        }

        private IEnumerable<string> ApplyBooks(RenameSheetPlan[] plans)
        {
            ClearResults();
            foreach (var plan in plans)
            {
                yield return "正在复核 " + plan.Snapshot.Source.Name + "…";
                if (cancelRequested) { SetStatus("批次已在保存前停止。"); yield break; }
                try { host.Preflight(plan); }
                catch (Exception error)
                {
                    AddResult("复核失败 · " + plan.Snapshot.Source.FullName + " · " + error.Message);
                    scanValid = false;
                    throw;
                }
            }
            scanValid = false;
            int saved = 0, position = 0;
            for (; position < plans.Length; position++)
            {
                var plan = plans[position];
                string path = plan.FirstSavePath ?? plan.Snapshot.Source.FullName;
                yield return "正在应用并保存 " + plan.Snapshot.Source.Name + "…";
                if (cancelRequested) break;
                try
                {
                    string warning = host.Apply(plan);
                    saved++;
                    AddResult("已保存 · " + path + " · " + plan.Changes.Length + " 张工作表");
                    if (!string.IsNullOrEmpty(warning))
                    {
                        AddResult("收尾异常 · " + path + " · " + warning);
                        cancelRequested = true;
                    }
                }
                catch (Exception error)
                {
                    AddResult("失败 · " + path + " · " + error.Message);
                    UiDiagnostics.Record("rename-sheets-apply", error);
                    cancelRequested = true;
                }
                if (cancelRequested) { position++; break; }
            }
            for (int i = position; i < plans.Length; i++)
                AddResult("待处理 · " + plans[i].Snapshot.Source.FullName);
            SetStatus("已保存 " + saved + " / " + plans.Length + " 个工作簿。" +
                (saved == plans.Length && !cancelRequested ? "" : "请核对逐簿结果。"), saved != plans.Length || cancelRequested);
        }

        private void Start(IEnumerable<string> work)
        {
            if (steps != null || !begin()) return;
            cancelRequested = closeAfter = false;
            steps = work.GetEnumerator();
            RefreshButtons();
            timer.Start();
        }

        private void Advance()
        {
            timer.Stop();
            try
            {
                if (steps.MoveNext())
                {
                    if (!cancelRequested) SetStatus(steps.Current);
                    timer.Start();
                    return;
                }
            }
            catch (Exception error) { ReportError(error); }
            steps.Dispose();
            steps = null;
            end();
            RefreshButtons();
            if (closeAfter) Close();
        }

        private void RequestStop()
        {
            cancelRequested = true;
            stop.Enabled = false;
            SetStatus("当前工作簿处理结束后停止。");
        }

        private void RefreshButtons()
        {
            if (IsDisposed || Disposing) return;
            bool idle = sources != null && steps == null;
            scope.Enabled = idle;
            DataGridViewColumn newColumn = grid.Columns["new"];
            if (newColumn != null) newColumn.ReadOnly = !idle;
            scan.Enabled = idle && ((current.Checked && sources.Current != null) ||
                (open.Checked && openList.CheckedItems.Count > 0) || (files.Checked && selectedFiles.Length > 0) ||
                (folder.Checked && !string.IsNullOrEmpty(selectedFolder)));
            apply.Enabled = idle && scanValid && grid.Rows.Count > 0;
            stop.Visible = steps != null;
            stop.Enabled = steps != null && !cancelRequested;
        }

        private void ClearResults()
        {
            results.Items.Clear();
            results.Visible = false;
            preview.RowStyles[3].Height = 0;
        }

        private void AddResult(string line)
        {
            results.Visible = true;
            preview.RowStyles[3].Height = Ui.Px(this, 100);
            results.Items.Add(line);
        }

        private void SetStatus(string text, bool error = false)
        { status.ForeColor = error ? Ui.Danger : Ui.Blue; status.Text = text; }

        private void ReportError(Exception error)
        { SetStatus(error.Message, true); UiDiagnostics.Record("rename-sheets", error); }

        protected override void Dispose(bool disposing)
        {
            if (disposing && !IsDisposed)
            {
                timer.Dispose();
                if (steps != null) { steps.Dispose(); steps = null; end(); }
                if (sources != null)
                    try { sources.Dispose(); }
                    catch (Exception error) { UiDiagnostics.Record("rename-sheets-dispose", error); }
            }
            base.Dispose(disposing);
        }
    }
}
