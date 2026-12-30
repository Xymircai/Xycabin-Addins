using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
namespace Excel_Iterate
{
    // Unified template workflow. Existing snapshot and no-overwrite publication remain in CompanyWorkbookHost.
    internal sealed class ConsolidatedWorkbookForm : Form
    {
        internal Func<string,CompanyWorkbookHost> OpenTemplate;
        internal Func<CompanyWorkbookHost> OpenCurrentTemplate;
        internal Func<bool> CanRun;
        internal object ApplicationHost;
        internal bool RememberConfigurationEnabled;
        internal event Action<bool> BusyChanged;
        private readonly TextBox structure=Box("",520), columns=Box("A,B,D,E",200), output=Box("",520);
        private readonly ComboBox sheet = new ComboBox { Width = 230, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly TextBox single=Box("",520),singleSheet=Box("Lead",150),singleMap=Box("K2,L2,M2,N2",300);
        private readonly TextBox group=Box("",520),groupSheet=Box("Lead",150),groupMap=Box("K3,L3,M3,N3",300);
        private readonly TableLayoutPanel settings = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 2,
            RowCount = 0, Margin = Padding.Empty
        };
        private readonly DataGridView grid=new ResultGrid{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,RowHeadersVisible=false};
        private readonly RichTextBox log = new RichTextBox
        {
            Dock = DockStyle.Fill, ReadOnly = true, BackColor = Color.White, ForeColor = ApplePalette.Ink,
            BorderStyle = BorderStyle.None, ScrollBars = RichTextBoxScrollBars.Vertical
        };
        private readonly StringBuilder pendingLog = new StringBuilder();
        private readonly Timer timer=new Timer{Interval=40};
        private readonly AppleMotionBar progress = new AppleMotionBar
        {
            Dock = DockStyle.Fill, ForeColor = Ui.Blue, Maximum = 1000,
            Margin = Padding.Empty, AccessibleName = "报表处理进度"
        };
        private readonly AppleSurface progressCard = new AppleSurface
        {
            Dock = DockStyle.Fill, Padding = new Padding(12, 7, 12, 7), Margin = new Padding(0, 6, 0, 2)
        };
        private readonly Label progressDetail = Ui.Label("准备生成", 9.5f, false);
        private readonly Label progressCount = Ui.Label("", 9.5f, true);
        private readonly RoundedButton preview=BatchFormStyle.Button("预检任务",112),start=BatchFormStyle.ActionButton("开始生成",114),stop=BatchFormStyle.ActionButton("停止",90);
        private readonly bool oneClick;
        private readonly TableLayoutPanel layout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 4, ColumnCount = 1, Padding = new Padding(14, 10, 14, 10) };
        private readonly AppleInsetScrollPanel settingsPane = new AppleInsetScrollPanel { Dock = DockStyle.Fill };
        private readonly AppleSurface gridCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(10, 8, 10, 8), Margin = Padding.Empty };
        private readonly AuditWorkbenchBanner banner;
        private readonly AuditWorkbenchTabs tabs = new AuditWorkbenchTabs("报表模板生成工作台视图");
        private readonly Label resultTitle;
        private readonly AppleSurface parameters;
        private readonly RoundedButton back = BatchFormStyle.ActionButton("返回修改", 108);
        private int step;
        private Action<bool> showLog;
        private readonly TextBox summaryName=Box("",340), notesFrom=Box("Notes",96),
            notesTo=Box("Notes",96), notesRange=Box("D1:X1700",124), notesStart=Box("AV1",80);
        private readonly NumericUpDown notesSpacing = new UiNumber { Minimum = 1, Maximum = 16384, Value = 22, Width = 80 };
        private BatchPreset summaryPreset;
        private IEnumerator<string> activeWorkflow;
        private int workflowStage;
        private CompanyWorkbookHost singleHost,groupHost;
        private readonly List<Job> jobs=new List<Job>();
        private int position;private bool running,cancelled,closePending;private string frozen, loadedStructurePath;
        internal sealed class Company{internal int Row;internal string Sequence,Short,Full,File,Key;}
        internal sealed class Job
        {
            internal Company Owner;
            internal List<Company> Rows;
            internal bool Group;
            internal MigrationArea[] Areas, Cleanup, OwnerAreas;
            internal string Sheet, Path, Blocked;
            internal IReadOnlyList<string> TemplateSheets;
            internal bool Delivered;
            internal ReportWorkflow Workflow;
        }
        private static TextBox Box(string value,int width){return new TextBox{Text=value,Width=width};}
        private void Row(string title, params Control[] controls)
        {
            int row = settings.RowCount++;
            settings.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            int minRowH = Math.Max(38, (int)Math.Round(38 * ApplePalette.DeviceScale(settings)));
            settings.Controls.Add(new Label
            {
                Text = title, AutoSize = true, MinimumSize = new Size(0, minRowH), Anchor = AnchorStyles.Left,
                ForeColor = ApplePalette.Ink, Font = Ui.MakeFont(9.5f, FontStyle.Regular, null),
                TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(4, 2, 12, 2), BackColor = Color.White
            }, 0, row);

            var line = new FlowLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true,
                Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = Padding.Empty, BackColor = Color.White
            };
            line.SuspendLayout();
            foreach (Control control in controls)
            {
                control.Dock = DockStyle.None;
                control.Anchor = AnchorStyles.Left;
                control.Margin = new Padding(0, 0, 8, 0);
                if (control is Label) control.ForeColor = ApplePalette.InkSecondary;
                line.Controls.Add(control);
            }
            // Reserve the actual scaled width of *all* trailing buttons. The
            // host may scale button margins independently from text metrics.
            var path = controls.FirstOrDefault() as TextBox;
            if (path != null && controls.Skip(1).Any() && controls.Skip(1).All(c => c is RoundedButton))
            {
                line.WrapContents = false;
                line.Layout += delegate
                {
                    int available = line.ClientSize.Width - line.Padding.Horizontal - path.Margin.Horizontal
                        - controls.Skip(1).Sum(c => c.Width + c.Margin.Horizontal);
                    int width = DialogControlSizing.Resolve(path, new Size(Math.Max(64, available - 1), path.Height)).Width;
                    if (path.Width != width) path.Width = width;
                };
            }
            Ui.AlignRow(line);
            settings.Controls.Add(line, 1, row);
            line.ResumeLayout(false);
        }
        private RoundedButton Browse(TextBox field, Action afterSelection = null)
        {
            var button = BatchFormStyle.Button("选择工作簿", 120);
            button.Click += delegate
            {
                Attempt(delegate
                {
                    var files = HostDialogService.OpenFiles(this, "Excel工作簿 (*.xlsx)|*.xlsx");
                    if (files.Length != 1) return;
                    field.Text = files[0];
                    if (afterSelection != null) afterSelection();
                });
            };
            return button;
        }
        internal ConsolidatedWorkbookForm() : this(false) { }
        internal ConsolidatedWorkbookForm(bool oneClick)
        {
            this.oneClick = oneClick;
            layout.SuspendLayout();
            settings.SuspendLayout();
            Text=oneClick ? "报表生成并链接" : "报表模板生成";DialogSizing.Prepare(this,"company.consolidated","table",Ui.Blue);
            BatchFormStyle.ApplyCanvas(this);
            BatchFormStyle.Paths(this, structure, single, group, output);
            BatchFormStyle.StyleLog(log);
            BatchFormStyle.Primary(start);
            BatchFormStyle.DangerSoft(stop);
            banner = oneClick
                ? new AuditWorkbenchBanner("报表生成并链接", "按股权架构一键生成单体与合并报表，并自动写入汇总与 Notes 外链。", "workflow", "文件与预设", "预检公司与输出", "执行结果")
                : new AuditWorkbenchBanner("报表模板生成", "按股权架构批量生成单体、合并报表并自动回填各级 Lead 名单。", "consolidated", "架构与模板", "预检队列", "批量生成");
            banner.Steps.CanClickStep = delegate(int idx) { return oneClick && !running && idx == 0 && step > 0; };
            banner.Steps.StepClicked = delegate(int idx) { if (oneClick && !running && idx == 0 && step > 0) { frozen = null; start.Enabled = false; SetStep(0); } };
            int leftColW = Math.Max(122, (int)Math.Round(122 * ApplePalette.DeviceScale(this)));
            settings.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, leftColW));
            settings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            int lastLabelWidth = -1;
            settings.ClientSizeChanged += delegate
            {
                int col1W = Math.Max(180, settings.ClientSize.Width - (int)settings.ColumnStyles[0].Width - 16);
                if (lastLabelWidth == col1W) return;
                lastLabelWidth = col1W;
                foreach (Control child in settings.Controls)
                {
                    var line = child as FlowLayoutPanel;
                    if (line == null) continue;
                    foreach (Control item in line.Controls)
                        if (item is Label) item.MaximumSize = new Size(col1W, 0);
                }
            };
            Row("股权架构工作簿",structure,Browse(structure, RefreshStructureSheets));Row("架构工作表",sheet);
            Row("架构字段列",columns,new Label{AutoSize=true,Text="依次填写序号、简称、全称、文件名所在列。"});
            Row("单体模板",single,Browse(single));Row("单体 Lead 名称",singleSheet);Row("单体写入位置",singleMap,new Label{AutoSize=true,Text="按序号、简称、全称、文件名填写。"});
            Row("合并模板",group,Browse(group));Row("合并 Lead 名称",groupSheet);Row("合并写入位置",groupMap,new Label{AutoSize=true,Text="第 2 行写母公司，子公司从第 3 行起。"});
            var folder=BatchFormStyle.Button("选择文件夹",120);folder.Click+=delegate{string path=HostDialogService.Folder(this,"报表输出文件夹",true);if(!string.IsNullOrEmpty(path))output.Text=path;};Row("输出文件夹",output,folder);
            if (oneClick) Row("链接来源", new Label { AutoSize = true, Text = "链接到输出目录的明细，生成后可填写实际数据。" });
            Row("格式",new Label{AutoSize=true,Text="保留模板格式，序号、名称、文件名按文本写入。已有的同名文件会保留。"});
            grid.Columns.Add("kind","类型");grid.Columns.Add("company","公司");grid.Columns.Add("rows","Lead 行数");grid.Columns.Add("path","输出文件");grid.Columns.Add("status","状态");Ui.StyleGrid(grid);
            if (oneClick)
            {
                grid.Columns["status"].HeaderText = "生成模板";
                grid.Columns.Add("summary", "单体汇总链接");
                grid.Columns.Add("notes", "Notes 链接");
                AddWorkflowSettings();
            }
            AuditGridHelper.CenterNonMoneyColumns(grid);
            AuditGridHelper.StyleGrid(grid, "选择架构、单体和合并模板，预检后在此核对公司及同名文件。", "kind", "status", "summary", "notes");
            BatchFormStyle.PathColumn(grid.Columns["path"]);
            grid.Columns["path"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            grid.Columns["company"].Width = 245;
            foreach (DataGridViewColumn column in grid.Columns) column.SortMode = DataGridViewColumnSortMode.NotSortable;
            settingsPane.Controls.Add(settings);
            settingsPane.TrackRows(settings);
            gridCard.Controls.Add(grid);

            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var logCard = AuditWorkbenchCards.SectionCard("报表任务预检与执行日志", log, Ui.Indigo);
            log.AccessibleName = "运行日志";
            parameters = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(8), Margin = Padding.Empty };
            var sections = new BatchSections(settingsPane);
            sections.AddSection("股权架构", structure, sheet, columns);
            sections.AddSection("单体模板", single, singleSheet, singleMap);
            sections.AddSection("合并模板", group, groupSheet, groupMap);
            sections.AddSection("输出文件夹", output);
            if (oneClick)
            {
                sections.AddSection("汇总预设", summaryName);
                sections.AddSection("Notes 链接", notesFrom, notesTo, notesRange, notesStart, notesSpacing);
            }
            settingsPane.Margin = Padding.Empty;
            parameters.Controls.Add(sections);

            resultTitle = BatchFormStyle.ResultHeader(gridCard, oneClick ? "公司与输出" : "生成队列");

            Panel pageHost;
            AuditWorkbenchTabs.CreatePageHost(out pageHost, parameters, gridCard, logCard);
            tabs.AddTab("参数配置", parameters);
            tabs.AddTab(oneClick ? "公司与输出队列" : "生成队列预览", gridCard);
            tabs.AddTab("运行日志", logCard);

            var workspace = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = new Padding(0, 0, 0, 6), BackColor = ApplePalette.Canvas };
            workspace.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            workspace.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            workspace.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            workspace.Controls.Add(tabs, 0, 0);
            workspace.Controls.Add(pageHost, 0, 1);

            layout.Controls.Add(banner, 0, 0);
            layout.Controls.Add(workspace, 0, 1);
            AddProgressCard();
            var actions = Ui.ActionBar();
            actions.BackColor = ApplePalette.Canvas;
            var copyLogBtn = BatchFormStyle.ActionButton("复制日志", 102);
            copyLogBtn.Click += delegate { try { Clipboard.SetDataObject(log.Text, true); } catch { } };
            actions.Controls.Add(copyLogBtn);
            showLog = delegate(bool open) { if (open) tabs.SelectedIndex = 2; };
            layout.Controls.Add(BatchFormStyle.Footer(actions, back, stop, preview, start), 0, 3);
            Controls.Add(layout); start.Enabled=stop.Enabled=false;
            start.EnabledChanged += delegate
            {
                BatchFormStyle.Highlight(preview,start,start.Enabled);
                if (!running && !oneClick)
                {
                    banner.Steps.ActiveIndex = start.Enabled ? 1 : 0;
                    banner.Status.SetStatus(start.Enabled ? "预检就绪" : "待预检", start.Enabled ? AppleTone.Ready : AppleTone.Neutral);
                }
            };
            BatchFormStyle.Highlight(preview,start,false);
            back.Click += delegate { if (!running) { frozen=null; start.Enabled=false; SetStep(0); } };
            SetStep(0);
            preview.Click+=delegate{Attempt(delegate { Preview(); if(oneClick) SetStep(1); });};start.Click+=delegate{Attempt(Begin);};stop.Click+=delegate{cancelled=true;};timer.Tick+=delegate{Tick();};
            foreach (var field in Fields()) field.TextChanged += delegate
            {
                if (running) return;
                start.Enabled = false;
                if (grid.Rows.Count == 0) return;
                resultTitle.Text = "参数已更改，请重新预检";
                banner.Status.SetStatus("待重新预检", AppleTone.Warning);
            };
            structure.TextChanged += delegate
            {
                loadedStructurePath = null;
                sheet.Items.Clear();
            };
            structure.Leave += delegate
            {
                if (StructurePath.Length > 0 && !string.Equals(StructurePath, loadedStructurePath, StringComparison.OrdinalIgnoreCase))
                    Attempt(RefreshStructureSheets);
            };
            sheet.SelectedIndexChanged += delegate { if (!running) start.Enabled = false; };
            FormClosing+=delegate(object sender,FormClosingEventArgs e){if(running){e.Cancel=true;closePending=true;cancelled=true;}};
            Disposed+=delegate{timer.Dispose();ReleaseWorkflow();Release();};
            settings.ResumeLayout(false);
            layout.ResumeLayout(true);
        }
        private void AddProgressCard()
        {
            var content = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, Margin = Padding.Empty, BackColor = Color.White };
            content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            content.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 176));
            content.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 12));
            progressCount.ForeColor = ApplePalette.TintInk;
            progressCount.TextAlign = ContentAlignment.MiddleRight;
            progressDetail.ForeColor = ApplePalette.InkSecondary;
            content.Controls.Add(progressDetail, 0, 0);
            content.Controls.Add(progressCount, 1, 0);
            content.Controls.Add(progress, 0, 1);
            content.SetColumnSpan(progress, 2);
            progressCard.Height = Math.Max(52, (int)Math.Round(52 * ApplePalette.DeviceScale(this)));
            progressCard.Controls.Add(content);
            layout.Controls.Add(progressCard, 0, 2);
            progressCard.Visible = false;
        }
        private void SetStep(int next)
        {
            step = next;
            if (!oneClick)
            {
                back.Visible = false;
                banner.Steps.ActiveIndex = running ? 2 : (start.Enabled ? 1 : 0);
                banner.Status.SetStatus(running ? "正在生成" : (start.Enabled ? "预检就绪" : "待预检"),
                    running ? AppleTone.Active : (start.Enabled ? AppleTone.Ready : AppleTone.Neutral));
                return;
            }
            bool edit = step == 0;
            layout.SuspendLayout();
            if (!edit) resultTitle.Text = (step == 1 ? "公司与输出" : "执行结果") + QueueSummary();
            banner.Steps.ActiveIndex = step;
            if (step == 0) banner.Status.SetStatus("配置参数", AppleTone.Neutral);
            else if (step == 1) banner.Status.SetStatus(start.Enabled ? "预检通过" : "请核对阻断项", start.Enabled ? AppleTone.Ready : AppleTone.Warning);
            else banner.Status.SetStatus(running ? "正在交付" : "执行结果", running ? AppleTone.Active : AppleTone.Ready);
            tabs.SelectedIndex = edit ? 0 : 1;
            grid.Visible = true;
            back.Visible = !edit; back.Enabled = !running;
            preview.Visible = step != 2; preview.Text = edit ? "读取并预检" : "重新预检";
            start.Visible = step == 1; stop.Visible = step == 2;
            progressCard.Visible = step == 2;
            layout.ResumeLayout(true);
        }

        private IEnumerable<Control> Fields()
        {
            var templateFields = new Control[] {structure,sheet,columns,output,single,singleSheet,singleMap,group,groupSheet,groupMap};
            return oneClick ? templateFields.Concat(WorkflowFields().Values).Concat(new[] { summaryName }).Distinct() : templateFields;
        }
        private Dictionary<string, Control> WorkflowFields()
        {
            return new Dictionary<string, Control>
            {
                { "columns", columns }, { "single", single }, { "singleSheet", singleSheet }, { "singleMap", singleMap },
                { "group", group }, { "groupSheet", groupSheet }, { "groupMap", groupMap },
                { "sourceSheet", notesFrom }, { "targetSheet", notesTo }, { "source", notesRange }, { "start", notesStart },
                { "spacing", notesSpacing }
            };
        }
        private void AddWorkflowSettings()
        {
            start.Text = "生成并链接";
            summaryName.ReadOnly = true;
            var choose = BatchFormStyle.Button("选择单体汇总预设", 156);
            choose.Click += delegate { Attempt(delegate
            {
                string encoded = HostDialogService.ShowIsolatedResult<string>(this,
                    () => new BatchPresetManagerForm("summary"),
                    form => ((BatchPresetManagerForm)form).Chosen == null ? null :
                        BatchPresetStore.Encode(((BatchPresetManagerForm)form).Chosen), null);
                if (encoded != null) SetSummaryPreset(BatchPresetStore.Decode(encoded, "summary"));
            }); };
            var import = BatchFormStyle.Button("导入预设", 100);
            import.Click += delegate { Attempt(delegate
            {
                var paths = HostDialogService.OpenFiles(this, "单体汇总预设 (*.xybatch.json)|*.xybatch.json");
                if (paths.Length == 1) SetSummaryPreset(BatchPresetStore.Read(paths[0], "summary"));
            }); };
            Row("单体汇总预设", summaryName, choose, import);
            Row("Notes 表名", new Label { AutoSize = true, Text = "明细" }, notesFrom,
                new Label { AutoSize = true, Text = "汇总" }, notesTo);
            Row("Notes 放置", new Label { AutoSize = true, Text = "取数范围" }, notesRange,
                new Label { AutoSize = true, Text = "第一家公司" }, notesStart, new Label { AutoSize = true, Text = "列间距" }, notesSpacing);
            notesSpacing.ValueChanged += delegate { if (!running) start.Enabled = false; };
            var presets = new BatchPresetActions(this, "report-workflow", CaptureWorkflowPreset, ApplyWorkflowPreset,
                () => !running && (CanRun == null || CanRun()), Append);
            Row("一键预设", presets.Gear, new Label { AutoSize = true, Text = "保存后下次只需选择架构和输出文件夹。" });
        }
        private void SetSummaryPreset(BatchPreset value)
        {
            SummaryAreaSettings.Read(value);
            summaryPreset = value;
            summaryName.Text = summaryPreset.Name;
            start.Enabled = false;
        }
        private BatchPreset CaptureWorkflowPreset()
        {
            if (summaryPreset == null) throw new InvalidOperationException("请先选择单体汇总链接预设。");
            var values = BatchPresetStore.Capture(WorkflowFields());
            values["summary"] = BatchPresetStore.Encode(summaryPreset);
            return new BatchPreset { Feature = "report-workflow", Name = "报表生成并链接", Values = values };
        }
        private void ApplyWorkflowPreset(BatchPreset preset)
        {
            var values = new Dictionary<string, string>(preset.Values);
            string embedded;
            if (!values.TryGetValue("summary", out embedded)) throw new InvalidOperationException("缺少单体汇总链接预设。");
            values.Remove("summary");
            values.Remove("workbookPath"); // Legacy workflow presets used an independently configured location.
            values.Remove("confirmedNotes");
            values.Remove("templateLinks");
            var parsed = BatchPresetStore.Decode(embedded, "summary");
            SummaryAreaSettings.Read(parsed);
            BatchPresetStore.Apply(WorkflowFields(), values);
            SetSummaryPreset(parsed);
        }
        private ReportWorkflowSettings ReadWorkflowSettings()
        {
            if (ApplicationHost == null) throw new InvalidOperationException("宿主未连接。");
            if (summaryPreset == null) throw new InvalidOperationException("请先选择单体汇总链接的区域预设。");
            return new ReportWorkflowSettings
            {
                Summary = summaryPreset,
                Notes = new NotesLinkConfig
                {
                    SourceSheet = notesFrom.Text.Trim(),
                    TargetSheet = notesTo.Text.Trim(), SourceRange = notesRange.Text.Trim(), FirstStart = notesStart.Text.Trim(),
                    ColumnSpacing = (int)notesSpacing.Value
                }
            };
        }
        private string StructurePath { get { return structure.Text.Trim().Trim('"'); } }
        private void RefreshStructureSheets()
        {
            string path = StructurePath;
            string selected = string.Equals(path, loadedStructurePath, StringComparison.OrdinalIgnoreCase)
                ? sheet.SelectedItem as string : null;
            loadedStructurePath = null;
            sheet.BeginUpdate();
            try
            {
                sheet.Items.Clear();
                if (path.Length == 0) throw new InvalidOperationException("请选择股权架构工作簿。");
                var names = DataMigrationHost.PackageSheets(path);
                if (names.Count == 0) throw new InvalidOperationException("架构工作簿中没有可用工作表。");
                sheet.Items.AddRange(names.ToArray());
                sheet.SelectedIndex = names.Count == 1 ? 0 : names.FindIndex(name =>
                    string.Equals(name, selected, StringComparison.OrdinalIgnoreCase));
                loadedStructurePath = path;
            }
            finally { sheet.EndUpdate(); }
        }
        private string Key()
        {
            return string.Join("\n", Fields().Select(f=>f.Text)) + (oneClick
                ? "\n" + notesSpacing.Value +
                    "\n" + (summaryPreset == null ? "" : BatchPresetStore.Encode(summaryPreset)) : "");
        }
        private void Append(string message)
        {
            pendingLog.Append(DateTime.Now.ToString("HH:mm:ss")).Append("  ").AppendLine(message);
            if (!running) FlushLog();
        }
        private void FlushLog()
        {
            if (pendingLog.Length == 0 || log.IsDisposed) return;
            log.AppendText(pendingLog.ToString());
            pendingLog.Clear();
        }
        private void Attempt(Action action)
        {
            try
            {
                if (running || CanRun != null && !CanRun()) throw new InvalidOperationException("请等待当前任务结束。");
                action();
            }
            catch (Exception error)
            {
                start.Enabled = false;
                banner.Status.SetStatus("请核对参数", AppleTone.Warning);
                showLog(true);
                Append("失败：" + error.Message);
            }
        }

        private string QueueSummary()
        {
            return "   ·   单体 " + jobs.Count(job => !job.Group) + "    合并 " + jobs.Count(job => job.Group)
                + "    跳过或阻止 " + jobs.Count(job => job.Blocked != null);
        }
        private void Release(){if(singleHost!=null)singleHost.Dispose();if(groupHost!=null)groupHost.Dispose();singleHost=groupHost=null;}
        internal static string SequenceKey(string text){string value=(text??"").Trim().TrimStart('！','!');if(!Regex.IsMatch(value,@"^\d+(?:-\d+)*-?$"))throw new InvalidOperationException("序号须为数字分段，可带前导！："+text);return string.Join("-",value.TrimEnd('-').Split('-').Select(v=>int.Parse(v).ToString()));}
        private static MigrationArea[] Areas(string text,int count,bool groupMode)
        {
            var areas=text.Split(',','，').Select(s=>MigrationArea.Parse(s.Trim())).ToArray();if(areas.Length!=4)throw new InvalidOperationException("请填写四个字段位置。");
            for(int i=0;i<4;i++){var a=areas[i];if(a.Columns!=1||!groupMode&&a.Rows!=1||a.Rows!=1&&a.Rows<count)throw new InvalidOperationException("写入区域必须是单列且足够容纳任务行数。");if(a.Row+count-1>1048576)throw new InvalidOperationException("写入超出行上限。");a.Rows=count;for(int j=0;j<i;j++)if(NotesOverlap(a,areas[j]))throw new InvalidOperationException("字段写入区域重叠，请分别指定序号、简称、全称和文件名位置。");}return areas;
        }
        internal static MigrationArea[] ParentAreas(MigrationArea[] children)
        {
            if(children.Any(a=>a.Row<=2))throw new InvalidOperationException("合并名单必须从第3行或之后开始，第2行用于母公司。");
            return children.Select(a=>new MigrationArea{Row=2,Column=a.Column,Rows=1,Columns=1}).ToArray();
        }
        private static bool NotesOverlap(MigrationArea a,MigrationArea b){return a.Column==b.Column&&a.Row<b.Row+b.Rows&&b.Row<a.Row+a.Rows;}
        private void Preview()
        {
            progressCard.Visible = false;
            start.Enabled=false;Release();jobs.Clear();grid.Rows.Clear();if(OpenTemplate==null)throw new InvalidOperationException("宿主未连接。");if(!Directory.Exists(output.Text))throw new InvalidOperationException("请选择已存在的输出文件夹。");
            var cols=columns.Text.Split(',','，').Select(c=>MigrationArea.Parse(c.Trim()+"1").Column).ToArray();if(cols.Length!=4||cols.Distinct().Count()!=4)throw new InvalidOperationException("架构表四个字段列必须不同。");
            RefreshStructureSheets();
            string actual = sheet.SelectedItem as string;
            if (actual == null) throw new InvalidOperationException("架构工作簿包含多张工作表，请从下拉列表选择架构表。");
            var companies=new List<Company>();
            using(var sourceHost=OpenTemplate(StructurePath))foreach(var data in sourceHost.ReportRows(actual,cols))
            {int r=int.Parse(data[0]);string seq=data[1].Trim();if(seq.Length==0)continue;if(!Regex.IsMatch(seq.TrimStart('！','!'),@"^\d+(?:-\d+)*-?$")){if(r<=20&&new[]{"序号","公司序号","编号","编码"}.Contains(seq))continue;throw new InvalidOperationException("架构表第"+r+"行序号无效。");}companies.Add(new Company{Row=r,Sequence=seq,Key=SequenceKey(seq),Short=data[2],Full=data[3],File=data[4]});}
            if(companies.Count==0)throw new InvalidOperationException("没有识别到公司任务。");if(companies.Select(c=>c.Key).Distinct().Count()!=companies.Count)throw new InvalidOperationException("架构表序号重复。");
            var companyKeys = new HashSet<string>(companies.Select(company => company.Key), StringComparer.Ordinal);
            foreach (var company in companies.Where(item => item.Key.Contains("-")))
                if (!companyKeys.Contains(company.Key.Substring(0,company.Key.LastIndexOf('-'))))
                    throw new InvalidOperationException("架构表存在缺失的直属父级：" + company.Sequence);
            singleHost=OpenTemplate(single.Text);groupHost=OpenTemplate(group.Text);
            if(companies.Any(c=>string.IsNullOrWhiteSpace(c.Short)||string.IsNullOrWhiteSpace(c.Full)||string.IsNullOrWhiteSpace(c.File)))throw new InvalidOperationException("架构表公司简称、全称和文件名称不能为空。");
            var workflow = oneClick ? ReadWorkflowSettings() : null;
            var outputPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var duplicates = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string destination = Path.GetFullPath(output.Text);
            foreach (var company in companies)
            {
                string name = CompanyWorkbookRules.FileName(company.File);
                if (!name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("文件名称须带.xlsx：" + name);
                string path = Path.Combine(destination, name);
                if (oneClick && new[] { singleHost.TemplateSource, groupHost.TemplateSource, Path.GetFullPath(StructurePath) }
                    .Contains(path, StringComparer.OrdinalIgnoreCase))
                    throw new InvalidOperationException("输出文件与所选模板或架构工作簿同名，请选择其他输出文件夹：" + path);
                if (!outputPaths.Add(path)) duplicates.Add(path);
            }
            var plannedOutputs = new Dictionary<string, Job>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> templateFiles = null;
            var childrenByParent = companies.Where(company => company.Key != "0").ToLookup(company =>
                company.Key.Contains("-") ? company.Key.Substring(0, company.Key.LastIndexOf('-')) : "0", StringComparer.Ordinal);
            // Generate all standalone workbooks first. Consolidated descendants may be sources for their ancestors.
            var owners = oneClick ? companies.OrderBy(company => childrenByParent.Contains(company.Key))
                .ThenByDescending(company => company.Key == "0" ? 0 : company.Key.Count(c => c == '-') + 1) : companies.OrderBy(company => string.Join(".",company.Key.Split('-').Select(part => int.Parse(part).ToString("D10"))), StringComparer.Ordinal);
            foreach(var owner in owners)
            {
                var children=childrenByParent[owner.Key].ToList();bool isGroup=children.Count>0;
                var rows=isGroup?children:new List<Company>{owner};var host=isGroup?groupHost:singleHost;string target=isGroup?groupSheet.Text:singleSheet.Text;
                string path=Path.Combine(destination,CompanyWorkbookRules.FileName(owner.File));
                bool exists = File.Exists(path) || Directory.Exists(path);
                var job=new Job{Owner=owner,Rows=rows,Group=isGroup,Path=path};
                if (duplicates.Contains(path)) job.Blocked = "架构表中输出文件名重复";
                else if (exists) job.Blocked = "已有文件，保留";
                else
                {
                    try
                    {
                        job.Sheet = host.Sheets.SingleOrDefault(n=>string.Equals(n,target.Trim(),StringComparison.OrdinalIgnoreCase));
                        if (job.Sheet == null) throw new InvalidOperationException("模板工作表不存在：" + target);
                        job.Areas = Areas(isGroup?groupMap.Text:singleMap.Text,rows.Count,isGroup);
                        job.OwnerAreas = isGroup ? ParentAreas(job.Areas) : new MigrationArea[0];
                        foreach (var area in job.OwnerAreas) host.ValidateReportArea(job.Sheet, area);
                        job.Cleanup = job.Areas.Select(a=>new MigrationArea
                        {
                            Row=a.Row,Column=a.Column,Columns=1,
                            Rows=isGroup?Math.Max(a.Rows,host.ReportLastRow(job.Sheet,a.Column)-a.Row+1):a.Rows
                        }).ToArray();
                        foreach (var area in job.Cleanup) host.ValidateReportArea(job.Sheet, area);
                        if (workflow != null)
                        {
                            job.TemplateSheets = host.Sheets;
                            if (job.Group)
                            {
                                if (templateFiles == null)
                                    templateFiles = ReportWorkflow.ReadTemplateLeadFiles(host.Snapshot, job.Sheet, job.Cleanup[3]);
                                job.Workflow = new ReportWorkflow(job, workflow, host.Snapshot, plannedOutputs, templateFiles);
                            }
                            plannedOutputs.Add(path, job);
                        }
                    }
                    catch (Exception error)
                    {
                        if (!oneClick) throw;
                        job.Blocked = "预检阻止：" + error.Message;
                    }
                }
                jobs.Add(job);
                int depth = owner.Key == "0" ? 0 : owner.Key.Count(ch => ch == '-') + 1;
                string companyLabel = new string('　', depth) + owner.Sequence + "  " + owner.Full;
                int index = grid.Rows.Add(isGroup?"合并":"单体",companyLabel,rows.Count + (isGroup ? 1 : 0),path,job.Blocked ?? "待生成");
                grid.Rows[index].Cells[4].ToolTipText = job.Blocked;
                if (oneClick)
                {
                    grid.Rows[index].Cells[5].Value = job.Group && job.Blocked == null ? "待处理" : "—";
                    grid.Rows[index].Cells[6].Value = job.Group && job.Blocked == null ? "待处理" : "—";
                }
            }
            resultTitle.Text = "生成队列" + QueueSummary();
            tabs.SetBadge(1, grid.Rows.Count > 0 ? grid.Rows.Count : -1);
            if (!oneClick) tabs.SelectedIndex = 1;
            frozen = duplicates.Count == 0 ? Key() : null;
            start.Enabled = frozen != null && jobs.Any(job => job.Blocked == null) && (oneClick || jobs.All(job => job.Blocked == null));
            if (!oneClick && !start.Enabled) banner.Status.SetStatus("请核对队列", AppleTone.Warning);
            foreach (var job in jobs.Where(item => item.Blocked != null)) Append(job.Owner.Full + "｜" + job.Blocked);
            Append("预检：合并 "+jobs.Count(j=>j.Group)+" 个，单体 "+jobs.Count(j=>!j.Group)+" 个；跳过或阻止 "+
                jobs.Count(job=>job.Blocked!=null)+" 个。预检未写入报表。");
        }
        private void Begin()
        {
            int count = jobs.Count(job => job.Blocked == null);
            if (frozen != Key() || count == 0 || !oneClick && count != jobs.Count) throw new InvalidOperationException("请重新预检。");
            string action = oneClick ? "先生成明细，再按层级生成并链接合并报表。使用输出文件夹里的明细，只写链接，不主动刷新。" : "仅写副本中的 Lead，保留模板格式。";
            if (UiDialog.Show(this, "将处理 " + count + " 个工作簿。" + action + "是否继续？", Text,
                MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;
            position=0;cancelled=false;running=true;parameters.Enabled=preview.Enabled=start.Enabled=false;
            stop.Enabled=true;progress.Value=0;progress.Active=true;
            banner.Steps.ActiveIndex = 2;
            banner.Status.SetStatus("正在处理", AppleTone.Active);
            if (oneClick) SetStep(2);
            progressCard.Visible = true;
            progressDetail.Text = "准备生成";
            UpdateProgress();
            if(BusyChanged!=null)BusyChanged(true);
            timer.Start();
        }
        private static string Value(Company row,int column){return column==0?row.Sequence:column==1?row.Short:column==2?row.Full:row.File;}
        private static void Write(object book,Job job,bool verify)
        {
            using(var bag=new ComBag()){dynamic sheets=bag.Own(((dynamic)book).Worksheets),lead=bag.Own(sheets.Item(job.Sheet));if(Convert.ToBoolean(lead.ProtectContents))throw new InvalidOperationException("目标工作表受保护。");
                for(int c=0;c<job.OwnerAreas.Length;c++)
                {
                    var area=job.OwnerAreas[c];dynamic cell=bag.Own(lead.Cells[area.Row,area.Column]);
                    if(!verify)CompanyWorkbookHost.WriteText(cell,Value(job.Owner,c));
                    else if(Convert.ToString(cell.Value2)!=Value(job.Owner,c)||Convert.ToBoolean(cell.HasFormula))throw new InvalidOperationException("母公司字段保存后核验失败。");
                }
                for(int c=0;c<4;c++)
                {
                    var area=job.Cleanup[c];
                    if(!verify){dynamic clear=bag.Own(lead.Range[area.Address]);clear.ClearContents();}
                    else for(int r=job.Rows.Count;r<area.Rows;r++){dynamic tail=bag.Own(lead.Cells[area.Row+r,area.Column]);if(!string.IsNullOrEmpty(Convert.ToString(tail.Value2))||Convert.ToBoolean(tail.HasFormula))throw new InvalidOperationException("保存后旧名单清理核验失败："+CellAddress.Name(area.Row+r,area.Column));}
                }
                for(int c=0;c<4;c++)for(int r=0;r<job.Rows.Count;r++){dynamic cell=bag.Own(lead.Cells[job.Areas[c].Row+r,job.Areas[c].Column]);if(!verify){if(Convert.ToBoolean(cell.MergeCells)||Convert.ToBoolean(cell.HasArray))throw new InvalidOperationException("写入位置包含合并或数组公式。");CompanyWorkbookHost.WriteText(cell,Value(job.Rows[r],c));}else if(Convert.ToString(cell.Value2)!=Value(job.Rows[r],c)||Convert.ToBoolean(cell.HasFormula))throw new InvalidOperationException("保存后字段读回不一致。");}}
        }
        internal static void Generate(CompanyWorkbookHost host, Job job, string path, Action<string> log)
        {
            host.Generate(new CompanyWorkbookRequest { Output=Path.GetDirectoryName(path), UpdateLead=true },
                new CompanyWorkbookRecord { Row=job.Owner.Row, Name=job.Owner.File, OutputPath=path },
                (book, request, record)=>Write(book, job, false), log, (book, request, record)=>Write(book, job, true));
        }
        private void Tick()
        {
            timer.Stop();
            try { AdvanceJob(); }
            finally
            {
                FlushLog();
                if (running) timer.Start();
            }
        }
        private void UpdateProgress(double currentJob = 0)
        {
            if (jobs.Count == 0) return;
            int value = (int)((position + currentJob) / jobs.Count * progress.Maximum);
            if (progress.Value != value) progress.Value = value;
            string count = "已处理 " + position + " / " + jobs.Count + " 家";
            if (progressCount.Text != count) progressCount.Text = count;
        }
        private void AdvanceJob()
        {
            if (cancelled || position >= jobs.Count) { Finish(); return; }
            var job = jobs[position];
            var row = grid.Rows[position];
            try
            {
                if (job.Blocked == null)
                {
                    var host = job.Group ? groupHost : singleHost;
                    if (job.Workflow == null)
                    {
                        workflowStage = 0;
                        progressDetail.Text = job.Owner.Short + " · 生成模板";
                        Generate(host, job, job.Path, Append);
                        job.Delivered = true;
                        row.Cells[4].Value = "已生成";
                        Append("完成：" + job.Path);
                    }
                    else
                    {
                        if (activeWorkflow == null)
                        {
                            workflowStage = 0;
                            activeWorkflow = job.Workflow.Run(ApplicationHost, path => Generate(host, job, path, Append),
                                (stage, status) => { workflowStage = stage; row.Cells[4+stage].Value = status; },
                                Append, () => cancelled, UpdateProgress).GetEnumerator();
                        }
                        if (activeWorkflow.MoveNext())
                        {
                            row.Cells[4+workflowStage].ToolTipText = activeWorkflow.Current;
                            progressDetail.Text = job.Owner.Short + " · " + activeWorkflow.Current;
                            return;
                        }
                        ReleaseWorkflow();
                        row.Cells[4].Value = "已生成";
                        row.Cells[6].Value = "已交付";
                    }
                }
            }
            catch (Exception error)
            {
                ReleaseWorkflow();
                row.Cells[4+workflowStage].Value = (cancelled ? "已停止：" : "失败：") + error.Message;
                row.Cells[4+workflowStage].ToolTipText = error.Message;
                Append("未交付：" + job.Path + "；" + error.Message);
            }
            position++;
            UpdateProgress();
        }
        private void Finish()
        {
            if (activeWorkflow != null)
            {
                ReleaseWorkflow();
                grid.Rows[position].Cells[4+workflowStage].Value = "已停止，未交付";
            }
            running=false;progress.Active=false;parameters.Enabled=preview.Enabled=true;stop.Enabled=false;back.Enabled=true;
            progressDetail.Text = cancelled ? "已停止" : "任务结束";
            int incomplete = jobs.Count(job => job.Blocked == null && !job.Delivered);
            banner.Status.SetStatus(cancelled ? "已停止" : incomplete > 0 ? "部分未完成" : "已完成",
                cancelled || incomplete > 0 ? AppleTone.Warning : AppleTone.Ready);
            resultTitle.Text = "执行结果   ·   已交付 " + jobs.Count(job => job.Delivered) + " / " + jobs.Count + " 份";
            if (incomplete > 0) showLog(true);
            if(BusyChanged!=null)BusyChanged(false);
            Append(cancelled?"已停止，已经交付的文件保留。":"任务结束，请检查逐项状态；如需重试，请重新预检。");
            if(closePending)Close();
        }
        private void ReleaseWorkflow()
        {
            var active = activeWorkflow;
            activeWorkflow = null;
            if (active == null) return;
            try { active.Dispose(); }
            catch (Exception error) { Append("关闭临时报表时遇到问题：" + error.Message); }
        }
        internal void RestoreLastConfiguration(){}
        internal void Shutdown(){if(running){cancelled=closePending=true;}else Close();}
    }
}
