using System;
using System.Collections.Generic;
using System.Drawing;
using System.Diagnostics;
using System.Linq;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class CompanyWorkbookForm : Form
    {
        private readonly TextBox template = new TextBox { ReadOnly = true, Width = 520 }, output = new TextBox { ReadOnly = true, Width = 520 };
        private readonly ComboBox source = Choice(), target = Choice(), naming = Choice(), code = Choice(), full = Choice(), targetCode = Choice(), targetName = Choice();
        private readonly NumericUpDown header = Number(1), first = Number(0), last = Number(0), leadHeader = Number(1), leadRow = Number(0);
        private readonly CheckBox update = BatchFormStyle.Toggle("同时更新 Lead 的指定行", true);
        internal readonly NumericUpDown RemoveTailCharacters = new NumericUpDown { Minimum = 0, Maximum = 32767, Width = 85, Name = "companyRemoveTailCharacters" };
        internal readonly ResultGrid NamePreview = new ResultGrid { Dock = DockStyle.Fill, ReadOnly = true, RowHeadersVisible = false, AllowUserToAddRows = false, AllowUserToDeleteRows = false, Name = "companyNamePreview" };
        private readonly Action<bool> showLog;
        private readonly AppleSurface progressCard;
        private readonly RoundedButton namingJump, leadJump;
        private readonly RichTextBox log = new RichTextBox { Dock = DockStyle.Fill, ReadOnly = true, BackColor = Color.White };
        internal readonly ProgressBar Progress = new AppleMotionBar { Dock = DockStyle.Top, Style = ProgressBarStyle.Continuous, Height = 10, Name = "companyTaskProgress" };
        internal readonly Label ProgressCounts = new Label { AutoSize = true, Dock = DockStyle.Top, Name = "companyProgressCounts", ForeColor = ApplePalette.Ink, Font = Ui.MakeFont(9.2f, FontStyle.Bold, null) };
        internal readonly Label ProgressTiming = new Label { AutoSize = true, Dock = DockStyle.Top, Name = "companyProgressTiming", ForeColor = ApplePalette.InkSecondary };
        internal readonly Label CurrentTask = new Label { AutoSize = true, MinimumSize = new Size(0, 20), Dock = DockStyle.Top, Name = "companyCurrentTask", AutoEllipsis = true, ForeColor = ApplePalette.InkTertiary, Margin = new Padding(0, 2, 0, 0) };
        private readonly TableLayoutPanel progressArea = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 4, Padding = Padding.Empty, BackColor = Color.White };
        private readonly AppleBanner banner = new AppleBanner("单体模板生成", "按公司名单生成工作簿，逐份回填 Lead。", "template", "参数配置", "预览核对", "批量生成");
        private readonly CompanyWorkbookProgress taskProgress = new CompanyWorkbookProgress();
        private readonly Stopwatch elapsed = new Stopwatch();
        private readonly FlowLayoutPanel inputs = new BufferedFlowLayoutPanel { Dock = DockStyle.Fill, AutoScroll = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, BackColor = Color.White };
        private readonly RoundedButton start = BatchFormStyle.ActionButton("开始生成", 116), cancel = BatchFormStyle.ActionButton("取消任务", 102);
        internal readonly RoundedButton PreviewNames = BatchFormStyle.ActionButton("预览文件名", 122);
        private readonly Dictionary<string, Control> selectionButtons = new Dictionary<string, Control>();
        private readonly Label selectionInfo = Label("在表中选择会打开临时只读模板副本；取消保留原参数，原模板修改后须重新选择模板。");
        private readonly Timer timer = new Timer { Interval = 30 };
        private BatchProgressSession progressView;
        private readonly BatchPresetActions presets;
        private CompanyWorkbookHost host, parentHost;
        private bool fixedLeadTemplate;
        private readonly TextBox parentWorkbook = new TextBox { ReadOnly = true, Width = 520, Name = "companyParentWorkbook", AccessibleName = "父合并表" };
        private CompanyWorkbookRequest request;
        private List<CompanyWorkbookRecord> records;
        private bool ticking, cancelled, closePending, loading, preparing;
        internal event Action<bool> BusyChanged;
        internal Func<string, CompanyWorkbookHost> OpenTemplate;
        internal Func<CompanyWorkbookHost> OpenCurrentTemplate;
        internal readonly CheckBox StructureMode = BatchFormStyle.Toggle("使用架构表", false);
        private CompanyStructurePicker structurePicker;
        internal Func<string, CompanyWorkbookHost> OpenStructure;
        internal CompanyStructurePicker Structure
        {
            get
            {
                if (structurePicker == null)
                {
                    structurePicker = new CompanyStructurePicker { Visible = false, SimpleMode = true,
                        OpenSource = path =>
                        {
                            if (OpenStructure == null) throw new InvalidOperationException("架构表读取服务尚未连接。");
                            return OpenStructure(path);
                        }, Log = message => { showLog(true); Append(message); } };
                    if (inputWidth > 0) structurePicker.Width = inputWidth;
                    structurePicker.Changed += delegate { InvalidateNames(); };
                    inputs.Controls.Add(structurePicker);
                }
                return structurePicker;
            }
        }
        internal bool RememberConfigurationEnabled;
        private readonly RoundedButton structureSettings = BatchFormStyle.ActionButton("更改模板与输出设置", 180);
        private bool showStructureSetup;
        internal Func<bool> CanRun;
        internal bool Running { get { return records != null; } }
        private static ComboBox Choice() { return new ComboBox { Width = 180, DropDownWidth = 300, DropDownStyle = ComboBoxStyle.DropDownList }; }
        private static void SetNumber(NumericUpDown control, int value)
        { control.Value = value; control.Text = value.ToString(System.Globalization.CultureInfo.InvariantCulture); }
        private static NumericUpDown Number(int value) { return new NumericUpDown { Minimum = 0, Maximum = 1048576, Value = value, Width = 85 }; }
        internal CompanyWorkbookForm()
        {
            Text = "单体模板生成"; DialogSizing.Prepare(this, "company.workbooks", "table", Ui.Blue);
            BatchFormStyle.ApplyCanvas(this);
            BatchFormStyle.Paths(this, template, output, parentWorkbook);
            BatchFormStyle.StyleLog(log);
            BatchFormStyle.DangerSoft(cancel);
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(14, 12, 14, 10), ColumnCount = 1, RowCount = 5 };
            root.SuspendLayout();
            inputs.SuspendLayout();
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 62));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 38));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var browse = BatchFormStyle.Button("选择模板…", 115); browse.Click += delegate { PickTemplate(); };
            var current = BatchFormStyle.Button("使用当前工作簿", 145);
            current.Click += delegate { LoadTemplate(null); };
            inputs.Controls.Add(BatchFormStyle.Section("模板与输出"));
            AddRow("模板文件", template, browse, current);
            var browseParent = BatchFormStyle.Button("选择父合并表…", 145);
            browseParent.Click += delegate
            {
                if (CanRun != null && !CanRun()) return;
                string[] paths = HostDialogService.OpenFiles(this, "父合并表 (*.xlsx;*.xls)|*.xlsx;*.xls");
                if (paths.Length == 1) LoadParent(paths[0]);
            };
            AddRow("父合并表", parentWorkbook, browseParent);
            var chooseOutput = BatchFormStyle.Button("选择文件夹…", 115); chooseOutput.Click += delegate
            { string selected = HostDialogService.Folder(this, "选择过程表输出文件夹", true); if (!string.IsNullOrEmpty(selected)) output.Text = selected; };
            AddRow("输出文件夹", output, chooseOutput);
            structureSettings.Visible=false;structureSettings.Click+=delegate{showStructureSetup=!showStructureSetup;SetStructureMode();};
            AddRow("任务来源", StructureMode, structureSettings);
            StructureMode.CheckedChanged += delegate { SetStructureMode(); };
            presets = new BatchPresetActions(this, "company", CapturePreset, ApplyPreset,
                delegate { return !Running && !ticking && !preparing && (CanRun == null || CanRun()); }, Append);
            banner.AttachAccessory(presets.Gear);
            var namesHeading = BatchFormStyle.Section("公司来源与文件命名"); namesHeading.Tag = "命名分组"; inputs.Controls.Add(namesHeading);
            AddRow("来源工作表", source, Label("表头行"), header, PickButton("sourceHeader"));
            AddRow("来源数据行", Label("起始（必填）"), first, Label("结束（必填，含此行）"), last, PickButton("data"));
            AddRow("命名名称", naming, PickButton("naming"));
            AddRow("名称处理", Label("自动去除末尾 Excel 后缀，再从末尾去除"), RemoveTailCharacters, Label("个字符"));
            inputs.Controls.Add(BatchFormStyle.Section("Lead 写入位置"));
            AddRow("目标表中替换字段", Label("编码"), code, PickButton("code"), Label("全称"), full, PickButton("full"));
            AddRow("目标工作表", target, Label("表头行"), leadHeader, PickButton("targetHeader"));
            AddRow("目标字段", Label("编码"), targetCode, PickButton("targetCode"), Label("全称"), targetName, PickButton("targetName"));
            AddRow("Lead 写入行", leadRow, PickButton("leadRow"), Label("必填：在指定行写入 Lead 字段"));

            if (DialogPreviewFactory.IsConstructing || FormatSession.Capture(this).Formats.Keys.Any(key =>
                key.StartsWith("company.workbooks::", StringComparison.Ordinal)))
                Structure.Visible = false;
            progressArea.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < 4; i++) progressArea.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            progressArea.Controls.Add(ProgressCounts, 0, 0); progressArea.Controls.Add(Progress, 0, 1);
            progressArea.Controls.Add(ProgressTiming, 0, 2); progressArea.Controls.Add(CurrentTask, 0, 3);
            progressCard = new AppleSurface { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(12, 7, 12, 7), Margin = new Padding(0, 0, 0, 8) };
            progressCard.Controls.Add(progressArea);
            NamePreview.Columns.Add("row", "来源行"); NamePreview.Columns.Add("company", "公司名称");
            NamePreview.Columns.Add("raw", "原命名字段"); NamePreview.Columns.Add("file", "将生成的文件名");
            NamePreview.Columns["company"].AutoSizeMode = NamePreview.Columns["raw"].AutoSizeMode = NamePreview.Columns["file"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Ui.StyleGrid(NamePreview);
            BatchFormStyle.PathColumn(NamePreview.Columns["file"]);
            AppleGridEnhancer.Attach(NamePreview);
            var previewCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(8), Margin = Padding.Empty };
            previewCard.Controls.Add(NamePreview);
            var logCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(10, 8, 10, 8), Margin = new Padding(0, 8, 0, 0) };
            logCard.Controls.Add(log);
            var details = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 2, ColumnCount = 1, Margin = new Padding(0, 0, 0, 6) };
            details.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            details.RowStyles.Add(new RowStyle(SizeType.Percent, 68)); details.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
            details.Controls.Add(previewCard, 0, 0); details.Controls.Add(logCard, 0, 1);
            var parameterCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(12, 8, 12, 8), Margin = new Padding(0, 0, 0, 8) };
            var sections = new BatchSections(inputs);
            sections.AddSection("模板与输出", browse, template, output, current, chooseOutput, parentWorkbook, browseParent);
            sections.AddSection("任务来源", StructureMode, structureSettings);
            namingJump = sections.AddSection("名单与命名", source, header, first, last, naming, RemoveTailCharacters);
            leadJump = sections.AddSection("Lead 写入", target, code, full, targetCode, targetName, leadHeader, leadRow);
            parameterCard.Controls.Add(sections);
            root.Controls.Add(banner, 0, 0); root.Controls.Add(parameterCard, 0, 1); root.Controls.Add(progressCard, 0, 2); root.Controls.Add(details, 0, 3);
            var actions = Ui.ActionBar(); actions.BackColor = ApplePalette.Canvas;
            showLog = BatchFormStyle.LogToggle(details, 1, logCard, actions);
            var caption = BatchFormStyle.ResultHeader(previewCard, "文件名预览", BatchFormStyle.FocusList(root, parameterCard));
            ExcelTaskUi.EmptyGrid(NamePreview, "选好模板和命名字段后，点击“预览文件名”核对输出文件。");
            Action syncButtons = delegate
            {
                bool ready = NamePreview.Rows.Count > 0;
                caption.Text = ready ? "文件名预览   ·   " + NamePreview.Rows.Count + " 家" : "文件名预览";
                BatchFormStyle.Highlight(PreviewNames, start, ready);
                if (!Running && !ticking && !preparing)
                {
                    banner.Steps.ActiveIndex = ready ? 1 : 0;
                    banner.Status.SetStatus(ready ? "已预览 " + NamePreview.Rows.Count + " 家" : "待配置",
                        ready ? AppleTone.Ready : AppleTone.Neutral);
                }
            };
            NamePreview.RowsAdded += delegate { syncButtons(); };
            NamePreview.RowsRemoved += delegate { syncButtons(); };
            BatchFormStyle.Highlight(PreviewNames, start, false); root.Controls.Add(BatchFormStyle.Footer(actions, cancel, PreviewNames, start), 0, 4); Controls.Add(root);
            PreviewNames.Click += delegate { PreviewFileNames(); };
            start.Click += delegate { Start(); }; cancel.Click += delegate { RequestCancel(); };
            cancel.Enabled = false;
            source.SelectedIndexChanged += delegate { RefreshFields(false); };
            target.SelectedIndexChanged += delegate { RefreshFields(true); };
            header.ValueChanged += delegate { RefreshFields(false); }; leadHeader.ValueChanged += delegate { RefreshFields(true); };
            update.CheckedChanged += delegate { SetLeadEnabled(); };
            RemoveTailCharacters.ValueChanged += delegate { InvalidateNames(); };
            naming.SelectedIndexChanged += delegate { InvalidateNames(); };
            first.ValueChanged += delegate { InvalidateNames(); }; last.ValueChanged += delegate { InvalidateNames(); };
            output.TextChanged += delegate { InvalidateNames(); };
            foreach (var field in new[] { code, full, targetCode, targetName }) field.SelectedIndexChanged += delegate { InvalidateNames(); };
            leadRow.ValueChanged += delegate { InvalidateNames(); };
            timer.Tick += delegate { Tick(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            { if (Running || ticking || preparing) { e.Cancel = true; closePending = true; RequestCancel(); } else RememberConfiguration(); };
            Disposed += delegate { timer.Stop(); timer.Dispose(); if (progressView != null) progressView.Close(); ReleaseHost(); if (parentHost != null) parentHost.Dispose(); };
            inputs.ClientSizeChanged += delegate { FitInputRows(); };
            FontChanged += delegate { FitInputRows(); };
            progressArea.ClientSizeChanged += delegate
            {
                int pw = Math.Max(80, progressArea.ClientSize.Width - 4);
                ProgressCounts.MaximumSize = ProgressTiming.MaximumSize = CurrentTask.MaximumSize = new Size(pw, 0);
            };
            Shown += delegate { FitInputRows(); };
            ResetProgress("等待开始");
            inputs.ResumeLayout(false);
            root.ResumeLayout(true);
        }
        internal void ResetProgress(string state)
        {
            elapsed.Reset(); taskProgress.Reset(0); CurrentTask.Text = "";
            RenderProgress(state, false);
        }
        private Dictionary<string, Control> PresetFields()
        {
            return new Dictionary<string, Control> {
                { "source", source }, { "header", header }, { "first", first }, { "last", last },
                { "naming", naming }, { "code", code }, { "full", full }, { "update", update },
                { "target", target }, { "targetHeader", leadHeader }, { "targetRow", leadRow },
                { "targetCode", targetCode }, { "targetName", targetName }, { "output", output },
                { "removeTail", RemoveTailCharacters }
            };
        }
        internal BatchPreset CapturePreset()
        {
            ValidateChildren();
            var values = BatchPresetStore.Capture(PresetFields()); values["parentWorkbook"] = parentWorkbook.Text; values["structureMode"]=StructureMode.Checked.ToString();
            foreach(var entry in Structure.Configuration())values[entry.Key]=entry.Value;
            return new BatchPreset { Feature = "company", Context = template.Text, Values = values };
        }
        internal static string LastConfigurationFile
        { get { return System.IO.Path.Combine(System.IO.Path.GetDirectoryName(BatchPresetStore.Library("company")),"company-last-settings.json"); } }
        internal void RememberConfiguration()
        {
            if(!RememberConfigurationEnabled||!StructureMode.Checked||host==null||string.IsNullOrWhiteSpace(targetCode.Text)||string.IsNullOrWhiteSpace(targetName.Text)||leadRow.Value<=leadHeader.Value||!System.IO.Directory.Exists(output.Text)||!System.IO.Path.IsPathRooted(template.Text))return;
            try{host.ValidateStructureTarget(BuildRequest(false));var preset=CapturePreset();preset.Name="上次有效架构配置";BatchPresetStore.Write(LastConfigurationFile,preset,true);}
            catch(Exception error){Append("上次配置未能记住："+error.Message);}
        }
        internal void RestoreLastConfiguration()
        {
            if(!RememberConfigurationEnabled||!System.IO.File.Exists(LastConfigurationFile))return;
            try{ApplyPreset(BatchPresetStore.Read(LastConfigurationFile,"company"));Append("已沿用上次模板「"+template.Text+"」、输出目录「"+output.Text+"」和写入位置；选择架构表后重新预览即可。");}
            catch(Exception error){Append("上次配置暂不能恢复，请选择一次已有预设或模板："+error.Message);}
        }
        internal void ApplyPreset(BatchPreset preset)
        {
            if (Running || ticking || preparing || (CanRun != null && !CanRun())) throw new InvalidOperationException("任务执行期间不能应用预设。");
            BatchPresetStore.Validate(preset, "company");
            var fields = PresetFields(); var values = new Dictionary<string,string>(preset.Values);
            string mode;bool external=StructureMode.Checked;
            if(values.TryGetValue("structureMode",out mode)){bool savedMode;if(!bool.TryParse(mode,out savedMode))throw new InvalidOperationException("架构表模式预设无效。");external=external||savedMode;values.Remove("structureMode");}
            var structureSettings=new Dictionary<string,string>();foreach(string key in CompanyStructurePicker.ConfigurationKeys){string value;if(values.TryGetValue(key,out value)){structureSettings[key]=value;values.Remove(key);}}
            CompanyStructurePicker.ValidateConfiguration(structureSettings);
            string parentPath; values.TryGetValue("parentWorkbook", out parentPath); values.Remove("parentWorkbook");
            values.Remove("stripSuffix");
            BatchPresetStore.ValidateFields(fields, values);
            CompanyWorkbookHost candidate = null, parentCandidate = null;
            preparing = true; SetBusy(true);
            try
            {
            if (!string.IsNullOrEmpty(preset.Context) && (host == null || !string.Equals(template.Text, preset.Context, StringComparison.OrdinalIgnoreCase)))
            {
                if (OpenTemplate == null) throw new InvalidOperationException("模板读取服务尚未连接。");
                candidate = OpenTemplate(preset.Context);
            }
            var reading = candidate ?? host;
            if (reading == null) throw new InvalidOperationException("请先选择模板；原模板位置：" + preset.Context);
            bool fixedTarget = reading.HasFixedLeadTemplate();
            if (fixedTarget)
            {
                values["target"] = reading.Sheets.First(name => string.Equals(name, "Lead", StringComparison.OrdinalIgnoreCase));
                values["targetHeader"] = "1"; values["targetRow"] = "2";
                values["targetCode"] = "公司简称"; values["targetName"] = "公司全称"; values["update"] = "True";
            }
            if (!external && !string.IsNullOrEmpty(parentPath))
            {
                if (OpenTemplate == null) throw new InvalidOperationException("父合并表读取服务尚未连接。");
                parentCandidate = OpenTemplate(parentPath);
            }
            var sourceReading = parentCandidate ?? parentHost;
            if (!external && sourceReading == null) throw new InvalidOperationException("请先选择父合并表，再应用名单预设。");
            if (!external && !string.Equals(values["source"], "lead", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("该预设的来源工作表须改为父合并表 Lead，请重新配置名单并保存预设。");
            bool updating = external || bool.Parse(values["update"]);
            if ((!external && !sourceReading.Sheets.Contains(values["source"])) || (updating && !reading.Sheets.Contains(values["target"]))) throw new InvalidOperationException("模板缺少预设工作表，请选择对应模板或手动配置。");
            var sourceHeaders = external ? new Dictionary<string,int>() : sourceReading.Headers(values["source"], int.Parse(values["header"]));
            var targetHeaders = updating ? reading.Headers(values["target"], int.Parse(values["targetHeader"])) : new Dictionary<string, int>();
            foreach (string key in new[] { "naming", "code", "full" })
                if (!external && (updating || key == "naming") && values[key].Length > 0 && !sourceHeaders.ContainsKey(values[key])) throw new InvalidOperationException("来源表缺少预设字段：" + values[key]);
            foreach (string key in new[] { "targetCode", "targetName" })
                if (updating && values[key].Length > 0 && !targetHeaders.ContainsKey(values[key])) throw new InvalidOperationException("当前目标表缺少预设字段：" + values[key]);
            loading = true;
            try
            {
                if (candidate != null)
                {
                    target.Items.Clear(); target.Items.AddRange(candidate.Sheets.ToArray());
                }
                if (!external)
                {
                    source.Items.Clear();
                    source.Items.AddRange(sourceReading.Sheets.Where(name => string.Equals(name, "lead", StringComparison.OrdinalIgnoreCase)).ToArray());
                }
                foreach (var box in new[] { naming, code, full }) { box.Items.Clear(); box.Items.AddRange(new List<string>(sourceHeaders.Keys).ToArray()); }
                foreach (var box in new[] { targetCode, targetName }) { box.Items.Clear(); box.Items.AddRange(new List<string>(targetHeaders.Keys).ToArray()); }
                BatchPresetStore.Apply(fields, values);
                fixedLeadTemplate = fixedTarget;
                StructureMode.Checked=external;
                Structure.ApplyConfiguration(structureSettings);
            }
            finally { loading = false; }
            if (candidate != null)
            {
                var previous = host; host = candidate; candidate = null; template.Text = preset.Context;
                if (previous != null) try { previous.Dispose(); } catch (Exception error) { Append("旧读取副本清理失败：" + error.Message); }
            }
            if (parentCandidate != null)
            {
                var previous = parentHost; parentHost = parentCandidate; parentCandidate = null; parentWorkbook.Text = parentPath;
                if (previous != null) previous.Dispose();
            }
            InvalidateNames(); SetLeadEnabled(); showStructureSetup=false;SetStructureMode();ResetProgress("预设已应用，请重新预览");
            selectionInfo.Text = "预设仅应用参数，当前模板：" + template.Text + "；保存时模板：" + preset.Context;
            }
            finally
            {
                try { if (candidate != null) candidate.Dispose(); if (parentCandidate != null) parentCandidate.Dispose(); }
                finally { preparing = false; SetBusy(false); if (closePending) Close(); }
            }
        }
        private void RenderProgress(string state, bool running)
        {
            progressCard.Visible = running || taskProgress.Total > 0;
            Progress.Maximum = Math.Max(1, taskProgress.Total); Progress.Value = taskProgress.Completed;
            var motion = Progress as AppleMotionBar; if (motion != null) motion.Active = running;
            ProgressCounts.Text = taskProgress.Counts(state);
            ProgressTiming.Text = taskProgress.Timing(elapsed.Elapsed, running);
            if (running)
            {
                banner.Steps.ActiveIndex = 2;
                banner.Status.SetStatus(cancelled ? "正在收尾" : "生成中 " + taskProgress.Completed + "/" + Math.Max(1, taskProgress.Total),
                    cancelled ? AppleTone.Warning : AppleTone.Active);
            }
            else if ((state ?? "").Contains("失败"))
            {
                banner.Status.SetStatus("存在异常", AppleTone.Danger);
            }
            else if ((state ?? "").Contains("全部完成"))
            {
                banner.Steps.ActiveIndex = 2;
                banner.Status.SetStatus("全部完成", AppleTone.Ready);
            }
            else if ((state ?? "").Contains("取消"))
            {
                banner.Status.SetStatus("已取消", AppleTone.Warning);
            }
            else if (NamePreview.Rows.Count > 0)
            {
                banner.Steps.ActiveIndex = 1;
                banner.Status.SetStatus("已预览 " + NamePreview.Rows.Count + " 家", AppleTone.Ready);
            }
            else
            {
                banner.Steps.ActiveIndex = 0;
                banner.Status.SetStatus(host == null ? "待选模板" : "待预览", AppleTone.Neutral);
            }
            if (progressView != null) progressView.State.Update(taskProgress.Total, taskProgress.Completed, state, CurrentTask.Text);
            // Paint before the next STA COM operation without pumping other commands.
            progressArea.Refresh();
        }
        private void RequestCancel()
        {
            if (cancelled) return;
            cancelled = true; cancel.Enabled = false;
            if (progressView != null) progressView.State.Cancel();
            RenderProgress("正在取消，等待当前文件收尾", true);
            Append("已请求取消，当前文件完成后停止。");
        }
        private static Label Label(string text) { return new Label { Text = text, AutoSize = true, Margin = new Padding(3, 6, 3, 3) }; }
        private void InvalidateNames()
        {
            if (Running || preparing) return;
            NamePreview.Rows.Clear();
            progressCard.Visible = false;
            banner.Steps.ActiveIndex = 0;
            banner.Status.SetStatus(host == null ? "待选模板" : "待预览", AppleTone.Neutral);
        }
        private CompanyWorkbookRequest BuildRequest(bool namesOnly)
        {
            return new CompanyWorkbookRequest { SourceSheet = source.Text, TargetSheet = target.Text, NameField = naming.Text, CodeField = code.Text, FullNameField = full.Text,
                TargetCodeField = fixedLeadTemplate ? "公司简称" : targetCode.Text, TargetNameField = fixedLeadTemplate ? "公司全称" : targetName.Text, Output = output.Text, HeaderRow = (int)header.Value,
                FirstRow = (int)first.Value, LastRow = (int)last.Value, TargetHeaderRow = fixedLeadTemplate ? 1 : (int)leadHeader.Value, TargetRow = fixedLeadTemplate ? 2 : (int)leadRow.Value, UpdateLead = (fixedLeadTemplate || update.Checked || StructureMode.Checked) && !namesOnly,
                RemoveTailCharacters = (int)RemoveTailCharacters.Value, UpdateStructureFields = StructureMode.Checked || (fixedLeadTemplate && !namesOnly) };
        }
        private List<CompanyWorkbookRecord> PreviewRecords(CompanyWorkbookRequest value, bool namesOnly)
        {
            if (!StructureMode.Checked)
            {
                if (parentHost == null) throw new InvalidOperationException("请先选择父合并表，从 Lead 读取来源名单。");
                return host.Preview(value, Append, parentHost);
            }
            var rows=CompanyStructureTasks.Records(Structure.Selected());
            foreach(var row in rows)Structure.Report(row.Row,"待预检");
            int blocked=0;
            var valid=host.PreviewStructure(value,rows,namesOnly,false,delegate(CompanyWorkbookRecord row,string reason){blocked++;Structure.Report(row.Row,"阻止："+reason);Append("阻止架构表第"+row.Row+"行「"+row.Name+"」："+reason+"；该项不生成。");});
            foreach(var row in valid)Structure.Report(row.Row,"通过");
            Append("架构任务预检：选中"+rows.Count+"项，通过"+valid.Count+"项，阻止"+blocked+"项；只生成通过项。");
            return valid;
        }
        private void SetStructureMode()
        {
            if (StructureMode.Checked) Structure.Visible = true;
            else if (structurePicker != null) structurePicker.Visible = false;
            if(StructureMode.Checked&&(host==null||target.SelectedIndex<0||string.IsNullOrWhiteSpace(targetCode.Text)||string.IsNullOrWhiteSpace(targetName.Text)||leadRow.Value<=leadHeader.Value||!System.IO.Directory.Exists(output.Text)))showStructureSetup=true;
            structureSettings.Visible=StructureMode.Checked;structureSettings.Text=showStructureSetup?"收起模板与输出设置":"更改模板与输出设置";
            var hidden=new HashSet<string>{"父合并表","命名分组","来源工作表","来源数据行","命名名称","名称处理","目标表中替换字段"};
            var setup=new HashSet<string>{"模板文件","目标工作表","目标字段","Lead 写入行"};
            foreach(Control row in inputs.Controls)
            {
                string title=row.Tag as string;if(title!=null&&hidden.Contains(title))row.Visible=!StructureMode.Checked;
                if(title!=null&&setup.Contains(title))row.Visible=!StructureMode.Checked||showStructureSetup;
                if(title=="目标字段")foreach(Control cell in row.Controls)if(cell is Label&&(cell.Text=="编码"||cell.Text=="简称"))cell.Text=StructureMode.Checked?"简称":"编码";
            }
            namingJump.Visible = !StructureMode.Checked;
            leadJump.Visible = !StructureMode.Checked || showStructureSetup;
            InvalidateNames();
            FitInputRows();
        }
        internal void ShowNamePreview(IList<CompanyWorkbookRecord> rows)
        {
            NamePreview.Rows.Clear();
            foreach (var row in rows)
            {
                int index = NamePreview.Rows.Add(row.Row, row.FullName, row.Name, System.IO.Path.GetFileName(row.OutputPath));
                NamePreview.Rows[index].Cells["file"].ToolTipText = row.OutputPath;
            }
        }
        private void PreviewFileNames()
        {
            if (Running || ticking || preparing) return;
            if (CanRun != null && !CanRun()) { Append("宿主正在执行其他任务，请稍后再试。"); return; }
            try
            {
                if (host == null) throw new InvalidOperationException("请先选择模板。");
                ValidateChildren();
                var previewRequest = BuildRequest(true);
                preparing = true; SetBusy(true); cancel.Enabled = false; NamePreview.Rows.Clear();
                var preview = PreviewRecords(previewRequest,true);
                ShowNamePreview(preview); showLog(false);
                elapsed.Reset(); taskProgress.Reset(preview.Count); CurrentTask.Text = "尚未开始生成。"; RenderProgress("文件名已预览，等待生成", false);
                Append("文件名预览完成，共 " + preview.Count + " 项；未生成工作簿。生成前还会校验 Lead 配置和数据。");
            }
            catch (Exception error) { NamePreview.Rows.Clear(); showLog(true); Append("预览文件名失败：" + error.Message); }
            finally { preparing = false; SetBusy(false); if (closePending) Close(); }
        }
        private Control PickButton(string kind)
        {
            var button = BatchFormStyle.Button("在表中选择…", 116); button.Name = "companyPick_" + kind;
            button.Click += delegate { PickParameter(kind); };
            selectionButtons.Add(kind, button); return button;
        }
        private void PickParameter(string kind)
        {
            if (Running || ticking || preparing || (CanRun != null && !CanRun())) return;
            bool hidden = false;
            BatchProgressSession selectionProgress = null;
            try
            {
                if (host == null) throw new InvalidOperationException("请先选择磁盘模板。");
                ValidateChildren();
                var currentRequest = BuildRequest(false);
                preparing = true; SetBusy(true); cancel.Enabled = false;
                selectionProgress = new BatchProgressSession("正在准备表中选区");
                Hide(); hidden = true;
                bool targetSelection = kind == "targetHeader" || kind == "targetCode" || kind == "targetName" || kind == "leadRow";
                var reading = targetSelection ? host : parentHost;
                if (reading == null) throw new InvalidOperationException("请先选择父合并表。");
                var selected = reading.Pick(kind, currentRequest, null, delegate(string stage)
                {
                    if (selectionProgress.State.Cancelled) throw new OperationCanceledException("已取消准备选区。");
                    if (stage == null) selectionProgress.Close();
                    else { selectionProgress.State.Update(0, 0, stage, "只读副本仅用于读取坐标，不运行外部脚本。"); selectionProgress.State.Log(stage); }
                });
                if (selected != null) ApplyPicked(kind, selected);
            }
            catch (Exception error) { Append("选区未应用：" + error.Message + "；可重新选择或手动配置。"); }
            finally
            {
                if (selectionProgress != null) selectionProgress.Close();
                preparing = false;
                if (!IsDisposed)
                {
                    SetBusy(false);
                    if (hidden) { Show(); Activate(); }
                    if (closePending) Close();
                }
            }
        }
        internal void ApplyPicked(string kind, CompanyWorkbookSelection selected)
        {
            bool fieldPicker = kind == "naming" || kind == "code" || kind == "full" || kind == "targetCode" || kind == "targetName";
            if (fieldPicker)
            {
                bool isTarget = kind == "targetCode" || kind == "targetName";
                var sheetBox = isTarget ? target : source;
                var headerBox = isTarget ? leadHeader : header;
                bool changed = sheetBox.Text != selected.Sheet || headerBox.Value != selected.Row;
                loading = true;
                try { Select(sheetBox, selected.Sheet); SetNumber(headerBox, selected.Row); }
                finally { loading = false; }
                RefreshFields(isTarget);
                if (changed) { if (isTarget) SetNumber(leadRow, 0); else { SetNumber(first, 0); SetNumber(last, 0); } }
            }
            if (kind == "sourceHeader" || kind == "targetHeader")
            {
                bool isTarget = kind == "targetHeader";
                bool changed = (isTarget ? target : source).Text != selected.Sheet || (isTarget ? leadHeader : header).Value != selected.Row;
                loading = true;
                try { Select(isTarget ? target : source, selected.Sheet); SetNumber(isTarget ? leadHeader : header, selected.Row); }
                finally { loading = false; }
                RefreshFields(isTarget);
                if (changed) { if (isTarget) SetNumber(leadRow, 0); else { SetNumber(first, 0); SetNumber(last, 0); } }
            }
            else if (kind == "data") { SetNumber(first, selected.Row); SetNumber(last, selected.LastRow); }
            else if (kind == "leadRow") SetNumber(leadRow, selected.Row);
            else
            {
                ComboBox box = kind == "naming" ? naming : kind == "code" ? code : kind == "full" ? full : kind == "targetCode" ? targetCode : targetName;
                Select(box, selected.Field);
            }
            NamePreview.Rows.Clear();
            selectionInfo.Text = "已选择：" + selected.Sheet + " / 第 " + selected.Row + (selected.LastRow > selected.Row ? "—" + selected.LastRow : "") + " 行，列 " + SummaryColumns.Letter(selected.Column)
                + (string.IsNullOrEmpty(selected.Field) ? "" : "，字段「" + selected.Field + "」") + "。请重新预览并核对。";
            Append(selectionInfo.Text);
        }
        private void AddRow(string title, params Control[] controls)
        {
            var row = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, FlowDirection = FlowDirection.LeftToRight, Margin = new Padding(0, 2, 0, 2), BackColor = Color.White, Tag = title };
            row.SuspendLayout();
            row.Controls.Add(new Label { Text = title, AutoSize = true, UseMnemonic = false, ForeColor = ApplePalette.Ink, Tag = "companyRowTitle", MinimumSize = new Size(105, 0), Margin = new Padding(3, 7, 3, 3) });
            row.Controls.AddRange(controls);
            inputs.Controls.Add(row);
            row.ResumeLayout(false);
        }
        private int inputWidth;
        private float inputScale;
        private Font inputFont;
        private void FitInputRows()
        {
            float scale = ApplePalette.DeviceScale(inputs);
            int width = Math.Max(1, inputs.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - inputs.Padding.Horizontal);
            if (width == inputWidth && scale == inputScale && ReferenceEquals(Font, inputFont)) return;
            inputWidth = width;
            inputScale = scale;
            inputFont = Font;
            int titleWidth = (int)Math.Round(108 * scale);
            foreach (Control row in inputs.Controls)
                foreach (Control control in row.Controls)
                    if (Equals(control.Tag, "companyRowTitle"))
                        titleWidth = Math.Max(titleWidth, TextRenderer.MeasureText(control.Text, control.Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width + (int)Math.Round(14 * scale));
            int bodyMax = Math.Max(120, width - titleWidth - (int)Math.Round(18 * scale));
            inputs.SuspendLayout();
            try
            {
                int pathWidth = Math.Max(180, bodyMax - (int)Math.Round(288 * scale));
                parentWorkbook.Width = template.Width = output.Width = Math.Min((int)Math.Round(610 * scale), pathWidth);
                foreach (Control row in inputs.Controls)
                {
                    row.SuspendLayout();
                    try
                    {
                        if (row is CompanyStructurePicker)
                        {
                            row.Width = width;
                            continue;
                        }
                        row.MaximumSize = new Size(width, 0);
                        row.Width = width;
                        foreach (Control control in row.Controls)
                        {
                            if (Equals(control.Tag, "companyRowTitle"))
                            {
                                control.MaximumSize = Size.Empty;
                                control.MinimumSize = new Size(titleWidth, (int)Math.Round(24 * scale));
                            }
                            else if (control is Label || control is CheckBox)
                                control.MaximumSize = new Size(bodyMax, 0);
                        }
                    }
                    finally { row.ResumeLayout(false); }
                }
            }
            finally { inputs.ResumeLayout(true); }
        }
        internal void Append(string message) { if (!log.IsDisposed) { log.AppendText(DateTime.Now.ToString("HH:mm:ss") + " " + message + Environment.NewLine); log.SelectionStart = log.TextLength; log.ScrollToCaret(); } if (progressView != null) progressView.State.Log(message); }
        internal void Shutdown()
        {
            cancelled = true; closePending = true;
            if (!ticking)
            {
                timer.Stop(); if (Running) Finish(); Close();
            }
        }
        private void ReleaseHost()
        {
            var old = host; host = null;
            if (old != null) try { old.Dispose(); } catch (Exception error) { Append("读取副本清理失败：" + error.Message); }
        }
        private void PickTemplate()
        {
            if (CanRun != null && !CanRun()) { Append("宿主正在执行其他任务，请稍后再试。"); return; }
            string[] paths = HostDialogService.OpenFiles(this, "Excel 模板 (*.xlsx;*.xls)|*.xlsx;*.xls");
            if (paths.Length == 0) return;
            if (paths.Length != 1) { Append("请每次只选择一个原始模板。"); return; }
            LoadTemplate(paths[0]);
        }
        private void LoadTemplate(string path)
        {
            if (CanRun != null && !CanRun()) { Append("宿主正在执行其他任务，请稍后再试。"); return; }
            {
                try
                {
                    SetBusy(true);
                    ResetProgress("等待配置");
                    CompanyWorkbookHost candidate;
                    if (path == null)
                    {
                        if (OpenCurrentTemplate == null) throw new InvalidOperationException("当前工作簿读取服务尚未连接。");
                        candidate = OpenCurrentTemplate();
                    }
                    else
                    {
                        if (OpenTemplate == null) throw new InvalidOperationException("模板读取服务尚未连接。");
                        candidate = OpenTemplate(path);
                    }
                    ReleaseHost(); host = candidate; template.Text = host.TemplateSource;
                    fixedLeadTemplate = host.HasFixedLeadTemplate();
                    loading = true; target.Items.Clear(); targetCode.Items.Clear(); targetName.Items.Clear();
                    if (OpenTemplate == null) throw new InvalidOperationException("模板读取服务尚未连接。");

                    target.Items.AddRange(host.Sheets.ToArray());
                    Select(target, "lead");
                    Append("已读取模板快照，共 " + host.Sheets.Count + " 张表；如修改原模板，请重新选择以刷新快照。");
                    if (target.SelectedIndex < 0) Append(StructureMode.Checked?"请从实际模板中选择目标工作表；架构模式不要求公司汇总表。":"模板中没有 Lead，请选择目标工作表。");
                }
                catch (Exception error) { showLog(true); Append("读取模板失败 [" + (path ?? "当前工作簿") + "]：" + error); }
                finally { loading = false; SetBusy(false); RefreshFields(false); RefreshFields(true);SetStructureMode(); }
            }
        }
        internal void LoadParent(string path)
        {
            if (Running || ticking || preparing || (CanRun != null && !CanRun())) return;
            CompanyWorkbookHost candidate = null;
            preparing = true; SetBusy(true);
            try
            {
                if (OpenTemplate == null) throw new InvalidOperationException("父合并表读取服务尚未连接。");
                candidate = OpenTemplate(path);
                string lead = candidate.Sheets.FirstOrDefault(name => string.Equals(name, "lead", StringComparison.OrdinalIgnoreCase));
                if (lead == null) throw new InvalidOperationException("父合并表中没有 Lead 工作表，请选择包含公司名单的父合并表。");
                var previous = parentHost; parentHost = candidate; candidate = null;
                loading = true;
                try
                {
                    parentWorkbook.Text = parentHost.TemplateSource;
                    source.Items.Clear(); source.Items.AddRange(new object[] { lead }); Select(source, lead);
                    naming.Items.Clear(); code.Items.Clear(); full.Items.Clear();
                    SetNumber(first, 0); SetNumber(last, 0);
                }
                finally { loading = false; }
                if (previous != null) previous.Dispose();
                RefreshFields(false);
                Append("已读取父合并表 Lead，请指定表头、来源数据行和命名字段。");
            }
            catch (Exception error) { showLog(true); Append("读取父合并表失败：" + error.Message); }
            finally { if (candidate != null) candidate.Dispose(); preparing = false; InvalidateNames(); SetBusy(false); }
        }
        private static void Select(ComboBox box, string value)
        {
            box.SelectedIndex = -1;
            for (int i = 0; i < box.Items.Count; i++) if (string.Equals(Convert.ToString(box.Items[i]), value, StringComparison.OrdinalIgnoreCase)) { box.SelectedIndex = i; break; }
        }
        private void RefreshFields(bool isTarget)
        {
            if (loading || Running) return;
            InvalidateNames();
            var boxes = isTarget ? new[] { targetCode, targetName } : new[] { naming, code, full };
            string[] previous = Array.ConvertAll(boxes, b => b.Text);
            foreach (var box in boxes) box.Items.Clear();
            var reading = isTarget ? host : parentHost;
            if (reading == null || (isTarget ? target : source).SelectedIndex < 0) return;
            try
            {
                var headers = reading.Headers((isTarget ? target : source).Text, (int)(isTarget ? leadHeader : header).Value);
                string[] values = new List<string>(headers.Keys).ToArray();
                for (int i = 0; i < boxes.Length; i++)
                {
                    boxes[i].Items.AddRange(values);
                    Select(boxes[i], previous[i]);
                    if (boxes[i].SelectedIndex < 0) Select(boxes[i], isTarget ? (i == 0 ? "编码&简称" : "全称") : (i == 0 ? "公司名称" : i == 1 ? "编码&简称" : "全称"));
                    if (isTarget && boxes[i].SelectedIndex < 0) Select(boxes[i], i == 0 ? "公司简称" : "公司全称");
                    if (!isTarget && boxes[i].SelectedIndex < 0) Select(boxes[i], i == 0 ? "文件名称" : i == 1 ? "公司简称" : "公司全称");
                }
            }
            catch (Exception error) { Append("读取字段失败：" + error.Message); }
        }
        private void SetLeadEnabled()
        {
            if (fixedLeadTemplate)
            {
                bool wasLoading = loading; loading = true;
                try { Select(target, host.Sheets.First(name => string.Equals(name, "Lead", StringComparison.OrdinalIgnoreCase))); SetNumber(leadHeader, 1); SetNumber(leadRow, 2); Select(targetCode, "公司简称"); Select(targetName, "公司全称"); }
                finally { loading = wasLoading; }
            }
            foreach (Control c in new Control[] { target, leadHeader, leadRow, targetCode, targetName }) c.Enabled = update.Checked && !fixedLeadTemplate;
            foreach (Control c in new Control[] { code, full }) c.Enabled = update.Checked || fixedLeadTemplate;
            foreach (string key in new[] { "targetHeader", "targetCode", "targetName", "leadRow" }) selectionButtons[key].Enabled = update.Checked && !fixedLeadTemplate;
            foreach (string key in new[] { "code", "full" }) selectionButtons[key].Enabled = update.Checked || fixedLeadTemplate;
        }
        private void SetBusy(bool busy)
        {
            inputs.Parent.Enabled = !busy; start.Enabled = PreviewNames.Enabled = !busy; cancel.Enabled = busy;
            presets.Gear.Enabled = !busy;
            if (!busy) SetLeadEnabled();
            if (BusyChanged != null) BusyChanged(busy);
        }
        private void Start()
        {
            if (Running || ticking) return;
            if (CanRun != null && !CanRun()) { Append("宿主正在执行其他任务，请稍后再试。"); return; }
            try
            {
                if (host == null) throw new InvalidOperationException("请先选择模板。");
                ValidateChildren();
                request = BuildRequest(false);
                if (progressView != null) progressView.Close();
                progressView = new BatchProgressSession("单体模板生成");
                preparing = true; cancelled = false;
                SetBusy(true);
                cancel.Enabled = false;
                ResetProgress("正在预检，尚未开始生成");
                NamePreview.Rows.Clear();
                Append("正在预检模板、来源行、字段与输出目录…");
                records = PreviewRecords(request,false);
                RememberConfiguration();
                ShowNamePreview(records); showLog(true);
                taskProgress.Reset(records.Count); elapsed.Restart();
                cancel.Enabled = !cancelled;
                RenderProgress(cancelled ? "正在取消" : "开始生成", true);
                Append("预检通过，共 " + records.Count + " 家；来源「" + (StructureMode.Checked?"架构表任务":request.SourceSheet) + "」，目标「" + request.TargetSheet + "」第 " + request.TargetRow + " 行。开始生成。");
                if (progressView.State.Cancelled) RequestCancel();
                timer.Start();
            }
            catch (Exception error) { records = null; NamePreview.Rows.Clear(); showLog(true); ResetProgress("预检失败，未开始生成"); Append("预检失败：" + error); if (progressView != null) progressView.State.Finish("预检失败，未生成文件"); SetBusy(false); }
            finally { preparing = false; if (closePending && !Running) Close(); }
        }
        private void Tick()
        {
            if (ticking || !Running) return;
            ticking = true; timer.Stop();
            try
            {
                if (progressView != null && progressView.State.Cancelled && !cancelled) RequestCancel();
                if (cancelled || taskProgress.Remaining == 0) { Finish(); return; }
                var record = records[taskProgress.Completed];
                CurrentTask.Text = "正在处理第 " + (taskProgress.Completed + 1) + " / " + taskProgress.Total + " 项：" + System.IO.Path.GetFileName(record.OutputPath);
                RenderProgress("正在生成", true);
                bool succeeded = false;
                try { host.Generate(request, record, CompanyWorkbookHost.UpdateLead, Append); succeeded = true; Append("成功：来源第 " + record.Row + " 行 → " + record.OutputPath); }
                catch (Exception error)
                {
                    if (error is CompanyWorkbookStateException) cancelled = true;
                    Append("失败：来源第 " + record.Row + " 行 → " + record.OutputPath + "；工作表「" + request.TargetSheet + "」，字段「" + request.TargetCodeField + " / " + request.TargetNameField + "」：" + error);
                }
                taskProgress.Complete(succeeded);
                RenderProgress(cancelled ? "正在取消" : "正在生成", true);
            }
            finally
            {
                ticking = false;
                if (Running) timer.Start();
                else if (closePending) Close();
            }
        }
        private void Finish()
        {
            elapsed.Stop();
            string state = taskProgress.Remaining == 0 ? (taskProgress.Failed > 0 ? "已结束（存在失败）" : "全部完成") : "已取消";
            CurrentTask.Text = taskProgress.Remaining == 0 ? "本批任务已全部处理。" : "已停止，已成功文件保留。";
            RenderProgress(state, false);
            Append(state + "：成功 " + taskProgress.Succeeded + "，失败 " + taskProgress.Failed + "，未处理 " + taskProgress.Remaining + "。已成功文件保留；日志可选中复制。");
            if (progressView != null) progressView.State.Finish(state);
            records = null; SetBusy(false);
        }
    }
}
