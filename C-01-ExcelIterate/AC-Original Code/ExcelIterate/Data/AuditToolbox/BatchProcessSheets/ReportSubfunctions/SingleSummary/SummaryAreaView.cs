using System;
using System.Drawing;
using System.Collections.Generic;
using System.Windows.Forms;

namespace Excel_Iterate
{
    // UI only: no Excel objects cross this boundary. Uses the migration UI kit.
    internal sealed class SummaryAreaView : UserControl
    {
        internal event Action<string, bool> Pick;
        internal event Action<string> GroupRemoved;
        internal readonly List<string> ExtraGroups=new List<string>();
        private readonly Dictionary<string,Control> extraRows=new Dictionary<string,Control>();
        private TableLayoutPanel extraBody;
        private int nextGroup;
        internal void AddGroup(string type,string restored=null)
        {
            string key=restored;if(key==null){do{key=type+"_"+(++nextGroup);}while(extraRows.ContainsKey(key));}if(extraRows.ContainsKey(key))return;
            if(ExtraGroups.Count>=20)throw new InvalidOperationException("最多添加20组，请先删除不需要的配置。");
            var row=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=1,BackColor=Color.White,Margin=new Padding(0,4,0,4)};
            row.Controls.Add(Picker(type=="repeat"?"变量来源":"期间来源",key+"Source"));row.Controls.Add(Picker(type=="repeat"?"变量写入位置":"期间写入起点",key+"Target"));
            var remove=BatchFormStyle.ActionButton("删除这一组",120);row.Controls.Add(remove);inputs.Add(remove);
            remove.Click+=delegate{RemoveGroup(key);};extraRows.Add(key,row);ExtraGroups.Add(key);extraBody.Controls.Add(row);VariableHeaders.Checked=true;InvalidatePlan();
        }
        internal void RemoveGroup(string key)
        {
            Control row;if(!extraRows.TryGetValue(key,out row))return;
            Func<Control,bool> within=null;within=delegate(Control c){return c==row||(c.Parent!=null&&within(c.Parent));};inputs.RemoveAll(c=>within(c));
            addresses.Remove(key+"Source");addresses.Remove(key+"Target");extraRows.Remove(key);ExtraGroups.Remove(key);extraBody.Controls.Remove(row);row.Dispose();if(GroupRemoved!=null)GroupRemoved(key);InvalidatePlan();
        }
        internal void ClearGroups(){foreach(string key in ExtraGroups.ToArray())RemoveGroup(key);}

        internal event Action PreviewRequested, ExecuteRequested, UndoRequested, ConfirmRequested, Changed;
        internal event Action BatchFilesRequested;
        internal Action<string> LogSink;
        private readonly List<Control> inputs = new List<Control>();
        private readonly Dictionary<string, TextBox> addresses = new Dictionary<string, TextBox>();
        internal readonly TextBox Folder = new TextBox { Dock = DockStyle.Fill, Name = "summaryProjectFolder", ReadOnly = false, ShortcutsEnabled = true, AccessibleDescription = "可直接输入或粘贴项目文件夹路径，也可在 Excel 中选择存放路径文字的单元格。" };
        internal readonly ResultGrid ReferenceSources = new ResultGrid { AutoSize=false,Height=145,Dock=DockStyle.Top,AllowUserToAddRows=false,AllowUserToDeleteRows=false,RowHeadersVisible=false };
        private Control referenceBody;
        internal readonly CheckBox VariableHeaders = BatchFormStyle.Toggle("Lead 变量与期间关联", true);
        internal readonly CheckBox FormulaHeaders = BatchFormStyle.Toggle("使用公式关联 Lead（单列年度自动转置）", true);
        internal readonly CheckBox RepeatNames = BatchFormStyle.Toggle("每个年度列都填写公司名称", true);
        internal readonly CheckBox ReplaceHeaderArrays = BatchFormStyle.Toggle("允许整体重写既有表头数组（预检列出完整范围）", false);
        internal readonly CheckBox HeadersEnabled = new CheckBox { AutoSize = true, Checked=true };
        internal readonly Label HeaderPreview = new Label { AutoSize = true, ForeColor = ApplePalette.InkSecondary, MaximumSize = new Size(1000,0) };
        internal string ProjectFolder
        {
            get { string value = Folder.Text.Trim(); return value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"' ? value.Substring(1, value.Length - 2) : value; }
        }
        internal readonly CheckBox CheckFiles = BatchFormStyle.Toggle("检查来源文件是否存在（不打开文件）", false);
        internal readonly ResultGrid Companies = new ResultGrid { Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false, RowHeadersVisible = false };
        private readonly RichTextBox log = new RichTextBox { Dock = DockStyle.Fill, ReadOnly = true, BackColor = Color.White, BorderStyle = BorderStyle.None };
        private readonly RoundedButton preview = BatchFormStyle.ActionButton("读取 Lead 并预检", 152), execute = BatchFormStyle.ActionButton("执行", 92), undo = BatchFormStyle.ActionButton("撤销", 92), confirm = BatchFormStyle.ActionButton("确认", 92);
        private readonly Label state = new Label { Dock = DockStyle.Top, AutoSize = true, ForeColor = ApplePalette.InkSecondary, BackColor = Color.White, Margin = Padding.Empty };
        private readonly AppleBanner banner = new AppleBanner("单体汇总链接", "框选已编排模板区域与 Lead 名单，按公司与期间自动铺展跨表外链", "summary", "区域框选", "名单预检", "确认交付");
        private readonly TableLayoutPanel parameters;
        private BatchPresetActions presets;
        internal SummaryAreaView()
        {
            Dock = DockStyle.Fill;
            BackColor = ApplePalette.Canvas;
            BatchFormStyle.StyleLog(log);
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6, Padding = new Padding(14, 10, 14, 10), BackColor = ApplePalette.Canvas };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 60));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 40));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.Controls.Add(banner, 0, 0);
            parameters = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Top, ColumnCount = 1, BackColor = Color.White };
            parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            parameters.Controls.Add(Picker("模板区域（可 Ctrl 多选）", "template"));
            parameters.Controls.Add(Picker("粘贴起点（一个单元格）", "paste"));
            parameters.Controls.Add(Picker("Lead 公司名称（单列，不含表头）", "lead"));
            var folder = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, BackColor = Color.White, Margin = new Padding(0, 0, 0, 6) };
            folder.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); folder.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); folder.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            int pickerLabelW = (int)Math.Round(192 * ApplePalette.DeviceScale(this));
            folder.Controls.Add(new Label { Text = "项目文件夹（可输入）", AutoSize = true, MinimumSize = new Size(pickerLabelW, 0), ForeColor = ApplePalette.Ink, Anchor = AnchorStyles.Left, Tag = "summaryPickerTitle" }, 0, 0); folder.Controls.Add(Folder, 1, 0);
            var browse = BatchFormStyle.Button("在 Excel 中选择…", 150); browse.Name = "summaryPickFolderCell"; folder.Controls.Add(browse, 2, 0); inputs.Add(browse); inputs.Add(Folder);
            browse.Click += delegate { if (Pick != null) Pick("folder", true); };
            Folder.TextChanged += delegate { InvalidatePlan(); }; CheckFiles.CheckedChanged += delegate { InvalidatePlan(); };
            parameters.Controls.Add(folder); parameters.Controls.Add(CheckFiles); inputs.Add(CheckFiles);
            ReferenceSources.Columns.Add(new DataGridViewTextBoxColumn{Name="source",HeaderText="来源文件 / 工作表",ReadOnly=true,Width=280});
            ReferenceSources.Columns.Add(new DataGridViewTextBoxColumn{Name="positions",HeaderText="涉及位置",ReadOnly=true,Width=130});
            ReferenceSources.Columns.Add(new DataGridViewTextBoxColumn{Name="reason",HeaderText="识别说明",ReadOnly=true,AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill});
            var decision=new DataGridViewComboBoxColumn{Name="decision",HeaderText="处理方式",Width=145};decision.Items.AddRange("待确认","参与公司替换","保留原引用");ReferenceSources.Columns.Add(decision);Ui.StyleGrid(ReferenceSources);
            AppleGridEnhancer.Attach(ReferenceSources);
            referenceBody=ReferenceSources;referenceBody.Visible=false;parameters.Controls.Add(referenceBody);
            ReferenceSources.CurrentCellDirtyStateChanged+=delegate {if(ReferenceSources.IsCurrentCellDirty)ReferenceSources.CommitEdit(DataGridViewDataErrorContexts.Commit);};
            ReferenceSources.CellValueChanged+=delegate {InvalidatePlan();};
            var headerBody = new TableLayoutPanel { AutoSize=true,ColumnCount=1,Dock=DockStyle.Top,Visible=false,BackColor=Color.White,Padding=new Padding(0,4,0,0) };
            headerBody.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            var expand=BatchFormStyle.ActionButton("▸ 年度与重复变量",180);expand.Margin=new Padding(0,4,0,4);parameters.Controls.Add(expand);
            expand.Click+=delegate { headerBody.Visible=!headerBody.Visible;expand.Text=(headerBody.Visible?"▾":"▸")+" 年度与重复变量"; if(headerBody.Visible) BatchFormStyle.Accent(expand); else BatchFormStyle.Secondary(expand); };
            inputs.Add(HeadersEnabled);
            inputs.Add(VariableHeaders);VariableHeaders.CheckedChanged+=delegate{InvalidatePlan();};
            headerBody.Controls.Add(Picker("重复变量来源","repeatSource"));
            headerBody.Controls.Add(Picker("变量写入位置","repeatTarget"));
            foreach(var option in new[]{FormulaHeaders,RepeatNames,ReplaceHeaderArrays}){inputs.Add(option);option.CheckedChanged+=delegate{InvalidatePlan();};}

            var legacyCompanyPicker=Picker("公司名称写入位置", "companyHeader");headerBody.Controls.Add(legacyCompanyPicker);legacyCompanyPicker.Visible=false;
            headerBody.Controls.Add(Picker("期间来源区域", "yearSource"));
            headerBody.Controls.Add(Picker("期间写入起点", "yearTarget"));parameters.Controls.Add(headerBody);
            extraBody=new TableLayoutPanel{AutoSize=true,Dock=DockStyle.Top,ColumnCount=1,BackColor=Color.White};headerBody.Controls.Add(extraBody);
            var addVariables=BatchFormStyle.Button("＋ 添加变量",140);var addPeriods=BatchFormStyle.Button("＋ 添加期间",140);var addBar=Ui.ActionBar();addBar.BackColor=Color.White;addBar.Controls.Add(addVariables);addBar.Controls.Add(addPeriods);headerBody.Controls.Add(addBar);inputs.Add(addVariables);inputs.Add(addPeriods);
            addVariables.Click+=delegate{if(ExtraGroups.Count<20)AddGroup("repeat");else Message("最多添加20组，请先删除不需要的组。");};addPeriods.Click+=delegate{if(ExtraGroups.Count<20)AddGroup("year");else Message("最多添加20组，请先删除不需要的组。");};
            HeadersEnabled.CheckedChanged+=delegate { InvalidatePlan(); };

            var card = new AppleSurface { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(12, 10, 12, 8), Margin = Padding.Empty }; card.Controls.Add(parameters);
            var parameterScroll=new Panel { Dock=DockStyle.Fill,AutoScroll=true,BackColor=ApplePalette.Canvas,Margin=new Padding(0,0,0,6) };parameterScroll.Controls.Add(card);root.Controls.Add(parameterScroll,0,1);
            root.RowStyles[1].SizeType=SizeType.Absolute;
            bool fittingParameters=false;Action fitParameters=delegate {
                if(fittingParameters)return;fittingParameters=true;
                try
                {
                    int paramW = Math.Max(160, parameters.ClientSize.Width - 8);
                    foreach (Control toggle in new Control[] { CheckFiles, VariableHeaders, FormulaHeaders, RepeatNames, ReplaceHeaderArrays, HeaderPreview })
                        toggle.MaximumSize = new Size(paramW, 0);
                    float height=Math.Min(card.GetPreferredSize(new Size(Math.Max(1,parameterScroll.ClientSize.Width-20),0)).Height+6,Math.Max(160,(int)(ClientSize.Height*.48)));
                    if(Math.Abs(root.RowStyles[1].Height-height)>1)root.RowStyles[1].Height=height;
                }
                finally{fittingParameters=false;}
            };
            parameters.ClientSizeChanged+=delegate{fitParameters();};
            extraBody.SizeChanged+=delegate{fitParameters();};SizeChanged+=delegate{fitParameters();}; headerBody.VisibleChanged+=delegate{fitParameters();}; referenceBody.VisibleChanged+=delegate{fitParameters();}; HeaderPreview.TextChanged+=delegate{fitParameters();};
            state.Text = "框选模板区域、粘贴起点和 Lead 公司列后，读取名单并预检。";
            var stateCard = new AppleSurface { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(12, 6, 12, 6), Margin = new Padding(0, 0, 0, 6) };
            stateCard.Controls.Add(state);
            stateCard.ClientSizeChanged += delegate { state.MaximumSize = new Size(Math.Max(140, stateCard.ClientSize.Width - stateCard.Padding.Horizontal - 4), 0); };
            root.Controls.Add(stateCard, 0, 2);
            Companies.Columns.Add(new DataGridViewCheckBoxColumn { Name = "selected", HeaderText = "选用", Width = 70 });
            Companies.Columns.Add(new DataGridViewTextBoxColumn { Name = "row", HeaderText = "Lead 行", ReadOnly = true, Width = 95 });
            Companies.Columns.Add(new DataGridViewTextBoxColumn { Name = "code", HeaderText = "公司编码及简称", Visible=false, ReadOnly = true, Width = 230 });
            Companies.Columns.Add(new DataGridViewTextBoxColumn { Name = "company", HeaderText = "公司名称 / 文件名", ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            Ui.StyleGrid(Companies);
            AppleGridEnhancer.Attach(Companies);
            var companiesCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(8), Margin = new Padding(0, 0, 0, 6) };
            companiesCard.Controls.Add(Companies);
            var logCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(10, 8, 10, 8), Margin = new Padding(0, 0, 0, 6), BackColor = Color.White };
            logCard.Controls.Add(log);
            root.Controls.Add(companiesCard, 0, 3); root.Controls.Add(logCard, 0, 4);
            Companies.CurrentCellDirtyStateChanged += delegate { if (Companies.IsCurrentCellDirty) Companies.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            Companies.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e) { if (e.ColumnIndex == 0) InvalidatePlan(); };
            var batchFiles = BatchFormStyle.Button("多文件批量链接", 165); inputs.Add(batchFiles);
            batchFiles.Click += delegate { if (BatchFilesRequested != null) BatchFilesRequested(); };
            var bar = Ui.ActionBar(); bar.BackColor = ApplePalette.Canvas; bar.Controls.AddRange(new Control[] { preview, execute, confirm, undo, batchFiles }); root.Controls.Add(bar, 0, 5);
            BatchFormStyle.Paths(this, Folder);
            BatchFormStyle.PathColumn(ReferenceSources.Columns["source"]);
            BatchFormStyle.LogToggle(root, 4, logCard, bar);
            execute.EnabledChanged += delegate { BatchFormStyle.Highlight(preview, execute, execute.Enabled); };
            BatchFormStyle.Highlight(preview, execute, false);
            BatchFormStyle.Secondary(confirm); preview.Click += delegate { if (PreviewRequested != null) PreviewRequested(); };
            execute.Click += delegate { if (ExecuteRequested != null) ExecuteRequested(); }; undo.Click += delegate { if (UndoRequested != null) UndoRequested(); }; confirm.Click += delegate { if (ConfirmRequested != null) ConfirmRequested(); };
            Controls.Add(root); SetState(false, false, false);
        }
        private Control Picker(string title, string kind)
        {
            int pickerLabelW = (int)Math.Round(192 * ApplePalette.DeviceScale(this));
            var row = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Margin = new Padding(0, 0, 0, 5), BackColor = Color.White };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.Controls.Add(new Label { Text = title, AutoSize = true, MinimumSize = new Size(pickerLabelW, 0), ForeColor = ApplePalette.Ink, Anchor = AnchorStyles.Left, Tag = "summaryPickerTitle" }, 0, 0);
            var text = new TextBox { ReadOnly = true, Dock = DockStyle.Fill, BackColor = ApplePalette.SubtleFill, ForeColor = ApplePalette.Ink, Name = "summaryArea_" + kind }; addresses.Add(kind, text); row.Controls.Add(text, 1, 0);
            var pick = BatchFormStyle.Button("在 Excel 中选择…", 150); row.Controls.Add(pick, 2, 0);
            pick.Click += delegate { if (Pick != null) Pick(kind, true); };
            inputs.Add(pick); return row;
        }
        internal Dictionary<string,string> ReviewSources(IList<SummaryReferenceSource> sources)
        {
            var prior=new Dictionary<string,string[]>(StringComparer.OrdinalIgnoreCase);
            foreach(DataGridViewRow row in ReferenceSources.Rows) prior[Convert.ToString(row.Cells["source"].Value)]=new[]{Convert.ToString(row.Tag),Convert.ToString(row.Cells["decision"].Value)};
            ReferenceSources.Rows.Clear();var result=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            foreach(var source in sources)
            {
                string[] saved;string decision=prior.TryGetValue(source.Key,out saved)&&saved[0]==source.Signature?saved[1]:source.Decision;
                int index=ReferenceSources.Rows.Add(source.Key,source.Locations,source.Reason,decision);ReferenceSources.Rows[index].Tag=source.Signature;result[source.Key]=decision;
            }
            referenceBody.Visible=sources.Count>0;return result;
        }
        internal void Address(string kind, string value) { addresses[kind].Text = value; InvalidatePlan(); }
        internal void AttachPresets(BatchPresetActions actions)
        {
            presets = actions;
            banner.AttachAccessory(actions.Gear);
        }
        internal void InvalidatePlan() { execute.Enabled = false; if (Changed != null) Changed(); }
        internal void Message(string value) { if(LogSink!=null){LogSink(value);return;} log.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + value + Environment.NewLine); log.SelectionStart = log.TextLength; log.ScrollToCaret(); if (LogSink != null) LogSink(value); }
        internal void SetState(bool running, bool pending, bool ready)
        {
            foreach (var c in inputs) c.Enabled = !running && !pending;
            if (presets != null) presets.Gear.Enabled = !running && !pending;
            Companies.Enabled = !running && !pending;
            ReferenceSources.Enabled = !running && !pending;
            preview.Enabled = !running && !pending;
            execute.Enabled = !running && !pending && ready;
            undo.Enabled = confirm.Enabled = !running && pending;
            if (pending && !running)
            {
                BatchFormStyle.Primary(confirm);
                BatchFormStyle.DangerSoft(undo);
                BatchFormStyle.Secondary(preview);
            }
            else
            {
                BatchFormStyle.Secondary(confirm);
                BatchFormStyle.Secondary(undo);
                BatchFormStyle.Highlight(preview, execute, execute.Enabled);
            }
            banner.Steps.ActiveIndex = running || pending ? 2 : (ready ? 1 : 0);
            if (running) banner.Status.SetStatus("正在写入", AppleTone.Active);
            else if (pending) banner.Status.SetStatus("待确认交付", AppleTone.Warning);
            else if (ready) banner.Status.SetStatus("预检通过", AppleTone.Ready);
            else banner.Status.SetStatus("待预检", AppleTone.Neutral);
        }
    }
}
