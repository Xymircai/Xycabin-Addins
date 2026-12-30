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
        private readonly TableLayoutPanel headerBody = new TableLayoutPanel
        {
            AutoSize = true, ColumnCount = 1, Dock = DockStyle.Top, Visible = false,
            BackColor = Color.White, Padding = new Padding(0, 4, 0, 0)
        };
        private int nextGroup;
        internal void AddGroup(string type,string restored=null)
        {
            string key=restored;if(key==null){do{key=type+"_"+(++nextGroup);}while(extraRows.ContainsKey(key));}if(extraRows.ContainsKey(key))return;
            if(ExtraGroups.Count>=20)throw new InvalidOperationException("最多添加20组，请先删除不需要的配置。");
            EnsureHeaderRows();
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
        private ResultGrid referenceSources;
        internal ResultGrid ReferenceSources
        {
            get
            {
                if (referenceSources == null) CreateReferenceGrid();
                return referenceSources;
            }
        }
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
        private readonly AuditWorkbenchBanner banner = new AuditWorkbenchBanner("单体汇总链接", "框选已编排模板区域与 Lead 名单，按公司与期间自动铺展跨表外链。", "summary", "区域框选", "名单预检", "确认交付");
        private readonly AuditWorkbenchTabs tabs = new AuditWorkbenchTabs("单体汇总链接工作台视图");
        private readonly TableLayoutPanel parameters;
        private readonly RoundedButton expandHeaders;
        private readonly Action<bool> showLog;
        private BatchPresetActions presets;
        internal SummaryAreaView(bool keepFormattingTargets = false)
        {
            Dock = DockStyle.Fill;
            BackColor = ApplePalette.Canvas;
            BatchFormStyle.StyleLog(log);
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(14, 10, 14, 10), BackColor = ApplePalette.Canvas };
            root.SuspendLayout();
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.Controls.Add(banner, 0, 0);
            parameters = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Top, ColumnCount = 1, BackColor = Color.White };
            parameters.SuspendLayout();
            parameters.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var mainPickers = PickerTable();
            mainPickers.SuspendLayout();
            AddPicker(mainPickers, 0, "模板区域（可 Ctrl 多选）", "template");
            AddPicker(mainPickers, 1, "粘贴起点（一个单元格）", "paste");
            AddPicker(mainPickers, 2, "Lead 公司名称（单列，不含表头）", "lead");
            AddPicker(mainPickers, 3, "项目文件夹（可输入）", "folder");
            parameters.Controls.Add(mainPickers);
            mainPickers.ResumeLayout(false);
            Folder.TextChanged += delegate { InvalidatePlan(); };
            CheckFiles.CheckedChanged += delegate { InvalidatePlan(); };
            var options = Ui.ActionBar();
            options.BackColor = Color.White;
            var browse = BatchFormStyle.Button("浏览文件夹…", 124);
            browse.Name = "summaryBrowseFolder";
            browse.Click += delegate
            {
                string path = HostDialogService.Folder(FindForm(), "选择项目文件夹", true);
                if (!string.IsNullOrEmpty(path)) Folder.Text = path;
            };
            inputs.Add(browse);
            options.Controls.Add(browse);
            CheckFiles.Margin = new Padding(12, 7, 0, 0);
            options.Controls.Add(CheckFiles);
            parameters.Controls.Add(options);
            inputs.Add(CheckFiles);
            expandHeaders = BatchFormStyle.ActionButton("▸ 年度与重复变量", 180);
            expandHeaders.Margin = new Padding(0, 4, 0, 4);
            options.Controls.Add(expandHeaders);
            parameters.Controls.Add(headerBody);
            expandHeaders.Click += delegate
            {
                EnsureHeaderRows();
                headerBody.Visible = !headerBody.Visible;
                expandHeaders.Text = (headerBody.Visible ? "▾" : "▸") + " 年度与重复变量";
                if (headerBody.Visible) BatchFormStyle.Accent(expandHeaders);
                else BatchFormStyle.Secondary(expandHeaders);
            };
            inputs.Add(HeadersEnabled);
            inputs.Add(VariableHeaders);
            VariableHeaders.CheckedChanged += delegate { InvalidatePlan(); };
            HeadersEnabled.CheckedChanged += delegate { InvalidatePlan(); };
            foreach (var option in new[] { FormulaHeaders, RepeatNames, ReplaceHeaderArrays })
            {
                inputs.Add(option);
                option.CheckedChanged += delegate { InvalidatePlan(); };
            }
            if (keepFormattingTargets)
            {
                CreateReferenceGrid();
                EnsureHeaderRows();
            }

            var card = new AppleSurface { Dock = DockStyle.Top,
                Padding = new Padding(12, 10, 12, 8), Margin = Padding.Empty };
            card.Controls.Add(parameters);
            var parameterScroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = ApplePalette.Canvas, Margin = Padding.Empty };
            parameterScroll.Controls.Add(card);
            Action fitHeight = delegate
            {
                int content = parameters.Height + card.Padding.Vertical;
                if (card.Height != content) card.Height = content;
            };
            parameterScroll.VisibleChanged += delegate { if (parameterScroll.Visible) fitHeight(); };
            expandHeaders.Click += delegate
            {
                if (headerBody.Visible)
                    parameterScroll.AutoScrollPosition = new Point(0, headerBody.Top + parameters.Top - expandHeaders.Height - 10);
                else parameterScroll.AutoScrollPosition = Point.Empty;
            };
            parameters.SizeChanged += delegate { fitHeight(); };
            SizeChanged += delegate { fitHeight(); };
            parameters.ClientSizeChanged += delegate
            {
                var wrap = new Size(Math.Max(160, parameters.ClientSize.Width - 8), 0);
                if (CheckFiles.MaximumSize != wrap) CheckFiles.MaximumSize = wrap;
            };
            fitHeight();

            var stateCard = new AppleSurface { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(12, 6, 12, 6), Margin = new Padding(0, 0, 0, 6) };
            stateCard.Controls.Add(state);
            stateCard.ClientSizeChanged += delegate { state.MaximumSize = new Size(Math.Max(140, stateCard.ClientSize.Width - stateCard.Padding.Horizontal - 4), 0); };

            Companies.Columns.Add(new DataGridViewCheckBoxColumn { Name = "selected", HeaderText = "选用", Width = 70 });
            Companies.Columns.Add(new DataGridViewTextBoxColumn { Name = "row", HeaderText = "Lead 行", ReadOnly = true, Width = 95 });
            Companies.Columns.Add(new DataGridViewTextBoxColumn { Name = "code", HeaderText = "公司编码及简称", Visible=false, ReadOnly = true, Width = 230 });
            Companies.Columns.Add(new DataGridViewTextBoxColumn { Name = "company", HeaderText = "公司名称 / 文件名", ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            AuditGridHelper.CenterNonMoneyColumns(Companies);
            AuditGridHelper.StyleGrid(Companies, "读取 Lead 后，在这里勾选参与汇总的公司。");

            var companiesCard = new AppleSurface { Dock = DockStyle.Fill, Padding = new Padding(10, 8, 10, 8), Margin = Padding.Empty };
            companiesCard.Controls.Add(Companies);
            BatchFormStyle.ResultHeader(companiesCard, "参与汇总的公司名单");

            var logCard = AuditWorkbenchCards.SectionCard("单体汇总预检与写入日志", log, Ui.Indigo);

            Panel pageHost;
            AuditWorkbenchTabs.CreatePageHost(out pageHost, parameterScroll, companiesCard, logCard);
            tabs.AddTab("区域与参数配置", parameterScroll);
            tabs.AddTab("公司名单核对", companiesCard);
            tabs.AddTab("运行日志", logCard);

            var workspace = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = new Padding(0, 0, 0, 6), BackColor = ApplePalette.Canvas };
            workspace.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            workspace.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            workspace.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            workspace.Controls.Add(tabs, 0, 0);
            workspace.Controls.Add(pageHost, 0, 1);

            root.Controls.Add(workspace, 0, 1);
            root.Controls.Add(stateCard, 0, 2);

            Companies.CurrentCellDirtyStateChanged += delegate { if (Companies.IsCurrentCellDirty) Companies.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            Companies.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e) { if (e.ColumnIndex == 0) InvalidatePlan(); };
            Companies.RowsAdded += delegate { tabs.SetBadge(1, Companies.Rows.Count > 0 ? Companies.Rows.Count : -1); };
            Companies.RowsRemoved += delegate { tabs.SetBadge(1, Companies.Rows.Count > 0 ? Companies.Rows.Count : -1); };

            var batchFiles = BatchFormStyle.Button("多文件批量链接", 165); inputs.Add(batchFiles);
            batchFiles.Click += delegate { if (BatchFilesRequested != null) BatchFilesRequested(); };
            var copyLogBtn = BatchFormStyle.ActionButton("复制日志", 102);
            copyLogBtn.Click += delegate { try { Clipboard.SetDataObject(log.Text, true); } catch { } };
            var bar = Ui.ActionBar();
            bar.Controls.Add(batchFiles);
            bar.Controls.Add(copyLogBtn);
            BatchFormStyle.Paths(this, Folder);
            showLog = delegate(bool open) { if (open) tabs.SelectedIndex = 2; };
            root.Controls.Add(BatchFormStyle.Footer(bar, preview, execute, confirm, undo), 0, 3);
            execute.EnabledChanged += delegate { BatchFormStyle.Highlight(preview, execute, execute.Enabled); };
            preview.Click += delegate { if (PreviewRequested != null) PreviewRequested(); };
            execute.Click += delegate { if (ExecuteRequested != null) ExecuteRequested(); }; undo.Click += delegate { if (UndoRequested != null) UndoRequested(); }; confirm.Click += delegate { if (ConfirmRequested != null) ConfirmRequested(); };
            Controls.Add(root);
            SetState(false, false, false);
            parameters.ResumeLayout(false);
            root.ResumeLayout(true);
        }

        private void CreateReferenceGrid()
        {
            referenceSources = new ResultGrid { AutoSize = false, Height = 145, Dock = DockStyle.Top, AllowUserToAddRows = false,
                AllowUserToDeleteRows = false, RowHeadersVisible = false, Visible = false };
            referenceSources.Columns.Add(new DataGridViewTextBoxColumn{Name="source",HeaderText="来源文件 / 工作表",ReadOnly=true,Width=280});
            referenceSources.Columns.Add(new DataGridViewTextBoxColumn{Name="positions",HeaderText="涉及位置",ReadOnly=true,Width=130});
            referenceSources.Columns.Add(new DataGridViewTextBoxColumn{Name="reason",HeaderText="识别说明",ReadOnly=true,AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill});
            var decision=new DataGridViewComboBoxColumn{Name="decision",HeaderText="处理方式",Width=145};decision.Items.AddRange("待确认","参与公司替换","保留原引用");referenceSources.Columns.Add(decision);Ui.StyleGrid(referenceSources);
            AppleGridEnhancer.Attach(referenceSources);
            parameters.Controls.Add(referenceSources);
            parameters.Controls.SetChildIndex(referenceSources, parameters.Controls.IndexOf(expandHeaders.Parent));
            referenceSources.Enabled = Companies.Enabled;
            BatchFormStyle.PathColumn(referenceSources.Columns["source"]);
            referenceSources.CurrentCellDirtyStateChanged+=delegate {if(referenceSources.IsCurrentCellDirty)referenceSources.CommitEdit(DataGridViewDataErrorContexts.Commit);};
            referenceSources.CellValueChanged+=delegate {InvalidatePlan();};
        }

        private void EnsureHeaderRows()
        {
            if (extraBody != null) return;
            headerBody.SuspendLayout();
            try
            {
                headerBody.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                headerBody.Controls.Add(Picker("重复变量来源","repeatSource"));
                headerBody.Controls.Add(Picker("变量写入位置","repeatTarget"));

                var legacyCompanyPicker=Picker("公司名称写入位置", "companyHeader");headerBody.Controls.Add(legacyCompanyPicker);legacyCompanyPicker.Visible=false;
                headerBody.Controls.Add(Picker("期间来源区域", "yearSource"));
                headerBody.Controls.Add(Picker("期间写入起点", "yearTarget"));
                extraBody=new TableLayoutPanel{AutoSize=true,Dock=DockStyle.Top,ColumnCount=1,BackColor=Color.White};headerBody.Controls.Add(extraBody);
                var addVariables=BatchFormStyle.Button("＋ 添加变量",140);var addPeriods=BatchFormStyle.Button("＋ 添加期间",140);var addBar=Ui.ActionBar();addBar.BackColor=Color.White;addBar.Controls.Add(addVariables);addBar.Controls.Add(addPeriods);headerBody.Controls.Add(addBar);inputs.Add(addVariables);inputs.Add(addPeriods);
                addVariables.Click+=delegate{if(ExtraGroups.Count<20)AddGroup("repeat");else Message("最多添加20组，请先删除不需要的组。");};addPeriods.Click+=delegate{if(ExtraGroups.Count<20)AddGroup("year");else Message("最多添加20组，请先删除不需要的组。");};
                foreach (Control control in inputs) control.Enabled = Companies.Enabled;
            }
            finally { headerBody.ResumeLayout(true); }
        }

        private static TableLayoutPanel PickerTable()
        {
            var table = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3,
                Margin = new Padding(0, 0, 0, 5), BackColor = Color.White };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            return table;
        }

        private Control Picker(string title, string kind)
        {
            var table = PickerTable();
            table.SuspendLayout();
            AddPicker(table, 0, title, kind);
            table.ResumeLayout(false);
            return table;
        }

        private void AddPicker(TableLayoutPanel table, int row, string title, string kind)
        {
            int labelWidth = (int)Math.Round(192 * ApplePalette.DeviceScale(this));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(new Label { Text = title, AutoSize = true, MinimumSize = new Size(labelWidth, 0),
                ForeColor = ApplePalette.Ink, Anchor = AnchorStyles.Left, Tag = "summaryPickerTitle" }, 0, row);
            TextBox input;
            if (kind == "folder")
            {
                input = Folder;
                inputs.Add(Folder);
            }
            else
            {
                input = new TextBox { ReadOnly = true, Dock = DockStyle.Fill, BackColor = ApplePalette.SubtleFill,
                    ForeColor = ApplePalette.Ink, Name = "summaryArea_" + kind };
                addresses.Add(kind, input);
            }
            table.Controls.Add(input, 1, row);
            string action = kind == "template" ? "框选模板区域" : kind == "paste" ? "选择粘贴起点"
                : kind == "lead" ? "框选公司名单" : kind == "folder" ? "从单元格读取" : "在 Excel 中选择…";
            var pick = BatchFormStyle.Button(action, 150);
            if (kind == "folder") pick.Name = "summaryPickFolderCell";
            pick.Click += delegate { if (Pick != null) Pick(kind, true); };
            table.Controls.Add(pick, 2, row);
            pick.AlignWith(input, input);
            inputs.Add(pick);
        }

        internal Dictionary<string,string> ReviewSources(IList<SummaryReferenceSource> sources)
        {
            var prior=new Dictionary<string,string[]>(StringComparer.OrdinalIgnoreCase);
            if (sources.Count == 0 && referenceSources == null) return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var grid = ReferenceSources;
            foreach(DataGridViewRow row in grid.Rows) prior[Convert.ToString(row.Cells["source"].Value)]=new[]{Convert.ToString(row.Tag),Convert.ToString(row.Cells["decision"].Value)};
            grid.Rows.Clear();var result=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            foreach(var source in sources)
            {
                string[] saved;string decision=prior.TryGetValue(source.Key,out saved)&&saved[0]==source.Signature?saved[1]:source.Decision;
                int index=grid.Rows.Add(source.Key,source.Locations,source.Reason,decision);grid.Rows[index].Tag=source.Signature;result[source.Key]=decision;
            }
            grid.Visible = sources.Count > 0;
            return result;
        }
        internal void Address(string kind, string value)
        {
            if (!addresses.ContainsKey(kind)) EnsureHeaderRows();
            addresses[kind].Text = value;
            InvalidatePlan();
        }
        internal void AttachPresets(BatchPresetActions actions)
        {
            presets = actions;
            banner.AttachAccessory(actions.Gear);
        }
        internal void InvalidatePlan() { execute.Enabled = false; if (Changed != null) Changed(); }
        internal void Message(string value)
        {
            if (LogSink != null) { LogSink(value); return; }
            if (value != null && (value.Contains("失败") || value.Contains("阻断") || value.StartsWith("请先")))
                showLog(true);
            log.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + value + Environment.NewLine);
            log.SelectionStart = log.TextLength;
            log.ScrollToCaret();
        }
        internal void SetState(bool running, bool pending, bool ready)
        {
            foreach (var c in inputs) c.Enabled = !running && !pending;
            if (presets != null) presets.Gear.Enabled = !running && !pending;
            Companies.Enabled = !running && !pending;
            if (referenceSources != null) referenceSources.Enabled = !running && !pending;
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
            state.ForeColor = pending ? ApplePalette.DangerInk : ApplePalette.TintInk;
            state.Text = running ? "正在处理，请保持工作簿打开。"
                : pending ? "请在工作簿中核对写入结果，选择确认或撤销。"
                : ready ? "名单已通过预检。核对所选公司后，点击执行写入链接。"
                : "选好模板区域、粘贴起点和 Lead 公司列后，读取名单并预检。";
            banner.Steps.ActiveIndex = running || pending ? 2 : (ready ? 1 : 0);
            if (running) banner.Status.SetStatus("正在写入", AppleTone.Active);
            else if (pending) banner.Status.SetStatus("待确认交付", AppleTone.Warning);
            else if (ready)
            {
                banner.Status.SetStatus("预检通过", AppleTone.Ready);
                if (!DialogPreviewFactory.IsConstructing && Companies.Rows.Count > 0) tabs.SelectedIndex = 1;
            }
            else banner.Status.SetStatus("待预检", AppleTone.Neutral);
        }
    }
}
