using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class OrganizeFilesForm : FileToolForm
    {
        private readonly Func<object> application;
        internal Func<string[]> BrowseWorkbookOverride;
        internal readonly CheckBox Replace=new UiCheckOption { Text="替换同名文件（保留最新修改）",AutoSize=true },Classify=new UiCheckOption { Text="按扩展名分类文件夹",AutoSize=true },Filter=new UiCheckOption { Text="仅保留指定类型（其余暂存到备份）",AutoSize=true };
        internal readonly FlowLayoutPanel Types=new FlowLayoutPanel { AutoScroll=true,WrapContents=false,FlowDirection=FlowDirection.LeftToRight,Height=34,Width=740,BackColor=Color.White,Margin=Padding.Empty };
        internal readonly Label CustomTitle=Ui.Label("自定义文件批量整理选项",10,true);
        private readonly FlowLayoutPanel row1=new FlowLayoutPanel { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=true },row2=new FlowLayoutPanel { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=true };
        internal readonly CheckBox NameFilter=new UiCheckOption { Name="organizeNameFilter",Text="按工作表单元格名称筛选文件",AutoSize=true,Margin=new Padding(3,6,14,4) };
        internal readonly RadioButton KeepMatched=new UiRadioOption { Name="organizeKeepMatched",Text="仅保留匹配文件",AutoSize=true,Checked=true,Margin=new Padding(3,6,12,4) };
        internal readonly RadioButton DeleteMatched=new UiRadioOption { Name="organizeDeleteMatched",Text="仅删除匹配文件",AutoSize=true,Margin=new Padding(3,6,6,4) };
        internal readonly ComboBox NameWorkbook=new ComboBox { Name="organizeNameWorkbook",DropDownStyle=ComboBoxStyle.DropDown,Anchor=AnchorStyles.Left|AnchorStyles.Right,Margin=new Padding(6,5,8,5) };
        internal readonly ComboBox NameSheet=new ComboBox { Name="organizeNameSheet",DropDownStyle=ComboBoxStyle.DropDownList,Anchor=AnchorStyles.Left|AnchorStyles.Right,Margin=new Padding(6,5,8,5) };
        internal readonly TextBox NameRange=new TextBox { Name="organizeNameRange",Anchor=AnchorStyles.Left|AnchorStyles.Right,Margin=new Padding(6,5,8,5) };
        internal readonly Button ReadTypes=Ui.Button("读取文件类型",130),Preview=Ui.Button("执行整理",112);
        internal readonly Button BrowseWorkbook=Ui.Button("浏览工作簿…",120),UseCurrentSelection=Ui.Button("使用当前选区",120),PickNameRange=Ui.Button("在表中框选…",120),ReadCellNamesButton=Ui.Button("读取单元格",112);
        internal readonly Label NameSummary=Ui.Label("选择工作簿与工作表后，框选或输入单元格区域（如 A1:B2）读取名称。",9,false);
        internal readonly UiCard NameFilterCard=new UiCard { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Padding=new Padding(12,8,12,8),Margin=new Padding(0,2,0,0) };
        private readonly FlowLayoutPanel nameHeaderRow=new FlowLayoutPanel { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=true,Margin=new Padding(0,6,0,2) };
        private readonly FlowLayoutPanel nameCardStack=new FlowLayoutPanel { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=false,FlowDirection=FlowDirection.TopDown,Margin=Padding.Empty };
        private readonly TableLayoutPanel nameGrid=new TableLayoutPanel { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=3,RowCount=0,Margin=Padding.Empty };
        private readonly FlowLayoutPanel nameFooter=new FlowLayoutPanel { AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=true,Margin=new Padding(0,4,0,0) };
        private string loadedWorkbook;
        private OrganizeCellReadResult lastRead;
        private bool fillingNameUi;

        internal OrganizeFilesForm() : this(null) { }

        internal OrganizeFilesForm(Func<object> hostApplication):base("文件批量整理","file.organize")
        {
            application=hostApplication;
            CustomTitle.AutoSize=true;CustomTitle.Dock=DockStyle.None;CustomTitle.ForeColor=Ui.Blue;
            BrowseWorkbook.Name="organizeBrowseWorkbook";UseCurrentSelection.Name="organizeUseCurrent";PickNameRange.Name="organizePickRange";ReadCellNamesButton.Name="organizeReadCells";
            row1.Controls.AddRange(new Control[]{Replace,Classify});row2.Controls.AddRange(new Control[]{Filter,ReadTypes});
            nameHeaderRow.Controls.AddRange(new Control[]{NameFilter,KeepMatched,DeleteMatched});
            nameGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            nameGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            nameGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddNameField("选择工作簿",NameWorkbook,BrowseWorkbook);
            AddNameField("选择工作表",NameSheet,UseCurrentSelection);
            AddNameField("单元格区域",NameRange,PickNameRange);
            NameSummary.AutoSize=true;NameSummary.AutoEllipsis=false;NameSummary.ForeColor=Ui.InkDim;NameSummary.Margin=new Padding(8,9,0,4);
            ReadCellNamesButton.Margin=new Padding(0,2,4,2);
            nameFooter.Controls.AddRange(new Control[]{ReadCellNamesButton,NameSummary});
            nameCardStack.Controls.AddRange(new Control[]{nameGrid,nameFooter});
            NameFilterCard.Controls.Add(nameCardStack);
            Options.Controls.AddRange(new Control[]{CustomTitle,row1,row2,Types,nameHeaderRow,NameFilterCard});
            SetTypes(new[]{"xlsx","xls","docx","doc","pdf","txt",""});Types.Enabled=false;
            UpdateNameFilterEnabled();
            Filter.CheckedChanged+=delegate {Types.Enabled=Filter.Checked;};
            NameFilter.CheckedChanged+=delegate
            {
                UpdateNameFilterEnabled();
                if(NameFilter.Checked&&!DialogPreviewFactory.IsPreview(this)&&NameWorkbook.Items.Count==0&&WorkbookInput.Length==0)
                    RefreshOpenWorkbooks(true);
            };
            NameWorkbook.DropDown+=delegate {if(!DialogPreviewFactory.IsPreview(this))RefreshOpenWorkbooks(false);};
            NameWorkbook.TextChanged+=delegate {if(!fillingNameUi){loadedWorkbook=null;NameSheet.Items.Clear();ClearLoadedCells();}};
            NameWorkbook.SelectionChangeCommitted+=delegate
            {
                if(fillingNameUi||NameWorkbook.SelectedItem==null)return;
                fillingNameUi=true;
                try {NameWorkbook.Text=Convert.ToString(NameWorkbook.SelectedItem);}
                finally {fillingNameUi=false;}
                loadedWorkbook=null;NameSheet.Items.Clear();ClearLoadedCells();
                AttemptNameOp(LoadWorkbookSheets);
            };
            NameWorkbook.Leave+=delegate {if(!fillingNameUi&&WorkbookInput.Length>0&&!string.Equals(loadedWorkbook,WorkbookInput,StringComparison.OrdinalIgnoreCase))AttemptNameOp(LoadWorkbookSheets);};
            NameWorkbook.KeyDown+=delegate(object s,KeyEventArgs e){if(e.KeyCode==Keys.Enter){e.Handled=e.SuppressKeyPress=true;AttemptNameOp(LoadWorkbookSheets);}};
            NameSheet.SelectedIndexChanged+=delegate {if(!fillingNameUi){ClearLoadedCells();if(CanReadCells)AttemptNameOp(delegate {ReadWorkbookCells();});}};
            NameRange.TextChanged+=delegate {if(!fillingNameUi)ClearLoadedCells();};
            NameRange.Leave+=delegate {if(!fillingNameUi&&CanReadCells&&lastRead==null)AttemptNameOp(delegate {ReadWorkbookCells();});};
            NameRange.KeyDown+=delegate(object s,KeyEventArgs e){if(e.KeyCode==Keys.Enter){e.Handled=e.SuppressKeyPress=true;if(CanReadCells)AttemptNameOp(delegate {ReadWorkbookCells();});}};
            BrowseWorkbook.Click+=delegate {if(Ready())AttemptNameOp(BrowseForWorkbook);};
            UseCurrentSelection.Click+=delegate {if(Ready())AttemptNameOp(UseHostSelection);};
            PickNameRange.Click+=delegate {if(Ready())AttemptNameOp(PickRangeInWorkbook);};
            ReadCellNamesButton.Click+=delegate {if(Ready())AttemptNameOp(delegate {ReadWorkbookCells();});};
            Shown+=delegate {if(!DialogPreviewFactory.IsPreview(this)&&HostApp()!=null)RefreshOpenWorkbooks(false);};
            Types.SizeChanged+=delegate {SizeOptionRows(Options.Width);};
            ReadTypes.Click+=delegate {if(!Ready())return;string root;try {root=FilePaths.Folder(FolderPath.Text);}catch(Exception ex){Status.Text=ex.Message;return;}
                Run(delegate {var notes=new List<string>();return FilePaths.Scan(root,true,notes).Select(f=>FilePaths.Extension(f.Path)).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(t=>t).ToArray();},delegate(string[] found){SetTypes(found);Types.Enabled=Filter.Checked;Status.Text=found.Length==0?"未发现可选文件类型。":"文件类型已读取，可勾选多种类型。";});};
            Actions.Controls.Add(Preview);Actions.Controls.SetChildIndex(Preview,0);
            Preview.Click+=delegate {if(!Ready())return;var options=new OrganizeOptions { Replace=Replace.Checked,Classify=Classify.Checked,Filter=Filter.Checked };
                foreach(CheckBox c in Types.Controls)if(c.Checked)options.Types.Add((string)c.Tag);
                if(NameFilter.Checked)
                {
                    try {ReadWorkbookCells();}
                    catch(Exception ex){Status.Text=ex.Message;NameSummary.Text=ex.Message;NameSummary.ForeColor=Ui.Danger;SizeOptionRows(Options.Width);return;}
                    if(lastRead==null||lastRead.NameSet.Count==0)
                    {
                        string emptyMsg="所选单元格区域没有有效文件名称，请检查工作表与区域。";
                        Status.Text=emptyMsg;NameSummary.Text=emptyMsg;NameSummary.ForeColor=Ui.Danger;SizeOptionRows(Options.Width);return;
                    }
                    options.NameFilterMode=DeleteMatched.Checked?OrganizeNameFilterMode.DeleteOnly:OrganizeNameFilterMode.KeepOnly;
                    options.CellNames=new HashSet<string>(lastRead.NameSet,StringComparer.OrdinalIgnoreCase);
                    options.CellSourceSummary=lastRead.SourceLabel+"（共 "+lastRead.NameSet.Count+" 个名称）";
                    options.SourceWorkbookPath=lastRead.WorkbookPath;
                }
                string root=FolderPath.Text;
                Run(()=>FileOrganizer.Plan(root,options),delegate(OrganizePlan plan){SetLog(plan.Preview);Status.Text="请核对整理清单。";
                    if(CancelRequested||UiDialog.Show(this,plan.Confirmation,"确认文件批量整理",MessageBoxButtons.OKCancel,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.OK){Status.Text="已取消确认，未处理文件。";return;}
                    Run(()=>FileOrganizer.Execute(plan,null,()=>CancelRequested,Steps("整理文件", plan.Recycle.Count + plan.Groups.Count),null),Result);});};
        }

        private void AddNameField(string caption,Control field,Button action)
        {
            int row=nameGrid.RowCount++;
            nameGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var label=Ui.Label(caption,9,false);label.AutoSize=true;label.Anchor=AnchorStyles.Left;label.Margin=new Padding(0,8,6,8);
            action.Margin=new Padding(0,2,0,2);
            nameGrid.Controls.Add(label,0,row);nameGrid.Controls.Add(field,1,row);nameGrid.Controls.Add(action,2,row);
        }

        private object HostApp(){return application==null?null:application();}
        internal string WorkbookInput{get{return (NameWorkbook.Text??"").Trim().Trim('"');}}
        private bool CanReadCells{get{return WorkbookInput.Length>0&&NameSheet.SelectedIndex>=0&&(NameRange.Text??"").Trim().Length>0;}}

        private void UpdateNameFilterEnabled()
        {
            bool on=NameFilter.Checked;
            KeepMatched.Enabled=DeleteMatched.Enabled=NameFilterCard.Enabled=on;
        }

        private void ClearLoadedCells()
        {
            lastRead=null;
            NameSummary.ForeColor=Ui.InkDim;
            NameSummary.Text="选择工作簿与工作表后，框选或输入单元格区域（如 A1:B2）读取名称。";
            SizeOptionRows(Options.Width);
        }

        private void AttemptNameOp(Action work)
        {
            try {work();}
            catch(Exception ex)
            {
                NameSummary.Text=ex.Message;NameSummary.ForeColor=Ui.Danger;Status.Text=ex.Message;
                SizeOptionRows(Options.Width);
            }
        }

        internal void RefreshOpenWorkbooks(bool selectFirstIfEmpty)
        {
            object app=HostApp();
            if(app==null)return;
            List<string> books=LinkPathWorkbook.OpenWorkbooks(app);
            string current=NameWorkbook.Text;
            fillingNameUi=true;
            try
            {
                NameWorkbook.Items.Clear();
                NameWorkbook.Items.AddRange(books.Cast<object>().ToArray());
                NameWorkbook.Text=current;
                if(selectFirstIfEmpty&&WorkbookInput.Length==0&&NameWorkbook.Items.Count>0)
                    NameWorkbook.SelectedIndex=0;
            }
            finally {fillingNameUi=false;}
            if(selectFirstIfEmpty&&WorkbookInput.Length>0&&loadedWorkbook==null)
                AttemptNameOp(LoadWorkbookSheets);
        }

        internal void LoadWorkbookSheets()
        {
            if(WorkbookInput.Length==0)throw new InvalidOperationException("请先输入、下拉选择或浏览选择工作簿。");
            List<string> sheets;
            string resolvedPath;
            using(var host=new LinkPathWorkbook(HostApp(),WorkbookInput))
            {
                resolvedPath=host.FullPath;
                sheets=host.SheetNames();
            }
            if(sheets.Count==0)throw new InvalidOperationException("所选工作簿没有可见工作表。");
            string previousSheet=NameSheet.Text;
            fillingNameUi=true;
            try
            {
                NameSheet.Items.Clear();
                NameSheet.Items.AddRange(sheets.Cast<object>().ToArray());
                int matchIndex=-1;
                for(int i=0;i<sheets.Count;i++)
                    if(string.Equals(sheets[i],previousSheet,StringComparison.OrdinalIgnoreCase)){matchIndex=i;break;}
                NameSheet.SelectedIndex=matchIndex>=0?matchIndex:0;
            }
            finally {fillingNameUi=false;}
            loadedWorkbook=WorkbookInput;
            ClearLoadedCells();
            Status.Text="已加载工作簿「"+Path.GetFileName(resolvedPath)+"」，共 "+sheets.Count+" 张可见工作表。";
            if(CanReadCells)AttemptNameOp(delegate {ReadWorkbookCells();});
        }

        internal void BrowseForWorkbook()
        {
            string[] files=BrowseWorkbookOverride!=null
                ? BrowseWorkbookOverride()
                : HostDialogService.OpenFiles(this,"工作簿 (*.xlsx;*.xlsm;*.xls;*.et)|*.xlsx;*.xlsm;*.xls;*.et","选择包含文件名称的工作簿",false,"");
            if(files==null||files.Length!=1)return;
            fillingNameUi=true;
            try {NameWorkbook.Text=files[0];}
            finally {fillingNameUi=false;}
            loadedWorkbook=null;NameSheet.Items.Clear();ClearLoadedCells();
            LoadWorkbookSheets();
        }

        internal void UseHostSelection()
        {
            LinkPathSelection source=LinkPathWorkbook.CurrentSelection(HostApp());
            fillingNameUi=true;
            try {NameWorkbook.Text=source.Workbook;}
            finally {fillingNameUi=false;}
            loadedWorkbook=null;NameSheet.Items.Clear();ClearLoadedCells();
            LoadWorkbookSheets();
            int sheetIndex=-1;
            for(int i=0;i<NameSheet.Items.Count;i++)
                if(string.Equals(Convert.ToString(NameSheet.Items[i]),source.Sheet,StringComparison.OrdinalIgnoreCase)){sheetIndex=i;break;}
            if(sheetIndex<0)throw new InvalidOperationException("当前选区不在可见工作表中："+source.Sheet);
            fillingNameUi=true;
            try {NameSheet.SelectedIndex=sheetIndex;NameRange.Text=source.Address;}
            finally {fillingNameUi=false;}
            ReadWorkbookCells();
        }

        internal void PickRangeInWorkbook()
        {
            if(!string.Equals(loadedWorkbook,WorkbookInput,StringComparison.OrdinalIgnoreCase))LoadWorkbookSheets();
            if(NameSheet.SelectedIndex<0)throw new InvalidOperationException("请先选择工作表。");
            bool wasVisible=Visible;
            string chosen;
            if(wasVisible)Hide();
            try
            {
                using(var host=new LinkPathWorkbook(HostApp(),WorkbookInput))
                    chosen=host.PickRange(NameSheet.Text,NameRange.Text,"选择文件名称单元格区域");
            }
            finally {if(wasVisible&&!IsDisposed){Show();Activate();}}
            if(chosen!=null)
            {
                fillingNameUi=true;
                try {NameRange.Text=chosen;}
                finally {fillingNameUi=false;}
                ReadWorkbookCells();
            }
        }

        internal OrganizeCellReadResult ReadWorkbookCells()
        {
            if(WorkbookInput.Length==0)throw new InvalidOperationException("请先输入、下拉选择或浏览选择工作簿。");
            if(!string.Equals(loadedWorkbook,WorkbookInput,StringComparison.OrdinalIgnoreCase))LoadWorkbookSheets();
            if(NameSheet.SelectedIndex<0)throw new InvalidOperationException("请先选择工作表。");
            if(string.IsNullOrWhiteSpace(NameRange.Text))throw new InvalidOperationException("请框选或输入单元格区域，例如 A1:B2。");
            OrganizeCellReadResult result=FileOrganizer.ReadCellNames(HostApp(),WorkbookInput,NameSheet.Text,NameRange.Text);
            lastRead=result;
            NameSummary.Text=result.SummaryText;
            NameSummary.ForeColor=result.NameSet.Count>0?Ui.Ink:Ui.Danger;
            Status.Text=result.SummaryText;
            SizeOptionRows(Options.Width);
            return result;
        }

        internal void SetPreviewTypes(){SetTypes(new[]{"xlsx","docx","pdf"});}
        private void SetTypes(IEnumerable<string> types)
        {
            Options.SuspendLayout(); Types.SuspendLayout();
            try
            {
                foreach(Control c in Types.Controls.Cast<Control>().ToArray()) c.Dispose();
                Types.Controls.Clear();
                foreach(string type in types)
                    Types.Controls.Add(new UiCheckOption { Text=type.Length==0?"无扩展名":type,Tag=type,AutoSize=true,Margin=new Padding(6,4,12,4) });
                Types.Visible=Types.Controls.Count>0;
                SizeOptionRows(Options.Width);
            }
            finally { Types.ResumeLayout(true); Options.ResumeLayout(true); }
        }
        private bool sizingOptions;
        protected override void SizeOptionRows(int width)
        {
            if(Types==null||row1==null||sizingOptions)return;
            sizingOptions=true;
            Layout.SuspendLayout(); Options.SuspendLayout();
            try { ArrangeOptions(width); }
            finally { Options.ResumeLayout(true); Layout.ResumeLayout(true); sizingOptions=false; }
        }
        private void ArrangeOptions(int width)
        {
            int w=Math.Max(100,width-Ui.Px(this,8));row1.MaximumSize=row2.MaximumSize=new Size(w,0);row1.Width=row2.Width=w;Types.Width=w;
            int line=Types.Controls.Count==0?Ui.Px(this,24):Types.Controls.Cast<Control>().Max(c=>c.GetPreferredSize(Size.Empty).Height+c.Margin.Vertical);
            int total=Types.Controls.Cast<Control>().Sum(c=>c.GetPreferredSize(Size.Empty).Width+c.Margin.Horizontal);
            int h=line+(total>Types.ClientSize.Width?SystemInformation.HorizontalScrollBarHeight:0);if(Types.Height!=h)Types.Height=h;
            if(nameHeaderRow!=null&&NameFilterCard!=null)
            {
                nameHeaderRow.MaximumSize=new Size(w,0);nameHeaderRow.Width=w;
                NameFilterCard.MinimumSize=new Size(w,0);NameFilterCard.MaximumSize=new Size(w,0);NameFilterCard.Width=w;
                int innerW=Math.Max(100,w-NameFilterCard.Padding.Horizontal-Ui.Px(this,4));
                nameCardStack.MaximumSize=new Size(innerW,0);nameCardStack.Width=innerW;
                nameGrid.MinimumSize=new Size(innerW,0);nameGrid.MaximumSize=new Size(innerW,0);nameGrid.Width=innerW;
                nameFooter.MaximumSize=new Size(innerW,0);nameFooter.Width=innerW;
                NameSummary.MaximumSize=new Size(Math.Max(100,innerW-ReadCellNamesButton.Width-Ui.Px(this,20)),0);
            }
        }
    }
}
