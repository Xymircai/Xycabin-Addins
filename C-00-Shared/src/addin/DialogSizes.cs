using System.Threading;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using System.Xml;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    internal sealed class DialogDefinition
    {
        internal readonly string Id, Name, Entry;
        internal Size Default;
        internal readonly Size BaseDefault, Minimum;
        internal DialogDefinition(string id, string name, string entry, int w, int h, int mw, int mh)
        { Id=id; Name=name; Entry=entry; BaseDefault=Default=new Size(w,h); Minimum=new Size(mw,mh); }
    }
    // Stable identities are independent of translated captions and add-in versions.
    internal static class DialogCatalog
    {
#if WPS_EXCEL
        private const int CompactFormulaMinimumHeight = 240;
#endif
        internal static readonly DialogDefinition[] All = new DialogDefinition[] {
#if WPS_WORD
            new DialogDefinition("word.tableFormat", "表格格式", "操作 / 表格格式", 1180,720,900,540),
            new DialogDefinition("word.cleanFinalize", "清洁定稿", "链接 / 一键工具 / 清洁定稿", 620,410,550,370),
            new DialogDefinition("word.links", "查看链接", "查看链接", 1180,720,820,560),
#else
            new DialogDefinition("trace.precedents", "追踪引用", "数据 / 追踪引用",1240,680,760,500),
            new DialogDefinition("trace.dependents", "追踪从属", "数据 / 追踪从属",1240,680,760,500),
            new DialogDefinition("trace.errorsources", "错误来源", "数据 / 追踪引用 / 显示错误来源",1100,620,760,460),
            new DialogDefinition("columns.filter", "按列筛选", "数据 / 筛选增强",800,560,540,380),
            new DialogDefinition("formula.iferror", "IFERROR 参数", "操作 / 一键公式",620,420,560,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.round", "ROUND 参数", "操作 / 一键公式",620,420,560,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.add", "数值计算", "操作 / 一键公式",620,420,560,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.abs", "ABS封装", "操作 / 一键公式",620,420,560,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.unwrap", "移除公式封装", "操作 / 一键公式",620,420,560,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.custom", "自定义函数", "操作 / 一键公式",620,420,560,CompactFormulaMinimumHeight),
            new DialogDefinition("conversion.text", "文本提取与过滤", "操作 / 一键转换",700,320,600,320),
            new DialogDefinition("conversion.batchInsertTrimDelete", "批量插入与删截", "操作 / 一键转换",700,540,600,400),
            new DialogDefinition("conversion.worksheetBatch", "工作表批量操作", "操作 / 一键转换",900,820,760,620),
            new DialogDefinition("formula.references", "相对-绝对转换", "操作 / 一键公式",700,320,620,320),
            new DialogDefinition("formula.formulaAsText", "转为公式文本", "操作 / 一键公式",700,320,620,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.restoreTextFormula", "还原文本公式", "操作 / 一键公式",700,320,620,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.resultAsText", "转文本格式", "操作 / 一键公式",700,320,620,CompactFormulaMinimumHeight),
            new DialogDefinition("formula.valuesOnly", "仅保留数值", "操作 / 一键公式",700,320,620,CompactFormulaMinimumHeight),
            new DialogDefinition("links.assistant", "链接助手", "操作 / 链接助手",1340,650,640,480),
            new DialogDefinition("workbooks.saveSheetsAs", "另存簿表", "操作 / 簿表工具",800,560,640,420),
            new DialogDefinition("workbooks.renameSheets", "命名簿表", "操作 / 簿表工具",1040,640,760,480),
            new DialogDefinition("file.organize", "文件批量整理", "操作 / 文件操作 / 批量处理",840,480,550,310),
            new DialogDefinition("file.names", "文件提取名称", "操作 / 文件操作 / 批量处理",1200,760,900,620),
            new DialogDefinition("file.ocrprefixes", "设置OCR前缀", "操作 / 文件操作 / 批量处理 / 文件提取名称",680,440,540,340),
            new DialogDefinition("file.ocrfields", "核对OCR字段", "操作 / 文件操作 / 批量处理 / 文件提取名称",820,500,640,360),
            new DialogDefinition("file.rename", "文件批量命名", "操作 / 文件操作 / 批量处理",840,480,550,310),
            new DialogDefinition("merge.headers", "跨工作簿表头匹配合并", "数据 / 表头匹配合并",1180,780,900,620),
            new DialogDefinition("audit.batch.progress", "批量任务进度", "数据 / 审计工具箱 / 批量生成过程表 / 批量任务进度",840,600,640,460),
            new DialogDefinition("batch.preset.name", "单体预设名称", "数据 / 审计工具箱 / 批量生成过程表 / 预设",460,170,380,170),
            new DialogDefinition("batch.preset.manager", "单体预设管理", "数据 / 审计工具箱 / 批量生成过程表 / 预设",980,600,720,440),
            new DialogDefinition("company.workbooks", "单体模板生成", "数据 / 审计工具箱 / 批量生成过程表 / 单体模板生成",1180,900,950,680),
            new DialogDefinition("notes.links", "Notes 批量链接", "数据 / 审计工具箱 / 批量生成过程表 / Notes 批量链接",1280,860,1050,660),
            new DialogDefinition("company.consolidated", "合并模板生成", "数据 / 审计工具箱 / 批量生成过程表 / 合并模板生成",1180,820,950,680),
            new DialogDefinition("summary.single", "单体汇总批量链接", "数据 / 审计工具箱 / 批量生成过程表 / 单体汇总批量链接",1180,760,900,600),
            new DialogDefinition("migration.data", "批量复制数据", "数据 / 审计工具箱 / 批量复制数据",1180,760,900,560),
            new DialogDefinition("migration.preset.name", "预设名称", "数据 / 审计工具箱 / 批量复制数据 / 预设",460,170,380,170),
            new DialogDefinition("migration.preset.manager", "预设管理", "数据 / 审计工具箱 / 批量复制数据 / 预设",980,600,720,440),
            new DialogDefinition("migration.preset.relocate", "定位缺失的工作簿", "数据 / 审计工具箱 / 批量复制数据 / 预设",860,460,620,360),
            new DialogDefinition("elimination.receivable", "往来抵消", "数据 / 合并抵消 / 往来抵消",1180,700,900,580),
            new DialogDefinition("elimination.revenuecost", "收入成本抵消", "数据 / 合并抵消 / 收入成本抵消",1180,700,900,580),
#endif
            new DialogDefinition("extension.updateCheck", "检查更新", "扩展 / 检查更新",500,640,400,320),
            new DialogDefinition("AddinAccount", "登录与账号管理", "扩展 / 登录账号、Agent-Evo / 当前账号",420,470,400,430),
            new DialogDefinition("file.pdf.current", "当前文档转 PDF", "操作 / 文件操作 / PDF 工具",960,700,800,600),
            new DialogDefinition("file.pdf.convert", "批量文件转 PDF", "操作 / 文件操作 / PDF 工具",960,700,800,600),
            new DialogDefinition("file.pdf.watermark", "PDF 添加水印", "操作 / 文件操作 / PDF 工具",960,880,800,640),
            new DialogDefinition("file.pdf.split", "PDF 拆分", "操作 / 文件操作 / PDF 工具",960,700,800,600),
            new DialogDefinition("file.pdf.merge", "PDF 合并", "操作 / 文件操作 / PDF 工具",960,700,800,600),
            new DialogDefinition("agent.developer", "开发预览", "Agent-Evo / 开发流程",920,680,720,480),
            new DialogDefinition("agent.developerpassword", "开发全文验证", "Agent-Evo / 开发流程 / 开发预览 / 全文",420,230,380,210),
            new DialogDefinition("agent.user", "用户预览", "Agent-Evo / 开发流程",920,680,720,480),
            new DialogDefinition("agent.sort", "自定排序", "Agent-Evo / 自定配置",760,600,600,460),
            new DialogDefinition("agent.name", "自定名称", "Agent-Evo / 自定配置",760,600,600,460),
            new DialogDefinition("agent.format", "自定格式", "Agent-Evo / 自定配置",1380,800,880,560),
            new DialogDefinition("agent.notes", "需求记录", "Agent-Evo / 实验计划",800,600,580,400),
            new DialogDefinition("agent.dialogsizes", "交互弹窗设置", "Agent-Evo / 自定配置",1520,640,720,480),
            new DialogDefinition("message.ok", "提示 / 结果", "各功能通用提示",560,360,440,280),
            new DialogDefinition("message.yesno", "是 / 否确认", "各功能通用确认",560,360,440,280),
            new DialogDefinition("message.okcancel", "确定 / 取消确认", "各功能通用确认",560,360,440,280)
        };
        internal static DialogDefinition Find(string id)
        { foreach(var item in All) if(item.Id==id)return item; return null; }
        internal static bool Valid(string id, Size size)
        { var item=Find(id); return size.Width>0 && size.Height>0 && (item==null || size.Width>=item.Minimum.Width && size.Height>=item.Minimum.Height); }
    }
    internal sealed class PopupDefinition
    {
        internal readonly string Id, Name, Entry;
        internal readonly bool DefaultEnabled;
        internal PopupDefinition(string id, string name, string entry, bool defaultEnabled)
        { Id=id; Name=name; Entry=entry; DefaultEnabled=defaultEnabled; }
    }
    // Stable Ribbon command identities for configurable success/completion popups.
    internal static class PopupCatalog
    {
        internal static readonly PopupDefinition[] All = new PopupDefinition[] {
#if WPS_WORD
            new PopupDefinition("btnUpdateLinks", "更新链接", "链接 / 更新链接", true),
            new PopupDefinition("btnLinkToExcel", "链接Excel", "链接 / 链接Excel", false),
            new PopupDefinition("btnRemoveWhitespace", "去除空白", "链接 / 一键工具 / 去除空白", false),
            new PopupDefinition("btnSelectAllTables", "全选表格", "操作 / 全选表格", false),
            new PopupDefinition("btnTableFormat", "表格格式", "操作 / 表格格式", false),
            new PopupDefinition("btnAddThousands", "添千分位", "操作 / 数字格式 / 添千分位", false),
            new PopupDefinition("btnMultiply100", "乘以100", "操作 / 数字格式 / 乘以100", false),
            new PopupDefinition("btnDivide10000", "除以1万", "操作 / 数字格式 / 除以1万", false),
            new PopupDefinition("btnAddPercent", "添百分号", "操作 / 数字格式 / 添百分号", false),
            new PopupDefinition("btnAddWan", "添加万字", "操作 / 数字格式 / 添加万字", false),
#else
            new PopupDefinition("btnQuickAdvancedFilter", "快捷高筛", "数据 / 筛选增强 / 快捷高筛", false),
            new PopupDefinition("btnGenerateDirectory", "生成目录", "操作 / 簿表工具 / 生成目录", false),
#endif
        };
        internal static PopupDefinition Find(string id)
        { foreach(var item in All) if(item.Id==id)return item; return null; }
    }
    internal static class DialogPopups
    {
        internal static bool ShouldShow(string commandId)
        {
            var def=PopupCatalog.Find(commandId);
            bool fallback=def!=null&&def.DefaultEnabled;
            var overrides=FormatSession.Data.SuccessPopups;
            bool configured;
            return overrides!=null&&overrides.TryGetValue(commandId,out configured)?configured:fallback;
        }
    }
    internal sealed class DialogSizeSnapshot
    {
        internal string Fingerprint="missing", Warning="";
        internal bool Writable=true;
        internal readonly Dictionary<string,Size> Values=new Dictionary<string,Size>(StringComparer.Ordinal);
        internal readonly Dictionary<string,bool> Popups=new Dictionary<string,bool>(StringComparer.Ordinal);
    }
    internal static class DialogSizeStore
    {
        // Offline probes replace the root; production never writes project directories.
        internal static string RootOverride;
        internal static string PathForUser { get {return Path.Combine(RootOverride ?? Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),typeof(Connect).Assembly.GetName().Name,"DialogSizes.xml");} }
        private static string Digest(byte[] bytes)
        { using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-",""); }
        private static string Fingerprint(string path)
        { try{return Digest(File.ReadAllBytes(path));}catch(FileNotFoundException){return "missing";}catch(DirectoryNotFoundException){return "missing";} }
        internal static DialogSizeSnapshot Read()
        {
            var result=new DialogSizeSnapshot();
            try
            {
                string path=PathForUser;byte[] bytes;
                try{bytes=File.ReadAllBytes(path);}catch(FileNotFoundException){return result;}catch(DirectoryNotFoundException){return result;}
                result.Fingerprint=Digest(bytes);
                if(bytes.Length>262144)throw new InvalidDataException("尺寸设置文件过大");
                var xml=new XmlDocument();
                using(var stream=new MemoryStream(bytes))
                using(var reader=XmlReader.Create(stream,new XmlReaderSettings { DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=262144 }))xml.Load(reader);
                if(xml.DocumentElement==null || xml.DocumentElement.Name!="DialogSizes")throw new InvalidDataException("尺寸设置格式不正确");
                if(xml.DocumentElement.GetAttribute("version")!="1") {result.Writable=false;throw new InvalidDataException("尺寸设置版本不受支持，请保留原文件");}
                foreach(XmlElement node in xml.DocumentElement.SelectNodes("Window"))
                {
                    string id=node.GetAttribute("id");int w,h;
                    if(id.Length==0 || id.Length>100 || result.Values.ContainsKey(id) || !int.TryParse(node.GetAttribute("width"),out w) || !int.TryParse(node.GetAttribute("height"),out h) || !DialogCatalog.Valid(id,new Size(w,h)))
                    { result.Warning="部分无效尺寸已采用程序默认。";continue; }
                    result.Values.Add(id,new Size(w,h));
                }
                foreach(XmlElement node in xml.DocumentElement.SelectNodes("Popup"))
                {
                    string id=node.GetAttribute("id"),raw=node.GetAttribute("enabled");
                    if(id.Length==0 || id.Length>100 || result.Popups.ContainsKey(id) || (raw!="true" && raw!="false"))
                    { result.Warning="部分无效弹窗开关已采用程序默认。";continue; }
                    result.Popups.Add(id,raw=="true");
                }
            }
            catch(Exception ex)
            {
                result.Values.Clear(); result.Popups.Clear(); result.Warning="采用程序默认："+ex.Message;
                if(result.Fingerprint=="missing")result.Writable=false;
            }
            return result;
        }
        // ReplaceFile still fails while a reader, indexer or antivirus holds the replaced
        // file; retry only the failures that leave both names intact.
        private static void Commit(string temp,string path)
        {
            for(int attempt=1;;attempt++)
            {
                try
                {
                    if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
                    return;
                }
                catch(IOException ex)
                {
                    bool transient=ex.HResult==unchecked((int)0x80070020)||ex.HResult==unchecked((int)0x80070021)
                        ||ex.HResult==unchecked((int)0x80070497)||ex.HResult==unchecked((int)0x800700B7);
                    if(!transient||attempt>=5||!File.Exists(temp))throw;
                    Thread.Sleep(50<<(attempt-1));
                }
            }
        }
        internal static void Save(DialogSizeSnapshot original, Dictionary<string,Size> values)
        { SaveAll(original, values, original != null ? original.Popups : null); }
        internal static void SaveAll(DialogSizeSnapshot original, Dictionary<string,Size> values, Dictionary<string,bool> popups)
        {
            if(!original.Writable)throw new InvalidOperationException(original.Warning);
            foreach(var pair in values)if(!DialogCatalog.Valid(pair.Key,pair.Value))throw new InvalidDataException("无效尺寸："+pair.Key);
            if(popups!=null)foreach(var pair in popups)if(string.IsNullOrEmpty(pair.Key)||pair.Key.Length>100)throw new InvalidDataException("无效弹窗开关："+pair.Key);
            string path=PathForUser;Directory.CreateDirectory(Path.GetDirectoryName(path));
            using(var guard=new FileStream(path+".lock",FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None))
            {
                if(Fingerprint(path)!=original.Fingerprint)throw new InvalidOperationException("其他窗口已修改设置，请点击重新加载后再保存。");
                string temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
                try
                {
                    using(var writer=XmlWriter.Create(temp,new XmlWriterSettings {Encoding=new UTF8Encoding(false),Indent=true}))
                    {
                        writer.WriteStartElement("DialogSizes");writer.WriteAttributeString("version","1");
                        var keys=new List<string>(values.Keys);keys.Sort(StringComparer.Ordinal);
                        foreach(string key in keys) {writer.WriteStartElement("Window");writer.WriteAttributeString("id",key);writer.WriteAttributeString("width",values[key].Width.ToString(CultureInfo.InvariantCulture));writer.WriteAttributeString("height",values[key].Height.ToString(CultureInfo.InvariantCulture));writer.WriteEndElement();}
                        if(popups!=null)
                        {
                            var popupKeys=new List<string>(popups.Keys);popupKeys.Sort(StringComparer.Ordinal);
                            foreach(string key in popupKeys) {writer.WriteStartElement("Popup");writer.WriteAttributeString("id",key);writer.WriteAttributeString("enabled",popups[key]?"true":"false");writer.WriteEndElement();}
                        }
                        writer.WriteEndElement();
                    }
                    Commit(temp,path);
                }
                finally {if(File.Exists(temp))File.Delete(temp);}
            }
        }
    }
    internal interface IDialogDefaultLayout
    {
        Size MeasureDefaultClient();
    }
    internal static class DialogSizing
    {
        private static readonly ThreadLocal<HashSet<Form>> customState=new ThreadLocal<HashSet<Form>>(()=>new HashSet<Form>());
        private static HashSet<Form> custom {get {return customState.Value;}}
        private static readonly ThreadLocal<Dictionary<Form,Size>> requestedState=new ThreadLocal<Dictionary<Form,Size>>(()=>new Dictionary<Form,Size>());
        private static Dictionary<Form,Size> requested {get {return requestedState.Value;}}
        [ThreadStatic] private static bool resolving;
        private static readonly object initialization=new object();
        private static readonly Dictionary<string,Size> measuredDefaults=new Dictionary<string,Size>();
        internal static void Initialize()
        {
            Ui.DialogSizeApplier=Apply;Ui.DialogFormatApplier=DialogFormatting.Attach;Ui.SaveControlWidth=DialogFormatting.SaveControlWidth;Ui.SaveRowHeight=DialogFormatting.SaveRowHeight;
        }
        private static Size DefaultFor(Form context,DialogDefinition definition)
        {
            // Fixed default sizes are already in the catalog. Their preview
            // constructors would enumerate fonts or populate a second grid.
            if (definition.Id == "conversion.worksheetBatch" || definition.Id == "file.names"
                || definition.Id == "file.ocrfields" || definition.Id == "file.ocrprefixes"
                || definition.Id.StartsWith("file.pdf.", StringComparison.Ordinal)) return definition.BaseDefault;
            if(resolving || !(definition.Id.StartsWith("formula.",StringComparison.Ordinal)||definition.Id.StartsWith("file.",StringComparison.Ordinal)||definition.Id.StartsWith("conversion.",StringComparison.Ordinal))) return definition.BaseDefault;
            string fontName;using(var font=Ui.MakeFont(10f,FontStyle.Regular,null))fontName=font.Name;
            string key=definition.Id+"|"+Scale(context).ToString("R",CultureInfo.InvariantCulture)+"|"+fontName;
            lock(initialization)
            {
                Size value;if(measuredDefaults.TryGetValue(key,out value)){definition.Default=value;return value;}
                resolving=true;
                try
                {
                    using(var form=DialogPreviewFactory.CreateDefaultMeasure(definition.Id,definition.BaseDefault))
                    {
                        form.PerformAutoScale();
                        float scale=Scale(form);
                        form.ClientSize=new Size((int)Math.Round(definition.BaseDefault.Width*scale),(int)Math.Round(definition.BaseDefault.Height*scale));
                        form.PerformLayout();
                        var layout=form as IDialogDefaultLayout;
                        if(layout==null)throw new InvalidOperationException("缺少默认布局测量："+definition.Id);
                        Size measured=layout.MeasureDefaultClient();
                        value=new Size(definition.BaseDefault.Width,Math.Max(definition.Minimum.Height,measured.Height));
                        measuredDefaults.Add(key,value);definition.Default=value;return value;
                    }
                }
                finally {resolving=false;}
            }
        }
        internal static void EnsureAllDefaults(Form context) {Initialize();foreach(var definition in DialogCatalog.All)DefaultFor(context,definition);}
        internal static bool HasOverride(Form form) {return custom.Contains(form);}
        internal static void FitContentHeight(Form form, bool center = false)
        {
            if (HasOverride(form) || form.WindowState != FormWindowState.Normal) return;
            Rectangle area = form.TopLevel ? Screen.FromControl(form).WorkingArea : Rectangle.Empty;
            int limit = form.TopLevel ? Math.Max(1, area.Height - Ui.Px(form, 24)) : int.MaxValue;
            // Keep the outside width. A native scrollbar can change the client
            // height and the measured content after the first adjustment.
            for (int pass = 0; pass < 2; pass++)
            {
                int height = form.Height + form.AutoScrollMinSize.Height - form.ClientSize.Height;
                height = Math.Min(limit, Math.Max(form.MinimumSize.Height, height));
                if (height == form.Height) break;
                form.Height = height;
            }
            if (!form.TopLevel) return;
            if (center) form.Top = area.Top + (area.Height - form.Height) / 2;
            else if (form.Bottom > area.Bottom) form.Top = Math.Max(area.Top, area.Bottom - form.Height);
        }
        internal static float Scale(Form form) {return Ui.ScaleOf(form);}
        internal static Size LogicalClient(Form form)
        {float scale=Scale(form);return new Size((int)Math.Round(form.ClientSize.Width/scale),(int)Math.Round(form.ClientSize.Height/scale));}
        internal static bool WasClamped(Form form)
        {Size desired;if(!requested.TryGetValue(form,out desired))return false;Size actual=LogicalClient(form);return actual.Width+1<desired.Width||actual.Height+1<desired.Height;}
        internal static void Prepare(Form form,string id,string icon,Color accent,FormWindowState initialState=FormWindowState.Normal)
        {
            Initialize();var d=DialogCatalog.Find(id);if(d==null)throw new ArgumentException("未登记的弹窗："+id);
            // Category colour is local to the caption, never the primary action.
            if (id.StartsWith("agent.") || id.StartsWith("formula.")) accent = Ui.Indigo;
            else if (id.StartsWith("file.pdf.")) accent = Ui.Blue;
            else if (id.StartsWith("file.")) accent = Ui.Amber;
            else if (id.StartsWith("migration.") || id.StartsWith("conversion.")) accent = Ui.Lake;
            else if (id.StartsWith("company.") || id.StartsWith("batch.") || id == "notes.links"
                || id == "audit.batch.progress" || id == "summary.single" || id == "extension.updateCheck") accent = Ui.Green;
            else if (id.StartsWith("elimination.")) accent = Color.FromArgb(193, 65, 34);
            else if (id == "merge.headers") accent = Ui.Violet;
            Ui.PrepareForm(form,DefaultFor(form,d),d.Minimum,icon,accent,id);
            Connect.ObserveAccount(form, id);
            if(initialState!=FormWindowState.Normal)form.Load+=delegate {
                if(form.TopLevel&&!Ui.IsInertPreview(form)&&!DialogPreviewFactory.IsPreview(form)&&!DialogPreviewFactory.IsConstructing)form.WindowState=initialState;
            };
        }
        private static bool Apply(Form form,string id)
        {
            var d=DialogCatalog.Find(id);if(d==null)return false;
            bool measure=DialogPreviewFactory.IsDefaultMeasurement;
            Size saved=d.Default;bool overridden=false;
            if(DialogPreviewFactory.IsConstructing&&DialogPreviewFactory.RequestedId==id)
            {saved=DialogPreviewFactory.RequestedSize;overridden=!measure;}
            else {
int[] user;var values=FormatSession.Capture(form).WindowSizes;if(values!=null&&values.TryGetValue(id,out user)&&user.Length==2){saved=new Size(user[0],user[1]);overridden=true;}
            }
            if(measure)saved=d.BaseDefault;
            requested[form]=saved;
            if(overridden)custom.Add(form);
            // Seed in logical units; apply the same physical conversion after autoscaling
            // for defaults and overrides. The host owns process DPI awareness.
            Size frame=new Size(Math.Max(0,form.Width-form.ClientSize.Width),Math.Max(0,form.Height-form.ClientSize.Height));
            Rectangle area=(form.IsHandleCreated?Screen.FromControl(form):Screen.FromRectangle(form.Bounds)).WorkingArea;float scale=Scale(form);
            form.MinimumSize=new Size(d.Minimum.Width+frame.Width,d.Minimum.Height+frame.Height);
            form.ClientSize=measure?saved:new Size(Math.Min(saved.Width,Math.Max(1,(int)((area.Width-24-frame.Width)/scale))),Math.Min(saved.Height,Math.Max(1,(int)((area.Height-24-frame.Height)/scale))));
            if(!measure)
            {
                form.Load+=delegate {ApplyFinal(form,d,saved);};
            }
            form.Disposed+=delegate {custom.Remove(form);requested.Remove(form);};return true;
        }
        private static void ApplyFinal(Form form,DialogDefinition d,Size saved)
        {
            if(form.TopLevel&&form.WindowState!=FormWindowState.Normal)return;
            Rectangle visible=Screen.FromControl(form).WorkingArea;float scale=Scale(form);
            // Embedded/offscreen forms can temporarily retain a ClientSize
            // larger than their constrained native Size. Borders cannot be negative.
            Size frame=new Size(Math.Max(0,form.Width-form.ClientSize.Width),Math.Max(0,form.Height-form.ClientSize.Height));
            if(!form.TopLevel) {
                form.MinimumSize=new Size((int)Math.Round(d.Minimum.Width*scale)+frame.Width,(int)Math.Round(d.Minimum.Height*scale)+frame.Height);
                form.ClientSize=new Size((int)Math.Round(saved.Width*scale),(int)Math.Round(saved.Height*scale));form.Location=Point.Empty;return;
            }
            int margin=(int)Math.Round(24*scale),width=Math.Max(1,visible.Width-margin-frame.Width),height=Math.Max(1,visible.Height-margin-frame.Height);
            form.MinimumSize=new Size(Math.Min((int)Math.Round(d.Minimum.Width*scale)+frame.Width,Math.Max(1,visible.Width-margin)),Math.Min((int)Math.Round(d.Minimum.Height*scale)+frame.Height,Math.Max(1,visible.Height-margin)));
            form.ClientSize=new Size((int)Math.Min(Math.Round((double)saved.Width*scale),width),(int)Math.Min(Math.Round((double)saved.Height*scale),height));
            form.Location=new Point(visible.Left+(visible.Width-form.Width)/2,visible.Top+(visible.Height-form.Height)/2);
        }
    }
}


