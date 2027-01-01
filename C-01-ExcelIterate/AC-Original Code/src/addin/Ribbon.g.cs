// =====================================================================
// 本文件由 AA-Program 配置器自动生成，请勿手改。
//
//   改标题 / 提示文案 / 图标 / 跳转网址 -> 编辑 AA-Program 配置器顶部的
//    「按钮配置区」，然后重跑：python AA-Program 下的配置器
//
//   负责向 Connect.cs 提供四样东西：
//     RibbonXml        功能区 XML（选项卡 / 分组 / 按钮 / 提示文案）
//     GetImage(id)     自定义图标 -> IPictureDisp；没有就用内置矢量图标
//     GetUrl(id)       action="url" 按钮的目标地址
//     GetResultText(cb) 结果弹窗的自定义文案模板（配置区 RESULT_TEMPLATES）
//
//   注意：XML 里每个按钮的 getImage / url 按钮的 onAction 都是【专属回调名】
//   （GetImage_<按钮id> / OnOpenUrl_<按钮id>），函数名即按钮身份 ——
//   网络盘文档的回调代理读不出 control.Id，靠名字才能认对按钮。
//   新增按钮时记得在 Connect.cs 加对应的一行包装方法（本脚本会校验）。
//
// 生成时间：2027-01-02 01:53:36
// =====================================================================
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace Excel_Iterate
{
    internal static class RibbonConfig
    {
        // 内置图标代号（Connect.cs 分发到功能区专用绘图与共享 OLE 尺寸转换）
        public const string BuiltinUpdate = "update";
        public const string BuiltinPaste = "paste";
        public const string BuiltinMail = "mail";
        public const string BuiltinView = "view";
        public const string BuiltinTable = "table";
        public const string BuiltinFormula = "formula";
        public const string BuiltinFilter = "filter";
        public const string BuiltinLink = "link";
        public const string BuiltinDirectory = "directory";
        public const string BuiltinAgent = "agent";
        public const string BuiltinWeb = "web";
        public const string BuiltinDocument = "document";
        public const string BuiltinSettings = "settings";
        public static string ArithmeticDefault(string key)
        {
            if (key == "add") return "100";
            if (key == "subtract") return "100";
            if (key == "multiply") return "100";
            if (key == "divide") return "10000";
            throw new ArgumentException("Unknown arithmetic default", "key");
        }

        public static string RibbonXml { get { return Xml; } }

        private const string Xml = @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"" onLoad=""OnAgentRibbonLoad"">
  <ribbon>
    <tabs>
      <tab id=""tabEtTrace"" label=""Excel-Iterate"">
        <group id=""grpTrace"" label=""数据"">
          <menu id=""menuFilterEnhanced"" label=""筛选增强"" size=""large"" getImage=""GetImage_menuFilterEnhanced"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnFilterColumns"" label=""按列筛选"" getImage=""GetImage_btnFilterColumns"" getEnabled=""GetBusinessEnabled"" onAction=""OnFilterColumns"" />
            <button id=""btnQuickAdvancedFilter"" label=""快捷高筛"" getImage=""GetImage_btnQuickAdvancedFilter"" getEnabled=""GetBusinessEnabled"" onAction=""OnQuickAdvancedFilter"" />
          </menu>
          <button id=""btnTracePrecedents"" label=""追踪引用"" size=""large"" getImage=""GetImage_btnTracePrecedents"" getEnabled=""GetBusinessEnabled"" onAction=""OnTracePrecedents"" />
          <button id=""btnTraceDependents"" label=""追踪从属"" size=""large"" getImage=""GetImage_btnTraceDependents"" getEnabled=""GetBusinessEnabled"" onAction=""OnTraceDependents"" />
          <menu id=""menuAuditToolbox"" label=""审计工具箱"" size=""large"" getImage=""GetImage_menuAuditToolbox"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnMergeHeaders"" label=""表头匹配合并"" getImage=""GetImage_btnMergeHeaders"" getEnabled=""GetBusinessEnabled"" onAction=""OnMergeHeaders"" />
            <menu id=""menuElimination"" label=""合并抵消"" getImage=""GetImage_menuElimination"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <button id=""btnEliminationReceivable"" label=""往来抵消"" getImage=""GetImage_btnEliminationReceivable"" getEnabled=""GetBusinessEnabled"" onAction=""OnEliminationReceivable"" />
              <button id=""btnEliminationRevenueCost"" label=""收入成本抵消"" getImage=""GetImage_btnEliminationRevenueCost"" getEnabled=""GetBusinessEnabled"" onAction=""OnEliminationRevenueCost"" />
            </menu>
            <button id=""btnDataMigration"" label=""批量复制数据"" getImage=""GetImage_btnDataMigration"" getEnabled=""GetBusinessEnabled"" onAction=""OnDataMigration"" />
            <menu id=""menuBatchProcessSheets"" label=""批量生成过程表"" getImage=""GetImage_menuBatchProcessSheets"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <menu id=""menuReportSubfunctions"" label=""报表生成子功能"" getImage=""GetImage_menuReportSubfunctions"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
                <button id=""btnCompanyWorkbooks"" label=""单体模板生成"" getImage=""GetImage_btnCompanyWorkbooks"" getEnabled=""GetBusinessEnabled"" onAction=""OnCompanyWorkbooks"" />
                <button id=""btnConsolidatedWorkbooks"" label=""报表模板生成"" getImage=""GetImage_btnConsolidatedWorkbooks"" getEnabled=""GetBusinessEnabled"" onAction=""OnConsolidatedWorkbooks"" />
                <button id=""btnSingleSummary"" label=""单体汇总链接"" getImage=""GetImage_btnSingleSummary"" getEnabled=""GetBusinessEnabled"" onAction=""OnSingleSummary"" />
                <button id=""btnNotesLinks"" label=""Notes 批量链接"" getImage=""GetImage_btnNotesLinks"" getEnabled=""GetBusinessEnabled"" onAction=""OnNotesLinks"" />
              </menu>
              <button id=""btnReportWorkflow"" label=""报表生成并链接"" getImage=""GetImage_btnReportWorkflow"" getEnabled=""GetBusinessEnabled"" onAction=""OnReportWorkflow"" />
            </menu>
          </menu>
        </group>
        <group id=""grpAction"" label=""操作"">
          <menu id=""menuOneClickConversion"" label=""一键转换"" size=""large"" getImage=""GetImage_menuOneClickConversion"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnTextExtractFilter"" label=""文本提取与过滤"" getImage=""GetImage_btnTextExtractFilter"" getEnabled=""GetBusinessEnabled"" onAction=""OnTextExtractFilter"" />
            <button id=""btnBatchInsertTrimDelete"" label=""批量插入与删截"" getImage=""GetImage_btnBatchInsertTrimDelete"" getEnabled=""GetBusinessEnabled"" onAction=""OnBatchInsertTrimDelete"" />
            <button id=""btnWorksheetBatch"" label=""工作表批量操作"" getImage=""GetImage_btnWorksheetBatch"" getEnabled=""GetBusinessEnabled"" onAction=""OnWorksheetBatch"" />
          </menu>
          <menu id=""menuOneClickFormula"" label=""一键公式"" size=""large"" getImage=""GetImage_menuOneClickFormula"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <menu id=""menuWrapFormula"" label=""进行公式封装"" getImage=""GetImage_menuWrapFormula"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <button id=""menuIFErrorWrap"" label=""IFERROR封装"" getImage=""GetImage_menuIFErrorWrap"" getEnabled=""GetBusinessEnabled"" onAction=""OnIFErrorWrap"" />
              <button id=""menuRoundWrap"" label=""ROUND封装"" getImage=""GetImage_menuRoundWrap"" getEnabled=""GetBusinessEnabled"" onAction=""OnRoundWrap"" />
              <button id=""btnWrapAbs"" label=""ABS封装"" getImage=""GetImage_btnWrapAbs"" getEnabled=""GetBusinessEnabled"" onAction=""OnWrapAbs"" />
              <button id=""btnCustomFunction"" label=""自定义函数"" getImage=""GetImage_btnCustomFunction"" getEnabled=""GetBusinessEnabled"" onAction=""OnCustomFunction"" />
            </menu>
            <button id=""btnUnwrapFormula"" label=""移除公式封装"" getImage=""GetImage_btnUnwrapFormula"" getEnabled=""GetBusinessEnabled"" onAction=""OnUnwrapFormula"" />
            <button id=""menuArithmetic"" label=""数值计算"" getImage=""GetImage_menuArithmetic"" getEnabled=""GetBusinessEnabled"" onAction=""OnArithmetic"" />
            <button id=""btnReferenceStyleConversion"" label=""相对-绝对转换"" getImage=""GetImage_btnReferenceStyleConversion"" getEnabled=""GetBusinessEnabled"" onAction=""OnReferenceStyleConversion"" />
            <menu id=""menuFormulaValueConversion"" label=""公式-数值转换"" getImage=""GetImage_menuFormulaValueConversion"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <menu id=""menuFormulaFormat"" label=""转公式格式"" getImage=""GetImage_menuFormulaFormat"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
                <button id=""btnFormulaAsText"" label=""转为公式文本"" getImage=""GetImage_btnFormulaAsText"" getEnabled=""GetBusinessEnabled"" onAction=""OnFormulaAsText"" />
                <button id=""btnRestoreTextFormula"" label=""还原文本公式"" getImage=""GetImage_btnRestoreTextFormula"" getEnabled=""GetBusinessEnabled"" onAction=""OnRestoreTextFormula"" />
              </menu>
              <button id=""btnResultAsText"" label=""转文本格式"" getImage=""GetImage_btnResultAsText"" getEnabled=""GetBusinessEnabled"" onAction=""OnResultAsText"" />
              <button id=""btnValuesOnly"" label=""仅保留数值"" getImage=""GetImage_btnValuesOnly"" getEnabled=""GetBusinessEnabled"" onAction=""OnValuesOnly"" />
            </menu>
          </menu>
          <menu id=""menuFileOperations"" label=""文件操作"" size=""large"" getImage=""GetImage_menuFileOperations"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <menu id=""menuBatchProcessing"" label=""批量处理"" getImage=""GetImage_menuBatchProcessing"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <button id=""btnOrganizeFiles"" label=""文件批量整理"" getImage=""GetImage_btnOrganizeFiles"" getEnabled=""GetBusinessEnabled"" onAction=""OnOrganizeFiles"" />
              <button id=""btnRenameFiles"" label=""文件批量命名"" getImage=""GetImage_btnRenameFiles"" getEnabled=""GetBusinessEnabled"" onAction=""OnRenameFiles"" />
              <button id=""btnFileNames"" label=""文件提取名称"" getImage=""GetImage_btnFileNames"" getEnabled=""GetBusinessEnabled"" onAction=""OnFileNames"" />
            </menu>
            <menu id=""menuFileConversion"" label=""PDF 工具"" getImage=""GetImage_menuFileConversion"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <button id=""btnCurrentPdf"" label=""转为 PDF"" getImage=""GetImage_btnCurrentPdf"" getEnabled=""GetBusinessEnabled"" onAction=""OnCurrentPdf"" />
              <button id=""btnWatermarkPdf"" label=""编辑 PDF"" getImage=""GetImage_btnWatermarkPdf"" getEnabled=""GetBusinessEnabled"" onAction=""OnWatermarkPdf"" />
            </menu>
          </menu>
          <button id=""btnLinkAssistant"" label=""链接助手"" size=""large"" getImage=""GetImage_btnLinkAssistant"" getEnabled=""GetBusinessEnabled"" onAction=""OnLinkAssistant"" />
          <menu id=""menuWorkbookTools"" label=""簿表工具"" size=""large"" getImage=""GetImage_menuWorkbookTools"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnGenerateDirectory"" label=""生成目录"" getImage=""GetImage_btnGenerateDirectory"" getEnabled=""GetBusinessEnabled"" onAction=""OnGenerateDirectory"" />
            <button id=""btnSaveSheetsAs"" label=""另存簿表"" getImage=""GetImage_btnSaveSheetsAs"" getEnabled=""GetBusinessEnabled"" onAction=""OnSaveSheetsAs"" />
            <button id=""btnRenameSheets"" label=""命名簿表"" getImage=""GetImage_btnRenameSheets"" getEnabled=""GetBusinessEnabled"" onAction=""OnRenameSheets"" />
          </menu>
        </group>
        <group id=""grpExtension"" label=""扩展"">
          <toggleButton id=""btnAgentExtension"" label=""Agent扩展"" size=""large"" getImage=""GetImage_btnAgentExtension"" getEnabled=""GetBusinessEnabled"" onAction=""OnToggleAgentExtension"" getPressed=""GetAgentExtensionPressed"" />
          <button id=""btnUpdateCheck"" label=""检查更新"" size=""large"" getImage=""GetImage_btnUpdateCheck"" onAction=""OnCheckForUpdates"" />
          <button id=""btnAboutAuthor"" label=""关于作者"" size=""large"" getImage=""GetImage_btnAboutAuthor"" onAction=""OnOpenUrl_btnAboutAuthor"" />
          <button id=""btnAccountLogin"" label=""登录账号"" size=""large"" getImage=""GetImage_btnAccountLogin"" getVisible=""GetAccountLoginVisible"" onAction=""OnAccountLogin"" />
        </group>
      </tab>
      <tab id=""tabAgentEvo"" label=""Agent-Evo"" getVisible=""GetAgentTabVisible"">
        <group id=""grpAgentResources"" label=""详情"">
          <menu id=""menuAgentApi"" label=""调用API"" size=""large"" getImage=""GetImage_menuAgentApi"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <menu id=""menuAgentCloud"" label=""智能云-API"" getImage=""GetImage_menuAgentCloud"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <button id=""btnAgentBaidu"" label=""百度智能云"" getImage=""GetImage_btnAgentBaidu"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentBaidu"" />
              <button id=""btnAgentAliyun"" label=""阿里智能云"" getImage=""GetImage_btnAgentAliyun"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentAliyun"" />
            </menu>
            <menu id=""menuAgentSites"" label=""Agent-API"" getImage=""GetImage_menuAgentSites"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
              <menu id=""menuAgentChina"" label=""国内Agent"" getImage=""GetImage_menuAgentChina"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
                <button id=""btnAgentWorkBuddy"" label=""WorkBuddy"" getImage=""GetImage_btnAgentWorkBuddy"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentWorkBuddy"" />
                <button id=""btnAgentTrae"" label=""TRAE"" getImage=""GetImage_btnAgentTrae"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentTrae"" />
                <button id=""btnAgentQoder"" label=""Qoder"" getImage=""GetImage_btnAgentQoder"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentQoder"" />
                <button id=""btnAgentDeepSeek"" label=""DeepSeek"" getImage=""GetImage_btnAgentDeepSeek"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentDeepSeek"" />
                <button id=""btnAgentDoubao"" label=""豆包"" getImage=""GetImage_btnAgentDoubao"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentDoubao"" />
                <button id=""btnAgentKimi"" label=""Kimi"" getImage=""GetImage_btnAgentKimi"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentKimi"" />
              </menu>
              <menu id=""menuAgentOverseas"" label=""国外Agent"" getImage=""GetImage_menuAgentOverseas"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
                <button id=""btnAgentChatGPT"" label=""ChatGPT"" getImage=""GetImage_btnAgentChatGPT"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentChatGPT"" />
                <button id=""btnAgentClaude"" label=""Claude"" getImage=""GetImage_btnAgentClaude"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentClaude"" />
                <button id=""btnAgentGemini"" label=""Gemini"" getImage=""GetImage_btnAgentGemini"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenUrl_btnAgentGemini"" />
              </menu>
            </menu>
          </menu>
          <menu id=""menuAgentWorkflow"" label=""开发流程"" size=""large"" getImage=""GetImage_menuAgentWorkflow"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnAgentReadme"" label=""开发预览"" getImage=""GetImage_btnAgentReadme"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenAgentReadme"" />
            <button id=""btnAgentUserGuide"" label=""用户预览"" getImage=""GetImage_btnAgentUserGuide"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenAgentUserGuide"" />
            <button id=""btnAgentHome"" label=""XyCabin"" getImage=""GetImage_btnAgentHome"" getEnabled=""GetBusinessEnabled"" onAction=""OnAgentHome"" />
          </menu>
        </group>
        <group id=""grpAgentOperations"" label=""操作"">
          <menu id=""menuAgentCustomization"" label=""自定配置"" size=""large"" getImage=""GetImage_menuAgentCustomization"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnAgentSort"" label=""自定排序"" getImage=""GetImage_btnAgentSort"" getEnabled=""GetBusinessEnabled"" onAction=""OnAgentSort"" />
            <button id=""btnAgentNames"" label=""自定名称"" getImage=""GetImage_btnAgentNames"" getEnabled=""GetBusinessEnabled"" onAction=""OnAgentNames"" />
            <button id=""btnAgentFormats"" label=""自定格式"" getImage=""GetImage_btnAgentFormats"" getEnabled=""GetBusinessEnabled"" onAction=""OnAgentFormats"" />
            <button id=""btnAgentDialogSizes"" label=""交互弹窗"" getImage=""GetImage_btnAgentDialogSizes"" getEnabled=""GetBusinessEnabled"" onAction=""OnOpenAgentDialogSizes"" />
          </menu>
          <menu id=""menuAgentExperiments"" label=""实验计划"" size=""large"" getImage=""GetImage_menuAgentExperiments"" getEnabled=""GetBusinessEnabled"" itemSize=""normal"">
            <button id=""btnAgentOcrPlaceholder"" label=""OCR识别"" getImage=""GetImage_btnAgentOcrPlaceholder"" enabled=""false"" onAction=""OnAgentOcrPlaceholder"" />
            <button id=""btnAgentRequirements"" label=""需求记录"" getImage=""GetImage_btnAgentRequirements"" getEnabled=""GetBusinessEnabled"" onAction=""OnAgentRequirements"" />
          </menu>
          <button id=""btnFeedback"" label=""问题反馈"" size=""large"" getImage=""GetImage_btnFeedback"" getEnabled=""GetBusinessEnabled"" screentip=""开发者邮箱：2783935558@qq.com；若有建议，欢迎来信"" onAction=""OnOpenUrl_btnFeedback"" />
          <button id=""btnCurrentAccount"" label=""当前账号"" size=""large"" getImage=""GetImage_btnCurrentAccount"" getEnabled=""GetBusinessEnabled"" getVisible=""GetCurrentAccountVisible"" getScreentip=""GetCurrentAccountTip"" onAction=""OnCurrentAccount"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        // 透明区域合成底色（HBITMAP 不支持透明通道，只能先垫一层底）
        private static readonly Color PlateColor = ColorTranslator.FromHtml("#F5F6F7");

        private static readonly Dictionary<string, int> Sizes = MakeSizes();
        private static readonly Dictionary<string, string> Icons = MakeIcons();
        private static readonly Dictionary<string, string> BuiltinIcons = MakeBuiltinIcons();
        private static readonly Dictionary<string, string> Urls = MakeUrls();
        private static readonly Dictionary<string, string> ResultTexts = MakeResultTexts();
        private static readonly Dictionary<string, IPictureDisp> Cache =
            new Dictionary<string, IPictureDisp>();

        /// <summary>自定义图标；该按钮没配图则返回 null（调用方会改用内置图标）。</summary>
        public static IPictureDisp GetImage(string id)
        {
            try
            {
                if (string.IsNullOrEmpty(id)) return null;
                string b64;
                if (!Icons.TryGetValue(id, out b64)) return null;
                lock (Cache)
                {
                    IPictureDisp hit;
                    if (Cache.TryGetValue(id, out hit) && hit != null) return hit;
                }
                int px = GetImageSize(id);
                IPictureDisp pic = ToPicture(Convert.FromBase64String(b64), px);
                lock (Cache) Cache[id] = pic;
                return pic;
            }
            catch (Exception ex)
            {
                // 静默返回 null 的时代 WPS 只"白给你看"，什么线索都没有；
                // 现在记一笔日志，并把缓存清掉让下次回调重建
                try { Connect.Log("GetImage(" + (id ?? "") + ") 异常：" + ex.Message); }
                catch { }
                lock (Cache) Cache.Remove(id);
                return null;
            }
        }

        // Shared by custom and built-in image callbacks; public callbacks stay unchanged.
        internal static int GetImageSize(string id)
        {
            int size;
            return id != null && Sizes.TryGetValue(id, out size) ? size : 32;
        }

        /// <summary>该按钮回落用的内置图标代号；没有则返回 null。</summary>
        public static string BuiltinIconKind(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            string kind;
            return BuiltinIcons.TryGetValue(id, out kind) ? kind : null;
        }

        /// <summary>action="url" 按钮的目标地址；没有则返回 null。</summary>
        public static string GetUrl(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            string url;
            return Urls.TryGetValue(id, out url) ? url : null;
        }

        /// <summary>
        /// 结果弹窗的自定义文案模板（键=回调名，如 "OnUpdateLinks"）。
        /// 没有配置则返回 null，调用方（Connect.cs 的 FormatResult / FormatLinkResult）
        /// 会改用内置默认文案。
        /// </summary>
        public static string GetResultText(string callback)
        {
            if (string.IsNullOrEmpty(callback)) return null;
            string tpl;
            return ResultTexts.TryGetValue(callback, out tpl) ? tpl : null;
        }

        // ------------------------------ 数据表 ------------------------------

        private static Dictionary<string, string> MakeIcons()
        {
            var d = new Dictionary<string, string>();
            // 未配置任何自定义图标（全部按钮使用内置矢量图标）
            return d;
        }

        private static Dictionary<string, int> MakeSizes()
        {
            var d = new Dictionary<string, int>();
            d["menuFilterEnhanced"] = 32;
            d["btnFilterColumns"] = 16;
            d["btnQuickAdvancedFilter"] = 16;
            d["btnTracePrecedents"] = 32;
            d["btnTraceDependents"] = 32;
            d["menuAuditToolbox"] = 32;
            d["btnMergeHeaders"] = 16;
            d["menuElimination"] = 16;
            d["btnEliminationReceivable"] = 16;
            d["btnEliminationRevenueCost"] = 16;
            d["btnDataMigration"] = 16;
            d["menuBatchProcessSheets"] = 16;
            d["menuReportSubfunctions"] = 16;
            d["btnCompanyWorkbooks"] = 16;
            d["btnConsolidatedWorkbooks"] = 16;
            d["btnSingleSummary"] = 16;
            d["btnNotesLinks"] = 16;
            d["btnReportWorkflow"] = 16;
            d["menuOneClickConversion"] = 32;
            d["btnTextExtractFilter"] = 16;
            d["btnBatchInsertTrimDelete"] = 16;
            d["btnWorksheetBatch"] = 16;
            d["menuOneClickFormula"] = 32;
            d["menuWrapFormula"] = 16;
            d["menuIFErrorWrap"] = 16;
            d["menuRoundWrap"] = 16;
            d["btnWrapAbs"] = 16;
            d["btnCustomFunction"] = 16;
            d["btnUnwrapFormula"] = 16;
            d["menuArithmetic"] = 16;
            d["btnReferenceStyleConversion"] = 16;
            d["menuFormulaValueConversion"] = 16;
            d["menuFormulaFormat"] = 16;
            d["btnFormulaAsText"] = 16;
            d["btnRestoreTextFormula"] = 16;
            d["btnResultAsText"] = 16;
            d["btnValuesOnly"] = 16;
            d["menuFileOperations"] = 32;
            d["menuBatchProcessing"] = 16;
            d["btnOrganizeFiles"] = 16;
            d["btnRenameFiles"] = 16;
            d["btnFileNames"] = 16;
            d["menuFileConversion"] = 16;
            d["btnCurrentPdf"] = 16;
            d["btnWatermarkPdf"] = 16;
            d["btnLinkAssistant"] = 32;
            d["menuWorkbookTools"] = 32;
            d["btnGenerateDirectory"] = 16;
            d["btnSaveSheetsAs"] = 16;
            d["btnRenameSheets"] = 16;
            d["btnAgentExtension"] = 32;
            d["btnUpdateCheck"] = 32;
            d["btnAboutAuthor"] = 32;
            d["btnAccountLogin"] = 32;
            d["menuAgentApi"] = 32;
            d["menuAgentCloud"] = 16;
            d["btnAgentBaidu"] = 16;
            d["btnAgentAliyun"] = 16;
            d["menuAgentSites"] = 16;
            d["menuAgentChina"] = 16;
            d["btnAgentWorkBuddy"] = 16;
            d["btnAgentTrae"] = 16;
            d["btnAgentQoder"] = 16;
            d["btnAgentDeepSeek"] = 16;
            d["btnAgentDoubao"] = 16;
            d["btnAgentKimi"] = 16;
            d["menuAgentOverseas"] = 16;
            d["btnAgentChatGPT"] = 16;
            d["btnAgentClaude"] = 16;
            d["btnAgentGemini"] = 16;
            d["menuAgentWorkflow"] = 32;
            d["btnAgentReadme"] = 16;
            d["btnAgentUserGuide"] = 16;
            d["btnAgentHome"] = 16;
            d["menuAgentCustomization"] = 32;
            d["btnAgentSort"] = 16;
            d["btnAgentNames"] = 16;
            d["btnAgentFormats"] = 16;
            d["btnAgentDialogSizes"] = 16;
            d["menuAgentExperiments"] = 32;
            d["btnAgentOcrPlaceholder"] = 16;
            d["btnAgentRequirements"] = 16;
            d["btnFeedback"] = 32;
            d["btnCurrentAccount"] = 32;
            return d;
        }

        private static Dictionary<string, string> MakeBuiltinIcons()
        {
            var d = new Dictionary<string, string>();
            d["menuFilterEnhanced"] = BuiltinFilter;
            d["btnFilterColumns"] = BuiltinFilter;
            d["btnQuickAdvancedFilter"] = BuiltinFilter;
            d["btnTracePrecedents"] = BuiltinView;
            d["btnTraceDependents"] = BuiltinView;
            d["menuAuditToolbox"] = BuiltinTable;
            d["btnMergeHeaders"] = BuiltinTable;
            d["menuElimination"] = BuiltinTable;
            d["btnEliminationReceivable"] = BuiltinTable;
            d["btnEliminationRevenueCost"] = BuiltinTable;
            d["btnDataMigration"] = BuiltinTable;
            d["menuBatchProcessSheets"] = BuiltinTable;
            d["menuReportSubfunctions"] = BuiltinTable;
            d["btnCompanyWorkbooks"] = BuiltinTable;
            d["btnConsolidatedWorkbooks"] = BuiltinTable;
            d["btnSingleSummary"] = BuiltinTable;
            d["btnNotesLinks"] = BuiltinTable;
            d["btnReportWorkflow"] = BuiltinTable;
            d["menuOneClickConversion"] = BuiltinUpdate;
            d["btnTextExtractFilter"] = BuiltinFilter;
            d["btnBatchInsertTrimDelete"] = BuiltinUpdate;
            d["btnWorksheetBatch"] = BuiltinTable;
            d["menuOneClickFormula"] = BuiltinFormula;
            d["menuWrapFormula"] = BuiltinFormula;
            d["menuIFErrorWrap"] = BuiltinFormula;
            d["menuRoundWrap"] = BuiltinFormula;
            d["btnWrapAbs"] = BuiltinFormula;
            d["btnCustomFunction"] = BuiltinFormula;
            d["btnUnwrapFormula"] = BuiltinFormula;
            d["menuArithmetic"] = BuiltinFormula;
            d["btnReferenceStyleConversion"] = BuiltinFormula;
            d["menuFormulaValueConversion"] = BuiltinFormula;
            d["menuFormulaFormat"] = BuiltinFormula;
            d["btnFormulaAsText"] = BuiltinFormula;
            d["btnRestoreTextFormula"] = BuiltinFormula;
            d["btnResultAsText"] = BuiltinDocument;
            d["btnValuesOnly"] = BuiltinTable;
            d["menuFileOperations"] = BuiltinDocument;
            d["menuBatchProcessing"] = BuiltinDocument;
            d["btnOrganizeFiles"] = BuiltinDocument;
            d["btnRenameFiles"] = BuiltinDocument;
            d["btnFileNames"] = BuiltinDocument;
            d["menuFileConversion"] = BuiltinDocument;
            d["btnCurrentPdf"] = BuiltinDocument;
            d["btnWatermarkPdf"] = BuiltinDocument;
            d["btnLinkAssistant"] = BuiltinLink;
            d["menuWorkbookTools"] = BuiltinTable;
            d["btnGenerateDirectory"] = BuiltinDirectory;
            d["btnSaveSheetsAs"] = BuiltinTable;
            d["btnRenameSheets"] = BuiltinTable;
            d["btnAgentExtension"] = BuiltinAgent;
            d["btnUpdateCheck"] = BuiltinUpdate;
            d["btnAboutAuthor"] = BuiltinWeb;
            d["btnAccountLogin"] = BuiltinAgent;
            d["menuAgentApi"] = BuiltinWeb;
            d["menuAgentCloud"] = BuiltinWeb;
            d["btnAgentBaidu"] = BuiltinWeb;
            d["btnAgentAliyun"] = BuiltinWeb;
            d["menuAgentSites"] = BuiltinAgent;
            d["menuAgentChina"] = BuiltinAgent;
            d["btnAgentWorkBuddy"] = BuiltinWeb;
            d["btnAgentTrae"] = BuiltinWeb;
            d["btnAgentQoder"] = BuiltinWeb;
            d["btnAgentDeepSeek"] = BuiltinWeb;
            d["btnAgentDoubao"] = BuiltinWeb;
            d["btnAgentKimi"] = BuiltinWeb;
            d["menuAgentOverseas"] = BuiltinAgent;
            d["btnAgentChatGPT"] = BuiltinWeb;
            d["btnAgentClaude"] = BuiltinWeb;
            d["btnAgentGemini"] = BuiltinWeb;
            d["menuAgentWorkflow"] = BuiltinDocument;
            d["btnAgentReadme"] = BuiltinDocument;
            d["btnAgentUserGuide"] = BuiltinDocument;
            d["btnAgentHome"] = BuiltinAgent;
            d["menuAgentCustomization"] = BuiltinSettings;
            d["btnAgentSort"] = BuiltinSettings;
            d["btnAgentNames"] = BuiltinSettings;
            d["btnAgentFormats"] = BuiltinSettings;
            d["btnAgentDialogSizes"] = BuiltinSettings;
            d["menuAgentExperiments"] = BuiltinSettings;
            d["btnAgentOcrPlaceholder"] = BuiltinDocument;
            d["btnAgentRequirements"] = BuiltinDocument;
            d["btnFeedback"] = BuiltinMail;
            d["btnCurrentAccount"] = BuiltinAgent;
            return d;
        }

        private static Dictionary<string, string> MakeUrls()
        {
            var d = new Dictionary<string, string>();
            d["btnAboutAuthor"] = @"https://www.gyrsmsj.com";
            d["btnAgentBaidu"] = @"https://console.bce.baidu.com";
            d["btnAgentAliyun"] = @"https://home.console.aliyun.com/";
            d["btnAgentWorkBuddy"] = @"https://copilot.tencent.com/work/";
            d["btnAgentTrae"] = @"https://www.trae.cn/";
            d["btnAgentQoder"] = @"https://qoder.com/";
            d["btnAgentDeepSeek"] = @"https://chat.deepseek.com/";
            d["btnAgentDoubao"] = @"https://www.doubao.com/";
            d["btnAgentKimi"] = @"https://www.kimi.com/";
            d["btnAgentChatGPT"] = @"https://chatgpt.com/";
            d["btnAgentClaude"] = @"https://claude.ai/";
            d["btnAgentGemini"] = @"https://gemini.google.com/";
            d["btnFeedback"] = @"https://wx.mail.qq.com";
            return d;
        }

        private static Dictionary<string, string> MakeResultTexts()
        {
            var d = new Dictionary<string, string>();
            // 未自定义结果弹窗文案（用 Connect.cs 里的内置默认文案）
            return d;
        }

        // ------------------------- base64 -> IPictureDisp -------------------------

        private static IPictureDisp ToPicture(byte[] raw, int px)
        {
            using (MemoryStream ms = new MemoryStream(raw))
            using (Bitmap src = new Bitmap(ms))
            {
                // Preserve configured plate color and custom-image priority. OLE cannot
                // reliably show alpha in WPS, so compose an opaque 24bpp physical bitmap.
                return RibbonImages.Create(px, delegate(int width, int height)
                {
                    Bitmap bitmap = new Bitmap(width, height, PixelFormat.Format24bppRgb);
                    try
                    {
                        using (Graphics g = Graphics.FromImage(bitmap))
                        {
                            g.Clear(PlateColor);
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            g.DrawImage(src, 0, 0, width, height);
                        }
                        return bitmap;
                    }
                    catch { bitmap.Dispose(); throw; }
                }, Connect.Log);
            }
        }
    }
}
