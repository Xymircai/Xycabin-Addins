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
// 生成时间：2026-12-30 13:57:16
// =====================================================================
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace WordUpdater
{
    internal static class RibbonConfig
    {
        public const int TableTemplateLimit = 128;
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
      <tab id=""tabWordUpdater"" label=""WordUpdater"">
        <group id=""grpLink"" label=""链接"">
          <menu id=""menuOneClickTools"" label=""一键工具"" size=""large"" getImage=""GetImage_menuOneClickTools"" itemSize=""normal"">
            <button id=""btnCleanFinalize"" label=""清洁定稿"" getImage=""GetImage_btnCleanFinalize"" onAction=""OnCleanFinalize"" />
            <button id=""btnRemoveWhitespace"" label=""去除空白"" getImage=""GetImage_btnRemoveWhitespace"" onAction=""OnRemoveWhitespace"" />
          </menu>
          <button id=""btnUpdateLinks"" label=""更新链接"" size=""large"" getImage=""GetImage_btnUpdateLinks"" onAction=""OnUpdateLinks"" />
          <button id=""btnLinkToExcel"" label=""链接Excel"" size=""large"" getImage=""GetImage_btnLinkToExcel"" onAction=""OnLinkToExcel"" />
          <button id=""btnViewLinks"" label=""查看链接"" size=""large"" getImage=""GetImage_btnViewLinks"" onAction=""OnViewLinks"" />
        </group>
        <group id=""grpAction"" label=""操作"">
          <button id=""btnSelectAllTables"" label=""全选表格"" size=""large"" getImage=""GetImage_btnSelectAllTables"" onAction=""OnSelectAllTables"" />
          <splitButton id=""splitTableTemplate"" size=""large"">
            <button id=""btnTableFormat"" label=""表格格式"" getImage=""GetImage_btnTableFormat"" onAction=""OnTableFormat"" />
            <menu id=""choicesTableTemplate"" itemSize=""normal"">
              <button id=""TableTemplate0"" getVisible=""ShowTableTemplate0"" getLabel=""LabelTableTemplate0"" onAction=""ChooseTableTemplate0"" />
              <button id=""TableTemplate1"" getVisible=""ShowTableTemplate1"" getLabel=""LabelTableTemplate1"" onAction=""ChooseTableTemplate1"" />
              <button id=""TableTemplate2"" getVisible=""ShowTableTemplate2"" getLabel=""LabelTableTemplate2"" onAction=""ChooseTableTemplate2"" />
              <button id=""TableTemplate3"" getVisible=""ShowTableTemplate3"" getLabel=""LabelTableTemplate3"" onAction=""ChooseTableTemplate3"" />
              <button id=""TableTemplate4"" getVisible=""ShowTableTemplate4"" getLabel=""LabelTableTemplate4"" onAction=""ChooseTableTemplate4"" />
              <button id=""TableTemplate5"" getVisible=""ShowTableTemplate5"" getLabel=""LabelTableTemplate5"" onAction=""ChooseTableTemplate5"" />
              <button id=""TableTemplate6"" getVisible=""ShowTableTemplate6"" getLabel=""LabelTableTemplate6"" onAction=""ChooseTableTemplate6"" />
              <button id=""TableTemplate7"" getVisible=""ShowTableTemplate7"" getLabel=""LabelTableTemplate7"" onAction=""ChooseTableTemplate7"" />
              <button id=""TableTemplate8"" getVisible=""ShowTableTemplate8"" getLabel=""LabelTableTemplate8"" onAction=""ChooseTableTemplate8"" />
              <button id=""TableTemplate9"" getVisible=""ShowTableTemplate9"" getLabel=""LabelTableTemplate9"" onAction=""ChooseTableTemplate9"" />
              <button id=""TableTemplate10"" getVisible=""ShowTableTemplate10"" getLabel=""LabelTableTemplate10"" onAction=""ChooseTableTemplate10"" />
              <button id=""TableTemplate11"" getVisible=""ShowTableTemplate11"" getLabel=""LabelTableTemplate11"" onAction=""ChooseTableTemplate11"" />
              <button id=""TableTemplate12"" getVisible=""ShowTableTemplate12"" getLabel=""LabelTableTemplate12"" onAction=""ChooseTableTemplate12"" />
              <button id=""TableTemplate13"" getVisible=""ShowTableTemplate13"" getLabel=""LabelTableTemplate13"" onAction=""ChooseTableTemplate13"" />
              <button id=""TableTemplate14"" getVisible=""ShowTableTemplate14"" getLabel=""LabelTableTemplate14"" onAction=""ChooseTableTemplate14"" />
              <button id=""TableTemplate15"" getVisible=""ShowTableTemplate15"" getLabel=""LabelTableTemplate15"" onAction=""ChooseTableTemplate15"" />
              <button id=""TableTemplate16"" getVisible=""ShowTableTemplate16"" getLabel=""LabelTableTemplate16"" onAction=""ChooseTableTemplate16"" />
              <button id=""TableTemplate17"" getVisible=""ShowTableTemplate17"" getLabel=""LabelTableTemplate17"" onAction=""ChooseTableTemplate17"" />
              <button id=""TableTemplate18"" getVisible=""ShowTableTemplate18"" getLabel=""LabelTableTemplate18"" onAction=""ChooseTableTemplate18"" />
              <button id=""TableTemplate19"" getVisible=""ShowTableTemplate19"" getLabel=""LabelTableTemplate19"" onAction=""ChooseTableTemplate19"" />
              <button id=""TableTemplate20"" getVisible=""ShowTableTemplate20"" getLabel=""LabelTableTemplate20"" onAction=""ChooseTableTemplate20"" />
              <button id=""TableTemplate21"" getVisible=""ShowTableTemplate21"" getLabel=""LabelTableTemplate21"" onAction=""ChooseTableTemplate21"" />
              <button id=""TableTemplate22"" getVisible=""ShowTableTemplate22"" getLabel=""LabelTableTemplate22"" onAction=""ChooseTableTemplate22"" />
              <button id=""TableTemplate23"" getVisible=""ShowTableTemplate23"" getLabel=""LabelTableTemplate23"" onAction=""ChooseTableTemplate23"" />
              <button id=""TableTemplate24"" getVisible=""ShowTableTemplate24"" getLabel=""LabelTableTemplate24"" onAction=""ChooseTableTemplate24"" />
              <button id=""TableTemplate25"" getVisible=""ShowTableTemplate25"" getLabel=""LabelTableTemplate25"" onAction=""ChooseTableTemplate25"" />
              <button id=""TableTemplate26"" getVisible=""ShowTableTemplate26"" getLabel=""LabelTableTemplate26"" onAction=""ChooseTableTemplate26"" />
              <button id=""TableTemplate27"" getVisible=""ShowTableTemplate27"" getLabel=""LabelTableTemplate27"" onAction=""ChooseTableTemplate27"" />
              <button id=""TableTemplate28"" getVisible=""ShowTableTemplate28"" getLabel=""LabelTableTemplate28"" onAction=""ChooseTableTemplate28"" />
              <button id=""TableTemplate29"" getVisible=""ShowTableTemplate29"" getLabel=""LabelTableTemplate29"" onAction=""ChooseTableTemplate29"" />
              <button id=""TableTemplate30"" getVisible=""ShowTableTemplate30"" getLabel=""LabelTableTemplate30"" onAction=""ChooseTableTemplate30"" />
              <button id=""TableTemplate31"" getVisible=""ShowTableTemplate31"" getLabel=""LabelTableTemplate31"" onAction=""ChooseTableTemplate31"" />
              <button id=""TableTemplate32"" getVisible=""ShowTableTemplate32"" getLabel=""LabelTableTemplate32"" onAction=""ChooseTableTemplate32"" />
              <button id=""TableTemplate33"" getVisible=""ShowTableTemplate33"" getLabel=""LabelTableTemplate33"" onAction=""ChooseTableTemplate33"" />
              <button id=""TableTemplate34"" getVisible=""ShowTableTemplate34"" getLabel=""LabelTableTemplate34"" onAction=""ChooseTableTemplate34"" />
              <button id=""TableTemplate35"" getVisible=""ShowTableTemplate35"" getLabel=""LabelTableTemplate35"" onAction=""ChooseTableTemplate35"" />
              <button id=""TableTemplate36"" getVisible=""ShowTableTemplate36"" getLabel=""LabelTableTemplate36"" onAction=""ChooseTableTemplate36"" />
              <button id=""TableTemplate37"" getVisible=""ShowTableTemplate37"" getLabel=""LabelTableTemplate37"" onAction=""ChooseTableTemplate37"" />
              <button id=""TableTemplate38"" getVisible=""ShowTableTemplate38"" getLabel=""LabelTableTemplate38"" onAction=""ChooseTableTemplate38"" />
              <button id=""TableTemplate39"" getVisible=""ShowTableTemplate39"" getLabel=""LabelTableTemplate39"" onAction=""ChooseTableTemplate39"" />
              <button id=""TableTemplate40"" getVisible=""ShowTableTemplate40"" getLabel=""LabelTableTemplate40"" onAction=""ChooseTableTemplate40"" />
              <button id=""TableTemplate41"" getVisible=""ShowTableTemplate41"" getLabel=""LabelTableTemplate41"" onAction=""ChooseTableTemplate41"" />
              <button id=""TableTemplate42"" getVisible=""ShowTableTemplate42"" getLabel=""LabelTableTemplate42"" onAction=""ChooseTableTemplate42"" />
              <button id=""TableTemplate43"" getVisible=""ShowTableTemplate43"" getLabel=""LabelTableTemplate43"" onAction=""ChooseTableTemplate43"" />
              <button id=""TableTemplate44"" getVisible=""ShowTableTemplate44"" getLabel=""LabelTableTemplate44"" onAction=""ChooseTableTemplate44"" />
              <button id=""TableTemplate45"" getVisible=""ShowTableTemplate45"" getLabel=""LabelTableTemplate45"" onAction=""ChooseTableTemplate45"" />
              <button id=""TableTemplate46"" getVisible=""ShowTableTemplate46"" getLabel=""LabelTableTemplate46"" onAction=""ChooseTableTemplate46"" />
              <button id=""TableTemplate47"" getVisible=""ShowTableTemplate47"" getLabel=""LabelTableTemplate47"" onAction=""ChooseTableTemplate47"" />
              <button id=""TableTemplate48"" getVisible=""ShowTableTemplate48"" getLabel=""LabelTableTemplate48"" onAction=""ChooseTableTemplate48"" />
              <button id=""TableTemplate49"" getVisible=""ShowTableTemplate49"" getLabel=""LabelTableTemplate49"" onAction=""ChooseTableTemplate49"" />
              <button id=""TableTemplate50"" getVisible=""ShowTableTemplate50"" getLabel=""LabelTableTemplate50"" onAction=""ChooseTableTemplate50"" />
              <button id=""TableTemplate51"" getVisible=""ShowTableTemplate51"" getLabel=""LabelTableTemplate51"" onAction=""ChooseTableTemplate51"" />
              <button id=""TableTemplate52"" getVisible=""ShowTableTemplate52"" getLabel=""LabelTableTemplate52"" onAction=""ChooseTableTemplate52"" />
              <button id=""TableTemplate53"" getVisible=""ShowTableTemplate53"" getLabel=""LabelTableTemplate53"" onAction=""ChooseTableTemplate53"" />
              <button id=""TableTemplate54"" getVisible=""ShowTableTemplate54"" getLabel=""LabelTableTemplate54"" onAction=""ChooseTableTemplate54"" />
              <button id=""TableTemplate55"" getVisible=""ShowTableTemplate55"" getLabel=""LabelTableTemplate55"" onAction=""ChooseTableTemplate55"" />
              <button id=""TableTemplate56"" getVisible=""ShowTableTemplate56"" getLabel=""LabelTableTemplate56"" onAction=""ChooseTableTemplate56"" />
              <button id=""TableTemplate57"" getVisible=""ShowTableTemplate57"" getLabel=""LabelTableTemplate57"" onAction=""ChooseTableTemplate57"" />
              <button id=""TableTemplate58"" getVisible=""ShowTableTemplate58"" getLabel=""LabelTableTemplate58"" onAction=""ChooseTableTemplate58"" />
              <button id=""TableTemplate59"" getVisible=""ShowTableTemplate59"" getLabel=""LabelTableTemplate59"" onAction=""ChooseTableTemplate59"" />
              <button id=""TableTemplate60"" getVisible=""ShowTableTemplate60"" getLabel=""LabelTableTemplate60"" onAction=""ChooseTableTemplate60"" />
              <button id=""TableTemplate61"" getVisible=""ShowTableTemplate61"" getLabel=""LabelTableTemplate61"" onAction=""ChooseTableTemplate61"" />
              <button id=""TableTemplate62"" getVisible=""ShowTableTemplate62"" getLabel=""LabelTableTemplate62"" onAction=""ChooseTableTemplate62"" />
              <button id=""TableTemplate63"" getVisible=""ShowTableTemplate63"" getLabel=""LabelTableTemplate63"" onAction=""ChooseTableTemplate63"" />
              <button id=""TableTemplate64"" getVisible=""ShowTableTemplate64"" getLabel=""LabelTableTemplate64"" onAction=""ChooseTableTemplate64"" />
              <button id=""TableTemplate65"" getVisible=""ShowTableTemplate65"" getLabel=""LabelTableTemplate65"" onAction=""ChooseTableTemplate65"" />
              <button id=""TableTemplate66"" getVisible=""ShowTableTemplate66"" getLabel=""LabelTableTemplate66"" onAction=""ChooseTableTemplate66"" />
              <button id=""TableTemplate67"" getVisible=""ShowTableTemplate67"" getLabel=""LabelTableTemplate67"" onAction=""ChooseTableTemplate67"" />
              <button id=""TableTemplate68"" getVisible=""ShowTableTemplate68"" getLabel=""LabelTableTemplate68"" onAction=""ChooseTableTemplate68"" />
              <button id=""TableTemplate69"" getVisible=""ShowTableTemplate69"" getLabel=""LabelTableTemplate69"" onAction=""ChooseTableTemplate69"" />
              <button id=""TableTemplate70"" getVisible=""ShowTableTemplate70"" getLabel=""LabelTableTemplate70"" onAction=""ChooseTableTemplate70"" />
              <button id=""TableTemplate71"" getVisible=""ShowTableTemplate71"" getLabel=""LabelTableTemplate71"" onAction=""ChooseTableTemplate71"" />
              <button id=""TableTemplate72"" getVisible=""ShowTableTemplate72"" getLabel=""LabelTableTemplate72"" onAction=""ChooseTableTemplate72"" />
              <button id=""TableTemplate73"" getVisible=""ShowTableTemplate73"" getLabel=""LabelTableTemplate73"" onAction=""ChooseTableTemplate73"" />
              <button id=""TableTemplate74"" getVisible=""ShowTableTemplate74"" getLabel=""LabelTableTemplate74"" onAction=""ChooseTableTemplate74"" />
              <button id=""TableTemplate75"" getVisible=""ShowTableTemplate75"" getLabel=""LabelTableTemplate75"" onAction=""ChooseTableTemplate75"" />
              <button id=""TableTemplate76"" getVisible=""ShowTableTemplate76"" getLabel=""LabelTableTemplate76"" onAction=""ChooseTableTemplate76"" />
              <button id=""TableTemplate77"" getVisible=""ShowTableTemplate77"" getLabel=""LabelTableTemplate77"" onAction=""ChooseTableTemplate77"" />
              <button id=""TableTemplate78"" getVisible=""ShowTableTemplate78"" getLabel=""LabelTableTemplate78"" onAction=""ChooseTableTemplate78"" />
              <button id=""TableTemplate79"" getVisible=""ShowTableTemplate79"" getLabel=""LabelTableTemplate79"" onAction=""ChooseTableTemplate79"" />
              <button id=""TableTemplate80"" getVisible=""ShowTableTemplate80"" getLabel=""LabelTableTemplate80"" onAction=""ChooseTableTemplate80"" />
              <button id=""TableTemplate81"" getVisible=""ShowTableTemplate81"" getLabel=""LabelTableTemplate81"" onAction=""ChooseTableTemplate81"" />
              <button id=""TableTemplate82"" getVisible=""ShowTableTemplate82"" getLabel=""LabelTableTemplate82"" onAction=""ChooseTableTemplate82"" />
              <button id=""TableTemplate83"" getVisible=""ShowTableTemplate83"" getLabel=""LabelTableTemplate83"" onAction=""ChooseTableTemplate83"" />
              <button id=""TableTemplate84"" getVisible=""ShowTableTemplate84"" getLabel=""LabelTableTemplate84"" onAction=""ChooseTableTemplate84"" />
              <button id=""TableTemplate85"" getVisible=""ShowTableTemplate85"" getLabel=""LabelTableTemplate85"" onAction=""ChooseTableTemplate85"" />
              <button id=""TableTemplate86"" getVisible=""ShowTableTemplate86"" getLabel=""LabelTableTemplate86"" onAction=""ChooseTableTemplate86"" />
              <button id=""TableTemplate87"" getVisible=""ShowTableTemplate87"" getLabel=""LabelTableTemplate87"" onAction=""ChooseTableTemplate87"" />
              <button id=""TableTemplate88"" getVisible=""ShowTableTemplate88"" getLabel=""LabelTableTemplate88"" onAction=""ChooseTableTemplate88"" />
              <button id=""TableTemplate89"" getVisible=""ShowTableTemplate89"" getLabel=""LabelTableTemplate89"" onAction=""ChooseTableTemplate89"" />
              <button id=""TableTemplate90"" getVisible=""ShowTableTemplate90"" getLabel=""LabelTableTemplate90"" onAction=""ChooseTableTemplate90"" />
              <button id=""TableTemplate91"" getVisible=""ShowTableTemplate91"" getLabel=""LabelTableTemplate91"" onAction=""ChooseTableTemplate91"" />
              <button id=""TableTemplate92"" getVisible=""ShowTableTemplate92"" getLabel=""LabelTableTemplate92"" onAction=""ChooseTableTemplate92"" />
              <button id=""TableTemplate93"" getVisible=""ShowTableTemplate93"" getLabel=""LabelTableTemplate93"" onAction=""ChooseTableTemplate93"" />
              <button id=""TableTemplate94"" getVisible=""ShowTableTemplate94"" getLabel=""LabelTableTemplate94"" onAction=""ChooseTableTemplate94"" />
              <button id=""TableTemplate95"" getVisible=""ShowTableTemplate95"" getLabel=""LabelTableTemplate95"" onAction=""ChooseTableTemplate95"" />
              <button id=""TableTemplate96"" getVisible=""ShowTableTemplate96"" getLabel=""LabelTableTemplate96"" onAction=""ChooseTableTemplate96"" />
              <button id=""TableTemplate97"" getVisible=""ShowTableTemplate97"" getLabel=""LabelTableTemplate97"" onAction=""ChooseTableTemplate97"" />
              <button id=""TableTemplate98"" getVisible=""ShowTableTemplate98"" getLabel=""LabelTableTemplate98"" onAction=""ChooseTableTemplate98"" />
              <button id=""TableTemplate99"" getVisible=""ShowTableTemplate99"" getLabel=""LabelTableTemplate99"" onAction=""ChooseTableTemplate99"" />
              <button id=""TableTemplate100"" getVisible=""ShowTableTemplate100"" getLabel=""LabelTableTemplate100"" onAction=""ChooseTableTemplate100"" />
              <button id=""TableTemplate101"" getVisible=""ShowTableTemplate101"" getLabel=""LabelTableTemplate101"" onAction=""ChooseTableTemplate101"" />
              <button id=""TableTemplate102"" getVisible=""ShowTableTemplate102"" getLabel=""LabelTableTemplate102"" onAction=""ChooseTableTemplate102"" />
              <button id=""TableTemplate103"" getVisible=""ShowTableTemplate103"" getLabel=""LabelTableTemplate103"" onAction=""ChooseTableTemplate103"" />
              <button id=""TableTemplate104"" getVisible=""ShowTableTemplate104"" getLabel=""LabelTableTemplate104"" onAction=""ChooseTableTemplate104"" />
              <button id=""TableTemplate105"" getVisible=""ShowTableTemplate105"" getLabel=""LabelTableTemplate105"" onAction=""ChooseTableTemplate105"" />
              <button id=""TableTemplate106"" getVisible=""ShowTableTemplate106"" getLabel=""LabelTableTemplate106"" onAction=""ChooseTableTemplate106"" />
              <button id=""TableTemplate107"" getVisible=""ShowTableTemplate107"" getLabel=""LabelTableTemplate107"" onAction=""ChooseTableTemplate107"" />
              <button id=""TableTemplate108"" getVisible=""ShowTableTemplate108"" getLabel=""LabelTableTemplate108"" onAction=""ChooseTableTemplate108"" />
              <button id=""TableTemplate109"" getVisible=""ShowTableTemplate109"" getLabel=""LabelTableTemplate109"" onAction=""ChooseTableTemplate109"" />
              <button id=""TableTemplate110"" getVisible=""ShowTableTemplate110"" getLabel=""LabelTableTemplate110"" onAction=""ChooseTableTemplate110"" />
              <button id=""TableTemplate111"" getVisible=""ShowTableTemplate111"" getLabel=""LabelTableTemplate111"" onAction=""ChooseTableTemplate111"" />
              <button id=""TableTemplate112"" getVisible=""ShowTableTemplate112"" getLabel=""LabelTableTemplate112"" onAction=""ChooseTableTemplate112"" />
              <button id=""TableTemplate113"" getVisible=""ShowTableTemplate113"" getLabel=""LabelTableTemplate113"" onAction=""ChooseTableTemplate113"" />
              <button id=""TableTemplate114"" getVisible=""ShowTableTemplate114"" getLabel=""LabelTableTemplate114"" onAction=""ChooseTableTemplate114"" />
              <button id=""TableTemplate115"" getVisible=""ShowTableTemplate115"" getLabel=""LabelTableTemplate115"" onAction=""ChooseTableTemplate115"" />
              <button id=""TableTemplate116"" getVisible=""ShowTableTemplate116"" getLabel=""LabelTableTemplate116"" onAction=""ChooseTableTemplate116"" />
              <button id=""TableTemplate117"" getVisible=""ShowTableTemplate117"" getLabel=""LabelTableTemplate117"" onAction=""ChooseTableTemplate117"" />
              <button id=""TableTemplate118"" getVisible=""ShowTableTemplate118"" getLabel=""LabelTableTemplate118"" onAction=""ChooseTableTemplate118"" />
              <button id=""TableTemplate119"" getVisible=""ShowTableTemplate119"" getLabel=""LabelTableTemplate119"" onAction=""ChooseTableTemplate119"" />
              <button id=""TableTemplate120"" getVisible=""ShowTableTemplate120"" getLabel=""LabelTableTemplate120"" onAction=""ChooseTableTemplate120"" />
              <button id=""TableTemplate121"" getVisible=""ShowTableTemplate121"" getLabel=""LabelTableTemplate121"" onAction=""ChooseTableTemplate121"" />
              <button id=""TableTemplate122"" getVisible=""ShowTableTemplate122"" getLabel=""LabelTableTemplate122"" onAction=""ChooseTableTemplate122"" />
              <button id=""TableTemplate123"" getVisible=""ShowTableTemplate123"" getLabel=""LabelTableTemplate123"" onAction=""ChooseTableTemplate123"" />
              <button id=""TableTemplate124"" getVisible=""ShowTableTemplate124"" getLabel=""LabelTableTemplate124"" onAction=""ChooseTableTemplate124"" />
              <button id=""TableTemplate125"" getVisible=""ShowTableTemplate125"" getLabel=""LabelTableTemplate125"" onAction=""ChooseTableTemplate125"" />
              <button id=""TableTemplate126"" getVisible=""ShowTableTemplate126"" getLabel=""LabelTableTemplate126"" onAction=""ChooseTableTemplate126"" />
              <button id=""TableTemplate127"" getVisible=""ShowTableTemplate127"" getLabel=""LabelTableTemplate127"" onAction=""ChooseTableTemplate127"" />
              <menuSeparator />
              <button id=""btnManageTableTemplate"" getLabel=""ManageTableTemplateLabel"" getImage=""GetImage_btnManageTableTemplate"" onAction=""OnManageTableTemplate"" />
            </menu>
          </splitButton>
          <menu id=""menuNumberFormat"" label=""数字格式"" size=""large"" getImage=""GetImage_menuNumberFormat"" itemSize=""normal"">
            <button id=""btnAddThousands"" label=""添千分位"" getImage=""GetImage_btnAddThousands"" onAction=""OnAddThousands"" />
            <button id=""btnMultiply100"" label=""乘以100"" getImage=""GetImage_btnMultiply100"" onAction=""OnMultiply100"" />
            <button id=""btnDivide10000"" label=""除以1万"" getImage=""GetImage_btnDivide10000"" onAction=""OnDivide10000"" />
            <button id=""btnAddPercent"" label=""添百分号"" getImage=""GetImage_btnAddPercent"" onAction=""OnAddPercent"" />
            <button id=""btnAddWan"" label=""添加万字"" getImage=""GetImage_btnAddWan"" onAction=""OnAddWan"" />
          </menu>
          <menu id=""menuFileOperations"" label=""文件操作"" size=""large"" getImage=""GetImage_menuFileOperations"" itemSize=""normal"">
            <menu id=""menuFileConversion"" label=""PDF 工具"" getImage=""GetImage_menuFileConversion"" itemSize=""normal"">
              <button id=""btnCurrentPdf"" label=""转为 PDF"" getImage=""GetImage_btnCurrentPdf"" onAction=""OnCurrentPdf"" />
              <button id=""btnWatermarkPdf"" label=""编辑 PDF"" getImage=""GetImage_btnWatermarkPdf"" onAction=""OnWatermarkPdf"" />
            </menu>
          </menu>
        </group>
        <group id=""grpExtension"" label=""扩展"">
          <toggleButton id=""btnAgentExtension"" label=""Agent扩展"" size=""large"" getImage=""GetImage_btnAgentExtension"" onAction=""OnToggleAgentExtension"" getPressed=""GetAgentExtensionPressed"" />
          <button id=""btnUpdateCheck"" label=""检查更新"" size=""large"" getImage=""GetImage_btnUpdateCheck"" onAction=""OnCheckForUpdates"" />
          <button id=""btnAboutAuthor"" label=""关于作者"" size=""large"" getImage=""GetImage_btnAboutAuthor"" onAction=""OnOpenUrl_btnAboutAuthor"" />
        </group>
      </tab>
      <tab id=""tabAgentEvo"" label=""Agent-Evo"" getVisible=""GetAgentTabVisible"">
        <group id=""grpAgentResources"" label=""详情"">
          <menu id=""menuAgentApi"" label=""调用API"" size=""large"" getImage=""GetImage_menuAgentApi"" itemSize=""normal"">
            <menu id=""menuAgentCloud"" label=""智能云-API"" getImage=""GetImage_menuAgentCloud"" itemSize=""normal"">
              <button id=""btnAgentBaidu"" label=""百度智能云"" getImage=""GetImage_btnAgentBaidu"" onAction=""OnOpenUrl_btnAgentBaidu"" />
              <button id=""btnAgentAliyun"" label=""阿里智能云"" getImage=""GetImage_btnAgentAliyun"" onAction=""OnOpenUrl_btnAgentAliyun"" />
            </menu>
            <menu id=""menuAgentSites"" label=""Agent-API"" getImage=""GetImage_menuAgentSites"" itemSize=""normal"">
              <menu id=""menuAgentChina"" label=""国内Agent"" getImage=""GetImage_menuAgentChina"" itemSize=""normal"">
                <button id=""btnAgentWorkBuddy"" label=""WorkBuddy"" getImage=""GetImage_btnAgentWorkBuddy"" onAction=""OnOpenUrl_btnAgentWorkBuddy"" />
                <button id=""btnAgentTrae"" label=""TRAE"" getImage=""GetImage_btnAgentTrae"" onAction=""OnOpenUrl_btnAgentTrae"" />
                <button id=""btnAgentQoder"" label=""Qoder"" getImage=""GetImage_btnAgentQoder"" onAction=""OnOpenUrl_btnAgentQoder"" />
                <button id=""btnAgentDeepSeek"" label=""DeepSeek"" getImage=""GetImage_btnAgentDeepSeek"" onAction=""OnOpenUrl_btnAgentDeepSeek"" />
                <button id=""btnAgentDoubao"" label=""豆包"" getImage=""GetImage_btnAgentDoubao"" onAction=""OnOpenUrl_btnAgentDoubao"" />
                <button id=""btnAgentKimi"" label=""Kimi"" getImage=""GetImage_btnAgentKimi"" onAction=""OnOpenUrl_btnAgentKimi"" />
              </menu>
              <menu id=""menuAgentOverseas"" label=""国外Agent"" getImage=""GetImage_menuAgentOverseas"" itemSize=""normal"">
                <button id=""btnAgentChatGPT"" label=""ChatGPT"" getImage=""GetImage_btnAgentChatGPT"" onAction=""OnOpenUrl_btnAgentChatGPT"" />
                <button id=""btnAgentClaude"" label=""Claude"" getImage=""GetImage_btnAgentClaude"" onAction=""OnOpenUrl_btnAgentClaude"" />
                <button id=""btnAgentGemini"" label=""Gemini"" getImage=""GetImage_btnAgentGemini"" onAction=""OnOpenUrl_btnAgentGemini"" />
              </menu>
            </menu>
          </menu>
          <menu id=""menuAgentWorkflow"" label=""开发流程"" size=""large"" getImage=""GetImage_menuAgentWorkflow"" itemSize=""normal"">
            <button id=""btnAgentReadme"" label=""开发预览"" getImage=""GetImage_btnAgentReadme"" onAction=""OnOpenAgentReadme"" />
            <button id=""btnAgentUserGuide"" label=""用户预览"" getImage=""GetImage_btnAgentUserGuide"" onAction=""OnOpenAgentUserGuide"" />
            <button id=""btnAgentHome"" label=""XyCabin"" getImage=""GetImage_btnAgentHome"" onAction=""OnAgentHome"" />
          </menu>
        </group>
        <group id=""grpAgentOperations"" label=""操作"">
          <menu id=""menuAgentCustomization"" label=""自定配置"" size=""large"" getImage=""GetImage_menuAgentCustomization"" itemSize=""normal"">
            <button id=""btnAgentSort"" label=""自定排序"" getImage=""GetImage_btnAgentSort"" onAction=""OnAgentSort"" />
            <button id=""btnAgentNames"" label=""自定名称"" getImage=""GetImage_btnAgentNames"" onAction=""OnAgentNames"" />
            <button id=""btnAgentFormats"" label=""自定格式"" getImage=""GetImage_btnAgentFormats"" onAction=""OnAgentFormats"" />
            <button id=""btnAgentDialogSizes"" label=""交互弹窗"" getImage=""GetImage_btnAgentDialogSizes"" onAction=""OnOpenAgentDialogSizes"" />
          </menu>
          <menu id=""menuAgentExperiments"" label=""实验计划"" size=""large"" getImage=""GetImage_menuAgentExperiments"" itemSize=""normal"">
            <button id=""btnAgentOcrPlaceholder"" label=""OCR识别"" getImage=""GetImage_btnAgentOcrPlaceholder"" enabled=""false"" onAction=""OnAgentOcrPlaceholder"" />
            <button id=""btnAgentRequirements"" label=""需求记录"" getImage=""GetImage_btnAgentRequirements"" onAction=""OnAgentRequirements"" />
          </menu>
          <button id=""btnFeedback"" label=""问题反馈"" size=""large"" getImage=""GetImage_btnFeedback"" screentip=""开发者邮箱：2783935558@qq.com；若有建议，欢迎来信"" onAction=""OnOpenUrl_btnFeedback"" />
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
            d["menuOneClickTools"] = 32;
            d["btnCleanFinalize"] = 16;
            d["btnRemoveWhitespace"] = 16;
            d["btnUpdateLinks"] = 32;
            d["btnLinkToExcel"] = 32;
            d["btnViewLinks"] = 32;
            d["btnSelectAllTables"] = 32;
            d["btnTableFormat"] = 32;
            d["btnManageTableTemplate"] = 16;
            d["menuNumberFormat"] = 32;
            d["btnAddThousands"] = 16;
            d["btnMultiply100"] = 16;
            d["btnDivide10000"] = 16;
            d["btnAddPercent"] = 16;
            d["btnAddWan"] = 16;
            d["menuFileOperations"] = 32;
            d["menuFileConversion"] = 16;
            d["btnCurrentPdf"] = 16;
            d["btnWatermarkPdf"] = 16;
            d["btnAgentExtension"] = 32;
            d["btnUpdateCheck"] = 32;
            d["btnAboutAuthor"] = 32;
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
            return d;
        }

        private static Dictionary<string, string> MakeBuiltinIcons()
        {
            var d = new Dictionary<string, string>();
            d["menuOneClickTools"] = BuiltinSettings;
            d["btnCleanFinalize"] = BuiltinDocument;
            d["btnRemoveWhitespace"] = BuiltinDocument;
            d["btnUpdateLinks"] = BuiltinUpdate;
            d["btnLinkToExcel"] = BuiltinPaste;
            d["btnViewLinks"] = BuiltinView;
            d["btnSelectAllTables"] = BuiltinTable;
            d["btnTableFormat"] = BuiltinTable;
            d["btnManageTableTemplate"] = BuiltinSettings;
            d["menuNumberFormat"] = BuiltinFormula;
            d["btnAddThousands"] = BuiltinFormula;
            d["btnMultiply100"] = BuiltinFormula;
            d["btnDivide10000"] = BuiltinFormula;
            d["btnAddPercent"] = BuiltinFormula;
            d["btnAddWan"] = BuiltinFormula;
            d["menuFileOperations"] = BuiltinDocument;
            d["menuFileConversion"] = BuiltinDocument;
            d["btnCurrentPdf"] = BuiltinDocument;
            d["btnWatermarkPdf"] = BuiltinDocument;
            d["btnAgentExtension"] = BuiltinAgent;
            d["btnUpdateCheck"] = BuiltinUpdate;
            d["btnAboutAuthor"] = BuiltinWeb;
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
            d["OnLinkToExcel"] = "链接粘贴完成。\r\n已按 {rows} 行 × {cols} 列建立 {cells} 个链接，其中 {refreshed} 个已刷新。\r\n源：{source}";
            d["OnUpdateLinks"] = "链接更新完成。\r\n共发现 {found} 个链接：成功 {success} 个，失败 {failed} 个，数值变动 {changed} 个。\r\n";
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
