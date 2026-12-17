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
// 生成时间：2026-12-17 09:37:39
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
          <menu id=""menuFilterEnhanced"" label=""筛选增强"" size=""large"" getImage=""GetImage_menuFilterEnhanced"" screentip=""按指定行的表头筛选列，或用选中的条件快捷高筛"" itemSize=""normal"">
            <button id=""btnFilterColumns"" label=""按列筛选"" getImage=""GetImage_btnFilterColumns"" screentip=""按指定表头行选择要显示的列"" supertip=""可框选 A3:P3，或输入 A:P 并指定第 3 行。默认按「包含」搜索，搜索状态下点击「应用」仅保留当前搜索结果中已勾选的列；清空搜索框可跨关键词保留勾选。"" onAction=""OnFilterColumns"" />
            <button id=""btnQuickAdvancedFilter"" label=""快捷高筛"" getImage=""GetImage_btnQuickAdvancedFilter"" onAction=""OnQuickAdvancedFilter"" />
          </menu>
          <button id=""btnTracePrecedents"" label=""追踪引用"" size=""large"" getImage=""GetImage_btnTracePrecedents"" screentip=""解析当前单元格公式，逐项展开被引用单元格的详情"" supertip=""选中含公式的单元格后点击，列出该公式直接引用的全部单元格：&#13;&#10;工作簿、工作表、地址、引用类型（同表/跨表/跨簿）、绝对/相对。&#13;&#10;&#13;&#10;双击列表某条记录可跳转并高亮闪烁；跨簿未打开时会提示后打开再跳。"" onAction=""OnTracePrecedents"" />
          <button id=""btnTraceDependents"" label=""追踪从属"" size=""large"" getImage=""GetImage_btnTraceDependents"" screentip=""遍历所有已打开工作簿，找出哪些单元格的公式引用了当前单元格"" supertip=""选中单元格后点击，遍历所有已打开工作簿的所有工作表公式，&#13;&#10;反向找出引用了当前单元格的单元格并列出详情。&#13;&#10;&#13;&#10;大表扫描时显示进度条并可取消；双击列表记录跳转高亮。"" onAction=""OnTraceDependents"" />
          <menu id=""menuAuditToolbox"" label=""审计工具箱"" size=""large"" getImage=""GetImage_menuAuditToolbox"" screentip=""审计辅助工具集合：表头匹配合并、合并抵消、批量复制数据"" supertip=""表头匹配合并：按表头列名（忽略大小写与首尾空格）匹配列，&#13;&#10;把来源工作簿的列数据合并到目标工作簿同名列下。&#13;&#10;&#13;&#10;合并抵消：往来抵消按单位对冲生成分录；收入成本抵消按（核算主体,客商,年度）三维聚合生成矩阵式底稿。&#13;&#10;两者列映射角色均可改，写入前备份、可一键还原。"" itemSize=""normal"">
            <button id=""btnMergeHeaders"" label=""表头匹配合并"" getImage=""GetImage_btnMergeHeaders"" screentip=""按表头列名匹配，把多个来源工作簿的列追加到目标工作簿同名列下"" supertip=""选择目标工作簿与若干来源工作簿，按表头列名匹配列，&#13;&#10;把来源列的数据追加到目标工作簿同名列已有数据的下方。&#13;&#10;&#13;&#10;每一列各自追加到该列已有数据的末尾；目标缺失的列名会先列出并请你确认，&#13;&#10;不会自动新建列。公式按目标位置重写同表引用；跨表与跨簿前缀及列不变，相对行按行差偏移。&#13;&#10;写入前自动备份目标工作簿，完成后可点「取消操作」还原。"" onAction=""OnMergeHeaders"" />
            <menu id=""menuElimination"" label=""合并抵消"" getImage=""GetImage_menuElimination"" screentip=""合并报表抵消分录辅助（往来抵消 / 收入成本抵消）"" supertip=""往来抵消按单位对冲出凭证式分录；收入成本抵消按三维聚合出矩阵式底稿（年度列动态、金额写活公式）。&#13;&#10;列映射角色可改，写入前备份、可一键还原。"" itemSize=""normal"">
              <button id=""btnEliminationReceivable"" label=""往来抵消"" getImage=""GetImage_btnEliminationReceivable"" screentip=""内部往来科目抵消"" supertip=""按（核算主体,对方单位,年度）双向合计后以小抵大，生成「往来抵消差异」与「往来抵消结果」两张表；年度取截止日前 4 位；三个科目对：应收应付、其他应收其他应付、预付账款合同负债。"" onAction=""OnEliminationReceivable"" />
              <button id=""btnEliminationRevenueCost"" label=""收入成本抵消"" getImage=""GetImage_btnEliminationRevenueCost"" screentip=""内部交易收入成本抵消"" supertip=""按（核算主体,客商,年度）三维聚合生成矩阵式抵消底稿：借 营业收入、贷 营业成本、贷 成本还原、贷 存货；年度列按数据动态生成，金额写活公式，写入前备份、可一键还原。"" onAction=""OnEliminationRevenueCost"" />
            </menu>
            <button id=""btnDataMigration"" label=""批量复制数据"" getImage=""GetImage_btnDataMigration"" screentip=""把源区域复制到多个目标工作簿的指定位置"" supertip=""内部相对引用随目标位置平移，第三方外链来源及地址不变。&#13;&#10;复制公式、固定值、样式及完整合并区域；预检名称与覆盖内容。&#13;&#10;默认校验后更新目标原文件并自动备份，也可另存副本。"" onAction=""OnDataMigration"" />
            <menu id=""menuBatchProcessSheets"" label=""批量生成过程表"" getImage=""GetImage_menuBatchProcessSheets"" screentip=""按公司生成报表模板与链接"" supertip=""展开子功能分别生成模板、处理单体汇总或 Notes 链接，也可直接运行报表生成并链接。"" itemSize=""normal"">
              <menu id=""menuReportSubfunctions"" label=""报表生成子功能"" getImage=""GetImage_menuReportSubfunctions"" screentip=""分别生成模板或批量链接"" itemSize=""normal"">
                <button id=""btnCompanyWorkbooks"" label=""单体模板生成"" getImage=""GetImage_btnCompanyWorkbooks"" screentip=""完整复制模板，按来源行命名并填写 Lead"" supertip=""选择 xlsx/xls 模板，配置来源字段、数据行范围及 Lead 唯一写入行；预检后逐公司生成完整副本，保留原模板且不覆盖已有文件。可选只复制模式。"" onAction=""OnCompanyWorkbooks"" />
                <button id=""btnConsolidatedWorkbooks"" label=""报表模板生成"" getImage=""GetImage_btnConsolidatedWorkbooks"" screentip=""按架构表为合并主体生成模板并填写Lead"" supertip=""选择合并模板和架构表，默认勾选有下属公司的主体；写入本部及全部直系子公司，保留公式，原文件不变，同名输出不覆盖。"" onAction=""OnConsolidatedWorkbooks"" />
                <button id=""btnSingleSummary"" label=""单体汇总链接"" getImage=""GetImage_btnSingleSummary"" screentip=""按已编排区域换链，支持一个或多个工作簿"" supertip=""从 Lead 读取公司及完整文件名，按已编排区域生成链接。支持重复变量、年度和多文件预检及另存。"" onAction=""OnSingleSummary"" />
                <button id=""btnNotesLinks"" label=""Notes 批量链接"" getImage=""GetImage_btnNotesLinks"" screentip=""按Lead直系公司名单链接Notes区域"" supertip=""统一来源区域，按第一家公司位置和列间距确定固定槽位；预检后在隐藏进程写入真实外链，保留合并及样式，备份后更新父公司，可还原。"" onAction=""OnNotesLinks"" />
              </menu>
              <button id=""btnReportWorkflow"" label=""报表生成并链接"" getImage=""GetImage_btnReportWorkflow"" screentip=""连续完成报表模板、单体汇总链接和 Notes 链接"" supertip=""使用同一份 Lead 公司名单，核对明细和写入范围。合并工作簿全部通过后才交付，已有文件不覆盖。"" onAction=""OnReportWorkflow"" />
            </menu>
          </menu>
        </group>
        <group id=""grpAction"" label=""操作"">
          <menu id=""menuOneClickConversion"" label=""一键转换"" size=""large"" getImage=""GetImage_menuOneClickConversion"" screentip=""转换选区及批量处理同名工作表，各窗口可撤销最近的对应操作"" itemSize=""normal"">
            <button id=""btnTextExtractFilter"" label=""文本提取与过滤"" getImage=""GetImage_btnTextExtractFilter"" supertip=""选择区域，自由组合空格、英文、中文、数字和其他；提取保留所选类型，过滤删除所选类型。结果按文本原位写回。"" onAction=""OnTextExtractFilter"" />
            <button id=""btnBatchInsertTrimDelete"" label=""批量插入与删截"" getImage=""GetImage_btnBatchInsertTrimDelete"" supertip=""批量插入、截取和删除字符，支持首格示例。移除原开头等号后保留原格式，不加单引号；剩余公式语法无效时先整批确认，再转为文本。"" onAction=""OnBatchInsertTrimDelete"" />
            <button id=""btnWorksheetBatch"" label=""工作表批量操作"" getImage=""GetImage_btnWorksheetBatch"" supertip=""预览并批量替换同名工作表的文字或数值，或设置单元格格式。支持已打开的工作簿、指定文件夹和多选文件。"" onAction=""OnWorksheetBatch"" />
          </menu>
          <menu id=""menuOneClickFormula"" label=""一键公式"" size=""large"" getImage=""GetImage_menuOneClickFormula"" screentip=""封装、计算、引用方式及公式与数值转换"" supertip=""在窗口内确认应用或撤销。支持连续选区和 Ctrl 多选。"" itemSize=""normal"">
            <menu id=""menuWrapFormula"" label=""进行公式封装"" getImage=""GetImage_menuWrapFormula"" itemSize=""normal"">
              <button id=""menuIFErrorWrap"" label=""IFERROR封装"" getImage=""GetImage_menuIFErrorWrap"" supertip=""默认出错时返回空文本。可修改返回值后应用。"" onAction=""OnIFErrorWrap"" />
              <button id=""menuRoundWrap"" label=""ROUND封装"" getImage=""GetImage_menuRoundWrap"" supertip=""默认保留两位小数，可修改后应用。"" onAction=""OnRoundWrap"" />
              <button id=""btnWrapAbs"" label=""ABS封装"" getImage=""GetImage_btnWrapAbs"" supertip=""增加 ABS(原公式) 一层，使用标准单参数语法。"" onAction=""OnWrapAbs"" />
              <button id=""btnCustomFunction"" label=""自定义函数"" getImage=""GetImage_btnCustomFunction"" supertip=""输入任意函数模板，留一个空参数位表示每个单元格内容，如 =TEXTSPLIT(,&quot;-&quot;,1) 或 =ISBLANK()。"" onAction=""OnCustomFunction"" />
            </menu>
            <button id=""btnUnwrapFormula"" label=""移除公式封装"" getImage=""GetImage_btnUnwrapFormula"" supertip=""只拆一层完整包住整条公式的函数，保留第一个参数，丢弃其他参数。"" onAction=""OnUnwrapFormula"" />
            <button id=""menuArithmetic"" label=""数值计算"" getImage=""GetImage_menuArithmetic"" supertip=""在同一窗口选择加、减、乘、除及参数，再应用到原选区。"" onAction=""OnArithmetic"" />
            <button id=""btnReferenceStyleConversion"" label=""相对-绝对转换"" getImage=""GetImage_btnReferenceStyleConversion"" supertip=""选择区域，将公式中的真实单元格引用统一设为行列绝对、行绝对、列绝对或行列相对。"" onAction=""OnReferenceStyleConversion"" />
            <menu id=""menuFormulaValueConversion"" label=""公式-数值转换"" getImage=""GetImage_menuFormulaValueConversion"" itemSize=""normal"">
              <menu id=""menuFormulaFormat"" label=""转公式格式"" getImage=""GetImage_menuFormulaFormat"" itemSize=""normal"">
                <button id=""btnFormulaAsText"" label=""转为公式文本"" getImage=""GetImage_btnFormulaAsText"" supertip=""将当前选区的公式保存为文字，直接显示完整的 =…，保留原数字格式。"" onAction=""OnFormulaAsText"" />
                <button id=""btnRestoreTextFormula"" label=""还原文本公式"" getImage=""GetImage_btnRestoreTextFormula"" supertip=""将当前选区以 = 开头的公式文本还原为可计算公式，并立即计算；原文本格式改为常规，其他数字格式保留。"" onAction=""OnRestoreTextFormula"" />
              </menu>
              <button id=""btnResultAsText"" label=""转文本格式"" getImage=""GetImage_btnResultAsText"" supertip=""将当前选区的计算结果及已有常量按显示文字转为文本，保留日期和前导零；空白格仅设置文本格式。"" onAction=""OnResultAsText"" />
              <button id=""btnValuesOnly"" label=""仅保留数值"" getImage=""GetImage_btnValuesOnly"" supertip=""将当前选区公式替换为当前计算结果，保留值类型及原数字格式，已有常量保持原样。"" onAction=""OnValuesOnly"" />
            </menu>
          </menu>
          <menu id=""menuFileOperations"" label=""文件操作"" size=""large"" getImage=""GetImage_menuFileOperations"" screentip=""整理文件、批量重命名及 PDF 转换、水印、拆分与合并"" supertip=""批量处理保留原功能；PDF 支持当前文档、混合批量转换、水印、拆分和合并。"" itemSize=""normal"">
            <menu id=""menuBatchProcessing"" label=""批量处理"" getImage=""GetImage_menuBatchProcessing"" itemSize=""normal"">
              <button id=""btnOrganizeFiles"" label=""文件批量整理"" getImage=""GetImage_btnOrganizeFiles"" supertip=""把子目录文件移到第一层；可分类、处理同名，或按文件类型、工作表单元格名称仅保留/仅删除。"" onAction=""OnOrganizeFiles"" />
              <button id=""btnRenameFiles"" label=""文件批量命名"" getImage=""GetImage_btnRenameFiles"" supertip=""扫描文件夹第一层文件，填写清单第三列后执行替换。"" onAction=""OnRenameFiles"" />
              <button id=""btnFileNames"" label=""文件提取名称"" getImage=""GetImage_btnFileNames"" supertip=""扫描并预览文件清单；OCR可设置多个前缀，逐项核对后按顺序用短横线组合结果。"" onAction=""OnFileNames"" />
            </menu>
            <menu id=""menuFileConversion"" label=""PDF 工具"" getImage=""GetImage_menuFileConversion"" itemSize=""normal"">
              <button id=""btnCurrentPdf"" label=""转为 PDF"" getImage=""GetImage_btnCurrentPdf"" supertip=""在窗口中切换当前文档与批量文件，支持文件夹和后缀筛选。"" onAction=""OnCurrentPdf"" />
              <button id=""btnWatermarkPdf"" label=""编辑 PDF"" getImage=""GetImage_btnWatermarkPdf"" supertip=""在窗口中切换添加水印、拆分与合并，共用来源清单及顺序。"" onAction=""OnWatermarkPdf"" />
            </menu>
          </menu>
          <button id=""btnLinkAssistant"" label=""链接助手"" size=""large"" getImage=""GetImage_btnLinkAssistant"" screentip=""扫描 xlsx 的外部引用和工作表超链接。在 C 列填写目标或「断开链接」，结果自动保存"" onAction=""OnLinkAssistant"" />
          <menu id=""menuWorkbookTools"" label=""簿表工具"" size=""large"" getImage=""GetImage_menuWorkbookTools"" itemSize=""normal"">
            <button id=""btnGenerateDirectory"" label=""生成目录"" getImage=""GetImage_btnGenerateDirectory"" screentip=""链接全部工作表，隐藏表点击后显示并跳转"" onAction=""OnGenerateDirectory"" />
            <button id=""btnSaveSheetsAs"" label=""另存簿表"" getImage=""GetImage_btnSaveSheetsAs"" screentip=""按勾选或表名包含的文字，将工作表复制到新工作簿"" onAction=""OnSaveSheetsAs"" />
            <button id=""btnRenameSheets"" label=""命名簿表"" getImage=""GetImage_btnRenameSheets"" screentip=""预览多个工作簿的表名，按旧表名批量改名并保存"" onAction=""OnRenameSheets"" />
          </menu>
        </group>
        <group id=""grpExtension"" label=""扩展"">
          <toggleButton id=""btnAgentExtension"" label=""Agent扩展"" size=""large"" getImage=""GetImage_btnAgentExtension"" screentip=""显示或隐藏 Agent-Evo"" supertip=""包含 AI 网站、离线开发文档和弹窗尺寸设置；按用户记住本项目的选择。"" onAction=""OnToggleAgentExtension"" getPressed=""GetAgentExtensionPressed"" />
          <button id=""btnUpdateCheck"" label=""检查更新"" size=""large"" getImage=""GetImage_btnUpdateCheck"" screentip=""检查 Excel-Iterate 是否有新版本"" supertip=""对比当前版本和最新版本的发布日期，查看更新说明并前往官网下载。默认启动时自动检查，有新版时桌面通知并标红点提醒。"" onAction=""OnCheckForUpdates"" />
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
          <button id=""btnFeedback"" label=""问题反馈"" size=""large"" getImage=""GetImage_btnFeedback"" screentip=""有BUG或功能建议欢迎发送邮件至2783935558@qq.com，作者会尽快回复"" onAction=""OnOpenUrl_btnFeedback"" />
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
