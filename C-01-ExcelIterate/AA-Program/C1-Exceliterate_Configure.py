# -*- coding: utf-8 -*-
"""
C1-Exceliterate_Configure.py —— 「Excel-iterate」按钮集中配置生成器

一、完整流程（就三步）
==============================================================================

  ① 在本文件顶部「按钮配置区」改好内容，然后运行本脚本
         python AA-Program\\C1-Exceliterate_Configure.py
     想换自定义图标的话，把图丢进项目根的 icons\\ 目录（可选）。
     注意：这一步只是"改配置 + 生成源码"，做完 WPS 里不会有任何变化。

  ② 双击 AA-Program\\一键重建并打包.bat
     编译 DLL、给两份清单签名、重新打包安装器，全自动。
     它自己也会跑一次第 ① 步，所以第 ① 步其实是可选的 —— 先单独跑的
     好处是能立刻发现配置写没写错。批处理完成后提示你自行保存文档并完全退出 WPS，
     再询问是否打开安装器；它不检测或关闭 WPS，也不自动安装。

  ③ 让它在 WPS 里生效（这步手动执行）
       1) 保存文档并完全退出 WPS 表格，避免已加载的 DLL 占用安装目录
       2) 运行 AA-Program\\Excel_Iterate_Setup.exe，点「安装」；安装目录会回填上次的位置
       3) 安装器先检查 VSTO Runtime；缺少运行时时停止并显示解决说明，
          安装官方运行时后重新打开安装器，不以写入白名单替代运行时安装
       4) 安装器在本次安装过程中调用「Microsoft Office 自定义项安装程序」
          并等待结果；若出现信任窗口，点击「安装」。同一证书已有有效信任
          时可能不再询问。取消或失败会明确提示，不能当作安装成功
       5) 安装器报告成功后重开 WPS 表格，顶部出现「Excel-Iterate」选项卡即成功

  签名身份由项目统一共享 PFX 决定：CN=Xymircai WPS Addins Dev，两产品同指纹。
  证书缺失时由 C-00-Shared/resign.py 从 C-00-Shared/signing/ 自动导入当前用户\个人；
  仍不按主题猜选、不自动创建证书、不更换发布者；build 缓存不参与证书选择。

二、会改动哪些文件
==============================================================================
  写入 src/addin/Ribbon.g.cs            —— 自动生成，整文件覆盖，请勿手改
  写入 src/addin/ApiPlatforms.g.cs      —— 自动生成，整文件覆盖，请勿手改
  写入 src/installer/InstallerText.g.cs —— 自动生成，整文件覆盖，请勿手改
  写入 icons/README.txt                 —— 图标规格说明，整文件覆盖
  同步 src/addin/AssemblyInfo.cs       —— 按配置更新程序集版本，值未变化时不写文件
  只读  Connect*.cs                     —— 核对操作、图标及显隐回调的存在性和签名（不修改）

三、为什么只跑本py脚本不行？
==============================================================================
  本脚本生成 Ribbon.g.cs、ApiPlatforms.g.cs 与 InstallerText.g.cs 三份配置源码，而 WPS 真正加载的是安装目录里那个已经编译好、签好名的二进制 DLL。中间隔着四层：Ribbon.g.cs →编译→ Excel_Iterate.dll →签名+打包→ Setup.exe →安装→ 安装目录的 DLL

  按钮的标题 / 提示 / 图标 / 网址全都编译进 DLL，不是运行时读的配置，没有热更新这回事。所以第 ②③ 步一步都不能省。

  下面是第 ② 步那个 .bat 的命令行等价版（必须手动敲，用bat可以进行批处理）：

    1) python build.py
    2) python resign.py        （内部自动完成：生成两份清单 + SignCmi 签
                                SHA-256 双签名；旧工具 SignFx 写死 SHA-1 已废弃）
    3) python build_installer.py
"""

# =============================================================================
#                              按 钮 配 置 区
#                    （只改这一块就够了，下面全是生成逻辑）
# =============================================================================

# --- 选项卡：默认是一个独立的自定义选项卡 ---
#   TAB_ID    自己造的标识，只含字母数字下划线，改了不影响功能
#   TAB_LABEL 选项卡上显示的名字（可以写中文、可以带符号）
TAB_ID = "tabEtTrace"
TAB_LABEL = "Excel-Iterate"

# 独立选项卡插在哪：None = 追加到所有选项卡最右；
# 想插到某个内置选项卡前面就填它的 id，例如 "TabInsert"（插入）、"TabHome"（开始）
TAB_INSERT_BEFORE_MSO = None

# 想改回"塞进某个内置选项卡"，把下面填成内置 id（如 "TabHome"），
# 填了它以后上面三行就忽略。想用独立选项卡就保持 None。
TAB_ID_MSO = None

# --- 自定义图标目录（相对项目根；改标点的话连带把图搬过去）---
ICON_DIR = "AB-Graphic"

# --- 图片透明区域的合成底色 ---
#   WPS 功能区按钮只接收 HBITMAP，不支持真透明通道；带透明像素的 PNG 会先把
#   透明部分合成到这个颜色上。默认取功能区浅灰底 #F5F6F7。
#   若你的图本身不带透明（推荐），这项可以忽略。
ICON_BACKGROUND = "#F5F6F7"

# --- 悬停提示方框（screentip / supertip）的宽度 ---
#   先说清原理：这个方框没有"宽度=xxx"的开关，宽度是由【最长的一行文字】
#   自动撑出来的 —— screentip（悬停时的加粗标题行）和 supertip（详细说明）
#   里的每一行都算。若某个按钮的说明里写了很长的网址/邮箱，方框会
#   被那一行撑得更宽。所以：
#
#     · 想让一句话【整行显示、不折行】：别在句子里插 \r\n，把它写成一行，
#       方框会自己变宽。
#       （WPS 对方框有内部宽度上限，行太长最终仍会被 WPS 自己折行，这层上限属于宿主行为，任何配置都改不了）
#
#     · 想反过来把方框【限宽】（自动按宽度断行），把下面设成整数：
#         TIP_WRAP_WIDTH = 40
#       单位 = 半角字符宽（一个中文/全角字符按 2 计）。
#       None = 不自动换行（默认，保持 WPS 原生行为）。
#
#   单个按钮想单独限宽：在该按钮里加一行 "tip_width": 40（优先于全局值）。
TIP_WRAP_WIDTH = None

# --- 按钮列表：顺序 = 功能区里的排列顺序 ---
#   每一层 children 列表也按书写顺序显示；调整同层完整条目的位置即可排序。
#   例如 menuWrapFormula 的 children 当前依次为 IFERROR、ROUND、ABS。
#   只移动完整条目，保留 id/callback；修改后需重新构建、签名、打包并手动重装。
#
# 字段说明
#   type        默认 button；menu 配 children，不配置执行回调。
#               嵌套项继承根分组，不填 group/size，图标为 16 个逻辑像素。
#   id          唯一标识，只含字母数字下划线，改了不影响功能，但别重名
#   group       二元组 (分组id, 分组显示名)；相同分组 id 的按钮排在同一组
#   label       按钮标题
#   size        "large"(32 逻辑像素，上图下文) / "normal"(16 逻辑像素，图文横排)
#   column      可选容器 id；同组连续的根层 normal 按钮或菜单用同一值，上下排为一列
#   icon        自定义图标文件名（放在 icons\\ 下）；留 None 用下面的 builtin_icon
#               写字符串 "None" 效果一样（很多人习惯这么写）。
#               文件名可以不带扩展名，只写主名如 "更新Xy"，会自动找
#               icons\\更新Xy.png / .jpg / .bmp / .ico
#   builtin_icon None=只有自定义图 / "update"=内置循环箭头 / "paste"=内置网格+链条
#                / "mail"=内置信封 / "view"=内置文档+放大镜
#                / "table"=内置表格网格+对勾 / "formula"=内置 fx / "filter"=内置漏斗
#                （配了 icon 时自定义图优先，图缺失或被删会自动退回内置图）
#   screentip   鼠标悬停时的加粗标题。本项目约定：「问题反馈」使用静态提示，「当前账号」按登录状态动态提示
#   supertip    鼠标悬停时的详细说明。本项目约定：全部不配置
#   tip_width   只对本按钮生效的"悬停提示每行宽度"（半角字符数，中文按 2 计），
#               留 None 用全局 TIP_WRAP_WIDTH；两边都没配 = 不自动换行
#   action      "feature"=调用已有功能；"url"=用默认浏览器打开网址
#   callback    action="feature" 时要调用的方法名（必须是 Connect.cs 里的方法，
#               包括追踪、公式及数值计算、按列筛选操作，菜单本身不填 callback）
#   url         action="url" 时的目标地址（http/https/mailto 均可）
#   hidden      True 则整条按钮不写进功能区（临时下线用，留着配置不丢）
#
# 默认数值与“默认加/减/乘/除…”文案从同一设置生成。
# 改默认值后需重建并手动重装；自定义窗口只作用于本次操作。
# default_parameter 只用于数值计算默认叶子；children 列表顺序决定菜单顺序。
ARITHMETIC_DEFAULTS = {"add": 100, "subtract": 100, "multiply": 100, "divide": 10000}

BUTTONS = [
    {'type': 'menu',
     'id': 'menuFilterEnhanced',
     'group': ('grpTrace', '数据'),
     'label': '筛选增强',
     'size': 'large',
     'builtin_icon': 'filter',
     'children': [{'id': 'btnFilterColumns',
                   'label': '按列筛选',
                   'builtin_icon': 'filter',
                   'action': 'feature',
                   'callback': 'OnFilterColumns'},
                  {'id': 'btnQuickAdvancedFilter', 'label': '快捷高筛', 'builtin_icon': 'filter', 'action': 'feature', 'callback': 'OnQuickAdvancedFilter'}]},
    {
        "id": "btnTracePrecedents",
        "group": ("grpTrace", "数据"),
        "label": "追踪引用",
        "size": "large",

        "icon": None,
        "builtin_icon": "view",
        "action": "feature",
        "callback": "OnTracePrecedents",
        "url": None,
        "hidden": False,
    },
    {
        "id": "btnTraceDependents",
        "group": ("grpTrace", "数据"),
        "label": "追踪从属",
        "size": "large",

        "icon": None,
        "builtin_icon": "view",
        "action": "feature",
        "callback": "OnTraceDependents",
        "url": None,
        "hidden": False,
    },
    {
        "type": "menu",
        "id": "menuAuditToolbox",
        "group": ("grpTrace", "数据"),
        "label": "审计工具箱",
        "size": "large",
        "icon": None,
        "builtin_icon": "table",
        "children": [
            {
                "id": "btnMergeHeaders",
                "label": "表头匹配合并",
                "builtin_icon": "table",
                "action": "feature",
                "callback": "OnMergeHeaders",
            },
            {
                "type": "menu",
                "id": "menuElimination",
                "label": "合并抵消",
                "builtin_icon": "table",
                "children": [
                    {
                        "id": "btnEliminationReceivable",
                        "label": "往来抵消",
                        "builtin_icon": "table",
                        "action": "feature",
                        "callback": "OnEliminationReceivable",
                    },
                    {
                        "id": "btnEliminationRevenueCost",
                        "label": "收入成本抵消",
                        "builtin_icon": "table",
                        "action": "feature",
                        "callback": "OnEliminationRevenueCost",
                    },
                ],
            },
            {
                "id": "btnDataMigration",
                "label": "批量复制数据",
                "builtin_icon": "table",
                "action": "feature",
                "callback": "OnDataMigration",
            },
            {
                "type": "menu",
                "id": "menuBatchProcessSheets",
                "label": "批量生成过程表",
                "builtin_icon": "table",
                "children": [
                    {
                        "type": "menu",
                        "id": "menuReportSubfunctions",
                        "label": "报表生成子功能",
                        "builtin_icon": "table",
                        "children": [
                            {
                                "id": "btnCompanyWorkbooks",
                                "label": "单体模板生成",
                                "builtin_icon": "table",
                                "action": "feature",
                                "callback": "OnCompanyWorkbooks",
                            },
                            {
                                "id": "btnConsolidatedWorkbooks",
                                "label": "报表模板生成",
                                "builtin_icon": "table",
                                "action": "feature",
                                "callback": "OnConsolidatedWorkbooks",
                            },
                            {
                                "id": "btnSingleSummary",
                                "label": "单体汇总链接",
                                "builtin_icon": "table",
                                "action": "feature",
                                "callback": "OnSingleSummary",
                            },
                            {
                                "id": "btnNotesLinks",
                                "label": "Notes 批量链接",
                                "builtin_icon": "table",
                                "action": "feature",
                                "callback": "OnNotesLinks",
                            },
                        ],
                    },
                    {
                        "id": "btnReportWorkflow",
                        "label": "报表生成并链接",
                        "builtin_icon": "table",
                        "action": "feature",
                        "callback": "OnReportWorkflow",
                    },
                ],
            },
        ],
    },
    {
        "type": "menu", "id": "menuOneClickConversion", "group": ("grpAction", "操作"),
        "label": "一键转换", "size": "large", "builtin_icon": "update",
        "children": [{"id": "btnTextExtractFilter", "label": "文本提取与过滤", "builtin_icon": "filter",
                      "action": "feature", "callback": "OnTextExtractFilter"},
                     {"id": "btnBatchInsertTrimDelete", "label": "批量插入与删截", "builtin_icon": "update",
                      "action": "feature", "callback": "OnBatchInsertTrimDelete"},
                     {"id": "btnWorksheetBatch", "label": "工作表批量操作", "builtin_icon": "table",
                      "action": "feature", "callback": "OnWorksheetBatch"}],
    },
    {
        "type": "menu", "id": "menuOneClickFormula", "group": ("grpAction", "操作"),
        "label": "一键公式", "size": "large", "builtin_icon": "formula",
        "children": [
            {
                "type": "menu", "id": "menuWrapFormula", "label": "进行公式封装",
                "builtin_icon": "formula",
                "children": [
                    {"id": "menuIFErrorWrap", "label": "IFERROR封装", "builtin_icon": "formula",
                     "action": "feature", "callback": "OnIFErrorWrap"},
                    {"id": "menuRoundWrap", "label": "ROUND封装", "builtin_icon": "formula",
                     "action": "feature", "callback": "OnRoundWrap"},
                    {"id": "btnWrapAbs", "label": "ABS封装", "builtin_icon": "formula",
                     "action": "feature", "callback": "OnWrapAbs"},
                    {"id": "btnCustomFunction", "label": "自定义函数", "builtin_icon": "formula",
                     "action": "feature", "callback": "OnCustomFunction"},
                ],
            },
            {"id": "btnUnwrapFormula", "label": "移除公式封装", "builtin_icon": "formula",
             "action": "feature", "callback": "OnUnwrapFormula"},
            {"id": "menuArithmetic", "label": "数值计算", "builtin_icon": "formula",
             "action": "feature", "callback": "OnArithmetic"},
            {"id": "btnReferenceStyleConversion", "label": "相对-绝对转换", "builtin_icon": "formula",
             "action": "feature", "callback": "OnReferenceStyleConversion"},
            {"type": "menu", "id": "menuFormulaValueConversion", "label": "公式-数值转换", "builtin_icon": "formula",
             "children": [
                 {"type": "menu", "id": "menuFormulaFormat", "label": "转公式格式", "builtin_icon": "formula",
                  "children": [
                      {"id": "btnFormulaAsText", "label": "转为公式文本", "builtin_icon": "formula", "action": "feature", "callback": "OnFormulaAsText"},
                      {"id": "btnRestoreTextFormula", "label": "还原文本公式", "builtin_icon": "formula", "action": "feature", "callback": "OnRestoreTextFormula"},
                  ]},
                 {"id": "btnResultAsText", "label": "转文本格式", "builtin_icon": "document", "action": "feature", "callback": "OnResultAsText"},
                 {"id": "btnValuesOnly", "label": "仅保留数值", "builtin_icon": "table", "action": "feature", "callback": "OnValuesOnly"},
             ]},
        ],
    },
    {'type': 'menu', 'id': 'menuFileOperations', 'group': ('grpAction', '操作'), 'label': '文件操作', 'size': 'large', 'builtin_icon': 'document', 'children': [{'type': 'menu', 'id': 'menuBatchProcessing', 'label': '批量处理', 'builtin_icon': 'document', 'children': [{'id': 'btnOrganizeFiles', 'label': '文件批量整理', 'builtin_icon': 'document', 'action': 'feature', 'callback': 'OnOrganizeFiles'}, {'id': 'btnRenameFiles', 'label': '文件批量命名', 'builtin_icon': 'document', 'action': 'feature', 'callback': 'OnRenameFiles'}, {'id': 'btnFileNames', 'label': '文件提取名称', 'builtin_icon': 'document', 'action': 'feature', 'callback': 'OnFileNames'}]}, {'type': 'menu', 'id': 'menuFileConversion', 'label': 'PDF 工具', 'builtin_icon': 'document', 'children': [{'id': 'btnCurrentPdf', 'label': '转为 PDF', 'builtin_icon': 'document', 'action': 'feature', 'callback': 'OnCurrentPdf'}, {'id': 'btnWatermarkPdf', 'label': '编辑 PDF', 'builtin_icon': 'document', 'action': 'feature', 'callback': 'OnWatermarkPdf'}]}]},
    {"id": "btnLinkAssistant", "group": ("grpAction", "操作"), "label": "链接助手", "size": "large", "builtin_icon": "link", "action": "feature", "callback": "OnLinkAssistant"},
    {"id": "menuWorkbookTools", "group": ("grpAction", "操作"), "type": "menu",
     "label": "簿表工具", "size": "large", "builtin_icon": "table", "children": [
        {"id": "btnGenerateDirectory", "label": "生成目录", "builtin_icon": "directory", "action": "feature",
         "callback": "OnGenerateDirectory"},
        {"id": "btnSaveSheetsAs", "label": "另存簿表", "builtin_icon": "table", "action": "feature",
         "callback": "OnSaveSheetsAs"},
        {"id": "btnRenameSheets", "label": "命名簿表", "builtin_icon": "table", "action": "feature",
         "callback": "OnRenameSheets"},
    ]},
]

# --- 操作完成后弹窗文案的自定义模板 ---
#   本项目（Excel-iterate）的追踪结果在 TrackerForm 弹窗里展示，
#   公式成功使用状态栏，异常/空选区使用 UiDialog；RESULT_TEMPLATES 保持空字典。
# Agent-Evo：网站名称、网址和顺序在此修改；叶子 id 对应专属回调。
CLOUD_APIS = [
    ("btnAgentBaidu", "百度智能云", "https://console.bce.baidu.com"),
    ("btnAgentAliyun", "阿里智能云", "https://home.console.aliyun.com/"),
]
AGENT_SITES_CHINA = [
    ("btnAgentWorkBuddy", "WorkBuddy", "https://copilot.tencent.com/work/"),
    ("btnAgentTrae", "TRAE", "https://www.trae.cn/"),
    ("btnAgentQoder", "Qoder", "https://qoder.com/"),
    ("btnAgentDeepSeek", "DeepSeek", "https://chat.deepseek.com/"),
    ("btnAgentDoubao", "豆包", "https://www.doubao.com/"),
    ("btnAgentKimi", "Kimi", "https://www.kimi.com/"),
]
AGENT_SITES_OVERSEAS = [
    ("btnAgentChatGPT", "ChatGPT", "https://chatgpt.com/"),
    ("btnAgentClaude", "Claude", "https://claude.ai/"),
    ("btnAgentGemini", "Gemini", "https://gemini.google.com/"),
]
RIBBON_ON_LOAD = "OnAgentRibbonLoad"
BUTTONS.append({"id": "btnAgentExtension", "group": ("grpExtension", "扩展"),
    "type": "toggleButton", "label": "Agent扩展", "size": "large",
    "action": "feature", "callback": "OnToggleAgentExtension",
    "get_pressed": "GetAgentExtensionPressed", "builtin_icon": "agent"})
BUTTONS.append({"id": "btnUpdateCheck", "group": ("grpExtension", "扩展"),
    "label": "检查更新", "size": "large", "builtin_icon": "update",
    "action": "feature", "callback": "OnCheckForUpdates"})
BUTTONS.append({"id": "btnAboutAuthor", "group": ("grpExtension", "扩展"),
    "label": "关于作者", "size": "large", "action": "url", "builtin_icon": "web",
    "url": "https://www.gyrsmsj.com"})
BUTTONS.append({"id": "btnAccountLogin", "group": ("grpExtension", "扩展"),
    "label": "登录账号", "size": "large", "builtin_icon": "agent",
    "action": "feature", "callback": "OnAccountLogin", "get_visible": "GetAccountLoginVisible"})
EXTRA_TABS = [{"id": "tabAgentEvo", "label": "Agent-Evo", "get_visible": "GetAgentTabVisible", "buttons": [
    {"id": "menuAgentApi", "group": ("grpAgentResources", "详情"), "type": "menu",
     "label": "调用API", "size": "large", "builtin_icon": "web", "children": [
        {"id": "menuAgentCloud", "type": "menu", "label": "智能云-API", "builtin_icon": "web", "children": [
            {"id": bid, "label": label, "action": "url", "url": url, "builtin_icon": "web"}
            for bid, label, url in CLOUD_APIS]},
        {"id": "menuAgentSites", "type": "menu", "label": "Agent-API", "builtin_icon": "agent", "children": [
            {"id": "menuAgentChina", "type": "menu", "label": "国内Agent", "builtin_icon": "agent", "children": [
                {"id": bid, "label": label, "action": "url", "url": url, "builtin_icon": "web"}
                for bid, label, url in AGENT_SITES_CHINA]},
            {"id": "menuAgentOverseas", "type": "menu", "label": "国外Agent", "builtin_icon": "agent", "children": [
                {"id": bid, "label": label, "action": "url", "url": url, "builtin_icon": "web"}
                for bid, label, url in AGENT_SITES_OVERSEAS]},
        ]},
    ]},
    {"id": "menuAgentWorkflow", "group": ("grpAgentResources", "详情"), "type": "menu",
     "label": "开发流程", "size": "large", "builtin_icon": "document", "children": [
        {"id": "btnAgentReadme", "label": "开发预览", "action": "feature", "callback": "OnOpenAgentReadme", "builtin_icon": "document"},
        {"id": "btnAgentUserGuide", "label": "用户预览", "action": "feature", "callback": "OnOpenAgentUserGuide", "builtin_icon": "document"},
        {"id": "btnAgentHome", "label": "XyCabin", "action": "feature", "callback": "OnAgentHome", "builtin_icon": "agent"},
    ]},
    {"id":"menuAgentCustomization","group":("grpAgentOperations","操作"),"type":"menu","label":"自定配置","size":"large","builtin_icon":"settings","children":[
        {"id":"btnAgentSort","label":"自定排序","action":"feature","callback":"OnAgentSort","builtin_icon":"settings"},
        {"id":"btnAgentNames","label":"自定名称","action":"feature","callback":"OnAgentNames","builtin_icon":"settings"},
        {"id":"btnAgentFormats","label":"自定格式","action":"feature","callback":"OnAgentFormats","builtin_icon":"settings"},
        {"id":"btnAgentDialogSizes","label":"交互弹窗","action":"feature","callback":"OnOpenAgentDialogSizes","builtin_icon":"settings"},
    ]},
    {"id":"menuAgentExperiments","group":("grpAgentOperations","操作"),"type":"menu","label":"实验计划","size":"large","builtin_icon":"settings","children":[
        {"id":"btnAgentOcrPlaceholder","label":"OCR识别","action":"feature","callback":"OnAgentOcrPlaceholder","builtin_icon":"document","enabled":False},
        {"id":"btnAgentRequirements","label":"需求记录","action":"feature","callback":"OnAgentRequirements","builtin_icon":"document"},
    ]},
    {"id": "btnFeedback", "group": ("grpAgentOperations", "操作"), "label": "问题反馈",
     "size": "large", "builtin_icon": "mail", "action": "url", "url": "https://wx.mail.qq.com",
     "screentip": "开发者邮箱：2783935558@qq.com；若有建议，欢迎来信"},
    {"id": "btnCurrentAccount", "group": ("grpAgentOperations", "操作"), "label": "当前账号",
     "size": "large", "builtin_icon": "agent", "action": "feature", "callback": "OnCurrentAccount",
     "get_visible": "GetCurrentAccountVisible", "get_screentip": "GetCurrentAccountTip"},
]}]

RESULT_TEMPLATES = {}

"""\r\n\r\n 换两次 → 中间空一行,用来分段
    \r\n    换一次 → 紧贴下一行,同一段内继续"""


# =============================================================================
#                        安 装 程 序 界 面 配 置 区
#           （Excel_Iterate_Setup.exe 的界面文字，与按钮配置互不影响）
# =============================================================================
#
# 这里的内容会被生成进 src\\installer\\InstallerText.g.cs，随后打包进安装器。
# 只改这里不用重编加载项 DLL，但安装器 exe 必须重新打包才会变
# （一键重建并打包.bat 会自动做；手动的话最后跑 python build_installer.py）。
#
#   INSTALLER_FEATURE_TEXT  点击顶部「功能说明」阅读的内容。留空即隐藏该入口。
#   INSTALLER_VERSION       版本号，必须是三段式数字，如 "1.0.1"
#                           （每段 0~65534；不许留空、不许写成四段或两段）
#                           ★ 全项目唯一的版本准绳：AssemblyInfo.cs 与 VSTO
#                             清单自动由 get_assembly_version() 补足底层四段
#                           ★ 版本规则（R-16）：每次修改交付默认递增 0.0.1，逢 9 进 1（如 1.0.9→1.1.0）。
#   INSTALLER_COPYRIGHT     顶部「功能说明」左侧的署名。留空即隐藏。
#   INSTALLER_VERSION_LINE_PREFIX  操作栏左侧版本号前的产品名，可留空。
#   示例  Excel-Iterate Version: 1.0.1
#
INSTALLER_FEATURE_TEXT = (
    "扩展：Agent扩展切换 Agent-Evo，提供 AI 网站与离线文档阅读。\n"
    "「追踪引用」解析公式逐项展开被引用单元格详情；\r\n"
    "「追踪从属」反向找出引用当前单元格的全部单元格；"
    "点击记录跳转并高亮闪烁。\r\n"
    "「一键公式」封装与计算；「筛选增强」列显示与快捷高筛；\r\n"
    "「链接助手」批量换链；「簿表工具」生成目录、另存工作表及批量命名。"
)

# -----------------------------------------------------------------------------
# 「跳转到API平台」弹窗选项（文件提取名称窗口的跳转按钮会读取这一份配置）
# -----------------------------------------------------------------------------
# 每一项 = (显示名称, 网址)；想加几个就加几个，顺序即弹窗里的排列顺序。
#
#   网址填完整地址 -> 点击后用系统默认浏览器打开；
#   网址留空 ""    -> 该选项显示为灰色、不可点击（占位，例如“未来计划”）。
#
#   例：下次想新增一个选项，直接在下面追加一行即可，无须改 C# 代码：
#       ("XX", "https://……"),
#
# 注意：改完要重跑 python C1-Exceliterate_Configure.py，再 python build.py 重新编译，
#       网址会生成进 src/addin/ApiPlatforms.g.cs 并随 DLL 一起签名打包。
API_PLATFORMS = [
    ("百度智能云", "https://cloud.baidu.com/product-s/qianfan_home"),
    ("阿里云平台", "https://www.aliyun.com/?spm=a2c4g.11174283.0.d_logo.5fb0215fSiDrJz"),
    ("未来计划", ""),
]
INSTALLER_VERSION = "1.2.3"

# --- 项目统一签名证书（指纹，不含私钥）---
# 两产品共用 C-00-Shared/signing/ 内的共享 PFX，主题 CN=Xymircai WPS Addins Dev。
# 常规重建复用此证书；缺失时由共享 PFX 自动导入当前用户\个人，再复检指纹、主题、有效期和私钥。
# 仍不按主题猜选、不自动创建证书、不静默更换发布者；清空 build 不会改变签名身份。
# 仅在明确轮换发布者证书时，同步更新此值、signing.json 与共享 PFX。
SIGNING_CERT_THUMBPRINT = "FED1CCCA99A0F4F4133216182723B2D3B3EC7814"  # 项目统一共享证书指纹
INSTALLER_COPYRIGHT = "Xymircai Initial Development"
INSTALLER_VERSION_LINE_PREFIX = "Excel-Iterate"

# --- 安装器窗口标题栏 / 顶部色带主标题 / 副标题（均可自定义） ---
#   INSTALLER_WINDOW_TITLE  窗口标题栏文字
#   INSTALLER_TITLE         顶部色带里的主标题（大字）
#   INSTALLER_SUBTITLE      顶部色带里的副标题（小字，主标题下方）
INSTALLER_WINDOW_TITLE = "Excel-Iterate - 安装程序"
INSTALLER_TITLE = "Excel-Iterate"
INSTALLER_SUBTITLE = "为数据开发而生"





# 公共生成逻辑使用隔离模块，导入配置时不生成文件、不写字节码缓存。
import importlib.util as _importlib
import os as _os
import sys as _sys
_old_bytecode = _sys.dont_write_bytecode
_sys.dont_write_bytecode = True
try:
    _spec = _importlib.spec_from_file_location("_wps_configure_core", _os.path.join(_os.path.dirname(__file__), "..", "AC-Original Code", "src", "configuration", "configure_core.py"))
    _core = _importlib.module_from_spec(_spec)
    _core.__dict__.update({k: v for k, v in globals().copy().items() if k.isupper()})
    _spec.loader.exec_module(_core)
    _core.bind(globals(), __file__)
finally:
    _sys.dont_write_bytecode = _old_bytecode
get_version = _core.get_version
get_assembly_version = _core.get_assembly_version
next_version = _core.next_version
sync_assembly_info = _core.sync_assembly_info
check_installer_version = _core.check_installer_version
main = _core.main
if __name__ == "__main__":
    main()

