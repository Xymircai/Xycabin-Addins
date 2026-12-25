**三项目档案与版本**

最后更新：2026-12-25 ｜ Excel-Iterate **1.1.9** ｜ WordUpdater **1.0.5** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。本轮 Excel-Iterate 版本为 1.1.9，WordUpdater 版本为 1.0.5。

## 1. 目录与阅读顺序

| 文档                                         | 内容                               |
| ------------------------------------------ | -------------------------------- |
| [B0-Entry.md](B0-Entry.md)                 | 入口与阅读顺序、项目关系、交付边界                |
| [A-UserGuide.md](A-UserGuide.md)           | 三产品使用说明                          |
| B1-Project-Files.md                        | 本章与三个项目档案：定位、版本摘要、命令按钮、源码地图、当前状态 |
| [B2-DevExperience.md](B2-DevExperience.md) | 共享开发经验与三个专属经验                    |
| [B3-Spec Coding.md（B3）](<B3-Spec Coding.md>) | 编码、构建、验证、交付及网站门禁                        |
| [B4-Code Index.md](<B4-Code Index.md>) | 两个加载项全部末级功能的目录树、入口、核心实现与共用依赖 |

Agent 修改后的正式成果生成入口、完整验证方式及交付证据要求，统一见 [B3 的 R-17](<B3-Spec Coding.md>)，交付前先核对该约定。

人工专项 H-01「冗余清理」与 H-02「代码优化」的触发条件见 B3。

## 2. 项目与交付物

| 项目            | 程序集           | 交付物                     |
| ------------- | ------------- | ----------------------- |
| Excel-Iterate | Excel_Iterate | Excel_Iterate_Setup.exe |
| WordUpdater   | WordUpdater   | WordUpdater_Setup.exe   |
| XyCabin       | —             | XyCabin.html            |

## 3. 源码与资源目录

三个项目统一为 `AA-Program`（配置器、启动器、正式产物）、`AB-Graphic`（界面截图、功能区图标、示意 SVG）、`AC-Original Code`（project.json、薄入口、加载与生成源码、工具、必要 lib 依赖及按菜单归档的功能源码）和 `AD-Temporary Space`（build、scr、缓存、日志及其他临时文件）。公共实现只在同级 `C-00-Shared` 维护。完整功能导航只在 [B4-Code Index](<B4-Code Index.md>) 维护。文档只在仓库根 `C-04-Devlog` 维护，项目内不再保留副本；后续新增文件必须先按 B3 的 R-02 分类归位并同步引用。

## 4. 项目状态维护

每次修改都以最新状态覆写各产品的接手摘要、交付回执和下一阶段目标。接手摘要按【现场基线】【目标与验收】【执行规范】【起手动作】四节组织，每个产品 600～1,000 字。只保留推进下一步所需的源码、配置和最新回执入口，把计数范围写进指标名。正式构建前固定接手正文，取得结果后按 R-17 回填本次实际构建项目的「最近十轮交付证据」。版本表按版本维护公开摘要。

# 二. Excel-Iterate 项目档案

## 1. 定位与输出

WPS表格VSTO加载项：引用/从属追踪、公式、筛选、链接、目录、文件整理/命名、文件名称/OCR、表头匹配合并及合并抵消。命名空间/程序集 `Excel_Iterate`，唯一安装器[AA-Program/Excel\_Iterate\_Setup.exe](../C-01-ExcelIterate/AA-Program/Excel_Iterate_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；AD-Temporary Space/build 是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.1.9，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

| 版本    | 重要变更                                                                                                                                                                                                 |
| ----- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 0.9.5 | 1. 首次提供WPS表格加载项，支持引用与从属追踪；2. 采用VSTO构建，提供单文件安装包。                                                                                                                                                      |
| 0.9.6 | 1. 完善引用与从属追踪；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。                                                                                                                                                   |
| 0.9.7 | 1. 新增公式封装与计算、筛选增强、链接助手和工作表目录；2. 改善选区兼容与目录显示；3. 新增Agent-Evo选项卡、离线文档预览及网站入口。                                                                                                                           |
| 0.9.8 | 1. 新增文件整理与清单改名、链接清单保存替换，支持取消还原与确认清理；2. 改善筛选与反馈；3. Agent-Evo提供离线文档及树形尺寸设置；4. XyCabin提供离线下载、音乐和独立音量。                                                                                                   |
| 0.9.9 | 1. 新增文件整理、OCR 清单、批量命名与合并抵消，改进追踪、预览和网格显示；2. 链接助手支持按来源断链和整簿恢复，允许替换到暂缺文件；3. 工作表批量操作支持预览、格式设置及撤销；4. 更新内嵌说明与开发文档。 |
| 1.0.0 | 1. 采用平面线条图标与蓝白界面，精简追踪窗口和底部操作栏，更新数值调节按钮，安装器采用绿白配色；2. 单体模板生成支持路径粘贴、参数聚焦，先去除 Excel 后缀再裁剪；3. 表头匹配更名为表头匹配合并；4. 批量复制数据、链接助手等显示任务进度，优化窗口响应；5. 检查更新显示两个版本的发布日期。 |
| 1.0.1 | 1. PDF 工具升级雾蓝极简玻璃页签与滑动开关，精简工具栏与说明小字，支持输出目录浏览及三层转换回落；2. 按列筛选打开默认全未勾选并删恢复原勾选，支持批量读写提速、包含匹配与搜索态应用，修复高缩放截断；3. 检查更新默认启动自动检查，支持右下角通知、图标红点与跳过版本。 |
| 1.0.2 | 1. PDF 后台转换器改以无窗口模式编译，遇 WPS 子进程策略拦截时直接静默切换隔离域，消除转换时弹出黑框终端；2. 「打开输出目录」改用系统外壳 RPC/COM 打开资源管理器，修复 WPS 内点击报拒绝访问。 |
| 1.0.3 | 1. 修复「追踪从属」在扫描启动时因未对已精简的刷新按钮判空导致的空引用异常（扫描出错），并补充空表安全跳过与地址/表名大小写无关匹配。 |
| 1.0.4 | 1. 新增「簿表工具」，集中生成目录，并支持按勾选或表名字段复制工作表、按旧表名批量改名并保存；2. 「问题反馈」移至 Agent-Evo 且更新提示，扩展中新增「关于作者」。 |
| 1.0.5 | 1. 「命名簿表」预览前三列只读，点击「新工作表名」单元格一次即可输入；2. 问题反馈悬停提示使用指定邮箱文案。 |
| 1.0.6 | 1. PDF 工具「添加水印」新增水印设置与实时预览，可调字号、颜色、旋转、不透明度、对齐偏移和应用页范围；2. PDF 输出设置改为圆角卡片，移除「保留来源子目录结构」选项并固定保留。 |
| 1.0.7 | 1. 往来抵消新增可选列角色「层级结构」，按有下级的合并主体分别生成差异表与结果表并另存为新工作簿；2. 一键转换全系列、批量插入与删截、工作表批量操作及链接路径清单取消 10 万格上限，改为分块读写。 |
| 1.0.8 | 1. 合并抵消移除「条件值」输入，映射「参与抵消条件列」后仅列值为「是」、「Y」或「1」（忽略大小写与首尾空格）的行参与，空白及其他值不参与；2. 未映射条件列时仍全部参与。 |
| 1.0.9 | 1. 重构往来抵消层级模型：层级结构改为数字段路径（01-、02-01-），核算主体为真实公司，按 -01- 母公司与至少两家成员识别合并报表，逐层嵌套生成 00-、02-、02-01- 差异/结果表；2. 报表名仅作显示/校验，误用于主体或客商时阻断。 |
| 1.1.0 | 1. 取消功能区按钮的悬停说明浮窗，悬停时不再弹出提示；2. 「问题反馈」悬停仅显示加粗标题「开发者邮箱：2783935558@qq.com；若有建议，欢迎来信」。 |
| 1.1.1 | 1. 往来抵消层级结构支持开头任意非数字前缀（如 ！02-01-），同一来源表须统一，前缀仅保留到工作表名（如 ！00-往来抵消差异/结果）而不改变层级归属与报表显示名；2. 新增往来抵消可选列角色「合并抵消金额」，按同主体内部抵消、净额法跨主体抵消与源行顺序逐行分摊并回写来源表、自动保存，写入前备份，取消或失败可还原。 |
| 1.1.2 | 1. 往来抵消差异/结果表列宽按合计行、表头及全部数据行的最宽显示内容自适应，首行合计长数字不再显示为 #####；2. 修正关闭首行合计或自定义起始行时合计行范围推断。 |
| 1.1.3 | 1. 层级结构模式新增七表输出：集团往来差异汇总表覆盖全部原始主体，00 根仅统计跨第一层组原始主体往来，01/02 等分组按最近共同父分组的组内往来抵消，有下级时禁止同层主体存在；2. 合并抵消金额 E 列按最近共同父分组逐行回写，非层级模式不变。 |
| 1.1.4 | 1. 往来抵消全部输出（含层级结果/差异表与集团往来差异汇总表）表头及非金额列居中，金额列保留会计格式；2. 合并抵消弹窗写入空行默认 1 行，表头行默认 2。 |
| 1.1.5 | 1. 批量复制数据「方式」表头新增批量下拉框，可一次设置全部映射的写入方式，逐行重算行仍限两种数值方式；2. 粘贴链接预检与执行改为整块读写并保留逐格回退，显著缩短大数据量等待。 |
| 1.1.6 | 1. 批量复制数据全方式预检及粘贴链接/只写数值/只写公式执行提速（未加密 xlsx/xlsm 走 OOXML 预检与缓存、分块读写及落盘核验）；2. 「预检与预览」更名为「开始预检」，其左侧新增「停止操作」按钮；执行进度按映射逐格推进并采用启动前固定预估耗时。 |
| 1.1.7 | 1. 批量复制数据更新目标原文件执行结束后，由用户自行选择是否保存更新前的目标工作簿备份：选择“确定”可指定电脑中的保存文件夹并保留还原能力，选择“取消”立即彻底删除全部临时备份与备份目录且无任何残留。 |
| 1.1.8 | 1. 往来抵消新增可选列角色「客商主体层级」，原「层级结构」更名为「核算主体层级」，任一层级列即进入层级模式并统一汇总主体层级；2. 支持单边余额省略对手方零金额行时补全层级，层级列留空/格式错误按行阻断、跨列冲突阻断。 |
| 1.1.9 | 1. 修复「检查更新」当前版本和最新版本发布日期显示「未提供」的问题，支持按版本显示网站上传时间并精确到秒；2. 保留旧版本日期回退。 |


## 3. 当前命令按钮概览

本表以配置器 BUTTONS 与 EXTRA_TABS 为准，保留顶层功能概览。逐项源码路径、回调与共用依赖统一见 [B4-Code Index](<B4-Code Index.md>)；Agent-Evo 默认隐藏，显示名称和排序可由用户自定。

| 命令按钮 | 选项卡与分组 | 子选项 | 功能摘要 |
| --- | --- | --- | --- |
| 追踪引用 | Excel-Iterate·数据 | — | 解析当前单元格公式，逐项展开被引用单元格的详情；错误行红字，选中后可「显示错误来源」回溯定位源头格并跳转 |
| 追踪从属 | Excel-Iterate·数据 | — | 遍历所有已打开工作簿，找出哪些单元格的公式引用了当前单元格 |
| 筛选增强 | Excel-Iterate·数据 | 按列筛选、快捷高筛 | 按指定列范围与表头行默认包含或切换精确匹配搜索，搜索状态下应用仅保留当前命中勾选列 |
| 审计工具箱 | Excel-Iterate·数据 | 批量复制数据、批量生成过程表、表头匹配合并、合并抵消（往来抵消、收入成本抵消） | 按表头列名批量匹配多个工作簿，把列数据合并到目标工作簿；往来抵消按列映射生成抵消分录，收入成本抵消按三维聚合生成矩阵式底稿（借贷恒等式保证平衡），两者均写入前备份、可一键还原 |
| 一键转换 | Excel-Iterate·操作 | 文本提取与过滤、批量插入与删截、工作表批量操作 | 转换选区内容，预览并替换同名表的文字或底层数值，批量设置格式。 |
| 一键公式 | Excel-Iterate·操作 | 进行公式封装（IFERROR、ROUND、ABS、自定义函数）、移除公式封装、数值计算、相对-绝对转换、公式-数值转换 | 在预填参数或确认窗口应用，可撤销最新对应批次。 |
| 文件操作 | Excel-Iterate·操作 | 批量处理（文件批量整理、文件批量命名、文件提取名称）、PDF 工具（转为 PDF、编辑 PDF） | 文件批量整理（支持分类、去重、按类型及按工作表单元格名称仅保留/仅删除）、命名、名称提取；当前文档或批量转 PDF，以及 PDF 水印、拆分和合并。 |
| 链接助手 | Excel-Iterate·操作 | — | 扫描普通及名称外链、工作表文件超链接和本簿跳转，按行替换或断开。工作表超链接支持相对路径和本簿工作表定位，D 列提示填写方式。支持从「单元格路径清单」逐格读取并去重。全部成功或回退成功后将临时文件送入回收站。自动回退失败时保留最新一代执行前 .xlsx 副本与本批日志 |
| 簿表工具 | Excel-Iterate·操作 | 生成目录、另存簿表、命名簿表 | 生成工作表跳转目录；按勾选或表名字段复制到新簿；按旧表名批量改名并保存 |
| Agent扩展 | Excel-Iterate·扩展 | — | 显示或隐藏 Agent-Evo 选项卡（开关，按用户记住选择） |
| 检查更新 | Excel-Iterate·扩展 | — | 检查官网版本清单并按版本显示发布时间（精确到秒），可跳转下载页或开启启动时自动检查 |
| 关于作者 | Excel-Iterate·扩展 | — | 使用默认浏览器打开作者网站 |
| 调用API | Agent-Evo·详情 | 智能云-API（百度智能云、阿里智能云）、Agent-API（国内Agent（WorkBuddy、TRAE、Qoder、DeepSeek、豆包、Kimi）、国外Agent（ChatGPT、Claude、Gemini）） | 四级嵌套菜单，打开对应云控制台或 AI 网站（无 screentip，url 按钮） |
| 开发流程 | Agent-Evo·详情 | 开发预览、用户预览、XyCabin | 打开内嵌开发/用户文档与网站首页 |
| 自定配置 | Agent-Evo·操作 | 自定排序、自定名称、自定格式、交互弹窗 | Agent 弹窗的自定义项 |
| 实验计划 | Agent-Evo·操作 | OCR识别、需求记录 | 实验性功能入口 |
| 问题反馈 | Agent-Evo·操作 | — | 实验计划右侧，打开 QQ 邮箱网页版 |

## 4. 源码地图与运行入口

| 子系统 | 位置与入口 |
| --- | --- |
| 功能实现 | AC-Original Code；完整定位见 [B4-Code Index](<B4-Code Index.md>)，机器映射在 project.json 的 features |
| 加载与生成 | AC-Original Code/src/addin 的 ThisAddIn、Connect、AssemblyInfo 及生成文件；AA-Program 配置器和 AC-Original Code/src/configuration |
| 跨产品共用 | C-00-Shared；产品只保留功能薄入口，经 @shared/ 直接编译引用共用实现 |
| 构建与验证 | AC-Original Code 下的构建薄入口及 src/installer、src/pdf、src/tools、src/testharness；父目录 verify_shared.py |
| 依赖与证据 | AC-Original Code/lib 为必要编译依赖；AD-Temporary Space/build 为中间物、候选包、缓存与验证证据 |

批量复制数据在 `Data/AuditToolbox/DataMigration/` 下，支持源、目标从文件管理器或工作表路径清单导入，按位置配对并显示清单异常。批量生成过程表在 `Data/AuditToolbox/BatchProcessSheets/` 下，分为四项报表生成子功能及独立的三步报表生成并链接流程。检查更新入口位于两产品各自的 `Extensions/UpdateCheck/`，核心实现与探针由 `C-00-Shared` 统一提供；链接助手位于 `Operations/LinkAssistant/`。以上产品路径均相对于 `C-01-ExcelIterate/AC-Original Code/ExcelIterate/`。七个 Excel 专属任务窗口共用 `_Shared/ExcelTaskUi.cs` 的蓝白基础样式与布局辅助方法。


单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python "AC-Original Code/rebuild.py" --background --mode full，再运行 python "AC-Original Code/validate.py" --background --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"。候选包使用 --installer-output 写入 AD-Temporary Space/build，并通过 validate.py 的 --installer 指定。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

Excel-Iterate 1.1.9 以 1.1.8 交付为基础，交付物为 `AA-Program/Excel_Iterate_Setup.exe`。本轮修复「检查更新」日期均显示「未提供」：共享 `UpdateCheckClient` 读取秒级 `published_at` 与逐版本 `releases`，`UpdateCheckForm` 分别显示当前和最新版本时间；网站发布时保存真实上传/同步时间，旧客户端继续使用 `published_on`。已有硬编码日期和只有日期的历史数据继续回退。WordUpdater 共用实现并同步交付 1.0.5；既有表格业务不变。

#### b. 【目标与验收】

运行共享 `UpdateCheckProbe`，核对带 `+08:00` 偏移的秒级时间、当前版本落后于最新版本时的历史匹配、旧 `published_on` 与硬编码日期回退、非法字段和预览行为。窗口在默认/最小尺寸及既定 DPI 下完整显示 `yyyy/M/d HH:mm:ss`，不裁切。网站分别验证本地上传、Release 同步、版本 PATCH 继承附件时间及普通内容编辑不伪造新发布时间；部署后在 Excel-Iterate 实机核对当前=最新与当前<最新两种场景。

#### c. 【执行规范】

共享实现仅修改 `C-00-Shared/src/addin/UpdateCheckClient.cs`、`UpdateCheckForm.cs` 与 `src/testharness/UpdateCheckProbe.cs`；网站修改 `release_assets.py`、`file_manifest.py` 和对应测试。按 R-16 同步 C1/C3 配置器（1.1.9）、B1 版本表/接手摘要与 A-UserGuide；功能目录和 B4/project.json 映射不变。按 R-17 使用网站联合 BAT 的完整模式重建两产品，核对 G-11/G-12、G-14/G-15 与 G-23，随后回填实际证据并运行 `verify_devlog`。

#### d. 【起手动作】

先读 B0、B3 和最新回执，对照 B4 核对共享实现；运行两产品 `UpdateCheckProbe` 及网站发布时间测试，计数以实际输出为准。取得本地清单后分别核对 Excel 与 Word 的最新/当前版本时间，再安装本轮正式包检查真实 WPS 弹窗；旧版本只有日期或没有可靠时间时不得伪造秒数。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 23 日 · Excel-Iterate 1.1.9 检查更新按版本显示秒级发布时间**

按 R-16 将 Excel-Iterate 从 1.1.8 递增至 1.1.9，共享修改只位于 `C-00-Shared`：清单保留旧 `published_on`，新增带偏移的 `published_at` 与逐版本 `releases`；当前安装版本按版本号读取历史时间，精确时间显示为 `yyyy/M/d HH:mm:ss`，旧数据仍回退到日期或“未提供”。网站端复用现有发布记录，不新增数据库表。

联合完整构建运行标识为 `a424e37dfb0f4a34b423292ac9bb35fd`，18 个构建关口全部通过；G-11/G-12/G-13 通过，G-12 保留既有前台窗口验收项。独立 G-23 运行标识为 `99f847d34d7c4617849512e456b5b7f5`，退出码 0。最终 `UpdateCheckProbe` 在 Excel-Iterate 与 WordUpdater 均为 182 项通过，覆盖当前版本 `1.1.8.0` 显示 `2026/12/23 00:56:01`、最新版本显示另一秒级时间、历史版本匹配、非法字段回退及最小窗口不裁切。

`AA-Program/Excel_Iterate_Setup.exe` 为 8178176 字节，SHA-256 为 `C9F5749AE4331A1A69E0749D87F4FE1A3AB5A34B4C846D7C168A37CDCEBE49F2`。未自动安装或连接真实 WPS；安装 1.1.9 后在当前=最新和当前<最新两种场景核对真实弹窗，仍列为现场验收。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [G-11 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-11.log>) · [G-12 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-12.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/99f847d34d7c4617849512e456b5b7f5/closing/G-23.log>)

**第 2 轮 · 12 月 23 日 · Excel-Iterate 1.1.8 往来抵消新增客商主体层级**

基于 1.1.7 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.8，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 二.5 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`（安装器提示输入 N），北京时间 00:46:05 至 00:52:03，退出码 0。G-11 重建（132.1 秒）与 G-12 后台验证（225.9 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `6de71a9235ca4d4bbf223ba7bd631b6b`、`1dd250f9a02941b2a5d8a9c71ccff2a5`。`AA-Program/Excel_Iterate_Setup.exe` 为 8174592 字节，SHA-256 为 `51E23A9537893F934E8ECEB4D46FF8589278B4534A9B5DB9D60913FE27CB0B95`。

变更：往来抵消层级角色原「层级结构」更名为「核算主体层级」，新增可选「客商主体层级」（本行对方单位/客商层级）；表头含「层级」且同时含「客商」「客户」「对方」自动猜为客商主体层级，其余含「层级」猜为核算主体层级（旧表头「层级结构」仍兼容），映射任一列即进入层级模式。`EliminationDiffBuilder` 新增共用 `HierarchyCollector` 供 `BuildScopes` 与 `ComputeHierarchyRowOffsets` 使用，逐行解析两个已映射层级列，留空/非法按行阻断，同一主体跨列编码不一致、跨列前缀不一致、同路径重复用于不同主体均阻断，解析结果统一汇入 `byEntity`；对手方零金额行被源表省略时（如 A1→A4 应收、A1→A5 其他应收无对手方应付行）可由客商主体层级补全层级，不再报缺少 A4/A5 层级编码并正常生成集团往来差异汇总表、各作用域结果/差异表与合并抵消金额回写；非层级模式与收入成本抵消不变。

定向复测：`EliminationProbe` 298 项（新增客商主体层级单边场景、仅映射客商层级、逐行留空、跨列冲突/前缀/重复断言）、`RuntimeQualityProbe` 67 项、`DisciplineProbe` 48 项、`DataMigrationProbe` 510 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装 1.1.8 后在源表增加「客商主体层级」列并按逐行必填填写后执行层级往来抵消，核对 A4/A5 不再阻断、汇总/结果/差异表及合并抵消金额回写/取消还原，并补测层级留空与冲突阻断待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/6de71a9235ca4d4bbf223ba7bd631b6b/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/1dd250f9a02941b2a5d8a9c71ccff2a5/validation/G-12.log)

**第 3 轮 · 12 月 22 日 · Excel-Iterate 1.1.7 批量复制数据备份提示文案调整**

基于 1.1.7 交付与本地修改（按用户要求保持 Excel-Iterate 为 1.1.7 不递增版本，同步更新 C1/C3 版本摘要、B1 接手摘要与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 01:15:18 至 01:17:26，退出码 0；后台验证 01:17:31 至 01:20:50，退出码 0。G-11 重建（128.2 秒）与 G-12 后台验证（199.3 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `a1b9978c808a4321b46bb49794f8770d`、`0f9782e6a1b54fb4aa34df9fad199b9f`。`AA-Program/Excel_Iterate_Setup.exe` 为 8126976 字节，SHA-256 为 `047E987B7EA636ECE78DDCCE59BE7768F146722299ADD44AB39307206AD81BD6`。

变更：批量复制数据执行结束后「保存目标工作簿备份」提示框（`DataMigrationForm.HandlePostExecuteBackups` 的 `UiDialog.Show` 正文）将两条备份选择说明中的“是”“否”分别改为“确定”“取消”，弹窗标题、按钮与选“确定”保存到自选目录、选“取消”彻底删除临时备份的行为不变；`A-UserGuide` 同步更新为选“确定”/“取消”；B1 与 C3 的 1.1.7 版本摘要同步为“确定”“取消”表述。

定向复测：`DataMigrationProbe` 510 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项、`SourceLayoutProbe` 29 项、`window_thread_probe` 模态边界检查及清单双签名与五载荷核对均通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.7 后核对批量复制数据完成弹窗正文为“确定”“取消”选择说明，并复测选“确定”保存备份（含跨盘符还原与清除备份）及选“取消”彻底清除零残留待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/a1b9978c808a4321b46bb49794f8770d/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/0f9782e6a1b54fb4aa34df9fad199b9f/validation/G-12.log)

**第 4 轮 · 12 月 22 日 · Excel-Iterate 1.1.7 批量复制数据执行结束后自主选择保存或彻底清除备份**

基于 1.1.6 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.7，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 二.6 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 00:44:35 至 00:45:54，退出码 0；后台验证 00:45:55 至 00:49:53，退出码 0。G-11 重建（79.3 秒）与 G-12 后台验证（238.3 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `32f99f213b8445018f07188e5f00b20b`、`5533b985b7ba4634a98b9fe36b04ba09`。`AA-Program/Excel_Iterate_Setup.exe` 为 8126976 字节，SHA-256 为 `2948F2D8C10B6D8B4939C59059A5B641EA29641682439C0F16AF1F3B65D060DD`。

变更：批量复制数据（`MigrationOutputTransaction.cs`、`DataMigrationForm.cs`、`Connect.DataMigration.Entry.cs`、`MigrationPresets.cs`）在勾选「更新目标原文件（完成后可选备份）」执行结束后新增备份去向选择流程（`DataMigrationForm.HandlePostExecuteBackups`）：提交阶段仍先经 `MigrationOutputTransaction.Commit` 原子替换并暂存原文件保障故障安全；全部写入提交并刷新进度条至 100% 后，通过隔离 STA 线程 `UiDialog.Show` 询问是否保存更新前备份——选「是」通过 `HostDialogService.Folder` 选定本机任意路径，调用 `MigrationOutputTransaction.RelocateBackups` 复制并校验 SHA-256（同名自动编号避让且永不覆盖目标原文件），全部成功后自动删除原临时 `复制备份` 目录、更新 `target.Backup` 并登记还原点（若取消目录选择则重新询问是否保存，保存失败保留临时备份并允许重试）；选「否」立即调用 `MigrationOutputTransaction.DeleteBackups` 彻底删除全部临时备份文件与空 `复制备份` 目录且不留任何残留。同步升级 `MigrationOutputTransaction.Restore` 支持跨盘符（如目标在 C 盘、备份在 D 盘）经目标同卷临时替换并校验回写备份目录；加固 `DeleteBackups` 仅清理自有 `复制备份`/`迁移备份` 空目录而永不删除用户自选文件夹。`DataMigrationProbe` 在 `TransactionChecks` 新增 5 项断言覆盖取消目录重询、选否零残留、选是迁移避让碰撞、保存到目标同目录防覆盖、自选目录还原与清除不删用户目录；`DataMigrationLiveProbe` 接入 `BackupChoiceOverride`。

定向复测：`DataMigrationProbe` 510 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项、`SourceLayoutProbe` 29 项、`window_thread_probe` 模态边界检查及清单双签名与五载荷核对均通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.7 后复测批量复制数据执行结束弹窗选「是」指定本机路径保存备份（含跨盘符还原与清除备份）及选「否」彻底清除零残留待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/32f99f213b8445018f07188e5f00b20b/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/5533b985b7ba4634a98b9fe36b04ba09/validation/G-12.log)

**第 5 轮 · 12 月 21 日 · Excel-Iterate 1.1.6 批量复制数据全方式预检与分块执行提速、停止操作按钮与逐映射进度条**

基于 1.1.5 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.6，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 6.9/6.10 与 A-UserGuide，登记 `project.json` 并运行 `feature_index.py --write` 同步 B4；按要求保持 1.1.6 合并完成现场核验修复、进度条逐映射推进与固定预估、「开始预检」更名及全六方式提速；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 22:26:20 至 22:28:17，退出码 0；后台验证 22:28:17 至 22:32:16，退出码 0。G-11 重建（116.2 秒）与 G-12 后台验证（238.8 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `2c01101357244b5aa6a8e928f500b192`、`56106947ddef4289b115491ac6caaeaf`。`AA-Program/Excel_Iterate_Setup.exe` 为 8111104 字节，SHA-256 为 `A5EC2DF8082CBAC3DA3D5AD2FB095984BF5CC474CABC62B44EF76510B53D980B`。

变更：批量复制数据新增 `MigrationPackageRead.cs`，针对未加密 `.xlsx`/`.xlsm` 为全六种方式提供 OOXML 目标缓存预检（含 `SheetNames`/`DefinedNames`/`ExternalLinkSet`/`styles.xml` `@` 文本格偏移及 `customHeight="1"` 行高过滤），独立预检（`PreviewOnly=true`）下「粘贴链接」「只写数值」「数值+格式」「只写格式」经 `MigrationBackgroundSession.RunManaged` 免启动后台 WPS，「公式+格式」预检跳过无用逐格样式采集；执行阶段「粘贴链接」「只写数值」「只写公式」统一支持 512 行分块整块写入（`WriteLinkChunk`/`WriteContentChunk`，非粘贴链接写前整块 `ClearContents`、单格 1×1 直写与 `NeedsCellTextGuard` 保护 `=普通文本`/前导零字符串）与整块重开核验（`VerifyLinkBlock`），「粘贴链接」在关闭态 `stage` 优先执行 `VerifySavedPasteLinks` 包级全量核验，回退 COM 重开时经 `VerifySavedNamesAndLinks` 保持 OOXML 对 OOXML 同源校验名称与外链（规避 `_xlnm._FilterDatabase` 前缀差异）。同步修复 `MigrationRangeRead.cs` 相邻合并区、行高二分、列优先 `@` 探测与取消穿透。`DataMigrationForm.cs` 将原「预检与预览」更名为「开始预检」并在其左侧新增淡红警示「停止操作」按钮（`migrationStop`，空闲禁用、运行中启用、点击不关窗，后台 WPS 取消宽限 2 秒）；批量执行 `WriteGroup` 每完成一个映射写入置为 `已写入` 并立即刷新进度条，使进度条每完成一个映射推进一格（写入全部完成后在保存与核验阶段保持 95%，提交完成后到 100%），并在启动前固定计算并展示预估总耗时（`EstimatePrecheckMilliseconds` / `EstimateMilliseconds`），执行期间不再频繁变动「预计剩余」。`DataMigrationProbe` 扩充 `RunProgressChecks`、`PackagePasteLinkChecks` 与 `StopButtonChecks`；`DataMigrationLiveProbe` 同步按钮名与 `--links` 用例。

定向复测：`DataMigrationProbe` 505 项（`--render` 513 项）、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项及 `SourceLayoutProbe` 29 项均通过；清单双签名与五载荷核对通过。此前已以 5 份桌面真实审计工作簿及现场 WPS 实机保存的 122052 格 `stage` 副本验证纯 OOXML 预检 231–393 毫秒、全量落盘核验 `VerifySavedPasteLinks` 245 毫秒一次性通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.6 后复测「开始预检」按钮、逐映射推进的进度条与固定启动前预估耗时、多方式提速及运行中点击「停止操作」响应待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/2c01101357244b5aa6a8e928f500b192/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/56106947ddef4289b115491ac6caaeaf/validation/G-12.log)

**第 6 轮 · 12 月 21 日 · Excel-Iterate 1.1.5 批量复制数据粘贴链接整块读写与方式表头批量下拉**

基于 1.1.4 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.5，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 6.2/6.9/6.10 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。因 BAT 末尾含交互暂停，按 R-17 直接运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 14:32:57 至 14:35:01，退出码 0；后台验证 14:35:09 至 14:40:15，退出码 0。G-11 重建（123.8 秒）与 G-12 后台验证（305.8 秒，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `19796817565d49e3ba332c73c0271b8a`、`b335e86d0b11427ead63f040c63b3833`。`AA-Program/Excel_Iterate_Setup.exe` 为 8027648 字节，SHA-256 为 `D6B3DF7B21C9B2618D549D8408EF515CC892E522540E2B23807CA582B8E4516E`。

变更：批量复制数据「方式」表头右侧新增与行内胶囊同风格的批量下拉（共同方式显示该方式，混合显示「批量选择」；六项菜单按现有顺序、共同方式勾选、无行可接受的方式禁用），`BatchModeSelected` 一次作用于全部映射行（含未启用行），逐行重算行遇非数值方式保持不变并在状态栏说明，仅实际变更才使预检失效，`batchRevision` 拒绝陈旧提交，翻页/缩放/滚动/只读关闭菜单。新增 `MigrationRangeRead.cs`（`MigrationRangeReader`）：`Value2`/`Formula2` 矩阵兼容标量、一维与 1 起始二维，公式按数组元素以 `=` 开头判定并对 `Value2` 同为 `=` 开头的格单格 `HasFormula` 确认以排除 `=普通文本` 文本常量，`MergeCells` 三态递归定位合并区并保留切断报错，行高列宽按首列/首行单格读，`NumberFormat` 三态递归定位 `@` 格；源仅非格式方式整块读取，目标预检全部方式整块读取，粘贴链接按 512 行且不超过 16384 格分块 `AssignFormula(range, LinkMatrix)` 写入、合并前清空从属格，重开核验整块比对公式/空值/合并/行高列宽，不符格先 `VerifyCell` 单格复核；粘贴链接在源/目标外链不可达时仍走整块路径：预检改用合并布局 + `WorksheetFunction.CountA`（源按合并从属区行段扣减）与 `SpecialCells(xlCellTypeFormulas)`（失败退回公式矩阵）计数，目标用 CountA 计覆盖数，写入与核验不受外链健康限制；非粘贴方式外链不健康回退逐格；其他异常宿主返回回退逐格，整块写入失败块退回逐格，多列 `HasArray` 返回 DBNull 时逐列按单列 bool 检查，`EstimateMilliseconds` 为逐格成本加保守下限。`DataMigrationProbe` 新增 `BulkReadChecks`（六种方式整块与强制逐格预览逐项一致、矩阵形态、合并、文本常量、数组、格式、外链不可达时的粘贴链接计数与写入、写入/核验故障注入、24×12 范围级调用次数）与 `BatchModeChecks`（表头胶囊几何 100%/150%、共同/混合/只读、批量应用、逐行重算限制、预检失效、陈旧提交），并扩展 `Render` 输出表头胶囊截图；`DataMigrationLiveProbe` 新增 `--links` 7×21×1453 实机场景。

定向复测：`DataMigrationProbe` 465 项（`--render` 473 项）、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12422 项及 `SourceLayoutProbe` 29 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下 7×21×1453 粘贴链接整块预检/执行耗时与链接/合并/格式结果、表头批量下拉点击交互与逐行重算限制待现场验收（可运行 `DataMigrationLiveProbe --links` 并用用户桌面预设复测）。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/19796817565d49e3ba332c73c0271b8a/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/b335e86d0b11427ead63f040c63b3833/validation/G-12.log)

**第 7 轮 · 12 月 20 日 · Excel-Iterate 1.1.4 往来抵消输出居中与合并抵消默认值**

基于 1.1.3 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.4，同步 C1/C3 配置器、B1 版本表、B2、B3 R-28 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`（安装器提示输入 N），北京时间 23:19:48 至 23:25:58，退出码 0。G-11 重建（203.2 秒）与 G-12 后台验证（165.8 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `a20df53526fb49a8a01f33103935afc0`、`bea73b0ca73444fa8a6266344dcd4653`。`AA-Program/Excel_Iterate_Setup.exe` 为 7966208 字节，SHA-256 为 `2DF9CF41238CB964463A186E4634EEC2469B87A9717B03108941A398482122E6`。

变更：往来抵消全部输出（非层级「往来抵消差异/结果」、层级各作用域结果/差异表及「集团往来差异汇总表」）的表头与全部非金额数据列水平、垂直居中，金额列保留会计格式与右对齐；`EliminationHost` 新增矩阵/差异表居中列与差异表行跨度 `DiffDataRowSpan`，`FinishMatrixOutput` 收尾按单元格或合并区逐格重设表头居中，修正 WPS 下纵向合并表头靠左；`Connect.Elimination` 非层级差异/结果表、层级作用域与汇总表均接入，去掉差异表格式行数重复计入组间空行，收入成本结果表继续仅备注、调整事项、会计科目列居中。合并抵消弹窗「写入空行」默认由 0 改为 1（往来抵消与收入成本抵消共用），表头行保持默认 2，`EliminationRequest` 默认值同步。

定向复测：`EliminationProbe` 286 项（新增居中列 0-5/14 与固定五列、GroupGap=1 空行跨度断言）、`RuntimeQualityProbe` 67 项（新增弹窗默认表头行 2 与写入空行 1 断言）、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下弹窗默认值、往来抵消各表表头与非金额列居中、金额列右对齐、组间 1 行空行及取消还原待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · G-11/G-12 历史日志未随当前工作区保留

**第 8 轮 · 12 月 20 日 · Excel-Iterate 1.1.3 往来抵消分层模型重构与七表输出**

基于 1.1.2 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.3，同步 C1/C3 配置器、B1 版本表与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 21:26:13 至 21:31:24，退出码 0。G-11 重建（184.5 秒）与 G-12 后台验证（124.8 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `ed35e79f4e434b31819a0f2c92f5cf5e`、`49c24b6f7ce740869cd7e9e4da78af08`。`AA-Program/Excel_Iterate_Setup.exe` 为 7963136 字节，SHA-256 为 `8719ABAFEBC3948B45153B02B013CA5E4FBB7B643583B0384C5755F3801251D4`。

变更：往来抵消层级结构改为虚拟分组树，**有下级时同层编码仅作合并范围编码、不得再有同层主体行，只有无下级时该层才可为叶子主体**；根 `00-` 只需至少两个第一层分支，不再要求 `01-` 母公司实体。层级输出改为七表：首张 `集团往来差异汇总表` 对全部有效原始主体两两组合只出差异表，随后各作用域按 `结果` 先于 `差异` 输出（如 `！00-往来抵消结果`、`！00-往来抵消差异`、`！01-...`、`！02-...`）。每条往来按主体与对方的最近共同父分组（LCP）归属且只抵消一次：`！00` 仅统计跨第一层组的原始主体行并保留原始公司名称（样例 9 公司对/27 差异行/18 结果行），`！01` 组内 3 对/9 行/6 行，`！02` 组内 6 对/18 行/12 行，汇总表 18 对/54 行；深层如 `01-01-01` 与 `01-01-02` 归 `01-01`，与 `01-02` 归 `01`，跨顶层归 `00`。来源表「合并抵消金额」E 列新增 `ComputeHierarchyRowOffsets` 按相同 LCP 分组逐行回写（样例 E2=1000、E3=200、E4=800、E21=100、E22=30、E23=70，条件否 0；非层级旧 `ComputeRowOffsets` 回归不变），确认框/预览/日志同步七表与汇总表数量，原备份/自动保存/取消还原/冲突校验保留。

定向复测：`EliminationProbe` 283 项（更新为新七表/LCP/存在性规则/E 分层回写及旧口径回归断言）、`RuntimeQualityProbe` 66 项、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；更新后的 `AD-Temporary Space/测试工作簿/往来抵消_层级结构测试.xlsx`（新样例 `！01-01~03`/`！02-01~04`/`！03-`/`！04-`）经生产 DLL 8 项端到端断言通过，清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下七表输出顺序/名称、00 跨组与 01/02 组内抵消、E 列按 LCP 回写及取消还原待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · G-11/G-12 历史日志未随当前工作区保留

**第 9 轮 · 12 月 19 日 · Excel-Iterate 1.1.2 联合重建与验证**

以 `main` 的 `f14b5c7` 和两处本地构建修复运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 22:06:49 至 22:13:33，退出码 0。联合重建标识 `a20fef0c9bff4483bba6cb1833a80240`，正式产物收尾标识 `fd5fe1a075ea4c2381d9887ec315d28d`。

G-11 重建、G-12 后台回归、G-13 五载荷和内嵌资产均通过。《Excel_Iterate_Setup.exe》为 7716864 字节，SHA-256 为 `20FDE27D5518403ADFEC596ADB76E0BF28E957853A5D16B7B4A5488EC323D4CD`。实际安装、前台窗口和真实 WPS 工作簿或文档操作另行验收。

[重建摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json>) · G-13/G-23 历史日志未随当前工作区保留

**第 10 轮 · 12 月 18 日 · Excel-Iterate 1.1.2 往来抵消结果表列宽自适应包含首行合计**

基于 1.1.1 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.2，同步 C1/C3 配置器、B1 版本表与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 22:00:26 至 22:08:43，退出码 0。G-11 重建（245.0 秒）与 G-12 后台验证（251.0 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `326ed21d2fbb47aba600ec40d0392802`、`2c4653c8cbc34dc5a86f282081a8d183`。`AA-Program/Excel_Iterate_Setup.exe` 为 7589376 字节，SHA-256 为 `20505FBDADCCC90166176A7D154B5CC4D975FF3BA72BE3E65F07B25ADA534C32`。

变更：`FinishMatrixOutput` 增加显式 `totalRow` 参数与 `MatrixFitTopRow` 逻辑，结果表列宽 AutoFit 区域改为从首行合计行（存在时）覆盖至全部数据末行，差异表仍从表头行覆盖至数据末行；非层级与层级新工作簿结果表调用均传入 `TotalRow ? startRow : 0`，同时修正关闭首行合计或自定义起始行时误用 `headerRow - 1` 导致上方无关行被套用合计格式/纳入适配的边界。样例工作簿 `！00-往来抵消结果` G1/H1 的 `4,440.00` 等首行合计长数字不再因列宽仅 8.18 显示 `#####`；`A-UserGuide` 同步说明列宽按合计行、表头与全部数据行最宽显示内容自动适配。

定向复测：`EliminationProbe` 283 项（新增 2 项列宽适配起点断言）、`RuntimeQualityProbe` 66 项、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下往来抵消结果/差异表列宽与首行合计完整显示待现场验收（需以实际生成工作簿核对不再出现 `#####`）。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · G-11/G-12 历史日志未随当前工作区保留

# 三. WordUpdater 项目档案

## 1. 定位与输出

WPS文字VSTO加载项：逐格链接Excel、更新/查看链接及选择正文顶层表格。曾用名WpsLinkUpdater，仅迁移自身旧身份。命名空间/程序集 `WordUpdater`，唯一安装器[AA-Program/WordUpdater\_Setup.exe](../C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；AD-Temporary Space/build 是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.5，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

| 版本    | 重要变更                                                                                                                                      |
| ----- | ----------------------------------------------------------------------------------------------------------------------------------------- |
| 0.9.5 | 1. 首次提供WPS文字加载项，支持链接Excel数据；2. 采用VSTO构建，提供单文件安装包。                                                                                         |
| 0.9.6 | 1. 完善Excel链接、数据更新与查看功能；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。                                                                              |
| 0.9.7 | 1. 按操作流程整理链接菜单，区分操作与反馈入口；2. 新增Agent-Evo选项卡；3. 支持离线阅读开发、使用文档及访问网站。                                                                         |
| 0.9.8 | 1. 完善链接建立、更新和查看；2. Agent-Evo提供离线开发/用户预览、全文应用选择和树形尺寸设置；3. XyCabin统一指南、离线下载、音乐和独立音量；4. 规范交付、文档与清理流程。                                        |
| 0.9.9 | 1. Agent-Evo 支持排序、改名、控件缩放与需求记录，内嵌 B2 与 A-UserGuide 全文及离线配图；2. 查看链接去除工具窗样式，网格表头单行居中加粗；3. 链接 Excel 仅校验规则矩形、支持 Ctrl 多选与隐藏表定位；4. 目录重构为 AA-Program/AB-Graphic，同步离线站点与版本。 |
| 1.0.0 | 1. 查看链接先显示窗口，再读取文档，扫描、更新和中断链接时显示进度；2. 改用平面图标，三个链接命令并排显示为大图标，精简底部操作栏，统一数值调节按钮、PDF 工具和 Agent-Evo 的样式。蓝白安装器将署名放在顶部，版本与操作按钮同排。 |
| 1.0.1 | 1. 扩展组新增「检查更新」按钮，默认开启启动自动检查，发现新版时通过右下角通知与图标红点提醒并支持跳过版本；2. PDF 工具升级雾蓝极简玻璃页签与滑动开关，精简工具栏与说明小字，支持输出目录浏览及三层转换回落；3. 统一采用三段版本号。 |
| 1.0.2 | 1. PDF 后台转换器改以无窗口模式编译，遇 WPS 子进程策略拦截时直接静默切换隔离域，消除转换时弹出黑框终端；2. 「打开输出目录」改用系统外壳 RPC/COM 打开资源管理器，修复 WPS 内点击报拒绝访问。 |
| 1.0.3 | 1. PDF 工具「添加水印」新增水印设置与实时预览，可调字号、颜色、旋转、不透明度、对齐偏移和应用页范围；2. PDF 输出设置改为圆角卡片，移除「保留来源子目录结构」选项并固定保留。 |
| 1.0.4 | 1. 取消功能区按钮的悬停说明浮窗，悬停时不再弹出提示；2. 「问题反馈」悬停仅显示加粗标题「开发者邮箱：2783935558@qq.com；若有建议，欢迎来信」。 |
| 1.0.5 | 1. 修复「检查更新」当前版本和最新版本发布日期显示「未提供」的问题，支持按版本显示网站上传时间并精确到秒；2. 保留旧版本日期回退。 |

## 3. 当前命令按钮概览

本表以配置器 BUTTONS 与 EXTRA_TABS 为准，保留顶层功能概览。逐项源码路径、回调与共用依赖统一见 [B4-Code Index](<B4-Code Index.md>)；Agent-Evo 默认隐藏，显示名称和排序可由用户自定。

| 命令按钮 | 选项卡与分组 | 子选项 | 功能摘要 |
| --- | --- | --- | --- |
| 更新链接 | WordUpdater·链接 | — | 一键批量更新所选范围内的全部链接 |
| 链接Excel | WordUpdater·链接 | — | 按所选规则矩形逐格链接，允许选区外合并；按来源路径定位工作簿并读取Ctrl多选 |
| 查看链接 | WordUpdater·链接 | — | 查看本文档引用了哪些Excel文件及其工作表/区域 |
| 全选表格 | WordUpdater·操作 | — | 选中本文档中的全部表格（正文不受影响） |
| 文件操作 | WordUpdater·操作 | PDF 工具（转为 PDF、编辑 PDF；窗口内切换五种操作） | 当前文档或批量转 PDF，以及 PDF 水印、拆分和合并。 |
| 问题反馈 | WordUpdater·反馈 | — | 有BUG或新增功能请发送邮箱（打开 QQ 邮箱网页版） |
| Agent扩展 | WordUpdater·扩展 | — | 显示或隐藏 Agent-Evo 选项卡（开关） |
| 检查更新 | WordUpdater·扩展 | — | 检查官网版本清单并按版本显示发布时间（精确到秒），可跳转下载页或开启启动时自动检查 |
| 调用API | Agent-Evo·详情 | 智能云-API（百度智能云、阿里智能云）、Agent-API（国内Agent（WorkBuddy、TRAE、Qoder、DeepSeek、豆包、Kimi）、国外Agent（ChatGPT、Claude、Gemini）） | 四级嵌套菜单，打开对应云控制台或 AI 网站（无 screentip，url 按钮） |
| 开发流程 | Agent-Evo·详情 | 开发预览、用户预览、XyCabin | 打开内嵌开发/用户文档与网站首页 |
| 自定配置 | Agent-Evo·操作 | 自定排序、自定名称、自定格式、交互弹窗 | Agent 弹窗的自定义项 |
| 实验计划 | Agent-Evo·操作 | OCR识别、需求记录 | 实验性功能入口 |

## 4. 源码地图与运行入口

| 子系统 | 位置与入口 |
| --- | --- |
| 功能实现 | AC-Original Code；完整定位见 [B4-Code Index](<B4-Code Index.md>)，机器映射在 project.json 的 features |
| 加载与生成 | AC-Original Code/src/addin 的 ThisAddIn、Connect、AssemblyInfo 及生成文件；AA-Program 配置器和 AC-Original Code/src/configuration |
| 跨产品共用 | C-00-Shared；产品只保留功能薄入口，经 @shared/ 直接编译引用共用实现 |
| 构建与验证 | AC-Original Code 下的构建薄入口及 src/installer、src/pdf、src/tools、src/testharness；父目录 verify_shared.py |
| 依赖与证据 | AC-Original Code/lib 为必要编译依赖；AD-Temporary Space/build 为中间物、候选包、缓存与验证证据 |

单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python "AC-Original Code/rebuild.py" --background --mode full，再运行 python "AC-Original Code/validate.py" --background --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"。候选包使用 --installer-output 写入 AD-Temporary Space/build，并通过 validate.py 的 --installer 指定。

链接来源模型与语法统一由 Links/_Shared/LinkFieldCode 解析，WordComCollection 提供 COM 集合适配；查看与粘贴不再调用更新引擎的内部辅助方法。跨产品纯坐标实现位于 C-00-Shared/src/addin/CellAddress，构建工具统一由 tool_catalog 与 project.json 登记。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

在仓库根的 `C-02-WordUpdater` 工作。版本为 1.0.5（全栈三段版本号），核心产物 `AA-Program/WordUpdater_Setup.exe`。本轮与 Excel-Iterate 共用更新检查修复：解析带时区的 `published_at` 和逐版本 `releases`，分别显示当前/最新版本的网站发布时间，保留 `published_on` 与本地旧日期回退。启动自动检查、通知、红点角标、跳过版本、PDF 工具和既有链接业务保持不变。必读文件为 [产品配置](../C-02-WordUpdater/AA-Program/C2-Wordupdater_Configure.py)、共享 `UpdateCheckClient.cs`/`UpdateCheckForm.cs` 和下方最近十轮交付证据。

#### b. 【目标与验收】

核对安装器显示 `WordUpdater Version: 1.0.5`，运行共享 `UpdateCheckProbe` 并检查精确时间、逐版本匹配、日期回退及最小窗口不裁切。真实 WPS 中分别验收当前=最新和当前<最新时的日期、自动检查通知、红点角标与跳过版本；正式安装与真实点击单列现场验收。

#### c. 【执行规范】

使用 .NET Framework 4.8、C# 5 和 Python 3.10 以上。按 R-16 规则以后每次修改交付默认递增 `+0.0.1`（逢 9 进 1），正式产物经 Word BAT 完整模式更新并核对 G-14／G-15。后台验证与离线探针不连接用户 WPS、不自动安装。检查更新与 PDF 工具共享源码仅在 `C-00-Shared` 维护，产品内保留薄入口。

#### d. 【起手动作】

核对配置三段版本 1.0.5 与本轮交付回执，运行两产品 `UpdateCheckProbe` 和网站发布时间测试，用 `Get-FileHash` 比对 `WordUpdater_Setup.exe` 摘要后，在完全退出 WPS 后手动安装并验收两种版本关系的日期显示。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 23 日 · WordUpdater 1.0.5 检查更新按版本显示秒级发布时间**

按 R-16 将 WordUpdater 从 1.0.4 递增至 1.0.5，与 Excel-Iterate 共用同一清单解析和窗口实现：最新版本读取秒级 `published_at`，当前版本按程序集版本匹配 `releases`，只有旧日期时保持原显示精度，未知时间不使用本机时钟伪造。共享探针同时修正 Excel 扩展组已有“关于作者”时的旧顺序断言，生产 Ribbon 未改。

联合完整构建运行标识为 `a424e37dfb0f4a34b423292ac9bb35fd`，18 个构建关口全部通过；G-14/G-15/G-16 通过，G-15 保留既有前台窗口验收项。独立 G-23 运行标识为 `99f847d34d7c4617849512e456b5b7f5`，退出码 0。最终 WordUpdater 与 Excel-Iterate 的 `UpdateCheckProbe` 均为 182 项通过，覆盖精确时间、逐版本匹配、旧清单回退、下载路由、重试和窗口边界。

`AA-Program/WordUpdater_Setup.exe` 为 5706240 字节，SHA-256 为 `AB9AECD4829D588308FDE2FECB9E097C3F4C6B435A096FC6B8BE7DE10FADE7DC`。未自动安装或连接真实 WPS；安装 1.0.5 后核对当前=最新、当前<最新、启动通知、红点与跳过版本，仍列为现场验收。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [G-14 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-14.log>) · [G-15 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-15.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/99f847d34d7c4617849512e456b5b7f5/closing/G-23.log>)

**第 2 轮 · 12 月 19 日 · WordUpdater 1.0.4 联合重建与验证**

以 `main` 的 `f14b5c7` 和两处本地构建修复运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 22:06:49 至 22:13:33，退出码 0。联合重建标识 `a20fef0c9bff4483bba6cb1833a80240`，正式产物收尾标识 `fd5fe1a075ea4c2381d9887ec315d28d`。

G-14 重建、G-15 后台回归、G-16 五载荷和内嵌资产均通过。《WordUpdater_Setup.exe》为 5347840 字节，SHA-256 为 `42B7DDD8A06717A2428FB6BF9E7789574BFBD4AF9703988FC54C8C59BECF3A5A`。实际安装、前台窗口和真实 WPS 工作簿或文档操作另行验收。

[重建摘要](<../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json>) · G-16/G-23 历史日志未随当前工作区保留

**第 3 轮 · 12 月 18 日 · WordUpdater 1.0.4 取消功能区悬停说明浮窗**

按 R-16 递增 WordUpdater 至 1.0.4，同步 C2/C3 配置器与 B1 版本表。在 `C-02-WordUpdater` 目录运行 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html ...`，北京时间 11:34:23 至 11:35:46，两步退出码均为 0。G-14 重建（49.3 秒）与 G-15 后台验证（32.7 秒，含未执行项）均通过，运行标识为 `d9e719e8fd91482db2ed302c1518ba7f`、`4ca6dddd94754b78bd03ed0fd0315f05`。`AA-Program/WordUpdater_Setup.exe` 为 5217280 字节，SHA-256 为 `73F921DDCEA4A859214FF7D49D2C154085FDD546EFFE0F967F06AEA4A2B0E22A`。变更同 Excel-Iterate 1.1.0：C2 配置器删除全部悬停说明，仅「问题反馈」保留邮箱标题。未安装、未连接用户 WPS，现场验收待办。[重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json)

**第 4 轮 · 12 月 17 日 · WordUpdater 1.0.3 PDF 添加水印设置与预览及输出设置卡片**

因公共实现 `C-00-Shared` 变化按 R-16／R-17 同步重建（WordUpdater 1.0.2 递增至 1.0.3）。以完整模式运行 Word 重建与验证链，北京时间 17:00:27 至 17:01:56，退出码 0。G-14 重建（50.3 秒）与 G-15 后台验证（38.3 秒）均通过，验证运行标识 `bc9ab42e108b4c67ab3181eb9da79cf7`。`AA-Program/WordUpdater_Setup.exe` 为 5215744 字节，SHA-256 为 `8dae6a06a85ed8094219cd42afdb5aeddd8bd625eec6ea4f1a2081eb921a55ba`。变更同 Excel-Iterate 1.0.6 的 PDF 工具改动。未安装、未连接用户 WPS，现场验收待办。构建日志（历史文件未随当前工作区保留）

**第 5 轮 · 12 月 16 日 · WordUpdater 1.0.2 消除 PDF 转换黑框终端与修复打开输出目录拒绝访问**

基于 `main` 的 `e6c07ea` 与本地修改（按 R-16 递增三段版本至 1.0.2）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 17:14:01 至 17:16:20，退出码 0。G-14 重建（94.1 秒）与 G-15 后台验证（44.5 秒）均通过，运行标识分别为 `cb747d1fad6a494abe41fd72474f292d` 和 `db6fbc2bec3d404da3682cbd08d9e2dd`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 根治两项实机问题：`PdfWorker.exe` 改以无窗口 `/target:winexe`（GUI 子系统）编译并在 WPS 拦截子进程时跳过 `UseShellExecute` 直接静默回落隔离 `AppDomain`，彻底消除转换弹出黑框终端；「打开输出目录」改为优先调用 `SHParseDisplayName` + `SHOpenFolderAndSelectItems`（`shell32.dll`）与进程外 `Shell.Application` COM 直接通知资源管理器，避免 WPS 内点击报拒绝访问。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式（含 GUI 子系统 PE 校验与 PIDL 路径解析）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放 1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5201408 字节，SHA-256 为 `314ff4691d7d6df76aa575d8088557fe4a15a5fdd1a37373fd3666172a87dc0b`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下无黑框转换与打开输出目录待现场验收。BAT、重建/验证摘要、G-15 与定向探针历史文件未随当前工作区保留

**第 6 轮 · 12 月 16 日 · WordUpdater 1.0.1 PDF 交互精简、更新提醒自动化与三段版本规则**

基于 `main` 的 `e6c07ea` 与本地修改（升级至三段版本 1.0.1，同步修订 R-05/R-16 为全局三段格式与逢 9 进 1 递增规则）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 16:35:07 至 16:36:33，退出码 0。G-14 重建（52.6 秒）与 G-15 后台验证（33.7 秒）均通过，运行标识分别为 `71c8df20c7564a1cb61aa1167ee5c612` 和 `a4b00bfb8f9a47ccafd395205c328235`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 升级：PDF 工具去除顶部与统计冗余小字及页签下方灰白条纹，将「包含子文件夹」改为居中对齐的胶囊滑动开关，并在「本次输出目录」右侧新增资源管理器「浏览…」按钮（留空默认处理时选目录）。检查更新默认勾选启动时自动检查，发现新版本通过独立 STA 托管的 Windows 右下角气泡、功能区红点角标与「跳过此版本」提醒，界面与安装器统一显示三段版本 1.0.1。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1512 项 0 失败 0 跳过，截图视觉核查通过。`AA-Program/WordUpdater_Setup.exe` 为 5199872 字节，SHA-256 为 `12b2478f3066504ae242ed4e9b686f4bbc4259c6472c27850778e5a6e5ff6991`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 通知、红点角标、PDF 浏览目录与安装器待现场验收。BAT、重建/验证摘要、G-15 与定向探针历史文件未随当前工作区保留

**第 7 轮 · 12 月 16 日 · WordUpdater 1.0.0 新增检查更新按钮与 PDF 工具升级**

基于 `main` 的 `e6c07ea` 与本地修改（同步补齐前期四目录迁移遗留探针路径，保持版本 1.0.0）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 12:05:59 至 12:07:22，退出码 0。G-14 重建（50.6 秒）与 G-15 后台验证（32.0 秒）均通过，运行标识分别为 `3cb5ae5389a24221b72ebcb3083bd944` 和 `06d43ec1c29440ee81178c006e9367e0`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

在 WordUpdater 主选项卡「扩展」分组「Agent扩展」右侧新增「检查更新」命令按钮，图标（蓝色圆环上箭头）与弹窗样式与 Excel-Iterate 保持一致，核心实现与探针由 `C-00-Shared` 共用并对接官网清单 `products.word`（1.0.0 发布日 12 月 13 日）。PDF 工具同步升级雾蓝极简液态玻璃页签与按钮、删除工具栏四钮并保留右键菜单兜底，以及三层执行与 WPS 单实例 COM 兼容。定向复测全部通过：`UpdateCheckProbe` 144 项、`PdfToolsProbe` 完整模式（五窗口预览、进程外及隔离 AppDomain 回落）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5185536 字节，SHA-256 为 `39753049a5dcf095c50fd45fd0c5f0d31efbdfd476ff9f0b48a80ef014794e3e`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 功能区点击、检查更新弹窗及 PDF 转换待现场验收。BAT、重建/验证摘要、G-15 与定向探针历史文件未随当前工作区保留

**第 8 轮 · 12 月 13 日 · WordUpdater 1.0.0 共享窗口恢复与拖动预览**

基于 `main` 的 `e6c07ea` 与本地修改。首次重建清理同名对照文件后重试。文档缓存替换曾报错，独立复测两次均通过。跨产品缓存检查期间遇到 Excel 源码变化，固定源码后重跑。完整运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 20:18:29 至 20:20:32，退出码 0。G-14 重建、G-15 后台验证通过，运行标识分别为 `656da54bf3ca47bdbf9fe58770d9d92c` 和 `5514833594864d4fb71bdb2d6760ea54`。后台实际执行 25 项，无缓存复用，清单双签名与五份载荷核对通过。

共享控件支持恢复最小化窗口和拖动参考线。GripProbe 在独立桌面核对窗口归属、恢复、松手提交、Esc、失去捕获和两种方向的分隔条。17 个登记窗口覆盖默认与最小尺寸，安装器检查安装与维护两种界面。四档模拟缩放为 100%、125%、150%、200%。安装包 SHA-256 为 `94f186275a3bff318f70dc98e08113b9f029412c982681ccfcd16e4092ace05d`。未安装、未连接 WPS、未推送或更新 Release。实际宿主前台行为与业务耗时待现场验证。

**第 9 轮 · 12 月 13 日 · WordUpdater 1.0.0 安装器布局与平面图标**

基于 `main` 的 `e6c07ea` 和本地修改。首次 G-15 的配置测试仍要求三行小图标，已改为核对三个大图标的顺序、尺寸和命令 ID。重新以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 11:36:44 至 11:38:43，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `4959b54ed68c466b80fb2235f43eec5f` 和 `ceb0ed3e0e134dcc906e9ee3c66368d2`。后台实际执行 25 项，核对了清单双签名和五份载荷。

WordUpdater 安装器使用蓝白配色，更新链接、链接Excel、查看链接改用 32 逻辑像素的大图标并排显示。署名与「功能说明」并排，操作栏左侧显示 WordUpdater Version: 1.0.0。覆盖本产品 38 个图标入口，两产品共 82 个独立命令，七档尺寸共 574 张。安装与维护窗口在默认和最小尺寸下检查了四档模拟缩放及本机 120 DPI，验证署名、版本、查看说明、Esc 和忙时关闭保护。未安装或连接 WPS，功能区实际渲染、点击和正式安装仍待现场验收。

`AA-Program/WordUpdater_Setup.exe` 为 5124096 字节，SHA-256 为 `a7062dfcd63bf91743ab0632f2dda280977ef952f95e6f31164c2ab1a631c1d1`。BAT、重建/验证摘要、安装界面、本机缩放、离线预览与图标检查历史文件未随当前工作区保留

**第 10 轮 · 12 月 13 日 · WordUpdater 1.0.0 彩色图标与窗口精简**

基于 `main` 的 `e6c07ea` 和本地修改，以完整模式执行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 10:52:54 至 10:54:47，退出码 0。G-14 重建和 G-15 后台验证通过，运行标识分别为 `8bab7646e83e4db791c3099f595ddab5` 和 `fb823ee1e90e4ffc9ca4ee24b7b03b2f`。后台实际执行 25 项，已核对签名与五份载荷。

覆盖 38 个功能区入口。17 个登记窗口共检查 136 种布局，涉及 12 组行内输入和按钮。查看链接、Agent-Evo、PDF 工具和安装器统一应用蓝白底色、分组图标和状态提示。验证内置图案与自定义图片优先级、文档缓存修复和原生关闭。

`AA-Program/WordUpdater_Setup.exe` 为 5122048 字节，SHA-256 为 `6dc0f5e59e032615d226a432b9798cb546fab2cc6912a5e8f72be64de4f3f4a5`。使用四档离线模拟缩放复测默认及最小窗口和安装器。未安装或连接真实 WPS，前台命令、文档操作及实际系统缩放待现场验收。BAT、重建/验证摘要、布局与打开耗时历史文件未随当前工作区保留

# 四. XyCabin 项目档案

## 1. 定位、关系与源码地图

网站介绍两个加载项，提供指南/版本/下载、开发流程、反馈与音乐；邮件/网盘需要网络。HTML内嵌CSS、JS、SVG、MP3和下载指引PNG，无CDN、外部字体、fetch邻近文件依赖。AA-Program/XyCabin.html独立网页含两EXE；两DLL资源是同一无EXE快照。Website不是第三个WPS加载项，不产第三份EXE。

| 当前源码                                         | 职责                            |
| -------------------------------------------- | ----------------------------- |
| AA-Program/C3-XycabinSite_Configure.py       | 唯一品牌、文案、指南、版本、颜色、声音和下载配置      |
| AC-Original Code/src/site_core.py、site_template.html | 校验/转义/序列化、单页布局及通用交互           |
| AC-Original Code/src/site_gate.js、site_auth.js | 登录成功后淡出表单，登录页只加载公开配置 |
| AC-Original Code/src/site_app.js、site_motion.js、site_style.css | 顶部标签切换时同步导航和正文，收起工作台，保留同一标签内手动展开的目录 |
| AC-Original Code/src/site_learning.js、site_admin.js、xyserver/folder_rules.py | 资料库与管理后台交互、规则文件夹命名校验与嵌套层级优先级 |
| AC-Original Code/src/site_admin.js、site_admin.css、xyserver/authority.py、console.py、account_excel.py | 后台授权、账号回收、模板、批量预览及 Excel |
| AC-Original Code/src/xyserver/invoice_policy.py、invoice_api.py、invoice_ocr.py、invoice_jobs.py、folder_export.py | 目录授权、直接发布、识别验真、复验和 Excel 导出。数据表由 0024_invoice_center 建立 |
| AC-Original Code/src/site_visits.js、xyserver/visits.py、xyserver/migrations/0023_admin_console.py | 访问汇总、短时去重、容量限制与数据迁移 |
| AC-Original Code/src/site_daily.js、site_daily.css、xyserver/daily.py | 今日小站、天气预报与运势资料 |
| AC-Original Code/src/site_fortune.js、site_fortune.css、xyserver/almanac.py、life.py、life_scenes.py | 运势弹窗、周期解读、人生旅程与账号档案 |
| AB-Graphic/daily-v1.zip | 200 张菜谱成品示意图和 5 张备用天气壁纸，登录后由 /media/daily-v1/ 按需提供 WebP。菜谱首列编号对应 dish-000.webp 至 dish-199.webp |
| AB-Graphic/weather-v2.zip | 旧版当地天气七种风景包，保留兼容回退。登录后由 /media/weather-v2/ 按需加载 |
| AB-Graphic/weather-v3.zip | 当地天气 4 时段（清晨/白天/傍晚/夜晚）× 7 天气（晴/多云/阴/雾/雨/雷暴/雪）共 28 组动漫壁纸包，含 1920×1080 与 900×1600 竖屏共 56 张 WebP。登录后由 /media/weather-v3/ 按需预解码加载 |
| AB-Graphic/atlas-v1.zip | 云赴一城按需加载的照片、城区路网与来源标注。署名与授权链接见包内 credits.json、sources.txt |
| AC-Original Code/src/site_audio.js、site_downloads.js | 音频状态机、下载解码/菜单/弹窗              |
| AC-Original Code/src/assets/tranquility.mp3、unblock-guide.png | 必需项目内音乐片段与下载提示图，普通重建不依赖开发机原文件 |
| AC-Original Code/rebuild.py、src/delivery.py、build_cache.py | 固定快照、两包暂存、联合验证/事务发布/回滚、内容缓存   |
| AC-Original Code/validate.py、src/tools       | 前端、目录/文档、资源、事务、无旧build集成与清理探针 |

三个输出区统一AA-Program（唯一HTML、配置与批处理）、AB-Graphic（当前PNG与图标）；文档统一在C-04-Devlog维护；AD-Temporary Space/build 留工具、收据与证据。两加载项不保留网站模板副本；相关输入路径按脚本位置计算。

## 2. 携带源码复现

完整交付带三个同级项目、根目录 verify_shared.py、两加载项 lib、公开 signing.json 和项目内资产。正式签名使用本机已配置的固定证书及私钥，证书缺失时从本机 PFX 导入。仅重建单加载项也带完整 Website。环境：Windows、可执行Python≥3.10、Node.js、.NET Framework4.8/C#5。先实际--version核解释器，子进程参数列表/UTF-8；普通构建不需网络或FFmpeg。

预览运行 `python AA-Program/C3-XycabinSite_Configure.py`，只改HTML；仅使用成功交付记录中版本/大小/摘要匹配的包，无记录或变更时默认下载不可用。不要手改生成HTML或把配置器移出固定目录。

联合交付直接运行本项目AA-Program批处理：1增量、2完整（均--background），或 `python "AC-Original Code/rebuild.py" --background --mode full`，不必先跑两单项目批处理。随后 `python "AC-Original Code/validate.py" --background` 只核对正式产物，默认共 19 个 G，两个产品业务回归各执行一次；机制自检另用 `python "AC-Original Code/validate.py" --background --developer-checks`，独立摘要保存到 development-run-summary.json。后台子进程统一无控制台、关闭默认输入，焦点切换只读记录于本轮日志；回填审计后 `python "AC-Original Code/src/tools/layout_probe.py" --strict-evidence`核引用。安装、真实file下载/播放、WPS点击单列验收。

## 3. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

在仓库根的 `C-03-Website·Xycabin` 工作。[站点配置](../C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py) 对应 Excel-Iterate 1.1.9、WordUpdater 1.0.5，正式联合构建产物 `AA-Program/XyCabin.html` 保持上轮摘要不变。线上已应用 `20261222-folder-rules-r2`、`20261223-publication` 与 `20261223-rule-manage`。管理后台增量包首版 `20261223-admin` 在线上路径预检时停止，未写入。后续使用双目录修订版 `20261223-admin-r2`，生产安装待确认。上一网站包 `20261223-profile` 修复投稿审核并加入个人设置，已完成本地演练，未收到生产回执。沿用既有网站版本和内嵌安装包。后台增加账号目录、权限模板、独立账号回收站、Excel 预览与首次激活。访问明细保留最近 15,000 条，长期统计使用匿名每日汇总。音乐盒移入资源与管理。

#### b. 【目标与验收】

验收离线打开、版本和本地下载。在独立目录用浏览器以 `file://` 打开本轮 HTML，核对两个产品的版本、指南与下载入口。各下载一个安装包，逐个比对文件名、字节数和 SHA-256，目标为两份下载内容均与本地独立包一致。可直接复核本地产物、运行前端门禁并在测试目录下载。遇到浏览器阻止下载时保存提示、版本和页面入口，待两包均能保存且摘要匹配后登记通过。GitHub Release 的处理另按发布任务安排。

线上单独验收 `/update/manifest.json` 的旧/新日期字段和真实上传时间，并在规则目录上传、删除后立即执行下载、移动、重命名；补测上传停滞超时、刷新失败重试和快速切页。本地探针不能替代真实账号与线上验收。

#### c. 【执行规范】

Windows 上使用 Python 3.10 以上和 Node.js。收到用户明确的联合打包要求后，用 `AA-Program/一键重建并打包.bat` 选项 2，冻结正文和签名配置，按退出码、18 个构建关口和 G-23 核对结果。回填三处交付证据后运行 `python "AC-Original Code/src/tools/layout_probe.py" --strict-evidence`，复核剔除审计节后的正文摘要。记录浏览器版本、本地 HTML 摘要、各下载文件大小与 SHA-256。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

先读 [批量上传防卡死与单必填项时间编号指令（r5b）](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261225-invoices-r5b.txt>)（适用 `20261225-invoices-r4` 基线，兼容无 `ResourceGroup` 线上环境；若尚未升级至 0024 迁移基线，请先读 [批量导出、发票与免审发布指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261224-invoices.txt>)）。确认生产预检识别的源码目录和数据库，记录实际安装与验证回执。按 [操作与验收说明](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/操作与验收说明-20261224-invoices.txt>) 核对服务器识别组件、云端授权与跨账号可见性。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 25 日 · XyCabin 批量上传防卡死、移除目录名回填与单必填项自动时间编号（r5）**

服务器更新批次 `20261225-invoices-r5`（更新 `site_learning.js`、`site_motion.js`、`xyserver/folder_rules.py`、`xyserver/invoice_jobs.py`、`xyserver/views.py`、`xyserver/submissions.py`、`xyserver/folder_export.py` 与 `AA-Program/XyCabin.html` 内联片段，不新增数据库迁移，不改动站点配置、产品版本号及内嵌安装包）。根治批量上传发票后文件列表行操作按钮（下载、移动、重命名、删除）点击无响应、切标签页再切回才恢复的卡死问题：弹窗开启期间通过 `requestReload` / `hasOpenModal` / `cabin-modal-closed` 暂停后台 `#learning-list` 表格重建并延后至全部模态框关闭后的下一帧统一刷新；`site_motion.js` 对 `TBODY`/`THEAD`/`TFOOT` 改用纯透明度入场动画，消除 `container-type: inline-size` 容器下 `transform` 引发的 Blink 命中测试层失效；`beginDrag` 排除 `a` 与 `.learning-row-actions` 防止点击下载/行按钮误触发拖拽拦截。移除工作台顶部的「填入当前目录名」快捷按钮改为手动输入。针对仅含 1 个必填项的文件夹命名规则，新增 `is_single_required_rule`、`allocate_unique_rule_filename`、`next_timestamp_collision_name` 与 `strip_auto_timestamp_suffix`，在发票批量提交、普通文件上传及目录投稿时自动追加北京时间时间戳与递增序号（格式 `{字段值}{连接符}YYYY-MM-DD—HH.MM（序号）{后缀}`），消除随机十六进制后缀与 409 重名冲突，同时兼容重命名保留/顺延后缀、移入规则校验及 `folder_export` 历史文件名解析。

本地使用 Django 5.2.19 执行 `xyserver.test_invoices`、`xyserver.test_learning`、`xyserver.test_fortune` 共 49 项测试全部通过（含新增单必填项 10 份批量提交、竞争释放顺延（11）、普通上传/重命名/移动/投稿及导出历史解析用例，退出码 0）；同步更新后对 `AA-Program/XyCabin.html` 执行 `site_probe.py` 通过（本机缺 Node.js 按既定条件跳过音频/下载探针）；本机无头 Chrome 端到端实测确认移除「填入当前目录名」、弹窗开启期零后台刷新、3 份同字段上传自动生成 `（1）` 至 `（3）` 顺序时间命名，且经「完成关闭」「查看我的发票 → 关闭」「右上角关闭」三条关闭路径后行内下载、移动、重命名、删除按钮均立即响应、重命名正常落盘（`ALL R5 CHROME E2E CHECKS PASS`，0 条页面异常）。增量包 `auditcabin-site-update-20261225-invoices-r5.tar.gz` 为 14,310 字节，SHA-256 为 `f8d832066b57de026952e28b8addc1da73e9031ef1c14e017f4a3a97cdd97189`，备份 `/var/backups/auditcabin-invoices-r5-20261225-037a5f57cf`；基于 `r4` 基线 × `AC-Original Code/src`（CRLF）与 `src`（LF，含空长目录防遮蔽）两组本地 SQLite 隔离副本全部通过篡改拦截、check、apply、verify、幂等复跑、模拟重启失败自动恢复、后续修改回滚保护、安全回滚与再安装演练（`ALL R5 REHEARSAL CHECKS PASS`，退出码 0），内嵌 `site-data` 与两份安装包摘要保持不变。生产服务安装与真实浏览器操作待现场验收。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261225-invoices-r5.tar.gz>) · [终端与回滚指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261225-invoices-r5.txt>) · [文件清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/文件清单-20261225-invoices-r5.txt>) · [隔离演练日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/invoice-r5-release/rehearse.log>) · [浏览器实测日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/invoice-r5-release/browser.log>)

首版 `r5` 在生产只读预检时因 `site_learning.js` 第 6 处补丁的前置上下文包含本地分支的 `||resourceGroup.value` 而安全停止，未修改站点；业务源码未变，收紧补丁锚点避开全部 `ResourceGroup` 上下文后生成修订包 **`20261225-invoices-r5b`**（`12,897` 字节，SHA-256 为 `35807781b9d0de3e4f4f22c0d04e80bd1a518a500566bc0d5c508abc339cb90b`，备份 `/var/backups/auditcabin-invoices-r5b-20261225-13eba3d8d7`）。基于 `AC-Original Code/src`（CRLF）、`src`（LF）与剔除 `||resourceGroup.value` 的模拟线上环境 `prod-norg`（LF）三组隔离副本全部通过全流程演练（`ALL R5B REHEARSAL CHECKS PASS`，退出码 0），生产部署请使用 `r5b` 包。

[修订包 r5b](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261225-invoices-r5b.tar.gz>) · [终端与回滚指令 r5b](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261225-invoices-r5b.txt>) · [文件清单 r5b](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/文件清单-20261225-invoices-r5b.txt>) · [三布局演练日志 r5b](<../C-03-Website·Xycabin/AD-Temporary Space/build/invoice-r5-release/rehearse-r5b.log>)

**第 2 轮 · 12 月 25 日 · XyCabin 批量发票识别与核对工作台体验升级（r4）**

服务器更新批次 `20261225-invoices-r4`（仅更新前端 `site_learning.js`、`site_admin.css` 与 `AA-Program/XyCabin.html` 内联片段，不新增数据库迁移，不改动站点配置、产品版本号及内嵌安装包）。拆分独立状态「待填必填项」与票面 OCR 异常「需核对」，顶部全局公共信息区（紧凑单行）与工作台每页识别表单统一在字段标题右侧显示红色「必填」/ 蓝色「选填」徽章（替代旧版纯白星号，按票种与目录规则动态切换），未填全局必填项实时红框高亮并在筛选与统计栏同步区分。工作台升级为宽屏定高三区独立滚屏布局，行内页类型选择器 + 右侧强制 2 列紧凑双栏（购买方与销售方名称自动跨整行），并修复输入或并发扫描触发右栏重建导致的失焦与预览闪烁问题。根治 `site_admin.css` 中 `.iv-row:has(> .iv-btn[hidden]:first-child + .iv-btn[hidden]){display:none}` 误隐藏右下角按钮容器及 `btn()` 解除禁用态的 Bug，底栏常驻吸底并统一更名为「一键批量上传（N 份）」，支持未填全局必填项时自动聚焦提示及混合队列优先上传「可提交」项并自动定位剩余待处理项。

本地使用 Django 5.2.19 执行 `xyserver.test_invoices`、`xyserver.test_learning`、`xyserver.test_fortune` 共 47 项测试全部通过（退出码 0）；同步更新后对 `AA-Program/XyCabin.html` 与预览页执行 `site_probe.py` 均通过（本机缺 Node.js 按既定条件跳过音频/下载探针）；本机无头 Chrome 端到端实测 3 份混合发票队列（1366×768 深/浅色模式与 960×720 窄屏，0 条页面 JS 异常与发票接口错误），覆盖底栏即时吸底可见、待填必填项与需核对分离、红蓝动态切标、双栏几何排版、键入不失焦、未填姓名聚焦拦截、一键填入目录名、优先上传可提交项与全部完成后保持禁用，并对深/浅色三张截图完成高分辨率视觉复检。增量包 `auditcabin-site-update-20261225-invoices-r4.tar.gz` 为 18,011 字节，SHA-256 为 `59aced474d6eaebedca479e6fd92849199e15451c1172597f4fe9ada7ab83ff8`，备份 `/var/backups/auditcabin-invoices-r4-20261225-ee81a2c027`；基于 `r3` 与 `r2` 两版基线 × `AC-Original Code/src`（CRLF）与 `src`（LF，含空长目录防遮蔽）共 4 组本地 SQLite 隔离副本全部通过篡改拦截、check、apply、verify、幂等复跑、模拟重启失败自动恢复、后续修改回滚保护、安全回滚与再安装演练（`ALL R4 REHEARSAL CHECKS PASS`，退出码 0），内嵌 `site-data` 与两份安装包摘要保持不变。生产服务安装与真实浏览器操作待现场验收。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261225-invoices-r4.tar.gz>) · [终端与回滚指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261225-invoices-r4.txt>) · [文件清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/文件清单-20261225-invoices-r4.txt>) · [隔离演练日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/invoice-r4-release/rehearse.log>) · [浏览器实测日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/invoice-r4-release/browser.log>)

**第 3 轮 · 12 月 24 日 · XyCabin 文件夹批量导出、发票与直接发布**

管理员投稿、资料和演示直接发布。普通用户按目录继承或覆盖免审规则，访问权限和核验独立。新增跨页清单、两种 Excel 版式、字段快照、历史解析、逐页识别、验真、暂存重试、查重、复核和历史复验。列表刷新失败保留同目录可用结果，新请求取消旧读取，写操作独立解锁。未改 WPS 产物。

本地 SiteProbe 与 148 项相关 Django 测试通过。Chrome、Edge 验证样例识别、Excel 下载、免审设置与待审入口，另测重复上传、批量压缩下载、目录切换、快速排序、弹窗、503 后恢复。样图 10 项字段一致，重编码 PDF 的购买方名称及销售方税号有误识别。外部查验使用模拟结果。未验证生产服务、真实计费和线上卡死。全量测试仍受 daily-v1.zip、weather-v2.zip、atlas-v1.zip 缺失影响。

[增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261224-invoices.tar.gz>) 共 403,499 字节，SHA-256 「12d120cc9955d3454e3026e6c4d0f08f82ea353b2f5d30b341498951d4387c4f」，备份「/var/backups/auditcabin-invoices-20261224-ad226b9f22」。规则管理 r1/r2、0022/0023、有无个人设置和两种目录共 16 组本地 SQLite 升级、重复执行与回滚通过。系统服务与 Ubuntu 工具模拟，生产安装待回执。[演练日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/invoice-release/matrix.log>) 同目录保留 rehearsal.log、shell.log、paths.log、relevant.log、probe.log、ocr.log 和浏览器记录。

**第 4 轮 · 12 月 23 日 · XyCabin 投稿审核修复与个人设置**

修复 `reviewSharedFiles` 加载时误用账号目录变量 `actions`、`bulk`。仅在当前请求结束后恢复审核列表，增加前端回归检查。右上角“设置”打开个人面板，可修改昵称、验证或更换邮箱、修改密码、查看投稿、切换主题与退出登录。昵称使用原有 `first_name` 字段，登录账号和审核记录保持原标识。改密保留当前会话，邮箱验证码与注册、激活、找回密码分开。

本地 Chrome 已复现原报错，修复后验证样本通过、拒绝、状态切换、加载失败恢复、手机端设置、登录保持与退出。邮件使用内存后端。SiteProbe 与 106 项相关 Django 测试通过。全套 151 项中有 3 项因本机缺少 daily-v1.zip、weather-v2.zip、atlas-v1.zip 未通过。[审核截图](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/review.png>) · [个人面板](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/mobile.png>) · [浏览器记录](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/browser.log>) · [前端检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/probe.log>) · [相关测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/relevant.log>)

服务器批次 `20261223-profile`，16,152 字节，SHA-256 `1116039df4a35c1df9aca951e95eff9de94ecb9700b0942d1e97a36e5c0aff21`，备份 `/var/backups/auditcabin-profile-20261223-2bfc777d6c`。本地 SQLite、模拟 systemd，规则管理 r1/r2、0022/0023、两种目录共 8 组 check、apply、verify 和 rollback 通过。已验证重启失败恢复、后续文件修改保护和回滚保留新增账号资料，网站数据与内嵌安装包指纹不变。未更新真实服务器、未实际发信，未重建正式联合交付物。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261223-profile.tar.gz>) · [终端与回滚指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261223-profile.txt>) · [文件清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/文件清单-20261223-profile.txt>) · [隔离演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/rehearse.log>) · [命令验证](<../C-03-Website·Xycabin/AD-Temporary Space/build/profile-release/shell.log>)

**第 5 轮 · 12 月 23 日 · XyCabin 管理后台、访问统计与账号激活**

修订版 `20261223-admin-r2` 仅修订安装器与数据库任务目录核对。首版生产 check 在定位 site_admin.js 时停止。新包自动识别 `src` 和 `AC-Original Code/src`，文件更新、迁移、验证和恢复使用同一目录。业务载荷 changes.json 摘要保持一致。压缩包 333,944 字节，SHA-256 `5bf76a5d631e5991c50980f25ed78ab8e93a3f7ef2da11d6aa9b8004553080f2`。

[修订包 r2](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261223-admin-r2.tar.gz>) · [终端指令 r2](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261223-admin-r2.txt>) · [路径演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/admin-r2-release/rehearse.log>)

以下为首版交付记录，部署请使用上方修订包。

批次 `20261223-admin`。更新包 333,086 字节，SHA-256 `0f3ef1f2553f141e190c9b4c64b0f2b145491e164c78bc5ed900410c11a3f83e`。增量更新 18 个源文件，新增 4 个模块或迁移及 3 份离线依赖，并修改网页内联片段。保留两类嵌入数据原摘要，未重打 WPS 包。

Django 5.2.19 新增 9 个测试通过。全量 145 个测试方法中 142 个通过，3 个旧媒体测试因缺少 daily-v1、weather-v2、atlas-v1 三份 ZIP 未通过。站点前端与规则树探针通过。Chrome 隔离测试覆盖跨页选择、500 页明细、设置草稿、音乐管理入口与模拟邮件首次激活。两套临时 SQLite 站点完成升级和回滚，模拟服务停启。未操作生产服务器。

[更新包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261223-admin.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261223-admin.txt>) · [测试报告](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/开发与验收报告-20261223-admin.md>)

**第 6 轮 · 12 月 23 日 · XyCabin 规则文件夹「管理」批量应用与一键复制更新**

服务器更新批次 `20261223-rule-manage`。针对管理员只能新建文件夹或逐夹进入才能套用/移除规则的痛点，在 `xyserver/folder_rules.py`、`xyserver/urls.py` 与 `xyserver/views.py` 新增全站现有文件夹树查询及原子批量调整接口 `GET/PATCH /api/admin/folder-rules/<id>/folders/` 与一键复制接口 `POST /api/admin/folder-rules/<id>/duplicate/`；两阶段自顶向下按深度规划继承与排除（上级仍用本规则时移除子夹设为 `none`，且拒绝误移或误解禁其他规则），锁表查询避开 PostgreSQL 可空外键 `LEFT OUTER JOIN FOR UPDATE` 限制。前端 `site_admin.js` 与 `site_admin.css` 将「管理页面 → 资源与管理 → 规则文件夹」操作列调整为「编辑」「管理」「删除」，复用 `#admin-editor` 构建带栏目/状态/关键词筛选与实时继承预览的「管理」弹窗，并将「复制规则」集成至弹窗顶部实现一键直接生成递增副本（如「规则名 副本」「副本 2」）。不新增数据库迁移，不改动站点配置、产品版本号及正式 `AA-Program/XyCabin.html` 内嵌安装包。

本地使用 Django 5.2.19 执行 `xyserver.test_learning`、`xyserver.tests`、`xyserver.test_fortune` 共 124 项测试全部通过（含新增一键复制及多栏目树批量应用/移除/排除继承/恢复/切换/防误删用例），退出码 0；`node --check site_admin.js`、新鲜渲染 `preview.html` 的 `site_probe.py --html`（`DownloadProbe`、`AuthProbe` 51 项、`LearningProbe` 23 项、`MotionProbe` 15 项、`AudioProbe` 65 项×2）、自定义 `ui_probe.js`（27 项「管理」弹窗交互断言）与 `layout_probe.py` 全部通过。服务器增量包 `auditcabin-site-update-20261223-rule-manage.tar.gz` 为 14,201 字节，SHA-256 为 `dd2bb7f722a6a707259f142d2161afb98409fc6423f8ed7ab05e52dc6c6a990c`，备份后缀 `23d2b5e4d4`；针对真实 `AA-Program/XyCabin.html`、`AC-Original Code/src` 及模拟线上无 `ResourceGroup` 差异的 `src` 两套隔离副本均通过 check、apply、verify、幂等复跑、外部变更回滚保护、安全回滚、基线冲突、重启失败恢复及补丁后 Django 路由自检（`ALL_REHEARSAL_PASS`，退出码 0），内嵌 `site-data` 与两份安装包摘要保持不变。实际服务器上线与真实管理员浏览器操作待现场验收。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261223-rule-manage.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261223-rule-manage.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/rule-manage-release/verification.log>)

线上已确认部署 `20261223-rule-manage`。针对多层子夹默认全部展开导致弹窗冗长的反馈，推出前端增量修订包 `20261223-rule-manage-r2`（仅更新 `site_admin.js`、`site_admin.css` 与 HTML 内联对应片段，不改后端与数据库）：弹窗默认折叠含子夹的多层目录仅展示顶层根目录，左侧新增独立 ▸/▾ 折叠切换按钮（与复选框分离且保留深层展开记忆），折叠状态在副标题汇总直接子夹数、下级总数及隐藏下级中的生效/排除/待保存计数，筛选栏新增「全部展开」「全部收起」，搜索或状态筛选时自动平铺展示深层匹配目录并在清空筛选后恢复折叠树。`node --check`、最新渲染 `preview.html` 的 `site_probe.py --html` 与 33 项三级目录折叠探针 `ui_probe.js` 全部通过；增量包 `auditcabin-site-update-20261223-rule-manage-r2.tar.gz` 为 8,722 字节，SHA-256 为 `3effd8f8a84f613577595a2416bf30478a066ef6db333d10bfe7bff55db3f668`，备份后缀 `524ebebc2d`，基于部署 `r1` 后的真实 `AA-Program/XyCabin.html` 与 `AC-Original Code/src`、`src`（无 `ResourceGroup`）两套基线均通过全流程演练（`ALL_REHEARSAL_PASS`，退出码 0），内嵌安装包摘要保持不变。

[修订包 r2](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261223-rule-manage-r2.tar.gz>) · [修订版终端指令 r2](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261223-rule-manage-r2.txt>) · [r2 本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/rule-manage-tree-release/verification.log>)

**第 7 轮 · 12 月 23 日 · XyCabin 发布时间清单与规则目录操作恢复**

网站新增兼容性的 `published_on + published_at + releases` 清单：上传、Release 同步及后续发布保存 UTC+8 秒级时间，存量当前版本可从 `updated_at` 兼容回填，PATCH 版本说明不伪造新上传时间。规则目录链路为表单 XHR 增加按上传进度续期的无进展看门狗，并让请求代次、目录重置、失败刷新和 `finally` 共同保证 `busy/uploading/ready` 可恢复；旧请求不得复位居中的新操作。

联合完整构建运行标识为 `a424e37dfb0f4a34b423292ac9bb35fd`，18 个构建关口全部通过；独立 G-23 运行标识为 `99f847d34d7c4617849512e456b5b7f5`，退出码 0。G-10/G-18 使用实际 Node.js 完整执行脚本语法和行为探针：`AuthProbe` 51 项（含上传开始、进度续期、停滞超时与计时器清理）、`LearningProbe` 23 项（规则目录上传/删除后继续下载、移动、重命名及刷新失败重试）、`MotionProbe` 15 项、两轮 `AudioProbe` 各 65 项均通过；两款 `UpdateCheckProbe` 各 182 项通过。

`AA-Program/XyCabin.html` 为 20979909 字节，SHA-256 为 `16D629A8C9CF5DE3FB1D6EEDC8C881894282C811F5C6027EE12BF9A3162B9BAC`；内嵌两包与独立正式 EXE 字节一致。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [G-10 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-10.log>) · [G-18 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-18.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/99f847d34d7c4617849512e456b5b7f5/closing/G-23.log>)

随后在项目内隔离环境使用 Python 3.12.15 与 Django 5.2.19 实际执行 `run_server.py test`：共 134 项，退出码 1；234 条失败记录只来自 `test_daily.py` 的 3 个既有图包方法，因工作区缺少 `daily-v1`、`weather-v2`、`weather-v3` 和 `atlas-v1`，完整套件仍不能记为通过。另运行 `xyserver.tests`、`xyserver.test_learning` 与 `xyserver.test_fortune` 共 122 项，退出码 0，覆盖本地上传、Release 同步、UTC+8 跨日、PATCH 时间继承、逐版本历史和规则目录 CRUD/上传/重命名/移动。[完整后端日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/backend-test-runtime/django-tests.log>) · [非图包回归日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/backend-test-runtime/django-tests-non-daily.log>)

只读核查公开 `/update/manifest.json`，线上仍为 Excel 1.1.8.0、Word 1.0.4.0，尚无 `published_on`、`published_at` 或 `releases`，可确认本轮更新清单尚未在线上生效。随后收到服务器应用回执：`20261222-folder-rules-r2` 的 before/after 摘要与备份目录 `/var/backups/auditcabin-folder-rules-r2-20261222-ecde07aaf6/receipt.json` 已确认，`auditcabin.service` 处于 active。基于该回执、实际 r2 归档和线上真实文件，本轮生成 `auditcabin-site-update-20261223-publication.tar.gz`，仅含 `release_assets.py`、`file_manifest.py`、`views.py`、`site_api.js`、`site_learning.js` 的片段补丁，并同步更新线上 HTML 内联的 `site_api` 与 `site_learning`，保留站点数据区与内嵌安装包摘要；没有整文件覆盖存在生产差异的 `views.py` 或 HTML，不新增迁移、不改版本号与安装包。演练首次在无 `ResourceGroup` 线上形态拦截到一处分组上下文依赖，收缩上下文后两套基线全部通过（`REHEARSAL_EXIT_CODE=0`）。首次服务器只读 `check` 在写入前拒绝：其余补丁匹配，但 `release_assets.py` 与 `file_manifest.py` 的线上旧版比 Git 旧版更早；按服务器只读原文核对 `release_assets.py` 为 LF、SHA-256 `b6c5d8fdc1c82b743ad5d365aaedf31c02b9e15b857ee6e349005025046a38fe`，`file_manifest.py` 为 CRLF、SHA-256 `7860cc059102f46656e7a8a5ecc68d27f76b2dd14f9c00022da21c0a4ab470d0`，以两份真实文件为新基线重建并重新演练两套基线全部通过。最终归档 13,741 字节，SHA-256 为 `ae25f0a57ed224d518bd13d4420967222c0e00df6117af508f0a248b6d35453a`，备份批次后缀 `4a1607487c`。[终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261223-publication.txt>) · [服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261223-publication.tar.gz>) · [隔离演练日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/site-publication-release/rehearsal.log>)

随后服务器按新包执行：`PASS check`、`PASS apply auditcabin.service`、`PASS verify 文件与迁移已核对` 均成功，备份位于 `/var/backups/auditcabin-site-publication-20261223-4a1607487c`，站点数据与内嵌安装包指纹及 SQLite `880640` 字节均保持不变。直连公网禁缓存查询 `/update/manifest.json` 返回 HTTP 200：Excel `published_on=2026-12-23`、`published_at=2026-12-23T00:56:01+08:00`、`releases=[1.1.8]`，Word `published_on=2026-12-19`、`published_at=2026-12-19T20:33:46+08:00`、`releases=[1.0.4]`；公网未登录首页响应包含新的上传 XHR 签名。[公网清单原始响应](<../C-03-Website·Xycabin/AD-Temporary Space/build/site-publication-release/public-manifest-20261223.json>) · [公网验证摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/site-publication-release/live-manifest-verification.json>)

真实账号下的规则目录上传/删除后下载、移动、重命名、上传停滞、刷新失败重试、快速切页及真实 WPS 弹窗仍待现场验收；本包不刷新公开页面产品文案、文档或内嵌安装包，线上最新版本仍为 Excel 1.1.8、Word 1.0.4，真实上传 Excel-Iterate 1.1.9、WordUpdater 1.0.5 后再验清单最新版本与下载并安装实机验收。

**第 8 轮 · 12 月 22 日 · XyCabin 规则文件夹（文件命名规范与类型约束）**

服务器更新批次 `20261222-folder-rules`。新增 `FolderRule` 模型、`xyserver/folder_rules.py` 与增量迁移 `0022_folder_naming_rules`（为 `LearningItem` 增加 `rule_mode` 与 `folder_rule`），在「管理页面 → 资源与管理」新增「规则文件夹」模板管理（自定义规则名、说明、连接符默认“—”、允许后缀白名单及 1–12 个有序字段的必填/选填、普通文本/日期/数字金额类型与填写提示，并实时预览），全站带文件夹资料区（启学指南、Skill 仓库、效率工具及自定义分类）均支持新建与后续编辑文件夹应用/更换/禁用规则；按“层级越深（子文件夹）优先级越高”解析生效规则并默认继承最近上级；文件夹旁与「已加密」并排显示规则徽章，目录顶部展示生效规则横幅；上传弹窗按字段填写并支持原文件名自动拆分预填、选填留空跳过连接符及自动规范命名，同时对规则文件夹内的重命名和移入文件执行前后端一致校验。不改动站点配置、产品版本号及两份内嵌安装包。

本地 `WebsiteAccounts` 与 `LearningLibraryTests` 共 114 项通过（含新增 4 组 CRUD、四层嵌套优先级、上传/重命名/移动与目录分类全链路用例），`site_probe --html` 通过（缺 Node.js 跳过音频与下载探针）；本机无头 Chrome 端到端实测管理页新建/预览规则、嵌套目录 1→2 继承与覆盖、前后台徽章与横幅、真实上传自动预填与落盘、结构化重命名及非法后缀拦截（输入框自动禁用），全程 0 条 JS 异常。隔离副本覆盖 `AC-Original Code/src` 与 `src` 两种线上布局，实测 SQLite 备份与 0021→0022 迁移，均通过 HTML 逐字节一致、内嵌安装包摘要保留、check、apply、verify、重复应用幂等、更新后外部变更保护、安全回滚（保留 0022 迁移与模型定义且旧界面复检通过）、基线冲突拦截与模拟重启失败自动恢复演练。增量包 35,778 字节，SHA-256 为 `1763388b6f3505e1cb556d2c8ffef99c45442b499d0e8b4fb2b04cbda4984a27`。实际服务器上线与浏览器现场验收待确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261222-folder-rules.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261222-folder-rules.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/folder-rules-release/verification.log>)

修订包 `20261222-folder-rules-r2` 针对线上 `src` 目录未启用 `ResourceGroup`（资源分组）相邻上下文导致的 4 处预检锚点差异，精简了 `catalog_library.py`、`views.py`、`site_learning.js` 与 `site_admin.js` 的补丁锚点并新增线上无分组返回行兼容分支。34,799 字节，SHA-256 为 `753e4cf675c509816a7ff742df1eaadce64e2c8ed641f6aea2b1e4f35052ec9b`。`local-ac-src`、`local-src` 及按线上实态构造的 `prod-no-resource-group-src` 三套隔离副本均通过 check、apply、verify、幂等复跑、外部变更保护、安全回滚、基线冲突与重启失败恢复演练。生产部署与浏览器验收待确认。

[修订包 r2](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261222-folder-rules-r2.tar.gz>) · [修订版终端指令 r2](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261222-folder-rules-r2.txt>)

**第 9 轮 · 12 月 22 日 · XyCabin 今日运势界面细化与交互增强**

服务器更新批次 `20261222-ui-upload-r2`。在上一轮基础上增大今日建议、推算依据和说明文字，加入换行保护；将推算依据与“起、承、合”节点改为可点击按钮并显示对应说明；右侧增加色彩说明、任务完成开关和今日小记卡片，今日色彩文字与色块同步着色；修复“补充或修改资料”“删除记录”初次显示时底部边框被裁切的问题。兼容旧文案、已应用文案、独立样式和合并样式，不改数据库、站点配置、版本号与安装包。

本地四种基线均通过重渲染、check、apply、verify、重复应用、回滚、基线冲突、后续文件变更保护和模拟重启失败恢复演练；`WebsiteAccounts` 与 `LearningLibraryTests` 共 110 项通过，`site_probe --html` 通过，浏览器预览确认字体放大后无溢出或覆盖、按钮边框完整、右侧卡片与颜色同步生效。增量包 13,358 字节，SHA-256 为 `ae541c7c036aff83a90c0881d50fbdf1e87ae1e72e5e9851d31facef0d264f3e`。完整资源回归仍受当前工作区缺少图包影响，实际服务器上线与浏览器验收待确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261222-ui-upload-r2.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261222-ui-upload-r2.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/ui-upload-r2-release/verification.log>)

**第 10 轮 · 12 月 22 日 · XyCabin 今日运势界面与上传体验调整**

服务器更新批次 `20261221-ui-upload`。累计包含上一轮“模拟人生／我命由我不由天”文案更新；今日标签建议区新增推算依据标签和节奏装饰；上传仅对 EXE、ZIP、MD 显示并要求版本号、索引号和资源简介，其他格式隐藏且后端忽略；启学指南工作区与拖拽提示铺满页面可用高度。兼容旧文案、已应用文案、独立运势样式和合并样式，不改数据库、站点配置、版本号与安装包。

本地以旧文案、已应用文案、独立样式和合并样式四种基线重渲染并与当前源码比对通过，隔离副本均通过 check、apply、verify、重复应用、回滚、基线冲突、后续文件变更保护与模拟重启失败恢复演练。`WebsiteAccounts` 与 `LearningLibraryTests` 共 110 项通过；`site_probe --html` 通过，Node.js 缺失时按既定条件跳过音频与下载探针。增量包 10,825 字节，SHA-256 为 `6ab18343b25806025001d9bc175c116102272e0afae4ad4a0c17ba7a889cb497`。浏览器预览确认今日区域新增内容可见，拖拽提示覆盖可用工作区。完整 `xyserver` 回归中的资源测试因当前工作区缺少 `daily-v1`、`weather-v2`、`weather-v3` 与 `atlas-v1` 图包而失败，与本次修改无关。实际服务器上线与浏览器验收待确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-ui-upload.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-ui-upload.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/ui-upload-release/verification.log>)
