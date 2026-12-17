**三项目档案与版本**

最后更新：2026-12-17 ｜ Excel-Iterate **1.0.5** ｜ WordUpdater **1.0.2** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。本轮 Excel-Iterate 版本为 1.0.5，WordUpdater 版本为 1.0.2。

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

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.5，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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
| 检查更新 | Excel-Iterate·扩展 | — | 检查官网版本清单并对比发布日期，可跳转下载页或开启启动时自动检查 |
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

Excel-Iterate 1.0.5 以 main 的 92bf28d 及工作树修改为基础，交付物为 `AA-Program/Excel_Iterate_Setup.exe`。「操作」分组的「链接助手」右侧是「簿表工具」，含「生成目录」「另存簿表」和「命名簿表」；「命名簿表」预览前三列只读，点击「新工作表名」单元格一次即可输入。「问题反馈」位于 Agent-Evo 的「实验计划」右侧，悬停显示指定邮箱提示；「关于作者」位于主选项卡的「检查更新」右侧。两个簿表窗口复用链接助手的范围选择、浅蓝底白卡片及操作反馈样式。

#### b. 【目标与验收】

用带 A1、A2、A3、B、C、D 的自建工作簿核对两种另存方式、输出表序、格式和公式，并核对源文件和保存状态。命名先扫描后按旧表名填写新名，留空保留原名，打开簿与关闭簿均核对自动保存后的结果。批次中验证共有、部分共有、独有表名，两张表互换与仅改大小写，以及来源变化、命名冲突和失败回退。实机 COM 探针与安装后的功能区点击分别记录。验收时核对前三列只读、单击「新工作表名」一次进入编辑，以及「问题反馈」悬停提示的邮箱文字。

#### c. 【执行规范】

功能源码按菜单登记在 `Operations/WorkbookTools/`，两个窗口经 DialogCatalog、预览和弹窗尺寸树接入。批量命名按簿复核预览与磁盘指纹，先备份有路径的目标，改名后按原格式落盘；首次保存由用户选择路径。项目只在宿主 STA 操作 COM，关闭本次打开的文件并恢复宿主开关。按 R-16 同步配置器、B1 和 C3 的三段版本，按 R-17 运行 Excel 完整模式 BAT。

#### d. 【起手动作】

先读 B0、B3 和下方最新回执，对照 B4 核对入口与实现。离线运行 `WorkbookToolsProbe` 与弹窗相关探针，实机运行 `WorkbookToolsLiveProbe` 核对自建样本。按说明保存文档并退出 WPS 后手动运行 `Excel_Iterate_Setup.exe`，再核对菜单位置、反馈及关于作者的浏览器入口。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 17 日 · Excel-Iterate 1.0.5 命名簿表前三列只读与单击编辑新表名**

基于 `main` 的 `92bf28d` 与本地修改（按 R-16 递增三段版本至 1.0.5，同步 C1 配置器以及 C3 站点配置的当前版本与版本表）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 09:34:58 至 09:42:14，退出码 0。G-11 重建（175.7 秒）与 G-12 后台验证（259.8 秒）均通过，运行标识分别为 `899498d4eb224b9da13c523dabd29912` 和 `99106e1fb3a04eda18f89bc83398a70`。后台实际执行 32 项，无缓存复用，60 个末级功能归档，清单双签名与五份载荷核对通过。

修复「命名簿表」预览前三列可编辑且「新工作表名」需点击两次才进入编辑的问题：`RenameSheetsForm.RefreshButtons` 不再切换整个表格的 `ReadOnly`（该操作会重置列级只读），改为只切换 `new` 列只读，使 `old`、`scope`、`books` 三列保持只读；新增 `grid.CellClick` 处理，点击「新工作表名」列单元格时设为当前格并在非编辑状态调用 `BeginEdit(true)` 一次进入居中编辑。定向复测全部通过：`WorkbookToolsProbe` 660 项 0 失败；`OptimizationUiProbe --workbook-tools` 使用真实 `RenameSheetsForm` 核对构造与刷新后的只读状态、三列只读且 `BeginEdit(false)` 不进入编辑、`new` 列单击一次进入居中编辑，并在 100%、125%、150%、200% 模拟缩放下核对两个簿表窗口默认和最小尺寸布局。生成的 `Ribbon.g.cs` 中 `btnFeedback` 的 `screentip` 为指定邮箱提示，未新增 `supertip`。`AA-Program/Excel_Iterate_Setup.exe` 为 7534592 字节，SHA-256 为 `fad6510816c09f76a88be59803e88e85d42b1eabf5935f135110cba1d1503b0c`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 中安装后的命名簿表点击与「问题反馈」悬停提示待现场验收。[重建摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-naming-single-click/rebuild-run-summary.json>) · [验证摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-naming-single-click/validate-run-summary.json>) · [重建关口日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/899498d4eb224b9da13c523dabd29912/rebuild/G-11.log>) · [后台验证日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/99106e1fb3a04eda18f89bc83398a70/validation/G-12.log>) · [工作簿工具探针](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-naming-single-click/workbook-tools-probe.log>) · [优化界面探针](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-naming-single-click/optimization-ui-probe.log>) · [命名簿表预览](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-naming-single-click/ui-checks/workbooks.renameSheets-default-100.png>)

**第 2 轮 · 12 月 17 日 · Excel-Iterate 1.0.4 簿表工具及反馈入口**

基于 main 的 92bf28d 与本地修改，以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 00:57:58 至 01:04:20，退出码 0。G-11（157.1 秒）和 G-12（224.8 秒）均通过，运行标识分别为 `336d4a6c33bd41cfb7070c216fa15721` 和 `2141d1d4a65e47b48e18ec53e791b7a1`。后台执行 32 项检查，60 个末级功能归档，清单双签名与五载荷核对通过。

离线 WorkbookToolsProbe 660 项，WPS 12.0 自建工作簿探针 26 项通过。按勾选和表名字段复制、源簿状态、公式引用、批量改名后重新打开及首次保存均核对通过。两窗口默认与最小尺寸在 100%、125%、150%、200% 模拟缩放下通过布局核对，命名预览的正文和编辑框均居中。安装包大小 7533568 字节，SHA-256 为 `76721651aa513356ebb32e9db38549502c44fb856e3670223fa98bfc6434f3b6`。安装后的功能区点击和网页跳转留作现场验收。[BAT 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-workbook-tools/excel-bat.log>) · [重建摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-workbook-tools/rebuild-run-summary.json>) · [验证摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-workbook-tools/validate-run-summary.json>) · [后台验证日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/2141d1d4a65e47b48e18ec53e791b7a1/validation/G-12.log>) · [WPS 自建样本日志](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-workbook-tools/workbook-tools-live-final.log>) · [居中布局核对](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-workbook-tools/workbook-tools-ui-final.log>) · [命名簿表预览](<../C-01-ExcelIterate/AD-Temporary Space/build/20261217-workbook-tools/ui-final/workbooks.renameSheets-default-100.png>)

**第 3 轮 · 12 月 16 日 · Excel-Iterate 1.0.3 修复追踪从属空引用扫描报错**

基于 `main` 的 `e6c07ea` 与本地修改（按 R-16 仅对受影响的 Excel-Iterate 递增三段版本至 1.0.3，WordUpdater 保持 1.0.2）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 20:51:32 至 20:57:04，退出码 0。G-11 重建（161.3 秒）与 G-12 后台验证（170.1 秒）均通过，运行标识分别为 `f3a08714941c48049c5b927e0469214e` 和 `8ee9da8de6fe4600ad2f2453b1d555bc`。后台实际执行 32 项，无缓存复用，57 个末级功能归档、清单双签名与五份载荷核对通过。

修复「追踪从属」打开后即报「扫描出错：未将对象引用设置到对象的实例」：`TrackerForm` 在追踪从属模式下仅保留「取消扫描」按钮（`_btnRefresh` 为空），`StartDependentsScan` 对 `_btnRefresh.Enabled = false` 补充判空并在异常分支安全释放 `_scanSession`；同步在 `DependentSnapshotReader` 补充 `UsedRange == null` 空表跳过、在 `DependentTrackerEngine` 将单元格地址/工作表名/工作簿名比对改为大小写无关。定向复测全部通过：`TrackerProbe` 149 项 0 失败（新增非预览追踪从属窗口扫描回归，覆盖 `TRIAL!B1 → A1、E1` 含小写引用与空表跳过）、`UpdateCheckProbe` 178 项、`FormulaProbe` 完整模式 311 项、`PdfToolsProbe` 完整模式、`UiPreviewProbe` 四档缩放 10133 项 0 失败 0 跳过。`AA-Program/Excel_Iterate_Setup.exe` 为 7479808 字节，SHA-256 为 `a3b313273dd5820d8569cf10d256417bdcb025af10c4ee07fc940c46bc9ded8b`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下 `数据表格-10行.xlsx` `TRIAL!B1` 追踪从属待现场验收。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v103/excel-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v103/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v103/validate-run-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/8ee9da8de6fe4600ad2f2453b1d555bc/validation/G-12.log) · [定向探针汇总](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v103/targeted-probes.log)

**第 4 轮 · 12 月 16 日 · Excel-Iterate 1.0.2 消除 PDF 转换黑框终端与修复打开输出目录拒绝访问**

基于 `main` 的 `e6c07ea` 与本地修改（按 R-16 递增三段版本至 1.0.2）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 17:16:20 至 17:23:06，退出码 0。G-11 重建（164.2 秒）与 G-12 后台验证（240.8 秒）均通过，运行标识分别为 `1d3ed474daeb47edb872144a30032051` 和 `b0f21b2058184ae08cd61a776fbfec5c`。后台实际执行 32 项，无缓存复用，57 个末级功能归档、清单双签名与五份载荷核对通过。

针对实机转换 PDF 弹出 Windows Terminal 黑框（`file:///.../PdfWorker.exe`）与点击「打开输出目录」报拒绝访问两项问题完成根治：`build_worker.py` 将 `PdfWorker.exe` 编译目标改为无窗口 `/target:winexe`（GUI 子系统）；`PdfWorkerBridge.Run` 遇 WPS 拦截子进程（`ERROR_ACCESS_DENIED`）时跳过 `UseShellExecute` 直接静默回落隔离 `AppDomain`；「打开输出目录」改为优先通过 `SHParseDisplayName` + `SHOpenFolderAndSelectItems`（`shell32.dll`）与进程外 `Shell.Application` COM 直接通知资源管理器，不从 WPS 派生子进程。定向复测全部通过：`UpdateCheckProbe` 178 项、`FormulaProbe` 完整模式 311 项、`PdfToolsProbe` 完整模式（新增校验 `PdfWorker.exe` PE 子系统为 GUI=2 及 `SHParseDisplayName` 路径解析）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放 10132 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/Excel_Iterate_Setup.exe` 为 7479296 字节，SHA-256 为 `90743fe029aaa77c3a02bad1beb771eec15b1a5ebd069f7754f01ebfd08b4910`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下无黑框转换与打开输出目录待现场验收。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v102/excel-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v102/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v102/validate-run-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/b0f21b2058184ae08cd61a776fbfec5c/validation/G-12.log) · [定向探针汇总](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v102/targeted-probes.log)

**第 5 轮 · 12 月 16 日 · Excel-Iterate 1.0.1 按列筛选提速与默认未选、PDF 交互精简、更新提醒及三段版本规则**

基于 `main` 的 `e6c07ea` 与本地修改（升级至三段版本 1.0.1，同步修订 R-05/R-16 为全局三段格式与逢 9 进 1 递增规则）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 16:36:33 至 16:40:52，退出码 0。G-11 重建（88.4 秒）与 G-12 后台验证（169.6 秒）均通过，运行标识分别为 `fb788241b0d4423b822febee28913c95` 和 `7a09cc60fc93451bab7a4000f2c99f2d`。后台实际执行 32 项，无缓存复用，57 个末级功能归档、清单双签名与五份载荷核对通过。

按列筛选打开与重读时默认全部未勾选以匹配「全选」按钮并删除「恢复原勾选」，同步实现 256 列批量读取、`ReadHiddenRange` 二分读取、`WriteHiddenBatch` 多区域合并隐藏与写后复用核对、`ApplySnapshot` 与 `WM_SETREDRAW` 批量重绘以消除百列筛选卡顿。PDF 工具去除顶部与统计冗余小字及页签下方灰白条纹，将「包含子文件夹」改为与按钮居中对齐的胶囊滑动开关，并在「本次输出目录」右侧新增资源管理器「浏览…」按钮（留空默认处理时选目录）。检查更新默认勾选启动时自动检查，发现新版本通过独立 STA 托管的 Windows 右下角气泡、功能区红点角标与「跳过此版本」提醒。定向复测全部通过：`UpdateCheckProbe` 178 项、`FormulaProbe` 完整模式 311 项（含 105 列批量读取与合并写入基准回归）、`PdfToolsProbe` 完整模式、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）10133 项 0 失败 0 跳过，截图视觉核查通过。`AA-Program/Excel_Iterate_Setup.exe` 为 7477760 字节，SHA-256 为 `b43ec0b5f286a4338b0a931bfab6741b6087d10db873f025ade585e43cda7d2c`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下百列筛选耗时、系统通知与安装器待现场验收。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v101/excel-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v101/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v101/validate-run-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/7a09cc60fc93451bab7a4000f2c99f2d/validation/G-12.log) · [定向探针汇总](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-v101/targeted-probes.log)

**第 6 轮 · 12 月 16 日 · Excel-Iterate 1.0.0 PDF 工具雾蓝玻璃改版、转换修复与按列筛选优化**

基于 `main` 的 `e6c07ea` 与本地修改（同步补齐前期四目录迁移遗留探针路径及误回退的单体模板与单体汇总源码，保持版本 1.0.0）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 12:07:22 至 12:11:01，退出码 0。G-11 重建（84.7 秒）与 G-12 后台验证（133.7 秒）均通过，运行标识分别为 `6252c14cbe7641bd905c2f5c5797cd5a` 和 `f3dfd7053c964345ab29118dfa01848a`。后台实际执行 32 项，无缓存复用，57 个末级功能归档、清单双签名与五份载荷核对通过。

PDF 工具采用雾蓝极简液态玻璃页签与按钮并统一蓝色标题标识，「转为 PDF」与「编辑 PDF」工具栏均删除移除、清空、上移、下移四钮并收拢至列表右键菜单，后台执行补齐直接进程、ShellExecute 与隔离 AppDomain 三层路径并兼容 WPS 单实例 COM 复用。按列筛选默认「包含」搜索，搜索状态下点击「应用」仅保留当前搜索结果中已勾选的列，各按钮与下拉框按 DPI 与字号自适应防截断。检查更新与 WordUpdater 共用 `C-00-Shared` 实现。定向复测全部通过：`UpdateCheckProbe` 144 项、`FormulaProbe` 完整模式 307 项、`PdfToolsProbe` 完整模式（五窗口默认/最小尺寸、内嵌提取、进程外及隔离 AppDomain 回落）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）10158 项 0 失败（跳过 3 项遮挡截图），以及 `PdfWorker` 端到端转换合并、水印与拆分。`AA-Program/Excel_Iterate_Setup.exe` 为 7456768 字节，SHA-256 为 `99f7a5afe178bfc27c40f822d6a17db44f525b46d548c4f9c57ed775cf68466a`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 12.1 下 docx/xlsx 批量转 PDF、按列筛选与检查更新交互待现场验收。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-opt/excel-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-opt/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-opt/validate-run-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/f3dfd7053c964345ab29118dfa01848a/validation/G-12.log) · [定向探针汇总](../C-01-ExcelIterate/AD-Temporary Space/build/20261216-opt/targeted-probes.log)

**第 7 轮 · 12 月 13 日 · Excel-Iterate 1.0.0 弹窗响应、拖动与按列筛选**

基于 `main` 的 `e6c07ea` 与本地修改。首次 G-12 在预设详情控件提前创建句柄时失败，已改为通过详情控件自己的句柄调度格式刷新。完整运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，北京时间 20:24:29 至 20:29:08，退出码 0。G-11 重建、G-12 后台验证通过，运行标识分别为 `1f226ae7d13b45b8abb0f91266775854` 和 `ba48da709a904adebd98b5a496fb9999`。后台实际执行 32 项，无缓存复用，清单双签名与五份载荷核对通过。

按列筛选支持 A:P、第 3 行、2026 精确匹配或包含，核对勾选、应用和撤销。批量插入与删截使用蓝白页签，键盘焦点为实线。独立桌面验证 55 个登记窗口和报表生成并链接模式。H-02 在 build/20261213-popups 中保留同条件离线计时，首次样本与 20 次重复样本分列。四档模拟缩放为 100%、125%、150%、200%。安装包 SHA-256 为 `6b79e54d61d55dc200b48a79ec2334b5d9181ddf71404e4ebe8fe0a63d47cfd8`。未安装、未连接 WPS、未推送或更新 Release。实际宿主前台行为与业务耗时待现场验证。

**第 8 轮 · 12 月 13 日 · Excel-Iterate 1.0.0 安装器布局与平面图标**

基于 `main` 的 `e6c07ea` 和本地修改。首次 G-12 提示内嵌站点配置和 B1 的版本说明不一致，已同步配置。重新以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，北京时间 11:38:43 至 11:43:32，退出码 0。G-11 重建和 G-12 后台验证均通过，运行标识分别为 `78f33c087e1947d39949cde87d4c9fd2` 和 `f6c4de7fe60e4a849fc74c02e69ed020`。后台实际执行 32 项，核对了清单双签名和五份载荷。

Excel-Iterate 安装器使用绿白配色，检查更新改用蓝色圆环上箭头。署名与「功能说明」并排，操作栏左侧显示 Excel-Iterate Version: 1.0.0。覆盖本产品 78 个图标入口，两产品共 82 个独立命令，七档尺寸共 574 张。安装与维护窗口在默认和最小尺寸下检查了四档模拟缩放及本机 120 DPI，验证署名、版本、查看说明、Esc 和忙时关闭保护。未安装或连接 WPS，功能区实际渲染、点击和正式安装仍待现场验收。

`AA-Program/Excel_Iterate_Setup.exe` 为 7401472 字节，SHA-256 为 `39c724496100cf0aa8ba9d6d11fb77529e866ce96504c2c6f6be2f178caa933d`。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/excel2-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/excel2-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/excel2-validate-summary.json) · [安装界面](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/Excel_Iterate-check.txt) · [本机缩放](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/Excel_Iterate-native.txt) · [离线预览](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/preview.html) · [图标检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/ArtProof.log)

**第 9 轮 · 12 月 13 日 · Excel-Iterate 1.0.0 彩色图标与窗口精简**

基于 `main` 的 `e6c07ea` 和本地修改，以完整模式执行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，北京时间 11:00:14 至 11:05:46，退出码 0。G-11 重建和 G-12 后台验证通过，运行标识分别为 `ef85a6b3769b4d6098c3418935ab4ff2` 和 `e66c8994de3c464686c8f37f9933d500`。后台实际执行 32 项，已核对签名与五份载荷。

覆盖 78 个功能区入口。55 个登记窗口共检查 440 种布局，涉及 391 组行内输入和按钮。追踪引用和追踪从属在 100% 下的顶部行高为 77 像素，扫描和短提示结束时收回占位。模拟工作簿复现 L9 引用 L25，确认空闲时 Esc 关闭，合并运行中保护有效。测试工作簿在替换冲突时限次重试并核对摘要。链接助手回归 641 项通过，200 个样本共识别 1200 条链接。

`AA-Program/Excel_Iterate_Setup.exe` 为 7399424 字节，SHA-256 为 `b08e149ff894c40a8a026ceb92507d6b3eed61cb9e33bcff27ae03f75aa75262`。使用四档离线模拟缩放复测默认及最小窗口和安装器。未安装或连接真实 WPS，前台命令、文档操作及实际系统缩放待现场验收。[BAT 日志](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/excel2-bat.log) · [重建摘要](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/excel-validate-summary.json) · [布局](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/catalog.csv) · [打开耗时](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/window-timings.csv) · [追踪样本](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/trace-example.log) · [工作簿样本](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/Bulk.log) · [辅助弹窗](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/Extra.log)

**第 10 轮 · 12 月 13 日 · Excel-Iterate 1.0.0 窗口对齐与批量任务进度**

以 `main` 的 `e6c07ea` 和本地修改运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，完整模式，北京时间 02:24:43 至 02:30:45，退出码 0。G-11 重建和 G-12 后台验证均通过，运行标识分别为 `630ebb5100fc470b818593ad431075ec` 和 `b5aa4a63d6ca4ae090be3f8b3cb821b5`。后台实际执行 32 项，已核对清单签名和五份载荷。

55 个登记窗口按默认及最小尺寸、100% 至 200% 四档模拟缩放检查，440 个布局中识别的 391 组行内按钮与相邻输入框高度和上边缘一致。单体模板与 Notes 的文本框同行按钮在 100% 下均高 24 像素。核对参数聚焦、自动去除 .xlsx 和 .xls 后缀、蓝白数值按钮、批量复制预检和链接助手停止状态。另测 50 份、200 份样本工作簿，分别识别 300、1200 条链接，取消扫描保留原清单。合并抵消首次显示后读取清单，单次成功、失败重试、手选来源三种路径均通过。

`AA-Program/Excel_Iterate_Setup.exe` 为 7380480 字节，SHA-256 为 `355cdd9defb575d7a481ae049115b8e3a9da394a14e8b200b2c173c7fdc43538`。本轮未安装或连接真实 WPS，前台功能区、文档读写及实际系统缩放待现场验收。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/excel4-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/excel-validate-summary.json) · [离线布局检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-ui/catalog.csv) · [交互检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/RenderDialogs-review.log) · [样本扫描](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/Bulk.log) · [首次加载](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/FirstPaint.log)

# 三. WordUpdater 项目档案

## 1. 定位与输出

WPS文字VSTO加载项：逐格链接Excel、更新/查看链接及选择正文顶层表格。曾用名WpsLinkUpdater，仅迁移自身旧身份。命名空间/程序集 `WordUpdater`，唯一安装器[AA-Program/WordUpdater\_Setup.exe](../C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；AD-Temporary Space/build 是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.2，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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
| 检查更新 | WordUpdater·扩展 | — | 检查官网版本清单并对比发布日期，可跳转下载页或开启启动时自动检查 |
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

在仓库根的 `C-02-WordUpdater` 工作。当前分支为 `main`，以 `e6c07ea` 为基准叠加本地更新，版本为 1.0.2（全栈三段版本号），核心产物 `AA-Program/WordUpdater_Setup.exe`。扩展组新增「检查更新」按钮，默认启动自动检查，发现新版触发右下角通知、红点角标并支持「跳过此版本」。PDF 工具采用雾蓝极简玻璃页签、滑动开关与输出目录「浏览…」，`PdfWorker.exe` 改以 `/target:winexe` 编译并直切隔离域消除黑框弹窗，「打开输出目录」改走系统外壳 RPC/COM 修复 WPS 内拒绝访问。必读文件为 [产品配置](../C-02-WordUpdater/AA-Program/C2-Wordupdater_Configure.py) 和下方最近十轮交付证据。

#### b. 【目标与验收】

核对安装器显示 `WordUpdater Version: 1.0.2`，实测 WPS 内 PDF 转换不弹出黑框终端且「打开输出目录」正常打开资源管理器无拒绝访问；同步核对扩展组「检查更新」与自动检查通知、红点角标及 18 个登记窗口四档缩放。正式安装与真实 WPS 点击待现场验收。

#### c. 【执行规范】

使用 .NET Framework 4.8、C# 5 和 Python 3.10 以上。按 R-16 规则以后每次修改交付默认递增 `+0.0.1`（逢 9 进 1），正式产物经 Word BAT 完整模式更新并核对 G-14／G-15。后台验证与离线探针不连接用户 WPS、不自动安装。检查更新与 PDF 工具共享源码仅在 `C-00-Shared` 维护，产品内保留薄入口。

#### d. 【起手动作】

核对配置三段版本 1.0.2 与本轮交付回执，运行 `UpdateCheckProbe` 与 `PdfToolsProbe`（含 `PdfWorker.exe` GUI 子系统与外壳 PIDL 解析断言），用 `Get-FileHash` 比对 `WordUpdater_Setup.exe` 摘要后，在完全退出 WPS 后手动安装验收。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 16 日 · WordUpdater 1.0.2 消除 PDF 转换黑框终端与修复打开输出目录拒绝访问**

基于 `main` 的 `e6c07ea` 与本地修改（按 R-16 递增三段版本至 1.0.2）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 17:14:01 至 17:16:20，退出码 0。G-14 重建（94.1 秒）与 G-15 后台验证（44.5 秒）均通过，运行标识分别为 `cb747d1fad6a494abe41fd72474f292d` 和 `db6fbc2bec3d404da3682cbd08d9e2dd`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 根治两项实机问题：`PdfWorker.exe` 改以无窗口 `/target:winexe`（GUI 子系统）编译并在 WPS 拦截子进程时跳过 `UseShellExecute` 直接静默回落隔离 `AppDomain`，彻底消除转换弹出黑框终端；「打开输出目录」改为优先调用 `SHParseDisplayName` + `SHOpenFolderAndSelectItems`（`shell32.dll`）与进程外 `Shell.Application` COM 直接通知资源管理器，避免 WPS 内点击报拒绝访问。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式（含 GUI 子系统 PE 校验与 PIDL 路径解析）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放 1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5201408 字节，SHA-256 为 `314ff4691d7d6df76aa575d8088557fe4a15a5fdd1a37373fd3666172a87dc0b`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下无黑框转换与打开输出目录待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/word-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/validate-run-summary.json) · [后台验证日志](../C-02-WordUpdater/AD-Temporary Space/build/runs/db6fbc2bec3d404da3682cbd08d9e2dd/validation/G-15.log) · [定向探针汇总](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/targeted-probes.log)

**第 2 轮 · 12 月 16 日 · WordUpdater 1.0.1 PDF 交互精简、更新提醒自动化与三段版本规则**

基于 `main` 的 `e6c07ea` 与本地修改（升级至三段版本 1.0.1，同步修订 R-05/R-16 为全局三段格式与逢 9 进 1 递增规则）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 16:35:07 至 16:36:33，退出码 0。G-14 重建（52.6 秒）与 G-15 后台验证（33.7 秒）均通过，运行标识分别为 `71c8df20c7564a1cb61aa1167ee5c612` 和 `a4b00bfb8f9a47ccafd395205c328235`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 升级：PDF 工具去除顶部与统计冗余小字及页签下方灰白条纹，将「包含子文件夹」改为居中对齐的胶囊滑动开关，并在「本次输出目录」右侧新增资源管理器「浏览…」按钮（留空默认处理时选目录）。检查更新默认勾选启动时自动检查，发现新版本通过独立 STA 托管的 Windows 右下角气泡、功能区红点角标与「跳过此版本」提醒，界面与安装器统一显示三段版本 1.0.1。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1512 项 0 失败 0 跳过，截图视觉核查通过。`AA-Program/WordUpdater_Setup.exe` 为 5199872 字节，SHA-256 为 `12b2478f3066504ae242ed4e9b686f4bbc4259c6472c27850778e5a6e5ff6991`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 通知、红点角标、PDF 浏览目录与安装器待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/word-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/validate-run-summary.json) · [后台验证日志](../C-02-WordUpdater/AD-Temporary Space/build/runs/a4b00bfb8f9a47ccafd395205c328235/validation/G-15.log) · [定向探针汇总](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/targeted-probes.log)

**第 3 轮 · 12 月 16 日 · WordUpdater 1.0.0 新增检查更新按钮与 PDF 工具升级**

基于 `main` 的 `e6c07ea` 与本地修改（同步补齐前期四目录迁移遗留探针路径，保持版本 1.0.0）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 12:05:59 至 12:07:22，退出码 0。G-14 重建（50.6 秒）与 G-15 后台验证（32.0 秒）均通过，运行标识分别为 `3cb5ae5389a24221b72ebcb3083bd944` 和 `06d43ec1c29440ee81178c006e9367e0`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

在 WordUpdater 主选项卡「扩展」分组「Agent扩展」右侧新增「检查更新」命令按钮，图标（蓝色圆环上箭头）与弹窗样式与 Excel-Iterate 保持一致，核心实现与探针由 `C-00-Shared` 共用并对接官网清单 `products.word`（1.0.0 发布日 12 月 13 日）。PDF 工具同步升级雾蓝极简液态玻璃页签与按钮、删除工具栏四钮并保留右键菜单兜底，以及三层执行与 WPS 单实例 COM 兼容。定向复测全部通过：`UpdateCheckProbe` 144 项、`PdfToolsProbe` 完整模式（五窗口预览、进程外及隔离 AppDomain 回落）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5185536 字节，SHA-256 为 `39753049a5dcf095c50fd45fd0c5f0d31efbdfd476ff9f0b48a80ef014794e3e`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 功能区点击、检查更新弹窗及 PDF 转换待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/word-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/validate-run-summary.json) · [后台验证日志](../C-02-WordUpdater/AD-Temporary Space/build/runs/06d43ec1c29440ee81178c006e9367e0/validation/G-15.log) · [定向探针汇总](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/targeted-probes.log)

**第 4 轮 · 12 月 13 日 · WordUpdater 1.0.0 共享窗口恢复与拖动预览**

基于 `main` 的 `e6c07ea` 与本地修改。首次重建清理同名对照文件后重试。文档缓存替换曾报错，独立复测两次均通过。跨产品缓存检查期间遇到 Excel 源码变化，固定源码后重跑。完整运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 20:18:29 至 20:20:32，退出码 0。G-14 重建、G-15 后台验证通过，运行标识分别为 `656da54bf3ca47bdbf9fe58770d9d92c` 和 `5514833594864d4fb71bdb2d6760ea54`。后台实际执行 25 项，无缓存复用，清单双签名与五份载荷核对通过。

共享控件支持恢复最小化窗口和拖动参考线。GripProbe 在独立桌面核对窗口归属、恢复、松手提交、Esc、失去捕获和两种方向的分隔条。17 个登记窗口覆盖默认与最小尺寸，安装器检查安装与维护两种界面。四档模拟缩放为 100%、125%、150%、200%。安装包 SHA-256 为 `94f186275a3bff318f70dc98e08113b9f029412c982681ccfcd16e4092ace05d`。未安装、未连接 WPS、未推送或更新 Release。实际宿主前台行为与业务耗时待现场验证。

**第 5 轮 · 12 月 13 日 · WordUpdater 1.0.0 安装器布局与平面图标**

基于 `main` 的 `e6c07ea` 和本地修改。首次 G-15 的配置测试仍要求三行小图标，已改为核对三个大图标的顺序、尺寸和命令 ID。重新以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 11:36:44 至 11:38:43，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `4959b54ed68c466b80fb2235f43eec5f` 和 `ceb0ed3e0e134dcc906e9ee3c66368d2`。后台实际执行 25 项，核对了清单双签名和五份载荷。

WordUpdater 安装器使用蓝白配色，更新链接、链接Excel、查看链接改用 32 逻辑像素的大图标并排显示。署名与「功能说明」并排，操作栏左侧显示 WordUpdater Version: 1.0.0。覆盖本产品 38 个图标入口，两产品共 82 个独立命令，七档尺寸共 574 张。安装与维护窗口在默认和最小尺寸下检查了四档模拟缩放及本机 120 DPI，验证署名、版本、查看说明、Esc 和忙时关闭保护。未安装或连接 WPS，功能区实际渲染、点击和正式安装仍待现场验收。

`AA-Program/WordUpdater_Setup.exe` 为 5124096 字节，SHA-256 为 `a7062dfcd63bf91743ab0632f2dda280977ef952f95e6f31164c2ab1a631c1d1`。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-validate-summary.json) · [安装界面](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/WordUpdater-check.txt) · [本机缩放](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/WordUpdater-native.txt) · [离线预览](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/preview.html) · [图标检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/ArtProof.log)

**第 6 轮 · 12 月 13 日 · WordUpdater 1.0.0 彩色图标与窗口精简**

基于 `main` 的 `e6c07ea` 和本地修改，以完整模式执行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 10:52:54 至 10:54:47，退出码 0。G-14 重建和 G-15 后台验证通过，运行标识分别为 `8bab7646e83e4db791c3099f595ddab5` 和 `fb823ee1e90e4ffc9ca4ee24b7b03b2f`。后台实际执行 25 项，已核对签名与五份载荷。

覆盖 38 个功能区入口。17 个登记窗口共检查 136 种布局，涉及 12 组行内输入和按钮。查看链接、Agent-Evo、PDF 工具和安装器统一应用蓝白底色、分组图标和状态提示。验证内置图案与自定义图片优先级、文档缓存修复和原生关闭。

`AA-Program/WordUpdater_Setup.exe` 为 5122048 字节，SHA-256 为 `6dc0f5e59e032615d226a432b9798cb546fab2cc6912a5e8f72be64de4f3f4a5`。使用四档离线模拟缩放复测默认及最小窗口和安装器。未安装或连接真实 WPS，前台命令、文档操作及实际系统缩放待现场验收。[BAT 日志](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word2-bat.log) · [重建摘要](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word-validate-summary.json) · [布局](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/catalog.csv) · [打开耗时](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/window-timings.csv)

**第 7 轮 · 12 月 13 日 · WordUpdater 1.0.0 查看链接与共享界面**

以 `main` 的 `e6c07ea` 和本地修改运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，完整模式，北京时间 02:12:29 至 02:14:42，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `94b941c4a4334e8f9e03b8f34de79f6e` 和 `ed7cc05f4e6248a89d1b5d7906c08e7d`。后台实际执行 25 项，已核对清单签名和五份载荷。

17 个登记窗口完成默认及最小尺寸、100% 至 200% 四档模拟缩放检查，136 个布局中识别的 12 组行内控件均对齐。查看链接窗口首屏显示后再扫描，支持扫描、更新与中断链接的进度反馈，表单离线检查通过 58 项。同步核对 Agent-Evo、PDF 工具及安装器控件。

`AA-Program/WordUpdater_Setup.exe` 为 5101056 字节，SHA-256 为 `8207839a88ed1ce0a142069dbf8c92573ee719894c8da2bf4b7f89ac479ca9fa`。本轮未安装或连接真实 WPS，前台功能区、文档读写及实际系统缩放待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word3-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word-validate-summary.json) · [离线布局检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-ui/catalog.csv)

**第 8 轮 · 12 月 12 日 · WordUpdater 0.9.9 联合重建**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

G-14、G-15、G-16 通过，Word 后台执行 25 项检查。WordUpdater 沿用 0.9.9，功能与回调保持不变，随本轮内嵌资源重新构建并验证五份载荷。未安装或连接真实 WPS，前台宿主操作待验收。`WordUpdater_Setup.exe` 为 5080064 字节，SHA-256 为 `4c797f2c08832bea4ab2fd57daba7c096cb740163f8dbc63047daf8e66f83e43`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/current-delivery.json)

**第 9 轮 · 12 月 12 日 · PR #30 联合重建 WordUpdater**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。G-14 至 G-16 通过，Word 后台回归完成，清单双签名、五载荷及内嵌资源核验通过。未运行前台窗口和 WPS 实机验收。版本 0.9.9，`WordUpdater_Setup.exe` 为 5080576 字节，SHA-256 为 `26115bc840037d396895cbfdab4ae391108da5df3ee3f2e30ae7a10372a8cef0`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/current-delivery.json)

**第 10 轮 · 12 月 5 日 · 随 PR #28 完整联合重建 WordUpdater**

XyCabin 联合 BAT 完整验证，北京时间 01:28:29 至 01:33:32，退出码 0。联合重建标识 `699416d0ed0044caa38d1eaac64b54e7`，G-23 标识 `2362641ea9034676af9a73ac17a460d2`。G-14 与 G-15 通过，两份清单及五载荷通过联合核验。版本 0.9.9，`WordUpdater_Setup.exe` 为 5025280 字节，SHA-256 为 `e19896b004584fbae81f7baea1830d0994f6f4767e08543b80bb4d4f04378f44`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/validate-run-summary.json)

# 四. XyCabin 项目档案

## 1. 定位、关系与源码地图

网站介绍两个加载项，提供指南/版本/下载、开发流程、反馈与音乐；邮件/网盘需要网络。HTML内嵌CSS、JS、SVG、MP3和下载指引PNG，无CDN、外部字体、fetch邻近文件依赖。AA-Program/XyCabin.html独立网页含两EXE；两DLL资源是同一无EXE快照。Website不是第三个WPS加载项，不产第三份EXE。

| 当前源码                                         | 职责                            |
| -------------------------------------------- | ----------------------------- |
| AA-Program/C3-XycabinSite_Configure.py       | 唯一品牌、文案、指南、版本、颜色、声音和下载配置      |
| AC-Original Code/src/site_core.py、site_template.html | 校验/转义/序列化、单页布局及通用交互           |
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

在仓库根的 `C-03-Website·Xycabin` 工作。当前分支为 `main`，本轮以 `e6c07ea` 为基准，包含本地界面和版本更新。核心产物为 `AA-Program/XyCabin.html`，站点源码配置对应 Excel-Iterate 1.0.1 和 WordUpdater 1.0.1。独立 HTML 及内含安装包以最近一次联合交付证据为准。必读文件为 [站点配置](../C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py)、[下载实现](../C-03-Website·Xycabin/AC-Original Code/src/site_downloads.js) 和下方最近十轮交付证据。按完整重建通过关口数、联合收尾通过关口数及内嵌 EXE 字节一致包数核对回执。

#### b. 【目标与验收】

验收离线打开、版本和本地下载。在独立目录用浏览器以 `file://` 打开本轮 HTML，核对两个产品的版本、指南与下载入口。各下载一个安装包，逐个比对文件名、字节数和 SHA-256，目标为两份下载内容均与本地独立包一致。可直接复核本地产物、运行前端门禁并在测试目录下载。遇到浏览器阻止下载时保存提示、版本和页面入口，待两包均能保存且摘要匹配后登记通过。GitHub Release 的处理另按发布任务安排。

#### c. 【执行规范】

Windows 上使用 Python 3.10 以上和 Node.js。收到用户明确的联合打包要求后，用 `AA-Program/一键重建并打包.bat` 选项 2，冻结正文和签名配置，按退出码、18 个构建关口和 G-23 核对结果。回填三处交付证据后运行 `python "AC-Original Code/src/tools/layout_probe.py" --strict-evidence`，复核剔除审计节后的正文摘要。记录浏览器版本、本地 HTML 摘要、各下载文件大小与 SHA-256。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

先核对 `git status --short --branch`、交付提交、站点配置版本和本轮收尾标识。用 `Get-FileHash` 核对 HTML 与两包。摘要相符后复制 HTML 到独立目录，打开离线页并开始两次下载，逐条填入结果。发生摘要偏差时保留原产物和回执，检查网页与独立包的交付源是否对应。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 12 日 · XyCabin 两款安装包与下载清单核对**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

核对页面、两个产品的版本说明和下载路由。Excel-Iterate 为 1.0.0，WordUpdater 为 0.9.9。解码页面中的两份安装包后，逐字节比对同轮独立安装包，结果一致。本轮只生成本地文件，未上传到网站或 GitHub。未安装或连接真实 WPS，前台宿主操作待验收。`XyCabin.html` 为 18540675 字节，SHA-256 为 `1eda41235efcb5e232e0f7173e23eb1ebcf355d5ececa49e3e52fa402df74e03`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/current-delivery.json) · [文件核对](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/verified.json)

**第 2 轮 · 12 月 12 日 · PR #30 联合打包与离线下载核对**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。18 个构建关口与独立 G-23 均通过。离线网页内嵌的两份安装包与本地 EXE 逐字节一致。`XyCabin.html` 为 18518997 字节，SHA-256 为 `b1ae0e1115ccd2ed045f4be82bf8ab88d8ad8172b38ec44177f9002718036c12`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/current-delivery.json)

**第 3 轮 · 12 月 5 日 · PR #28 联合构建与 GitHub Release 核验**

XyCabin 联合 BAT 完整验证，北京时间 01:28:29 至 01:33:32，退出码 0。联合重建标识 `699416d0ed0044caa38d1eaac64b54e7`，G-23 标识 `2362641ea9034676af9a73ac17a460d2`。18 个构建关口与 G-23 通过。`XyCabin.html` 为 18164932 字节，SHA-256 为 `9a64e535910d643faa8812cbaaa54ff3c55758674f33af2587dc14f940a09fe0`。HTML 内嵌的两个安装包与独立附件逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/validate-run-summary.json)

Django 59 项测试通过，覆盖统一清单、分产品接口和未发布产品。[Django 回归日志](../C-03-Website·Xycabin/AD-Temporary Space/build/pr28-server-test/django-test.log)

GitHub Release `v0.9.9` 的标签指向构建提交 `2a5efdd033a391791f082f0d6ce4dd32b81faa18`。三个附件重新下载后，大小与 SHA-256 均与本地正式产物一致。旧附件、说明与标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9) · [发布前记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261205-013425/release-before.json) · [发布后记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261205-013425/release-after.json)

**第 4 轮 · 12 月 3 日 · 同批重建两安装器和离线站点**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。18 个构建关口和 G-23 通过。`XyCabin.html` 为 18104856 字节，SHA-256 为 `eba4c935bf3f27707e4f1b97e56a47e21c9604b81298f5689d7131581970fc76`。 离线 HTML 内嵌的两个安装器与本轮独立安装包逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/validate-run-summary.json)

GitHub Release `v0.9.9` 的标签指向联合构建提交 `2b78158092a44ad8eb4393b0b969179a2aac9fbd`。三个附件重新下载后的大小与 SHA-256 均与本地正式产物一致，发布说明同步记录了构建提交和附件摘要。旧附件、说明和标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9) · [发布前记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261203-165501/release-before.json) · [发布后记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261203-165501/release-after.json)

**第 5 轮 · 12 月 3 日 · 网站更新清单按插件发布**

网站分别提供 Excel-Iterate 与 WordUpdater 的更新清单，清单包含产品标识、版本及同站下载入口。双清单生成、产品隔离及站点自检通过。本环境缺少 Django 依赖，动态接口测试未执行。见[站点自检](../C-01-ExcelIterate/AD-Temporary Space/build/product-update-site.log)及[Django 测试日志](../C-03-Website·Xycabin/AD-Temporary Space/build/product-update-django.log)。

**第 6 轮 · 12 月 3 日 · 官网公开 Excel 版本信息**

新增官网 /update.json。动态站点只公布可下载的 Excel 版本，静态站点从同一份发布网页导出清单。静态清单导出及站点自检通过。当前环境缺少 Django 依赖，服务端测试未运行，官网上线状态待核对。见[站点自检](../C-01-ExcelIterate/AD-Temporary Space/build/website-only-update-site.log)及[Django 测试日志](../C-03-Website·Xycabin/AD-Temporary Space/build/website-only-update-django.log)。

**第 7 轮 · 11 月 25 日 · 网站联合完整验证与 G-23**

最近一次网站联合打包在 11 月 25 日运行 [网站联合 BAT](../C-03-Website·Xycabin/AA-Program/一键重建并打包.bat)，选择「2. 完整验证」。北京时间 01:54:32 至 01:59:09，退出码 0。18 个重建关口及 G-23 通过。重建标识 `f2e51caeaacc47e5b34aa7425c3874bd`，收尾标识 `3fda4f22f75040399379c10be3944f0d`。见 [BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/v0998-bat-20261125-015432.log)、[本轮交付数据](../C-03-Website·Xycabin/AD-Temporary Space/build/v0998-delivery-f2e51caeaacc.json)。

`XyCabin.html` 为 14591511 字节，SHA-256 为 `29cc83d9e58436f1f44f860428e9c53e562a14a85838bc68c81684222edc02b0`。该次联合打包核对了网页内嵌安装包与同轮独立安装包逐字节一致 2 份，版本均为 0.9.9。实际浏览器离线下载由现场验收记录。
