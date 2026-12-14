**三项目档案与版本**

最后更新：2026-12-13 ｜ Excel-Iterate **1.0.0.0** ｜ WordUpdater **1.0.0.0** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。本轮 Excel-Iterate 版本为 1.0.0.0，WordUpdater 版本为 1.0.0.0。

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

版本来源与归并规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.0.0，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

| 版本      | 重要变更                                                                                                                                                                                                 |
| ------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 0.9.5.0 | 1. 首次提供WPS表格加载项，支持引用与从属追踪；2. 采用VSTO构建，提供单文件安装包。                                                                                                                                                      |
| 0.9.6.0 | 1. 完善引用与从属追踪；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。                                                                                                                                                   |
| 0.9.7.0 | 1. 新增公式封装与计算、筛选增强、链接助手和工作表目录；2. 改善选区兼容与目录显示；3. 新增Agent-Evo选项卡、离线文档预览及网站入口。                                                                                                                           |
| 0.9.8.0 | 1. 新增文件整理与清单改名、链接清单保存替换，支持取消还原与确认清理；2. 改善筛选与反馈；3. Agent-Evo提供离线文档及树形尺寸设置；4. XyCabin提供离线下载、音乐和独立音量。                                                                                                   |
| 0.9.9.0 | 1. 新增文件整理、OCR 清单、批量命名与合并抵消，改进追踪、预览和网格显示；2. 链接助手支持按来源断链和整簿恢复，允许替换到暂缺文件；3. 工作表批量操作支持预览、格式设置及撤销；4. 更新内嵌说明与开发文档。 |
| 1.0.0.0 | 1. 采用平面线条图标与蓝白界面，精简追踪窗口和底部操作栏，更新数值调节按钮，安装器采用绿白配色；2. 单体模板生成支持路径粘贴、参数聚焦，先去除 Excel 后缀再裁剪；3. 表头匹配更名为表头匹配合并；4. 批量复制数据、链接助手等显示任务进度，优化窗口响应；5. 检查更新显示两个版本的发布日期。 |


## 3. 当前命令按钮概览

本表以配置器 BUTTONS 与 EXTRA_TABS 为准，保留顶层功能概览。逐项源码路径、回调与共用依赖统一见 [B4-Code Index](<B4-Code Index.md>)；Agent-Evo 默认隐藏，显示名称和排序可由用户自定。

| 命令按钮 | 选项卡与分组 | 子选项 | 功能摘要 |
| --- | --- | --- | --- |
| 追踪引用 | Excel-Iterate·数据 | — | 解析当前单元格公式，逐项展开被引用单元格的详情；错误行红字，选中后可「显示错误来源」回溯定位源头格并跳转 |
| 追踪从属 | Excel-Iterate·数据 | — | 遍历所有已打开工作簿，找出哪些单元格的公式引用了当前单元格 |
| 筛选增强 | Excel-Iterate·数据 | 按列筛选、快捷高筛 | 按指定列范围与表头行精确匹配或包含搜索，按勾选显示列 |
| 审计工具箱 | Excel-Iterate·数据 | 批量复制数据、批量生成过程表、表头匹配合并、合并抵消（往来抵消、收入成本抵消） | 按表头列名批量匹配多个工作簿，把列数据合并到目标工作簿；往来抵消按列映射生成抵消分录，收入成本抵消按三维聚合生成矩阵式底稿（借贷恒等式保证平衡），两者均写入前备份、可一键还原 |
| 一键转换 | Excel-Iterate·操作 | 文本提取与过滤、批量插入与删截、工作表批量操作 | 转换选区内容，预览并替换同名表的文字或底层数值，批量设置格式。 |
| 一键公式 | Excel-Iterate·操作 | 进行公式封装（IFERROR、ROUND、ABS、自定义函数）、移除公式封装、数值计算、相对-绝对转换、公式-数值转换 | 在预填参数或确认窗口应用，可撤销最新对应批次。 |
| 文件操作 | Excel-Iterate·操作 | 批量处理（文件批量整理、文件批量命名、文件提取名称）、PDF 工具（转为 PDF、编辑 PDF） | 文件批量整理（支持分类、去重、按类型及按工作表单元格名称仅保留/仅删除）、命名、名称提取；当前文档或批量转 PDF，以及 PDF 水印、拆分和合并。 |
| 链接助手 | Excel-Iterate·操作 | — | 扫描普通及名称外链、工作表文件超链接和本簿跳转，按行替换或断开。工作表超链接支持相对路径和本簿工作表定位，D 列提示填写方式。支持从「单元格路径清单」逐格读取并去重。全部成功或回退成功后将临时文件送入回收站。自动回退失败时保留最新一代执行前 .xlsx 副本与本批日志 |
| 生成目录 | Excel-Iterate·操作 | — | 链接全部工作表，隐藏表点击后显示并跳转 |
| 问题反馈 | Excel-Iterate·反馈 | — | 有BUG或新增功能请发送邮箱（打开 QQ 邮箱网页版） |
| Agent扩展 | Excel-Iterate·扩展 | — | 显示或隐藏 Agent-Evo 选项卡（开关，按用户记住选择） |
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

批量复制数据在 `Data/AuditToolbox/DataMigration/` 下，支持源、目标从文件管理器或工作表路径清单导入，按位置配对并显示清单异常。批量生成过程表在 `Data/AuditToolbox/BatchProcessSheets/` 下，分为四项报表生成子功能及独立的三步报表生成并链接流程。检查更新位于 `Extensions/UpdateCheck/`，链接助手位于 `Operations/LinkAssistant/`。以上路径均相对于 `C-01-ExcelIterate/AC-Original Code/ExcelIterate/`。八个窗口共用 `_Shared/ExcelTaskUi.cs` 的蓝白基础样式与布局辅助方法。


单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python "AC-Original Code/rebuild.py" --background --mode full，再运行 python "AC-Original Code/validate.py" --background --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"。候选包使用 --installer-output 写入 AD-Temporary Space/build，并通过 validate.py 的 --installer 指定。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

Excel-Iterate 当前版本为 1.0.0.0，基于 main 的 e6c07ea。交付物为 `AA-Program/Excel_Iterate_Setup.exe`。安装器采用绿白配色，顶部署名位于「功能说明」左侧，底部版本与操作按钮同排。加载项的行内按钮跟随相邻输入控件的实际高度。单体模板生成支持粘贴路径、参数聚焦和自动处理后缀。表头匹配合并保留原控件 ID。拖动分区时蓝线预览，松开后一次提交。重复调用已打开的功能时恢复其窗口。批量插入与删截使用蓝白页签和键盘焦点实线。按列筛选支持手填或框选范围并指定表头行。批量复制数据和链接助手显示进度。检查更新按官网清单比较四段版本号，同版本优先显示清单日期。本地 1.0.0.0 的发布日为 12 月 12 日，旧版 0.9.9.8 沿用 12 月 1 日的发布记录。缺少版本记录时显示「未提供」。

#### b. 【目标与验收】

加载项主体采用蓝白配色，功能区使用平面线条图标，检查更新使用蓝色。检查最小化后再次点击能否恢复、拖动时按 Esc 是否只取消拖动。以 A3:P3 测试重复的 2026 表头，核对仅勾选匹配列、应用及撤销后范围外列保持原样。检查右上角关闭、Esc 退出和运行中保护。追踪窗口保留摘要和操作提示，空闲时收起进度条和空提示行。检查 Notes、单体模板、表头匹配合并、文件处理等窗口中输入框与同排按钮的上下边缘，确认导航和底部操作区仍可用。核对两个版本号下方的发布日期、更新说明、重试与下载状态。预检前后分别检查操作栏及参数定位，展开列表再恢复时保留输入。多文件 Notes 只显示一个读取预检入口。批量复制主窗口由右上角关闭，清单页的叉号只返回主窗口。链接助手切换范围后需要重新扫描，路径清单与日志可互相跳转。

#### c. 【执行规范】

功能源码位于 `AC-Original Code/ExcelIterate/`，共用样式集中在 `_Shared/ExcelTaskUi.cs`。保留主线程与独立界面的边界，预览禁止写入真实工作簿。链接助手离线探针使用系统临时目录下的独立工作簿，检查替换失败回滚和缓存一致性。真实工作簿操作仍按原有规则执行，现场验收应使用隔离副本。按 R-17 分别运行两款加载项的完整重建及后台验证，独立离线站点按联合交付流程另行生成。

#### d. 【起手动作】

先读 B0、B3 和下方最新回执，再对照 B4 核对入口与实现。运行 `UpdateCheckProbe` 验证模拟清单、网络失败和重试，用 `SingleSummaryLiveProbe --report-layout-only` 检查五个过程表窗口的最小布局和 150% 缩放，使用 `DataMigrationProbe`、`WorkbookToolsProbe` 核对预检、清单与回滚。按需在隔离的 WPS 实例复核工作簿选择、保存和回退。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 13 日 · Excel-Iterate 1.0.0.0 弹窗响应、拖动与按列筛选**

基于 `main` 的 `e6c07ea` 与本地修改。首次 G-12 在预设详情控件提前创建句柄时失败，已改为通过详情控件自己的句柄调度格式刷新。完整运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，北京时间 20:24:29 至 20:29:08，退出码 0。G-11 重建、G-12 后台验证通过，运行标识分别为 `1f226ae7d13b45b8abb0f91266775854` 和 `ba48da709a904adebd98b5a496fb9999`。后台实际执行 32 项，无缓存复用，清单双签名与五份载荷核对通过。

按列筛选支持 A:P、第 3 行、2026 精确匹配或包含，核对勾选、应用和撤销。批量插入与删截使用蓝白页签，键盘焦点为实线。独立桌面验证 55 个登记窗口和报表生成并链接模式。H-02 在 build/20261213-popups 中保留同条件离线计时，首次样本与 20 次重复样本分列。四档模拟缩放为 100%、125%、150%、200%。安装包 SHA-256 为 `6b79e54d61d55dc200b48a79ec2334b5d9181ddf71404e4ebe8fe0a63d47cfd8`。未安装、未连接 WPS、未推送或更新 Release。实际宿主前台行为与业务耗时待现场验证。

**第 2 轮 · 12 月 13 日 · Excel-Iterate 1.0.0.0 安装器布局与平面图标**

基于 `main` 的 `e6c07ea` 和本地修改。首次 G-12 提示内嵌站点配置和 B1 的版本说明不一致，已同步配置。重新以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，北京时间 11:38:43 至 11:43:32，退出码 0。G-11 重建和 G-12 后台验证均通过，运行标识分别为 `78f33c087e1947d39949cde87d4c9fd2` 和 `f6c4de7fe60e4a849fc74c02e69ed020`。后台实际执行 32 项，核对了清单双签名和五份载荷。

Excel-Iterate 安装器使用绿白配色，检查更新改用蓝色圆环上箭头。署名与「功能说明」并排，操作栏左侧显示 Excel-Iterate Version: 1.0.0。覆盖本产品 78 个图标入口，两产品共 82 个独立命令，七档尺寸共 574 张。安装与维护窗口在默认和最小尺寸下检查了四档模拟缩放及本机 120 DPI，验证署名、版本、查看说明、Esc 和忙时关闭保护。未安装或连接 WPS，功能区实际渲染、点击和正式安装仍待现场验收。

`AA-Program/Excel_Iterate_Setup.exe` 为 7401472 字节，SHA-256 为 `39c724496100cf0aa8ba9d6d11fb77529e866ce96504c2c6f6be2f178caa933d`。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/excel2-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/excel2-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/excel2-validate-summary.json) · [安装界面](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/Excel_Iterate-check.txt) · [本机缩放](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/Excel_Iterate-native.txt) · [离线预览](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/preview.html) · [图标检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/ArtProof.log)

**第 3 轮 · 12 月 13 日 · Excel-Iterate 1.0.0.0 彩色图标与窗口精简**

基于 `main` 的 `e6c07ea` 和本地修改，以完整模式执行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，北京时间 11:00:14 至 11:05:46，退出码 0。G-11 重建和 G-12 后台验证通过，运行标识分别为 `ef85a6b3769b4d6098c3418935ab4ff2` 和 `e66c8994de3c464686c8f37f9933d500`。后台实际执行 32 项，已核对签名与五份载荷。

覆盖 78 个功能区入口。55 个登记窗口共检查 440 种布局，涉及 391 组行内输入和按钮。追踪引用和追踪从属在 100% 下的顶部行高为 77 像素，扫描和短提示结束时收回占位。模拟工作簿复现 L9 引用 L25，确认空闲时 Esc 关闭，合并运行中保护有效。测试工作簿在替换冲突时限次重试并核对摘要。链接助手回归 641 项通过，200 个样本共识别 1200 条链接。

`AA-Program/Excel_Iterate_Setup.exe` 为 7399424 字节，SHA-256 为 `b08e149ff894c40a8a026ceb92507d6b3eed61cb9e33bcff27ae03f75aa75262`。使用四档离线模拟缩放复测默认及最小窗口和安装器。未安装或连接真实 WPS，前台命令、文档操作及实际系统缩放待现场验收。[BAT 日志](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/excel2-bat.log) · [重建摘要](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/excel-validate-summary.json) · [布局](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/catalog.csv) · [打开耗时](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/window-timings.csv) · [追踪样本](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/trace-example.log) · [工作簿样本](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/Bulk.log) · [辅助弹窗](../C-01-ExcelIterate\AD-Temporary Space\build\20261213-icons/Extra.log)

**第 4 轮 · 12 月 13 日 · Excel-Iterate 1.0.0.0 窗口对齐与批量任务进度**

以 `main` 的 `e6c07ea` 和本地修改运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat`，完整模式，北京时间 02:24:43 至 02:30:45，退出码 0。G-11 重建和 G-12 后台验证均通过，运行标识分别为 `630ebb5100fc470b818593ad431075ec` 和 `b5aa4a63d6ca4ae090be3f8b3cb821b5`。后台实际执行 32 项，已核对清单签名和五份载荷。

55 个登记窗口按默认及最小尺寸、100% 至 200% 四档模拟缩放检查，440 个布局中识别的 391 组行内按钮与相邻输入框高度和上边缘一致。单体模板与 Notes 的文本框同行按钮在 100% 下均高 24 像素。核对参数聚焦、自动去除 .xlsx 和 .xls 后缀、蓝白数值按钮、批量复制预检和链接助手停止状态。另测 50 份、200 份样本工作簿，分别识别 300、1200 条链接，取消扫描保留原清单。合并抵消首次显示后读取清单，单次成功、失败重试、手选来源三种路径均通过。

`AA-Program/Excel_Iterate_Setup.exe` 为 7380480 字节，SHA-256 为 `355cdd9defb575d7a481ae049115b8e3a9da394a14e8b200b2c173c7fdc43538`。本轮未安装或连接真实 WPS，前台功能区、文档读写及实际系统缩放待现场验收。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/excel4-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/excel-validate-summary.json) · [离线布局检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-ui/catalog.csv) · [交互检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/RenderDialogs-review.log) · [样本扫描](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/Bulk.log) · [首次加载](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-ui/FirstPaint.log)

**第 5 轮 · 12 月 12 日 · Excel-Iterate 1.0.0.0 八个窗口改版**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

G-11、G-12、G-13 通过，Excel 后台执行 32 项检查。检查更新、五个批量生成过程表窗口、批量复制数据和链接助手统一蓝白红配色。对比升级、同版本、旧清单和断网状态，核对发布日期与下载权限。离线交互及布局检查 62 项，另测 150% 模拟缩放。链接助手测试使用系统临时目录隔离工作簿，保留文件替换和回滚断言。未安装或连接真实 WPS，前台宿主操作待验收。`Excel_Iterate_Setup.exe` 为 7321088 字节，SHA-256 为 `b56a8c67f15c6cc56e284540e720d740ca97139faf551b173beae0508d27147b`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/current-delivery.json) · [界面检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/RenderDialogs-release.log) · [更新清单检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/UpdateCheckProbe-with-local-manifest.log) · [布局检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/SingleSummaryLiveProbe-1000.log)

**第 6 轮 · 12 月 12 日 · PR #30 批量生成过程表与检查更新**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。G-11 至 G-13 通过，Excel 后台回归完成，清单双签名、五载荷及内嵌资源核验通过。未运行前台窗口和 WPS 实机验收。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7303168 字节，SHA-256 为 `742fc0869f1e6d487f3c263cdc689a41bf8d357f3c92938a78578d30a096da15`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/current-delivery.json)

**第 7 轮 · 12 月 9 日 · 链接助手潜在缺陷全面加固与扫描执行效率优化**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 01:17:34 至 01:24:35 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `db36d77e2e0b459791dd4eb0844c33f4` 和 `51e667285dbc4c088efe238c5c5da54a`。版本 0.9.9.8，安装包为 7297024 字节，SHA-256 为 `1781c4ae324aa57361ee9a7b10490ec6141b769152365b302eedfe811064632e`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-opt/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-opt/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-opt/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/51e667285dbc4c088efe238c5c5da54a/validation/G-12.log)

完成链接助手 6 项边界缺陷修复（重载提交的已打开簿经 `Reloaded` 标志在后续工作簿失败时自动回退并重开；超深目录自适应短备份/暂存/日志文件名并放宽 `OperationBatch.ManagedFile` 防 `PathTooLongException`；`VerifyReplacement` 扩展核对图表 `<c:f>` 与条件格式 `<formula>` 对象外链；缓存 `WNetGetConnection` 实现映射盘与 UNC 逻辑等价识别；`HasMergingOwnerReplacements` 优先复用 `Rescan` 结果；混合批次自动续配 WPS 同盘绝对转相对超链接 URI）及 5 项性能优化（`LinkNameAnalysis` 与 `WorksheetHyperlinkPackage` 流式 `XmlReader` 跳过无公式部件与 `<sheetData>`、`ScanReportLinks` 单次 `ZipArchive` 打开、多簿受控并行扫描、批内目标校验缓存、`CopyWithHash` 单备份复用及静态 `XmlSerializer` 与摘要缓存）。`WorkbookToolsProbe` 通过 639 项断言，`FileOperationsProbe` 通过 267 项，`Feature099Probe` 通过 12019 项。独立 64 位 WPS 实机 5 组场景全部通过：37 条外链含 `xlPathMissing` 合并成功且复用单份快照零残留；公式替换+断链删名+超链接改文件/改本簿跳转 4 项混合成功；两本打开簿重载提交后次簿失败自动回退为 `Undone` 并重开；212 字符超深目录合并成功零残留；16 份 3000 行大工作簿流式解析较全量 DOM 提速 2.3 倍（372ms 降至 164ms），并行扫描 48 条链接 617ms，批量替换 16 簿 2572ms。安装器与手工功能区点击待验收。[WPS 实机与基准日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-opt/WPS-opt-verify.log)

**第 8 轮 · 12 月 9 日 · 链接助手支持将外链合并替换至工作簿内已有来源与多对一替换**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 00:29:51 至 00:37:09 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `d801dfa513b242d6851b561c3d82b33a` 和 `2d021898ed4f4537b64c8d922647fdfd`。版本 0.9.9.8，安装包为 7276544 字节，SHA-256 为 `64ead6de41cc39aaba8bcc4c0b01d331aaddaa1ae8d01369b992902f7a5438c1`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-merge/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-merge/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-merge/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/2d021898ed4f4537b64c8d922647fdfd/validation/G-12.log)

在独立 64 位 WPS 使用编译产物 `Excel_Iterate.dll` 的 `LinkAssistantSession` 对 `实收资本（股本）.xlsx` 隔离副本执行端到端验证：扫描 37 条外链后，将第 1 条缺失路径外链 `！01-01-合肥高新控股集团有限公司.xlsx` 合并替换为已作为第 31 条存在的 `N:\EASDATA\GROUP_HFGXJS_20261231\！01-01-合肥高新控股集团有限公司本部单体.xlsx`，整簿备份、后台暂存原生 `ChangeLink`、公式全量语义核验与打开簿重载全部通过（成功 1 条、跳过 36 条、失败 0 条，`sheet4` 公式重写至 `[36]`，重载重扫 36 条，4 个临时文件全部送入回收站，桌面原文件摘要未变化）。`WorkbookToolsProbe` 通过 607 项断言，覆盖合并到已有来源、多对一替换、链式末端优先合并、与断链冲突及环形映射拦截。安装器与手工功能区点击待验收。[WPS 合并换链实测](../C-01-ExcelIterate/AD-Temporary Space/build/20261209-link-merge/WPS-real-merge.log)

**第 9 轮 · 12 月 7 日 · 链接总览列出本簿跳转及填写提示**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 02:19:20 至 02:22:47 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `01d600f7d99b4f15a0ffab51af15690e` 和 `cd85ab2c2eb842f3a60c2d280b7082cc`。版本 0.9.9.8，安装包为 7226368 字节，SHA-256 为 `b995ad0954b534176f61c715a6c9767b937d836dd626a101f1002eb125bd676d`。清单双签及五载荷核验通过。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/link-overview-checks/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/link-overview-checks/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/link-overview-checks/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/cd85ab2c2eb842f3a60c2d280b7082cc/validation/G-12.log)

在独立 64 位 WPS 使用正式包 DLL 扫描底稿副本，B1 显示「链接总览」，E53 等六处本簿跳转合并为一行，D 列显示 `#'工作表名'!A1` 填写示例。替换后核对 E53 保留文字，点击后到达指定单元格，再次扫描确认目标更新且位置数量一致。WorkbookToolsProbe 通过 591 项断言，涵盖文件和本簿超链接、关系部件、清单表头及回退路径。[WPS 实测](../C-01-ExcelIterate/AD-Temporary Space/build/link-overview-checks/WPS-link-overview.log)

**第 10 轮 · 12 月 7 日 · 链接助手支持把文件超链接改为本簿跳转**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 01:54:01 至 01:57:46 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `f9fed6bab3bf4036849e40b9882c6ab2` 和 `62991fc584a44c23b16fa4815ab18f61`。版本 0.9.9.8，安装包为 7224320 字节，SHA-256 为 `04ca5953ce2addce077866a21ab3c8b6a0ad52737cdc202a479ebedf4fb88262`。清单双签及载荷核验通过。[BAT 日志](../C-01-ExcelIterate/AD-Temporary Space/build/workbook-location-checks/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/workbook-location-checks/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/workbook-location-checks/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/62991fc584a44c23b16fa4815ab18f61/validation/G-12.log)

在独立 64 位 WPS 通过正式包 DLL 的链接助手窗口扫描底稿副本。在 C 列填写 `#'5000A-5-3信用报告核对表'!A1`，以保存、重开及实际到达 A1 核验 C95 的新链接，同时核对原显示文字和其他四组外链。WorkbookToolsProbe 通过 582 项断言，涵盖工作表名转义、无效目标拦截和同一地址的多格转换。文件超链接替换、断开及取消回退实机回归通过。[本簿跳转实测](../C-01-ExcelIterate/AD-Temporary Space/build/workbook-location-checks/WPS-workbook-location.log) · [文件超链接回归](../C-01-ExcelIterate/AD-Temporary Space/build/workbook-location-checks/WPS-file-link-regression.log)

# 三. WordUpdater 项目档案

## 1. 定位与输出

WPS文字VSTO加载项：逐格链接Excel、更新/查看链接及选择正文顶层表格。曾用名WpsLinkUpdater，仅迁移自身旧身份。命名空间/程序集 `WordUpdater`，唯一安装器[AA-Program/WordUpdater\_Setup.exe](../C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；AD-Temporary Space/build 是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与归并规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.0.0，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

| 版本      | 重要变更                                                                                                                                      |
| ------- | ----------------------------------------------------------------------------------------------------------------------------------------- |
| 0.9.5.0 | 1. 首次提供WPS文字加载项，支持链接Excel数据；2. 采用VSTO构建，提供单文件安装包。                                                                                         |
| 0.9.6.0 | 1. 完善Excel链接、数据更新与查看功能；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。                                                                              |
| 0.9.7.0 | 1. 按操作流程整理链接菜单，区分操作与反馈入口；2. 新增Agent-Evo选项卡；3. 支持离线阅读开发、使用文档及访问网站。                                                                         |
| 0.9.8.0 | 1. 完善链接建立、更新和查看；2. Agent-Evo提供离线开发/用户预览、全文应用选择和树形尺寸设置；3. XyCabin统一指南、离线下载、音乐和独立音量；4. 规范交付、文档与清理流程。                                        |
| 0.9.9.0 | 1. Agent-Evo同步排序、改名及控件缩放；2. 名称排序即时、格式尺寸下次开窗生效；3. 独立STA预览、窗口快照和需求记录；4. 通用确认隔离并完善Owner校验；5. 开发全文口令验证及离线配图缓存；6. 网格表头完整单行、居中且默认加粗。            |
| 0.9.9.1 | 1. 随联合交付重新打包，同步版本号与内嵌文档；2. WordUpdater 自身功能无变更。                                                                                           |
| 0.9.9.2 | 1. 查看链接窗体去除工具窗样式，修复 WPS 文字宿主单元格无法键入与功能区子菜单失效；2. 文档收敛为 C-04-Devlog 五份，内嵌文档与 Agent-Evo 概览同步新路径与新规则；3. 目录重构为 AA-Program/AB-Graphic，配置器更名 C2。 |
| 0.9.9.3 | 1. 开发/用户全文分别整份内嵌B2与A-UserGuide，导出文件名同源；2. 链接Excel仅校验所选规则矩形，允许选区外合并、拆分或嵌套；3. 保留实际目标Cell并在写入前复核，修复合并表头误拒与物理列号错位；4. 根据来源路径定位已打开的工作簿，兼容隐藏表格实例并恢复Ctrl多区域明细。 |
| 0.9.9.8 | 1. 更新内嵌开发经验及使用说明；2. 同步离线站点和安装包版本。 |
| 1.0.0.0 | 1. 查看链接先显示窗口，再读取文档，扫描、更新和中断链接时显示进度；2. 改用平面图标，三个链接命令并排显示为大图标，精简底部操作栏，统一数值调节按钮、PDF 工具和 Agent-Evo 的样式。蓝白安装器将署名放在顶部，版本与操作按钮同排。 |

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

在仓库根的 `C-02-WordUpdater` 工作。当前分支为 `main`，本轮以 `e6c07ea` 为基准，包含本地界面和版本更新。蓝白安装器顶部署名位于「功能说明」左侧，底部显示 WordUpdater Version: 1.0.0，与操作按钮同排。核心产物是 `AA-Program/WordUpdater_Setup.exe`。必读文件为 [产品配置](../C-02-WordUpdater/AA-Program/C2-Wordupdater_Configure.py)、[链接粘贴入口](<../C-02-WordUpdater/AC-Original Code/WordUpdater/Links/_Shared/LinkPasteEngine.cs>) 和下方最近十轮交付证据。按 Word 后台实际执行用例数、安装包有效载荷数和包摘要核对回执。链接操作以功能区按钮及保存重开后的字段表现为验收对象。

#### b. 【目标与验收】

核对 1.0.0.0 安装程序、平面功能图标及逐格链接。链接组的三个命令按大图标并排显示。共享窗口组件还需验证最小化恢复、拖动参考线和释放后的尺寸保存。查看链接在首屏显示后扫描文档，核对扫描、更新和中断链接的进度。在独立 Windows 用户或测试机上核对安装包摘要及 VSTO 清单签名，安装后检查加载项版本和 WordUpdater 选项卡。准备含顶层表格的文档及有已知数据的工作簿，用矩形和 Ctrl 多区域各粘贴一次，检查 LINK 代码、单元格显示和更新值。再运行查看与定位，保存重开后复核字段。可直接运行后台回归和样本文档验证。需要改动用户当前安装时进入现场安排。关键项失败时记录错误及最小选区，待安装、建链、刷新全部通过后登记验收。

#### c. 【执行规范】

使用 .NET Framework 4.8、C# 5 和 Python 3.10 以上，正式产物经 Word BAT 更新，核对 G-14／G-15。后台验证和 Word LINK 探针使用隔离样本。现场记录 Windows 与 WPS 版本、安装器 SHA-256、目标表选择范围、粘贴生成字段数、更新成功字段数、定位结果以及文档保存重开结果。按后台回执和现场记录归档各自的运行标识。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

在仓库根核对 `git status --short --branch`、交付提交及配置版本，运行 `py -B -X utf8 C-02-WordUpdater/AC-Original Code/verify_package.py` 核对 VSTO 清单发布者与签名，用 `Get-FileHash` 对照安装包与本轮回执的摘要。确定可安装的测试机、空白文档和来源工作簿后开始安装验收。安装通过后按矩形、Ctrl 多选、更新及定位的顺序记录首个失败步骤。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 13 日 · WordUpdater 1.0.0.0 共享窗口恢复与拖动预览**

基于 `main` 的 `e6c07ea` 与本地修改。首次重建清理同名对照文件后重试。文档缓存替换曾报错，独立复测两次均通过。跨产品缓存检查期间遇到 Excel 源码变化，固定源码后重跑。完整运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 20:18:29 至 20:20:32，退出码 0。G-14 重建、G-15 后台验证通过，运行标识分别为 `656da54bf3ca47bdbf9fe58770d9d92c` 和 `5514833594864d4fb71bdb2d6760ea54`。后台实际执行 25 项，无缓存复用，清单双签名与五份载荷核对通过。

共享控件支持恢复最小化窗口和拖动参考线。GripProbe 在独立桌面核对窗口归属、恢复、松手提交、Esc、失去捕获和两种方向的分隔条。17 个登记窗口覆盖默认与最小尺寸，安装器检查安装与维护两种界面。四档模拟缩放为 100%、125%、150%、200%。安装包 SHA-256 为 `94f186275a3bff318f70dc98e08113b9f029412c982681ccfcd16e4092ace05d`。未安装、未连接 WPS、未推送或更新 Release。实际宿主前台行为与业务耗时待现场验证。

**第 2 轮 · 12 月 13 日 · WordUpdater 1.0.0.0 安装器布局与平面图标**

基于 `main` 的 `e6c07ea` 和本地修改。首次 G-15 的配置测试仍要求三行小图标，已改为核对三个大图标的顺序、尺寸和命令 ID。重新以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 11:36:44 至 11:38:43，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `4959b54ed68c466b80fb2235f43eec5f` 和 `ceb0ed3e0e134dcc906e9ee3c66368d2`。后台实际执行 25 项，核对了清单双签名和五份载荷。

WordUpdater 安装器使用蓝白配色，更新链接、链接Excel、查看链接改用 32 逻辑像素的大图标并排显示。署名与「功能说明」并排，操作栏左侧显示 WordUpdater Version: 1.0.0。覆盖本产品 38 个图标入口，两产品共 82 个独立命令，七档尺寸共 574 张。安装与维护窗口在默认和最小尺寸下检查了四档模拟缩放及本机 120 DPI，验证署名、版本、查看说明、Esc 和忙时关闭保护。未安装或连接 WPS，功能区实际渲染、点击和正式安装仍待现场验收。

`AA-Program/WordUpdater_Setup.exe` 为 5124096 字节，SHA-256 为 `a7062dfcd63bf91743ab0632f2dda280977ef952f95e6f31164c2ab1a631c1d1`。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-validate-summary.json) · [安装界面](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/WordUpdater-check.txt) · [本机缩放](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/WordUpdater-native.txt) · [离线预览](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/preview.html) · [图标检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/ArtProof.log)

**第 3 轮 · 12 月 13 日 · WordUpdater 1.0.0.0 彩色图标与窗口精简**

基于 `main` 的 `e6c07ea` 和本地修改，以完整模式执行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 10:52:54 至 10:54:47，退出码 0。G-14 重建和 G-15 后台验证通过，运行标识分别为 `8bab7646e83e4db791c3099f595ddab5` 和 `fb823ee1e90e4ffc9ca4ee24b7b03b2f`。后台实际执行 25 项，已核对签名与五份载荷。

覆盖 38 个功能区入口。17 个登记窗口共检查 136 种布局，涉及 12 组行内输入和按钮。查看链接、Agent-Evo、PDF 工具和安装器统一应用蓝白底色、分组图标和状态提示。验证内置图案与自定义图片优先级、文档缓存修复和原生关闭。

`AA-Program/WordUpdater_Setup.exe` 为 5122048 字节，SHA-256 为 `6dc0f5e59e032615d226a432b9798cb546fab2cc6912a5e8f72be64de4f3f4a5`。使用四档离线模拟缩放复测默认及最小窗口和安装器。未安装或连接真实 WPS，前台命令、文档操作及实际系统缩放待现场验收。[BAT 日志](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word2-bat.log) · [重建摘要](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word-validate-summary.json) · [布局](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/catalog.csv) · [打开耗时](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/window-timings.csv)

**第 4 轮 · 12 月 13 日 · WordUpdater 1.0.0.0 查看链接与共享界面**

以 `main` 的 `e6c07ea` 和本地修改运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，完整模式，北京时间 02:12:29 至 02:14:42，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `94b941c4a4334e8f9e03b8f34de79f6e` 和 `ed7cc05f4e6248a89d1b5d7906c08e7d`。后台实际执行 25 项，已核对清单签名和五份载荷。

17 个登记窗口完成默认及最小尺寸、100% 至 200% 四档模拟缩放检查，136 个布局中识别的 12 组行内控件均对齐。查看链接窗口首屏显示后再扫描，支持扫描、更新与中断链接的进度反馈，表单离线检查通过 58 项。同步核对 Agent-Evo、PDF 工具及安装器控件。

`AA-Program/WordUpdater_Setup.exe` 为 5101056 字节，SHA-256 为 `8207839a88ed1ce0a142069dbf8c92573ee719894c8da2bf4b7f89ac479ca9fa`。本轮未安装或连接真实 WPS，前台功能区、文档读写及实际系统缩放待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word3-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word-validate-summary.json) · [离线布局检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-ui/catalog.csv)

**第 5 轮 · 12 月 12 日 · WordUpdater 0.9.9.8 联合重建**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

G-14、G-15、G-16 通过，Word 后台执行 25 项检查。WordUpdater 沿用 0.9.9.8，功能与回调保持不变，随本轮内嵌资源重新构建并验证五份载荷。未安装或连接真实 WPS，前台宿主操作待验收。`WordUpdater_Setup.exe` 为 5080064 字节，SHA-256 为 `4c797f2c08832bea4ab2fd57daba7c096cb740163f8dbc63047daf8e66f83e43`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/current-delivery.json)

**第 6 轮 · 12 月 12 日 · PR #30 联合重建 WordUpdater**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。G-14 至 G-16 通过，Word 后台回归完成，清单双签名、五载荷及内嵌资源核验通过。未运行前台窗口和 WPS 实机验收。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5080576 字节，SHA-256 为 `26115bc840037d396895cbfdab4ae391108da5df3ee3f2e30ae7a10372a8cef0`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/current-delivery.json)

**第 7 轮 · 12 月 5 日 · 随 PR #28 完整联合重建 WordUpdater**

XyCabin 联合 BAT 完整验证，北京时间 01:28:29 至 01:33:32，退出码 0。联合重建标识 `699416d0ed0044caa38d1eaac64b54e7`，G-23 标识 `2362641ea9034676af9a73ac17a460d2`。G-14 与 G-15 通过，两份清单及五载荷通过联合核验。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5025280 字节，SHA-256 为 `e19896b004584fbae81f7baea1830d0994f6f4767e08543b80bb4d4f04378f44`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/validate-run-summary.json)

**第 8 轮 · 12 月 3 日 · 随联合完整模式重建 WordUpdater**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。G-14 与 G-15 通过，联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5022208 字节，SHA-256 为 `91bb35fb8b900d7d16e2f307975088e53b9a83837d1f420c0cf2f29c077e3a46`。 两份清单、五载荷和内嵌资源通过 G-23。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/validate-run-summary.json)

**第 9 轮 · 12 月 3 日 · 检查更新共享窗口回归**

Word 功能区自检及 85 项窗口目录检查通过。见[窗口检查](../C-02-WordUpdater/AD-Temporary Space/build/website-update-dialog.log)。

完整 BAT 于北京时间 11:52:24 至 11:53:04 运行，标识 92d963e1249842208ef9a3d1bfe9f618。源码编译通过，DLL 为 4355584 字节，SHA-256 为 948352b23d204747d8ebf09d1a395907afdcae3a748d585f5353f1a8ce98fa2a。G-14 因缺少本机发布证书及 PFX 在签名阶段退出 1。见[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/website-update-full.log)及[重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json)。

**第 10 轮 · 12 月 1 日 · PR #26 同步上游与 PDF 回归**

隔离副本用已有的内嵌网站快照及 PDF 工作程序完成诊断编译，Word DLL 为 3611648 字节，SHA-256 为 `18405c277d7d8f292b8662679a6f4169923c69fe4335c41fd726b8828fa0397e`。功能区自检、84 项窗口检查、18 项 PDF 文件选择检查、6 项后台宿主隔离检查和五种 PDF 窗口预览通过。见 [诊断编译](../C-02-WordUpdater/AD-Temporary Space/build/pr26-source-diagnostic.log)与 [PDF 回归](../C-02-WordUpdater/AD-Temporary Space/build/pr26-refresh-PdfToolsProbe.log)。

Word BAT 完整模式于北京时间 14:48:37 至 14:48:43 运行，标识 `3e8bcfb5f95249c0a5315afd72237e15`。本地缺少上游网站图片，G-14 在生成网站快照的编译预检阶段退出 1，G-15 未运行。本轮未生成安装包。见 [BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/pr26-upstream-refresh-full.log)与[重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json)。

**合入前的验证记录**

11 月 30 日复验 PR #26，Word 编译、功能区自检、PDF 五种模式预览与九项处理流程通过。完整 BAT 于北京时间 17:06:42 至 17:07:22 运行，重建标识 `d9a8b0f1b76045c2af4275286432e37e`。G-14 因本机缺少证书及项目 PFX 在签名阶段退出 1，G-15 未运行。见 [BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/pr26-merge-full.log)和 [PDF 回归](../C-02-WordUpdater/AD-Temporary Space/build/pr26-merge-pdf.log)。

11 月 30 日完成 Word PDF 两入口回归，配置器 99 项和功能区自检通过。PDF 五种模式预览、页签切换、内嵌工作进程和 9 个处理流程通过。完整 BAT 于北京时间 00:25:14 至 00:26:14 运行，重建标识 `6432d9e6a4bd4d5eac4c547e6f578748`。编译通过，G-14 因缺少证书和项目 PFX 在签名阶段退出 1，G-15 未运行，本轮未生成安装包。见 [验证日志](../C-02-WordUpdater/AD-Temporary Space/build/notes-pdf-ribbon-pdf.log)及 [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json)。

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

在仓库根的 `C-03-Website·Xycabin` 工作。当前分支为 `main`，本轮以 `e6c07ea` 为基准，包含本地界面和版本更新。核心产物为 `AA-Program/XyCabin.html`，站点源码配置对应 Excel-Iterate 1.0.0.0 和 WordUpdater 1.0.0.0。独立 HTML 及内含安装包以最近一次联合交付证据为准。必读文件为 [站点配置](../C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py)、[下载实现](../C-03-Website·Xycabin/AC-Original Code/src/site_downloads.js) 和下方最近十轮交付证据。按完整重建通过关口数、联合收尾通过关口数及内嵌 EXE 字节一致包数核对回执。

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

核对页面、两个产品的版本说明和下载路由。Excel-Iterate 为 1.0.0.0，WordUpdater 为 0.9.9.8。解码页面中的两份安装包后，逐字节比对同轮独立安装包，结果一致。本轮只生成本地文件，未上传到网站或 GitHub。未安装或连接真实 WPS，前台宿主操作待验收。`XyCabin.html` 为 18540675 字节，SHA-256 为 `1eda41235efcb5e232e0f7173e23eb1ebcf355d5ececa49e3e52fa402df74e03`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/current-delivery.json) · [文件核对](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/verified.json)

**第 2 轮 · 12 月 12 日 · PR #30 联合打包与离线下载核对**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。18 个构建关口与独立 G-23 均通过。离线网页内嵌的两份安装包与本地 EXE 逐字节一致。`XyCabin.html` 为 18518997 字节，SHA-256 为 `b1ae0e1115ccd2ed045f4be82bf8ab88d8ad8172b38ec44177f9002718036c12`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/current-delivery.json)

**第 3 轮 · 12 月 5 日 · PR #28 联合构建与 GitHub Release 核验**

XyCabin 联合 BAT 完整验证，北京时间 01:28:29 至 01:33:32，退出码 0。联合重建标识 `699416d0ed0044caa38d1eaac64b54e7`，G-23 标识 `2362641ea9034676af9a73ac17a460d2`。18 个构建关口与 G-23 通过。`XyCabin.html` 为 18164932 字节，SHA-256 为 `9a64e535910d643faa8812cbaaa54ff3c55758674f33af2587dc14f940a09fe0`。HTML 内嵌的两个安装包与独立附件逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261205-pr28-release/validate-run-summary.json)

Django 59 项测试通过，覆盖统一清单、分产品接口和未发布产品。[Django 回归日志](../C-03-Website·Xycabin/AD-Temporary Space/build/pr28-server-test/django-test.log)

GitHub Release `v0.9.9.8` 的标签指向构建提交 `2a5efdd033a391791f082f0d6ce4dd32b81faa18`。三个附件重新下载后，大小与 SHA-256 均与本地正式产物一致。旧附件、说明与标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9.8) · [发布前记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261205-013425/release-before.json) · [发布后记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261205-013425/release-after.json)

**第 4 轮 · 12 月 3 日 · 同批重建两安装器和离线站点**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。18 个构建关口和 G-23 通过。`XyCabin.html` 为 18104856 字节，SHA-256 为 `eba4c935bf3f27707e4f1b97e56a47e21c9604b81298f5689d7131581970fc76`。 离线 HTML 内嵌的两个安装器与本轮独立安装包逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261203-migration-startup-release/validate-run-summary.json)

GitHub Release `v0.9.9.8` 的标签指向联合构建提交 `2b78158092a44ad8eb4393b0b969179a2aac9fbd`。三个附件重新下载后的大小与 SHA-256 均与本地正式产物一致，发布说明同步记录了构建提交和附件摘要。旧附件、说明和标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9.8) · [发布前记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261203-165501/release-before.json) · [发布后记录](../C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/release-20261203-165501/release-after.json)

**第 5 轮 · 12 月 3 日 · 网站更新清单按插件发布**

网站分别提供 Excel-Iterate 与 WordUpdater 的更新清单，清单包含产品标识、版本及同站下载入口。双清单生成、产品隔离及站点自检通过。本环境缺少 Django 依赖，动态接口测试未执行。见[站点自检](../C-01-ExcelIterate/AD-Temporary Space/build/product-update-site.log)及[Django 测试日志](../C-03-Website·Xycabin/AD-Temporary Space/build/product-update-django.log)。

**第 6 轮 · 12 月 3 日 · 官网公开 Excel 版本信息**

新增官网 /update.json。动态站点只公布可下载的 Excel 版本，静态站点从同一份发布网页导出清单。静态清单导出及站点自检通过。当前环境缺少 Django 依赖，服务端测试未运行，官网上线状态待核对。见[站点自检](../C-01-ExcelIterate/AD-Temporary Space/build/website-only-update-site.log)及[Django 测试日志](../C-03-Website·Xycabin/AD-Temporary Space/build/website-only-update-django.log)。

**第 7 轮 · 11 月 25 日 · 网站联合完整验证与 G-23**

最近一次网站联合打包在 11 月 25 日运行 [网站联合 BAT](../C-03-Website·Xycabin/AA-Program/一键重建并打包.bat)，选择「2. 完整验证」。北京时间 01:54:32 至 01:59:09，退出码 0。18 个重建关口及 G-23 通过。重建标识 `f2e51caeaacc47e5b34aa7425c3874bd`，收尾标识 `3fda4f22f75040399379c10be3944f0d`。见 [BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/v0998-bat-20261125-015432.log)、[本轮交付数据](../C-03-Website·Xycabin/AD-Temporary Space/build/v0998-delivery-f2e51caeaacc.json)。

`XyCabin.html` 为 14591511 字节，SHA-256 为 `29cc83d9e58436f1f44f860428e9c53e562a14a85838bc68c81684222edc02b0`。该次联合打包核对了网页内嵌安装包与同轮独立安装包逐字节一致 2 份，版本均为 0.9.9.8。实际浏览器离线下载由现场验收记录。
