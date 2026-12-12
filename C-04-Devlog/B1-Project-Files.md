**三项目档案与版本**

最后更新：2026-12-12 ｜ Excel-Iterate **1.0.0.0** ｜ WordUpdater **0.9.9.8** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。本轮 Excel-Iterate 版本为 1.0.0.0，WordUpdater 版本为 0.9.9.8。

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

三个项目统一为 `AA-Program`（配置器、启动器、正式产物）与 `AB-Graphic`（界面截图、功能区图标、示意 SVG）；功能源码在产品 `AC-Original Code/`，按选项卡、分组和菜单叶子归档；加载框架、生成源码及工具仍在 `src/`。公共实现只在同级 `C-00-Shared`，依赖在 `lib/`，构建中间物与验证证据在各产品 `build/`。完整功能导航只在 [B4-Code Index](<B4-Code Index.md>) 维护。文档只在仓库根 `C-04-Devlog` 维护，项目内不再保留副本。

## 4. 项目状态维护

每次修改都以最新状态覆写各产品的接手摘要、交付回执和下一阶段目标。接手摘要按【现场基线】【目标与验收】【执行规范】【起手动作】四节组织，每个产品 600～1,000 字。只保留推进下一步所需的源码、配置和最新回执入口，把计数范围写进指标名。正式构建前固定接手正文，取得结果后按 R-17 回填本次实际构建项目的「最近十轮交付证据」。版本表按版本维护公开摘要。

# 二. Excel-Iterate 项目档案

## 1. 定位与输出

WPS表格VSTO加载项：引用/从属追踪、公式、筛选、链接、目录、文件整理/命名、文件名称/OCR、表头匹配合并及合并抵消。命名空间/程序集 `Excel_Iterate`，唯一安装器[AA-Program/Excel\_Iterate\_Setup.exe](../C-01-ExcelIterate/AA-Program/Excel_Iterate_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；build是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与归并规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.0.0，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

| 版本      | 重要变更                                                                                                                                                                                                 |
| ------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 0.9.5.0 | 1. 首次提供WPS表格加载项，支持引用与从属追踪；2. 采用VSTO构建，提供单文件安装包。                                                                                                                                                      |
| 0.9.6.0 | 1. 完善引用与从属追踪；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。                                                                                                                                                   |
| 0.9.7.0 | 1. 新增公式封装与计算、筛选增强、链接助手和工作表目录；2. 改善选区兼容与目录显示；3. 新增Agent-Evo选项卡、离线文档预览及网站入口。                                                                                                                           |
| 0.9.8.0 | 1. 新增文件整理与清单改名、链接清单保存替换，支持取消还原与确认清理；2. 改善筛选与反馈；3. Agent-Evo提供离线文档及树形尺寸设置；4. XyCabin提供离线下载、音乐和独立音量。                                                                                                   |
| 0.9.9.0 | 1. 新增文件整理、OCR 清单、批量命名与合并抵消，改进追踪、预览和网格显示；2. 链接助手支持按来源断链和整簿恢复，允许替换到暂缺文件；3. 工作表批量操作支持预览、格式设置及撤销；4. 更新内嵌说明与开发文档。 |
| 1.0.0.0 | 1. 检查更新分别显示两个版本的发布日期，支持重试和下载；2. 五个批量生成过程表窗口统一为蓝白红配色，支持定位参数、展开列表和查看日志；3. 批量复制数据移除底部关闭按钮，重新排列复制选项；4. 链接助手高亮扫描范围，可在路径清单和日志间跳转。 |


## 3. 当前命令按钮概览

本表以配置器 BUTTONS 与 EXTRA_TABS 为准，保留顶层功能概览。逐项源码路径、回调与共用依赖统一见 [B4-Code Index](<B4-Code Index.md>)；Agent-Evo 默认隐藏，显示名称和排序可由用户自定。

| 命令按钮 | 选项卡与分组 | 子选项 | 功能摘要 |
| --- | --- | --- | --- |
| 追踪引用 | Excel-Iterate·数据 | — | 解析当前单元格公式，逐项展开被引用单元格的详情；错误行红字，选中后可「显示错误来源」回溯定位源头格并跳转 |
| 追踪从属 | Excel-Iterate·数据 | — | 遍历所有已打开工作簿，找出哪些单元格的公式引用了当前单元格 |
| 筛选增强 | Excel-Iterate·数据 | 按列筛选、快捷高筛 | 按活动单元格所在表格的表头选择显示列 |
| 审计工具箱 | Excel-Iterate·数据 | 批量复制数据、批量生成过程表、表头匹配、合并抵消（往来抵消、收入成本抵消） | 按表头列名批量匹配多个工作簿，把列数据合并到目标工作簿；往来抵消按列映射生成抵消分录，收入成本抵消按三维聚合生成矩阵式底稿（借贷恒等式保证平衡），两者均写入前备份、可一键还原 |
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
| 加载与生成 | src/addin 的 ThisAddIn、Connect、AssemblyInfo 及生成文件；AA-Program 配置器和 src/configuration |
| 跨产品共用 | C-00-Shared；产品只保留功能薄入口，经 @shared/ 直接编译引用共用实现 |
| 构建与验证 | 根目录构建脚本；src/installer、src/pdf、src/tools、src/testharness；父目录 verify_shared.py |
| 依赖与证据 | lib 为必要编译依赖；build 为中间物、候选包、缓存与验证证据 |

批量复制数据在 `Data/AuditToolbox/DataMigration/` 下，支持源、目标从文件管理器或工作表路径清单导入，按位置配对并显示清单异常。批量生成过程表在 `Data/AuditToolbox/BatchProcessSheets/` 下，分为四项报表生成子功能及独立的三步报表生成并链接流程。检查更新位于 `Extensions/UpdateCheck/`，链接助手位于 `Operations/LinkAssistant/`。以上路径均相对于 `C-01-ExcelIterate/AC-Original Code/ExcelIterate/`。八个窗口共用 `_Shared/ExcelTaskUi.cs` 的蓝白红配色和布局辅助方法。


单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python rebuild.py --background --mode full，再运行 python validate.py --background --site-html build/site-embedded.snapshot.html。候选包使用 --installer-output 写入 build，并通过 validate.py 的 --installer 指定。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

Excel-Iterate 当前版本为 1.0.0.0，基于 main 的 775d0e8。交付物为 `AA-Program/Excel_Iterate_Setup.exe`。本轮修改 Excel-Iterate 选项卡的检查更新、批量生成过程表五个窗口、批量复制数据和链接助手。入口、回调、预设与原有工作簿处理流程保持不变。检查更新按官网清单比较四段版本号，同版本优先显示清单日期。本地 1.0.0.0 的发布日为 12 月 12 日，旧版 0.9.9.8 沿用 12 月 1 日的发布记录。缺少版本记录时显示「未提供」。

#### b. 【目标与验收】

八个窗口采用蓝白红配色。核对两个版本号下方的发布日期、更新说明、重试与下载状态。预检前后分别检查操作栏及参数定位，展开列表再恢复时保留输入。多文件 Notes 只显示一个读取预检入口。批量复制主窗口由右上角关闭，清单页的叉号只返回主窗口。链接助手切换范围后需要重新扫描，路径清单与日志可互相跳转。

#### c. 【执行规范】

功能源码位于 `AC-Original Code/ExcelIterate/`，共用样式集中在 `_Shared/ExcelTaskUi.cs`。保留主线程与独立界面的边界，预览禁止写入真实工作簿。链接助手离线探针使用系统临时目录下的独立工作簿，检查替换失败回滚和缓存一致性。真实工作簿操作仍按原有规则执行，现场验收应使用隔离副本。按 R-17 使用联合打包入口完整验证两份安装包与离线网站。

#### d. 【起手动作】

先读 B0、B3 和下方最新回执，再对照 B4 核对入口与实现。运行 `UpdateCheckProbe` 验证模拟清单、网络失败和重试，用 `SingleSummaryLiveProbe --report-layout-only` 检查五个过程表窗口的最小布局和 150% 缩放，使用 `DataMigrationProbe`、`WorkbookToolsProbe` 核对预检、清单与回滚。按需在隔离的 WPS 实例复核工作簿选择、保存和回退。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 12 日 · Excel-Iterate 1.0.0.0 八个窗口改版**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

G-11、G-12、G-13 通过，Excel 后台执行 32 项检查。检查更新、五个批量生成过程表窗口、批量复制数据和链接助手统一蓝白红配色。对比升级、同版本、旧清单和断网状态，核对发布日期与下载权限。离线交互及布局检查 62 项，另测 150% 模拟缩放。链接助手测试使用系统临时目录隔离工作簿，保留文件替换和回滚断言。未安装或连接真实 WPS，前台宿主操作待验收。`Excel_Iterate_Setup.exe` 为 7321088 字节，SHA-256 为 `b56a8c67f15c6cc56e284540e720d740ca97139faf551b173beae0508d27147b`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/build/20261212-excel-1000/current-delivery.json) · [界面检查](../C-03-Website·Xycabin/build/20261212-excel-1000/RenderDialogs-release.log) · [更新清单检查](../C-03-Website·Xycabin/build/20261212-excel-1000/UpdateCheckProbe-with-local-manifest.log) · [布局检查](../C-03-Website·Xycabin/build/20261212-excel-1000/SingleSummaryLiveProbe-1000.log)

**第 2 轮 · 12 月 12 日 · PR #30 批量生成过程表与检查更新**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。G-11 至 G-13 通过，Excel 后台回归完成，清单双签名、五载荷及内嵌资源核验通过。未运行前台窗口和 WPS 实机验收。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7303168 字节，SHA-256 为 `742fc0869f1e6d487f3c263cdc689a41bf8d357f3c92938a78578d30a096da15`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/build/20261212-pr30-release/current-delivery.json)

**第 3 轮 · 12 月 9 日 · 链接助手潜在缺陷全面加固与扫描执行效率优化**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 01:17:34 至 01:24:35 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `db36d77e2e0b459791dd4eb0844c33f4` 和 `51e667285dbc4c088efe238c5c5da54a`。版本 0.9.9.8，安装包为 7297024 字节，SHA-256 为 `1781c4ae324aa57361ee9a7b10490ec6141b769152365b302eedfe811064632e`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261209-link-opt/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261209-link-opt/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261209-link-opt/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/51e667285dbc4c088efe238c5c5da54a/validation/G-12.log)

完成链接助手 6 项边界缺陷修复（重载提交的已打开簿经 `Reloaded` 标志在后续工作簿失败时自动回退并重开；超深目录自适应短备份/暂存/日志文件名并放宽 `OperationBatch.ManagedFile` 防 `PathTooLongException`；`VerifyReplacement` 扩展核对图表 `<c:f>` 与条件格式 `<formula>` 对象外链；缓存 `WNetGetConnection` 实现映射盘与 UNC 逻辑等价识别；`HasMergingOwnerReplacements` 优先复用 `Rescan` 结果；混合批次自动续配 WPS 同盘绝对转相对超链接 URI）及 5 项性能优化（`LinkNameAnalysis` 与 `WorksheetHyperlinkPackage` 流式 `XmlReader` 跳过无公式部件与 `<sheetData>`、`ScanReportLinks` 单次 `ZipArchive` 打开、多簿受控并行扫描、批内目标校验缓存、`CopyWithHash` 单备份复用及静态 `XmlSerializer` 与摘要缓存）。`WorkbookToolsProbe` 通过 639 项断言，`FileOperationsProbe` 通过 267 项，`Feature099Probe` 通过 12019 项。独立 64 位 WPS 实机 5 组场景全部通过：37 条外链含 `xlPathMissing` 合并成功且复用单份快照零残留；公式替换+断链删名+超链接改文件/改本簿跳转 4 项混合成功；两本打开簿重载提交后次簿失败自动回退为 `Undone` 并重开；212 字符超深目录合并成功零残留；16 份 3000 行大工作簿流式解析较全量 DOM 提速 2.3 倍（372ms 降至 164ms），并行扫描 48 条链接 617ms，批量替换 16 簿 2572ms。安装器与手工功能区点击待验收。[WPS 实机与基准日志](../C-01-ExcelIterate/build/20261209-link-opt/WPS-opt-verify.log)

**第 4 轮 · 12 月 9 日 · 链接助手支持将外链合并替换至工作簿内已有来源与多对一替换**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 00:29:51 至 00:37:09 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `d801dfa513b242d6851b561c3d82b33a` 和 `2d021898ed4f4537b64c8d922647fdfd`。版本 0.9.9.8，安装包为 7276544 字节，SHA-256 为 `64ead6de41cc39aaba8bcc4c0b01d331aaddaa1ae8d01369b992902f7a5438c1`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261209-link-merge/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261209-link-merge/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261209-link-merge/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/2d021898ed4f4537b64c8d922647fdfd/validation/G-12.log)

在独立 64 位 WPS 使用编译产物 `Excel_Iterate.dll` 的 `LinkAssistantSession` 对 `实收资本（股本）.xlsx` 隔离副本执行端到端验证：扫描 37 条外链后，将第 1 条缺失路径外链 `！01-01-合肥高新控股集团有限公司.xlsx` 合并替换为已作为第 31 条存在的 `N:\EASDATA\GROUP_HFGXJS_20261231\！01-01-合肥高新控股集团有限公司本部单体.xlsx`，整簿备份、后台暂存原生 `ChangeLink`、公式全量语义核验与打开簿重载全部通过（成功 1 条、跳过 36 条、失败 0 条，`sheet4` 公式重写至 `[36]`，重载重扫 36 条，4 个临时文件全部送入回收站，桌面原文件摘要未变化）。`WorkbookToolsProbe` 通过 607 项断言，覆盖合并到已有来源、多对一替换、链式末端优先合并、与断链冲突及环形映射拦截。安装器与手工功能区点击待验收。[WPS 合并换链实测](../C-01-ExcelIterate/build/20261209-link-merge/WPS-real-merge.log)

**第 5 轮 · 12 月 7 日 · 链接总览列出本簿跳转及填写提示**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 02:19:20 至 02:22:47 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `01d600f7d99b4f15a0ffab51af15690e` 和 `cd85ab2c2eb842f3a60c2d280b7082cc`。版本 0.9.9.8，安装包为 7226368 字节，SHA-256 为 `b995ad0954b534176f61c715a6c9767b937d836dd626a101f1002eb125bd676d`。清单双签及五载荷核验通过。[BAT 日志](../C-01-ExcelIterate/build/link-overview-checks/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/link-overview-checks/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/link-overview-checks/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/cd85ab2c2eb842f3a60c2d280b7082cc/validation/G-12.log)

在独立 64 位 WPS 使用正式包 DLL 扫描底稿副本，B1 显示「链接总览」，E53 等六处本簿跳转合并为一行，D 列显示 `#'工作表名'!A1` 填写示例。替换后核对 E53 保留文字，点击后到达指定单元格，再次扫描确认目标更新且位置数量一致。WorkbookToolsProbe 通过 591 项断言，涵盖文件和本簿超链接、关系部件、清单表头及回退路径。[WPS 实测](../C-01-ExcelIterate/build/link-overview-checks/WPS-link-overview.log)

**第 6 轮 · 12 月 7 日 · 链接助手支持把文件超链接改为本簿跳转**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 01:54:01 至 01:57:46 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `f9fed6bab3bf4036849e40b9882c6ab2` 和 `62991fc584a44c23b16fa4815ab18f61`。版本 0.9.9.8，安装包为 7224320 字节，SHA-256 为 `04ca5953ce2addce077866a21ab3c8b6a0ad52737cdc202a479ebedf4fb88262`。清单双签及载荷核验通过。[BAT 日志](../C-01-ExcelIterate/build/workbook-location-checks/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/workbook-location-checks/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/workbook-location-checks/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/62991fc584a44c23b16fa4815ab18f61/validation/G-12.log)

在独立 64 位 WPS 通过正式包 DLL 的链接助手窗口扫描底稿副本。在 C 列填写 `#'5000A-5-3信用报告核对表'!A1`，以保存、重开及实际到达 A1 核验 C95 的新链接，同时核对原显示文字和其他四组外链。WorkbookToolsProbe 通过 582 项断言，涵盖工作表名转义、无效目标拦截和同一地址的多格转换。文件超链接替换、断开及取消回退实机回归通过。[本簿跳转实测](../C-01-ExcelIterate/build/workbook-location-checks/WPS-workbook-location.log) · [文件超链接回归](../C-01-ExcelIterate/build/workbook-location-checks/WPS-file-link-regression.log)

**第 7 轮 · 12 月 7 日 · 链接助手支持工作表文件超链接**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 在北京时间 01:30:13 至 01:33:59 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `e17f1086a9a0497584ff4463c89209a1` 和 `270a028ffefb438798ff302d52ba6885`。版本 0.9.9.8，安装包为 7221760 字节，SHA-256 为 `f2e7b0bb82ea7ea91d9cca65078fa0a5a31522468d514502682c3dfe1a6dc6fa`。应用与部署清单双签和包载荷核验通过。[BAT 日志](../C-01-ExcelIterate/build/worksheet-hyperlink-checks/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/worksheet-hyperlink-checks/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/worksheet-hyperlink-checks/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/270a028ffefb438798ff302d52ba6885/validation/G-12.log)

正式安装包提取的 DLL 在独立 64 位 WPS 的链接助手入口对底稿副本识别 5 个文件超链接目标和 18 个位置。打开的副本完成两项换链和一项断开，核对保存后的地址、单元格内容格式及可编辑状态。关闭的副本断开全部五组并保持关闭。提交后取消的用例恢复原摘要并重开。WorkbookToolsProbe 通过 574 项断言，包括公式外链混合处理、同盘相对地址、数据保留和陈旧清单拦截。实机验证范围为 WPS。[WPS 实测日志](../C-01-ExcelIterate/build/worksheet-hyperlink-checks/WPS-live-final.log)

**第 8 轮 · 12 月 6 日 · 文件批量整理新增按单元格区域名称仅保留与仅删除筛选**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 23:17:12 至 23:24:14 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `7a6930e278bb40ccba7fa50319f0ce94` 和 `5114635f3a9648889fe96633988ada0f`。版本 0.9.9.8，安装包为 7204352 字节，SHA-256 为 `e0eb3225b33398d81672e53d252ff1cc2b665f14db45cb3d6c8eee757c4ddd38`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261206-organize-cell-filter/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261206-organize-cell-filter/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261206-organize-cell-filter/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/5114635f3a9648889fe96633988ada0f/validation/G-12.log)

「操作 → 文件操作 → 批量处理 → 文件批量整理」新增按工作表单元格区域名称筛选文件，复用 `LinkPathWorkbook`、`LinkPathArea` 与 `LinkPathList` 支持直接输入路径、下拉选择当前活动工作簿或文件管理器浏览选簿，加载可见工作表后支持框选、使用当前选区或直接输入区域（如 `A1:B2` / `A1：B2`）读取名称，执行「仅保留匹配文件」或「仅删除匹配文件」，并支持取消操作完整还原与确认操作回收备份。`FileOperationsProbe` 通过 267 项断言（含 `ABCDEF` 对 `A1:B2 = ABHJ` 的仅保留/仅删除、还原与确认回收、全角冒号解析、同目录名单簿保护及三类选簿与选区交互），`Feature099Probe` 通过 12019 项断言，`WorkbookToolsProbe` 通过 558 项断言。安装器与手工功能区点击待验收。

**第 9 轮 · 12 月 6 日 · 单体汇总链接更名与五个过程表窗口动态前端升级**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 18:03:10 至 18:10:11 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `3324f4420cd549ac8640027fe5300a80` 和 `bff5190de162489c9e476160f2797315`。版本 0.9.9.8，安装包为 7188480 字节，SHA-256 为 `856dcd0c705835dbbbe7ed31e1d4891403312f4c6c67be7672df32df2a126dff`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261206-batch-apple-ui/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261206-batch-apple-ui/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261206-batch-apple-ui/excel-validate-summary.json) · [后台验证日志](../C-01-ExcelIterate/build/runs/bff5190de162489c9e476160f2797315/validation/G-12.log)

功能区 `btnSingleSummary`、窗口标题、多文件窗口及预设说明统一更名为「单体汇总链接」，五个过程表末级窗口升级为分组白卡、胶囊滑动开关、分段步骤条、状态呼吸胶囊、独立矢量预设胶囊按钮与流光平滑进度条，并移除单体模板生成与 Notes 批量链接底部冗余的「关闭」按钮。报表布局探针 37 项（含高 DPI 13pt 行标题单行完整显示、右上角预设按钮与状态胶囊无遮挡间距、100%/150% 缩放及最小宽度等高对齐）、Notes 渲染与离线探针 100 项、独立 64 位 WPS 五个报表窗口回调核验 6 项及多文件批处理窗口对齐 11 项全部通过。安装器与手工功能区点击待验收。[报表布局核验](../C-01-ExcelIterate/build/20261206-batch-apple-ui/ReportFormLayout.log) · [Notes 渲染核验](../C-01-ExcelIterate/build/20261206-batch-apple-ui/NotesLinksRender.log) · [WPS 五窗口入口](../C-01-ExcelIterate/build/20261206-batch-apple-ui/WpsTemplateEntryWindows.log) · [WPS 多文件窗口](../C-01-ExcelIterate/build/20261206-batch-apple-ui/WpsFileBatchWindow.log)

**第 10 轮 · 12 月 5 日 · 文件夹目标保存后保持原打开状态**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 12:38:15 至 12:42:15 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `219f30e04a0d4096887678b527548127` 和 `782cb4ae750e41aebb1ecad387951db9`。版本 0.9.9.8，安装包为 7144448 字节，SHA-256 为 `77c6f55a3ea69efe0e95fb08dc030d6122d0ac8ee413ddd20448f94e270dea3c`。VSTO 清单及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261205-folder-keep-closed/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261205-folder-keep-closed/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261205-folder-keep-closed/excel-validate-summary.json) · [正式包及载荷核对](../C-01-ExcelIterate/build/20261205-folder-keep-closed/payload-receipt.json)

在独立 64 位 WPS 打开用户提供的清单工作簿副本。用前一轮保留的 50 个含外链过程表副本，分别通过正式包 DLL 的链接助手完成全部 413 条断开与全部 413 条替换，均核对磁盘结果及清单状态。两轮操作前、操作中及结束时前台均只有同一接收簿，仍可编辑保存。输入文件摘要一致。[全量断开实测](../C-01-ExcelIterate/build/20261205-folder-keep-closed/WPS-all.log) · [全量替换实测](../C-01-ExcelIterate/build/20261205-folder-keep-closed/WPS-replace-all.log)

WorkbookToolsProbe 通过 558 项断言，覆盖未打开目标保持关闭、原先打开目标按原路径重载及接收簿保存。同一回归用例在旧包中复现了额外的前台打开。安装器尚未运行。[旧包对照](../C-01-ExcelIterate/build/20261205-folder-keep-closed/baseline-regression.log)

# 三. WordUpdater 项目档案

## 1. 定位与输出

WPS文字VSTO加载项：逐格链接Excel、更新/查看链接及选择正文顶层表格。曾用名WpsLinkUpdater，仅迁移自身旧身份。命名空间/程序集 `WordUpdater`，唯一安装器[AA-Program/WordUpdater\_Setup.exe](../C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；build是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与归并规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 0.9.9.8，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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
| 加载与生成 | src/addin 的 ThisAddIn、Connect、AssemblyInfo 及生成文件；AA-Program 配置器和 src/configuration |
| 跨产品共用 | C-00-Shared；产品只保留功能薄入口，经 @shared/ 直接编译引用共用实现 |
| 构建与验证 | 根目录构建脚本；src/installer、src/pdf、src/tools、src/testharness；父目录 verify_shared.py |
| 依赖与证据 | lib 为必要编译依赖；build 为中间物、候选包、缓存与验证证据 |

单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python rebuild.py --background --mode full，再运行 python validate.py --background --site-html build/site-embedded.snapshot.html。候选包使用 --installer-output 写入 build，并通过 validate.py 的 --installer 指定。

链接来源模型与语法统一由 Links/_Shared/LinkFieldCode 解析，WordComCollection 提供 COM 集合适配；查看与粘贴不再调用更新引擎的内部辅助方法。跨产品纯坐标实现位于 C-00-Shared/src/addin/CellAddress，构建工具统一由 tool_catalog 与 project.json 登记。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

在仓库根的 `C-02-WordUpdater` 工作。当前分支为 `main`，本轮以 `775d0e8` 为基准，包含本地界面和版本更新。核心产物是 `AA-Program/WordUpdater_Setup.exe`。必读文件为 [产品配置](../C-02-WordUpdater/AA-Program/C2-Wordupdater_Configure.py)、[链接粘贴入口](<../C-02-WordUpdater/AC-Original Code/WordUpdater/Links/_Shared/LinkPasteEngine.cs>) 和下方最近十轮交付证据。按 Word 后台实际执行用例数、安装包有效载荷数和包摘要核对回执。链接操作以功能区按钮及保存重开后的字段表现为验收对象。

#### b. 【目标与验收】

验收 0.9.9.8 的安装、功能区和表格逐格链接。在独立 Windows 用户或测试机上核对安装包摘要及 VSTO 清单签名，安装后检查加载项版本和 WordUpdater 选项卡。准备含顶层表格的文档及有已知数据的工作簿，用矩形和 Ctrl 多区域各粘贴一次，检查 LINK 代码、单元格显示和更新值。再运行查看与定位，保存重开后复核字段。可直接运行后台回归和样本文档验证。需要改动用户当前安装时进入现场安排。关键项失败时记录错误及最小选区，待安装、建链、刷新全部通过后登记验收。

#### c. 【执行规范】

使用 .NET Framework 4.8、C# 5 和 Python 3.10 以上，正式产物经 Word BAT 更新，核对 G-14／G-15。后台验证和 Word LINK 探针使用隔离样本。现场记录 Windows 与 WPS 版本、安装器 SHA-256、目标表选择范围、粘贴生成字段数、更新成功字段数、定位结果以及文档保存重开结果。按后台回执和现场记录归档各自的运行标识。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

在仓库根核对 `git status --short --branch`、交付提交及配置版本，运行 `py -B -X utf8 C-02-WordUpdater/verify_package.py` 核对 VSTO 清单发布者与签名，用 `Get-FileHash` 对照安装包与本轮回执的摘要。确定可安装的测试机、空白文档和来源工作簿后开始安装验收。安装通过后按矩形、Ctrl 多选、更新及定位的顺序记录首个失败步骤。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 12 日 · WordUpdater 0.9.9.8 联合重建**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

G-14、G-15、G-16 通过，Word 后台执行 25 项检查。WordUpdater 沿用 0.9.9.8，功能与回调保持不变，随本轮内嵌资源重新构建并验证五份载荷。未安装或连接真实 WPS，前台宿主操作待验收。`WordUpdater_Setup.exe` 为 5080064 字节，SHA-256 为 `4c797f2c08832bea4ab2fd57daba7c096cb740163f8dbc63047daf8e66f83e43`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/build/20261212-excel-1000/current-delivery.json)

**第 2 轮 · 12 月 12 日 · PR #30 联合重建 WordUpdater**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。G-14 至 G-16 通过，Word 后台回归完成，清单双签名、五载荷及内嵌资源核验通过。未运行前台窗口和 WPS 实机验收。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5080576 字节，SHA-256 为 `26115bc840037d396895cbfdab4ae391108da5df3ee3f2e30ae7a10372a8cef0`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/build/20261212-pr30-release/current-delivery.json)

**第 3 轮 · 12 月 5 日 · 随 PR #28 完整联合重建 WordUpdater**

XyCabin 联合 BAT 完整验证，北京时间 01:28:29 至 01:33:32，退出码 0。联合重建标识 `699416d0ed0044caa38d1eaac64b54e7`，G-23 标识 `2362641ea9034676af9a73ac17a460d2`。G-14 与 G-15 通过，两份清单及五载荷通过联合核验。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5025280 字节，SHA-256 为 `e19896b004584fbae81f7baea1830d0994f6f4767e08543b80bb4d4f04378f44`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261205-pr28-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261205-pr28-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261205-pr28-release/validate-run-summary.json)

**第 4 轮 · 12 月 3 日 · 随联合完整模式重建 WordUpdater**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。G-14 与 G-15 通过，联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5022208 字节，SHA-256 为 `91bb35fb8b900d7d16e2f307975088e53b9a83837d1f420c0cf2f29c077e3a46`。 两份清单、五载荷和内嵌资源通过 G-23。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/validate-run-summary.json)

**第 5 轮 · 12 月 3 日 · 检查更新共享窗口回归**

Word 功能区自检及 85 项窗口目录检查通过。见[窗口检查](../C-02-WordUpdater/build/website-update-dialog.log)。

完整 BAT 于北京时间 11:52:24 至 11:53:04 运行，标识 92d963e1249842208ef9a3d1bfe9f618。源码编译通过，DLL 为 4355584 字节，SHA-256 为 948352b23d204747d8ebf09d1a395907afdcae3a748d585f5353f1a8ce98fa2a。G-14 因缺少本机发布证书及 PFX 在签名阶段退出 1。见[BAT 日志](../C-02-WordUpdater/build/website-update-full.log)及[重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**第 6 轮 · 12 月 1 日 · PR #26 同步上游与 PDF 回归**

隔离副本用已有的内嵌网站快照及 PDF 工作程序完成诊断编译，Word DLL 为 3611648 字节，SHA-256 为 `18405c277d7d8f292b8662679a6f4169923c69fe4335c41fd726b8828fa0397e`。功能区自检、84 项窗口检查、18 项 PDF 文件选择检查、6 项后台宿主隔离检查和五种 PDF 窗口预览通过。见 [诊断编译](../C-02-WordUpdater/build/pr26-source-diagnostic.log)与 [PDF 回归](../C-02-WordUpdater/build/pr26-refresh-PdfToolsProbe.log)。

Word BAT 完整模式于北京时间 14:48:37 至 14:48:43 运行，标识 `3e8bcfb5f95249c0a5315afd72237e15`。本地缺少上游网站图片，G-14 在生成网站快照的编译预检阶段退出 1，G-15 未运行。本轮未生成安装包。见 [BAT 日志](../C-02-WordUpdater/build/pr26-upstream-refresh-full.log)与[重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**合入前的验证记录**

11 月 30 日复验 PR #26，Word 编译、功能区自检、PDF 五种模式预览与九项处理流程通过。完整 BAT 于北京时间 17:06:42 至 17:07:22 运行，重建标识 `d9a8b0f1b76045c2af4275286432e37e`。G-14 因本机缺少证书及项目 PFX 在签名阶段退出 1，G-15 未运行。见 [BAT 日志](../C-02-WordUpdater/build/pr26-merge-full.log)和 [PDF 回归](../C-02-WordUpdater/build/pr26-merge-pdf.log)。

11 月 30 日完成 Word PDF 两入口回归，配置器 99 项和功能区自检通过。PDF 五种模式预览、页签切换、内嵌工作进程和 9 个处理流程通过。完整 BAT 于北京时间 00:25:14 至 00:26:14 运行，重建标识 `6432d9e6a4bd4d5eac4c547e6f578748`。编译通过，G-14 因缺少证书和项目 PFX 在签名阶段退出 1，G-15 未运行，本轮未生成安装包。见 [验证日志](../C-02-WordUpdater/build/notes-pdf-ribbon-pdf.log)及 [重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**第 7 轮 · 11 月 27 日 · 公共窗口调整验证**

11 月 27 日为验证公共窗口调整执行 Word 完整 BAT，编译通过，窗口目录 82 项检查通过。北京时间 23:20:46 至 23:21:24，重建标识 `5661a883c7864154a7b57a31bdb6327d`，G-14 的签名阶段因缺少发布者证书及项目 PFX 退出 1，G-15 未运行，本轮未生成安装包。见 [重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**第 8 轮 · 11 月 25 日 · Word 完整 BAT 与独立打包验证**

11 月 25 日的完整 BAT 于北京时间 10:49:09 至 10:50:03 执行，退出码 0，G-14／G-15 通过。重建标识 `dcaa8bc8862143908d3187c355a3cd6d`，验证标识 `6840736caa854ca7aea769abacf46d48`。见 [BAT 日志](../C-02-WordUpdater/build/20261125-link-assistant-bat.log)与 [验证摘要](../C-02-WordUpdater/build/validate-run-summary.json)。

`WordUpdater_Setup.exe` 为 4247040 字节，SHA-256 为 `d7c5974153811bfc59ec0371ae27e794d97098216f0aefabfb116b51350a0096`。后台验证实际执行 25 项，校验五载荷与清单签名。

在保留仓库源码与编译依赖的隔离副本中，Word BAT 在缺少网站正式 HTML 和 Excel 安装器的环境完成完整重建与验证。见 [独立打包验证](../C-02-WordUpdater/build/20261125-standalone-fixture.log)。安装及 WPS 功能区现场验收单列。

# 四. XyCabin 项目档案

## 1. 定位、关系与源码地图

网站介绍两个加载项，提供指南/版本/下载、开发流程、反馈与音乐；邮件/网盘需要网络。HTML内嵌CSS、JS、SVG、MP3和下载指引PNG，无CDN、外部字体、fetch邻近文件依赖。AA-Program/XyCabin.html独立网页含两EXE；两DLL资源是同一无EXE快照。Website不是第三个WPS加载项，不产第三份EXE。

| 当前源码                                         | 职责                            |
| -------------------------------------------- | ----------------------------- |
| AA-Program/C3-XycabinSite_Configure.py       | 唯一品牌、文案、指南、版本、颜色、声音和下载配置      |
| src/site_core.py、site_template.html          | 校验/转义/序列化、单页布局及通用交互           |
| src/site_audio.js、site_downloads.js          | 音频状态机、下载解码/菜单/弹窗              |
| src/assets/tranquility.mp3、unblock-guide.png | 必需项目内音乐片段与下载提示图，普通重建不依赖开发机原文件 |
| rebuild.py、src/delivery.py、build_cache.py    | 固定快照、两包暂存、联合验证/事务发布/回滚、内容缓存   |
| validate.py、src/tools                        | 前端、目录/文档、资源、事务、无旧build集成与清理探针 |

三个输出区统一AA-Program（唯一HTML、配置与批处理）、AB-Graphic（当前PNG与图标）；文档统一在C-04-Devlog维护；build留工具、收据与证据。两加载项不保留网站模板副本；相关输入路径按脚本位置计算。

## 2. 携带源码复现

完整交付带三个同级项目、根目录 verify_shared.py、两加载项 lib、公开 signing.json 和项目内资产。正式签名使用本机已配置的固定证书及私钥，证书缺失时从本机 PFX 导入。仅重建单加载项也带完整 Website。环境：Windows、可执行Python≥3.10、Node.js、.NET Framework4.8/C#5。先实际--version核解释器，子进程参数列表/UTF-8；普通构建不需网络或FFmpeg。

预览运行 `python AA-Program/C3-XycabinSite_Configure.py`，只改HTML；仅使用成功交付记录中版本/大小/摘要匹配的包，无记录或变更时默认下载不可用。不要手改生成HTML或把配置器移出固定目录。

联合交付直接运行本项目AA-Program批处理：1增量、2完整（均--background），或 `python rebuild.py --background --mode full`，不必先跑两单项目批处理。随后 `python validate.py --background` 只核对正式产物，默认共 19 个 G，两个产品业务回归各执行一次；机制自检另用 `python validate.py --background --developer-checks`，独立摘要保存到 development-run-summary.json。后台子进程统一无控制台、关闭默认输入，焦点切换只读记录于本轮日志；回填审计后 `python src/tools/layout_probe.py --strict-evidence`核引用。安装、真实file下载/播放、WPS点击单列验收。

## 3. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

在仓库根的 `C-03-Website·Xycabin` 工作。当前分支为 `main`，本轮以 `775d0e8` 为基准，包含本地界面和版本更新。核心产物为 `AA-Program/XyCabin.html`，页面携带 Excel-Iterate 1.0.0.0 和 WordUpdater 0.9.9.8 安装包。必读文件为 [站点配置](../C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py)、[下载实现](../C-03-Website·Xycabin/src/site_downloads.js) 和下方最近十轮交付证据。按完整重建通过关口数、联合收尾通过关口数及内嵌 EXE 字节一致包数核对回执。

#### b. 【目标与验收】

验收离线打开、版本和本地下载。在独立目录用浏览器以 `file://` 打开本轮 HTML，核对两个产品的版本、指南与下载入口。各下载一个安装包，逐个比对文件名、字节数和 SHA-256，目标为两份下载内容均与本地独立包一致。可直接复核本地产物、运行前端门禁并在测试目录下载。遇到浏览器阻止下载时保存提示、版本和页面入口，待两包均能保存且摘要匹配后登记通过。GitHub Release 的处理另按发布任务安排。

#### c. 【执行规范】

Windows 上使用 Python 3.10 以上和 Node.js。收到用户明确的联合打包要求后，用 `AA-Program/一键重建并打包.bat` 选项 2，冻结正文和签名配置，按退出码、18 个构建关口和 G-23 核对结果。回填三处交付证据后运行 `src/tools/layout_probe.py --strict-evidence`，复核剔除审计节后的正文摘要。记录浏览器版本、本地 HTML 摘要、各下载文件大小与 SHA-256。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

先核对 `git status --short --branch`、交付提交、站点配置版本和本轮收尾标识。用 `Get-FileHash` 核对 HTML 与两包。摘要相符后复制 HTML 到独立目录，打开离线页并开始两次下载，逐条填入结果。发生摘要偏差时保留原产物和回执，检查网页与独立包的交付源是否对应。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 12 日 · XyCabin 两款安装包与下载清单核对**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

核对页面、两个产品的版本说明和下载路由。Excel-Iterate 为 1.0.0.0，WordUpdater 为 0.9.9.8。解码页面中的两份安装包后，逐字节比对同轮独立安装包，结果一致。本轮只生成本地文件，未上传到网站或 GitHub。未安装或连接真实 WPS，前台宿主操作待验收。`XyCabin.html` 为 18540675 字节，SHA-256 为 `1eda41235efcb5e232e0f7173e23eb1ebcf355d5ececa49e3e52fa402df74e03`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/build/20261212-excel-1000/current-delivery.json) · [文件核对](../C-03-Website·Xycabin/build/20261212-excel-1000/verified.json)

**第 2 轮 · 12 月 12 日 · PR #30 联合打包与离线下载核对**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。18 个构建关口与独立 G-23 均通过。离线网页内嵌的两份安装包与本地 EXE 逐字节一致。`XyCabin.html` 为 18518997 字节，SHA-256 为 `b1ae0e1115ccd2ed045f4be82bf8ab88d8ad8172b38ec44177f9002718036c12`。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/build/20261212-pr30-release/current-delivery.json)

**第 3 轮 · 12 月 5 日 · PR #28 联合构建与 GitHub Release 核验**

XyCabin 联合 BAT 完整验证，北京时间 01:28:29 至 01:33:32，退出码 0。联合重建标识 `699416d0ed0044caa38d1eaac64b54e7`，G-23 标识 `2362641ea9034676af9a73ac17a460d2`。18 个构建关口与 G-23 通过。`XyCabin.html` 为 18164932 字节，SHA-256 为 `9a64e535910d643faa8812cbaaa54ff3c55758674f33af2587dc14f940a09fe0`。HTML 内嵌的两个安装包与独立附件逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261205-pr28-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261205-pr28-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261205-pr28-release/validate-run-summary.json)

Django 59 项测试通过，覆盖统一清单、分产品接口和未发布产品。[Django 回归日志](../C-03-Website·Xycabin/build/pr28-server-test/django-test.log)

GitHub Release `v0.9.9.8` 的标签指向构建提交 `2a5efdd033a391791f082f0d6ce4dd32b81faa18`。三个附件重新下载后，大小与 SHA-256 均与本地正式产物一致。旧附件、说明与标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9.8) · [发布前记录](../C-03-Website·Xycabin/build/release-audit/release-20261205-013425/release-before.json) · [发布后记录](../C-03-Website·Xycabin/build/release-audit/release-20261205-013425/release-after.json)

**第 4 轮 · 12 月 3 日 · 同批重建两安装器和离线站点**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。18 个构建关口和 G-23 通过。`XyCabin.html` 为 18104856 字节，SHA-256 为 `eba4c935bf3f27707e4f1b97e56a47e21c9604b81298f5689d7131581970fc76`。 离线 HTML 内嵌的两个安装器与本轮独立安装包逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/validate-run-summary.json)

GitHub Release `v0.9.9.8` 的标签指向联合构建提交 `2b78158092a44ad8eb4393b0b969179a2aac9fbd`。三个附件重新下载后的大小与 SHA-256 均与本地正式产物一致，发布说明同步记录了构建提交和附件摘要。旧附件、说明和标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9.8) · [发布前记录](../C-03-Website·Xycabin/build/release-audit/release-20261203-165501/release-before.json) · [发布后记录](../C-03-Website·Xycabin/build/release-audit/release-20261203-165501/release-after.json)

**第 5 轮 · 12 月 3 日 · 网站更新清单按插件发布**

网站分别提供 Excel-Iterate 与 WordUpdater 的更新清单，清单包含产品标识、版本及同站下载入口。双清单生成、产品隔离及站点自检通过。本环境缺少 Django 依赖，动态接口测试未执行。见[站点自检](../C-01-ExcelIterate/build/product-update-site.log)及[Django 测试日志](../C-03-Website·Xycabin/build/product-update-django.log)。

**第 6 轮 · 12 月 3 日 · 官网公开 Excel 版本信息**

新增官网 /update.json。动态站点只公布可下载的 Excel 版本，静态站点从同一份发布网页导出清单。静态清单导出及站点自检通过。当前环境缺少 Django 依赖，服务端测试未运行，官网上线状态待核对。见[站点自检](../C-01-ExcelIterate/build/website-only-update-site.log)及[Django 测试日志](../C-03-Website·Xycabin/build/website-only-update-django.log)。

**第 7 轮 · 11 月 25 日 · 网站联合完整验证与 G-23**

最近一次网站联合打包在 11 月 25 日运行 [网站联合 BAT](../C-03-Website·Xycabin/AA-Program/一键重建并打包.bat)，选择「2. 完整验证」。北京时间 01:54:32 至 01:59:09，退出码 0。18 个重建关口及 G-23 通过。重建标识 `f2e51caeaacc47e5b34aa7425c3874bd`，收尾标识 `3fda4f22f75040399379c10be3944f0d`。见 [BAT 日志](../C-03-Website·Xycabin/build/v0998-bat-20261125-015432.log)、[本轮交付数据](../C-03-Website·Xycabin/build/v0998-delivery-f2e51caeaacc.json)。

`XyCabin.html` 为 14591511 字节，SHA-256 为 `29cc83d9e58436f1f44f860428e9c53e562a14a85838bc68c81684222edc02b0`。该次联合打包核对了网页内嵌安装包与同轮独立安装包逐字节一致 2 份，版本均为 0.9.9.8。实际浏览器离线下载由现场验收记录。
