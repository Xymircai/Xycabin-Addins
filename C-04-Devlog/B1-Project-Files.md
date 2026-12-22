**三项目档案与版本**

最后更新：2026-12-22 ｜ Excel-Iterate **1.1.7** ｜ WordUpdater **1.0.4** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。本轮 Excel-Iterate 版本为 1.1.7，WordUpdater 版本为 1.0.4。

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

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.1.7，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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

Excel-Iterate 保持 1.1.7，交付物为 `AA-Program/Excel_Iterate_Setup.exe`。本轮在 1.1.7 备份选择流程基础上仅调整批量复制数据「更新目标原文件（完成后可选备份）」执行结束后的「保存目标工作簿备份」提示框正文，将两条备份选择说明中的“是”“否”分别改为“确定”“取消”；备份保存、彻底清除、还原与清除备份逻辑不变。1.1.7 引入的备份去向选择流程（`DataMigrationForm.HandlePostExecuteBackups`）保持不变：执行提交期间仍经 `MigrationOutputTransaction.Commit` 原子替换并暂存替换前文件以保障中途故障安全；结束后立即询问用户是否保存备份——选“确定”经隔离 STA `HostDialogService.Folder` 选定本机任意路径并由 `MigrationOutputTransaction.RelocateBackups` 校验 SHA-256 迁移（自动避让同名碰撞与目标原文件）、随后彻底删除原临时 `复制备份` 目录并登记新路径供「还原操作」/「清除备份」使用（`Restore` 同步支持跨盘符还原，`DeleteBackups` 仅清理自有 `复制备份`/`迁移备份` 空目录而不删用户自选目录）；选“取消”立即彻底删除全部临时备份文件及空目录，不留任何备份残留。WordUpdater 生产代码未变，保持 1.0.4。

#### b. 【目标与验收】

离线 `DataMigrationProbe` 仍覆盖执行后备份选择、取消目录框重询、选否零残留、选是迁移避让碰撞与同目录防覆盖、从自选目录还原及清除不删用户目录断言；`DisciplineProbe`、`RuntimeQualityProbe`、`DialogSizesProbe --core`、`window_thread_probe`、`SourceLayoutProbe` 与 `verify_devlog` 回归通过。现场安装 `1.1.7` 后在 WPS 中实测「保存目标工作簿备份」提示框正文显示两条选择说明为“确定”“取消”，且选“确定”可保存到自定义目录并验收「还原操作」、选“取消”后原目录无任何 `复制备份` 文件或文件夹残留。

#### c. 【执行规范】

改动位于 `Data/AuditToolbox/DataMigration/DataMigrationForm.cs` 的提示文案，无新增文件、目录或公共实现。按用户要求保持 `Excel-Iterate` 为 `1.1.7` 不递增版本，同步更新 C1/C3 版本摘要、B1 与 A-UserGuide；按 R-17 固定正文后完整重编与后台验证，随后回填证据并运行 `verify_devlog`。

#### d. 【起手动作】

先读 B0、B3 和最新回执，对照 B4 核对实现；运行 `DataMigrationProbe`、`DisciplineProbe`、`RuntimeQualityProbe`、`DialogSizesProbe <dll> --core` 与 `window_thread_probe`，计数以本轮实际输出为准。现场安装 `1.1.7` 后核对批量复制数据完成弹窗正文为“确定”“取消”选择说明，并复测保存备份与彻底清除零残留。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 22 日 · Excel-Iterate 1.1.7 批量复制数据备份提示文案调整**

基于 1.1.7 交付与本地修改（按用户要求保持 Excel-Iterate 为 1.1.7 不递增版本，同步更新 C1/C3 版本摘要、B1 接手摘要与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 01:15:18 至 01:17:26，退出码 0；后台验证 01:17:31 至 01:20:50，退出码 0。G-11 重建（128.2 秒）与 G-12 后台验证（199.3 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `a1b9978c808a4321b46bb49794f8770d`、`0f9782e6a1b54fb4aa34df9fad199b9f`。`AA-Program/Excel_Iterate_Setup.exe` 为 8126976 字节，SHA-256 为 `047E987B7EA636ECE78DDCCE59BE7768F146722299ADD44AB39307206AD81BD6`。

变更：批量复制数据执行结束后「保存目标工作簿备份」提示框（`DataMigrationForm.HandlePostExecuteBackups` 的 `UiDialog.Show` 正文）将两条备份选择说明中的“是”“否”分别改为“确定”“取消”，弹窗标题、按钮与选“确定”保存到自选目录、选“取消”彻底删除临时备份的行为不变；`A-UserGuide` 同步更新为选“确定”/“取消”；B1 与 C3 的 1.1.7 版本摘要同步为“确定”“取消”表述。

定向复测：`DataMigrationProbe` 510 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项、`SourceLayoutProbe` 29 项、`window_thread_probe` 模态边界检查及清单双签名与五载荷核对均通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.7 后核对批量复制数据完成弹窗正文为“确定”“取消”选择说明，并复测选“确定”保存备份（含跨盘符还原与清除备份）及选“取消”彻底清除零残留待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/a1b9978c808a4321b46bb49794f8770d/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/0f9782e6a1b54fb4aa34df9fad199b9f/validation/G-12.log)

**第 2 轮 · 12 月 22 日 · Excel-Iterate 1.1.7 批量复制数据执行结束后自主选择保存或彻底清除备份**

基于 1.1.6 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.7，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 二.6 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 00:44:35 至 00:45:54，退出码 0；后台验证 00:45:55 至 00:49:53，退出码 0。G-11 重建（79.3 秒）与 G-12 后台验证（238.3 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `32f99f213b8445018f07188e5f00b20b`、`5533b985b7ba4634a98b9fe36b04ba09`。`AA-Program/Excel_Iterate_Setup.exe` 为 8126976 字节，SHA-256 为 `2948F2D8C10B6D8B4939C59059A5B641EA29641682439C0F16AF1F3B65D060DD`。

变更：批量复制数据（`MigrationOutputTransaction.cs`、`DataMigrationForm.cs`、`Connect.DataMigration.Entry.cs`、`MigrationPresets.cs`）在勾选「更新目标原文件（完成后可选备份）」执行结束后新增备份去向选择流程（`DataMigrationForm.HandlePostExecuteBackups`）：提交阶段仍先经 `MigrationOutputTransaction.Commit` 原子替换并暂存原文件保障故障安全；全部写入提交并刷新进度条至 100% 后，通过隔离 STA 线程 `UiDialog.Show` 询问是否保存更新前备份——选「是」通过 `HostDialogService.Folder` 选定本机任意路径，调用 `MigrationOutputTransaction.RelocateBackups` 复制并校验 SHA-256（同名自动编号避让且永不覆盖目标原文件），全部成功后自动删除原临时 `复制备份` 目录、更新 `target.Backup` 并登记还原点（若取消目录选择则重新询问是否保存，保存失败保留临时备份并允许重试）；选「否」立即调用 `MigrationOutputTransaction.DeleteBackups` 彻底删除全部临时备份文件与空 `复制备份` 目录且不留任何残留。同步升级 `MigrationOutputTransaction.Restore` 支持跨盘符（如目标在 C 盘、备份在 D 盘）经目标同卷临时替换并校验回写备份目录；加固 `DeleteBackups` 仅清理自有 `复制备份`/`迁移备份` 空目录而永不删除用户自选文件夹。`DataMigrationProbe` 在 `TransactionChecks` 新增 5 项断言覆盖取消目录重询、选否零残留、选是迁移避让碰撞、保存到目标同目录防覆盖、自选目录还原与清除不删用户目录；`DataMigrationLiveProbe` 接入 `BackupChoiceOverride`。

定向复测：`DataMigrationProbe` 510 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项、`SourceLayoutProbe` 29 项、`window_thread_probe` 模态边界检查及清单双签名与五载荷核对均通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.7 后复测批量复制数据执行结束弹窗选「是」指定本机路径保存备份（含跨盘符还原与清除备份）及选「否」彻底清除零残留待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/32f99f213b8445018f07188e5f00b20b/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/5533b985b7ba4634a98b9fe36b04ba09/validation/G-12.log)

**第 3 轮 · 12 月 21 日 · Excel-Iterate 1.1.6 批量复制数据全方式预检与分块执行提速、停止操作按钮与逐映射进度条**

基于 1.1.5 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.6，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 6.9/6.10 与 A-UserGuide，登记 `project.json` 并运行 `feature_index.py --write` 同步 B4；按要求保持 1.1.6 合并完成现场核验修复、进度条逐映射推进与固定预估、「开始预检」更名及全六方式提速；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 22:26:20 至 22:28:17，退出码 0；后台验证 22:28:17 至 22:32:16，退出码 0。G-11 重建（116.2 秒）与 G-12 后台验证（238.8 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `2c01101357244b5aa6a8e928f500b192`、`56106947ddef4289b115491ac6caaeaf`。`AA-Program/Excel_Iterate_Setup.exe` 为 8111104 字节，SHA-256 为 `A5EC2DF8082CBAC3DA3D5AD2FB095984BF5CC474CABC62B44EF76510B53D980B`。

变更：批量复制数据新增 `MigrationPackageRead.cs`，针对未加密 `.xlsx`/`.xlsm` 为全六种方式提供 OOXML 目标缓存预检（含 `SheetNames`/`DefinedNames`/`ExternalLinkSet`/`styles.xml` `@` 文本格偏移及 `customHeight="1"` 行高过滤），独立预检（`PreviewOnly=true`）下「粘贴链接」「只写数值」「数值+格式」「只写格式」经 `MigrationBackgroundSession.RunManaged` 免启动后台 WPS，「公式+格式」预检跳过无用逐格样式采集；执行阶段「粘贴链接」「只写数值」「只写公式」统一支持 512 行分块整块写入（`WriteLinkChunk`/`WriteContentChunk`，非粘贴链接写前整块 `ClearContents`、单格 1×1 直写与 `NeedsCellTextGuard` 保护 `=普通文本`/前导零字符串）与整块重开核验（`VerifyLinkBlock`），「粘贴链接」在关闭态 `stage` 优先执行 `VerifySavedPasteLinks` 包级全量核验，回退 COM 重开时经 `VerifySavedNamesAndLinks` 保持 OOXML 对 OOXML 同源校验名称与外链（规避 `_xlnm._FilterDatabase` 前缀差异）。同步修复 `MigrationRangeRead.cs` 相邻合并区、行高二分、列优先 `@` 探测与取消穿透。`DataMigrationForm.cs` 将原「预检与预览」更名为「开始预检」并在其左侧新增淡红警示「停止操作」按钮（`migrationStop`，空闲禁用、运行中启用、点击不关窗，后台 WPS 取消宽限 2 秒）；批量执行 `WriteGroup` 每完成一个映射写入置为 `已写入` 并立即刷新进度条，使进度条每完成一个映射推进一格（写入全部完成后在保存与核验阶段保持 95%，提交完成后到 100%），并在启动前固定计算并展示预估总耗时（`EstimatePrecheckMilliseconds` / `EstimateMilliseconds`），执行期间不再频繁变动「预计剩余」。`DataMigrationProbe` 扩充 `RunProgressChecks`、`PackagePasteLinkChecks` 与 `StopButtonChecks`；`DataMigrationLiveProbe` 同步按钮名与 `--links` 用例。

定向复测：`DataMigrationProbe` 505 项（`--render` 513 项）、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项及 `SourceLayoutProbe` 29 项均通过；清单双签名与五载荷核对通过。此前已以 5 份桌面真实审计工作簿及现场 WPS 实机保存的 122052 格 `stage` 副本验证纯 OOXML 预检 231–393 毫秒、全量落盘核验 `VerifySavedPasteLinks` 245 毫秒一次性通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.6 后复测「开始预检」按钮、逐映射推进的进度条与固定启动前预估耗时、多方式提速及运行中点击「停止操作」响应待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/2c01101357244b5aa6a8e928f500b192/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/56106947ddef4289b115491ac6caaeaf/validation/G-12.log)

**第 4 轮 · 12 月 21 日 · Excel-Iterate 1.1.5 批量复制数据粘贴链接整块读写与方式表头批量下拉**

基于 1.1.4 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.5，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 6.2/6.9/6.10 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。因 BAT 末尾含交互暂停，按 R-17 直接运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 14:32:57 至 14:35:01，退出码 0；后台验证 14:35:09 至 14:40:15，退出码 0。G-11 重建（123.8 秒）与 G-12 后台验证（305.8 秒，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `19796817565d49e3ba332c73c0271b8a`、`b335e86d0b11427ead63f040c63b3833`。`AA-Program/Excel_Iterate_Setup.exe` 为 8027648 字节，SHA-256 为 `D6B3DF7B21C9B2618D549D8408EF515CC892E522540E2B23807CA582B8E4516E`。

变更：批量复制数据「方式」表头右侧新增与行内胶囊同风格的批量下拉（共同方式显示该方式，混合显示「批量选择」；六项菜单按现有顺序、共同方式勾选、无行可接受的方式禁用），`BatchModeSelected` 一次作用于全部映射行（含未启用行），逐行重算行遇非数值方式保持不变并在状态栏说明，仅实际变更才使预检失效，`batchRevision` 拒绝陈旧提交，翻页/缩放/滚动/只读关闭菜单。新增 `MigrationRangeRead.cs`（`MigrationRangeReader`）：`Value2`/`Formula2` 矩阵兼容标量、一维与 1 起始二维，公式按数组元素以 `=` 开头判定并对 `Value2` 同为 `=` 开头的格单格 `HasFormula` 确认以排除 `=普通文本` 文本常量，`MergeCells` 三态递归定位合并区并保留切断报错，行高列宽按首列/首行单格读，`NumberFormat` 三态递归定位 `@` 格；源仅非格式方式整块读取，目标预检全部方式整块读取，粘贴链接按 512 行且不超过 16384 格分块 `AssignFormula(range, LinkMatrix)` 写入、合并前清空从属格，重开核验整块比对公式/空值/合并/行高列宽，不符格先 `VerifyCell` 单格复核；粘贴链接在源/目标外链不可达时仍走整块路径：预检改用合并布局 + `WorksheetFunction.CountA`（源按合并从属区行段扣减）与 `SpecialCells(xlCellTypeFormulas)`（失败退回公式矩阵）计数，目标用 CountA 计覆盖数，写入与核验不受外链健康限制；非粘贴方式外链不健康回退逐格；其他异常宿主返回回退逐格，整块写入失败块退回逐格，多列 `HasArray` 返回 DBNull 时逐列按单列 bool 检查，`EstimateMilliseconds` 为逐格成本加保守下限。`DataMigrationProbe` 新增 `BulkReadChecks`（六种方式整块与强制逐格预览逐项一致、矩阵形态、合并、文本常量、数组、格式、外链不可达时的粘贴链接计数与写入、写入/核验故障注入、24×12 范围级调用次数）与 `BatchModeChecks`（表头胶囊几何 100%/150%、共同/混合/只读、批量应用、逐行重算限制、预检失效、陈旧提交），并扩展 `Render` 输出表头胶囊截图；`DataMigrationLiveProbe` 新增 `--links` 7×21×1453 实机场景。

定向复测：`DataMigrationProbe` 465 项（`--render` 473 项）、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12422 项及 `SourceLayoutProbe` 29 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下 7×21×1453 粘贴链接整块预检/执行耗时与链接/合并/格式结果、表头批量下拉点击交互与逐行重算限制待现场验收（可运行 `DataMigrationLiveProbe --links` 并用用户桌面预设复测）。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/19796817565d49e3ba332c73c0271b8a/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/b335e86d0b11427ead63f040c63b3833/validation/G-12.log)

**第 5 轮 · 12 月 20 日 · Excel-Iterate 1.1.4 往来抵消输出居中与合并抵消默认值**

基于 1.1.3 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.4，同步 C1/C3 配置器、B1 版本表、B2、B3 R-28 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`（安装器提示输入 N），北京时间 23:19:48 至 23:25:58，退出码 0。G-11 重建（203.2 秒）与 G-12 后台验证（165.8 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `a20df53526fb49a8a01f33103935afc0`、`bea73b0ca73444fa8a6266344dcd4653`。`AA-Program/Excel_Iterate_Setup.exe` 为 7966208 字节，SHA-256 为 `2DF9CF41238CB964463A186E4634EEC2469B87A9717B03108941A398482122E6`。

变更：往来抵消全部输出（非层级「往来抵消差异/结果」、层级各作用域结果/差异表及「集团往来差异汇总表」）的表头与全部非金额数据列水平、垂直居中，金额列保留会计格式与右对齐；`EliminationHost` 新增矩阵/差异表居中列与差异表行跨度 `DiffDataRowSpan`，`FinishMatrixOutput` 收尾按单元格或合并区逐格重设表头居中，修正 WPS 下纵向合并表头靠左；`Connect.Elimination` 非层级差异/结果表、层级作用域与汇总表均接入，去掉差异表格式行数重复计入组间空行，收入成本结果表继续仅备注、调整事项、会计科目列居中。合并抵消弹窗「写入空行」默认由 0 改为 1（往来抵消与收入成本抵消共用），表头行保持默认 2，`EliminationRequest` 默认值同步。

定向复测：`EliminationProbe` 286 项（新增居中列 0-5/14 与固定五列、GroupGap=1 空行跨度断言）、`RuntimeQualityProbe` 67 项（新增弹窗默认表头行 2 与写入空行 1 断言）、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下弹窗默认值、往来抵消各表表头与非金额列居中、金额列右对齐、组间 1 行空行及取消还原待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/a20df53526fb49a8a01f33103935afc0/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/bea73b0ca73444fa8a6266344dcd4653/validation/G-12.log)

**第 6 轮 · 12 月 20 日 · Excel-Iterate 1.1.3 往来抵消分层模型重构与七表输出**

基于 1.1.2 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.3，同步 C1/C3 配置器、B1 版本表与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 21:26:13 至 21:31:24，退出码 0。G-11 重建（184.5 秒）与 G-12 后台验证（124.8 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `ed35e79f4e434b31819a0f2c92f5cf5e`、`49c24b6f7ce740869cd7e9e4da78af08`。`AA-Program/Excel_Iterate_Setup.exe` 为 7963136 字节，SHA-256 为 `8719ABAFEBC3948B45153B02B013CA5E4FBB7B643583B0384C5755F3801251D4`。

变更：往来抵消层级结构改为虚拟分组树，**有下级时同层编码仅作合并范围编码、不得再有同层主体行，只有无下级时该层才可为叶子主体**；根 `00-` 只需至少两个第一层分支，不再要求 `01-` 母公司实体。层级输出改为七表：首张 `集团往来差异汇总表` 对全部有效原始主体两两组合只出差异表，随后各作用域按 `结果` 先于 `差异` 输出（如 `！00-往来抵消结果`、`！00-往来抵消差异`、`！01-...`、`！02-...`）。每条往来按主体与对方的最近共同父分组（LCP）归属且只抵消一次：`！00` 仅统计跨第一层组的原始主体行并保留原始公司名称（样例 9 公司对/27 差异行/18 结果行），`！01` 组内 3 对/9 行/6 行，`！02` 组内 6 对/18 行/12 行，汇总表 18 对/54 行；深层如 `01-01-01` 与 `01-01-02` 归 `01-01`，与 `01-02` 归 `01`，跨顶层归 `00`。来源表「合并抵消金额」E 列新增 `ComputeHierarchyRowOffsets` 按相同 LCP 分组逐行回写（样例 E2=1000、E3=200、E4=800、E21=100、E22=30、E23=70，条件否 0；非层级旧 `ComputeRowOffsets` 回归不变），确认框/预览/日志同步七表与汇总表数量，原备份/自动保存/取消还原/冲突校验保留。

定向复测：`EliminationProbe` 283 项（更新为新七表/LCP/存在性规则/E 分层回写及旧口径回归断言）、`RuntimeQualityProbe` 66 项、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；更新后的 `AD-Temporary Space/测试工作簿/往来抵消_层级结构测试.xlsx`（新样例 `！01-01~03`/`！02-01~04`/`！03-`/`！04-`）经生产 DLL 8 项端到端断言通过，清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下七表输出顺序/名称、00 跨组与 01/02 组内抵消、E 列按 LCP 回写及取消还原待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/ed35e79f4e434b31819a0f2c92f5cf5e/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/49c24b6f7ce740869cd7e9e4da78af08/validation/G-12.log)

**第 7 轮 · 12 月 19 日 · Excel-Iterate 1.1.2 联合重建与验证**

以 `main` 的 `f14b5c7` 和两处本地构建修复运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 22:06:49 至 22:13:33，退出码 0。联合重建标识 `a20fef0c9bff4483bba6cb1833a80240`，正式产物收尾标识 `fd5fe1a075ea4c2381d9887ec315d28d`。

G-11 重建、G-12 后台回归、G-13 五载荷和内嵌资产均通过。《Excel_Iterate_Setup.exe》为 7716864 字节，SHA-256 为 `20FDE27D5518403ADFEC596ADB76E0BF28E957853A5D16B7B4A5488EC323D4CD`。实际安装、前台窗口和真实 WPS 工作簿或文档操作另行验收。

[重建摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json>) · [G-13 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a20fef0c9bff4483bba6cb1833a80240/rebuild/G-13.log>) · [G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/fd5fe1a075ea4c2381d9887ec315d28d/closing/G-23.log>)

**第 8 轮 · 12 月 18 日 · Excel-Iterate 1.1.2 往来抵消结果表列宽自适应包含首行合计**

基于 1.1.1 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.2，同步 C1/C3 配置器、B1 版本表与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 22:00:26 至 22:08:43，退出码 0。G-11 重建（245.0 秒）与 G-12 后台验证（251.0 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `326ed21d2fbb47aba600ec40d0392802`、`2c4653c8cbc34dc5a86f282081a8d183`。`AA-Program/Excel_Iterate_Setup.exe` 为 7589376 字节，SHA-256 为 `20505FBDADCCC90166176A7D154B5CC4D975FF3BA72BE3E65F07B25ADA534C32`。

变更：`FinishMatrixOutput` 增加显式 `totalRow` 参数与 `MatrixFitTopRow` 逻辑，结果表列宽 AutoFit 区域改为从首行合计行（存在时）覆盖至全部数据末行，差异表仍从表头行覆盖至数据末行；非层级与层级新工作簿结果表调用均传入 `TotalRow ? startRow : 0`，同时修正关闭首行合计或自定义起始行时误用 `headerRow - 1` 导致上方无关行被套用合计格式/纳入适配的边界。样例工作簿 `！00-往来抵消结果` G1/H1 的 `4,440.00` 等首行合计长数字不再因列宽仅 8.18 显示 `#####`；`A-UserGuide` 同步说明列宽按合计行、表头与全部数据行最宽显示内容自动适配。

定向复测：`EliminationProbe` 283 项（新增 2 项列宽适配起点断言）、`RuntimeQualityProbe` 66 项、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下往来抵消结果/差异表列宽与首行合计完整显示待现场验收（需以实际生成工作簿核对不再出现 `#####`）。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/326ed21d2fbb47aba600ec40d0392802/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/2c4653c8cbc34dc5a86f282081a8d183/validation/G-12.log)

**第 9 轮 · 12 月 18 日 · Excel-Iterate 1.1.1 层级前缀符号保留与合并抵消金额回写**

基于 1.1.0 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.1，同步 C1/C3 配置器、B1 版本表与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，北京时间 16:17:45 至 16:25:07，退出码 0。G-11 重建（173.5 秒）与 G-12 后台验证（267.8 秒，后台执行 32 项，含 1 项缺少 Node.js 跳过）均通过，运行标识为 `8c0d7bb31bbf4b0daa6ed1852e5d29a6`、`c7a7bc3280764ec384d3efa3dc483e0b`。`AA-Program/Excel_Iterate_Setup.exe` 为 7588864 字节，SHA-256 为 `B3D4B856886B68327239D07B1FD281B09F712C4F71891D91ECE4AE998E5521C6`。

变更：往来抵消层级结构支持开头任意连续非数字前缀（如 `！02-01-`、`#01-`），同一来源表参与行须统一前缀，否则阻断；前缀不参与层级归属、分组、母公司识别和成员计算，仅保留到工作表名（`！00-往来抵消差异/结果`、`！02-往来抵消差异/结果`、深层 `！02-01-往来抵消差异/结果`），报表显示名仍为 `00-A1（合并）`/`02-B1（合并）`，非法工作表字符替换为下划线；无前缀保持旧表名。列映射新增往来抵消可选角色「合并抵消金额」，表头含 `合并抵消金额` 自动识别且不误匹配 `合并抵消后金额`；未映射不回写。执行时先按同主体内部抵消、再按现有净额法跨主体抵消，并按源行号顺序逐行分摊，样例 B1/B2 回写 E2=1000、E3=200、E4=800，B2 剩余 700，条件否行 0，结果表净额仍为 800；层级与非层级模式均支持来源簿 `Value2` 回写与自动保存、写前备份/快照、失败回滚和「取消操作」还原，只读/受保护或写入区域与来源列重叠时阻断，确认框与日志提示回写及备份。

定向复测：`EliminationProbe` 281 项（新增 23 项层级前缀/表名/阻断、角色识别与合并抵消金额行级分摊断言）、`RuntimeQualityProbe` 66 项、`DisciplineProbe` 48 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；更新后的 `AD-Temporary Space/测试工作簿/往来抵消_层级结构测试.xlsx`（统一 `！` 前缀、合并抵消金额 E 列留空待回写）经生产 DLL 9 项端到端断言通过，清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下层级输出四张 `！` 表名、E 列回写与自动保存、只读/受保护阻断及取消操作还原待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/8c0d7bb31bbf4b0daa6ed1852e5d29a6/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/c7a7bc3280764ec384d3efa3dc483e0b/validation/G-12.log)

**第 10 轮 · 12 月 18 日 · Excel-Iterate 1.1.0 取消功能区悬停说明浮窗**

基于 `main` 的 `92bf28d` 与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.0，同步 C1/C3 配置器、B1 版本表；WordUpdater 同步递增至 1.0.4）。因 BAT 末尾含交互提示，改为在 `C-01-ExcelIterate` 目录直接运行 BAT 内的同一链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html ...`，北京时间 11:30:17 至 11:34:06，两步退出码均为 0。G-11 重建（90.3 秒）与 G-12 后台验证（138.6 秒，含未执行项）均通过，运行标识为 `6dc4583d4ef94e438315734404f5f43c`、`605a94353c1542aca64ff2504c038cc4`。`AA-Program/Excel_Iterate_Setup.exe` 为 7563264 字节，SHA-256 为 `C687A2CC4749291DE013F794F509E47C0E39B497C0DAB89545C5784D41D7C91A`。

变更：C1 配置器删除全部 `screentip`/`supertip`，仅「问题反馈」保留加粗标题「开发者邮箱：2783935558@qq.com；若有建议，欢迎来信」；生成的 `Ribbon.g.cs` 中仅 `btnFeedback` 含悬停属性。`SheetToolsChecks` 同步更新反馈文案断言，并新增“除 btnFeedback 外无悬停属性”断言。未自动安装、未连接用户 WPS；WPS 对无悬停属性按钮是否回退显示按钮名称气泡，待现场验收。[后台验证日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/605a94353c1542aca64ff2504c038cc4/validation/G-12.log) · [重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json)

# 三. WordUpdater 项目档案

## 1. 定位与输出

WPS文字VSTO加载项：逐格链接Excel、更新/查看链接及选择正文顶层表格。曾用名WpsLinkUpdater，仅迁移自身旧身份。命名空间/程序集 `WordUpdater`，唯一安装器[AA-Program/WordUpdater\_Setup.exe](../C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；AD-Temporary Space/build 是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.4，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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

在仓库根的 `C-02-WordUpdater` 工作。当前分支为 `main`，以 `e6c07ea` 为基准叠加本地更新，版本为 1.0.4（全栈三段版本号），核心产物 `AA-Program/WordUpdater_Setup.exe`。功能区按钮已取消全部悬停说明，仅「问题反馈」悬停显示加粗标题「开发者邮箱：2783935558@qq.com；若有建议，欢迎来信」。扩展组新增「检查更新」按钮，默认启动自动检查，发现新版触发右下角通知、红点角标并支持「跳过此版本」。PDF 工具采用雾蓝极简玻璃页签、滑动开关与输出目录「浏览…」，`PdfWorker.exe` 改以 `/target:winexe` 编译并直切隔离域消除黑框弹窗，「打开输出目录」改走系统外壳 RPC/COM 修复 WPS 内拒绝访问。必读文件为 [产品配置](../C-02-WordUpdater/AA-Program/C2-Wordupdater_Configure.py) 和下方最近十轮交付证据。

#### b. 【目标与验收】

核对安装器显示 `WordUpdater Version: 1.0.4`，悬停全部按钮无浮窗、仅「问题反馈」显示邮箱标题，实测 WPS 内 PDF 转换不弹出黑框终端且「打开输出目录」正常打开资源管理器无拒绝访问；同步核对扩展组「检查更新」与自动检查通知、红点角标及 18 个登记窗口四档缩放。正式安装与真实 WPS 点击待现场验收。

#### c. 【执行规范】

使用 .NET Framework 4.8、C# 5 和 Python 3.10 以上。按 R-16 规则以后每次修改交付默认递增 `+0.0.1`（逢 9 进 1），正式产物经 Word BAT 完整模式更新并核对 G-14／G-15。后台验证与离线探针不连接用户 WPS、不自动安装。检查更新与 PDF 工具共享源码仅在 `C-00-Shared` 维护，产品内保留薄入口。

#### d. 【起手动作】

核对配置三段版本 1.0.4 与本轮交付回执，运行 `UpdateCheckProbe` 与 `PdfToolsProbe`（含 `PdfWorker.exe` GUI 子系统与外壳 PIDL 解析断言），用 `Get-FileHash` 比对 `WordUpdater_Setup.exe` 摘要后，在完全退出 WPS 后手动安装验收。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 19 日 · WordUpdater 1.0.4 联合重建与验证**

以 `main` 的 `f14b5c7` 和两处本地构建修复运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 22:06:49 至 22:13:33，退出码 0。联合重建标识 `a20fef0c9bff4483bba6cb1833a80240`，正式产物收尾标识 `fd5fe1a075ea4c2381d9887ec315d28d`。

G-14 重建、G-15 后台回归、G-16 五载荷和内嵌资产均通过。《WordUpdater_Setup.exe》为 5347840 字节，SHA-256 为 `42B7DDD8A06717A2428FB6BF9E7789574BFBD4AF9703988FC54C8C59BECF3A5A`。实际安装、前台窗口和真实 WPS 工作簿或文档操作另行验收。

[重建摘要](<../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json>) · [G-16 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a20fef0c9bff4483bba6cb1833a80240/rebuild/G-16.log>) · [G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/fd5fe1a075ea4c2381d9887ec315d28d/closing/G-23.log>)

**第 2 轮 · 12 月 18 日 · WordUpdater 1.0.4 取消功能区悬停说明浮窗**

按 R-16 递增 WordUpdater 至 1.0.4，同步 C2/C3 配置器与 B1 版本表。在 `C-02-WordUpdater` 目录运行 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html ...`，北京时间 11:34:23 至 11:35:46，两步退出码均为 0。G-14 重建（49.3 秒）与 G-15 后台验证（32.7 秒，含未执行项）均通过，运行标识为 `d9e719e8fd91482db2ed302c1518ba7f`、`4ca6dddd94754b78bd03ed0fd0315f05`。`AA-Program/WordUpdater_Setup.exe` 为 5217280 字节，SHA-256 为 `73F921DDCEA4A859214FF7D49D2C154085FDD546EFFE0F967F06AEA4A2B0E22A`。变更同 Excel-Iterate 1.1.0：C2 配置器删除全部悬停说明，仅「问题反馈」保留邮箱标题。未安装、未连接用户 WPS，现场验收待办。[重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json)

**第 3 轮 · 12 月 17 日 · WordUpdater 1.0.3 PDF 添加水印设置与预览及输出设置卡片**

因公共实现 `C-00-Shared` 变化按 R-16／R-17 同步重建（WordUpdater 1.0.2 递增至 1.0.3）。以完整模式运行 Word 重建与验证链，北京时间 17:00:27 至 17:01:56，退出码 0。G-14 重建（50.3 秒）与 G-15 后台验证（38.3 秒）均通过，验证运行标识 `bc9ab42e108b4c67ab3181eb9da79cf7`。`AA-Program/WordUpdater_Setup.exe` 为 5215744 字节，SHA-256 为 `8dae6a06a85ed8094219cd42afdb5aeddd8bd625eec6ea4f1a2081eb921a55ba`。变更同 Excel-Iterate 1.0.6 的 PDF 工具改动。未安装、未连接用户 WPS，现场验收待办。[构建日志](<../C-02-WordUpdater/AD-Temporary Space/build/20261217-pdf-watermark/word-build.log>)

**第 4 轮 · 12 月 16 日 · WordUpdater 1.0.2 消除 PDF 转换黑框终端与修复打开输出目录拒绝访问**

基于 `main` 的 `e6c07ea` 与本地修改（按 R-16 递增三段版本至 1.0.2）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 17:14:01 至 17:16:20，退出码 0。G-14 重建（94.1 秒）与 G-15 后台验证（44.5 秒）均通过，运行标识分别为 `cb747d1fad6a494abe41fd72474f292d` 和 `db6fbc2bec3d404da3682cbd08d9e2dd`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 根治两项实机问题：`PdfWorker.exe` 改以无窗口 `/target:winexe`（GUI 子系统）编译并在 WPS 拦截子进程时跳过 `UseShellExecute` 直接静默回落隔离 `AppDomain`，彻底消除转换弹出黑框终端；「打开输出目录」改为优先调用 `SHParseDisplayName` + `SHOpenFolderAndSelectItems`（`shell32.dll`）与进程外 `Shell.Application` COM 直接通知资源管理器，避免 WPS 内点击报拒绝访问。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式（含 GUI 子系统 PE 校验与 PIDL 路径解析）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放 1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5201408 字节，SHA-256 为 `314ff4691d7d6df76aa575d8088557fe4a15a5fdd1a37373fd3666172a87dc0b`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下无黑框转换与打开输出目录待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/word-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/validate-run-summary.json) · [后台验证日志](../C-02-WordUpdater/AD-Temporary Space/build/runs/db6fbc2bec3d404da3682cbd08d9e2dd/validation/G-15.log) · [定向探针汇总](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v102/targeted-probes.log)

**第 5 轮 · 12 月 16 日 · WordUpdater 1.0.1 PDF 交互精简、更新提醒自动化与三段版本规则**

基于 `main` 的 `e6c07ea` 与本地修改（升级至三段版本 1.0.1，同步修订 R-05/R-16 为全局三段格式与逢 9 进 1 递增规则）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 16:35:07 至 16:36:33，退出码 0。G-14 重建（52.6 秒）与 G-15 后台验证（33.7 秒）均通过，运行标识分别为 `71c8df20c7564a1cb61aa1167ee5c612` 和 `a4b00bfb8f9a47ccafd395205c328235`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 升级：PDF 工具去除顶部与统计冗余小字及页签下方灰白条纹，将「包含子文件夹」改为居中对齐的胶囊滑动开关，并在「本次输出目录」右侧新增资源管理器「浏览…」按钮（留空默认处理时选目录）。检查更新默认勾选启动时自动检查，发现新版本通过独立 STA 托管的 Windows 右下角气泡、功能区红点角标与「跳过此版本」提醒，界面与安装器统一显示三段版本 1.0.1。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1512 项 0 失败 0 跳过，截图视觉核查通过。`AA-Program/WordUpdater_Setup.exe` 为 5199872 字节，SHA-256 为 `12b2478f3066504ae242ed4e9b686f4bbc4259c6472c27850778e5a6e5ff6991`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 通知、红点角标、PDF 浏览目录与安装器待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/word-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/validate-run-summary.json) · [后台验证日志](../C-02-WordUpdater/AD-Temporary Space/build/runs/a4b00bfb8f9a47ccafd395205c328235/validation/G-15.log) · [定向探针汇总](../C-02-WordUpdater/AD-Temporary Space/build/20261216-v101/targeted-probes.log)

**第 6 轮 · 12 月 16 日 · WordUpdater 1.0.0 新增检查更新按钮与 PDF 工具升级**

基于 `main` 的 `e6c07ea` 与本地修改（同步补齐前期四目录迁移遗留探针路径，保持版本 1.0.0）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 12:05:59 至 12:07:22，退出码 0。G-14 重建（50.6 秒）与 G-15 后台验证（32.0 秒）均通过，运行标识分别为 `3cb5ae5389a24221b72ebcb3083bd944` 和 `06d43ec1c29440ee81178c006e9367e0`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

在 WordUpdater 主选项卡「扩展」分组「Agent扩展」右侧新增「检查更新」命令按钮，图标（蓝色圆环上箭头）与弹窗样式与 Excel-Iterate 保持一致，核心实现与探针由 `C-00-Shared` 共用并对接官网清单 `products.word`（1.0.0 发布日 12 月 13 日）。PDF 工具同步升级雾蓝极简液态玻璃页签与按钮、删除工具栏四钮并保留右键菜单兜底，以及三层执行与 WPS 单实例 COM 兼容。定向复测全部通过：`UpdateCheckProbe` 144 项、`PdfToolsProbe` 完整模式（五窗口预览、进程外及隔离 AppDomain 回落）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5185536 字节，SHA-256 为 `39753049a5dcf095c50fd45fd0c5f0d31efbdfd476ff9f0b48a80ef014794e3e`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 功能区点击、检查更新弹窗及 PDF 转换待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/word-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/validate-run-summary.json) · [后台验证日志](../C-02-WordUpdater/AD-Temporary Space/build/runs/06d43ec1c29440ee81178c006e9367e0/validation/G-15.log) · [定向探针汇总](../C-02-WordUpdater/AD-Temporary Space/build/20261216-opt/targeted-probes.log)

**第 7 轮 · 12 月 13 日 · WordUpdater 1.0.0 共享窗口恢复与拖动预览**

基于 `main` 的 `e6c07ea` 与本地修改。首次重建清理同名对照文件后重试。文档缓存替换曾报错，独立复测两次均通过。跨产品缓存检查期间遇到 Excel 源码变化，固定源码后重跑。完整运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 20:18:29 至 20:20:32，退出码 0。G-14 重建、G-15 后台验证通过，运行标识分别为 `656da54bf3ca47bdbf9fe58770d9d92c` 和 `5514833594864d4fb71bdb2d6760ea54`。后台实际执行 25 项，无缓存复用，清单双签名与五份载荷核对通过。

共享控件支持恢复最小化窗口和拖动参考线。GripProbe 在独立桌面核对窗口归属、恢复、松手提交、Esc、失去捕获和两种方向的分隔条。17 个登记窗口覆盖默认与最小尺寸，安装器检查安装与维护两种界面。四档模拟缩放为 100%、125%、150%、200%。安装包 SHA-256 为 `94f186275a3bff318f70dc98e08113b9f029412c982681ccfcd16e4092ace05d`。未安装、未连接 WPS、未推送或更新 Release。实际宿主前台行为与业务耗时待现场验证。

**第 8 轮 · 12 月 13 日 · WordUpdater 1.0.0 安装器布局与平面图标**

基于 `main` 的 `e6c07ea` 和本地修改。首次 G-15 的配置测试仍要求三行小图标，已改为核对三个大图标的顺序、尺寸和命令 ID。重新以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 11:36:44 至 11:38:43，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `4959b54ed68c466b80fb2235f43eec5f` 和 `ceb0ed3e0e134dcc906e9ee3c66368d2`。后台实际执行 25 项，核对了清单双签名和五份载荷。

WordUpdater 安装器使用蓝白配色，更新链接、链接Excel、查看链接改用 32 逻辑像素的大图标并排显示。署名与「功能说明」并排，操作栏左侧显示 WordUpdater Version: 1.0.0。覆盖本产品 38 个图标入口，两产品共 82 个独立命令，七档尺寸共 574 张。安装与维护窗口在默认和最小尺寸下检查了四档模拟缩放及本机 120 DPI，验证署名、版本、查看说明、Esc 和忙时关闭保护。未安装或连接 WPS，功能区实际渲染、点击和正式安装仍待现场验收。

`AA-Program/WordUpdater_Setup.exe` 为 5124096 字节，SHA-256 为 `a7062dfcd63bf91743ab0632f2dda280977ef952f95e6f31164c2ab1a631c1d1`。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-setup/word2-validate-summary.json) · [安装界面](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/WordUpdater-check.txt) · [本机缩放](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/WordUpdater-native.txt) · [离线预览](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-setup/preview.html) · [图标检查](../C-01-ExcelIterate/AD-Temporary Space/build/20261213-setup/ArtProof.log)

**第 9 轮 · 12 月 13 日 · WordUpdater 1.0.0 彩色图标与窗口精简**

基于 `main` 的 `e6c07ea` 和本地修改，以完整模式执行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，北京时间 10:52:54 至 10:54:47，退出码 0。G-14 重建和 G-15 后台验证通过，运行标识分别为 `8bab7646e83e4db791c3099f595ddab5` 和 `fb823ee1e90e4ffc9ca4ee24b7b03b2f`。后台实际执行 25 项，已核对签名与五份载荷。

覆盖 38 个功能区入口。17 个登记窗口共检查 136 种布局，涉及 12 组行内输入和按钮。查看链接、Agent-Evo、PDF 工具和安装器统一应用蓝白底色、分组图标和状态提示。验证内置图案与自定义图片优先级、文档缓存修复和原生关闭。

`AA-Program/WordUpdater_Setup.exe` 为 5122048 字节，SHA-256 为 `6dc0f5e59e032615d226a432b9798cb546fab2cc6912a5e8f72be64de4f3f4a5`。使用四档离线模拟缩放复测默认及最小窗口和安装器。未安装或连接真实 WPS，前台命令、文档操作及实际系统缩放待现场验收。[BAT 日志](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word2-bat.log) · [重建摘要](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater\AD-Temporary Space\build\20261213-icons/word-validate-summary.json) · [布局](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/catalog.csv) · [打开耗时](../C-03-Website·Xycabin\AD-Temporary Space\build\20261213-icons/window-timings.csv)

**第 10 轮 · 12 月 13 日 · WordUpdater 1.0.0 查看链接与共享界面**

以 `main` 的 `e6c07ea` 和本地修改运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat`，完整模式，北京时间 02:12:29 至 02:14:42，退出码 0。G-14 重建和 G-15 后台验证均通过，运行标识分别为 `94b941c4a4334e8f9e03b8f34de79f6e` 和 `ed7cc05f4e6248a89d1b5d7906c08e7d`。后台实际执行 25 项，已核对清单签名和五份载荷。

17 个登记窗口完成默认及最小尺寸、100% 至 200% 四档模拟缩放检查，136 个布局中识别的 12 组行内控件均对齐。查看链接窗口首屏显示后再扫描，支持扫描、更新与中断链接的进度反馈，表单离线检查通过 58 项。同步核对 Agent-Evo、PDF 工具及安装器控件。

`AA-Program/WordUpdater_Setup.exe` 为 5101056 字节，SHA-256 为 `8207839a88ed1ce0a142069dbf8c92573ee719894c8da2bf4b7f89ac479ca9fa`。本轮未安装或连接真实 WPS，前台功能区、文档读写及实际系统缩放待现场验收。[BAT 日志](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word3-bat.log) · [重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word-rebuild-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/20261213-ui/word-validate-summary.json) · [离线布局检查](../C-03-Website·Xycabin/AD-Temporary Space/build/20261213-ui/catalog.csv)

# 四. XyCabin 项目档案

## 1. 定位、关系与源码地图

网站介绍两个加载项，提供指南/版本/下载、开发流程、反馈与音乐；邮件/网盘需要网络。HTML内嵌CSS、JS、SVG、MP3和下载指引PNG，无CDN、外部字体、fetch邻近文件依赖。AA-Program/XyCabin.html独立网页含两EXE；两DLL资源是同一无EXE快照。Website不是第三个WPS加载项，不产第三份EXE。

| 当前源码                                         | 职责                            |
| -------------------------------------------- | ----------------------------- |
| AA-Program/C3-XycabinSite_Configure.py       | 唯一品牌、文案、指南、版本、颜色、声音和下载配置      |
| AC-Original Code/src/site_core.py、site_template.html | 校验/转义/序列化、单页布局及通用交互           |
| AC-Original Code/src/site_gate.js、site_auth.js | 登录成功后淡出表单，登录页只加载公开配置 |
| AC-Original Code/src/site_app.js、site_motion.js、site_style.css | 顶部标签切换时同步导航和正文，收起工作台，保留同一标签内手动展开的目录 |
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

在仓库根的 `C-03-Website·Xycabin` 工作。当前分支为 `main`，本轮以 `f14b5c7` 和工作区已有修改为基准。[站点配置](../C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py) 对应 Excel-Iterate 1.1.4、WordUpdater 1.0.4。最近一次联合生成的 `AA-Program/XyCabin.html` 仍内含 1.1.2 和 1.0.4 安装包。最新 `20261222-ui-upload-r2` 在上一轮文案、上传规则和整页拖拽区域基础上，增大今日建议与推算文字、加入可交互依据和节奏节点、丰富右侧色彩/小事/小记卡片，并修复操作按钮底部边框裁切；保留原[下载内容](../C-03-Website·Xycabin/AC-Original Code/src/site_downloads.js)和全部既有交互。先行 `20261221-fortune` 与天气壁纸 `20261221-weather` 独立交付。联合交付回执见下方最近十轮交付证据。

#### b. 【目标与验收】

验收离线打开、版本和本地下载。在独立目录用浏览器以 `file://` 打开本轮 HTML，核对两个产品的版本、指南与下载入口。各下载一个安装包，逐个比对文件名、字节数和 SHA-256，目标为两份下载内容均与本地独立包一致。可直接复核本地产物、运行前端门禁并在测试目录下载。遇到浏览器阻止下载时保存提示、版本和页面入口，待两包均能保存且摘要匹配后登记通过。GitHub Release 的处理另按发布任务安排。

#### c. 【执行规范】

Windows 上使用 Python 3.10 以上和 Node.js。收到用户明确的联合打包要求后，用 `AA-Program/一键重建并打包.bat` 选项 2，冻结正文和签名配置，按退出码、18 个构建关口和 G-23 核对结果。回填三处交付证据后运行 `python "AC-Original Code/src/tools/layout_probe.py" --strict-evidence`，复核剔除审计节后的正文摘要。记录浏览器版本、本地 HTML 摘要、各下载文件大小与 SHA-256。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

先核对 `git status --short --branch`、站点配置和交付记录。网站增量包和命令位于 `AD-Temporary Space/build/server-update`，先预检、备份再应用。最新 `20261222-ui-upload-r2` 兼容旧文案、已应用文案、独立与合并运势样式四种基线，按同批指令验证今日文字放大、依据与节奏交互、右侧卡片、按钮边框、服务重启和安装包摘要；功能回归继续核对今日小站各标签、账号续玩、回溯改选和个性化开关。离线联合交付另用 `Get-FileHash` 核对 HTML 与两包，发生摘要偏差时保留原产物和回执。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 22 日 · XyCabin 今日运势界面细化与交互增强**

服务器更新批次 `20261222-ui-upload-r2`。在上一轮基础上增大今日建议、推算依据和说明文字，加入换行保护；将推算依据与“起、承、合”节点改为可点击按钮并显示对应说明；右侧增加色彩说明、任务完成开关和今日小记卡片，今日色彩文字与色块同步着色；修复“补充或修改资料”“删除记录”初次显示时底部边框被裁切的问题。兼容旧文案、已应用文案、独立样式和合并样式，不改数据库、站点配置、版本号与安装包。

本地四种基线均通过重渲染、check、apply、verify、重复应用、回滚、基线冲突、后续文件变更保护和模拟重启失败恢复演练；`WebsiteAccounts` 与 `LearningLibraryTests` 共 110 项通过，`site_probe --html` 通过，浏览器预览确认字体放大后无溢出或覆盖、按钮边框完整、右侧卡片与颜色同步生效。增量包 13,358 字节，SHA-256 为 `ae541c7c036aff83a90c0881d50fbdf1e87ae1e72e5e9851d31facef0d264f3e`。完整资源回归仍受当前工作区缺少图包影响，实际服务器上线与浏览器验收待确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261222-ui-upload-r2.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261222-ui-upload-r2.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/ui-upload-r2-release/verification.log>)

**第 2 轮 · 12 月 22 日 · XyCabin 今日运势界面与上传体验调整**

服务器更新批次 `20261221-ui-upload`。累计包含上一轮“模拟人生／我命由我不由天”文案更新；今日标签建议区新增推算依据标签和节奏装饰；上传仅对 EXE、ZIP、MD 显示并要求版本号、索引号和资源简介，其他格式隐藏且后端忽略；启学指南工作区与拖拽提示铺满页面可用高度。兼容旧文案、已应用文案、独立运势样式和合并样式，不改数据库、站点配置、版本号与安装包。

本地以旧文案、已应用文案、独立样式和合并样式四种基线重渲染并与当前源码比对通过，隔离副本均通过 check、apply、verify、重复应用、回滚、基线冲突、后续文件变更保护与模拟重启失败恢复演练。`WebsiteAccounts` 与 `LearningLibraryTests` 共 110 项通过；`site_probe --html` 通过，Node.js 缺失时按既定条件跳过音频与下载探针。增量包 10,825 字节，SHA-256 为 `6ab18343b25806025001d9bc175c116102272e0afae4ad4a0c17ba7a889cb497`。浏览器预览确认今日区域新增内容可见，拖拽提示覆盖可用工作区。完整 `xyserver` 回归中的资源测试因当前工作区缺少 `daily-v1`、`weather-v2`、`weather-v3` 与 `atlas-v1` 图包而失败，与本次修改无关。实际服务器上线与浏览器验收待确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-ui-upload.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-ui-upload.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/ui-upload-release/verification.log>)

**第 3 轮 · 12 月 21 日 · XyCabin 首页运势模块文案改为模拟人生**

服务器更新批次 `20261221-fortune-copy`。将首页“今日小站”卡片标题“今日运势”改为“模拟人生”、副标题“今日、本周、本月与人生”改为“我命由我不由天”，同步 `site_daily.js` 的卡片目录、默认横幅与生日说明、`site_template.html` 注册生日提示及 `A-UserGuide.md` 使用说明；未改动展示逻辑、交互、后端、数据库与安装包。

本地以更新前源码重渲染并与新源码逐字节比对通过，隔离副本覆盖 `AC-Original Code/src` 合并脚本与 `src` 独立日簿两种线上布局，均通过 check、apply、verify、重复应用、回滚、基线冲突、后续文件变更保护与模拟重启失败恢复演练；`site_probe --html` 通过（缺 Node.js 跳过 audio/download 探针）。增量包 4,967 字节，SHA-256 为 `1575a935f681320e199d6cb04612c6befa7bad3f28cc6e44187eda3344d7a986`，站点数据与两份安装包摘要保持不变。实际服务器上线与浏览器文案验收待确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-fortune-copy.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-fortune-copy.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/fortune-copy-release/verification.log>)

**第 4 轮 · 12 月 21 日 · XyCabin 今日小站运势与平行人生档案馆**

服务器增量包 `20261221-fortune` 共 38,026 字节，SHA-256 为 `c943841d4196eb0c4c379075d603668dba47fee7b6252d45bb4e50192c549bd4`。新增周运、月运、主题翻签、可选个性化和三种长度的人生旅程。0021 迁移增加账号档案和重试记录。回滚保留存档及关联模型。正式离线 HTML 和安装包未重建。

本地 Chrome 验证 320～1920 px、三种长度、换设备续玩、改选对比和重试。新增 8 项 Django 测试通过，360 条模拟路线覆盖 84 个场景和 12 种结局。全量 128 项中 125 项通过，另 3 项因缺少旧图包在修改前后均未通过。动效版和天气版隔离副本通过 SQLite 迁移、恢复与回滚演练，内嵌安装包摘要一致。systemd 使用模拟调用，生产服务与 PostgreSQL 尚未实测。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-fortune.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-fortune.txt>) · [本地验证记录](<../C-03-Website·Xycabin/AD-Temporary Space/build/fortune-release/verification.log>)

修订包 `20261221-fortune-r2` 处理服务器上原包预检遇到的 `site_core.py` 基线差异。识别仓库中两种已知的渲染器源码，保留对实际网页和后端文件的检查，并同时列出不匹配项。38,936 字节，SHA-256 为 `189abd553c0f6870f64fae045696802c1ec72b20fb57910c906e164eb9830c0a`。动效版、天气版以及已部署今日小站网页但仍使用旧渲染器源码的本地副本均通过升级、重复应用和回滚演练。生产预检结果待确认。

[修订包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-fortune-r2.tar.gz>) · [修订版终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-fortune-r2.txt>) · [修订版验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/fortune-compat-release/pack.log>)

服务器 r2 预检只剩 `site_core.py` 的自定义入口差异。线上专用包 `20261221-fortune-r3` 保留该文件，将脚本和样式并入服务器已有的今日小站资源，同时更新线上 HTML。重启后按服务实际的 Python 环境检查 Django 正在读取的网页是否包含运势功能，并核验 0021 迁移。38,845 字节，SHA-256 为 `2fe26dff16fd824826e6d0778eaa5c949dbc2a9c2ab0b2798b13e531fc2ed3df`。生产预检和页面验收待确认。

[线上专用包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-fortune-r3.tar.gz>) · [线上更新与回滚指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-fortune-r3.txt>) · [线上包本地演练日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/fortune-online-release/rehearsal.log>)

**第 5 轮 · 12 月 21 日 · XyCabin 首页自动天气与 28 组动漫动态壁纸更新**

服务器更新批次 `20261221-weather`。修改 `site_daily.js`、`site_daily.css`、`xyserver/daily.py`、`xyserver/urls.py`、`xyserver/views.py` 与 `xyserver/test_daily.py`，并生成 `weather-v3.zip`（5,128,021 字节，SHA-256 `bfb237c920394512ee9c41b1a2d705342490e75ccb38015ba706e3ca9b387982`）。新增 Cabin 首页左上角自动定位/IP 天气胶囊（与今日小站联动并在其他标签自动隐藏）；后端增加日出日落四时段判定（清晨/白天/傍晚/夜晚）、设备坐标逆地理编码与多源 IP 定位回退及 `/media/weather-v3/` 私有鉴权路由；前端改用轻量 1080p/900p 动漫壁纸（均约 121 KB/62 KB）、后台预加载预解码后平滑淡入、GPU 纯梯度替代 `feTurbulence` 并延迟挂载粒子画布，彻底消除首次点进当地天气时的逐行扫描与开窗卡顿，组合 4 时段 × 7 天气共 28 组动漫动态壁纸。

本地完成 28 组壁纸联系表视觉复检、`check_syntax.py`、`site_probe.py --html`、`rehearse.py` 及 99 项 Django 回归（9 项 `DaybookTests` 含全部 56 张 WebP 核验 + 90 项 `WebsiteAccounts`），全部通过。服务器增量包 `auditcabin-site-update-20261221-weather.tar.gz` 为 5,151,368 字节，SHA-256 为 `5e1a76559f6a79df581ae7647beeb0c9979f50c9f3dd0c5a1841f286eced644b`，两套目录布局均通过预检、应用、校验、重复执行、回滚（含新增壁纸包清理）、基线冲突及重启失败恢复演练，原内嵌安装包摘要不变。公网真实定位与生产域名视觉效果待上线现场核验。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-weather.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-weather.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/weather-release/verification.log>)

**第 6 轮 · 12 月 21 日 · XyCabin 管理员新增用户用户名校验修复**

服务器更新批次 `20261221-username`。修复 `xyserver/views.py` 管理员新增/修改用户仍用旧正则 `[A-Za-z0-9_\u3400-\u9fff]{3,64}`、两字中文用户名「杨浩」被判「用户名格式无效」的问题；抽取 `clean_username` 与注册接口共用 1–15 字符、支持中文/符号/表情且不含控制字符的规则，编辑时用户名未变仍不重校验旧账号。注册链路（`site_auth.js` 与 `register`）原本已接受「杨浩」，无需改动前端或 HTML，保留线上版本与两份安装包。

本地以隔离运行目录运行 `rehearse.py`、`WebsiteAccounts` 90 项 Django 测试（含新增 `test_admin_accepts_same_usernames_as_registration`），全部通过。增量包 4,513 字节，SHA-256 为 `e70dbba82d781fb7fb8e316b15e3cd1e0c5b26445bd7efa797c6405826d2b656`；两套站点目录布局（`src` 与 `AC-Original Code/src`）均通过 check、apply、verify、重复执行、回滚、基线冲突与模拟重启失败恢复演练。实际服务器上线与现场点击待验收。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-username.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令-20261221-username.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/username-release/verification.log>)

**第 7 轮 · 12 月 21 日 · XyCabin 登录与标签切换网站增量更新**

服务器更新批次 `20261221-motion`。本地 00:20:53 至 00:21:36 运行 `rehearse.py`、`site_probe.py` 和 6 项 Django 测试，退出码 0。压缩包 9,618 字节，SHA-256 为 `7c0dea15b493f0056fd85f87f6ccdef067b17ac39f782484509d638d1f98da57`。仅更新网站前端，原有两款安装包和正式联合交付 HTML 保持原样。

Chrome 159.0.8154.110 在本机测试站和离线预览中检查登录、切换、连续点击、工作台收起、前进后退、窄屏和减少动态效果。两套隔离副本通过更新、重复执行、回滚、基线冲突与模拟重启失败恢复演练，旧网页中两个安装包的摘要保持一致。实际服务器的服务名与上线效果待现场确认。

[服务器增量包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/auditcabin-site-update-20261221-motion.tar.gz>) · [终端指令](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/服务器更新与回滚指令.txt>) · [本地验证日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/motion-release/verification.log>)

**第 8 轮 · 12 月 19 日 · XyCabin 联合打包与正式产物核对**

以 `main` 的 `f14b5c7` 和两处本地构建修复运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 22:06:49 至 22:13:33，退出码 0。联合重建标识 `a20fef0c9bff4483bba6cb1833a80240`，正式产物收尾标识 `fd5fe1a075ea4c2381d9887ec315d28d`。

18 个构建关口和 G-23 均通过。两款 EXE 的清单双签名、五载荷和内嵌网站均已核对，网页中的两份安装包与独立 EXE 字节一致。《XyCabin.html》为 19552282 字节，SHA-256 为 `E2C822EB6C33E598A7E867EA752E48CAF0346F5AFCD17AE0B55C0ACC09E77F5A`。

修复缓存临时文件名超过 Windows 路径限制和载荷探针读取旧构建目录的问题。Word 诊断工具一度遇到输出占用，复测和本轮完整验证均通过。浏览器实际下载、播放和真实 WPS 操作另行验收。

[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [G-23 摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/validate-run-summary.json>) · [交付记录](<../C-03-Website·Xycabin/AD-Temporary Space/build/current-delivery.json>) · [G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/fd5fe1a075ea4c2381d9887ec315d28d/closing/G-23.log>)

**第 9 轮 · 12 月 12 日 · XyCabin 两款安装包与下载清单核对**

以 `main` 的 `775d0e8` 及本地修改运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 14:05:19 至 14:13:41，退出码 0。联合重建标识 `c576c7e8a87949fa8b42bf7e6300e1f8`，18 项构建关口和独立 G-23 均通过，G-23 标识 `7685904244334af7bacb0a2a1aa4a84a`。

核对页面、两个产品的版本说明和下载路由。Excel-Iterate 为 1.0.0，WordUpdater 为 0.9.9。解码页面中的两份安装包后，逐字节比对同轮独立安装包，结果一致。本轮只生成本地文件，未上传到网站或 GitHub。未安装或连接真实 WPS，前台宿主操作待验收。`XyCabin.html` 为 18540675 字节，SHA-256 为 `1eda41235efcb5e232e0f7173e23eb1ebcf355d5ececa49e3e52fa402df74e03`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/current-delivery.json) · [文件核对](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-excel-1000/verified.json)

**第 10 轮 · 12 月 12 日 · PR #30 联合打包与离线下载核对**

从 `main` 提交 `775d0e8` 运行 XyCabin `AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 11:43:08 至 11:51:35，退出码 0。联合重建标识 `9d89d519ee20448d80606bbdc275aa39`，G-23 标识 `1a8762e108eb4eeb959430465aa59620`。18 个构建关口与独立 G-23 均通过。离线网页内嵌的两份安装包与本地 EXE 逐字节一致。`XyCabin.html` 为 18518997 字节，SHA-256 为 `b1ae0e1115ccd2ed045f4be82bf8ab88d8ad8172b38ec44177f9002718036c12`。[联合 BAT 日志](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/validate-run-summary.json) · [交付记录](../C-03-Website·Xycabin/AD-Temporary Space/build/20261212-pr30-release/current-delivery.json)
