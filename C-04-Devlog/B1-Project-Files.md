**三项目档案与版本**

最后更新：2027-01-01 ｜ Excel-Iterate **1.2.2** ｜ WordUpdater **1.0.8** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。本轮 Excel-Iterate 版本为 1.2.2，WordUpdater 版本为 1.0.8。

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

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.2.2，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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
| 1.2.0 | 1. 重构收入成本抵消为双向配对以小抵大，同步产出收入抵消差异表与结果底稿，支持多层级合并输出与原表合并抵消金额回写；2. 统一重构美化审计工具箱全系窗口工作台界面；3. 共享配置器支持拆分按钮，同步更新使用指南与离线网站。 |
| 1.2.1 | 1. Agent-Evo「自定配置 → 交互弹窗」最右侧新增「成功弹窗」开关列，支持为「快捷高筛」「生成目录」等一键直达操作独立配置成功时是否弹出提示弹窗（默认关闭，保持状态栏反馈，失败始终弹窗）；2. 开关草稿与窗口尺寸统一保存至 DialogSizes.xml，保存后立即生效并支持随「恢复默认」重置。 |
| 1.2.2 | 1. 使用官网账号登录，两款加载项在同一 Windows 用户下共享登录状态。 2. 优化载入效率与使用体验 3. 后续大更新的前置测试版本，后续更新将支持直接覆盖安装，无需前往官网下载再安装 |


## 3. 当前命令按钮概览

本表以配置器 BUTTONS 与 EXTRA_TABS 为准，保留顶层功能概览。逐项源码路径、回调与共用依赖统一见 [B4-Code Index](<B4-Code Index.md>)；Agent-Evo 默认隐藏，账号按钮的位置和名称固定。

| 命令按钮 | 选项卡与分组 | 子选项 | 功能摘要 |
| --- | --- | --- | --- |
| 追踪引用 | Excel-Iterate·数据 | — | 解析当前单元格公式，逐项展开被引用单元格的详情；错误行红字，选中后可「显示错误来源」回溯定位源头格并跳转 |
| 追踪从属 | Excel-Iterate·数据 | — | 遍历所有已打开工作簿，找出哪些单元格的公式引用了当前单元格 |
| 筛选增强 | Excel-Iterate·数据 | 按列筛选、快捷高筛 | 按指定列范围与表头行默认包含或切换精确匹配搜索，搜索状态下应用仅保留当前命中勾选列 |
| 审计工具箱 | Excel-Iterate·数据 | 批量复制数据、批量生成过程表、表头匹配合并、合并抵消（往来抵消、收入成本抵消） | 按表头列名批量匹配多个工作簿并追加列数据；往来抵消与收入成本抵消均按双向配对以小抵大同步产出差异表与结果底稿，支持多层级合并输出与原表合并抵消金额回写；全系窗口采用统一冰蓝工作台界面，写入前备份、可一键还原 |
| 一键转换 | Excel-Iterate·操作 | 文本提取与过滤、批量插入与删截、工作表批量操作 | 转换选区内容，预览并替换同名表的文字或底层数值，批量设置格式。 |
| 一键公式 | Excel-Iterate·操作 | 进行公式封装（IFERROR、ROUND、ABS、自定义函数）、移除公式封装、数值计算、相对-绝对转换、公式-数值转换 | 在预填参数或确认窗口应用，可撤销最新对应批次。 |
| 文件操作 | Excel-Iterate·操作 | 批量处理（文件批量整理、文件批量命名、文件提取名称）、PDF 工具（转为 PDF、编辑 PDF） | 文件批量整理（支持分类、去重、按类型及按工作表单元格名称仅保留/仅删除）、命名、名称提取；当前文档或批量转 PDF，以及 PDF 水印、拆分和合并。 |
| 链接助手 | Excel-Iterate·操作 | — | 扫描普通及名称外链、工作表文件超链接和本簿跳转，按行替换或断开。工作表超链接支持相对路径和本簿工作表定位，D 列提示填写方式。支持从「单元格路径清单」逐格读取并去重。全部成功或回退成功后将临时文件送入回收站。自动回退失败时保留最新一代执行前 .xlsx 副本与本批日志 |
| 簿表工具 | Excel-Iterate·操作 | 生成目录、另存簿表、命名簿表 | 生成工作表跳转目录；按勾选或表名字段复制到新簿；按旧表名批量改名并保存 |
| Agent扩展 | Excel-Iterate·扩展 | — | 显示或隐藏 Agent-Evo 选项卡（开关，按用户记住选择） |
| 检查更新 | Excel-Iterate·扩展 | — | 检查官网版本清单并按版本显示发布时间（精确到秒），可跳转下载页或开启启动时自动检查 |
| 关于作者 | Excel-Iterate·扩展 | — | 使用默认浏览器打开作者网站 |
| 登录账号 | Excel-Iterate·扩展 | — | 未登录时显示，使用官网账号和新设备邮箱验证码登录 |
| 调用API | Agent-Evo·详情 | 智能云-API（百度智能云、阿里智能云）、Agent-API（国内Agent（WorkBuddy、TRAE、Qoder、DeepSeek、豆包、Kimi）、国外Agent（ChatGPT、Claude、Gemini）） | 四级嵌套菜单，打开对应云控制台或 AI 网站（无 screentip，url 按钮） |
| 开发流程 | Agent-Evo·详情 | 开发预览、用户预览、XyCabin | 打开内嵌开发/用户文档与网站首页 |
| 自定配置 | Agent-Evo·操作 | 自定排序、自定名称、自定格式、交互弹窗 | Agent 弹窗的自定义项 |
| 实验计划 | Agent-Evo·操作 | OCR识别、需求记录 | 实验性功能入口 |
| 问题反馈 | Agent-Evo·操作 | — | 实验计划右侧，打开 QQ 邮箱网页版 |
| 当前账号 | Agent-Evo·操作 | — | 已登录时显示，查看设备状态、切换账号或退出 |

## 4. 源码地图与运行入口

| 子系统 | 位置与入口 |
| --- | --- |
| 功能实现 | AC-Original Code；完整定位见 [B4-Code Index](<B4-Code Index.md>)，机器映射在 project.json 的 features |
| 加载与生成 | AC-Original Code/src/addin 的 ThisAddIn、Connect、AssemblyInfo 及生成文件；AA-Program 配置器和 AC-Original Code/src/configuration |
| 跨产品共用 | C-00-Shared；产品只保留功能薄入口，经 @shared/ 直接编译引用共用实现 |
| 构建与验证 | AC-Original Code 下的构建薄入口及 src/installer、src/pdf、src/tools、src/testharness；父目录 verify_shared.py |
| 依赖与证据 | AC-Original Code/lib 为必要编译依赖；AD-Temporary Space/build 为中间物、候选包、缓存与验证证据 |

批量复制数据在 `Data/AuditToolbox/DataMigration/` 下，支持源、目标从文件管理器或工作表路径清单导入，按位置配对并显示清单异常。批量生成过程表在 `Data/AuditToolbox/BatchProcessSheets/` 下，分为四项报表生成子功能及独立的三步报表生成并链接流程。合并抵消在 `Data/AuditToolbox/Elimination/` 下，往来与收入成本抵消共用引擎、矩阵与四页签工作台。检查更新入口位于两产品各自的 `Extensions/UpdateCheck/`，核心实现与探针由 `C-00-Shared` 统一提供；链接助手位于 `Operations/LinkAssistant/`。以上产品路径均相对于 `C-01-ExcelIterate/AC-Original Code/ExcelIterate/`。审计工具箱八个窗口共用 `Data/AuditToolbox/_Shared/AuditWorkbenchUi.cs` 的冰蓝流程横幅、分段胶囊页签、圆角卡片与居中网格辅助组件；七个 Excel 专属任务窗口共用 `_Shared/ExcelTaskUi.cs` 的蓝白基础样式与布局辅助方法。


单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python "AC-Original Code/rebuild.py" --background --mode full，再运行 python "AC-Original Code/validate.py" --background --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"。候选包使用 --installer-output 写入 AD-Temporary Space/build，并通过 validate.py 的 --installer 指定。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

Excel-Iterate 1.2.2 对应 AA-Program/Excel_Iterate_Setup.exe。主选项卡「扩展」分组在「关于作者」右侧放置「登录账号」，已登录时改在 Agent-Evo 的「问题反馈」右侧显示「当前账号」。账号入口独立于用户的名称和排序设置。设备首登使用官网密码及六位邮箱验证码，两款加载项在同一个 Windows 用户下共享加密状态，保留原有 Agent-Evo 显隐选择。

#### b. 【目标与验收】

检查静默启动、业务按钮灰显和回调鉴权。登录后回归公式、筛选、工作簿和审计工具箱，在两种宿主间分别执行登录、切换、退出与重启。验证本机主动退出保留信任，远程撤销后下次联网复核锁定。核对 45 天免验证期限、3 台设备上限和 7 天离线边界。查看网站访问明细中产品与版本是否对应当前宿主，确认每小时复核仅更新活跃时间。

#### c. 【执行规范】

共享代码放在 C-00-Shared。AddinAccount.cs 负责设备证明、登录请求和加密读写，AddinAccountForm.cs 负责账号窗口与复核，Connect.Account.cs 刷新功能区。将固定入口留在各产品 R-30 功能目录，变动菜单后重建 B4。诊断使用临时目录、测试身份和隔离邮箱，避免操作真实凭证。正式交付按 R-16、R-17 使用两款加载项各自的完整模式，保持统一发布者和五载荷。

#### d. 【起手动作】

先读 B2 第一章和本产品专属经验，核对配置器、project.json、共享清单和 B4。通过 AddinAccountProbe、RibbonProbe、Feature099Probe 与 DialogSizesProbe 复查账号、入口及窗口行为，再核对 G-11、G-12 和安装包摘要。后台测试不操作真实 WPS。现场验收时使用副本，在 WPS 表格中测试两款加载项同时打开时的账号变化、网络断开和恢复、远程退出后重新验证，以及原有文档操作。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 1 月 1 日 · Excel-Iterate 1.2.2 登录界面冰蓝美工重构（同版本重签，未发布）**

按用户指定版本号不变（R-16 例外条款），保持安装器版本 1.2.2，以 FinAxis 冰蓝极简卡片风格重构共享登录窗口 AddinAccountForm.cs（浮标标签、密码显隐眼睛、错误红线轻抖、变形加载与薄荷绿打勾、6 格验证码粘贴自动提交与聚拢动画、当前账号头像状态胶囊与信息卡），同步 porgy 加载项登录源码并保留本仓库网站 r50 源码。北京时间 21:05:11 起至 21:13:28 以完整后台模式执行 `AC-Original Code/rebuild.py --mode full --background` 与 `AC-Original Code/validate.py --background`，退出码 0。G-11 重建用时 198.5 秒，G-12 后台验证用时 297.3 秒，共 33 项检查通过（含 AddinAccountProbe 113 项、DialogSizesProbe core 与 Feature099Probe）。重建与验证运行标识分别为 `8a014d53dead4f23afeee1c9aee3337c` 与 `3dfee0593adc4d69aae99619682bc417`。安装包 `Excel_Iterate_Setup.exe` 为 9364992 字节，SHA-256 为 `8ab0a2902c87e87801032ecc68b547159b827697133e502e2bdb5a7bdc9d36d5`。

预览与证据：[重建摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json>)、[G-11 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/8a014d53dead4f23afeee1c9aee3337c/rebuild/G-11.log>)、[验证摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json>)、[G-12 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/3dfee0593adc4d69aae99619682bc417/validation/G-12.log>)、[登录视图截图](<../C-02-WordUpdater/AD-Temporary Space/ui-shots-word-v2/账号-login.png>)、[验证码视图截图](<../C-02-WordUpdater/AD-Temporary Space/ui-shots-word-v2/账号-verify.png>)、[当前账号截图](<../C-02-WordUpdater/AD-Temporary Space/ui-shots-word-v2/账号-account-online.png>)。本轮按用户指令暂不执行腾讯云发布；UiPreviewProbe 全量前台路径等 `--background` 既定前台项未在本轮运行，已记入验证摘要待前台项。

**第 2 轮 · 1 月 1 日 · Excel-Iterate 1.2.2 共享登录与新设备邮箱验证**

按 R-16、R-17 从 1.2.1 递增至 1.2.2。北京时间 14:57:21 至 15:01:04 运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`，安装器提示输入 N，退出码 0。G-11 重建用时 89.7 秒，G-12 后台验证用时 132.7 秒。33 项后台验证均通过，无缓存复用。重建和验证标识分别为 `845af01c52e14d0c88120f5e4888ffc8` 与 `1cb4d495a08f4236886492a4711e3e10`。`AA-Program/Excel_Iterate_Setup.exe` 为 9321984 字节，SHA-256 为 `995eadfbafed4823afec1e6dbd23539498850ce67a9bcbe20a09cd0c5cdbfc09`。

登录按钮与当前账号按钮固定位置，功能区与业务入口同步校验登录状态。双加载项共享 DPAPI 凭证，启动和每小时联网复核。[账号探针](<../C-01-ExcelIterate/AD-Temporary Space/build/addin-49/AddinAccountProbe-WPS_EXCEL.log>)通过 113 项，[隔离桌面](<../C-01-ExcelIterate/AD-Temporary Space/build/addin-49/Excel_Iterate/AccountFull.log>)通过 35 项。[双进程联动](<../C-01-ExcelIterate/AD-Temporary Space/build/addin-49/Excel_Iterate/cross.log>)覆盖登录、切换、重启与退出。使用模拟接口和临时凭证，未运行真实 WPS 前台验收或向真实邮箱发信。

[重建汇总](<../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json>)、[G-11 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/845af01c52e14d0c88120f5e4888ffc8/rebuild/G-11.log>)、[后台验证汇总](<../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json>)、[G-12 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/1cb4d495a08f4236886492a4711e3e10/validation/G-12.log>)、[完整打包](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/excel-package.log>)、[安装包摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/excel-package.json>)。

北京时间 15:02:59 通过官网签名接口新增 1.2.2。[签名回查与更新清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/addins-check.log>)、[发布版 DLL 与本地网站联调](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/wire.log>)和[隔离环境登录下载比对](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/downloads-local.log>)通过。官网入口见[下载页](https://www.gyrsmsj.com/#guide/excel/downloads)。

**第 3 轮 · 12 月 30 日 · Excel-Iterate 1.2.1 交互弹窗新增成功弹窗开关列**

按 R-16、R-17 随公共实现 `C-00-Shared` 变更将 Excel-Iterate 从 1.2.0 递增至 1.2.1，以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`（安装器提示输入 N），北京时间 13:58:20 至 14:02:26，退出码 0。G-11 重建（81.4 秒）与 G-12 后台验证（163.6 秒，后台执行 32 项，无缓存复用，保留既有前台待验收项）均通过，运行标识为 `2e94e7923ad146f4a8c0a31c194add56`、`c18a8add0ef74a0f91db80387fb0fd7b`。`AA-Program/Excel_Iterate_Setup.exe` 为 9112064 字节，SHA-256 为 `26FF206F10CDEF23CE88587DF8D6DB4D2A489E163805D9E86B9F9C7AA4C09050`。

变更：① `C-00-Shared` 新增 `PopupCatalog` 与 `DialogPopups.ShouldShow`，扩展 `DialogSizeStore`（`SaveAll` 与 `<Popup id="..." enabled="true|false"/>` 节点）及 `FormatSession.Data.SuccessPopups` 按摘要热加载，修改在下次操作立即生效无需重启 WPS；`DialogSizesForm` 最右侧新增第 9 列「成功弹窗」（`RoundedPopupToggleCell` 圆角胶囊开关，支持鼠标与键盘切换、草稿化保存及随「恢复选中默认」「恢复全部默认」联动重置），保留未知未来 ID 与损坏项回退。② Excel 侧为「快捷高筛」（`btnQuickAdvancedFilter`）与「生成目录」（`btnGenerateDirectory`）接入成功弹窗开关（默认关闭、保持 5 秒状态栏反馈，开启后同步弹出提示框；错误仍始终弹窗）。

定向复测：`DialogSizesProbe --core` 296 项（新增 `VerifyPopupsCore` 覆盖默认关闭、切换草稿、保存即生效、父菜单折叠恢复、恢复全部默认、未来 ID 保留及非法 XML 回退）、`Feature099Probe` 15854 项（含 R-27 九列表头与四档字号缩放及 R-28 输出表格式）、`WorkbookToolsProbe` 661 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`ConfigureProbe` 129 项及清单双签名与五载荷核对均通过。未自动安装或连接用户 WPS；真实 WPS 安装 1.2.1 后现场核对「交互弹窗」九列显示及「快捷高筛」「生成目录」开关切换仍列为现场验收。[重建摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json>) · [G-11 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/2e94e7923ad146f4a8c0a31c194add56/rebuild/G-11.log>) · [G-12 日志](<../C-01-ExcelIterate/AD-Temporary Space/build/runs/c18a8add0ef74a0f91db80387fb0fd7b/validation/G-12.log>)

**第 4 轮 · 12 月 30 日 · Excel-Iterate 1.2.0 收入成本抵消双表双向重构与审计工具箱工作台界面升级**

本机按当前源码重新打包，版本保持 1.2.0。联合完整构建 c94d138bcf9e4676ae1112f3bee051a1 的 18 项检查与独立收尾 ee41ae8d98d943efa2b2e77dc9266803 的 G-23 均通过。Excel_Iterate_Setup.exe 共 9,103,872 字节，SHA-256 为 03fcda44ccc503db58e7c973625afba62fbc5d129d2acf33713f5af324a50d74。离线页中的安装包与此文件逐字节一致。未安装或操作真实 WPS，未更新线上网站或 GitHub Release。

按 R-16 将 Excel-Iterate 递增至 1.2.0，与 WordUpdater 1.0.6、XyCabin 联合完整构建交付。运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`（选项 2 完整验证），北京时间 02:22:05 至 02:27:27，退出码 0：联合完整构建运行标识为 `704fca37725d4c4cabb4572bc167ecd8`，18 个构建关口（G-01 至 G-22）全部无缓存通过（G-11 重建 70.4 秒，G-12 后台验证 135.4 秒共 32 项通过并保留既有前台待验收项，G-13 五载荷与内嵌资产通过）；独立收尾验证 G-23 运行标识为 `64440f11f0d943658c0992564f2479ac`（6.4 秒），退出码 0。`AA-Program/Excel_Iterate_Setup.exe` 为 8895488 字节，SHA-256 为 `BA8DC30FE46105543F5C48CCA37A46C172ED1570281C2795E49682059CBF8521`。

变更：① 重构「合并抵消 → 收入成本抵消」（`EliminationRevenueCost.cs`、`EliminationDiff.cs`、`EliminationEngine.cs`、`EliminationHost.cs`、`EliminationSession.cs`、`Connect.Elimination.cs`）对齐往来抵消：按有向交易对 `(销售方 A → 采购方 B) × 年度` 双向配对（反向 `B → A` 独立配对不轧差），销售方收入汇总 `A → B` 单体收入，采购方成本优先汇总 `B → A` 单体成本（反向无成本且卖方同行带成本时回退同行成本），以小抵大抵消金额 `Offset = MAX(0, MIN(销售方收入, 采购方成本))`，差额 `销售方收入 - 采购方成本`；未实现内部交易损益 `U` 优先取映射列汇总，否则按比例现算，两列均未映射时 `U = 0` 不阻断；同步产出 12 列「收入抵消差异」与矩阵式「收入抵消结果」（`U = 0` 输出借营业收入/贷营业成本 2 行，`U ≠ 0` 输出借营业收入/贷营业成本 `Offset - U`/贷存货 `U` 共 3 行，跳过零金额对，全部表头与非金额列水平垂直居中、金额列会计格式右对齐）；支持「核算主体层级」「客商主体层级」多层级合并另存工作簿（首张 `集团收入差异汇总表` 加 `！00-`/`！01-` 等各作用域结果与差异表）及「合并抵消金额」买卖双方按源行升序对称回写与快照还原。② 新增 `AuditWorkbenchUi.cs` 并统一重构美化审计工具箱八个窗口（表头匹配合并、往来抵消、收入成本抵消、批量复制数据、单体模板生成、报表模板生成/报表生成并链接、单体汇总链接、Notes 批量链接）为冰蓝三步流程横幅、带实时计数角标的分段胶囊页签、圆角分组卡片与 R-27 单行加粗居中网格；修复合并抵消结果预览固定列重复拼接缺陷。③ 共享配置器支持拆分按钮，同步更新 B1–B4、A-UserGuide 与离线网站。

定向复测：`EliminationProbe`（含双向以小抵大、正反向独立互销、2/3 行分录平衡、层级七表、对称回写及四页签工作台灌入）、`MergeHeadersProbe` 104 项、`SingleSummaryProbe` 288 项、`CompanyWorkbookProbe` 223 项、`DataMigrationProbe` 510 项、`Feature099Probe` 15760 项（含 R-27 四档字号缩放与 R-28 输出表格式）、`DialogSizesProbe --core` 170 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`ConfigureProbe` 129 项及清单双签名与五载荷核对全部通过。未自动安装或连接用户 WPS；真实 WPS 安装 1.2.0 后现场核对审计工具箱八个窗口交互及收入成本抵消练习底稿操作仍列为现场验收。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [收尾验证摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/validate-run-summary.json>) · [G-11 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/704fca37725d4c4cabb4572bc167ecd8/rebuild/G-11.log>) · [G-12 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/704fca37725d4c4cabb4572bc167ecd8/rebuild/G-12.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/64440f11f0d943658c0992564f2479ac/closing/G-23.log>)

**第 5 轮 · 12 月 23 日 · Excel-Iterate 1.1.9 检查更新按版本显示秒级发布时间**

按 R-16 将 Excel-Iterate 从 1.1.8 递增至 1.1.9，共享修改只位于 `C-00-Shared`：清单保留旧 `published_on`，新增带偏移的 `published_at` 与逐版本 `releases`；当前安装版本按版本号读取历史时间，精确时间显示为 `yyyy/M/d HH:mm:ss`，旧数据仍回退到日期或“未提供”。网站端复用现有发布记录，不新增数据库表。

联合完整构建运行标识为 `a424e37dfb0f4a34b423292ac9bb35fd`，18 个构建关口全部通过；G-11/G-12/G-13 通过，G-12 保留既有前台窗口验收项。独立 G-23 运行标识为 `99f847d34d7c4617849512e456b5b7f5`，退出码 0。最终 `UpdateCheckProbe` 在 Excel-Iterate 与 WordUpdater 均为 182 项通过，覆盖当前版本 `1.1.8.0` 显示 `2026/12/23 00:56:01`、最新版本显示另一秒级时间、历史版本匹配、非法字段回退及最小窗口不裁切。

`AA-Program/Excel_Iterate_Setup.exe` 为 8178176 字节，SHA-256 为 `C9F5749AE4331A1A69E0749D87F4FE1A3AB5A34B4C846D7C168A37CDCEBE49F2`。未自动安装或连接真实 WPS；安装 1.1.9 后在当前=最新和当前<最新两种场景核对真实弹窗，仍列为现场验收。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [G-11 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-11.log>) · [G-12 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-12.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/99f847d34d7c4617849512e456b5b7f5/closing/G-23.log>)

**第 6 轮 · 12 月 23 日 · Excel-Iterate 1.1.8 往来抵消新增客商主体层级**

基于 1.1.7 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.8，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 二.5 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。以完整模式运行 `C-01-ExcelIterate/AA-Program/一键重建并打包.bat --mode full`（安装器提示输入 N），北京时间 00:46:05 至 00:52:03，退出码 0。G-11 重建（132.1 秒）与 G-12 后台验证（225.9 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `6de71a9235ca4d4bbf223ba7bd631b6b`、`1dd250f9a02941b2a5d8a9c71ccff2a5`。`AA-Program/Excel_Iterate_Setup.exe` 为 8174592 字节，SHA-256 为 `51E23A9537893F934E8ECEB4D46FF8589278B4534A9B5DB9D60913FE27CB0B95`。

变更：往来抵消层级角色原「层级结构」更名为「核算主体层级」，新增可选「客商主体层级」（本行对方单位/客商层级）；表头含「层级」且同时含「客商」「客户」「对方」自动猜为客商主体层级，其余含「层级」猜为核算主体层级（旧表头「层级结构」仍兼容），映射任一列即进入层级模式。`EliminationDiffBuilder` 新增共用 `HierarchyCollector` 供 `BuildScopes` 与 `ComputeHierarchyRowOffsets` 使用，逐行解析两个已映射层级列，留空/非法按行阻断，同一主体跨列编码不一致、跨列前缀不一致、同路径重复用于不同主体均阻断，解析结果统一汇入 `byEntity`；对手方零金额行被源表省略时（如 A1→A4 应收、A1→A5 其他应收无对手方应付行）可由客商主体层级补全层级，不再报缺少 A4/A5 层级编码并正常生成集团往来差异汇总表、各作用域结果/差异表与合并抵消金额回写；非层级模式与收入成本抵消不变。

定向复测：`EliminationProbe` 298 项（新增客商主体层级单边场景、仅映射客商层级、逐行留空、跨列冲突/前缀/重复断言）、`RuntimeQualityProbe` 67 项、`DisciplineProbe` 48 项、`DataMigrationProbe` 510 项、`CellConversionProbe` 273 项、`DialogSizesProbe --core` 170 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装 1.1.8 后在源表增加「客商主体层级」列并按逐行必填填写后执行层级往来抵消，核对 A4/A5 不再阻断、汇总/结果/差异表及合并抵消金额回写/取消还原，并补测层级留空与冲突阻断待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/6de71a9235ca4d4bbf223ba7bd631b6b/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/1dd250f9a02941b2a5d8a9c71ccff2a5/validation/G-12.log)

**第 7 轮 · 12 月 22 日 · Excel-Iterate 1.1.7 批量复制数据备份提示文案调整**

基于 1.1.7 交付与本地修改（按用户要求保持 Excel-Iterate 为 1.1.7 不递增版本，同步更新 C1/C3 版本摘要、B1 接手摘要与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 01:15:18 至 01:17:26，退出码 0；后台验证 01:17:31 至 01:20:50，退出码 0。G-11 重建（128.2 秒）与 G-12 后台验证（199.3 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `a1b9978c808a4321b46bb49794f8770d`、`0f9782e6a1b54fb4aa34df9fad199b9f`。`AA-Program/Excel_Iterate_Setup.exe` 为 8126976 字节，SHA-256 为 `047E987B7EA636ECE78DDCCE59BE7768F146722299ADD44AB39307206AD81BD6`。

变更：批量复制数据执行结束后「保存目标工作簿备份」提示框（`DataMigrationForm.HandlePostExecuteBackups` 的 `UiDialog.Show` 正文）将两条备份选择说明中的“是”“否”分别改为“确定”“取消”，弹窗标题、按钮与选“确定”保存到自选目录、选“取消”彻底删除临时备份的行为不变；`A-UserGuide` 同步更新为选“确定”/“取消”；B1 与 C3 的 1.1.7 版本摘要同步为“确定”“取消”表述。

定向复测：`DataMigrationProbe` 510 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项、`SourceLayoutProbe` 29 项、`window_thread_probe` 模态边界检查及清单双签名与五载荷核对均通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.7 后核对批量复制数据完成弹窗正文为“确定”“取消”选择说明，并复测选“确定”保存备份（含跨盘符还原与清除备份）及选“取消”彻底清除零残留待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/a1b9978c808a4321b46bb49794f8770d/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/0f9782e6a1b54fb4aa34df9fad199b9f/validation/G-12.log)

**第 8 轮 · 12 月 22 日 · Excel-Iterate 1.1.7 批量复制数据执行结束后自主选择保存或彻底清除备份**

基于 1.1.6 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.7，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 二.6 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 00:44:35 至 00:45:54，退出码 0；后台验证 00:45:55 至 00:49:53，退出码 0。G-11 重建（79.3 秒）与 G-12 后台验证（238.3 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `32f99f213b8445018f07188e5f00b20b`、`5533b985b7ba4634a98b9fe36b04ba09`。`AA-Program/Excel_Iterate_Setup.exe` 为 8126976 字节，SHA-256 为 `2948F2D8C10B6D8B4939C59059A5B641EA29641682439C0F16AF1F3B65D060DD`。

变更：批量复制数据（`MigrationOutputTransaction.cs`、`DataMigrationForm.cs`、`Connect.DataMigration.Entry.cs`、`MigrationPresets.cs`）在勾选「更新目标原文件（完成后可选备份）」执行结束后新增备份去向选择流程（`DataMigrationForm.HandlePostExecuteBackups`）：提交阶段仍先经 `MigrationOutputTransaction.Commit` 原子替换并暂存原文件保障故障安全；全部写入提交并刷新进度条至 100% 后，通过隔离 STA 线程 `UiDialog.Show` 询问是否保存更新前备份——选「是」通过 `HostDialogService.Folder` 选定本机任意路径，调用 `MigrationOutputTransaction.RelocateBackups` 复制并校验 SHA-256（同名自动编号避让且永不覆盖目标原文件），全部成功后自动删除原临时 `复制备份` 目录、更新 `target.Backup` 并登记还原点（若取消目录选择则重新询问是否保存，保存失败保留临时备份并允许重试）；选「否」立即调用 `MigrationOutputTransaction.DeleteBackups` 彻底删除全部临时备份文件与空 `复制备份` 目录且不留任何残留。同步升级 `MigrationOutputTransaction.Restore` 支持跨盘符（如目标在 C 盘、备份在 D 盘）经目标同卷临时替换并校验回写备份目录；加固 `DeleteBackups` 仅清理自有 `复制备份`/`迁移备份` 空目录而永不删除用户自选文件夹。`DataMigrationProbe` 在 `TransactionChecks` 新增 5 项断言覆盖取消目录重询、选否零残留、选是迁移避让碰撞、保存到目标同目录防覆盖、自选目录还原与清除不删用户目录；`DataMigrationLiveProbe` 接入 `BackupChoiceOverride`。

定向复测：`DataMigrationProbe` 510 项、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项、`SourceLayoutProbe` 29 项、`window_thread_probe` 模态边界检查及清单双签名与五载荷核对均通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.7 后复测批量复制数据执行结束弹窗选「是」指定本机路径保存备份（含跨盘符还原与清除备份）及选「否」彻底清除零残留待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/32f99f213b8445018f07188e5f00b20b/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/5533b985b7ba4634a98b9fe36b04ba09/validation/G-12.log)

**第 9 轮 · 12 月 21 日 · Excel-Iterate 1.1.6 批量复制数据全方式预检与分块执行提速、停止操作按钮与逐映射进度条**

基于 1.1.5 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.6，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 6.9/6.10 与 A-UserGuide，登记 `project.json` 并运行 `feature_index.py --write` 同步 B4；按要求保持 1.1.6 合并完成现场核验修复、进度条逐映射推进与固定预估、「开始预检」更名及全六方式提速；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。按 R-17 运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 22:26:20 至 22:28:17，退出码 0；后台验证 22:28:17 至 22:32:16，退出码 0。G-11 重建（116.2 秒）与 G-12 后台验证（238.8 秒，后台执行 32 项，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `2c01101357244b5aa6a8e928f500b192`、`56106947ddef4289b115491ac6caaeaf`。`AA-Program/Excel_Iterate_Setup.exe` 为 8111104 字节，SHA-256 为 `A5EC2DF8082CBAC3DA3D5AD2FB095984BF5CC474CABC62B44EF76510B53D980B`。

变更：批量复制数据新增 `MigrationPackageRead.cs`，针对未加密 `.xlsx`/`.xlsm` 为全六种方式提供 OOXML 目标缓存预检（含 `SheetNames`/`DefinedNames`/`ExternalLinkSet`/`styles.xml` `@` 文本格偏移及 `customHeight="1"` 行高过滤），独立预检（`PreviewOnly=true`）下「粘贴链接」「只写数值」「数值+格式」「只写格式」经 `MigrationBackgroundSession.RunManaged` 免启动后台 WPS，「公式+格式」预检跳过无用逐格样式采集；执行阶段「粘贴链接」「只写数值」「只写公式」统一支持 512 行分块整块写入（`WriteLinkChunk`/`WriteContentChunk`，非粘贴链接写前整块 `ClearContents`、单格 1×1 直写与 `NeedsCellTextGuard` 保护 `=普通文本`/前导零字符串）与整块重开核验（`VerifyLinkBlock`），「粘贴链接」在关闭态 `stage` 优先执行 `VerifySavedPasteLinks` 包级全量核验，回退 COM 重开时经 `VerifySavedNamesAndLinks` 保持 OOXML 对 OOXML 同源校验名称与外链（规避 `_xlnm._FilterDatabase` 前缀差异）。同步修复 `MigrationRangeRead.cs` 相邻合并区、行高二分、列优先 `@` 探测与取消穿透。`DataMigrationForm.cs` 将原「预检与预览」更名为「开始预检」并在其左侧新增淡红警示「停止操作」按钮（`migrationStop`，空闲禁用、运行中启用、点击不关窗，后台 WPS 取消宽限 2 秒）；批量执行 `WriteGroup` 每完成一个映射写入置为 `已写入` 并立即刷新进度条，使进度条每完成一个映射推进一格（写入全部完成后在保存与核验阶段保持 95%，提交完成后到 100%），并在启动前固定计算并展示预估总耗时（`EstimatePrecheckMilliseconds` / `EstimateMilliseconds`），执行期间不再频繁变动「预计剩余」。`DataMigrationProbe` 扩充 `RunProgressChecks`、`PackagePasteLinkChecks` 与 `StopButtonChecks`；`DataMigrationLiveProbe` 同步按钮名与 `--links` 用例。

定向复测：`DataMigrationProbe` 505 项（`--render` 513 项）、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12424 项、`ConfigureProbe` 123 项及 `SourceLayoutProbe` 29 项均通过；清单双签名与五载荷核对通过。此前已以 5 份桌面真实审计工作簿及现场 WPS 实机保存的 122052 格 `stage` 副本验证纯 OOXML 预检 231–393 毫秒、全量落盘核验 `VerifySavedPasteLinks` 245 毫秒一次性通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 安装最新 1.1.6 后复测「开始预检」按钮、逐映射推进的进度条与固定启动前预估耗时、多方式提速及运行中点击「停止操作」响应待现场验收。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/2c01101357244b5aa6a8e928f500b192/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/56106947ddef4289b115491ac6caaeaf/validation/G-12.log)

**第 10 轮 · 12 月 21 日 · Excel-Iterate 1.1.5 批量复制数据粘贴链接整块读写与方式表头批量下拉**

基于 1.1.4 交付与本地修改（按 R-16 递增 Excel-Iterate 至 1.1.5，同步 C1/C3 配置器、B1 版本表与接手摘要、B2 6.2/6.9/6.10 与 A-UserGuide；WordUpdater 生产代码未变，版本保持 1.0.4 且未重建）。因 BAT 末尾含交互暂停，按 R-17 直接运行同链路 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html "AD-Temporary Space/build/site-embedded.snapshot.html"`：重建北京时间 14:32:57 至 14:35:01，退出码 0；后台验证 14:35:09 至 14:40:15，退出码 0。G-11 重建（123.8 秒）与 G-12 后台验证（305.8 秒，含待前台与缺少 Node.js 跳过记录）均通过，运行标识为 `19796817565d49e3ba332c73c0271b8a`、`b335e86d0b11427ead63f040c63b3833`。`AA-Program/Excel_Iterate_Setup.exe` 为 8027648 字节，SHA-256 为 `D6B3DF7B21C9B2618D549D8408EF515CC892E522540E2B23807CA582B8E4516E`。

变更：批量复制数据「方式」表头右侧新增与行内胶囊同风格的批量下拉（共同方式显示该方式，混合显示「批量选择」；六项菜单按现有顺序、共同方式勾选、无行可接受的方式禁用），`BatchModeSelected` 一次作用于全部映射行（含未启用行），逐行重算行遇非数值方式保持不变并在状态栏说明，仅实际变更才使预检失效，`batchRevision` 拒绝陈旧提交，翻页/缩放/滚动/只读关闭菜单。新增 `MigrationRangeRead.cs`（`MigrationRangeReader`）：`Value2`/`Formula2` 矩阵兼容标量、一维与 1 起始二维，公式按数组元素以 `=` 开头判定并对 `Value2` 同为 `=` 开头的格单格 `HasFormula` 确认以排除 `=普通文本` 文本常量，`MergeCells` 三态递归定位合并区并保留切断报错，行高列宽按首列/首行单格读，`NumberFormat` 三态递归定位 `@` 格；源仅非格式方式整块读取，目标预检全部方式整块读取，粘贴链接按 512 行且不超过 16384 格分块 `AssignFormula(range, LinkMatrix)` 写入、合并前清空从属格，重开核验整块比对公式/空值/合并/行高列宽，不符格先 `VerifyCell` 单格复核；粘贴链接在源/目标外链不可达时仍走整块路径：预检改用合并布局 + `WorksheetFunction.CountA`（源按合并从属区行段扣减）与 `SpecialCells(xlCellTypeFormulas)`（失败退回公式矩阵）计数，目标用 CountA 计覆盖数，写入与核验不受外链健康限制；非粘贴方式外链不健康回退逐格；其他异常宿主返回回退逐格，整块写入失败块退回逐格，多列 `HasArray` 返回 DBNull 时逐列按单列 bool 检查，`EstimateMilliseconds` 为逐格成本加保守下限。`DataMigrationProbe` 新增 `BulkReadChecks`（六种方式整块与强制逐格预览逐项一致、矩阵形态、合并、文本常量、数组、格式、外链不可达时的粘贴链接计数与写入、写入/核验故障注入、24×12 范围级调用次数）与 `BatchModeChecks`（表头胶囊几何 100%/150%、共同/混合/只读、批量应用、逐行重算限制、预检失效、陈旧提交），并扩展 `Render` 输出表头胶囊截图；`DataMigrationLiveProbe` 新增 `--links` 7×21×1453 实机场景。

定向复测：`DataMigrationProbe` 465 项（`--render` 473 项）、`DisciplineProbe` 48 项、`RuntimeQualityProbe` 67 项、`DialogSizesProbe --core` 170 项、`Feature099Probe` 12422 项及 `SourceLayoutProbe` 29 项均通过；清单双签名与五载荷核对通过。

待前台验收（本轮未运行）：FormulaProbe 前台窗口路径、DialogSizesProbe 前台预览/拖动、AgentExtensionProbe、UiPreviewProbe；本机缺少 Node.js 跳过 audio_probe/download_probe。未自动安装、未连接用户 WPS；真实 WPS 下 7×21×1453 粘贴链接整块预检/执行耗时与链接/合并/格式结果、表头批量下拉点击交互与逐行重算限制待现场验收（可运行 `DataMigrationLiveProbe --links` 并用用户桌面预设复测）。[重建摘要](../C-01-ExcelIterate/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-01-ExcelIterate/AD-Temporary Space/build/validate-run-summary.json) · [G-11 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/19796817565d49e3ba332c73c0271b8a/rebuild/G-11.log) · [G-12 日志](../C-01-ExcelIterate/AD-Temporary Space/build/runs/b335e86d0b11427ead63f040c63b3833/validation/G-12.log)

# 三. WordUpdater 项目档案

## 1. 定位与输出

WPS文字VSTO加载项：逐格链接 Excel、更新与查看链接，支持正文选表、套用模板、选区数字格式、定稿和空白清理。曾用名WpsLinkUpdater，仅迁移自身旧身份。命名空间/程序集 `WordUpdater`，唯一安装器[AA-Program/WordUpdater\_Setup.exe](../C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe)，内嵌五载荷；用户需完整VSTO运行库及官方授权。Agent-Evo同一DLL提供网站、离线文档、四项自定配置和需求记录，实验OCR占位灰色。

AA-Program放配置器、批处理与正式程序，AB-Graphic放界面截图、功能区图标和示意SVG；文档统一在仓库根C-04-Devlog维护；AD-Temporary Space/build 是工具、中间产物和验证证据。C-01/C-02直接编译引用C-00-Shared公共实现，C-03是网站唯一源码及联合交付入口，不建立网站副本。

## 2. 版本摘要

版本来源与迭代规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 1.0.8，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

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
| 1.0.6 | 1. 新增表格格式，支持模板预览、吸取样式、导入导出及批量应用。2. 新增选区数字格式和一键工具，可清洁定稿或去除空白。3. 扩展分组加入关于作者，问题反馈移至 Agent-Evo。 |
| 1.0.7 | 1. 数字格式「添加万字」仅在数字末尾加「万」不再除以 10000，「添千分位」统一格式化为千分位并保留两位小数；2. 「链接Excel」全部建立并刷新成功时默认不弹窗改写状态栏，失败或部分刷新失败仍弹窗；3. 「交互弹窗」新增「成功弹窗」开关列，统一管理 Word 10 项一键直达操作的成功弹窗。 |
| 1.0.8 | 1. 使用官网账号登录，两款加载项在同一 Windows 用户下共享登录状态。 2. 优化载入效率与使用体验 3. 后续大更新的前置测试版本，后续更新将支持直接覆盖安装，无需前往官网下载再安装 |

## 3. 当前命令按钮概览

本表以配置器 BUTTONS 与 EXTRA_TABS 为准，保留顶层功能概览。逐项源码路径、回调与共用依赖统一见 [B4-Code Index](<B4-Code Index.md>)；Agent-Evo 默认隐藏，账号按钮的位置和名称固定。

| 命令按钮 | 选项卡与分组 | 子选项 | 功能摘要 |
| --- | --- | --- | --- |
| 一键工具 | WordUpdater·链接 | 清洁定稿、去除空白 | 确认后处理全文，或按选区优先规则清理空白 |
| 更新链接 | WordUpdater·链接 | — | 一键批量更新所选范围内的全部链接 |
| 链接Excel | WordUpdater·链接 | — | 按所选规则矩形逐格链接，允许选区外合并；按来源路径定位工作簿并读取Ctrl多选 |
| 查看链接 | WordUpdater·链接 | — | 查看本文档引用了哪些Excel文件及其工作表/区域 |
| 全选表格 | WordUpdater·操作 | — | 选中本文档中的全部表格（正文不受影响） |
| 表格格式 | WordUpdater·操作 | 已保存的方案、管理与配置表格模板… | 主按钮套用默认模板，下拉切换并应用 |
| 数字格式 | WordUpdater·操作 | 添千分位、乘以100、除以1万、添百分号、添加万字 | 仅编辑选区内完整数字，保护日期、编号与域 |
| 文件操作 | WordUpdater·操作 | PDF 工具（转为 PDF、编辑 PDF；窗口内切换五种操作） | 当前文档或批量转 PDF，以及 PDF 水印、拆分和合并。 |
| Agent扩展 | WordUpdater·扩展 | — | 显示或隐藏 Agent-Evo 选项卡（开关） |
| 检查更新 | WordUpdater·扩展 | — | 检查官网版本清单并按版本显示发布时间（精确到秒），可跳转下载页或开启启动时自动检查 |
| 关于作者 | WordUpdater·扩展 | — | 用默认浏览器打开作者网站 |
| 登录账号 | WordUpdater·扩展 | — | 未登录时显示，使用官网账号和新设备邮箱验证码登录 |
| 调用API | Agent-Evo·详情 | 智能云-API（百度智能云、阿里智能云）、Agent-API（国内Agent（WorkBuddy、TRAE、Qoder、DeepSeek、豆包、Kimi）、国外Agent（ChatGPT、Claude、Gemini）） | 四级嵌套菜单，打开对应云控制台或 AI 网站（无 screentip，url 按钮） |
| 开发流程 | Agent-Evo·详情 | 开发预览、用户预览、XyCabin | 打开内嵌开发/用户文档与网站首页 |
| 自定配置 | Agent-Evo·操作 | 自定排序、自定名称、自定格式、交互弹窗 | Agent 弹窗的自定义项 |
| 实验计划 | Agent-Evo·操作 | OCR识别、需求记录 | 实验性功能入口 |
| 问题反馈 | Agent-Evo·操作 | — | 打开 QQ 邮箱网页版，悬停查看邮箱地址 |
| 当前账号 | Agent-Evo·操作 | — | 已登录时显示，查看设备状态、切换账号或退出 |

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

WordUpdater 1.0.8 对应 AA-Program/WordUpdater_Setup.exe。主选项卡「扩展」分组在「关于作者」右侧放置「登录账号」，已登录时改在 Agent-Evo 的「问题反馈」右侧显示「当前账号」。账号入口独立于用户的名称和排序设置。设备首登使用官网密码及六位邮箱验证码，两款加载项在同一个 Windows 用户下共享加密状态，保留原有 Agent-Evo 显隐选择。

#### b. 【目标与验收】

检查静默启动、业务按钮灰显和回调鉴权。登录后回归域链接、表格模板、数字格式和定稿，在两种宿主间分别执行登录、切换、退出与重启。验证本机主动退出保留信任，远程撤销后下次联网复核锁定。核对 45 天免验证期限、3 台设备上限和 7 天离线边界。查看网站访问明细中产品与版本是否对应当前宿主，确认每小时复核仅更新活跃时间。

#### c. 【执行规范】

共享代码放在 C-00-Shared。AddinAccount.cs 负责设备证明、登录请求和加密读写，AddinAccountForm.cs 负责账号窗口与复核，Connect.Account.cs 刷新功能区。将固定入口留在各产品 R-30 功能目录，变动菜单后重建 B4。诊断使用临时目录、测试身份和隔离邮箱，避免操作真实凭证。正式交付按 R-16、R-17 使用两款加载项各自的完整模式，保持统一发布者和五载荷。

#### d. 【起手动作】

先读 B2 第一章和本产品专属经验，核对配置器、project.json、共享清单和 B4。通过 AddinAccountProbe、RibbonProbe、Feature099Probe 与 DialogSizesProbe 复查账号、入口及窗口行为，再核对 G-14、G-15 和安装包摘要。后台测试不操作真实 WPS。现场验收时使用副本，在 WPS 文字中测试两款加载项同时打开时的账号变化、网络断开和恢复、远程退出后重新验证，以及原有文档操作。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 1 月 1 日 · WordUpdater 1.0.8 登录界面冰蓝美工重构（同版本重签，未发布）**

按用户指定版本号不变（R-16 例外条款），保持安装器版本 1.0.8，以 FinAxis 冰蓝极简卡片风格重构共享登录窗口 AddinAccountForm.cs（浮标标签、密码显隐眼睛、错误红线轻抖、变形加载与薄荷绿打勾、6 格验证码粘贴自动提交与聚拢动画、当前账号头像状态胶囊与信息卡），同步 porgy 加载项登录源码并保留本仓库网站 r50 源码。北京时间 21:05:11 起至 21:08:26 以完整后台模式执行 `AC-Original Code/rebuild.py --mode full --background` 与 `AC-Original Code/validate.py --background`，退出码 0。G-14 重建用时 118.2 秒，G-15 后台验证用时 75.7 秒，共 29 项检查通过（含 AddinAccountProbe 113 项、DialogSizesProbe core 与 Feature099Probe）。重建与验证运行标识分别为 `fe09f740b2564e92868feed8da5c47fe` 与 `be72bb587caf4c9cadbc490f5c2d0475`。安装包 `WordUpdater_Setup.exe` 为 7151104 字节，SHA-256 为 `b942992beac6fa4291f247b7ccdc3f2f8174a9078206d4f4ff09a0f9a8cd4e6d`。

预览与证据：[重建摘要](<../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json>)、[G-14 日志](<../C-02-WordUpdater/AD-Temporary Space/build/runs/fe09f740b2564e92868feed8da5c47fe/rebuild/G-14.log>)、[验证摘要](<../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json>)、[G-15 日志](<../C-02-WordUpdater/AD-Temporary Space/build/runs/be72bb587caf4c9cadbc490f5c2d0475/validation/G-15.log>)、[登录视图截图](<../C-02-WordUpdater/AD-Temporary Space/ui-shots-word-v2/账号-login.png>)、[验证码视图截图](<../C-02-WordUpdater/AD-Temporary Space/ui-shots-word-v2/账号-verify.png>)、[当前账号截图](<../C-02-WordUpdater/AD-Temporary Space/ui-shots-word-v2/账号-account-online.png>)。本轮按用户指令暂不执行腾讯云发布；UiPreviewProbe 全量前台路径等 `--background` 既定前台项未在本轮运行，已记入验证摘要待前台项。

**第 2 轮 · 1 月 1 日 · WordUpdater 1.0.8 共享登录与新设备邮箱验证**

按 R-16、R-17 从 1.0.7 递增至 1.0.8。北京时间 14:57:21 至 14:59:04 运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，安装器提示输入 N，退出码 0。G-14 重建用时 62.1 秒，G-15 后台验证用时 40.8 秒。29 项后台验证均通过，无缓存复用。重建和验证标识分别为 `941b2d92414e4966b023bdde2b64bc44` 与 `429286726d1742d49b410fac45c18d78`。`AA-Program/WordUpdater_Setup.exe` 为 7107584 字节，SHA-256 为 `79ea413ad5cfbada3d7ba10354c37a9d4891d2b42f65be7ecb51ca0a3ebea3e1`。

登录按钮与当前账号按钮固定位置，功能区与业务入口同步校验登录状态。双加载项共享 DPAPI 凭证，启动和每小时联网复核。[账号探针](<../C-01-ExcelIterate/AD-Temporary Space/build/addin-49/AddinAccountProbe-WPS_WORD.log>)通过 113 项，[隔离桌面](<../C-01-ExcelIterate/AD-Temporary Space/build/addin-49/WordUpdater/AccountFull.log>)通过 35 项。[双进程联动](<../C-01-ExcelIterate/AD-Temporary Space/build/addin-49/WordUpdater/cross.log>)覆盖登录、切换、重启与退出。使用模拟接口和临时凭证，未运行真实 WPS 前台验收或向真实邮箱发信。

[重建汇总](<../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json>)、[G-14 日志](<../C-02-WordUpdater/AD-Temporary Space/build/runs/941b2d92414e4966b023bdde2b64bc44/rebuild/G-14.log>)、[后台验证汇总](<../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json>)、[G-15 日志](<../C-02-WordUpdater/AD-Temporary Space/build/runs/429286726d1742d49b410fac45c18d78/validation/G-15.log>)、[完整打包](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/word-package.log>)、[安装包摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/word-package.json>)。

北京时间 15:02:55 通过官网签名接口新增 1.0.8。[签名回查与更新清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/addins-check.log>)、[发布版 DLL 与本地网站联调](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/wire.log>)和[隔离环境登录下载比对](<../C-03-Website·Xycabin/AD-Temporary Space/build/addin-49/downloads-local.log>)通过。官网入口见[下载页](https://www.gyrsmsj.com/#guide/word/downloads)。

**第 3 轮 · 12 月 30 日 · WordUpdater 1.0.7 数字格式规则升级、链接Excel静默默认与成功弹窗开关**

按 R-16、R-17 将 WordUpdater 从 1.0.6 递增至 1.0.7，以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`（安装器提示输入 N），北京时间 13:56:26 至 13:58:05，退出码 0。G-14 重建（52.0 秒）与 G-15 后台验证（45.8 秒，后台执行 28 项，无缓存复用，保留既有前台待验收项）均通过，运行标识为 `20e09a888e7d4b72843035112782fb0b`、`bcfde90b2a39417e91e72505366282a2`。`AA-Program/WordUpdater_Setup.exe` 为 6883840 字节，SHA-256 为 `89302CFD2DB3E65B7FB85570038C79F25B5E460A1EBA93D1A61FD875A263D9C1`。

变更：① 数字格式（`NumberFormatRules.cs`、`NumberFormatEngine.cs`）：「添加万字」取消除以 10000 与重排，改为对齐「添百分号」直接保留原数值、逗号与小数位并在末尾追加「万」（跳过已有「万/萬」，保留逐字符字体样式）；「添千分位」改经 `ToHundredths` 统一格式化为千分位并四舍五入保留两位小数（如 `12345.1` → `12,345.10`、`12345` → `12,345.00`、`12345.126` → `12,345.13`）。② 成功提示弹窗开关：通过 `C-00-Shared` 在 Agent-Evo「自定配置 → 交互弹窗」最右侧新增第 9 列「成功弹窗」（`PopupCatalog`/`DialogPopups`/`DialogSizeStore`），统一管理 Word 侧 10 项一键直达操作（「链接Excel」默认关闭，纯成功时静默并在状态栏显示摘要，任意校验/执行失败或部分刷新失败仍弹窗；「更新链接」默认开启，关闭后纯成功直接滚至变动处并触发 2.5 秒高亮；「去除空白」「全选表格」「表格格式」与数字格式 5 项默认关闭，开启后以通用提示框弹出结果摘要），修改草稿保存后即刻生效无需重启 WPS。

定向复测：`NumberFormatProbe` 64 项（覆盖新添千分位补零/进位/舍入、添加万字纯追加与混排字体保留）、`DialogSizesProbe --core` 203 项（覆盖 10 项 Word 成功弹窗开关默认态、草稿、保存热生效、父菜单折叠恢复、恢复全部默认、未来 ID 保留与非法 XML 回退）、`Feature099Probe` 2944 项（含 R-27 九列表头与四档字号缩放）、`TableFormatProbe` 59 项、`OneClickToolsProbe` 68 项、`ConfigureProbe` 121 项、`SourceLayoutProbe` 129 项及清单双签名与五载荷核对全部通过。未自动安装或连接真实 WPS；真实 WPS 安装 1.0.7 后现场核对「添千分位」「添加万字」、「链接Excel」默认静默/失败弹窗及在「交互弹窗」中开启成功弹窗仍列为现场验收。[重建摘要](<../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json>) · [G-14 日志](<../C-02-WordUpdater/AD-Temporary Space/build/runs/20e09a888e7d4b72843035112782fb0b/rebuild/G-14.log>) · [G-15 日志](<../C-02-WordUpdater/AD-Temporary Space/build/runs/bcfde90b2a39417e91e72505366282a2/validation/G-15.log>)

**第 4 轮 · 12 月 30 日 · WordUpdater 1.0.6 新增表格格式、数字格式、一键工具及功能区重构**

本机按当前源码重新打包，版本保持 1.0.6。联合完整构建 c94d138bcf9e4676ae1112f3bee051a1 的 18 项检查与独立收尾 ee41ae8d98d943efa2b2e77dc9266803 的 G-23 均通过。WordUpdater_Setup.exe 共 6,874,112 字节，SHA-256 为 2bddb8014bc9e9773afa497d61675e975c9d3e7c4c37c23c31fffcc227dfe5c0。离线页中的安装包与此文件逐字节一致。未安装或操作真实 WPS，未更新线上网站或 GitHub Release。

按 R-16 将 WordUpdater 从 1.0.5 递增至 1.0.6，与 Excel-Iterate 1.2.0、XyCabin 联合完整构建交付。运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`（选项 2 完整验证），北京时间 02:22:05 至 02:27:27，退出码 0：联合完整构建运行标识为 `704fca37725d4c4cabb4572bc167ecd8`，18 个构建关口全部无缓存通过（G-14 重建 43.6 秒，G-15 后台验证 38.1 秒共 28 项通过并保留既有前台待验收项，G-16 五载荷与内嵌资产通过）；独立收尾验证 G-23 运行标识为 `64440f11f0d943658c0992564f2479ac`，退出码 0。`AA-Program/WordUpdater_Setup.exe` 为 6666240 字节，SHA-256 为 `DD73F06E8C7D42B0FA53C5E3BD40B3207C05EF9C00DA0DEC78C55EC253BD7D82`。

变更：① 功能区重构：移除主选项卡原「反馈」分组，将「问题反馈」迁入 `Agent-Evo → 操作`（实验计划右侧，保留邮箱悬停标题与 QQ 邮箱跳转）；在 `WordUpdater → 扩展` 新增「关于作者」（跳转 `https://www.gyrsmsj.com`）；在「链接」分组新增「一键工具」（清洁定稿、去除空白），在「操作」分组新增「表格格式」（`splitButton` 拆分按钮）与「数字格式」（添千分位、乘以100、除以1万、添百分号、添加万字）。② 实现三栏可视化表格模板工作台（内置标准三线表、审计全框线表、紧凑附注表预设，支持从当前表格吸取样式、实时高 DPI 财务表预览、JSON 导入导出及单表/多表/全文批量套用）、选区数字格式智能换算（保护日期、编号与 LINK 域）、清洁定稿四步处理（可选同目录定稿前备份、断外部链接与表格公式数值化并保留页码/目录/交叉引用、接受修订关追踪、删批注、全文字色归黑底纹清空）及智能去除空白（保护英文词间单空格与域代码）。

定向复测：`NumberFormatProbe` 57 项、`TableFormatProbe` 59 项、`OneClickToolsProbe` 68 项、`ConfigureProbe` 121 项、`SourceLayoutProbe` 129 项、`Feature099Probe` 2850 项、`DialogSizesProbe --core` 93 项及清单双签名与五载荷核对全部通过。未自动安装或连接真实 WPS；真实 WPS 安装 1.0.6 后核对新菜单、表格模板应用、选区数字格式、清洁定稿与一次撤销能力仍列为现场验收。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [收尾验证摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/validate-run-summary.json>) · [G-14 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/704fca37725d4c4cabb4572bc167ecd8/rebuild/G-14.log>) · [G-15 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/704fca37725d4c4cabb4572bc167ecd8/rebuild/G-15.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/64440f11f0d943658c0992564f2479ac/closing/G-23.log>)

**第 5 轮 · 12 月 23 日 · WordUpdater 1.0.5 检查更新按版本显示秒级发布时间**

按 R-16 将 WordUpdater 从 1.0.4 递增至 1.0.5，与 Excel-Iterate 共用同一清单解析和窗口实现：最新版本读取秒级 `published_at`，当前版本按程序集版本匹配 `releases`，只有旧日期时保持原显示精度，未知时间不使用本机时钟伪造。共享探针同时修正 Excel 扩展组已有“关于作者”时的旧顺序断言，生产 Ribbon 未改。

联合完整构建运行标识为 `a424e37dfb0f4a34b423292ac9bb35fd`，18 个构建关口全部通过；G-14/G-15/G-16 通过，G-15 保留既有前台窗口验收项。独立 G-23 运行标识为 `99f847d34d7c4617849512e456b5b7f5`，退出码 0。最终 WordUpdater 与 Excel-Iterate 的 `UpdateCheckProbe` 均为 182 项通过，覆盖精确时间、逐版本匹配、旧清单回退、下载路由、重试和窗口边界。

`AA-Program/WordUpdater_Setup.exe` 为 5706240 字节，SHA-256 为 `AB9AECD4829D588308FDE2FECB9E097C3F4C6B435A096FC6B8BE7DE10FADE7DC`。未自动安装或连接真实 WPS；安装 1.0.5 后核对当前=最新、当前<最新、启动通知、红点与跳过版本，仍列为现场验收。[联合重建摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/last-run-summary.json>) · [G-14 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-14.log>) · [G-15 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/a424e37dfb0f4a34b423292ac9bb35fd/rebuild/G-15.log>) · [独立 G-23 日志](<../C-03-Website·Xycabin/AD-Temporary Space/build/runs/99f847d34d7c4617849512e456b5b7f5/closing/G-23.log>)

**第 6 轮 · 12 月 19 日 · WordUpdater 1.0.4 联合重建与验证**

以 `main` 的 `f14b5c7` 和两处本地构建修复运行 `C-03-Website·Xycabin/AA-Program/一键重建并打包.bat`，选项 2 完整验证。北京时间 22:06:49 至 22:13:33，退出码 0。联合重建标识 `a20fef0c9bff4483bba6cb1833a80240`，正式产物收尾标识 `fd5fe1a075ea4c2381d9887ec315d28d`。

G-14 重建、G-15 后台回归、G-16 五载荷和内嵌资产均通过。《WordUpdater_Setup.exe》为 5347840 字节，SHA-256 为 `42B7DDD8A06717A2428FB6BF9E7789574BFBD4AF9703988FC54C8C59BECF3A5A`。实际安装、前台窗口和真实 WPS 工作簿或文档操作另行验收。

[重建摘要](<../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json>) · [验证摘要](<../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json>) · G-16/G-23 历史日志未随当前工作区保留

**第 7 轮 · 12 月 18 日 · WordUpdater 1.0.4 取消功能区悬停说明浮窗**

按 R-16 递增 WordUpdater 至 1.0.4，同步 C2/C3 配置器与 B1 版本表。在 `C-02-WordUpdater` 目录运行 `AC-Original Code/rebuild.py --background --mode full` 与 `validate.py --background --mode full --site-html ...`，北京时间 11:34:23 至 11:35:46，两步退出码均为 0。G-14 重建（49.3 秒）与 G-15 后台验证（32.7 秒，含未执行项）均通过，运行标识为 `d9e719e8fd91482db2ed302c1518ba7f`、`4ca6dddd94754b78bd03ed0fd0315f05`。`AA-Program/WordUpdater_Setup.exe` 为 5217280 字节，SHA-256 为 `73F921DDCEA4A859214FF7D49D2C154085FDD546EFFE0F967F06AEA4A2B0E22A`。变更同 Excel-Iterate 1.1.0：C2 配置器删除全部悬停说明，仅「问题反馈」保留邮箱标题。未安装、未连接用户 WPS，现场验收待办。[重建摘要](../C-02-WordUpdater/AD-Temporary Space/build/rebuild-run-summary.json) · [验证摘要](../C-02-WordUpdater/AD-Temporary Space/build/validate-run-summary.json)

**第 8 轮 · 12 月 17 日 · WordUpdater 1.0.3 PDF 添加水印设置与预览及输出设置卡片**

因公共实现 `C-00-Shared` 变化按 R-16／R-17 同步重建（WordUpdater 1.0.2 递增至 1.0.3）。以完整模式运行 Word 重建与验证链，北京时间 17:00:27 至 17:01:56，退出码 0。G-14 重建（50.3 秒）与 G-15 后台验证（38.3 秒）均通过，验证运行标识 `bc9ab42e108b4c67ab3181eb9da79cf7`。`AA-Program/WordUpdater_Setup.exe` 为 5215744 字节，SHA-256 为 `8dae6a06a85ed8094219cd42afdb5aeddd8bd625eec6ea4f1a2081eb921a55ba`。变更同 Excel-Iterate 1.0.6 的 PDF 工具改动。未安装、未连接用户 WPS，现场验收待办。构建日志（历史文件未随当前工作区保留）

**第 9 轮 · 12 月 16 日 · WordUpdater 1.0.2 消除 PDF 转换黑框终端与修复打开输出目录拒绝访问**

基于 `main` 的 `e6c07ea` 与本地修改（按 R-16 递增三段版本至 1.0.2）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 17:14:01 至 17:16:20，退出码 0。G-14 重建（94.1 秒）与 G-15 后台验证（44.5 秒）均通过，运行标识分别为 `cb747d1fad6a494abe41fd72474f292d` 和 `db6fbc2bec3d404da3682cbd08d9e2dd`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 根治两项实机问题：`PdfWorker.exe` 改以无窗口 `/target:winexe`（GUI 子系统）编译并在 WPS 拦截子进程时跳过 `UseShellExecute` 直接静默回落隔离 `AppDomain`，彻底消除转换弹出黑框终端；「打开输出目录」改为优先调用 `SHParseDisplayName` + `SHOpenFolderAndSelectItems`（`shell32.dll`）与进程外 `Shell.Application` COM 直接通知资源管理器，避免 WPS 内点击报拒绝访问。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式（含 GUI 子系统 PE 校验与 PIDL 路径解析）、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放 1511 项 0 失败（跳过 1 项遮挡截图）。`AA-Program/WordUpdater_Setup.exe` 为 5201408 字节，SHA-256 为 `314ff4691d7d6df76aa575d8088557fe4a15a5fdd1a37373fd3666172a87dc0b`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 下无黑框转换与打开输出目录待现场验收。BAT、重建/验证摘要、G-15 与定向探针历史文件未随当前工作区保留

**第 10 轮 · 12 月 16 日 · WordUpdater 1.0.1 PDF 交互精简、更新提醒自动化与三段版本规则**

基于 `main` 的 `e6c07ea` 与本地修改（升级至三段版本 1.0.1，同步修订 R-05/R-16 为全局三段格式与逢 9 进 1 递增规则）。以完整模式运行 `C-02-WordUpdater/AA-Program/一键重建并打包.bat --mode full`，北京时间 16:35:07 至 16:36:33，退出码 0。G-14 重建（52.6 秒）与 G-15 后台验证（33.7 秒）均通过，运行标识分别为 `71c8df20c7564a1cb61aa1167ee5c612` 和 `a4b00bfb8f9a47ccafd395205c328235`。后台实际执行 25 项，无缓存复用，29 个末级功能归档、18 个登记窗口、清单双签名与五份载荷核对通过。

与 Excel-Iterate 共用 `C-00-Shared` 升级：PDF 工具去除顶部与统计冗余小字及页签下方灰白条纹，将「包含子文件夹」改为居中对齐的胶囊滑动开关，并在「本次输出目录」右侧新增资源管理器「浏览…」按钮（留空默认处理时选目录）。检查更新默认勾选启动时自动检查，发现新版本通过独立 STA 托管的 Windows 右下角气泡、功能区红点角标与「跳过此版本」提醒，界面与安装器统一显示三段版本 1.0.1。定向复测全部通过：`UpdateCheckProbe` 178 项、`PdfToolsProbe` 完整模式、`PdfWorkerHostProbe` 10 项、`PdfCurrentDocumentProbe` 离线 9 项、`UiPreviewProbe` 四档缩放（100%/125%/150%/200%）1512 项 0 失败 0 跳过，截图视觉核查通过。`AA-Program/WordUpdater_Setup.exe` 为 5199872 字节，SHA-256 为 `12b2478f3066504ae242ed4e9b686f4bbc4259c6472c27850778e5a6e5ff6991`。未自动安装、未连接用户 WPS、未推送或更新 Release；本机缺少 Node.js 故未运行 `audio_probe`/`download_probe`，真实 WPS 通知、红点角标、PDF 浏览目录与安装器待现场验收。BAT、重建/验证摘要、G-15 与定向探针历史文件未随当前工作区保留

# 四. XyCabin 项目档案

## 1. 定位、关系与源码地图

网站介绍两个加载项，提供指南/版本/下载、开发流程、反馈与音乐；邮件/网盘需要网络。HTML内嵌CSS、JS、SVG、MP3和下载指引PNG，无CDN、外部字体、fetch邻近文件依赖。AA-Program/XyCabin.html独立网页含两EXE；两DLL资源是同一无EXE快照。Website不是第三个WPS加载项，不产第三份EXE。

| 当前源码                                         | 职责                            |
| -------------------------------------------- | ----------------------------- |
| AA-Program/C3-XycabinSite_Configure.py       | 品牌、基础文案与指南、版本、颜色、声音和下载配置      |
| AC-Original Code/src/site_core.py、site_template.html | 校验、序列化、内置案例补充、轻量离线媒体与单页布局           |
| AC-Original Code/src/site_template.html、site_favicon.ico、site_app.js、site_admin.js、site_session.js、xyserver/site_startup.py | FinAxis 三款图标、主页设置、会话同步、旧品牌映射、侧栏首项和页脚菜单 |
| AC-Original Code/src/site_gate.js、site_auth.js、xyserver/site_gate.py | 登录与游客入口、个人头像、登录页与首页的连续 Canvas 背景 |
| AC-Original Code/src/xyserver/password_policy.py、mail_verification.py、views.py、site_auth.js | 新密码规则、邮箱验证码预校验与提交核销、首次激活和个人设置 |
| AC-Original Code/src/site_session.js、site_shared.js | 会话及音乐同步、跨标签变更通知、资料库与后台共用的授权标记及规则控件 |
| AC-Original Code/src/xyserver/services.py、site_startup.py、migrations/0025_audit_target_action.py | 首页批量读取设置和编辑记录，缓存静态教程清单与无用户模板，按请求计算可见范围 |
| AC-Original Code/src/xyserver/site_bundles.py、site_lazy.js、views.py、urls.py | 进入主站后按快照生成可缓存主脚本和样式，管理、资料库与发票、菜谱、地图按需载入。保留内联回退 |
| AC-Original Code/src/tools/home_perf_probe.py、online_assets.py、session_probe.js、xyserver/test_performance.py、test_bundles.py | 隔离性能采样、分包清单、会话、查询及缓存边界回归 |
| AC-Original Code/src/xyserver/services.py、views.py、urls.py、test_config_backups.py | 超管配置快照、半月留存、下载、差异预览、恢复及账号头像权限回归 |
| AC-Original Code/src/xyserver/server_files.py、resource_index.py、test_server_files.py、site_admin.js、site_api.js | 超管分类索引、旧包删除、会话校验、隔离区及受控预览下载 |
| AC-Original Code/src/xyserver/file_attachments.py、test_file_attachments.py、site_shared.js | 资料附件、文件菜单、授权预览与打包 |
| AC-Original Code/src/tools/publish_addins.py、xyserver/addin_protocol.py、addin_publish.py、test_addin_publish.py | Word 和 Excel 的本地交付校验、签名发布、版本与设备审计 |
| AC-Original Code/src/xyserver/release_assets.py、test_resource_index.py、site_downloads.js | 资源附件版本、历史授权和索引回归 |
| AC-Original Code/src/tools/desk_release.py、deploy/desk_probe.py、desk_enroll.py、deploy/server_files_service.py、deploy/server_files_setup.sh.in | 网站 ops 包、只读复验、独立文件服务与初始化模板 |
| AC-Original Code/src/xyserver/test_community.py | 游客与下载权限、访问去重、头像、网址投稿与审核测试 |
| AC-Original Code/src/site_app.js、site_motion.js、site_style.css | 站内路由、首页动效与版本时间线、表格列宽、案例演示和侧栏联动 |
| AC-Original Code/src/site_invoices.js、xyserver/invoice_columns.py | 发票上传、规则、管理、表头筛选及授权工作簿 |
| AC-Original Code/src/xyserver/site_delivery.py、file_offload.py、middleware.py | 安装包按偏移读取、音视频分段及可选的 Nginx 内部分发 |
| AC-Original Code/src/run_server.py、xyserver/runtime_workers.py、invoice_jobs.py、recycle.py | Web 线程、发票和清理进程的启动、退出与恢复 |
| AC-Original Code/src/tools/site_release.py、tools/deploy | 离线预览核验、六份在线资源、归档与分版本发布清单 |
| AC-Original Code/src/tools/lighthouse_release.py、lighthouse_ssh.py、deploy/ssh_receiver.py | 本机校验发布包、独立 SSH 传输与服务器受限入口 |
| AC-Original Code/src/tools/ops_ssh.py、ops_enroll.py、deploy/ops_controller.py、catalog_release.py、deploy/catalog_0026.py | 运维身份校验、数据库备份、迁移发布及独立复验 |
| AC-Original Code/src/xyserver/migrations/0026_category_navigation_remove_resource_groups.py、catalog_library.py、learning.py | 增加分类顶栏开关，移除旧分组表与外键，资料库按字段预览分组 |
| AC-Original Code/src/site_projects.js、site_projects.css、xyserver/project_api.py、project_graph.py、project_jobs.py、project_agents.py、project_files.py | A-1 项目集成管理、个人导图、依赖调度、模型调用与附件提取。表结构见 migrations/0027_project_map.py 与 0028_project_files_and_order.py，模型预设见 0029_project_model_presets.py，内测授权见 0030_user_project_access.py |
| AC-Original Code/src/xyserver/project_expenses.py、expense_spec.py、expense_worker.py、project_store.py | 审计任务参数、私有原件、隔离执行与 DeepSeek 辅助分类或定位、成果打包 |
| AC-Original Code/src/xyserver/expense_book.py、expense_batch.py、expense_ledger.py、expense_notes.py、expense_paper.py、expense_reports.py、expense_rules.py | 多公司管理费用归类、底稿与过程表核对、差异追踪和规则模板 |
| AC-Original Code/src/xyserver/expense_word.py、test_project_expenses.py | 按科目和年度定位 Notes 披露区，生成含 Excel 链接的 Word 附注并验证两段工作流 |
| AC-Original Code/src/xyserver/device_login.py、views.py、site_auth.js、xyserver/test_device_login.py | 超级管理员新设备邮件验证、浏览器信任和登录回归 |
| AC-Original Code/src/site_learning.js、site_admin.js、xyserver/folder_rules.py | 资料库与管理后台交互、规则文件夹命名校验与嵌套层级优先级 |
| AC-Original Code/src/site_admin.js、site_admin.css、xyserver/authority.py、console.py、account_excel.py | 后台授权、账号回收、模板、批量预览及 Excel |
| AC-Original Code/src/xyserver/invoice_columns.py、test_invoice_columns.py | 总览表头字段白名单、条件组合、跨页计数、明细与统计 Excel 导出及权限测试 |
| AC-Original Code/src/site_projects.js、xyserver/project_templates.py、xyserver/migrations/0032_project_templates.py、xyserver/invoice_bridge.py、xyserver/invoice_pdf.py | 导图模板三模式与回收审批、参考附件包独立克隆、发票通道与补充附件桥接、合并 PDF 隔离子进程与 ZIP 回落 |
| AC-Original Code/src/xyserver/invoice_policy.py、invoice_api.py、invoice_ocr.py、invoice_jobs.py、folder_export.py | 目录授权、直接发布、识别验真、复验和 Excel 导出。批量导出默认标准明细式，仍可选层级分组式。数据表由 0024_invoice_center 建立 |
| AC-Original Code/src/site_visits.js、xyserver/visits.py、xyserver/migrations/0023_admin_console.py | 访问汇总、短时去重、容量限制与数据迁移 |
| AC-Original Code/src/site_daily.js、site_daily.css、xyserver/daily.py | 今日小站、天气预报与运势资料 |
| AC-Original Code/src/site_fortune.js、site_fortune.css、xyserver/almanac.py、life.py、life_scenes.py | 运势弹窗、周期解读、人生旅程与账号档案 |
| AB-Graphic/daily-v1.zip | 200 张菜谱成品示意图和 5 张备用天气壁纸，进入主站后由 /media/daily-v1/ 按需提供 WebP。菜谱首列编号对应 dish-000.webp 至 dish-199.webp |
| AB-Graphic/weather-v2.zip | 旧版当地天气七种风景包，保留兼容回退。进入主站后由 /media/weather-v2/ 按需加载 |
| AB-Graphic/weather-v3.zip | 当地天气 4 时段（清晨/白天/傍晚/夜晚）× 7 天气（晴/多云/阴/雾/雨/雷暴/雪）共 28 组动漫壁纸包，含 1920×1080 与 900×1600 竖屏共 56 张 WebP。进入主站后由 /media/weather-v3/ 按需预解码加载 |
| AB-Graphic/atlas-v1.zip | 云赴一城按需加载的照片、城区路网与来源标注。署名与授权链接见包内 credits.json、sources.txt |
| AC-Original Code/src/site_audio.js、site_downloads.js | 音频状态机、下载解码/菜单/弹窗              |
| AC-Original Code/src/assets/tranquility.mp3、unblock-guide.png | 必需项目内音乐片段与下载提示图，普通重建不依赖开发机原文件 |
| AC-Original Code/rebuild.py、src/delivery.py、build_cache.py | 固定快照、两包暂存、联合验证/事务发布/回滚、内容缓存   |
| AC-Original Code/validate.py、src/tools       | 前端、目录/文档、资源、事务、无旧build集成与清理探针 |

三个输出区统一AA-Program（唯一HTML、配置与批处理）、AB-Graphic（当前PNG与图标）；文档统一在C-04-Devlog维护；AD-Temporary Space/build 留工具、收据与证据。两加载项不保留网站模板副本；相关输入路径按脚本位置计算。

## 2. 携带源码复现

完整交付带三个同级项目、根目录 verify_shared.py、两加载项 lib、公开 signing.json 和项目内资产。正式签名使用本机已配置的固定证书及私钥，证书缺失时从本机 PFX 导入。仅重建单加载项也带完整 Website。环境：Windows、可执行Python≥3.10、Node.js、.NET Framework4.8/C#5。先实际--version核解释器，子进程参数列表/UTF-8；普通构建不需网络或FFmpeg。

预览运行 `python "AC-Original Code/src/site_core.py"`，只改HTML；仅使用成功交付记录中版本/大小/摘要匹配的包，无记录或变更时默认下载不可用。不要手改生成HTML或把配置器移出固定目录。

联合交付直接运行本项目AA-Program批处理：1增量、2完整（均--background），或 `python "AC-Original Code/rebuild.py" --background --mode full`，不必先跑两单项目批处理。随后 `python "AC-Original Code/validate.py" --background` 只核对正式产物，默认共 19 个 G，两个产品业务回归各执行一次；机制自检另用 `python "AC-Original Code/validate.py" --background --developer-checks`，独立摘要保存到 development-run-summary.json。后台子进程统一无控制台、关闭默认输入，焦点切换只读记录于本轮日志；回填审计后 `python "AC-Original Code/src/tools/layout_probe.py" --strict-evidence`核引用。安装、真实file下载/播放、WPS点击单列验收。

## 3. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

线上 FinAxis 使用腾讯云上海实例，生产短目录 src，SQLite，服务为 auditcabin.service。当前站点通过 cabinops 的 ops-v1 发布并复验，现网数据库已迁移至 0032_project_templates。保留 site-v2 与独立文件服务。文件入口仅允许在 /data/auditcabin-files 内整理，详见 [B2 第四章第 10 节](B2-DevExperience.md#10-服务器文件盘点和专用整理区)。线上基线见[发布回执](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/ssh-deploy-r51b.log>)与[公网检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/production.json>)。

| 生产基线字段 | 已核验值 |
| --- | --- |
| 当前网站版本 | 20270101-ops-templates-invoices-r51b |
| 线上原包 SHA-256 | f1f2415d1793c3317a101362df99c037222c1f4a2f226f61b7a4ab41379cd9ba |
| 生产网页 SHA-256 | 19950601b32e00dc71df8750c97d29e537718fef8880f55fd7a9856d8fab4d08 |

[B2 第四章第 5 节](B2-DevExperience.md#5-自动化发布规范)按这三项字段名读取数据。每次确认上线后保留表格结构，同时更新三项值、回执和检查链接。

#### b. 【目标与验收】

线上 WordUpdater 1.0.8 与 Excel-Iterate 1.2.2 已通过签名清单和公开更新入口复验。顶栏和页脚的三款品牌图标持续流光，尊重减少动态效果。访问明细只允许超级管理员查看超级管理员记录，历史无编号记录按用户名匹配。公开访问汇总沿用原口径。项目集成管理（内测中）默认对管理员开放，超管可在用户信息管理中单独授权普通用户。发票批量导出默认使用标准明细式，关联附件不重复计入价税合计和不含税金额。导图支持连线、模型预设、思考与输出设置、八种格式文件处理。普通任务统一收取附件、任务要求、服务商、模型 ID 和密钥。管理费用可在一个节点打包完成，或按底稿、Notes 和 Word 分步执行，不要求上传规则模板。分类建议附依据并标出重点复核项。逐公司、逐年度勾稽，差异在底稿列明，Word 金额链接到对应过程表。保留旧导图的服务器处理方式。保留新设备登录验证、个人导图隔离、资源权限、资料附件与发票管理。每日配置备份定于北京时间 00:05，留存与恢复见 B2 第四章第 9 节。

导图工具栏原「审计工作流」位置改为「模板管理」（保留后台任务执行），导图模板分为可编辑共享、不可编辑共享与隐私三种模式，支持独立保存节点参考附件（单模板 100 MiB，排除密钥与执行结果）；彻底删除必须经超级管理员同意且绝不自动过期清理，管理页面回收站模板审批区与待审徽标仅超管可见可用。原 4 个导图预设已迁移为内置不可编辑共享模板，空白导图保留固定入口，新建导图按空白、共享、我的隐私分组加载。发票通道附件与文件库 ⋮→添加附件补充附件在两个方向的下拉列表统一合并、文件库自动折叠到主发票下、搜索自动展开、删除主发票级联移入关联发票附件、打包与合并下载自动带入，附件数计入统计与明细导出且金额不重复合计。发票总览与异常视图操作列整合为「详情与编辑」（纯只读为「详情」），我的发票新增只读「详情」，弹窗内提供合并下载与仅下载主文件原件入口；行内「原件」改为「下载」，按主文件、发票通道附件、补充附件顺序合并 PDF（图片转页），无附件原样下载，含不可转格式时自动回落 ZIP。PDFium 合并在 invoice_pdf.py merge 独立隔离子进程执行，不载入 Web 进程。

#### c. 【执行规范】

用 [publish_addins.py](<../C-03-Website·Xycabin/AC-Original Code/src/tools/publish_addins.py>) 独立发布加载项。新安装包上架前应核对 C1、C2、C3 和 B1 交付记录。当前 main 的加载项版本早于线上，不得据此覆盖现网。线上加载项在架版本为 WordUpdater 1.0.8 与 Excel-Iterate 1.2.2；本机 AA-Program/XyCabin.html 仍内嵌 Excel-Iterate 1.2.0 与 WordUpdater 1.0.6。网站在线更新只对线上网页相应片段打增量补丁并保持 site-data、installer-assets 与两份在架 EXE 不变；离线独立页快照构建时回填已核准的安装包区。当前设备缺少四份原始素材包，测试沿用归档样本。仅按明确要求执行网站联合打包选项 2。

#### d. 【起手动作】

按 [B2 第四章第 5 节自动化发布规范](B2-DevExperience.md#5-自动化发布规范)执行。按现场版本类型选用对应的设备密钥和当前原包完成只读预检，已授权设备按本轮更新需求冻结基线、开发、验收，在收到部署指令后使用 SSH 发布。普通入口与兼容入口均验收后登记生产状态。main 已按发布顺序纳入 r48 发票纠错（4eacb2a）、r49 设备登录（5486648）与 r50 统一任务节点；本地工作区网站源码在其上叠加 r51b 的 7 项界面与功能更新并与线上 r51b 已发布文件一致，迁移终点为 0032_project_templates。后续发布使用新版起止探针与当前 B1 三项基线字段，勿沿用只覆盖到 0031 的旧探针。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 1 月 1 日 · 导图模板三模式与发票附件/详情/合并下载一体化（r51b 已上线）**

[r50 基线只读复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/post-rollback-r50-verify.log>)与[修改前基线 372 项回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/suite-before.log>)通过，[冻结前文件哈希清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/baseline-sha.json>)留档。[隔离构建与站点探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/prepare-r51b.log>)、[最终全量 385 项 Django 回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/suite-r51b.log>)（372 项原有 + 13 项新增）、[发票桥接与 PDF 子进程专项回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/slice-r51b.log>)、[Chrome 与 Edge 双浏览器全套验收](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/browser-r51b.log>)（含 390/360px 窄屏触屏、5 页合并 PDF 与 ZIP 回落精确页数复核）和[迁移/回滚/重复发布/后续写入演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/rehearsal-r51b.log>)通过。截图覆盖[模板管理回收审批](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/shots/chrome-templates-recycle-pending.png>)、[超管回收站模板审批区](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/shots/chrome-admin-recycle-templates.png>)、[详情与编辑弹窗](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/shots/chrome-detail-and-edit-modal.png>)、[两类附件合并下拉](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/shots/chrome-invoice-overview-dropdown.png>)与[移动端模板管理](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/shots/chrome-mobile-templates.png>)。测试只用隔离账号与合成票据，未上传真实企业账簿或调用付费模型。

工具栏移除「审计工作流」按钮与弹窗并原位改为「模板管理」（含超管待审申请徽标），另存为模板同时进入导图选项菜单与模板管理弹窗；新建导图按空白导图、共享模板、我的隐私模板动态分组。模板支持 shared_edit、shared_locked、private 三种模式及权限矩阵，勾选参考附件后独立复制到模板专属存储并在新建导图时克隆重映射（始终排除密钥与执行结果）。原有 4 个预设经 0032 迁移为 owner 为空的内置 shared_locked 模板。彻底删除不设自动过期字段，须经超管同意、驳回并恢复或仅驳回；管理页面回收站模板区仅超管展示且非超管接口一律拒绝。发票侧实现通道附件与文件库补充附件双向合并、折叠附着、搜索自动展开、级联入回收站与级联归档，补充附件增删改实时同步回文件库并计入统计与两类 Excel 导出（金额不重复合计）。总览与异常视图整合为详情与编辑/详情，我的发票新增只读详情（后端同步放行本人票据只读详情）；行内下载与弹窗主下载按顺序合并 PDF，不可转格式或合并异常回落 ZIP。

[候选包服务器只读预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/check-candidate-r51b.log>)、[正式包固化](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/release-r51b.log>)、[三处归档与清单一致性核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/archive-check-r51b.log>)和[正式包服务器只读预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/check-release-r51b.log>)通过，确认 20270101-ops-templates-invoices-r51b.json 共 223258 字节，SHA-256 为 f1f2415d1793c3317a101362df99c037222c1f4a2f226f61b7a4ab41379cd9ba。首次 r51 尝试在停服后探针 after 阶段因直接 import pypdfium2 未命中内置 xyserver/_pdfium20 路径被安全拦截并自动恢复 r50 文件与数据库快照（[回滚后 r50 完整复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/post-rollback-r50-verify.log>)）；随后按项目惯例将合并放入 invoice_pdf.py merge 的 -I -B 独立限资源子进程并在 before 阶段前置验证子进程引擎，改用新版本名 r51b 后一次发布成功。[腾讯云发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/ssh-deploy-r51b.log>)于北京时间 1 月 1 日 21:33 完成，备份在 /var/backups/auditcabin-20270101-ops-templates-invoices-r51b/。迁移终点为 0032_project_templates，4 个内置预设播种校验通过且迁移前后受保护业务表字节完全一致，生产网页 SHA-256 为 19950601b32e00dc71df8750c97d29e537718fef8880f55fd7a9856d8fab4d08。

[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/verify-r51b.log>)、[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/status-final-r51b.log>)、[公网入口与六份分包核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/production.json>)、[公网加载项清单核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/addins-public-check.log>)、[Chrome/Edge 公网游客实测](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/public-browser.log>)和[发布回执与范围总核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/post-check.log>)通过（发布范围清单见[scope.json](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/scope.json>)）。普通入口与兼容入口均 HTTP 200，游客访问导图、模板与规则接口均为 401，六份分包公网摘要与服务器回执一致，加载项公开清单仍为 Word 1.0.8 与 Excel 1.2.2；受保护 site-data 与 installer-assets 未变，未重打正式 AA-Program 离线页，未更新加载项或 GitHub Release，未在生产写入测试业务记录。已登录四类账号交互在本地隔离环境双浏览器验收。

**第 2 轮 · 1 月 1 日 · 统一任务节点与多公司管理费用工作流（r50 已上线）**

[源码与发布补丁对照](<../C-03-Website·Xycabin/AD-Temporary Space/build/main-integrate-50/source-check.log>)覆盖 r48、r49、r50 三版。[旧候选预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-48/check-candidate.log>)发现现网已升版，未执行覆盖。[独立复验 r49](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/baseline.log>)并[冻结源码](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/baseline-sha.json>)，在 r49 上[隔离构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/prepare.log>)本轮改动。保留线上 r48 的发票纠错与 r49 的设备管理、登录及访问记录。[合并前的 348 项回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-48/suite.log>)、[合并现网后的 372 项回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/suite.log>)、[隔离依赖](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/offline-worker.log>)、[账号权限与导出](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/access.log>)和[统一节点交互](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/browser.log>)通过。Chrome、Edge 覆盖[混合附件](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/shots/chrome-files.png>)、[模型设置](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/shots/chrome-settings.png>)和[执行结果](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/shots/chrome-result.png>)。

[DeepSeek Flash 实测汇总](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/live-aggregate.log>)来自本机隔离网站的四组成功工作流。无特殊口径时分类与样本相符 300/328，Notes 匹配 112/117。提示词补充五项企业口径后，单节点与三节点均匹配 328/328、117/117 和 Word 64/64 个文本节点。另以四家模拟公司验证年度换列、不同区域、正负差异逐户留存及 160 个链接域。真实样本核验域代码和缓存金额。[桌面 WPS 复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/word50.log>)在四家模拟公司的临时副本中将第一处缓存金额改错，分别在源表打开及初始关闭时刷新，160 个链接域两轮均通过。C 公司首次遇到进程连接中断，单独重试成功。未将企业样本及模型密钥写入 Git。

[候选预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/check-candidate.log>)和[故障恢复演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/rehearsal.log>)通过。[正式构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/release.log>)、[归档比对](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/archive-check.log>)和[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/check-release.log>)确认 20270101-ops-workflow-r50.json 共 188731 字节，SHA-256 为 7c7387641dd9a03c40838018e9dfb4d7a7d38cfe254c53d7dd0724cea520c61c。[腾讯云发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/ssh-deploy.log>)于北京时间 1 月 1 日 15:28 完成，备份在 /var/backups/auditcabin-20270101-ops-workflow-r50/。保持 0031_addin_devices，生产网页 SHA-256 为 88d20c50fd87b39c10a9ab325ebc0b69281962a5e8a8dc959ff5f1e1d7f47abf。

[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/verify.log>)在腾讯云使用两家模拟公司核验 80 个链接域，未调用付费模型或写入业务记录。[两入口及六份资源](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/production.json>)、[浏览器](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/public-browser.log>)、[加载项清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/addins-check.log>)、[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/status-final.log>)和[发布对照](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/post-check.log>)通过。访问两入口均返回 HTTP 200，游客读取项目返回 401。保留现网站点数据、附件及安装包，未重打 AA-Program 离线网页，未更新 GitHub Release。

**第 3 轮 · 1 月 1 日 · 多公司管理费用、逐户核对及 Word 链接报告（r47 已上线）**

[复验 r46](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/baseline.log>)并冻结基线。[隔离构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/prepare.log>)、[338 项 Django 回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/suite.log>)、[两阶段接口实测](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/roundtrip.log>)和[浏览器验收](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/browser.log>)通过。[录入面板](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/shots/chrome-start.png>)可分别上传序时账、底稿、各自过程表和可选规则。[差异复核](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/shots/chrome-review.png>)按公司列示相反方向的差额，确认后继续。[移动端下载](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/shots/edge-result.png>)可同时取得链接源与报告。[模拟 DeepSeek](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/shots/edge-review-ai.png>)只使用本地响应，未提交真实密钥或产生本轮 API 费用。

原始样本仅在本机测试。按 1 至 10 月口径匹配 328 笔分录、117 个 Notes 单元格和 8 个零值 Check。四家公司模拟数据包含年度列调换、不同起始行与两笔方向相反的差额。[批量测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/capacity.log>)使用 32 家虚拟主体、128 个零值 Check 和 1,280 个链接域。[WPS 更新域](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/word-allopen-A.log>)在临时样本中改错一个缓存金额后刷新全部 40 个域。[成果与回执对照](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/post-check.log>)核对配对、清单、受保护数据和安装包。未上传用户账簿至生产环境。

首次预检发现依赖来自站点内置 wheel，原站[复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/precheck-receipt.log>)后改为按既有版本加载。[隔离依赖测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/offline-worker.log>)、[候选包](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/candidate.log>)、[服务器只读预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/check-candidate.log>)和[发布演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/rehearsal.log>)通过，覆盖失败恢复、重复发布拒绝与后续写入保全。[正式包](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/release.log>) 20270101-ops-expenses-r47 共 301,598 字节，SHA-256 为 1d7d755e76ca1ad5a7c17b5abf4fb95ae59dc0c93579b5b257efc1cb38e0be47。[归档一致性](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/archive-check.log>)及[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/check.log>)通过。北京时间 2027 年 1 月 1 日 09:51 [备份并上线](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/ssh-deploy.log>)，备份目录为 /var/backups/auditcabin-20270101-ops-expenses-r47/。生产网页 SHA-256 为 7d74fe490bd08651501db7bfd1caf7f7d3bb88ed3074d1200616fcc894a33f40。沿用 0030，无数据库迁移。

[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/verify.log>)在腾讯云用两家虚拟主体核对两年金额及 80 个链接域，未创建业务记录。[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/status-final.log>)正常。[普通与兼容入口](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/production.json>)均为 HTTP 200，[公网验收](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/public-check.log>)核对六份资源，游客访问导图与规则模板均为 401。[Chrome、Edge 公网游客](<../C-03-Website·Xycabin/AD-Temporary Space/build/expenses-47/public-browser.log>)保留内测授权提示。已登录的上传与确认界面在本地隔离账号验收。

**第 4 轮 · 1 月 1 日 · 项目内测授权与发票标准明细导出（r46 已上线）**

[原包复验 r45](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/baseline.log>)后冻结基线。[隔离构建与前端探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/prepare.log>)、[328 项 Django 回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/suite.log>)及[Chrome、Edge 四类身份和导出流程](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/browser.log>)通过。超管可以[单独授权普通用户](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/shots/chrome-grant.png>)，撤权后中断在运行的导图并关闭工作台，已有文件和导图保留。[两款浏览器导出文件与样表对照](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/export-check.log>)核对 21 列、筛选、冻结、合计和两组主票与附件。测试仅使用隔离账号和合成发票，未修改线上用户和业务数据。线上未新增工作流节点。

[候选包](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/candidate.log>)经[服务器预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/check-candidate.log>)和[隔离演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/rehearse.log>)验证迁移成功、故障恢复、重复拒绝和后续写入保护。[正式包](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/release.log>) 20270101-ops-projects-r46 共 69,103 字节，SHA-256 为 5c7e779576d754b817d9ccb995a31095ebe908d1319bb268b263ca26c08340b6。[归档一致性](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/archive-check.log>)与[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/check-release.log>)通过。北京时间 2027 年 1 月 1 日 02:02 [发布成功](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/ssh-deploy.log>)，原文件与 SQLite 备份在 /var/backups/auditcabin-20270101-ops-projects-r46/。仅迁移 0030，原账号、站点设置、邮件、资料、发票、导图和附件校验一致。

[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/verify.log>)确认生产网页 SHA-256 为 ccd6d0670cc059f91761630e98fc7125b74e4dfd83e42ce62dc4b618b1ec6841，[服务正常](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/status-final.log>)。[正式与兼容入口](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/public-check.log>)均返回 200，[六份分包](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/production.json>)摘要与服务器一致。[Chrome 桌面和 Edge 移动视口](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/public-browser.log>)验证游客点击与直达均弹出指定提示，未请求私人导图，游客直接读取导图接口返回 401。管理员授权和导出在本地验收，公网保留两款加载项原版本。

**第 5 轮 · 12 月 30 日 · 访问明细、品牌常驻动画与加载项签名发布（r45 已上线）**

[复验 r44](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/baseline.log>)并冻结源码。本轮仅在访问明细屏蔽超管，公开图表及其他权限不变。顶栏和页脚三款图标常驻流光。[隔离站点探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/prepare.log>)、[324 项 Django 测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/suite.log>)、[Chrome 与 Edge 双角色和三图标测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/browser.log>)通过。覆盖跨标签、键盘、触屏宽度与减少动态效果。[本地签名回环](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/roundtrip.log>)用临时设备和数据库逐字节核对两份安装包。线上未登录管理员页面，使用签名接口、服务器复验和游客浏览器验收。

[候选包](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/candidate.log>)、[只读预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/check-candidate.log>)、[隔离演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/rehearse.log>)验证无待执行迁移、故障恢复、重复拒绝及后续写入保护。[正式包](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/release.log>) 20261230-ops-addins-r45 共 42,046 字节，SHA-256 为 ae3b829b89a593586741498ced61720f7286f951f70ec4814f0e36f41f9c90d0。[归档](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/archive-check.log>)与[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/check-release.log>)通过。北京时间 20:44 [发布成功](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/ssh-deploy.log>)，备份目录 /var/backups/auditcabin-20261230-ops-addins-r45。[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/verify.log>)确认网页摘要 29c8f2bdb06f76b30901ea18c2cdb9d9c3bf8de7600398ef39358a1d73a262f5。

[发布预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/dry-run.log>)后[自动上传](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/upload.log>) WordUpdater 1.0.7（20:45:03）和 Excel-Iterate 1.2.1（20:45:06）。[服务器复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/verify-addins.log>)确认文件实际 SHA-256、超管归属和设备审计。[附件与三个更新接口](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/published.json>)核对分行说明、时间和各三版，原两版均保留。[同版本复查](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/skip.log>)均跳过。[公网两个入口和六份分包](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/production.json>)、[Chrome 桌面与 Edge 窄屏兼容入口](<../C-03-Website·Xycabin/AD-Temporary Space/build/addins-45/public-browser.log>)通过。本地离线页和打包脚本未改。

**第 6 轮 · 12 月 30 日 · 模型参数、预设与导图四向连线（r44 已上线）**

[复验 r43b](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/baseline.log>)后冻结源码。r44 覆盖 7 家服务商 29 个内置模型 ID，支持检索、自定义输入、文档链接、思考强度和输出上限。个人导图和原结果未改写。加号支持点击建点和拖动连线，重叠处列出起止点。已完成[独立页及站点探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/prepare.log>)、[317 项 Django 测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/suite.log>)、[Chrome 和 Edge 隔离交互及触屏模拟](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/browser.log>)、[侧栏与附件回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/rail.log>)和[安装包、六份分包及本地页面核验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/sync.log>)。模型响应使用隔离样本，未使用生产密钥。图示见[模型设置](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/shots/chrome-settings.png>)、[节点加号](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/shots/edge-ports.png>)和[重叠连线](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/shots/edge-overlap.png>)。

[候选包](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/candidate.log>)和[腾讯云只读预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/check-candidate.log>)通过。[演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/rehearse.log>)核对单项迁移、故障恢复、重复拒绝与后续写入保护。[正式包](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/release.log>) 130,441 字节，SHA-256 为 23cf5a3316dedb9318e5b7feb5a55ba3a0f60765e7697838442e68b83bebca8b。[归档](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/archive-check.log>)及[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/check-release.log>)确认与候选一致。[发布回执](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/ssh-deploy.log>)记录服务器备份目录 /var/backups/auditcabin-20261230-ops-projects-r44，0029 仅同步站点模型预设，其他配置、账号、导图、资源与业务文件记录一致。[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/verify.log>)与[服务检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/status-final.log>)通过。

[公网入口及分包校验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/production.json>)核对普通与内联入口均为 200，游客访问私有项目为 401。首次并行检查中登录验证码的限流计数写入遇到 SQLite 写锁，返回一次 500。未修改登录或限流逻辑。复验时按实际脚本与样式核对 127.6 KB，[两款浏览器的游客验证](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/public-browser.log>)和[四次独立验证码请求](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/captcha.log>)均通过。生产环境未用正式账号执行付费调用或修改导图。文档与常规布局校验通过。严格证据模式仍缺少历史构建日志，本轮交付的 21 个链接、版本、生产回执及归档摘要单独核验通过。

**第 7 轮 · 12 月 30 日 · 侧栏工具名称与启学指南浮层（r43b 已上线）**

[复验 r42](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/baseline.log>)后仅更改网站源码中的 site_app.js。侧栏和浮层直接显示“项目集成管理”，表格索引保留 A-1。启学指南只列可见的一级文件夹，欢迎上传、开发团队、网址导航和问题反馈保持直达。[构建与探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/prepare.log>)、[312 项测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/suite.log>)、[Chrome 与 Edge 隔离验收](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/rail.log>)和[独立页及安装包核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/sync.log>)通过。

[首次发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/attempt1/ssh-deploy.log>)在数据库备份前发现活动日志，未应用补丁。[服务恢复](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/attempt1/status-attempt1.log>)后核对原页面和日志状态，以 r43b 重试。[候选包预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/check-candidate.log>)、[隔离恢复演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/rehearse.log>)、[正式构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/release.log>)、[归档核验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/archive-check.log>)与[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/check-release.log>)通过。[原包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/20261230-ops-projects-r43b.json>)共 20593 字节，父页为 4ca513d98fced72f9bcf9691c33cd0f873e159a3a7926b15427fc875e83a355e。

北京时间 13:53:39 至 13:53:57 在腾讯云[备份并发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/ssh-deploy.log>)，备份目录 /var/backups/auditcabin-20261230-ops-projects-r43b/，数据库仍为 0028。[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/verify.log>)、[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/status-final.log>)、[公网入口](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/public-check.log>)、[分包摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/production.json>)与[双浏览器线上验收](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/public-browser.log>)通过。[启学指南浮层](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-43/shots/desktop-learning-roots.png>)仅列底稿教学、合肥高投和源码文件。

**第 8 轮 · 12 月 30 日 · 导图右键菜单、附件容量与工作台侧栏（r42 已上线）**

[r41 原包独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/baseline.log>)确认生产父页为 1965bd7242447e006e21a5b2f3e7c177f86d55009321b02728669bcbff97c497。[站点构建和探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/prepare2.log>)、[312 项 Django 回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/suite-final.log>)和[离线双浏览器下载](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/offline-final.log>)通过。[离线独立页](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/sync.log>)共 24,609,689 字节，SHA-256 为 3028f39512ad7e80ad08eac21df7f09811a415909c8475a35a7378446473d5d6，内嵌 Excel-Iterate 1.2.0 和 WordUpdater 1.0.6 与本机安装包逐字节一致。另行保留线上原有下载区。今日小站的四份缺失素材仍只在隔离测试中使用归档样本。

Chrome 与 Edge 在隔离站点验证[画布和节点菜单、中键平移、框选、标签和文件交付](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/workflow.log>)、[管理员设置、冲突和重试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/ops-final.log>)、[侧栏与大文件](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/rail2.log>)及[移动端布局](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/mobile.log>)。后台分别保存 8 和 9 MiB 上限，上传并预览同一份 6,619,858 字节的 DOCX。验证旧配置恢复、调低上限后的原件读取、普通管理员只读和根目录权限。模型测试使用模拟传输。A-1 修改时间为 13:31:34，导图专用脚本与样式共 111,501 字节。

[候选包只读预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/check-candidate.log>)、[故障恢复与保留后续写入演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/rehearse.log>)及[正式构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/release.log>)通过。[20261230-ops-projects-r42 原包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/20261230-ops-projects-r42.json>)共 77,348 字节，SHA-256 为 1d4f5d5e7a02a248132494d8fe4e936d6a230c5e6af551dfb02670c378175e8b。[双份归档和六份资源](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/archive-check.log>)与[正式包预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/check-release.log>)一致。

北京时间 13:37:54 至 13:38:12，使用 ops-v1 在腾讯云[备份并发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/ssh-deploy.log>)，备份目录 /var/backups/auditcabin-20261230-ops-projects-r42/。数据库保持 0028_project_files_and_order，完整性和外键检查通过，无待应用迁移。[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/verify.log>)和[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/status-final.log>)确认生产网页 SHA-256 为 4ca513d98fced72f9bcf9691c33cd0f873e159a3a7926b15427fc875e83a355e，配置和安装包区校验值不变。

[公网检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/public-check.log>)和[资源摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/production.json>)确认登录页与游客页的普通和内联入口均返回 200，游客访问私有导图返回 401。[Chrome 桌面和 Edge 移动布局](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/public-browser.log>)及[Edge 桌面复测](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-42/avatar.log>)通过。确认中键平移、只读菜单、A-1 与 EasLoginHelper.exe 为同一上传人且头像加载成功，WPS 插件、Skill 仓库、效率工具和启学指南分别显示 2、2、2、3 个一级条目。

**第 9 轮 · 12 月 30 日 · 导图交互、文件交付与模型选择（r41 已上线）**

[r40d 原包复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/baseline.log>)及[运行环境核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/readiness.log>)确认生产父页为 ad18cff7e763de5dabaa2ea2ba7bb84c4e1bf778cabf6f40d8638962493677bf，站点已有 PDFium、中文字体和 XML 处理组件。[站点预览](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/prepare2.log>)、[309 项 Django 回归](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/suite-final.log>)和[双浏览器离线下载](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/offline-final.log>)通过。[本地独立页](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/sync.log>)共 24,603,899 字节，SHA-256 为 47f05988dba5ea4d0800a31e42854accd145b6fce0cd19df7a73df8116410bbc。内嵌的 Excel-Iterate 1.2.0、WordUpdater 1.0.6 与本机安装包逐字节一致。今日小站缺失的四份素材只在隔离测试中使用既有归档样本。

Chrome 和 Edge 使用隔离账号及模拟模型响应，验证[画布、标签、权限、模型列表、Excel 交付和 ZIP](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/workflow2.log>)、[自动执行与逐项确认](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/mindmap-final.log>)、[14 项任务与汇总框](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/branches-final.log>)、[手动任务、冲突与重试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/ops-final.log>)和[触屏及窄屏布局](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/mobile-final.log>)。[文档互操作检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/docs-interop.log>)用独立工具打开生成和修改后的文件，核对 Excel 样式和公式、Word 跨格式替换、演示文稿母版、PDF 页序与批注。未调用真实供应商密钥或使用生产私有导图。

[候选预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/check-candidate.log>)和[迁移与恢复演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/rehearse-final.log>)覆盖升级后中断、原文件与数据库恢复、拒绝重复应用及保留后续写入。[正式构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/release.log>)生成 [20261230-ops-projects-r41 原包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/20261230-ops-projects-r41.json>)，共 238,175 字节，SHA-256 为 137d78655d4f0e11d23206f85660e7c55b8c5fbb4794f21a1c693a5fd318f4c8。[两处归档、候选包和清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/archive-check.log>)逐项核对一致。[上线前检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/check-release.log>)确认生产父页、数据库指纹、六份资源和两个受保护区均符合预期。

北京时间 11:58:45 至 11:59:03 经 ops-v1 [备份并发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/ssh-deploy.log>)到腾讯云。原文件和 SQLite 数据库备份位于 /var/backups/auditcabin-20261230-ops-projects-r41/。只执行 0028_project_files_and_order，核对账号、邮件、设置、资源、学习资料、原导图内容与初始顺序。[原包独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/verify.log>)及[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/status-final.log>)确认服务正常，生产网页 SHA-256 为 1965bd7242447e006e21a5b2f3e7c177f86d55009321b02728669bcbff97c497。生产环境用内存样本完成 XLSX、DOCX、PPTX、中文 PDF 生成、单元格修改与 PDF 附页和批注检查。

[公网检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/public-check.log>)和[六份资源摘要](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/production.json>)确认正式与内联入口的登录页、游客页均为 HTTP 200，游客读取私有导图返回 401。[公网双浏览器](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/public-browser.log>)核对 A-1 入口、示例预览、游客只读、登录入口和移动布局，无脚本错误。

**第 10 轮 · 12 月 30 日 · 项目集成管理、标题拖动与超管新设备验证（r40c、r40d 已上线）**

[原包复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/baseline.log>)确认 r39 生产父页为 5d04fc5f996c79c0d312cffa3d2b53f1370d0b51b77856beeeb990fe2eee31e2。[站点构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/prepare-final.log>)、[Django 297 项测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/suite-final.log>)及[双浏览器离线下载](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/offline-final.log>)通过。沿用原有 Excel-Iterate 1.1.9 与 WordUpdater 1.0.5 安装包，逐字节比较一致。今日小站缺失的四份素材只在隔离测试目录用归档样本补足。[独立页](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/sync.log>)为 21,775,494 字节，SHA-256 为 7c0c36064764cbe0f16af5c374f517bc7b818ce46f8069420a8c78b131687e5e。

Chrome、Edge 隔离账号验证[名称拖动与点击](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/drag-final.log>)、[多分支导图及附件](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/mindmap-final.log>)、[快捷键、并发编辑与停止重试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/map-ops-final.log>)、[新设备登录](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/device-final.log>)和[发信设置权限](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/device-mail-final.log>)。浏览器测试使用模拟模型和内存邮箱。另以本地服务适配器调用 DeepSeek，使用无业务数据的算术题核对返回值。未使用线上账号测试、发送登录邮件或保存模型密钥。

[候选预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/check-candidate.log>)和[隔离演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/rehearse-final.log>)验证新建导图表、模拟失败恢复、拒绝重复发布与保护后续写入。[原包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/20261230-ops-projects-r40c.json>)为 334,379 字节，SHA-256 为 42eda6cba804807593d9f9603e026babdfe4947656c9630dc99445653b3c83a6。[正式构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/release.log>)、[清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/releases/20261230-ops-projects-r40c/manifest.json>)、[归档核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/archive-check.log>)和[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/check-release.log>)通过。

北京时间 06:49:58 至 06:50:13，设备 auditcabin-release-local 经 ops-v1 从 r39 [备份并发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/ssh-deploy.log>)至腾讯云。原文件和数据库备份在 /var/backups/auditcabin-20261230-ops-projects-r40c。数据库从 0026 升至 0027_project_map，核对既有账号、发信配置、站点设置、资源和资料库数据均未改变。[独立复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/verify.log>)与[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/status-final.log>)通过，生产页 SHA-256 为 6d426eaba343b411c847a5bf5204f298aa94cc547f379a7ff4d47bd3b8334c9b，site-data 和 installer-assets 未变化。[公网检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/production.json>)和[游客实测](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40/public-browser.log>)确认普通与内联入口均返回 HTTP 200，六份资源摘要与复验匹配。游客可打开 15 个节点、14 条连线的示例，个人导图接口拒绝游客访问。

本轮公网验收发现游客登录按钮与手机导航重叠。r40d 只调整游客导航间距。[双浏览器复测](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/mobile-final.log>)覆盖 320 至 1440 像素、触屏点击、游客与登录账号。[站点检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/prepare-final.log>)、[297 项测试](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/suite-final.log>)、[导图](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/mindmap-final.log>)、[执行控制](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/map-ops-final.log>)、[标题拖动](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/drag-final.log>)、[设备验证](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/device-final.log>)、[邮件权限](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/device-mail-final.log>)和[离线下载](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/offline-final.log>)均通过。[隔离恢复演练](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/rehearse-final.log>)保留模拟用户的已有导图及后续写入。[整图执行验收](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/branches-final.log>)在两个浏览器分别用模拟模型跑完 14 项任务和 1 个汇总框。峰值并行 3 项，A、B 的结果传给 C、D，D1 的结果传给 D1.1 和 D1.2，刷新后仍能查看[完整进度](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/shots/chrome-map-complete.png>)。

[正式构建](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/release.log>)生成 [20261230-ops-projects-r40d 原包](<../C-03-Website·Xycabin/AD-Temporary Space/build/server-update/20261230-ops-projects-r40d.json>)，10,898 字节，SHA-256 为 30f50f7dd29d66cb09157f1630e072e79c61c6ab014576463df217536b8c5c56。[清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/releases/20261230-ops-projects-r40d/manifest.json>)、[归档核对](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/archive-check.log>)与[正式预检](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/check-release.log>)一致。北京时间 07:00:40 至 07:00:55 通过 ops-v1 从 r40c [备份并发布](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/ssh-deploy.log>)，备份目录为 /var/backups/auditcabin-20261230-ops-projects-r40d，数据库保持 0027。生产页 SHA-256 为 ad18cff7e763de5dabaa2ea2ba7bb84c4e1bf778cabf6f40d8638962493677bf。[复验](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/verify.log>)、[服务状态](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/status-final.log>)、[双入口与分包检查](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/production.json>)和[公网桌面及手机实测](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/public-browser.log>)通过。手机端[390 像素](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/shots/public-edge-map.png>)和[320 像素](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/shots/public-edge-guest-320.png>)均可完整点到“效率工具”。[本地独立页](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-40-mobile/sync.log>)同步为 21,775,561 字节，SHA-256 为 811a29cfd1494210d223b1552f27221e3bac6d95c3d4583012d7e47d982e0916。
