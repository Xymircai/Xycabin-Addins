**三项目档案与版本**

最后更新：2026-12-03 ｜ 当前版本：**0.9.9.8** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

# 一. Agent及开发者接手概览

本仓库维护三个输出：WPS 文字加载项 WordUpdater、WPS 表格加载项 Excel-Iterate，以及两者共用的单文件离线网站 XyCabin。文档分为接手入口、使用说明、项目档案、开发经验、门禁、代码索引六类。加载项主选项卡的“扩展→Agent扩展”显示 Agent-Evo，提供概览/全文、网站和自定配置。当前源码与本地交付版本为 0.9.9.8。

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

版本来源与归并规则见[门禁](<B3-Spec Coding.md#1-文档编号与经验更新>)，当前为 0.9.9.8，沿用项目统一共享发布者（CN=Xymircai WPS Addins Dev，两产品同指纹）。公开配置见 C-00-Shared/signing/signing.json。证书缺失时由构建链从匹配的本机 PFX 导入当前用户个人证书库。

| 版本      | 重要变更                                                                                                                                                                                                 |
| ------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 0.9.5.0 | 1. 首次提供WPS表格加载项，支持引用与从属追踪；2. 采用VSTO构建，提供单文件安装包。                                                                                                                                                      |
| 0.9.6.0 | 1. 完善引用与从属追踪；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。                                                                                                                                                   |
| 0.9.7.0 | 1. 新增公式封装与计算、筛选增强、链接助手和工作表目录；2. 改善选区兼容与目录显示；3. 新增Agent-Evo选项卡、离线文档预览及网站入口。                                                                                                                           |
| 0.9.8.0 | 1. 新增文件整理与清单改名、链接清单保存替换，支持取消还原与确认清理；2. 改善筛选与反馈；3. Agent-Evo提供离线文档及树形尺寸设置；4. XyCabin提供离线下载、音乐和独立音量。                                                                                                   |
| 0.9.9.0 | 1. 文件整理、清单命名及多前缀OCR，按行断链、整簿恢复与编辑保护；2. 六列预览、布局回缩，即时配置及控件缩放，表头单行居中；3. 追踪引用新增显示错误来源：沿引用链定位错误源头格，可跳转标黄；4. 审计工具箱新增合并抵消：往来按单位对冲、坏账按比例冲回，收入成本逐行算未实现利润，列映射+分录预览+备份还原；5. 修复追踪弹窗锁死宿主：去除工具窗样式并对齐链接助手，根治抢焦点/失激活。 |
| 0.9.9.1 | 1. 合并抵消改净额法取数：资产端=债权方资产−负债、负债端=债务方负债−资产，债权方按净额较大方动态判定，净额保留真实符号；2. 公司对按实际往来自动配对，对方单位精确匹配，取消前缀匹配与别名归一；3. 差异表扩至15列，展示四类原始余额与净额过程，结果表跨表引用抵消金额；4. 修复未勾写数值时结果表金额引用错行。                                      |
| 0.9.9.2 | 1. 文档收敛为 C-04-Devlog 五份（B0 入口、A 使用说明、B1 档案、B2 经验、B3 门禁），项目内不留副本；2. 目录重构为 AA-Program/AB-Graphic，配置器更名 C1；3. 内嵌文档改按 C-04-Devlog 新路径读取，Agent-Evo 概览按章节标题与首段生成；4. 业务功能无变更。                               |
| 0.9.9.3 | 1. 开发/用户全文分别整份内嵌B2与A-UserGuide，导出文件名同源；2. 链接助手说明名称外链，按来源及作用域清理未使用名称后原生断链，保留整簿恢复；3. 断链指令改为“断开链接”，旧文本提示改填；4. 名称依赖预检区分A1地址与真实名称，保存后核对并准确报告失败状态；5. 名称外链状态改为“仅名称管理器定义引用（X 个名称）”。 |
| 0.9.9.8 | 1. 链接助手支持替换到暂缺文件并保留外链公式，成功后直接保存，失败时尝试回退，扫描区按内容收缩；2. 工作表批量操作按同名表预览文字和数值替换，支持格式设置及窗口内撤销；3. 精简交接与开发经验，更新内嵌说明。 |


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
| 文件操作 | Excel-Iterate·操作 | 批量处理（文件批量整理、文件批量命名、文件提取名称）、PDF 工具（转为 PDF、编辑 PDF） | 文件批量整理、命名、名称提取；当前文档或批量转 PDF，以及 PDF 水印、拆分和合并。 |
| 链接助手 | Excel-Iterate·操作 | — | 扫描普通及名称外链，支持替换至暂缺的新路径，断链先核对名称依赖，涉及缺失来源或目标的替换可整簿恢复；扫描范围新增「单元格路径清单」，逐格读取清单工作簿指定工作表的路径文本，核对去重后转为具体工作簿；临时文件在全部成功或回退成功后全部送入回收站，仅自动回退也失败时保留最新一代执行前 .xlsx 副本与本批日志 |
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

批量复制数据支持源、目标从文件管理器或工作表路径清单导入，按位置配对并显示清单异常。批量生成过程表分为四项报表生成子功能及独立的三步报表生成并链接流程。入口及专属实现位于 `C-01-ExcelIterate/AC-Original Code/ExcelIterate/Data/AuditToolbox/DataMigration/`，验证入口为 DataMigrationProbe 与 DataMigrationLiveProbe；详细规则见 A 与 B2。 内部分为配置快照/纯计划、文件名索引、预设编解码、工作表快照与恢复实现，窗体不再维护这些实现。


单项目交付运行本产品 AA-Program 下的「一键重建并打包.bat」。源码诊断可运行 python rebuild.py --background --mode full，再运行 python validate.py --background --site-html build/site-embedded.snapshot.html。候选包使用 --installer-output 写入 build，并通过 validate.py 的 --installer 指定。

## 5. 当前状态与交付

### (1). 接手摘要

#### a. 【现场基线】

Excel 工程位于 `C-01-ExcelIterate`，配置器维护 Excel-Iterate 选项卡和审计工具箱菜单。批量复制入口归入 `DataMigration`，四个报表子功能位于 `BatchProcessSheets/ReportSubfunctions`，综合入口位于 `ReportWorkflow`。五个末级按钮沿用原 ID、回调与预设键。从 [B4 代码索引](<B4-Code Index.md>) 可定位对应的配置器、窗口和验证程序。当前版本为 0.9.9.8，正式产物是 `AA-Program/Excel_Iterate_Setup.exe`。

#### b. 【目标与验收】

从已打开的清单直接使用选区，或粘贴清单路径并指定工作表与地址。逐格核对文本及公式结果、可读状态和异常原因。工作簿池按完整路径去重，页面映射保留每个单元格的位置。选择跳过一对后，后续公司仍写入原定目标。行内导入可以重复引用同一源文件，逐行重算按文件名匹配。五个报表入口分别核对模板命名、Lead 名单、合并公式、Notes 预留位置，以及综合流程中修改设置后重新预检。

#### c. 【执行规范】

构建使用 Windows、.NET Framework 4.8 与 C# 5。真实清单和业务报表仅作只读核对。在 EAS 已挂载的 N 盘独立目录生成源簿和目标簿，记录复制前后的值，并比对还原后的文件摘要。报表验收使用自建架构和模板，生成后重开文件核对公式及来源。按 R-30 检查源码归属及 B4，再从 Excel 单项目 BAT 进行完整重建和后台验证。记录 G-11、G-12、运行标识、安装包大小与 SHA-256。

#### d. 【起手动作】

先核对 `git status --short --branch`、最近提交、配置器版本和下方交付回执。通过 `DataMigrationLiveProbe --path-list` 指定独立测试目录、清单路径、工作表和地址。用 `SingleSummaryLiveProbe`、`NotesLinksProbe` 验证报表生成并重开核对。单项目交付的验收方法见 [B3 工程规范](<B3-Spec Coding.md>)，业务操作路径见 [使用说明](A-UserGuide.md)。链接助手和其他功能沿用各自的既有回归用例。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 3 日 · 批量复制后台启动、进度与路径清单**

XyCabin 联合 BAT 选择「2. 完整验证」，北京时间 16:48:38 至 16:53:47，退出码 0。G-11 和 G-12 通过，联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7084544 字节，SHA-256 为 `87e029ee70a88ce65d1cdd19220e04bd282cec1ad24e757c7b8257338122faf4`。 部署和应用清单双签名、五载荷与内嵌资源经 G-23 核对。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/validate-run-summary.json)

WPS 12.1 使用自建工作簿验证 32 位调用跨视图、COM 启动项缺失和注册程序启动失败。每组通过生产窗口的预检和复制，核对 5 个目标的数值、备份字节与源文件摘要。探针使用当前已安装的后台回连模块与本轮调用代码。安装效果单列。[32 位跨视图](../C-01-ExcelIterate/build/20261203-migration-background-startup/CrossView.log) · [COM 启动项缺失](../C-01-ExcelIterate/build/20261203-migration-background-startup/MissingRegistration.log) · [注册程序启动失败](../C-01-ExcelIterate/build/20261203-migration-background-startup/BrokenRegistration.log)

**第 2 轮 · 12 月 2 日 · 审计工具箱清单导入与报表窗口**

Excel 单项目从 `AA-Program/一键重建并打包.bat` 以完整后台模式运行，北京时间 12:54:09 至 12:58:19，退出码 0。G-11 通过，运行标识 `672a2475aac24a9880bcd9d8613510e1`，耗时 57.4 秒。G-12 通过，运行标识 `d7c87de63e374d59ac928532120bb081`，耗时 192.4 秒。版本 0.9.9.8，安装包 7035904 字节，SHA-256 为 `3ac558ae5fe0c69f8ce88771ee0dac375af08ea49516d4e26e6c16ccf13bad77`。部署清单和应用清单通过 SHA-256 双签验证。G-12 按后台模式登记的四项前台通用探针见摘要。同日北京时间 13:31 至 13:38 按联合完整模式重建两产品与站点，G-01～G-22 通过（运行标识 `ba398e8407ef49808303dd70f88e3f65`），收尾 G-23 通过（`00f25212bea64e62bebf5b2c91a4ed24`），交付包更新为 Excel 7,035,904 字节、SHA-256 `7cf66ae5f29b54d84add95960d5c198353120843e754ba03420a11b32c5ddfa8`；上文 12:54 的单项目构建为同源代码的前一轮产物。[BAT 日志](../C-01-ExcelIterate/build/audit-toolbox-build.log) · [G-11 摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json) · [G-12 摘要](../C-01-ExcelIterate/build/validate-run-summary.json)

用本轮构建的加载项在 WPS 表格中只读核对桌面《链接地址.xlsx》的 `外部链接!A3:A79`。77 格对应 77 个不同路径，61 个工作簿可读取，16 个原路径找不到文件，清单前后摘要相同。EAS 挂载的 N 盘自建样本经过正式窗口导入，修正、重试和取消均通过。目标 B2 在三轮复制中依次为 11／7／33（中间缺项）、11／11／33（重复源路径）和 10／7／30（按文件名逆序匹配并重算）。每轮还原后，全部目标文件均与原件逐字节一致。[77 格逐项核对](../C-01-ExcelIterate/build/audit-path-cells.csv) · [N 盘实测](../C-01-ExcelIterate/build/path-list-live.log)

五个功能区回调均打开对应窗口。用自建架构、模板和公司明细核对单体模板 16 项、合并模板 17 项、综合报表 20 项及合并批量链接 31 项。Notes 原生链接 104 项和 WPS 综合实测 145 项通过。27 项窗口检查覆盖返回修改、重新预检、Notes 中间公司预留、最小宽度和模拟 150% 缩放。旧报表预设成功载入。R-30 源码归属及 B4 通过，自检 53 项通过。[五个窗口](../C-01-ExcelIterate/build/audit-five-windows.log) · [布局与预留位置](../C-01-ExcelIterate/build/audit-report-layout.log) · [综合报表](../C-01-ExcelIterate/build/audit-workflow.log) · [Notes 实测](../C-01-ExcelIterate/build/audit-notes.log)

**第 3 轮 · 12 月 1 日 · PR #26 同步上游与一键报表回归**

PR #26 合并上游 `da818806`，整理交付记录并重新生成 B4。隔离副本用已有的内嵌网站快照及 PDF 工作程序做诊断编译，Excel DLL 为 5596672 字节，SHA-256 为 `053ec0cf442b009cc3c9c88e70eb72870e167b112f06712b2d013e82771fe22e`。功能区通过自检，WPS 通过一键报表 20 项、界面布局 14 项、合并模板 17 项、多文件 31 项、Notes 原生链接 104 项，WorkbookTools 452 项通过。见 [诊断编译](../C-01-ExcelIterate/build/pr26-source-diagnostic.log)、[一键报表](../C-01-ExcelIterate/build/pr26-refresh-report-workflow.log)和 [Notes 实测](../C-01-ExcelIterate/build/pr26-refresh-notes-native.log)。

Excel BAT 完整模式于北京时间 14:48:38 至 14:49:02 运行，标识 `d8d3a83ffc5e48408a31046190b65c9e`。本地缺少上游网站图片，G-11 在生成网站快照的编译预检阶段退出 1，G-12 未运行。本轮未生成安装包。见 [BAT 日志](../C-01-ExcelIterate/build/pr26-upstream-refresh-full.log)与[重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)。

**合入前的验证记录**

12 月 1 日对报表模板生成和报表一键生成并链接统一行距与字段对齐，架构字段默认 `A,B,D,E`。默认和最小窗口宽度下通过 14 项布局检查。合并链接改在打开后台副本后设置计算模式，计算设置失败的日志带合并或 Notes 阶段。WPS 12.0 一键流程通过 20 项，报表模板通过 17 项，Notes 原生链接通过 104 项。用户现场原工作簿未参与复现。见 [窗口布局检查](../C-01-ExcelIterate/build/report-layout-report-layout.log)、[一键流程实测](../C-01-ExcelIterate/build/report-layout-report-workflow.log)和 [Notes 实测](../C-01-ExcelIterate/build/report-layout-native-notes.log)。

[Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 完整模式于北京时间 13:51:47 至 13:52:56 运行，标识 `8cc68d4a1cc84360b72c8574072f84de`。编译通过，测试 DLL 为 5572096 字节，SHA-256 为 `ab6dc09ceb68c0dceb71beb43ac763cd0cb2e8852e12d55a3a684be688dcfb0f`。G-11 因缺少项目发布证书及配套 PFX 在签名阶段退出 1。G-12 未运行，未生成正式安装包。见 [BAT 日志](../C-01-ExcelIterate/build/report-layout-full.log)与[重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)。

12 月 1 日在 `integration/summary-on-main` 验证报表一键流程使用统一输出文件夹。WPS 12.0 通过 20 项，覆盖 16 家公司、单体先生成、两级合并引用真实输出、原模板数据保留、旧预设兼容、已填写明细在重跑时保持一致，以及下级尚未交付时拦截上级。见 [WPS 实测](../C-01-ExcelIterate/build/report-workflow-generated-report-workflow.log)。

[Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 完整模式于北京时间 13:03:15 至 13:04:24 运行，标识 `c5ae47c5b39d49ed918b9cb2d1d5517a`。编译通过，测试 DLL 为 5571584 字节，SHA-256 为 `d9148cdfd6a1813df2301269193bff241465c3d9896db5e6d6ab1595a21c1c27`。G-11 因缺少项目发布证书及配套 PFX 在签名阶段退出 1。G-12 未运行，未生成正式安装包。见 [BAT 日志](../C-01-ExcelIterate/build/report-workflow-generated-full.log)与[重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)。

11 月 30 日在 `integration/summary-on-main` 验证报表一键生成并链接与合并多文件自动读行。WPS 12.0 一键流程通过 14 项，包含实际写入第 16 家的汇总、重复变量和 Notes 公式，缺公司文件、取数表缺失、区域冲突、输入输出同名及已有成品均有回归。见 [WPS 实测日志](../C-01-ExcelIterate/build/report-workflow-report-workflow-only.log)。

独立功能回归通过，合并多文件执行 31 项、窗口布局 11 项、重复变量 40 项、报表模板 17 项、Notes 原生链接 104 项。见 [合并多文件实测](../C-01-ExcelIterate/build/report-workflow-file-batch-only.log)与 [Notes 原生链接实测](../C-01-ExcelIterate/build/report-workflow-native-notes.log)。

[Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 完整模式于北京时间 20:29:42 至 20:30:53 运行，标识 `e90c768e46e9478e8a6e538f78f82d11`。编译通过，本地测试 DLL 为 5571584 字节，SHA-256 为 `3ff87930f253db47ecc71053379316849d9371580241d77b533e604cfffa6fbf`。G-11 在签名阶段退出 1，本机缺少项目发布证书及配套 PFX。G-12 未运行，未生成安装包。见 [BAT 日志](../C-01-ExcelIterate/build/report-workflow-full.log)与[重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)。

11 月 30 日将上游 `5a81408` 整合到 PR #26，保留 Notes 布局及上游的独立工作表选取弹窗。合并版通过 Excel 编译、功能区自检、独立弹窗 17 项、工作簿工具 419 项、Notes 单文件与多文件各 100 项、WPS 原生链接 104 项和模板生成 16 项回归。完整 BAT 于北京时间 17:05:21 至 17:06:42 运行，重建标识 `0c48ddb2f0fd449988ee12918b4e6f08`。G-11 因本机缺少证书及项目 PFX 在签名阶段退出 1，G-12 未运行。见 [BAT 日志](../C-01-ExcelIterate/build/pr26-merge-full.log)和 [Notes 实测](../C-01-ExcelIterate/build/pr26-merge-native.log)。

11 月 30 日将 Notes 高级设置放到右上角，放置预览和规则使用同一组标签列和正文列。单文件和多文件各 100 项检查通过，在默认及最小窗口宽度验证说明完整换行和高级设置展开、收起。WPS 原生链接 104 项通过。完整 BAT 于北京时间 11:51:40 至 11:52:47 运行，重建标识 `e1d2e21de65545f4984ed877fa209bc5`。编译通过，G-11 因缺少证书和项目 PFX 在签名阶段退出 1，G-12 未运行，本轮未生成安装包。见 [窗口检查](../C-01-ExcelIterate/build/notes-settings-batch.log)和 [重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)。

11 月 30 日整合批量窗口配色、Notes 放置同行、数据分组大图标及两个 PDF 入口。Notes 单文件和多文件各 93 项，WPS 原生链接 104 项，多文件窗口 11 项。配置器 110 项和功能区自检通过。PDF 五种模式预览、页签切换、内嵌工作进程和 9 个处理流程通过。完整 BAT 于北京时间 00:23:26 至 00:25:14 运行，重建标识 `8c8a36a9ed18473db75f1f6768ca0d3c`。编译通过，G-11 因缺少证书和项目 PFX 在签名阶段退出 1，G-12 未运行，本轮未生成安装包。见 [验证日志](../C-01-ExcelIterate/build/notes-pdf-ribbon-pdf.log)。

**第 4 轮 · 11 月 30 日 · 链接助手临时文件即时清理与输出表列宽精确贴合**

11 月 30 日针对「链接助手临时文件即时清理」与「输出表列宽精确贴合」完成本轮修改，版本保持 **0.9.9.8**，未升版。新增 `LinkTempFileCleanup.cs` 统一承接物理清理（送入回收站、失败保留并告警、Journal 最后删除）；`ClearTemporaryProtection` 改为只释放 checkpoint 状态；`WorkbookUi.FitOutput` 在宿主 AutoFit 基线上按实测渲染文字宽度逐列收紧，覆盖五类输出表。R-28、A-UserGuide、B2、B4 与 `project.json` 功能映射已同步。`feature_index.py --write/--self-test/--project-root`、`verify_devlog.py`、`verify_shared.py` 均退出码 0；`build.py --mode full` 编译 0 个 error CS。

产品级 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 等效的完整模式：`rebuild.py --background --mode full` 与 `validate.py --background --site-html build/site-embedded.snapshot.html --mode full` 退出码均为 0，G-11、G-12 通过（G-12 含前台验收未执行项）。重建标识 `c80142bb67b24108abb3de5fa52c45a6`，验证标识 `6ec98f74518f486e8ce01e41da85ee6b`，北京时间 16:30:09 至 16:33:51。见 [重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)、[验证摘要](../C-01-ExcelIterate/build/validate-run-summary.json)、[重建日志](../C-01-ExcelIterate/build/m6-excel-rebuild.log)与[后台验证日志](../C-01-ExcelIterate/build/runs/6ec98f74518f486e8ce01e41da85ee6b/validation/background-validation.log)。

`Excel_Iterate_Setup.exe` 为 6192128 字节，SHA-256 为 `b33e7f360313bb463a0249980b4c92ff6c8b03d12507dd0b31f36e7fd71d9cb4`。后台验证执行 32 项探针；WorkbookToolsProbe 由 419 项增至 **449 PASS, 0 FAIL**（本轮新增精确贴合与清理断言 30 项），Feature099Probe 全量 11988 PASS、R-28 输出格式 75 PASS，FeatureIndex self-test 53 PASS。精确贴合按单元格真实字号量宽，大字号表头不会被收紧到截断。清理负向矩阵覆盖回收失败保留、Active/Scanned/UndoFailed、checkpoint、跨目录、跨报告簿 Journal、近期原子/暂存文件、诊断竞态与「不可执行批次保留 Journal」。

网站联合重建（BAT 选「2. 完整验证」）在本次执行环境被 `[safe-delete][SAFE_DELETE_BULK_CONFIRM_REQUIRED]` 中断：单轮删除数量上限 50，而联合完整模式需清理约 50 个编译缓存、Word 验证缓存及 96～150 个 `stage-*` 暂存文件。四次尝试的最远进度为 G-11／G-12／G-13／G-14 通过、G-15 中断。因此 G-23 未通过（`正式产物与交付记录不一致：Excel_Iterate_Setup.exe`）：产品级重建已更新 Excel 安装包，网页内嵌包与 `current-delivery.json` 尚未同步。按 README「常见阻塞与处置」保留失败日志，未绕过审批、未按 `stage-*` 名称手工删除。见 [联合重建日志](../C-03-Website·Xycabin/build/joint-20261130-rebuild-final.log)与 [G-23 日志](../C-03-Website·Xycabin/build/m6-g23.log)。需在本机运行网站 BAT 选「2. 完整验证」，确认 18 个关口与 G-23 通过后再发布。COM 双宿主列宽留白量化脚本 [measure-columnwidth.ps1](../C-01-ExcelIterate/build/20261130-link-columnwidth-precision/measure-columnwidth.ps1) 已备好，真机数据回填前使用保守默认值。

**第 5 轮 · 11 月 30 日 · 报告行收缩、筛选与后台执行回归**

11 月 30 日在同盘隔离副本运行 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 完整模式。北京时间 13:26:07 至 13:31:00，退出码 0，G-11／G-12 通过。重建标识 `3f8139169cc742e4ab1046fb62dc6a41`，验证标识 `a5dfadd25e0f463496b18dd53e061fb8`。见 [BAT 日志](../C-01-ExcelIterate/build/20261130-link-report-rows/Excel-BAT-window.log)、[重建摘要](../C-01-ExcelIterate/build/20261130-link-report-rows/rebuild-run-summary.json)与[验证摘要](../C-01-ExcelIterate/build/20261130-link-report-rows/validate-run-summary.json)。

`Excel_Iterate_Setup.exe` 为 6180352 字节，SHA-256 为 `ae142323db88b28b3249a95a0302aa303ac7b74b011e7781a76032a24836216c`。验证五载荷与清单双签名，后台验证执行 32 项，WorkbookToolsProbe 通过 419 项断言。首次隔离构建的回归夹具触及 .NET 路径长度上限，缩短临时构建目录后完整通过。见 [后台验证日志](../C-01-ExcelIterate/build/20261130-link-report-rows/background-validation.log)与[首次日志](../C-01-ExcelIterate/build/20261130-link-report-rows/Excel-BAT-window-longpath.log)。

WPS 12.0 在用户工作簿副本上复现旧版误拦截。重新扫描生成 3 行，宿主仍返回 13 行使用范围。删除旧报告再扫描，使用范围恢复为 3 行。新版在宿主报告 142 行的工作表上识别有效的 2 行清单，成功换链并保存状态；清单下方结果为空的公式仍触发拦截。实机清单回归 9 项，缺失路径断链回归 18 项通过。见 [问题复现](../C-01-ExcelIterate/build/20261130-link-report-rows/WPS-row-repro.log)、[清单验证](../C-01-ExcelIterate/build/20261130-link-report-rows/WPS-result-report-rows.log)与[断链验证](../C-01-ExcelIterate/build/20261130-link-report-rows/WPS-result-missing-break.log)。

当前窗口实机检查通过 9 项。同窗收录 3 个已保存工作簿，含一个只读工作簿。跳过新建未保存、隐藏及其他窗口工作簿。筛选范围随重扫从 A1:D4 更新为 A1:D2，保存重开后保持范围和选项。筛选隐藏的指令行仍执行，状态回写保留筛选条件与行可见性。后台执行回归 13 项。见 [当前窗口及筛选验证](../C-01-ExcelIterate/build/20261130-link-report-rows/WPS-result-window-scope.log)、[筛选下执行](../C-01-ExcelIterate/build/20261130-link-report-rows/WPS-active-filter.log)与[后台执行验证](../C-01-ExcelIterate/build/20261130-link-report-rows/WPS-result-background.log)。

**第 6 轮 · 11 月 30 日 · 隐藏实例断链、名称归一与前台并发回归**

11 月 30 日在同盘隔离副本中运行 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 完整模式。北京时间 11:47:21 至 11:51:09，退出码 0，G-11／G-12 通过。重建标识 `991199eb3fdb414b95888aa6161e3f45`，验证标识 `c1fb43b9255944448d7a4659bd4974f5`。见 [BAT 日志](../C-01-ExcelIterate/build/20261130-link-background/Excel-BAT-verified.log)、[重建摘要](../C-01-ExcelIterate/build/20261130-link-background/rebuild-run-summary.json)与[验证摘要](../C-01-ExcelIterate/build/20261130-link-background/validate-run-summary.json)。

`Excel_Iterate_Setup.exe` 为 6173184 字节，SHA-256 为 `fcb4ac9f3df2ae23386eef8de79c5bdad709ece11cbbc1b4fbeb76917811a951`。验证内嵌五载荷及清单双签名，后台验证执行 32 项，WorkbookToolsProbe 通过 415 项断言。见 [后台验证日志](../C-01-ExcelIterate/build/20261130-link-background/background-validation.log)。

WPS 12.0 实测使用工作簿副本。保存会移除法院项目中 14 项本簿引用的可选单引号，还会把合并簿中一条缺失路径关系改写为同路径普通关系。按引用和路径核对后，文件夹内两份关闭的工作簿共断开 45 条外链，保留其他定义名称的引用，清理本批暂存和保护副本。待核对路径断链回归通过 18 项。见 [名称差异记录](../C-01-ExcelIterate/build/20261130-link-background/name-normalization-receipt.json)、[文件夹批量验证](../C-01-ExcelIterate/build/20261130-link-background/WPS-folder-verified.log)与[缺失路径断链验证](../C-01-ExcelIterate/build/20261130-link-background/WPS-missing-verified.log)。

后台断链和换链共用同一独立隐藏的表格进程。实测通过 13 项校验，批处理期间另一份前台工作簿完成 177 次编辑，窗口与未保存修改保留。运行结束后后台实例自动退出。见 [前台交互验证](../C-01-ExcelIterate/build/20261130-link-background/WPS-foreground-verified.log)。

**第 7 轮 · 11 月 30 日 · 换链性能对照与字节级回退**

11 月 30 日在同盘隔离副本中运行 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat) 完整模式。北京时间 00:10:36 至 00:13:47，退出码 0，G-11／G-12 通过。重建标识 `fe3ba4cb82e342fea72eca117520a7c7`，验证标识 `5584f90cbc844db3a23b93db6e0a2feb`。见 [BAT 日志](../C-01-ExcelIterate/build/20261129-link-performance/Excel-BAT-final.log)、[重建摘要](../C-01-ExcelIterate/build/20261129-link-performance/rebuild-run-summary.json) 与 [验证摘要](../C-01-ExcelIterate/build/20261129-link-performance/validate-run-summary.json)。

`Excel_Iterate_Setup.exe` 为 6161408 字节，SHA-256 为 `c756169d52887f9c51d92d2f0eea87d6339476f079239ef9d3432d9340c21a52`。后台验证实际执行 32 项，WorkbookToolsProbe 通过 408 项断言。关闭簿提交前仅处理暂存簿，提交同时保留原件。文件占用重试、并发编辑和字节级回退已覆盖。首次验证的文档缓存用例遇短时占用，改用独立临时目录执行完整复验后通过。见 [后台验证日志](../C-01-ExcelIterate/build/20261129-link-performance/background-validation.log) 与 [首次日志](../C-01-ExcelIterate/build/20261129-link-performance/Excel-BAT-cache-lock.log)。

同机 WPS 12.0 以工作簿副本进行性能对照，每个场景各三次，两版均通过 98 项校验。单条断链中位数从 6.34 秒降至 4.16 秒，同簿五条从 24.44 秒降至 13.35 秒。耗时计入 C 列自动保存、核验和清单回写。打开簿换链、关闭簿换链和缺失目标换链的中位数分别为 0.27 至 0.24 秒、0.27 至 0.19 秒和 0.35 至 0.30 秒。原工作簿摘要一致。见 [对照数据](../C-01-ExcelIterate/build/20261129-link-performance/performance-comparison.json)、[优化前](../C-01-ExcelIterate/build/20261129-link-performance/WPS-baseline.log) 与 [优化后](../C-01-ExcelIterate/build/20261129-link-performance/WPS-optimized.log)。

**第 8 轮 · 11 月 29 日 · 缺失来源断链与名称作用域验收**

11 月 29 日运行 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat)，在当前工作树的同盘隔离副本中选择完整模式。北京时间 22:56:31 至 23:01:23，退出码 0，G-11／G-12 通过。重建标识 `57fe72973bf74631b6bb9d886d9c75f9`，验证标识 `db3ef769a77f40318797408be2985995`。见 [BAT 日志](../C-01-ExcelIterate/build/20261129-xlpathmissing-break/Excel-BAT-final.log)、[重建摘要](../C-01-ExcelIterate/build/20261129-xlpathmissing-break/rebuild-run-summary.json) 与 [验证摘要](../C-01-ExcelIterate/build/20261129-xlpathmissing-break/validate-run-summary.json)。

`Excel_Iterate_Setup.exe` 为 6155776 字节，SHA-256 为 `48bbfbb6ac8911ce41618cf72e0f7012811a4047b0be7f42e37619fa20f85125`。后台验证执行 32 项，WorkbookToolsProbe 通过 403 项断言，包含缺失来源断链、名称作用域、未选链接保留和回退。见 [后台验证日志](../C-01-ExcelIterate/build/20261129-xlpathmissing-break/background-validation.log)。

独立 WPS COM 验收通过 18 项。真实工作簿副本上，单独断开 `审核2.XLS` 后保留 27 条外链，删除两个仅引用该来源的 `Y` 定义名称。另一份副本断开 5 条 `xlPathMissing` 外链并保留 23 条其他外链。保存重开后核对链接、名称、数据工作表公式、值和格式，原工作簿摘要一致。见 [WPS 实测日志](../C-01-ExcelIterate/build/20261129-xlpathmissing-break/wps-com-final.log)。

第三份副本在清单所有行填入「断开链接」，28 条外链全部断开。保存重开后核对数据工作表与 431 项来源名称定义。见 [整表断链实测日志](../C-01-ExcelIterate/build/20261129-xlpathmissing-break/wps-com-all-rows.log)。

**第 9 轮 · 11 月 27 日 · 上游整合回归与模板、Notes 检查**

11 月 27 日在上游 `main` 的 `0bea8b4` 基础上整合回归。Excel 增量及完整重建的编译阶段通过。合并汇总、模板和数据迁移离线检查分别通过 288、194、353 项，Notes 离线检查通过 91 项。WPS 实测通过独立窗口 3 项、多文件窗口 11 项、多文件处理 31 项、变量和年度 40 项、架构生成 16 项、报表模板 17 项，以及 Notes 原生粘贴、保存兼容及兼容入口三组。WPS 拒绝设置隐藏列样本，变量表头的隐藏列保留用例跳过。详见 Excel 产品 `build` 目录的 `pr-ready-*` 日志。

批量模板生成复用支持共享读取的磁盘快照，并校验源文件在复制期间是否稳定。当前宿主已打开的模板通过 SaveCopyAs 获取含未保存修改的快照。WPS 检查确认生成结果包含修改，原模板保持打开且磁盘字节不变。Excel 完整 BAT 于北京时间 23:19:38 至 23:20:46 执行，重建标识 `aef7de170496472583f21cbc940bfe9e`，G-11 的签名阶段因缺少发布者证书及项目 PFX 退出 1，G-12 未运行，本轮未生成安装包。见 [重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json)。

报表模板生成在选择架构工作簿或离开路径输入框时读取工作表目录，单表自动选中，多表从下拉列表选择。更换工作簿清空旧表选项，预检重新确认工作表存在。增量编译、193 项离线检查及 17 项合并模板宿主检查通过。重签因缺少原签名材料失败，未更新安装包。日志见 Excel 产品 build 目录中的 structure-sheet-default 日志。

Notes 工作表行统一对齐两组标签、等宽下拉框及选择按钮。单体模板、报表模板按钮分别打开各自的窗口。Excel 增量编译通过，91 项 Notes 检查覆盖布局和既有逻辑，3 项宿主窗口检查通过。证书与项目 PFX 缺失导致重签未通过，安装包未更新。日志见 Excel 产品 build 目录中的 template-notes-ui 日志。

本地整合以 Xymircai/Xycabin-Addins 的 main 提交 0bea8b4 和版本 0.9.9.8 为基准。合并批量链接、报表模板生成及 Notes 链接接入上游 Excel 项目和功能区，采用上游文件提交与校验接口。Excel 源码编译通过。验证包括多文件窗口 11 项、批处理 31 项、变量表头 40 项、报表模板 17 项、Notes 原生宿主 104 项及相关离线检查。原发布者证书与项目 PFX 当前不可用，重签未通过，未生成本轮安装包。具体测试输出位于 Excel 产品 build 目录的 reconcile 日志。

**第 10 轮 · 11 月 25 日 · 链接助手隔离窗体与五载荷完整重建**

11 月 25 日运行 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat)，选择完整模式。北京时间 10:44:59 至 10:48:16，退出码 0，G-11／G-12 通过。重建标识 `bd954fb64c324649afd2f2706a35adbf`，验证标识 `a1aa4286036e40edacec90e77d2db744`。见 [BAT 日志](../C-01-ExcelIterate/build/20261125-link-assistant-bat.log)、[重建摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json) 与 [验证摘要](../C-01-ExcelIterate/build/validate-run-summary.json)。

`Excel_Iterate_Setup.exe` 为 5773312 字节，SHA-256 为 `a929c43381465f12020fdacd3a7e7d5b4901d61e29d71e61faec3edfbe448db9`。后台验证实际执行 32 项，校验五载荷与清单签名。

WorkbookToolsProbe 通过 392 项断言，包含现存与暂缺目标换链、断链、自动回退、并发编辑保护及重扫。链接助手隔离窗体在 100%、125%、150%、200% 缩放下通过 11508 项断言，覆盖默认、最小和窄窗以及标题栏关闭。见 [窗体验证日志](../C-01-ExcelIterate/build/20261125-link-assistant-ui/layout.log) 和 [125% 截图](../C-01-ExcelIterate/build/20261125-link-assistant-ui/link-assistant-default-125.png)。安装及 WPS 功能区现场验收单列。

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

在仓库根的 `C-02-WordUpdater` 工作。当前分支为 `main`，本轮基准为 `7ffb77c95fbe`，以交付提交及干净工作树为基线。核心产物是 `AA-Program/WordUpdater_Setup.exe`。必读文件为 [产品配置](../C-02-WordUpdater/AA-Program/C2-Wordupdater_Configure.py)、[链接粘贴入口](<../C-02-WordUpdater/AC-Original Code/WordUpdater/Links/_Shared/LinkPasteEngine.cs>) 和下方最近十轮交付证据。按 Word 后台实际执行用例数、安装包有效载荷数和包摘要核对回执。链接操作以功能区按钮及保存重开后的字段表现为验收对象。

#### b. 【目标与验收】

验收 0.9.9.8 的安装、功能区和表格逐格链接。在独立 Windows 用户或测试机上核对安装包摘要及 VSTO 清单签名，安装后检查加载项版本和 WordUpdater 选项卡。准备含顶层表格的文档及有已知数据的工作簿，用矩形和 Ctrl 多区域各粘贴一次，检查 LINK 代码、单元格显示和更新值。再运行查看与定位，保存重开后复核字段。可直接运行后台回归和样本文档验证。需要改动用户当前安装时进入现场安排。关键项失败时记录错误及最小选区，待安装、建链、刷新全部通过后登记验收。

#### c. 【执行规范】

使用 .NET Framework 4.8、C# 5 和 Python 3.10 以上，正式产物经 Word BAT 更新，核对 G-14／G-15。后台验证和 Word LINK 探针使用隔离样本。现场记录 Windows 与 WPS 版本、安装器 SHA-256、目标表选择范围、粘贴生成字段数、更新成功字段数、定位结果以及文档保存重开结果。按后台回执和现场记录归档各自的运行标识。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

在仓库根核对 `git status --short --branch`、交付提交及配置版本，运行 `py -B -X utf8 C-02-WordUpdater/verify_package.py` 核对 VSTO 清单发布者与签名，用 `Get-FileHash` 对照安装包与本轮回执的摘要。确定可安装的测试机、空白文档和来源工作簿后开始安装验收。安装通过后按矩形、Ctrl 多选、更新及定位的顺序记录首个失败步骤。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 3 日 · 随联合完整模式重建 WordUpdater**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。G-14 与 G-15 通过，联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。版本 0.9.9.8，`WordUpdater_Setup.exe` 为 5022208 字节，SHA-256 为 `91bb35fb8b900d7d16e2f307975088e53b9a83837d1f420c0cf2f29c077e3a46`。 两份清单、五载荷和内嵌资源通过 G-23。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/validate-run-summary.json)

**第 2 轮 · 12 月 1 日 · PR #26 同步上游与 PDF 回归**

隔离副本用已有的内嵌网站快照及 PDF 工作程序完成诊断编译，Word DLL 为 3611648 字节，SHA-256 为 `18405c277d7d8f292b8662679a6f4169923c69fe4335c41fd726b8828fa0397e`。功能区自检、84 项窗口检查、18 项 PDF 文件选择检查、6 项后台宿主隔离检查和五种 PDF 窗口预览通过。见 [诊断编译](../C-02-WordUpdater/build/pr26-source-diagnostic.log)与 [PDF 回归](../C-02-WordUpdater/build/pr26-refresh-PdfToolsProbe.log)。

Word BAT 完整模式于北京时间 14:48:37 至 14:48:43 运行，标识 `3e8bcfb5f95249c0a5315afd72237e15`。本地缺少上游网站图片，G-14 在生成网站快照的编译预检阶段退出 1，G-15 未运行。本轮未生成安装包。见 [BAT 日志](../C-02-WordUpdater/build/pr26-upstream-refresh-full.log)与[重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**合入前的验证记录**

11 月 30 日复验 PR #26，Word 编译、功能区自检、PDF 五种模式预览与九项处理流程通过。完整 BAT 于北京时间 17:06:42 至 17:07:22 运行，重建标识 `d9a8b0f1b76045c2af4275286432e37e`。G-14 因本机缺少证书及项目 PFX 在签名阶段退出 1，G-15 未运行。见 [BAT 日志](../C-02-WordUpdater/build/pr26-merge-full.log)和 [PDF 回归](../C-02-WordUpdater/build/pr26-merge-pdf.log)。

11 月 30 日完成 Word PDF 两入口回归，配置器 99 项和功能区自检通过。PDF 五种模式预览、页签切换、内嵌工作进程和 9 个处理流程通过。完整 BAT 于北京时间 00:25:14 至 00:26:14 运行，重建标识 `6432d9e6a4bd4d5eac4c547e6f578748`。编译通过，G-14 因缺少证书和项目 PFX 在签名阶段退出 1，G-15 未运行，本轮未生成安装包。见 [验证日志](../C-02-WordUpdater/build/notes-pdf-ribbon-pdf.log)及 [重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**第 3 轮 · 11 月 27 日 · 公共窗口调整验证**

11 月 27 日为验证公共窗口调整执行 Word 完整 BAT，编译通过，窗口目录 82 项检查通过。北京时间 23:20:46 至 23:21:24，重建标识 `5661a883c7864154a7b57a31bdb6327d`，G-14 的签名阶段因缺少发布者证书及项目 PFX 退出 1，G-15 未运行，本轮未生成安装包。见 [重建摘要](../C-02-WordUpdater/build/rebuild-run-summary.json)。

**第 4 轮 · 11 月 25 日 · Word 完整 BAT 与独立打包验证**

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

在仓库根的 `C-03-Website·Xycabin` 工作。当前分支为 `main`，本轮基准为 `7ffb77c95fbe`，以交付提交及干净工作树为基线。核心产物为 `AA-Program/XyCabin.html`，页面携带两款 0.9.9.8 安装包。必读文件为 [站点配置](../C-03-Website·Xycabin/AA-Program/C3-XycabinSite_Configure.py)、[下载实现](../C-03-Website·Xycabin/src/site_downloads.js) 和下方最近十轮交付证据。按完整重建通过关口数、联合收尾通过关口数及内嵌 EXE 字节一致包数核对回执。

#### b. 【目标与验收】

验收离线打开、版本和本地下载。在独立目录用浏览器以 `file://` 打开本轮 HTML，核对两个产品的版本、指南与下载入口。各下载一个安装包，逐个比对文件名、字节数和 SHA-256，目标为两份下载内容均与本地独立包一致。可直接复核本地产物、运行前端门禁并在测试目录下载。遇到浏览器阻止下载时保存提示、版本和页面入口，待两包均能保存且摘要匹配后登记通过。GitHub Release 的处理另按发布任务安排。

#### c. 【执行规范】

Windows 上使用 Python 3.10 以上和 Node.js。收到用户明确的联合打包要求后，用 `AA-Program/一键重建并打包.bat` 选项 2，冻结正文和签名配置，按退出码、18 个构建关口和 G-23 核对结果。回填三处交付证据后运行 `src/tools/layout_probe.py --strict-evidence`，复核剔除审计节后的正文摘要。记录浏览器版本、本地 HTML 摘要、各下载文件大小与 SHA-256。常规工程边界默认静默执行，遇阻或需决策时再说明。

#### d. 【起手动作】

先核对 `git status --short --branch`、交付提交、站点配置版本和本轮收尾标识。用 `Get-FileHash` 核对 HTML 与两包。摘要相符后复制 HTML 到独立目录，打开离线页并开始两次下载，逐条填入结果。发生摘要偏差时保留原产物和回执，检查网页与独立包的交付源是否对应。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 3 日 · 同批重建两安装器和离线站点**

XyCabin 联合 BAT 完整验证，北京时间 16:48:38 至 16:53:47，退出码 0。联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。18 个构建关口和 G-23 通过。`XyCabin.html` 为 18104856 字节，SHA-256 为 `eba4c935bf3f27707e4f1b97e56a47e21c9604b81298f5689d7131581970fc76`。 离线 HTML 内嵌的两个安装器与本轮独立安装包逐字节一致。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/validate-run-summary.json)

GitHub Release `v0.9.9.8` 的标签指向联合构建提交 `2b78158092a44ad8eb4393b0b969179a2aac9fbd`。三个附件重新下载后的大小与 SHA-256 均与本地正式产物一致，发布说明同步记录了构建提交和附件摘要。旧附件、说明和标签对象已备份。[发布页](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9.8) · [发布前记录](../C-03-Website·Xycabin/build/release-audit/release-20261203-165501/release-before.json) · [发布后记录](../C-03-Website·Xycabin/build/release-audit/release-20261203-165501/release-after.json)

**第 2 轮 · 11 月 25 日 · 网站联合完整验证与 G-23**

最近一次网站联合打包在 11 月 25 日运行 [网站联合 BAT](../C-03-Website·Xycabin/AA-Program/一键重建并打包.bat)，选择「2. 完整验证」。北京时间 01:54:32 至 01:59:09，退出码 0。18 个重建关口及 G-23 通过。重建标识 `f2e51caeaacc47e5b34aa7425c3874bd`，收尾标识 `3fda4f22f75040399379c10be3944f0d`。见 [BAT 日志](../C-03-Website·Xycabin/build/v0998-bat-20261125-015432.log)、[本轮交付数据](../C-03-Website·Xycabin/build/v0998-delivery-f2e51caeaacc.json)。

`XyCabin.html` 为 14591511 字节，SHA-256 为 `29cc83d9e58436f1f44f860428e9c53e562a14a85838bc68c81684222edc02b0`。该次联合打包核对了网页内嵌安装包与同轮独立安装包逐字节一致 2 份，版本均为 0.9.9.8。实际浏览器离线下载由现场验收记录。
