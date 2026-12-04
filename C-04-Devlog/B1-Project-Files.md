**三项目档案与版本**

最后更新：2026-12-05 ｜ 当前版本：**0.9.9.8** ｜ 交付物：`Excel_Iterate_Setup.exe`、`WordUpdater_Setup.exe`、`XyCabin.html`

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
| 链接助手 | Excel-Iterate·操作 | — | 扫描普通及名称外链，支持替换至暂缺的新路径，核对同名外链的来源与名称依赖后按行断开。涉及缺失来源或目标的替换可整簿恢复。支持从「单元格路径清单」逐格读取并去重。全部成功或回退成功后将临时文件送入回收站。自动回退失败时保留最新一代执行前 .xlsx 副本与本批日志 |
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

Excel-Iterate 通过 `OnLinkAssistant` 绑定清单工作簿。现场样本有 31 条外链，其中一条仍被审计调整表中的失效下拉引用。此前只确认已无失效验证的残留外链，并拦截仍带规则的打开簿。本轮用户接受同窗重载目标。版本 0.9.9.8，产物是 `AA-Program/Excel_Iterate_Setup.exe`。

#### b. 【目标与验收】

在 64 位 WPS 只打开现场文件的隔离副本，通过「扫描链接」和「执行替换」处理第 30 条。核对保存文件和重载工作簿有且仅有剩余 30 条链接，同一 WPS 窗口和助手存活，目标可写且能再次编辑保存。核对其余验证、名称、数据表公式、缓存值、样式及布局。回归验证新编辑、锁占用、重开失败和常规断链。

#### c. 【执行规范】

先验证后台暂存结果，再核对前台对象、保存状态和文件摘要。需重载时用同一宿主内的空白簿、助手的窗口归属和事务恢复记录保护前台会话。替换和恢复只按已核验的文件摘要执行。原件只读，实机修改通过 `ProbeSession` 的隔离副本。按 R-30 核对源位置，按 R-17 运行 Excel 完整 BAT，保留 G-11、G-12 回执及实机证据。

#### d. 【起手动作】

核对版本及下方交付回执。用 `WorkbookToolsProbe` 检查暂存、并发保护和恢复；实机关注目标是唯一工作簿时的窗口存活、清单回写和再次保存。流程见 [B3 工程规范](<B3-Spec Coding.md>) 及 [使用说明](A-UserGuide.md)。

### (2). 最近十轮交付证据

本节按时间倒序只保留最近十轮的交付证据和记录。每轮以「**第 N 轮 · M 月 D 日 · 主题**」起头并连续编号 1～N；新增一轮超过十轮时删除最旧一轮及其全部附属记录，`build/` 中的日志、摘要与安装包不在裁剪范围内。

**第 1 轮 · 12 月 5 日 · 链接助手同窗重载第 30 条失效下拉外链**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 01:17:21 至 01:20:49 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `7ae9047725d040bd9356d79d1f1076dd` 和 `d8d36bee8bb741b08d5d07b7e1285036`。版本 0.9.9.8，安装包为 7114752 字节，SHA-256 为 `f6dbaf0e1554b80ad6375e794f2a3295214c6cc91d86124b9cc7ba4cc7db5ff4`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261205-link-same-window/excel-delivery-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261205-link-same-window/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261205-link-same-window/excel-validate-summary.json)

正式包 DLL 在独立 64 位 WPS 中测试原始 31 条外链样本的隔离拷贝。目标是唯一打开的工作簿。通过实际链接助手窗口的扫描、执行按钮，断开第 30 条，成功 1 条、跳过 30 条、失败 0 条。目标短暂重载且 WPS 进程和助手窗口保持存活。核对其余来源、验证、公式、值和样式。结果清单在原路径保存，随后再次编辑、保存并在同一助手重新扫描，仍只报告其余 30 条。桌面工作簿摘要一致。[正式包实测](../C-01-ExcelIterate/build/20261205-link-same-window/WPS-packaged-single.log) · [原件与正式 DLL 摘要](../C-01-ExcelIterate/build/20261205-link-same-window/packaged-probe-receipt.json)

同源码实机用例验证暂存期间的用户编辑保持未保存，实际文件共享冲突恢复前态并在同一宿主打开，普通断链沿用原实例。WorkbookToolsProbe 通过 540 项断言，覆盖两次重载都失败时保留恢复资料。上一轮验证在补齐说明时检出了内嵌文档差异，固定源码和说明后一并重建通过。安装器暂未运行，实际功能区入口待验收。后台门禁登记四项通用前台探针待验收。[并发编辑](../C-01-ExcelIterate/build/20261205-link-same-window/WPS-final-edit.log) · [共享冲突](../C-01-ExcelIterate/build/20261205-link-same-window/WPS-final-lock.log) · [普通断链](../C-01-ExcelIterate/build/20261205-link-same-window/WPS-final-ordinary.log) · [后台验证日志](../C-01-ExcelIterate/build/runs/d8d36bee8bb741b08d5d07b7e1285036/validation/G-12.log)

**第 2 轮 · 12 月 5 日 · 链接助手第 25 条残留外链**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 00:47:57 至 00:51:56 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `d6d201fdd92a4a73b7dc07fa01163c0b` 和 `c031b8c418564fe398c69e9708aca722`。版本 0.9.9.8，安装包为 7107584 字节，SHA-256 为 `ab5a33858cf44868275be2cf4d89a33df67ffc94bbbc9df73e48699883964fba`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261205-link-orphan/excel-final-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261205-link-orphan/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261205-link-orphan/excel-validate-summary.json)

对比现场工作簿及恢复副本，前次失败只移除了失效下拉，27 条外链全在。隔离 WPS 实测从当前文件单独处理第 25 条时，保存清单已移除该来源，执行前确认完成并保留其余 26 条。全选 27 条时保存后剩 0 条。两次前台工作簿和助手均保持打开。失败前版本打开时提前提示，外链和验证未变；作为关闭目标时，后台暂存重载和显式保存成功，只断开指定来源。交付副本重开仍报告 26 条，1,201 个非清单名称、20 条验证规则和数据工作表内容通过核对，30 个原有缓存错误值与输入相同。桌面当前工作簿摘要一致，旧恢复资料在隔离证据目录有按原摘要保存的副本。[单条交付实测](../C-01-ExcelIterate/build/20261205-link-orphan/WPS-delivery.log) · [全选实测](../C-01-ExcelIterate/build/20261205-link-orphan/WPS-fixed-after-all.log) · [打开簿保护](../C-01-ExcelIterate/build/20261205-link-orphan/WPS-fixed-before-open.log) · [关闭簿实测](../C-01-ExcelIterate/build/20261205-link-orphan/WPS-fixed-before-closed.log) · [副本重开](../C-01-ExcelIterate/build/20261205-link-orphan/WPS-final-export-verified.log) · [副本核验](../C-01-ExcelIterate/build/20261205-link-orphan/artifact-check.json)

WorkbookToolsProbe 通过 532 项断言，覆盖显式保存、已消失的选中断链来源及未选来源变化拦截。实机调用链接助手窗体的扫描与执行按钮。安装和功能区入口尚未验收。后台门禁登记四项通用前台探针待验收。[后台验证日志](../C-01-ExcelIterate/build/runs/c031b8c418564fe398c69e9708aca722/validation/G-12.log)

**第 3 轮 · 12 月 4 日 · 链接助手保存时保留前台工作簿**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 18:03:29 至 18:07:56 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `ee4a3ee4e185406f8e1496a5ade52059` 和 `fc8a019a80aa46d6b03fae802683e6ef`。版本 0.9.9.8，安装包为 7109632 字节，SHA-256 为 `1133ac0efa87515f59c235f2a7256bcd0888eacaece624dd8b601d281e1ce0ae`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261204-link-keep-open/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261204-link-keep-open/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261204-link-keep-open/excel-validate-summary.json)

在独立 64 位 WPS 中，仅打开断链前桌面样本的隔离拷贝，实际调用链接助手窗体的「扫描链接」和「执行替换」。32 条逐条显示并成功断开，失败 0 条，保存文件及已打开的工作簿均剩 0 条外链。助手和 WPS 窗口保持打开，目标可继续编辑并再次保存，其余校验规则、名称及数据表内容保留。普通单条断链保留原工作簿实例。单簿权限切换对照中，前台在切换过程中始终保有一个工作簿，启用宿主提示时也通过核验。[全选断链](../C-01-ExcelIterate/build/20261204-link-keep-open/WPS-form-all.log) · [普通单条断链](../C-01-ExcelIterate/build/20261204-link-keep-open/WPS-form-single.log) · [权限切换](../C-01-ExcelIterate/build/20261204-link-keep-open/LinkWindowAlertsProbe.log) · [样本摘要](../C-01-ExcelIterate/build/20261204-link-keep-open/desktop-digest-verified.txt)

WorkbookToolsProbe 通过 525 项断言，覆盖访问权限恢复失败时的原字节恢复及继续可写。安装和功能区入口尚未实测。后台门禁登记四项通用前台探针待验收。[后台验证日志](../C-01-ExcelIterate/build/runs/fc8a019a80aa46d6b03fae802683e6ef/validation/G-12.log)

**第 4 轮 · 12 月 4 日 · 链接助手逐条日志及保存后保留工作簿**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 17:47:49 至 17:51:43 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `8382eaf45dab4262bbfa824277ca258d` 和 `bc99adad9ac64817ad4a5d4419bcd94b`。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7108096 字节，SHA-256 为 `3140f140bfd12540e7c1720c1af3395616cb38744a63e82e4a9e7f9d071086be`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261204-link-progress/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261204-link-progress/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261204-link-progress/excel-validate-summary.json)

由 64 位 WPS 打开用户提供的样本隔离拷贝。全选后断开 32 条，失败 0 条；清单保存前连续收到 32 次逐条窗口日志事件，WPS 及保存文件均剩 0 条外链。后台退出后，已保存的工作簿仍为唯一活动簿，窗口可见。另一组在原实例保存普通单条断链结果，其余 31 条保留。其余验证规则及数据工作表签名通过核对，两个桌面文件的 SHA-256 与开始时一致。[32 条实测](../C-01-ExcelIterate/build/20261204-link-progress/WPS-all.log) · [普通单条实测](../C-01-ExcelIterate/build/20261204-link-progress/WPS-single-verified.log) · [桌面文件摘要](../C-01-ExcelIterate/build/20261204-link-progress/desktop-digest-verified.json)

WorkbookToolsProbe 通过 524 项断言，含暂存结果须在目标提交前写入日志的回归检查。实机探针通过本轮正式 DLL 调用生产会话。安装和实际功能区点击尚未执行，后台门禁登记四项通用前台探针待验收。[后台验证日志](../C-01-ExcelIterate/build/runs/bc99adad9ac64817ad4a5d4419bcd94b/validation/G-12.log)

**第 5 轮 · 12 月 4 日 · 链接助手 64 位 WPS 后台启动**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 17:22:25 至 17:27:00 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `106dc2823e354aafaea0c273e526c5ec` 和 `fcc5cc05ae5840acbd8d55c249f40e27`。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7106048 字节，SHA-256 为 `6fc37ed844c0c41aba3d434f954c6823b93ea913a2062a739bca69091c03b19b`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261204-link-background/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261204-link-background/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261204-link-background/excel-validate-summary.json)

在 64 位 WPS 中，正式 DLL 从 Registry64 找到启动命令。测试 DLL 模拟缺少启动注册项后，从前台进程所属安装目录找到经签名核对的 et.exe。两组均确认前后台使用同一份 64 位 et.exe，两个连续暂存请求复用同一后台进程，释放会话后该进程退出。两组分别对 N 盘隔离副本执行生产会话，均断开余下 32 条外链，失败 0 条。保存重开后，文件包与 WPS 均报告 0 条外链。其余 20 条验证规则、无关名称及数据工作表的值、公式、格式和布局通过比对，原件摘要与本轮捕获的副本一致。[Registry64 实测](../C-01-ExcelIterate/build/20261204-link-background/WPS-64bit-normal.log) · [缺注册项实测](../C-01-ExcelIterate/build/20261204-link-background/WPS-64bit-missing-registration.log) · [原件摘要核对](../C-01-ExcelIterate/build/20261204-link-background/original-digest-verified.txt)

WorkbookToolsProbe 通过 523 项断言，DataMigrationProbe 通过 402 项断言。实机探针使用当前已安装的后台回连模块和本轮调用代码。安装和功能区点击尚未执行，后台门禁登记四项通用前台探针待验收。[后台验证日志](../C-01-ExcelIterate/build/runs/fcc5cc05ae5840acbd8d55c249f40e27/validation/G-12.log)

**第 6 轮 · 12 月 4 日 · 链接助手全选断链与失效下拉验证**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 15:52:28 至 15:57:07 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `8a6341b536cd460185261185f6342c9e` 和 `b0eb2244133e4e85b160de18d191d100`。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7101440 字节，SHA-256 为 `5b425dc994a8924504186c1836717bd6b43fa7332b26d0e71a5d9c338252ed3a`。应用与部署清单双签及五载荷通过核验。[BAT 日志](../C-01-ExcelIterate/build/20261204-link-all/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261204-link-all/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261204-link-all/excel-validate-summary.json)

WPS 副本复现旧版第 10 条保存后仍保留失效下拉的外链。保全副本在 N 盘独立目录运行生产会话，目标打开与关闭时均成功断开 41 条。故障后的副本成功断开剩余 32 条。三组重开后，保存包和 WPS 都报告 0 条外链。其余 20 条验证规则、非外链名称及数据工作表的值、公式、格式和布局通过比对。原件与任务开始时的摘要一致。[旧版复现](../C-01-ExcelIterate/build/20261204-link-all/WPS-baseline-full.log) · [打开簿](../C-01-ExcelIterate/build/20261204-link-all/WPS-confirmed-full-open.log) · [关闭簿](../C-01-ExcelIterate/build/20261204-link-all/WPS-confirmed-full-closed.log) · [余下 32 条](../C-01-ExcelIterate/build/20261204-link-all/WPS-confirmed-resume-32.log) · [原件与备份摘要](../C-01-ExcelIterate/build/20261204-link-all/original-digest-verified.txt)

WorkbookToolsProbe 通过 523 项断言，覆盖失效验证、多区域、同名历史路径与未执行状态。后台模式登记四项待前台通用验证。安装和功能区点击尚未执行。[后台验证日志](../C-01-ExcelIterate/build/runs/b0eb2244133e4e85b160de18d191d100/validation/background-validation.log)

**第 7 轮 · 12 月 4 日 · 链接助手同名外链断链**

Excel 单项目 `AA-Program/一键重建并打包.bat --mode full` 于北京时间 15:09:18 至 15:13:28 执行，退出码 0。G-11、G-12 通过，运行标识分别为 `35db96efcf864883a0541e7c20c93cf1` 和 `0d0744a3664548e2aa0bd15fa9c138aa`。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7087616 字节，SHA-256 为 `2541a6dcfad52eb2fdbca0c71fd59fe7f0ffdb8a619310ba4a19e913bdc01086`。应用及部署清单双签和五载荷核验通过。[BAT 日志](../C-01-ExcelIterate/build/20261204-link-source-identity/excel-full-bat.log) · [重建摘要](../C-01-ExcelIterate/build/20261204-link-source-identity/excel-rebuild-summary.json) · [验证摘要](../C-01-ExcelIterate/build/20261204-link-source-identity/excel-validate-summary.json)

在 N 盘独立目录复制税费样本，由 `SourceIdentityProbe.exe` 以样本原件路径和 `open` 或 `closed` 模式运行生产会话。旧 DLL 在同三行复现同名外链误拦截。本轮 DLL 在已打开和关闭目标两种场景下均成功断开 3 条、跳过 38 条、失败 0 条。重开后 WPS 仍只报告其余 38 条关系。四个无依赖名称随选中关系移除，数据工作表的值、公式、格式及布局通过比对，原件 SHA-256 一致。[旧版复现](../C-01-ExcelIterate/build/20261204-link-source-identity/WPS-baseline-confirmed.log) · [打开簿](../C-01-ExcelIterate/build/20261204-link-source-identity/WPS-packaged-open.log) · [关闭簿](../C-01-ExcelIterate/build/20261204-link-source-identity/WPS-packaged-closed.log) · [原件摘要核对](../C-01-ExcelIterate/build/20261204-link-source-identity/original-digest-verified.txt)

WorkbookToolsProbe 通过 514 项断言，包含同名来源、短名称残留、名称依赖和路径冲突。R-30 分类自检通过 53 项。后台模式登记了四项前台通用探针待验收，安装及 WPS 功能区点击尚未执行。严格证据检查发现工作区已有 24 个历史日志缺失，本轮 8 个证据链接均可达。[后台验证日志](../C-01-ExcelIterate/build/runs/0d0744a3664548e2aa0bd15fa9c138aa/validation/background-validation.log)

**第 8 轮 · 12 月 3 日 · 批量复制后台启动、进度与路径清单**

XyCabin 联合 BAT 选择「2. 完整验证」，北京时间 16:48:38 至 16:53:47，退出码 0。G-11 和 G-12 通过，联合重建标识 `dd89fa13d8944d4e9d8cc1548e733006`，G-23 标识 `deac732c3c10439bb3ef4a83e6d0e2ff`。版本 0.9.9.8，`Excel_Iterate_Setup.exe` 为 7084544 字节，SHA-256 为 `87e029ee70a88ce65d1cdd19220e04bd282cec1ad24e757c7b8257338122faf4`。 部署和应用清单双签名、五载荷与内嵌资源经 G-23 核对。[联合 BAT 日志](../C-03-Website·Xycabin/build/20261203-migration-startup-release/joint-bat.log) · [重建摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/last-run-summary.json) · [G-23 摘要](../C-03-Website·Xycabin/build/20261203-migration-startup-release/validate-run-summary.json)

WPS 12.1 使用自建工作簿验证 32 位调用跨视图、COM 启动项缺失和注册程序启动失败。每组通过生产窗口的预检和复制，核对 5 个目标的数值、备份字节与源文件摘要。探针使用当前已安装的后台回连模块与本轮调用代码。安装效果单列。[32 位跨视图](../C-01-ExcelIterate/build/20261203-migration-background-startup/CrossView.log) · [COM 启动项缺失](../C-01-ExcelIterate/build/20261203-migration-background-startup/MissingRegistration.log) · [注册程序启动失败](../C-01-ExcelIterate/build/20261203-migration-background-startup/BrokenRegistration.log)

**第 9 轮 · 12 月 2 日 · 审计工具箱清单导入与报表窗口**

Excel 单项目从 `AA-Program/一键重建并打包.bat` 以完整后台模式运行，北京时间 12:54:09 至 12:58:19，退出码 0。G-11 通过，运行标识 `672a2475aac24a9880bcd9d8613510e1`，耗时 57.4 秒。G-12 通过，运行标识 `d7c87de63e374d59ac928532120bb081`，耗时 192.4 秒。版本 0.9.9.8，安装包 7035904 字节，SHA-256 为 `3ac558ae5fe0c69f8ce88771ee0dac375af08ea49516d4e26e6c16ccf13bad77`。部署清单和应用清单通过 SHA-256 双签验证。G-12 按后台模式登记的四项前台通用探针见摘要。同日北京时间 13:31 至 13:38 按联合完整模式重建两产品与站点，G-01～G-22 通过（运行标识 `ba398e8407ef49808303dd70f88e3f65`），收尾 G-23 通过（`00f25212bea64e62bebf5b2c91a4ed24`），交付包更新为 Excel 7,035,904 字节、SHA-256 `7cf66ae5f29b54d84add95960d5c198353120843e754ba03420a11b32c5ddfa8`；上文 12:54 的单项目构建为同源代码的前一轮产物。[BAT 日志](../C-01-ExcelIterate/build/audit-toolbox-build.log) · [G-11 摘要](../C-01-ExcelIterate/build/rebuild-run-summary.json) · [G-12 摘要](../C-01-ExcelIterate/build/validate-run-summary.json)

用本轮构建的加载项在 WPS 表格中只读核对桌面《链接地址.xlsx》的 `外部链接!A3:A79`。77 格对应 77 个不同路径，61 个工作簿可读取，16 个原路径找不到文件，清单前后摘要相同。EAS 挂载的 N 盘自建样本经过正式窗口导入，修正、重试和取消均通过。目标 B2 在三轮复制中依次为 11／7／33（中间缺项）、11／11／33（重复源路径）和 10／7／30（按文件名逆序匹配并重算）。每轮还原后，全部目标文件均与原件逐字节一致。[77 格逐项核对](../C-01-ExcelIterate/build/audit-path-cells.csv) · [N 盘实测](../C-01-ExcelIterate/build/path-list-live.log)

五个功能区回调均打开对应窗口。用自建架构、模板和公司明细核对单体模板 16 项、合并模板 17 项、综合报表 20 项及合并批量链接 31 项。Notes 原生链接 104 项和 WPS 综合实测 145 项通过。27 项窗口检查覆盖返回修改、重新预检、Notes 中间公司预留、最小宽度和模拟 150% 缩放。旧报表预设成功载入。R-30 源码归属及 B4 通过，自检 53 项通过。[五个窗口](../C-01-ExcelIterate/build/audit-five-windows.log) · [布局与预留位置](../C-01-ExcelIterate/build/audit-report-layout.log) · [综合报表](../C-01-ExcelIterate/build/audit-workflow.log) · [Notes 实测](../C-01-ExcelIterate/build/audit-notes.log)

**第 10 轮 · 12 月 1 日 · PR #26 同步上游与一键报表回归**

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
