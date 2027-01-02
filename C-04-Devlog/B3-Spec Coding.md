**编码规范与验收门禁（Spec Coding）**

本文件是项目的工程 Spec，保留 B3 逻辑编号，规定编码、构建、验证及交付约束；R/G 编号及执行边界沿用，H 清单仅登记冗余清理与代码优化两项。具体功能行为与使用说明在 A、B1、B2 中维护。

门禁条目分两类：**R-xx** 由门禁自动核对（verify_devlog 注册表与重建门禁）；**H-xx** 由人工核对或作为方法指引，不参与自动门禁。除此之外只保留门禁总览表、规则正文与示意图。G 是执行关口，一个 G 可执行多个 R；H 永不映射 G。

# 一. Word与Excel共享门禁

## 1. 文档、编号与经验更新

### (1). 统一重建门禁总览

按执行范围选取表内条目并自上而下执行，实际次序、条款与失败语义必须与本表一致；build 为常规重建，delivery 为正式产物收尾，developer 为显式开发自检；区间写法（如 R-01–R-16）含区间内全部编号；缓存命中保留原检查时间，--skip-ui、缺少 node 等既定跳过须在运行摘要中记录理由。

| 编号   | 门禁              | 执行入口                                                  | 对应条款                          | 失败语义              | 执行范围 |
| ---- | --------------- | ----------------------------------------------------- | ----------------------------- | ----------------- | --- |
| G-01 | 六份文档与规则注册表      | devlog_probe→verify_devlog.py                         | R-01–R-16、R-20                | FAIL              | build |
| G-02 | 公共实现与功能源码分类 | verify_shared.py                                      | R-15、R-30                     | FAIL              | build |
| G-03 | 三个 CMD 入口契约     | workflow_probe.py                                     | R-23                          | FAIL              | developer |
| G-04 | 加载项身份预检         | delivery.projects()                                   | R-17                          | FAIL              | build |
| G-05 | 清理机制回归（隔离夹具）          | cleanup_probe                                         | R-21                          | FAIL              | developer |
| G-06 | 缓存收据核对          | cache_probe                                           | —                             | FAIL              | developer |
| G-07 | 清理审阅机制回归（隔离夹具）            | cleanup_review_probe                                  | R-21                          | FAIL              | developer |
| G-08 | 构建前文档指纹         | input_fingerprint                                     | R-20                          | FAIL              | build |
| G-09 | 网站快照构建          | site_core.build                                       | R-14                          | FAIL              | build |
| G-10 | 快照网页门禁          | site_probe --html 快照                                  | R-22                          | FAIL+SKIP(node)   | build |
| G-11 | Excel 重建链       | C-01/AC-Original Code/rebuild.py                                       | R-16、R-17、R-18、R-19、R-30      | FAIL(HIT 保留原检查时间) | build |
| G-12 | Excel 后台验证      | C-01/AC-Original Code/validate.py --background                         | R-17、R-25、R-26、R-27、R-28、R-29、R-30 | FAIL              | build |
| G-13 | Excel 五载荷与内嵌资产  | verify_payload→PayloadProbe.exe                       | R-18、R-24                     | FAIL              | build |
| G-14 | Word 重建链        | C-02/AC-Original Code/rebuild.py                                       | R-16、R-17、R-18、R-19、R-30      | FAIL(HIT 保留原检查时间) | build |
| G-15 | Word 后台验证       | C-02/AC-Original Code/validate.py --background                         | R-17、R-25、R-26、R-27、R-29、R-30 | FAIL              | build |
| G-16 | Word 五载荷与内嵌资产   | verify_payload→PayloadProbe.exe                       | R-18、R-24                     | FAIL              | build |
| G-17 | 下载页组装与两包核对      | attach_installers+embedded_snapshot+verify_installers | R-24                          | FAIL              | build |
| G-18 | 下载页网页门禁         | site_probe --html 完整页                                 | R-22                          | FAIL+SKIP(node)   | build |
| G-19 | 发布前文档指纹         | input_fingerprint                                     | R-20                          | FAIL              | build |
| G-20 | 事务发布            | delivery.publish                                      | —                             | FAIL(回滚)          | build |
| G-21 | 发布后布局门禁         | layout_probe.verify（全流程仅一次）                           | R-02、R-23                          | FAIL              | build |
| G-22 | 缓存提交与运行摘要       | build_cache.commit+两份 summary                         | R-20                          | FAIL              | build |
| G-23 | 正式产物收尾核对 | validate.py：交付记录、verify_package、verify_payload、verify_installers | R-14、R-17–R-20、R-24 | FAIL | delivery |

默认控制台每关一条结果，依次显示编号、状态、与本表同源的名称、对应 R 条款及耗时；完整子检查输出写入本轮日志，失败展示所属 G、错误摘要和日志位置。`--verbose` 在三个批处理及构建／验证命令中显示完整日志。交互终端的长关口仅更新当前进度行。G-05、G-07 只验证隔离夹具中的清理机制，不对真实项目启动盘点或删除。

联合入口由 rebuild 执行 build 范围的 18 个 G，末尾 validate 独立执行 delivery 范围的 G-23，默认合计 19 个。G-03、G-05、G-06、G-07 只由 validate.py --developer-checks 执行，不在日常打包复跑；G-23 实际读取正式产物核对交付记录、版本、项目统一发布者（指纹与公开 signing.json 一致）、清单双签名、五载荷、资源及网页两包字节，业务回归只在 G-12／G-15 各执行一轮。单独 Excel 入口仅显示实际执行的 G-11、G-12，Word 入口仅显示 G-14、G-15。

运行摘要采用 schema 3，增加 profile 执行范围，保留运行标识、有序 gates、各关口状态／耗时／日志、缓存原证据时间及未执行原因和旧字段。开发自检单独保存 development-run-summary.json，不覆盖交付摘要。schema 2 按旧完整流程解释，不改写历史日志。日志按运行标识和 rebuild／validation／closing 阶段隔离，收尾复查不能覆盖重建证据；新摘要按实际顺序核对，旧摘要仅作历史兼容。部分网站验证不能视为完整 G-23 成功。

### (2). 人工核对与方法指引总览

H-01 冗余清理与 H-02 代码优化是仅有的两项人工专项，不映射 G、不自动执行、不生成自动通过结论。只有用户明确提出对应任务时才启动，讨论规则、修改文档或普通构建不触发专项。普通构建按正文顺序显示两项“本轮不适用”；登记及汇总完整性的只读核对不代表已执行人工专项，不设置自动清理或优化参数。

| 编号 | 主题 | 适用任务 | 人工触发条件 | 核对方式 | 证据 | 构建显示 |
| --- | --- | --- | --- | --- | --- | --- |
| H-01 | 冗余清理 | 专项冗余清理 | 用户实际要求“启动冗余清理”并指定或采用默认范围 | 核对候选四条件、五类盘点、隔离验证与删除边界 | 用户指令、清单、cleanup-review 与验证日志 | 本轮不适用 |
| H-02 | 代码优化 | 明确范围的优化任务 | 用户明确要求代码优化、重构、性能改进或去重 | 核对目标与基线、依赖用途、行为回归及改进结果 | 用户指令、修改前后差异、回归与适用的性能记录 | 本轮不适用 |

**R-01** C-04-Devlog 恰好六份：B0-Entry、A-UserGuide、B1-Project-Files、B2-DevExperience、B3-Spec Coding、B4-Code Index；三个项目内不得保留文档副本。仓库根 AGENTS.md 只放指向 B0 的指针，B0 只放阅读顺序与按角色分流。

**R-02** 仓库根目录仅保留必要文件与目录：可见业务目录限于 C-00-Shared、C-01-ExcelIterate、C-02-WordUpdater、C-03-Website·Xycabin、C-04-Devlog；AGENTS.md、README.md、LICENSE、.gitattributes、.gitignore、verify_devlog.py、verify_shared.py 是现行协作、许可、校验所必需的根级文件，Git 元数据与 Agent 记忆/协作文件只放在 .git、.workbuddy 等既定隐藏目录。除上述现行必要项外不得新增根级文件或目录，GitHub 协作文件归入既有 GitHub 配置目录；脚本、探针、日志、截图、临时下载及发布命令不得创建根级 build 或其他临时散件。

两个 WPS 加载项（C-01-ExcelIterate、C-02-WordUpdater）根目录只保留 AA-Program、AB-Graphic、AC-Original Code，网站项目（C-03-Website·Xycabin）根目录只保留 AA-Program、AB-Resource、AC-Original Code（C-03 旧目录 AB-Graphic 出现即失败），三者均可按需新增唯一的 AD-Temporary Space；不得保留产品根级脚本、project.json、src、lib、build、__pycache__、日志或产品级 .workbuddy。AA-Program 只放配置器、启动器和正式产物；加载项 AB-Graphic 只放 PNG、SVG、README.txt、.gitkeep；网站 AB-Resource 必须包含且仅包含四个一级目录 D1-Graphic（按栏目归档的图片及四份既定运行期图集 ZIP）、D2-Solution（按功能域建一级子目录存放的按钮与页面实现方案，强制校验同名 .html 与 .md 成对存在）、D3-Video（按栏目归档的视频）和 D4-Music（按用途归档的音频），以及必要的 README.txt、.gitkeep；AC-Original Code 统一存放产品 project.json、薄入口、加载/生成源码、安装与验证工具、必要 lib 依赖及按菜单归类的功能源码，其中基础设施位于 AC-Original Code/src，依赖位于 AC-Original Code/lib，功能树沿用既有分类。AD-Temporary Space 统一存放 build、scr、缓存、日志、截图、探针输出、暂存包和其他可再生成临时文件；整目录在仓库根 `.gitignore` 中忽略，严禁纳入 Git 提交与推送，开发者可随时删除其内容而不影响最新版本从源码重新构建（仅 `--strict-evidence` 严格审计与本机网站原包换机预检按需依赖对应 `build/` 文件）。产品构建写入本产品 AD-Temporary Space/build，跨项目构建、发布与验证证据写入 C-03-Website·Xycabin/AD-Temporary Space/build，根级 build 出现即布局失败。整体迁入的网站根级旧 build 只能封存于 C-03-Website·Xycabin/AD-Temporary Space/build/root-build-preserved-YYYYMMDD；其中历史文件不作为现行维护副本，稳定版本确认后按 H-01 清理，不把 AD 当作长期无序堆积区。

后续所有 Agent 修改均须遵守“先分类、后创建、同步引用、复核归位”：不得随意新建文件、平行目录或便利副本；确需新增时先归入上述唯一责任目录，并在同一修改中更新构建、索引、文档链接与忽略规则。网站正式产物保存在 AA-Program；发布核验只允许在 C-03-Website·Xycabin/AD-Temporary Space/build/release-audit/<批次>/ 的 backup/XyCabin.html 和 downloaded/XyCabin.html 保留同名审计副本。AP1-程序、AP2-美工、AP3-说明、icons、src/documentation 出现即失败。

**R-03** 标题最多五级，同级连续编号、新父级重置，编号后一个半角空格；代码围栏内不参与编号。层级为 `# 一.` → `## 1.` → `### (1).` → `#### a.` → `##### i.`，不跳级、不为凑层级拆短句。

**R-04** 顶部只允许一处“最后更新”日期，正文不得出现其他 ISO 日期；B1 必填。

**R-05** B1 四个一级章节；Excel-Iterate 与 WordUpdater 两章各含“版本摘要”，版本三段升序、同章不重复、每行 trim 后不超过 200 字。

**R-06** A-UserGuide 恰好三章，依次为 Excel-Iterate、WordUpdater、XyCabin。

**R-07** B2 四个一级章节；B3 两个一级章节；B4 两个一级章节依次为 Excel-Iterate 与 WordUpdater。

**R-08** 一级章节标题决定范围：含 Excel-Iterate→excel、WordUpdater→word、XyCabin→site；其余必须是登记过的共享标题（B1“Agent及开发者接手概览”、B2“Word与Excel共享开发经验”、B3“Word与Excel共享门禁”）。未知标题或同时命中多个产品即失败。

**R-09** 概览取文档标题与日期之后的首段；A-UserGuide 取一级标题前的导言段，B1 与 B2 取首章后的首段；为空即构建失败。

**R-10** 每个项目档案恰好一处“### (n). 最近十轮交付证据”；内嵌前整节剔除，B1 共三处。每处按时间倒序只保留最近十次的交付证据和记录：一轮由一条「**第 N 轮 · M 月 D 日 · 主题**」标记及其后的全部附属段落组成，N 从 1 连续编号；新增一轮超过十轮时删除最旧一轮及其附属记录，`build/` 中的日志、摘要与安装包不裁剪。verify_devlog.py 核对三处标题、每处轮数不超过十及编号连续；历史归档的旧标题“本轮交付证据”仍能被内嵌剔除逻辑识别。

**R-11** 文档不得出现 HTML 注释，也不再使用 scope、agent-overview、delivery-audit 标记。

**R-12** 文档内本地链接与标题锚点必须可达；审计证据在源码携带时可缺，正式 strict-evidence 要求齐全。

**R-13** 内嵌至加载项的文档图片只允许各项目 AB-Graphic 下的 PNG、SVG；禁远程地址、绝对路径、越界路径与重解析点。网站资源通过相对路径链接至 `C-03-Website·Xycabin/AB-Resource` 对应分区。

**R-14** 内嵌资源清单、文档与图片摘要必须与实际字节一致；A-UserGuide 与 B2 各整份内嵌一份，图片按摘要去重。

**R-15** 公共源码和构建实现只在C-00-Shared维护，C-01/C-02经@shared/直接引用；产品仅保留薄入口、专属及生成源码。verify_shared拒绝公共实现副本、缺失或越界引用并核对必要公共二进制依赖；SourceLayoutProbe验证同一公共改动使两产品缓存失效。共享经验在B2、B3各只保留一份。 功能分类规则与执行入口统一见 R-30。 构建、后台允许范围与验证参数共同消费 tool_catalog 和产品 project.json，禁止另建平行允许清单；共享坐标组件只提供语法转换，业务限制在调用层维护。

**R-16** 版本唯一来源是各项目配置器的 INSTALLER_VERSION，三段 A.B.C（每段 0～65534，底层 .NET/VSTO 编译与清单自动补末段 0），安装器、加载项、网站与文档同源；以后每次 Agent 完成修改并正式构建交付时，受影响产品的版本号默认增加 0.0.1（第三段加 1，逢 9 进 1，例如 1.0.9 递增为 1.1.0，1.9.9 递增为 2.0.0），用户另行指定版本号时以用户指令为准；仅改文档或未交付诊断不递增；同步更新 B1 版本摘要与网站 PRODUCTS 版本表。

## 2. 重建、签名与交付

**R-17** 修改后按受影响的加载项选择重建入口。只改 Excel-Iterate 时运行 [Excel 一键重建并打包](../C-01-ExcelIterate/AA-Program/一键重建并打包.bat)，只改 WordUpdater 时运行 [Word 一键重建并打包](../C-02-WordUpdater/AA-Program/一键重建并打包.bat)，二者同时修改时分别运行两条产品 BAT。影响两款加载项的公共实现或构建改动也执行两条 BAT。随功能更新的说明与专属测试按对应产品归属。单项目 BAT 默认完整重建，按本产品生成的内嵌网站快照执行后台验证，以 Excel 的 G-11／G-12 或 Word 的 G-14／G-15 及退出码 0 为交付依据。单项目交付只要求本产品安装包，站点源码仍用于内嵌资源。

用户明确要求运行 [网站联合重建并打包](../C-03-Website·Xycabin/AA-Program/一键重建并打包.bat) 时，选择「2. 完整验证」，同轮生成 Excel_Iterate_Setup.exe、WordUpdater_Setup.exe 和 XyCabin.html。联合交付要求退出码 0、18 个构建关口及独立 G-23 通过，两个产品后台回归各执行一轮。现场验收单列记录。

产品构建链为配置器 → build.py → resign.py → build_installer.py → 后台验证。两产品沿用同指纹和同发布者 CN=Xymircai WPS Addins Dev。公开的 C-00-Shared/signing/signing.json 记录主题、指纹、PFX 文件名和摘要。PFX 与口令文件 signing.local.json 留在本机，由 Git 忽略。resign.py 先核对配置器指纹、固定证书及私钥。证书缺失时校验本机 PFX 摘要，通过标准输入传送口令，导入当前用户个人证书库并复检。缺少签名材料时停止签名。每次编译后重签两份清单，csc 的新 MVID 会改变 DLL 摘要。

构建前固定签名配置和全部非审计输入。正式交付使用对应 BAT 的完整模式，Python 单步运行用于诊断。B1 对应项目的「最近十轮交付证据」记录实际执行的入口、模式、起止时间、退出码、关口与运行标识、成果大小和 SHA-256，并链接日志与摘要；只保留最近十次的交付证据和记录，按 R-10 的轮次标记倒序滚动，超出十轮删除最旧一轮。回填证据后核对非审计正文摘要。正式输入再次变化时按影响范围重建。

**R-18** 安装器内嵌主 DLL、Utilities、Office.Core、应用清单、部署清单共五载荷，版本与 DLL、清单一致。

**R-19** 清单保留 customHostSpecified、GAC 依赖与 vstav3/vstov4 结构；ThisAddIn 作为 vstav3 入口，FullTrust 由 VSTO 运行时授予，不在应用清单中声明。依赖与入口 identity 从实际 PE 元数据读取，codebase 文件名不能当程序集名；名称、版本、文化、架构、token 及引用到随包 DLL 的 AssemblyRef 必须相符。未强签依赖不带 token；签后读顶层 identity 重建 vsto 引用，记录 manifest 精确大小与 SHA-256 Base64 摘要；UTF-8 BOM、CRLF。SignCmi 采用 SHA-256，两清单分别有 StrongName 与 Authenticode 签名；ValidateManifest 解析并转储清单结构，ValidateXmlSig 校验整清单及 license 绑定。

### (1). 门禁一致性与构建期保护

**R-20** 实际执行的门禁集合、次序与失败语义必须与本文件 一.1(1) 门禁总览表的对应 profile 逐项一致：表内门禁缺失且无记录的跳过条件、执行表外门禁或次序不符，均按失败处理。verify_devlog.py 在每次重建预检时核对上一轮 last-run-summary.json 与属于该轮的 validate-run-summary.json，新摘要拒绝缺项、重复、未知编号、乱序及失败后继续执行；既往失败保留诊断，修复后的重试仍完整执行；缓存复用保留原检查时间，不声称本轮重测；--skip-ui、缺少 node 等既定跳过条件须在摘要中记录理由。日常 rebuild/validate 显式 `--background`，DialogSizesProbe `--core` 在产品业务回归中仍必需，完整预览与拖动单列；`--skip-ui` 只跳截图不保证后台。

## 3. 验证、缓存与证据边界

### (1). 实机 COM 验收

**R-29** 探针边界：离线探针不得连接或启动 WPS；实机探针必须经 LiveProbeSafety 夹具（src/tools/LiveProbeSafety.cs 与对应实机探针）建立会话，自建样本由 Own 托管、逐次 ReleaseComObject、finally 恢复 Visible/DisplayAlerts/ScreenUpdating/EnableEvents，失败保留样本与日志；两项目后台验证各执行一次 LiveProbeSafetyFixture（G-12/G-15）。

### (2). 弹窗维护规范

**R-25** 交互弹窗样式红线：src/addin 交互弹窗不得出现 TopMost=true、ShowInTaskbar=false、MinimizeBox=false（`WS_EX_TOOLWINDOW` 会在 WPS 宿主线程抢焦点，表现为单元格无法键入、功能区子菜单点不开）；Excel 侧由 DisciplineProbe C 段（交互弹窗白名单）与 TrackerProbe 源码扫描及构造断言核对，Word 侧由 LinkViewFormProbe 同款扫描核对（G-12/G-15）。

**R-26** 弹窗登记完整性：加载项自有 Form 子类必须在 DialogCatalog（DialogSizes、DialogPreviewFactory、dialog_catalog_probe、GridHeadersProbe 链）登记；探针核对 Form 集合与目录键（G-12/G-15）。

## 4. 冗余文件清理

**H-01** 冗余清理：只有用户实际要求“启动冗余清理”才触发盘点或删除；讨论规则、改文档或构建不触发。默认范围三个项目，另指定从其指令，项目外原图、用户配置及缓存不自动纳入。候选须同时满足生命周期结束或可有效再生、不在现行依赖闭包、独有经验与恢复信息已归并、隔离排除后从保留输入无旧 build 重建及适用验证通过；旧日期、old/backup 文件名、build 目录或搜不到引用不足以证明可删。按实际字节从大到小分必要输入、当前产物、有效证据、可删历史及未确认五类核对用途与摘要；职责不同的公共副本不能因同 SHA 删除，项目内移动不算释放。私钥、证书、C-00-Shared/signing/ 内的公开配置和本机 PFX、signing.local.json、必要依赖与未完成恢复资料始终保护，公共 CA 的 .pem 不按扩展名误作私钥。fixture-state 必须真实结束，cleanup-review 绑定源码指纹、逐文件摘要、用途与经验结论、隔离成功证据及原日志摘要。删除前复核绝对路径在指定项目内，不删项目根、不跟随联接、不碰项目外文件；探针成功仅释放自建临时文件，失败保留诊断与恢复资料。验收：核对正向指令、候选四条件、五类清单、隔离验证及路径边界，按 R-21 执行；默认不适用。证据：用户指令、schema 3 清单、cleanup-review、隔离重建及实际删除、失败、保留和字节差记录。

**R-21** 执行顺序：记录范围、版本、用途、数量、字节、摘要→归并经验修引用→隔离排除候选完成重建、签名、载荷、资源验证→Website `AC-Original Code/src/tools/cleanup.py --dry-run` 生成 schema 3 五类清单→逐项审阅→`--apply` 读同一清单复查→复核正式产物与链接并报告实际删除、失败、保留及字节差。清单后的输入或目标变化须重新盘点。网站入口为 `AC-Original Code/src/tools/cleanup.py --dry-run` 与 `--apply`，范围含三个项目。

## 5. 格式维护规范

### (1). 弹窗中数据网格的格式规范

**R-27** 弹窗网格表头与列宽：生产网格（Excel 13 张、Word 2 张）表头完整单行、居中、默认加粗；用户显式关闭粗体时尊重其选择，字号、字体、颜色与表头文字可自定，但不得因此换行或截断；单行表头高度按实际字体、字号与 DPI 重测，不上下裁剪。列宽下限按表头字体、文字、内边距与排序图标测量，覆盖 Fill、复选、下拉与按钮列；手动缩窄不得低于完整表头宽度，超出窗口以横向滚动查看。文件提取名称正文仍按当前字体 30 个“0”加内边距适配（通常下限 50 逻辑像素），表头更宽时优先表头；新扫描重启适配周期，本周期尊重已手调列宽。两项目 GridHeadersProbe 构造真实生产控件核对，Feature099Probe 默认运行即执行 GridHeaderChecks（G-12/G-15）。

本仓库后续所有 Agent 开发功能弹窗时，新增或修改的表格，其表头与正文均须水平、垂直居中。可编辑单元格在输入状态也须居中。验收须查看实际窗口的默认样式及可编辑单元格的输入状态。

![弹窗数据网格表头格式的离线控件渲染](../C-01-ExcelIterate/AB-Graphic/格式规范-弹窗网格表头-离线渲染.png)

上图为“设置OCR前缀”的离线生产控件渲染：表头完整、单行、居中加粗；非真实 WPS 截图，不作为宿主交互验收证据。

### (2). 程序所新生成工作表的格式规范

**R-28** 程序生成工作表格式（合并抵消报告；普通结果表沿用 WorkbookUi.StyleHeader 浅底深字，不套本节）：首行为合计行，金额列写 `=SUBTOTAL(9,<数据首行>:<工作表末行>)`，Times New Roman 11、套会计格式、垂直居中、不设边框、按默认行高；表头居中、加粗、单行，填充 `#4874CB`、白字、Times New Roman 11，行高保留 26 磅下限，空结果仍显示表头；数据行 Times New Roman 11、不加粗，金额列会计格式 `_ * #,##0.00_ ;_ * \-#,##0.00_ ;_ * "-"??_ ;_ @_ `，垂直居中；往来抵消与收入成本抵消的差异/结果表（含层级输出与集团汇总表）的表头及全部非金额数据列水平、垂直居中（合并表头按合并区逐格确认居中），金额列保留会计格式右对齐；表头与数据区边框左缘 medium、内部 slantDashDot，表头顶边 medium，合计行无边框。数据、字体、数字格式与超链接完成后对含表头与全部数据的输出范围 AutoFit（最后一行最长值与隐藏行参与；隐藏行临时显露须在 finally 恢复原 Hidden）。宿主 AutoFit 只作基线：`WorkbookUi.FitOutput` 再按表头与正文的实际渲染文字宽度（单行、含最小内边距与筛选箭头余量）逐列计算更贴合的 `ColumnWidth`，用宿主 `Range.Width / ColumnWidth` 运行时自标定单位，并按 `measure-columnwidth.ps1` 同款量化逐列观测宿主 AutoFit 像素留白（`Range.Width × DPI / 72 − 文字渲染宽`）、真实 DPI 与 255 上限，从「不截断的最小留白」推导本次安全余量（上下限由 `PreciseMarginPixels` 与 `MinimumMarginPixels` 约束），回写 `Math.Min(AutoFit 基线, 实测值)` 且不超过 255。校准逻辑已内置于加载项，脚本实测产物只用于复核、不是运行前提；宿主不可观测时沿用保守常量。这是按实测逐列回写，不是回写固定列宽常量；五类输出表（外部链接、OCR提取结果、文件批量命名、高筛结果、目录）统一适用。非文本 NumberFormat、宿主不可标定或测量失败时保留 AutoFit 基线；超长正文仅对本程序输出区域换行并适配行高；状态列回写只影响状态列。Feature099Probe 默认运行执行 OutputFormatChecks，WorkbookToolsProbe 的 PreciseWidthChecks 核对精确贴合、运行时自校准与回退，DisciplineProbe A 段扫“写入后必套样式”（G-12）。

![程序生成工作表的表头与全数据列宽适配构造示意](../C-01-ExcelIterate/AB-Graphic/格式规范-生成工作表-构造示意.png)

上图为构造示意：表头单行、居中加粗，列宽按表头与全部数据适配；非真实 WPS 截图。[可编辑SVG](../C-01-ExcelIterate/AB-Graphic/output-format-maintenance.svg)

## 6. 功能源码分类与代码索引

**R-30** 两个加载项的功能源码必须按“选项卡→分组→菜单→末级功能”存于 AC-Original Code。配置器是菜单层级与稳定 ID 的来源；project.json 的 code_layout 按节点 ID 登记英文 PascalCase 目录名，features 记录叶子入口、实现依赖与验证入口。显示名称和同层排序不改变目录身份。feature_index 根据真实菜单 ID 推导完整目录并核对实际源码，不能只靠层数相同或手填路径通过。

每个末级功能具有唯一实际按钮回调与图标回调，入口、专属实现和索引必须指向参与编译的同一物理源码。每份 AC 源码均须归属功能或合法父菜单图标入口；父菜单目录只承载该菜单接线。拆分按钮以主命令作为稳定叶子，运行时方案不登记为独立功能。管理入口及图标必须与主命令同目录、同入口，配置器校验其专属回调。共用业务代码由至少两个功能引用，并位于使用功能的最近公共父目录的 _Shared；跨产品实现仍只在 C-00-Shared 维护并登记公共清单。产品编译源码位于 AC 外时必须命中 feature_index 的基础设施白名单，新增业务实现不得放回 src/addin；测试、安装器和构建工具继续使用各自工程目录。

标准单项目 rebuild、build、validate 均在执行生成、编译或包验证前只读核验本产品和 B4 对应章节；联合重建的 G-02、G-11、G-14 与后台验证的 G-12、G-15 执行本门禁。完整与增量模式均不可缓存跳过，运行摘要记录 R-30 状态和 cached=false；批处理沿同一调用链执行并传播非零退出码。缺映射、目录错误、源码未登记、入口重复、共用位置错误或 B4 过期均中止，不自动修改目录或索引。

新增功能顺序：配置器登记稳定菜单 ID→code_layout 登记英文节点名→按推导目录实现回调与业务→同步 sources/features 和必要的公共清单→显式运行 python C-00-Shared/feature_index.py --write→只读分类核验与负向测试→标准重建和验证。只读命令为 python C-00-Shared/feature_index.py；单产品增加 --project-root 并指定产品目录；--self-test 验证正反例及入口阻断。源码结构可机械校验，算法业务归属仍在代码评审中核对。

## 7. 代码优化

**H-02** 代码优化：只有用户明确要求代码优化、重构、性能改进或去重时才按指定范围启动；讨论规则、记录方法、普通构建及未提出优化要求的其他开发任务不触发本专项。先明确目标、范围与修改前基线，区分生产实现、测试夹具和预览样例，核对编译、依赖及五载荷归属。沿用任务既定的外部行为、接口、数据格式与恢复边界，优先复用已有实现，仅归并已证明重复的构造或移除已确认无用的辅助实现，不新增平行工具链。保留必要的固定输入、独立预期、边界断言与恢复逻辑；通用化样例时保留原触发条件。性能结论须有相同条件下的修改前后数据，其余优化按目标核对结构、重复或维护成本变化。分别统计生产、测试、工具、生成文件及文档变化，共享源码只计一次，保留差异与前后回归证据；不顺带执行冗余清理，也不阻止正常 Bug 修复或其他明确授权的开发任务。验收：核对正向指令、目标范围、依赖用途、行为回归及实际改进，说明限制；默认不适用，不设置自动优化参数。证据：用户指令、修改前基线、分类统计、源码差异、前后回归及适用的性能记录。

# 二. XyCabin 网站门禁

## 1. 文档、版本与经验归属


**R-22** 网站文档直接适用 R-01–R-16；PRODUCTS 版本新到旧，摘要与 B1 对应章节逐字一致，每版 trim 后不超过 200 字，每个功能按 1.、2. 连续编号。凡新增或改动网站图片、视频、音乐或按钮/弹窗/页面 UI 交互方案，交付前须按 B2 第四章第 12 节同步沉淀至 `C-03-Website·Xycabin/AB-Resource` 的 `D1-Graphic`、`D2-Solution`、`D3-Video`、`D4-Music`，且 `D2-Solution` 保持 `.html` 与 `.md` 同名成对完整并通过 R-02（`layout_probe.py`）校验。

## 2. 验证、编码与缓存

**R-23** 三批处理 UTF-8 无 BOM、CRLF、chcp65001，Python 输出 UTF-8；Windows PowerShell 5 入口避免中文无 BOM 误读。网站末尾中文由 Python 的 ASCII 转义命令输出，子任务后重设 65001；编译诊断按实际编码，不把 GBK 推广至所有入口。 后台子进程经 C-00-Shared/process_support 统一以 CREATE_NO_WINDOW 和关闭的默认标准输入运行，显式输入管道保留；编译、签名、验证及嵌套 CMD 均适用。CMD 用例发送合法 1／2，不以非法字符触发系统警告音。后台不主动激活、置顶窗口；GUI 隐藏行为另验，确认有激活行为的探针采用私有桌面。焦点日志仅记录观察，不抢回焦点，不把用户主动点击视为程序激活；原系统音量、终端置顶设置与生产弹窗行为保持用户控制。

## 3. 统一交付与失败恢复

**R-24** 联合交付同轮生成的两 DLL 内嵌 WpsShared.Agent.Home.html 必须逐字节相同，移除独立页 installer-assets 后比较网页正文；两个 DLL 含不同宿主业务，不要求 DLL 字节相同。编译只接受空包数据区，防安装包包含自身；网站产品按独立身份映射，不将 Excel 宿主等同 Excel-Iterate 产品。
