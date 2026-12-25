**可复现开发经验**

# 一. Word与Excel共享开发经验

本章规定两个 VSTO 加载项的环境、功能接线、窗口线程、配置和验证方法。后三章给出 Excel-Iterate、WordUpdater 与 XyCabin 的数据规则和验收步骤。接手时按 [项目档案](B1-Project-Files.md) 选择范围，按 [代码索引](<B4-Code Index.md>) 定位实现。

## 1. 从零构建加载项

### (1). 固定环境与产品身份

1. 在 Windows 上运行 `py --version` 和 `node --version`。使用 Python 3.10 以上、.NET Framework 4.8 及 `%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`，按 C# 5 编译。Python 子进程沿用 `sys.executable`、参数列表和 UTF-8，路径以脚本目录为基准。
2. 按产品 `project.json` 的 `lib` 配置备齐六种引用。核对 VSTO Tools、Common、Common.v4.0.Utilities、宿主 Word 或 Excel、VSTO Runtime 和 Office.Core。安装验收使用完整 VSTO Runtime。
3. 以程序集分别确定安装路径、挂载、用户配置及白名单。Excel 使用 `Excel_Iterate` 与 `ET` 白名单，Word 使用 `WordUpdater` 与 `WPS` 白名单。Office 挂载位于 `HKCU\Software\Microsoft\Office\<宿主>\Addins\<addin_key>`，Kingsoft 的 `AddinsWL` 写入值名 `addin_key` 和空字符串。新产品的 `legacy_name` 留空。
4. 在 `ThisAddIn` 中绑定对应宿主工厂、`[StartupObject(0)]` 和 `AddInBase`，通过 `CreateRibbonExtensibilityObject` 接入功能区。Excel 兼容探活顺序为 `KET.Application`、`et.Application`、`Excel.Application`，用 `Workbooks` 检查类型。Word 对应 `WPS.Application`、`KWPS.Application`、`Word.Application` 与 `Documents`。现场回归显式选择已注册的 WPS 宿主。

### (2). 建立编译与安装闭环

1. 用信息按钮、只读窗口和一项回调建立最小功能。将模型和数据规则交给引擎，将界面和宿主读写交给各自的调用层。依次覆盖正常、空输入及异常路径。
2. 在 `project.json` 登记 `sources`、`tools`、`additional_sources`、功能索引及退出清理。通过 `@shared/` 引用 `C-00-Shared`，将共用实现直接编译进两个产品。用配置器生成 `.g.cs`。更新功能映射后执行 `py -B -X utf8 C-00-Shared/feature_index.py --write`，再运行 `py -B -X utf8 verify_shared.py`。
3. 用 `GetPkt --json` 从 PE 读取程序集名称、版本、文化、架构和公钥 token。`gen_manifest.py` 按实际标识及 AssemblyRef 写清单，`verify_package.py` 据此校验绑定和签名。用 `PackageIdentityProbe` 覆盖强签、弱签、名称与加载入口变体。
4. 读取 `C-00-Shared/signing/signing.json`，核对统一发布者 `CN=Xymircai WPS Addins Dev`、指纹及私钥。证书缺失时核对本机 PFX 摘要，从标准输入传入口令并导入当前用户个人证书库，再复核指纹、有效期及私钥。将 PFX、口令配置和私钥保留在本机。编译后重签应用和部署清单。
5. 打包五个 VSTO 载荷。用 `InstallFlowProbe` 验证注册和卸载顺序。`MaintenanceEntry` 登记显示名、版本、位置及带引号的本地维护工具命令。显式 `--uninstall` 进入卸载流程，官方订阅注销成功后移除本产品载荷、挂载、白名单及卸载项，保留用户配置和 VSTO Runtime。
6. 安装器的显示版本和署名分别由配置器生成到 `InstallerText.VersionLabel` 和 `InstallerText.Copyright`。显示版本只省略为零的第四段，签名清单、程序集和维护登记继续读取四段版本。仅安装器编译时定义 `WPS_INSTALLER`，与 `WPS_EXCEL` 同时生效时使用绿白配色。用 `UiPreviewProbe` 核对安装和维护模式下的标题、署名、版本和操作栏，窄窗口优先保留文字。

### (3). 正式交付与经验维护

1. 固定业务源码、正文、资产和签名配置。按 [R-17](<B3-Spec Coding.md#2-重建签名与交付>) 运行本次涉及的产品 BAT。分别核对 Excel G-11／G-12、Word G-14／G-15 与实际退出码。用户明确要求网站联合打包时，运行网站 BAT 并选「2. 完整验证」，核对 18 个构建关口与 G-23。产品证据写入各自的 `build`，联合回执写入站点的 `build`。
2. 按运行标识保存重建、验证及收尾阶段日志。复用 `build_report`、`tool_catalog` 和产品 `project.json`，记录 profile、关口编号、状态、耗时、日志路径、缓存原验证时间及跳过原因。后台子进程使用 `CREATE_NO_WINDOW` 和 `stdin=DEVNULL`。真实 WPS 探针通过 `LiveProbeSafety` 确认宿主归属与样本目录。
3. 每次更新本文件时，将经验写成可执行步骤、固定参数、触发条件、恢复动作或输出字段。全文使用正向陈述句和明确动词。用最小样本及独立预期值保留有效边界，把单次运行、产物和现场验收结果写入 [B1 本轮交付](B1-Project-Files.md)。用有效做法替换过期做法。回填审计节后核对剔除审计节的 B1 正文摘要，再运行 `py -B -X utf8 verify_devlog.py`。

## 2. 功能区按钮、图标与菜单

1. 在产品配置器维护 `BUTTONS`、`EXTRA_TABS`、中文标签、组 ID、回调和帮助文字。沿用稳定 ID，通过 `Connect` 对应业务窗体或引擎。在 `project.json` 登记叶子对应的目录、入口和依赖，生成 B4 索引后核对功能树。
2. 对可排序菜单生成 `dynamicMenu` 内容。通过回调读命令 ID、显示名、可见性及顺序，复用默认的 Ribbon 项和局部图片路径。缩略图以透明背景和目标像素尺寸输出，在 100%、125%、150%、200% DPI 下检查边缘、对齐和高对比模式下的辨识度。
3. 保存名称或顺序时，先核对外部改动，再原子更新 XML，由 `CustomizationSaving.AfterSave` 投递到宿主 STA 刷新已登记 Ribbon。记录配置保存结果和 Ribbon 刷新结果。用真实菜单核对初始、隐藏、重启和空配置回退。

4. 功能区的内置图标由共享 `RibbonArtwork.cs` 按命令 ID 与内置图标类型绘制。自定义图片优先。平面图标按组用色，在 OLE 校准后的实际尺寸直接画线，16 逻辑像素时加粗细线、去掉次要分隔线。Word 的三个链接命令在配置器中使用 `large`，保持 32 逻辑像素和图标在上的布局。用 `RibbonProbe` 检查相同宿主内的重复图形、命令回调与自定义图片优先级。

## 3. 弹窗美工、控件与网格

有系统标题栏的窗口由右上角 × 关闭。移除底部重复入口时，同时检查 Esc、Alt+F4、未保存提示与任务取消保护。确认对话框仍保留「取消」。追踪和错误来源窗口由 `TraceLayout` 按字体及内边距分配摘要高度。进度条和暂时提示使用自动高度行，隐藏时把高度归还结果表。


先选布局容器，再选数据控件。用根 `TableLayoutPanel` 分组，卡片内容按实际测量定位，按行增减的底部按钮随容器布局。自动高行里的卡片用 `AutoSize=true` 与 `Dock=Top`，用内容期望高度计算卡片高度。需要伸缩的日志、表格和预览使用有最小尺寸的剩余行。检查切换字体、DPI 和窄窗时的可达操作。

| 界面对象 | 实现与检查 |
| --- | --- |
| 表单、卡片及输入 | 按字段语义选择 Label、TextBox、ComboBox、NumericUpDown、Button 和 CheckBox。按最长有效文本测量标签、表头与按钮。 |
| 数据表与菜单树 | `DataGridView` 承载行和列、`TreeView` 承载层级。可编辑下拉用 `DataGridViewComboBoxCell` 保存每行选项，`Tag` 绑定业务身份。 |
| 网格只读与单击编辑 | 不允许修改的列设 `ReadOnly=true` 并逐列核对。可编辑文本列在 `CellClick` 中仅当命中该列、单元格非只读且网格未处于只读状态时设置 `CurrentCell` 并调用 `BeginEdit(true)`，使单击一次即可输入，避免全局改变 `EditMode`。 |
| 进度、状态及临时菜单 | 区分持久结果和临时提示。将选项草稿保存在对象身份上，从确定事件统一提交。给 Esc、关闭、外部点击及失去焦点定义收尾。 |
| 网格宽度及滚动 | 测量文字、字距、箭头、最小列宽与 DPI。窄窗启用横向滚动。先核对句柄及 `IsDisposed`、`Disposing`，在 `OnHandleCreated` 消费缓冲日志。抵消矩阵达到 5000 行时核对虚拟列表的 `CellValueNeeded`。 |

按结构、控件和交互分别查看示意，并用实际 DPI 核对可见区域。

![表头匹配合并的结构与容器](../C-01-ExcelIterate/AB-Graphic/界面对象-表头合并-编号示意.png)
![表头匹配合并的选择、按钮与拖动](../C-01-ExcelIterate/AB-Graphic/界面对象-表头合并-交互操作示意.png)
![选项与网格操作](../C-01-ExcelIterate/AB-Graphic/界面对象-选项与网格操作.png)
![树与分区](../C-01-ExcelIterate/AB-Graphic/界面对象-树与分区.png)
![反馈与临时菜单](../C-01-ExcelIterate/AB-Graphic/界面对象-反馈与临时菜单.png)
![通用选择与输入](../C-01-ExcelIterate/AB-Graphic/界面对象-通用选择与输入.png)
![通用列表与展示](../C-01-ExcelIterate/AB-Graphic/界面对象-通用列表与展示.png)

## 4. 宿主线程、窗口寿命与安全预览

### (1). COM 与隔离窗口

1. 在加载项宿主 STA 通过 `ThisAddIn.ItemProvider.GetHostObject` 获取当前宿主实例，同一线程读取选区、访问 COM、提交业务并释放自取引用。独立线程接收可序列化值。需要外部发现时用 ROT 与完整文件路径核对，区分借用接口和自取引用。
2. 同步确认经 `HostDialogService.ShowIsolatedResult<T>` 在独立 STA 创建、显示、取值和释放。使用 `CoWaitForMultipleHandles` 等待回传，保持宿主消息处理。为选择器、取消、重复提交、关窗及异常定义结果。宿主调用留在原委托线程。
3. 用 `HostBatchRunner` 在宿主 STA 分批读取，单批最多 4096 行及 65536 格，待解析最多两批。用 `SourceChangeWatch` 监听相关文件或工作表，块间和提交前复核身份。关窗及卸载取消会话，用会话身份过滤迟到回调。监听不可用时切换到原线程同步读取并记录原因。

4. 非模态命令在所属 STA 通过 Ui.Present 绑定宿主并显示。已有窗口在忙时判断之前调用 Ui.Raise。最小化窗口用 SW_RESTORE 恢复，功能区回收焦点时仅在原宿主仍为前台的情况下重试一次。选区拾取期间隐藏的父窗、模态子窗和静态预览不参与抢焦点。跨线程请求先投递到窗口自己的消息循环。
5. 首屏耗时按命令入口、窗体构造或只读预览分组，单列首开，随后重复 20 次，对比第 19 个有序样本。记录显示返回和首次绘制并处理消息的耗时。独立桌面数据不能代替 WPS 中真实选区、文件和网络加载的耗时。嵌套布局集中提交，字体列表按需展开，首帧之后的 COM 工作留在宿主 STA。

### (2). 配置实际窗口与预览

1. 新窗口依次登记 `DialogCatalog` 稳定 ID、96 DPI 默认和最小客户区、`DialogSizing.Prepare`、`DialogPreviewFactory`、`DialogTree` 对应 Ribbon 叶子及加载项退出清理。预览使用固定样例，在创建和加载阶段隔离宿主读写、业务、链接跳转和高亮。
2. `DialogSizes.xml` 按程序集隔离。禁用 DTD，验证版本与范围，锁内比较摘要并原子替换；替换遇 Win32 32、33、1175 且临时文件仍在时最多尝试五次，间隔 50、100、200、400 毫秒，仍失败则保留原文件并报未保存。损坏值恢复默认，未来版本以只读方式呈现。使用 `ResizeBegin`、`ResizeEnd` 捕获用户尺寸，显式保存草稿。以实际文字宽度和缩进计算目录命令列，绘制与命中共享坐标。
3. 在独立 STA 维护格式预览及字体寿命。隐藏源窗口初始化一次，依次应用样式、重排、捕获、同步选择矩形。`DrawToBitmap` 捕获控件，RichTextBox 通过 `EM_FORMATRANGE` 补绘并释放资源，文本框按实际样式补绘且保留密码遮罩。用相同裁剪快照处理命中与绘制。以实际可见的控件、默认尺寸和最小尺寸通过验收。

### (3). PDF 当前文档与后台转换

1. 用 `Connect.Pdf`、`PdfToolsForm`、`PdfCurrentDocument` 及固定版本引擎接线。用 `WPS_WORD` 区分宿主。登记 `file.pdf.current`、`convert`、`watermark`、`split`、`merge` 对应的完整窗口 ID。顶部页签使用 `FrostedSkyTabs`、按钮使用 `Ui.StyleFrostedGlass` 雾蓝极简玻璃质感并按 DPI 动态测量字宽，避免高缩放截断；工具栏精简为「添加文件」「添加文件夹」「包含子文件夹」，移除、清空与顺序调整留在来源列表右键菜单。
2. 在宿主 STA 捕获文档、Excel 原工作表与连续选区，按 HWND 和 PID 核对归属。执行时选择输出目录，核对对象、活动目标、路径和可保存状态，再调用宿主保存。新文档使用原生保存对话框。保存取消或文件校验失败时停止。
3. Excel 按整簿、原工作表或原连续选区导出。选区导出忽略打印区域并保持原工作表打印设置。Word 导出全篇后按需提取页码范围。后台接收临时 PDF 路径。批量转换前检查 Office 源占用，遇到 `RPC_E_CALL_REJECTED` 或 `RPC_E_SERVERCALL_RETRYLATER` 提示暂停，交还原窗口。
4. `PdfWorker.exe` 必须使用 `/target:winexe`（GUI 子系统）编译，杜绝 Windows Terminal 附着弹出黑框终端；`PdfWorkerBridge.Run` 先以 `UseShellExecute=false, CreateNoWindow=true` 启动进程外 `PdfWorker.exe`，遇 WPS 宿主子进程策略返回 `ERROR_ACCESS_DENIED`（native=5）或 `UnauthorizedAccessException` 时不再走 `UseShellExecute=true`，而是直接静默回落至加载 `PdfWorker.exe.config` 的隔离 `AppDomain` 在独立 STA 线程执行并在结束后 `AppDomain.Unload`。「打开输出目录」优先通过 `SHParseDisplayName` + `SHOpenFolderAndSelectItems`（`shell32.dll`）与 `Shell.Application` 进程外 COM 直接通知系统资源管理器，不从 WPS 派生子进程从而避免拒绝访问。`PdfWorker` 导出 Office 源时注册 `IOleMessageFilter` 并兼容 WPS 单实例 COM 复用：仅关闭本次新打开的只读文档、恢复原活动文档与宿主开关，仅当 `CanQuitOfficeHost` 为真时才调用 `Quit`，并在 0 字节空文件导出失败时给出明确提示。
5. 在自建临时目录完成批量转换或合并，全部通过再发布，同名自动编号。失败或取消清理本批临时输出。水印接收 RGB、居中或平铺。禁用请求和结果 XML 的 DTD。
6. 运行 `PdfToolsProbe` 与 `PdfWorkerHostProbe`（覆盖直接启动与隔离 `AppDomain` 回落路径、精简工具栏及 `CanQuitOfficeHost`）。执行 `PdfCurrentDocumentProbe --live` 前核对新实例的 HWND、PID 和空文档集合。处理分页样本时记录 WPS 版本、打印范围、缩放、源行高列宽、输出页数及问题所在页。用户步骤和 PDF-001 见 [统一使用说明](A-UserGuide.md)。

## 5. 四种拖动及配置生效

ResizeGuide 在窗口客户区显示蓝色参考线。输入框、分区、格式预览和批量复制的选择弹窗按鼠标按下时的几何信息计算候选位置。移动中不改变布局，释放时一次提交。Esc、丢失捕获或销毁句柄会撤掉参考线与消息过滤器。滚动条、文件放入、列表排序和原生窗口边框仍遵循各自的交互规则。

| 操作 | 执行规格 |
| --- | --- |
| 输入与按钮拖宽 | `WidthGrip` 绑定控件，按 DPI 将逻辑步长换算为像素，向外部容器请求重新布局。检查松开后按钮可见及提示框右边界。 |
| 卡片区块改高 | `RowGrip` 调整根表格布局行的高度，按最小内容高和相邻行可用空间限制，释放鼠标时以 96 DPI 逻辑高度保存，拖动失去捕获时恢复原行高。 |
| 格式预览控件缩放 | `PreviewSelectionOverlay` 以稳定控件键保存 `Width96`、`Height96`。范围 1～4096，0 使用默认尺寸。ComboBox 与 UpDown 仅调宽度。先复位原布局属性，再应用文本和字体、解析尺寸、重排并捕获。 |
| 命令顺序拖动 | `SortableCommandTree` 仅移动同一父级的可排序命令，保留功能和菜单 ID，释放后更新草稿并校验相邻顺序。 |

保存名称和顺序后刷新当前 Ribbon。格式、控件宽高及窗口尺寸在下次开窗时由 `FormatSession.Capture` 固定快照。用 `LiveCustomization` 去抖文件变化并将菜单刷新交给宿主。默认 Font 按实例克隆，字体登记字号 6～36，缺失时回退。保存不同设置时合并对应字段，取消时丢弃草稿，损坏配置保留最近有效快照。

## 6. Agent-Evo、内嵌文档与网站

1. 通过 `EXTRA_TABS` 登记 Agent-Evo。默认隐藏，主按钮 `get_pressed` 与选项卡 `get_visible` 读取同一状态。点击后修改、刷新并原子写入 `AgentExtension.state`。刷新失败恢复旧状态，保存错误进入提示。
2. 概览取登记位置的首段。将 A 与 B2 各整份内嵌，去 BOM 并统一换行。保留 `C-04-Devlog` 逻辑路径和指向 `AB-Graphic` 的相对图片链接，按摘要在 `WpsShared.Agent.Assets.xml` 登记现用资产。打开全文时按程序集与文档资产摘要修复缓存，随后通过 `SHOpenWithDialog` 选择应用。
3. 「开发预览 → 全文」经 `AgentDocumentAccess` 和 `DeveloperPasswordForm` 每次验证输入。使用掩码、校验摘要和当次窗口作用域。取消、Esc 或校验失败时停留在概览。用 `AgentDocumentCoreProbe` 核对允许、拒绝、缓存及导出路径。
4. 两个 DLL 用同一个 `WpsShared.Agent.Home.html` 空下载快照。缓存写到 `LocalAppData/Xy/AgentEvo/Home/<摘要>/index.html`，用 HTTP 或 HTTPS 关联选择浏览器。独立离线页在同一快照上附两个安装包。联合构建后在 B1「最近十轮交付证据」登记资源核验结果。
5. `RequirementsForm` 将 `Requirements.txt` 用 UTF-8 原子写入并核对外部修改。普通关闭提供保存、放弃、取消。宿主退出保存单份未保存草稿，下次打开提示恢复。将正式保存结果和草稿清理结果分别呈现。


# 二. Excel-Iterate 专属开发经验

本章规定工作表事务、外链、文件、审计底稿和批量数据操作的实现与回归。每个操作以当前工作簿身份和显式范围为输入，以保存结果及恢复状态为验收依据。

## 1. 单元格、选区与公式

### (1). 引用追踪与高亮

用 `FormulaRefParser` 解析公式。跳过双引号常量，保留单引号内的工作表及文件，按跨簿、跨表、同表解析冒号、感叹号和美元符。按实际数组下界及 `UsedRange` 起点将公式索引换算成地址。沿稳定的簿、表、地址定位单元格，用 `TrackerProbe` 覆盖中文表名、绝对引用、区域、错误源和跨簿路径。

跳转前取得实际对象并记录原填充，黄色使用 `Interior.Color=65535`，无填充按 `ColorIndex=-4142` 恢复。约 2.5 秒、再次跳转或关窗时恢复。选中单元格的展示行保留同类 `Tag`，计数取引擎返回条数。

### (2). 批处理、公式与数值

1. 用 `WorksheetIdentity` 捕获父簿、表及选区，按 RCW/IUnknown、FullName 和 Name 核对，CodeName 作为可选信息。按 Area 与 UsedRange 求交，分块上限 4096 格。对重叠格去重，合并区仅处理选中的主格。用 HasFormula 区分公式和以等号开头的文字。
2. 获取原公式、值类型、格式和保护状态。Formula2 属性缺失时回退 Formula。对数组、溢出、锁定或读取失败位置结束整批预检。提交前再次核对来源身份和快照，写入后读回。异常时将已尝试写入的格逆序恢复，再恢复 EnableEvents 和 ScreenUpdating。记录工作表、原地址、原值、失败阶段及待恢复项。
3. IFERROR 默认空文字，ROUND 默认两位，ABS 接收一项。用 `FormulaWrapper` 识别引号、数组、结构化引用与嵌套，添加一层完整封装或提取完整外层函数的第一参。引号双写，有限数值用不变区域性，ROUND 位数为有符号 32 位整数。
4. 从 `ARITHMETIC_DEFAULTS` 生成默认值和提示。加、减、乘用 100，除用 10000。原公式整体加括号，数值 `20` 可写成 `=20*100`。对文本、空值、布尔和错误跳过。除数为零时结束校验。由 `IFormulaValueCell` 保存原公式和值类型，按原接口恢复。
5. `FormulaInteraction` 在宿主 STA 捕获选区，参数窗只接收会话号、操作、Owner 和 `FormulaRequest`。确认投递至宿主，按会话号防重复或过期提交。关闭、Esc 和初始化失败释放会话。用 `FormulaInteractionProbe` 检查选区冻结、取消和撤销。

### (3). 列筛选与快捷高筛

按列筛选先取同一工作表内的连续显式范围。单个活动格按 ListObject、AutoFilter、CurrentRegion 顺序识别，正式表读取 HeaderRowRange。整列保留左右边界。ColumnScope 处理 A:P、A3:P3 和绝对地址。StartRead 绑定工作表，ReadSlice 在宿主 STA 按时间分段，完成后才公布快照。表头按显示文字匹配，合并范围注释只供核对。默认采用“包含”模式，可切换“精确匹配”；搜索框有关键字时，点击“应用”只保留当前搜索结果中已勾选的列并自动隐藏未搜索到的列，清空搜索框可跨关键词保留原勾选。“仅勾选匹配列”按当前匹配集合更新勾选草稿（若搜索结果中已手动勾选子集则保留该子集并取消未匹配列）。按钮、下拉框与数字框通过 `Ui.FitButtonWidth` / `Ui.FitComboWidth` 在 `Load`、`FontChanged`、`DpiChanged` 时按实测字宽自适应，并由 `SyncSearchField` 约束持久化宽度避免跨设备高缩放截断或挤掉搜索框。写入前两次核对目标身份、表头、原有隐藏状态和工作表保护，至少保留一列。失败按逆序回滚，成功写入登记原范围的撤销记录。

快捷高筛在同一连续表收集条件。要求有效且唯一的表头，同一行条件用 AND，不同行用 OR，去重并跳过全空条件行。自动补所选列的表头，将比较与通配条件交给 `AdvancedFilter`。新建结果表写值与数字格式，重名编号，失败时清理本次未完成的输出。

## 2. 工作簿、目录与表头匹配合并

1. 在首位生成目录，重名时编号，展示工作表名称和生成时状态。用隐藏名称绑定目标 Range，以 `SheetFollowHyperlink` 处理隐藏表的显示和跳转。为单引号表名双写引号，检查结构保护与目标删除。退出时解绑事件。

   簿表工具在宿主 STA 读取表清单。另存用 WPS 原生整组 `Copy` 写入新簿的可见占位表之前，比较目标表序后删除占位表。选中项全隐藏时使结果第一张可见。命名先按工作簿核对完整表名及文件摘要，再用临时名称处理互换和大小写修改。保存前留整簿原文件备份，失败时尽量还原表名并报告待核对文件。验收同时检查自动保存、原先打开的窗口和读取过的文件状态。
2. 通过 `MergeHeadersEngine` 匹配和规划，`MergeHeadersHost` 处理 COM、快照、读回及备份，`MergeHeadersForm` 展示源、目标、列映射和报告。接受已保存的 `.xlsx`。单批最多 20 个源、50 万格，超限分批。匹配时修剪表头首尾空白，忽略大小写。列缺失时标出供确认，每列独立从该列末个数据行追加。
3. 用 `FormulaRefRewriter` 跳过常量、函数、科学记数及定义名。同表相对列按映射，绝对列锁定，绝对行锁定，相对行按行差平移。跨表、跨簿保留前缀及列，相对行同样平移。未映射列沿用原列字母，越界保持相应轴并报告。
4. 执行前保存目标，在同目录「ExcelIterate合并备份」保存副本并捕获本批区间。提交后逐格核对，失败或取消从快照恢复。确认结束撤销状态并保留文件备份。用 `MergeHeadersProbe` 检查列匹配和公式，再用 `MergeLiveProbe` 核对宿主的预检、写入、样式及还原。

## 3. 外部链接与文件批次

### (1). 扫描与映射

1. 按工作簿 `externalReferences` 的顺序关联 `.rels`，读取 `externalLinkPath` 和 WPS 的 `xlExternalLinkPath/xlPathMissing`。保留原 Target 和实际编号，外链名称按工作簿级与工作表级区分。只有名称定义引用的来源写入「仅名称管理器定义引用（X 个名称）」，按定义数量计数。
2. 绑定接收工作簿和程序拥有的「外部链接」表。执行前保存相关工作簿及清单。读取和回写共用本次扫描生成的 A:D 范围，核对四列表头和前两列的身份集合。WPS 清空旧清单后可能保留较大的 UsedRange。用 CountA 核对报告末行以下 A:D 列的实际内容，格式和旧范围不计入行数。允许按整行排序并按原身份读 C 列，保留对缺失、重复或改写的链接行的拦截。新工作簿通过原生保存流程获得路径。当前窗口范围在打开助手时记住活动视图所属主窗口，扫描时匹配该主窗口的可见工作簿视图并按完整路径去重。已有存盘版本的只读工作簿可加入清单，未保存的新工作簿和临时文件跳过。批次记录保存扫描时的工作簿路径。重扫清除旧筛选，在本次清单的 A:D 首行启用筛选并保存。清单由 `WorkbookUi.FitOutput` 在宿主 AutoFit 基线上按实测渲染文字宽度逐列收紧列宽（R-28），五类输出表共用该逻辑。
3. C 列先 Trim。空白行跳过，精确文本 `断开链接` 进入断链。替换接受完整 Windows `.xlsx` 路径及 `目录\[文件名.xlsx]`，只在终端文件名去除方括号。将 URI、完整路径和单独的文件名归一为匹配候选。保存的 `xlPathMissing` 来源只有文件名时，仍保存的同名来源必须逐个匹配唯一的完整路径，才能绑定 WPS 返回的唯一短名称。WPS 在批处理中可能继续返回已断开的同名历史路径。最后一条同名关系优先匹配已保存的精确来源，清理依赖后失去已核实的宿主名称时，通过保存结果核验关系是否已经移除。普通外链优先使用各自的完整路径。调用 `ChangeLink` 时传宿主返回的原始 `Name`。
4. 用 `File.GetAttributes` 验证新路径，现存文件按 `(FullPath, Length, LastWriteTimeUtc)` 在批内缓存已通过的 XLSX 校验结果，避免同一目标被重复解包；`FileNotFoundException`、`DirectoryNotFoundException` 标记为缺失目标并继续。通过缓存的 `WNetGetConnection` 建立映射盘符与 UNC 共享路径等价识别（`CanonicalFileIdentity`／`SameFileIdentity`／`CanonicalPathComparer`，保留用户输入原样传给宿主），目录、权限异常、损坏文件、指向自身（含盘符／UNC 别名）或环路／断链冲突映射进入失败提示。相同绝对目标标记「链接路径已一致，目标文件当前缺失」或「链接相同，无需替换」。按链式末端优先规划；`HasMergingOwnerReplacements` 优先复用 `Rescan` 填充的 `ValidatedSource` 判定合并，涉及替换至未修改已有来源或多对一合并时自动路由至 `LinkWorkbookCheckpoint` 整簿备份与后台宿主暂存（跳过纯包级改写，合并后对已打开簿执行 `ReloadOpenStage` 刷新 WPS 内存缓存，多步合并步间重开暂存簿，并用 `VerifyReplacement` 同时核对单元格、定义名称及按 XML 部件分组的图表 `<c:f>`／条件格式 `<formula>` 等对象外链公式语义）。

5. 工作表超链接扫描使用 `XmlReader` 流式跳过 `<sheetData>` 直接读取 `<hyperlinks>`，并与 `XlsxLinkPackage.ScanReport`、`LinkNameAnalysis.Describe` 在 `ScanReportLinks` 中共用单次 `ZipArchive` 打开；多工作簿扫描与复核在宿主 STA 顺序完成保存检查后，以受控并行（`MaxDegreeOfParallelism <= 4`）按原顺序输出。`LinkNameAnalysis.ReadWorksheetPart` 对工作表使用流式 `XmlReader` 仅在 `<dataValidation>` 与非单元格公式节点建微型子树，并跳过 `sharedStrings.xml`、`styles.xml`、`calcChain.xml`、`theme/`、`comments` 等无公式部件。文件地址通过关系 ID 查找，本簿跳转直接读取 `location` 并在清单地址前加 `#`。清单按工作簿和保存的地址合并位置，「链接总览」（B 列）用类型标识区分同源的公式外链，D 列给出 C 列填写示例。执行前复核地址与单元格集合。相对路径按工作簿目录或原有 `HyperlinkBase` 核对。同根目录的完整目标在暂存时计算相对 URI，规避 WPS 保存时多上移一级目录；混合批次中 WPS 保存外链后把同盘绝对 `file:///` 超链接改写为相对 URI 时，`WorksheetHyperlinkPackage.Rewrite` 在解析路径、片段与单元格集合完全一致且唯一时自动续配。

### (2). 写入、核验与自动回退

1. 含断链、待核对来源或缺失目标的整个工作簿走 `LinkWorkbookCheckpoint`，记录 `BeforeHash`、预期提交摘要和操作意图。可直接处理的打开簿使用所属宿主，写入前生成整簿保护副本。关闭簿及需重开的目标在同目录暂存。WPS 暂存使用 `WpsBackgroundSession`，仅采用当前进程注册表视图中属于前台 WPS 同一安装的签名启动程序，缺项或启动失败时使用该安装的签名 `et.exe`。核对私有桌面、进程作业及回连接口，每批共用一个后台进程；Excel 沿用其独立 COM 会话。后台 STA 以 `UpdateLinks=0` 打开暂存簿，核对 FullName 后操作。关闭并核验暂存簿后，宿主线程复核目标身份、编辑状态与摘要，使用 `File.Replace` 提交并保留原件用于回退。独立宿主刚打开暂存簿即标记未保存时，先核对磁盘摘要，再允许完成首次处理和保存。遇 Win32 32、33、1175 时，在原文件和副本均存在的条件下最多尝试五次，间隔 50、100、200、400 毫秒。提交与回退均在重试前核对两份摘要。记录启动来源、阶段、尝试次数、工作簿路径及 HRESULT。
2. 缺失目标执行宿主原生 `ChangeLink(Name, 新路径, 1)`，保存后核对新源的规范化绝对地址、其他来源、单元格公式和定义名称。通过工作表部件及地址索引公式，对照替换前后的实际来源，允许 WPS 将新源保存为 `xlPathMissing`。核验通过写入「链接已替换，目标文件当前缺失」，成功行纳入结果。文件补齐后在 WPS 编辑链接中更新值。
3. 现存目标的普通替换沿用原事务。已开簿原生换链并核保存关系。关闭簿修改 `externalLinkPath`，核暂存产物与原摘要后原子提交。运行前复核存在性，遇目标状态变化时按当前批次安全路径处理或提示重扫。
4. 断链按选定来源检查名称依赖与作用域。根据公式中的美元符和 A1 地址跨度区分定义名称。`Y$5`、`$Y$5`、`Y:Y` 按地址解析，`=Y`、`=工作表名!Y` 按名称处理。混合来源、动态引用、作用域歧义或无法证实安全时暂停。核对 `RefersTo` 后删除只指向该来源且无依赖者的名称，再使用 `BreakLink(Name, 1)`。`xlPathMissing` 同样接受断链指令，按保存的外链关系确定公式身份，用 WPS 识别的原始名称断开。待核对关系与普通关系解析到同一公式路径时，断链在清理名称前停止。同批保存将缺失关系改写为普通关系时，只有规范化完整路径唯一相符才跟踪该来源。名称清理已带走来源时直接保存并核验。保存后核对所选外链消失、相关单元格转值，以及其余名称和公式的引用语义。WPS 保存时会去掉简单本簿工作表引用的单引号，例如 `'CF'!$A$1` 变成 `CF!$A$1`。只归一化工作簿中实际存在的简单表名及直接 A1 引用，真正变化时定位具体名称和差异。执行前保存清单和填写了操作的已打开工作簿。后台复核保存文件的外链身份，回到宿主线程核对 C 列指令。按工作簿摘要复用预检的分析和首个断链计划，每次成功保存并核验后用新分析处理下一条。同目录暂存改名可能改变显式自身引用的语义，此时按暂存簿重新分析。
5. 记录来源、目标、成功、跳过、失败和待核对状态。后台 STA 将完成且核验的链接逐条交给宿主线程，日志栏标记「待提交」，最终提交后写出保存记录。诊断日志附 HRESULT、请求参数及隐式保存阶段，并记录清单复核、整簿分析、名称依赖、宿主调用、保存、核验和回写的耗时。清单结果一次写入 D 列并仅适配状态列，直接写入绑定的清单而无需切换活动工作簿。处理失败或运行中关窗后自动尝试回退，普通替换按反向映射处理，整簿回退要求关闭工作簿且摘要相符；`UndoFailed` 仍按 `PendingChanges() > 0` 判定，断链与整批回退事务不变。提交或回退完成后只释放 checkpoint 状态，物理清理交给重写后的 `LinkTempFileCleanup`。旧 `NeedsProtection()`、`protectedIds`、`sessionStartUtc` 时间门槛与 Journal 额外门槛一并取消：24 位 ID 的 Journal 是按报告簿路径哈希出的固定活动记录，32 位 ID 的 Archive 才是每批归档的批次副本，后者状态常停在非终态、带残留 checkpoint、归档时间又刚更新，旧规则按「状态未结束／无法解析／时间较新／带 checkpoint」逐条命中，每批都被判为保护而累积，正是用户反复看到临时文件清不掉的原因。现在只按 `LinkCleanupOutcome` 分流：`resolved`（Completed/Undone 且诊断、日志、记录写入均正常）走 `Full`，把本批及历史遗留的 `.EI_LinkBatch_*.log/.xml/.xml.tmp`、`.EI_LinkBackup_*.xlsx`、`.EI_LinkStage_*.xlsx` 一律送回收站，Journal 排在最后以便清理失败时仍可发现；否则走 `KeepRecoveryCopies`，只留本批 Journal、日志与执行前整簿副本。`Classify` 给 Stage 也赋上 BatchId，暂存簿在分类结果里不再缺标识；执行前整簿快照按 owner 补齐 `.xlsx`（已有 checkpoint 备份的复用），因为普通宿主替换不建 checkpoint 备份，回退失败时才有可导出的恢复依据。新批次 Active 落盘后 `PurgePreviousGeneration()` 先清上一代，任何时刻最多只存在一代失败证据；`ExportRecoveryCopy()` 只在 `UndoFailed` 时弹文件夹另存，另存件属于用户资产，不跟踪、不回收。`CleanupTemporaryFiles` 第一行即置 `deferDiagnostics = true`，否则结果日志回写会重建刚清掉的 `.log`。`Report` 只留 `Recycled`/`Kept`/`Recovery`，文件系统拒绝回收（无回收站、占用、重解析点）时逐条记「临时文件未清理|…；已保留」，汇总为「临时文件清理完成|共 N 个，已送入回收站 X 个，回收失败保留 Y 个，恢复副本保留 Z 个」。另一个易漏点：checkpoint 备份名是 `.EI_LinkBackup_<随机GUID>_<随机GUID>.xlsx`、不含 `Batch.Id`，若只按 Id 匹配，`UndoFailed` 时唯一可用来整簿恢复的副本反而会被送进回收站；因此 `KeepRecoveryCopy()` 与 `ExportRecoveryCopy()` 都额外按 `Path.GetFullPath(checkpoint.Backup)` 精确匹配，分别用于保留和另存。
6. WPS 删除失效下拉后可能保留内存中的旧来源。按范围核对所选来源的失效规则后，后台暂存簿删除规则、保存、重开并原生断链，`Saved=true` 时显式保存。预检拒绝有效验证、混合来源和重叠。已打开且需要重载的目标提交前核对原实例、保存标记和磁盘摘要；同一宿主创建临时空白簿和重绑定助手窗口，保留会话后短暂关闭目标，提交并按原路径重开，同时置 `checkpoint.Reloaded = true`。后续工作簿失败触发整批回退时，对 `checkpoint.Reloaded || IsWorksheetHyperlink` 的已打开簿通过 `ReloadOpenStage(..., restore: true)` 自动恢复原字节并重开（直接原地断链保持不关闭语义）。核对同进程、原路径、写权限及摘要后恢复活动窗口，关闭空白簿。重载失败时按摘要恢复并尝试打开原簿，待核对状态连同副本持久化。回退后若清单簿有未保存的用户编辑，保留编辑并仅记录日志。普通打开簿直接保存。保存清单时已消失的所选来源，逐一核对其余扫描来源且没有新增后，回写「执行前复核已断开」。`CreatePreReplaceSnapshots` 通过单遍流式 `CopyWithHash` 计算 SHA-256 并登记快照，供 `CreateCheckpoint` 在摘要一致时直接复用，每簿整批仅生成 1 份备份；超深目录（超过 190 字符）自动启用短名 `.EI_LinkBackup_<8>_<6>.xlsx`、`.EI_LinkStage_<6..8>.xlsx`、`.EI_LinkBatch_<8>.log` 与 `.xml.tmp`，并同步放宽 `OperationBatch.ManagedFile` 与 `LinkTempFileCleanup` 识别规则。`LinkBatch` 复用静态 `XmlSerializer` 并缓存 `lastJournalHash`，减少每次 `Persist()` 的重复序列化构建与双重哈希。
7. 文件夹扫描仅规范化旧式 `文件.xlsx!!!首表:!!!尾表` 的文件部分，保留工作表区间以区分同文件中的普通外链。`externalBook` 的关系 ID 确定首选路径，同一部件的 `alternateUrls` 随主路径处理。`xlPathMissing` 的短名按解码后的身份核验，宿主保存时的空格与 `%20` 表示等价。
8. 文件夹批处理先按工作簿暂存并核对。换链同时更新关联的备用路径。断链按 workbook 中外链编号处理，保留普通公式已有的数值、文本、布尔值及错误值缓存，调整剩余公式的外链编号，并核对未选名称、公式与验证规则。需宿主处理的公式或失效下拉沿用独立暂存簿。提交后回写清单和日志，先前关闭的目标只保存到原路径。接收清单的工作簿保持打开，打开目标需要重载时还原同一会话中的打开状态。
7. 用 `WorkbookToolsProbe` 与 `NameLinksProbe` 覆盖普通或待核对来源、绝对路径与相对文件名、真名称与地址、缺失目标、失效验证、空白行、自动回退及执行期间变更。失效验证及残留外链夹具使用 `CleanAfterBreakLink` 模拟 WPS 断链后仍报 `Saved=true`，并分别核对打开簿预检保护、关闭簿暂存和普通打开簿的显式落盘。实机使用独立 XLSX 副本，核对部分断链及全选断链保存重开后的关系、公式、定义名称与验证规则，换链核对补齐文件后刷新取值。

9. 工作表超链接在整簿暂存副本中执行。文件换链写入对应关系目标，保留目标内位置和提示文字。本簿跳转改为文件超链接时新增关系并清除原本簿定位。指令 `#'工作表名'!A1` 先核对目标工作表的可见性和单元格坐标，再写入本簿 `location` 并清理已无引用的关系。断开移除所选单元格的链接节点和已无引用的关系。混合批次先处理公式外链，再处理超链接。核对暂存后的超链接清单和原文件摘要后原子提交。已打开的工作簿在原会话重载，取消时在摘要匹配的前提下从整簿副本回退并重开。

### (3). 整理、重命名与记录

1. 整理先生成只读计划，列出纳入文件、来源目录和备份数量。递归跳过联接和程序目录，提交前核时间、摘要及目标身份。预留编号，保留较新文件，同时间优先现有目标。淘汰项进入保持相对路径的本批备份。支持复用 `LinkPathArea`、`LinkPathList` 与 `LinkPathWorkbook` 在宿主 STA 选择工作簿（输入路径、下拉当前活动工作簿或浏览选择）、工作表与矩形单元格区域（框选、使用当前选区或输入如 `A1:B2`/`A1：B2`），按文件全名或无扩展名主名匹配执行「仅保留匹配文件」或「仅删除匹配文件」，并自动跳过位于所选目录内的当前名单工作簿。
2. `OperationBatch` 记录意图、实际路径、摘要、目录身份及清理进度。取消时只移除本批新建且为空的目录。确认按清单回收原目录，保护分类输出、原备份、联接和执行后新目录。
3. 恢复记录持久化使用同一次完整序列化，遇 Win32 32、33、1175 且原记录与临时文件均在时最多尝试五次，重试间隔 50、100、200、400 毫秒。报告记录路径、HRESULT、尝试次数及原异常，失败保留快照。用 `FileOperationsProbe` 验证暂时占用、持续占用及重新打开后恢复。
4. 批量重命名扫描第一层，按路径、原名、新名和状态绑定清单。只改主体时保留扩展名。原名、非法名称、碰撞和外部变更进入预检。大小写变化或交换使用唯一临时名两阶段重命名。失败时按已提交身份逆向恢复。

## 4. 文件提取名称与云端 OCR

1. 用 `FileNameEngine` 按文件类型和规则扫描，在宿主 STA 通过 `FileNameWorksheet` 写入结果。输出路径和文字列使用文本格式，状态及计数按实际结果回填。独立保存 OCR 前缀版本、四类规则及源身份，旧版规则按 v1 字段映射到 v2。按既有 `OcrPrefixRules.xml` 恢复配置。
2. 百度接口为 `general`、`accurate`、`general_basic`、`accurate_basic`。标准版长边 4096、编码后 8 MB，高精版 8192、10 MB，短边至少 15 像素。按接口发送 Base64 表单与适用粒度参数，PDF 使用 `pdf_file` 和 `pdf_file_num`。
3. 阿里使用杭州端点 `RecognizeAdvanced` 和版本 `2021-07-07`。按 ACS3-HMAC-SHA256 对查询、请求头和原始请求体摘要签名。请求体发送图片，尺寸 16～8191、长宽比小于 50、体积不超过 10 MB。多页 TIFF 按页送入。
4. 上传前核对服务商、服务版本、样本、页数和配额，串行每页 120 秒。仅当用户选择记忆时写入 DPAPI CurrentUser 加密的独立凭据文件。百度 token 按 `expires_in` 缓存，110、111 重新鉴权一次。网络、限流或配额异常时暂停当前队列并报告，取消时停止后续页。
5. 预览六列，按 Unicode 字符边界应用前缀和匹配，记录文件、页码、耗时、错误码、命中规则与输出状态。离线运行 `Feature099Probe` 及 `MultiplePrefixesProbe`，云端实测使用获准的独立样本和对应服务账号。

## 5. 合并抵消

1. `EliminationEngine` 接受纯文本行，`EliminationHost` 复用读取、备份、快照与写入。通过 `EliminationKind` 区分往来和收入成本，以表头角色取得字段。往来余额的合并单位格从锚点填充，单位用实际全称精确配对，保留净额符号。
2. 往来按公司对、会计科目和年度汇总四项原始余额。资产净额为债权方资产减负债，负债净额为债务方负债减资产，差额为资产端减负债端。差异表 15 列，展示四个方向余额、两项净额、抵消金额、差额和备注。坏账准备随对应抵消项目全额冲回，写入独立两行。
3. 收入成本按核算主体、客商、年度三维汇总，年度降序。每组写收入 R、成本 C、成本还原 `(R-C)-U` 和存货 U，验算 `R=C+((R-C)-U)+U`。收入及成本取同口径单体金额。U 有映射列且组内有值时求和，否则逐行计算 `Σ((收入-成本)×未对外销售比例)`。保留负数方向。
4. 正式写入静态金额。对公式探针，映射 U 使用 SUMIFS，逐行加权使用 SUMPRODUCT 并使条件、金额数组同区间。扩展区间起于数据首行，例如 `$O$3:$O$1048576`。结果表引用实际差异表 M 列，先取得差异表名再生成公式。
5. 用独立的差异表与结果表记录目标。执行保存、同批快照、拆旧合并、清区间、写入及读回，复用本批备份恢复。金额列用会计格式，表头行高下限 26，结果表按 `#4874CB`、白字和宋体 11 写样式。`EliminationProbe` 检查金额、平衡、日期及范围锚点。宿主回归同时验证两表和恢复。
6. 往来抵消全部输出表（含非层级两表、层级各作用域结果/差异表与集团往来差异汇总表）的表头及非金额数据列水平、垂直居中，金额列保留会计格式与右对齐；收入成本结果表仍按备注、调整事项、会计科目列居中。WPS 下对含纵向合并表头的整块区域赋对齐可能失效，`FinishMatrixOutput` 在 AutoFit 与行高设置后按单元格或 `MergeArea` 逐格重设居中。差异表格式行跨度取最后一个数据行 `RowNumber` 减数据首行加 1，`RowNumber` 已含组间空行，不再另加空行数。合并抵消弹窗共用同一窗体，表头行默认 2、写入空行默认 1。
7. 往来抵消层级模式支持「核算主体层级」（原「层级结构」，本行核算主体）与可选「客商主体层级」（本行对方单位）两列；映射任一列即进入层级模式（`EliminationEngine.IsHierarchyMode`），`BuildScopes` 与 `ComputeHierarchyRowOffsets` 共用 `HierarchyCollector`：仅对通过条件列的行逐行解析已映射层级列，留空或格式错误按行阻断，同一主体跨列编码不一致、跨列装饰前缀不一致、同路径重复用于不同主体均阻断，解析结果统一写入 `byEntity` 供作用域、集团汇总表与行级抵消使用。对手方零金额行被源表省略（如 A1→A4 单边应收）时可由客商主体层级补全对手方层级，净额法、作用域与输出结构不变。

## 6. 批量迁移数据

1. 用户确认源工作簿、源区域和入选目标。`MigrationConfiguration` 生成独立配置快照，`MigrationPlanner` 据此规划，`MigrationNameIndex` 对有序目标建名称索引。预检结果按原行身份回填。单批源区域至多 100000 格。空白源需要显式允许及确认。预检记录范围、目标数、源非空格数和公式格数。
2. 用统一下拉保存六种方式「只写数值」「数值+格式」「只写公式」「公式+格式」「只写格式」「粘贴链接」。逐行重算仅限两种数值方式。用对象身份绑定下拉与目标筛选草稿，确定后批量应用并令预检失效。Esc、外部点击和执行锁定关闭编辑器。「方式」表头右侧用同款胶囊提供批量下拉：全部行同一方式时显示该方式，否则显示「批量选择」；六项按 `MigrationPair.Modes` 顺序，全部行同一方式时勾选该项，没有任何行能接受的方式禁用。`BatchModeSelected` 作用于全部映射行（含未启用行），已是目标方式的跳过，逐行重算行遇到非数值方式跳过并在状态栏说明；有变更才 `RefreshRows`/`Changed` 使预检失效，无变更保留预检。批量编辑器用行集版本号 `batchRevision` 拒绝陈旧提交，翻页、缩放、滚动、`SetItems`/`UpdateItem`、只读均关闭菜单。
3. 普通公式按行列差平移，保留美元符和第三方引用地址，映射源表显式限定并核对同名目标表。递归核对定义名称的作用域和依赖。对无法解释、循环、数组、溢出及结构化引用给出预检地址。粘贴链接用原始 `SourcePath`、源表及双轴锁定地址，转义单引号，合并区仅链接主格。保存重开核实际外链与计划。预设 v2 保存 `pasteLinks`，读取 v1 时沿用原 `keepFormat` 及默认值。
4. 批量复制使用 `MigrationWpsStartup` 按当前进程视图、另一视图的顺序查找 `KET.Application` 和 `et.Application` 的 `LocalServer32`。登记入口缺失或启动在就绪前失败时，从当前 WPS 进程目录、WPS 安装目录或 `App Paths` 查找并校验金山办公签名的 `et.exe`。公共 `WpsBackgroundSession` 创建私有桌面和 Windows 作业，加载项核对归属后经本地管道传递该实例的自动化入口。`MigrationBackgroundSession` 转发复制进度。记录调用方位数、候选来源、启动阶段和 Win32 错误。用户确认改用前台时，先检查占用及原文件摘要。窗体收尾发送一次通知。
5. `MigrationRequest.ReplaceTargets` 控制原文件替换或另存副本。替换目标要求原文件关闭、可写且摘要匹配。暂存件保存、重开及包级核验通过后，`File.Replace` 在同目录原子切换并暂存替换前版本于 `复制备份/批次/原文件名` 以保障中途故障可追溯；整批执行结束后经 `DataMigrationForm.HandlePostExecuteBackups` 弹出确认框让用户自行决定去向：选「是」通过 `HostDialogService.Folder` 指定本机文件夹并由 `MigrationOutputTransaction.RelocateBackups` 逐文件拷贝与 SHA-256 核验（自动避让同名碰撞与目标原件）、随后彻底清理原临时 `复制备份` 目录并登记新路径；选「否」则由 `DeleteBackups` 立即彻底删除全部临时备份及空的 `复制备份` 目录，不残留任何备份文件。`Restore` 支持目标与自选备份位于不同盘符的跨卷还原，`DeleteBackups` 仅删除自有 `复制备份`/`迁移备份` 空目录而绝不误删用户自选目录。另存模式使用独立名称并防覆盖。后续发生并发修改时按提交摘要保护用户版本，恢复只覆盖仍匹配本次提交的字节。
6. 按宿主 STA 管理网关和计时器。Tick 入口检查 `ticking` 并暂停计时器，退出时按会话状态重启。用 `SourceChangeWatch` 按对象识别 `SheetChange`、关闭和增删表，迁移以公式文本和常量作快照。自建读簿按完整路径映射确认归属，原文件继续执行保存要求。日志写事件、线程、匹配状态及失败阶段。只读包按 1900/1904 基准把 `t=d` 日期规范到测试副本，保留数字格式、合并各格样式、行高列宽与 VBA 载荷。
7. 运行 `DataMigrationProbe` 与 `DataMigrationLiveProbe --background-buttons`，用正式窗体消息泵处理多个目标，核对写入结果、包级保真、原件摘要和恢复。日期样本同时对比日历值和数值序列，公式对比统一逆序矩形坐标并保留美元符。

8. 路径清单在宿主 STA 读取单元格计算值，先核对原地址、工作簿完整路径与表名，再一次性应用。工作簿元数据按路径复用，配对按原单元格位置展开。已确认跳过的位置随配置快照及版本 3 预设保存。逐行重算只将有效文件加入匹配池。
9. 执行复制的进度条内嵌在 `DataMigrationForm` 状态行下方（`TableLayoutPanel` + `UiProgressBar`），不新增 `Form` 子类，因此无需登记 DialogCatalog。`MigrationPlan.Mappings` 与 `pass.Request.Targets` 共用 `MigrationTarget` 对象，这是唯一可信的进度源：后台会话的 `MigrationBackgroundSession` 只转发 `Message`/`Pause`，不能靠步骤对象携带计数。批量执行 `WriteGroup` 每完成一个映射写入后将 `target.Status` 置为 `已写入` 并带 `Pause=true` 上报，`MeasureRun()` 将终态与 `已写入`/`保存副本`/`重开核验`/`更新目标原文件` 记入 `Done`，`RunFraction()` 按 `Done / Total` 每完成一个映射推进一格（保存与核验阶段上限 95%，提交结束后到 100%）。`ExecutionPlan()` 新建的目标 `Ready=false`，估算值须由 `ExecutePlan()`（及预检 `PreviewPlan()`）在启动前计算并写入 `MigrationPlan.EstimatedMilliseconds`，运行期间 `RunTiming()` 固定展示该启动前预估耗时，不再随进度实时改写剩余时间导致抖动。`Finish()` 不隐藏已完成的进度条，下一次 `Run()` 复位。`Tick()` 每 200 ms 刷新一次、阻塞步骤前强制刷新并重绘。`DataMigrationProbe.RunProgressChecks()` 离线覆盖状态分类、逐映射推进单调性、固定预估文案、长消息截断及 0%→25%→50%→95%→100%→执行结束的控件链路。
10. 批量复制多方式按包级优先、COM 整块兜底：`MigrationPackageRead.cs` 对未加密 `.xlsx`/`.xlsm` 以只读流式 `XmlReader` 完成目标簿缓存预检（全六种方式共享 `(路径, 摘要, 表名)` 缓存、含 `SheetNames`/`DefinedNames`/`ExternalLinkSet`/`styles.xml` `@` 文本格偏移及 `customHeight="1"` 行高过滤），独立预检（`PreviewOnly=true`）下「粘贴链接」「只写数值」「数值+格式」「只写格式」经 `MigrationBackgroundSession.RunManaged` 免启动后台 WPS，「公式+格式」预检跳过无用逐格样式采集；执行阶段「粘贴链接」「只写数值」「只写公式」统一分块整块写入（`WriteLinkChunk`/`WriteContentChunk`，非粘贴链接写前整块 `ClearContents` 并经 `NeedsCellTextGuard` 保护 `=普通文本`/前导零字符串）与整块重开核验（`VerifyLinkBlock`，不符格单格 `VerifyCell` 复核），「粘贴链接」优先于关闭态 `stage` 经 `VerifySavedPasteLinks` 全量核验，回退 COM 重开时经 `VerifySavedNamesAndLinks` 保持 OOXML 对 OOXML 同源核对名称与外链（规避 COM 去掉 `_xlnm.` 前缀导致的 `_xlnm._FilterDatabase` 误报）。`MigrationRangeReader`（`MigrationRangeRead.cs`）同步修复 `ReadMerges` 相邻合并区、`ReadRowHeights` 三态二分、`TextFormatCells` 列优先二分与 `SameDefinition` 精确串短路。`DataMigrationForm` 将原「预检与预览」更名为「开始预检」并在其左侧固定放置「停止操作」按钮（`migrationStop`，空闲禁用、运行中浅红启用、点击调用 `RequestStop()` 防重入且不关窗），全链路透传 `CancellationToken` 且后台 WPS 取消宽限为 2 秒。`DataMigrationProbe` 覆盖相邻合并区、取消穿透、`PackagePasteLinkChecks`（含六方式 OOXML 预检、批量数值/公式写入核验、`_xlnm._FilterDatabase` 与自适应行高）与 `StopButtonChecks`；`DataMigrationLiveProbe --links` 含相邻合并区与混合格式实机验证。

## 7. 批量生成过程表与单体汇总表

1. 用 `SummaryWorkbookBinding` 显式绑定选中的工作簿，核对 FullName、IUnknown 和绑定版本。独立选择汇总表、Lead 表头、汇总表头及模板列。更换工作簿清空预检。按表头归一化匹配「编码&简称」「全称」「选用」，以行号、编码和全称复查来源记录。
2. 按公司顺序生成 `SummaryYearColumn`，同公司下年度默认降序。单年度一公司一列，多年度一公司占年度数对应的列。以完整 `YYYYMMDD` 目录段应用 `{yyyy}`，保留月日。默认检查来源是否就位，生成逐公司逐年度清单，校验有效行列及合并区。
3. 备份汇总表，按第一行至模板列末行确定写入区间。先拆旧合并和清理，再复制值、样式、合并、批注及列宽，最后按快照恢复原公式并精确替换方括号中的模板公司文件名。跳过字符串及其他来源。含括号文件名时给完整引用加规范单引号，并登记提示。年度表头对齐值为 `-4108`，追加日志，按备份还原本批。
4. `CompanyWorkbookRules.NamingStem` 先忽略大小写去除末尾连续的 .xlsx 和 .xls，再按 `StringInfo` 裁剪指定数量的字符并追加模板后缀。旧单体预设中的 stripSuffix 在字段校验前移除。按完整路径核对保留名、碰撞及现存文件，预览与执行复用同一命名逻辑。读取用独立副本，生成用原始模板快照。只有保存重开并核对指定值和表清单后才发布。
5. 按已完成、成功、失败和剩余任务记录进度，百分比向下保留一位，末项结束后显示 100%。五个过程表窗口用 `BatchAppleUi` 绘制深蓝步骤栏、白色参数区和进度条，用青绿色标明已就绪或完成，琥珀色提示复核，红色提示失败或风险。`BatchFormStyle.FocusList` 只调整参数行可见性和高度，保留已有控件、输入与预检状态。`ExcelTaskUi.SplitBar` 将辅助操作和主操作分列，并关闭按钮组自动折行，避免自动测宽时只分配一个按钮的宽度。离线预览与透明探针停用动画计时器，以便稳定测量 100% 和 150% 布局。用 `SingleSummaryProbe`、`SummaryAnnualChecks`、`CompanyWorkbookProbe` 与 `SingleSummaryLiveProbe` 核对预检失效、列序、路径、取消、保存冲突及窗口排版。

## 8. 文本转换与同名工作表操作

1. 用 `ConversionRangeAddress` 构造地址并集，不设选区格数上限。通过宿主 STA 的 `InputBox(Type=8)` 读取范围。批量转换与批量插入按选区与 `UsedRange` 的交集分块扫描，块大小 16384 格；只用数组读取判断非空，不把空白格建成对象或逐格取 `.Text`。`HasFormula` 混合的块递归拆分到类型一致；只处理公式的命令（仅保留数值、转为公式文本、相对-绝对转换）跳过常量块，还原文本公式只扫常量。General 或文本格式的字符串直接以存储值作显示文本，数值、其他格式及公式结果仍逐格读宿主显示文本。隐藏行列照常处理，合并区仅处理左上角；`UsedRange` 只缩小扫描范围，不决定写入边界。
2. `BatchTextEdit` 按 Unicode 字符位置处理插入、截取及删除，跟踪公式原首字符。保留原等号标记时按公式写入，删除该标记时按文本处理。连续写块按目标类型与样式分组，最多 16384 格；普通值经 Value2 写入并保留前导零。读回发现 WPS 消费既有单引号时仅做一次传输转义，再核字符串内容。写入期间统一用 `ConversionApplicationState` 关闭事件和屏幕刷新并切手动计算，结束验证恢复；公式结果只在手动模式计算本次目标，避免逐块重算。
3. 公式赋值遇 `0x8FE3000B`、`0x8FE3000C`、`0x800A03EC`、`0x80020009` 时报告实测阶段和位置，按事务恢复；`0x8FE3000C` 也用于 WPS 批量公式数组含无效表达式时的拒绝。保留其他保护与保存错误的原始分类。批量插入保留公式时，先在隔离副本按块写入候选公式，整块通过后核对 `HasFormula`，遇语法拒绝再在块内二分定位无效公式；确认继续后才在源表按块提交，无效项转为带单引号前缀的文本。多格 `Formula2` 数组赋值遇 `0x8FE3000C` 时退回 `Formula` 数组。
4. 同名工作表批量操作冻结对应工作簿、表和地址。预览分文字和底层数值，确认后可同批写格式。用 `WorksheetEditBatch` 记录原内容、格式及行高，恢复最近对应批次后读回。转换批次用 `CellBlockContentChange` 按块保存正反状态，撤销/重做沿用同一块读写与核验器，混合公式/文本和样式时仍按块预检、失败回滚；其他功能继续用逐格记录。用 `CellConversionProbe`、`ConversionInteractionProbe` 与 `BatchTextEditLiveProbe` 核对预览、撤销和宿主边界。
5. 整列 104 万格、前 2000 行有文本时，修复后实测读取约 15ms、总耗时约 50ms；仅 1000 条公式的「仅保留数值」约 70ms，均不再随空白选区面积逐格增长。剩余固有成本是真实候选格的读写核验：需要宿主格式化显示文本的数值单元格仍逐格 `Range.Text`（WPS 约 1–2ms/格），稠密百万格和批量公式预检仍随实际数据量增长；转换仍在宿主 STA 同步执行，不提供处理中取消。

# 三. WordUpdater 专属开发经验

本章规定逐格 LINK 的创建、来源实例发现、更新、定位与样本回归。按原目标选区、来源地址及真实字段结果验收。

## 1. LINK 字段与表格选区

1. 用 `LinkFieldCode` 解析和生成 LINK/DDE。`LinkPasteEngine` 在原文档尾部临时区域用 `PasteSpecial` 获取原生 LINK，清除临时区并恢复选区。原文档探测失败时使用自有临时文档，完成后放弃保存关闭。数据类型使用 RTF 1、文本 2、OLE 0。字段引用用 R1C1，如 `LINK Excel.Sheet.12 "C:\样本\Book.xlsx" "Sheet1!R1C1" \t \a`。
2. 源按 Areas 顺序逐区域先行后列，目标矩形先行后列。选区上限 500 格，源与目标格数相等。先核所属表及实际范围，再从 Selection.Cells 或 Range.Cells 取得选中单元格，按物理身份去重。无法读取单格、跨表、缺格、选区内合并或嵌套时结束预检。
3. 读取父表 WordOpenXML，定位所选 `w:tc` 的 `gridSpan`、`vMerge`、`hMerge` 及子表格。累加同一行前置格的 gridSpan，将物理 ColumnIndex 换算为网格坐标。允许选区外的合并或拆分。剪贴板探测后复核同一组真实 Cell，写入前逐格重取 Range，按 `End-1` 保留单元格结束符。
4. 当剪贴板只有包围盒且格数与目标有差异时，从已打开来源读取 Ctrl 多区域。按 Application.Selection、窗口 RangeSelection、窗口 Selection 收集候选。要求 FullName、工作表名、格数与包围盒吻合，分片互不重叠。对多个不同且同样有效的候选报告歧义。
5. 全选正文顶层表格时清理旧 EditableRanges，逐表 `Editors.Add(-1)`，调用 `SelectAllEditableRanges(-1)`，最后删除临时标记并恢复 ScreenUpdating。表单保护值为 2 时结束操作。用 `LinkMapProbe`、`LinkPasteTest` 覆盖几何、重建、来源值、更新及合并表头。`CtrlSelectionLiveProbe` 通过文件关联打开工作簿副本，在默认实例为空的条件下验证六格多区域链接。

## 2. 更新、查看、定位与高亮

1. 用 `WordHostStateScope` 完整读取 DisplayAlerts 和 ScreenUpdating，再启用静默操作。任何捕获失败时结束提交，部分设置失败时恢复已尝试字段并记录。全篇更新顺序处理，断开时逆序处理。
2. `UpdateEngine` 扫描选区，浮动及内嵌对象按锚点去重。文本字段更新成功后比较结果，以 Ordinal 比较去除边缘空格、制表、CR、LF、`\a` 和 `\0` 的字符串。单列图片和 OLE 的结果类型，记录更新成功数、失败数、文本变化数与位置。
3. 查找时按稳定特征重取对象，字段定位 Code 或刷新后的 Result，内嵌对象定位 Range，浮动对象定位 Anchor。窗口依次尝试 ScrollIntoView 兼容路径，成功后交还 WPS 焦点。
4. 连续定位先清旧闪烁，再读当前原色和标黄，由 `FlashHighlighter` 约 2.5 秒后还原。关窗恢复原色，覆盖无颜色 0、其他颜色和原本黄色 7。用 `LinkViewFormProbe` 校验窗体调用顺序，独立 WPS 样本验证字段重取和颜色恢复，实际功能区操作记录计时及焦点。

## 3. 源文件、ROT 与隐藏 ET

1. 通过 `EtSelectionReader` 枚举 ROT，按注册的 Application CLSID 和剪贴板中的来源完整路径筛选。绑定匹配应用和来源 Workbook，复核其 FullName 后取 Workbook.Application。将进入同一实例的多个路径去重。比较路径时折叠连续反斜杠并保留 UNC 前缀。
2. 仅附加已运行实例。读 Workbooks、Windows、选区及 Areas 时登记每次自取 COM 引用，逆序释放。用 `EtSelectionReaderProbe` 覆盖隐藏默认实例、文件入口、同名不同路径、属性读取错误和引用平衡。
3. `EtCleanup` 从进程快照记录新出现的隐藏或状态未知 ET PID，输出进程诊断及 `CleanedHiddenHosts=0`。保留进程供用户保存和关闭。用 `EtCleanupProbe` 覆盖已有 PID、并发实例、窗口状态缺失和枚举异常。

# 四. XyCabin 专属开发经验

本章规定站点的配置、交互、下载和声音验收。离线联合发布时将页面、嵌入式快照和两个安装包作为同一批次核对。**修改在线站点前先读本章第 5 节，交付前按该节验证更新包与终端指令。**

## 1. 站点配置与接线

1. 在 `C3-XycabinSite_Configure.py` 集中维护 `SITE`、`TEXT`、`PRODUCTS`、`THEME`、`WORKFLOW`、`FUTURE`、`DOWNLOADS`、`DOWNLOAD_GUIDE` 与 `FEEDBACK`。版本从新到旧，摘要与 B1 对应版本表逐字一致，每版最多 200 字，各项连续编号。
2. 按页面区域在 TEXT 登记键，向模板的 `data-text` 或 JS 文字对象接线。文本转义，JS 配置用 JSON 序列化，动态文案用 `textContent`。主题色校验 `#RRGGBB` 后写 CSS 变量。反馈地址对应官网 HTTPS 或 `mailto`，外链使用 `noopener noreferrer`。
3. 下载链接接受无账号口令的 HTTPS。空配置禁用对应项。下载指南使用有替代文本的站内相对 PNG 和明确操作步骤。运行 `site_probe` 核对主题、导航、项目切换、指南搜索、版本筛选及空配置。
4. 用户名规则只在 `xyserver/views.py` 的 `clean_username` 维护，注册与管理员新增/修改账号共用 1–15 个字符、支持中文/符号/表情且不含控制字符的校验；编辑时用户名未变化不重校验旧账号，避免历史长用户名无法保存。前端注册表单保持相同上限与错误提示，管理员建号直接显示后端统一校验消息。

## 2. 布局、按钮与弹窗

1. 下载、版本筛选和局部操作使用对应主题配色。下载主按钮与三角按钮等高，按钮最小 45 px。反馈文本在宽屏呈一行，窄屏按容器宽度换行。
2. 下载主按钮先开指引，继续执行下载，取消关闭对话框。缺指引或浏览器缺对话框能力时走直接下载路径。下拉用 Esc、外部点击和切换项目关闭，初次焦点用 `preventScroll`。
3. 菜单常规宽 245 px，限制到可见视口。显示后清旧位移，用 `getBoundingClientRect`、`visualViewport.width` 和 `offsetLeft` 测边界，回退 `clientWidth`。左右各留 8 px，用 `translateX` 修正溢出，在 resize、scroll 重新测量。验收两种主题、两个产品、宽窄屏、打开后改宽、键盘及外部关闭。
4. 登录成功后仍由服务器重新校验会话。当前标签页只用 `sessionStorage` 传递一次性入场时间，不存登录数据。首页首屏与滚动显现分别处理，普通刷新、返回首页和直达其他页面不重播登录动画。
5. 判断跨标签切换时比较顶部标签标识。Skill 仓库、效率工具和启学指南可能共用同一视图。先收起工作台并按目标宽度渲染，再做短距离滑入。保留管理页的独立导航与预览，复测连续点击、前进后退、窄屏抽屉和系统减少动态效果。
6. Cabin 首页左上角自动天气（`.cabin-wx`）只在已登录在线首页挂载，优先复用 15 分钟同小时 `sessionStorage` 缓存，未命中时按定位权限自动选择设备定位（逆地理编码）或公网 IP 定位并回退多源接口，命中后低优先级预加载并解码对应 `weather-v3` 动漫壁纸。全屏天气按“4 时段（日出日落判定）× 7 天气”加载轻量 1080p/900p WebP，新图默认 `opacity:0` 待 `decode()` 完成后淡入，移除 SVG `feTurbulence` 滤镜并延迟 140 ms 启动粒子画布，消除首次进窗逐行加载与卡顿。

7. 运势弹窗由 `site_fortune.js` 管理标签与请求顺序，关闭或换页后忽略迟到的响应。周运与月运按浏览器当地日期划分，只有用户明确开启个性化才读取生日或八字。人生存档按账号加密，每次选择复用同一重试标识，回看改选另存分支。回归时模拟响应丢失、跨设备续玩、重选与账号隔离。回滚网站时保留 0021 表和模型注册，确保旧界面删除账号仍会清理关联记录。
8. “今日小站”卡片与运势入口文案在 `site_daily.js` 的 `catalog`、`todayView` 和 `site_template.html` 注册生日提示同步维护。线上合并版已将 `site_fortune.js` 并入 `site_daily.js`，纯文案增量需同时更新 `AA-Program/XyCabin.html` 内外脚本与两份源文件，保留 `site-data`、`installer-assets` 和其余字节，不重建离线 HTML 或改动展示逻辑。
9. 今日标签的左侧建议区使用 `ft-today` 的推算依据标签和节奏装饰填补空白，数据仍来自既有 `mode`、`day`、`element` 字段，不新增接口。上传补充信息只在 EXE、ZIP、MD 显示并由前后端共同要求版本号、索引号和资源简介，其他格式不提交且后端忽略；启学指南工作区用 flex 撑满可用高度，让拖拽提示覆盖整页。
10. 今日标签的推算依据和“起、承、合”节点使用按钮与 `aria-pressed` 提供点击、键盘聚焦和说明反馈；建议、标签和说明文字放大时必须保留换行保护。右侧用色彩说明、任务开关和小记卡片填充留白，色彩文字与色块使用同一颜色映射；操作按钮所在滚动区域保留底部间距，避免初次显示时边框被裁切。
11. 规则文件夹由 `FolderRule` 模板表与 `LearningItem.rule_mode` / `folder_rule`（0022 迁移）共同维护，逻辑集中在 `xyserver/folder_rules.py`：沿“当前文件夹 → 上级 → 根”由深到浅解析生效规则，确保子文件夹（更深层级）优先级高于父文件夹，未单独设置时默认继承最近上级，`none` 可显式关闭继承且普通用户建子夹无法绕过；上传、重命名与跨文件夹移动均在后端校验扩展名与字段（原始文件名通过动态规划校验必填与选填子序列，字段值禁止包含连接符），目录分类套用限定后缀规则时以文件夹规则后缀为准。批量“管理”接口（`GET/PATCH /api/admin/folder-rules/<id>/folders/`）在锁表查询时避免对可空外键 `folder_rule` 使用 `select_related` + `select_for_update`（防止 PostgreSQL `LEFT OUTER JOIN FOR UPDATE` 报错），改用两阶段自顶向下按深度求解虚拟树状态：上级仍应用本规则时移除子夹转为 `none`，取消已阻塞其他规则的 `none` 时不误恢复其他规则，同时支持一键复制接口 `POST /api/admin/folder-rules/<id>/duplicate/` 自动递增唯一副本名。前端 `cabinPolicyBadges` 与 `cabinRuleHelpers` 在资料区与管理页共享徽章、横幅、自动预填和实时预览；在线增量包回滚时保留 0022 增量迁移与模型定义以确保旧界面兼容存量记录。
12. 规则目录上传、删除和移动后必须恢复下载、移动与重命名。`createCabinLearning` 用 `revision/getTicket` 隔离旧响应，目录或账号重置时清理 `busy/uploading`、行拖拽与文件拖放；旧请求的 `finally` 不得复位居中的新操作。`createCabinAPI` 的 XHR 上传按无进展计时并在进度事件后续期，成功、连接中断和超时均只结算一次并清理监听；`learning_probe.js` 覆盖规则目录上传/删除后继续操作及刷新失败重试。
13. 服务器增量包的基线核对、最小片段更新和交付验证统一见本章第 5 节。
14. 后台权限由 `authority.py` 与各业务端点复核。账号批量变更按预览时确定的编号执行，重新读取操作者和目标状态，再决定跳过或阻断。模板授权以账号上的快照与增减项为准。待激活用户登录仅建立临时验证会话。访问明细在同一事务内完成固定半小时及北京时间当日去重、每日汇总和超额清理。不得从裁剪后的明细推算跨期独立访客。0023 迁移之前须备份原库，回滚时先复核升级后写入。
15. 安装器与数据库任务必须共用经服务进程核实的源码目录。两种服务器目录布局及预检失败处理见本章第 5 节。

## 3. 下载字节与离线验收

1. 构建空安装器快照供两 DLL 共同内嵌。`attach_installers` 仅写唯一 `installer-assets` JSON 区。`embedded_snapshot` 清空下载区后对照两 DLL 的网页内容。配置器单独预览时，仅使用成功交付回执中版本、大小和摘要匹配的包。
2. 按当前产品取 Base64，每 87380 字符解码为 Uint8Array，核配置摘要字段格式和实际解码字节数。创建 Blob 和临时 `a.download` 提交给浏览器。锁住重复请求，成功请求 60 秒后释放 ObjectURL，异常和 pagehide 立即释放。DLL 空数据页按百度、夸克顺序回退，均为空时显示提示。
3. `verify_installers` 在构建端核 SHA-256 并逐字节对照本轮 EXE。`download_probe.js` 对正式 HTML 的 Blob 做比对。现场以 `file://` 打开网页，各下载一包，用 `Get-FileHash -Algorithm SHA256` 对照独立包，记录浏览器版本、实际保存字节数、摘要和浏览器提示。
4. 用 try/catch 处理 localStorage。存储不可用时保留本次页面状态。剪贴板失败时提供可选文字。浏览器策略拒绝 file 访问时记录策略与实际入口。

## 4. 声音参数与异步播放

1. 点击音效为 640 Hz 正弦、70 ms、默认增益 0.40、上限 1.0，可信按钮点击限频 100 ms。背景默认 tranquility、音量 0.25、上限 0.90。保留 afternoon 与 tranquility 场景 ID，音效和背景分别调节后通过总静音和压缩器。
2. 项目内 `tranquility.mp3` 使用原音频 60 至 111 秒片段，128 kbps、44.1 kHz 立体声、首尾 200 ms 淡化。普通构建读取项目片段。Base64 转 ArrayBuffer 并经 `decodeAudioData` 解码，缓存后循环，暂停保留进度，换曲从头开始。
3. `xy-home-audio` v2 对旧音量百分比除以 2，一次迁移后保存 v2 和原音效开关。以用户选择的静音、零音量和曲目为准，失效曲目回到默认。
4. 自动播放和首次交互补播均开启时，在首次可信导航、指南或主题点击里先 resume，再异步解码。跳过搜索输入、音频控件及合成事件。用代次令牌处理暂停、静音、零音量、换曲和 pagehide，释放旧源和待调度任务。手动播放可重试。运行音频状态机探针，再在目标浏览器验证首次交互、暂停和换曲。

## 5. 在线站点增量发布与服务器终端指令

**固定交付方式**　每次修改 `C-03-Website·Xycabin` 在线功能后，除非用户另有要求，Agent 随本轮改动生成并验证增量包和配套终端指令。用户用服务器文件管理器把**一个原名的 .tar.gz 文件**上传到 Ubuntu 的 `/tmp/`，再粘贴整段命令。无需用户解压、切换目录、改名、填写摘要或另传脚本。单纯修改开发文档不触发网站发布。

### (1). 从报错定位失败阶段

| 终端现象 | 原因与处置 |
| --- | --- |
| 找不到压缩包或外层 SHA-256 失败 | 核对 `/tmp/` 下的完整文件名、大小和摘要，检查是否上传了旧修订版、自动改名或上传未完成。禁止按时间或通配符猜包 |
| 压缩包和包内文件均为 `OK`，随后提示 `文件路径异常 …/AC-Original Code/src/site_admin.js` | `20261223-admin` 把源码和数据库任务路径写死。在只有 `src` 的副本可复现。按下节识别目录，同时排查缺文件和链接。单凭该报错不能断定线上目录 |
| `site_core.py` 基线不匹配或无法识别今日小站脚本入口 | `20261221-fortune` 及 r2 的补丁假定了本地渲染器结构。线上存在定制入口及合并脚本。核对实际入口、源码与网页内联片段，参考 r3 保留定制渲染器的做法 |
| `check` 失败 | 只读预检应在停服、写文件和迁移前退出。这种情况下无需回滚。输出具体阶段、候选路径、缺失项或冲突片段编号，保留非零退出码 |
| `apply` 或 `verify` 失败 | 先检查服务、备份、操作回执及迁移状态，区分未写入、已自动恢复和部分更新。发现后续写入时先保护新数据，禁止直接覆盖旧库或盲目重跑 |

### (2). 打包前核对生产基线与目录

1. **先确定线上实际版本。** 查 B1 第四章的交付记录、用户最近一次成功的 `apply` 和 `verify` 回执、备份中的文件变更前后摘要及数据库迁移状态。分别记录已生成、已上传、预检通过和已部署。缺少成功回执的修订包列为候选基线。用实际发布归档、Git 原始文件和本轮修改前快照重建差量，不能把本机最新代码直接当作线上版本。
2. **分清三个目录。** `/tmp/` 仅收包。解压到 `mktemp -d` 创建的私有暂存目录。部署根目录沿用 `/opt/auditcabin/repo/C-03-Website·Xycabin`，服务沿用 `auditcabin.service`。核对中点 `·`、大小写、`AA-Program/XyCabin.html` 和 systemd 实际工作目录、进程入口。若有更新的生产回执，按回执统一更新命令与演练配置。
3. **源码目录只定位一次。** 安装器在部署锁内同时检查根目录下的 `src` 与 `AC-Original Code/src`。检查 `site_admin.js`、`xyserver/settings.py`、`views.py`、`models.py` 等标志文件和本包实际目标。空目录不能遮蔽完整目录。两处都完整时用运行中服务的工作目录和入口唯一匹配。无法唯一定位、路径越界、经过符号链接或必需文件缺失时停止，禁止创建空文件凑齐路径。
4. **所有阶段共用同一目录。** 打印并写入回执，传给预检、文件补丁、备份、迁移、验证和回滚。数据库子进程复用服务解释器、账号与运行环境，以选定源码目录为工作目录，核对 Django 的 `SITE_ROOT`、实际导入的 `xyserver`、数据库和迁移。禁止在另一处再拼接本机路径。复用安装器前可对照 `AD-Temporary Space/build/admin-r2-release/` 下的 `package/update.py`、`package/db_task.py`、`paths_test.py` 和 `rehearse.py`。
5. **按最小片段更新。** 对照实际线上文件摘要、LF/CRLF、无 `ResourceGroup`、合并脚本及定制渲染器等差异。分别核对源文件与 HTML 内联内容，每个片段须唯一匹配变更前或变更后的已知内容。普通站点更新前后核对 `site-data`、`installer-assets` 及内嵌安装包摘要不变。遇到未知差异先取得只读证据，再修订补丁，禁止放宽检查或整文件覆盖。

### (3). 从最终压缩包生成命令

1. 统一输出到项目内 `AD-Temporary Space/build/server-update/`。生成 `auditcabin-site-update-日期-主题[-rN].tar.gz`、同名 `.sha256`、配套中文终端指令和文件清单。每次修订使用新文件名，保留旧包与回执。包内附 `apply-update.sh`、`SHA256SUMS` 及本批次所需的脚本、补丁、迁移和依赖。
2. **先封包，后生成指令。** 从最终文件读取原名、实际字节数和 SHA-256，使用同一份发布信息生成校验文件、说明和聊天中的指令。重打包后全部重算，禁止套用上轮文件名、摘要或备份位置。交付时先给唯一推荐包的链接，再给可直接粘贴的完整命令。单独列出只读预检、验证、备份位置及回滚指令，回滚不得混入正常升级流程。
3. 以下为**生成模板**。Agent 必须替换 `__PACKAGE__` 和 `__SHA256__`，并检查交付文本中没有未替换标记。使用 UTF-8、LF、半角引号和绝对路径。不要粘入终端提示符、HTML 实体或 Markdown 转义。开头与结束标记各独占一行，末尾标记顶格。命令在私有目录中校验同一份副本后再解压，安装器先验证包内清单。

```sh
sudo sh -s <<'AUDITCABIN'
set -eu
umask 077
pkg='/tmp/__PACKAGE__'
test -f "$pkg" && test ! -L "$pkg" || { echo "请核对上传文件 $pkg" >&2; exit 1; }
stage=$(mktemp -d /var/tmp/auditcabin-update.XXXXXX)
install -m 600 -- "$pkg" "$stage/update.tgz"
printf '%s  %s\n' '__SHA256__' "$stage/update.tgz" | sha256sum -c -
tar --no-same-owner -xzf "$stage/update.tgz" -C "$stage"
set -- --root '/opt/auditcabin/repo/C-03-Website·Xycabin' --service auditcabin.service
sh "$stage/apply-update.sh" check "$@"
sh "$stage/apply-update.sh" apply "$@"
sh "$stage/apply-update.sh" verify "$@"
AUDITCABIN
```

### (4). 交付前逐项验证

- [ ] 从最终归档重新解压，校验外层摘要、包内清单、依赖、入口及补丁。核对上传文件名与每段命令完全一致。对最终命令的 here-document 正文和安装脚本分别运行 `sh -n`，再按用户从任意目录粘贴的方式在隔离站点演练。仅检查外层 here-document 不能验证正文语法。
- [ ] 每个声明支持的版本都要覆盖两种源码布局。另测仅有短目录、另一目录为空、两处都完整、真正缺文件、Django 根目录不一致及已安装本版。通过实际入口验证数据库工作目录，不能只给测试函数手工指定正确路径。
- [ ] 核对 `check → apply → verify` 的退出码与 `PASS check`、`PASS apply`、`PASS verify`。每阶段失败必须非零退出并阻断后续阶段。验证备份可恢复、重复执行不重复写入、回滚后原站可用。覆盖错误摘要、基线冲突、空间不足、迁移或重启失败以及更新后文件和数据库新增写入的回滚保护。
- [ ] 记录包名、摘要、适用基线、实际演练组合、退出码和日志路径。仅在收到生产验证回执后登记上线。模拟的 systemd、本地 SQLite、真实服务器、浏览器及 WPS 验收分别说明。未通过的检查先修复再重新封包验证，无法验证的范围明确列出。
