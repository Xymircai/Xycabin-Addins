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

6. 登录状态由两款加载项共享。使用 Windows 当前用户 DPAPI 加密本机密钥和会话，按代次核对再原子替换，网络请求放在文件锁之外。功能区固定账号按钮与业务入口都检查登录状态。宿主 UI 线程负责刷新界面，跨线程回包用窗口句柄调度。通过 AddinAccountProbe 在隔离目录验证状态切换、延迟回包、离线超期和远程撤销。
7. 加载项调用 /api/addin/ 下的 login、verify、check 和 logout。服务器将账号状态、设备标识摘要和本机随机密钥绑定，复用网站邮件发送与核销逻辑。按账号串行发放会话。新设备验证成功后固定信任 45 天，主动退出只结束会话。改密或停用使原账号状态失效，远程撤销删除该设备的信任和会话。使用 test_addin_login 与 test_addin_visits 验证权限、设备数量、浏览器别名和独立统计口径。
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
2. `DialogSizes.xml` 按程序集隔离，同时保存 `<Window>` 自定义尺寸与 `<Popup>` 一键操作成功弹窗开关（由 `PopupCatalog` 登记稳定按钮 ID 及默认值，仅持久化偏离默认值的项，并经 `FormatSession.Data.SuccessPopups` / `DialogPopups.ShouldShow` 按文件摘要热读取、保存即生效）。禁用 DTD，验证版本与范围，锁内比较摘要并原子替换；替换遇 Win32 32、33、1175 且临时文件仍在时最多尝试五次，间隔 50、100、200、400 毫秒，仍失败则保留原文件并报未保存。损坏值恢复默认，未来版本以只读方式呈现，未知窗口与弹窗开关 ID 均原样保留。使用 `ResizeBegin`、`ResizeEnd` 捕获用户尺寸，显式保存草稿；九列表格最右侧「成功弹窗」列采用 `RoundedPopupToggleCell` 与「恢复选中默认/恢复全部默认」联动。以实际文字宽度和缩进计算目录命令列，绘制与命中共享坐标。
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
3. 收入成本抵消由 `EliminationRevenueDiffBuilder` 对齐往来抵消架构：按有向交易对 `(销售方 A → 采购方 B) × 年度` 配对（反向 `B → A` 独立配对不轧差），销售方收入汇总 `A → B` 营业收入，采购方成本优先汇总 `B → A` 营业成本（反向无成本且卖方同行含收入与成本时回退同行成本），以小抵大 `Offset = MAX(0, MIN(销售方收入, 采购方成本))`，差额 = `销售方收入 - 采购方成本`。未实现内部交易损益 `U` 优先取映射列求和，否则按卖方同行毛利或 `Offset` 乘未对外销售比例，两列均未映射时 `U = 0` 不阻断。同步产出 12 列「收入抵消差异」与矩阵式「收入抵消结果」（`U = 0` 写借营业收入/贷营业成本 2 行；`U ≠ 0` 写借营业收入 `Offset`、贷营业成本 `Offset - U`、贷存货 `U` 共 3 行，跳过零金额对）。
4. 正式写入静态金额。对公式探针，结果表引用实际差异表对应金额列（往来 M 列，收入成本 G、J、K 列），先取得差异表名再生成公式；扩展区间起于数据首行，例如 `$O$3:$O$1048576`。
5. 用独立的差异表与结果表记录目标。执行保存、同批快照、拆旧合并、清区间、写入及读回，复用本批备份恢复。金额列用会计格式，表头行高下限 26，结果表与差异表按 `#4874CB`、白字和 Times New Roman/宋体 11 写样式。`EliminationProbe` 与 `LiveVerify` 检查双向配对、以小抵大、未实现损益 2/3 行平衡、层级作用域、对称回写及恢复。
6. 往来抵消与收入成本抵消的全部输出表（含非层级两表、层级各作用域结果/差异表与集团往来/收入差异汇总表）的表头及全部非金额数据列水平、垂直居中，金额列保留会计格式与右对齐。WPS 下对含纵向合并表头的整块区域赋对齐可能失效，`FinishMatrixOutput` 在 AutoFit 与行高设置后按单元格或 `MergeArea` 逐格重设居中。差异表格式行跨度取最后一个数据行 `RowNumber` 减数据首行加 1，`RowNumber` 已含组间空行，不再另加空行数。合并抵消弹窗共用四页签工作台窗体（列角色映射、抵消差异预览、抵消结果底稿、校验与执行日志），修正结果预览固定列与年度借贷列索引对齐，表头行默认 2、写入空行默认 1。
7. 往来抵消与收入成本抵消的层级模式均支持「核算主体层级」与可选「客商主体层级」两列；映射任一列即进入层级模式（`EliminationEngine.IsHierarchyMode`），共用 `EliminationDiffBuilder.HierarchyCollector` 逐行解析并校验一致性，按最近共同父分组（LCP）单次归属并另存新工作簿（首张为「集团往来差异汇总表」或「集团收入差异汇总表」，其后依次为各作用域结果表与差异表）。映射「合并抵消金额」列时，往来抵消按同主体/净额法分摊，收入成本抵消按源行升序向卖方收入行与买方成本行对称分摊 `Offset`（未匹配或超额行写 0），均支持分层 LCP 口径回写、自动保存与快照还原。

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
5. 按已完成、成功、失败和剩余任务记录进度，百分比向下保留一位，末项结束后显示 100%。审计工具箱八个窗口共用 `AuditWorkbenchUi`（`AuditWorkbenchBanner` 冰蓝三步流程横幅、`AuditWorkbenchTabs` 带实时计数角标的分段胶囊页签、`AuditWorkbenchCards` 圆角分组卡片及 `AuditGridHelper` 单行加粗居中表头与编辑框居中对齐），五个过程表窗口在此基础上结合 `BatchAppleUi` 分为「参数配置」「名单与任务预览」「运行日志」三页签并保持 `SingleSummaryForm(true)` 首控件 `SummaryAreaView` 契约不变。`ExcelTaskUi.SplitBar` 将辅助操作和主操作分列，并关闭按钮组自动折行，避免自动测宽时只分配一个按钮的宽度。离线预览与透明探针停用动画计时器，以便稳定测量 100% 和 150% 布局。用 `SingleSummaryProbe`、`SummaryAnnualChecks`、`CompanyWorkbookProbe` 与 `SingleSummaryLiveProbe` 核对预检失效、列序、路径、取消、保存冲突及窗口排版。

## 8. 文本转换与同名工作表操作

1. 用 `ConversionRangeAddress` 构造地址并集，不设选区格数上限。通过宿主 STA 的 `InputBox(Type=8)` 读取范围。批量转换与批量插入按选区与 `UsedRange` 的交集分块扫描，块大小 16384 格；只用数组读取判断非空，不把空白格建成对象或逐格取 `.Text`。`HasFormula` 混合的块递归拆分到类型一致；只处理公式的命令（仅保留数值、转为公式文本、相对-绝对转换）跳过常量块，还原文本公式只扫常量。General 或文本格式的字符串直接以存储值作显示文本，数值、其他格式及公式结果仍逐格读宿主显示文本。隐藏行列照常处理，合并区仅处理左上角；`UsedRange` 只缩小扫描范围，不决定写入边界。
2. `BatchTextEdit` 按 Unicode 字符位置处理插入、截取及删除，跟踪公式原首字符。保留原等号标记时按公式写入，删除该标记时按文本处理。连续写块按目标类型与样式分组，最多 16384 格；普通值经 Value2 写入并保留前导零。读回发现 WPS 消费既有单引号时仅做一次传输转义，再核字符串内容。写入期间统一用 `ConversionApplicationState` 关闭事件和屏幕刷新并切手动计算，结束验证恢复；公式结果只在手动模式计算本次目标，避免逐块重算。
3. 公式赋值遇 `0x8FE3000B`、`0x8FE3000C`、`0x800A03EC`、`0x80020009` 时报告实测阶段和位置，按事务恢复；`0x8FE3000C` 也用于 WPS 批量公式数组含无效表达式时的拒绝。保留其他保护与保存错误的原始分类。批量插入保留公式时，先在隔离副本按块写入候选公式，整块通过后核对 `HasFormula`，遇语法拒绝再在块内二分定位无效公式；确认继续后才在源表按块提交，无效项转为带单引号前缀的文本。多格 `Formula2` 数组赋值遇 `0x8FE3000C` 时退回 `Formula` 数组。
4. 同名工作表批量操作冻结对应工作簿、表和地址。预览分文字和底层数值，确认后可同批写格式。用 `WorksheetEditBatch` 记录原内容、格式及行高，恢复最近对应批次后读回。转换批次用 `CellBlockContentChange` 按块保存正反状态，撤销/重做沿用同一块读写与核验器，混合公式/文本和样式时仍按块预检、失败回滚；其他功能继续用逐格记录。用 `CellConversionProbe`、`ConversionInteractionProbe` 与 `BatchTextEditLiveProbe` 核对预览、撤销和宿主边界。
5. 整列 104 万格、前 2000 行有文本时，修复后实测读取约 15ms、总耗时约 50ms；仅 1000 条公式的「仅保留数值」约 70ms，均不再随空白选区面积逐格增长。剩余固有成本是真实候选格的读写核验：需要宿主格式化显示文本的数值单元格仍逐格 `Range.Text`（WPS 约 1–2ms/格），稠密百万格和批量公式预检仍随实际数据量增长；转换仍在宿主 STA 同步执行，不提供处理中取消。

# 三. WordUpdater 专属开发经验

本章涵盖逐格 LINK 的创建、来源实例发现、更新与定位，以及表格模板、数字格式和定稿。按原目标选区、来源地址及真实字段结果验收。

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

## 4. 选区编辑与清洁定稿

1. 用 WordEdit 统一 COM 释放、选区拆分、域保护和可用时的 UndoRecord。正文与表格的结束位置不能按可见字符串长度盲写。定位前核对原文，逆序修改，数字格式只替换完整数字：其中「添千分位」统一按 `ToHundredths` 四舍五入保留两位小数并分组，「添加万字」与「添百分号」一致仅在末位追加「万」并跳过已有「万/萬」。去除空白另外保护单元格末尾、分页符、浮动对象锚点和英文单词间隔。
2. 清洁定稿在宿主线程读取文档，确认窗口只接收统计快照。确认后复核活动文档。未修改的本地文件复制原件，有未保存修改时尝试 SaveCopyAs，备份失败则先停止。关闭修订后按 StoryRanges、NextStoryRange 与文本框遍历，保留显示结果，逐域断开外部数据与表格公式。接受修订和删除批注后重新获取范围、统一字色与底纹，再检查残余链接。
3. NumberFormatProbe 和 OneClickToolsProbe 使用离线样本。现场测试需用副本核验含链接的跨单元格选区、图形、不同页眉、脚注、批注、修订、备份路径和撤销，逐项记录宿主不支持的接口。

## 5. 表格模板与拆分按钮

1. 配置器以 btnTableFormat 表示一个可改名的命令。拆分按钮依次含主按钮和常规菜单。每个模板位置独立生成显隐、名称和执行回调，避免依赖 WPS 代理的 control.Id。自定配置跳过模板选择项，保留原有菜单的动态排序。模板库和菜单共用 TableTemplateLimit 上限。
2. TableFormatService 在宿主线程吸取样式、套用模板。编辑窗口接收纯数据并预览，保存后刷新功能区。模板选择按稳定 ID 提交。多段选区只返回末段时核对全文表数及全选记录，需扩大范围时先确认。对有合并的表先检查 WordOpenXML 与手动行数设置。
3. TableFormatProbe 覆盖模板和预览，RibbonProbe 校验原生结构及图标。表格格式和清洁定稿登记在 DialogCatalog 与 DialogPreviewFactory，键分别为 word.tableFormat 和 word.cleanFinalize。

# 四. XyCabin 专属开发经验

本章规定站点的配置、交互、下载、声音验收与资源/实现方案资产沉淀。离线联合发布时将页面、嵌入式快照和两个安装包作为同一批次核对。**设备接入、在线站点开发和部署先读本章[第 5 节自动化发布规范](#5-自动化发布规范)；每次新增或改动网站图片、视频、音乐或按钮/页面 UI 实现，交付前必须执行本章[第 12 节 AB-Resource 资产沉淀规范](#12-ab-resource-资产沉淀与-d2-solution-规范)。**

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
5. 判断跨标签切换时比较顶部标签标识。Skill 仓库、效率工具和启学指南可能共用同一视图。先读取桌面侧栏保存的折叠偏好，按目标宽度渲染并同步选中项。切换标签只关闭移动端抽屉。站内片段跳转统一使用 cabinLink 与 data-route，复测回车、Ctrl/Cmd 点击、中键打开和正文目录定位。外部地址保留原生链接。保留管理页的独立导航与预览，复测连续点击、前进后退、窄屏抽屉和系统减少动态效果。
6. Cabin 首页左上角的自动天气（`.cabin-wx`）仅在已登录的在线首页显示。宽度大于 600 px 时挂在 body，距左侧和顶栏下沿各 22 px，随页面切换隐藏。601 至 1279 px 为标题预留位置。600 px 及以下回到首屏随滚动移出。天气数据优先复用 15 分钟同小时 `sessionStorage` 缓存，未命中时按定位权限自动选择设备定位（逆地理编码）或公网 IP 定位并回退多源接口，命中后低优先级预加载并解码对应 `weather-v3` 动漫壁纸。全屏天气按“4 时段（日出日落判定）× 7 天气”加载轻量 1080p/900p WebP，新图默认 `opacity:0` 待 `decode()` 完成后淡入，移除 SVG `feTurbulence` 滤镜并延迟 140 ms 启动粒子画布，消除首次进窗逐行加载与卡顿。

7. 运势弹窗由 `site_fortune.js` 管理标签与请求顺序，关闭或换页后忽略迟到的响应。周运与月运按浏览器当地日期划分，只有用户明确开启个性化才读取生日或八字。人生存档按账号加密，每次选择复用同一重试标识，回看改选另存分支。回归时模拟响应丢失、跨设备续玩、重选与账号隔离。回滚网站时保留 0021 表和模型注册，确保旧界面删除账号仍会清理关联记录。
8. “今日小站”卡片与运势入口文案在 `site_daily.js` 的 `catalog`、`todayView` 和 `site_template.html` 注册生日提示同步维护。线上合并版已将 `site_fortune.js` 并入 `site_daily.js`，纯文案增量需同时更新 `AA-Program/XyCabin.html` 内外脚本与两份源文件，保留 `site-data`、`installer-assets` 和其余字节，不重建离线 HTML 或改动展示逻辑。
9. 今日标签的左侧建议区使用 `ft-today` 的推算依据标签和节奏装饰填补空白，数据仍来自既有 `mode`、`day`、`element` 字段，不新增接口。上传补充信息只在 EXE、ZIP、MD 显示并由前后端共同要求版本号、索引号和资源简介，其他格式不提交且后端忽略；启学指南工作区用 flex 撑满可用高度，让拖拽提示覆盖整页。
10. 今日标签的推算依据和“起、承、合”节点使用按钮与 `aria-pressed` 提供点击、键盘聚焦和说明反馈；建议、标签和说明文字放大时必须保留换行保护。右侧用色彩说明、任务开关和小记卡片填充留白，色彩文字与色块使用同一颜色映射；操作按钮所在滚动区域保留底部间距，避免初次显示时边框被裁切。
11. 规则文件夹由 `FolderRule` 模板表与 `LearningItem.rule_mode` / `folder_rule`（0022 迁移）共同维护，逻辑集中在 `xyserver/folder_rules.py`：沿“当前文件夹 → 上级 → 根”由深到浅解析生效规则，确保子文件夹（更深层级）优先级高于父文件夹，未单独设置时默认继承最近上级，`none` 可显式关闭继承且普通用户建子夹无法绕过；上传、重命名与跨文件夹移动均在后端校验扩展名与字段（原始文件名通过动态规划校验必填与选填子序列，字段值禁止包含连接符），目录分类套用限定后缀规则时以文件夹规则后缀为准。批量“管理”接口（`GET/PATCH /api/admin/folder-rules/<id>/folders/`）在锁表查询时避免对可空外键 `folder_rule` 使用 `select_related` + `select_for_update`（防止 PostgreSQL `LEFT OUTER JOIN FOR UPDATE` 报错），改用两阶段自顶向下按深度求解虚拟树状态：上级仍应用本规则时移除子夹转为 `none`，取消已阻塞其他规则的 `none` 时不误恢复其他规则，同时支持一键复制接口 `POST /api/admin/folder-rules/<id>/duplicate/` 自动递增唯一副本名。前端 `cabinPolicyBadges` 与 `cabinRuleHelpers` 在资料区与管理页共享徽章、横幅、自动预填和实时预览；在线增量包回滚时保留 0022 增量迁移与模型定义以确保旧界面兼容存量记录。
12. 规则目录上传、删除和移动后必须恢复下载、移动与重命名。`createCabinLearning` 用 `revision/getTicket` 隔离旧响应，目录或账号重置时清理 `busy/uploading`、行拖拽与文件拖放；旧请求的 `finally` 不得复位居中的新操作。`createCabinAPI` 的 XHR 上传按无进展计时并在进度事件后续期，成功、连接中断和超时均只结算一次并清理监听；`learning_probe.js` 覆盖规则目录上传/删除后继续操作及刷新失败重试。
13. 服务器增量包的基线核对、最小片段更新和交付验证统一见本章第 5 节。
14. 后台权限由 `authority.py` 与各业务端点复核。账号批量变更按预览时确定的编号执行，重新读取操作者和目标状态，再决定跳过或阻断。模板授权以账号上的快照与增减项为准。待激活用户登录仅建立临时验证会话。访问明细在同一事务内完成固定半小时及北京时间当日去重、每日汇总和超额清理。不得从裁剪后的明细推算跨期独立访客。0023 迁移之前须备份原库，回滚时先复核升级后写入。
15. 安装器与数据库任务必须共用经服务进程核实的源码目录。两种服务器目录布局及预检失败处理见本章第 5 节。

16. 分步剧场用资源标识、功能标识和步骤位置查找场景。修改内置步骤时同步维护 `site_app.js` 的 `guideScenes` 与 `demoInput`，再跑 `site_probe.py` 中的 GuideProbe。上传素材使用服务端批准后的排序，受保护资源在授权前不请求文件。离线构建跳过视频和超过 256 KiB 的图片，但保留其余图片原始步号。浏览器验证要含断图、密码授权、切换原生演示、关闭弹窗与路由切换后停止连播。
17. 从长列表底部跨分类切换时，Chromium 可能仍把点击交给外层容器。复现路径为分别打开并关闭 Word 和 Excel 最后一张功能卡片，再从侧栏进入 Skill 仓库并实点首卡。仅移除位移动画仍能复现。指南只对标题做入场动画，资料表不对整页做入场动画。判断点击是否可达时，同时核对 `elementFromPoint`、实际点击结果和浏览器报错。
18. 启学指南分组从现有 `group`、`group_order`、`group_value` 读取全量计数与跨页结果。折叠通过分组路径隐藏原有表格行，保留勾选、拖拽和行内按钮。用真实浏览器复测含空索引、多级分组、筛选后最后一条记录移除、批量上传和删除后的行内操作。
19. r26 的 Cabin 首页按联动演示、全站入口、审计场景剧场、资源下载、站点动态排列，五区共享背景动效。访问和版本上下全宽排列，按产品展开独立时间线。账号表单使用同一个 cabinPasswordEye，密码仅主动切换可见。新数据表保留原生表头和列结构，验证拖动分隔线、双击自适应、方向键、Home 还原、重绘后列宽与筛选导出。全站入口沿用可见性配置，首屏数字与版本更新读取当前产品和指南。精选场景按产品、指南标识和步骤复用分步剧场，缺失时隐藏相应入口。验证键盘切换、对照操作、打开完整指南后返回原场景与焦点。首页下载仅按已有授权与配置展示直接下载，无推荐下载的分类可链接到资源目录。天气、食谱、城市和访客统计在在线登录和游客会话中显示。600 px 及以下将今日小站入口移入顶栏，跨断点时保留菜单和焦点。复测含登录数据的精简网页与离线文件，覆盖长昵称、窄屏、深浅色和减少动画，确认首屏外内容滚入前可见。
20. 会话检查由 site_session.js 统一调度。可见普通页面间隔 30 秒，管理页间隔 10 秒，恢复显示或收到跨标签提示后重查。音乐设置用会话接口可选的 music=1 合并读取，保留原接口。权限仍由每个端点判断。无 BroadcastChannel 时使用定时复核，不把用户资料或票据写入跨标签消息。测试包含权限变更、重复请求、网络异常、切页和跨标签退出。
21. 首页只跨请求复用无用户信息的模板和静态教程清单，清单按根目录、栏目、资源和指南隔离，30 秒内重新检查。上传素材、访问权限和下载入口按请求核验。目录读取批量获取编辑动作和站点设置，内容编辑与下载覆盖仍分开判定。访问去重命中不再申请写锁，未命中在原事务内复核并更新过期标记。全局过期清理由原清理线程负责，保留半小时边界、UTC+8 日期和 15000 条明细上限。
22. 从网站源码目录运行 `python -B tools/home_perf_probe.py`，在临时 SQLite 里测访客页、登录首页、会话和五万条审计记录，输出 JSON。先备好 requirements-server.txt 对应依赖。计时不含代理及网络，压缩体积为模拟值。用 `python -B tools/online_assets.py` 在 AD-Temporary Space/build/online-assets/bundles 复核分包和清单。r23 对照 /?cabin_inline=1 和 /，首页冷访问加上主脚本及样式，重复访问流量需另用浏览器确认实际命中。site_core.py 把公共脚本、会话与资料库按顺序写入同一个入口。r22d 更新包在服务器上沿用 site_learning.js 合并入口，增量更新时同时核对网页、入口和实际渲染器。
23. r23 起对进入主站后的静态快照分包，须在写入账号、权限及引导数据前完成。保留 HTML 的 no-store。静态脚本和样式按内容摘要生成 URL，响应带 private 和 immutable，管理代码另查 is_staff。保持脚本摘要、内容安全策略、样式顺序和分包依赖一致。修改今日小站、后台或入口时运行 test_bundles，并在两种首页上实测菜单、返回、直达、失败重试和缓存。装载器依赖今日小站的 dialog 与 icon。遇到未知脚本结构，安装器先停止，已运行站点自动回到内联。


24. r27 登录页与首页共用 site_auth.js 的 cabinAtmosphere。登录页不加载个人编辑器。游客通过 POST /api/guest/ 建立浏览器会话，公开目录按匿名可见范围过滤，下载、资料预览、管理及个人接口仍要求登录。公开分包使用摘要核验，admin 仍限管理员。访问去重沿用签名浏览器 Cookie，打开登录页不计数。测试覆盖直达链接、刷新、登录后继续操作及游客转登录去重。
25. 头像用 SiteSettings 的 avatar:账号编号 保存版本，文件存入运行目录 avatars，上传只接受当前账号。按账号编号批量解析昵称和头像，历史来源无账号时保留纯文字。/api/ 下统一 no-store，页面显示用 /media/avatars/ 的版本地址。网址投稿分别写入 websub:标识，审核与后台编辑在同一 web_directory 修订锁下检查重复和容量。导航与审核权限分开检查。回归入口为 xyserver/test_community.py。发布前确认本地分离的资料库及发票脚本与生产合并入口按换行拼接后逐字节相同。
26. 注册、激活、找回和个人设置的新密码使用 xyserver/password_policy.py 和 site_auth.js 的 passwordChecks，长度按 Unicode 码点计算，数字用 Nd，符号用 P 或 S。四种邮箱验证码共用 mail_verification.check_bound_code，预校验成功只返回有效期，正式提交在账号事务中核销。两步合计错误五次失效，重置密码对未知邮箱返回一致反馈。门槛页按 auth- 前缀提取控件和关键帧，运行 test_performance 复核 110 KiB 上限。
27. 页脚三组上弹菜单由 C3 的 FOOTER_LINKS 配置，site_core.footer_navigation 校验和转义后写入模板。site_app.js 依据当前可见栏目隐藏链接和空组。桌面检查悬停移入菜单、点击、键盘和 Esc，触屏检查点外部收起、窄屏及横屏下今日小站与页脚互不遮挡。前后台共用 mountRail，收起时点击应关闭浮层并进入首个可用子页，悬停或按右方向键展开子菜单。保持 site-data 和 installer-assets 不变，生产短目录的模板使用已渲染导航。站内目标使用 data-route，版本更新指向 #welcome/updates。验证注册、找回、换绑和首次激活时使用隔离数据库与内存邮箱，公网检查不发送测试邮件。
28. 用户信息管理通过 console.validate_account_password 按操作者身份校验新增、编辑和临时密码。仅超级管理员在该页面可跳过长度和字符组合规则，包括编辑自己。Excel 导入在写锁外计算密码哈希，在锁内按最新权限复核。编辑时密码留空表示保留，清空其他账号密码需明确勾选。登录与当前密码复核须保留首尾空格和完整长度。回归见 xyserver/test_console.py。
29. FinAxis 的 SVG 与动态 favicon 共用 site_template.html 中的图形，默认星枢双轴与 site_favicon.ico 一致。主页设置的图标卡片通过 PATCH /api/admin/brand-icon/ 单独保存 SiteSettings 中的 brand_icon，后端校验 welcome 权限，仅接受 axis、ribbon、prism。保存成功后更新当前页面并通知同源标签页，已登录的其他会话随原有会话检查同步。旧配置快照缺少图标字段时保留当前选择。回归覆盖八套配色、深浅模式、减少动态效果、保存失败和刷新重入。
30. 使用旧快照时，xyserver/site_startup.py 在拆分登录页、主站内联页和分包前映射 AuditCabin、XyCabin 及首页导航 Cabin。默认标题为 Hub · FinAxis，保留自定义站名。旧快照中的 site-data 与 installer-assets 原样保留。核对生产短目录中合并的 site_learning.js 包含最新 site_session.js，并分别核验登录页、主站、通知邮件和导出文件名。
31. site_learning.js 仅在原有移动权限生效时允许从 .learning-title-link 开始鼠标拖动。移动达到 6 像素后才接管，拖动结束或取消时抑制同次点击。核验文件、文件夹、上级目录、面包屑、多选、无效落点和 Esc，兼顾修饰键、键盘与触屏点击。
32. 项目入口为 #tools/projects。site_core 将 site_projects.js 编入 library，site_projects.css 编入 style。生产短目录的脚本和样式合并在 site_learning.js 与 site_style.css。线上入口与接口按 User.can_use_projects 校验，离线页面仅展示示例。私有导图用账号过滤、修订号防止覆盖。project_graph 拒绝循环、失效连线和未声明字段。修改输入清除本节点及下游状态。project_jobs 按依赖派发，每个账号同时运行一张图，每图最多三项并发。汇总框等待所有前置节点完成，转交结果且不调用模型。project_agents 只连接预设 HTTPS 服务商，禁止从导图接收地址。按任务传递提示词、所需文本、表格数据和前置结果。节点密钥优先于服务商密钥，密钥仅用于当前页面、请求与运行内存，禁止写入导图和执行结果。回归用模拟传输覆盖并发、人工确认、重试、停止与迟到结果，见 test_projects.py 和 test_project_files.py。
33. 超级管理员登录先验图形验证码及账号密码。device_login.py 用待验证会话绑定账号状态，验证绑定邮箱的一次性验证码后才建立登录会话，签发 30 天有效、限本主机且带签名的 Secure、HttpOnly、SameSite=Strict 浏览器 Cookie。密码、邮箱或会话代际变化时原信任失效。仅超级管理员能更改发信设置，换绑经个人设置验证。启用前须核对超级管理员账号、已验证邮箱与可用发信配置，缺失时不能跳过验证。test_device_login.py 和隔离浏览器测试使用内存邮箱。生产只做无敏感内容的就绪检查。
34. 桌面端空白左键框选，Shift 按框选起点的选择集切换，鼠标仅中键拖动平移。为兼容 Edge 手势，不捕获右键指针，单击右键按空白区和节点分别显示菜单。测试触屏单指与双指、滚轮方向、键盘焦点、Alt 临时取消吸附、整组选区的边缘与等间距标尺。标签顺序通过 ProjectMap.position 和账号范围内的排序接口持久化，切换前须成功保存。仅超级管理员可写入 11 项主备按键与 7 家模型预设，普通主页管理员只读。兼容旧版三项快捷键与配置备份。服务商模型列表经 project_agents 使用固定地址查询，密钥和实时结果不写入配置。
35. project_store 将上传原件和产出按导图、文件 UUID 保存至 RUNTIME_ROOT/project-files，由 ProjectFile 记录归属，下载、预览及 ZIP 查询均校验导图所有者。站点配置备份不含业务文件。另行备份业务数据时应同步保护数据库和此目录。旧附件没有原件时只能读取文字。project_delivery 仅接受结构化数据，在限定的原件和上游引用中选择副本。project_files 在隔离进程内调用 project_documents 和 project_pdf，拒绝任意路径、代码和超限内容。文件指令失败最多重试一次，再失败进入待确认，保留摘要。回归覆盖八种格式、跨账号访问、确认替换、下游引用、取消后迟到结果和事务提交后的文件清理。
36. 主页设置中的 project_attachment_mib 存放单份原件上限。默认 5 MiB，可由超级管理员在 1 至 20 MiB 之间调整，每节点最多 66 份、合计 64 MiB，其中非工作簿附件最多 5 份，普通附件提取正文最多 3 万字符。XLSX 支持按需读取。后端以当前配置校验上传，预览和已保存的引用按处理器上限读取，普通文件单份产出上限为 10 MiB。站点配置快照含此字段，旧快照缺失时保留当前值。
37. 工作台折叠栏的一级菜单按可见根目录查询，接口只返回文件夹和资料的名称、类型、标识，以及可见资源的 slug。切换栏目时丢弃过期响应。直达页面不弹出同名菜单。启学指南只展示有权限的根目录文件夹，加载中、空列表和请求失败时不展示浮层，键盘打开后聚焦首项。侧栏及浮层显示“项目集成管理”，A-1 保留在表格索引列。入口使用同级工具图标，表格上传人显示向宇，账号匹配时沿用用户头像。修改专属脚本和样式后，按 UTF-8、LF 计入 site_projects.js 和 site_projects.css 的字节数，更新 site_learning.js 中 projectEntry 的时间和大小。生产短目录打包时将两个脚本的补丁依次合入 site_learning.js。
38. 任务节点支持可选 thinking 与 max_tokens 字段。缺省或 default、0 采用模型默认思考和输出设置。未指定输出上限时省略该参数，要求上限的 Anthropic 通道使用 16384 tokens。单次自定上限、响应体、工具执行时间和文件大小仍受校验。project_agents.PROFILES 同时供后端验证与前端筛选。模型标识由服务商和准确 ID 共同决定，文档链接固定，实时候选仅供当前密钥使用。连接测试单独选择较低开销的参数。单次调用等待 300 秒，文件指令可重试一次，任务回收阈值为 15 分钟。思考内容仅取服务商明文返回的 reasoning_content 或 thinking 块，独立存入个人结果，确认时保留，禁止拼入下游、报告或文件指令。上线前以模拟传输分别检查 7 家请求和思考隔离。
39. 节点和加号使用同级按钮。点左侧插入前置，汇总框左侧增加输入，拖左侧始终接入前置。其他方向拖出下游。修改已有结果前检查下游影响。共享路径按光标下全部命中线列出起止点，明确选择后再断开。验收含双浏览器、触屏、回路、汇总限制、撤销、重叠线和已完成结果保护。

## 3. 下载字节与离线验收

1. 构建空安装器快照供两 DLL 共同内嵌。`attach_installers` 仅写唯一 `installer-assets` JSON 区。`embedded_snapshot` 清空下载区后对照两 DLL 的网页内容。配置器单独预览时，仅使用成功交付回执中版本、大小和摘要匹配的包。
2. 按当前产品取 Base64，每 87380 字符解码为 Uint8Array，核配置摘要字段格式和实际解码字节数。创建 Blob 和临时 `a.download` 提交给浏览器。锁住重复请求，成功请求 60 秒后释放 ObjectURL，异常和 pagehide 立即释放。DLL 空数据页按百度、夸克顺序回退，均为空时显示提示。
3. `verify_installers` 在构建端核 SHA-256 并逐字节对照本轮 EXE。`download_probe.js` 对正式 HTML 的 Blob 做比对。现场以 `file://` 打开网页，各下载一包，用 `Get-FileHash -Algorithm SHA256` 对照独立包，记录浏览器版本、实际保存字节数、摘要和浏览器提示。
4. 用 try/catch 处理 localStorage。存储不可用时保留本次页面状态。剪贴板失败时提供可选文字。浏览器策略拒绝 file 访问时记录策略与实际入口。

5. 五项内置资源在 release_assets.py 中登记。release_attachments 按资源存放当前记录及 older 列表，旧单条可直接读取。编辑、删除和历史下载按记录标识核对，仍需资源可见与密码授权。上传和同步按数值比较三段版本号，先提交元数据，再复核同路径引用，清理被淘汰的文件。高于容量时拒绝排在前三名以后的新上传。超管索引仅将脱离登记的旧安装包标为“未上架旧包”。删除时按索引指纹复查路径，锁定版本注册表，排除当前、历史及回收中资源的引用，记录审计。回归见 xyserver/test_resource_index.py。

6. 文件附件由 xyserver/file_attachments.py 维护。按主资源标识或资料 UUID 批量取 fidx: 索引，文件以 UUID 存在运行目录 file-attachments。管理权按资源授权和原上传账号编号判断。下载与内联预览复核主文件可见范围和密码，预览按内容与后缀选取类型。主文件彻底清理后删除附件。资料库 ZIP 在权限检查后将同名目录和附件分别去重。只将单份上限写入投稿配置，旧配置快照没有该字段时保留当前值。回归见 xyserver/test_file_attachments.py 和 xyserver/test_config_backups.py。
7. site_shared.js 提供文件菜单、附件行及预览。生产短目录把 site_shared.js、site_session.js、site_learning.js、site_invoices.js 合并在 site_learning.js，发布时按此顺序核对。触屏检查窄表横向滚动后打开菜单、选项贴边、键盘和焦点。仅活动行支持改名时处理 F2 或 Shift+F2，没有活动行再检查唯一勾选行。扩展可能在页面收到按键前拦截 F2，验收时分开检查默认浏览器、Vimium C 默认映射和本站按键例外。双击文件夹行复用原有打开操作，跳过索引、勾选框、链接、操作按钮及编辑控件。站内资源索引仍在原位展开或收起。
8. 搜索框与文字共用伸缩时序，放大镜位置保持不动。用长账号名核对 1780 像素附近的导航间距，同时检查鼠标离开、键盘聚焦、Ctrl+K、窄屏与减少动态效果。

## 4. 声音参数与异步播放

1. 点击音效为 640 Hz 正弦、70 ms、默认增益 0.40、上限 1.0，可信按钮点击限频 100 ms。背景默认音量 0.20、上限 0.90。离线默认保留算法音景 `afternoon` 与现网首播曲目（`AB-Resource/D4-Music/背景音乐/Take me away in September.mp3`），音效和背景分别调节后通过总静音和压缩器。
2. 网站音乐盒的 5 首现役背景音乐同步归档于 `AB-Resource/D4-Music/背景音乐/`（旧 `tranquility.mp3` 已随线上删除移除）。普通构建读取 `BACKGROUND.scenes` 指定的项目内音频片段，Base64 转 ArrayBuffer 并经 `decodeAudioData` 解码，缓存后循环，暂停保留进度，换曲从头开始。线上后台增删曲目时须同步维护 `D4-Music/背景音乐/`。
3. `xy-home-audio` v2 对旧音量百分比除以 2，一次迁移后保存 v2 和原音效开关。以用户选择的静音、零音量和曲目为准，失效曲目回到默认。
4. 从收藏夹直达时，新文档可能没有用户激活。开启自动播放和首次交互补播后，音频上下文若稍后进入 running 则继续起播。仍受限时，鼠标主键按下、触控或笔抬起、有效按键和辅助点击可触发恢复。在同一可信事件内发出 resume() 与流式 play()，两者均就绪才显示播放。跳过 Esc、组合键、文本输入与合成事件，音乐盒按钮单独处理。策略拒绝和设备超时允许下次操作重试。暂停、静音、零音量、换曲和 pagehide 取消待恢复请求，解码失败不重复启动。
   验收使用 Edge 的 auto_bookmark 导航，先观察无交互状态，再覆盖首次点击主题、先按 Esc 后点击、设备无响应和允许直接起播。测试时用本地静音数据替代曲目，核对音乐进度、按钮音效在压缩器后的信号及同一时刻只有一个活动音源。
5. 音乐盒的时长可来自目录，不能据此判断解码完成。音频上下文恢复限时 3 秒，暂停重试应取消旧请求，超时释放失效上下文，下次播放重建。按钮音效仅保留最近一次且不超过 250 毫秒的点击。流式播放调用 play() 后继续追加数据，避免等待播放和等待缓冲互相阻塞。MSE 启动 5 秒未完成时回退原生播放，原生启动限时 10 秒。验收覆盖暂停期间切回前台、设备中断、迟到回调及连续重试。

## 5. 自动化发布规范

本节适用于 [AuditCabin](https://www.gyrsmsj.com/) 的两条 SSH 通道。上海实例已完成一次性接入。常规白名单更新用 `site-v2`，含数据库迁移的网站更新用独立账号 `cabinops` 和 `ops-v1`。复验按当前版本类型分流，开发下一版时再按实际变更范围选通道。AI 在当前 Windows 设备的项目工作区执行命令，用户用下面两句话分别启动两个任务。

| 用户在对话中输入 | AI 应完成的工作 | 完成标志 |
| --- | --- | --- |
| 请阅读 AGENTS.md 和项目开发文档，按照 B2 第四章第 5 节的自动化发布规范，为当前设备配置独立的网站发布权限并完成预检。 | 完成第 (1) 至 (3) 步。使用当前线上版本原包验证设备，不改动网站 | site-v2 返回 `PASS receipt check` 或 ops-v1 返回 `PASS receipt verify`，生产页摘要与服务进程号符合预期 |
| 请将本轮网站更新部署到腾讯云服务器 | 根据本轮需求和已冻结的源码完成第 (4) 至 (6) 步，已有合格新包可直接校验发布 | 对应通道的发布与独立复验回执、公网验收和 B1 交付记录齐全 |

用户提出功能需求时，AI 在修改前执行第 (4) 步的基线冻结。只有明确要求上线时才执行 `deploy` 或 `publish`。同一台已授权电脑切换 AI 可复用本机权限，日常发布全程使用命令行，无需 Computer Use、腾讯云网页登录、手工上传或让用户输入发布命令。

### (1). 核对生产基线和项目材料

[打开 B1 第四章](B1-Project-Files.md#四-xycabin-项目档案)，读取第 3 节的生产基线表和最近成功回执。以下三个值各有用途。

| 变量 | 取值及用途 |
| --- | --- |
| `$LiveVersion` | 当前已上线的完整版本名，用于取回对应归档 |
| `$LiveDigest` | 这份服务器增量包的 SHA-256，用于换机预检和复验 |
| `$ParentHtml` | 生产网页文件的 SHA-256，用于下一包的 `--parent-html`。由服务器回执提供，区别于本地离线网页、压缩包和公网登录页的摘要 |

换机时保留项目相对目录及原文件字节。AI 先用 `git status --short -uall` 核对工作区，连同未提交的发布工具和 Git 忽略的构建材料一起交接。

- **代码**包含 `AGENTS.md`、`C-04-Devlog`、`C-00-Shared/process_support.py` 和网站项目。核对 `AC-Original Code/src/tools` 中的 `lighthouse_ssh.py`、`lighthouse_release.py`、`site_release.py`、`online_assets.py` 及完整 `deploy/`。构建保留对应的配置器、素材、测试和两个加载项的已核准输入。
- **发布材料**位于网站 `AD-Temporary Space/build`。保留 `releases/<当前版本>/` 整个目录（含 manifest.json、原包、动作脚本、offline.snapshot.html、online 和 package）、`server-update/` 下的同版原包、.sha256、清单和回滚指令，以及 B1 关联的生产回执和隔离构建输入。换机预检使用这份原包。ops-v1 使用同名 JSON 和 .json.sha256，交接 releases 下的清单、原包、在线资源和独立页，以及 tools/ops_ssh.py、ops_enroll.py、catalog_release.py、deploy 目录和本轮隔离构建材料。r29b 的生产基线按实测短目录校准，相关材料在 build/catalog-29/normalized。交接范围不含私钥、生产数据库或凭据。
- **命令环境**为 Windows PowerShell、Python 3 和 Windows OpenSSH。完整构建还需要 Node.js、站点 Python 依赖、项目测试工具及演练使用的 sh。AI 在仓库根打开 PowerShell。优先用本机已验证的 Python，可在本次会话将其完整路径赋给 `$env:WPS_TASK_PYTHON`。以下代码块沿用同一工作目录与变量。

```powershell
$ErrorActionPreference = 'Stop'
$Repo = (Get-Location).Path
$Site = Join-Path $Repo 'C-03-Website·Xycabin'
$Src = Join-Path $Site 'AC-Original Code/src'
$Build = Join-Path $Site 'AD-Temporary Space/build'
$KeyDir = Join-Path $env:LOCALAPPDATA 'AuditCabin\Publish'
$env:PYTHONUTF8 = '1'
$Runtimes = @(
    $env:WPS_TASK_PYTHON
    (Join-Path $Repo '.venv\Scripts\python.exe')
    "$env:USERPROFILE\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
    "$env:USERPROFILE\.workbuddy\binaries\python\versions\3.13.12\python.exe"
    (Get-Command python.exe -CommandType Application -All -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source)
)
$Python = $Runtimes | Where-Object { $_ -and $_ -notlike '*\Microsoft\WindowsApps\*' -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1
if (-not $Python) { throw '请将本机 Python 3 的完整路径赋给 WPS_TASK_PYTHON' }
$B1 = Get-Content -LiteralPath (Join-Path $Repo 'C-04-Devlog/B1-Project-Files.md') -Raw -Encoding UTF8
function Get-CabinBaselineValue([string]$Label) {
    $Rows = [regex]::Matches($B1, '(?m)^\| ' + [regex]::Escape($Label) + ' \| ([a-z0-9-]+) \|\r?$')
    if ($Rows.Count -ne 1) { throw "请核对 B1 生产基线表中的 $Label" }
    $Rows[0].Groups[1].Value
}
$LiveVersion = Get-CabinBaselineValue '当前网站版本'
$LiveDigest = Get-CabinBaselineValue '线上原包 SHA-256'
$ParentHtml = Get-CabinBaselineValue '生产网页 SHA-256'
Set-Location -LiteralPath $Src
Get-Item -LiteralPath "$env:SystemRoot\System32\OpenSSH\ssh.exe"
$LiveOps = $LiveVersion -like '*-ops-*'
if ($LiveOps) {
    $LivePackage = Join-Path $Build "server-update/$LiveVersion.json"
    $Archive = Join-Path $Build "releases/$LiveVersion/$LiveVersion.json"
    foreach ($Artifact in @($LivePackage,$Archive)) {
        if ((Get-FileHash -LiteralPath $Artifact -Algorithm SHA256).Hash -ne $LiveDigest) { throw '原包摘要不匹配' }
    }
    if ((Get-Content -Raw -Encoding UTF8 -LiteralPath $LivePackage | ConvertFrom-Json).name -cne $LiveVersion) { throw '版本不匹配' }
} else {
    & $Python -B tools/lighthouse_release.py $LiveVersion $LiveDigest --action check | Select-String '^PASS local '
    if ($LASTEXITCODE -ne 0) { throw '请先核对当前版本与发布材料' }
}
```

### (2). 为当前电脑配置独立权限

**已配置的设备**核对 `$KeyDir` 中的 `website_ed25519`、`website_ed25519.pub`、`known_hosts` 及两端指纹，直接执行第 (3) 步。每台新设备使用独立密钥，原设备文件和服务器原有授权保持不变。

**新设备的 AI** 在用户明确提出配置本机发布权限后，先检查专用目录。仅在全新目录执行下面的命令。当前客户端使用 `BatchMode=yes`，单独指定密钥并关闭代理。主机连接超时 15 秒，`ConnectionAttempts=3` 仅用于建立 SSH 连接。命令已发送后若中断，先核对现场与回执。密钥文件仅保存在当前用户的本地受限目录，只有公钥和指纹用于管理员登记。

```powershell
if (Test-Path -LiteralPath $KeyDir) { throw '请先核对已有设备材料，保留原文件' }
New-Item -ItemType Directory -Path $KeyDir | Out-Null
$Sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
& icacls.exe $KeyDir /inheritance:r /grant:r ('*' + $Sid + ':(OI)(CI)F')
if ($LASTEXITCODE -ne 0) { throw '请核对专用目录权限' }
$Key = Join-Path $KeyDir 'website_ed25519'
$Keygen = "$env:SystemRoot\System32\OpenSSH\ssh-keygen.exe"
$Device = 'auditcabin-release-' + [guid]::NewGuid().ToString('N').Substring(0,12)
& $Python -B -c "import subprocess,sys; subprocess.run([sys.argv[1],'-t','ed25519','-N','','-C',sys.argv[2],'-f',sys.argv[3]],check=True)" $Keygen $Device $Key
if ($LASTEXITCODE -ne 0) { throw '请核对设备密钥生成结果' }
& $Keygen -E sha256 -lf "$Key.pub"
if ($LASTEXITCODE -ne 0) { throw '请核对设备公钥' }
Get-Content -LiteralPath "$Key.pub"
```

**服务器管理员仅需为每台新设备登记一次公钥。** AI 优先使用已有且获授权的管理通道。只有受限发布密钥时，AI 整理好该设备的公钥、指纹和受限授权行交给管理员完成登记。原发布密钥仅执行网站发布动作，不能授权另一台设备。无需在腾讯云实例页面额外绑定密钥。

1. 核对上海实例 `lhins-hkddpcz0`、`43.143.45.146`、SSH 账号 `ubuntu`、运行账号 `auditcabin` 与服务 `auditcabin.service`。确认接收程序 `/usr/local/sbin/auditcabin-release` 对应项目 `tools/deploy/ssh_receiver.py`。使用 `ssh-keygen -E sha256 -lf /etc/ssh/ssh_host_ed25519_key.pub` 核对主机指纹，与客户端 `HOST_FP` 相符。
2. 在 `/home/ubuntu/.ssh/authorized_keys` 核对已有受限发布行。逐字沿用下列限制前缀，将其后示意的公钥和注释整体替换为新设备 `.pub` 的完整单行内容。核准指纹、确认该公钥尚未登记后，仅追加这一行，保留原记录、属主与文件权限。发布入口只接受专用命令，不开放交互终端、SFTP 或转发。

```text
restrict,command="/usr/bin/sudo -n /usr/bin/python3 -I -B /usr/local/sbin/auditcabin-release \"$SSH_ORIGINAL_COMMAND\"" ssh-ed25519 <设备公钥正文> auditcabin-release-<设备代号>
```

3. 管理员回传已登记的设备公钥指纹和经核验的主机公钥。AI 在本机 `$KeyDir\known_hosts` 以 ASCII 写入一行 `43.143.45.146 ssh-ed25519 <主机公钥正文>`，仅三项。将管理员核准的设备指纹与本地 `.pub` 指纹比对。当前 `tools/lighthouse_ssh.py` 的 `CLIENT_FP` 是单设备常量。仅在新设备独立工作副本内将该值设为核准指纹去掉 `SHA256:` 前缀后的部分，保留 `HOST_FP` 与严格校验。单机指纹改动留在该设备，项目同步后复核。退役设备由管理员按对应公钥指纹单独撤销。

**独立运维账号**。本机另用 `%LOCALAPPDATA%\AuditCabin\Operations` 中的 `ops_ed25519`、`ops_ed25519.pub` 和 `device.fp`，沿用 Publish 中严格校验的 known_hosts。首次安装已完成。新设备确需运维权限时，参照上面的独立目录、ACL 和公钥生成步骤使用新的 Operations 目录及密钥名。经管理员确认后将核准的设备指纹去掉 `SHA256:` 前缀以 ASCII 存入 device.fp。管理员核对主机、控制器与公钥后，向 root 管理的 `/home/cabinops/.ssh/authorized_keys` 单独追加下列受限授权行，保留其他记录及文件权限。替换示意公钥和注释，退役时按公钥逐台撤销。已有账号严禁重复初始化或用 `install` 覆盖。

```text
restrict,command="/usr/bin/sudo -n /usr/bin/python3 -I -B /usr/local/sbin/auditcabin-ops" ssh-ed25519 <设备公钥正文> <设备标识>
```

运维通道只允许通过受控程序处理网站。可查询状态和网站日志、重启网站及执行受校验的备份与发布。应用代码、探针和迁移以 auditcabin 身份执行，拥有网站的真实数据读写权限。核对来源及探针源码后再使用原包，日志须脱敏。该权限不提供通用 root 命令、SSH 终端、转发、系统服务安装或云账号管理。`tools/ops_ssh.py status` 核对主机、设备和控制器，并返回当前页摘要供比对。当前控制器摘要为 `0603988ed2fda150b9d5a8066a84f74108de87620764c1ce691db8eafe6a9f0c`，site-v2 接收器允许支持 0026 的新版探针并保留旧兼容校验。控制器使用的源码和依赖须与服务器登记版本相符。

### (3). 完成只读预检，向用户报告结果

依次核对设备、服务、接收程序、归档和部署现场。AI 先运行 `ping` 与 `capabilities`，再通过 SSH 标准输入送入已核验的当前原包。site-v2 执行 `check`，ops-v1 对已上线版本执行 `verify`。最后重复 `ping` 核对进程号。

```powershell
& $Python -B -c "import sys; sys.path.insert(0,'tools'); import lighthouse_ssh as s; s.configure_background(True); s.invoke('ping'); s.invoke('capabilities')"
if ($LASTEXITCODE -ne 0) { throw '请核对设备与接收程序' }
if ($LiveOps) {
    & $Python -B tools/ops_ssh.py verify $LivePackage $LiveDigest
} else {
    & $Python -B tools/lighthouse_ssh.py $LiveVersion $LiveDigest --action check
}
if ($LASTEXITCODE -ne 0) { throw '设备预检未完成' }
& $Python -B -c "import sys; sys.path.insert(0,'tools'); import lighthouse_ssh as s; s.configure_background(True); s.invoke('ping')"
if ($LASTEXITCODE -ne 0) { throw '请复核网站服务' }
```

验收时须同时满足以下三项。

- `PASS ping auditcabin.service active` 前后进程号一致，`PASS capabilities site-v2` 携带的安装器摘要与 `SITE_TRUSTED['update.py']` 匹配。
- site-v2 核对 `PASS local`、`PASS package`、`PASS check`、`PASS receipt check`。ops-v1 核对 `PASS local`、`PASS ops-v1 active`、`PASS phase after`、`PASS verify`、`PASS receipt verify`。退出码须为 0。当前已安装的原包应为 `after`，生产网页摘要与 `$ParentHtml` 一致。
- 生产工作目录为 `/opt/auditcabin/repo/C-03-Website·Xycabin/src`，Django、数据库连接指纹、六份分包与 B1 回执一致。向用户报告设备标识、核对的版本、服务状态、预检结论及未写入生产的事实。**新设备接入任务到此结束。**

### (4). 接到更新需求，冻结基线并构建新包

1. **修改前**核对第 (3) 步结果与 B1，使用新的隔离目录。`$Baseline` 是本轮修改前的源码副本，保留 `src` 下相对路径。`$BasePage` 是与该源码配套的旧本地独立页，可取自 `releases/$LiveVersion/offline.snapshot.html`。`$ParentHtml` 取生产回执中的实际网页摘要。独立页留有两份安装包，线上网页保留自己的配置和安装包区，两种摘要分别使用。
2. **开发和验证**按本章前四节完成本轮修改与站点测试。`$SiteInput` 是隔离站点根目录，含配套配置、素材、更新后源码、工具及已核对的 `AA-Program/XyCabin.html`。依照同级项目结构准备共享依赖和开发文档。用 `site_core.build` 生成无安装包快照，用 `site_core.embedded_snapshot` 核对独立页正文，并保留原有 `site-data` 与 `installer-assets`。核对用户实际要求的页面、接口、权限、移动布局和内联兼容模式。
3. **选择更新范围**以 `tools/deploy/site_update.py` 的 `ALLOWED` 为准。`$Files` 是实际变更的已存在文件相对路径数组，路径使用正斜线。日常发布只修改白名单网站源码和网页相应片段。有迁移时按下文 ops-v1 路径独立打包。新增系统服务、变更受保护数据或扩展接收权限须另行安排。`$Version` 使用新名称 `YYYYMMDD-site-修订号`，修订号由 1 至 42 个小写字母、数字或连字符组成。
4. **构建一次**。AI 按本轮实际路径和变化为上述变量赋值，使用下方命令。已有经核验的同一轮发布包时复用原包。外层归档和解压后的 tar 各限 8 MiB。

```powershell
& $Python -B tools/site_release.py $Version --site $SiteInput --baseline $Baseline --base-page $BasePage --parent-html $ParentHtml --files $Files
if ($LASTEXITCODE -ne 0) { throw '请核对本轮构建结果' }
```

核对 `PASS release`、测试报告、离线网页、六份在线资源、`release.json` 中的生产父页摘要以及补丁清单。确认 `releases/$Version/` 和 `server-update/` 两处同名归档字节一致，实际 SHA-256 与本轮构建回执、清单、.sha256 一致。`$Digest` 取自本轮已核准的新包回执。记录版本、字节数、摘要和适用基线。用隔离环境验证两种目录、完整与精简网页、重复应用、备份恢复、保留后续业务数据。受限发布工具与网站补丁分开维护。

**含迁移的独立构建**。使用新名称 `YYYYMMDD-ops-修订号`，单包上限 8 MiB。以 r29b 的 `tools/catalog_release.py` 为实例，用实际基线和本轮探针校验允许修改的文件、增量补丁、受保护区以及唯一预期的迁移计划。先生成候选包并做只读预检，在隔离数据库演练成功、迁移中断恢复、重复发布和后续写入保护，再用 `--release` 固化候选包。核对两处原包、摘要、独立页与在线资源。`deploy/catalog_0026.py` 只适用于 0025 升至 0026 及复验 0026，新迁移需匹配自己的起止版本。

**0028 历史基线**。r41 从 0027_project_map 升至 0028_project_files_and_order。为导图新增 position，按账号以更新时间倒序和主键回填，并新增 ProjectFile。对应[迁移探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-41/probe.py>)仅用于此次迁移和已安装版本复验。发布前应确认无运行中的导图，核对原有账号、站点设置、资源与导图内容，验证文档处理进程可用。现有 tools/deploy/probe.py 的 site-v2 迁移检查仅覆盖至 0026。使用经授权的 ops-v1 和当前版本原包复验。无迁移更新须按 0028 的表、字段、索引检查各阶段，停服后确认没有待执行的迁移。保留只读预检、隔离恢复演练、生产归档核对及上线后独立复验。

**0029 历史基线**。r44 从 0028_project_files_and_order 升至 0029_project_model_presets。仅替换已保存的 project_models，未自定义的站点继续读取内置值。发布前备份文件和 SQLite，核对项目未运行，并按[本轮探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-44/probe.py>)比较迁移前后的账号、邮件、其他设置、资源、导图与文件记录。仅在迁移时核对预设与内置清单相等，后续复验允许超管再次修改。恢复旧清单需从备份取回，禁止在已开放写入后直接覆盖数据库。r45 沿用 0029。

**0030 历史基线**。r46 增加 0030_user_project_access。停服前确认没有运行中的导图，参考[迁移探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/projects-46/probe.py>)核对未改动的数据。仅首次迁移确认所有账号的 project_access 均为假，后续复验允许超管按人授权。

**0031 现场基线**。r49 增加 0031_addin_devices。r50 用原包和 ops-v1 做 verify，核对设备、别名、访问、用户授权与导图索引，迁移计划为空。执行前确保没有正在运行的导图。main 已包含 r48 至 r50 的完整网站源码。后续发布时先验证 B1 所列原包，再对照[本轮发布源码清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/scope.json>)、[前序完整清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/baseline-sha.json>)和[三次发布的增量清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/main-integrate-50/source-manifest.json>)。核对 site_learning.js 时需同时保留 r48 发票操作与 r50 项目资源大小和时间。切勿从旧分支整站重建覆盖现网。

**0032 现场基线**。r51b 从 0031_addin_devices 升至 0032_project_templates，新增导图模板三模式、模板参考附件独立包、内置 4 预设播种及发票附件双向合并与 PDF 合并下载。后续发布先用 B1 当前原包做 ops-v1 verify，再对照[本轮发布源码与目标摘要清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/scope.json>)、[修改前基线哈希清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/baseline-sha.json>)、[本轮构建脚本](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/release.py>)和[0032 起止迁移探针](<../C-03-Website·Xycabin/AD-Temporary Space/build/templates-invoices-51/probe.py>)。site_learning.js 仍按五个源文件 LF 拼接、site_style.css 按两个样式文件拼接后打补丁，切勿只替换单个源文件导致服务器拼接串失配。执行发布前探针确认无 run 非空的导图；r51 首次尝试因探针直接 import pypdfium2 失败触发控制器在恢复流量前自动还原文件与数据库，未复用已占用版本名而改用 r51b 一次通过，回滚完整性由复验回执证实。 后续同终点无迁移轮次 `20270102-ops-invoice-ocr-r54` 在 r53b 生产页（父页 `8113441df4ae...`）上经 ops-v1 一次发布成功；原包 SHA-256 为 `4f5c0b015fff8079a2164b131c961ff799f55a2e16465d73d97ac2c3ef073d70`（12,912 字节），新生产页 SHA-256 为 `f146c6eb1f1a81b2720ac42958990310400bf7f5f9587c30ad099d9d8e1f8c47`，备份目录 `/var/backups/auditcabin-20270102-ops-invoice-ocr-r54`（数据库备份 2,502,656 字节，SHA-256 `52d3f19f670f98f1348c7c0609d1ad3f6e423653cf819f40cf7094ce6294e2d5`）。本轮仅将 `site_invoices.js` 一行提示改动随 `site_learning.js` 分包换入，并替换 `xyserver/invoice_ocr.py`（多 PSM 补扫与缺失金额提示），探针核对 0032 迁移计划为空、Tesseract psm 11 合并字段与告警文案；范围清单与脚本见 [r54 范围清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/ocr-attachment-53/scope.json>) 与 [r54 构建脚本](<../C-03-Website·Xycabin/AD-Temporary Space/build/ocr-attachment-53/release.py>)。 后续同终点无迁移轮次 `20270102-ops-liquidglass-ux-r55` 在 r54 生产页（父页 `f146c6eb1f1a...`）上经 ops-v1 一次发布成功，沿用 `0032_project_templates` 终点且迁移计划为空；原包共 192,362 字节，SHA-256 为 `58996c31e4f4b55bc32d3ad00425f36d9cc6aa9eef87b42e98e4610a53d12fbc`，新生产页 SHA-256 为 `9033f751ec400d9b69fa1b9442a9afd40dbd512da982edc5dd70349c89cff3b6`，备份目录 `/var/backups/auditcabin-20270102-ops-liquidglass-ux-r55`（数据库备份 2,531,328 字节，SHA-256 `35a62d716e5c7dab9bb8c2bb35fe0afc2340a5b12891b5c640a4f87cd5295caa`）。本轮更新 8 个前端源码文件及 `xyserver/site_gate.py`、`xyserver/views.py`，实现登录门禁原地玻璃滑块与跨文档波纹转场、主题/8 配色动态 WebGL2 波纹扩散、删除注册生日提示与五列 3D 公历生日滚轮；经验要点：`site_motion.js` 用 `// gate:member-start` 至 `// gate:member-end` 在构建登录门禁页时剥离仅登录态使用的 `createCabinGlassSweep`，避免门禁页超预算；为 `xyserver/site_gate.py` 生成增量补丁时须避开本地 `AC-Original Code/src` 与生产短目录 `src` 差异行作上下文锚点；WebGL2 扩散波纹画布须在 `document.startViewTransition` 之前挂载并以独立 `view-transition-name` 叠放于根过渡快照之上。脚本、探针与基线清单见 `build/liquidglass-ux-55/release.py`（旧机发布目录，未入 Git）、`build/liquidglass-ux-55/probe.py` 与 `build/liquidglass-ux-55/baseline-sha.json`。 后续无迁移轮次 `20270101-ops-download-cleanup-r53b` 在 `20270101-ops-publish-key-52`（父页 `19950601b32e...`）上经 ops-v1 一次发布成功，沿用 `0032_project_templates` 终点并在探针 `migrate` 阶段断言迁移计划为空；原包 SHA-256 为 `e8b8f43737a355693e6dac2406effed27240cb373f850cad87e3aa30e2a6819d`，新生产页 SHA-256 为 `8113441df4ae2c2e9558ac442de56aab31fc2b49b6732d7a19af3a57210dc718`，现场脚本与回执清单见 [r53b 范围清单](<../C-03-Website·Xycabin/AD-Temporary Space/build/download-cleanup-53/scope.json>) 与 [r53b 构建脚本](<../C-03-Website·Xycabin/AD-Temporary Space/build/download-cleanup-53/release.py>)。公网分包验收须注意：`/media/site-code/` 分包接口仅对已建立会话开放且 `admin` 分包仅向 `is_staff` 返回 200（访客一律 404，应用内联页 admin 包装段摘要核对）；`core` 内嵌生产 `site-data` 文案、`style` 取生产 `<style>`，故公网有效分包 URL 应以服务器当前页编译结果为准，不要拿本地离线快照 `manifest.json` 的 `core`/`style` URL 直接比对。

### (5). 用户明确要求上线，由 AI 通过 SSH 发布

确认本轮版本、摘要和变更范围，告知网站服务会短暂重启。同一时刻由一台设备发布。先验证新包，核对服务、数据库、受保护数据和生产父页摘要。新包首次发布的预检应显示 `before` 和预期 `target`。已显示 `after` 的版本只需复验。AI 读取并核对预检结果后，再执行发布命令。以下两段命令仅用于 site-v2 包。

```powershell
& $Python -B tools/lighthouse_release.py $Version $Digest --action check | Select-String '^PASS local '
if ($LASTEXITCODE -ne 0) { throw '本地校验未完成' }
& $Python -B tools/lighthouse_ssh.py $Version $Digest --action check
if ($LASTEXITCODE -ne 0) { throw '远端预检未完成' }
```

```powershell
& $Python -B tools/lighthouse_ssh.py $Version $Digest --action deploy
if ($LASTEXITCODE -ne 0) { throw '请先复核生产回执与当前状态' }
```

`deploy` 使用同一版本与摘要，依次完成预检、传包、校验、加锁、备份、应用、服务启动、健康检查、独立 SSH 复验和公网检查。服务器备份保存在 `/var/backups/auditcabin-<版本名>/`，包含更新前文件、清单和 `receipt.json`。记录实际备份目录，按回执判断完成状态。

**ops-v1 包**。`$Version`、`$Digest` 必须来自本轮发布回执或构建回执。先单独运行预检，核对 `PASS phase before`、`PASS plan` 的生产父页和预期目标页、受保护数据及 `PASS receipt check`。

```powershell
$Package = Join-Path $Build "server-update/$Version.json"
& $Python -B tools/ops_ssh.py check $Package $Digest
if ($LASTEXITCODE -ne 0) { throw '请复核预检结果和线上基线' }
```

确认后执行一次发布和独立复验。

```powershell
& $Python -B tools/ops_ssh.py publish $Package $Digest
if ($LASTEXITCODE -ne 0) { throw '请先查验服务状态与备份回执' }
& $Python -B tools/ops_ssh.py verify $Package $Digest
if ($LASTEXITCODE -ne 0) { throw '请复核已部署的文件和服务状态' }
```

发布和 site-v2 共用互斥锁。控制器核对文件并备份，停服后检查 SQLite 完整性、复制数据库并校验摘要，在 `/var/backups/auditcabin-<版本名>/` 保存原文件、数据库及 receipt.json。`publish` 已内置备份。单独的 `backup` 也会停服并占用版本名。迁移或启动前检查失败时，只有在服务仍停止且文件校验通过时自动恢复该次变更。重启后保留新增写入。如连接中断，先查 `status` 和回执，按目标页结果选择 `verify`，避免重复发布。ops-v1 复验后另做公网验收。

### (6). 验收上线并交接下一轮

1. **发布回执**须有退出码 0。ops-v1 核对 `PASS backup`、`PASS phase migrate`、`PASS phase after`、`PASS publish`、`PASS receipt publish` 和独立的 `PASS receipt verify`。site-v2 核对`PASS check`、`PASS apply`、`PASS verify`、`PASS receipt publish`、独立的 `PASS receipt verify` 和 `PASS deployment`。核对服务 `active`、实际网页摘要等于预检目标值、数据库连接指纹及受保护数据符合预期。
2. **公网验收**使用无缓存 HTTPS GET 检查 [正式入口](https://www.gyrsmsj.com/) 与 [兼容入口](https://www.gyrsmsj.com/?cabin_inline=1)。确认 HTTP 200、登录页及本轮可观测功能标记，按实际变更核对服务器回执中六份分包的内容摘要。架构响应头沿用 `r25`，具体网站版本以回执和网页内容为准。登录后页面只在已有授权会话中验收，单列本地测试、生产实测和未验范围。用户打开网站或刷新已有页面，按原权限登录后即可使用新版。
3. **交付记录**将脱敏日志和生产回执保存在本轮 `build` 目录。按 B1 第四章的格式更新现场基线表和最近十轮交付证据，记录时间、包名、字节、归档摘要、生产网页摘要、备份位置、检查结果和链接。告知用户已上线的功能和网址。下次换机按第 (1) 步交接本次原包与材料。
4. **独立复验与恢复**。ops-v1 按第 (5) 步用同版原包执行 `verify`。已恢复流量后的数据库恢复需要独立授权、保全后续写入并核实恢复范围。以下命令仅适用于 site-v2，可用同版原包运行 `tools/lighthouse_ssh.py $Version $Digest --action verify`。仅在另获恢复授权时按版本逆序使用 `--action rollback`，核对备份回执、后续写入和 `PASS receipt rollback`，复验恢复后网站。恢复限于该版代码，保留业务数据库。

### (7). 加载项网站附件发布

使用独立命令发布已验收的 WordUpdater、Excel-Iterate。打包批处理、离线网页与网站代码发布互相独立。发布前在 C1 或 C2 中确认 INSTALLER_VERSION，在 C3 的 PRODUCTS 最新一项和 B1 对应产品版本表填写相同的编号摘要。在 B1 对应产品最近一轮交付证据标题中写明三段版本号，正文保留“退出码 0”和“安装包文件名 为 N 字节，SHA-256 为 64 位摘要”的记录。每款安装包均通过版本、摘要和实际字节校验后才发送。

从仓库根目录用已安装 requirements-server.txt 依赖的 Python 运行。下例为当前设备的预检与双发命令。发布一款时只在脚本路径后追加 `word` 或 `excel`。

```powershell
$Python = Join-Path $env:LOCALAPPDATA 'AuditCabin/tests-r33/Scripts/python.exe'
$Publisher = 'C-03-Website·Xycabin/AC-Original Code/src/tools/publish_addins.py'
& $Python -B $Publisher --dry-run
if ($LASTEXITCODE -ne 0) { throw '请核对本地交付记录与线上附件' }
& $Python -B $Publisher
```

同版本默认跳过。确认需覆盖同版时，选择 `--replace` 替换文件和说明，或用 `--notes-only` 只改说明。两者互斥且均要求该版本在架。双发逐款提交，连接中断或部分成功时先运行 `--dry-run` 核对，再用默认模式补发。查询会登记一次性请求编号。复验 /update/manifest.json、/updates/word.json、/updates/excel.json 以及后台附件版本、时间、说明和上传人。总清单为旧版客户端追加末段 0。

HTTPS 仅访问 www.gyrsmsj.com，使用本机 Publish 目录中的 website_ed25519 签名。服务器在 xyserver/addin_publish.py 的 DEVICES 中按设备登记 SSH 公钥。换机或撤销设备时，SSH 授权与这里的公钥清单都要分别更新，私钥留在原设备。服务端验证签名与 300 秒时间窗口，通过 Throttle 唯一键防重放，限制连续鉴权失败。登记到唯一在用且审核通过的超级管理员，无法唯一确定时停止写入。自动审计记录操作、资源、版本和公钥指纹。上传前先核对附件下载策略，和后台上传一样，附件取代原直链并保留最高三版。

r45 沿用 0029 和 ops-v1 原包复验。访问明细基集由 xyserver/visits.py 的 visible_entries 生成，普通管理员的查询、分页和活跃度必须使用同一范围。站点顶栏与页脚仅在允许动画时持续运行 fx-pass。通过 updatePlaybackRate 调整流光速度，预览按钮只在悬停或键盘聚焦时播放。

**项目集成管理（内测中）**。由 User.can_use_projects 汇总账号状态、管理员身份与普通用户的独立授权。该授权不进入管理员权限模板。账号状态正常且通过审核的管理员默认可以使用，只有超管能单独授权普通用户。前端侧栏、资源入口、搜索、直达路由与会话刷新共用提示，后端每个导图与文件接口均检查访问资格。撤权时中断任务，保留个人导图和文件。回归同时测试访客、普通用户、管理员和超管，覆盖授权、撤销及正在运行的任务。

**统一任务节点与多公司管理费用。** r50 中普通 AI 节点和“审计工作流”快捷创建的节点共用附件、任务要求、服务商、模型 ID 和 API Key 输入，输出交付、思考强度和上限收在“更多设置”。旧 expense 和 notes_word 导图保留原处理方式，明确确认转换后才重置关联结果。新节点不要求上传主体与分类规则。汇总框仍只传递前置结果。

1. project_graph 与 project_api 对批量附件校验所有者、修订号、格式、配额和输入变更。角色以服务端识别为准。expense_profiles 识别工作簿中的可见表、底稿、序时账和公司过程表。普通大表由 project_tables 和 project_table_read 按限定的工作表、列和范围读取或汇总，无法完整回答时提示缩小范围。
2. project_workflows 和 project_planner 按节点的模型设置解析任务，校验期间、动作、分类、候选区域编号和摘要例外。模型只能从候选项中选择，文件路径、金额计算、公式及单元格写入由程序控制。模型请求可能包含公司、账户、摘要和金额。按账户归类是默认方式，用户明确要求按摘要拆分时才使用更细粒度。按批处理，超出容量时提示拆分，禁止跳过后续科目。金额对平不等于分类正确。未知企业口径要保留草稿、依据和重点复核项，不能代签结论。
3. 单节点可生成底稿、Notes 与链接 Word，也可分步执行。分步时第一节点接收序时账与底稿，第二节点接收过程表并读取已确认的前置底稿，第三节点引用前置过程表。通过汇总框解析已完成任务的引用，按账号、导图和节点校验文件，不能隐式导入无关附件。若 Word 阶段单独失败，保留已产出的工作簿并标记未完成。
4. project_expenses 在私有临时目录执行 expense_worker。生产环境的 openpyxl、et_xmlfile 和 defusedxml 由 expense_spec.office_runtime 加载现有 wheel。工作进程不接收 API 密钥。管理费用支持与样本结构兼容的底稿和每节点最多 32 家公司的过程表。expense_ledger 解析主体、期间和发生方向，expense_notes 根据文件名、别名、Lead、PL、年度列及公式定位 Notes，保留模板原有链接。每个主体每年独立核对明细与汇总。不跨主体抵销差异，缺少比较期时保留可用结果并提示补充。
5. expense_word 根据 Notes 表头、相邻两年、披露项目与合计生成 Excel.Sheet.12 原生链接域和显示值。默认相对路径，project_store.archive 将报告和对应过程表放在同一目录。应完整解压，保留源文件名。XML 校验、缓存核对和桌面端真实刷新分别记录，测试刷新只使用临时副本。
6. [工作流回归](<../C-03-Website·Xycabin/AC-Original Code/src/xyserver/test_project_workflows.py>)覆盖普通任务、私有密钥、整套交付、确认后分步执行和异常保护。[正式包构建脚本](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/release.py>)从验证过的现场基线生成增量包，保护站点与安装包数据。[部署验证脚本](<../C-03-Website·Xycabin/AD-Temporary Space/build/unified-50/probe.py>)检查无迁移计划，用临时合成文件实跑两家公司，不调用模型，不创建业务记录。下一轮以 B1 的生产网页摘要和原包为准。

## 6. 发票总览表头筛选与导出

批量导出由 site_invoices.js 和 xyserver/folder_export.py 共同默认选择标准明细式。A 至 U 为固定业务列，目录和额外字段追加在右侧。首行 G、H 使用 SUBTOTAL，第二行筛选，冻结至 B3。按同目录内可见的匹配记录标识关联主票和附件，保留附件票面金额，附件及已关联行的价税合计和不含税金额留空。核对时应包含票号前导零、同额多票、无可见主票、空目录、附加字段、撤权和层级分组式回归。

发票管理按账号授予的 invoice_* 权限显示标签，即使没有目录也保留已授权入口。服务端先按 permitted_learning 和会话下载密码限制可访问目录，再按功能授权。invoice_review、invoice_stats、invoice_original 控制两个列表页，待投稿审批还需 review。invoice_ocr、invoice_verify、invoice_cost 或 rules 与 review 的组合可见文件夹规则，只有前两项中的任一项可恢复继承。invoice_cost 开放百度凭证、连通性、费用及未验真补验。补验计数、清单和执行共用目录边界，单次最多列出 500 项。原件下载仍检查关联资源与目录。历史 grants 中的 publication 以及 folder_export 的单目录授权继续生效。

筛选、条件计数和工作簿从 invoice_api.report 的目录授权范围出发，先应用原查询并合并附件，再按 invoice_columns.COLUMNS 的白名单处理列条件。读取候选值时排除当前字段的旧条件，其余条件继续生效。导出按全部匹配的顶层记录取数，按目录复查 invoice_stats 或 invoice_review，保留票号和文件名的文本类型。用 test_invoice_columns 覆盖多页、空白、组合筛选、权限撤销和公式样式文件名。交付时同步核对 site_api.js、site_learning.js、site_invoices.js、site_admin.css 与页面内联片段。r22d 兼容路径与 r23 分包路径分别验证，按相反安装顺序回滚。

搜索前的所选值按字段保存。勾选追加后，变更搜索词时合并为下一次的初始选项。计数、确认和两项导出共用去重结果。“仅筛选此项”只更新当前字段，保留其他条件。桌面和触屏都应核对选择数、记录数与导出行数。

## 7. 电子发票 PDF 缺字排查

当预览只有红色底版、二维码和税号时，先检查 PDF 文字层和实际渲染结果。未嵌入的 STSong-Light 可能使用 UniGB-UCS2-H。Ubuntu 需安装 fonts-noto-cjk、fontconfig、poppler-data 和 poppler-utils。核对 fc-list 中文字体、Adobe-GB1 的 CMap 和 cidToUnicode 文件。新环境按 requirements-server.txt 安装 pypdfium2。r20 增量安装将对应架构的库解压到 xyserver/_pdfium20，回滚保留系统包。

invoice_pdf.py 由独立子进程读取字符坐标并重建行。invoice_ocr.py 先读原生文字，用 PDFium 补充字段，按字符区域查验 Poppler 的实际输出，缺字时换 PDFium 重绘。两次均失败时阻止残图进入 OCR。没有文字位置的扫描件只检查基本图像有效性。启用核验时保留独立的图像识别比对。测试覆盖两种渲染器都丢字、同页多票、分页缓存与核验冲突。真实票据只在本机回归，发布时用合成的非嵌入中文字体 PDF 验证服务环境。

合并下载同样遵守「PDFium 不进入 Django Web 线程」原则：invoice_pdf.py 新增 merge 子命令，由 invoice_bridge.py 以 `python -I -B xyserver/invoice_pdf.py merge` 独立子进程执行，设置 RLIMIT_AS/RLIMIT_CPU/RLIMIT_CORE 并限制并发槽位与超时；按调用方传入的逻辑文件名扩展名识别 PDF/图片（补充附件磁盘实体是 .blob 后缀，不能按磁盘路径后缀判断格式）。服务器探针验证 pypdfium2 可用性时也必须用 `-I` 子进程并显式加入 xyserver/_pdfium20，不能在探针进程内直接 import。

## 8. r25 分包、任务与版本化构建

1. 开发端将资料库与发票分别维护在 site_learning.js、site_invoices.js。site_core.py 的离线入口先后拼接共享、会话、资料库、发票。线上旧定制渲染器保留已有合并入口。site_bundles.py 只提取已识别边界，静态文案和图标放入带摘要的主脚本，用户与授权目录仍按请求返回。library 首次打开资料库或后台发票时按需载入。管理页先构建分离的容器，不能用 isConnected 判断切页。验证失败重试、加载时切走、直达和内联回退。
2. site_delivery.py 只对可按字节定位的长安装包字段缓存偏移、长度和摘要，下载时复核原段及安装包。部署环境没有内嵌安装包时不计算相应收益。file_offload.py 只将获授权的完整文件交给已配对代理。范围响应、音频偏移、内存与动态 ZIP 继续走 Django。只允许五类内部分发路径，绝不能对外暴露运行目录。生产配置样例保存在备份的 nginx 子目录，按发布指令逐步联调。
3. run_server.py serve 在 Linux 生产 PostgreSQL 模式默认六个线程，分别托管发票与清理子进程。服务中断后子进程收到管道结束信号，Linux 文件锁约束同一运行目录的重复执行。仅进程模式抑制 Web 内的发票线程。切勿与独立的定时 invoice_worker 重复调度。核对系统进程、任务队列延迟、数据库连接和服务内存后再调整 XYCABIN_WEB_THREADS。旧模式为 XYCABIN_JOB_MODE=thread。其他 WSGI 入口需单独核对。
4. 仅复现历史架构版本 r25a 时，从网站源码目录使用装有服务依赖的 Python 运行 `python -B tools/site_release.py 20261226-arch-r25a --site "../../AD-Temporary Space/build/arch-r25-release/inputs/w" --baseline "../../AD-Temporary Space/build/arch-r25-release/before"`。本轮以已批准的两安装包和隔离配置为准，脚本会先确认新源码渲染与去掉安装包的预览一致。r23、r24 的实际归档作为已锁定的兼容输入。新版本按[第 5 节自动化发布规范](#5-自动化发布规范)构建。
5. build/releases/版本名 下保存单文件、六份在线资源、清单、补丁、临时安装脚本和终端指令。目录内容不同则拒绝同名重建。线上继续在原目录按已知片段写入，部署锁内按版本保存变更前文件、清单和数据库指纹。回滚核对文件并保留后续业务数据。当前没有改动生产软链接或服务目录。

## 9. 网站配置备份与恢复

1. r29b 起，分类配置包含 show_in_nav。旧备份先验签，再忽略 resource_groups 和 group_id，缺少的 show_in_nav 默认为关闭。发布时的数据库备份与每日配置快照用途不同。生产服务器的定时任务与目录单独初始化。备份只含 13 个配置模块，账号密码、个人资料、用户权限、发票记录、上传内容、插件发布指针与二进制文件不在范围内。文件夹的策略和管理员权限模板属于配置。按现有常量读取 resource_recycle 和 invoice_baidu。自动、手动与应急快照由同一文件锁串行处理。数据库恢复使用事务，SQLite 写入前先取写锁。回归入口为 xyserver/test_config_backups.py。
2. Ubuntu 初始化材料（`build/config-28/ubuntu/`）按 r27a 回执中的短目录、解释器与服务用户准备。网站补丁上线后，由有权限的服务器管理员从可信副本执行下方命令。也可在已核准的上海实例管理员控制台一次执行完整初始化命令（`build/catalog-29/enable-config-backup.txt`），脚本核对主机指纹、原材料摘要、定时器与同日幂等性。两种方式任选其一。安装脚本核对服务及已有同名文件，在 /var/backups/auditcabin-config 建立 0700 目录，写入服务 drop-in，先手动生成首份快照，再启用北京时间 00:05 的持久定时器。脚本不重启网站，默认目录立即适用，drop-in 在服务下次启动时生效。若服务另有写入限制，检查 ReadWritePaths 并在维护窗口重启后复核。任务需要运行中的 auditcabin.service，按同一用户从 /proc 读取其 XYCABIN_ 环境，密钥不写入单元文件。若出现权限、路径、数据库或密钥不匹配，先核对现场环境，禁止回落到测试库。

```sh
sha256sum -c SHA256SUMS
sudo sh install.sh
sudo systemctl start auditcabin-config-backup.service
sudo systemctl list-timers --all auditcabin-config-backup.timer
sudo journalctl -u auditcabin-config-backup.service -n 10 --no-pager
sudo sh -c 'stat -c "%U:%G %a %n" /var/backups/auditcabin-config/auto/*.json'
```

3. 核对 PASS daily backup、属主 auditcabin、权限 0600、同日重跑文件名不变，及“系统设置 → 配置备份”中最近时间。只有手动备份可删。留存日为北京时间今天至前 6 日及更早的 1 日、15 日中最近两次，历史不足不补造。若回滚到无此能力的网站版本，先执行 `sudo systemctl disable --now auditcabin-config-backup.timer` 并确认一次性任务结束，保留目录及密钥。完整、脱敏 JSON 均用站点密钥签名，轮换密钥前先安排迁移。凭据保留规则见使用说明。该目录与网站部署回滚目录、历史整站备份分开管理。

## 10. 服务器文件盘点和专用整理区

本节仅适用于 cabinfiles 强制命令。网站文件服务、控制台初始化和归档计划见[第 11 节](#11-上海实例服务器文件整理方案与目录规范)。

1. **范围**。上海实例的网站发布仍使用 site-v2 与 ops-v1。独立入口 `cabinfiles` 复用本机已登记的运维公钥，单独使用 SSH 强制命令。`tools/files_ssh.py` 是本机客户端，服务端代码和一次性安装模板位于 `tools/deploy/files_controller.py` 与 `tools/deploy/files_setup.sh.in`。服务端仅允许固定操作，禁止通用终端或任意文件下载。盘点读取本地磁盘目录元数据，跳过受保护的凭据目录和虚拟文件系统。跨挂载点需按卷分别核对，硬链接可能重复计入空间估算。`usage` 最多处理 30 万项或 35 秒，核对 partial 与 skipped。结果及日志含文件名，限本机保管。
2. **安装状态**。2026 年 12 月 27 日上海实例已完成安装，复验通过。控制器摘要为 `3809054cee4c7b14a71398f8a0f9dcab73a2c6a0be286d68758a01f32b154e65`。日常操作从第 3 步开始，无需再次授权。保留上海实例的一次性命令（修订版）（`build/files-30/enable-cabinfiles-v2.txt`）。旧版遇到 `Check /var/log` 时在创建账号前即停止，改用修订版即可。保留系统日志目录原权限，审计目录使用独立的 `/var/lib/auditcabin-files`（root 所有，0700），文件权限为 0600。仅由现有服务器管理员在目标主机控制台执行，核对主机指纹、已登记运维公钥和控制器摘要。首次安装只在全新整理区测试样本文件的隔离、恢复和永久清除。看到 `PASS cabinfiles enrolled` 后再通过 SSH 核对，重复执行相同版本只复验。遇到冲突保留原路径、用户及授权。安装完成的依据为服务器回执和独立只读复验。
3. **只读复验**。沿用本章第 5 节的 `$Python` 与 `$Src`。从 src 运行下列命令。`list` 单页至多 500 项，传 `--offset` 接续 next。`services` 和 `packages` 分别提供服务状态和软件包版本。核对原网站运维通道状态，避免输出凭据、密钥和个人资料。

```powershell
& $Python -B tools/files_ssh.py status
& $Python -B tools/files_ssh.py list /
& $Python -B tools/files_ssh.py list /data/auditcabin-files
& $Python -B tools/files_ssh.py held
& $Python -B tools/ops_ssh.py status
```

4. **变更范围**。只在 `/data/auditcabin-files` 内以普通用户执行整理。已有业务目录等盘点后单独指定，未授权移动或删除其中的文件。`mkdir`、`move`、`trash` 参数为整理区内的相对路径。每次先预览，再以该次预览的摘要传 `--confirm` 执行单项操作。仅允许普通单链接文件，不覆盖目标。禁止递归删除、通配和目录越界。`digest` 只对整理区内可读且不超过 1 GiB 的普通文件计算摘要。删除权限仅用于已确定无用并获准清理的文件。`trash` 返回隔离编号，`held` 列出隔离项目，`restore` 与 `purge` 分别按该编号预览恢复和永久清除。隔离区不按时间自动清空。执行不可恢复的清除前向用户核对确切清单。中断时先核对原位置、隔离记录及 `/var/lib/auditcabin-files/operations.log`，避免重复操作。
5. **停用**。管理员可在 `/home/cabinfiles/.ssh/authorized_keys` 单独撤销文件入口对应的授权行，核实已有会话结束后再处理专属 sudoers 规则。保留审计记录及隔离项目。勿删除或更改 cabinops 的密钥和网站受限发布配置。

## 11. 上海实例服务器文件整理方案与目录规范

网站端的“站内资源索引”由 server_files.desk 校验超管和会话后调用 resource_index.py。查询仅使用业务目录和登记文件，按服务器端索引与文件状态复查选择。索引不依赖独立文件服务。发票原件、回收站与其他运行目录不在索引内。“专用整理区”和“高级运维视图”继续通过独立文件服务处理。切回简洁视图时收回临时写入授权。

适用范围为上海轻量云实例。依据 12 月 27 日 13:53 至 14:27 的网站目录盘点（`build/files-30/inventory-20261227/网站目录摘要.md`）、本机 inventory.sqlite3 及当日 16 时的安装包只读复核（`build/server-31/installer-check.log`）。目录占用按普通文件分配块计算，父目录已包含子目录。安装包表列逻辑字节。下列留存周期为拟执行标准。此次只核查、发布网站和准备文件服务，未移动历史文件、修改系统留存策略或清除备份。

### (1). 规范生产目录和历史资料

| 位置 | 现场分布 | 处理原则 |
| --- | --- | --- |
| /opt/auditcabin/repo | 1,000 个文件，133.33 MiB | 保留原路径、仓库信息、工作树和发布基线，先标明用途 |
| /opt/auditcabin/repo/C-03-Website·Xycabin | 网站根目录 | 生产 src、AA-Program/XyCabin.html、既有 AB-Graphic/*.zip（服务端已兼容优先读取 AB-Resource/D1-Graphic/*.zip 并回退 AB-Graphic/*.zip）连同 /opt/auditcabin/venv 固定不动。不要让站点服务或发布脚本改用开发机的长目录 |
| 网站根目录下 build/preview | 5 个文件，33.04 MiB | 核对旧版主页、安装包回退、预览脚本和服务工作目录，确认可复现后才列为归档候选 |
| repo 下 C-00、C-01、C-02、C-04 | 分别 1.32、12.71、5.10、0.34 MiB | 先排除共享依赖、文档生成、相对导入和版本追踪引用。仅归档无运行用途且有可核验源码副本的内容 |
| /var/lib/auditcabin | 363 个文件，1,281.92 MiB | 数据库、资料库、投稿、音乐、头像、发票原件等随业务维护。learning 742.43 MiB，submissions 308.53 MiB。文件数量与业务记录不能直接等同 |
| /data/auditcabin-files | 本次盘点没有普通文件 | 作为整理暂存区。归档按用途、版本分层，每批保留原路径清单与校验摘要 |

1. 在“网站源码与环境”对照服务启动路径、当前发布回执、版本库跟踪和打包读取点。先在隔离副本模拟移出，依次检查启动、两种首页、站点六份分包、两产品下载、素材和 SSH 预检。
2. 记录文件原路径、责任人、引用证据、大小、SHA-256、属主权限和验证时间。保留一份独立可还原副本。任一引用不明、缺少备份或演练不通过即保留原位。
3. 后续经批准再分批迁移。每批完成后复查上述入口及服务日志，再开始下一批。故障时暂停，先按原路径还原该批，复核路径权限与服务状态。

### (2). 逐份核查历史安装包

10 条路径明细（`build/server-31/installer-paths.json`）与复核日志按 1 至 10 对应。预览目录为网站根目录下 build/preview/downloads，下载目录为 /var/lib/auditcabin/release-downloads/产品/摘要，镜像为 /var/lib/auditcabin/release-mirror/assets/摘要。Word 文件名为 WordUpdater_Setup.exe，Excel 文件名为 Excel_Iterate_Setup.exe。

| 编号 | 文件与单份字节 | 位置 | 组内实测 SHA-256 前 12 位 | 建议 |
| --- | --- | --- | --- | --- |
| 1–3 | Word，5,015,552 | 预览、word、镜像 | 82a5862e1a8c | 镜像 latest.json 命中，保留镜像，核对另两份的历史下载用途 |
| 4–6 | Excel，7,035,904 | 预览、excel、镜像 | 7cf66ae5f29b | 镜像 latest.json 命中，保留镜像，检查旧预览与回退 |
| 7–8 | Excel，7,297,024 | excel、word | 1781c4ae324a | 镜像无命中，优先复核 8 号跨产品副本 |
| 9–10 | Excel，7,477,760 | excel、word | b43ec0b5f286 | 镜像无命中，优先复核 10 号跨产品副本 |

1. 复核为只读。每组文件的完整 SHA-256 一致。按完整路径、业务相对路径或摘要检索 Resource.data（含回收站）和 SiteSettings.data，10 项均为零命中，当前 release_attachments 也未指向它们。镜像清单另有两组摘要，数据库零命中不能单独作为删除依据。
2. 在“大文件与重复候选”检索同名条目，逐份点“核查”，保留完整摘要。按新盘点结果重查镜像清单、对外链接、客户端旧版本更新路径、脚本、下载日志和回滚依赖。路径或内容变化即重新核查。
3. 最先考虑 8、10 号，约 14.09 MiB。确认 excel 目录有可用等价副本，并且无引用、签名与版本正确、归档验证通过、取得操作许可后，才将这两份列入待隔离清单。按版本抽验下载与更新，保留回退观察期。未清空隔离区前不会释放相应磁盘空间。永久清除需再次批准具体清单。

### (3). 缓存与日志周期

| 位置 | 本次占用 | 后续维护及复核 |
| --- | --- | --- |
| /var/log/journal | 337.89 MiB | 拟设 SystemMaxUse=200M、MaxRetentionSec=30day。先保全故障与审计材料，核对轮转和归档日志，按周记录实际占用。活跃日志可能使瞬时占用超过目标 |
| /var/cache/apt | 187.48 MiB | 系统更新正常且无需离线回退时按需由包管理器清理。另有 /var/lib/apt/lists 169.48 MiB，保留正常索引 |
| /var/lib/auditcabin/.cache/pip | 20.61 MiB | 先查缓存统计及重装依赖来源，由网站运行账号按需处理，保留在线虚拟环境 |
| /var/lib/snapd/cache 与 snaps | 373.00 与 237.31 MiB | 以保留 2 个修订为目标。核对活动版本、依赖和回退需要，仅经 snap 管理已禁用的旧修订，禁止手删底层缓存 |
| /usr/local/qcloud/monitor/barad/log | 198.77 MiB | 腾讯云监控组件自行维护。每周记录增长速度，异常时先检查采集和轮转，不直接删日志或记录库 |

“缓存与日志”用于定位和对比。每次维护前后记录根盘可用空间、服务状态、日志时间跨度及错误计数。未展开、其他挂载点、保留块及活动文件都会影响汇总，不按容量条直接制定清除清单。

### (4). 部署备份和配置快照分别留存

1. 盘点时 /var/backups 下有 10 个部署备份，116 个普通文件，共 34.52 MiB。按成功发布回执时间排序，在线保留最近 5 版及最近 1 份带数据库的 ops 里程碑，重叠只计一次。盘点时最近五版为 r29b、r28b、r27a、r26a、r25a，r29b 兼作数据库里程碑。新发布完成后重排，保留未验收、事故调查、依赖链所需的额外备份。
2. 盘点时较早的 r21b、r24、r23、r22d、r20 先逐项核对。r21b 是补装版本，按实际发布时间追踪。归档必须保留完整原相对路径、原文件、清单、receipt.json、数据库与配套恢复说明。老版本缺件先查证。仍需原地复验或逆序回滚的目录不能直接移走。
3. 后续由实例管理员将合格旧版按版本打包至 /data/auditcabin-files/archive-backups/，涉及数据库的归档应加密并限制访问，解密材料另存。建立归档时间、文件大小、SHA-256、来源和还原顺序清单。核对异机备份，在隔离环境解包并验证可恢复性。归档满 90 天后再按清单确认是否可清，不设自动永久删除任务。
4. /var/backups/auditcabin-config 按第 9 节独立管理。自动快照保留最近 7 个自然日，加上更早的每月 1 日、15 日中最近两次，最多 9 份。手动备份、应急快照不计入发布版本数。站点重新开放后不得以旧数据库覆盖新增业务记录。

### (5). 网页入口、保护和巡检

| 系统设置 → 服务器文件 | 对应工作 |
| --- | --- |
| 浏览目录 | 根盘汇总、图例、逐级目录树、路径栏、按当前列表搜索、筛选、排序和翻页。每页 100 项 |
| 网站业务数据 | 核对资料库、安装包、投稿和业务存储。优先通过业务页面处理关联记录 |
| 网站源码与环境 | 核对运行目录、素材、旧预览和虚拟环境，执行第 1 步 |
| 发布与配置备份 | 按第 4 步核对版本、数据库里程碑与配置快照 |
| 缓存与日志 | 记录第 3 步各目录趋势，核实实际留存周期 |
| 专用整理区 | 新建文件夹、上传、移动、归档和验收。不要与独立 SSH 入口的隔离区混用 |
| 大文件与重复候选 | 以至少 1 MiB 的同名同大小文件预选，最多列 1,000 项及另 100 个大文件。按第 2 步逐份查摘要和引用 |
| 隔离区与未展开 | 核对原路径、属主、权限、时间和恢复目标。未展开最多显示 500 项，含受限路径、链接、特殊文件和其他卷 |

**安装与验收**。网页和 Django 桥接模块随 ops-v1 发布。安装服务须由上海实例管理员使用一次性控制台命令（`build/server-31/enable-desk.txt`），与 cabinfiles、配置备份和原发布通道相互独立。生成入口为 tools/desk_enroll.py，源码和模板分别为 tools/deploy/server_files_service.py、server_files_setup.sh.in。命令文件 SHA-256 为 ee82286b810d32467f576a1fc9985493138a8382e4cac5e2ecdfd66b6037a270，服务程序 SHA-256 为 60c6e4fc0b9176bcd94b4b58c27d739a531b88af0d06edc3d3a17a42623d7ea4。核实主机指纹、现有服务和文件冲突后，在临时目录做自测。以 PASS auditcabin-desk active 及本版原包 verify 的 PASS desk socket connected 为准。未安装时页面显示未连接，禁止回退到任意命令或网站进程直接操作系统目录。

**权限与范围**。严格限网站超级管理员，使用同源 CSRF 校验。服务只监听 /run/auditcabin-desk/files.sock，核验本机进程身份。目录实时读取，后台汇总缓存到服务进程内，手动刷新时检查时间和部分盘点提示。对根盘以外文件系统、符号链接、多重硬链接、特殊文件、凭据、内核运行目录、维护账号私有目录、服务自身和内部隔离目录拒绝直接操作。专用整理区和经列明的业务子目录可直接整理。其他位置默认受保护，运行数据库和配置快照的内容读取也需解锁。高危写入需输入确认词，并由管理员运行下方命令取得一次性授权码。只在目标网站会话输入，不留在工单或日志中。

```sh
sudo /usr/bin/python3 -I -B /usr/local/sbin/auditcabin-desk unlock
```

**维护流程**。授权码五分钟有效，使用一次即作废。解锁后的写权限绑定账号与会话，有效五分钟。批量操作逐项执行，失败时检查已完成数量。上传每个文件最多 200 MiB，默认跳过同名，覆盖前隔离旧版。单个文本预览限 1 MiB，图片限 8 MiB，多文件 ZIP 最多 100 项、合计 512 MiB。隔离保留原件及元数据于 /var/lib/auditcabin-desk/hold，还原不覆盖同名目标。永久清除前核对清单及确认词。按网站事件及 root 追加的 /var/lib/auditcabin-desk/operations.jsonl 追溯操作。每周核对空间、日志与异常项，每次发布后复查备份链，每月复验归档和还原。需要停用时由实例管理员停止并禁用 auditcabin-desk.service，保留审计和隔离数据。

## 12. AB-Resource 资产沉淀与 D2-Solution 规范

为确保与 AI Agent 协同开发 FinAxis 网站过程中积累的媒体素材与界面交互经验不随对话流失，[C-03-Website·Xycabin/AB-Resource](../C-03-Website·Xycabin/AB-Resource/README.txt) 取代原网站 `AB-Graphic`，统一分为四个受 R-02 布局门禁校验的一级分区（两款 WPS 加载项仍保留 `AB-Graphic`）。

### (1). 四个一级分区与归档边界

| 分区目录 | 归档内容 | 子目录组织 | 允许后缀与运行联动 |
| --- | --- | --- | --- |
| `D1-Graphic` | 图标、团队头像、下载指引图、页面配图、分步教程图、运行期图集包 | 按网站栏目 `00-全站` 与 `01-A-Cabin`～`07-问题反馈` 归档；四份图集 ZIP 可放顶层 | `.png/.jpg/.jpeg/.webp/.gif/.svg` 及四份既定 `.zip`；`xyserver/views.py` 优先读取本区并向后兼容线上 `AB-Graphic/*.zip` |
| `D2-Solution` | 网站按钮、微交互、弹窗、导航、工作台与核心页面的实现方法资产库 | 按七大功能域建一级子目录（见下节） | 仅允许 `.html`、`.md`、`README.txt`、`.gitkeep`；**R-02 强制校验每个方案同名 `.html` 与 `.md` 成对存在**；不计入 `build_cache.py` 编译指纹 |
| `D3-Video` | 网站宣传视频、页面演示视频与功能分步教程视频 | 按网站栏目 `00-全站` 与 `01-A-Cabin`～`07-问题反馈` 归档；教程位于 `功能介绍/<resource_id>/<guide_id>/` | `.mp4/.webm`；`site_core.tutorial_files` 自动合并扫描 `D1-Graphic` 与 `D3-Video` 同级教程目录 |
| `D4-Music` | 网站背景音乐与独立交互音效素材 | 按音乐用途归档（默认 `背景音乐/`，可按需建 `交互音效/` 等用途子目录） | `.mp3/.wav/.ogg/.oga/.m4a/.aac/.flac`；离线音景由 `C3-XycabinSite_Configure.py` 的 `BACKGROUND.scenes` 引用 |

### (2). AI Agent 协同开发强制沉淀流程

后续任何 AI Agent 在 `C-03-Website·Xycabin` 执行开发或重构任务时，必须遵守“改动即沉淀、交付必复核”的闭环，不得只改 `AC-Original Code` 而遗漏 `AB-Resource`：

1. **图片变动**：新增、替换或删除图标、头像、引导图或教程图片时，立即按栏目同步归位至 `AB-Resource/D1-Graphic/`，并更新 `C3-XycabinSite_Configure.py` 对应相对路径。
2. **视频变动**：新增或替换页面演示视频、教程视频时，归位至 `AB-Resource/D3-Video/` 对应栏目，封面图（`poster`）归位至 `D1-Graphic` 对应栏目。
3. **音乐变动**：新增或替换内置背景音乐或音效采样时，归位至 `AB-Resource/D4-Music/` 对应用途目录并更新配置器路径。
4. **按钮与页面交互变动（核心要求）**：凡新增按钮、弹窗、表单控件、动效微交互、卡片或工作台页面，或对既有组件的视觉结构、状态机、快捷键、无障碍行为做出实质性改造，**必须在本轮交付完成前**，于 `AB-Resource/D2-Solution/` 对应功能域子目录同步新增或更新**同名成对**的 `<编号>-<主题>.html` 与 `<编号>-<主题>.md`。
5. **收尾门禁复核**：每次更新 `AB-Resource` 后，运行 `python -B "C-03-Website·Xycabin/AC-Original Code/src/tools/layout_probe.py"` 与 `python -B verify_devlog.py`，确保四分区结构、文件后缀与 `D2-Solution` 配对全部通过。

### (3). D2-Solution 功能域目录与双文件编写标准

`D2-Solution` 按七大功能域划分一级子目录，便于人类浏览与 AI 按业务场景检索：

| 功能域子目录 | 覆盖组件与页面范围 |
| --- | --- |
| `00-全局导航与主题` | 品牌流光图标、顶栏与八套配色深浅切换及 WebGL2 扩散波纹、伸缩搜索与命令面板、可折叠调宽侧栏、黑胶音乐盒、页脚三组上弹菜单 |
| `01-Hub首页与演示` | Excel/Word 实时联动舞台、审计场景剧场、版本时间线与分割下载按钮、访问趋势与动态卡片 |
| `02-指南与资料库` | 分步剧场与步骤清单、文件库多级分组与列宽拖拽表、行内操作菜单与 F2/拖拽移动、统一附件下载选择弹窗与传输任务浮窗 |
| `03-账号认证与个人设置` | 登录注册找回与密码强度条、邮箱六位验证码与新设备验证、个人设置抽屉与头像拖拽缩放裁切、登录门页液态玻璃滑块与波纹转场、五列公历生日滚轮选择器 |
| `04-今日小站与趣味模块` | 悬浮自动天气按钮与动漫天气弹窗、模拟人生运势与平行人生对比、酌味随心菜谱与云赴一城探索 |
| `05-项目管理与发票中心` | 导图画布节点连线与加号按钮、导图模板三模式与回收审批、批量发票识别双栏吸底工作台、发票总览表头筛选与附件折叠行 |
| `06-管理后台与运维` | 规则文件夹命名构建器与树形批量管理、配置备份差异对比与确认恢复弹窗、服务器文件索引分类切换与旧包一键清理 |

每套方案的同名双文件必须满足以下标准：

1. **`<编号>-<主题>.html`（开发者独立预览）**：零外部 CDN、零在线字体、零网络请求依赖的单文件 HTML5；可直接双击以 `file://` 打开；沿用 FinAxis 真实 CSS 变量令牌并在视口固定角落提供“切换主题”（深/浅色）控制；内置完整可操作的模拟数据与交互状态机（悬停、聚焦、点击、键盘导航、Esc 关闭与 `prefers-reduced-motion` 降级）。
2. **`<编号>-<主题>.md`（AI 快速复现代码与设计文档）**：采用干净无反斜杠转义的标准 Markdown，包含三段固定结构：① 资产元信息表（功能域、对应生产源码路径、预览文件相对链接、依赖与边界）；② 视觉设计令牌、交互状态机、无障碍要求与生产避坑要点；③ 可独立复现的完整 `css` / `html` / `javascript` 代码围栏。
