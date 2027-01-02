# WPS Office 加载项与 XyCabin 站点

本项目包含两个面向 WPS Office 的 VSTO 加载项及 AuditCabin 资源网站。

三者共享文档与交付门禁。本轮源码版本为 **Excel-Iterate 1.2.0.0** 和 **WordUpdater 1.0.6.0**。从当前源码联合打包的 XyCabin 离线站点内嵌这两个版本的安装包。交付与接手步骤见 [项目档案](C-04-Devlog/B1-Project-Files.md) 和 [开发经验](C-04-Devlog/B2-DevExperience.md)。

| 产品 | GitHub Release | 下载 |
| --- | --- | --- |
| Excel-Iterate | [v1.1.9](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v1.1.9) | [Excel_Iterate_Setup.exe](https://github.com/Xymircai/Xycabin-Addins/releases/download/v1.1.9/Excel_Iterate_Setup.exe) |
| WordUpdater | [v1.0.5](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v1.0.5) | [WordUpdater_Setup.exe](https://github.com/Xymircai/Xycabin-Addins/releases/download/v1.0.5/WordUpdater_Setup.exe) |
| XyCabin | [在线站点](https://www.gyrsmsj.com/) | [离线 HTML](https://github.com/Xymircai/Xycabin-Addins/releases/download/v1.1.9/XyCabin.html) · [另一下载入口](https://github.com/Xymircai/Xycabin-Addins/releases/download/v1.0.5/XyCabin.html) |

上表保留已发布版本的下载入口。本轮为本地联合交付。两个历史 Release 提供相同的 `XyCabin.html`。下载后用浏览器打开即可离线获取两个安装包。账号登录、发票核验和服务器管理需要访问在线站点。

## 项目组成

| 目录 | 类型 | 宿主 | 功能概述 |
|---|---|---|---|
| `C-00-Shared` | 共用源码与构建实现 | 编译到两个加载项 | 单一公共实现、窗口与网格组件、配置生成、PDF 工具、安装器及验证工具 |
| `C-01-ExcelIterate` | VSTO 加载项 | WPS 表格 / Excel | 公式引用与从属追踪、一键公式封装与数值计算、按列控制显示、文件批量整理（含按文件类型、工作表单元格名称仅保留/仅删除）与重命名、PDF 工具（转 PDF、添加水印、拆分与合并）、OCR 文本提取、同名工作表批量操作与窗口内撤销、外链扫描、换链、合并换链与断链（含当前窗口批量扫描、文件夹整表区域断链、工作表超链接的文件换链与本簿跳转、独立后台处理）、审计工具箱（表头匹配合并、往来抵消与收入成本抵消、批量复制数据及独立 WPS 后台启动、工作表路径清单导入、执行进度与预计剩余时间）、批量生成过程表（报表生成并链接、单体模板生成、报表模板生成、单体汇总链接、Notes 批量链接）、簿表工具（生成目录、另存簿表、命名簿表）、检查更新、输出表列宽按实测文字宽校准 |
| `C-02-WordUpdater` | VSTO 加载项 | WPS 文字 / Word | 将 Excel 区域粘贴为表格链接、对选中范围的链接批量更新 |
| `C-03-Website·Xycabin` | 站点生成器与 Django 服务 | 浏览器 | 加载项指南、资源下载、账号与后台管理、投稿审核及启学指南 |

两个加载项通过各自 `AC-Original Code/project.json` 中的 `@shared/` 引用直接编译公共源码；构建与验证脚本、加载框架、生成文件、安装器及依赖统一归入 `AC-Original Code`，根目录只保留配置器、界面资源和构建临时空间，不增加运行时共享 DLL。`verify_shared.py` 校验公共实现唯一、引用有效、入口纯转发及必要依赖一致；`verify_devlog.py` 校验统一文档与门禁。开发入口见 [B0-Entry.md](C-04-Devlog/B0-Entry.md)。

按界面功能定位代码请打开 [B4-Code Index.md](<C-04-Devlog/B4-Code Index.md>)：两个产品各自的 `AC-Original Code` 按选项卡、分组、菜单和末级功能归档，索引提供中文功能树、英文目录、实际回调和共用依赖；产品内跨菜单共用的实现放在各自 `AC-Original Code/<产品>/_Shared`，跨产品共用实现集中在 `C-00-Shared`。新增或迁移功能后运行 `python C-00-Shared/feature_index.py --write` 更新索引，省略 `--write` 执行只读校验。三个输出的工程底座与验证入口保留在各自的 `AC-Original Code`，构建与验证临时文件统一归入 `AD-Temporary Space`。

链接助手在「外部链接」表 C 列接受完整新路径、从公式复制的方括号文件名，以及 `断开链接` 指令；来源路径待核对（`xlPathMissing`）的行也可直接断链。B 列「链接总览」同时列出公式外链、工作表文件超链接与本簿跳转，后两种带「工作表超链接」标识，同一跳转目标合并为一行并显示位置数量，处理状态列出该行可填内容；C 列可填新文件名、相对路径、完整路径，或 `#'工作表名'!A1` 改为本簿跳转，断开时保留单元格的值、公式与格式。目标可以是本簿已有的来源，也可以让多个来源合并到同一新路径：映射盘与 UNC 共享路径按同一文件识别，合并时先建整簿保护副本再经暂存重载写入，并一并核对单元格、定义名称、图表与条件格式中的外链；环形替换或目标同时设为「断开链接」时暂停。扫描范围支持当前工作簿、当前窗口活动工作簿、自选工作簿、文件夹本层和「单元格路径清单」。窗口会高亮已选范围。打开「单元格路径清单」后，可用「查看日志」和「返回清单」在两处切换。填写「指定清单工作簿」「指定清单工作表」和路径单元格区域后自动逐格读取核对，改动清单内容可点「再次读取区域」重新读取，浅红色的「跳过异常区域」只在存在异常单元格时可按，蓝色的「导入链接清单」完成去重导入；面板不设「取消」，直接关窗即可。清单首行带筛选、支持整行排序，执行前保存清单与填写了操作的已打开目标簿。关闭的工作簿在独立隐藏的后台表格进程中处理，前台已打开的工作簿仍可继续编辑；结果状态一次回写，成功后直接保存，可继续扫描下一批。目标暂缺时仍保存新来源并保留外链公式，文件就位后可在 WPS 中更新值。失败时自动尝试回退；替换全部成功或回退成功后，本批及目录中遗留的临时文件（含历史残留）一并送入系统回收站，只有连自动回退也失败时才保留最新一代执行前的整簿 `.xlsx` 副本与本批日志并提示另存，程序不永久删除临时文件。窗口通过右上角 × 或 Esc 关闭。详见 [链接助手使用说明](C-04-Devlog/A-UserGuide.md#6-链接助手)。

## Excel-Iterate 1.2.0.0

Excel-Iterate 和 WordUpdater 采用蓝白界面，主操作按钮为蓝色。功能区入口使用平面线条图标，金黄色信封代表问题反馈，蓝色上箭头代表检查更新。Word 的「一键工具」「更新链接」「链接Excel」「查看链接」并排显示为大图标。PDF 工具采用雾蓝极简玻璃页签与滑动开关，来源列表的移除、清空及排序集中在右键菜单。青绿色表示就绪或完成，琥珀色提示复核，红色提示失败或风险。功能区按钮悬停时不再弹出说明浮窗，仅「问题反馈」保留加粗标题提示。

- **往来抵消层级合并**：层级编码按双方最近共同父分组归属，每条往来只抵消一次；有下级时该层级仅作虚拟分组，不再允许主体行使用相同编码。层级模式新增「集团往来差异汇总表」与各作用域结果/差异表（最多七表），00 根只统计跨第一层组的原始主体往来，01/02 等分组只统计组内跨直接子分支往来；可选「合并抵消金额」按同一作用域逐行回写来源表并自动保存，非层级模式保持原有口径。层级与非层级输出的表头及非金额列水平、垂直居中，金额列保留会计格式右对齐；弹窗表头行默认 2、写入空行默认 1。
- **批量复制数据**：「方式」表头新增批量下拉，可一次设置全部映射的写入方式，逐行重算行仍限两种数值方式。未加密的 `.xlsx`/`.xlsm` 走 OOXML 免开 WPS 预检与缓存、分块写入及落盘核验，其余格式保留 COM 回退；「预检与预览」更名为「开始预检」，旁边新增「停止操作」，进度按映射逐格推进并采用启动前固定预估耗时。执行结束后可选择把更新前备份保存到指定目录并保留还原能力，或彻底清除临时备份且不留残留。
- **按列筛选**可直接选中 `A3:P3`，也可输入 `A:P`，指定表头行 `3` 后点「读取表头」。打开与重读默认全部未勾选，与「全选」按钮一致；搜索默认「包含」，可切换为「精确匹配」；点「仅勾选匹配列」再「应用」只保留当前搜索结果中已勾选的列。搜索不改勾选，应用前可核对，应用后可撤销。
- **簿表工具**位于「操作」分组的「链接助手」右侧，含「生成目录」「另存簿表」和「命名簿表」：生成目录输出工作表跳转目录；另存簿表按勾选或表名字段复制工作表并保存；命名簿表按旧表名批量改名并保存，预览前三列只读，点击「新工作表名」单元格一次即可输入，留空保留原名。
- **弹窗和拖动**。再次调用已打开的工具会恢复原窗口。调整输入框或分区尺寸时，蓝线预览位置，松手生效，按 Esc 取消本次拖动。批量插入与删截的三个页签用蓝底白字标出当前操作，键盘焦点用实线提示。
- **关闭窗口**可用右上角 × 或 Alt+F4，常用工具也支持 Esc。运行中的任务保留停止保护和必要的确认提示。
- **追踪引用与追踪从属**直接显示当前单元格、结果数量和跳转提示，追踪从属会跳过空表并忽略地址、工作表名和工作簿名的大小写差异。进度和临时提示按需出现，空闲时将空间留给结果表。
- **参数区**的行内选择按钮随相邻文本框、下拉框和数值框调整高度。审计工具箱中的「表头匹配」已更名为「表头匹配合并」。
- **合并抵消**含「往来抵消」与「收入成本抵消」。列映射新增可选角色「核算主体层级」（原「层级结构」，表头含「层级」但不含「客商」「客户」「对方」的列自动识别）与「客商主体层级」（表头含「层级」且含「客商」「客户」「对方」的列自动识别），分别填写本行核算主体与本行对方单位的层级路径，可填写 `01-01-`、`02-01-`、`03-` 等数字段路径；映射任一列即进入层级模式并统一汇总主体层级，单边余额省略对手方零金额行时可由客商主体层级补全层级，已映射层级列留空、格式错误或跨列冲突按行阻断。核算主体与客商填写真实公司名称，开头任意连续非数字前缀（如 `！02-01-`）须在同一来源表保持一致，仅保留到工作表名，不参与层级归属或分组。有下级时该层级只作虚拟分组，不能再有主体行使用相同编码。每条往来按双方最近共同父分组归属且只抵消一次：00 根只统计跨第一层组的原始主体往来，01/02 等分组统计组内跨直接子分支往来，逐层不重复累计；层级模式输出集团往来差异汇总表与各作用域结果/差异表，未映射时仍在当前工作簿生成差异表与结果表。映射「参与抵消条件列」后仅列值为「是」「Y」或「1」（忽略大小写与首尾空格）的行参与，未映射时全部数据行参与，不再提供「条件值」输入。可选角色「合并抵消金额」（表头含该文字自动识别，「合并抵消后金额」不误匹配）按同一作用域的净额法与源行顺序逐行回写来源表，执行前备份、写入后自动保存，取消或失败按快照还原；未映射时不回写。「往来抵消结果」与「收入抵消结果」表的列宽按合计行（如有）、表头与全部数据行的最宽显示内容自适应，首行合计长数字不再显示为 `#####`。
- **PDF 工具**的「添加水印」在「水印设置」卡片中配置文字、字号、颜色、旋转角度、不透明度、居中/平铺、水平与垂直对齐、毫米偏移及应用页范围（全部页、奇数页、偶数页或指定页码），右侧示意页按相同排版规则实时预览并可翻页。输出设置改为圆角卡片，来源为文件夹时固定保留原子目录结构，不再提供「保留来源子目录结构」开关。
- **大批量转换**：一键转换全系列、批量插入与删截、工作表批量操作及链接助手的路径清单取消 10 万格上限，超大选区按块读写，仍包含隐藏行列并只处理合并区左上角；工作表批量操作仍限单批最多 100 个工作簿，其他依赖整表快照、剪贴板或原生高级筛选的批量功能保留各自上限。

- **检查更新**默认开启启动时自动检查，发现新版时通过右下角系统通知、功能区图标红点与「跳过此版本」提醒；窗口在当前版本和最新版本下方分别显示对应的网站上传时间（有精确时间时显示到秒，旧数据按日期或「未提供」回退），支持查看更新说明、重新检查、前往官网下载和自动检查开关。
- **批量生成过程表**的「报表生成并链接」、单体模板生成和报表模板生成支持从左侧定位参数。四个报表生成子功能可展开预览列表，展开时保留已输入的参数。各窗口都可按需展开日志。
- **批量复制数据**按源区域、目标区域和映射分页。复制选项与预检、执行操作分组，预检和复制分别显示核对及写入进度，主窗口通过右上角 × 关闭。
- **链接助手**根据当前范围提示下一步，支持在单元格路径清单和日志之间切换。可查看扫描、替换和回退进度，停止后请核对日志。
- **单体模板生成**支持粘贴路径，按 Enter 确认，按 Esc 恢复。左侧导航可聚焦输入项。普通名单自动去除末尾的 .xlsx 和 .xls，再裁剪指定字符数。
- **问题反馈与关于作者**：「问题反馈」位于 Agent-Evo 的「实验计划」右侧，悬停仅显示加粗标题 `开发者邮箱：2783935558@qq.com；若有建议，欢迎来信`；「关于作者」位于主选项卡的「检查更新」右侧，使用默认浏览器打开作者网站。
- **WordUpdater 1.0.6.0** 新增表格模板、选区数字格式、清洁定稿和去除空白。反馈与作者入口与 Excel 对齐。WordUpdater 与 Excel-Iterate 共用 PDF 工具水印设置预览与输出设置卡片、按版本显示秒级发布时间的检查更新实现，并同步取消功能区悬停说明（仅「问题反馈」保留邮箱提示）；「扩展」分组的「检查更新」默认开启启动自动检查，「查看链接」打开后再扫描文档，显示扫描和批量更新进度。

操作步骤见 [Excel-Iterate 使用说明](C-04-Devlog/A-UserGuide.md)。

## XyCabin

- 登录成功后首页导航与标题依次显现，顶部标签使用弹性指示器切换；新增海盐、琥珀、玫瑰三套主题色，配色与深浅模式由浏览器记忆。顶部放大镜或 Ctrl/Cmd+K 打开快捷搜索，音乐盒支持曲目切换、暂停与进度拖动。
- 登录后「今日小站」提供按设备定位或公网 IP 获取的当地天气胶囊（4 个时段 × 7 类天气的动漫壁纸）、「模拟人生」今日/本周/本月/人生四页、旅程足迹与平行人生档案馆，以及「酌味随心」菜谱和「云赴一城」地图。生日与八字加密保存，个性化解读需显式开启，运势仅供娱乐。
- 「用户信息管理」在账号旁同步显示个人头像。超级管理员可在「系统设置」查看配置备份，并通过「服务器文件」浏览目录、刷新盘点、批量上传、移入隔离区或还原文件。高危区写入需要解锁，凭据路径禁止访问。
- 管理员按账号发票权限查看「总览与明细」「异常与复核」「文件夹规则」「调用API」，数据范围受目录权限约束。API 费用管理权限同时控制凭证、补验、用量与限额。
- 注册用户名支持中文、符号和表情（去首尾空白后 1～15 个字符），密码框可切换显隐；EXE、ZIP 和 MD 投稿必须填写版本号、索引号与资源简介。启学指南支持文件与文件夹混合批量下载为 ZIP，并显示传输进度。
- 右上角「设置」打开个人面板，可修改昵称（最多 24 字符）、验证或更换邮箱、修改密码、查看投稿、切换深浅主题与退出登录；改密保留当前会话，其他设备需重新登录。
- 管理后台支持按账号、邮箱、角色、启停和审核状态筛选用户、跨页选择与 Excel 样表导入，普通管理员可在授权范围内查看同级账号，超级管理员可保存权限模板批量同步；删除账号进入独立回收站（默认 30 天）。访问明细按时间倒序保留最近 15,000 条并支持高级查询与个人轨迹，长期统计使用匿名每日汇总。
- 「资源与管理 → 规则文件夹」可创建多套命名规则模板（连接符、后缀白名单与 1～12 个有序字段），按「子文件夹优先、未设置继承最近上级」生效，内置全站文件夹树批量应用/移除与一键复制；规则目录上传弹窗按字段填写、自动预填并校验，单必填项规则自动追加北京时间时间戳与递增序号。支持文件夹批量导出 Excel、管理页直接发布与按目录免审发布。
- 「发票管理」按目录开启发票识别与核验，提供文件夹批量导出与「批量发票识别与核对工作台」，区分「待填必填项」与「需核对」，支持全局公共信息、红蓝必填徽章与一键批量上传可提交项；上传弹窗关闭后自动恢复行内下载、移动、重命名与删除按钮。
- 网站在 `/update/manifest.json` 提供版本清单，保存 UTC+8 秒级 `published_at` 与逐版本 `releases` 并兼容旧 `published_on`；网站换机授权、只读预检与 SSH 发布详见 [B2 第四章第 5 节自动化发布规范](<C-04-Devlog/B2-DevExperience.md#5-自动化发布规范>)。

## 技术栈

### 安装包图标

| Excel-Iterate | WordUpdater |
| --- | --- |
| <img src="C-01-ExcelIterate/AB-Graphic/installer-icon.svg" width="64" alt="翡翠绿表格页与安装箭头"> | <img src="C-02-WordUpdater/AB-Graphic/installer-icon.svg" width="64" alt="蓝色文稿页与安装箭头"> |
| `Excel_Iterate_Setup.exe` | `WordUpdater_Setup.exe` |

两个 EXE 内嵌从 16 到 256 像素的透明图标，供 Windows 资源管理器按显示尺寸选择。图稿位于各产品的 `AB-Graphic/installer-icon.svg`，打包用的多尺寸 ICO 位于 `AC-Original Code/src/installer/Setup.ico`。修改图案后同步更新 ICO，重新打包即可生效。

Excel-Iterate 安装器使用绿白配色，WordUpdater 安装器使用蓝白配色。顶部署名右侧的「功能说明」可查看完整介绍。底部左侧显示产品名和版本，与右侧的「获取运行库」「卸载」「安装」在同一行。安装器界面显示三段版本号（如 1.1.9），安装包、加载项和 Windows 卸载登记保留四段版本号（如 1.2.0.0）。

### 构建环境

- **加载项**：C# 5（由 .NET Framework 自带的 `csc.exe` 编译），VSTO vstov4 清单，无 Visual Studio 工程文件；独立 PDF 工具按锁定版本和 SHA-256 恢复依赖。
- **构建与验证**：Python 3，仅使用标准库（无 `requirements.txt`）。
- **站点**：由 Python 模板渲染为单个 HTML 文件，内嵌 CSS、JavaScript 与图片资源，可离线打开。

### 输出表列宽

五类输出表（外部链接、OCR 提取结果、文件批量命名、高筛结果、目录）以宿主 AutoFit 为基线，`WorkbookUi.FitOutput` 再按表头与正文的实际渲染文字宽度逐列回写更贴合的 `ColumnWidth`，取 `Math.Min(宿主 AutoFit, 实测值)` 且不超过 255。安全余量不再依赖外部实测脚本：加载项在回写前逐列观测宿主 AutoFit 的像素留白（`Range.Width × DPI / 72 − 文字渲染宽`）、真实 DPI 与 255 上限，取「不截断的最小观测留白 + 2 px」，并以 `PreciseMarginPixels`（8）为上限、`MinimumMarginPixels`（4）为下限。宿主不可标定、列为非文本数字格式或测量失败时保留 AutoFit 基线。`AD-Temporary Space/build/<批次>/measure-columnwidth.ps1` 产出的 `matrix.csv`、`analysis.md` 仅用于复核，不再是运行前提。规则见 [B3 Spec](<C-04-Devlog/B3-Spec Coding.md>) 的 R-28。

## 目录结构

```
.
├── C-00-Shared/          公共源码、资源与构建实现（两个加载项直接引用）
├── C-01-ExcelIterate/
│   ├── AA-Program/        配置器、启动器、一键重建批处理与安装包
│   ├── AB-Graphic/        界面截图、功能区图标与示意 SVG
│   ├── AC-Original Code/  project.json、构建与验证脚本、src 工程底座与依赖、按菜单层级归类的功能源码
│   └── AD-Temporary Space/ 构建产物、缓存及验证证据（build/ 未入库）
├── C-02-WordUpdater/      结构同上
├── C-03-Website·Xycabin/
│   ├── AA-Program/        站点配置器、启动器与生成的网页
│   ├── AB-Resource/       四分区资产库（D1-Graphic 图片、D2-Solution 按钮与页面实现方案 .html/.md、D3-Video 视频、D4-Music 音乐）
│   ├── AC-Original Code/  模板、控制器、Django 服务、联合构建与验证脚本
│   └── AD-Temporary Space/ 联合构建、验证证据与发布审计（build/ 未入库）
├── C-04-Devlog/           唯一文档维护位置（B0、A-UserGuide、B1、B2、B3、B4）
├── verify_devlog.py       文档结构、概览、审计与规则注册表校验
├── verify_shared.py       公共实现、源引用和产品薄入口校验
└── AGENTS.md              仅指向 B0-Entry.md
```

## 本地运行 AuditCabin

在网站项目目录中，安装在线服务的依赖，初始化数据库和页面，再启动本地服务。

```powershell
python -m pip install -r "AC-Original Code/src/requirements-server.txt"
python "AC-Original Code/src/run_server.py" setup
python "AC-Original Code/src/run_server.py" serve
```

打开 [AuditCabin 本地站点](http://127.0.0.1:8770/)，登录后可访问网站。部署者可运行 `python "AC-Original Code/src/run_server.py" setup --accounts-stdin`，通过私有标准输入传入初始账号的 JSON 列表。每项包含 `username`、`password` 和 `role`，角色可设为 `superadmin`、`admin` 或 `user`。如需明确重设指定超级管理员账号，请同时指定 `--update-superadmins`。本地数据库及上传文件默认位于 Git 忽略的 `AD-Temporary Space/build/runtime/`。

通过网页登录后，管理员可在「管理页面 → 用户信息管理」审核注册申请，也可从「投稿审核」处理送审文件。只有超级管理员可以修改账号角色。注册审核通知使用「系统设置」中配置的发信邮箱。

只预览页面时，可运行 `python "AC-Original Code/src/site_core.py"`，再打开生成的 `AA-Program/XyCabin.html`。文案在 `AA-Program/C3-XycabinSite_Configure.py` 中维护，图片、视频、音乐及按钮/页面交互方案分别归档在 `AB-Resource` 下的 `D1-Graphic`、`D3-Video`、`D4-Music` 与 `D2-Solution`（`.html` 预览 + `.md` 复现文档）。

Excel-Iterate 的「检查更新」读取官网统一接口 `https://gyrsmsj.com/update/manifest.json`，使用 `products.excel` 的版本号 `version`、下载页 `download_page`、更新说明 `notes` 和可选发布日期 `published_on`。仓库的 Django 服务从已发布且版本一致的安装包生成统一清单，并保留 `/updates/excel.json` 和 `/updates/word.json`。检查版本无需登录，下载沿用官网现有的账号规则。

## 构建

### 环境要求

1. Windows 10 / 11
2. .NET Framework 4.x（提供 `csc.exe`，系统自带）
3. Python 3.10 或更高版本
4. WPS Office —— 仅在运行与验收时需要，编译不需要

### 补回互操作程序集

仓库不包含 `AC-Original Code/lib/` 下的微软版权程序集（`Microsoft.Office.Tools.*.dll`、`Microsoft.VisualStudio.Tools.Applications.Runtime.dll` 等），因为其再分发受微软许可条款约束。首次构建前，请从本机的 VSTO 运行时或 Visual Studio Tools for Office PIA 目录将这些程序集复制到对应项目的 `AC-Original Code/lib/` 目录。

缺少任一会导致编译报错，错误信息会指出具体文件名。

### 编译

请保留 `C-00-Shared`、相应加载项、`C-03-Website·Xycabin` 和 `C-04-Devlog` 的同级目录关系。公共源码迁移后，单独下载一个加载项目录不足以构建。

```bash
# 仅编译 DLL 与依赖，不签名、不封装安装包
python "C-01-ExcelIterate/AC-Original Code/build.py"
python "C-02-WordUpdater/AC-Original Code/build.py"
```

### 完整重建

| 改动范围 | 重建入口 |
|---|---|
| Excel-Iterate | [Excel 一键重建并打包](C-01-ExcelIterate/AA-Program/一键重建并打包.bat) |
| WordUpdater | [Word 一键重建并打包](C-02-WordUpdater/AA-Program/一键重建并打包.bat) |
| 两款加载项，含影响两款的公共构建改动 | 分别运行上述两条产品 BAT |
| 用户明确要求网站联合重建 | [XyCabin 一键重建并打包](C-03-Website·Xycabin/AA-Program/一键重建并打包.bat)，选择「2. 完整验证」 |

单项目入口默认完整重建，生成配置、编译、签名、封装安装包，再用该产品 `AD-Temporary Space/build/site-embedded.snapshot.html` 执行后台验证。联合入口同轮生成两个安装包与下载网页，并核对网页内嵌包的字节。规则与关口见 [B3 Spec](<C-04-Devlog/B3-Spec Coding.md#2-重建签名与交付>)。

各产品的中间产物与验证证据存放在各自的 `AD-Temporary Space/build/`。联合构建及发布审计存放在 `C-03-Website·Xycabin/AD-Temporary Space/build/`。构建发现遗留的根级 `build/` 时会提示，清理需单独执行。

### 关于代码签名

两个加载项沿用同一位固定发布者。公开的 `C-00-Shared/signing/signing.json` 记录发布者主题、证书指纹和 PFX 摘要，可用于源码核对。

签名时先核对当前用户个人证书库中的固定证书及私钥。若证书缺失，从可信渠道取得匹配的 PFX，放入 `C-00-Shared/signing/`，在同目录创建被 Git 忽略的 `signing.local.json`，格式为 `{"password":"本机 PFX 口令"}`。完整构建会校验 PFX 摘要，通过标准输入传送口令，导入后复检发布者与有效期。公开克隆可运行源码检查，正式打包需要本机签名材料。


### 交付证据维护

B1 三个项目档案的「(2). 最近十轮交付证据」采用滚动窗口：按时间倒序只保留最近十轮的交付证据和记录，每轮以 `**第 N 轮 · M 月 D 日 · 主题**` 起头并连续编号 1～N；新增第 11 轮时删除最旧一轮及其全部附属记录，`AD-Temporary Space/build/` 中的日志、摘要与安装包不裁剪。三处标题、轮数上限与编号由 `verify_devlog.py` 校验，规范见 [B3 Spec](<C-04-Devlog/B3-Spec Coding.md>) 的 R-10 与 R-17。审计节在内嵌文档与缓存指纹计算前整节剔除，因此裁剪证据本身不触发重建。

## 未纳入版本管理的内容

| 路径 | 原因 |
|---|---|
| `**/AD-Temporary Space/build/`、`stage/` | 构建快照与中间产物，体积可达数百 MB，可由源码重建 |
| `.workbuddy/`、`.ai-memory/` | AI 辅助开发的本地工作记录，含本机路径与过程性内容 |
| `**/AC-Original Code/lib/*.dll` | 微软版权程序集，再分发受许可限制 |
| `AA-Program/*_Setup.exe` | 发布产物，通过 Releases 分发 |
| `C-03-Website·Xycabin/AA-Program/XyCabin.html` | 由模板渲染生成的产物 |
| `C-03-Website·Xycabin/AA-Program/index.html` | 同一产物在本地预览时的文件名 |
| `*.cer`、`*.snk`、`*.pfx`、`C-00-Shared/signing/signing.local.json` | 本机签名材料与口令 |
| `__pycache__/`、`*.pyc` | Python 本地字节码缓存 |

仓库根目录的 `.gitignore` 排除安装包、生成网页和本机签名材料，公开的 `signing.json` 随源码保留。

## 新增功能、提交与 Release 发布

### 当前发布

- **Excel-Iterate v1.1.9** 支持往来抵消层级合并、批量复制数据和簿表工具，改进链接助手对文件夹及特殊名称的处理。
- **WordUpdater v1.0.5** 更新 PDF 水印预览和输出设置，检查更新时可查看各版本的发布时间。
- **XyCabin** 的离线页内嵌两个安装包，已与独立下载文件逐字节核对。两个安装包中的 VSTO 清单均通过签名校验，外层 EXE 未签署 Authenticode。可在 PowerShell 中用 `Get-FileHash -Algorithm SHA256 文件路径` 核对下载内容。

| 文件 | 字节数 | SHA-256 |
| --- | ---: | --- |
| `Excel_Iterate_Setup.exe` | 8,178,176 | `c9f5749ae4331a1a69e0749d87f4fe1a3ab5a34b4c846d7c168a37cdcebe49f2` |
| `WordUpdater_Setup.exe` | 5,706,240 | `ab9aecd4829d588308fde2fecb9e097c3f4c6b435a096fc6b8be7de10fade7dc` |
| `XyCabin.html` | 21,581,557 | `e462ad676502ebae566cc81ef79cfb2f13575bf5d6b16d3e396a67bd999b74f7` |

旧版 [v0.9.9.8](https://github.com/Xymircai/Xycabin-Addins/releases/tag/v0.9.9.8) 仍可下载。GitHub 的 Latest 指向 Excel 版本。网站现有 GitHub 同步和镜像准备工具只读取 Latest，不能用于获取本轮独立发布的 Word 包。通过站点管理页更新 Word 时，请选用上表中的 Word 文件并填写对应版本。

### 历史发布记录（v0.9.9.3 · 2026-11-23）

Release `v0.9.9.3` 包含以下功能与交付改动。

| 主题 | 变更内容 |
|---|---|
| 统一签名身份 | 两个加载项共用固定发布者。源码保留公共指纹和摘要，PFX 与口令留在本机。 |
| Excel 功能窗口 | 「一键公式」各窗口的功能名称只在系统标题栏显示，正文直接呈现目标选区或操作说明。IFERROR、ROUND 和数值计算直接打开预填参数的窗口。转换、公式和按列筛选在各自窗口撤销最近对应批次。工作表批量操作可替换底层数值并核对写回类型。 |
| Excel 弹窗与预览 | 工作表批量操作按字体和缩放计算行距，合并首次布局并按需加载字体列表。下拉选项采用与批量复制数据一致的留白和圆角选中样式，批量预览三列居中并使用浅红表头。ABS、自定义函数及同类窗口按内容计算默认高度，支持拖动缩小。 |
| 工作表批量操作细化 | 原生下拉列表按鼠标悬停行绘制蓝底，跨行时只重绘原行与新行，键盘焦点使用焦点框。数字格式依次为保持原样、常规格式、文本格式、千分位 · 两位小数、百分比 · 两位小数和日期 · 年-月-日；「清除格式（重置常用格式，保留字号、边框、条件格式）」将说明合并到勾选框文字。窗口移除页脚「关闭」按钮，用 Esc 或标题栏关闭；紧凑尺寸下两栏宽度自适应，仅保留纵向滚动。 |
| 本轮验证 | 150% DPI 隔离原生窗体通过 150 项断言，WPS 自建工作簿的格式映射与写回通过 55 项 COM 检查，Excel 后台回归 32 项通过；11 月 23 日联合构建选择「完整验证」，19 项门禁通过，起止 23:33:00 至 23:39:26（北京时间）。前台功能区点击待验收，证据见 B1「最近十轮交付证据」。 |
| 发布验证 | 联合构建核对两个安装包的签名、五载荷和网页内嵌字节，三份产物经 Release 分发。 |

该版三附件由同一次完整重建生成，HTML 内嵌的两个安装包与独立附件逐字节一致。安装器发布者已由各产品独立证书切换为统一证书，从旧版升级可能出现一次「未知的发行者」确认或需要先卸载旧版，详见 [A-UserGuide.md](C-04-Devlog/A-UserGuide.md)。该版标签与附件已于 2026-12-01 由 `v0.9.9.8` 取代。

以下命令使用 **Windows PowerShell**，从仓库任意子目录开始。Python 至少 3.10；Git、GitHub CLI 需已安装，gh 登录账号需有仓库写入和 Release 更新权限。

### 准备终端

```powershell
$TaskRoot = git rev-parse --show-toplevel
if ($LASTEXITCODE -ne 0) { throw "请先进入本 Git 仓库" }
Set-Location -LiteralPath $TaskRoot
$TaskPython = "python" # 可替换为可用 Python 解释器的绝对路径
$RepoName = "Xymircai/Xycabin-Addins"
$ReleaseTag = "v1.1.9" # 处理 WordUpdater 时改为 v1.0.5
$env:PYTHONUTF8 = "1"
$env:PYTHONIOENCODING = "utf-8"
$env:PYTHONDONTWRITEBYTECODE = "1"
function Invoke-Checked {
    param([string]$Program, [string[]]$Arguments)
    & $Program @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Program 退出码 $LASTEXITCODE，停止后续步骤" }
}
Invoke-Checked -Program $TaskPython -Arguments @("--version")
Invoke-Checked -Program "git" -Arguments @("--version")
Invoke-Checked -Program "gh" -Arguments @("auth", "status", "--hostname", "github.com")
```

按上文准备固定发布者和 VSTO 依赖。证书缺失时用本机配套的 PFX 和口令导入，核对后继续正式签名。

### 按门禁清理冗余

只有明确要求清理时才执行，规则以 [B3 第 4 节](<C-04-Devlog/B3-Spec Coding.md#4-冗余文件清理>) 为准。范围为三个产品目录；`build`、旧日期、相同摘要或没有搜索到引用，都不能单独作为删除依据。

1. 先运行 `git status --short --branch`，记录版本、现有改动、各目录字节数和候选文件 SHA-256，并按必要输入、当前产物、有效证据、可删历史、未确认五类盘点。核对静态引用、动态加载、文档链接及恢复用途。
2. 将保留输入复制到独立临时目录，保持 `C-00-Shared`（含公开的 `signing.json`）、三个产品、`C-04-Devlog`、根目录检查器及必要 `lib` 的同级关系。排除旧 `build`、生成 EXE/HTML、字节码缓存和本机 PFX 与口令。用当前用户证书库中已配置的证书和私钥完成联合完整重建、签名、五载荷和独立后台验证。隔离失败时保留诊断，不删除原候选。
3. 将真实运行日志、隔离范围及返回码保存到网站 `build`，按 `file_inventory.py` 的格式生成本轮 `cleanup-review.json` 和 proof：绑定源指纹、候选逐文件摘要、用途与经验归并结论、成功日志及其摘要。不得复用旧路径的证明、伪造 `fixture-state`，也不要手填“成功”代替实际运行。
4. 执行下列盘点命令，逐项审阅 `remove`、`retain` 和字节数；仅对已确认项执行同一清单的应用命令。当前专项审阅入口只接受产品 `build` 下的候选，源码区域的缓存按保守规则保留。

```powershell
Invoke-Checked -Program $TaskPython -Arguments @("C-03-Website·Xycabin/src/tools/cleanup.py", "--dry-run")
$CleanupReport = "C-03-Website·Xycabin/build/cleanup-report.json"
$CleanupPlan = Get-Content -LiteralPath $CleanupReport -Raw -Encoding utf8 | ConvertFrom-Json
$CleanupPlan.remove | Select-Object path, files, bytes, reason | Format-Table -Wrap
$CleanupPlan.retain | Group-Object category | Select-Object Name, Count
# 只有上面的逐项审阅和隔离验证通过，才执行下一条。
Invoke-Checked -Program $TaskPython -Arguments @("C-03-Website·Xycabin/src/tools/cleanup.py", "--apply")
```

清单生成后，源输入或候选内容发生变化必须重新核验、盘点。程序会复核绝对路径、重解析点、引用和摘要；出现失败须保留报告，不能改用递归删除绕过。共享 PFX、口令、必要依赖、当前三件产物、实机证据及未完成恢复资料始终保留。移动到项目内其他目录不算释放空间。

清理完成后按受影响的项目执行重建。任务明确要求网站联合打包时，运行下面的 BAT 并选择 **2（完整验证）**。

```powershell
& ".\C-03-Website·Xycabin\AA-Program\一键重建并打包.bat"
if ($LASTEXITCODE -ne 0) { throw "联合重建或收尾验证失败，停止提交和发布" }
```

默认联合流程执行 19 个 G，完整模式中 Excel／Word 业务回归各一轮，G-23 只核对正式产物。开发机制自检单独运行 `python "C-03-Website·Xycabin/validate.py" --background --developer-checks`，输出 development-run-summary.json。三个 BAT 可追加 --verbose 查看详情。后台子进程默认无控制台且关闭标准输入；前台窗口切换仅记录于各运行目录的 focus-events.jsonl，记录不主动切换焦点。

核对 `cleanup-report.json` 的实际删除与失败状态，在 B1 交付审计区记录类别、路径、实际释放字节与保留原因。核对实际运行的构建摘要后按本次任务要求提交、推送或发布。

### 新增或调整功能

分类约束见 [B3 的 R-30](<C-04-Devlog/B3-Spec Coding.md#6-功能源码分类与代码索引>)，代码定位见 [B4-Code Index](<C-04-Devlog/B4-Code Index.md>)。

1. 在对应 AA-Program 配置器的 BUTTONS / EXTRA_TABS 定义菜单与稳定 ID。
2. 在 project.json 的 code_layout 为新增节点 ID 登记英文 PascalCase 目录名。目录由“选项卡→分组→菜单→末级功能”的真实 ID 路径推导，不能仅修改 features.directory 蒙混通过；显示名称或同层排序变化不要求移动源码。
3. 在 AC-Original Code 对应叶子实现真实回调和专属代码；父菜单目录只放本菜单图标接线。共用业务源码放在使用功能的最近公共父级 _Shared，跨产品代码集中在 C-00-Shared 并登记 source-manifest.json。
4. 同步 sources 编译清单和 features 的 directory、entry、implementation、tests。AC 中每份源码均须归属功能；加载框架和生成文件保留在白名单位置，新增业务实现不得写回 src/addin。基础设施白名单变更需同步检查器并评审。
5. 显式生成 B4，再运行只读门禁和正反例：

```powershell
Invoke-Checked -Program $TaskPython -Arguments @("C-00-Shared/feature_index.py", "--write")
Invoke-Checked -Program $TaskPython -Arguments @("C-00-Shared/feature_index.py")
Invoke-Checked -Program $TaskPython -Arguments @("C-00-Shared/feature_index.py", "--project-root", "C-01-ExcelIterate")
Invoke-Checked -Program $TaskPython -Arguments @("C-00-Shared/feature_index.py", "--self-test")
Invoke-Checked -Program $TaskPython -Arguments @("verify_devlog.py")
Invoke-Checked -Program $TaskPython -Arguments @("verify_shared.py")
```

核验 Word 时将 --project-root 换为 C-02-WordUpdater。独立产品只核对自身和 B4 对应章节；重写整份 B4 需要两个产品完整源码。构建只读检查，不代替开发者修目录或索引。R-30 在单项目 rebuild/build/validate、联合构建和验证、批处理调用链中强制执行，完整与增量模式均不跳过。

### 重建与验证

先固定源码和非审计文档，然后运行本次涉及的产品 BAT。Excel 核对 G-11／G-12，Word 核对 G-14／G-15。用户明确要求网站联合重建时，运行 XyCabin BAT 并选择「2. 完整验证」，核对 18 个构建关口和 G-23。

在 B1 的「最近十轮交付证据」节记录各入口的退出码、运行标识、日志与产物 SHA-256，并按十轮滚动窗口裁剪旧记录。构建期间保持业务输入固定。安装与前台 WPS 点击单列验收。

### 分批提交和推送

```powershell
git status --short
git diff --stat
# 按本轮实际修改选择路径，勿混入无关改动。
git add -- "C-00-Shared" "C-01-ExcelIterate" "C-02-WordUpdater" "C-03-Website·Xycabin" "C-04-Devlog" "verify_shared.py" "verify_devlog.py"
git diff --cached --check
git diff --cached --name-status
git diff --cached
git commit -m "feat(shared): 强制校验功能源码分类与索引" -m "说明原因、影响范围和本轮真实验证。"
git add -- "README.md"
git diff --cached --check
git diff --cached
git commit -m "docs: 完善分类门禁与 PowerShell 发布步骤"
git fetch origin
git log --oneline --left-right origin/main...main
# 远端有新增时保留既有历史并合并；有冲突先解决并重新验证。
git merge origin/main
git push origin main
$SourceCommit = git rev-parse HEAD
git status --short
git log --oneline -8
git ls-remote origin refs/heads/main
gh api "repos/$RepoName/commits/main" --jq '.sha[0:7] + " " + .commit.message'
```

最后两条用于确认远端指针已指向 `$SourceCommit`：`git ls-remote` 比对哈希，`gh api` 读取 GitHub 网页同源的数据，两者一致才说明他人能在网页看到本轮代码。

| 批次 | 典型范围 | 提交信息前缀 |
|---|---|---|
| 1 | 共享源码修复（`C-00-Shared`） | `fix(shared): …` |
| 2 | 单个产品的行为或界面修复 | `fix(excel): …` / `fix(word): …` |
| 3 | 生成文件时间戳（`*.g.cs`） | `chore(build): …` |
| 4 | 文档、代码索引与发布证据 | `docs: …` |

一个提交只承载一个语义单元；`*.g.cs` 的时间戳变化与真实修复分开提交，回溯时可排除噪声。每批提交前先 `git diff --cached` 复核范围。

任一步失败均停止，冲突和门禁未解决时不推送。提交信息采用“类型(可选范围): 摘要”，正文说明原因、影响和验证；原有未推送提交随 main 一并推送，不强推或改写历史。长期分支是 main，历史 restructure/20261019 分支不合入。

按路径与差异审阅暂存内容。构建目录、两个 EXE、生成 HTML、lib DLL 和本机签名材料留在本机。Git 推送源码和文档，Release 附件单独上传。

### 常见阻塞与处置

| 现象 | 原因 | 处置 |
|---|---|---|
| `TrackerProbe.exe` 无任何输出即以 `0xE0434352` 退出，事件日志报 `Exception.ToString()` 失败 | `project.json` 被保存为带 UTF-8 BOM；`DataContractJsonSerializer` 把 BOM 当正文抛 `XmlException` | 已在 `SourcePaths.ReadManifest` 剥离 BOM。新增清单读取点须同样处理，或把 `project.json` 保存为无 BOM |
| `Feature099Probe` 报 `actual preview button has text N …` | 新增或改动对话框后，控件超出默认尺寸，被 `AutoScroll` 区域裁出可视范围，探针采样到的文字像素为 0 | 调整 `DialogSizes.cs` 的默认尺寸或窗体行比例，使全部控件可见；不要为通过而放宽探针 |
| 日志出现 `[safe-delete][SAFE_DELETE_BULK_CONFIRM_REQUIRED]`，联合重建中断 | 当前执行环境拒绝了批量删除 | 保留失败日志，按 B3 的隔离验证、审阅清单与应用流程处理已确认候选；不得仅凭 `stage-*` 名称删除或绕过审批 |
| `git push` 长时间无响应，`api.github.com` TLS 超时 | 本机代理不可用 | 换用可用网络或修复代理后再推送；未推送前不要更换 Release 附件，避免源码与附件错位 |
| 保存窗口尺寸提示「其他窗口已修改设置」之外报「未保存」，日志含 `0x80070020`、`0x80070021`、`0x80070497` 或 `0x800700B7` | 杀毒实时扫描、索引服务或另一进程在替换瞬间持有 `DialogSizes.xml` | 加载项已按 50、100、200、400 毫秒重试五次；仍失败才保留原文件并提示未保存。关闭占用进程后重新保存即可，不要手工删除该 XML |

### 分产品发布

先确认 GitHub main 已显示 `$SourceCommit`，再按产品选择标签与安装包。两个版本共用同一份离线页，先核对内嵌的两个 EXE 与本地安装包逐字节一致。每个标签单独保存说明、备份和回下载结果。

```powershell
$Installer = switch ($ReleaseTag) {
    "v1.1.9" { "C-01-ExcelIterate/AA-Program/Excel_Iterate_Setup.exe" }
    "v1.0.5" { "C-02-WordUpdater/AA-Program/WordUpdater_Setup.exe" }
    default { throw "请先核对产品版本和附件映射" }
}
$ReleaseFiles = @($Installer, "C-03-Website·Xycabin/AA-Program/XyCabin.html")
$ReleaseAudit = Join-Path "C-03-Website·Xycabin/AD-Temporary Space/build/release-audit" ($ReleaseTag + "-" + (Get-Date -Format "yyyyMMdd-HHmmss"))
$ReleaseVerify = Join-Path $ReleaseAudit "downloaded"
New-Item -ItemType Directory -Path $ReleaseVerify -Force | Out-Null
$ReleaseFiles | ForEach-Object { Get-FileHash -LiteralPath $_ -Algorithm SHA256 }
```

新版本在各自审计目录的 `release-notes.md` 写明产品名、改动、源码提交链接、实际验证及两个附件的 SHA-256。用 `gh release create` 指定 `--target $SourceCommit`、`--draft` 与 `--notes-file`，上传对应的 `$ReleaseFiles`。发布前核对两份草稿的目标、文件名、大小和摘要。先发布 Word 并指定 `--latest=false`，再发布 Excel 并指定 `--latest`。保留旧版本。

若需替换已有附件，先用 `gh release view` 保存原始标题、正文和附件元数据，再用 `gh release download` 备份该标签全部文件并核对摘要。仅替换已确认的文件。部分上传失败时，按该标签的备份还原附件和原说明并重新核对。替换离线页时须同步复核两个版本。

每个版本发布后分别执行以下校验。

```powershell
Invoke-Checked -Program "gh" -Arguments @("release", "download", $ReleaseTag, "--repo", $RepoName, "--dir", $ReleaseVerify)
foreach ($ReleaseFile in $ReleaseFiles) {
    $DownloadedFile = Join-Path $ReleaseVerify (Split-Path -Leaf $ReleaseFile)
    $LocalDigest = (Get-FileHash -LiteralPath $ReleaseFile -Algorithm SHA256).Hash
    $RemoteDigest = (Get-FileHash -LiteralPath $DownloadedFile -Algorithm SHA256).Hash
    if ($LocalDigest -ne $RemoteDigest) { throw "附件校验失败 $ReleaseFile" }
}
```

### 回填发布证据

重下载核对通过后，在 B1「最近十轮交付证据」记录实现提交、三附件摘要和验收边界。审计区不参与内嵌正文，回填不需重建安装包。

```powershell
Invoke-Checked -Program $TaskPython -Arguments @("verify_devlog.py")
git add -- "C-04-Devlog/B1-Project-Files.md"
git diff --cached --check
git diff --cached
git commit -m "docs: 记录 GitHub 与 Release 发布验收"
git push origin main
git status --short
git rev-parse HEAD
git ls-remote origin refs/heads/main
gh release view $ReleaseTag --repo $RepoName
```

最终工作区应干净，本地 HEAD 与远端 main 一致，GitHub 网页可见开发文档和 README，三附件摘要与本地正式产物相同。审计提交可晚于构建源码提交；发布说明保留实际构建对应的实现提交号。

## 免责声明

本项目为个人开发作品，**与金山办公（WPS Office 的开发方）无隶属或背书关系**，亦非 WPS Office 官方组件。

加载项通过 VSTO 接口与宿主进程交互，会读取并修改当前文档内容。请在测试文档中先行验证，并自行承担使用风险。作者不对因使用本软件导致的数据丢失、文档损坏或业务中断承担责任。

## 许可证

本项目采用 [Mozilla Public License 2.0](LICENSE)（MPL-2.0）授权。

MPL-2.0 是**文件级** copyleft 许可证，其边界与常见许可证不同，使用前请留意：

- 允许商业使用、修改与再分发，也允许收费分发。
- 你修改过的**源文件**，在分发时必须继续以 MPL-2.0 公开。
- 但 MPL-2.0 不要求你新增的文件或与之组合的其他代码开源，可以与其他许可证（含专有）代码组合成一个更大的作品。
- 含明确的专利授权条款；不授予商标使用权。
- 本项目未声明「Incompatible With Secondary Licenses」，因此按 MPL-2.0 默认规则，可与 GPL-2.0 或更高版本进行二次组合。

源文件的许可声明以仓库根目录的 `LICENSE` 文件为准，未在每个文件头部逐一附加 Exhibit A 通知。若你希望在自己维护的分支中补全文件头，可参考 `LICENSE` 末尾的 Exhibit A 模板。

## 问题反馈

请通过本仓库的 Issues 提交缺陷报告或功能建议。提交时请说明 WPS Office 版本、Windows 版本，以及可复现的操作步骤。

PDF 工具适配 0.9.9.3：使用与已知问题 PDF-001 见 [统一使用说明](C-04-Devlog/A-UserGuide.md)，实现边界见 [共享开发经验](C-04-Devlog/B2-DevExperience.md)。PDF-001 待复现、未修复。
