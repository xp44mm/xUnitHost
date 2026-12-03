# xUnitHost

本项目用于让`powershell`、`bash`等shell工具去动态生成操作代码，绝大多数的动态生成的代码都可以被本项目的一个函数或一个fact取代。

基于 F# + .NET + xunit 的工具集合。本项目保存无交互的简单动作集合，这些动作是发出一个动作，等待结果返回的任务。

本文件是**入口与指挥层**：先按「先读哪一份」找到目标文档，再读「最佳实践」和「汇报」两条通用规则。代码规范、API、编译运行散在各项目 README。

## 先读哪一份

| 任务 | 必读 | 关键章节 |
|---|---|---|
| Word / DOC / DOCX / DOCM | [wordhost.md](WordTest/wordhost.md) | 七阶段流程、无格式 HTML 契约、COM 与 F# 坑位、API |
| Excel / XLS / XLSX / XLSM / XLL | [excelhost.md](ExcelTest/excelhost.md) | 四段流程、批量工作台、公式与 XLL、静默接管、转换 |
| Excel 的 Fact（挂回 / 批量交接 / 字段表） | [ExcelTest/README.md](ExcelTest/README.md) | 跑法、Fact 清单、交接文件、坑位 |
| Word 的 Fact（会话层 / 协作 / 挂回闸门） | [WordTest/README.md](WordTest/README.md) | 地址与指纹、跨进程、PID 闸门、ROT 前缀 |
| PowerPoint 的 Fact（挂回闸门 / ROT 前缀） | [PowerPointTest/README.md](PowerPointTest/README.md) | 同步 `Result` 闸门、`!PowerPointVSTO.Instance.` 前缀 |
| 转换的 Fact（.doc/.xls/.ppt 转新格式） | [ConvertTest/README.md](ConvertTest/README.md) | 批量分派、原件保护、三家安全开关 |
| AutoCAD 的 Fact（挂回 / 真机小步） | [AcadTest/README.md](AcadTest/README.md) | 命令与 LISP 通道、Xh* 清单 |
| PowerPoint / PPT / PPTX / PPTM | [powerpointhost.md](PowerPointTest/powerpointhost.md) | 挂回（同步 `Result`）、COM 差异、PPT 升级 |
| AutoCAD / DWG / LISP | [acadhost.md](AcadTest/acadhost.md) | 五步流程、命令与 LISP 判据、XData、P&ID、ISO、NETLOAD |
| accoreconsole 插件（NETLOAD 进 accoreconsole） | [accoreconsole.md](AccoreConsoleTest/accoreconsole.md) | 插件边界、`XH_*` 命令、NETLOAD 口径、坑位 |
| accoreconsole 的 Fact（外部驱动 / 守卫 / 冒烟） | [AccoreConsoleTest/README.md](AccoreConsoleTest/README.md) | Fact 清单、起进程/发脚本/读报告、合规判据 |
| 通用执行规范 | [docs/xunit-execution-steps.md](docs/xunit-execution-steps.md) | Fact 拆分、交接落盘、改前备份、开关单列、报告格式 |
| 写 Fact / 编译运行 | [docs/writing-facts.md](docs/writing-facts.md) | 代码规范、报告与断言、闸门、COM 坑位、通用模式 |
| 平台层 | [oshost.md](OsTest/oshost.md) | STA、进程账本、窗口→PID、ROT、文本读取 |
| 无格式 HTML 底座 | `HtmlHost/` 源码｜[HtmlTest/README.md](HtmlTest/README.md) | 解析与写回、清洗、id 注入、结构计数、转换副本 |
| HTML 三个用途 | [HtmlTest/htmlhost.md](HtmlTest/htmlhost.md) | 改一份成另一份、转 docx 前预处理、外部 HTML 清格式（各一条步骤） |
| Word → 无格式 HTML | [HtmlTest/docx-to-html.md](HtmlTest/docx-to-html.md) | 转换命令、契约细则、XML 校验 |
| 无格式 HTML → Word | [HtmlTest/html-to-docx.md](HtmlTest/html-to-docx.md) | 直出收尾、内联型段落写作规矩 |
| 任务编排与记忆索引 | [.workbuddy/memory/MEMORY.md](.workbuddy/memory/MEMORY.md) | 长期笔记与文档路由 |

各专项文档（Host / 插件口径与专题规范）已归入对应 Test 项目；Host 项目只留源码。

跨软件任务只读实际涉及的几份，不预读其他软件。

## 最佳实践

「饿汉式打开、懒汉式关闭」执行任务挂回已经打开的实例/文件，避免频繁开关。

1. 饿汉式打开：感觉可能用到就立刻打开，比如你感觉要用 excel，立刻挂回/打开 excel，在获得相关 excel 文件名后，立刻挂回/打开这个文件。
2. 读写（可多轮，对象一直在内存），不负责打开或关闭，你不要在代码中有处理文件没有打开的异常捕获，直接抛出异常给大模型，让大模型去重新回到第 1 步。
3. 懒汉式关闭：默认不关，只有确实需要时才关（如人类明确指示、打开文件太多、内存紧张等）；类似 GC 的延迟回收，不到确实需要不动手，触发者是编排层（人类/人工智能判断），不是运行时自动。

解读：

- **两端是标准函数，中间是自定义 Fact**：启动/挂回、打开、存盘是固定套路，封成标准函数直接调（具体 API 见各项目 README）；关闭不设默认收尾，只有确实需要时才调收摊函数。中间的访问函数随任务变化，要不断写新的 Fact。
- **启动和操作不放在同一个 Fact**：落单的进程/文件才好追踪；操作 Fact 只读写，崩了不牵连开关，重跑安全。
- **交接活现场，默认不收摊**：启动 Fact 交回 PID + 启动时间 + 文件全名，下一步凭它回来续接；借用的实例/文件一个字不动，自己起的也默认留着交差，只有确实需要时才关。
- **交接要能落盘**：状态写成 `%TEMP%` 里的小状态文件（PID、启动毫秒、归属、路径），跨进程也能接；回来时核 PID 与启动时间，对不上就拒接，不猜、不新建。
- **读写段不碰进程、不开关文件**；只在内存里反复读写。省资源靠收窄操作范围、用副本隔离，不靠关掉已完成的本；已开的留着，只有确实需要时才关。
- **四家同口径**：Word、Excel、PowerPoint、AutoCAD 都遵守这个规律。
- 报告写明本 Fact 是哪一段、交接给下一步什么，并提示下一步的 `-method` 关键字。

## 汇报

1. **做了什么**：一句话说清最终目的。
2. **结果**：贴相关 Fact 的 output，去掉 `[OUTPUT]` 和测试类名，不只说成功。
3. **留下的代码**：文件与 Fact 名，说明可重跑。
4. **现场干净**：只列本次相关进程；自己起的实例默认留着交差、如实列出，用户原有进程不算残留，确认没有意外泄漏的进程。

## 基本原理

xUnitHost 站在 F# + .NET + xunit 三个成熟生态上，借它们的现有特性驱动 Office、AutoCAD：

- **F# 强类型**：编译期抓 COM 参数/返回值错误，不用「运行一遍才知道语法错误」；代码结构化，不用字符串拼命令。
- **.NET / Task**：借完成通知（`let!`/`do!` 等到真实完成）与错误捕获（异常冒泡），配固定 STA、COM 互操作、进程管理。
- **xunit**：Fact 发现 / 运行 / `-method` 精准过滤、output 机制。

三者叠加，让本解决方案特别适合被编排层（大模型）调用——能看懂 Fact、能精准挑跑、能读 output 判断成败——从而避开 PowerShell 编程的弱项（动态类型、字符串拼命令、运行时才报错、无现成基础设施）。

留在项目里的 Fact 是可复用素材，但这是额外好处、不保证持久化，积累到一定程度会清理借鉴价值不高的代码。如果你的代码需要持久化，不要在这里持久化。

## 项目结构与代码地图

十五个项目：

| 项目 | 目标框架 | 职责 |
|---|---|---|
| [`OsHost`](OsTest/oshost.md) | netstandard2.0 | STA、进程账本、窗口→PID、COM/ROT、时间、路径、文本读取、现场快照 `Identity` |
| `HtmlHost` | netstandard2.0 | 只碰 HTML：XML 解析与写回（BOM+CRLF）、残渣清洗、块级 id 注入、结构计数、转换副本；附带浏览器预览样式 `word.css` |
| 三家 host（[`WordHost`](WordTest/wordhost.md)/[`ExcelHost`](ExcelTest/excelhost.md)/[`PowerPointHost`](PowerPointTest/powerpointhost.md)） | netstandard2.0 | 各软件取实例、身份、收尾和专属实现 |
| [`AcadHost`](AcadTest/acadhost.md) | netstandard2.0 / x64 | AutoCAD 的 COM 挂回（InterOp）。accoreconsole 插件已独立成 `AccoreConsole` |
| [`AccoreConsole`](AccoreConsoleTest/accoreconsole.md) | netstandard2.0 / x64 | accoreconsole 的 NETLOAD 插件：只引 acdbmgd/accoremgd，命令 `XH_*`、Xdata、块属性、表行块 |
| [`AccoreConsoleTest`](AccoreConsoleTest/README.md) | net10.0 Exe | accoreconsole 一条线的 Fact：外部驱动读图、插件合规守卫、NETLOAD 冒烟、LISP 闸门 |
| [`OsTest`](OsTest/README.md) | net10.0 Exe | 平台层 Fact：STA 单例、ROT 前缀、文本解码 |
| [`HtmlTest`](HtmlTest/README.md) | net10.0 Exe | HTML 一条线的 Fact：id 注入、残渣清洗、空元素展开 |
| [`WordTest`](WordTest/README.md) | net10.0 Exe | Word 会话层与协作 Fact、Word 挂回闸门、ROT 前缀 |
| [`PowerPointTest`](PowerPointTest/README.md) | net10.0 Exe | PowerPoint 挂回闸门、`!PowerPointVSTO.Instance.` 前缀 |
| [`ExcelTest`](ExcelTest/README.md) | net10.0 Exe | Excel 一条线的 Fact：挂回闸门、批量交接范例、字段表任务 |
| [`ConvertTest`](ConvertTest/README.md) | net10.0 Exe | 批量转换：`.doc`/`.xls`/`.ppt` 转新格式、原件保护、三家安全开关 |
| [`AcadTest`](AcadTest/README.md) | net10.0 Exe | acad.exe 一条线的 Fact：COM 挂回、`Xh*` 真机小步 |

旧 `AutoCADHost/` 与 `AcadMgdHost/` 目录已删除；`InterOp` 源码在 `AcadHost/` 根目录，accoreconsole 插件源码在 `AccoreConsole/`。

原 `xUnitHost` 一个 exe 装全部 Fact，已按软件拆成 `OsTest` / `HtmlTest` / `WordTest` / `PowerPointTest` / `ExcelTest` / `ConvertTest` / `AcadTest` / `AccoreConsoleTest` 八个 Test 项目，`xUnitHost` 项目删除；通用规范与执行步骤留在 [`docs/`](docs/)。每个 Test 项目自带 `GuardedFact.fs`、精简 `Common.fs`、`xunit.runner.json`（同源副本，改一处按需同步）。

- 不许私自新建项目；往现有项目加文件可以，要开新项目先问用户。
- 零 `<Compile Link>`／`..\`：`<Compile>` 只指本项目文件。
- `FSharp.AutoLisp` 是本机另一只仓库，用来初步验证大模型编写的autolisp代码的语法错误。
- 如果编写`.lsp`代码，写好并通过`FSharp.AutoLisp`验证后，统一存放在"C:\Application Data\GitHub\xp44mm\FSharp.AutoLisp\samples"中。

公共代码位置：

| 内容 | 位置 |
|---|---|
| 报告 / 认人 / 复核副本交接 | 各 Test 项目 `Common.fs`（同源副本）：`Report` / `Doc` / `CopyHandoff` |
| Word/Excel 会话 | `WordTest/Session.fs` |
| 批量转换分派 | `ConvertTest/ConvertCore.fs` + `Convert.fs`；具体实现归各 host |
| STA、进程、窗口、COM、ROT、身份 | `OsHost` 对应源文件 |
| 未知编码文本 | `OsHost/TextFile.fs`，一律 `TextFile.decodeAllLinesAsync` |
| 无格式 HTML 补 id / head 工具引用 | `HtmlHost/PlainHtmlIds.fs`：`System.Xml.Linq` 按 XML 解析（Python 版已清理） |
| 脚本闸门 | `AcadTest/LispCheck.fs`（COM 侧）/ `AccoreConsoleTest/LispCheck.fs`（无头侧，同源两份，改一处要同步） |
| 挂回闸门 | `WordTest/AttachGateTest`（Word）/ `PowerPointTest/AttachGateTest`（PPT）/ `AcadTest/AcadAttachTest` / `ExcelTest/ExcelAttachTest` |
| 跨进程协作 | `WordTest/CollaborationTest` / `SecondProcessTest` |
| 外部无头进程 | `AccoreConsoleTest/DwgProbeHost` / `DwgProbeTest`（起 accoreconsole、发脚本、读报告） |
| 跑 Fact 的编排（编译 → 跑 → 对比现场） | `OsHost/FactRunner.fs` |

## 挂回与身份（四家统一）

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Word | `WordHost.WordTask.GetApplicationAsync : int -> Task<Application>` | `WINWORD` |
| Excel | `ExcelHost.ExcelTask.GetApplicationAsync : int -> Task<Application>` | `EXCEL` |
| PowerPoint | `PowerPointHost.Host.GetApplication : int -> Result<Application,string>` | `POWERPNT` |
| AutoCAD | `InterOp.AutoCADTask.GetApplicationAsync : int -> Task<IAcadApplication>`（`AcadHost.dll`） | `acad` |

挂回统一：前置 PID 闸门 → 固定 STA → ROT 现成实例 → 硬核 PID；不新建、不 Quit、不 kill。取/建实例用各家 `GetOrCreate*`（已在固定 STA 内就用 `getOrCreateOnSta` 等同步版，不要自己 `Com.create`）。挂回只认 PID，ROT 名只作佐证。
