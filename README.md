# xUnitHost

本项目用于帮助避免`powershell`、`bash`等shell工具去动态生成操作代码，绝大多数的动态生成的代码都可以被本项目的一个函数或一个fact取代。

基于 F# + .NET + xunit 的工具集合。本项目保存无交互的简单动作集合，这些动作是发出一个动作，等待结果返回的任务。

本套文档是**细节实现层**——代码规范与 API 参考，写代码时才看。**指挥层**入口见 [.workbuddy/memory/MEMORY.md](.workbuddy/memory/MEMORY.md) 与 [SKILL.md](.workbuddy/skills/host-collaboration/SKILL.md)；各软件的流程、技巧与 API 已合并进各自 README：[WordHost](WordHost/README.md)、[ExcelHost](ExcelHost/README.md)、[PowerPointHost](PowerPointHost/README.md)、[AcadHost](AcadHost/README.md)、[xUnitHost](xUnitHost/README.md)、[OsHost](OsHost/README.md)。

## 基本原理

xUnitHost 站在 F# + .NET + xunit 三个成熟生态上，借它们的现有特性驱动 Office、AutoCAD：

- **F# 强类型**：编译期抓 COM 参数/返回值错误，不用「运行一遍才知道语法错误」；代码结构化，不用字符串拼命令。
- **.NET / Task**：借完成通知（`let!`/`do!` 等到真实完成）与错误捕获（异常冒泡），配固定 STA、COM 互操作、进程管理。
- **xunit**：Fact 发现 / 运行 / `-method` 精准过滤、output 机制。

三者叠加，让本解决方案特别适合被编排层（大模型）调用——能看懂 Fact、能精准挑跑、能读 output 判断成败——从而避开 PowerShell 编程的弱项（动态类型、字符串拼命令、运行时才报错、无现成基础设施）。

留在项目里的 Fact 是可复用素材，但这是额外好处、不保证持久化，积累到一定程度会清理借鉴价值不高的代码。如果你的代码需要持久化，不要在这里持久化。

## 项目结构与代码地图

六个项目：

| 项目 | 目标框架 | 职责 |
|---|---|---|
| [`OsHost`](OsHost/README.md) | netstandard2.0 | STA、进程账本、窗口→PID、COM/ROT、时间、路径、文本读取、现场快照 `Identity`、XML 版无格式 HTML id 注入 |
| 三家 host（[`WordHost`](WordHost/README.md)/[`ExcelHost`](ExcelHost/README.md)/[`PowerPointHost`](PowerPointHost/README.md)） | netstandard2.0 | 各软件取实例、身份、收尾和专属实现 |
| [`AcadHost`](AcadHost/README.md) | netstandard2.0 / x64 | AutoCAD 合并项目：COM 挂回 + accoreconsole NETLOAD 插件，一份程序集两条链 |
| [`xUnitHost`](xUnitHost/README.md) | net10.0 Exe | 全部 Fact 同一 exe；引用了所有程序集，用fsharp自定义原子操作命令 |

旧 `AutoCADHost/` 与 `AcadMgdHost/` 目录已删除；源码分别并入 `AcadHost/InterOp/` 与 `AcadHost/AccoreConsole/`，`xUnitHost` 只引用 `AcadHost`。

- 不许私自新建项目；往现有项目加文件可以，要开新项目先问用户。
- 零 `<Compile Link>`／`..\`：`<Compile>` 只指本项目文件。
- `FSharp.AutoLisp` 是本机另一只仓库，用来初步验证大模型编写的autolisp代码的语法错误。
- 如果编写`.lsp`代码，写好并通过`FSharp.AutoLisp`验证后，统一存放在"C:\Application Data\GitHub\xp44mm\FSharp.AutoLisp\samples"中。

公共代码位置：

| 内容 | 位置 |
|---|---|
| 报告、认人、忙重试、复核副本交接 | `xUnitHost/Common.fs`：`Report` / `Doc` / `Busy` / `CopyHandoff` |
| Word/Excel 会话 | `xUnitHost/Session.fs` |
| 批量转换分派 | `xUnitHost/ConvertCore.fs` + `Convert.fs`；具体实现归各 host |
| STA、进程、窗口、COM、ROT、身份 | `OsHost` 对应源文件 |
| 未知编码文本 | `OsHost/TextFile.fs`，一律 `TextFile.decodeAllLinesAsync` |
| 无格式 HTML 补 id / head 工具引用、良构校验 | `OsHost/PlainHtmlIds.fs`：`System.Xml.Linq` / `XmlReader` 按 XML 解析（Python 版已清理） |
| 脚本闸门 | `xUnitHost/LispCheck.fs` |
| 挂回闸门 | `xUnitHost/AttachGateTest` / `ExcelAttachTest` / `AcadAttachTest` |
| 跨进程协作 | `xUnitHost/CollaborationTest` / `SecondProcessTest` |
| 外部无头进程 | `xUnitHost/DwgProbeHost` / `DwgProbeTest` |

## 挂回与身份（四家统一）

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Word | `WordHost.WordTask.GetApplicationAsync : int -> Task<Application>` | `WINWORD` |
| Excel | `ExcelHost.ExcelTask.GetApplicationAsync : int -> Task<Application>` | `EXCEL` |
| PowerPoint | `PowerPointHost.Host.GetApplication : int -> Result<Application,string>` | `POWERPNT` |
| AutoCAD | `InterOp.AutoCADTask.GetApplicationAsync : int -> Task<IAcadApplication>`（`AcadHost.dll`） | `acad` |

挂回统一：前置 PID 闸门 → 固定 STA → ROT 现成实例 → 硬核 PID；不新建、不 Quit、不 kill。取/建实例用各家 `GetOrCreate*`（已在固定 STA 内就用 `getOrCreateOnSta` 等同步版，不要自己 `Com.create`）。挂回只认 PID，ROT 名只作佐证。

## 各项目 README 索引

| 项目 | 文档 | 主要内容 |
|---|---|---|
| `OsHost` | [OsHost/README.md](OsHost/README.md) | STA、进程、ROT、路径、文本读取、COM 坑位 |
| `WordHost` | [WordHost/README.md](WordHost/README.md) | Word 挂回、读写与转换 API |
| `ExcelHost` | [ExcelHost/README.md](ExcelHost/README.md) | Excel 挂回、批量工作台、XLL 自检 |
| `PowerPointHost` | [PowerPointHost/README.md](PowerPointHost/README.md) | PowerPoint 挂回与转换 API |
| `AcadHost` | [AcadHost/README.md](AcadHost/README.md) | AutoCAD 合并项目：挂回、命令/LISP 等待入口、accoreconsole 插件、NETLOAD 部署约定 |
| `xUnitHost` | [xUnitHost/README.md](xUnitHost/README.md) | 编译运行、Fact 规范、会话层、公共模式与坑位 |
