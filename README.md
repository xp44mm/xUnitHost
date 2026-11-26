# xUnitHost

基于 F# + .NET + xunit 的工具集合。本项目保存无交互的简单动作集合，这些动作是发出一个动作，等待结果返回的任务。

本文档是**细节实现层**——代码规范与 API 参考，写代码时才看。**指挥层**（任务编排、执行流程、软件操作经验、饿汉式打开懒汉式关闭策略）在 `.workbuddy/memory/` 与 `.workbuddy/skills/office-host-collaboration/`。

## 基本原理

xUnitHost 站在 F# + .NET + xunit 三个成熟生态上，借它们的现有特性驱动 Office / AutoCAD：

- **F# 强类型**：编译期抓 COM 参数/返回值错误，不用「运行一遍才知道语法错误」；代码结构化，不用字符串拼命令。
- **.NET / Task**：借完成通知（`let!`/`do!` 等到真实完成）与错误捕获（异常冒泡），配固定 STA、COM 互操作、进程管理。
- **xunit**：Fact 发现 / 运行 / `-method` 精准过滤、output 机制。

三者叠加，让本解决方案特别适合被编排层（大模型）调用——能看懂 Fact、能精准挑跑、能读 output 判断成败——从而避开 PowerShell 编程的弱项（动态类型、字符串拼命令、运行时才报错、无现成基础设施）。

留在项目里的 Fact 是可复用素材，但这是额外好处、不保证持久化，积累到一定程度会清理借鉴价值不高的代码。如果你的代码需要持久化，不要在这里持久化。

## 项目结构与代码地图

七个项目：

| 项目 | 目标框架 | 职责 |
|---|---|---|
| `OsHost` | netstandard2.0 | STA、进程账本、窗口→PID、COM/ROT、时间、路径、文本读取、现场快照 `Identity` |
| 四家 host（`WordHost`/`ExcelHost`/`PowerPointHost`/`AutoCADHost`） | netstandard2.0 | 各软件取实例、身份、收尾和专属实现 |
| `AcadMgdHost` | netstandard2.0 / x64 | accoreconsole 插件 |
| `xUnitHost` | net10.0 Exe | 全部 Fact 同一 exe；引用了所有程序集，用fsharp自定义原子操作命令 |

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
| 脚本闸门 | `xUnitHost/LispCheck.fs` |
| 挂回闸门 | `xUnitHost/AttachGateTest` / `ExcelAttachTest` / `AcadAttachTest` |
| 跨进程协作 | `xUnitHost/CollaborationTest` / `SecondProcessTest` |
| 外部无头进程 | `xUnitHost/DwgProbeHost` / `DwgProbeTest` |

## 代码规范

### Fact 与 task

- Fact 直接返回 `Task`：`member this.``中文一句话``() : Task = task { … }`。
- 类型用 class，构造函数注入 `ITestOutputHelper`；不要模块级 `let` Fact。
- 一律 `task {}` + `let!`／`do!`，禁 `let _ =`（fire-and-forget）。
- 访问代码优先 `*Async` 入口，用 `let!`／`do!` 串接。
- 同步入口排进固定 STA：`let! x = STA.runAsync(fun () -> …).Unwrap()`。
- 不在 STA 内用阻塞等待；不用 `.GetAwaiter().GetResult()` 给异步 Fact 收尾。

### Task 机制：用足两样、不用第三样

- 借**完成通知**（`let!`/`do!` 等到真实完成信号，如 EndCommand / EndOpen / EndLisp）与**错误捕获**（异常经 `Task` 冒泡、被 xunit 记进 output 交给编排层，不在 Fact 内吞掉）驱动。
- 不用取消机制：Fact 只「发 → 等 → 取」，不中途取消。

### STA

- `OsHost.STA` 全大写：`STA.run` / `STA.runAsync` / `STA.here`。
- 所有 COM 调用排在同一个固定 STA；临时 STA 退出后没人给长期 RCW 泵消息。
- RCW 取回后不等于可跨线程任意使用，await 后每步仍包 `STA.run`／`STA.runAsync`。
- `STA.fsi` 必须顶层 module + 列 0 的 val。

### 报告与断言

- `output` 既是调试、亦是交付报告，必须带 `-showLiveOutput`。
- `Report.title` 标题 → `Report.line`／`line2` 真实事实 → `Report.conclusion`；一行一个真实值：PID、全名、地址、改前值、读回值、保存时间、报错原文。
- 断言 `Should.equal 期望 实际`，放在报告行之间；失败时现场已留下。
- 时间用 `Report.clock`，别各写一套。

### 闸门

- 全局 `GuardedFact`（`xUnitHost/GuardedFact.fs`）：未设 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip，防误跑有副作用的真机代码。
- 真机闸门：`XUNITHOST_ACAD_PID`、`XUNITHOST_EXCEL_PID`、`XUNITHOST_WORD_PID`、`XUNITHOST_DWG` 等；没设就 Skip，不猜路径、不新建替代现场。
- 从零起实例用 `requireClean`；环境不干净就 Skip，不报红、不关用户程序。

### 文本与编码

- 源文件统一 UTF-8 BOM + CRLF；特殊脚本例外在对应软件文档明确记录。
- 在打开读取文本文件未知编码时，可以使用专门的 `OsHost.TextFile.decodeAllLinesAsync`，不必自己亲力亲为。
- 递归扫跳过 `.` 开头／`.idx_cache`／`~$`。

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

XUNITHOST_RUN_FACTS=1 xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*关键字*" -noColor -showLiveOutput
```

- xunit v3 直接跑 exe，不能 `dotnet test`；测试串行，不并行抢实例。
- 只单跑相关 Fact，不默认全量（`-a`）。
- `-m` 已废弃：报 unknown option 却可能退出 0，不能当通过；过滤用 `-method`。
- `-showLiveOutput` 不能省，否则 xunit 收走 output，只剩 Summary。
- 便捷脚本：`bash .workbuddy/skills/office-host-collaboration/scripts/run-facts.sh -m "*关键字*"`（脚本自己的 `-m` 会转成 exe 的 `-method`）。

## 标准函数与 API

### Word/Excel 会话层（`xUnitHost/Session.fs`）

```fsharp
val openSession : Kind -> Session
val exec         : Session -> (App -> 'T) -> Result<'T * Session,string>
val execWord     : Session -> (Word.Application -> 'T) -> Result<'T * Session,string>
val execExcel    : Session -> (Excel.Application -> 'T) -> Result<'T * Session,string>
val execByAddress: string -> (App -> 'T) -> Result<'T * Session,string>
val resolve      : string -> Result<Session,string>
val resolveWith  : Drift -> string -> Result<Session,string>
val findByAddress: string -> Session option
val close         : Session -> unit
val closeByAddress: string -> Result<unit,string>
val describe      : Session -> string
val execOnce      : Kind -> (App -> unit) -> Result<unit,string>
val execOnceQuery : Kind -> (App -> 'T) -> Result<'T,string>
```

```fsharp
type Kind = Word | Excel
type App = WordApp of Word.Application | ExcelApp of Excel.Application

type Session =
    { Address: string
      Kind: Kind
      App: App
      Owned: bool
      Pids: Set<int>
      Stamp: Stamp
      Drift: string list }

type Stamp = OsHost.Identity =
    { Pid: int; StartedMs: int64; DocPath: string option; SavedMs: int64; Dirty: bool }

type Fingerprint = { Pid: int; StartedMs: int64; SavedMs: int64; PathHash: string }

[<RequireQualifiedAccess>]
type Drift = Strict | Lenient
```

- PowerPoint 和 AutoCAD 不在此会话层；不要找 `Kind.AutoCAD` 或 `execAcad`。
- `openSession` = 首次进入（对外签约，本机没有才起、记归属）；`resolve` = 按地址回来（只接现成实例，绝不新建）。两条路不能混。

### 地址与指纹

```text
<种类>:<pid>:<进程启动毫秒>:<最后保存毫秒>:<路径指纹>:<归属>
word:9232:1793863068197:1793863070426:790cb57f:w
```

| 字段 | 含义 |
|---|---|
| 种类 | 当前会话为 `word` / `excel` |
| pid | 进程号；0 表示判不出，严格核对时不能伪造身份 |
| 进程启动毫秒 | 防 PID 复用 |
| 最后保存毫秒 | 锚定文档磁盘 `LastWriteTimeUtc`；0 = 尚未保存 |
| 路径指纹 | 绝对路径小写后 SHA256 前 4 字节；`-` = 无路径 |
| 归属 | `w` = 本次起；`u` = 用户原有 |

- 每步执行后重拍快照，使用返回的新地址。
- 严格核对不过就拒；宽松模式只认 PID + 启动时间，漂移写入 `Session.Drift`。
- `resolve` 只接现成实例；`close` 只关自己起的（`Owned=true`），用户的手原样留着——仅在确实需要收尾时才调。

### OsHost

```fsharp
OsHost.STA.run     : (unit -> 'T) -> 'T   // 固定长活 STA
OsHost.STA.runAsync: (unit -> 'T) -> Task<'T> // 若 'T 本身是 Task<_>，调用方再 .Unwrap()
OsHost.STA.here    : (unit -> 'T) -> 'T   // 短活；临时 STA 不用于长期持有 RCW

OsHost.Process.ids       : string -> Set<int>
OsHost.Process.startedMs : int -> int64 option
OsHost.Process.waitGone  : string -> Set<int> -> int -> Set<int>
OsHost.Process.kill      : Set<int> -> unit
OsHost.Process.shutdown  : string -> int -> Set<int> -> (unit -> unit) -> string option

OsHost.Win32.root       : nativeint -> nativeint
OsHost.Win32.pidOfWindow: nativeint -> int option
OsHost.Clock.unixMs : DateTime -> int64
OsHost.Clock.show   : int64 -> string
OsHost.Paths.canonical : string -> string option
OsHost.Paths.savedMs   : string option -> int64

OsHost.Com.running       : string list -> obj option
OsHost.Com.create        : string list -> obj
OsHost.Com.runningEntries: unit -> (string * obj) list
OsHost.Rot.parse : string -> (string * int) option
OsHost.Rot.build : string -> int -> string option
OsHost.Errors.explain : exn -> string
```

`Rot.parse`／`build` 只做纯字符串处理，不认识具体软件前缀；前缀和身份核对归各 host。

### 文本读取（`OsHost/TextFile.fs`）

```fsharp
OsHost.TextFile.decodeAllLinesAsync : string -> Task<string * string[]>
OsHost.TextFile.decodeAllTextAsync  : string -> Task<string * string>
OsHost.TextFile.decodeAllLines      : byte[] -> string * string[]
OsHost.lines / OsHost.dec           : string -> Task<string * string[]>
```

- 编码顺序：BOM → ASCII → UTF-8 / GBK 严格试解码；两者都过且文本不同报 `utf-8|gbk`。
- BOM 会剥掉；`\r\n` / `\n` / `\r` 都切，末尾换行不多一个空行。

### 挂回与身份（四家统一）

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Word | `WordHost.WordTask.GetApplicationAsync : int -> Task<Application>` | `WINWORD` |
| Excel | `ExcelHost.ExcelTask.GetApplicationAsync : int -> Task<Application>` | `EXCEL` |
| PowerPoint | `PowerPointHost.Host.GetApplication : int -> Result<Application,string>` | `POWERPNT` |
| AutoCAD | `AutoCADHost.AutoCADTask.GetApplicationAsync : int -> Task<IAcadApplication>` | `acad` |

挂回统一：前置 PID 闸门 → 固定 STA → ROT 现成实例 → 硬核 PID；不新建、不 Quit、不 kill。取/建实例用各家 `GetOrCreate*`（已在固定 STA 内就用 `getOrCreateOnSta` 等同步版，不要自己 `Com.create`）。挂回只认 PID，ROT 名只作佐证。

### Excel（`ExcelHost/ExcelTask.fs` + `BookIO.fs`）

```fsharp
// 挂回 / 起
ExcelTask.GetApplicationAsync        : int -> Task<Application>   // 按 PID 挂回，不新建不 Quit
ExcelTask.GetOrCreateApplicationAsync: unit -> Task<Application> // 有就复用，没有才 /x 起
ExcelTask.getOrCreateOnSta           : unit -> Application        // 已在固定 STA 内用

// 批量工作台（四种入场）
ExcelTask.BeginBatchAsync (StartOwn | BorrowRunning pid? | AlreadyOpen pid | Resume(pid, startedMs, owned, alertsBefore)) : Task<BatchSession>
ExcelTask.OpenBatchBookAsync    : BatchSession -> string -> Task<BatchBook>      // 打开，已开就认领
ExcelTask.FindOpenBatchBookAsync: BatchSession -> string -> Task<BatchBook>      // 只找已开，绝不 Open
ExcelTask.EnsureXllAsync        : BatchSession -> Task<bool>                     // area(2,3)=6 自检
ExcelTask.WriteCellsAsync       : BatchBook -> WriteCommand list -> Task<WriteReceipt list>
ExcelTask.ReadCellsAsync        : BatchBook -> (string*string) list -> Task<CellEntry list>
ExcelTask.SaveBatchBookAsync    : BatchBook -> Task<unit>
ExcelTask.CloseBatchBookAsync   : BatchBook -> bool -> Task<unit>   // 守归属；收摊抓手，默认不调
ExcelTask.FinishBatchAsync      : BatchSession -> Task<BatchFinish> // 按归属收尾；默认不调

// 一次性工具
ExcelTask.ReadBookAsync          : string -> Task<BookSnapshot>                       // 读整本快照
ExcelTask.RestoreExcelAsync      : unit -> Task<RestoreResult>                        // 关所有 Excel → /x 重起 → 自检
ExcelTask.BatchWriteAndReadAsync : string -> WriteCommand list -> Task<BatchWriteResult>
```

- 自起 Excel 必须走正常 `EXCEL.EXE /x`（`Host.LaunchNewOnSta`），不能 `Com.create`：`/automation` 实例里 ExcelDNA XLL 虽 `Installed=true`，但 `Evaluate("area(2,3)")` 返回 `#NAME?`。
- `BookIO`：`openBook` / `closeBook` / `bookPrint` / `hasVba` / `readPrint` / `detectMacro` / `stageFor` / `cleanupStage`。
- `XlsUpgrade`：无宏 `.xls → .xlsx`，有宏 → `.xlsm`；`XlsUpgrade.route : bool -> Route`、`convert`。

### Word（`WordHost/WordTask.fs` + `DocIO.fs`）

```fsharp
WordTask.GetApplicationAsync   : int -> Task<Application>  // 按 PID 挂回
WordHost.Host.GetOrCreateApplication  : unit -> Application
WordHost.Host.TryGetRunningApplication: unit -> Application option
WordHost.Host.exec / execQuery / QuitWithoutSaving
WordHost.DocIO.openDoc / closeDoc / saveDocAs / normalize / bodyText / hasVba / readText / detectMacro
WordHost.DocUpgrade.convert   // .doc → .docx（默认，宏不保留；XUNITHOST_DOC_KEEP_MACRO=1 才走 .docm）
```

### PowerPoint（`PowerPointHost/Host.fs` + `PptIO.fs`）

```fsharp
PowerPointHost.Host.GetApplication : int -> Result<Application,string>  // 同步返回 Result
PowerPointHost.Host.exec / execQuery / CloseAllPresentations / QuitWithoutSaving
PowerPointHost.PptIO.openPpt / closePpt / savePptAs / normalize / slidePrint / hasVba / readPrint / detectMacro
PowerPointHost.PptUpgrade.pptUpgrade  // .ppt → .pptx（24）/ .pptm（25）
```

### AutoCAD（`AutoCADHost/AutoCADTask.fs`）

```fsharp
GetApplicationAsync : int -> Task<IAcadApplication>   // 按 PID 挂回
findOpenDoc      : IAcadApplication -> string -> IAcadDocument  // 只找已开，绝不打开；找不到抛异常
sendCommandAsync : EventPair.Options -> IAcadDocument -> string -> Task<string>     // EndCommand
commandAsync     : EventPair.Options -> IAcadApplication -> (unit->unit) -> Task<string>
openDrawingAsync / openDrawingFileAsync : EventPair.Options -> ...                  // EndOpen
modalAsync       : EventPair.Options -> IAcadApplication -> Task<unit>              // EndModal
runLispAsync / sendLispAndWaitAsync / runLispFileAsync                              // EndLisp
sendLispAsync / loadLispAsync                                                       // 只交出去，不等
addDrawingAsync / closeDrawingAsync                                                 // Documents.Add / Close
```

- `EventPair.defaults`：认 Begin、30 秒、不取消；改超时用 record update。
- `SendCommand` 返回只代表交出去；内置命令等 `EndCommand`，整段 LISP 等 `EndLisp`；`EndLisp` 只代表求值结束，不代表成功。

### 批量转换公共层

```fsharp
// ConvertCore.fs：纯数据 + 路径
Paths.scan             : string -> Item list  // .doc/.xls；跳点目录、缓存和 ~$
Paths.targetOf         : string -> string
Paths.existingTargetOf : string -> string

// Convert.fs：组装、分派、核对
Convert.all           : Item list -> Outcome list
Convert.words / books : Item list -> Outcome list
Convert.readWordText  : string -> Result<string,string>
Convert.readBookPrint : string -> Result<string,string>
Convert.canDelete     : Outcome -> bool
```

- host 只回传 `(目标, 状态, 详情)`，不依赖测试项目 `Outcome`。

## COM 互操作与代码坑位

### 测试框架

- xunit v3 不能 `dotnet test`，直接跑 `xUnitHost/bin/Debug/net10.0/xUnitHost.exe`。
- 并行必须靠 `xUnitHost/xunit.runner.json` 的 `parallelizeTestCollections: false` 并复制到输出目录；仅程序集特性可能无效。
- xunit v3 对 string 的 `Assert.NotEqual(a,b)` 可能有 `'T` vs `'T seq` 二义性，用 `Assert.True(a <> b)`。

### COM 与 STA

- RCW 按 IUnknown 身份缓存；同一指针可能返回同一 RCW。随手 `FinalReleaseComObject` 可能把会话地址簿持有的对象一起拆掉。
- netstandard2.0 没有部分 `Marshal.GetActiveObject` / `Type.GetTypeFromProgID` API，项目用 ole32／oleaut32 P/Invoke。
- ROT 的 `Register` 是服务端能力；客户端不要拿别人的代理登记。Office 已登记时只取现成对象。
- 多实例时枚举 ROT 或 `GetActiveObject` 容易认错；挂回必须核 PID，对不上拒绝。
- `GetApplicationAsync` 只负责取对象；之后每一步 RCW 读写仍包 `STA.run` / `STA.runAsync`。
- 只碰自己起的进程：起实例前后扫同名进程，差集才是本次所有；用户原有实例不动。

### 地址与指纹

- 每步用新地址；保存后保存毫秒和路径指纹可能变，旧地址被拒是正常保护。
- 被拒时用错误信息给出的新地址，不自拼、不硬塞旧地址。
- 按地址回来只接现成实例；用 `GetOrCreateApplication` 会在没人接时静默新建，身份就错了。
- 多实例时身份核不清就报错，不退回「随便接一只」。
- 文档级路径、保存时间和 PID 都要写进报告，便于失败后交接。

### F# / 互操作公共坑

- byref 参数不能在 lambda 里临时取地址（FS0421）：先 `let mutable x: obj = box v`，再 `f(&x)`。
- 不要假设三家 Office 参数一致；Word `obj&`、Excel 按值 object、PowerPoint 强类型按值的细节已拆到各文档。
- F# 不允许 `try/with/finally` 写在一起：先 `let outcome = try body() with ex -> …`，再单独 finally 收尾。
- 子进程中文输出：子进程 `Console.OutputEncoding <- Encoding.UTF8`，父进程 `StandardOutputEncoding` 也设 UTF-8。

### `task {}` 与异步 Fact

- `Report.await` 等阻塞方式不能在 STA 内用，会自等死锁；串下一段用 `STA.runAsync(...).Unwrap()`。
- 库里同步 Host 入口不会自动切线程；排进固定 STA 或优先用成品 `*Async`。
- Word 的 `Task` 命名冲突见 word 文档。

### 转换与真文件

- 转完立刻读回比对，一致才成功；不一致保留原件，绝不先删后转。
- 判不出宏就失败并保留原件，绝不猜「没宏」。
- 删之前先清只读属性；压缩包／邮件来的文件可能带 ReadOnly。
- 删原件只认核对通过清单，逐份打印；清单若按首列匹配，注意 BOM 可能让第一行匹配失败。

### 测试卫生

- 依赖「起初没有进程」就在 Fact 开头 `requireClean`；环境不干净 `Assert.Skip`。
- 一段通道一个 Fact，别顺手拉起用不到的软件；只跑相关 `-method`。
- 中途失败用 `try/finally` 收自己起的 host，否则残留会影响后续测试。
- 临时文件放 `%TEMP%` 独立目录，finally 清理；用户文件和备份不在临时清理范围。
- 报告写进构造函数注入的 `ITestOutputHelper`；模块级 `let` Fact 拿不到。
- 「第二个进程」用 `Report.selfExe()`；子进程回话写文件，不从混有 runner 输出的 stdout 挑数据。
- stdout / stderr 要并行抽，避免管道写满僵住。

## 通用模式（清理后代码地图）

### 1. 先闸门，再副作用

- 全局 `GuardedFact` 防批量误跑。
- 真机动作再用环境变量或 PID 闸门：`XUNITHOST_ACAD_PID`、`XUNITHOST_EXCEL_PID`、`XUNITHOST_DWG`。
- 无输入就 `Assert.Skip`，不猜路径、不新建替代现场。
- 外部脚本先过语法闸门，再写盘、再交给宿主执行。

### 2. 按明确身份挂回，不靠「看起来可用」

- 进程号 + 进程启动时间用于识别同一只进程，防 PID 复用。
- 文档路径、最后保存时间用于识别同一份现场。
- 首次进入与按地址回来分开：`openSession` 可创建；`resolve` 只接受现成实例，绝不新建。
- 身份不匹配就 Skip 或 Error，不接管别人的文档。

### 3. 一个 Fact 只做一个决策单元

- 启动/挂回、打开、只读探查、写一段、保存、核验各自独立。
- 打开、关闭严格单列：打开后有拒绝期，打开成功就返回，不接读、写、断言；关闭同理，默认不跑。
- 「小」指一个决策单元，不指一次 API 调用：相邻动作之间没有决策点、不会单独失败，就合并成一条命令，不切碎片。
- 每段单独编译、单独 `-method` 单跑。
- 失败时只改对应一处，只重跑受影响的小 Fact。
- 不在 Fact 内自动重试整段业务；重试由人或模型驱动。

### 4. 交接落盘，而不是靠内存状态

- `%TEMP%` 状态文件记录 PID、启动时间、归属、目标路径、日志/结果路径。
- 复核副本走 `CopyHandoff.save` / `load`（`verify.txt`）：打开 Fact 写路径，读 Fact 按路径接手，中间不传 COM 句柄。
- 每次接手先核对身份；对不上就 Skip。
- 每个 `conclusion` 写明完成了什么、留下了什么、下一步跑哪个 `-method`。
- 日志、状态、结果文件按任务隔离，避免读到上一轮残留。

### 5. 饿汉式打开、懒汉式关闭

- 感觉可能用到就立刻打开；默认不调用 `Document.Close` / `Workbook.Close` / `Application.Quit` 收尾，不 kill 自己启动的宿主，只有确实需要关闭时才关（人类明确指示、文件太多、内存紧张等，类 GC 延迟回收）。
- 打开/关闭各自一条 Fact，不和读写混在一条；打开后先返回看结果，再决定下一步。
- 交接的是活现场；下一段直接使用同一实例与目标。
- 写用户真文件前复制到 `%TEMP%` 或独立备份；失败回退靠备份。

### 6. 完成信号与结果证据分离

- `SendCommand` 返回只代表交出去；内置命令等 `EndCommand`，整段 LISP 等 `EndLisp`。
- `EndLisp` 只代表求值结束，不代表成功；让脚本写结果文件，等文件可独占读取且内容完整。
- 外部进程 stdout 可能 UTF-16LE 无 BOM，按原始字节落盘再识别编码。
- 最终断言针对日志、结果文件或落盘文件，不信内存读回或调用返回。

### 7. 原件保护与事后核对

- 转换类任务先完整备份、逐份比大小。
- 重名让位使用本轮固定戳，可用 `XUNITHOST_CONVERT_STAMP` 指定续跑轮次。
- 转换后独立读回正文/格子值/幻灯片文字指纹，逐项一致才算通过。
- 批量取件按 `OrdinalIgnoreCase` 稳定排序，不依赖区域设置或中文拼音习惯。
- 原件只送回收站，不 `File.Delete`；只有核对通过的才处理，失败的原件保留。

### 8. 两端标准函数，中间自定义 Fact

- 进程、文件、等待、日志、报告、断言放在标准函数或 host 库。
- 自定义 Fact 只写当前任务的一小段业务动作，不复制通道代码。
- 新任务通过环境变量输入，不把客户名、具体文件名、固定单元格、图纸句柄写入通用范例。
- 一次性业务 Fact 用完即删、只有新模式才沉淀；留在项目里的 Fact 只是可复用素材——这是额外好处、不做保证，会积累到一定程度像 GC 一样被清理，清理后不保证还在。
