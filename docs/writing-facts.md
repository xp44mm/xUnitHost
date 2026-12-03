# 写 Fact 的通用规范（各 Test 项目共用）

[← 返回根目录 README](../README.md)　｜　相关文档：[xunit-execution-steps.md](xunit-execution-steps.md)。

**定位**：所有 Test 项目都是 `net10.0 Exe`，xunit v3 直接跑 exe，`GuardedFact` 总闸门，`xunit.runner.json` 串行。本文件写**与软件无关**的规范；软件自己的流程、技巧、API 在对应 Test 项目的专项文档。

Test 项目一览（按软件分线，一个项目一个 exe）：

| 项目 | 覆盖 |
|---|---|
| [`OsTest`](../OsTest/README.md) | 平台层：STA 单例、ROT 前缀、未知编码文本 |
| [`HtmlTest`](../HtmlTest/README.md) | 无格式 HTML：id 注入、残渣清洗、空元素展开 |
| [`WordTest`](../WordTest/README.md) | Word 会话层与协作 Fact、Word 挂回闸门、ROT 前缀 |
| [`PowerPointTest`](../PowerPointTest/README.md) | PowerPoint 挂回闸门、ROT 前缀 |
| [`ExcelTest`](../ExcelTest/README.md) | Excel：挂回、批量交接、字段表 |
| [`ConvertTest`](../ConvertTest/README.md) | 老格式转新格式（.doc/.xls/.ppt）与三家安全开关 |
| [`AcadTest`](../AcadTest/README.md) | AutoCAD：COM 挂回、插件合规守卫、NETLOAD 冒烟、真机小步 Fact |
| [`AccoreConsole`](../AccoreConsoleTest/accoreconsole.md) | accoreconsole 无头读图（外部起进程，不加载插件） |

`Report` / `Doc` / `CopyHandoff` 等公用件在每个 Test 项目里各有一份**同源副本**（仓库禁 `<Compile Link>`）；改一处要按需同步其余项目。


## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

XUNITHOST_RUN_FACTS=1 WordTest/bin/Debug/net10.0/WordTest.exe -method "*关键字*" -noColor -showLiveOutput
```

- 换成要跑的那个 Test 项目的 exe（`OsTest` / `HtmlTest` / `WordTest` / `PowerPointTest` / `ExcelTest` / `ConvertTest` / `AcadTest` / `AccoreConsoleTest`）。

- xunit v3 直接跑 exe，不能 `dotnet test`；测试串行，不并行抢实例。
- 只单跑相关 Fact，不默认全量（`-a`）。
- `-m` 已废弃：报 unknown option 却可能退出 0，不能当通过；过滤用 `-method`。
- `-showLiveOutput` 不能省，否则 xunit 收走 output，只剩 Summary。
- 便捷跑测试：`OsHost.FactRunner.run`（编译 → 跑 `-method` → 对比现场），替代原 `run-facts.sh`；API 与调用示例见 [OsHost README](../OsTest/oshost.md)。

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

### 报告与断言

- `output` 既是调试、亦是交付报告，必须带 `-showLiveOutput`。
- `Report.title` 标题 → `Report.line`／`line2` 真实事实 → `Report.conclusion`；一行一个真实值：PID、全名、地址、改前值、读回值、保存时间、报错原文。
- 断言 `Should.equal 期望 实际`，放在报告行之间；失败时现场已留下。
- 时间用 `Report.clock`，别各写一套。

### 闸门

- 全局 `GuardedFact`（各 Test 项目各一份 `GuardedFact.fs`）：未设 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip，防误跑有副作用的真机代码。
- 真机闸门：`XUNITHOST_ACAD_PID`、`XUNITHOST_EXCEL_PID`、`XUNITHOST_WORD_PID`、`XUNITHOST_DWG` 等；没设就 Skip，不猜路径、不新建替代现场。
- 从零起实例用 `requireClean`；环境不干净就 Skip，不报红、不关用户程序。

STA 规则见 [OsHost README](../OsTest/oshost.md)；文本与编码见 [OsHost README](../OsTest/oshost.md)。

## Word/Excel 会话层（`WordTest/Session.fs`）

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

## 地址与指纹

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

坑位：

- 每步用新地址；保存后保存毫秒和路径指纹可能变，旧地址被拒是正常保护。
- 被拒时用错误信息给出的新地址，不自拼、不硬塞旧地址。
- 按地址回来只接现成实例；用 `GetOrCreateApplication` 会在没人接时静默新建，身份就错了。
- 多实例时身份核不清就报错，不退回「随便接一只」。
- 文档级路径、保存时间和 PID 都要写进报告，便于失败后交接。

## 批量转换公共层

```fsharp
// ConvertTest/ConvertCore.fs：纯数据 + 路径
Paths.scan             : string -> Item list  // .doc/.xls；跳点目录、缓存和 ~$
Paths.targetOf         : string -> string
Paths.existingTargetOf : string -> string

// ConvertTest/Convert.fs：组装、分派、核对
Convert.all           : Item list -> Outcome list
Convert.words / books : Item list -> Outcome list
Convert.readWordText  : string -> Result<string,string>
Convert.readBookPrint : string -> Result<string,string>
Convert.canDelete     : Outcome -> bool
```

- host 只回传 `(目标, 状态, 详情)`，不依赖测试项目 `Outcome`。

## COM 互操作与代码坑位

### 测试框架

- xunit v3 不能 `dotnet test`，直接跑目标项目的 `bin/Debug/net10.0/<项目名>.exe`。
- 并行必须靠各 Test 项目 `xunit.runner.json` 的 `parallelizeTestCollections: false` 并复制到输出目录；仅程序集特性可能无效。
- xunit v3 对 string 的 `Assert.NotEqual(a,b)` 可能有 `'T` vs `'T seq` 二义性，用 `Assert.True(a <> b)`。

### F# / 互操作公共坑

- byref 参数不能在 lambda 里临时取地址（FS0421）：先 `let mutable x: obj = box v`，再 `f(&x)`。
- 不要假设三家 Office 参数一致；Word `obj&`、Excel 按值 object、PowerPoint 强类型按值的细节已拆到各文档。
- F# 不允许 `try/with/finally` 写在一起：先 `let outcome = try body() with ex -> …`，再单独 finally 收尾。
- 子进程中文输出：子进程 `Console.OutputEncoding <- Encoding.UTF8`，父进程 `StandardOutputEncoding` 也设 UTF-8。

### `task {}` 与异步 Fact

- `Report.await` 等阻塞方式不能在 STA 内用，会自等死锁；串下一段用 `STA.runAsync(...).Unwrap()`。
- 库里同步 Host 入口不会自动切线程；排进固定 STA 或优先用成品 `*Async`。
- Word 的 `Task` 命名冲突见 [WordHost README](../WordTest/wordhost.md)。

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
