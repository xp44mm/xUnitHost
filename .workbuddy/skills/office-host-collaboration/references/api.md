# 公共 API 速查

本文件只保留跨软件公共层。软件 API 按需读取：[Word](word.md) / [Excel](excel.md) / [PowerPoint](powerpoint.md) / [AutoCAD](acad.md)。

## 项目结构

| 项目 | 目标框架 | 公共职责 |
|---|---|---|
| `OsHost` | netstandard2.0 | STA、进程账本、窗口→PID、COM/ROT、时间、路径、文本读取、现场快照 `Identity` |
| 四家 host | netstandard2.0 | 各软件取实例、身份、收尾和专属实现；细节不在公共入口混载 |
| `AcadMgdHost` | netstandard2.0 / x64 | accoreconsole 插件，与 COM 路线无关；见 [acad.md](acad.md) |
| `xUnitHost` | net10.0 Exe | 全部 Fact 同一 exe；前部公共件，后部测试 |

- 七个项目，不许私自新增；零 `<Compile Link>`／`..\`。
- `xUnitHost` 前部：`Common.fs`、`Session.fs`、`ConvertCore.fs`、`Convert.fs`、`BlackboardText.fs`。
- 公用操作系统能力进 `OsHost`，测试杂活进 `Common.fs`；软件专属代码归各 host。
- 跨进程测试用 `Report.selfExe()` 再起当前测试程序，不另编命令行工具。

## Word/Excel 会话层（`xUnitHost/Session.fs`）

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

PowerPoint 和 AutoCAD 不在此会话层；不要找 `Kind.AutoCAD` 或 `execAcad`。

## 地址与指纹

```text
<种类>:<pid>:<进程启动毫秒>:<最后保存毫秒>:<路径指纹>:<归属>
word:9232:1793863068197:1793863070426:790cb57f:w
```

| 字段 | 含义 |
|---|---|
| 种类 | 当前会话为 `word` / `excel`；解析层可能兼容旧 `cad` / `autocad` 文本 |
| pid | 进程号；0 表示判不出，严格核对时不能伪造身份 |
| 进程启动毫秒 | 防 PID 复用 |
| 最后保存毫秒 | 锚定文档磁盘 `LastWriteTimeUtc`；0 = 尚未保存 |
| 路径指纹 | 绝对路径小写后 SHA256 前 4 字节；`-` = 无路径 |
| 归属 | `w` = 本次起；`u` = 用户原有 |

- 每步执行后重拍快照，使用返回的新地址。
- 严格核对不过就拒；错误会尽量给当前地址。宽松模式只认 PID + 启动时间，漂移写入 `Session.Drift`。
- `resolve` 只接现成实例；`Owned=true` 才允许收尾关闭。

## `OsHost`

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

## 文本读取（`OsHost/TextFile.fs`）

```fsharp
OsHost.TextFile.decodeAllLinesAsync : string -> Task<string * string[]>
OsHost.TextFile.decodeAllTextAsync  : string -> Task<string * string>
OsHost.TextFile.decodeAllLines      : byte[] -> string * string[]
OsHost.lines / OsHost.dec           : string -> Task<string * string[]>
```

- 读任何来路不明文本一律用它，别 `File.ReadAllLines`、别猜 Encoding、别手切行。
- 编码顺序：BOM → ASCII → UTF-8 / GBK 严格试解码；两者都过且文本不同报 `utf-8|gbk`。
- BOM 会剥掉；`\r\n` / `\n` / `\r` 都切，末尾换行不多一个空行。
- 写入仍按项目约定 UTF-8 BOM + CRLF；明确例外见对应软件技巧。
- 自检：`-method "*文本读取*"`。

## 批量转换公共层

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
- `.ppt` 不在公共批量分派；具体格式与宏策略见各软件文档。
- 真目录 Fact：`XUNITHOST_CONVERT_DIR=<目录>`，可选 `XUNITHOST_CONVERT_BATCH=10`；先 `-method "*真目录*清点*"`，再 `-method "*真目录*转*"`。

## 黑板公共约定

- 黑板创建与销毁不归消费方；只按 PID 精确挂回。
- `GeneralAppInfo` / `GeneralDocInfo` / `verify` / `attachWith` / `defaultAcquire` 已删除。
- 参考解析 `xUnitHost/BlackboardText.fs`：`caption` / `ofText` / `docOfText`；`BoardDoc` 只进报告，不参与文档级交接判断。
- `OsHost.Com.runningEntries` 枚举后必须自己核 PID；按 moniker 精确取时不枚举、不退回 `GetActiveObject`、不新建。
- 各软件挂回签名、进程名、窗口／ROT 核对见对应软件文档。

## 编译与运行

```bash
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*关键字*" -noColor -showLiveOutput
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -list tests
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -class "XUnitHost.CollaborationTest" -noColor -showLiveOutput
```

`-m` 已废弃；过滤用 `-method` / `-class` / `-displayName` / `-id`。
