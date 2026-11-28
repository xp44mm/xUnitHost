# OsHost

[← 返回根目录 README](../README.md)

**定位**：`netstandard2.0`。STA、进程账本、窗口→PID、COM/ROT、时间、路径、文本读取、现场快照 `Identity`、无格式 HTML 的 XML id 注入。

> 本文档已从 `OsHost/` 移入 `OsTest/oshost.md`；平台层 Fact 清单见 [OsTest/README.md](README.md)。

## STA

- `OsHost.STA` 全大写：`STA.run` / `STA.runAsync` / `STA.here`。
- 所有 COM 调用排在同一个固定 STA；临时 STA 退出后没人给长期 RCW 泵消息。
- RCW 取回后不等于可跨线程任意使用，await 后每步仍包 `STA.run`／`STA.runAsync`。
- `STA.fsi` 必须顶层 module + 列 0 的 val。

## OsHost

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

OsHost.PlainHtmlIds.defaults    : PlainHtmlIds.Options
OsHost.PlainHtmlIds.inject      : Options -> newline:string -> XDocument -> Stats
OsHost.PlainHtmlIds.injectFile  : Options -> inputPath:string -> outputPath:string option -> string * Stats
OsHost.PlainHtmlIds.validate    : path:string -> Result<unit, ValidationIssue>
```

`Rot.parse`／`build` 只做纯字符串处理，不认识具体软件前缀；前缀和身份核对归各 host。

## 跑 Fact 的编排（`OsHost/FactRunner.fs`）

原 `xUnitHost/run-facts.sh` 的 F# 版：找根 → 编译 → 起 `xUnitHost.exe` → 对比现场。

```fsharp
OsHost.FactRunner.defaults : Options
OsHost.FactRunner.findRoot : string -> string option           // 向上找 xUnitHost.slnx
OsHost.FactRunner.snapshot : unit -> Row list                  // WINWORD / EXCEL / acad 现成进程
OsHost.FactRunner.added    : Row list -> Row list -> Row list  // 跑完新出现的（按 pid 差集）
OsHost.FactRunner.describe : Outcome -> string list            // 「现场」段落，可直接 Report.line
OsHost.FactRunner.run      : Options -> Task<Result<Outcome,string>>
```

- `Options`：`Method`（对应 `-method`）、`All`（`-a`）、`Build`（`-n` 的取反）、`StartDirectory`。
- `run` 先按 `StartDirectory` 向上找 `xUnitHost.slnx`，找不到再试当前工作目录；子进程固定带 `-noColor -showLiveOutput`，输出直通控制台。
- 只统计 `WINWORD` / `EXCEL` / `acad` 三个映像：`Before` 是用户手上的（测试没碰），`Added` 是本次新起的（默认留着交差，不算失败，只供确认有无意外泄漏）。
- 找不到根、编译失败、exe 不存在都返回 `Error`；否则 `Outcome` 带两个退出码。

调用示例（写进 xUnitHost 的 Fact）：

```fsharp
let opts = { FactRunner.defaults with Method = "*挂回*" }

match! FactRunner.run opts with
| Error e -> failwith e
| Ok o ->
    for line in FactRunner.describe o do Report.line line
    Should.equal 0 o.ExitCode
```

## 文本读取（`OsHost/TextFile.fs`）

```fsharp
OsHost.TextFile.decodeAllLinesAsync : string -> Task<string * string[]>
OsHost.TextFile.decodeAllTextAsync  : string -> Task<string * string>
OsHost.TextFile.decodeAllLines      : byte[] -> string * string[]
OsHost.lines / OsHost.dec           : string -> Task<string * string[]>
```

- 编码顺序：BOM → ASCII → UTF-8 / GBK 严格试解码；两者都过且文本不同报 `utf-8|gbk`。
- BOM 会剥掉；`\r\n` / `\n` / `\r` 都切，末尾换行不多一个空行。

## 无格式 HTML 当 XML 注入 id（`OsHost/PlainHtmlIds.fs`）

依赖 `System.Xml` / `System.Xml.Linq`：

- `inject` 在内存 `XDocument` 上原地改；`injectFile` 读写文件，返回输出路径与 `Stats`。
- 按 XHTML 命名空间匹配元素（`XName`），`id` 是无命名空间属性；已有 `id` 不动，按前缀续号。
- `defaults`：补 `li`、序号宽 3、写 head 工具引用；`{ defaults with InjectTools = false }` 只补 id、不写引用。
- head 引用幂等；脚本用 `defer="defer"`，保持 HTML5/XHTML polyglot 兼容。
- 解析保留空白，写回还原 UTF-8 BOM + CRLF；XML 解析会把 CRLF 规范成 LF，写回时用 `NewLineHandling.Replace` 还原。
- `validate` 用 `XmlReader` 严格解析整份文件，忽略 DTD 并禁外部实体；良构返回 `Ok ()`，否则 `Error { Line; Position; Message }`。裸 `<br>`、裸布尔属性、未定义实体、裸 `&` 都会被拒。
- 注入前先 `validate`；必须是良构 XML，raw HTML 的非 polyglot 写法先修源再注入。

## 文本与编码

- 源文件统一 UTF-8 BOM + CRLF；特殊脚本例外在对应软件文档明确记录。
- 在打开读取文本文件未知编码时，可以使用专门的 `OsHost.TextFile.decodeAllLinesAsync`，不必自己亲力亲为。
- 递归扫跳过 `.` 开头／`.idx_cache`／`~$`。

## COM 与 STA

- RCW 按 IUnknown 身份缓存；同一指针可能返回同一 RCW。随手 `FinalReleaseComObject` 可能把会话地址簿持有的对象一起拆掉。
- netstandard2.0 没有部分 `Marshal.GetActiveObject` / `Type.GetTypeFromProgID` API，项目用 ole32／oleaut32 P/Invoke。
- ROT 的 `Register` 是服务端能力；客户端不要拿别人的代理登记。Office 已登记时只取现成对象。
- 多实例时枚举 ROT 或 `GetActiveObject` 容易认错；挂回必须核 PID，对不上拒绝。
- `GetApplicationAsync` 只负责取对象；之后每一步 RCW 读写仍包 `STA.run` / `STA.runAsync`。
- 只碰自己起的进程：起实例前后扫同名进程，差集才是本次所有；用户原有实例不动。

相关：四家挂回规则见 [根目录 README](../README.md)；会话地址与指纹见 [xUnitHost README](../docs/writing-facts.md)。
