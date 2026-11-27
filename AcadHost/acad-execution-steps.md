# AutoCAD 执行操作步骤

> 适用：利用 AutoCAD / accoreconsole 的真机任务。
> 通用规则（饿汉式打开／懒汉式关闭、Fact 按决策点切、交接落盘、改前备份、开关单列）见 [xunit-execution-steps.md](../xUnitHost/xunit-execution-steps.md)，本文只写 AutoCAD 专属部分。
> Excel 同构流程见 [excel-execution-steps.md](../ExcelHost/excel-execution-steps.md)；Word 业务链路见 [word-execution-steps.md](../WordHost/word-execution-steps.md)。

## 执行流程（五步）

整个任务按五步依次推进（来自用户流程纲要），每步按决策点拆成 Fact，逐个编译、单跑：

1. 启动或挂回 acad。若本机已有 acad，按 PID 挂回借用，一个字不动；若没有，才 `Process.Start` 从零起。只按 PID 等挂回，不靠 `IsQuiescent` 轮询。
2. **先把打开动作交出去**。接到任务后先决定要打开哪些文件，立刻发出打开文件命令；命令发出后，利用等待文件打开的窗口编写第 3 步的读取动作。
3. 读取参照块（只读）。打开完成后执行 NETLOAD 插件 → dump 命令 → 读插件日志，导出参照块的结构（原点、行高、边界线、ATTDEF 的 tag／提示／字高／样式／宽比／位置）；读取动作分小 Fact，错了只改这一个。
4. 编写并执行新块定义代码。**只做最小一段动作**：建块壳／画线、加属性、保存，各是一个小 Fact；写错只改出错那一个，不重跑全流程。改真 DWG 前先备份到 `%TEMP%`。
5. 检查新块是否正确。用独立进程重开**落盘后的** DWG 再看一遍，逐项断言；正确就交差，不正确把现场差异打出来，**回到第 4 步改代码再跑**——重试由人或模型驱动，不在 Fact 里自动循环。

说明：3、4、5 可以抽象为除打开文件外的任意操作，套路是「先挂回要操作的文件（没开就执行第 2 步）→ 执行操作 → 获取结果 → 检查结果，对就交差，不对继续操作」。

链路：启动／挂回 → 开图 → 读参照块（只读）→ 小步定义 → 小步保存 → 独立重开核验 →（不对回 4）→ 现场保留交差。

**默认没有关文件、退进程这两步**，只有确实需要时才关。

accoreconsole 侧同样顺序单线程：优先复用已打开的控制台，一文件一控制台，不会两个控制台同开同一文件，不存在并发争抢。日志按 DWG 文件名区分即可（`ACADMGDHOST_LOG=%TEMP%\<任务>\<DWG基名>.log`），`accc*.tmp` 按进程隔离，不串味。

## AutoCAD 专属原则

- **不拉第二个实例**：已有 acad 就挂回，不为任务再拉起一只；默认不 `Document.Close`、不 `Application.Quit`、不 kill 进程，只有确实需要时才关（人类明确指示、文件太多、内存紧张等）。自己启动的实例也留着交差。
- **独立核验**：保存后用 accoreconsole 另起进程重开落盘 DWG 再 dump，不信内存读回、不信 `SendCommand` 返回。
- **改前备份**：写用户真 DWG 前复制到 `%TEMP%\xUnitHost-<任务>\backup-<yyyyMMddHHmmss>.dwg`；只读探查一律在副本或真文件上只读取值。
- **交接按 PID 认人**：`%TEMP%\xUnitHost-<任务>\state.txt` 记 PID、启动时刻、DWG 路径、日志路径；每次接手先核 PID 与图纸名，对不上就 Skip。下一段直接按 PID 取 `acad.ActiveDocument` 或遍历 `Documents.Item i` 找图名。

## 标准函数与闸门

标准函数与 API 见 [AcadHost README](README.md)。

- `AutoCADTask` 是唯一 COM 驱动入口；不要自己拼 `doc.SendCommand`、不自己订阅事件。
- 真机闸门 `XUNITHOST_ACAD_PID`：没设就 Skip；按 PID 挂回，不 `GetOrCreateApplication`。

## 自定义 Fact（`PID_ELEMENT_ROW` 示例）

读写与定义是迭代式的：每轮写一个 Fact → 编译调用 → 看返回结果和执行副作用 → 据此写下一轮 Fact。表、块名、字段变了 Fact 就换，标准函数不动。

按决策点把大 Fact 拆成这些 Fact（拆分依据是打开单列、决策点、失败隔离点，不是为了碎而拆）：

```fsharp
// 1) 只启动/挂回，不开图；写 state.txt 交接
member this.``P&ID 表行块 1启动acad``() : Task = task { … }

// 2) 只按 state 的 PID 挂回、开图；图纸留着不关
member this.``P&ID 表行块 2打开图``() : Task = task { … }

// 3) 只 NETLOAD + dump 参照块，读日志出结构行
member this.``P&ID 表行块 3读取PID_DATAROW``() : Task = task { … }

// 4a) 只建块壳 + 边界线（先删同名旧块），可单跑重做
member this.``P&ID 表行块 4a建块壳和列边界``() : Task = task { … }

// 4b) 只按字段表加 12 个 ATTDEF；纠正只改 fields 表一行
member this.``P&ID 表行块 4b加属性``() : Task = task { … }

// 4c) 只 doc.Save()，报告路径/时间/字节
member this.``P&ID 表行块 4c保存``() : Task = task { … }

// 5) 只独立重开核验，打差异；不通过就交给外部改 4a/4b 重跑
member this.``P&ID 表行块 5独立核验``() : Task = task { … }
```

- 字段表（tag／提示／列宽／默认值）单独放一处，纠正时只改表，不碰通道代码。
- 核验失败时把 `ATT|…`、`LINE|…` 原始行 `Report.line2` 打出来，供人和模型定位；不要在 Fact 里 `while not good && attempts < 3` 自动改代码重试。
- 一段通道一个 Fact，分别用 `-method "*关键字*"` 单跑；测试串行，不并行抢实例。

## 实践经验与坑位

- 冷启动可达数分钟：按 PID 循环 `GetApplicationAsync` 等待，不要用 `GetAcadState().IsQuiescent` 轮询；旧 `Ready.fs` 已删除。
- 开图期间 acad 忙：接到任务先交出 `Documents.Open`，在等待 EndOpen 的窗口里编写后续读取动作，等开完再发；不要空等或在忙时连发命令，否则易 `RPC_E_CALL_REJECTED`。
- `SendCommand` 返回只代表交出去；命令串自带换行（如 `"_.NETLOAD\n"` / `"XH_ELROW_DUMP\n"`），少换行会让命令行一直等输入，后续请求全部 `RPC_E_CALL_REJECTED`。
- LISP 等 `BeginLisp → EndLisp`；`EndLisp` 也只是求值结束，不代表成功；要数据就让 LISP 写结果文件，F# 等「能独占打开且内容非空」。复杂 LISP 写独立 GBK+CRLF 源文件并过 `LispCheck`，不嵌在 F# 里逐行拼。
- 插件日志路径用进程环境变量 `ACADMGDHOST_LOG` 传入；`Console.Out` 在 accoreconsole 里被重定向到 `%TEMP%\accc*.tmp`，外层看不到，必须读日志。日志过滤要兼容标签大小写（实际遇到 `ELROW` 与 `elrow` 两种），且 `"] MIG|"` 这类写法会全漏，要用 `"] MIG "` 前缀。
- COM 建属性默认文字样式是 `simplex`，与参照块不一致；必须显式设 `StyleName <- "Standard"`，并显式设 `FieldLength`、`ScaleFactor`（本次 0.7）、字高 3。首列 x 偏移（本次 +0.5）要从参照 dump 推出来，不要拍脑袋。
- accoreconsole 里 `CommandMethod` 不注册（无头执行要 `XH_*_AUTORUN=1`），但真机 acad 里 NETLOAD 后命令可用；本流程主战场是真机 acad，核验才用 accoreconsole。
- accoreconsole 调用用 PowerShell 或 F# `ProcessStartInfo`；Git Bash 会把 `/i`、`/s` 当 POSIX 路径改写，表现是启动后永久挂起。`.scr` 必须纯 ASCII + CRLF + 无 BOM；stdout 是 UTF-16LE，按字节落盘再解码。
- 源文件一律 UTF-8 BOM + CRLF；读来路不明文本用 `TextFile.decodeAllLinesAsync`。
- 报告 `Report.title` → `line` / `line2` → `conclusion`，一行一个真实值；断言 `Should.equal 期望 实际`；`output` 既是调试、亦是交付报告，必须带 `-showLiveOutput`。
- 一律 `task {}` + `let!` / `do!`，禁 `let _ =`；Fact 写成中文方法名（F# 双反引号转义），签名返回 `Task`，方法体是 `task { … }`。

## 命令

编译与运行见 [AcadHost README](README.md)。上面 4a／4b／4c／5 的关键字是**建议拆分的命名**；日常只按现有 Fact 名单跑即可。
