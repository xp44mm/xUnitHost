# AutoCAD 执行操作步骤

> 适用：利用 AutoCAD / accoreconsole 的通用方法。

## 要点
- 操作一步一步顺序执行

## 通用流程（任意 AutoCAD 真机任务）

**准备段（一次）**

1. **启动或挂回**：已有 acad/accoreconsole 就借用，没有才启动。饿汉式打开、懒汉式关闭。
2. **打开文件**：接到任务先决定要打开哪些文件，立即发出 Open 命令；命令发出后利用这段等待窗口编写后续操作的小 Fact，不空等、不连发命令；文件开了留现场。

控制台 accoreconsole 同样顺序单线程：优先复用已打开的控制台，一文件一控制台。
不会两个控制台同时打开同一文件，不存在并发争抢。
日志按 DWG 文件名区分即可（ACADMGDHOST_LOG=%TEMP%\<任务>\<DWG基名>.log），不存在串味；accc*.tmp 按进程隔离。

**操作循环（顺序、单线程，只有你和人）**

3. **挂回本次要操作的文件**：检查进程内是否开着文件，没打开就回第 2 步打开一个新文件。
4. **执行一小段操作**：一个 Fact 只做一件事；参数集中成表或配置，纠正时只改一处。
5. **获取结果**：操作要留下可核对的现场——插件日志 / 结果文件 / 落盘 DWG；等 EndCommand 或文件可读，不信调用返回。
6. **检查结果**：用独立进程重开落盘文件核验，逐项断言，差异逐行打出。
7. **判定**：对了交差，现场保留；不对把差异交给你和人，改第 4 步那一处，只重跑受影响的小 Fact，回到第 3 步。

**循环约束**

- 一次只发一个操作，等完成再发下一个；不并行抢实例。
- 长操作交出去后，等待窗口用来写下一个小 Fact。
- 不在 Fact 里自动重试；循环由人或模型驱动。
- 不在 Fact 里循环可能出错的代码，每步读回后由大模型判断。
- 交接落盘、改前备份、饿汉式打开懒汉式关闭三条始终生效。

下面的五步流程是这里的特例：1、2 是准备段，3、4、5 是「操作循环」的一次具体化。操作只有你和人，顺序执行、单线程。

## 执行流程

整个任务按五步依次推进（来自用户流程纲要），每步拆成**尽量小的 Fact**，逐个编译、单跑：

1. 启动或挂回 acad。若本机已有 acad，按 PID 挂回借用，一个字不动；若没有，才 `Process.Start` 从零起。只按 PID 等挂回，不靠 `IsQuiescent` 轮询。
2. **先把打开动作交出去**。接到任务后先决定要打开哪些文件，马上发出打开文件命令，命令发出后，再利用这段等待窗口编写第 3 步的读取动作。
3. 读取参照块（只读）。打开完成后执行 NETLOAD 插件 → dump 命令 → 读插件日志，导出参照块的结构（原点、行高、边界线、ATTDEF 的 tag/提示/字高/样式/宽比/位置）；读取动作分小 Fact，错了只改这一个。
4. 编写并执行新块定义代码。**只做最小一段动作**：建块壳/画线、加属性、保存，各是一个小 Fact；写错只改出错那一个，不重跑全流程。改真 DWG 前先备份到 `%TEMP%`。
5. 检查新块是否正确。用独立进程重开**落盘后的** DWG 再看一遍，逐项断言；正确就交差，不正确把现场差异打出来，**回到第 4 步改代码再跑**——重试由人或模型驱动，不在 Fact 里自动循环。

说明：3、4、5可以抽象为除了打开文件的任意操作，这个操作的套路是这样的：首先挂回要操作的文件，没有就执行2，执行操作，获取结果，检查结果，如果结果对就交差，不对，就继续操作。

链路：启动/挂回 → 开图 → 读参照块（只读）→ 小步定义 → 小步保存 → 独立重开核验 →（不对回 4）→ 现场保留交差。
**默认没有关文件、退进程这两步，只有确实需要时才关**，这是本流程与 Excel 流程的关键区别。

## 核心原则

- **饿汉式打开、懒汉式关闭**：只要感觉可能用到就立刻打开；默认不 `Document.Close`、不 `Application.Quit`、不 kill 进程，只有确实需要关闭时才关（人类明确指示、文件太多、内存紧张等，类 GC 延迟回收）。自己启动的也留着交差。已有 acad 就挂回，不为任务拉起第二个实例。
- **Fact 尽量小**：一个 Fact 只做一件能独立验证的事——启动、开图、读参照、建块壳、加属性、保存、核验彼此分开；出错时只重写那一个 Fact，人和大模型都能看懂、能改、能单跑。
- **失败要能干预**：核验不通过时把现场逐行打出来（`Report.line2`），**不自动重试三次**；由人或模型看差异、改一处代码、只重跑受影响的几个小 Fact。
- **交接要能落盘**：状态写进 `%TEMP%` 里的小状态文件（PID、启动时刻、DWG 路径、日志路径），跨 Fact 按 PID 认人；PID 对不上就 Skip，不猜、不新建。
- **改前备份**：写用户真 DWG 前复制到 `%TEMP%\xUnitHost-<任务>\backup-<yyyyMMddHHmmss>.dwg`；只读探查一律在副本或真文件上只读取值。
- **两端标准函数，中间自定义 Fact**：标准函数管进程/文件生命周期，自定义 Fact 只做当前这一小段读写；前者不替你读写，后者不碰开关。
- **读写段不兜底打开**：读写 Fact 假定文件已开；没打开时不捕获、不偷偷开，直接把异常抛给编排层（大模型），由编排层补一次饿汉式打开再重跑。
- **独立核验**：保存后用 accoreconsole 另起进程重开落盘 DWG 再 dump，不信内存读回、不信 `SendCommand` 返回。
- **报告写清交接**：每个 Fact 的 conclusion 写明本段完成了什么、下一步该跑哪个 `-method` 关键字。

## 标准函数（两端，固定套路直接调）

标准函数与 API 见 [README.md](../../README.md)。

- `AutoCADTask` 是唯一 COM 驱动入口；不要自己拼 `doc.SendCommand`、不自己订阅事件。
- 真机闸门 `XUNITHOST_ACAD_PID`：没设就 Skip；按 PID 挂回，不 `GetOrCreateApplication`。

## 自定义 Fact（中间，随任务换）

读写与定义是迭代式的：每轮写一个 Fact → 编译调用 → 看返回结果和执行副作用 → 据此写下一轮 Fact。表、块名、字段变了 Fact 就换，标准函数不动。

以本次 `PID_ELEMENT_ROW` 为例，建议把合并的大 Fact 进一步拆成这些**小 Fact**（事实上的当前实现是 `XhElementRowTest.fs` 两个 Fact，第 4/5 步合并了，可按下列粒度继续拆）：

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

- 字段表（tag / 提示 / 列宽 / 默认值）单独放一处，纠正时只改表，不碰通道代码。
- 核验失败时把 `ATT|…`、`LINE|…` 原始行 `Report.line2` 打出来，供人和模型定位；不要在 Fact 里 `while not good && attempts < 3` 自动改代码重试。
- 一段通道一个 Fact，分别用 `-method "*关键字*"` 单跑；测试串行，不并行抢实例。

## 拆分与交接

1. **一段通道一个 Fact**：启动 / 开图 / 读参照 / 建壳 / 加属性 / 保存 / 核验各一条，分别 `-method` 单跑。
2. **交接落盘**：`%TEMP%\xUnitHost-<任务>\state.txt` 记录 PID、启动时刻、DWG 路径、日志路径；每次接手先核 PID 与图纸名，对不上就 Skip。
3. **饿汉式打开、懒汉式关闭**：交接的是「活的现场」，不是「回收的资源」；下一段直接按 PID 取 `acad.ActiveDocument` 或遍历 `Documents.Item i` 找图名。
4. **报告写清本 Fact 是哪一段、交接给下一步什么**，并提示下一步的 `-method` 关键字。
5. **回退靠备份**：每次写真 DWG 前单独备份一份带时间戳的文件；改坏了从备份恢复，不靠撤销。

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

编译与运行见 [README.md](../../README.md)。上面 4a/4b/4c/5 的关键字是**建议拆分的命名**；日常只按现有 Fact 名单跑即可。
