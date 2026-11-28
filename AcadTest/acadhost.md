# AcadHost

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：AutoCAD 的 COM 客户端（F# 命名空间 `InterOp`，源码在本项目根目录），编成 `AcadHost.dll`。accoreconsole 的 NETLOAD 插件已独立成 [`AccoreConsole`](../AccoreConsoleTest/accoreconsole.md) 项目（netstandard2.0，只引 mgd），本项目不再包含它。

> 本文档已从 `AcadHost/` 移入 `AcadTest/acadhost.md`；AutoCAD 的 Fact 清单见 [AcadTest/README.md](README.md)。

**目录**：[概览](#概览)｜[路线选择](#路线选择)｜[执行流程](#执行流程)｜[autocad-专属原则](#autocad-专属原则)｜[自定义-fact](#自定义-factpid_element_row-示例)｜[命令与-lisp-判据](#命令与-lisp-判据)｜[accoreconsole-与-netload](#accoreconsole-与-netload)｜[xdata-与块定义](#xdata-与块定义)｜[p&id-规整](#pid-规整)｜[iso-线型与块清理](#iso-线型与块清理)｜[实践经验与坑位](#实践经验与坑位)｜[api](#api)

## 概览

**两条路线**

- `AccoreConsole`（独立项目，命名空间 `AccoreConsole`）：accoreconsole 内 NETLOAD 的 netstandard2.0 插件；不经过 COM／ROT／HWND／会话地址。详见 [AccoreConsole README](../AccoreConsoleTest/accoreconsole.md)。
- `AcadHost` 根目录的 4 个 `.fs`（命名空间 `InterOp`）：完整版 `acad.exe` 的 COM 驱动，按 PID 挂回。

**路线选择**

- 唯一判据：任务是否需要「活着的 AutoCAD 会话／UI」。
  - 需要可见操作、用户当前图、UI 命令、接手已有 acad → `InterOp`。按 PID 挂回借用，不拉第二个实例；默认不关图不退进程。
  - 无头、批量、纯数据库读写、CI → `AccoreConsole`。一文件一控制台，串行，不并发。
- 验证一律 `AccoreConsole`：保存后另起进程重开落盘 DWG 再 dump，不信内存读回、不信 `SendCommand` 返回。
- 典型组合：`InterOp` 挂回开图并操作 → `AccoreConsole` 独立重开核验。
- 能力边界：`InterOp` 走 COM + `SendCommand` + LISP，结果写文件读回；`AccoreConsole` 走 NETLOAD 插件，禁 `acmgd`／UI／Editor，结果读 `ACADMGDHOST_LOG`（stdout 被重定向，外层看不到）。

## AccoreConsole

插件已独立成 [AccoreConsole](../AccoreConsoleTest/accoreconsole.md) 项目；本节只留与本项目交界处要知道的口径。

引用：

```text
C:\Program Files\Autodesk\AutoCAD 2020\acdbmgd.dll
C:\Program Files\Autodesk\AutoCAD 2020\accoremgd.dll
Private=false
```

- 不引 `acmgd.dll`／AcCui／AdUIMgd 等 UI DLL；本项目只走 COM，Interop DLL `Private=true`、`OsHost` 依赖均合法。插件那条线的 mgd 约束见 [AccoreConsole README](../AccoreConsoleTest/accoreconsole.md)。
- `Application` 在 AcMgd.dll；无头取当前库优先 `HostApplicationServices.WorkingDatabase`。
- **NETLOAD 必须从插件自己的输出目录加载**：`AccoreConsole/bin/Debug/netstandard2.0/AccoreConsole.dll`。不要从测试项目的 bin 加载——那里缺 `System.Memory` / `System.Buffers` 等 netstandard2.0 依赖，NETLOAD 会静默失败（脚本只回 `nil`，无插件日志，后续命令「未知命令」）。

accoreconsole 侧同样顺序单线程：优先复用已打开的控制台，一文件一控制台，不会两个控制台同开同一文件，不存在并发争抢。日志按 DWG 文件名区分即可（`ACADMGDHOST_LOG=%TEMP%\<任务>\<DWG基名>.log`），`accc*.tmp` 按进程隔离，不串味。


**入口符号**

```fsharp
AccoreConsole.XhTableRow.*  /  XhXdata.*  /  XhBlockReplace.*              // NETLOAD 插件侧
```

**项目关系**

- 程序集级 `ExtensionApplication` / `CommandClass` 写在 `AccoreConsole/AssemblyInfo.fs`（插件项目），编译顺序最后。
- 引用：Interop（`Private=true`）与 `acdbmgd` / `accoremgd`（`Private=false`），并依赖 `OsHost`。
## AccoreConsole 与 NETLOAD

- 守卫契约：`AccoreConsoleTest` 的 `AccoreGuardTest` 指向 `AccoreConsole.dll`；只许 mgd 两个引用，`Private=false`，不许 `acmgd` / UI / Editor / Interop / OsHost。
- `.scr`：`secureload 0`、`filedia 0`、`netload`、命令、`_.quit _y`；`/s` 只认绝对路径，`/i` 必给。纯 ASCII、CRLF、无 BOM。
- accoreconsole 的 `Console.Out` 会重定向到 `%TEMP%\accc*.tmp`，外层 stdout 看不到，必须读插件日志（`ACADMGDHOST_LOG`）；stdout 是 UTF-16LE，按字节落盘再解码。
- `CommandMethod` 在 accoreconsole 里不注册；无头执行要 `XH_*_AUTORUN=1`，由 `IExtensionApplication.Initialize` 调 define + verify。真机 acad 里 NETLOAD 后命令照常可用。
- 跨程序集碰 AutoCAD 类型可能 JIT 时才 `FileNotFoundException`；`StarGeometry` 公开签名护栏见 `*纯几何的公开签名*`。
- `Star.fs` 只能在 accoreconsole 内跑，测试进程不可 `new Database`；现作留档。
- 主机侧无头探针、插件合规守卫、NETLOAD 冒烟都在测试项目：见 [AccoreConsoleTest README](../AccoreConsoleTest/README.md)。
- 源码分工：`Probe.fs`（程序集／TFM／宿主／CLR 横幅与模型空间实体数，日志同时写 `ACADMGDHOST_LOG`）、`Commands.fs`（`XH_HELLO` / `XH_DB`）、`AssemblyInfo.fs`（注册 `ExtensionApplication` / `CommandClass`）。跑法见 `AccoreConsoleTest/run.cmd`（复制种子 DWG 到 `%TEMP%` → 生成绝对路径 `.scr` → `/i` + `/s` → 打印日志）。

## InterOp

**挂回与闸门**

- 只用 `InterOp.AutoCADTask`：按 PID `GetApplicationAsync`；不 `GetOrCreateApplication`、不手拼 `SendCommand`、不自订阅事件。
- 真机闸门 `XUNITHOST_ACAD_PID`，没设就 Skip。
- 测试优先只读；需要写入时 `Documents.Add()` 开临时图，`finally` 用 `Application.ActiveDocument.Close(box false, Type.Missing)`；`Documents.Item(n).Close(false)` 在 2020 实测会 `E_FAIL`。
- 验证关键字：`*挂回 PID*`、`*acad 发内置命令*`；写图纸的既有测试另要 `XUNITHOST_ACAD_TEXT=1`。

执行流程（五步）

整个任务按五步依次推进，每步按决策点拆成 Fact，逐个编译、单跑：

1. 启动或挂回 acad。若本机已有 acad，按 PID 挂回借用，一个字不动；若没有，才 `Process.Start` 从零起。只按 PID 等挂回，不靠 `IsQuiescent` 轮询。
2. **先把打开动作交出去**。接到任务后先决定要打开哪些文件，立刻发出打开文件命令；命令发出后，利用等待文件打开的窗口编写第 3 步的读取动作。
3. 读取参照块（只读）。打开完成后执行 NETLOAD 插件 → dump 命令 → 读插件日志，导出参照块的结构（原点、行高、边界线、ATTDEF 的 tag／提示／字高／样式／宽比／位置）；读取动作分小 Fact，错了只改这一个。
4. 编写并执行新块定义代码。**只做最小一段动作**：建块壳／画线、加属性、保存，各是一个小 Fact；写错只改出错那一个，不重跑全流程。改真 DWG 前先备份到 `%TEMP%`。
5. 检查新块是否正确。用独立进程重开**落盘后的** DWG 再看一遍，逐项断言；正确就交差，不正确把现场差异打出来，**回到第 4 步改代码再跑**——重试由人或模型驱动，不在 Fact 里自动循环。

说明：3、4、5 可以抽象为除打开文件外的任意操作，套路是「先挂回要操作的文件（没开就执行第 2 步）→ 执行操作 → 获取结果 → 检查结果，对就交差，不对继续操作」。

链路：启动／挂回 → 开图 → 读参照块（只读）→ 小步定义 → 小步保存 → 独立重开核验 →（不对回 4）→ 现场保留交差。

**默认没有关文件、退进程这两步**，只有确实需要时才关。


- **不拉第二个实例**：已有 acad 就挂回，不为任务再拉起一只；默认不 `Document.Close`、不 `Application.Quit`、不 kill 进程，只有确实需要时才关（人类明确指示、文件太多、内存紧张等）。自己启动的实例也留着交差。


- **交接按 PID 认人**：`%TEMP%\xUnitHost-<任务>\state.txt` 记 PID、启动时刻、DWG 路径、日志路径；每次接手先核 PID 与图纸名，对不上就 Skip。下一段直接按 PID 取 `acad.ActiveDocument` 或遍历 `Documents.Item i` 找图名。

- 冷启动可能分钟级：按 PID 循环 `GetApplicationAsync` 等待，不要用 `GetAcadState().IsQuiescent` 轮询。
- 开图期间 acad 忙：接到任务先交出 `Documents.Open`，在等待 EndOpen 的窗口里编写后续读取动作，等开完再发；不要空等或在忙时连发命令。

API入口符号

```fsharp
InterOp.AutoCADTask.GetApplicationAsync : int -> Task<IAcadApplication>   // 按 PID 挂回
InterOp.AutoCADTask.exec / execQuery                                      // 命令通道
```

## AutoLisp

- `.lsp` 通常 GBK+CRLF，路径正斜杠；`.scr`／独立通用脚本按既有项目要求用 ASCII+CRLF、无 BOM。
- 验证关键字：`*发一行 LISP*`、`*EndLisp*`。
- 命令串换行与等待判据见「命令与 LISP 判据」。
- `EndLisp` 只是求值结束，不是成功。要数据或成败，让 LISP 写结果文件，F# 等「能独占打开且内容非空」。
- `sendLispAsync`／`loadLispAsync` 是显式不等；后续有串行动作时必须换等待版。
- 写文件用 `(vl-princ-to-string …)`，不用 `itoa`：后者遇 nil／实数报错，留下 0 字节并可能锁文件。
- 上次可能遗留的句柄先 `(if bet-f (close bet-f))`。
- 多行代码包 `(progn …)` 或走独立 `.lsp`；复杂 LISP 必须独立源文件并过 `LispCheck` 语法闸门，不在 F# 里逐行拼。
- `entnext` 遍历加 `(and ee …)` 和计数上限；`entget nil` 可能不报错而空转。




## 自定义 Fact（`PID_ELEMENT_ROW` 示例）

读写与定义是迭代式的：每轮写一个 Fact → 编译调用 → 看返回结果和执行副作用 → 据此写下一轮 Fact。表、块名、字段变了 Fact 就换，标准函数不动。

按决策点把大 Fact 拆成这些 Fact（拆分依据是打开单列、决策点、失败隔离点，不是为了碎而拆）

- 一段通道一个 Fact，分别用 `-method "*关键字*"` 单跑；测试串行，不并行抢实例。

- 命令串自带换行：`"_.ZOOM\n_E\n"`、`"_.NETLOAD\n"`、`"XH_ELROW_DUMP\n"`。少换行会让命令行一直等输入，后续全部被拒。

- 中文图层施工单写 GBK(936)；读结果文件用 `TextFile.decodeAllLinesAsync`，不猜编码。

- Fact 与代码规范见 [xUnitHost README](../docs/writing-facts.md)；NETLOAD 装载路径见下文「AccoreConsole 与 NETLOAD」。
