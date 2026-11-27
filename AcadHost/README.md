# AcadHost

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../xUnitHost/xunit-execution-steps.md)

**定位**：AutoCAD 合并项目。`InterOp`（外部 COM 客户端）与 `AccoreConsole`（accoreconsole NETLOAD 插件）源码分放 `InterOp/` 与 `AccoreConsole/`，由 `AcadHost.fsproj` 编成一只 `AcadHost.dll`。

**目录**：[概览](#概览)｜[执行流程](#执行流程)｜[autocad-专属原则](#autocad-专属原则)｜[自定义-fact](#自定义-factpid_element_row-示例)｜[命令与-lisp-判据](#命令与-lisp-判据)｜[accoreconsole-与-netload](#accoreconsole-与-netload)｜[xdata-与块定义](#xdata-与块定义)｜[p&id-规整](#pid-规整)｜[iso-线型与块清理](#iso-线型与块清理)｜[主机侧-dwg-探针](#主机侧-dwg-探针)｜[实践经验与坑位](#实践经验与坑位)｜[api](#api)

## 概览

**两条路线**

- `AcadHost/InterOp`（命名空间 `InterOp`）：完整版 `acad.exe` 的 COM 驱动，按 PID 挂回。
- `AcadHost/AccoreConsole`（命名空间 `AccoreConsole`）：accoreconsole 内 NETLOAD 的 netstandard2.0 插件；不经过 COM／ROT／HWND／会话地址。

**挂回与闸门**

- 只用 `InterOp.AutoCADTask`：按 PID `GetApplicationAsync`；不 `GetOrCreateApplication`、不手拼 `SendCommand`、不自订阅事件。
- 真机闸门 `XUNITHOST_ACAD_PID`，没设就 Skip；acad 没有隐藏启动，别为无关任务拉起它。
- 测试优先只读；需要写入时 `Documents.Add()` 开临时图，`finally` 用 `Application.ActiveDocument.Close(box false, Type.Missing)`；`Documents.Item(n).Close(false)` 在 2020 实测会 `E_FAIL`。
- 验证关键字：`*挂回 PID*`、`*acad 发内置命令*`、`*发一行 LISP*`、`*EndLisp*`；写图纸的既有测试另要 `XUNITHOST_ACAD_TEXT=1`。

**项目关系**

- `xUnitHost` 只引用本项目；旧 `AutoCADHost` / `AcadMgdHost` 目录已删除，源码并入 `InterOp/` / `AccoreConsole/`，命名空间与测试里的 `open` 已同步。
- 程序集级 `ExtensionApplication` / `CommandClass` 写在 `AccoreConsole/AssemblyInfo.fs`，编译顺序最后。
- 引用：Interop（`Private=true`）与 `acdbmgd` / `accoremgd`（`Private=false`），并依赖 `OsHost`。

## 执行流程（五步）

整个任务按五步依次推进，每步按决策点拆成 Fact，逐个编译、单跑：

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

## 命令与 LISP 判据

- `SendCommand` 返回只代表交出去；串行必须等 EndCommand，否则易撞 `RPC_E_CALL_REJECTED`。
- 命令串自带换行：`"_.ZOOM\n_E\n"`、`"_.NETLOAD\n"`、`"XH_ELROW_DUMP\n"`。少换行会让命令行一直等输入，后续全部被拒。
- LISP 等 `BeginLisp → EndLisp`；`(progn …)` 内嵌 command 的 EndCommand 会先到，不能用 EndCommand 判整个 LISP 完成。
- `EndLisp` 只是求值结束，不是成功。要数据或成败，让 LISP 写结果文件，F# 等「能独占打开且内容非空」。
- `sendLispAsync`／`loadLispAsync` 是显式不等；后续有串行动作时必须换等待版。
- `.lsp` 通常 GBK+CRLF，路径正斜杠；`.scr`／独立通用脚本按既有项目要求用 ASCII+CRLF、无 BOM。
- 写文件用 `(vl-princ-to-string …)`，不用 `itoa`：后者遇 nil／实数报错，留下 0 字节并可能锁文件。
- `(getvar "PID")` 在 R23.1 不存在；用 `DWGNAME`／`ACADVER` 对照 COM 的 `ActiveDocument.Name`。
- 上次可能遗留的句柄先 `(if bet-f (close bet-f))`。
- 多行代码包 `(progn …)` 或走独立 `.lsp`；复杂 LISP 必须独立源文件并过 `LispCheck` 语法闸门，不在 F# 里逐行拼。
- `entnext` 遍历加 `(and ee …)` 和计数上限；`entget nil` 可能不报错而空转。
- 中文图层施工单写 GBK(936)；读结果文件用 `TextFile.decodeAllLinesAsync`，不猜编码。
- 用户已有 acad 时优先只读命令，如 `_.DIST`，别往当前图加 LINE／CIRCLE。
- 冷启动可能分钟级：按 PID 循环 `GetApplicationAsync` 等待，不要用 `GetAcadState().IsQuiescent` 轮询；旧 `Ready.fs` 已删除。
- 开图期间 acad 忙：接到任务先交出 `Documents.Open`，在等待 EndOpen 的窗口里编写后续读取动作，等开完再发；不要空等或在忙时连发命令。

## AccoreConsole 与 NETLOAD

Core Console 侧只引（合并后同一程序集还含 `InterOp` 与 `OsHost`，NETLOAD 运行链不得碰它们）：

```text
C:\Program Files\Autodesk\AutoCAD 2020\acdbmgd.dll
C:\Program Files\Autodesk\AutoCAD 2020\accoremgd.dll
Private=false
```

- 不引 `acmgd.dll`／AcCui／AdUIMgd 等 UI DLL；mgd 运行链不用 Editor/UI API。合并后 Interop DLL `Private=true` 合法，`OsHost` 依赖合法。
- `Application` 在 AcMgd.dll；无头取当前库优先 `HostApplicationServices.WorkingDatabase`。
- **NETLOAD 必须从本项目输出目录加载**：`AcadHost/bin/Debug/netstandard2.0/AcadHost.dll`。不要从 `xUnitHost/bin/Debug/net10.0/AcadHost.dll` 加载——该目录缺 `System.Memory` / `System.Buffers` 等 netstandard2.0 依赖，NETLOAD 会静默失败（脚本只回 `nil`，无插件日志，后续命令「未知命令」）。
- 合并后守卫契约：`AcadMgdGuardTest` 指向 `AcadHost.dll`；仅禁 `acmgd` / UI / Editor，放行 `Autodesk.AutoCAD.Interop(.Common)` 与 `OsHost`；mgd 引用 `Private=false`，Interop `Private=true`。
- `.scr`：`secureload 0`、`filedia 0`、`netload`、命令、`_.quit _y`；`/s` 只认绝对路径，`/i` 必给。纯 ASCII、CRLF、无 BOM。
- accoreconsole 的 `Console.Out` 会重定向到 `%TEMP%\accc*.tmp`，外层 stdout 看不到，必须读插件日志（`ACADMGDHOST_LOG`）；stdout 是 UTF-16LE，按字节落盘再解码。
- 调用用 PowerShell 或 F# `ProcessStartInfo`；Git Bash 会把 `/i`、`/s` 当 POSIX 路径改写，表现是启动后永久挂起（只打印几条「命令:」）。
- `CommandMethod` 在 accoreconsole 里不注册；无头执行要 `XH_*_AUTORUN=1`，由 `IExtensionApplication.Initialize` 调 define + verify。真机 acad 里 NETLOAD 后命令照常可用。
- 跨程序集碰 AutoCAD 类型可能 JIT 时才 `FileNotFoundException`；`StarGeometry` 公开签名护栏见 `*纯几何的公开签名*`。
- `Star.fs` 只能在 accoreconsole 内跑，测试进程不可 `new Database`；现作留档。
- 源码分工：`Probe.fs`（程序集／TFM／宿主／CLR 横幅与模型空间实体数，日志同时写 `ACADMGDHOST_LOG`）、`Commands.fs`（`XH_HELLO` / `XH_DB`）、`AssemblyInfo.fs`（注册 `ExtensionApplication` / `CommandClass`）、`test/run.cmd`（复制种子 DWG 到 `%TEMP%` → 生成绝对路径 `.scr` → `/i` + `/s` → 打印日志）。

## XData 与块定义

**XData 增删（2026-11-22 实测）**

- 删除某应用的全部 XData：**赋值一个只含 `TypedValue(1001, appName)` 的 ResultBuffer** 给 `btr.XData`。其他应用（含 `AcDb*` 系统段）不受影响。
- `btr.XData <- null` 无效，读回仍在；`XData <- rb`（含多应用）只按应用名合并，不删除未出现的应用。
- 该方法对动态块系统应用 `AcDbBlockRepETag` / `AcDbDynamicBlockGUID` 也有效：独立进程重开副本确认已删除且不重建。**推翻旧结论「动态块系统 XData 删不掉、保存后自动重建」**。
- 多段说明文本：recipe 用 `~` 分隔，插件拆成多条 1000 字符串；点用 `Point3d` 写入 1010，AutoCAD 展开为 1010/1020/1030。
- 业务格式（2026-11-22 定稿）：点向式 `PID_CONNECTION`（原 `PID_PORTS` 改名，数据不变）；`Pipe_Routing` 连线示例格式已废弃，相关 Fact 已 Skip。
- 全库迁移走 `XH_XD_MIGRATE` / `XH_XD_MIGRATE_VERIFY` + Fact `迁移Xdata PID_CONNECTION改名并清系统段`；recipe `Valve|PID_CONNECTION|VALVE|-2,0|1,0|2,0|-1,0` 给 Valve 补回原两点向数据。默认只写副本，`XH_XD_MIGRATE_COMMIT=1` 才逐图备份到 `%TEMP%` 落盘。
- 2026-11-22 实落盘：`Cuishengli PnID` 下 5 张 DWG 共迁移 101 块；`AcDbBlockRepETag`/`AcDbDynamicBlockGUID`/`Pipe_Routing`/`PID_PORTS` 残留均为 0。18:38 追加：用户批准后把 `AcDbDynamicBlockTrueName` 也加入 `migrateDrops`，复跑迁移删 32 块，5 图原件现只剩 `PID_CONNECTION`（91 块），所有系统段残留 0。
- 消费方同步改名：`PidPorts.AppName`、`XhXdata.listXdata`、`XhBlockReplace.appName` 均读 `PID_CONNECTION`；改完用 `P&ID XDATA端子 真图清点` 验证导出 46 块。
- 日志过滤坑：`Probe.line` 标签后补空格，形如 `[AccoreConsole] MIG        ...`；按 `"] MIG|"` 过滤会全漏，要用 `"] MIG "`；标签大小写也要兼容（实际遇到 `ELROW` 与 `elrow` 两种）。
- 按句柄查块定义 XData（2026-11-24）：`XH_XD_HANDLE`（env 同名=十六进制句柄，不带 0x）→ `XhXdata.showByHandle`；host 侧 `XhXdataRunner.ShowHandle`，Fact `按句柄查看块定义XData 当前图纸引用`。`db.GetObjectId(false, Handle(int64), 0)` → `BlockReference.BlockTableRecord` 直达 BLOCK_RECORD，绕开 AutoLISP 读不到块表记录 XData 的限制；原件只读，跑 `%TEMP%` 副本。

**表行块定义（2026-11-24）**

- `AccoreConsole/XhTableRow.fs` + `XH_TBLROW` / `XH_TBLROW_VERIFY`：新图里建 `TABLE_ROW`（原点 0、行高/2；行高 4、字高 3、12 个单行 ATTDEF、列宽合计 200、15 条边框／分隔线），`XH_TBLROW_OUT` 指定落盘路径。
- 无头执行必须设 `XH_TBLROW_AUTORUN=1`：`CommandMethod` 在 accoreconsole 里不注册，命令入口不生效。

**圆设备块 AP 约定（2026-11-24）**

- Combustion Engine / Electric Motor / Drive 的块内圆中心 (0,0)、r=2；4 AP 落四象限点 `(2,0)/(0,2)/(-2,0)/(0,-2)`，方向径向朝内；写回 Fact `三个设备块AP点改到圆四象限`（默认预演，`XH_XD_QUAD_COMMIT=1` 才落盘）。
- `XH_XD_SHOW` 打印点为 `1010|(x,y,z)` 单组码。

## P&ID 规整

- `PidPipe.fs` 纯函数出施工单，`PidApply.fs` 无头执行；原件只读，另存并读回。三条 Fact：`*规则自检*`、`*真图清点*`、`*真图执行*`。
- 环境变量：`XUNITHOST_PID_DWG`／`_SPEC`／`_OUT`／`_ACCORECONSOLE`。
- 幂等硬指标：二次规整必须「挪块 0」；`trig` 小残值归零，移动阈值 1e-3。
- 定轴优先级：硬端子 > 最长单段 > 锚点。`cluster` 用单链；块端子不能一概参与定轴。
- `TOL`／`JOIN`／`MERGE` 按图配；看见缝先查中点是否有块，不能把符号占位当废断口合并。
- 执行机构与阀门同点按阀体占位；插入点不在管轴上的 `sensing tap` 等不要登记成硬端子。
- 中文图层施工单 GBK；施工单字段与 LISP 解析一一对应；断言按图层过滤。
- 句柄规整前后不通用；写回前按句柄集合核对「应保留实体丢失 0」，不只看段数。
- 设备图案画成闭合多段线、锯齿、U 型小件、平行双线时按句柄排除，不当管道重建。

## ISO 线型与块清理

- 原生 `-LINETYPE _L *` 加载整份 .lin，不自行解析线型图案。
- 模板在 `%LocalAppData%\Autodesk\AutoCAD 2020\R23.1\chs\Template\acadiso.dwt`；复杂 LISP 独立 ASCII+CRLF 源文件，fsproj `CopyToOutputDirectory`。
- ISO 入口 Fact：`*ISO 模板*`；`XUNITHOST_LTYPE_TEMPLATE`／`_LIN`／`_OUT`／`_LISP` 可覆盖。复杂正文在 `xUnitHost/lisp/ltype-sheet.lsp`，不嵌 F#。
- 块定义清名走预演 → trial → `XUNITHOST_BLOCK_COMMIT=1` → 独立复核；逐图备份。相关入口 `XUNITHOST_BLOCK_DWG` + `XUNITHOST_BLOCK_COMMIT`。
- accoreconsole 里 `vlax-get-acad-object` 不存在；块改名用内置 `(command "_.-RENAME" "B" old new)` + `tblsearch` 判成。
- 符号库块名变化后，检查 `PidPipe.fs` 的 `portTable` 是否仍引用旧名；不要默认两者已同步。

## 主机侧 DWG 探针

- `xUnitHost/DwgProbeHost.fs` + `DwgProbeTest.fs`，与 Office Fact 同一个 exe。
- 一键：`xUnitHost\dwg-probe.cmd "任意.dwg"`；可用 `XUNITHOST_DWG`／`XUNITHOST_ACCORECONSOLE` 覆盖。
- 产物在 `%TEMP%\xUnitHost-dwgprobe\`，原件只读。
- git-bash 直起 accoreconsole 要防 `/i` 被 MSYS 改路径；项目内从 F# `ProcessStartInfo` 起，无 shell 依赖。
- `.lsp`／`.scr`、report.txt、stdout 编码可能不同，一律按既有解码入口处理。

## 实践经验与坑位

- COM 建属性默认文字样式是 `simplex`，与参照块不一致；必须显式设 `StyleName <- "Standard"`，并显式设 `FieldLength`、`ScaleFactor`（本次 0.7）、字高 3。首列 x 偏移（本次 +0.5）要从参照 dump 推出来，不要拍脑袋。
- 源文件一律 UTF-8 BOM + CRLF；读来路不明文本用 `TextFile.decodeAllLinesAsync`。
- 报告 `Report.title` → `line` / `line2` → `conclusion`，一行一个真实值；断言 `Should.equal 期望 实际`；`output` 既是调试、亦是交付报告，必须带 `-showLiveOutput`。
- 一律 `task {}` + `let!` / `do!`，禁 `let _ =`；Fact 写成中文方法名（F# 双反引号转义），签名返回 `Task`，方法体是 `task { … }`。
- 2026-11-27 真机探测：`AcadAttachTest` 的 `readSettled` 用 `Encoding.UTF8` 读 LISP 结果文件，而 LISP 写本地 ANSI(GBK)；图纸名含全角 `－` 时 `Should.equal` 失败。按既有约定应走 `OsHost.TextFile.decodeAllLinesAsync`。

## API

**真机验证**

- 合规守卫：`xUnitHost/AcadMgdGuardTest.fs` 已迁到合并产物。断言 `AcMgd` / UI 禁词绝无；Interop / OsHost 合法；两个 mgd DLL `Private=false`、两个 Interop DLL `Private=true`。
- 只读冒烟：`xUnitHost/AcadHostSmokeTest.fs` 的 `合并插件 mgd 块定义表获取 冒烟`，跑 `XH_HELLO` / `XH_DB` / `XH_XD_DUMP`。
- 写命令冒烟：`合并插件 mgd 写命令 TABLE_ROW 冒烟`，只在 `%TEMP%` 副本里定义块并独立重开核验。
- 手动脚本：`test/run.cmd [某个.dwg]`。

**入口符号**

```fsharp
InterOp.AutoCADTask.GetApplicationAsync : int -> Task<IAcadApplication>   // 按 PID 挂回
InterOp.AutoCADTask.exec / execQuery                                      // 命令通道
AccoreConsole.XhTableRow.*  /  XhXdata.*  /  XhBlockReplace.*              // NETLOAD 插件侧
```

- Fact 与代码规范见 [xUnitHost README](../xUnitHost/README.md)；NETLOAD 装载路径见下文「AccoreConsole 与 NETLOAD」。
