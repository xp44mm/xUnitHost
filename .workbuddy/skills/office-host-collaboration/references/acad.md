# AutoCAD 技巧

公共闭环见 [../SKILL.md](../SKILL.md)。acad COM、DWG、LISP、accoreconsole 都读本文件；专项长期经验另见 `.workbuddy/memory/acad.md`。

## 两条路线

- `AutoCADHost`：完整版 acad.exe 的 COM 驱动，按 PID 挂回。
- `AcadMgdHost`：accoreconsole 内 NETLOAD 的 netstandard2.0 插件；不经过 COM／ROT／HWND／会话地址。

## AutoCADTask：唯一 COM 驱动入口

源文件 `AutoCADHost/AutoCADTask.fs`。不要自己拼 `doc.SendCommand`、`add_BeginCommand` 或另一套事件等待。

| 函数 | 签名 | 完成判据／用途 |
|---|---|---|
| `GetApplicationAsync` | `int -> Task<IAcadApplication>` | 按 PID 挂回；不新建、不 Quit |
| `sendCommandAsync` | `EventPair.Options -> IAcadDocument -> string -> Task<string>` | EndCommand；内置命令 |
| `commandAsync` | `EventPair.Options -> IAcadApplication -> (unit -> unit) -> Task<string>` | EndCommand；启动动作是 COM 方法 |
| `openDrawingAsync` | `EventPair.Options -> IAcadApplication -> (unit -> unit) -> Task<string>` | EndOpen |
| `modalAsync` | `EventPair.Options -> IAcadApplication -> Task<unit>` | EndModal |
| `runLispAsync` | `IAcadDocument -> string -> Task<LispOutcome>` | EndLisp；默认策略 |
| `sendLispAndWaitAsync` | `EventPair.Options -> IAcadDocument -> string -> Task<LispOutcome>` | 自定义事件策略 |
| `runLispFileAsync` | `IAcadDocument -> string -> Task<LispOutcome>` | `(load "…")` 并等 EndLisp |
| `sendLispAsync` / `loadLispAsync` | 返回 `Task<unit>` | 只交出去，不等；后续不得假设已完成 |

`EventPair.defaults`：认 Begin、30 秒、不取消。需要改超时时用 record update。输入用接口 `IAcadApplication`／`IAcadDocument`。

### 命令与 LISP 判据

1. `SendCommand` 返回只代表交出去；串行必须等 EndCommand，否则易撞 `RPC_E_CALL_REJECTED`。
2. 命令串自带换行：`"_.ZOOM\n_E\n"`。少换行会让命令行一直等输入，后续全部被拒。
3. LISP 等 `BeginLisp → EndLisp`；`(progn …)` 内嵌 command 的 EndCommand 会先到，不能用 EndCommand 判整个 LISP 完成。
4. `EndLisp` 只是求值结束，不是成功。要数据或成败，让 LISP 写结果文件，F# 等「能独占打开且内容非空」。
5. `sendLispAsync`／`loadLispAsync` 是显式不等；后续有串行动作时必须换等待版。

### STA 写法

```fsharp
module AcadTaskCheck = AutoCADHost.AutoCADTask

let t =
    task {
        let! acad = AcadTaskCheck.GetApplicationAsync pid
        let! name =
            STA.runAsync(fun () ->
                AcadTaskCheck.sendCommandAsync options acad.ActiveDocument "_.ZOOM\n_E\n")
                .Unwrap()
        let! outcome =
            STA.runAsync(fun () ->
                AcadTaskCheck.runLispAsync acad.ActiveDocument "(setq probe 4242)")
                .Unwrap()
        return name, outcome
    }
```

所有入口在挂着 RCW 的固定 STA 上调用，`start` 也在调用线程同步跑；取回 RCW 后每步仍包 `STA.run`。模块与 `System.Threading.Tasks.Task` 同名时起别名。

### 真机闸门与现场

- `XUNITHOST_ACAD_PID=<pid>`，没设就 Skip。按 PID 挂回，不 `GetOrCreateApplication`。
- acad 没有隐藏启动；无关任务不得拉起。
- 冷启动可能分钟级；不要靠 `GetAcadState().IsQuiescent` 轮询，旧 `Ready.fs` 已删除。
- 只读验证优先。需要写入时 `Documents.Add()` 开临时图，`finally` 用 `Application.ActiveDocument.Close(box false, Type.Missing)`；`Documents.Item(n).Close(false)` 在 2020 实测会 `E_FAIL`。
- 验证：`*挂回 PID*`、`*acad 发内置命令*`、`*发一行 LISP*`、`*EndLisp*`；写图纸的既有测试另要 `XUNITHOST_ACAD_TEXT=1`。

## LISP 文件与结果

- `.lsp` 通常 GBK+CRLF，路径正斜杠；`.scr`／独立通用脚本按既有项目要求用 ASCII+CRLF、无 BOM。
- 写文件用 `(vl-princ-to-string …)`，不用 `itoa`：后者遇 nil／实数报错，留下 0 字节并可能锁文件。
- `(getvar "PID")` 在 R23.1 不存在；用 `DWGNAME`／`ACADVER` 对照 COM 的 `ActiveDocument.Name`。
- 上次可能遗留的句柄先 `(if bet-f (close bet-f))`。
- 多行代码包 `(progn …)` 或走独立 `.lsp`；复杂 LISP 必须独立源文件并过 `LispCheck` 语法闸门，不在 F# 里逐行拼。
- `entnext` 遍历加 `(and ee …)` 和计数上限；`entget nil` 可能不报错而空转。
- 中文图层施工单写 GBK(936)；读结果文件用 `TextFile.decodeAllLinesAsync`，不猜编码。
- 用户已有 acad 时优先只读命令，如 `_.DIST`，别往当前图加 LINE／CIRCLE。

## AcadMgdHost 插件

只引：

```text
C:\Program Files\Autodesk\AutoCAD 2020\acdbmgd.dll
C:\Program Files\Autodesk\AutoCAD 2020\accoremgd.dll
Private=false
```

不引 `acmgd.dll`／AcCui／AdUIMgd 等 UI DLL，不引 `OsHost`。`Application` 在 AcMgd.dll；无头取当前库优先 `HostApplicationServices.WorkingDatabase`。

- `Probe.fs`：程序集／TFM／宿主／CLR 横幅和模型空间实体数；日志同时写 `ACADMGDHOST_LOG`。
- `Commands.fs`：`XH_HELLO` / `XH_DB`；`AssemblyInfo.fs` 注册 `ExtensionApplication` / `CommandClass`。
- `test/run.cmd`：复制种子 DWG 到 `%TEMP%` → 生成绝对路径 `.scr` → `/i` + `/s` → 打印日志；纯 ASCII、CRLF、无 BOM。
- `.scr`：`secureload 0`、`filedia 0`、`netload`、命令、`_.quit _y`。`/s` 只认绝对路径，`/i` 必给。
- accoreconsole 的 `Console.Out` 会重定向到 `%TEMP%\accc*.tmp`，外层 stdout 看不到，必须读插件日志。
- 跨程序集碰 AutoCAD 类型可能 JIT 时才 `FileNotFoundException`；`StarGeometry` 公开签名护栏见 `*纯几何的公开签名*`。
- `Star.fs` 只能在 accoreconsole 内跑，测试进程不可 `new Database`；现作留档。

## 主机侧 DWG 探针

- `xUnitHost/DwgProbeHost.fs` + `DwgProbeTest.fs`，与 Office Fact 同一个 exe。
- 一键：`xUnitHost\dwg-probe.cmd "任意.dwg"`；可用 `XUNITHOST_DWG`／`XUNITHOST_ACCORECONSOLE` 覆盖。
- 产物在 `%TEMP%\xUnitHost-dwgprobe\`，原件只读。
- git-bash 直起 accoreconsole 要防 `/i` 被 MSYS 改路径；项目内从 F# `ProcessStartInfo` 起，无 shell 依赖。
- `.lsp`／`.scr`、report.txt、stdout 编码可能不同，一律按既有解码入口处理。

## P&ID 与 ISO 专项

- P&ID：`PidPipe.fs` 纯函数生成施工单，`PidApply.fs` 无头执行；原件只读，另存并读回。三条 Fact：`*规则自检*`、`*真图清点*`、`*真图执行*`。
- 环境变量：`XUNITHOST_PID_DWG`／`_SPEC`／`_OUT`／`_ACCORECONSOLE`。
- 幂等、定轴优先级、容差、句柄集合核对等长期规则见 `.workbuddy/memory/acad.md`，不要仅凭段数验收。
- ISO：`*ISO 模板*`；`XUNITHOST_LTYPE_TEMPLATE`／`_LIN`／`_OUT`／`_LISP` 可覆盖。复杂正文在 `xUnitHost/lisp/ltype-sheet.lsp`，不嵌 F#。
- 块定义清名复用 `XUNITHOST_BLOCK_DWG` + `XUNITHOST_BLOCK_COMMIT`：预演 → trial → 正式 → 独立复核。

## 命令

```bash
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*EndLisp*" -noColor -showLiveOutput
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*AcadMgdGuardTest*" -noColor -showLiveOutput
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*DwgProbeTest*" -noColor -showLiveOutput
xUnitHost\dwg-probe.cmd "任意.dwg"
```
