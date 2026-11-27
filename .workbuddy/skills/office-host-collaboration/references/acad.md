# AutoCAD 技巧

公共闭环见 [../SKILL.md](../SKILL.md)。代码规范与 API 见 [README.md](../../../../README.md)。acad COM、DWG、LISP、accoreconsole 都读本文件；专项长期经验另见 [AcadHost/acad.md](../../../../AcadHost/acad.md)，真机执行步骤见 [AcadHost/acad-execution-steps.md](../../../../AcadHost/acad-execution-steps.md)。

## 两条路线

- `AcadHost/InterOp`（命名空间 `InterOp`）：完整版 acad.exe 的 COM 驱动，按 PID 挂回。
- `AcadHost/AccoreConsole`（命名空间 `AccoreConsole`）：accoreconsole 内 NETLOAD 的 netstandard2.0 插件；不经过 COM／ROT／HWND／会话地址。

## 命令与 LISP 判据

1. `SendCommand` 返回只代表交出去；串行必须等 EndCommand，否则易撞 `RPC_E_CALL_REJECTED`。
2. 命令串自带换行：`"_.ZOOM\n_E\n"`。少换行会让命令行一直等输入，后续全部被拒。
3. LISP 等 `BeginLisp → EndLisp`；`(progn …)` 内嵌 command 的 EndCommand 会先到，不能用 EndCommand 判整个 LISP 完成。
4. `EndLisp` 只是求值结束，不是成功。要数据或成败，让 LISP 写结果文件，F# 等「能独占打开且内容非空」。
5. `sendLispAsync`／`loadLispAsync` 是显式不等；后续有串行动作时必须换等待版。

## 真机闸门与现场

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

## AccoreConsole 插件（AcadHost 内）

Core Console 侧只引（合并后同一程序集还含 `InterOp` 与 `OsHost`，NETLOAD 运行链不得碰它们）：

```text
C:\Program Files\Autodesk\AutoCAD 2020\acdbmgd.dll
C:\Program Files\Autodesk\AutoCAD 2020\accoremgd.dll
Private=false
```

不引 `acmgd.dll`／AcCui／AdUIMgd 等 UI DLL；mgd 运行链不用 Editor/UI API。合并后 Interop DLL `Private=true` 合法，`OsHost` 依赖合法。`Application` 在 AcMgd.dll；无头取当前库优先 `HostApplicationServices.WorkingDatabase`。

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
- 幂等、定轴优先级、容差、句柄集合核对等长期规则见 [AcadHost/acad.md](../../../../AcadHost/acad.md)，不要仅凭段数验收。
- ISO：`*ISO 模板*`；`XUNITHOST_LTYPE_TEMPLATE`／`_LIN`／`_OUT`／`_LISP` 可覆盖。复杂正文在 `xUnitHost/lisp/ltype-sheet.lsp`，不嵌 F#。
- 块定义清名复用 `XUNITHOST_BLOCK_DWG` + `XUNITHOST_BLOCK_COMMIT`：预演 → trial → 正式 → 独立复核。
