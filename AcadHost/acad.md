# AutoCAD 长期笔记

处理 acad、DWG、LISP、accoreconsole 时读本文件；公共规则见 [MEMORY.md](../.workbuddy/memory/MEMORY.md)，动手前读 [AutoCAD 技巧](../.workbuddy/skills/office-host-collaboration/references/acad.md)。真机执行流程（饿汉式打开、懒汉式关闭 + 小 Fact 拆分）见 [acad-execution-steps.md](acad-execution-steps.md)。

## XData 增删（2026-11-22 实测）

- 删除某应用的全部 XData：**赋值一个只含 `TypedValue(1001, appName)` 的 ResultBuffer** 给 `btr.XData`。其他应用（含 `AcDb*` 系统段）不受影响。
- `btr.XData <- null` 无效，读回仍在；`XData <- rb`（含多应用）只按应用名合并，不删除未出现的应用。
- 该方法对动态块系统应用 `AcDbBlockRepETag` / `AcDbDynamicBlockGUID` 也有效：独立进程重开副本确认已删除且不重建。**推翻旧结论「动态块系统 XData 删不掉、保存后自动重建」**。
- 多段说明文本：recipe 用 `~` 分隔，插件拆成多条 1000 字符串；点用 `Point3d` 写入 1010，AutoCAD 展开为 1010/1020/1030。
- 最终业务格式（2026-11-22 定稿）：点向式 `PID_CONNECTION`（原 `PID_PORTS` 改名，数据不变）；`Pipe_Routing` 连线示例格式已废弃，相关 Fact 已 Skip。
- 全库迁移走 `XH_XD_MIGRATE` / `XH_XD_MIGRATE_VERIFY` + Fact `迁移Xdata PID_CONNECTION改名并清系统段`；recipe `Valve|PID_CONNECTION|VALVE|-2,0|1,0|2,0|-1,0` 给 Valve 补回原两点向数据。默认只写副本，`XH_XD_MIGRATE_COMMIT=1` 才逐图备份到 `%TEMP%` 落盘。
- 2026-11-22 实落盘：`Cuishengli PnID` 下 5 张 DWG 共迁移 101 块；`AcDbBlockRepETag`/`AcDbDynamicBlockGUID`/`Pipe_Routing`/`PID_PORTS` 残留均为 0。18:38 追加：用户批准后把 `AcDbDynamicBlockTrueName` 也加入 `migrateDrops`，复跑迁移删 32 块，5 图原件现只剩 `PID_CONNECTION`（91 块），所有系统段残留 0。
- 消费方同步改名：`PidPorts.AppName`、`XhXdata.listXdata`、`XhBlockReplace.appName` 均读 `PID_CONNECTION`；改完用 `P&ID XDATA端子 真图清点` 验证导出 46 块。
- 日志过滤坑：`Probe.line` 标签后补空格，形如 `[AccoreConsole] MIG        ...`；按 `"] MIG|"` 过滤会全漏，要用 `"] MIG "`。
- 按句柄查块定义 XData（2026-11-24）：`XH_XD_HANDLE`（env `XH_XD_HANDLE`=十六进制句柄，不带 0x）→ `XhXdata.showByHandle`；host 侧 `XhXdataRunner.ShowHandle`，Fact `按句柄查看块定义XData 当前图纸引用`。`db.GetObjectId(false, Handle(int64), 0)` → `BlockReference.BlockTableRecord` 直达 BLOCK_RECORD，绕开 AutoLISP 读不到块表记录 XData 的限制；原件只读，跑 %TEMP% 副本。
- 圆设备块 AP 约定（2026-11-24）：Combustion Engine / Electric Motor / Drive 的块内圆中心 (0,0)、r=2；4 AP 落四象限点 `(2,0)/(0,2)/(-2,0)/(0,-2)`，方向径向朝内；写回 Fact `三个设备块AP点改到圆四象限`（默认预演，`XH_XD_QUAD_COMMIT=1` 才落盘）。`XH_XD_SHOW` 打印点为 `1010|(x,y,z)` 单组码。

## 挂回与命令

- 只用 `InterOp.AutoCADTask`：按 PID `GetApplicationAsync`；命令等 EndCommand，LISP 等 EndLisp。不手拼 `SendCommand`、不自订阅事件。
- 真机闸门 `XUNITHOST_ACAD_PID`，没设就 Skip；acad 没有隐藏启动，别为无关任务拉起它。
- 命令串自带换行；`SendCommand` 返回不等于完成；`EndLisp` 也不等于成功，要结果文件。
- LISP 文件 GBK+CRLF、路径正斜杠；写值用 `vl-princ-to-string`，不用 `itoa`；`(getvar "PID")` 不存在，身份写 `DWGNAME`／`ACADVER`。
- `entnext` 遍历必须 `(and ee …)` + 计数上限；复杂 LISP 写独立源文件并过语法闸门，不嵌在 F# 里拼。
- 冷启动不靠 `IsQuiescent` 轮询；旧 `Ready.fs` 已删除。测试优先只读，写入用临时图，绝不往用户当前图加实体。
- 2026-11-27 真机探测发现：`AcadAttachTest` 的 `readSettled` 用 `Encoding.UTF8` 读 LISP 结果文件，而 LISP 写本地 ANSI(GBK)；图纸名含全角 `－` 时 `Should.equal` 失败。按既有约定应走 `OsHost.TextFile.decodeAllLinesAsync`，不自己指定 UTF-8。

## AccoreConsole / accoreconsole

- Core Console 侧只引 `acdbmgd.dll` + `accoremgd.dll`（`Private=false`），不引 `acmgd` / UI DLL；合并后 `InterOp` 与 `OsHost` 依赖合法，但 NETLOAD 运行链不得碰它们。
- 合并主项目 `AcadHost.dll` 的 NETLOAD 必须从 `AcadHost/bin/Debug/netstandard2.0/` 加载：该目录带 `System.Memory` / `System.Buffers` 等 netstandard2.0 依赖。若从 `xUnitHost/bin/Debug/net10.0/` 加载同名 DLL，依赖不全 → NETLOAD 静默失败（脚本只回 `nil`，无插件日志，后续命令「未知命令」）。
- 合并后守卫契约：`AcadMgdGuardTest` 指向 `AcadHost.dll`；仅禁 `acmgd` / UI / Editor，放行 `Autodesk.AutoCAD.Interop(.Common)` 与 `OsHost`；mgd 引用 `Private=false`，Interop `Private=true`。旧 `AcadMgdHost/` / `AutoCADHost/` 已删除；源码在 `AcadHost/AccoreConsole/` / `AcadHost/InterOp/`。写命令 Fact 用 `XH_TBLROW_AUTORUN=1` 绕过无头命令注册，副本建 `TABLE_ROW` 后独立重开核验。
- `Application` 在 AcMgd.dll；无头取库优先 `HostApplicationServices.WorkingDatabase`。
- `.scr` 用 `/i` 种子 DWG + 绝对路径 `/s`，先 `secureload 0`；`run.cmd` 纯 ASCII、CRLF、无 BOM。
- `Console.Out` 被重定向到 `%TEMP%\accc*.tmp`，插件另写 `ACADMGDHOST_LOG`。
- 跨程序集碰 AutoCAD 类型可能在 JIT 时 `FileNotFoundException`；纯几何公开签名用 Fact 守护栏。
- 主机侧探针在 `xUnitHost/DwgProbeHost.fs`，一键 `xUnitHost\dwg-probe.cmd "任意.dwg"`；原件只读。

## P&ID 规整

- `PidPipe.fs` 纯函数出施工单，`PidApply.fs` 起 accoreconsole；原件只读，另存后读回核对。
- 幂等硬指标：二次规整必须「挪块 0」；`trig` 小残值归零，移动阈值 1e-3。
- 定轴优先级：硬端子 > 最长单段 > 锚点。`cluster` 用单链；块端子不能一概参与定轴。
- `TOL`／`JOIN`／`MERGE` 按图配；看见缝先查中点是否有块，不能把符号占位当废断口合并。
- 执行机构与阀门同点按阀体占位；插入点不在管轴上的 `sensing tap` 等不要登记成硬端子。
- 中文图层施工单 GBK；施工单字段与 LISP 解析一一对应；断言按图层过滤。
- 句柄规整前后不通用；写回前按句柄集合核对「应保留实体丢失 0」，不只看段数。
- 设备图案画成闭合多段线、锯齿、U 型小件、平行双线时按句柄排除，不当管道重建。

## ISO 线型图与块清理

- 原生 `-LINETYPE _L *` 加载整份 .lin，不自行解析线型图案。
- 模板在 `%LocalAppData%\Autodesk\AutoCAD 2020\R23.1\chs\Template\acadiso.dwt`；复杂 LISP 独立 ASCII+CRLF 源文件，fsproj `CopyToOutputDirectory`。
- 块定义清名走预演 → trial → `XUNITHOST_BLOCK_COMMIT=1` → 独立复核；逐图备份。
- accoreconsole 里 `vlax-get-acad-object` 不存在；块改名用内置 `(command "_.-RENAME" "B" old new)` + `tblsearch` 判成。
- 符号库块名变化后，检查 `PidPipe.fs` 的 `portTable` 是否仍引用旧名；不要默认两者已同步。

## 表行块定义（2026-11-24）
- `AccoreConsole/XhTableRow.fs` + `XH_TBLROW` / `XH_TBLROW_VERIFY`：新图里建 `TABLE_ROW`（原点 0,行高/2；行高 4、字高 3、12 个单行 ATTDEF、列宽合计 200、15 条边框/分隔线），`XH_TBLROW_OUT` 指定落盘路径。
- 无头执行时必须设 `XH_TBLROW_AUTORUN=1`：`CommandMethod` 在 accoreconsole 里不注册，命令入口不生效；改由 `IExtensionApplication.Initialize` 调 define + verify。
- accoreconsole 调用要用 PowerShell：Git Bash 会把 `/i`、`/s` 开关按 POSIX 路径转换，脚本根本没送进去，表现是启动后永久挂起（只打印几条「命令:」）。
- `.scr` 不能带 UTF-8 BOM，否则同样挂起；纯 ASCII + CRLF 无 BOM。stdout 是 UTF-16LE，按字节落盘再解码。
