# AutoCAD 长期笔记

处理 acad、DWG、LISP、accoreconsole 时读本文件；公共规则见 [MEMORY.md](MEMORY.md)，动手前读 [AutoCAD 技巧](../skills/office-host-collaboration/references/acad.md)。

## 挂回与命令

- 只用 `AutoCADHost.AutoCADTask`：按 PID `GetApplicationAsync`；命令等 EndCommand，LISP 等 EndLisp。不手拼 `SendCommand`、不自订阅事件。
- 真机闸门 `XUNITHOST_ACAD_PID`，没设就 Skip；acad 没有隐藏启动，别为无关任务拉起它。
- 命令串自带换行；`SendCommand` 返回不等于完成；`EndLisp` 也不等于成功，要结果文件。
- LISP 文件 GBK+CRLF、路径正斜杠；写值用 `vl-princ-to-string`，不用 `itoa`；`(getvar "PID")` 不存在，身份写 `DWGNAME`／`ACADVER`。
- `entnext` 遍历必须 `(and ee …)` + 计数上限；复杂 LISP 写独立源文件并过语法闸门，不嵌在 F# 里拼。
- 冷启动不靠 `IsQuiescent` 轮询；旧 `Ready.fs` 已删除。测试优先只读，写入用临时图，绝不往用户当前图加实体。

## AcadMgdHost / accoreconsole

- 插件只引 `acdbmgd.dll` + `accoremgd.dll`（`Private=false`），不引 `acmgd`／UI DLL／`OsHost`。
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
