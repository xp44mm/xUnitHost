# AcadHost

AutoCAD 合并项目：`InterOp`（外部 COM 客户端）与 `AccoreConsole`（accoreconsole NETLOAD 插件）的源码分别放在 `InterOp/` 与 `AccoreConsole/` 两个子目录，由 `AcadHost.fsproj` 编成一只 `AcadHost.dll`。

- `xUnitHost` 只引用本项目；旧 `AutoCADHost` / `AcadMgdHost` 目录已删除，源码分别并入本项目的 `InterOp/` / `AccoreConsole/`。
- 命名空间已同步改为 `InterOp` / `AccoreConsole`，测试代码里的 `open` 与 Fact 已一并更新。
- 程序集级 `ExtensionApplication` / `CommandClass` 仍写在 `AccoreConsole/AssemblyInfo.fs`，编译顺序最后。
- 引用：Interop（`Private=true`）与 `acdbmgd` / `accoremgd`（`Private=false`），并依赖 `OsHost`。

## 真机验证

- 合规守卫：`xUnitHost/AcadMgdGuardTest.fs` 已迁到合并产物。断言 `AcMgd` / UI 禁词绝无；Interop / OsHost 合法；两个 mgd DLL `Private=false`、两个 Interop DLL `Private=true`。
- 只读冒烟：`xUnitHost/AcadHostSmokeTest.fs` 的 `合并插件 mgd 块定义表获取 冒烟`，跑 `XH_HELLO` / `XH_DB` / `XH_XD_DUMP`。
- 写命令冒烟：`合并插件 mgd 写命令 TABLE_ROW 冒烟`，只在 `%TEMP%` 副本里定义块并独立重开核验。
- 手动脚本：`test/run.cmd [某个.dwg]`。

## NETLOAD 部署口径（重要）

NETLOAD 必须从本项目输出目录加载：

```text
AcadHost/bin/Debug/netstandard2.0/AcadHost.dll
```

不要从 `xUnitHost/bin/Debug/net10.0/AcadHost.dll` 加载：该目录缺 `System.Memory` / `System.Buffers` 等 netstandard2.0 依赖，NETLOAD 会静默失败（脚本只回 `nil`，无插件日志，后续命令「未知命令」）。

[← 返回根目录 README](../README.md)　｜　相关文档：[acad.md](acad.md)、[acad-tips.md](acad-tips.md)、[acad-execution-steps.md](acad-execution-steps.md)。
