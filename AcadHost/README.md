# AcadHost

合并实验项目：把 `AutoCADHost`（外部 COM 客户端）与 `AcadMgdHost`（accoreconsole NETLOAD 插件）的全部源码分别放进 `AutoCADHost/` 与 `AcadMgdHost/` 两个子目录，由 `AcadHost.fsproj` 编成一只 `AcadHost.dll`。

- 源码是两份原项目的逐字节副本，按子目录区分来源；原项目与 xUnitHost 的引用关系不变。
- 程序集级 `ExtensionApplication` / `CommandClass` 仍写在 `AssemblyInfo.fs`，编译顺序最后。
- 引用同时包含 Interop（`Private=true`）与 `acdbmgd`/`accoremgd`（`Private=false`），并依赖 `OsHost`。
- 现有 `AcadMgdGuardTest` 只检查 `AcadMgdHost`，不检查本项目；本项目的合规边界尚未适配。

[← 返回根目录 README](../README.md)
