# AccoreConsoleTest（accoreconsole 一条线的 Fact 项目）

[← 返回根目录 README](../README.md)　｜　插件口径：[accoreconsole.md](accoreconsole.md)　｜　通用执行规范：[docs/xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`，xunit v3。两件事一起验：

1. **外部驱动**：Fact 自己启动 `accoreconsole.exe`，给一份图纸副本和脚本，让它跑 LISP 写报告，再读回断言。本进程不加载插件、不碰 `acmgd`、不走 COM。
2. **插件产物**：静态守卫（fsproj + 编译清单 + PE 元数据）与真机 NETLOAD 冒烟，验 `../AccoreConsole` 编出来的 `AccoreConsole.dll`。

只引 `OsHost`（进程 / 文本 / 时钟 / 报告）与 `FSharp.AutoLisp`（LISP 语法闸门），**不引用** `AccoreConsole` 项目（那会把 netstandard2.0 的 mgd 引用拖进来）。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[合规判据](#合规判据)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误（插件与测试一起编）

XUNITHOST_RUN_FACTS=1 AccoreConsoleTest/bin/Debug/net10.0/AccoreConsoleTest.exe -method "*DwgProbe*" -noColor -showLiveOutput
```

- xunit v3 直接跑 exe，不能 `dotnet test`；测试串行，不并行抢控制台。
- 图纸：`XUNITHOST_DWG=<任意 .dwg>`；控制台：`XUNITHOST_ACCORECONSOLE`（默认 AutoCAD 2020）。
- 没图纸 / 没控制台 / 插件没编译一律 `Assert.Skip`，不猜路径、不新建替代现场。
- 便捷入口：`AccoreConsoleTest\run.cmd`（插件 NETLOAD 冒烟）、`AccoreConsoleTest\dwg-probe.cmd "某张图.dwg"`（读图探针）。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `AccoreGuardTest.*插件合规守卫*` | 静态守卫：引用只有两个 mgd、编译清单只有插件文件、源码零 Editor/UI、产物无 Interop/OsHost | 插件已编译 |
| `AccoreGuardTest.*守卫自检*` | 负向样本：违规代码 / DLL 副本 / 缺文件都要被拦，注释里的同名文字不误报 | 无 |
| `AccoreGuardTest.*真机 NETLOAD*` | 起一次 accoreconsole，NETLOAD 后跑 `XH_HELLO` / `XH_DB` | 插件 + 控制台 + 种子 DWG |
| `AccoreSmokeTest.*插件 mgd 块定义表获取*` | NETLOAD 后 dump 块定义表，只读副本 | `XUNITHOST_DWG` |
| `AccoreSmokeTest.*插件 mgd 写命令 TABLE_ROW*` | 副本里定义表行块并独立重开核验 | 插件 + 种子 DWG |
| `DwgProbeTest.*离线自检*` | 拿内嵌小报告验分段 / 组码 / 统计解析，不碰真机 | 无 |
| `DwgProbeTest.*给一张图纸导出线型 图层 实体清单*` | 真跑 accoreconsole 读一张图，导出线型表、图层表、实体清单、文字 | `XUNITHOST_DWG` |
| `LispCheckTest.*` | LISP 语法闸门自检：放行 / 带行号拒绝 / 探针正文过闸门 | 无 |
| `XhRowArrangeTest.*表行重排*` | NETLOAD 后按句柄清单把表行集中成一列，另存 DWG，再用 DwgProbe 独立复核顺序与落点 | 插件 + `XUNITHOST_DWG` + `XUNITHOST_ARRANGE_ORDER` + `XUNITHOST_ARRANGE_OUT` |

报告一律「标题 → 事实行 → 结论」，`-showLiveOutput` 不能省。

## 合规判据

插件的边界靠四层证据守，不靠人看代码：

| 层 | 断言 |
|---|---|
| fsproj | `Reference` 恰好 `acdbmgd` + `accoremgd`，两个都 `Private=false`；`ProjectReference` 为空（不牵 OsHost、不牵 Interop） |
| 编译清单 | 8 个文件都在项目根，最后一个是 `AssemblyInfo.fs`；不含 `DwgProbeHost`、不含 `*Test.fs` |
| 源码 | 去掉行注释后，零 `Editor.` / `WriteMessage` / `MdiActiveDocument` / 顶层 `open Autodesk.AutoCAD.ApplicationServices` |
| 产物 / 输出目录 | `AssemblyRef` 含两个 mgd、不含 `acmgd` / Interop / `OsHost`；`TypeRef` 的 Autodesk 命名空间在白名单内；bin 里没有 Autodesk DLL 副本 |

## 坑位

- `.scr` 与 `.lsp` 都写**纯 ASCII + CRLF、无 BOM**：AutoCAD 2020 按本地 ANSI 读，非 ASCII 会变 `?`。
- LISP 里 `(load ...)` / `(open ...)` 的路径用**正斜杠**，反斜杠会被吃掉。
- accoreconsole 的 `Console.Out` 被重定向到 `%TEMP%\accc*.tmp`，外层 stdout 是 UTF-16LE 且看不到插件输出；要数据就让 LISP 写报告文件、或让插件写 `ACADMGDHOST_LOG`。插件日志固定 **UTF-8 + BOM**，读侧 `PluginLog.readLines`（`File.ReadAllLines(..., Encoding.UTF8)`）直读、不探测；守卫 Fact 断言首三字节 `EF BB BF`。
- 脚本末尾必须 `_.quit _y`：accoreconsole 里 `_y` 是**放弃**修改（与完整版 acad.exe 相反），副本才不会被改脏。
- 插件 NETLOAD 只能从 `../AccoreConsole/bin/Debug/netstandard2.0/` 加载；从测试项目 bin 加载会静默失败。
- 一个 Fact 一个决策单元：起进程读图、纯解析自检、静态守卫分开，失败只重跑受影响的那一条。
