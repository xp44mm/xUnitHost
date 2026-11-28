# AccoreConsole（accoreconsole 无头 Fact 项目）

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../xUnitHost/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。Fact **自己启动** `accoreconsole.exe`，给它一张图纸副本和一个脚本，让它跑 LISP 写报告，然后把报告读回来断言。

- 不在测试进程里加载插件，不 NETLOAD，不碰 `acmgd` / UI / Editor API。
- 不走 COM、不挂回 `acad.exe`、不需要 PID 闸门；一个文件一个控制台，串行不并发。
- 只引 `OsHost`（进程 / 文本 / 时钟 / 报告）与 `FSharp.AutoLisp`（LISP 语法闸门）。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[与另外两个项目的分工](#与另外两个项目的分工)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

XUNITHOST_RUN_FACTS=1 AccoreConsole/bin/Debug/net10.0/AccoreConsole.exe -method "*DwgProbeTest*" -noColor -showLiveOutput
```

- xunit v3 直接跑 exe，不能 `dotnet test`；测试串行，不并行抢控制台。
- 只要一份图纸就够：`XUNITHOST_DWG=<任意 .dwg>`；控制台换版本用 `XUNITHOST_ACCORECONSOLE`。
- 没编译完、没图纸、没控制台一律 `Assert.Skip`，不猜路径、不新建替代现场。
- 便捷入口：`AccoreConsole\dwg-probe.cmd "某张图.dwg"`（内部就是上面那条命令）。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `DwgProbeTest.*离线自检*` | 拿内嵌小报告验分段 / 组码 / 统计解析，不碰真机 | 无 |
| `DwgProbeTest.*给一张图纸导出线型 图层 实体清单*` | 真跑 accoreconsole 读一张图，导出线型表、图层表、实体清单、文字 | `XUNITHOST_DWG` |
| `LispCheckTest.*` | LISP 语法闸门自检：放行 / 带行号拒绝 / 探针正文逐份过闸门 | 无 |

报告一律「标题 → 事实行 → 结论」，`-showLiveOutput` 不能省。

## 与另外两个项目的分工

| 项目 | 管什么 |
|---|---|
| `AcadHost/AccoreConsole`（插件源码，编成 `AcadHost.dll`） | 被 accoreconsole **NETLOAD 加载**的 mgd 插件：`XH_*` 命令、Xdata、块属性、表行块 |
| `xUnitHost`（Fact） | 插件的合规守卫 `AcadMgdGuardTest` 与 NETLOAD 冒烟 `AcadHostSmokeTest`；acad.exe 的 COM 挂回 |
| `AccoreConsole`（本项目，Fact） | 主机侧**外部驱动**：起进程、发脚本、读报告。插件一行都不加 |

- 插件只能 `netstandard2.0`（accoreconsole 2020 是 .NET Framework 宿主），本项目只能 `net10.0`（xunit v3 + `WaitForExitAsync`），所以必须分项目，不合并。
- `DwgProbeHost.fs` 是主机侧驱动：NETLOAD 插件那条线不登记它，插件守卫会断言这一点。

## 坑位

- `.scr` 与 `.lsp` 都写**纯 ASCII + CRLF、无 BOM**：AutoCAD 2020 按本地 ANSI 读，非 ASCII 会变 `?`。
- LISP 里 `(load ...)` / `(open ...)` 的路径用**正斜杠**，反斜杠会被吃掉。
- accoreconsole 的 `Console.Out` 被重定向到 `%TEMP%\accc*.tmp`，外层 stdout 是 UTF-16LE 且看不到插件输出；要数据就让 LISP 写报告文件，交给 `TextFile.decodeAllLinesAsync` 认编码（实测 `gbk`）。
- `(write-line)` 写出来的报告是本地 ANSI；按 UTF-8 硬解会得到乱码，别猜。
- 脚本末尾必须 `_.quit _y`：accoreconsole 里 `_y` 是**放弃**修改（与完整版 acad.exe 相反），副本才不会被改脏。
- 一个 Fact 一个决策单元：起进程读图、纯解析自检分开，失败只重跑受影响的那一条。
