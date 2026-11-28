# PowerPointTest（PowerPoint 一条线的 Fact 项目）

[← 返回根目录 README](../README.md)　｜　PPT 业务口径：[powerpointhost.md](powerpointhost.md)　｜　会话层：[WordTest](../WordTest/README.md)　｜　通用执行规范：[docs/xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`，xunit v3。目前只有离线 Fact：挂回闸门与 ROT 前缀；真机幻灯片读写还没写。

- 挂回是**同步 `Result`**（Word 是 Task 版）：前置闸门同步判、不合格立刻交回 `Error`，连 STA 队列都不排。
- 只引 `OsHost` + `PowerPointHost`（外加 `refs/interop16/Interop.PowerPoint16.dll`，因为闸门断言要摸 `Result<Application,_>` 的类型）。
- Word 的会话层、协作、跨进程 Fact 在 [WordTest](../WordTest/README.md)；这里的 Fact 不起 Office 进程。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

# 离线：闸门 + 前缀，不起任何 Office
XUNITHOST_RUN_FACTS=1 PowerPointTest/bin/Debug/net10.0/PowerPointTest.exe -method "*PID 闸门*" -noColor -showLiveOutput
XUNITHOST_RUN_FACTS=1 PowerPointTest/bin/Debug/net10.0/PowerPointTest.exe -method "*ROT 前缀*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- 真机 Fact（若有）应设 `XUNITHOST_PPT_PID`，没设就 Skip，不猜 PID、不新建实例。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `AttachGateTest.PowerPoint 挂回 PID 闸门 不合格就地拒绝` | PID ≤ 0、不是正在运行的 POWERPNT → 同步交回 `Error`，不排 STA 队列 | 离线 |
| `RotPrefixTest.ROT 前缀：只认 PowerPoint 自己的前缀` | `PowerPointHost.Rot` 只认 `!PowerPointVSTO.Instance.<pid>`，Word/Excel 的名字不认 | 离线 |

报告一律「标题 → 事实行 → 结论」。

## 坑位

- 闸门 Fact 会摸 `PowerPointHost.Host.GetApplication : int -> Result<Application,_>`，所以本项目也要引 `Interop.PowerPoint16`；否则编译报 FS0074（类型来自未引用的程序集）。
- 别把 Word 的 `Session.fs` 拉进来：会话层只认 Word/Excel 两种 `Kind`，PowerPoint 走自己的挂回。
- 要给 PPT 写真机 Fact 时，先写「按 PID 挂回」一条、再写「打开」一条，别合成一大段；失败才能只重跑一段。
