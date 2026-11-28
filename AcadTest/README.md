# AcadTest（AutoCAD Fact 项目）

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`（x64）。装 AutoCAD 一条线的全部 Fact：`acad.exe` 的 COM 挂回、插件合规守卫、NETLOAD 冒烟、真机小步 Fact `Xh*`。

- 挂回入口仍是 `AcadHost` 的 `InterOp.AutoCADTask.GetApplicationAsync(pid)`：只接现成实例，绝不新建、不 Quit、不 kill。
- `LispCheck.fs` 是送脚本进 AutoCAD 之前的语法闸门，与 [AccoreConsole](../AccoreConsole/README.md) 的同名文件同源两份，改一处要同步。
- 合规守卫读的是 `AcadHost.dll` 的 PE 元数据、`AcadHost.fsproj` 与编译清单，**不起任何进程**。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[真机流程](#真机流程)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

# 离线：插件合规守卫 + 负向自检
XUNITHOST_RUN_FACTS=1 AcadTest/bin/Debug/net10.0/AcadTest.exe -method "*插件合规守卫*" -method "*守卫自检*" -noColor -showLiveOutput

# 真机：挂回已开着的 acad.exe
XUNITHOST_RUN_FACTS=1 XUNITHOST_ACAD_PID=12345 AcadTest/bin/Debug/net10.0/AcadTest.exe -method "*acad*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- 真机环境变量：`XUNITHOST_ACAD_PID`（活着的 acad）、`XUNITHOST_DWG`（目标图纸）、`XUNITHOST_ACCORECONSOLE`（换版本时）。
- 冒烟走**独立 accoreconsole**，不动用户开着的 `acad.exe`。

## Fact 清单

| 组 | 干什么 |
|---|---|
| `AcadAttachTest.*`（5 条） | 挂回闸门：PID 不合格 / 非 acad 进程就地拒绝；真机按 PID 反查同一只 |
| `AcadMgdGuardTest.*`（3 条） | 合规守卫：产物 / 配置 / 源码 / 输出目录白名单；负向样本必被抓；真机 NETLOAD 后 `XH_HELLO` / `XH_DB` 要跑通 |
| `AcadHostSmokeTest.*`（2 条） | `AcadHost.dll` 在 accoreconsole 里读块定义表、写 `TABLE_ROW` |
| `XhAttrCenter*`（6 段） | 块定义属性居中：清点 → 改定义 → 同步参照 → 保存 → 复制并打开副本 → 读副本核对 |
| `XhAttrLayer*`（6 段） | 全部块定义 ATTDEF 移到 attribute 图层 |
| `XhAttrOrder*`（6 段） | `PID_ELEMENT_ROW` 属性换序（Size / Material / Pressure），其余不动 |
| `XhSpecAttr*`（6 段） | 插 ATTDEF + 让位 → 同步参照 → 保存 → 副本核对 |
| `XhPidRow*` / `XhPidRowsAll*`（17 段） | P&ID 表行块插入：清点、备份、打开、插行、导出、保存、两轮复核 |
| `XhPvRemark*`（8 段） | 压力阀备注整理：扫、查、备份、开、写、存、复核 |
| `XhEndConnectionTest`（4 段） | 从 Excel 规格表拆出 EndConnection 字段，再回写图纸 |
| `XhVisualOrder*`（5 段） | 视觉顺序调整（应用 / 复制 / 探查 / 保存 / 复核） |
| `XhVerifyCleanupTest` | 只清 `%TEMP%\xUnitHost-*` 下的 `verify*.dwg` 临时副本，真图不动 |

## 真机流程

1. 只读清点 → 2. 挂回并打开目标 → 3. 备份 → 4. 读写并读回 → 5. 保存 → 6. 复制并打开副本 → 读副本核对。

- 打开 / 保存各自单列成 Fact；读写段**不兜底打开**，没开就抛错，由编排层补一次打开再重跑。
- 每条 Fact 的 `conclusion` 写明下一步的 `-method` 关键字。
- 默认不收摊：没有「关图 / Quit」的收尾 Fact，`XhVerifyCleanupTest` 只在确实需要清临时副本时手动跑。

## 坑位

- 内置命令等 `EndCommand`，整段 LISP 等 `EndLisp`；`EndLisp` 只代表求值结束，不代表成功 —— 让脚本写结果文件再断言。
- 脚本先过 `LispCheck` 再写盘；AutoCAD 对语法错只回 `malformed list on input`，不给行号。
- 块属性改动后必须 `ATTSYNC`，否则现有参照读到的还是老值。
- `XhEndConnectionTest` / `XhPidRowAllTest` 要读 Excel 规格表，跑之前确认 Excel 侧也可用。
- 临时目录固定 `%TEMP%\xUnitHost-*`；`XhVerifyCleanupTest` 的清理范围就认这个前缀，改名前先改它。
