# ExcelTest（Excel Fact 项目）

[← 返回根目录 README](../README.md)　｜　Excel 业务口径：[excelhost.md](excelhost.md)　｜　计算书规范：[Excel计算书写作规范.md](Excel计算书写作规范.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。只装 Excel 一条线的 Fact：挂回闸门、饿汉式打开／懒汉式关闭的批量交接、字段表任务。

- `ExcelHost` 仍是 `netstandard2.0` 库，**原地不动**；本项目只调它的成品 Task（`ExcelTask`）与 `Host` 的挂回入口。
- 只引 `OsHost`（进程 / 文本 / 时钟 / 报告）与 `ExcelHost`，不引 Word / PowerPoint / AutoCAD。
- 与 `xUnitHost` 同一套口径：xunit v3 直接跑 exe、`GuardedFact` 总闸门、`xunit.runner.json` 串行。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[与其他 Test 项目的分工](#与其他-test-项目的分工)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

# 离线两条（只查进程表，不碰 COM）
XUNITHOST_RUN_FACTS=1 ExcelTest/bin/Debug/net10.0/ExcelTest.exe -method "*Excel 挂回*" -noColor -showLiveOutput

# 真机：先看 EXCEL 的进程号
XUNITHOST_RUN_FACTS=1 XUNITHOST_EXCEL_PID=12345 ExcelTest/bin/Debug/net10.0/ExcelTest.exe -method "*Excel 挂回真机*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- 输入一律由环境变量给，不写死：`XUNITHOST_EXCEL_FILE`（源工作簿）、`XUNITHOST_EXCEL_PID`（借用现成实例）；没设有效值就 `Assert.Skip`。
- `-showLiveOutput` 不能省，否则看不到报告。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `ExcelAttachTest.*Excel 挂回*` | 挂回闸门：PID ≤ 0 就地拒绝、非 EXCEL 进程拒接、真机按 PID 反查同一只 | 离线两条无；真机要 `XUNITHOST_EXCEL_PID` |
| `ExcelBatchTest.1启动或挂回` → `1b打开副本` → `2批量写读 只改副本的一个格并读回` → `3保存 副本落盘` | 饿汉式打开、懒汉式关闭的最小范例：一段一个决策单元，跨进程凭交接文件续接 | `XUNITHOST_EXCEL_FILE` |
| `XhExcelFieldMoveTest.1字段移动 只读清点目标单元格` … `6字段移动 独立重开副本复核` | 字段表任务专用：只读清点 → 挂回打开 → 备份 → 写入读回 → 保存 → 副本复核 | `XUNITHOST_EXCEL_FILE` / `XUNITHOST_EXCEL_PID` |

报告一律「标题 → 事实行 → 结论」，最后一行给下一步的 `-method` 关键字。

## 与其他 Test 项目的分工

| 项目 | 管什么 |
|---|---|
| `ExcelHost`（库） | 取/建实例、认人、收尾、批量工作台（`ExcelTask`）、`BookIO`、`XlsUpgrade`、`SheetCopy` |
| `ExcelTest`（本项目，Fact） | Excel 的验证与真机任务 Fact；挂回闸门、批量交接范例、字段表 |
| `WordTest` / `PowerPointTest`（Fact） | Word 会话层（`Session.fs` 仍含 Excel 通道）与协作；Word / PowerPoint 挂回闸门与 ROT 前缀 |
| `ConvertTest` / `AcadTest` / `AccoreConsoleTest`（Fact） | 批量转换、`acad.exe` 挂回与 `Xh*`、accoreconsole 插件与无头探针 |

- 为什么分项目：Fact 要 xunit v3 + `net10.0`，`ExcelHost` 必须 `netstandard2.0` 给三家 host 复用，编制上不能合并。
- 新增 Excel Fact 写在本项目；转换归 `ConvertTest`，跨软件会话仍归 `WordTest/Session.fs`。

## 坑位

- 交接文件沿用旧路径 `%TEMP%\xUnitHost-ExcelOnlyOpen\state.txt`（`pid` / `started` / `owned` / `alerts` / `path`），迁移前落下的现场可以直接续接；改路径等于让旧交接作废。
- 读写段**不兜底打开**：目标没开就抛错，由编排层补一次打开再重跑，不在 Fact 里偷偷 `Open`。
- 默认不收摊：没有「关本 / Quit / kill」的收尾 Fact，跑完活现场与副本都留着交差。
- `DisplayAlerts` 原值只留档、不还原（`BeginBatchAsync` 接管静默），借用别人的实例时要意识到这一点。
- 字段表 Fact 带客户路径兜底，真机跑之前先设 `XUNITHOST_EXCEL_FILE`，别让它去碰默认那份。
