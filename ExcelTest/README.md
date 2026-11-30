# ExcelTest（Excel Fact 项目）

[← 返回根目录 README](../README.md)　｜　Excel 业务口径：[excelhost.md](excelhost.md)　｜　计算书规范：[Excel计算书写作规范.md](Excel计算书写作规范.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。只装 Excel 一条线的 Fact：挂回闸门、饿汉式打开／懒汉式关闭的批量交接、字段表任务。

- `ExcelHost` 是 `netstandard2.0` 库，**原地不动**；本项目调它的成品 Task（`ExcelTask`）与 `Host` 的挂回入口。
- 引用 `OsHost`（进程 / 文本 / 时钟 / 报告）与 `ExcelHost`。
- xunit v3 跑 exe、`GuardedFact` 总闸门、`xunit.runner.json` 串行。

## 执行流程

1. 检查是否有正在运行的Excel进程，如果有就借用这个进程，否则，启动一个进程备用。通过ROT获取一个Application给后续步骤备用。

2. 如果感到可能需要某个xlsx文件，就立刻去Application看是否已经有打开的xlsx文件，没有就用Application立刻打开一个。

3. 编写一个Fact在打开的文件内进行操作，用于描述你接下来对文件进行的读写存等，直到你认为需要交差给人类，或者是自己需要查看结果，思考下一步。Fact不要处理前两步骤的异常，要你（ai）自己处理它。编写好Fact执行它，你(ai)看结果。不断重复3步，必要时候打开新文件。

4. 你不关闭文件不是为了本步骤还要使用，而是留着后续步骤备用。一个例外是，你跑一个临时文件用来测试某个行为正确性这样的文件，用户也不需要阅读，后续步骤也用不着，你应该用完立刻关闭它。

5. 报告结果给人类，让人类先阅读结果，是否完成或关闭文件，还是进一步在打开的文件上进程处理。

### 提示

第1步在ExcelHost中有封装的函数：
第2步在ExcelHost中有封装的函数：
第3步的Fact写作技巧，执行方法是：

## 编译与运行

本项目一个 exe，编和跑都只碰自己这一份；`xUnitHost.slnx` 整套全编留给跨项目改动。

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"

# 只编本项目（连带 OsHost / ExcelHost），必须 0 警告 0 错误
dotnet build ExcelTest/ExcelTest.fsproj -v q

# 有哪些 Fact（当前 13 条；纯发现，不起 Excel）
ExcelTest/bin/Debug/net10.0/ExcelTest.exe -list tests -noColor

# 离线两条：只查进程表，不碰 COM（1.9 秒）
XUNITHOST_RUN_FACTS=1 ExcelTest/bin/Debug/net10.0/ExcelTest.exe -method "*Excel 挂回 本进程*" -method "*Excel 挂回 PID*" -noColor -showLiveOutput

# 真机挂回：先看 EXCEL 的进程号
XUNITHOST_RUN_FACTS=1 XUNITHOST_EXCEL_PID=12345 ExcelTest/bin/Debug/net10.0/ExcelTest.exe -method "*Excel 挂回真机*" -noColor -showLiveOutput
```

批量交接、字段表两串是**逐段跑**的链条：一段一个决策单元，每次只跑一段，报告末行给下一段的 `-method`。批量交接靠交接文件跨进程续接，字段表靠现场那只已打开的本续接。

```bash
# 批量交接：1启动或挂回 → 1b打开副本 → 2批量写读 → 3保存
XUNITHOST_RUN_FACTS=1 XUNITHOST_EXCEL_PID=12345 ExcelTest/bin/Debug/net10.0/ExcelTest.exe -method "*1启动或挂回*" -noColor -showLiveOutput

# 字段表：1 → 2 → 3 → 4 → 5 → 6，每次只把 -method 换成当前这一段
XUNITHOST_RUN_FACTS=1 XUNITHOST_EXCEL_PID=12345 ExcelTest/bin/Debug/net10.0/ExcelTest.exe -method "*2字段移动 挂回并打开字段表*" -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- `-method` 可重复给，彼此 OR；`-showLiveOutput` 不能省，否则看不到报告；段号写错就是 0 条，报告里一眼能看出来。
- **别裸跑全量**（不带 `-method`）：字段表那串会被一起带上，而它的 `XUNITHOST_EXCEL_FILE` 有兜底 `C:\崔胜利\群有\中源化学\SNCR阀门采购清单-字段表.xlsx`，会直接开真文件，`5字段移动 保存` 会真存盘。要么把 `XUNITHOST_EXCEL_FILE` 指到副本，要么只按段挑。
- `XUNITHOST_EXCEL_PID` 不给就按「机器上恰好一只 EXCEL」推断；一只都没有当场报错，绝不替人新建。读文件类 Fact 另走 `XUNITHOST_EXCEL_FILE`，没设就用上面的兜底路径。
- 字段表 `3字段移动 备份` 会把源文件先复制到 `%TEMP%\xUnitHost-fieldmove\`，失手从那儿回退。

## Fact 清单

| Fact | 干什么 | 依赖 |
|---|---|---|
| `ExcelAttachTest.*Excel 挂回*` | 挂回闸门：PID ≤ 0 就地拒绝、非 EXCEL 进程拒接、真机按 PID 反查同一只 | 离线两条无；真机要 `XUNITHOST_EXCEL_PID` |
| `ExcelBatchTest.1启动或挂回` → `1b打开副本` → `2批量写读 只改副本的一个格并读回` → `3保存 副本落盘` | 饿汉式打开、懒汉式关闭的最小范例：一段一个决策单元，跨进程凭交接文件续接 | `XUNITHOST_EXCEL_FILE` |
| `XhExcelFieldMoveTest.1字段移动 只读清点目标单元格` … `6字段移动 独立重开副本复核` | 字段表任务专用：只读清点 → 挂回打开 → 备份 → 写入读回 → 保存 → 副本复核 | `XUNITHOST_EXCEL_FILE` / `XUNITHOST_EXCEL_PID` |

报告的大纲为「标题 → 事实行 → 结论」，最后一行给下一步的 `-method` 关键字。

## 与其他 Test 项目的分工

| 项目 | 管什么 |
|---|---|
| `ExcelHost`（库） | 取/建实例、认人、收尾、批量工作台（`ExcelTask`）、`BookIO`、`XlsUpgrade`、`SheetCopy` |
| `ExcelTest`（本项目，Fact） | Excel 的验证与真机任务 Fact；挂回闸门、批量交接范例、字段表 |
| `WordTest` / `PowerPointTest`（Fact） | Word 会话层（`Session.fs` 仍含 Excel 通道）与协作；Word / PowerPoint 挂回闸门与 ROT 前缀 |
| `ConvertTest` / `AcadTest` / `AccoreConsoleTest`（Fact） | 批量转换、`acad.exe` 挂回与 `Xh*`、accoreconsole 插件与无头探针 |

- 新增 Excel Fact 写在本项目；转换归 `ConvertTest`，跨软件会话仍归 `WordTest/Session.fs`。

## 坑位

- 交接文件路径 `%TEMP%\xUnitHost-ExcelOnlyOpen\state.txt`（`pid` / `started` / `owned` / `alerts` / `path`）。
- 读写段**不兜底打开**：目标没开就抛错，由编排层补一次打开再重跑，不在 Fact 里偷偷 `Open`。
- 默认不收摊：没有「关本 / Quit / kill」的收尾 Fact，跑完活现场与副本都留着交差。
- `DisplayAlerts` 原值只留档、不还原（`BeginBatchAsync` 接管静默），借用别人的实例时要意识到这一点。
- 字段表 Fact 带客户路径兜底，真机跑之前先设 `XUNITHOST_EXCEL_FILE`，别让它去碰默认那份。
