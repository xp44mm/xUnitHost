# Excel 执行操作步骤

> 适用：利用 Excel 软件、由 xUnit/xUnitHost 驱动 COM 有状态现场。
> 通用规则（饿汉式打开／懒汉式关闭、Fact 按决策点切、交接落盘、改前备份、开关单列）见 [xunit-execution-steps.md](../xUnitHost/xunit-execution-steps.md)，本文只写 Excel 专属部分。
> AutoCAD 侧同构流程见 [acad-execution-steps.md](../AcadHost/acad-execution-steps.md)；Word 业务链路见 [word-execution-steps.md](../WordHost/word-execution-steps.md)。

## 执行流程（`ExcelBatchTest.fs` 四段）

整个任务按决策点拆成 Fact，逐个编译、单跑。现有 `ExcelBatchTest.fs` 是最小范例，四条按序：

1. **1 启动或挂回**：按 `XUNITHOST_EXCEL_FILE` 取源文件复制到 `%TEMP%` 副本；设了 `XUNITHOST_EXCEL_PID` 就借用现成 Excel，不设就自起。把 PID、启动毫秒、归属、`DisplayAlerts` 原值、副本路径写进 `state.txt`。不打开工作簿、不写业务数据。
2. **1b 打开副本**：按交接 PID 续接，只打开副本；`OpenedByUs` 报告是本次打开还是认领现成的。源文件先复制到 `%TEMP%` 副本再 Open，打开成功即返回，不接着写、不读表，工作簿留着不关。
3. **2 批量写读**：按交接状态 `Resume` 续接，核 PID 与启动毫秒；`FindOpenBatchBookAsync` 找回工作簿（找不到就抛，不兜底打开），写一小段格、读回断言。写操作拿 `WriteReceipt`（改前／改后），读操作拿 `CellEntry`（值／公式）。改动只在内存，磁盘未动，工作簿仍开着。
4. **3 保存**：续接同一现场，保存副本，报告落盘路径、字节数、保存时间；不通过就输出差异，回到受影响的第 3 步。

链路：启动／挂回 → 打开副本 → 读写（可多轮，每轮一个 Fact）→ 保存落盘 →（需要时另起 Fact 复制并打开副本 → 读副本核对）→ 保留现场交差。

**默认没有关文件、退进程这两步**，只有确实需要时才关。旧版第 4／5 步（关文件守归属、退进程守归属）已删除。

同一 Excel 实例和工作簿按顺序、单线程使用；副本、状态、日志按任务及目标名隔离，不读上一轮残留。

## Excel 专属原则

- **`DisplayAlerts` 原值只留档、不还原**：全局静默由 `BeginBatchAsync` 接管、`FinishBatchAsync` 还原；本流程不调 `FinishBatchAsync`，因此现场会保持静默状态。`AlertsBefore` 写进 `state.txt` 并在 `Resume` 时核对，供人或模型在任务彻底结束后单独处理，不塞进某个 Fact 自动还原。这是「保留活现场」的已知代价，借用他人实例时尤其要意识到。
- **输入由环境变量给，不写死客户文件**：`XUNITHOST_EXCEL_FILE`（必填源文件）、`XUNITHOST_EXCEL_PID`（可选借用）；没设有效路径就 `Assert.Skip`，不猜路径、不新建替代现场。真机动作另有 `XUNITHOST_RUN_FACTS=1` 与 `GuardedFact` 总闸门。
- **归属只用于认人，不用于收摊**：`Owned`、`OpenedByUs` 仍写进交接并核对，但本流程**不**据此决定关本或退进程——这是与旧版「归属即权限、开关成对、谁起谁收」的关键区别。
- **交接路径固定**：`%TEMP%\xUnitHost-ExcelOnlyOpen\state.txt`，记 `pid` / `started` / `owned` / `alerts` / `path`；跨 Fact 先核 PID 与启动毫秒，对不上就 Skip 或拒接。首张表名由读写 Fact 自己取，打开 Fact 不读文档属性。
- **省资源靠收窄范围**：不再靠「关掉已完成的本」，改为把每轮操作范围收窄、用副本隔离；已打开的一律留着。默认不调用 `Workbook.Close`、`Application.Quit`，也不调用 `FinishBatchAsync`／`CloseBatchBookAsync`（理由见下表）。

## 标准函数与入场方式

标准函数与 API 见 [README.md](README.md)。

四种入场（对齐 `BatchEntry` 实际定义）：

- `StartOwn`：自起一只新 Excel，`Owned=true`；比对前后进程表，判不出是新起的就不冒充主人。
- `BorrowRunning (Some pid)`：按 PID 借用现成实例；`None` 要求机器上恰好一只，多只就拒绝猜。
- `AlreadyOpen pid`：别人已打开文件，只按 PID 挂回那只实例，`OpenedByUs=false`。
- `Resume(pid, startedMs, owned, alertsBefore)`：跨 Fact 按启动 Fact 交回的身份续接，核对不过就拒接。**注意是四个参数，`alertsBefore` 不能漏。**

**本流程不调用（仍在库中，供旧流程或其他任务使用）**：

| 函数 | 不调用的原因 |
|---|---|
| `ExcelTask.FinishBatchAsync session` | 按归属 Quit／kill 并还原 `DisplayAlerts`，属收摊动作 |
| `ExcelTask.CloseBatchBookAsync book save` | 关自己开的本，属收摊动作 |
| `BatchWriteAndReadAsync` / `ReadBookAsync` | 一次性打包读写，绕过分段小 Fact 与活现场交接 |

- `GuardedFact` 是总闸门：未设 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip，防止误跑有副作用的真机代码。
- `ExcelTask` 是唯一 COM 驱动入口（源文件 `ExcelHost/ExcelTask.fs`）；不要自己拼 `Workbook` / `Worksheet` 的开关动作、不自己起第二只实例。

## 自定义 Fact（四段命名）

读写是迭代式的：每轮写一个 Fact → 编译调用 → 看返回结果和执行副作用 → 据此写下一轮 Fact，多轮反复。中间 Fact 不掌握进程与工作簿的生命周期（借用现成现场），只在内存里的 `BatchBook` 上读写；表、地址、值变了 Fact 就换，标准函数不动。现有四段命名可直接照写（打开单列）：

```fsharp
// 1) 只启动/挂回 + 复制 %TEMP% 副本 + 写 state.txt 交接；不打开工作簿、不写业务数据
[<GuardedFact>]
member this.``1启动或挂回``() : Task = task { … }

// 1b) 只打开副本；打开成功即返回，不接着写、不读表
[<GuardedFact>]
member this.``1b打开副本``() : Task = task { … }

// 2) 只按 state 续接、写一小段格、读回断言；不存盘、不关本、不退进程
[<GuardedFact>]
member this.``2批量写读 只改副本的一个格并读回``() : Task = task { … }

// 3) 只保存副本；现场保留交差
[<GuardedFact>]
member this.``3保存 副本落盘``() : Task = task { … }
```

- 参数表、字段表和路径配置集中放置；纠正业务参数时不改通道代码。
- Fact 使用中文双反引号方法名，返回 `Task`，方法体使用 `task { … }`；等待统一用 `let!` / `do!`，不用 `let _ =` 丢弃结果。
- 一段通道一个 Fact，使用 `-method "*关键字*"` 单跑；不默认跑全部 Fact。

## 实践约束（Excel 特有）

- Excel 忙时连发 COM 调用易 `RPC_E_CALL_REJECTED`，用 `Busy.retry` 或交给 `EventPair` 等待窗口。
- 全局静默 `DisplayAlerts` 不还原，见「Excel 专属原则」。
- 副本、状态、日志按任务隔离，检查其可读取、内容完整且属于本次任务；避免读到上一轮残留。
- 读来路不明文本用 `TextFile.decodeAllLinesAsync`，源文件统一 UTF-8 BOM + CRLF。

## 命令

编译与运行见 [README.md](README.md)。四段命名取自现有 `ExcelBatchTest.fs`；实际执行以现有 Fact 名单为准。
