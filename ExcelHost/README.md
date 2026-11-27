# ExcelHost

[← 返回根目录 README](../README.md)　｜　相关文档：[excel.md](excel.md)、[excel-tips.md](excel-tips.md)、[excel-execution-steps.md](excel-execution-steps.md)。

**定位**：`netstandard2.0`。Excel 取实例、身份、收尾和专属实现。

## 挂回入口

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Excel | `ExcelHost.ExcelTask.GetApplicationAsync : int -> Task<Application>` | `EXCEL` |

挂回统一规则见 [根目录 README](../README.md)；公共坑位见 [xUnitHost README](../xUnitHost/README.md)。

## Excel（`ExcelHost/ExcelTask.fs` + `BookIO.fs`）

```fsharp
// 挂回 / 起
ExcelTask.GetApplicationAsync        : int -> Task<Application>   // 按 PID 挂回，不新建不 Quit
ExcelTask.GetOrCreateApplicationAsync: unit -> Task<Application> // 有就复用，没有才 /x 起
ExcelTask.getOrCreateOnSta           : unit -> Application        // 已在固定 STA 内用

// 批量工作台（四种入场）
ExcelTask.BeginBatchAsync (StartOwn | BorrowRunning pid? | AlreadyOpen pid | Resume(pid, startedMs, owned, alertsBefore)) : Task<BatchSession>
ExcelTask.OpenBatchBookAsync    : BatchSession -> string -> Task<BatchBook>      // 打开，已开就认领
ExcelTask.FindOpenBatchBookAsync: BatchSession -> string -> Task<BatchBook>      // 只找已开，绝不 Open
ExcelTask.EnsureXllAsync        : BatchSession -> Task<bool>                     // area(2,3)=6 自检
ExcelTask.WriteCellsAsync       : BatchBook -> WriteCommand list -> Task<WriteReceipt list>
ExcelTask.ReadCellsAsync        : BatchBook -> (string*string) list -> Task<CellEntry list>
ExcelTask.SaveBatchBookAsync    : BatchBook -> Task<unit>
ExcelTask.CloseBatchBookAsync   : BatchBook -> bool -> Task<unit>   // 守归属；收摊抓手，默认不调
ExcelTask.FinishBatchAsync      : BatchSession -> Task<BatchFinish> // 按归属收尾；默认不调

// 一次性工具
ExcelTask.ReadBookAsync          : string -> Task<BookSnapshot>                       // 读整本快照
ExcelTask.RestoreExcelAsync      : unit -> Task<RestoreResult>                        // 关所有 Excel → /x 重起 → 自检
ExcelTask.BatchWriteAndReadAsync : string -> WriteCommand list -> Task<BatchWriteResult>
```

- 自起 Excel 必须走正常 `EXCEL.EXE /x`（`Host.LaunchNewOnSta`），不能 `Com.create`：`/automation` 实例里 ExcelDNA XLL 虽 `Installed=true`，但 `Evaluate("area(2,3)")` 返回 `#NAME?`。
- `BookIO`：`openBook` / `closeBook` / `bookPrint` / `hasVba` / `readPrint` / `detectMacro` / `stageFor` / `cleanupStage`。
- `XlsUpgrade`：无宏 `.xls → .xlsx`，有宏 → `.xlsm`；`XlsUpgrade.route : bool -> Route`、`convert`。
