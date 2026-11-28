# ExcelHost

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`netstandard2.0`。Excel 取实例、身份、收尾和专属实现。

> 本文档已从 `ExcelHost/` 移入 `ExcelTest/excelhost.md`；Excel 的 Fact 清单见 [ExcelTest/README.md](README.md)。

**目录**：[概览](#概览)｜[执行流程](#执行流程)｜[excel-专属原则](#excel-专属原则)｜[批量工作台](#批量工作台)｜[技巧与坑位](#技巧与坑位)｜[api](#api)

## 概览

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Excel | `ExcelHost.ExcelTask.GetApplicationAsync : int -> Task<Application>` | `EXCEL` |

- 挂回唯一入口 `ExcelTask.GetApplicationAsync pid`；用 `Application.Hwnd → PID` 硬核，不新建、不 Quit、不 kill。
- ROT 项可能是 Workbook 而不是 Application（`Host.findOnSta` 已从 `Workbook.Application` 认人）。
- 映像名 `ExcelHost.Host.SelfImage = "EXCEL"`；真机闸门 `XUNITHOST_EXCEL_PID`，验证 `-method "*Excel 挂回*"`。
- 起或取用 `GetOrCreateApplicationAsync()`；已在固定 STA 内用 `getOrCreateOnSta()`，不要自己 `Com.create`。
- 挂回统一规则见[根目录 README](../README.md)；公共坑位见 [xUnitHost README](../docs/writing-facts.md)。
- 加载项自检 Fact：`-method "*加载项真生效*"`，断言 `ExcelVSTO Connect=true`、`ExcelDNA6 Installed=true`、`area(2,3)=6`；只结束自己新起的 PID。

## 执行流程

按决策点拆成 Fact，逐个编译、单跑。现有 `ExcelBatchTest.fs`（本项目）是最小范例，四条按序：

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

## 批量工作台

四种入场（对齐 `BatchEntry` 实际定义）：

- `StartOwn`：自起一只新 Excel，`Owned=true`；比对前后进程表，判不出是新起的就不冒充主人。
- `BorrowRunning (Some pid)`：按 PID 借用现成实例；`None` 要求机器上恰好一只，多只就拒绝猜。
- `AlreadyOpen pid`：别人已打开文件，只按 PID 挂回那只实例，`OpenedByUs=false`。
- `Resume(pid, startedMs, owned, alertsBefore)`：跨 Fact 按启动 Fact 交回的身份续接，核对不过就拒接。**注意是四个参数，`alertsBefore` 不能漏。** 状态落 `%TEMP%\xh-batch-<case>.handoff.txt`（pid/started/owned/mode/path），UTF-8 BOM+CRLF，收摊后删。

**本流程不调用（仍在库中，供旧流程或其他任务使用）**：

| 函数 | 不调用的原因 |
|---|---|
| `ExcelTask.FinishBatchAsync session` | 按归属 Quit／kill 并还原 `DisplayAlerts`，属收摊动作 |
| `ExcelTask.CloseBatchBookAsync book save` / `CloseOpenedBookAsync path save` | 关自己开的本，属收摊专用 |
| `BatchWriteAndReadAsync` / `ReadBookAsync` | 一次性打包读写，绕过分段小 Fact 与活现场交接 |

- `GuardedFact` 是总闸门：未设 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip，防止误跑有副作用的真机代码。
- `ExcelTask` 是唯一 COM 驱动入口（源文件 `ExcelHost/ExcelTask.fs`）；不要自己拼 `Workbook` / `Worksheet` 的开关动作、不自己起第二只实例。
- 归属只用于认人：`Owned` 才允许动自己起的 PID，`OpenedByUs` 才允许关自己开的本；借用／已打开实例一个字不动。
- 写前 `ensureXllOnSta` 自检 `area(2,3)=6`，缺则从注册表 `OPEN=/R` 补 `RegisterXLL`；借用实例刚 Open 完偶发 `0x800A03EC`，`WriteCellsAsync` 逐格短重试 3 次并带「表!地址」报错；写期间 mtime 漂移即停手。
- 验证：`ExcelBatchTest.fs` 四条 `GuardedFact` 全绿——四段各跑一次独立 exe，靠 handoff 跨进程续接；读写 Fact 不存盘、不关本、不碰进程。

自定义 Fact 的四段命名可直接照写（打开单列）：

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

## 技巧与坑位

**公式、XLL 与单元格**

- 批量写公式用 `Range.Formula2`；`Formula` 可能给自定义函数补 `@`。spill 锚点写前 `ClearContents`；写完逐格扫 `Range(addr).Text` 有无 `#`。
- XLL 名在公式栏不带前缀，磁盘 XML 可能存 `_xll.`；数组函数是单锚点 + `<f t="array" ref="...">`。
- `#NAME?`／`-2146826259` 先查该 Excel 进程是否加载插件；拿到 app 后用 `Evaluate` 探 `空气体积成分`／`gasMoleEnthalpy`。
- `0x800A03EC` 或静默 `#NAME?` 也可能是把以 `=` 开头的说明文本当公式。
- `UsedRange.Value2` 的二维数组下界是 1，用 `GetLowerBound` / `GetUpperBound` 遍历。
- `Workbooks.Add()` 偶发 `0x800AC472` 可局部重试；加表先 Add 再 `Move(Missing, 目标表)`，Move 包 try。
- 同会话起不出两本同名工作簿（Open 可能静默 null），先 `File.Copy` 成带来源标记的副本。
- Excel COM 参数按值 `object`，例如 `book.SaveAs(box path, box 51)`；不要照 Word 传 `&x`。
- Excel 忙时连发 COM 调用易 `RPC_E_CALL_REJECTED`，用 `Busy.retry` 或交给 `EventPair` 等待窗口。

**含 `_xll.` 公式的真表：别挂回用户 automation 实例**

- 用户开着的 Excel 常是 `/automation` 起的，XLL 加载项**没加载**：`Evaluate("area(2,3)")` 返回 -2146826259（`#NAME?`），但 COMAddIns/Installed 勾可能仍显示已装。
- 挂回这种实例改含 `_xll.` 公式的工作簿并 Save：依赖 XLL 的连锁值与缓存被写成 `#NAME?`，`Formula2` 文本虽保留 `_xll.` 前缀，缓存全废，手填规格文本也会被写入 -2146826259。
- 正解：改真表用**自起正常实例**（`LaunchNewOnSta`，走 `EXCEL.EXE /x`），先 `Evaluate("area(2,3)")="6"` 自检；只关自己起的 PID，不碰用户实例。收尾 `try/finally` 里 closeBook + QuitWithoutSaving + `Process.kill(waitGone)`。
- 若已污染：从临时备份还原原件再重做；用户实例里打开的工作簿要先 `closeBook(false)` 才能覆盖磁盘文件（否则 Device or resource busy）。
- 用户 automation 实例「装了但没生效」的修复：COM 附加后 `app.RegisterXLL("<完整xll路径>")` → 返回 true，裸函数名立刻恢复。路径来自注册表 `HKCU\Software\Microsoft\Office\16.0\Excel\Options` 的 `OPEN=/R "..."`；本例为 `C:\Application Data\GitHub\xp44mm\ExcelDNA6\ExcelDNA6\bin\Debug\net10.0-windows\ExcelDNA6-AddIn64.xll`。
- 验证只看裸名 `area(2,3)=6`、`perimeter(3,2)=10`；`_xll.*` 前缀 `Evaluate` 报 `#NAME?` 是**正常现象**（`_xll.` 只是磁盘 XML 存储前缀），不要据此判断加载失败。
- 「py 打开 xlsx 破坏 XLL/VSTO」是误解：加载项是 Excel 应用程序级，不在 xlsx 内部（xlsx 标准部件里没有 vsto/xll/custom 部件）；`#NAME?` 先查实例 `Evaluate` 与文件内部部件，别归因 py。

**静默接管与还原**

- 全局静默已下沉标准函数：`BeginBatchAsync` 四种入场统一记 `app.DisplayAlerts` 原值 → 设 `false`，存进 `BatchSession.AlertsBefore`；`FinishBatchAsync` 还原 `session.AlertsBefore`（还原原值，非固定 true）。
- `BatchEntry.Resume` 的 `alertsBefore` 参数：跨 Fact 续接原值走 handoff 传，不重新记（续接时已是 false，重记会丢原值）。handoff 增 `alerts=%b` 行。
- 操作 Fact 假定环境已静默，不再自己开关 `DisplayAlerts`。挂回用户实例别设 `Visible=false`；`Host.quieten` 仅自起实例用。
- `ScreenUpdating <- false` 可选（大块写提速），用完要还原；用户正看着屏幕时慎用。
- 验证 Fact：`SncrValveMergeTest.``SNCR字段表 DisplayAlerts下沉自检``（自起实例 Begin 后 false / AlertsBefore=true，Finish 还原）。
- 已知现象：自起实例 Finish 的 Quit 会触发 ExcelDNA `RunMacroSynchronization` 原生崩溃（0xC0000005），测试仍通过（kill 兜底）。

**转换与真文件**

- `BookIO.fs` + `XlsUpgrade.fs`：无宏 `.xls → .xlsx`，有宏 → `.xlsm`；判不出宏就失败并保留原件，转 `.xlsm` 后复核 `HasVBProject`，可另查 zip 内 `xl/vbaProject.bin`。
- `SheetCopy.fs` 用于直接 SaveAs 会报错或崩溃的老表：逐张 `Worksheet.Copy` 到副本，再删图表／图片／控件／OLE／批注／条件格式／数据验证／超链接／查询表／智能表／数据透视表，只留公式与普通单元格格式；原件只读。
- 挂回式转换只关自己打开的那本；打开老 `.xls` 可能改写原件，失败前从备份还原；卡住不要擅自杀用户 Excel。
- 内容指纹只比「表名 + 格子值」：UsedRange 行列数可能因空格式列变化；只有格式的空表消失不算内容丢失。
- 转一份读回比一份，只删 `Convert.canDelete` 通过且已备份者；逐格报告改前／读回，Save 后必要时查 `xl/worksheets/*.xml`。
- 不自行生成 PDF 检查，不做未要求的格式修饰；内容正确性优先。

## API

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
ExcelTask.ReadBookAsync          : string -> Task<BookSnapshot>                       // 读整本快照（含 ToText）
ExcelTask.RestoreExcelAsync      : unit -> Task<RestoreResult>                        // 关所有 Excel → /x 重起 → 自检
ExcelTask.BatchWriteAndReadAsync : string -> WriteCommand list -> Task<BatchWriteResult>
```

- 自起 Excel 必须走正常 `EXCEL.EXE /x`（`Host.LaunchNewOnSta`，`Host.runOnce` 同路），不能 `Com.create`：`/automation` 实例里 ExcelDNA XLL 虽 `Installed=true`，但 `Evaluate("area(2,3)")` 返回 `#NAME?`（错误号 -2146826259），ExcelVSTO `Connect=true` 也只在正常启动时成立。判加载项要看函数求值，别只看 Options 对话框的勾。
- 确实需要收摊时，自己起的实例先 `Workbook.Close(SaveChanges=false)` 再 Quit；若 RCW 仍持有导致不退，只对自己新起 PID 按既有 Host 收尾流程处理。
- `Restore` 用 `Process.kill` 强关所有 EXCEL（COM Quit 对 automation 实例会触发加载项回调挂死，实测卡 4 分钟）；整件事做**单个 `STA.runAsync` work**（多个 runAsync 连续 `let!` 有续体自等风险）；XLL 没起来就从注册表 `OPEN=/R` 解析路径 `RegisterXLL` 兜底。
- `BatchWrite` 写前强制 `area(2,3)=6` 自检，不合格直接拒绝——防 `_xll.` 缓存被写成 `#NAME?`。
- `Formula2` 显示裸名 `perimeter`／`area`，`_xll.` 只是磁盘 XML 存储前缀；测公式格别匹配 `_xll.`。
- `BookIO`：`openBook` / `closeBook` / `bookPrint` / `hasVba` / `readPrint` / `detectMacro` / `stageFor` / `cleanupStage`。
- `XlsUpgrade`：无宏 `.xls → .xlsx`，有宏 → `.xlsm`；`XlsUpgrade.route : bool -> Route`、`convert`。
- 读来路不明文本用 `TextFile.decodeAllLinesAsync`，源文件统一 UTF-8 BOM + CRLF。
- Fact 与代码规范见 [xUnitHost README](../docs/writing-facts.md)。
