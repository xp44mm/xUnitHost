# Excel 长期笔记

只处理 Excel 时读本文件；公共规则见 [MEMORY.md](../.workbuddy/memory/MEMORY.md)，动手前读 [Excel 技巧](../.workbuddy/skills/office-host-collaboration/references/excel.md)。真机执行流程见 [excel-execution-steps.md](excel-execution-steps.md)。

## ExcelTask 常用工具（2026-11-20，全程 COM 不用 python）
- `ExcelHost.ExcelTask` 新增成品 Task：`ReadBookAsync(path)` 读整本→BookSnapshot（含 ToText）；`RestoreExcelAsync()` 关所有 Excel→/x 重起→area(2,3)=6 + VSTO Connect 自检；`BatchWriteAndReadAsync(path,writes)` 写前 XLL 自检→备份→批量写→Save→读回快照+回执。第1项取/挂实例是已有 GetApplicationAsync/GetOrCreateApplicationAsync。

- Restore 用 `Process.kill` 强关所有 EXCEL（COM Quit 对 automation 实例会触发加载项回调挂死，实测卡 4 分钟）；整件事做**单个 STA.runAsync work**（多个 runAsync 连续 let! 有续体自等风险）；XLL 没起来从注册表 `HKCU\...\Excel\Options` 的 `OPEN=/R "....xll"` 解析路径 RegisterXLL 兜底。
- BatchWrite 写前强制 area(2,3)=6 自检，不合格直接拒绝——防 _xll. 缓存被写成 #NAME?（见上文污染教训）。
- `Formula2` 显示裸名 perimeter/area，_xll. 只是磁盘 XML 存储前缀；测公式格别匹配 _xll.。

## 批量基础操作：三种情况（2026-11-20）
- `ExcelTask` 批量入口：`BeginBatchAsync (StartOwn | BorrowRunning pid? | AlreadyOpen pid | Resume(pid,startedMs,owned))` → `BatchSession{App;Pid;StartedMs;Owned;Entry}`；`OpenBatchBookAsync`（记 OpenedByUs）/ `FindOpenBatchBookAsync`（找不到绝不 Open）→ `BatchBook`；`EnsureXllAsync` → `ReadCellsAsync` / `WriteCellsAsync` → `SaveBatchBookAsync` / `CloseBatchBookAsync save`（守归属）/ `CloseOpenedBookAsync path save`（收摊专用）→ `FinishBatchAsync`。全部 COM 是一件 STA 活，只回纯数据；跨轮用 RCW 仍包 `STA.run`。
- `Resume` 是跨 Fact 续接入口：核 PID 活着 + 启动毫秒吻合，不符拒接、绝不新建；状态落 `%TEMP%\xh-batch-<case>.handoff.txt`（pid/started/owned/mode/path），UTF-8 BOM+CRLF，收摊后删。
- 归属即权限：`Owned` 才 Quit/kill 自己 PID；`OpenedByUs` 才允许 `CloseBatchBookAsync`；情况3 的已打开工作簿主动 Close 会被拒，Finish 对借用/已打开实例一个字不动。
- 写前 `ensureXllOnSta` 自检 area(2,3)=6，缺则从注册表 `OPEN=/R` 补 RegisterXLL；借用实例刚 Open 完偶发 0x800A03EC，`WriteCellsAsync` 逐格短重试 3 次并带表!地址报错；写期间 mtime 漂移即停手。
- 验证：`xUnitHost/ExcelBatchTest.fs` 九条 GuardedFact 全绿——三种情况各拆「启动 / 操作 / 收摊」三个独立 exe 运行，靠 handoff 跨进程续接；读写 Fact 不存盘不关本不碰进程。原则已写进总技巧 `SKILL.md`（四家通用）。

## 自起实例的加载项（2026-11-19）
- `GetOrCreateApplicationAsync` / `Host.runOnce` 起新 Excel 已改为 `Host.LaunchNewOnSta`：正常 `EXCEL.EXE /x` + ROT 按 PID 挂回，不再 `Com.create`。
- 原因：`CoCreateInstance` 的 `/automation` 实例中 ExcelDNA6 XLL 显示 `Installed=true` 但 `area(2,3)` 是 `#NAME?`；正常启动求值得 6，ExcelVSTO `Connect=true`。
- `Host.findOnSta` 现在也认 ROT 里的 Workbook 项（`Workbook.Application`）；正常启动的 Excel 常只登记 Workbook 名（如「工作簿1」）。

## 挂回与身份

- 挂回唯一入口：`ExcelHost.ExcelTask.GetApplicationAsync pid`；用 `Application.Hwnd → PID` 硬核，不新建、不 Quit、不 kill。
- 起或取：`GetOrCreateApplicationAsync()`；已在固定 STA 上用 `getOrCreateOnSta()`，不要自己 `Com.create`。
- 映像名 `ExcelHost.Host.SelfImage = "EXCEL"`；真机闸门 `XUNITHOST_EXCEL_PID`，验证 `-method "*Excel 挂回*"`。

## 公式、XLL 与单元格

- 批量写公式用 `Formula2`；`Formula` 可能给自定义函数补 `@`。spill 锚点写前 `ClearContents`。
- XLL 名在公式栏不带前缀，磁盘 XML 可能存 `_xll.`；数组函数是单锚点 + `<f t="array" ref="...">`。
- `#NAME?`／`-2146826259` 先查当前 Excel 进程是否加载插件，用 `Evaluate` 探测；`0x800A03EC` 或静默 `#NAME?` 也可能是把以 `=` 开头的说明文本当公式。
- `UsedRange.Value2` 二维数组下界是 1；比较 `.xls`／`.xlsx` 内容只比表名 + 格子值，不拿 UsedRange 尺寸当指纹。
- 同会话开不出两本同名工作簿时先 `File.Copy` 成带来源标记的副本。
- `Workbooks.Add()` 偶发 `0x800AC472` 可局部重试；加表先 Add 再 `Move(Missing, 目标表)`，Move 包 try。

## 含 _xll. 公式的真表：别挂回用户 automation 实例（2026-11-20）
- 用户开着的 Excel 常是 `/automation` 起的，XLL 加载项**没加载**：`Evaluate("area(2,3)")` 返回 -2146826259（#NAME?），但 COMAddIns/Installed 勾可能仍显示已装。
- 挂回这种实例改含 `_xll.` 公式的工作簿并 Save：依赖 XLL 的连锁值与缓存被写成 #NAME?，`Formula2` 文本虽保留 `_xll.` 前缀，缓存全废，手填规格文本也会被写入 -2146826259。
- 正解：改真表用**自起正常实例**（`LaunchNewOnSta`，走 `EXCEL.EXE /x`），先 `Evaluate("area(2,3)")="6"` 自检；只关自己起的 PID，不碰用户实例。收尾 `try/finally` 里 closeBook + QuitWithoutSaving + `Process.kill(waitGone)`。
- 若已污染：从临时备份还原原件再重做；用户实例里打开的工作簿要先 `closeBook(false)` 才能覆盖磁盘文件（否则 Device or resource busy）。
- 用户 automation 实例"装了但没生效"的修复（2026-11-20）：COM 附加后 `app.RegisterXLL("<完整xll路径>")` → 返回 true，裸函数名立刻恢复。本例路径 `C:\Application Data\GitHub\xp44mm\ExcelDNA6\ExcelDNA6\bin\Debug\net10.0-windows\ExcelDNA6-AddIn64.xll`，注册表来源 `HKCU\Software\Microsoft\Office\16.0\Excel\Options` 的 `OPEN=/R "..."`。验证只看裸名 `area(2,3)=6`、`perimeter(3,2)=10`；`_xll.*` 前缀 Evaluate 报 #NAME? 是**正常现象**（`_xll.` 只是磁盘 XML 存储前缀，Excel 公式栏显示裸名），不要据此判断加载失败。
- "py 打开 xlsx 破坏 XLL/VSTO"是误解：加载项是 Excel 应用程序级，不在 xlsx 内部（xlsx 标准部件里没有 vsto/xll/custom 部件）；py 读写文件碰不到加载项。`#NAME?` 先查实例 Evaluate 与文件内部部件，别归因 py。

## 转换与真文件

- `ExcelHost/BookIO.fs` + `XlsUpgrade.fs`：无宏 `.xls → .xlsx`，有宏 → `.xlsm`；判不出宏就失败并保留原件，转 `.xlsm` 后复核 `HasVBProject`。
- `ExcelHost/SheetCopy.fs` 用于直接 SaveAs 会报错或崩溃的老表：逐张 `Worksheet.Copy` 到副本，只留公式与普通单元格格式，原件只读。
- 挂回式转换只关自己打开的那本；打开老 `.xls` 可能改写原件，失败前从备份还原。
- 转一份读回比一份，只删 `canDelete` 判定通过者，删前备份。
- 不自行生成 PDF 检查，不做未要求的格式修饰；内容正确性优先。

## 静默接管与还原（2026-11-23）

- 全局静默已下沉标准函数：`BeginBatchAsync` 四种入场统一记 `app.DisplayAlerts` 原值 → 设 `false`，存进 `BatchSession.AlertsBefore`；`FinishBatchAsync` 还原 `session.AlertsBefore`（还原原值，非固定 true）。
- `BatchEntry.Resume` 加 `alertsBefore` 参数：跨 Fact 续接原值走 handoff 传，不重新记（续接时已是 false，重记会丢原值）。handoff 增 `alerts=%b` 行。
- 操作 Fact 假定环境已静默，不再自己开关 DisplayAlerts。挂回用户实例别设 `Visible=false`；`Host.quieten` 仅自起实例用。
- 验证 Fact：`SncrValveMergeTest.``SNCR字段表 DisplayAlerts下沉自检``（自起实例 Begin 后 false / AlertsBefore=true，Finish 还原）。
- 已知现象：自起实例 Finish 的 Quit 会触发 ExcelDNA `RunMacroSynchronization` 原生崩溃（0xC0000005），测试仍通过（kill 兜底）。
