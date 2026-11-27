# Excel 技巧

公共闭环见 [SKILL.md](../.workbuddy/skills/office-host-collaboration/SKILL.md)。代码规范与 API 见 [README.md](../README.md)。只有 Excel 任务读本文件。

## 挂回与身份

- 挂回只用 `GetApplicationAsync pid`：前置 PID 闸门 → 固定 STA → ROT 现成实例 → `Application.Hwnd → PID` 硬核；不新建、不 Quit、不 kill。ROT 项可能是 Workbook 而不是 Application（`findOnSta` 已从 `Workbook.Application` 认人）。
- 起或取用 `GetOrCreateApplicationAsync()`；已在固定 STA 内用 `getOrCreateOnSta()`，不要自己 `Com.create`。
- **自起 Excel 必须走正常 `EXCEL.EXE /x`**（`Host.LaunchNewOnSta`），不能用 `Com.create`：`/automation` 实例里 ExcelDNA XLL 虽显示 Installed=true，但 `Evaluate("area(2,3)")` 返回 `#NAME?`（错误号 -2146826259）；正常启动才真加载，且 ExcelVSTO `Connect=true`。判加载项要看函数求值，别只看 Options 对话框的勾。
- 验证 Fact：`-method "*加载项真生效*"`，断言 `ExcelVSTO Connect=true`、`ExcelDNA6 Installed=true`、`area(2,3)=6`；只结束自己新起的 PID。
- 真机闸门 `XUNITHOST_EXCEL_PID`；验证 `-method "*Excel 挂回*"`。
- 可用 Word/Excel 合作会话；按地址回来只 resolve，不新建。

## 公式、XLL 与单元格

- 批量写公式用 `Range.Formula2`；`Formula` 可能给自定义函数补 `@`。
- spill 锚点写前 `ClearContents`；写完逐格扫 `Range(addr).Text` 有无 `#`。
- XLL 名在公式栏不带前缀，磁盘 XML 可能存 `_xll.`；数组函数是单锚点 + `<f t="array" ref="...">`。
- `#NAME?`／`-2146826259` 先查该 Excel 进程是否加载插件；拿到 app 后用 `Evaluate` 探 `空气体积成分`／`gasMoleEnthalpy`。
- `0x800A03EC` 或静默 `#NAME?` 也可能是把以 `=` 开头的说明文本当公式。
- `UsedRange.Value2` 的二维数组下界是 1，用 `GetLowerBound` / `GetUpperBound` 遍历。
- `Workbooks.Add()` 偶发 `0x800AC472` 可局部重试；加表先 Add 再 `Move(Missing, 目标表)`，Move 包 try。
- 同会话起不出两本同名工作簿（Open 可能静默 null），先 `File.Copy` 成带来源标记的副本。
- Excel COM 参数按值 `object`，例如 `book.SaveAs(box path, box 51)`；不要照 Word 传 `&x`。

## 退出与真文件

默认不关（懒汉式关闭）；以下只在确实需要关闭时才做。

- 自己起的实例先 `Workbook.Close(SaveChanges=false)` 再 Quit。若 RCW 仍持有导致不退，只对自己新起 PID 按既有 Host 收尾流程处理。
- 挂回用户 Excel 时只关自己打开的那本，绝不 Quit／kill 整个 Excel。
- 改真表先备份、逐格报告改前／读回、Save 后读回；必要时查 `xl/worksheets/*.xml`。
- 不自行生成 PDF 检查，不做未要求的格式修饰。

## 静默接管与还原

全局静默已下沉到标准函数，操作 Fact 假定环境已配好，别再各自开关 DisplayAlerts：

- `BeginBatchAsync`（四种入场）接管时统一：`app.DisplayAlerts` 记原值 → 设 `false`，原值存进 `BatchSession.AlertsBefore`。
- `FinishBatchAsync` 只在确实需要收摊时才调；它还原 `app.DisplayAlerts <- session.AlertsBefore`（还原原值，不是固定设回 true）。
- 跨 Fact 续接时原值走 handoff 传（`Resume(..., alertsBefore)`），不是每次挂回重新记——否则续接时已 false，原值就丢了。
- 别设 `app.Visible <- false`（藏用户窗口）；`Host.quieten` 是自起实例专用，挂回用户实例别用。
- `ScreenUpdating <- false` 可选（大块写提速），要还原；用户正看着屏幕时慎用。

## XLS 升级与逐页抄

- 无宏 `.xls → .xlsx`，有宏 → `.xlsm`；判不出宏失败并保留原件，绝不猜没宏。
- `.xlsm` 转后读回 `HasVBProject`，可另查 `xl/vbaProject.bin`。
- 内容指纹只比「表名 + 格子值」：UsedRange 行列数可能因空格式列变化；只有格式的空表消失不算内容丢失。
- `ExcelHost/SheetCopy.fs`：直接 SaveAs 会报错或崩溃的老表逐张 `Worksheet.Copy` 进副本，再删图表／图片／控件／OLE／批注／条件格式／数据验证／超链接／查询表／智能表／数据透视表，只留公式与普通单元格格式；原件只读。
- 打开老 `.xls` 可能改写原件，失败前从备份还原；卡住不要擅自杀用户 Excel。
- 转一份读回比一份，只删 `Convert.canDelete` 通过且已备份者。
