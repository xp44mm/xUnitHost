# Excel 技巧

公共闭环见 [../SKILL.md](../SKILL.md)。只有 Excel 任务读本文件；公共会话或底层问题再查 [api.md](api.md) / [gotchas.md](gotchas.md)。

## 入口与身份

```fsharp
ExcelHost.ExcelTask.GetApplicationAsync      : int -> Task<Application>
ExcelHost.ExcelTask.GetOrCreateApplicationAsync : unit -> Task<Application>
ExcelHost.ExcelTask.getOrCreateOnSta            : unit -> Application
ExcelHost.Host.TryGetRunningApplication         : unit -> Application option
ExcelHost.Host.CloseAllWorkbooksWithoutSaving   : Application -> int
ExcelHost.Host.QuitWithoutSaving                : Application -> unit
ExcelHost.Host.SelfImage = "EXCEL"
```

- 挂回只用 `GetApplicationAsync pid`：前置 PID 闸门 → 固定 STA → ROT 现成实例 → `Application.Hwnd → PID` 硬核；不新建、不 Quit、不 kill。ROT 项可能是 Workbook 而不是 Application（`findOnSta` 已从 `Workbook.Application` 认人）。
- 起或取用 `GetOrCreateApplicationAsync()`；已在固定 STA 内用 `getOrCreateOnSta()`，不要自己 `Com.create`。
- **自起 Excel 必须走正常 `EXCEL.EXE /x`**（`Host.LaunchNewOnSta`），不能用 `Com.create`：`/automation` 实例里 ExcelDNA XLL 虽显示 Installed=true，但 `Evaluate("area(2,3)")` 返回 `#NAME?`（错误号 -2146826259）；正常启动才真加载，且 ExcelVSTO `Connect=true`。判加载项要看函数求值，别只看 Options 对话框的勾。
- 验证 Fact：`-method "*加载项真生效*"`，断言 `ExcelVSTO Connect=true`、`ExcelDNA6 Installed=true`、`area(2,3)=6`；只结束自己新起的 PID。
- 真机闸门 `XUNITHOST_EXCEL_PID`；验证 `-method "*Excel 挂回*"`。
- 可用 Word/Excel 合作会话；按地址回来只 resolve，不新建。

## 真表 Fact 示例

```fsharp
namespace XUnitHost

open System
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type ExcelCellEditTest(output: ITestOutputHelper) =

    [<Fact>]
    member this.``Excel 挂回真表 三处改动逐格留痕可交接``() : Task =
        task {
            Report.title output "Excel　挂回真表：只改点名三格，改前 / 读回逐条在案"
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"
            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：这条要挂在活着的 Excel 上")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let book = STA.run(fun () -> app.ActiveWorkbook)
            let sheet = STA.run(fun () -> book.ActiveSheet :?> Microsoft.Office.Interop.Excel.Worksheet)
            let fullName = STA.run(fun () -> book.FullName)
            Report.line output "认人" (sprintf "PID %d　%s" pid fullName)

            // 真改前先按项目约定备份原件。
            for addr, wanted in [ "D9", "0.85"; "D10", "1.20"; "E10", "0.35" ] do
                let before = STA.run(fun () -> string sheet.Range(addr).Value2)
                Report.line2 output "改前" addr before
                STA.run(fun () -> sheet.Range(addr).Value2 <- box wanted)
                let readBack = STA.run(fun () -> string sheet.Range(addr).Value2)
                Report.line2 output "读回" addr readBack
                Should.equal wanted readBack

            STA.run(fun () -> book.Save())
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：三格改前 / 读回逐条在案，照报告核对磁盘文件即可"
        }
```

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

- 自己起的实例先 `Workbook.Close(SaveChanges=false)` 再 Quit。若 RCW 仍持有导致不退，只对自己新起 PID 按既有 Host 收尾流程处理。
- 挂回用户 Excel 时只关自己打开的那本，绝不 Quit／kill 整个 Excel。
- 改真表先备份、逐格报告改前／读回、Save 后读回；必要时查 `xl/worksheets/*.xml`。
- 不自行生成 PDF 检查，不做未要求的格式修饰。

## XLS 升级与逐页抄

实现：`ExcelHost/BookIO.fs` + `XlsUpgrade.fs`（host 库末尾）。

```fsharp
ExcelHost.BookIO.openBook / closeBook / bookPrint / hasVba / stageFor / cleanupStage
ExcelHost.BookIO.readPrint   : Application -> string -> string
ExcelHost.BookIO.detectMacro : Application -> string -> Result<bool,string>
ExcelHost.XlsToXlsx.format / targetOf / convert // 51，无宏；带宏拒单
ExcelHost.XlsToXlsm.format / targetOf / convert // 52，复核 VBA
ExcelHost.XlsUpgrade.Route = Xlsx | Xlsm
ExcelHost.XlsUpgrade.route  : bool -> Route
ExcelHost.XlsUpgrade.convert: Application -> string -> string * string * string
```

- 无宏 `.xls → .xlsx`，有宏 → `.xlsm`；判不出宏失败并保留原件，绝不猜没宏。
- `.xlsm` 转后读回 `HasVBProject`，可另查 `xl/vbaProject.bin`。
- 内容指纹只比「表名 + 格子值」：UsedRange 行列数可能因空格式列变化；只有格式的空表消失不算内容丢失。
- `ExcelHost/SheetCopy.fs`：直接 SaveAs 会报错或崩溃的老表逐张 `Worksheet.Copy` 进副本，再删图表／图片／控件／OLE／批注／条件格式／数据验证／超链接／查询表／智能表／数据透视表，只留公式与普通单元格格式；原件只读。
- 打开老 `.xls` 可能改写原件，失败前从备份还原；卡住不要擅自杀用户 Excel。
- 转一份读回比一份，只删 `Convert.canDelete` 通过且已备份者。

## 验证

```bash
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*Excel 挂回*" -noColor -showLiveOutput
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*转换*" -noColor -showLiveOutput
```
