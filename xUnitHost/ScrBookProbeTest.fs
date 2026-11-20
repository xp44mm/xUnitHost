/// 只读探查：挂回用户 Excel，列出所有已打开的工作簿全名与 mtime，
/// 确认「赛科SCR计算书.xlsx」是否已在其中；不做任何修改、不保存。
namespace XUnitHost

open System
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type ScrBookProbeTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科计算书 只读探查 列出已打开工作簿``() : Task =
        task {
            Report.title output "赛科计算书：只读探查用户 Excel 已打开工作簿"
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：这条要挂在用户开着的 Excel 上")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "挂回" (sprintf "PID %d　反查 %A" pid back)
            Should.equal (Some pid) back

            let count = STA.run(fun () -> app.Workbooks.Count)
            Report.line output "已开工作簿数" (string count)

            for i in 1..count do
                let name = STA.run(fun () -> app.Workbooks.Item(i).FullName)
                Report.line output (sprintf "第%d本" i) name

            let active =
                STA.run(fun () ->
                    try
                        app.ActiveWorkbook.FullName
                    with _ ->
                        "（无活动工作簿）")

            Report.line output "活动工作簿" active
            Report.conclusion output "只读探查完成，未改任何工作簿"
        }

    [<GuardedFact>]
    member this.``赛科计算书 关闭本实例中已打开的计算书不保存``() : Task =
        task {
            Report.title output "赛科计算书：关闭用户 Excel 中已打开的计算书（不保存）"
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let count = STA.run(fun () -> app.Workbooks.Count)
            Report.line output "已开工作簿数" (string count)

            let mutable closed = 0
            let mutable i = count
            while i >= 1 do
                let name = STA.run(fun () -> app.Workbooks.Item(i).FullName)
                if name.Contains "赛科SCR计算书.xlsx" then
                    STA.run(fun () -> ExcelHost.BookIO.closeBook (app.Workbooks.Item(i)))
                    Report.line output "已关闭" name
                    closed <- closed + 1
                i <- i - 1

            let after = STA.run(fun () -> app.Workbooks.Count)
            Report.line output "剩余工作簿" (string after)
            Report.conclusion output (sprintf "通过：关闭 %d 本计算书（不保存），其余工作簿与 Excel 进程未动" closed)
        }

    [<GuardedFact>]
    member this.``赛科计算书 只读探查 用户实例XLL函数可用``() : Task =
        task {
            Report.title output "赛科计算书：只读探查用户 Excel 实例的 XLL 函数"
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid

            let ev name =
                STA.run(fun () ->
                    try
                        string (app.Evaluate name)
                    with ex ->
                        "ERR:" + ex.Message)

            let area = ev "area(2,3)"
            let peri = ev "perimeter(2,3)"
            Report.line output "area(2,3)" area
            Report.line output "perimeter(2,3)" peri
            Report.conclusion output (sprintf "XLL 探测：area=%s perimeter=%s（计算书含 _xll. 公式，须确保可用）" area peri)
        }
