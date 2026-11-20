/// xUnitHost 自己起 Excel 时的加载项验证：必须走正常 EXCEL.EXE（/x），不能走 CoCreateInstance。
/// 判据不是 Options 对话框里的 Installed/Connect 两个勾，而是 XLL 函数真能求值、COM 加载项真连上。
/// 只结束本次自己新起的 PID；用户原来那只 Excel 只读清点，不碰。
namespace XUnitHost

open System
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal AddInsProbe =

    let dump (app: Application) : string list * string list =
        STA.run(fun () ->
            let coms = ResizeArray<string>()

            for i in 1 .. app.COMAddIns.Count do
                let mutable index: obj = box i
                let c = app.COMAddIns.Item(&index)
                coms.Add(sprintf "%s | %s | Connect=%b" c.ProgId c.Description c.Connect)

            let xlls = ResizeArray<string>()

            for i in 1 .. app.AddIns.Count do
                let a = app.AddIns.Item(box i)
                xlls.Add(sprintf "%s | %s | Installed=%b" a.Name a.Path a.Installed)

            List.ofSeq coms, List.ofSeq xlls)

    let vstoConnected (app: Application) : bool =
        STA.run(fun () ->
            let mutable found = false

            for i in 1 .. app.COMAddIns.Count do
                let mutable index: obj = box i
                let c = app.COMAddIns.Item(&index)
                if String.Equals(c.ProgId, "ExcelVSTO", StringComparison.OrdinalIgnoreCase) && c.Connect then found <- true

            found)

    let dnaInstalled (app: Application) : bool =
        STA.run(fun () ->
            let mutable found = false

            for i in 1 .. app.AddIns.Count do
                let a = app.AddIns.Item(box i)

                if String.Equals(a.Name, "ExcelDNA6-AddIn64.xll", StringComparison.OrdinalIgnoreCase) && a.Installed then
                    found <- true

            found)

type ExcelAddInsProbeTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``Excel 自起实例 两项自定义加载项真生效``() : Task =
        task {
            Report.title output "Excel 自起实例：ExcelVSTO 连上 + ExcelDNA6 函数可用"
            let before = Process.ids "EXCEL"
            Report.line output "改前 EXCEL" (sprintf "%A" (Set.toList before))

            let! result = STA.runAsync(fun () -> ExcelHost.Host.LaunchNewOnSta ())

            match result with
            | Error message -> failwith message
            | Ok app ->
                let pid = STA.run(fun () -> ExcelHost.Host.pidOf app) |> Option.defaultValue 0
                Report.line output "新实例 PID" (string pid)
                Should.equal true (pid > 0 && (before |> Set.contains pid |> not))

                try
                    let coms, xlls = AddInsProbe.dump app
                    Report.line output "新实例 COM" (String.concat " ; " coms)
                    Report.line output "新实例 XLL" (String.concat " ; " xlls)

                    let vsto = AddInsProbe.vstoConnected app
                    let dna = AddInsProbe.dnaInstalled app
                    let evaluated = STA.run(fun () -> string (app.Evaluate("area(2,3)")))

                    Report.line output "ExcelVSTO" (sprintf "Connect=%b" vsto)
                    Report.line output "ExcelDNA6" (sprintf "Installed=%b　area(2,3)=%s" dna evaluated)

                    Should.equal true vsto
                    Should.equal true dna
                    Should.equal "6" (evaluated.Trim())
                finally
                    (try
                        STA.run(fun () -> ExcelHost.Host.QuitWithoutSaving app)
                     with _ ->
                         ())

                    Process.kill (Process.waitGone "EXCEL" (Set.singleton pid) 10000)
                    Report.line output "收尾 EXCEL" (sprintf "%A" (Set.toList (Process.ids "EXCEL")))

                Report.conclusion output "通过：正常启动的实例两项加载项真生效，用户原来的实例未动"
        }
