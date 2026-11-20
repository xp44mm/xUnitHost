/// 只读探查：dump 赛科设备表当前 F 单价与各列现状，以及武汉配换热器报价参考。
/// 不改任何文件、不挂用户实例风险：走 ReadBookAsync 只读整本快照。
namespace XUnitHost

open System
open System.Threading.Tasks
open Xunit
open FSharp.xUnit

type ScrEquipPriceProbeTest(output: ITestOutputHelper) =

    let cellOf (snap: ExcelHost.ExcelTask.BookSnapshot) sheet addr =
        snap.Cells
        |> List.tryFind (fun c -> c.Sheet = sheet && c.Address = addr)
        |> Option.map (fun c -> if c.HasFormula then sprintf "%s [=%s]" c.Value c.Formula else c.Value)
        |> Option.defaultValue ""

    [<GuardedFact>]
    member this.``赛科设备表 只读探查单价现状与武汉配换热器报价``() : Task =
        task {
            Report.title output "只读探查：赛科设备表单价现状 + 武汉配换热器报价参考"

            let! snap =
                ExcelHost.ExcelTask.ReadBookAsync @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

            Report.line output "工作表" (String.concat " / " snap.Sheets)

            for r in 3 .. 55 do
                let b = cellOf snap "设备表" (sprintf "B%d" r)
                let c = cellOf snap "设备表" (sprintf "C%d" r)
                let d = cellOf snap "设备表" (sprintf "D%d" r)
                let e = cellOf snap "设备表" (sprintf "E%d" r)
                let f = cellOf snap "设备表" (sprintf "F%d" r)
                let g = cellOf snap "设备表" (sprintf "G%d" r)
                let h = cellOf snap "设备表" (sprintf "H%d" r)
                let i = cellOf snap "设备表" (sprintf "I%d" r)

                if not (String.IsNullOrWhiteSpace b) || not (String.IsNullOrWhiteSpace f) then
                    Report.line
                        output
                        (sprintf "行%d" r)
                        (sprintf "B=%s | C=%s | D=%s | E=%s | F=%s | G=%s | H=%s | I=%s" b c d e f g h i)

            let sumCells =
                snap.Cells
                |> List.filter (fun c -> c.Sheet = "设备表" && c.HasFormula && c.Formula.Contains "SUM")

            for c in sumCells do
                Report.line output (sprintf "设备表合计式%s" c.Address) (sprintf "%s = %s" c.Formula c.Value)

            let! wh =
                ExcelHost.ExcelTask.ReadBookAsync @"C:\崔胜利\群有\武汉重工锻件1-3号加热炉SCR脱硝报价（配换热器）.xlsx"

            Report.line output "武汉工作表" (String.concat " / " wh.Sheets)

            for sh in wh.Sheets do
                Report.line output (sprintf "武汉[%s]" sh) "———"

                for c in wh.Cells |> List.filter (fun x -> x.Sheet = sh) do
                    if not (String.IsNullOrWhiteSpace c.Value) then
                        Report.line output c.Address (if c.HasFormula then sprintf "=%s" c.Formula else c.Value)

            Report.conclusion output "只读探查完成，未改任何文件"
        }
