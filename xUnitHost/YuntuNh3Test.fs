/// 云图计算书：新增「六、NH3 氨耗量计算」，参数取自技术协议表6（NH3逃逸）与第五章 D38（NOx 脱除量）。
/// 口径：化学计量 NH3:NOx=1:1（以 NO 计，17/30）+ 协议逃逸量；不引入协议未给的液氨纯度假设。
/// 先用 WordHost 只读取协议逃逸值与标况烟气量，再按 PID 挂回用户正开着的 Excel，原地写表、读回、保存（不新建、不 Quit）。
namespace XUnitHost

open System
open System.Globalization
open System.IO
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuNh3 =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let doc = @"C:\崔胜利\群有\云图\云图脱硝催化剂技术协议.docx"
    let sheetName = "计算书"
    let titleAddr = "A45"
    let title = "六、NH3 氨耗量计算（化学计量 + 协议氨逃逸，引用第五章 D38）"

    type Inputs =
        { Q: float
          Nh3Slip: float }

    type Outcome =
        { Backup: string
          FullName: string
          RatioMass: float
          Theoretical: float
          Slip: float
          Actual: float
          PerDay: float
          PerYear: float }

    let readDoc () : Result<Inputs, string> =
        WordHost.Host.execQuery (fun app ->
            let d = WordHost.DocIO.openDoc app doc true

            try
                let t2 = d.Tables.Item 2
                let t6 = d.Tables.Item 6

                let cellText (t: Microsoft.Office.Interop.Word.Table) r c =
                    WordHost.DocIO.normalize (t.Cell(r, c).Range.Text)

                let number (s: string) =
                    let m = Regex.Match(s, @"\d+(?:\.\d+)?")

                    if not m.Success then
                        failwithf "取数失败：%s" s

                    Double.Parse(m.Value, CultureInfo.InvariantCulture)

                let rowOf (t: Microsoft.Office.Interop.Word.Table) (key: string) =
                    [ 1..t.Rows.Count ]
                    |> List.tryFind(fun r -> (cellText t r 2).Contains key)
                    |> function
                    | Some r -> r
                    | None -> failwithf "表里找不到「%s」" key

                { Q = number (cellText t2 (rowOf t2 "标况烟气量") 4)
                  Nh3Slip = number (cellText t6 (rowOf t6 "NH3逃逸") 4) }
            finally
                WordHost.DocIO.closeDoc d)

    let text (sheet: Worksheet) (address: string) : string =
        match sheet.Range(address).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (address: string) : float =
        Convert.ToDouble(sheet.Range(address).Value2, CultureInfo.InvariantCulture)

open YuntuNh3

type YuntuNh3Test(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 写入NH3氨耗量结果``() : Task =
        task {
            Report.title output "云图计算书：新增第六章 NH3 氨耗量计算（挂回用户 Excel）"
            Report.requireClean "WINWORD"
            Assert.True(File.Exists doc, sprintf "找不到技术协议：%s" doc)

            let inputs = Report.ok (YuntuNh3.readDoc ())
            Report.line output "协议取数" (sprintf "标况烟气量 %.0f Nm³/h；NH3逃逸 ≤%.1f mg/Nm³（表6）" inputs.Q inputs.Nh3Slip)

            // 挂回用户正开着的 Excel：优先用环境变量指定 PID，没指定就要求现场只有一只
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"
            let pids = Report.procIds "EXCEL"

            let pid =
                if String.IsNullOrWhiteSpace pidText then
                    if Set.count pids = 1 then
                        Set.minElement pids
                    else
                        failwithf "现场 EXCEL 进程 %A，请设 XUNITHOST_EXCEL_PID 指定" pids
                else
                    int pidText

            Report.line output "现场EXCEL" (sprintf "%A" pids)
            Report.line output "挂回PID" (string pid)
            Should.equal true (Set.contains pid pids)

            Assert.True(File.Exists YuntuNh3.target, sprintf "找不到计算书：%s" YuntuNh3.target)

            let mtimeBefore = File.GetLastWriteTimeUtc YuntuNh3.target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[加NH3氨耗前]%s.xlsx" stamp)
            File.Copy(YuntuNh3.target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查PID" (sprintf "%A" back)
            Should.equal (Some pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = YuntuNh3.target))

            if bookOpt.IsNone then
                failwith "计算书不在该 Excel 实例中，拒绝新建"

            let book = bookOpt.Value
            let saved = STA.run(fun () -> book.Saved)
            Report.line output "已保存" (string saved)
            Should.equal true saved

            let outcome: YuntuNh3.Outcome =
                STA.run(fun () ->
                    let fullName = book.FullName
                    Report.line output "认人" fullName
                    Should.equal true (fullName.Contains "云图计算书.xlsx")

                    let sheet = book.Worksheets.Item(YuntuNh3.sheetName) :?> Worksheet
                    let existing = YuntuNh3.text sheet YuntuNh3.titleAddr

                    if not (String.IsNullOrWhiteSpace existing) && existing <> YuntuNh3.title then
                        failwithf "停手：A45 已有其他内容「%s」" existing

                    let q6 = YuntuNh3.number sheet "D6"
                    let removed = YuntuNh3.number sheet "D38"
                    Report.line2 output "校核" "D6" (sprintf "%.0f Nm³/h" q6)
                    Report.line2 output "校核" "D38" (sprintf "%.4f kg/h" removed)
                    Should.equal true (abs (q6 - inputs.Q) < 0.5)
                    Should.equal true (abs (removed - 455.0 * q6 / 1000000.0) < 0.001)

                    sheet.Range(YuntuNh3.titleAddr).Value2 <- box YuntuNh3.title

                    let heads = [ "序号"; "参数"; "符号"; "数值"; "单位"; "来源/说明" ]
                    let cellAt r c = sheet.Cells.Item(r, c) :?> Range
                    heads |> List.iteri (fun i h -> (cellAt 46 (i + 1)).Value2 <- box h)

                    let rows: (int * string * string * string * obj * string * string) list =
                        [ 47, "1", "NH3/NOx 摩尔比", "r", box 1.0, "mol/mol", "化学计量，NOx 以 NO 计"
                          48, "2", "摩尔质量比 NH3/NO", "k", box "=17/30", "—", "17/30"
                          49, "3", "NH3逃逸浓度", "C_slip", box inputs.Nh3Slip, "mg/Nm³", "技术协议表6，≤2.5"
                          50, "4", "理论NH3耗量", "M0", box "=D38*D47*D48", "kg/h", "NOx脱除量×摩尔比×质量比"
                          51, "5", "逃逸NH3量", "M_slip", box "=D49*D6/1000000", "kg/h", "逃逸浓度×标况烟气量"
                          52, "6", "实际NH3耗量（纯NH3）", "M", box "=D50+D51", "kg/h", "理论+逃逸"
                          53, "7", "日耗量", "", box "=D52*24/1000", "t/d", "按24 h"
                          54, "8", "年耗量", "", box "=D52*8000/1000", "t/a", "按8000 h" ]

                    for (r, a, b, c, d, e, f) in rows do
                        (cellAt r 1).Value2 <- box a
                        (cellAt r 2).Value2 <- box b
                        (cellAt r 3).Value2 <- box c

                        let cell = cellAt r 4

                        match d with
                        | :? string as s when s.StartsWith "=" -> cell.Formula <- s
                        | v -> cell.Value2 <- v

                        (cellAt r 5).Value2 <- box e
                        (cellAt r 6).Value2 <- box f

                    sheet.Range("A55").Value2 <-
                        box
                            (sprintf
                                "说明：NH3 与 NO 按 1:1 摩尔反应（4NH3+4NO+O2→4N2+6H2O），NOx 以 NO 计故乘 17/30；NH3逃逸取协议表6 ≤%.1f mg/Nm³；未计液氨纯度和稀释风，如需采购量再按纯度折算。"
                                inputs.Nh3Slip)

                    let titleRange = sheet.Range("A45:F45")
                    titleRange.Merge() |> ignore
                    titleRange.Font.Bold <- true

                    let headerRange = sheet.Range("A46:F46")
                    headerRange.Font.Bold <- true
                    headerRange.Interior.Color <- 14737632

                    let widths = [ 8.0; 24.0; 10.0; 16.0; 12.0; 46.0 ]
                    widths |> List.iteri (fun i w -> (sheet.Columns.Item(i + 1) :?> Range).ColumnWidth <- w)

                    sheet.Range("D48").NumberFormat <- "0.0000"
                    sheet.Range("D50:D52").NumberFormat <- "0.0000"
                    sheet.Range("D53:D54").NumberFormat <- "0.00"

                    app.CalculateFull()

                    let ratioMass = YuntuNh3.number sheet "D48"
                    let theoretical = YuntuNh3.number sheet "D50"
                    let slip = YuntuNh3.number sheet "D51"
                    let actual = YuntuNh3.number sheet "D52"
                    let perDay = YuntuNh3.number sheet "D53"
                    let perYear = YuntuNh3.number sheet "D54"

                    Report.line2 output "读回" "D48" (sprintf "%.4f" ratioMass)
                    Report.line2 output "读回" "D50" (sprintf "%.4f kg/h（理论）" theoretical)
                    Report.line2 output "读回" "D51" (sprintf "%.4f kg/h（逃逸）" slip)
                    Report.line2 output "读回" "D52" (sprintf "%.4f kg/h（实际）" actual)
                    Report.line2 output "读回" "D53" (sprintf "%.2f t/d" perDay)
                    Report.line2 output "读回" "D54" (sprintf "%.2f t/a" perYear)
                    Report.line output "读回" (YuntuNh3.text sheet YuntuNh3.titleAddr)

                    Should.equal true (abs (ratioMass - 17.0 / 30.0) < 0.000001)
                    Should.equal true (abs (theoretical - removed * 17.0 / 30.0) < 0.001)
                    Should.equal true (abs (slip - inputs.Nh3Slip * q6 / 1000000.0) < 0.000001)
                    Should.equal true (abs (actual - theoretical - slip) < 0.000001)
                    Should.equal true (abs (perYear - actual * 8000.0 / 1000.0) < 0.01)

                    book.Save()

                    { Backup = backup
                      FullName = fullName
                      RatioMass = ratioMass
                      Theoretical = theoretical
                      Slip = slip
                      Actual = actual
                      PerDay = perDay
                      PerYear = perYear })

            let mtimeAfter = File.GetLastWriteTimeUtc YuntuNh3.target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.line output "存盘" (sprintf "%s　%s" outcome.FullName (DateTime.Now.ToString "HH:mm:ss"))

            Report.conclusion
                output
                (sprintf
                    "通过：挂回写入第六章，理论 %.4f kg/h + 逃逸 %.4f kg/h = 实际纯 NH3 %.4f kg/h（%.2f t/d、%.2f t/a@8000h）；原件已备份，Excel 实例未关"
                    outcome.Theoretical
                    outcome.Slip
                    outcome.Actual
                    outcome.PerDay
                    outcome.PerYear)
        }
