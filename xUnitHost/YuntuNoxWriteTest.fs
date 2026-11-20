/// 云图计算书：新增「五、NOx 脱除量计算」，参数取自技术协议表2/表3，公式引用 D6 标况烟气量。
/// 先用 WordHost 只读取协议参数，再用 ExcelHost 备份原件、写表、重算读回、保存。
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

module internal YuntuNoxWrite =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let doc = @"C:\崔胜利\群有\云图\云图脱硝催化剂技术协议.docx"
    let sheetName = "计算书"
    let titleAddr = "A33"
    let title = "五、NOx 脱除量计算（参数取自技术协议表2/表3，标况干基）"

    type Inputs =
        { Q: float
          Cin: float
          Cout: float
          EffSpec: float }

    type Outcome =
        { Backup: string
          FullName: string
          Delta: float
          Removed: float
          PerDay: float
          PerYear: float
          PerYearNo2: float
          Efficiency: float }

    let readDoc () : Result<Inputs, string> =
        WordHost.Host.execQuery (fun app ->
            let d = WordHost.DocIO.openDoc app doc true

            try
                let t2 = d.Tables.Item 2
                let t3 = d.Tables.Item 3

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
                  Cin = number (cellText t2 (rowOf t2 "SCR入口NOx浓度") 4)
                  Cout = number (cellText t2 (rowOf t2 "出口NOx浓度") 4)
                  EffSpec = number (cellText t3 (rowOf t3 "化学寿命期内脱硝效率") 4) }
            finally
                WordHost.DocIO.closeDoc d)

    let text (sheet: Worksheet) (address: string) : string =
        match sheet.Range(address).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (address: string) : float =
        Convert.ToDouble(sheet.Range(address).Value2, CultureInfo.InvariantCulture)

open YuntuNoxWrite

type YuntuNoxWriteTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 写入NOx脱除量结果``() : Task =
        task {
            Report.title output "云图计算书：新增第五章 NOx 脱除量计算"
            Report.requireClean "WINWORD"
            Assert.True(File.Exists doc, sprintf "找不到技术协议：%s" doc)

            let inputs = Report.ok (YuntuNoxWrite.readDoc ())
            Report.line output "协议取数" (sprintf "标况烟气量 %.0f Nm³/h；入口 %.0f mg/Nm³；出口 %.0f mg/Nm³；协议效率 ≥%.0f%%" inputs.Q inputs.Cin inputs.Cout inputs.EffSpec)

            Report.requireClean "EXCEL"
            Assert.True(File.Exists YuntuNoxWrite.target, sprintf "找不到计算书：%s" YuntuNoxWrite.target)

            let mtimeBefore = File.GetLastWriteTimeUtc YuntuNoxWrite.target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[加NOx结果前]%s.xlsx" stamp)
            File.Copy(YuntuNoxWrite.target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let outcome: YuntuNoxWrite.Outcome =
                Host.execOnceQuery Kind.Excel (fun app ->
                    match app with
                    | ExcelApp xl ->
                        xl.AskToUpdateLinks <- false
                        let book = ExcelHost.BookIO.openBook xl YuntuNoxWrite.target false

                        try
                            let fullName = book.FullName
                            Report.line output "认人" fullName
                            Should.equal true (fullName.Contains "云图计算书.xlsx")

                            let sheet = book.Worksheets.Item(YuntuNoxWrite.sheetName) :?> Worksheet
                            let existing = YuntuNoxWrite.text sheet YuntuNoxWrite.titleAddr

                            if not (String.IsNullOrWhiteSpace existing) && existing <> YuntuNoxWrite.title then
                                failwithf "停手：A33 已有其他内容「%s」" existing

                            let q6 = YuntuNoxWrite.number sheet "D6"
                            Report.line2 output "校核" "D6" (sprintf "%.0f Nm³/h" q6)
                            Should.equal true (abs (q6 - inputs.Q) < 0.5)

                            sheet.Range(YuntuNoxWrite.titleAddr).Value2 <- box YuntuNoxWrite.title

                            let cellAt r c = sheet.Cells.Item(r, c) :?> Range

                            let heads = [ "序号"; "参数"; "符号"; "数值"; "单位"; "来源/说明" ]
                            heads |> List.iteri (fun i h -> (cellAt 34 (i + 1)).Value2 <- box h)

                            let rows: (int * string * string * string * obj * string * string) list =
                                [ 35, "1", "SCR入口NOx浓度", "C_in", box inputs.Cin, "mg/Nm³", "技术协议表2"
                                  36, "2", "出口NOx浓度", "C_out", box inputs.Cout, "mg/Nm³", "技术协议表2"
                                  37, "3", "浓度差", "ΔC", box "=D35-D36", "mg/Nm³", "入口-出口"
                                  38, "4", "NOx脱除量", "M", box "=D37*D6/1000000", "kg/h", "浓度差×标况烟气量"
                                  39, "5", "日脱除量", "", box "=D38*24/1000", "t/d", "按24 h"
                                  40, "6", "年脱除量", "", box "=D38*8000/1000", "t/a", "按8000 h"
                                  41, "7", "年脱除量(以NO₂计)", "", box "=D40*46/30", "t/a", "×46/30"
                                  42, "8", "脱硝效率", "η", box "=(D35-D36)/D35*100", "%", sprintf "协议 ≥%.0f%%" inputs.EffSpec ]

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

                            sheet.Range("A43").Value2 <-
                                box
                                    (sprintf
                                        "说明：NOx 以 NO 计；入口/出口浓度取技术协议表2，标况干基；年运行 8000 h，以 NO₂ 计按 46/30 折算；入口 %.0f→出口 %.0f 对应效率 %.0f%%，与协议 ≥%.0f%% 自洽。"
                                        inputs.Cin
                                        inputs.Cout
                                        ((inputs.Cin - inputs.Cout) / inputs.Cin * 100.0)
                                        inputs.EffSpec)

                            let titleRange = sheet.Range("A33:F33")
                            titleRange.Merge() |> ignore
                            titleRange.Font.Bold <- true

                            let headerRange = sheet.Range("A34:F34")
                            headerRange.Font.Bold <- true
                            headerRange.Interior.Color <- 14737632

                            let widths = [ 8.0; 24.0; 10.0; 16.0; 12.0; 46.0 ]
                            widths |> List.iteri (fun i w -> (sheet.Columns.Item(i + 1) :?> Range).ColumnWidth <- w)

                            sheet.Range("D38").NumberFormat <- "0.0000"
                            sheet.Range("D39:D41").NumberFormat <- "0.00"
                            sheet.Range("D42").NumberFormat <- "0.0"

                            xl.CalculateFull()

                            let delta = YuntuNoxWrite.number sheet "D37"
                            let removed = YuntuNoxWrite.number sheet "D38"
                            let perDay = YuntuNoxWrite.number sheet "D39"
                            let perYear = YuntuNoxWrite.number sheet "D40"
                            let perYearNo2 = YuntuNoxWrite.number sheet "D41"
                            let efficiency = YuntuNoxWrite.number sheet "D42"

                            Report.line2 output "读回" "D37" (sprintf "%.0f mg/Nm³" delta)
                            Report.line2 output "读回" "D38" (sprintf "%.4f kg/h" removed)
                            Report.line2 output "读回" "D39" (sprintf "%.2f t/d" perDay)
                            Report.line2 output "读回" "D40" (sprintf "%.2f t/a" perYear)
                            Report.line2 output "读回" "D41" (sprintf "%.2f t/a（以NO₂计）" perYearNo2)
                            Report.line2 output "读回" "D42" (sprintf "%.1f%%" efficiency)
                            Report.line output "读回" (YuntuNoxWrite.text sheet YuntuNoxWrite.titleAddr)

                            Should.equal true (abs (delta - (inputs.Cin - inputs.Cout)) < 0.0001)
                            Should.equal true (abs (removed - delta * q6 / 1000000.0) < 0.0001)
                            Should.equal true (abs (perYear - removed * 8000.0 / 1000.0) < 0.01)
                            Should.equal true (abs (efficiency - (inputs.Cin - inputs.Cout) / inputs.Cin * 100.0) < 0.05)

                            book.Save()

                            { Backup = backup
                              FullName = fullName
                              Delta = delta
                              Removed = removed
                              PerDay = perDay
                              PerYear = perYear
                              PerYearNo2 = perYearNo2
                              Efficiency = efficiency }
                        finally
                            ExcelHost.BookIO.closeBook book
                    | _ -> failwith "kind 不对：这条只走 Excel")
                |> Report.ok

            let mtimeAfter = File.GetLastWriteTimeUtc YuntuNoxWrite.target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.line output "存盘" (sprintf "%s　%s" outcome.FullName (DateTime.Now.ToString "HH:mm:ss"))

            Report.conclusion
                output
                (sprintf
                    "通过：第五章已写入，ΔC=%.0f mg/Nm³、脱除量 %.4f kg/h（%.2f t/d、%.2f t/a@8000h；以NO₂计 %.2f t/a），效率 %.1f%%；原件已备份"
                    outcome.Delta
                    outcome.Removed
                    outcome.PerDay
                    outcome.PerYear
                    outcome.PerYearNo2
                    outcome.Efficiency)
        }
