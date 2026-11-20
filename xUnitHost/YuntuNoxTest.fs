/// 云图脱硝催化剂技术协议：用 WordHost 只读全文，取 NOx 入口/出口、烟气量等参数。
/// 独立模式：从零起 Word，读完关掉自己的实例，不保存任何东西。
namespace XUnitHost

open System
open System.Globalization
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

/// 纯规则：标况烟气量 × 入口出口浓度差 = NOx 脱除量。
module internal NoxRule =

    /// mg/Nm³ × Nm³/h ÷ 1e6 = kg/h
    let removedKgPerHour (q: float) (cin: float) (cout: float) =
        (cin - cout) * q / 1_000_000.0

    let efficiencyPct (cin: float) (cout: float) =
        if cin = 0.0 then 0.0 else (cin - cout) / cin * 100.0

type YuntuNoxTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图协议 只读全文取NOx参数``() : Task =
        task {
            Report.title output "云图技术协议：只读全文取 NOx 参数"
            Report.requireClean "WINWORD"

            let file = @"C:\崔胜利\群有\云图\云图脱硝催化剂技术协议.docx"
            Assert.True(IO.File.Exists file, sprintf "找不到文档：%s" file)
            Report.line output "文件" file

            let text = Report.ok (WordHost.Host.execQuery(fun app -> WordHost.DocIO.readText app file))
            let lines = text.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries)
            Report.line output "行数" (string lines.Length)

            for line in lines do
                let s = line.Trim()

                if not (String.IsNullOrWhiteSpace s) then
                    output.WriteLine("  " + s)

            Report.conclusion output "读完即关，未保存"
        }

    [<GuardedFact>]
    member this.``云图协议 入口出口浓度算NOx脱除量``() : Task =
        task {
            Report.title output "云图技术协议：NOx 脱除量计算"
            Report.requireClean "WINWORD"

            let file = @"C:\崔胜利\群有\云图\云图脱硝催化剂技术协议.docx"
            Assert.True(IO.File.Exists file, sprintf "找不到文档：%s" file)

            let inputs =
                Report.ok (
                    WordHost.Host.execQuery(fun app ->
                        let doc = WordHost.DocIO.openDoc app file true

                        try
                            // 表2 烟气工艺条件（序号 1~8），表3 催化剂选型计算表
                            let t2 = doc.Tables.Item 2
                            let t3 = doc.Tables.Item 3

                            let cellText (table: Microsoft.Office.Interop.Word.Table) r c =
                                WordHost.DocIO.normalize (table.Cell(r, c).Range.Text)

                            let number (s: string) =
                                let m = Regex.Match(s, @"\d+(?:\.\d+)?")

                                if not m.Success then
                                    failwithf "取数失败：%s" s

                                Double.Parse(m.Value, CultureInfo.InvariantCulture)

                            let rowOf (table: Microsoft.Office.Interop.Word.Table) (key: string) =
                                [ 1..table.Rows.Count ]
                                |> List.tryFind(fun r -> (cellText table r 2).Contains(key))
                                |> function
                                | Some r -> r
                                | None -> failwithf "表里找不到「%s」" key

                            let q = number (cellText t2 (rowOf t2 "标况烟气量") 4)
                            let cin = number (cellText t2 (rowOf t2 "SCR入口NOx浓度") 4)
                            let cout = number (cellText t2 (rowOf t2 "出口NOx浓度") 4)
                            let effSpec = number (cellText t3 (rowOf t3 "化学寿命期内脱硝效率") 4)

                            Report.line
                                output
                                "取数"
                                (sprintf
                                    "标况烟气量 %.0f Nm³/h；入口 %.0f mg/Nm³；出口 %.0f mg/Nm³；协议效率 ≥%.0f%%"
                                    q
                                    cin
                                    cout
                                    effSpec)

                            q, cin, cout, effSpec
                        finally
                            WordHost.DocIO.closeDoc doc))

            let q, cin, cout, effSpec = inputs
            let removed = NoxRule.removedKgPerHour q cin cout
            let effCalc = NoxRule.efficiencyPct cin cout

            Report.line output "口径" "标况干基，入口500→出口45；浓度差×标况烟气量；500→45 与协议效率≥91%自洽，无需再折算"
            Report.line2 output "结果" "浓度差" (sprintf "%.0f mg/Nm³" (cin - cout))
            Report.line2 output "结果" "脱除量" (sprintf "%.4f kg/h" removed)
            Report.line2 output "结果" "每天" (sprintf "%.2f kg/d（%.3f t/d）" (removed * 24.0) (removed * 24.0 / 1000.0))
            Report.line2 output "结果" "每年8000h" (sprintf "%.2f t/a" (removed * 8000.0 / 1000.0))
            Report.line2 output "结果" "每年8000h-NO2" (sprintf "%.2f t/a（以NO2计，×46/30）" (removed * 8000.0 / 1000.0 * 46.0 / 30.0))
            Report.line2 output "校核" "效率" (sprintf "计算 %.1f%%，协议 ≥%.0f%%" effCalc effSpec)

            Should.equal true (abs (effCalc - effSpec) < 0.5)

            Report.conclusion
                output
                (sprintf
                    "通过：NOx 脱除量 %.4f kg/h（%.3f t/d，%.2f t/a@8000h；以NO₂计 %.2f t/a）"
                    removed
                    (removed * 24.0 / 1000.0)
                    (removed * 8000.0 / 1000.0)
                    (removed * 8000.0 / 1000.0 * 46.0 / 30.0))
        }
