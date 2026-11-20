/// 云图计算书：撤回 NO2 基准确认，恢复以 NO 为基准计算 NH3 氨耗。
/// 第五章：年脱除量(NO2当量) 恢复 =年脱除量*46/30；说明恢复 NO 基准。
/// 第六章：摩尔质量比恢复 =17/30；说明恢复 NO 口径。
/// 行位置会自动定位（用户曾删过 5 行导致整体上移），不写死地址。
/// 挂回用户正开着的 Excel（不新建、不 Quit），允许写入前 Saved=False（用户未保存改动一并保留）。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuNoBasis =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let sheetName = "计算书"

    let note43 =
        "说明：NOx 以 NO 计；入口/出口浓度取技术协议表2，标态干基；年运行 8000 h，以 NO₂ 计按 46/30 折算；入口 500→出口 45 对应效率 91%，与协议 ≥91% 自洽。"

    let note55 =
        "说明：NH3 与 NO 按 1:1 摩尔反应（4NH3+4NO+O2→4N2+6H2O），NOx 以 NO 计故乘 17/30；NH3逃逸取协议表6 ≤2.5 mg/Nm³；未计液氨纯度和稀释风，如需采购量再按纯度折算。"

    type Outcome =
        { Backup: string
          FullName: string
          SavedBefore: bool
          NoTitleRow: int
          Nh3TitleRow: int
          D41Before: float
          D41: float
          Ratio: float
          Theoretical: float
          Slip: float
          Actual: float
          PerDay: float
          PerYear: float }

    let text (sheet: Worksheet) (address: string) : string =
        match sheet.Range(address).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (address: string) : float =
        Convert.ToDouble(sheet.Range(address).Value2, Globalization.CultureInfo.InvariantCulture)

open YuntuNoBasis

type YuntuNoBasisTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 恢复NO基准算NH3``() : Task =
        task {
            Report.title output "云图计算书：恢复 NO 基准计算 NH3（挂回用户 Excel）"

            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"
            let pids = Report.procIds "EXCEL"

            let pid =
                if String.IsNullOrWhiteSpace pidText then
                    if Set.count pids = 1 then Set.minElement pids
                    else failwithf "现场 EXCEL 进程 %A，请设 XUNITHOST_EXCEL_PID 指定" pids
                else int pidText

            Report.line output "现场EXCEL" (sprintf "%A" pids)
            Report.line output "挂回PID" (string pid)
            Should.equal true (Set.contains pid pids)

            Assert.True(File.Exists YuntuNoBasis.target, sprintf "找不到计算书：%s" YuntuNoBasis.target)

            let mtimeBefore = File.GetLastWriteTimeUtc YuntuNoBasis.target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[恢复NO基准前]%s.xlsx" stamp)
            File.Copy(YuntuNoBasis.target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查PID" (sprintf "%A" back)
            Should.equal (Some pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = YuntuNoBasis.target))

            if bookOpt.IsNone then failwith "计算书不在该 Excel 实例中，拒绝新建"
            let book = bookOpt.Value

            let outcome: YuntuNoBasis.Outcome =
                STA.run(fun () ->
                    let fullName = book.FullName
                    Report.line output "认人" fullName
                    Should.equal true (fullName.Contains "云图计算书.xlsx")

                    let savedBefore = book.Saved
                    Report.line output "写入前Saved" (string savedBefore)

                    let sheet = book.Worksheets.Item(YuntuNoBasis.sheetName) :?> Worksheet

                    // 按标题内容自动定位两章（用户可能增删行）
                    let used = sheet.UsedRange
                    let lastRow = used.Row + used.Rows.Count - 1

                    let findTitle (key: string) =
                        [ 1..lastRow ]
                        |> List.tryFind(fun r -> (YuntuNoBasis.text sheet (sprintf "A%d" r)).StartsWith key)
                        |> function
                        | Some r -> r
                        | None -> failwithf "找不到章节标题「%s」" key

                    let noTitle = findTitle "五、NOx 脱除量计算"
                    let nh3Title = findTitle "六、NH3 氨耗量计算"
                    Report.line output "第五章标题行" (string noTitle)
                    Report.line output "第六章标题行" (string nh3Title)
                    Should.equal true (nh3Title > noTitle)

                    // 第五章：表头+1 起 8 行数据；第7行是"年脱除量(以NO2计)"，说明行在数据后
                    let noHdr = noTitle + 1
                    let noFirst = noHdr + 1
                    let noNote = noFirst + 8
                    // 第六章：同理，第2行是"摩尔质量比"，说明行在数据后
                    let nh3Hdr = nh3Title + 1
                    let nh3First = nh3Hdr + 1
                    let ratioRow = nh3First + 1
                    let nh3Note = nh3First + 8

                    // 认人：B 列参数名必须是预期
                    let bRemoved = YuntuNoBasis.text sheet (sprintf "B%d" (noFirst + 3))
                    let bRatio = YuntuNoBasis.text sheet (sprintf "B%d" ratioRow)
                    Report.line output "认人-第五章第4行" bRemoved
                    Report.line output "认人-第六章第2行" bRatio
                    Should.equal true (bRemoved.Contains "NOx脱除量")
                    Should.equal true (bRatio.Contains "摩尔质量比")

                    let yearRow = noFirst + 6
                    let dBefore = YuntuNoBasis.number sheet (sprintf "D%d" yearRow)
                    Report.line2 output "改前" (sprintf "D%d" yearRow) (sprintf "%.4f t/a（NO2基准直取）" dBefore)

                    // 第五章：恢复 NO 基准 + NO2 当量折算
                    sheet.Range(sprintf "B%d" (noFirst + 3)).Value2 <- box "NOx脱除量"
                    sheet.Range(sprintf "F%d" (noFirst + 3)).Value2 <- box "浓度差×标况烟气量"
                    sheet.Range(sprintf "D%d" yearRow).Formula <- sprintf "=D%d*46/30" (noFirst + 5)
                    sheet.Range(sprintf "F%d" yearRow).Value2 <- box "×46/30"
                    sheet.Range(sprintf "A%d" noNote).Value2 <- box YuntuNoBasis.note43

                    // 第六章：恢复 17/30 与标题口径
                    sheet.Range(sprintf "A%d" nh3Title).Value2 <-
                        box "六、NH3 氨耗量计算（化学计量 + 协议氨逃逸，引用第五章 D38）"

                    sheet.Range(sprintf "F%d" nh3First).Value2 <- box "化学计量，NOx 以 NO 计"
                    sheet.Range(sprintf "B%d" ratioRow).Value2 <- box "摩尔质量比 NH3/NO"
                    sheet.Range(sprintf "D%d" ratioRow).Formula <- "=17/30"
                    sheet.Range(sprintf "F%d" ratioRow).Value2 <- box "17/30"
                    sheet.Range(sprintf "A%d" nh3Note).Value2 <- box YuntuNoBasis.note55

                    app.CalculateFull()

                    let d41 = YuntuNoBasis.number sheet (sprintf "D%d" yearRow)
                    let ratio = YuntuNoBasis.number sheet (sprintf "D%d" ratioRow)
                    let removed = YuntuNoBasis.number sheet (sprintf "D%d" (noFirst + 3))
                    let theoretical = YuntuNoBasis.number sheet (sprintf "D%d" (nh3First + 3))
                    let slip = YuntuNoBasis.number sheet (sprintf "D%d" (nh3First + 4))
                    let actual = YuntuNoBasis.number sheet (sprintf "D%d" (nh3First + 5))
                    let perDay = YuntuNoBasis.number sheet (sprintf "D%d" (nh3First + 6))
                    let perYear = YuntuNoBasis.number sheet (sprintf "D%d" (nh3First + 7))

                    Report.line2 output "读回" (sprintf "D%d" yearRow) (sprintf "%.4f t/a（=年脱除量*46/30）" d41)
                    Report.line2 output "读回" (sprintf "D%d" ratioRow) (sprintf "%.6f" ratio)
                    Report.line2 output "读回" (sprintf "D%d" (nh3First + 3)) (sprintf "%.4f kg/h（理论）" theoretical)
                    Report.line2 output "读回" (sprintf "D%d" (nh3First + 4)) (sprintf "%.4f kg/h（逃逸）" slip)
                    Report.line2 output "读回" (sprintf "D%d" (nh3First + 5)) (sprintf "%.4f kg/h（实际）" actual)
                    Report.line2 output "读回" (sprintf "D%d" (nh3First + 6)) (sprintf "%.2f t/d" perDay)
                    Report.line2 output "读回" (sprintf "D%d" (nh3First + 7)) (sprintf "%.2f t/a" perYear)

                    Should.equal true (abs (ratio - 17.0 / 30.0) < 0.000001)
                    Should.equal true (abs (theoretical - removed * 17.0 / 30.0) < 0.001)
                    Should.equal true (abs (slip - 2.5 * 218120.0 / 1000000.0) < 0.000001)
                    Should.equal true (abs (actual - theoretical - slip) < 0.000001)
                    Should.equal true (abs (perYear - actual * 8000.0 / 1000.0) < 0.01)

                    book.Save()

                    { Backup = backup
                      FullName = fullName
                      SavedBefore = savedBefore
                      NoTitleRow = noTitle
                      Nh3TitleRow = nh3Title
                      D41Before = dBefore
                      D41 = d41
                      Ratio = ratio
                      Theoretical = theoretical
                      Slip = slip
                      Actual = actual
                      PerDay = perDay
                      PerYear = perYear })

            let mtimeAfter = File.GetLastWriteTimeUtc YuntuNoBasis.target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.line output "存盘" (sprintf "%s　%s" outcome.FullName (DateTime.Now.ToString "HH:mm:ss"))

            Report.conclusion
                output
                (sprintf
                    "通过：已恢复 NO 基准（第五章第%d行、第六章第%d行），理论 %.4f + 逃逸 %.4f = 实际 %.4f kg/h（%.2f t/d、%.2f t/a）；写入前Saved=%b（用户未保存改动已随本次保存保留）"
                    outcome.NoTitleRow
                    outcome.Nh3TitleRow
                    outcome.Theoretical
                    outcome.Slip
                    outcome.Actual
                    outcome.PerDay
                    outcome.PerYear
                    outcome.SavedBefore)
        }
