/// 云图计算书：确认协议 NOx 浓度以 NO2 为基准后的口径修正。
/// 第五章：D41 取消 ×46/30 重复折算，直接 =D40；说明补注 NO2 基准。
/// 第六章：摩尔质量比 17/30 → 17/46，NH3 耗量重算；说明同步。
/// 挂回用户正开着的 Excel（不新建、不 Quit），允许写入前 Saved=False（用户未保存改动一并保留）。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuNo2Basis =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let sheetName = "计算书"
    let titleAddr = "A45"

    let titleOld = "六、NH3 氨耗量计算（化学计量 + 协议氨逃逸，引用第五章 D38）"
    let titleNew = "六、NH3 氨耗量计算（化学计量 + 协议氨逃逸，NO2基准，引用第五章 D38）"

    let note43 =
        "说明：NOx 以 NO₂ 计；入口/出口浓度取技术协议表2，标态干基；年运行 8000 h；入口 500→出口 45 对应效率 91%，与协议 ≥91% 自洽。"

    let note55 =
        "说明：NH3 与 NOx 按 1:1 摩尔反应，NOx 以 NO₂ 计故乘 17/46；NH3逃逸取协议表6 ≤2.5 mg/Nm³；未计液氨纯度和稀释风，如需采购量再按纯度折算。"

    type Outcome =
        { Backup: string
          FullName: string
          SavedBefore: bool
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

open YuntuNo2Basis

type YuntuNo2BasisTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 按NO2基准修正两章``() : Task =
        task {
            Report.title output "云图计算书：按 NO2 基准修正第五、六章（挂回用户 Excel）"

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

            Assert.True(File.Exists YuntuNo2Basis.target, sprintf "找不到计算书：%s" YuntuNo2Basis.target)

            let mtimeBefore = File.GetLastWriteTimeUtc YuntuNo2Basis.target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[改NO2基准前]%s.xlsx" stamp)
            File.Copy(YuntuNo2Basis.target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查PID" (sprintf "%A" back)
            Should.equal (Some pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = YuntuNo2Basis.target))

            if bookOpt.IsNone then
                failwith "计算书不在该 Excel 实例中，拒绝新建"

            let book = bookOpt.Value

            let outcome: YuntuNo2Basis.Outcome =
                STA.run(fun () ->
                    let fullName = book.FullName
                    Report.line output "认人" fullName
                    Should.equal true (fullName.Contains "云图计算书.xlsx")

                    let savedBefore = book.Saved
                    Report.line output "写入前Saved" (string savedBefore)

                    let sheet = book.Worksheets.Item(YuntuNo2Basis.sheetName) :?> Worksheet

                    // 认人：第五章标题、第六章标题必须是预期（旧或新），否则停手
                    let a33 = YuntuNo2Basis.text sheet "A33"
                    let a45 = YuntuNo2Basis.text sheet YuntuNo2Basis.titleAddr
                    Report.line output "现有第五章" a33
                    Report.line output "现有第六章" a45
                    Should.equal true (a33.StartsWith "五、NOx 脱除量计算")
                    Should.equal true (a45 = YuntuNo2Basis.titleOld || a45 = YuntuNo2Basis.titleNew)

                    // 写前关键值
                    let d40Before = YuntuNo2Basis.number sheet "D40"
                    let d41Before = YuntuNo2Basis.number sheet "D41"
                    Report.line2 output "改前" "D40" (sprintf "%.4f t/a" d40Before)
                    Report.line2 output "改前" "D41" (sprintf "%.4f t/a（重复折算）" d41Before)

                    // 第五章：取消重复折算 + 补注基准
                    sheet.Range("B38").Value2 <- box "NOx脱除量(以NO₂计)"
                    sheet.Range("F38").Value2 <- box "浓度差(以NO₂计)×标况烟气量"
                    sheet.Range("D41").Formula <- "=D40"
                    sheet.Range("F41").Value2 <- box "浓度基准即NO₂，直接取D40"
                    sheet.Range("A43").Value2 <- box YuntuNo2Basis.note43

                    // 第六章：17/30 → 17/46
                    sheet.Range(YuntuNo2Basis.titleAddr).Value2 <- box YuntuNo2Basis.titleNew
                    sheet.Range("F47").Value2 <- box "化学计量，NOx 以NO₂计"
                    sheet.Range("B48").Value2 <- box "摩尔质量比 NH3/NO₂"
                    sheet.Range("D48").Formula <- "=17/46"
                    sheet.Range("F48").Value2 <- box "17/46（NOx以NO₂计）"
                    sheet.Range("A55").Value2 <- box YuntuNo2Basis.note55

                    app.CalculateFull()

                    let d41 = YuntuNo2Basis.number sheet "D41"
                    let ratio = YuntuNo2Basis.number sheet "D48"
                    let removed = YuntuNo2Basis.number sheet "D38"
                    let theoretical = YuntuNo2Basis.number sheet "D50"
                    let slip = YuntuNo2Basis.number sheet "D51"
                    let actual = YuntuNo2Basis.number sheet "D52"
                    let perDay = YuntuNo2Basis.number sheet "D53"
                    let perYear = YuntuNo2Basis.number sheet "D54"

                    Report.line2 output "读回" "D41" (sprintf "%.4f t/a（=D40）" d41)
                    Report.line2 output "读回" "D48" (sprintf "%.6f" ratio)
                    Report.line2 output "读回" "D50" (sprintf "%.4f kg/h（理论）" theoretical)
                    Report.line2 output "读回" "D51" (sprintf "%.4f kg/h（逃逸）" slip)
                    Report.line2 output "读回" "D52" (sprintf "%.4f kg/h（实际）" actual)
                    Report.line2 output "读回" "D53" (sprintf "%.2f t/d" perDay)
                    Report.line2 output "读回" "D54" (sprintf "%.2f t/a" perYear)
                    Report.line output "读回" (YuntuNo2Basis.text sheet YuntuNo2Basis.titleAddr)

                    Should.equal true (abs (d41 - d40Before) < 0.01)
                    Should.equal true (abs (ratio - 17.0 / 46.0) < 0.000001)
                    Should.equal true (abs (theoretical - removed * 17.0 / 46.0) < 0.001)
                    Should.equal true (abs (slip - 2.5 * 218120.0 / 1000000.0) < 0.000001)
                    Should.equal true (abs (actual - theoretical - slip) < 0.000001)
                    Should.equal true (abs (perYear - actual * 8000.0 / 1000.0) < 0.01)

                    book.Save()

                    { Backup = backup
                      FullName = fullName
                      SavedBefore = savedBefore
                      D41Before = d41Before
                      D41 = d41
                      Ratio = ratio
                      Theoretical = theoretical
                      Slip = slip
                      Actual = actual
                      PerDay = perDay
                      PerYear = perYear })

            let mtimeAfter = File.GetLastWriteTimeUtc YuntuNo2Basis.target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.line output "存盘" (sprintf "%s　%s" outcome.FullName (DateTime.Now.ToString "HH:mm:ss"))

            Report.conclusion
                output
                (sprintf
                    "通过：NO2基准修正完成，D41=%.2f t/a（原重复折算 %.2f），理论 %.4f + 逃逸 %.4f = 实际 %.4f kg/h（%.2f t/d、%.2f t/a）；写入前Saved=%b（用户未保存改动已随本次保存保留）"
                    outcome.D41
                    outcome.D41Before
                    outcome.Theoretical
                    outcome.Slip
                    outcome.Actual
                    outcome.PerDay
                    outcome.PerYear
                    outcome.SavedBefore)
        }
