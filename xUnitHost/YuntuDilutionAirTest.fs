/// 云图计算书：按 HJ 562-2010 6.4.3 计算氨空混合器稀释风风量，新增第七章。
/// 规程 6.4.3.1：稀释空气量按设计/校核工况较大耗氨量、稀释后氨气体积浓度≤5%。
/// 规程 6.4.3.3：稀释风机流量在设计计算基础上+10%裕量，压头+20%裕量。
/// 规程 6.4.3.4：稀释风道内介质流速按 8~15 m/s 设计。
/// 挂回用户正开着的 Excel（不新建、不 Quit）；按标题/参数名自动定位，避免行位移误写。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuDilutionAir =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let sheetName = "计算书"
    let chapterTitle = "七、氨空混合器稀释风风量计算（HJ 562-2010 6.4.3）"

    let note =
        "说明：依据 HJ 562-2010 第6.4.3条——稀释空气量按设计/校核工况的较大耗氨量、稀释后混合气体中氨气体积浓度≤5%设计（6.4.3.1）；稀释风机流量在设计计算基础上+10%裕量、压头按管路阻力+20%裕量（6.4.3.3）；稀释风道流速按8~15 m/s（6.4.3.4）。耗氨量取第六章实际纯NH3（设计工况；若有更大校核工况需替换首行），稀释风温20℃、松滋年均气压101.21 kPa为可改假设；风机按2台100%（一用一备）或3台50%（两用一备）设置。"

    type Outcome =
        { Backup: string
          FullName: string
          SavedBefore: bool
          Nh3TitleRow: int
          Nh3ActualRow: int
          TitleRow: int
          M: float
          VNh3: float
          VAir: float
          QFan: float
          QAct: float
          Duct: float }

    let text (sheet: Worksheet) (address: string) : string =
        match sheet.Range(address).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (address: string) : float =
        Convert.ToDouble(sheet.Range(address).Value2, Globalization.CultureInfo.InvariantCulture)

open YuntuDilutionAir

type YuntuDilutionAirTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 按HJ562算稀释风风量``() : Task =
        task {
            Report.title output "云图计算书：按 HJ 562-2010 计算氨空混合器稀释风风量（挂回用户 Excel）"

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

            Assert.True(File.Exists YuntuDilutionAir.target, sprintf "找不到计算书：%s" YuntuDilutionAir.target)

            let mtimeBefore = File.GetLastWriteTimeUtc YuntuDilutionAir.target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[加稀释风计算前]%s.xlsx" stamp)
            File.Copy(YuntuDilutionAir.target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查PID" (sprintf "%A" back)
            Should.equal (Some pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = YuntuDilutionAir.target))

            if bookOpt.IsNone then failwith "计算书不在该 Excel 实例中，拒绝新建"
            let book = bookOpt.Value

            let outcome: YuntuDilutionAir.Outcome =
                STA.run(fun () ->
                    let fullName = book.FullName
                    Report.line output "认人" fullName
                    Should.equal true (fullName.Contains "云图计算书.xlsx")

                    let savedBefore = book.Saved
                    Report.line output "写入前Saved" (string savedBefore)

                    let sheet = book.Worksheets.Item(YuntuDilutionAir.sheetName) :?> Worksheet
                    let used = sheet.UsedRange
                    let lastRow = used.Row + used.Rows.Count - 1

                    let findTitle (key: string) =
                        [ 1 .. lastRow ]
                        |> List.tryFind(fun r -> (YuntuDilutionAir.text sheet (sprintf "A%d" r)).StartsWith key)
                        |> function
                        | Some r -> r
                        | None -> failwithf "找不到章节标题「%s」" key

                    let nh3Title = findTitle "六、NH3 氨耗量计算"
                    Report.line output "第六章标题行" (string nh3Title)

                    // 按 B 列参数名定位“实际NH3耗量（纯NH3）”，不依赖固定行号
                    let nh3ActualRow =
                        [ nh3Title + 1 .. lastRow ]
                        |> List.tryFind(fun r ->
                            (YuntuDilutionAir.text sheet (sprintf "B%d" r)).Contains "实际NH3耗量")
                        |> function
                        | Some r -> r
                        | None -> failwith "找不到第六章“实际NH3耗量”参数行"

                    let bActual = YuntuDilutionAir.text sheet (sprintf "B%d" nh3ActualRow)
                    Report.line output "认人-氨耗参数" bActual
                    Should.equal true (bActual.Contains "实际NH3耗量")

                    // 若已存在第七章，拒绝覆盖，提示先确认
                    let existing =
                        [ 1 .. lastRow ]
                        |> List.tryFind(fun r ->
                            (YuntuDilutionAir.text sheet (sprintf "A%d" r)).StartsWith "七、氨空混合器")
                    if existing.IsSome then
                        failwithf "第 %d 行已有“七、氨空混合器”章节，拒绝覆盖，请先确认" existing.Value

                    let mBefore = YuntuDilutionAir.number sheet (sprintf "D%d" nh3ActualRow)
                    Report.line2 output "引用" (sprintf "D%d" nh3ActualRow) (sprintf "%.4f kg/h" mBefore)

                    let titleRow = lastRow + 2
                    let hdr = titleRow + 1
                    let first = hdr + 1
                    let r i = first + i - 1
                    let noteRow = first + 12

                    Report.line output "第七章起始行" (string titleRow)
                    Report.line output "数据区" (sprintf "%d~%d" (r 1) (r 12))
                    Report.line output "说明行" (string noteRow)

                    // 标题
                    sheet.Range(sprintf "A%d" titleRow).Value2 <- box YuntuDilutionAir.chapterTitle

                    // 表头
                    let heads = [ "序号"; "参数"; "符号"; "数值"; "单位"; "来源/说明" ]
                    heads |> List.iteri(fun i h -> (sheet.Cells.Item(hdr, i + 1) :?> Range).Value2 <- box h)

                    // 12 行参数：公式全部引用表内单元格，非硬填结果
                    let rows =
                        [ (1, "较大耗氨量（纯NH3）", "M_NH3", box (sprintf "=D%d" nh3ActualRow), "kg/h", "引用第六章实际NH3耗量，设计/校核取大")
                          (2, "NH3摩尔质量", "μ", box 17.0, "kg/kmol", "NH3 分子量")
                          (3, "标态摩尔体积", "V_m", box 22.4, "Nm³/kmol", "0℃、101.325 kPa 理想气体")
                          (4, "标态氨气体积流量", "V_NH3", box (sprintf "=D%d/D%d*D%d" (r 1) (r 2) (r 3)), "Nm³/h", "耗氨量÷摩尔质量×摩尔体积")
                          (5, "稀释后氨浓度上限", "C_max", box 5.0, "%", "HJ 562-2010 6.4.3.1，体积浓度≤5%")
                          (6, "理论最小稀释空气量", "V_air0", box (sprintf "=D%d*(100/D%d-1)" (r 4) (r 5)), "Nm³/h", "使稀释后氨浓度=5%")
                          (7, "风机风量裕量", "φ", box 10.0, "%", "HJ 562-2010 6.4.3.3")
                          (8, "稀释风机设计风量", "Q_fan", box (sprintf "=D%d*(1+D%d/100)" (r 6) (r 7)), "Nm³/h", "理论风量+10%裕量（选型值）")
                          (9, "稀释风温度（假设）", "t_air", box 20.0, "℃", "环境空气典型值，可改输入")
                          (10, "工况稀释风量", "Q_act", box (sprintf "=D%d*(273.15+D%d)/273.15*101.325/101.21" (r 8) (r 9)), "m³/h", "松滋年均气压 101.21 kPa")
                          (11, "风道设计流速", "v", box 12.0, "m/s", "HJ 562-2010 6.4.3.4，取8~15中值")
                          (12, "风道内径", "D_duct", box (sprintf "=SQRT(4*D%d/3600/(PI()*D%d))*1000" (r 10) (r 11)), "mm", "按设计流速反算") ]

                    for (n, p, s, d, u, noteText) in rows do
                        let rr = r n
                        (sheet.Cells.Item(rr, 1) :?> Range).Value2 <- box n
                        (sheet.Cells.Item(rr, 2) :?> Range).Value2 <- box p
                        (sheet.Cells.Item(rr, 3) :?> Range).Value2 <- box s
                        let cell = sheet.Cells.Item(rr, 4) :?> Range
                        match d with
                        | :? string as f when f.StartsWith "=" -> cell.Formula <- f
                        | v -> cell.Value2 <- v
                        (sheet.Cells.Item(rr, 5) :?> Range).Value2 <- box u
                        (sheet.Cells.Item(rr, 6) :?> Range).Value2 <- box noteText

                    sheet.Range(sprintf "A%d" noteRow).Value2 <- box YuntuDilutionAir.note

                    // 数字格式
                    sheet.Range(sprintf "D%d" (r 1)).NumberFormat <- "0.0000"
                    sheet.Range(sprintf "D%d:D%d" (r 2) (r 3)).NumberFormat <- "0.00"
                    sheet.Range(sprintf "D%d" (r 4)).NumberFormat <- "0.00"
                    sheet.Range(sprintf "D%d" (r 5)).NumberFormat <- "0"
                    sheet.Range(sprintf "D%d" (r 6)).NumberFormat <- "0.00"
                    sheet.Range(sprintf "D%d" (r 7)).NumberFormat <- "0"
                    sheet.Range(sprintf "D%d" (r 8)).NumberFormat <- "0.00"
                    sheet.Range(sprintf "D%d:D%d" (r 9) (r 10)).NumberFormat <- "0.0"
                    sheet.Range(sprintf "D%d" (r 11)).NumberFormat <- "0"
                    sheet.Range(sprintf "D%d" (r 12)).NumberFormat <- "0"

                    app.CalculateFull()

                    let m = YuntuDilutionAir.number sheet (sprintf "D%d" (r 1))
                    let vNh3 = YuntuDilutionAir.number sheet (sprintf "D%d" (r 4))
                    let vAir = YuntuDilutionAir.number sheet (sprintf "D%d" (r 6))
                    let qFan = YuntuDilutionAir.number sheet (sprintf "D%d" (r 8))
                    let qAct = YuntuDilutionAir.number sheet (sprintf "D%d" (r 10))
                    let duct = YuntuDilutionAir.number sheet (sprintf "D%d" (r 12))

                    Report.line2 output "读回" (sprintf "D%d" (r 1)) (sprintf "%.4f kg/h" m)
                    Report.line2 output "读回" (sprintf "D%d" (r 4)) (sprintf "%.2f Nm³/h（氨气）" vNh3)
                    Report.line2 output "读回" (sprintf "D%d" (r 6)) (sprintf "%.2f Nm³/h（理论稀释风）" vAir)
                    Report.line2 output "读回" (sprintf "D%d" (r 8)) (sprintf "%.2f Nm³/h（风机选型）" qFan)
                    Report.line2 output "读回" (sprintf "D%d" (r 10)) (sprintf "%.1f m³/h（工况）" qAct)
                    Report.line2 output "读回" (sprintf "D%d" (r 12)) (sprintf "%.0f mm（风道内径）" duct)

                    Should.equal true (abs (m - mBefore) < 0.000001)
                    Should.equal true (abs (vNh3 - m / 17.0 * 22.4) < 0.01)
                    Should.equal true (abs (vAir - vNh3 * 19.0) < 0.01)
                    Should.equal true (abs (qFan - vAir * 1.1) < 0.01)
                    Should.equal true (abs (qAct - qFan * (293.15 / 273.15) * (101.325 / 101.21)) < 0.1)
                    Should.equal true (duct > 150.0 && duct < 350.0)

                    book.Save()

                    { Backup = backup
                      FullName = fullName
                      SavedBefore = savedBefore
                      Nh3TitleRow = nh3Title
                      Nh3ActualRow = nh3ActualRow
                      TitleRow = titleRow
                      M = m
                      VNh3 = vNh3
                      VAir = vAir
                      QFan = qFan
                      QAct = qAct
                      Duct = duct })

            let mtimeAfter = File.GetLastWriteTimeUtc YuntuDilutionAir.target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.line output "存盘" (sprintf "%s　%s" outcome.FullName (DateTime.Now.ToString "HH:mm:ss"))

            Report.conclusion
                output
                (sprintf
                    "通过：第七章（第%d行起）按 HJ 562-2010 6.4.3 写入——耗氨 %.4f kg/h → 氨气 %.2f Nm³/h → 理论稀释风 %.2f Nm³/h（氨5%%） → 风机选型 %.2f Nm³/h（+10%%裕量）；工况 %.1f m³/h、风道内径 %.0f mm；写入前Saved=%b"
                    outcome.TitleRow
                    outcome.M
                    outcome.VNh3
                    outcome.VAir
                    outcome.QFan
                    outcome.QAct
                    outcome.Duct
                    outcome.SavedBefore)
        }
