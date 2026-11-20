/// 云图计算书：新增「喷氨格栅」工作表，按 DeepSeek 设计结论做 AIG 初步计算。
/// 挂回用户正开着的 Excel（PID 认人、不新建、不 Quit）；同名页拒绝覆盖，先备份再写。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuAigSheet =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let sheetName = "喷氨格栅"
    let calcName = "计算书"

    let heads = [ "序号"; "参数"; "符号"; "数值"; "单位"; "来源/说明" ]

    let text (sheet: Worksheet) (addr: string) : string =
        match sheet.Range(addr).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (addr: string) : float =
        Convert.ToDouble(sheet.Range(addr).Value2, Globalization.CultureInfo.InvariantCulture)

open YuntuAigSheet

type YuntuAigSheetTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 新增喷氨格栅设计页``() : Task =
        task {
            Report.title output "云图计算书：新增「喷氨格栅」工作表（挂回用户 Excel）"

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

            Assert.True(File.Exists target, sprintf "找不到计算书：%s" target)
            let mtimeBefore = File.GetLastWriteTimeUtc target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[加喷氨格栅页前]%s.xlsx" stamp)
            File.Copy(target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))
            Should.equal mtimeBefore (File.GetLastWriteTimeUtc target)

            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查PID" (sprintf "%A" back)
            Should.equal (Some pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = target))
            if bookOpt.IsNone then failwith "计算书不在该 Excel 实例中，拒绝建页"
            let book = bookOpt.Value

            let namesBefore =
                STA.run(fun () -> [ for i in 1 .. book.Worksheets.Count -> (book.Worksheets.Item(i) :?> Worksheet).Name ])
            Report.line output "改前表" (String.concat " / " namesBefore)
            if namesBefore |> List.exists(fun n -> n = sheetName) then
                failwithf "工作簿已有「%s」页，拒绝覆盖；请先确认后删除" sheetName

            // 按内容定位引用行，避免用户删行后地址漂移
            let refs =
                STA.run(fun () ->
                    let cs = book.Worksheets.Item(calcName) :?> Worksheet
                    let used = cs.UsedRange
                    let last = used.Row + used.Rows.Count - 1
                    let findRow (col: string) (key: string) =
                        [ 1 .. last ]
                        |> List.tryFind(fun r -> (text cs (sprintf "%s%d" col r)).Contains key)
                        |> function
                        | Some r -> r
                        | None -> failwithf "计算书中找不到含「%s」的 %s 列" key col

                    let designRow = findRow "A" "设计工况"
                    let maxCRow = findRow "B" "稀释后氨浓度上限"
                    let qActRow = findRow "B" "工况稀释风量"

                    Report.line output "认人-设计工况" (text cs (sprintf "A%d" designRow))
                    Report.line output "认人-氨浓度" (text cs (sprintf "B%d" maxCRow))
                    Report.line output "认人-工况风量" (text cs (sprintf "B%d" qActRow))
                    Should.equal true ((text cs (sprintf "A%d" designRow)) = "设计工况")
                    Should.equal true ((text cs (sprintf "B%d" maxCRow)).Contains "稀释后氨浓度上限")
                    Should.equal true ((text cs (sprintf "B%d" qActRow)).Contains "工况稀释风量")

                    designRow, maxCRow, qActRow)

            let designRow, maxCRow, qActRow = refs
            let qGasRef = sprintf "=计算书!D%d" designRow
            let cMaxRef = sprintf "=计算书!D%d" maxCRow
            let qMixRef = sprintf "=计算书!D%d" qActRow

            let alertsBefore = STA.run(fun () -> app.DisplayAlerts)
            STA.run(fun () -> app.DisplayAlerts <- false)

            let sheet =
                STA.run(fun () ->
                    let s = book.Worksheets.Add() :?> Worksheet
                    s.Name <- sheetName
                    try
                        s.Move(Type.Missing, box (book.Worksheets.Item(book.Worksheets.Count)))
                    with _ -> ()
                    s)

            let put (addr: string) (v: obj) = STA.run(fun () -> sheet.Range(addr).Value2 <- v)
            let fx (addr: string) (f: string) = STA.run(fun () -> sheet.Range(addr).Formula2 <- box f)
            let putText (addr: string) (s: string) =
                STA.run(fun () ->
                    sheet.Range(addr).NumberFormat <- "@"
                    sheet.Range(addr).Value2 <- box s)

            let header (row: int) =
                heads
                |> List.iteri(fun i h -> put (sprintf "%c%d" (char (65 + i)) row) (box h))

            // 一、设计输入
            put "A1" (box "喷氨格栅（AIG）设计计算书")
            put "A2" (box "按 DeepSeek 设计结论：Φ3600 圆形烟道、直管段受限，以喷嘴密度/出口速度/分区可调为主；引用本簿「计算书」工况值。")
            put "A3" (box "一、设计输入（浅蓝底为可改输入）")
            header 4

            let inputs =
                [ (1, "烟道内径", "D", box 3600.0, "mm", "用户给定 Φ3600")
                  (2, "烟道截面积", "A", box "=PI()*(D5/1000)^2/4", "m²", "圆截面 π(D/1000)²/4")
                  (3, "设计工况烟气量", "Q_gas", box qGasRef, "m³/h", "引用第一章设计工况(430℃)")
                  (4, "工况烟气流量", "q_gas", box "=D7/3600", "m³/s", "换算为秒流量")
                  (5, "烟气流速", "v_gas", box "=D8/D6", "m/s", "与第三章 D25 互为校核")
                  (6, "氨空混合气量（工况）", "Q_mix", box qMixRef, "m³/h", "引用第七章工况稀释风量，约1681.2")
                  (7, "混合气流量", "q_mix", box "=D10/3600", "m³/s", "换算为秒流量")
                  (8, "混合气氨浓度", "C_NH3", box cMaxRef, "%", "HJ 562-2010，≤5%")
                  (9, "纯氨体积流量", "V_NH3", box "=D10*D12/100", "m³/h", "混合气量×氨浓度")
                  (10, "喷嘴密度下限", "n_min", box 25.0, "只/m²", "文献经验下限")
                  (11, "喷嘴密度上限", "n_max", box 44.0, "只/m²", "文献经验上限")
                  (12, "设计喷嘴密度", "n", box 30.0, "只/m²", "区间内取 30（偏保守）")
                  (13, "喷嘴总数", "N", box "=ROUND(D6*D16,0)", "只", "截面积×设计密度，约305")
                  (14, "渐缩支管段数", "n_seg", box 5.0, "段", "第三节管径递减用，可改") ]

            for (n, p, s, v, u, noteText) in inputs do
                let rr = 4 + n
                put (sprintf "A%d" rr) (box n)
                put (sprintf "B%d" rr) (box p)
                put (sprintf "C%d" rr) (box s)
                match v with
                | :? string as f when f.StartsWith "=" -> fx (sprintf "D%d" rr) f
                | x -> put (sprintf "D%d" rr) x
                put (sprintf "E%d" rr) (box u)
                putText (sprintf "F%d" rr) noteText

            // 二、喷嘴出口核算
            put "A20" (box "二、喷嘴出口流速核算（目标 v_nozzle ≥ 15 m/s）")
            header 21

            let nozzles =
                [ (1, "单只喷嘴混合气量", "q_noz", box "=D10/D17", "m³/h", "总混合气量÷喷嘴总数")
                  (2, "单只喷嘴流量", "q_noz_s", box "=D22/3600", "m³/s", "换算为秒流量")
                  (3, "喷嘴出口直径", "d", box 12.0, "mm", "初选 12 mm，可改")
                  (4, "喷嘴出口面积", "A_n", box "=PI()*(D24/1000)^2/4", "m²", "单个喷嘴孔口面积")
                  (5, "喷嘴出口流速", "v_noz", box "=D23/D25", "m/s", "与烟气速度相当，目标≥15")
                  (6, "射流/烟气流速比", "k_v", box "=D26/D9", "—", "穿透判据，>1 有利于穿透")
                  (7, "达到15m/s所需直径", "d_15", box "=SQRT(4*D23/(PI()*15))*1000", "mm", "反算上限直径")
                  (8, "喷嘴出口总面积", "ΣA_n", box "=D17*D25", "m²", "全部喷嘴孔口面积之和")
                  (9, "孔口/支管面积比", "r_A", box 0.28, "—", "NASA 分流歧管参考值，核算用") ]

            for (n, p, s, v, u, noteText) in nozzles do
                let rr = 21 + n
                put (sprintf "A%d" rr) (box n)
                put (sprintf "B%d" rr) (box p)
                put (sprintf "C%d" rr) (box s)
                match v with
                | :? string as f when f.StartsWith "=" -> fx (sprintf "D%d" rr) f
                | x -> put (sprintf "D%d" rr) x
                put (sprintf "E%d" rr) (box u)
                putText (sprintf "F%d" rr) noteText

            // 三、渐缩支管管径递减
            put "A32" (box "三、渐缩支管管径递减：D1/Da = [n/(n-a+1)]^0.5（n 取 D18）")
            [ "段号 a"; "剩余段数 n-a+1"; "管径比 D1/Da"; "相对管径 Da/D1"; "说明"; "备注" ]
            |> List.iteri(fun i h -> put (sprintf "%c33" (char (65 + i))) (box h))

            for a in 1 .. 5 do
                let rr = 33 + a
                put (sprintf "A%d" rr) (box (float a))
                fx (sprintf "B%d" rr) (sprintf "=$D$18-A%d+1" rr)
                fx (sprintf "C%d" rr) (sprintf "=($D$18/B%d)^0.5" rr)
                fx (sprintf "D%d" rr) (sprintf "=1/C%d" rr)
                putText (sprintf "E%d" rr) (if a = 1 then "首段基准 D1" else sprintf "第 %d 段" a)

            // 四、布置与验证要点
            put "A40" (box "四、布置与验证要点（专门针对前后直管段受限）")
            let notes =
                [ "象限斜方向交错开孔：四个象限 45°/135°/225°/315° 布置喷嘴，相邻支管错开半个节距，避免形成连续氨气条带"
                  "射流方向优先垂直于烟气流向（横流）；不用纯顺流；若改逆流必须加防堵挡板"
                  "分区可调：圆形截面按同心圆或扇形分 4~6 区，每区独立调节阀 + 流量监测，现场逐点实测"
                  "位置：格栅尽量远离上游弯头/变径；下游留空间，必要时加低阻力静态混合元件（X 型/短叶片）"
                  "验证目标：CFD 校核首层催化剂入口氨氮摩尔比 Cv ≤ 5%，系统压降在引风机裕量内"
                  "均流：孔口总面积/支管截面积参考 0.28；单支管首末端喷嘴流量偏差目标 ±5%" ]

            notes
            |> List.iteri(fun i t ->
                let rr = 41 + i
                put (sprintf "A%d" rr) (box (i + 1))
                putText (sprintf "B%d" rr) t)

            STA.run(fun () ->
                (sheet.Columns.Item(1) :?> Range).ColumnWidth <- 8.0
                (sheet.Columns.Item(2) :?> Range).ColumnWidth <- 42.0
                (sheet.Columns.Item(3) :?> Range).ColumnWidth <- 13.0
                (sheet.Columns.Item(4) :?> Range).ColumnWidth <- 16.0
                (sheet.Columns.Item(5) :?> Range).ColumnWidth <- 12.0
                (sheet.Columns.Item(6) :?> Range).ColumnWidth <- 72.0
                (sheet.Rows.Item("1") :?> Range).Font.Bold <- true
                (sheet.Rows.Item("1") :?> Range).Font.Size <- 12.0
                for r in [ 4; 21; 33 ] do
                    (sheet.Rows.Item(string r) :?> Range).Font.Bold <- true
                    (sheet.Rows.Item(string r) :?> Range).Interior.Color <- 0xE7E6E6
                for r in [ 3; 20; 32; 40 ] do
                    (sheet.Rows.Item(string r) :?> Range).Font.Bold <- true
                for r in [ 6; 7; 10; 12; 13; 14; 16; 24 ] do
                    sheet.Range(sprintf "D%d" r).Interior.Color <- 0xDEEDF7
                for r in [ 6; 9; 13; 23; 25; 29 ] do
                    sheet.Range(sprintf "D%d" r).NumberFormat <- "0.0000"
                for r in [ 7; 8; 10; 11; 22; 26; 28; 30 ] do
                    sheet.Range(sprintf "D%d" r).NumberFormat <- "0.00"
                for r in [ 5; 15; 16; 17; 18; 24 ] do
                    sheet.Range(sprintf "D%d" r).NumberFormat <- "0"
                for r in 34 .. 38 do
                    sheet.Range(sprintf "C%d" r).NumberFormat <- "0.000"
                    sheet.Range(sprintf "D%d" r).NumberFormat <- "0.000")

            STA.run(fun () ->
                app.CalculateFullRebuild() |> ignore
                book.Save()
                app.DisplayAlerts <- alertsBefore)

            let vals =
                STA.run(fun () ->
                    [ "D6"; "D7"; "D9"; "D10"; "D13"; "D17"; "D22"; "D26"; "D28"; "C38" ]
                    |> List.map(fun a -> a, number sheet a))

            for a, v in vals do
                Report.line2 output "读回" a (sprintf "%.5f" v)

            let get a = vals |> List.find(fun (k, _) -> k = a) |> snd
            Should.equal true (abs (get "D6" - 10.17876) < 0.001)
            Should.equal true (abs (get "D9" - 11.833) < 0.01)
            Should.equal true (abs (get "D10" - 1681.2) < 0.5)
            Should.equal true (get "D17" = 305.0)
            Should.equal true (abs (get "D26" - 13.54) < 0.05)
            Should.equal true (abs (get "D28" - 11.40) < 0.05)
            Should.equal true (abs (get "C38" - 2.236) < 0.01)

            let mtimeAfter = File.GetLastWriteTimeUtc target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.conclusion output (sprintf "通过：新增「%s」页——喷嘴 %d 只、单嘴 %.2f m³/h、出口流速 %.2f m/s、达到15m/s需直径 %.2f mm，公式全开并引用计算书" sheetName (int (get "D17")) (get "D22") (get "D26") (get "D28"))
        }
