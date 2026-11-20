/// 云图计算书：喷氨格栅页改为平行管（叉式）布置——先算孔位，再定管间距与管根数。
/// 挂回用户正开着的 Excel（PID 认人、不新建、不 Quit）；先备份，按参数名定位，重复执行只替换自己写过的两节。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuAigFork =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let sheetName = "喷氨格栅"

    let text (sheet: Worksheet) (addr: string) : string =
        match sheet.Range(addr).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (addr: string) : float =
        Convert.ToDouble(sheet.Range(addr).Value2, Globalization.CultureInfo.InvariantCulture)

open YuntuAigFork

type YuntuAigForkLayoutTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 喷氨格栅改为平行管叉式布置算管距管数``() : Task =
        task {
            Report.title output "云图计算书：喷氨格栅页新增平行管（叉式）孔位 → 管间距 / 管根数"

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
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[叉式布置改前]%s.xlsx" stamp)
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
            if bookOpt.IsNone then failwith "计算书不在该 Excel 实例中，拒绝改动"
            let book = bookOpt.Value

            let refs =
                STA.run(fun () ->
                    let sheet = book.Worksheets.Item(sheetName) :?> Worksheet
                    Report.line output "认人-A1" (text sheet "A1")
                    Should.equal true ((text sheet "A1").Contains "喷氨格栅")
                    let used = sheet.UsedRange
                    let last = used.Row + used.Rows.Count - 1
                    let findRow (key: string) =
                        [ 1 .. last ]
                        |> List.tryFind(fun r -> (text sheet (sprintf "B%d" r)).Contains key)
                        |> function
                        | Some r -> r
                        | None -> failwithf "喷氨格栅页找不到参数「%s」" key

                    let dRow = findRow "烟道内径"
                    let aRow = findRow "烟道截面积"
                    let nRow = findRow "设计喷嘴密度"
                    let totalRow = findRow "喷嘴总数"
                    let nozzleDRow = findRow "喷嘴出口直径"
                    for r in [ dRow; aRow; nRow; totalRow; nozzleDRow ] do
                        Report.line2 output "认人" (sprintf "B%d" r) (text sheet (sprintf "B%d" r))
                    Should.equal true ((text sheet (sprintf "B%d" nRow)) = "设计喷嘴密度")
                    Should.equal true ((text sheet (sprintf "B%d" totalRow)) = "喷嘴总数")
                    dRow, aRow, nRow, totalRow, nozzleDRow, last)

            let dRow, aRow, nRow, totalRow, nozzleDRow, lastBefore = refs
            let aD = sprintf "D%d" dRow
            let nD = sprintf "D%d" nRow
            let totalD = sprintf "D%d" totalRow
            let nozzleDD = sprintf "D%d" nozzleDRow

            let alertsBefore = STA.run(fun () -> app.DisplayAlerts)
            STA.run(fun () -> app.DisplayAlerts <- false)

            // 只删自己上次写的两节；用户自行添加的内容不动
            let startRow =
                STA.run(fun () ->
                    let sheet = book.Worksheets.Item(sheetName) :?> Worksheet
                    let owned =
                        [ 1 .. lastBefore ]
                        |> List.filter(fun r ->
                            let t = text sheet (sprintf "A%d" r)
                            t.StartsWith "四、平行管（叉式）" || t.StartsWith "五、各管孔位明细")
                    let lastKept =
                        match owned with
                        | [] -> lastBefore
                        | _ ->
                            let from = List.min owned
                            Report.line output "清理旧节" (sprintf "%d~%d" from lastBefore)
                            sheet.Range(sprintf "%d:%d" from lastBefore).Delete() |> ignore
                            from - 1
                    let s = lastKept + 2
                    Report.line output "新节起始行" (string s)
                    s)

            // 用当前输入先算管根数，决定逐管明细表行数
            let pipeCount =
                STA.run(fun () ->
                    let sheet = book.Worksheets.Item(sheetName) :?> Worksheet
                    let dia = number sheet aD
                    let dens = number sheet nD
                    let pitch = 100.0
                    let theoretical = 1000000.0 / (pitch * dens)
                    int (Math.Round(dia / theoretical, MidpointRounding.AwayFromZero)))

            Report.line output "管根数预算" (string pipeCount)

            let sheet = STA.run(fun () -> book.Worksheets.Item(sheetName) :?> Worksheet)
            let put (addr: string) (v: obj) = STA.run(fun () -> sheet.Range(addr).Value2 <- v)
            let fx (addr: string) (f: string) = STA.run(fun () -> sheet.Range(addr).Formula2 <- box f)
            let putText (addr: string) (s: string) =
                STA.run(fun () ->
                    sheet.Range(addr).NumberFormat <- "@"
                    sheet.Range(addr).Value2 <- box s)

            let title1 = startRow
            put (sprintf "A%d" title1) (box "四、平行管（叉式）孔位布置 → 管间距 / 管根数")
            let hdr1 = title1 + 1
            [ "序号"; "参数"; "符号"; "数值"; "单位"; "来源/说明" ]
            |> List.iteri(fun i h -> put (sprintf "%c%d" (char (65 + i)) hdr1) (box h))

            let first = hdr1 + 1
            let r i = first + i - 1
            let title2 = r 15 + 2
            let hdr2 = title2 + 1

            let rows =
                [ (1, "喷嘴出口直径", "d", box (sprintf "=%s" nozzleDD), "mm", "引用第二节喷嘴出口直径")
                  (2, "沿管孔间距", "p", box 100.0, "mm", "叉式交错孔距，初取 100 mm，可改")
                  (3, "设计喷嘴密度", "n", box (sprintf "=%s" nD), "只/m²", "引用第一节设计喷嘴密度")
                  (4, "理论管间距", "s0", box (sprintf "=1000000/(D%d*D%d)" (r 2) (r 3)), "mm", "1 m²=10⁶ mm²；s0=10⁶/(n·p)")
                  (5, "管根数", "M", box (sprintf "=ROUND(%s/D%d,0)" aD (r 4)), "根", "按烟道直径/理论管间距取整")
                  (6, "实际管间距", "s", box (sprintf "=%s/D%d" aD (r 5)), "mm", "D/M，沿直径等距排布")
                  (7, "单管平均喷嘴数", "n_avg", box (sprintf "=%s/D%d" totalD (r 5)), "只/根", "总喷嘴数/管根数")
                  (8, "中心管长度", "L_max", box (sprintf "=%s" aD), "mm", "过圆心的管最长")
                  (9, "中心管喷嘴数", "N_max", box (sprintf "=ROUND(D%d/D%d,0)" (r 8) (r 2)), "只", "中心管长度/孔距")
                  (10, "最外管中心距", "y_max", box (sprintf "=(D%d-1)/2*D%d" (r 5) (r 6)), "mm", "距圆心最远管的位置")
                  (11, "最外管长度", "L_min", box (sprintf "=2*SQRT(MAX(0,(%s/2)^2-D%d^2))" aD (r 10)), "mm", "圆内弦长 2√((D/2)²-y²)")
                  (12, "最外管喷嘴数", "N_min", box (sprintf "=ROUND(D%d/D%d,0)" (r 11) (r 2)), "只", "最外管长度/孔距")
                  (13, "叉式错位量", "Δ", box (sprintf "=D%d/2" (r 2)), "mm", "相邻管错开半个孔距")
                  (14, "逐管孔数合计", "ΣN", box (sprintf "=SUM(D%d:D%d)" (hdr2 + 1) (hdr2 + pipeCount)), "只", "见下节逐管明细")
                  (15, "孔数偏差", "δ", box (sprintf "=(D%d-%s)/%s*100" (r 14) totalD totalD), "%", "与喷嘴总数偏差，宜≤5%") ]

            for (i, p, s, v, u, noteText) in rows do
                let rr = r i
                put (sprintf "A%d" rr) (box i)
                put (sprintf "B%d" rr) (box p)
                put (sprintf "C%d" rr) (box s)
                match v with
                | :? string as f when f.StartsWith "=" -> fx (sprintf "D%d" rr) f
                | x -> put (sprintf "D%d" rr) x
                put (sprintf "E%d" rr) (box u)
                putText (sprintf "F%d" rr) noteText

            // 五、逐管孔位明细
            put (sprintf "A%d" title2) (box "五、各管孔位明细（叉式：偶数管错开半个孔距）")
            [ "管号"; "中心距 y (mm)"; "管长 L (mm)"; "孔数"; "错位 (mm)"; "备注" ]
            |> List.iteri(fun i h -> put (sprintf "%c%d" (char (65 + i)) hdr2) (box h))

            for j in 1 .. pipeCount do
                let rr = hdr2 + j
                put (sprintf "A%d" rr) (box j)
                fx (sprintf "B%d" rr) (sprintf "=(A%d-(D$%d+1)/2)*D$%d" rr (r 5) (r 6))
                fx (sprintf "C%d" rr) (sprintf "=2*SQRT(MAX(0,(%s/2)^2-B%d^2))" aD rr)
                fx (sprintf "D%d" rr) (sprintf "=ROUND(C%d/D$%d,0)" rr (r 2))
                fx (sprintf "E%d" rr) (sprintf "=IF(MOD(A%d,2)=0,D$%d,0)" rr (r 13))
                putText (sprintf "F%d" rr) (if j % 2 = 0 then "偶数管：错开 p/2" else "基准管")

            let noteRow = hdr2 + pipeCount + 1
            putText
                (sprintf "A%d" noteRow)
                "说明：叉式布置=平行管、相邻管喷嘴错开半个孔距。先按孔距 p 排孔，再由 s0=10⁶/(n·p) 定理论管间距、M=ROUND(D/s0) 定管根数；逐管孔数按弦长取整，合计与设计喷嘴总数偏差宜≤5%。"

            STA.run(fun () ->
                (sheet.Rows.Item(string title1) :?> Range).Font.Bold <- true
                (sheet.Rows.Item(string title2) :?> Range).Font.Bold <- true
                for hr in [ hdr1; hdr2 ] do
                    (sheet.Rows.Item(string hr) :?> Range).Font.Bold <- true
                    (sheet.Rows.Item(string hr) :?> Range).Interior.Color <- 0xE7E6E6
                sheet.Range(sprintf "D%d" (r 2)).Interior.Color <- 0xDEEDF7
                for i in [ 4; 6; 10; 11; 13 ] do
                    sheet.Range(sprintf "D%d" (r i)).NumberFormat <- "0.000"
                for i in [ 5; 7; 9; 12; 14 ] do
                    sheet.Range(sprintf "D%d" (r i)).NumberFormat <- "0"
                sheet.Range(sprintf "D%d" (r 15)).NumberFormat <- "0.00"
                for rr in hdr2 + 1 .. hdr2 + pipeCount do
                    sheet.Range(sprintf "B%d:D%d" rr rr).NumberFormat <- "0.0"
                    sheet.Range(sprintf "D%d" rr).NumberFormat <- "0"
                    sheet.Range(sprintf "E%d" rr).NumberFormat <- "0.0")

            STA.run(fun () ->
                app.CalculateFullRebuild() |> ignore
                book.Save()
                app.DisplayAlerts <- alertsBefore)

            let vals =
                STA.run(fun () ->
                    [ sprintf "D%d" (r 4); sprintf "D%d" (r 5); sprintf "D%d" (r 6)
                      sprintf "D%d" (r 9); sprintf "D%d" (r 12); sprintf "D%d" (r 14); sprintf "D%d" (r 15) ]
                    |> List.map(fun a -> a, number sheet a))

            for a, v in vals do
                Report.line2 output "读回" a (sprintf "%.5f" v)

            let get a = vals |> List.find(fun (k, _) -> k = a) |> snd
            Should.equal true (abs ((get (sprintf "D%d" (r 4))) - 333.33) < 0.1)
            Should.equal true (get (sprintf "D%d" (r 5)) = float pipeCount)
            Should.equal true (abs ((get (sprintf "D%d" (r 6))) - 3600.0 / float pipeCount) < 0.01)
            Should.equal true (get (sprintf "D%d" (r 9)) = 36.0)
            Should.equal true (get (sprintf "D%d" (r 12)) = 15.0)
            Should.equal true (abs (get (sprintf "D%d" (r 15))) < 5.0)

            let mtimeAfter = File.GetLastWriteTimeUtc target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.conclusion
                output
                (sprintf
                    "通过：叉式平行管 %d 根，理论管距 %.2f mm、实际管距 %.2f mm；中心管 %d 孔、最外管 %d 孔、逐管合计 %d 孔（偏差 %.2f%%）"
                    pipeCount
                    (get (sprintf "D%d" (r 4)))
                    (get (sprintf "D%d" (r 6)))
                    (int (get (sprintf "D%d" (r 9))))
                    (int (get (sprintf "D%d" (r 12))))
                    (int (get (sprintf "D%d" (r 14))))
                    (get (sprintf "D%d" (r 15))))
        }
