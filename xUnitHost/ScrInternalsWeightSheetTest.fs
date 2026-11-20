/// 赛科化工 SCR 塔内件重量页：顶部一个整流格栅 + 若干层催化剂支撑梁。
///
/// 题给口径：
///   1. 整流格栅 180 kg/m2，全塔只有顶部一个，不乘层数；
///   2. 催化剂支撑梁纵横垂直：主梁 I25a，2 m 间距，布置在截面偶数米侧；
///      次梁 I14，1 m 间距；每层相同，总梁重乘层数。
///
/// 单重取 GB/T 706 热轧普通工字钢：I25a = 38.105 kg/m，I14 = 16.89 kg/m。
/// 偶数米侧判定：边长恰为整数米的一边；两边都是/都不是整数米时取长边。
/// 梁根数 = ROUNDUP(另一边 / 间距, 0) + 边梁标志（默认 1，两端都算；改 0 则只算内梁）。
/// 主梁沿偶数米侧跨越，次梁垂直跨越；两项均为可改输入，改口径只改格子不改代码。
///
/// 挂回 ExcelVSTO 黑板给出的 PID（XUNITHOST_EXCEL_PID），只改点名工作簿。
/// 改前备份到系统临时目录，核对 mtime，Save 后逐格读回；绝不新建 / Quit Excel 进程。
namespace XUnitHost

open System
open System.IO
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal InternalsWeight =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"
    let sheetName = "scr塔内件重量"

    type C =
        | N of float
        | F of string
        | S of string

    type Row =
        { Key: string
          No: string
          Item: string
          Sym: string
          Val: C
          Unit: string
          Note: string }

    let private band (title: string) : Row =
        { Key = ""; No = ""; Item = title; Sym = ""; Val = S ""; Unit = ""; Note = "" }

    let rows () : Row list =
        [ band "一、设计输入（浅蓝格可改；截面尺寸默认取本簿「截面计算」D53 / D54）"
          { Key = "B"; No = "1"; Item = "截面宽度（非偶数米侧）"; Sym = "b"; Val = N 1.55
            Unit = "m"; Note = "默认取截面计算!D53 取整后宽度；给定尺寸时直接改本格" }
          { Key = "L"; No = "2"; Item = "截面长度（偶数米侧）"; Sym = "L"; Val = N 2.0
            Unit = "m"; Note = "默认取截面计算!D54 取整后长度；本例 2 m 为偶数米侧，主梁沿此边" }
          { Key = "NL"; No = "3"; Item = "催化剂层数"; Sym = "n"; Val = N 3.0
            Unit = "层"; Note = "2 用 1 备；每层梁型与布置相同，梁重总量乘层数" }
          { Key = "QG"; No = "4"; Item = "整流格栅面密度"; Sym = "q_g"; Val = N 180.0
            Unit = "kg/m2"; Note = "题给：顶部一个整流格栅 180 kg/m2" }
          { Key = "QM"; No = "5"; Item = "主梁线密度（I25a）"; Sym = "q_m"; Val = N 38.105
            Unit = "kg/m"; Note = "GB/T 706 热轧普通工字钢 I25a = 38.105 kg/m" }
          { Key = "QS"; No = "6"; Item = "次梁线密度（I14）"; Sym = "q_s"; Val = N 16.89
            Unit = "kg/m"; Note = "GB/T 706 热轧普通工字钢 I14 = 16.89 kg/m" }
          { Key = "SM"; No = "7"; Item = "主梁间距"; Sym = "s_m"; Val = N 2.0
            Unit = "m"; Note = "题给：I25a 2 m 间距，布置在截面偶数米侧" }
          { Key = "SS"; No = "8"; Item = "次梁间距"; Sym = "s_s"; Val = N 1.0
            Unit = "m"; Note = "题给：I14 1 m 间距，与主梁垂直" }
          { Key = "KE"; No = "9"; Item = "边梁计入标志"; Sym = "k_e"; Val = N 1.0
            Unit = "—"; Note = "1=两端边梁都算 ROUNDUP(跨度/间距)+1；0=只算内梁" }

          band "二、截面与整流格栅（格栅全塔一个）"
          { Key = "AREA"; No = "10"; Item = "截面面积"; Sym = "A"; Val = F "@B*@L"
            Unit = "m2"; Note = "A = b × L" }
          { Key = "WG"; No = "11"; Item = "整流格栅重量"; Sym = "G_g"; Val = F "@AREA*@QG"
            Unit = "kg"; Note = "G_g = A × q_g，不乘层数" }

          band "三、单层催化剂支撑梁"
          { Key = "EVEN"; No = "12"; Item = "偶数米侧长度"; Sym = "a"
            Val = F "IF(INT(@L)=@L,@L,IF(INT(@B)=@B,@B,MAX(@B,@L)))"
            Unit = "m"; Note = "L 为整数米取 L，否则 B 为整数米取 B，都不是取长边；主梁沿此边" }
          { Key = "OTH"; No = "13"; Item = "另一边长度"; Sym = "c"
            Val = F "IF(@EVEN=@L,@B,@L)"
            Unit = "m"; Note = "与主梁垂直的边，次梁沿此边" }
          { Key = "NM"; No = "14"; Item = "主梁根数"; Sym = "N_m"
            Val = F "ROUNDUP(@OTH/@SM,0)+@KE"
            Unit = "根"; Note = "= ROUNDUP(c / 2 m, 0) + k_e；本例 c=1.55 m，取 2 根" }
          { Key = "NS"; No = "15"; Item = "次梁根数"; Sym = "N_s"
            Val = F "ROUNDUP(@EVEN/@SS,0)+@KE"
            Unit = "根"; Note = "= ROUNDUP(a / 1 m, 0) + k_e；本例 a=2 m，取 3 根" }
          { Key = "LM"; No = "16"; Item = "主梁单根长度"; Sym = "l_m"; Val = F "@EVEN"
            Unit = "m"; Note = "主梁沿偶数米侧跨越，单根跨度 = a" }
          { Key = "LS"; No = "17"; Item = "次梁单根长度"; Sym = "l_s"; Val = F "@OTH"
            Unit = "m"; Note = "次梁垂直于主梁，单根跨度 = c" }
          { Key = "WM"; No = "18"; Item = "单层主梁重量"; Sym = "G_m"
            Val = F "@NM*@LM*@QM"
            Unit = "kg"; Note = "= 根数 × 单根长 × I25a 线密度" }
          { Key = "WS"; No = "19"; Item = "单层次梁重量"; Sym = "G_s"
            Val = F "@NS*@LS*@QS"
            Unit = "kg"; Note = "= 根数 × 单根长 × I14 线密度" }
          { Key = "WL"; No = "20"; Item = "单层梁重合计"; Sym = "G_1"
            Val = F "@WM+@WS"
            Unit = "kg/层"; Note = "= 主梁重 + 次梁重" }

          band "四、总重"
          { Key = "WB"; No = "21"; Item = "催化剂梁总重"; Sym = "G_b"
            Val = F "@WL*@NL"
            Unit = "kg"; Note = "= 单层梁重 × 层数" }
          { Key = "WT"; No = "22"; Item = "塔内件总重"; Sym = "G"
            Val = F "@WG+@WB"
            Unit = "kg"; Note = "= 整流格栅 + 全部催化剂梁" }
          { Key = "WTT"; No = "23"; Item = "塔内件总重"; Sym = "G_t"
            Val = F "@WT/1000"
            Unit = "t"; Note = "= 总重 kg ÷ 1000" }

          band "五、口径与依据"
          { Key = ""; No = ""; Item = "1. 格栅 180 kg/m2、I25a 2 m 间距（偶数米侧）、I14 1 m 间距按题给；两种工字钢线密度取 GB/T 706 标准值。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "2. 偶数米侧 = 边长恰为整数米的一边（本例 2 m）；两边都满足或都不满足时取长边。主梁沿此边，次梁与之垂直。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "3. 梁根数按 ROUNDUP(跨度 / 间距, 0) + 边梁标志计算；若实际只算内梁，把「边梁计入标志」改为 0 即整体重算。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "4. 格栅只在顶部布置一个，不随层数增加；催化剂梁每层相同，层数只乘梁重。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" } ]

    /// @KEY 展开成 D<行号>
    let expand (formula: string) (rowOf: Map<string, int>) =
        Regex.Replace(
            formula,
            "@([A-Za-z0-9_]+)",
            fun m ->
                let key = m.Groups.[1].Value

                match Map.tryFind key rowOf with
                | Some n -> "D" + string n
                | None -> failwithf "公式引用了不存在的行：%s" key
        )

type ScrInternalsWeightSheetTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科塔内件重量 建页并读回核对``() : Task =
        task {
            Report.title output "赛科 SCR 塔内件重量：顶部整流格栅 + 催化剂梁（挂回用户 Excel）"
            let rows = InternalsWeight.rows ()
            let rowOf =
                rows
                |> List.mapi(fun i r -> r, 5 + i)
                |> List.filter(fun (r, _) -> r.Key <> "")
                |> List.map(fun (r, n) -> r.Key, n)
                |> Map.ofList

            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：这条要挂在活着的 Excel 上")

            let pid = int pidText
            Report.line output "目标 PID" (string pid)
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查 PID" (sprintf "%A" back)
            Should.equal (Some pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = InternalsWeight.target))

            match bookOpt with
            | None -> failwith "赛科工作簿不在该 Excel 实例中，拒绝建页"
            | Some book ->
                let info = FileInfo InternalsWeight.target
                let mtimeBefore = info.LastWriteTimeUtc
                Report.line
                    output
                    "原件"
                    (sprintf "%s　mtime=%s　%d bytes" InternalsWeight.target (mtimeBefore.ToString "yyyy-MM-dd HH:mm:ss") info.Length)

                // 改真文件前先备份到项目外，确认成功；复用前核对 mtime 未变
                let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
                let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[建塔内件重量页前]%s.xlsx" stamp)
                File.Copy(InternalsWeight.target, backup, true)
                Report.line output "备份" backup
                Should.equal true (File.Exists backup)
                Should.equal mtimeBefore (File.GetLastWriteTimeUtc InternalsWeight.target)

                let namesBefore =
                    STA.run(fun () -> [ for i in 1 .. book.Worksheets.Count -> (book.Worksheets.Item(i) :?> Worksheet).Name ])

                Report.line output "改前表" (String.concat " / " namesBefore)

                STA.run(fun () ->
                    app.DisplayAlerts <- false
                    // 同名页是同样的代码造出来的：先删再建，保证干净
                    for i = book.Worksheets.Count downto 1 do
                        let s = book.Worksheets.Item(i) :?> Worksheet
                        if s.Name = InternalsWeight.sheetName then s.Delete())

                let sheet =
                    STA.run(fun () ->
                        let s = book.Worksheets.Add() :?> Worksheet
                        s.Name <- InternalsWeight.sheetName

                        try
                            s.Move(Type.Missing, box (book.Worksheets.Item(book.Worksheets.Count)))
                        with _ ->
                            ()

                        s)

                let put (addr: string) (value: obj) = STA.run(fun () -> sheet.Range(addr).Value2 <- value)
                let formula (addr: string) (text: string) = STA.run(fun () -> sheet.Range(addr).Formula2 <- box text)
                let textCell (addr: string) (text: string) =
                    STA.run(fun () ->
                        let c = sheet.Range(addr)
                        c.NumberFormat <- "@"
                        c.Value2 <- box text)

                put "A1" (box "赛科化工 SCR 塔内件重量（整流格栅 + 催化剂支撑梁）")
                put
                    "A2"
                    (box
                        "只改浅蓝底输入格：截面尺寸默认取本簿「截面计算」D53 / D54，层数按 3（2 用 1 备）。格栅全塔一个不乘层数，梁重乘层数。")

                put "A3" (box "工字钢单重：I25a 38.105 kg/m、I14 16.89 kg/m（GB/T 706）；边梁标志 1=两端都算，0=只算内梁。")

                [ "序号"; "项目"; "符号"; "数值"; "单位"; "公式 / 取值依据" ]
                |> List.iteri(fun i h -> put (sprintf "%c4" (char (65 + i))) (box h))

                for i, r in List.indexed rows do
                    let n = 5 + i
                    if r.No <> "" then put (sprintf "A%d" n) (box r.No)
                    put (sprintf "B%d" n) (box r.Item)
                    if r.Sym <> "" then put (sprintf "C%d" n) (box r.Sym)

                    match r.Val with
                    | InternalsWeight.N v -> put (sprintf "D%d" n) (box v)
                    | InternalsWeight.F t -> formula (sprintf "D%d" n) ("=" + InternalsWeight.expand t rowOf)
                    | InternalsWeight.S t -> if t <> "" then put (sprintf "D%d" n) (box t)

                    if r.Unit <> "" then put (sprintf "E%d" n) (box r.Unit)
                    if r.Note <> "" then textCell (sprintf "F%d" n) r.Note

                let inputKeys = [ "B"; "L"; "NL"; "QG"; "QM"; "QS"; "SM"; "SS"; "KE" ]
                let fmt2 = [ "AREA"; "B"; "L"; "EVEN"; "OTH"; "LM"; "LS"; "NM"; "NS" ]
                let fmt3 = [ "WG"; "WM"; "WS"; "WL"; "WB"; "WT" ]

                STA.run(fun () ->
                    (sheet.Columns.Item(1) :?> Range).ColumnWidth <- 6.0
                    (sheet.Columns.Item(2) :?> Range).ColumnWidth <- 30.0
                    (sheet.Columns.Item(3) :?> Range).ColumnWidth <- 11.0
                    (sheet.Columns.Item(4) :?> Range).ColumnWidth <- 14.0
                    (sheet.Columns.Item(5) :?> Range).ColumnWidth <- 10.0
                    (sheet.Columns.Item(6) :?> Range).ColumnWidth <- 88.0
                    (sheet.Rows.Item("1") :?> Range).Font.Bold <- true
                    (sheet.Rows.Item("4") :?> Range).Font.Bold <- true
                    (sheet.Rows.Item("4") :?> Range).Interior.Color <- 0xE7E6E6
                    sheet.Range("A1").Font.Size <- 12.0

                    for key in inputKeys do
                        match Map.tryFind key rowOf with
                        | Some n -> sheet.Range(sprintf "D%d" n).Interior.Color <- 0xDEEDF7
                        | None -> ()

                    for key in fmt2 do
                        match Map.tryFind key rowOf with
                        | Some n -> sheet.Range(sprintf "D%d" n).NumberFormat <- "0.00"
                        | None -> ()

                    for key in fmt3 do
                        match Map.tryFind key rowOf with
                        | Some n -> sheet.Range(sprintf "D%d" n).NumberFormat <- "0.000"
                        | None -> ()

                    match Map.tryFind "WTT" rowOf with
                    | Some n -> sheet.Range(sprintf "D%d" n).NumberFormat <- "0.000"
                    | None -> ())

                STA.run(fun () ->
                    app.CalculateFullRebuild() |> ignore
                    book.Save())

                let namesAfter =
                    STA.run(fun () -> [ for i in 1 .. book.Worksheets.Count -> (book.Worksheets.Item(i) :?> Worksheet).Name ])

                Report.line output "改后表" (String.concat " / " namesAfter)
                Report.line output "保存" (STA.run(fun () -> book.FullName))
                Report.line output "新 mtime" ((File.GetLastWriteTimeUtc InternalsWeight.target).ToString "yyyy-MM-dd HH:mm:ss")

                let textOf key =
                    match Map.tryFind key rowOf with
                    | Some n -> STA.run(fun () -> (sheet.Cells.Item(n, 4) :?> Range).Text |> string)
                    | None -> "(缺行)"

                let valOf key =
                    match Map.tryFind key rowOf with
                    | Some n -> STA.run(fun () -> (sheet.Cells.Item(n, 4) :?> Range).Value2 |> Convert.ToDouble)
                    | None -> nan

                for key in
                    [ "B"; "L"; "NL"; "AREA"; "WG"; "EVEN"; "OTH"; "NM"; "NS"
                      "WM"; "WS"; "WL"; "WB"; "WT"; "WTT" ] do
                    Report.line2 output "读回" key (textOf key)

                Should.equal 3.1 (Math.Round(valOf "AREA", 3))
                Should.equal 558.0 (Math.Round(valOf "WG", 3))
                Should.equal 2.0 (Math.Round(valOf "EVEN", 3))
                Should.equal 1.55 (Math.Round(valOf "OTH", 3))
                Should.equal 2.0 (Math.Round(valOf "NM", 3))
                Should.equal 3.0 (Math.Round(valOf "NS", 3))
                Should.equal 230.959 (Math.Round(valOf "WL", 3))
                Should.equal 1250.876 (Math.Round(valOf "WT", 3))

                let errors =
                    [ for i in 0 .. rows.Length - 1 do
                          let t = STA.run(fun () -> (sheet.Cells.Item(5 + i, 4) :?> Range).Text |> string)
                          if t.Contains "#" then yield sprintf "D%d=%s" (5 + i) t ]

                Report.line output "公式错误" (sprintf "%d 处" errors.Length)
                for e in errors do Report.line2 output "错误" "" e
                Should.equal 0 errors.Length
                Should.equal namesBefore.Length (namesAfter.Length - 1)
                STA.run(fun () -> app.DisplayAlerts <- true)
                Report.conclusion output "通过：塔内件重量页已建并读回，总重 1250.876 kg（1.251 t），其余页未动"
        }
