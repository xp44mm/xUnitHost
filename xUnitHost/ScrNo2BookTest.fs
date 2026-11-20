/// 赛科 SCR 脱硝计算书：需脱除的 NO2（算法参照浩锐《河北浩锐陶瓷计算》催化剂表 C30）
///
/// 参照算法：需脱除量(kg/h) = 标态烟气量(Nm3/h) × 降低浓度(mg/Nm3) / 10^6
///   浩锐：C13=139720.55554734447，C28=C19-C23=274.13，C30=38.30 kg/h
///   赛科：Q_N=20000，ΔC=200-30=170，M=3.4 kg/h
/// 参数取自《1115已解密_合同附件：SCR脱硝催化剂采购技术协议.docx》
///
/// 挂回 ExcelVSTO 黑板给出的 PID 13396，在赛科工作簿新建「计算书」表。
/// 真表先备份到系统临时目录，改完读回核对；绝不新建 / Quit Excel 进程。
namespace XUnitHost

open System
open System.IO
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal No2Book =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR烟道与反应器截面计算.xlsx"
    let sheetName = "计算书"
    let pid = 13396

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

    /// 行定义。@KEY 在写入时按行号展开成 D 列地址。
    let rows () : Row list =
        [ band "一、设计输入（取自 1115 技术协议；浅蓝格可改）"
          { Key = "QN"; No = "1"; Item = "标态烟气量"; Sym = "Q_N"; Val = N 20000.0
            Unit = "Nm3/h"; Note = "协议：工况烟气量 20000 Nm3/h（Nm3 即标态）" }
          { Key = "CIN"; No = "2"; Item = "脱硝入口 NOx（以 NO2 计）浓度"; Sym = "C_in"; Val = N 200.0
            Unit = "mg/Nm3"; Note = "协议：入口 NOx 200 mg/Nm3（基准氧 11%）" }
          { Key = "COUT"; No = "3"; Item = "脱硝出口 NOx（以 NO2 计）浓度"; Sym = "C_out"; Val = N 30.0
            Unit = "mg/Nm3"; Note = "协议：出口 NOx ≤30 mg/Nm3" }
          { Key = "OREF"; No = "4"; Item = "基准氧含量"; Sym = "O2,ref"; Val = N 11.0
            Unit = "%"; Note = "协议：入口浓度基准氧 11%" }
          { Key = "H2O"; No = "5"; Item = "入口含湿量"; Sym = "H2O"; Val = N 2.0
            Unit = "%"; Note = "协议：脱硝入口含湿量 2%" }
          { Key = "TIN"; No = "6"; Item = "设计温度"; Sym = "t"; Val = S "150 / 170"
            Unit = "℃"; Note = "协议：150 ℃ 与 170 ℃；标态质量计算与温度无关" }
          { Key = "DP"; No = "7"; Item = "系统负压"; Sym = "ΔP"; Val = S "500 ~ 1200"
            Unit = "Pa"; Note = "协议：烟气系统负压 500~1200 Pa" }

          band "二、NO2 脱除计算（算法同浩锐《催化剂》表）"
          { Key = "FO2"; No = "8"; Item = "氧量修正系数"; Sym = "f_O2"; Val = N 1.0
            Unit = "—"; Note = "入口/出口同为 11% 基准氧，无需折算；实测氧不同按 (21-O2)/(21-O2,ref) 修正" }
          { Key = "DC"; No = "9"; Item = "降低的 NO2 浓度"; Sym = "ΔC"; Val = F "@CIN-@COUT"
            Unit = "mg/Nm3"; Note = "= 入口 − 出口（同基准氧）" }
          { Key = "ETA"; No = "10"; Item = "脱硝效率"; Sym = "η"; Val = F "@DC/@CIN*100"
            Unit = "%"; Note = "协议要求 ≥90%；按入口 200 / 出口 30 口径为 85%" }
          { Key = "MNO2"; No = "11"; Item = "需脱除的 NO2 量"; Sym = "M_NO2"; Val = F "@QN*@DC/10^6"
            Unit = "kg/h"; Note = "= 标态烟气量 × 降低浓度 ÷10^6（浩锐 C30 算法）" }
          { Key = "MNO2D"; No = "12"; Item = "需脱除的 NO2 量（按日）"; Sym = "M_NO2,d"; Val = F "@MNO2*24"
            Unit = "kg/d"; Note = "= 小时量 ×24，按连续运行计" }

          band "三、二噁英协同（协议指标，附带核算）"
          { Key = "DIN"; No = "13"; Item = "入口二噁英"; Sym = "C_d,in"; Val = N 5.0
            Unit = "ng-TEQ/Nm3"; Note = "协议：二噁英入口 5 ng-TEQ/Nm3" }
          { Key = "DOUT"; No = "14"; Item = "出口二噁英"; Sym = "C_d,out"; Val = N 0.5
            Unit = "ng-TEQ/Nm3"; Note = "协议：出口 ≤0.5 ng-TEQ/Nm3" }
          { Key = "DETA"; No = "15"; Item = "二噁英脱除率"; Sym = "η_d"; Val = F "(@DIN-@DOUT)/@DIN*100"
            Unit = "%"; Note = "协议要求 ≥90%；本口径正好 90%" }
          { Key = "MD"; No = "16"; Item = "需脱除二噁英量"; Sym = "M_d"; Val = F "@QN*(@DIN-@DOUT)/10^9"
            Unit = "g-TEQ/h"; Note = "= 标态烟气量 × 降低浓度 ÷10^9" }

          band "四、口径与参照"
          { Key = ""; No = ""; Item = "1. 参照表《河北浩锐陶瓷计算-和单沟通之后.xlsx》催化剂页：C13=139720.55554734447（标态湿烟气量），C28=274.13 mg/Nm3，C30=38.30 kg/h。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "2. 你给出的 139720.55554734447 位于催化剂!C13，不是 C10（C10=大气压 99600 Pa）。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "3. NOx 浓度按环保口径以 NO2 计，无需再乘分子量换算；标态质量流量与 150/170 ℃ 无关。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "4. 协议同时写 NOx 脱除率 ≥90% 与出口 ≤30 mg/Nm3；入口 200 时二者对应 85% / 90%，本表按出口 30 实算并标注差异。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" } ]

    /// 把 @KEY 展开成 "D<行号>"
    let expand (formula: string) (rowOf: Map<string, int>) =
        Regex.Replace(
            formula,
            "@([A-Za-z0-9_,]+)",
            fun m ->
                let key = m.Groups.[1].Value
                match Map.tryFind key rowOf with
                | Some n -> "D" + string n
                | None -> failwithf "公式引用了不存在的行：%s" key
        )

type ScrNo2BookTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科计算书 只读清点 Excel 实例与工作簿``() : Task =
        task {
            Report.title output "赛科计算书　只读清点：挂回 Excel 实例，确认目标工作簿在场"
            Report.line output "目标 PID" (string No2Book.pid)
            Report.line output "目标工作簿" No2Book.target

            let! app = ExcelHost.ExcelTask.GetApplicationAsync No2Book.pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Report.line output "反查 PID" (sprintf "%A" back)
            Should.equal (Some No2Book.pid) back

            let books =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count ->
                          let b = app.Workbooks.Item(i)
                          sprintf "%s　|　%s　|　Saved=%b" b.Name b.FullName b.Saved ])

            Report.line output "打开的工作簿数" (string books.Length)
            for b in books do
                Report.line output "工作簿" b

            let hit = books |> List.exists(fun s -> s.Contains No2Book.target)
            Report.line output "目标在场" (string hit)
            Should.equal true hit
            Report.conclusion output "通过：挂回同一只 Excel，目标工作簿已在场，可接着建计算书"
        }

    [<GuardedFact>]
    member this.``赛科计算书 需脱除NO2 建表并读回核对``() : Task =
        task {
            Report.title output "赛科 SCR 计算书：需脱除的 NO2（参照浩锐 C30 算法）"
            let rows = No2Book.rows ()
            let rowOf =
                rows
                |> List.mapi(fun i r -> r, 5 + i)
                |> List.filter(fun (r, _) -> r.Key <> "")
                |> List.map(fun (r, n) -> r.Key, n)
                |> Map.ofList

            // 改真文件前先备份到系统临时目录
            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算[建计算书前]%s.xlsx" stamp)
            File.Copy(No2Book.target, backup, true)
            Report.line output "备份" backup
            Should.equal true (File.Exists backup)

            let! app = ExcelHost.ExcelTask.GetApplicationAsync No2Book.pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Should.equal (Some No2Book.pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = No2Book.target))

            match bookOpt with
            | None -> failwith "赛科工作簿不在该 Excel 实例中，拒绝新建"
            | Some book ->
                Report.line output "认人" (STA.run(fun () -> sprintf "PID %d　%s" No2Book.pid book.FullName))

                // 同名表删掉重建，保证干净
                STA.run(fun () ->
                    app.DisplayAlerts <- false
                    for i = book.Worksheets.Count downto 1 do
                        let s = book.Worksheets.Item(i) :?> Worksheet
                        if s.Name = No2Book.sheetName then s.Delete())

                let sheet =
                    STA.run(fun () ->
                        let s = book.Worksheets.Add() :?> Worksheet
                        s.Name <- No2Book.sheetName
                        s)

                // Worksheets.Add 可能顺带追加一张空表（改前只有「截面计算」「Sheet1」），
                // 只删本次产生的空表：无内容、且名字不是三张既有表之一。
                STA.run(fun () ->
                    for i = book.Worksheets.Count downto 1 do
                        let s = book.Worksheets.Item(i) :?> Worksheet
                        let used = s.UsedRange
                        let empty =
                            isNull (used.Value2)
                            || (match used.Value2 with :? string as t -> t = "" | _ -> false)
                        let known = s.Name = "截面计算" || s.Name = "Sheet1" || s.Name = No2Book.sheetName
                        if not known && empty then
                            Report.line output "清理空表" s.Name
                            s.Delete())

                let put (addr: string) (value: obj) = STA.run(fun () -> sheet.Range(addr).Value2 <- value)
                let formula (addr: string) (text: string) = STA.run(fun () -> sheet.Range(addr).Formula2 <- box text)
                let noteCell (addr: string) (text: string) =
                    STA.run(fun () ->
                        let cell = sheet.Range(addr)
                        cell.NumberFormat <- "@"
                        cell.Value2 <- box text)

                put "A1" (box "赛科化工 SCR 脱硝计算书 —— 需脱除的 NO2")
                put "A2" (box "算法参照《河北浩锐陶瓷计算》催化剂表 C30：需脱除量 = 标态烟气量 × 降低浓度 ÷10^6；参数取自 1115 技术协议")
                put "A3" (box "入口/出口同为 11% 基准氧，无需氧量折算；标态质量流量与 150/170 ℃ 无关")

                [ "序号"; "项目"; "符号"; "计算值"; "单位"; "公式 / 取值依据" ]
                |> List.iteri(fun i h -> put (sprintf "%c4" (char (65 + i))) (box h))

                for i, r in List.indexed rows do
                    let n = 5 + i
                    if r.No <> "" then put (sprintf "A%d" n) (box r.No)
                    put (sprintf "B%d" n) (box r.Item)
                    if r.Sym <> "" then put (sprintf "C%d" n) (box r.Sym)

                    match r.Val with
                    | No2Book.N v -> put (sprintf "D%d" n) (box v)
                    | No2Book.F t -> formula (sprintf "D%d" n) ("=" + No2Book.expand t rowOf)
                    | No2Book.S t -> if t <> "" then put (sprintf "D%d" n) (box t)

                    if r.Unit <> "" then put (sprintf "E%d" n) (box r.Unit)
                    if r.Note <> "" then noteCell (sprintf "F%d" n) r.Note

                STA.run(fun () ->
                    (sheet.Columns.Item(1) :?> Range).ColumnWidth <- 6.0
                    (sheet.Columns.Item(2) :?> Range).ColumnWidth <- 32.0
                    (sheet.Columns.Item(3) :?> Range).ColumnWidth <- 12.0
                    (sheet.Columns.Item(4) :?> Range).ColumnWidth <- 16.0
                    (sheet.Columns.Item(5) :?> Range).ColumnWidth <- 14.0
                    (sheet.Columns.Item(6) :?> Range).ColumnWidth <- 92.0
                    (sheet.Rows.Item("1") :?> Range).Font.Bold <- true
                    (sheet.Rows.Item("4") :?> Range).Font.Bold <- true
                    (sheet.Rows.Item("4") :?> Range).Interior.Color <- 0xE7E6E6
                    sheet.Range("A1").Font.Size <- 12.0)

                let inputKeys = [ "QN"; "CIN"; "COUT"; "OREF"; "H2O"; "FO2"; "DIN"; "DOUT" ]
                let fmt =
                    [ "DC", "0.0"; "ETA", "0.0"; "MNO2", "0.000"; "MNO2D", "0.00"
                      "DETA", "0.0"; "MD", "0.000000" ]

                STA.run(fun () ->
                    for key in inputKeys do
                        match Map.tryFind key rowOf with
                        | Some n -> sheet.Range(sprintf "D%d" n).Interior.Color <- 0xDEEDF7
                        | None -> ()
                    for key, f in fmt do
                        match Map.tryFind key rowOf with
                        | Some n -> sheet.Range(sprintf "D%d" n).NumberFormat <- f
                        | None -> ())

                STA.run(fun () -> book.Save())
                STA.run(fun () -> app.CalculateFullRebuild() |> ignore)
                Report.line output "保存" (STA.run(fun () -> book.FullName))

                let textOf key =
                    match Map.tryFind key rowOf with
                    | Some n -> STA.run(fun () -> (sheet.Cells.Item(n, 4) :?> Range).Text |> string)
                    | None -> "(缺行)"

                for key in [ "QN"; "CIN"; "COUT"; "DC"; "ETA"; "MNO2"; "MNO2D"; "DIN"; "DOUT"; "DETA"; "MD" ] do
                    Report.line2 output "读回" key (textOf key)

                Should.equal "20000" ((textOf "QN").Trim())
                Should.equal "170.0" ((textOf "DC").Trim())
                Should.equal "3.400" ((textOf "MNO2").Trim())
                Should.equal "85.0" ((textOf "ETA").Trim())
                Should.equal "81.60" ((textOf "MNO2D").Trim())

                let errors =
                    [ for i in 0 .. rows.Length - 1 do
                          let t = STA.run(fun () -> (sheet.Cells.Item(5 + i, 4) :?> Range).Text |> string)
                          if t.Contains "#" then yield sprintf "D%d=%s" (5 + i) t ]

                Report.line output "公式错误" (sprintf "%d 处" errors.Length)
                for e in errors do Report.line2 output "错误" "" e
                Should.equal 0 errors.Length
                Report.conclusion output "通过：计算书已建在读回核对，需脱除 NO2 = 3.400 kg/h（81.60 kg/d）"
        }
