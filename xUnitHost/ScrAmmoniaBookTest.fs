/// 赛科 SCR 氨区计算：参照《河北浩锐陶瓷计算-和单沟通之后.xlsx》氨区页算法。
///
/// 链条：需脱除NOx量 → 纯氨理论耗量(×NH3/NO2分子量) → ×氨氮摩尔比1.2
///       → ÷氨水20% → ÷密度0.923 得氨水 L/h → 储罐容量/外形 → 卸氨泵/计量泵/地坑泵。
/// 需脱除量引用本工作簿「计算书」!D17（3.4 kg/h）。
///
/// 与浩锐的差异（已在表内口径区标注）：
///   - 摩尔质量写常量 17.03 / 46.01，不依赖 _xll.molar；
///   - 电机功率按标准系列向上选，不依赖 _xll.电机额定功率；
///   - 浩锐计量泵/地坑泵轴功率公式乘效率（笔误），本表统一按 ρgQH/η；
///   - 浩锐氨区 D6 引用 催化剂!C27 但缓存值等于 C30，本表直接引用 计算书!D17。
///
/// 挂回 ExcelVSTO 黑板 PID 13396，真表先备份到系统临时目录，改完读回核对。
namespace XUnitHost

open System
open System.IO
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal AmmoniaBook =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR烟道与反应器截面计算.xlsx"
    let sheetName = "氨区"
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

    /// 标准电机系列向上选（kW）。浩锐用 _xll.电机额定功率，这里写成纯公式免插件依赖。
    let private motor (p: string) =
        sprintf
            "IF(%s<=0.37,0.37,IF(%s<=0.55,0.55,IF(%s<=0.75,0.75,IF(%s<=1.1,1.1,IF(%s<=1.5,1.5,IF(%s<=2.2,2.2,IF(%s<=3,3,IF(%s<=4,4,5.5))))))))"
            p p p p p p p p

    /// 行定义。@KEY 在写入时按行号展开成 D 列地址；跨表引用直接写字面量。
    let rows () : Row list =
        [ band "一、氨水耗量计算（参照浩锐氨区页）"
          { Key = "MNOX"; No = "1"; Item = "需脱除 NOx 量"; Sym = "M_NOx"; Val = F "'计算书'!D17"
            Unit = "kg/h"; Note = "引用本工作簿「计算书」D17 = 3.4 kg/h" }
          { Key = "MNH3"; No = "2"; Item = "NH3 摩尔质量"; Sym = "M_NH3"; Val = N 17.03
            Unit = "g/mol"; Note = "浩锐用 _xll.molar（17.03052），这里写常量 17.03 免插件依赖" }
          { Key = "MNO2"; No = "3"; Item = "NO2 摩尔质量"; Sym = "M_NO2"; Val = N 46.01
            Unit = "g/mol"; Note = "浩锐用 _xll.molar（46.0055），这里写常量 46.01" }
          { Key = "MTH"; No = "4"; Item = "纯氨理论耗量"; Sym = "m_NH3,th"; Val = F "@MNOX*@MNH3/@MNO2"
            Unit = "kg/h"; Note = "= 需脱除 NOx × NH3 分子量 ÷ NO2 分子量" }
          { Key = "ALPHA"; No = "5"; Item = "氨氮摩尔比（实际/理论）"; Sym = "α"; Val = N 1.2
            Unit = "—"; Note = "SCR 喷氨裕量，一般 1.0~1.2（同浩锐）" }
          { Key = "MNH3A"; No = "6"; Item = "纯氨实际耗量"; Sym = "m_NH3"; Val = F "@MTH*@ALPHA"
            Unit = "kg/h"; Note = "= 理论耗量 × 氨氮摩尔比" }
          { Key = "WAQ"; No = "7"; Item = "氨水质量分数"; Sym = "w"; Val = N 0.2
            Unit = "—"; Note = "20% 氨水（同浩锐）" }
          { Key = "RHO"; No = "8"; Item = "氨水密度"; Sym = "ρ"; Val = N 0.923
            Unit = "t/m3"; Note = "20% 氨水常温密度约 0.923 t/m3" }
          { Key = "MAQ"; No = "9"; Item = "氨水耗量"; Sym = "m_aq"; Val = F "@MNH3A/@WAQ"
            Unit = "kg/h"; Note = "= 纯氨实际耗量 ÷ 质量分数" }
          { Key = "VAQ"; No = "10"; Item = "氨水体积耗量"; Sym = "V_aq"; Val = F "@MAQ/@RHO"
            Unit = "L/h"; Note = "= kg/h ÷ t/m3，数值即 L/h" }

          band "二、氨水储罐容量计算"
          { Key = "NUNIT"; No = "11"; Item = "机组（SCR）数量"; Sym = "n"; Val = N 1.0
            Unit = "套"; Note = "赛科按单套 SCR；浩锐为 4 条窑线，多台改此格" }
          { Key = "VDAY"; No = "12"; Item = "氨水日耗量"; Sym = "V_day"; Val = F "@VAQ*@NUNIT*24/1000"
            Unit = "m3/天"; Note = "= 体积耗量 × 套数 × 24 ÷ 1000" }
          { Key = "TSTORE"; No = "13"; Item = "储存天数"; Sym = "t_s"; Val = N 5.0
            Unit = "天"; Note = "罐车补氨周期 5~10 天，取 5（同浩锐）" }
          { Key = "FILL"; No = "14"; Item = "储罐填充系数"; Sym = "f"; Val = N 1.0
            Unit = "—"; Note = "储罐有效容积系数（同浩锐）" }
          { Key = "VREQ"; No = "15"; Item = "储罐有效容积需求"; Sym = "V_req"; Val = F "@VDAY*@TSTORE*@FILL"
            Unit = "m3"; Note = "= 日耗量 × 储存天数 ÷ 填充系数" }

          band "三、氨水储罐外形计算（立式/单罐）"
          { Key = "VCAL"; No = "16"; Item = "计算容积"; Sym = "V_cal"; Val = F "@VREQ"
            Unit = "m3"; Note = "按有效容积需求定容；浩锐此处手填 50 m3" }
          { Key = "DREF"; No = "17"; Item = "参考直径"; Sym = "D_ref"; Val = F "ROUND((1.1*@VCAL)^(1/3),1)"
            Unit = "m"; Note = "= (1.1×容积)^(1/3)，取整到 0.1 m" }
          { Key = "DIA"; No = "18"; Item = "直径"; Sym = "D"; Val = N 1.2
            Unit = "m"; Note = "向上取标准规格，≥参考直径" }
          { Key = "HGT"; No = "19"; Item = "高度"; Sym = "H"; Val = N 2.0
            Unit = "m"; Note = "立式罐直段高度" }
          { Key = "VEFF"; No = "20"; Item = "有效容积"; Sym = "V_eff"; Val = F "PI()*@DIA^2/4*(@HGT-0.5)"
            Unit = "m3"; Note = "= πD²/4×(H−0.5)，扣 0.5 m 气相空间" }
          { Key = "VCHK"; No = "21"; Item = "容积校核"; Sym = "—"
            Val = F "IF(@VEFF>=@VREQ,\"满足\",\"不足\")"
            Unit = "—"; Note = "有效容积 ≥ 需求即满足" }
          { Key = "WTANK"; No = "22"; Item = "储罐重量（估）"; Sym = "W"; Val = N 0.8
            Unit = "t"; Note = "小罐估重；浩锐用 _xll.箱子重量(D,H)" }
          { Key = "MAT"; No = "23"; Item = "材质"; Sym = "—"; Val = S "304"
            Unit = "—"; Note = "304 不锈钢（同浩锐）" }
          { Key = "PRICE"; No = "24"; Item = "材料单价"; Sym = "—"; Val = N 25000.0
            Unit = "元/吨"; Note = "同浩锐" }
          { Key = "PCOST"; No = "25"; Item = "储罐单价"; Sym = "—"; Val = F "@WTANK*@PRICE/10000"
            Unit = "万元/座"; Note = "= 重量 × 单价 ÷ 10000" }

          band "四、卸氨泵"
          { Key = "QUNL"; No = "26"; Item = "流量"; Sym = "Q"; Val = N 24.0
            Unit = "m3/h"; Note = "常数，与罐车卸车时间有关（同浩锐）" }
          { Key = "HUNL"; No = "27"; Item = "扬程"; Sym = "H"; Val = N 15.0
            Unit = "m"; Note = "同浩锐" }
          { Key = "RUNL"; No = "28"; Item = "密度"; Sym = "ρ"; Val = N 0.923
            Unit = "t/m3"; Note = "20% 氨水" }
          { Key = "EUNL"; No = "29"; Item = "效率"; Sym = "η"; Val = N 0.5
            Unit = "—"; Note = "50%" }
          { Key = "PUNL"; No = "30"; Item = "轴功率"; Sym = "P"; Val = F "9.80665*(@QUNL/3600)*@HUNL*@RUNL/@EUNL"
            Unit = "kW"; Note = "= ρgQH/η（浩锐同口径）" }
          { Key = "MUNL"; No = "31"; Item = "电机功率"; Sym = "P_m"; Val = F (motor "@PUNL")
            Unit = "kW"; Note = "按标准电机系列向上选；浩锐用 _xll.电机额定功率" }
          { Key = "NUNL"; No = "32"; Item = "数量"; Sym = "—"; Val = N 2.0
            Unit = "台"; Note = "一用一备" }

          band "五、氨水供给泵 / 喷枪"
          { Key = "NPR"; No = "33"; Item = "运行泵台数"; Sym = "—"; Val = N 1.0
            Unit = "台"; Note = "同浩锐" }
          { Key = "NSPR"; No = "34"; Item = "每台泵带喷枪数"; Sym = "—"; Val = N 4.0
            Unit = "支/台"; Note = "同浩锐" }
          { Key = "QSPR"; No = "35"; Item = "单支喷枪流量"; Sym = "q"; Val = F "@VAQ/(@NPR*@NSPR)"
            Unit = "L/h"; Note = "总氨水均分到各喷枪；浩锐把总量当单支流量，本表按均分" }
          { Key = "KMAR"; No = "36"; Item = "选型余量系数"; Sym = "k"; Val = N 1.5
            Unit = "—"; Note = "泵额定流量按运行需量上浮 30%~50%" }
          { Key = "QSEL"; No = "37"; Item = "供给泵选型流量"; Sym = "Q_sel"; Val = F "@VAQ*@KMAR/1000"
            Unit = "m3/h"; Note = "= 总氨水体积耗量 × 余量系数" }

          band "六、氨水计量泵"
          { Key = "QMET"; No = "38"; Item = "流量"; Sym = "Q"; Val = N 0.6
            Unit = "m3/h"; Note = "容积式往复泵（柱塞/隔膜），同浩锐" }
          { Key = "HMET"; No = "39"; Item = "扬程"; Sym = "H"; Val = N 100.0
            Unit = "m"; Note = "同浩锐" }
          { Key = "RMET"; No = "40"; Item = "密度"; Sym = "ρ"; Val = N 0.923
            Unit = "t/m3"; Note = "20% 氨水" }
          { Key = "EMET"; No = "41"; Item = "效率"; Sym = "η"; Val = N 0.5
            Unit = "—"; Note = "50%" }
          { Key = "PMET"; No = "42"; Item = "轴功率"; Sym = "P"; Val = F "9.80665*(@QMET/3600)*@HMET*@RMET/@EMET"
            Unit = "kW"; Note = "= ρgQH/η；浩锐此泵误乘效率，本表改为除效率" }
          { Key = "MMET"; No = "43"; Item = "电机功率"; Sym = "P_m"; Val = F (motor "@PMET")
            Unit = "kW"; Note = "按标准电机系列向上选" }
          { Key = "NMET"; No = "44"; Item = "数量"; Sym = "—"; Val = N 2.0
            Unit = "台"; Note = "一用一备" }

          band "七、地坑泵"
          { Key = "QPIT"; No = "45"; Item = "流量"; Sym = "Q"; Val = N 10.0
            Unit = "m3/h"; Note = "常数（同浩锐）" }
          { Key = "HPIT"; No = "46"; Item = "扬程"; Sym = "H"; Val = N 15.0
            Unit = "m"; Note = "常数（同浩锐）" }
          { Key = "RPIT"; No = "47"; Item = "密度"; Sym = "ρ"; Val = N 1.0
            Unit = "t/m3"; Note = "水" }
          { Key = "EPIT"; No = "48"; Item = "效率"; Sym = "η"; Val = N 0.5
            Unit = "—"; Note = "50%" }
          { Key = "PPIT"; No = "49"; Item = "轴功率"; Sym = "P"; Val = F "9.80665*(@QPIT/3600)*@HPIT*@RPIT/@EPIT"
            Unit = "kW"; Note = "= ρgQH/η；浩锐此泵误乘效率，本表改为除效率" }
          { Key = "MPIT"; No = "50"; Item = "电机功率"; Sym = "P_m"; Val = F (motor "@PPIT")
            Unit = "kW"; Note = "按标准电机系列向上选" }
          { Key = "NPIT"; No = "51"; Item = "数量"; Sym = "—"; Val = N 1.0
            Unit = "台"; Note = "同浩锐" }

          band "八、口径与参照"
          { Key = ""; No = ""; Item = "1. 氨水耗量链与浩锐氨区页一致：需脱除量×NH3/NO2→×氨氮比1.2→÷20%→÷密度0.923。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "2. 摩尔质量、电机功率用常量/纯公式，不依赖 XLL 插件；罐重用小罐估值 0.8 t。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "3. 浩锐计量泵(D56)、地坑泵(D65)轴功率公式乘效率（笔误），本表统一按 ρgQH/η 修正。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "4. 浩锐氨区 D6 引用 催化剂!C27 但缓存值等于 C30（38.30 kg/h）；本表直接引用 计算书!D17（3.4 kg/h）。"
            Sym = ""; Val = S ""; Unit = ""; Note = "" } ]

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

type ScrAmmoniaBookTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科氨区 只读清点 Excel 实例与工作簿``() : Task =
        task {
            Report.title output "赛科氨区　只读清点：挂回 Excel 实例，确认目标工作簿在场"
            Report.line output "目标 PID" (string AmmoniaBook.pid)

            let! app = ExcelHost.ExcelTask.GetApplicationAsync AmmoniaBook.pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Should.equal (Some AmmoniaBook.pid) back
            Report.line output "反查 PID" (sprintf "%A" back)

            let books =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count ->
                          let b = app.Workbooks.Item(i)
                          sprintf "%s　|　%s" b.Name b.FullName ])

            for b in books do
                Report.line output "工作簿" b

            let hit = books |> List.exists(fun s -> s.Contains AmmoniaBook.target)
            Should.equal true hit
            Report.conclusion output "通过：挂回同一只 Excel，目标工作簿在场"
        }

    [<GuardedFact>]
    member this.``赛科氨区 建表并读回核对``() : Task =
        task {
            Report.title output "赛科 SCR 氨区计算：参照浩锐氨区页，需脱除量接计算书"
            let rows = AmmoniaBook.rows ()
            let rowOf =
                rows
                |> List.mapi(fun i r -> r, 5 + i)
                |> List.filter(fun (r, _) -> r.Key <> "")
                |> List.map(fun (r, n) -> r.Key, n)
                |> Map.ofList

            // 改真文件前备份
            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR氨区[建表前]%s.xlsx" stamp)
            File.Copy(AmmoniaBook.target, backup, true)
            Report.line output "备份" backup
            Should.equal true (File.Exists backup)

            let! app = ExcelHost.ExcelTask.GetApplicationAsync AmmoniaBook.pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Should.equal (Some AmmoniaBook.pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = AmmoniaBook.target))

            match bookOpt with
            | None -> failwith "赛科工作簿不在该 Excel 实例中，拒绝新建"
            | Some book ->
                Report.line output "认人" (STA.run(fun () -> sprintf "PID %d　%s" AmmoniaBook.pid book.FullName))

                STA.run(fun () ->
                    app.DisplayAlerts <- false
                    for i = book.Worksheets.Count downto 1 do
                        let s = book.Worksheets.Item(i) :?> Worksheet
                        if s.Name = AmmoniaBook.sheetName then s.Delete())

                let sheet =
                    STA.run(fun () ->
                        let s = book.Worksheets.Add() :?> Worksheet
                        s.Name <- AmmoniaBook.sheetName
                        s)

                // Add 可能顺带追加空表，只删本次产生的空表
                STA.run(fun () ->
                    for i = book.Worksheets.Count downto 1 do
                        let s = book.Worksheets.Item(i) :?> Worksheet
                        let used = s.UsedRange
                        let empty =
                            isNull (used.Value2)
                            || (match used.Value2 with :? string as t -> t = "" | _ -> false)
                        let known = s.Name = "截面计算" || s.Name = "Sheet1" || s.Name = "计算书" || s.Name = AmmoniaBook.sheetName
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

                put "A1" (box "赛科化工 SCR 氨区计算（参照浩锐氨区页算法）")
                put "A2" (box "需脱除量引用「计算书」!D17；氨水耗量链同浩锐：×NH3/NO2→×氨氮比1.2→÷20%→÷密度0.923")
                put "A3" (box "摩尔质量/电机功率写常量或纯公式，不依赖 XLL；计量泵/地坑泵轴功率按 ρgQH/η 修正")

                [ "序号"; "项目"; "符号"; "计算值"; "单位"; "公式 / 取值依据" ]
                |> List.iteri(fun i h -> put (sprintf "%c4" (char (65 + i))) (box h))

                for i, r in List.indexed rows do
                    let n = 5 + i
                    if r.No <> "" then put (sprintf "A%d" n) (box r.No)
                    put (sprintf "B%d" n) (box r.Item)
                    if r.Sym <> "" then put (sprintf "C%d" n) (box r.Sym)

                    match r.Val with
                    | AmmoniaBook.N v -> put (sprintf "D%d" n) (box v)
                    | AmmoniaBook.F t -> formula (sprintf "D%d" n) ("=" + AmmoniaBook.expand t rowOf)
                    | AmmoniaBook.S t -> if t <> "" then put (sprintf "D%d" n) (box t)

                    if r.Unit <> "" then put (sprintf "E%d" n) (box r.Unit)
                    if r.Note <> "" then noteCell (sprintf "F%d" n) r.Note

                STA.run(fun () ->
                    (sheet.Columns.Item(1) :?> Range).ColumnWidth <- 6.0
                    (sheet.Columns.Item(2) :?> Range).ColumnWidth <- 30.0
                    (sheet.Columns.Item(3) :?> Range).ColumnWidth <- 12.0
                    (sheet.Columns.Item(4) :?> Range).ColumnWidth <- 16.0
                    (sheet.Columns.Item(5) :?> Range).ColumnWidth <- 12.0
                    (sheet.Columns.Item(6) :?> Range).ColumnWidth <- 92.0
                    (sheet.Rows.Item("1") :?> Range).Font.Bold <- true
                    (sheet.Rows.Item("4") :?> Range).Font.Bold <- true
                    (sheet.Rows.Item("4") :?> Range).Interior.Color <- 0xE7E6E6
                    sheet.Range("A1").Font.Size <- 12.0)

                let inputKeys =
                    [ "MNH3"; "MNO2"; "ALPHA"; "WAQ"; "RHO"; "NUNIT"; "TSTORE"; "FILL"
                      "DIA"; "HGT"; "WTANK"; "PRICE"; "QUNL"; "HUNL"; "RUNL"; "EUNL"
                      "NUNL"; "NPR"; "NSPR"; "KMAR"; "QMET"; "HMET"; "RMET"; "EMET"; "NMET"
                      "QPIT"; "HPIT"; "RPIT"; "EPIT"; "NPIT" ]

                let fmt =
                    [ "MNOX", "0.000"; "MTH", "0.000"; "MNH3A", "0.000"; "MAQ", "0.000"; "VAQ", "0.000"
                      "VDAY", "0.000"; "VREQ", "0.000"; "VCAL", "0.000"; "DREF", "0.0"; "VEFF", "0.000"
                      "PCOST", "0.00"; "PUNL", "0.000"; "MUNL", "0.00"; "QSEL", "0.000"
                      "PMET", "0.000"; "MMET", "0.00"; "PPIT", "0.000"; "MPIT", "0.00" ]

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

                for key in
                    [ "MNOX"; "MTH"; "MNH3A"; "MAQ"; "VAQ"; "VDAY"; "VREQ"; "DREF"; "VEFF"; "VCHK"
                      "PCOST"; "PUNL"; "MUNL"; "QSEL"; "PMET"; "MMET"; "PPIT"; "MPIT" ] do
                    Report.line2 output "读回" key (textOf key)

                // 需脱除量随「计算书」联动：动态核对源头，不写死数值
                //（用户可能改了计算书的入口/出口，氨区必须跟着变）
                let calcSheet = STA.run(fun () -> book.Worksheets.Item("计算书") :?> Worksheet)
                let calcMNOX = STA.run(fun () -> calcSheet.Range("D17").Text |> string)
                Report.line2 output "源头" "计算书!D17" calcMNOX
                Should.equal (calcMNOX.Trim()) ((textOf "MNOX").Trim())

                let valOf key =
                    match Map.tryFind key rowOf with
                    | Some n -> STA.run(fun () -> (sheet.Cells.Item(n, 4) :?> Range).Value2 |> unbox<float>)
                    | None -> failwithf "缺行：%s" key
                let m = valOf "MNOX"
                let expectVaq = m * 17.03 / 46.01 * 1.2 / 0.2 / 0.923
                let expectVreq = expectVaq * 1.0 * 24.0 / 1000.0 * 5.0 * 1.0
                Report.line2 output "链核算" "VAQ 期望/实际" (sprintf "%.6f / %.6f" expectVaq (valOf "VAQ"))
                Should.equal true (abs (valOf "VAQ" - expectVaq) < 1e-6)
                Should.equal true (abs (valOf "VREQ" - expectVreq) < 1e-6)
                Should.equal true (valOf "VREQ" <= valOf "VEFF")
                Should.equal "满足" ((textOf "VCHK").Trim())
                Should.equal "1.810" ((textOf "PUNL").Trim())
                Should.equal "2.20" ((textOf "MUNL").Trim())

                let errors =
                    [ for i in 0 .. rows.Length - 1 do
                          let t = STA.run(fun () -> (sheet.Cells.Item(5 + i, 4) :?> Range).Text |> string)
                          if t.Contains "#" then yield sprintf "D%d=%s" (5 + i) t ]

                Report.line output "公式错误" (sprintf "%d 处" errors.Length)
                for e in errors do Report.line2 output "错误" "" e
                Should.equal 0 errors.Length
                Report.conclusion
                    output
                    (sprintf
                        "通过：氨区表已建并读回，需脱除 %.3f kg/h → 氨水 %.3f L/h，储罐需求 %.3f m3，选 φ1.2×2.0 满足"
                        m (valOf "VAQ") (valOf "VREQ"))
        }

    [<GuardedFact>]
    member this.``赛科氨区 参数变更 10%氨水与计量泵Lh``() : Task =
        task {
            Report.title output "赛科氨区　原地变更：氨水 20%→10%、密度→0.92、计量泵流量 m3/h→L/h"
            let! app = ExcelHost.ExcelTask.GetApplicationAsync AmmoniaBook.pid
            let back = STA.run(fun () -> ExcelHost.Host.pidOf app)
            Should.equal (Some AmmoniaBook.pid) back

            let bookOpt =
                STA.run(fun () ->
                    [ for i in 1 .. app.Workbooks.Count -> app.Workbooks.Item(i) ]
                    |> List.tryFind(fun b -> b.FullName = AmmoniaBook.target))

            match bookOpt with
            | None -> failwith "赛科工作簿不在该 Excel 实例中，拒绝修改"
            | Some book ->
                let sheet = STA.run(fun () -> book.Worksheets.Item(AmmoniaBook.sheetName) :?> Worksheet)
                let val2 (addr: string) = STA.run(fun () -> sheet.Range(addr).Value2)
                let txt (addr: string) = STA.run(fun () -> sheet.Range(addr).Text |> string)

                // 前置结构校验：表已被用户手工调整过，确认地址未漂移再动手
                Should.equal (box "氨水质量分数") (val2 "B12")
                Should.equal (box "氨水密度") (val2 "B13")
                Should.equal (box "流量") (val2 "B26")
                Should.equal (box "密度") (val2 "B28")
                Should.equal (box "m3/h") (val2 "E26")
                Report.line output "认表" (STA.run(fun () -> sprintf "%s ! %s" book.Name AmmoniaBook.sheetName))

                // 改真表前备份（用户手改状态也要留底）
                let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
                let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR氨区[参数变更10pct前]%s.xlsx" stamp)
                File.Copy(AmmoniaBook.target, backup, true)
                Report.line output "备份" backup
                Should.equal true (File.Exists backup)

                STA.run(fun () ->
                    app.DisplayAlerts <- false
                    // 变更1：氨水质量分数 20%→10%，密度 0.923→0.92（含泵密度与说明）
                    sheet.Range("D12").Value2 <- box 0.1
                    sheet.Range("F12").Value2 <- box "10% 氨水"
                    sheet.Range("D13").Value2 <- box 0.92
                    sheet.Range("F13").Value2 <- box "10% 氨水密度按 0.92 t/m3（≈920 kg/m3）"
                    sheet.Range("D28").Value2 <- box 0.92
                    sheet.Range("F28").Value2 <- box "10% 氨水"
                    // 变更2：计量泵流量单位 m3/h→L/h，数值等值换算 0.1 m3/h = 100 L/h
                    sheet.Range("D26").Value2 <- box 100.0
                    sheet.Range("E26").Value2 <- box "L/h"
                    sheet.Range("F26").Value2 <- box "容积式往复泵（柱塞/隔膜）；100 L/h = 0.1 m3/h，轴功率公式已同步除 1000"
                    sheet.Range("D30").Formula2 <- box "=9.80665*(D26/3600/1000)*D27*D28/D29"
                    // 口径区同步，避免残留 20%/0.923
                    sheet.Range("B42").Value2 <- box "1. 氨水耗量链与浩锐氨区页一致：需脱除量×NH3/NO2→×氨氮比1.2→÷10%→÷密度0.92。"
                    sheet.Range("B45").Value2 <- box "4. 浩锐氨区 D6 引用 催化剂!C27 但缓存值等于 C30（38.30 kg/h）；本表直接引用 计算书!D17（随计算书联动）。")

                STA.run(fun () -> app.CalculateFullRebuild() |> ignore)
                STA.run(fun () -> book.Save())

                for addr in [ "D12"; "F12"; "D13"; "F13"; "D26"; "E26"; "D28"; "D30" ] do
                    Report.line2 output "读回" addr (txt addr)

                let num addr = val2 addr |> unbox<float>
                Should.equal 0.1 (num "D12")
                Should.equal 0.92 (num "D13")
                Should.equal 0.92 (num "D28")
                Should.equal 100.0 (num "D26")
                Should.equal "L/h" ((txt "E26").Trim())
                let p = num "D30"
                Should.equal true (abs (p - 9.80665 * (100.0 / 3600.0 / 1000.0) * (num "D27") * 0.92 / (num "D29")) < 1e-9)
                // 浓度/密度变更后的全链联动核对（源头随「计算书」动态取）
                let m = num "D6"
                Should.equal true (abs (num "D14" - m * 17.03 / 46.01 * 1.2 / 0.1) < 1e-6)
                Should.equal true (abs (num "D15" - num "D14" / 0.92) < 1e-6)
                Report.conclusion
                    output
                    (sprintf
                        "通过：10%% 氨水体积耗量 %.3f L/h，计量泵 100 L/h，轴功率 %.4f kW；单位与说明已同步"
                        (num "D15") p)
        }
