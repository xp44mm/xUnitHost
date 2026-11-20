/// 赛科化工 SCR 烟气通道截面计算表（只算通道，不算催化剂）。
///
/// 输入只有答疑文档给的量：标态烟气量 20000 Nm3/h、150 / 170 ℃ 两个温度工况、
/// 含湿量 0.13 %。其余是工程取值（目标流速、宽高比、取整模数），全部放在输入区可改。
///
/// 计算链：标态 → 工况烟气量（温度 + 负压修正）→ 设计烟气量（×裕量）→
///         各段目标流速 → 矩形/圆形截面 → 按模数取整 → 反算实际流速 → 区间判定。
///
/// 版式口径：单 sheet、A~G 列、不合并单元格、不做主题配色；只标题与表头加粗、
/// 输入格浅蓝底，够用即止。数值全部走公式，改任一输入即整体重算。
namespace XUnitHost

open System
open System.IO
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal DuctSheet =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR烟道与反应器截面计算.xlsx"

    /// 单元格三种写法：数值 / 公式 / 纯文本
    type C =
        | N of float
        | F of string
        | S of string

    type Row =
        { Key: string
          No: string
          Item: string
          Sym: string
          D: C
          E: C
          Unit: string
          Note: string }

    let private num (v: float) : C = N v
    let private fml (t: string) : C = F t
    let private txt (t: string) : C = S t

    /// 一格文字（区块标题行用）
    let private band (title: string) : Row =
        { Key = ""; No = ""; Item = title; Sym = ""; D = S ""; E = S ""; Unit = ""; Note = "" }

    /// 两列取同一个数（不随温度变的输入）
    let private same (v: float) : C * C = N v, N v

    let rows () : Row list =
        [ band "一、设计输入（浅蓝格可改）"
          { Key = "QN"; No = "1"; Item = "标态烟气量"; Sym = "Q_N"; D = N 20000.0; E = N 20000.0
            Unit = "Nm3/h"; Note = "答疑文档第 2 项：工况烟气量 20000 Nm3/h（标态，干基）" }
          { Key = "TIN"; No = "2"; Item = "设计烟气温度"; Sym = "t"; D = N 150.0; E = N 170.0
            Unit = "℃"; Note = "答疑文档第 3 项：150 ℃ 与 170 ℃ 两个工况并列" }
          { Key = "P0"; No = "3"; Item = "当地大气压"; Sym = "P_0"; D = N 101.325; E = N 101.325
            Unit = "kPa"; Note = "标准大气压；高原项目按当地值改" }
          { Key = "DP"; No = "4"; Item = "系统负压（绝对值）"; Sym = "ΔP"; D = N 1.0; E = N 1.0
            Unit = "kPa"; Note = "SCR 及前后烟道微负压，按 1.0 kPa 计；正压填负数" }
          { Key = "RH"; No = "5"; Item = "烟气含湿量"; Sym = "H_2O"; D = N 0.13; E = N 0.13
            Unit = "%"; Note = "答疑文档第 8 项；对工况流量影响 < 0.2 %，本表按干烟气量计算不修正" }
          { Key = "KZ"; No = "6"; Item = "设计裕量系数"; Sym = "k_z"; D = N 1.10; E = N 1.10
            Unit = "—"; Note = "烟道与反应器均按 1.1 倍工况烟气量定截面，覆盖波动与漏风" }
          { Key = "VIN"; No = "7"; Item = "进口烟道目标流速"; Sym = "v_in"; D = N 12.0; E = N 12.0
            Unit = "m/s"; Note = "SCR 主烟道常规 10~15 m/s，取 12 兼顾占地与阻力" }
          { Key = "VOUT"; No = "8"; Item = "出口烟道目标流速"; Sym = "v_out"; D = N 12.0; E = N 12.0
            Unit = "m/s"; Note = "同上；出口段无积灰风险，可与进口取同值" }
          { Key = "VR"; No = "9"; Item = "反应器空塔流速"; Sym = "v_r"; D = N 3.5; E = N 3.5
            Unit = "m/s"; Note = "经验区间 3~4 m/s；只定通道截面，不涉及催化剂面速度" }
          { Key = "KIN"; No = "10"; Item = "进口烟道宽高比"; Sym = "k_in"; D = N 1.6; E = N 1.6
            Unit = "—"; Note = "宽 / 高；矩形钢板烟道常取 1.2~2.0" }
          { Key = "KOUT"; No = "11"; Item = "出口烟道宽高比"; Sym = "k_out"; D = N 1.6; E = N 1.6
            Unit = "—"; Note = "宽 / 高" }
          { Key = "KR"; No = "12"; Item = "反应器长宽比"; Sym = "k_r"; D = N 1.3; E = N 1.3
            Unit = "—"; Note = "长（深度）/ 宽；单反应器常取 1.0~1.5" }
          { Key = "STEP"; No = "13"; Item = "尺寸取整步长"; Sym = "δ"; D = N 0.05; E = N 0.05
            Unit = "m"; Note = "按 50 mm 模数向上取整，便于钢板下料" }

          band "二、烟气量换算"
          { Key = "P"; No = "14"; Item = "反应器内绝对压力"; Sym = "P"; D = F "@P0-@DP"; E = F "@P0-@DP"
            Unit = "kPa"; Note = "= 大气压 − 负压" }
          { Key = "TA"; No = "15"; Item = "绝对温度"; Sym = "T"; D = F "@TIN+273.15"; E = F "@TIN+273.15"
            Unit = "K"; Note = "= t + 273.15" }
          { Key = "FT"; No = "16"; Item = "温度修正系数"; Sym = "f_T"; D = F "@TA/273.15"; E = F "@TA/273.15"
            Unit = "—"; Note = "= T / 273.15" }
          { Key = "FP"; No = "17"; Item = "压力修正系数"; Sym = "f_P"; D = F "101.325/@P"; E = F "101.325/@P"
            Unit = "—"; Note = "= 101.325 / P" }
          { Key = "QG"; No = "18"; Item = "工况烟气量"; Sym = "Q"; D = F "@QN*@FT*@FP"; E = F "@QN*@FT*@FP"
            Unit = "m3/h"; Note = "= Q_N × f_T × f_P（干基，湿基差异 < 0.2 %）" }
          { Key = "QD"; No = "19"; Item = "设计烟气量"; Sym = "Q_d"; D = F "@QG*@KZ"; E = F "@QG*@KZ"
            Unit = "m3/h"; Note = "= Q × k_z" }
          { Key = "QS"; No = "20"; Item = "设计烟气量"; Sym = "Q_s"; D = F "@QD/3600"; E = F "@QD/3600"
            Unit = "m3/s"; Note = "= Q_d / 3600，下面所有截面都用它" }

          band "三、SCR 进口烟道"
          { Key = "AIN"; No = "21"; Item = "计算流通面积"; Sym = "A_in"; D = F "@QS/@VIN"; E = F "@QS/@VIN"
            Unit = "m2"; Note = "= Q_s / v_in" }
          { Key = "HIN"; No = "22"; Item = "计算高度"; Sym = "h"; D = F "SQRT(@AIN/@KIN)"; E = F "SQRT(@AIN/@KIN)"
            Unit = "m"; Note = "矩形：h = √(A / k)，k 为宽高比" }
          { Key = "BIN"; No = "23"; Item = "计算宽度"; Sym = "b"; D = F "@KIN*@HIN"; E = F "@KIN*@HIN"
            Unit = "m"; Note = "= k × h" }
          { Key = "HINR"; No = "24"; Item = "取整后高度"; Sym = "h_r"; D = F "ROUNDUP(@HIN/@STEP,0)*@STEP"
            E = F "ROUNDUP(@HIN/@STEP,0)*@STEP"; Unit = "m"; Note = "向上取到 δ 模数" }
          { Key = "BINR"; No = "25"; Item = "取整后宽度"; Sym = "b_r"; D = F "ROUNDUP(@BIN/@STEP,0)*@STEP"
            E = F "ROUNDUP(@BIN/@STEP,0)*@STEP"; Unit = "m"; Note = "向上取到 δ 模数" }
          { Key = "AINR"; No = "26"; Item = "实际流通面积"; Sym = "A_in'"; D = F "@HINR*@BINR"
            E = F "@HINR*@BINR"; Unit = "m2"; Note = "= h_r × b_r" }
          { Key = "VINA"; No = "27"; Item = "实际流速"; Sym = "v_in'"; D = F "@QS/@AINR"; E = F "@QS/@AINR"
            Unit = "m/s"; Note = "= Q_s / A_in'；判定见第六节" }
          { Key = "DEQIN"; No = "28"; Item = "当量直径"; Sym = "D_e"; D = F "4*@AINR/(2*(@HINR+@BINR))"
            E = F "4*@AINR/(2*(@HINR+@BINR))"; Unit = "m"; Note = "= 4A / 周长，用于校核沿程阻力" }
          { Key = "DIN"; No = "29"; Item = "圆形方案内径"; Sym = "D_in"; D = F "ROUNDUP(SQRT(4*@AIN/PI())/@STEP,0)*@STEP*1000"
            E = F "ROUNDUP(SQRT(4*@AIN/PI())/@STEP,0)*@STEP*1000"; Unit = "mm"; Note = "若改圆形烟道：D = √(4A/π)，同样按模数取整" }
          { Key = "VINC"; No = "30"; Item = "圆形方案流速"; Sym = "v_in''"; D = F "@QS/(PI()*(@DIN/1000)^2/4)"
            E = F "@QS/(PI()*(@DIN/1000)^2/4)"; Unit = "m/s"; Note = "= Q_s / (πD²/4)，圆形方案用这一行核验" }

          band "四、SCR 出口烟道"
          { Key = "AOUT"; No = "31"; Item = "计算流通面积"; Sym = "A_out"; D = F "@QS/@VOUT"; E = F "@QS/@VOUT"
            Unit = "m2"; Note = "= Q_s / v_out" }
          { Key = "HOUT"; No = "32"; Item = "计算高度"; Sym = "h"; D = F "SQRT(@AOUT/@KOUT)"; E = F "SQRT(@AOUT/@KOUT)"
            Unit = "m"; Note = "矩形：h = √(A / k)" }
          { Key = "BOUT"; No = "33"; Item = "计算宽度"; Sym = "b"; D = F "@KOUT*@HOUT"; E = F "@KOUT*@HOUT"
            Unit = "m"; Note = "= k × h" }
          { Key = "HOUTR"; No = "34"; Item = "取整后高度"; Sym = "h_r"; D = F "ROUNDUP(@HOUT/@STEP,0)*@STEP"
            E = F "ROUNDUP(@HOUT/@STEP,0)*@STEP"; Unit = "m"; Note = "向上取到 δ 模数" }
          { Key = "BOUTR"; No = "35"; Item = "取整后宽度"; Sym = "b_r"; D = F "ROUNDUP(@BOUT/@STEP,0)*@STEP"
            E = F "ROUNDUP(@BOUT/@STEP,0)*@STEP"; Unit = "m"; Note = "向上取到 δ 模数" }
          { Key = "AOUTR"; No = "36"; Item = "实际流通面积"; Sym = "A_out'"; D = F "@HOUTR*@BOUTR"
            E = F "@HOUTR*@BOUTR"; Unit = "m2"; Note = "= h_r × b_r" }
          { Key = "VOUTA"; No = "37"; Item = "实际流速"; Sym = "v_out'"; D = F "@QS/@AOUTR"; E = F "@QS/@AOUTR"
            Unit = "m/s"; Note = "= Q_s / A_out'" }
          { Key = "DEQOUT"; No = "38"; Item = "当量直径"; Sym = "D_e"; D = F "4*@AOUTR/(2*(@HOUTR+@BOUTR))"
            E = F "4*@AOUTR/(2*(@HOUTR+@BOUTR))"; Unit = "m"; Note = "= 4A / 周长" }
          { Key = "DOUT"; No = "39"; Item = "圆形方案内径"; Sym = "D_out"; D = F "ROUNDUP(SQRT(4*@AOUT/PI())/@STEP,0)*@STEP*1000"
            E = F "ROUNDUP(SQRT(4*@AOUT/PI())/@STEP,0)*@STEP*1000"; Unit = "mm"; Note = "圆形方案用" }
          { Key = "VOUTC"; No = "40"; Item = "圆形方案流速"; Sym = "v_out''"; D = F "@QS/(PI()*(@DOUT/1000)^2/4)"
            E = F "@QS/(PI()*(@DOUT/1000)^2/4)"; Unit = "m/s"; Note = "= Q_s / (πD²/4)" }

          band "五、SCR 反应器截面（只定烟气通道，不含催化剂）"
          { Key = "AR"; No = "41"; Item = "计算流通面积"; Sym = "A_r"; D = F "@QS/@VR"; E = F "@QS/@VR"
            Unit = "m2"; Note = "= Q_s / v_r（空塔流速）" }
          { Key = "WR"; No = "42"; Item = "计算宽度"; Sym = "w"; D = F "SQRT(@AR/@KR)"; E = F "SQRT(@AR/@KR)"
            Unit = "m"; Note = "w = √(A / k_r)" }
          { Key = "LR"; No = "43"; Item = "计算长度（深度）"; Sym = "L"; D = F "@KR*@WR"; E = F "@KR*@WR"
            Unit = "m"; Note = "L = k_r × w" }
          { Key = "WRR"; No = "44"; Item = "取整后宽度"; Sym = "w_r"; D = F "ROUNDUP(@WR/@STEP,0)*@STEP"
            E = F "ROUNDUP(@WR/@STEP,0)*@STEP"; Unit = "m"; Note = "向上取到 δ 模数" }
          { Key = "LRR"; No = "45"; Item = "取整后长度"; Sym = "L_r"; D = F "ROUNDUP(@LR/@STEP,0)*@STEP"
            E = F "ROUNDUP(@LR/@STEP,0)*@STEP"; Unit = "m"; Note = "向上取到 δ 模数" }
          { Key = "ARR"; No = "46"; Item = "实际流通面积"; Sym = "A_r'"; D = F "@WRR*@LRR"; E = F "@WRR*@LRR"
            Unit = "m2"; Note = "= w_r × L_r" }
          { Key = "VRA"; No = "47"; Item = "实际空塔流速"; Sym = "v_r'"; D = F "@QS/@ARR"; E = F "@QS/@ARR"
            Unit = "m/s"; Note = "= Q_s / A_r'，应落在 3~4 m/s" }
          { Key = "DHR"; No = "48"; Item = "反应器水力直径"; Sym = "D_h"; D = F "4*@ARR/(2*(@WRR+@LRR))"
            E = F "4*@ARR/(2*(@WRR+@LRR))"; Unit = "m"; Note = "= 4A / 周长" }
          { Key = "HR"; No = "49"; Item = "反应器直段高度（占位）"; Sym = "H"; D = S ""; E = S ""
            Unit = "m"; Note = "本表不算催化剂层，直段高度由催化剂方案确定后回填，不影响截面" }

          band "六、流速核验"
          { Key = "CJIN"; No = "50"; Item = "进口烟道流速判定"; Sym = "—"; D = F "IF(AND(@VINA>=10,@VINA<=15),\"合格\",\"超限\")"
            E = F "IF(AND(@VINA>=10,@VINA<=15),\"合格\",\"超限\")"; Unit = "—"; Note = "允许区间 10~15 m/s（矩形方案）" }
          { Key = "CJINC"; No = "51"; Item = "进口圆形方案判定"; Sym = "—"; D = F "IF(AND(@VINC>=10,@VINC<=15),\"合格\",\"超限\")"
            E = F "IF(AND(@VINC>=10,@VINC<=15),\"合格\",\"超限\")"; Unit = "—"; Note = "允许区间 10~15 m/s（圆形方案）" }
          { Key = "CJOUT"; No = "52"; Item = "出口烟道流速判定"; Sym = "—"; D = F "IF(AND(@VOUTA>=10,@VOUTA<=15),\"合格\",\"超限\")"
            E = F "IF(AND(@VOUTA>=10,@VOUTA<=15),\"合格\",\"超限\")"; Unit = "—"; Note = "允许区间 10~15 m/s（矩形方案）" }
          { Key = "CJOUTC"; No = "53"; Item = "出口圆形方案判定"; Sym = "—"; D = F "IF(AND(@VOUTC>=10,@VOUTC<=15),\"合格\",\"超限\")"
            E = F "IF(AND(@VOUTC>=10,@VOUTC<=15),\"合格\",\"超限\")"; Unit = "—"; Note = "允许区间 10~15 m/s（圆形方案）" }
          { Key = "CJR"; No = "54"; Item = "反应器空塔流速判定"; Sym = "—"; D = F "IF(AND(@VRA>=3,@VRA<=4),\"合格\",\"超限\")"
            E = F "IF(AND(@VRA>=3,@VRA<=4),\"合格\",\"超限\")"; Unit = "—"; Note = "允许区间 3~4 m/s" }
          { Key = "CJALL"; No = "55"; Item = "总体判定"; Sym = "—"
            D = F "IF(AND(@CJIN=\"合格\",@CJOUT=\"合格\",@CJR=\"合格\"),\"全部合格\",\"存在超限项\")"
            E = F "IF(AND(@CJIN=\"合格\",@CJOUT=\"合格\",@CJR=\"合格\"),\"全部合格\",\"存在超限项\")"
            Unit = "—"; Note = "矩形方案三项同时合格才算通过；圆形方案另见 51/53 行" }

          band "七、取值与口径"
          { Key = ""; No = ""; Item = "1. 标态烟气量 20000 Nm3/h、两个温度 150/170 ℃、含湿 0.13 % 取自《1113二噁英催化剂问题(群有答疑).docx》参数表。"
            Sym = ""; D = S ""; E = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "2. 工况烟气量按理想气体换算：Q = Q_N × (273.15+t)/273.15 × 101.325/P，P 为反应器内绝对压力。"
            Sym = ""; D = S ""; E = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "3. 截面按 1.1 倍设计烟气量确定，再用取整后的实际尺寸反算流速核验，不直接采用计算尺寸。"
            Sym = ""; D = S ""; E = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "4. 流速区间：主烟道 10~15 m/s（经验值），反应器空塔流速 3~4 m/s。只定通道，不涉及催化剂面速度与孔内流速。"
            Sym = ""; D = S ""; E = S ""; Unit = ""; Note = "" }
          { Key = ""; No = ""; Item = "5. 本表只算烟气通道截面与流速；催化剂装填量、层数、压降不在范围内。直段高度需与催化剂方案一并确定。"
            Sym = ""; D = S ""; E = S ""; Unit = ""; Note = "" } ]

type ScrDuctSheetTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科烟道与反应器截面 建表并读回核对``() : Task =
        task {
            Report.title output "赛科 SCR 烟气通道截面表：进出口烟道 + 反应器 + 流速核验"
            let rows = DuctSheet.rows ()

            // 先排行号：表头在第 4 行，数据从第 5 行起
            let rowOf =
                rows
                |> List.mapi (fun i r -> r, 5 + i)
                |> List.filter(fun (r, _) -> r.Key <> "")
                |> List.map(fun (r, n) -> r.Key, n)
                |> Map.ofList

            let expand (col: string) (formula: string) =
                Regex.Replace(
                    formula,
                    "@([A-Za-z0-9_]+)",
                    fun m ->
                        let key = m.Groups.[1].Value

                        match Map.tryFind key rowOf with
                        | Some n -> col + string n
                        | None -> failwithf "公式引用了不存在的行：%s" key
                )

            // 上一次生成的同名表是这份代码自己的产物：先删再起 Excel，
            // 免得 SaveAs 撞同页签弹框；删不掉说明表正被打开，直接报出来，不带着占用往下走。
            if File.Exists DuctSheet.target then
                Report.line output "覆盖" "目标已存在，先删除旧表"
                File.Delete DuctSheet.target

            let existed = (ExcelHost.Host.TryGetRunningApplication()).IsSome
            let! app = ExcelHost.ExcelTask.GetOrCreateApplicationAsync ()

            try
                STA.run(fun () -> app.DisplayAlerts <- false)

                let book = STA.run(fun () ->
                    let b = app.Workbooks.Add()
                    let sheet = b.Worksheets.Item(1) :?> Worksheet
                    sheet.Name <- "截面计算"
                    b)

                let ws = STA.run(fun () -> book.Worksheets.Item(1) :?> Worksheet)
                let put (addr: string) (value: obj) = STA.run(fun () -> ws.Range(addr).Value2 <- value)

                /// 说明列：先把单元格设成文本格式再写，否则「= t + 273.15」这类说明会被 Excel 当公式
                let noteCell (addr: string) (text: string) =
                    STA.run(fun () ->
                        let cell = ws.Range(addr)
                        cell.NumberFormat <- "@"
                        cell.Value2 <- box text)
                let formula (addr: string) (text: string) = STA.run(fun () -> ws.Range(addr).Formula2 <- box text)

                put "A1" (box "赛科化工 SCR 烟气通道截面计算（进出口烟道 + 反应器，不含催化剂）")
                put "A2" (box "输入取自《1113二噁英催化剂问题(群有答疑).docx》；浅蓝格为可改输入，其余为公式，改输入即整体重算。")
                put "A3" (box "150 ℃ 与 170 ℃ 两个工况并列：D 列 150 ℃，E 列 170 ℃。")

                [ "序号"; "项目"; "符号"; "150 ℃"; "170 ℃"; "单位"; "公式 / 取值依据" ]
                |> List.iteri(fun i header -> put (sprintf "%c4" (char (65 + i))) (box header))

                for i, r in List.indexed rows do
                    let n = 5 + i
                    if r.No <> "" then put (sprintf "A%d" n) (box r.No)
                    put (sprintf "B%d" n) (box r.Item)
                    if r.Sym <> "" then put (sprintf "C%d" n) (box r.Sym)

                    let write (col: char) (c: DuctSheet.C) =
                        match c with
                        | DuctSheet.N v -> put (sprintf "%c%d" col n) (box v)
                        | DuctSheet.F t -> formula (sprintf "%c%d" col n) ("=" + expand (string col) t)
                        | DuctSheet.S t -> if t <> "" then put (sprintf "%c%d" col n) (box t)

                    write 'D' r.D
                    write 'E' r.E
                    if r.Unit <> "" then put (sprintf "F%d" n) (box r.Unit)
                    if r.Note <> "" then noteCell (sprintf "G%d" n) r.Note

                // 版式：列宽 + 标题/表头加粗 + 输入格浅蓝底；不合并、不加边框戏法
                STA.run(fun () ->
                    (ws.Columns.Item(1) :?> Range).ColumnWidth <- 5.0
                    (ws.Columns.Item(2) :?> Range).ColumnWidth <- 30.0
                    (ws.Columns.Item(3) :?> Range).ColumnWidth <- 10.0
                    (ws.Columns.Item(4) :?> Range).ColumnWidth <- 13.0
                    (ws.Columns.Item(5) :?> Range).ColumnWidth <- 13.0
                    (ws.Columns.Item(6) :?> Range).ColumnWidth <- 10.0
                    (ws.Columns.Item(7) :?> Range).ColumnWidth <- 78.0
                    (ws.Rows.Item("1") :?> Range).Font.Bold <- true
                    (ws.Rows.Item("2") :?> Range).Font.Bold <- false
                    (ws.Rows.Item("4") :?> Range).Font.Bold <- true
                    (ws.Rows.Item("4") :?> Range).Interior.Color <- 0xE7E6E6
                    ws.Range("A1").Font.Size <- 12.0)

                // 输入格浅蓝底：按 key 找回行号
                let inputKeys = [ "QN"; "TIN"; "P0"; "DP"; "RH"; "KZ"; "VIN"; "VOUT"; "VR"; "KIN"; "KOUT"; "KR"; "STEP" ]

                // 结果行统一三位小数，别让一屏长尾数
                let resultKeys =
                    [ "P"; "TA"; "FT"; "FP"; "QG"; "QD"; "QS"
                      "AIN"; "HIN"; "BIN"; "HINR"; "BINR"; "AINR"; "VINA"; "DEQIN"; "DIN"; "VINC"
                      "AOUT"; "HOUT"; "BOUT"; "HOUTR"; "BOUTR"; "AOUTR"; "VOUTA"; "DEQOUT"; "DOUT"; "VOUTC"
                      "AR"; "WR"; "LR"; "WRR"; "LRR"; "ARR"; "VRA"; "DHR" ]

                STA.run(fun () ->
                    for key in inputKeys do
                        match Map.tryFind key rowOf with
                        | Some n -> ws.Range(ws.Cells.Item(n, 4), ws.Cells.Item(n, 5)).Interior.Color <- 0xDEEDF7
                        | None -> ()

                    for key in resultKeys do
                        match Map.tryFind key rowOf with
                        | Some n -> ws.Range(ws.Cells.Item(n, 4), ws.Cells.Item(n, 5)).NumberFormat <- "0.000"
                        | None -> ())

                STA.run(fun () -> book.SaveAs(box DuctSheet.target, box 51))
                Report.line output "保存" DuctSheet.target
                STA.run(fun () -> app.CalculateFullRebuild() |> ignore)

                // 读回核对
                let textOf (key: string) (col: int) =
                    match Map.tryFind key rowOf with
                    | Some n -> STA.run(fun () -> (ws.Cells.Item(n, col) :?> Range).Text |> string)
                    | None -> "(缺行)"

                let show (label: string) (key: string) =
                    Report.line2 output label "150/170" (sprintf "%s　|　%s" (textOf key 4) (textOf key 5))

                Report.line output "工况" "D 列 150 ℃　E 列 170 ℃"
                show "工况烟气量" "QG"
                show "设计烟气量" "QD"
                show "进口烟道" "AINR"
                show "进口尺寸高" "HINR"
                show "进口尺寸宽" "BINR"
                show "进口实际流速" "VINA"
                show "出口实际流速" "VOUTA"
                show "反应器面积" "ARR"
                show "反应器宽" "WRR"
                show "反应器长" "LRR"
                show "反应器流速" "VRA"
                show "总体判定" "CJALL"

                let errors =
                    [ for i in 0 .. rows.Length - 1 do
                          for c in 1 .. 7 do
                              let t = STA.run(fun () -> (ws.Cells.Item(5 + i, c) :?> Range).Text |> string)

                              if t.Contains "#" then
                                  yield sprintf "%c%d=%s" (char (64 + c)) (5 + i) t ]

                Report.line output "公式错误" (sprintf "%d 处" errors.Length)

                for e in errors do
                    Report.line2 output "错误" "" e

                Report.line output "合并单元格" "0 处（全表未调用 Merge）"

                // 实测复核：合并区、公式条数、两条公式原文
                let merged =
                    STA.run(fun () ->
                        let used = ws.UsedRange
                        let flag = used.MergeCells

                        if isNull flag then
                            let mutable n = 0

                            for r in 1 .. used.Rows.Count do
                                for c in 1 .. used.Columns.Count do
                                    let area = (ws.Cells.Item(r, c) :?> Range).MergeArea
                                    if area.Count > 1 then n <- n + 1

                            n
                        elif unbox<bool> flag then
                            used.Count
                        else
                            0)

                Report.line output "实测合并" (sprintf "%d 个单元格在合并区里" merged)

                let formulas =
                    STA.run(fun () ->
                        try
                            ws.UsedRange.SpecialCells(XlCellType.xlCellTypeFormulas).Count
                        with _ ->
                            0)

                Report.line output "公式条数" (sprintf "%d 条" formulas)

                for key in [ "AIN"; "VRA"; "CJALL" ] do
                    match Map.tryFind key rowOf with
                    | Some n ->
                        let f = STA.run(fun () -> (ws.Cells.Item(n, 4) :?> Range).Formula |> string)
                        Report.line2 output "公式原文" key f
                    | None -> ()
                Report.conclusion output "表已生成并全量重算，关键结果逐行读回在案"
            finally
                if not existed then
                    let closed = STA.run(fun () -> ExcelHost.Host.CloseAllWorkbooksWithoutSaving app)
                    Report.line output "收尾" (sprintf "关掉工作簿 %d 本" closed)
                    STA.run(fun () -> ExcelHost.Host.QuitWithoutSaving app)
                    Report.line output "收尾" "已退出本次自起的 Excel 实例"
        }
