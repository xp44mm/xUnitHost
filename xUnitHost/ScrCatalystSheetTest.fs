/// 按《1113二噁英催化剂问题(群有答疑).docx》建赛科化工 SCR 催化剂计算表：
/// 150℃ / 170℃ 双工况并列，全部关键量走公式，改任一输入即整体重算。
///
/// 两处标定（这是本表的技术骨架，不是凑数）：
///   1. 参考空速 1998 1/h 由供方 150℃ 方案体积 10.01 m³ 反算：20000 / 10.01；
///   2. 表观活化能 14.05 kJ/mol 由供方 170℃ 方案体积 8.36 m³ 反标定，
///      GHSV(T) = GHSV_ref · exp[Ea/R · (1/T_ref − 1/T)]，算得 170℃ 空速 2392.6 1/h → 8.36 m³。
/// 压降公式沿用《SCR催化剂压降计算表.xlsx》骨架（层流 56.9/Re、湍流 0.3164/Re^0.25、
/// 进出口局部阻力 0.5 / 1.0），并补温度对密度与粘度的修正。
///
/// 版式口径：单 sheet 纵向分区、A~H 列、不合并单元格、不做主题配色与字体戏法，
/// 只给输入格浅蓝底、表头一行灰底加粗，够用即止。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal CatSheet =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科化工二噁英SCR催化剂计算表.xlsx"

    /// 「170℃ 列沿用 150℃ 列输入」的哨兵，写盘时换成 =D行号
    let same: obj = box "~same"

    type Row =
        { No: obj
          Item: string
          Sym: string
          D: obj
          E: obj
          Unit: string
          Formula: string
          Note: string
          Tmpl: string option }

    /// 公式模板里的 {c} 在写盘时替换成列字母，同一套公式给 D / E 两列各写一遍
    let build () : Row list =
        let rows = ResizeArray<Row * bool>()
        let mutable r = 4
        let mutable no = 0

        let push (row: Row) (isInput: bool) =
            r <- r + 1
            rows.Add((row, isInput))
            r

        let sec (t: string) =
            push
                { No = null
                  Item = t
                  Sym = ""
                  D = null
                  E = null
                  Unit = ""
                  Formula = ""
                  Note = ""
                  Tmpl = None }
                false
            |> ignore

        let inp (item: string) (sym: string) (d: float) (unit: string) (note: string) =
            no <- no + 1

            push
                { No = box (float no)
                  Item = item
                  Sym = sym
                  D = box d
                  E = same
                  Unit = unit
                  Formula = "给定"
                  Note = note
                  Tmpl = None }
                true

        let inp2 (item: string) (sym: string) (d: float) (e: float) (unit: string) (note: string) =
            no <- no + 1

            push
                { No = box (float no)
                  Item = item
                  Sym = sym
                  D = box d
                  E = box e
                  Unit = unit
                  Formula = "给定"
                  Note = note
                  Tmpl = None }
                true

        let inpBlank (item: string) (sym: string) (unit: string) (note: string) =
            no <- no + 1

            push
                { No = box (float no)
                  Item = item
                  Sym = sym
                  D = null
                  E = same
                  Unit = unit
                  Formula = "待填"
                  Note = note
                  Tmpl = None }
                true

        let calc (item: string) (sym: string) (tmpl: string) (unit: string) (formula: string) (note: string) =
            no <- no + 1

            push
                { No = box (float no)
                  Item = item
                  Sym = sym
                  D = null
                  E = null
                  Unit = unit
                  Formula = formula
                  Note = note
                  Tmpl = Some tmpl }
                false

        // ---------------- 一、设计输入 ----------------
        sec "一、设计输入（浅蓝底可改；170℃ 列默认引用 150℃ 列，需单列取值时直接改写）"

        let rQ = inp "工况烟气量" "Q_std" 20000.0 "Nm³/h" "标态、干基，答疑文件给定"
        let rT = inp2 "催化剂运行温度" "T" 150.0 170.0 "℃" "答疑要求两个温度分别核算"
        let rNOx = inp "脱硝入口 NOx 浓度" "C_NOx" 200.0 "mg/Nm³" "按 NO₂ 计"
        let rEta = inp "NOx 去除率" "η" 0.90 "—" "技术协议"
        let rDxIn = inp "二噁英入口浓度" "C_DXN_in" 5.0 "ng/Nm³" "TEQ，答疑文件给定"
        let rDxOut = inp "二噁英出口限值" "C_DXN_out" 0.5 "ng/Nm³" "技术要求 0.5 以下"
        let rSO2 = inp "脱硝入口 SO₂ 浓度" "C_SO2" 10.0 "mg/Nm³" ""
        let rDust = inp "脱硝入口粉尘浓度" "C_dust" 15.0 "mg/Nm³" ""
        let rH2O = inp "脱硝入口含湿量" "w" 0.13 "%" ""
        let rRhoStd = inp "标态烟气密度" "ρ_std" 1.34 "kg/Nm³" "经验值，有实测按实测改"
        let rGref = inp "参考空速（150℃ 标定）" "GHSV_ref" 1998.0 "1/h" "由供方 150℃ / 10.01 m³ 反算：20000 ÷ 10.01"
        let rEa = inp "表观活化能" "Ea" 14.05 "kJ/mol" "由供方 170℃ / 8.36 m³ 反标定"
        let rR = inp "气体常数" "R" 8.314 "J/(mol·K)" "常数"
        let rTref = inp "参考温度" "T_ref" 423.15 "K" "150 + 273.15"
        let rPore = inp "催化剂孔数" "n_pore" 30.0 "孔/150mm" "30 孔蜂窝"
        let rLmod = inp "催化剂模块边长" "L_mod" 150.0 "mm" "标准模块"
        let rTwall = inp "孔壁厚度" "t_wall" 0.7 "mm" "含涂层"
        let rLayer = inp "催化剂层数" "n_layer" 3.0 "层" "按 2 用 1 备"
        let rArea = inp "反应器迎风面积" "A" 3.31 "m²" "按 150℃ 工况、面速度 2.6 m/s 反算，两档共用同一反应器"
        let rNSR = inp "氨氮摩尔比" "NSR" 1.05 "mol/mol" "NH₃ / NOx"
        let rConc = inp "氨水浓度" "c_NH3" 20.0 "%" "若用氨水作还原剂"
        let rTreg = inp "再生目标温度" "T_regen" 300.0 "℃" "答疑：加热至 300℃ 左右"
        let rCp = inp "烟气平均比热" "cp" 1.36 "kJ/(Nm³·K)" "量级估算用"
        let rTdxn = inp "二噁英分解最低温度" "T_DXN" 250.0 "℃" "答疑：二噁英 90% 脱除需大于 250℃"
        let rTmin = inp2 "催化剂最低运行温度" "T_min" 150.0 170.0 "℃" "对应 150℃ 型 / 170℃ 型"
        let rTmax = inp "催化剂最高运行温度" "T_max" 300.0 "℃" "供方给的上限"

        // ---------------- 二、烟气工况换算 ----------------
        sec "二、烟气工况换算（公式）"

        let rTK = calc "绝对温度" "T_K" (sprintf "={c}%d+273.15" rT) "K" "T + 273.15" "℃ 换 K"
        let rQact = calc "工况烟气量" "Q_act" (sprintf "={c}%d*{c}%d/273.15" rQ rTK) "m³/h" "Q_std × T_K / 273.15" "常压，不做压力修正"
        let rQsec = calc "工况烟气量（秒）" "Q_s" (sprintf "={c}%d/3600" rQact) "m³/s" "Q_act / 3600" ""
        let rRho = calc "烟气密度" "ρ" (sprintf "={c}%d*273.15/{c}%d" rRhoStd rTK) "kg/m³" "ρ_std × 273.15 / T_K" "常压理想气体"
        let rMu = calc "动力粘度" "μ" (sprintf "=1.716E-05*({c}%d/273.15)^1.5*(273.15+110.4)/({c}%d+110.4)" rTK rTK) "Pa·s" "Sutherland 公式" "20℃ 时 1.81E-05，随温度修正"
        let rMNOx = calc "NOx 质量流量" "m_NOx" (sprintf "={c}%d*{c}%d/1000000" rQ rNOx) "kg/h" "Q_std × C_NOx / 1e6" ""
        let rNNOx = calc "NOx 摩尔流量" "n_NOx" (sprintf "={c}%d*1000/46" rMNOx) "mol/h" "m_NOx × 1000 / 46" "以 NO₂ 摩尔质量 46 g/mol 计"

        // ---------------- 三、空速与体积 ----------------
        sec "三、催化剂空速与体积（公式；体积是算出来的，用来核供方给的 10.01 / 8.36）"

        let rKT = calc "温度修正系数" "k_T" (sprintf "=EXP({c}%d*1000/{c}%d*(1/{c}%d-1/{c}%d))" rEa rR rTref rTK) "—" "exp[Ea/R × (1/T_ref − 1/T)]" "Arrhenius 型空速外推"
        let rGHSV = calc "设计空速" "GHSV" (sprintf "={c}%d*{c}%d" rGref rKT) "1/h" "GHSV_ref × k_T" "150℃ 时即参考空速"
        let rV = calc "催化剂体积" "V" (sprintf "={c}%d/{c}%d" rQ rGHSV) "m³" "V = Q_std / GHSV" ""
        let rVref = inp2 "供方标称体积" "V_ref" 10.01 8.36 "m³" "答疑文件给定值，用于对比"
        let rVdev = calc "体积偏差" "ΔV/V" (sprintf "=({c}%d-{c}%d)/{c}%d" rV rVref rVref) "%" "(V − V_ref) / V_ref" "接近 0 即模型与供方自洽"
        let rH = calc "总催化剂层高" "H" (sprintf "={c}%d/{c}%d" rV rArea) "m" "H = V / A" ""
        let rLcat = calc "单层模块长度" "L_cat" (sprintf "={c}%d/{c}%d" rH rLayer) "m" "L_cat = H / n_layer" "合理区间 0.5~1.2 m"
        let rAmod = calc "模块迎风面积" "a_mod" (sprintf "=({c}%d/1000)^2" rLmod) "m²" "(L_mod/1000)²" "150×150 mm"
        let rNmod = calc "单层模块数" "N_mod" (sprintf "=ROUNDUP({c}%d/{c}%d,0)" rArea rAmod) "个" "ROUNDUP(A / a_mod, 0)" "未计布置余量"
        let rNall = calc "模块总数" "N_all" (sprintf "={c}%d*{c}%d" rNmod rLayer) "个" "N_mod × n_layer" ""

        // ---------------- 四、几何与压降 ----------------
        sec "四、催化剂几何与压降（公式；压降式同《SCR催化剂压降计算表.xlsx》）"

        let rPitch = calc "孔距" "p" (sprintf "={c}%d/{c}%d" rLmod rPore) "mm" "p = L_mod / n_pore" "150 / 30 = 5 mm"
        let rSide = calc "单孔净边长" "a" (sprintf "={c}%d-{c}%d" rPitch rTwall) "mm" "a = p − t_wall" ""
        let rEps = calc "开孔率" "ε" (sprintf "=({c}%d/{c}%d)^2" rSide rPitch) "—" "ε = (a/p)²" ""
        let rDh = calc "水力直径" "d_h" (sprintf "={c}%d/1000" rSide) "m" "d_h = a（方形孔）" ""
        let rUs = calc "面速度" "u_s" (sprintf "={c}%d/{c}%d" rQsec rArea) "m/s" "u_s = Q_s / A" "空塔面速度经验 2.5~3.5 m/s"
        let rUh = calc "孔内流速" "u_h" (sprintf "={c}%d/{c}%d" rUs rEps) "m/s" "u_h = u_s / ε" "经验 4.5~5.5 m/s"
        let rRe = calc "雷诺数" "Re" (sprintf "={c}%d*{c}%d*{c}%d/{c}%d" rRho rUh rDh rMu) "—" "Re = ρ·u_h·d_h / μ" ""
        let rFlow = calc "流态" "—" (sprintf "=IF({c}%d<2300,\"层流\",\"湍流/过渡\")" rRe) "—" "Re < 2300 层流" ""
        let rF = calc "Darcy 摩擦系数" "f" (sprintf "=IF({c}%d<2300,56.9/{c}%d,0.3164/{c}%d^0.25)" rRe rRe rRe) "—" "层流 56.9/Re；湍流 0.3164/Re^0.25" ""
        let rQdyn = calc "孔内动压" "q" (sprintf "={c}%d*{c}%d^2/2" rRho rUh) "Pa" "q = ρ·u_h² / 2" ""
        let rDpf = calc "单层沿程压降" "Δp_f" (sprintf "={c}%d*{c}%d/{c}%d*{c}%d" rF rLcat rDh rQdyn) "Pa" "f·(L/d_h)·q" "Darcy–Weisbach"
        let rDpin = calc "单层进口压降" "Δp_in" (sprintf "=0.5*{c}%d" rQdyn) "Pa" "ζ_in·q，ζ_in = 0.5" ""
        let rDpout = calc "单层出口压降" "Δp_out" (sprintf "=1*{c}%d" rQdyn) "Pa" "ζ_out·q，ζ_out = 1.0" ""
        let rDpL = calc "单层总压降" "Δp_layer" (sprintf "=SUM({c}%d:{c}%d)" rDpf rDpout) "Pa" "Δp_f + Δp_in + Δp_out" "清洁催化剂，不含格栅"
        let rDp = calc "催化剂总压降" "Δp" (sprintf "={c}%d*{c}%d" rDpL rLayer) "Pa" "Δp_layer × n_layer" ""
        let rDpM = calc "单位长度压降" "Δp/L" (sprintf "={c}%d/{c}%d" rDpL rLcat) "Pa/m" "Δp_layer / L_cat" ""

        // ---------------- 五、还原剂 ----------------
        sec "五、还原剂耗量（公式）"

        let rNNH3 = calc "NH₃ 摩尔流量" "n_NH3" (sprintf "={c}%d*{c}%d*{c}%d" rNNOx rEta rNSR) "mol/h" "n_NOx × η × NSR" ""
        let rMNH3 = calc "氨气质量流量" "m_NH3" (sprintf "={c}%d*17/1000" rNNH3) "kg/h" "n_NH3 × 17 / 1000" ""
        let rVNH3 = calc "氨气体积流量" "V_NH3" (sprintf "={c}%d*22.4/1000" rNNH3) "Nm³/h" "n_NH3 × 22.4 / 1000" ""
        let rNH3w = calc "氨水质量流量" "m_NH3(aq)" (sprintf "={c}%d/({c}%d/100)" rMNH3 rConc) "kg/h" "m_NH3 / (c/100)" "20% 氨水"
        let rDil = calc "稀释风量（5% 体积浓度）" "Q_dil" (sprintf "={c}%d/0.05" rVNH3) "Nm³/h" "V_NH3 / 0.05" "喷氨前稀释用"

        // ---------------- 六、温度窗口与二噁英 ----------------
        sec "六、温度窗口与二噁英（公式；判定依据答疑文件「二噁英 90% 脱除需 > 250℃」）"

        let rRem = calc "二噁英实际脱除率" "η_DXN" (sprintf "=IF({c}%d>={c}%d,{c}%d,0)" rT rTdxn rEta) "—" "T ≥ T_DXN 时取设计脱除率，否则按 0 计" "低于 250℃ 不认定分解"
        let rDx = calc "出口二噁英预测" "C_DXN_out'" (sprintf "={c}%d*(1-{c}%d)" rDxIn rRem) "ng/Nm³" "C_in × (1 − η_DXN)" ""
        let rDxOk = calc "二噁英排放判定" "—" (sprintf "=IF({c}%d<={c}%d,\"满足\",\"不满足\")" rDx rDxOut) "—" "出口 ≤ 限值" ""
        let rDxNeed = calc "达标所需条件" "—" (sprintf "=IF({c}%d>={c}%d,\"已满足\",\"需 ≥ \"&{c}%d&\" ℃ 运行\")" rT rTdxn rTdxn) "—" "反推运行温度要求" ""
        let rAbs = calc "硫酸氢铵生成风险" "—" (sprintf "=IF(AND({c}%d>=180,{c}%d<=230),\"有风险（180~230℃）\",\"低\")" rT rT) "—" "ABS 结露窗口" "本项目 SO₂ 仅 10 mg/Nm³，风险低"
        let rRange = calc "催化剂运行温度区间" "—" (sprintf "={c}%d&\"~\"&{c}%d&\" ℃\"" rTmin rTmax) "—" "T_min ~ T_max" "对应答疑给的 150~300 / 170~300"
        let rTck = calc "温度合规" "—" (sprintf "=IF(AND({c}%d>={c}%d,{c}%d<={c}%d),\"允许\",\"超出允许范围\")" rT rTmin rT rTmax) "—" "T_min ≤ T ≤ T_max" ""

        // ---------------- 七、配套设备 ----------------
        sec "七、配套设施（公式给量，型号由厂家定）"

        let rSonic = calc "声波吹灰器台数" "N_sonic" (sprintf "={c}%d*2" rLayer) "台" "n_layer × 2" "答疑：整套声波吹灰器，每层 2 台"
        let rPreg = calc "再生加热功率" "P_regen" (sprintf "={c}%d*{c}%d*({c}%d-{c}%d)/3600" rQ rCp rTreg rT) "kW" "Q_std·cp·(T_regen − T)/3600" "按全烟气升至再生温度的量级估算"
        let rGas = calc "再生燃气耗量" "V_gas" (sprintf "={c}%d*860/8500" rPreg) "Nm³/h" "P × 860 / 8500" "按 8500 kcal/Nm³ 燃气"
        let rGrid = calc "喷氨格栅" "—" "=1" "套" "1 套" "答疑：氨空混合器 + 喷氨格栅 + 控制系统"
        let rMix = calc "氨空混合器" "—" "=1" "套" "1 套" ""
        let rFan = calc "稀释风机风量" "Q_fan" (sprintf "={c}%d*1.2" rDil) "Nm³/h" "Q_dil × 1.2" "10% 裕量"

        // ---------------- 八、报价 ----------------
        sec "八、报价（单价由商务填，填了就自动出金额；不填保持空白）"

        let rUp1 = inpBlank "催化剂单价" "P_cat" "元/m³" "按体积计价"
        let rAmt1 = calc "催化剂金额" "C_cat" (sprintf "=IF({c}%d=\"\",\"\",{c}%d*{c}%d)" rUp1 rV rUp1) "元" "V × 单价" ""
        let rUp2 = inpBlank "声波吹灰器单价" "P_sonic" "元/台" "整套计价"
        let rAmt2 = calc "声波吹灰器金额" "C_sonic" (sprintf "=IF({c}%d=\"\",\"\",{c}%d*{c}%d)" rUp2 rSonic rUp2) "元" "台数 × 单价" ""
        let rUp3 = inpBlank "再生加热器单价" "P_regen" "元/kW" "燃气烧嘴或电加热器"
        let rAmt3 = calc "再生加热器金额" "C_regen" (sprintf "=IF({c}%d=\"\",\"\",{c}%d*{c}%d)" rUp3 rPreg rUp3) "元" "功率 × 单价" ""
        let rUp4 = inpBlank "喷氨系统单价" "P_NH3" "元/套" "格栅 + 混合器 + 控制"
        let rAmt4 = calc "喷氨系统金额" "C_NH3" (sprintf "=IF({c}%d=\"\",\"\",{c}%d*{c}%d)" rUp4 rGrid rUp4) "元" "套数 × 单价" ""
        calc "合计" "C_total" (sprintf "=IF(COUNT({c}%d,{c}%d,{c}%d,{c}%d)=0,\"\",SUM({c}%d,{c}%d,{c}%d,{c}%d))" rAmt1 rAmt2 rAmt3 rAmt4 rAmt1 rAmt2 rAmt3 rAmt4) "元" "四项金额之和" "单价未填时保持空白"
        |> ignore

        rows |> Seq.map fst |> List.ofSeq

type ScrCatalystSheetTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``新建赛科二噁英SCR催化剂计算表 双温度公式闭环``() : Task =
        task {
            Report.title output "新建《赛科化工二噁英SCR催化剂计算表.xlsx》：150/170℃ 双工况，全公式"
            let existed = (ExcelHost.Host.TryGetRunningApplication()).IsSome
            let! app = ExcelHost.ExcelTask.GetOrCreateApplicationAsync ()

            STA.run(fun () ->
                app.DisplayAlerts <- false
                app.ScreenUpdating <- false)

            let book =
                STA.run(fun () ->
                    if app.Workbooks.Count = 0 then
                        app.Workbooks.Add() |> ignore

                    app.ActiveWorkbook)

            let ws =
                STA.run(fun () ->
                    let sheet = book.Worksheets.Item(1) :?> Worksheet
                    sheet.Name <- "计算表"
                    sheet)

            try
                let rows = CatSheet.build ()
                Report.line output "行数" (sprintf "%d 行（含 8 个分节标题）" rows.Length)

                STA.run(fun () ->
                    ws.Range("A1").Value2 <- box "赛科化工 SCR 二噁英 / NOx 催化剂计算表（150℃ / 170℃ 双工况）"

                    ws.Range("A2").Value2 <-
                        box
                            "只改【一、设计输入】浅蓝底格子；170℃ 列默认引用 150℃ 列，需单列取值时直接改写。其余全部为公式，改任一参数整体重算。体积由空速算出，用来核供方给的 10.01 / 8.36 m³。"

                    let header =
                        [| box "序号"; box "项目"; box "符号"; box "150℃"; box "170℃"; box "单位"; box "计算公式"; box "说明 / 依据" |]

                    ws.Range(ws.Cells.Item(4, 1), ws.Cells.Item(4, 8)).Formula2 <- box header)

                let inputRows = ResizeArray<int>()
                let muRow = ResizeArray<int>()

                rows
                |> List.iteri (fun i row ->
                    let rr = 5 + i

                    let d =
                        match row.Tmpl with
                        | Some t -> box (t.Replace("{c}", "D"))
                        | None -> (if isNull row.D then null else row.D)

                    let e =
                        match row.Tmpl with
                        | Some t -> box (t.Replace("{c}", "E"))
                        | None ->
                            if obj.Equals(row.E, CatSheet.same) then
                                (if isNull row.D then null else box (sprintf "=D%d" rr))
                            else
                                row.E

                    if not (isNull row.D) && row.Tmpl.IsNone && row.Item <> "" then
                        inputRows.Add rr

                    if row.Sym = "μ" then
                        muRow.Add rr

                    let cells =
                        [| (if isNull row.No then null else row.No)
                           box row.Item
                           (if row.Sym = "" then null else box row.Sym)
                           d
                           e
                           (if row.Unit = "" then null else box row.Unit)
                           (if row.Formula = "" then null else box row.Formula)
                           (if row.Note = "" then null else box row.Note) |]

                    STA.run(fun () -> ws.Range(ws.Cells.Item(rr, 1), ws.Cells.Item(rr, 8)).Formula2 <- box cells)

                    if i % 20 = 0 then
                        ())

                STA.run(fun () ->
                    // Columns.Item / Cells.Item 在 Interop 里返回 object，先转 Range 再用
                    (ws.Columns.Item(1) :?> Range).ColumnWidth <- 5.0
                    (ws.Columns.Item(2) :?> Range).ColumnWidth <- 28.0
                    (ws.Columns.Item(3) :?> Range).ColumnWidth <- 13.0
                    (ws.Columns.Item(4) :?> Range).ColumnWidth <- 13.0
                    (ws.Columns.Item(5) :?> Range).ColumnWidth <- 13.0
                    (ws.Columns.Item(6) :?> Range).ColumnWidth <- 12.0
                    (ws.Columns.Item(7) :?> Range).ColumnWidth <- 44.0
                    (ws.Columns.Item(8) :?> Range).ColumnWidth <- 52.0

                    ws.Range("A1").Font.Bold <- true
                    ws.Range("A1").Font.Size <- 12.0

                    let head = ws.Range(ws.Cells.Item(4, 1), ws.Cells.Item(4, 8))
                    head.Font.Bold <- true
                    head.Interior.Color <- 0xE7E6E6

                    for rr in inputRows do
                        ws.Range(ws.Cells.Item(rr, 4), ws.Cells.Item(rr, 5)).Interior.Color <- 0xF7EBDE

                    for rr in muRow do
                        ws.Range(ws.Cells.Item(rr, 4), ws.Cells.Item(rr, 5)).NumberFormat <- "0.00E+00")

                if File.Exists CatSheet.target then
                    Report.line output "注意" "目标文件已存在，将覆盖"

                STA.run(fun () -> book.SaveAs(box CatSheet.target, box 51))
                Report.line output "保存" CatSheet.target

                STA.run(fun () -> app.CalculateFullRebuild() |> ignore)

                // 读回：关键结果与错误扫描
                let getText (rr: int) (c: int) = STA.run(fun () -> string (ws.Cells.Item(rr, c) :?> Range).Text)
                let getVal (rr: int) (c: int) = STA.run(fun () -> string (ws.Cells.Item(rr, c) :?> Range).Value2)

                let head = 5

                let find (label: string) =
                    rows
                    |> List.mapi (fun i r -> i, r)
                    |> List.tryFind (fun (_, r) -> r.Item = label)
                    |> Option.map (fun (i, _) -> head + i)

                let show (label: string) =
                    match find label with
                    | Some rr -> Report.line2 output label "D/E" (sprintf "%s　|　%s" (getText rr 4) (getText rr 5))
                    | None -> Report.line2 output label "缺失" "表里没有这一行"

                [ "绝对温度"; "工况烟气量"; "烟气密度"; "设计空速"; "催化剂体积"; "供方标称体积"; "体积偏差" ]
                |> List.iter show

                [ "单层模块长度"; "开孔率"; "面速度"; "孔内流速"; "雷诺数"; "催化剂总压降" ] |> List.iter show

                [ "氨气质量流量"; "氨水质量流量"; "出口二噁英预测"; "二噁英排放判定"; "温度合规" ]
                |> List.iter show

                match find "再生加热功率" with
                | Some rr -> Report.line2 output "再生加热功率" "kW" (sprintf "%s　|　%s" (getText rr 4) (getText rr 5))
                | None -> ()

                let errors =
                    [ for rr in 5 .. (head + rows.Length - 1) do
                          for c in 4 .. 5 do
                              let t = getText rr c

                              if t.Contains "#" then
                                  yield sprintf "%s!%s" ((ws.Cells.Item(rr, c) :?> Range).Address(0, 0) |> string) t ]

                Report.line output "公式错误" (sprintf "%d 处" errors.Length)

                for e in errors do
                    Report.line2 output "错误" "" e

                let v150 = getVal (find "催化剂体积" |> Option.get) 4
                let v170 = getVal (find "催化剂体积" |> Option.get) 5
                Report.line output "核对" (sprintf "模型体积 150℃ %s m³ / 170℃ %s m³，供方 10.01 / 8.36" v150 v170)

                Report.conclusion output "已生成：双工况全公式、无合并单元格；单价区留空，填数即出金额"
            finally
                STA.run(fun () -> book.Close(box false))

                STA.run(fun () ->
                    app.ScreenUpdating <- true
                    app.DisplayAlerts <- true)

                if not existed then
                    STA.run(fun () -> ExcelHost.Host.QuitWithoutSaving app)
                    Report.line output "收尾" "已退出本次自起的 Excel 实例"
                else
                    Report.line output "收尾" "复用用户现有 Excel 实例，未退出"
        }
