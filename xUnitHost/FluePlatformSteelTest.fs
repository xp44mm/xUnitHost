namespace XUnitHost

open System
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

/// 河北浩锐陶瓷「烟道材料量计算-和单沟通后.xlsx」→ 材料量计算!A34 起。
/// 原段只有平台 / 柱 / 扶梯，梁被塞在平台系数括号里没独立算。
/// 本 Fact：挂回用户开着的 Excel，重排成 梁 → 柱 → 平台 → 扶梯，梁按 HW250×250×9×14
/// （同柱，走 XLL 取单重），每圈沿平台中线周长，圈数 = 平台层数 = 催化剂层数 = 3。
/// 用户授权扩大区域：主表 A34:C57；原 A55:C59「供报价引用」区整体下移到 A61:C65，
/// E58/F58 移到 E64/F64；价格计算表 7 处跨表引用同步改到新行号，引用链保持不断。
module internal FlueSteel =

    type Cell =
        | Blank
        | F of string   // 公式，不带前导 =
        | S of string   // 文本
        | V of float    // 数值

    let target = @"C:\崔胜利\群有\河北浩锐陶瓷\烟道材料量计算-和单沟通后.xlsx"

    /// 主表 A34:C57
    let mainRows: (string * string * Cell) list =
        [ "平台钢支架估算", "", Blank
          "反应器截面·宽", "m", F "I3"
          "反应器截面·高", "m", F "I4"
          "平台宽度", "m", V 1.8
          "平台中线周长", "m", F "2*(C35+C36+2*C37)"
          "平台层数(催化剂层数)", "层", V 3.0

          // 梁：型钢与柱相同，单重另起一格走同一 XLL；每圈沿平台中线，圈数 = 层数
          "梁柱型钢(估算)", "", S "HW250×250×9×14"
          // COM Formula 里函数名不带 _xll. 前缀（磁盘 XML 才带）
          "梁柱单重", "kg/m", F "ShapeSteelWeight(C40)"
          "梁每圈长度(中线周长)", "m", F "C38"
          "梁圈数(=平台层数)", "圈", F "C39"
          "梁总长", "m", F "C42*C43"
          "梁用钢量", "t", F "C44*C41/1000"

          // 柱：单重复用 C41（梁柱同型钢）
          "柱子数量", "根", V 4.0
          "柱高(到反应器顶)", "m", V 13.0
          "柱用钢量", "t", F "C46*C47*C41/1000"

          // 平台：系数去掉「梁」，避免与单列的梁重复
          "单层平台面积", "m²", F "C38*C37"
          "平台总面积", "m²", F "C49*C39"
          "平台钢用量系数(花纹板+栏杆)", "kg/m²", V 60.0
          "平台用钢量", "t", F "C50*C51/1000"

          // 扶梯：单位重保留独立行
          "扶梯(钢斜梯45°)长度", "m", F "C47*1.414"
          "斜梯单位重(含踏步/侧梁/护栏)", "kg/m", V 50.0
          "扶梯重量", "t", F "C53*C54/1000"

          // 附加 + 合计
          "附加(连接件/爬梯护栏/零星 15%)", "t", F "(C45+C48+C52+C55)*0.15"
          "平台钢支架合计", "t", F "C45+C48+C52+C55+C56" ]

    /// 原 A55:C59 供报价引用区 → 整体下移到 A61:C65
    let refRows: (string * string * Cell) list =
        [ "钢板合计（供报价引用）", "t", F "SUM(C8:J8)*1.2"
          "油漆合计（供报价引用）", "kg", F "SUM(C16:J16)"
          "岩棉合计（供报价引用）", "m³", F "SUM(C24:J24)"
          "外护板合计（供报价引用）", "m²", F "SUM(C32:J32)"
          "平台钢支架合计（供报价引用）", "t", F "C57*3" ]

    /// 价格计算表跨表引用：原地址 → 新地址
    let priceRefs =
        [ "D6", "C61"; "D7", "C62"; "D8", "C63"; "D9", "C64"
          "D13", "C61"; "D16", "C61"; "D19", "C65" ]

type FluePlatformSteelTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``烟道材料量计算 补梁重排梁柱平台扶梯并接续报价引用``() : Task =
        task {
            Report.title output "烟道材料量计算：补梁 + 梁柱平台扶梯重排 + 引用链下移"
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：这条要挂在用户开着的 Excel 上")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let book = STA.run(fun () -> app.ActiveWorkbook)
            let fullName = STA.run(fun () -> book.FullName)
            Report.line output "认人" (sprintf "PID %d　%s" pid fullName)
            Should.equal true (fullName.Contains "烟道材料量计算-和单沟通后.xlsx")

            let sheet = STA.run(fun () -> book.Worksheets.Item("材料量计算") :?> Worksheet)
            let price = STA.run(fun () -> book.Worksheets.Item("价格计算") :?> Worksheet)

            // 改前：主表 34-59 + 引用区 + 价格表引用，逐条留痕
            Report.line output "改前" "行 | A 列 | C 列"

            for r in 34 .. 59 do
                let a = STA.run(fun () -> string (sheet.Range(sprintf "A%d" r).Value2))
                let c = STA.run(fun () -> string (sheet.Range(sprintf "C%d" r).Value2))
                Report.line2 output "改前" (string r) (sprintf "%s　|　%s" a c)

            for addr, _ in FlueSteel.priceRefs do
                let f = STA.run(fun () -> string (price.Range(addr).Formula2))
                Report.line2 output "改前价" addr f

            let writeCell (ws: Worksheet) (addr: string) (cell: FlueSteel.Cell) =
                STA.run(fun () ->
                    let c = ws.Range(addr)

                    match cell with
                    | FlueSteel.Blank -> c.Value2 <- null
                    | FlueSteel.F f -> c.Formula2 <- box ("=" + f)
                    | FlueSteel.S s -> c.Value2 <- box s
                    | FlueSteel.V v -> c.Value2 <- box v)

            let writeBlock (ws: Worksheet) (startRow: int) (rows: (string * string * FlueSteel.Cell) list) =
                rows
                |> List.iteri (fun i (label, unit, cell) ->
                    let r = startRow + i

                    STA.run(fun () ->
                        ws.Range(sprintf "A%d" r).Value2 <- box label
                        ws.Range(sprintf "B%d" r).Value2 <- box unit)

                    writeCell ws (sprintf "C%d" r) cell)

            // 先清旧引用区残留（E58/F58 和 58-60 整段），避免与新主表/新引用区重叠
            STA.run(fun () -> sheet.Range("A58:F60").ClearContents() |> ignore)
            writeBlock sheet 34 FlueSteel.mainRows          // A34:C57
            writeBlock sheet 61 FlueSteel.refRows           // A61:C65
            writeCell sheet "E64" (FlueSteel.V 0.022)
            writeCell sheet "F64" (FlueSteel.F "C64*E64")

            // 价格表 7 处引用改到新地址
            for addr, newRef in FlueSteel.priceRefs do
                writeCell price addr (FlueSteel.F ("材料量计算!" + newRef))

            STA.run(fun () -> app.CalculateFullRebuild() |> ignore)

            // 读回：主表逐行
            Report.line output "读回" "行 | A 列 | B 列 | C 列（结果）"

            for i, (label, unit, _) in List.indexed FlueSteel.mainRows do
                let r = 34 + i
                let a = STA.run(fun () -> string (sheet.Range(sprintf "A%d" r).Value2))
                let b = STA.run(fun () -> string (sheet.Range(sprintf "B%d" r).Value2))
                let c = STA.run(fun () -> string (sheet.Range(sprintf "C%d" r).Value2))
                Report.line2 output "读回" (string r) (sprintf "%s　|　%s　|　%s" a b c)
                Should.equal label a
                Should.equal unit b

            let numOf (ws: Worksheet) (addr: string) =
                STA.run(fun () -> Convert.ToDouble(ws.Range(addr).Value2))

            let close (expect: float) (addr: string) =
                let actual = numOf sheet addr
                Report.line2 output "核对" addr (sprintf "期望 %.6f　实际 %.6f" expect actual)
                Should.equal true (abs (actual - expect) < 1e-6)

            // 梁 23.2*3*72.4/1000；柱 4*13*72.4/1000；平台 125.28*60/1000；扶梯 18.382*50/1000
            close 23.2 "C38"
            close 72.4 "C41"
            close 5.03904 "C45"      // 梁
            close 3.7648 "C48"       // 柱
            close 7.5168 "C52"       // 平台
            close 0.9191 "C55"       // 扶梯
            close 19.825701 "C57"    // 合计（含 15% 附加）
            close 59.477103 "C65"    // 供报价引用 = C57*3，链未断

            for addr, newRef in FlueSteel.priceRefs do
                let f = STA.run(fun () -> string (price.Range(addr).Formula2))
                Report.line2 output "读回价" addr f
                Should.equal ("=材料量计算!" + newRef) f

            let errors =
                [ for r in 34 .. 57 do
                      let t = STA.run(fun () -> sheet.Range(sprintf "C%d" r).Text |> string)

                      if t.Contains "#" then
                          yield sprintf "C%d=%s" r t ]
                @ [ for addr, _ in FlueSteel.priceRefs do
                        let t = STA.run(fun () -> string (price.Range(addr).Value2))

                        if t.Contains "#" then
                            yield sprintf "价格%s=%s" addr t ]

            Report.line output "公式错误" (sprintf "%d 处" errors.Length)
            Should.equal 0 errors.Length

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：梁已单列、顺序梁柱平台扶梯、引用区下移且价格表 7 处引用已接续"
        }
