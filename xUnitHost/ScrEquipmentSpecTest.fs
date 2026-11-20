namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

/// 赛科 SCR 计算书「设备表」C 列规格型号：只填前页有计算依据的 6 格。
/// 值一律从前页实际计算结果读出后以硬值写入（不用跨表公式），前页改了重跑即更新。
/// 其余 12 格（阀门 / 吹灰器 / 膨胀节 / 电动葫芦 / 急冷塔 / 控制柜 / 变送器等）
/// 前页无计算依据，保持空白，不编造规格。
module internal EquipSpec =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    let cells =
        [ "C14", "SCR反应器", "烟道与SCR外壳!D3:D5"
          "C15", "钢平台支架", "scr塔内件重量!D33,D44"
          "C16", "进出口烟道", "烟道与SCR外壳!C4:D5,E4:E5"
          "C19", "催化剂", "scr塔内件重量!D3:D5"
          "C28", "烟道保温", "烟道与SCR外壳!D23,C24,D24,E24"
          "C30", "管道（保温续行）", "截面计算!D36（并核 D47）" ]

type ScrEquipmentSpecTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科设备表 六处规格按前页计算硬填``() : Task =
        task {
            Report.title output "赛科设备表：6 处规格按前页计算硬填（不写公式）"
            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：这条要挂在用户开着的 Excel 上")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid
            let book = STA.run(fun () -> app.ActiveWorkbook)
            let fullName = STA.run(fun () -> book.FullName)
            Report.line output "认人" (sprintf "PID %d　%s" pid fullName)
            Should.equal true (fullName.Contains "赛科SCR计算书.xlsx")

            let savedAt = File.GetLastWriteTime fullName
            Report.line output "mtime" (savedAt.ToString "yyyy-MM-dd HH:mm:ss.fff")

            let sheet = STA.run(fun () -> book.Worksheets.Item("设备表") :?> Worksheet)
            let duct = STA.run(fun () -> book.Worksheets.Item("烟道与SCR外壳") :?> Worksheet)
            let inner = STA.run(fun () -> book.Worksheets.Item("scr塔内件重量") :?> Worksheet)
            let section = STA.run(fun () -> book.Worksheets.Item("截面计算") :?> Worksheet)

            let numOf (ws: Worksheet) (addr: string) =
                STA.run(fun () -> Convert.ToDouble(ws.Range(addr).Value2))

            // 前页实际计算值
            let d3, d4, d5 = numOf duct "D3", numOf duct "D4", numOf duct "D5"
            let c4, c5 = numOf duct "C4", numOf duct "C5"
            let e4, e5 = numOf duct "E4", numOf duct "E5"
            let i3, i4 = numOf inner "D3", numOf inner "D4"
            let layers = numOf inner "D5"
            let platLayers = numOf inner "D33"
            let platSteel = numOf inner "D44"
            let woolT = numOf duct "D23"
            let woolV = numOf duct "C24" + numOf duct "D24" + numOf duct "E24"
            let pipeD = numOf section "D36"
            let pipeD2 = numOf section "D47"

            Report.line output "来源" (sprintf "反应器 %.0f×%.0f×%.0fm｜入口Φ%.0f×%.0fm｜出口Φ%.0f×%.0fm" d3 d4 d5 c4 c5 e4 e5)
            Report.line output "来源" (sprintf "催化剂 %.0f×%.0fm %d层｜平台 %d层 %.3ft｜保温 %.0fmm %.3fm³｜管径 %.0f/%.0fmm" i3 i4 (int layers) (int platLayers) platSteel woolT woolV pipeD pipeD2)

            let ductSpec =
                if abs (c4 - e4) < 1e-9 && abs (c5 - e5) < 1e-9 then
                    sprintf "Φ%.0fm×%.0fm，进/出口各1套" c4 c5
                else
                    sprintf "进口Φ%.0fm×%.0fm；出口Φ%.0fm×%.0fm" c4 c5 e4 e5

            // 6 处硬值：地址 →（项目名，要填的文本，来源）
            let specs =
                [ "C14", sprintf "%.0f×%.0f×%.0fm" d3 d4 d5, "烟道与SCR外壳 D3:D5"
                  "C15", sprintf "%.0f层；平台扶梯钢重%.2ft" platLayers platSteel, "scr塔内件重量 D33,D44"
                  "C16", ductSpec, "烟道与SCR外壳 C4:D5,E4:E5"
                  "C19", sprintf "%d层；单层%.0f×%.0fm" (int layers) i3 i4, "scr塔内件重量 D3:D5"
                  "C28", sprintf "%.0fmm岩棉；%.2fm³" woolT woolV, "烟道与SCR外壳 D23,C24:D24:E24"
                  "C30", sprintf "Φ%.0fmm" pipeD, "截面计算 D36（D47 同值）" ]

            Should.equal EquipSpec.cells.Length specs.Length

            // 改前：只见空白处才落笔，不覆盖别人手填的内容；逐格留痕
            for addr, name, src in EquipSpec.cells do
                let before = STA.run(fun () -> sheet.Range(addr).Value2)
                let text = if isNull before then "（空）" else string before
                Report.line2 output "改前" addr (sprintf "%s　|　%s　|　来源 %s" name text src)

                if not (isNull before) && string before <> "" then
                    failwithf "停手：%s 已有内容「%s」，不覆盖手填值" addr text

            // 写硬值 + 读回核对（Value2，不碰 Formula2）
            for addr, text, src in specs do
                STA.run(fun () -> sheet.Range(addr).Value2 <- box text)

                let back = STA.run(fun () -> string (sheet.Range(addr).Value2))
                let formula = STA.run(fun () -> string (sheet.Range(addr).Formula2))
                Report.line2 output "读回" addr (sprintf "%s　|　公式栏 %s　|　来源 %s" back formula src)
                Should.equal text back
                Should.equal true (not (formula.StartsWith "="))

            // 写前再核一次 mtime：期间若另存过就停手，避免覆盖新版本
            let mtimeNow = File.GetLastWriteTime fullName
            Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
            Should.equal savedAt mtimeNow

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))

            let errors =
                [ for addr, _, _ in EquipSpec.cells do
                      let v = STA.run(fun () -> string (sheet.Range(addr).Value2))

                      if v.StartsWith "#" then
                          yield sprintf "%s=%s" addr v ]

            Report.line output "错误值" (sprintf "%d 处" errors.Length)
            Should.equal 0 errors.Length
            Report.conclusion output "通过：6 格规格按前页计算硬填、无公式，改前留空已逐格核对，其余 12 格未动"
        }
