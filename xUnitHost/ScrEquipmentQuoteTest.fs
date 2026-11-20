namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

/// 赛科 SCR 计算书「设备表」：按设备单价索引填 10 处单价 F 与配套 G/H/I，
/// 并对 9/30/37 三个汇总标题行、27/28 两处材料行的 I 公式做补齐。
/// 单价来源：C:\崔胜利\群有\设备单价索引.sqlite（prices / prices_raw）逐条核对后取相近参考价。
/// 材料类保持原「层/套」单位，单价按规格里的吨数或面积折算到每单位。
/// 只填空格，非空即停手；挂回用户 Excel 实例，改前备份、改后读回、mtime 复核。
module internal ScrEquipQuote =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    /// (addr, 值, 来源说明, 是否公式)
    let fills =
        [ // 氨水系统
          "F7", box 0.02, "压力表 200元/个（中冶焦耐报价）", false
          "F8", box 0.13, "压力变送器 0~1MPa 1300元（中冶焦耐）", false
          // SCR 系统：材料类按规格重量折算到每层/每套
          "F12", box (16.0 * 8000.0 / 3.0 / 10000.0), "钢平台16t×8000元/t=12.8万÷3层", false
          "F13", box 7.0, "进出口烟道7t×10000元/t=7万/套（越南锦普Q235B烟道吨价）", false
          "F16", box 130.0, "催化剂50m³×26000元/m³=130万/套（浩锐蜂窝25孔180-200℃）", false
          "F17", box 0.13, "压力变送器-6~+2kPa 1300元（中冶焦耐防爆型）", false
          "F18", box 0.046, "温度变送器0-400℃ 460元（中冶焦耐）", false
          // 热解析再生系统：无同规格条目，取相近参考价
          "F21", box 7.0, "补热燃烧器 7万（湖州酸洗线1103补热燃烧器档）", false
          "F22", box 15.0, "急冷塔Φ2m：一级填料洗涤塔Φ2.2×9m=14.85万（湖州酸洗线1019），取15万", false
          // 管道与保温
          "F25", box 0.6, "手动阀门DN15批 6000元（湖北金炉SNCR+SCR清单）", false
          // 汇总标题行与材料行的 I 报价公式补齐
          "I9", box "=H9*G9", "SCR系统汇总", true
          "I27", box "=H27*G27", "烟道保温报价（H留空按1处理，沿用G27=E27*F27）", true
          "I28", box "=H28*G28", "管道保温报价（H留空按1处理，沿用G28=E28*F28）", true
          "I30", box "=H30*G30", "电仪汇总", true
          "I37", box "=H37*G37", "杂项汇总", true ]

type ScrEquipmentQuoteTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科设备表 按单价索引补齐十处单价与报价``() : Task =
        task {
            Report.title output "赛科设备表：按单价索引补齐 10 处单价 + 5 处 I 报价公式"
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

            // 改真文件先备份（任务期间可回撤）
            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[填报价前]%s.xlsx" stamp)
            File.Copy(fullName, backup, true)
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let sheet = STA.run(fun () -> book.Worksheets.Item("设备表") :?> Worksheet)

            // 改前：只见空格才落笔，非空停手，防覆盖手填
            for addr, _, src, _ in ScrEquipQuote.fills do
                let before = STA.run(fun () -> string (sheet.Range(addr).Value2))
                let text = if String.IsNullOrWhiteSpace before then "（空）" else before
                Report.line2 output "改前" addr (sprintf "%s　|　%s" text src)

                if not (String.IsNullOrWhiteSpace before) && before <> "0" then
                    failwithf "停手：%s 已有内容「%s」，不覆盖手填值" addr before

            // 写：公式用 Formula2，数值用 Value2
            for addr, value, _, isFormula in ScrEquipQuote.fills do
                if isFormula then
                    STA.run(fun () -> sheet.Range(addr).Formula2 <- unbox<string> value)
                else
                    STA.run(fun () -> sheet.Range(addr).Value2 <- value)

            // 读回：数值格核 Value2，公式格核 Formula2
            for addr, value, _, isFormula in ScrEquipQuote.fills do
                if isFormula then
                    let f = STA.run(fun () -> string (sheet.Range(addr).Formula2))
                    let v = STA.run(fun () -> string (sheet.Range(addr).Value2))
                    Report.line2 output "读回" addr (sprintf "公式 %s　|　值 %s" f v)
                    Should.equal (unbox<string> value) f
                else
                    let v = STA.run(fun () -> Convert.ToDouble(sheet.Range(addr).Value2))
                    Report.line2 output "读回" addr (sprintf "%.6f 万元" v)
                    Should.equal (unbox<float> value) v

            // 报价合计
            let total = STA.run(fun () -> Convert.ToDouble(sheet.Range("I44").Value2))
            Report.line output "报价合计" (sprintf "I44 = %.4f 万元" total)

            let errors =
                [ for r in 3 .. 43 do
                      let v = STA.run(fun () -> string (sheet.Range(sprintf "I%d" r).Value2))
                      if v.StartsWith "#" then yield sprintf "I%d=%s" r v ]

            Report.line output "错误值" (sprintf "%d 处" errors.Length)
            Should.equal 0 errors.Length

            // 写前再核 mtime：期间另存过就停手
            let mtimeNow = File.GetLastWriteTime fullName
            Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
            Should.equal savedAt mtimeNow

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：10 处单价 + 5 处 I 报价补齐，改前留空已逐格核对，其余单元格未动"
        }
