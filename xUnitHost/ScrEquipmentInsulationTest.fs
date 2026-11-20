namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

/// 赛科 SCR 设备表：行27「烟道保温」单价按 220 元/㎡ 修正。
/// 规格 480㎡、4 套；按用户口径保持「套」单位，单价折算 = 480㎡×220元/㎡ ÷ 4套 = 2.64 万元/套。
/// 改前 F27=10 万/套（833元/㎡，偏高），改后 G27=4×2.64=10.56 万、I27=H27×G27=10.56 万。
/// 防呆：断言 D27=套、E27=4、F27=10 再覆盖；挂回用户 Excel、改前备份、改后读回、mtime 复核。
module internal ScrEquipInsulation =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"
    let addrF, addrE, addrD = "F27", "E27", "D27"
    let oldF, newF = 10.0, 2.64
    let area, qty, unitPrice = 480.0, 4.0, 220.0

type ScrEquipmentInsulationTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科设备表 烟道保温按220元每平修正``() : Task =
        task {
            Report.title output "赛科设备表：行27 烟道保温 220 元/㎡ 修正"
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

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[保温220修正前]%s.xlsx" stamp)
            File.Copy(fullName, backup, true)
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let sheet = STA.run(fun () -> book.Worksheets.Item("设备表") :?> Worksheet)

            let d = STA.run(fun () -> string (sheet.Range(ScrEquipInsulation.addrD).Value2))
            let e = STA.run(fun () -> Convert.ToDouble(sheet.Range(ScrEquipInsulation.addrE).Value2))
            let f = STA.run(fun () -> Convert.ToDouble(sheet.Range(ScrEquipInsulation.addrF).Value2))
            Report.line output "改前" (sprintf "D27=%s　E27=%.0f套　F27=%.4f万/套（%.0f元/㎡）" d e f (f * 10000.0 / (ScrEquipInsulation.area / e)))
            Should.equal "套" d
            Should.equal ScrEquipInsulation.qty e
            if abs (f - ScrEquipInsulation.oldF) > 0.0001 then
                failwithf "停手：F27 现值 %.4f ≠ 预期 %.4f，可能已被改过" f ScrEquipInsulation.oldF

            let expect = ScrEquipInsulation.area * ScrEquipInsulation.unitPrice / ScrEquipInsulation.qty / 10000.0
            Report.line output "核算" (sprintf "480㎡ × 220元/㎡ = %.2f元 = %.2f万 ÷ 4套 = %.4f万/套" 
                                                (ScrEquipInsulation.area * ScrEquipInsulation.unitPrice)
                                                (ScrEquipInsulation.area * ScrEquipInsulation.unitPrice / 10000.0) expect)
            if abs (expect - ScrEquipInsulation.newF) > 0.0001 then
                failwithf "停手：核算值 %.4f ≠ 目标 %.4f" expect ScrEquipInsulation.newF

            STA.run(fun () -> sheet.Range(ScrEquipInsulation.addrF).Value2 <- box ScrEquipInsulation.newF)

            let after = STA.run(fun () -> Convert.ToDouble(sheet.Range(ScrEquipInsulation.addrF).Value2))
            let g = STA.run(fun () -> Convert.ToDouble(sheet.Range("G27").Value2))
            let i = STA.run(fun () -> Convert.ToDouble(sheet.Range("I27").Value2))
            let total = STA.run(fun () -> Convert.ToDouble(sheet.Range("I44").Value2))
            Report.line output "读回" (sprintf "F27=%.4f万/套　G27=%.2f万　I27=%.2f万" after g i)
            Report.line output "报价合计" (sprintf "I44 = %.4f 万元（原 370.0032，下调 29.44 万）" total)
            if abs (after - ScrEquipInsulation.newF) > 0.0001 then
                failwithf "读回不符：F27 = %.6f，期望 %.6f" after ScrEquipInsulation.newF
            if abs (i - 10.56) > 0.01 then
                failwithf "读回不符：I27 = %.4f，期望 10.56" i

            let mtimeNow = File.GetLastWriteTime fullName
            Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
            Should.equal savedAt mtimeNow

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：烟道保温按 220 元/㎡ 修正，F27=2.64万/套、I27=10.56万，I44 自动重算"
        }
