namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

/// 赛科 SCR 设备表：用武汉重工报价单核算后的单价修正。
/// 口径：F 成本单价（万元），G=E*F，H 系数，I=H*G；对标武汉 J 成本单价。
/// 修正项：11 SCR反应器按重量22t*0.7万/t=15.4；16 催化剂按7.582m3*3万/m3=22.746；
///         13 进出口烟道7t*0.7=4.9；12 钢平台16t*0.7/3层=3.7333；36 照明14->0.1（多写一位）。
/// 防呆：只认预期旧值再覆盖；挂回用户 Excel、改前备份、改后读回、mtime 复核。
module internal ScrEquipReprice =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    type Fix = { Addr: string; Name: string; Old: float; New: float; Basis: string }

    let fixes =
        [ { Addr = "F11"; Name = "SCR反应器"; Old = 60.0; New = 15.4;  Basis = "22t × 0.7万/t（武汉壳体11t=7.7万）" }
          { Addr = "F16"; Name = "催化剂";     Old = 130.0; New = 22.746; Basis = "7.582m³ × 3万/m³（方案实装量×武汉报价单价）" }
          { Addr = "F13"; Name = "进出口烟道"; Old = 7.0;  New = 4.9;   Basis = "7t × 0.7万/t（武汉烟道7元/kg）" }
          { Addr = "F12"; Name = "钢平台支架"; Old = 4.266666666666667; New = 3.7333333333333335; Basis = "16t × 0.7万/t ÷ 3层" }
          { Addr = "F36"; Name = "照明";       Old = 14.0; New = 0.1;   Basis = "武汉照明1000元=0.1万（原值多写一位）" } ]

type ScrEquipmentRepriceTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科设备表 按武汉报价核算修正单价``() : Task =
        task {
            Report.title output "赛科设备表：按武汉报价核算修正 5 处单价"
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
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[核价修正前]%s.xlsx" stamp)
            File.Copy(fullName, backup, true)
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let sheet = STA.run(fun () -> book.Worksheets.Item("设备表") :?> Worksheet)

            // 防呆：逐格比对旧值，全部吻合才动手
            for f in ScrEquipReprice.fixes do
                let before = STA.run(fun () -> Convert.ToDouble(sheet.Range(f.Addr).Value2))
                Report.line2 output "改前" f.Addr (sprintf "%s　%.6f → %.6f　|　%s" f.Name before f.New f.Basis)
                if abs (before - f.Old) > 0.0001 then
                    failwithf "停手：%s(%s) 现值 %.6f ≠ 预期 %.6f，可能已被改过" f.Name f.Addr before f.Old

            // 落笔：只改 F 单价，G/H/I 公式已在，Excel 自动联动
            for f in ScrEquipReprice.fixes do
                STA.run(fun () -> sheet.Range(f.Addr).Value2 <- box f.New)

            // 读回核对
            for f in ScrEquipReprice.fixes do
                let after = STA.run(fun () -> Convert.ToDouble(sheet.Range(f.Addr).Value2))
                let g = STA.run(fun () -> Convert.ToDouble(sheet.Range(sprintf "G%s" (f.Addr.Substring(1))).Value2))
                Report.line2 output "读回" f.Addr (sprintf "%s　F=%.6f　G=%.4f" f.Name after g)
                if abs (after - f.New) > 0.0001 then
                    failwithf "读回不符：%s = %.6f，期望 %.6f" f.Addr after f.New

            let total = STA.run(fun () -> Convert.ToDouble(sheet.Range("I44").Value2))
            Report.line output "报价合计" (sprintf "I44 = %.4f 万元" total)
            Report.line output "原合计" "588.0716 万元 → 下调约 191.1 万元"

            let mtimeNow = File.GetLastWriteTime fullName
            Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
            Should.equal savedAt mtimeNow

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：5 处单价按武汉报价核算修正，I44 已自动重算"
        }
