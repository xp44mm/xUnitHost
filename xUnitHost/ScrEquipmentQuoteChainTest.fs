namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

/// 赛科 SCR 计算书「设备表」：补齐 10 行单价落定后的总价/系数/报价链。
/// 第一步（ScrEquipmentQuoteTest）已填 F 单价，但 G=E*F、H、I=H*G 多数仍空，
/// 导致 I44 合计未计入这 10 行；27/28 行 H 空会让 I=H*G 算成 0，漏掉烟道保温 40 万。
/// 只填空格，非空即停手；挂回用户 Excel 实例，改前备份、改后读回、mtime 复核。
module internal ScrEquipQuoteChain =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    /// G=E*F 的行
    let gRows = [ 7; 8; 12; 13; 16; 17; 18; 21; 22; 25 ]
    /// H=1.2 的行（设备/材料，与表内既有行同口径）
    let hRows = [ 7; 8; 16; 17; 18; 21; 22; 25 ]
    /// I=H*G 的行（12/13 已有公式，不重写）
    let iRows = [ 7; 8; 16; 17; 18; 21; 22; 25 ]
    /// H=1 的材料行（G 已有=E*F，H 空会让 I 归零）
    let hOneRows = [ 27; 28 ]

type ScrEquipmentQuoteChainTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科设备表 补齐总价系数报价链``() : Task =
        task {
            Report.title output "赛科设备表：补齐 10 行 G/H/I 报价链 + 27/28 行 H=1"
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
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[补报价链前]%s.xlsx" stamp)
            File.Copy(fullName, backup, true)
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let sheet = STA.run(fun () -> book.Worksheets.Item("设备表") :?> Worksheet)

            // 改前逐格留痕；只见空格落笔
            let targets =
                [ for r in ScrEquipQuoteChain.gRows do yield (sprintf "G%d" r, "E*F 总价")
                  for r in ScrEquipQuoteChain.hRows do yield (sprintf "H%d" r, "系数 1.2")
                  for r in ScrEquipQuoteChain.iRows do yield (sprintf "I%d" r, "H*G 报价")
                  for r in ScrEquipQuoteChain.hOneRows do yield (sprintf "H%d" r, "系数 1") ]

            for addr, src in targets do
                let before = STA.run(fun () -> string (sheet.Range(addr).Value2))
                let text = if String.IsNullOrWhiteSpace before then "（空）" else before
                Report.line2 output "改前" addr (sprintf "%s　|　%s" text src)

                if not (String.IsNullOrWhiteSpace before) && before <> "0" then
                    failwithf "停手：%s 已有内容「%s」，不覆盖手填值" addr before

            // 写公式与系数
            for r in ScrEquipQuoteChain.gRows do
                STA.run(fun () -> sheet.Range(sprintf "G%d" r).Formula2 <- box (sprintf "=E%d*F%d" r r))
            for r in ScrEquipQuoteChain.hRows do
                STA.run(fun () -> sheet.Range(sprintf "H%d" r).Value2 <- box 1.2)
            for r in ScrEquipQuoteChain.iRows do
                STA.run(fun () -> sheet.Range(sprintf "I%d" r).Formula2 <- box (sprintf "=H%d*G%d" r r))
            for r in ScrEquipQuoteChain.hOneRows do
                STA.run(fun () -> sheet.Range(sprintf "H%d" r).Value2 <- box 1.0)

            // 读回核对
            for addr, _ in targets do
                let f = STA.run(fun () -> string (sheet.Range(addr).Formula2))
                let v = STA.run(fun () -> string (sheet.Range(addr).Value2))
                Report.line2 output "读回" addr (sprintf "公式 %s　|　值 %s" f v)

            let total = STA.run(fun () -> Convert.ToDouble(sheet.Range("I44").Value2))
            Report.line output "报价合计" (sprintf "I44 = %.4f 万元" total)

            // 逐行检查：有 F 单价的设备行，I 应 >0
            let zeroRows =
                [ for r in ScrEquipQuoteChain.gRows @ ScrEquipQuoteChain.hOneRows do
                      let v = STA.run(fun () -> Convert.ToDouble(sheet.Range(sprintf "I%d" r).Value2))
                      if v <= 0.0 then yield sprintf "I%d=%.4f" r v ]

            Report.line output "零报价行" (sprintf "%d 处　%s" zeroRows.Length (String.Join(", ", zeroRows)))
            Should.equal 0 zeroRows.Length

            let errors =
                [ for r in 3 .. 43 do
                      let v = STA.run(fun () -> string (sheet.Range(sprintf "I%d" r).Value2))
                      if v.StartsWith "#" then yield sprintf "I%d=%s" r v ]

            Report.line output "错误值" (sprintf "%d 处" errors.Length)
            Should.equal 0 errors.Length

            let mtimeNow = File.GetLastWriteTime fullName
            Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
            Should.equal savedAt mtimeNow

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：10 行 G/H/I 报价链补齐、27/28 行 H=1，I44 已计入全部新行"
        }
