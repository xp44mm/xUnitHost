/// 赛科 SCR 计算书「设备表」：按武汉重工配换热器报价 + 群有单价库/市场价补单价。
/// 10 处 F 单价：4 处按相近规格参考价（泵撬/喷淋层/手动调节阀/循环泵，用户点名按参考值填），
/// 3 处反算已有 G（38/39/42，只补 F 不动 G），3 处武汉同规格（顶棚/氨泄漏报警/温度变送器）。
/// 行 9/10/11/26/27/28/29 的 G/H/I 全空，一并补 G=E*F、H、I=H*G；H：设备/仪表=1.2，手动调节阀(材料)=1。
/// 行19 催化剂「见单独报价」、6 个分类标题行不填。
/// 挂回已验证 XLL 可用的用户 Excel 实例，改前备份、逐格改前/读回、mtime 复核、存盘。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal ScrEquipPriceFill =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    type Fill =
        { Addr: string
          Value: obj
          Formula: bool
          Src: string }

    let f addr (v: float) src =
        { Addr = addr; Value = box v; Formula = false; Src = src }

    let fx addr (v: string) src =
        { Addr = addr; Value = box v; Formula = true; Src = src }

    let fills =
        [ // 行9 泵撬：市场估价（氨水计量撬集成，无完全同规格记录）
          f "F9" 2.0 "泵撬 2万 市场估价（氨水计量撬集成）"
          fx "G9" "=E9*F9" ""; f "H9" 1.2 ""; fx "I9" "=H9*G9" ""
          // 行10 氨区顶棚：武汉 J21=25000；中冶焦耐同
          f "F10" 2.5 "氨区顶棚 2.5万（武汉J21=25000，中冶焦耐同）"
          fx "G10" "=E10*F10" ""; f "H10" 1.2 ""; fx "I10" "=H10*G10" ""
          // 行11 氨泄漏报警 防爆：武汉 J22=2500；中冶焦耐同
          f "F11" 0.25 "氨泄漏报警 0.25万（武汉J22=2500，中冶焦耐同）"
          fx "G11" "=E11*F11" ""; f "H11" 1.2 ""; fx "I11" "=H11*G11" ""
          // 行26 喷淋层 dn50：浩锐罐顶喷淋0.3万、金炉氨区喷淋管2800元
          f "F26" 0.3 "喷淋层 0.3万（浩锐罐顶喷淋/金炉氨区喷淋管参考）"
          fx "G26" "=E26*F26" ""; f "H26" 1.2 ""; fx "I26" "=H26*G26" ""
          // 行27 手动调节阀：武汉背压调节阀DN20=600元，材料类 H=1
          f "F27" 0.06 "手动调节阀 0.06万（武汉背压调节阀DN20=600）"
          fx "G27" "=E27*F27" ""; f "H27" 1.0 ""; fx "I27" "=H27*G27" ""
          // 行28 循环泵：湖州酸洗急冷循环泵 18000元
          f "F28" 1.8 "循环泵 1.8万（湖州酸洗急冷循环泵18000元）"
          fx "G28" "=E28*F28" ""; f "H28" 1.2 ""; fx "I28" "=H28*G28" ""
          // 行29 温度变送器 0-400℃：武汉 J33=460；中冶焦耐同
          f "F29" 0.046 "温度变送器 0.046万（武汉J33=460，中冶焦耐同）"
          fx "G29" "=E29*F29" ""; f "H29" 1.2 ""; fx "I29" "=H29*G29" ""
          // 行38/39/42：G 已有硬值且正确，只补 F（E=1，F=G）
          f "F38" 2.2 "动力控制电缆辅材 2.2万（反算现值G，武汉7.5万）"
          f "F39" 0.54 "桥架 0.54万（反算现值G）"
          f "F42" 2.0 "PLC控制柜 2.0万（反算现值G，武汉PLC=2.5万）" ]

type ScrEquipPriceFillTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科设备表 按武汉报价与单价库补齐十处单价``() : Task =
        task {
            Report.title output "赛科设备表：按武汉报价+单价库补 10 处单价 + 7 行 G/H/I 报价链"

            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：这条要挂在用户开着的 Excel 上")

            let pid = int pidText
            let! app = ExcelHost.ExcelTask.GetApplicationAsync pid

            // 改真表前 XLL 自检：含 _xll. 公式，加载项没生效会污染缓存
            let xllOk = STA.run(fun () -> string (app.Evaluate("area(2,3)"))).Trim() = "6"
            Report.line output "XLL 自检" (string xllOk)
            Should.equal true xllOk

            // 赛科计算书须已在用户实例打开
            let opened =
                [ for i in 1 .. STA.run(fun () -> app.Workbooks.Count) ->
                      STA.run(fun () -> app.Workbooks.Item(i).FullName) ]

            let book =
                if opened |> List.exists (fun n -> n.Contains "赛科SCR计算书.xlsx") then
                    STA.run(fun () -> app.Workbooks.Item("赛科SCR计算书.xlsx"))
                else
                    Report.line output "打开" "用户实例未打开，Fact 内 openBook 打开"
                    STA.run(fun () -> ExcelHost.BookIO.openBook app ScrEquipPriceFill.target false)

            let fullName = STA.run(fun () -> book.FullName)
            Report.line output "认人" (sprintf "PID %d　%s" pid fullName)
            Should.equal true (fullName.Contains "赛科SCR计算书.xlsx")

            let savedAt = File.GetLastWriteTime fullName
            Report.line output "mtime" (savedAt.ToString "yyyy-MM-dd HH:mm:ss.fff")

            // 改真文件先备份到项目外（任务期间可回撤）
            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[补单价前]%s.xlsx" stamp)
            File.Copy(fullName, backup, true)
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let sheet = STA.run(fun () -> book.Worksheets.Item("设备表") :?> Worksheet)

            // 防呆：只见空格才落笔，非空即停手，防覆盖手填值
            for x in ScrEquipPriceFill.fills do
                let before = STA.run(fun () -> string (sheet.Range(x.Addr).Value2))
                let text = if String.IsNullOrWhiteSpace before then "（空）" else before
                Report.line2 output "改前" x.Addr (sprintf "%s　|　%s" text x.Src)

                if not (String.IsNullOrWhiteSpace before) && before <> "0" then
                    failwithf "停手：%s 已有内容「%s」，不覆盖手填值" x.Addr before

            // 写：公式用 Formula2，数值用 Value2
            for x in ScrEquipPriceFill.fills do
                if x.Formula then
                    STA.run(fun () -> sheet.Range(x.Addr).Formula2 <- unbox<string> x.Value)
                else
                    STA.run(fun () -> sheet.Range(x.Addr).Value2 <- x.Value)

            // 读回：数值格核 Value2，公式格核 Formula2 + Value2
            for x in ScrEquipPriceFill.fills do
                if x.Formula then
                    let f2 = STA.run(fun () -> string (sheet.Range(x.Addr).Formula2))
                    let v = STA.run(fun () -> string (sheet.Range(x.Addr).Value2))
                    Report.line2 output "读回" x.Addr (sprintf "公式 %s　值 %s" f2 v)
                    Should.equal (unbox<string> x.Value) f2
                    Should.equal true (not (v.StartsWith "#"))
                else
                    let v = STA.run(fun () -> Convert.ToDouble(sheet.Range(x.Addr).Value2))
                    Report.line2 output "读回" x.Addr (sprintf "%.6f 万元" v)
                    Should.equal (unbox<float> x.Value) v

            // 报价链核验：7 行的 I 应 >0
            let chainRows = [ 9; 10; 11; 26; 27; 28; 29 ]
            let zeroRows =
                [ for r in chainRows do
                      let v = STA.run(fun () -> Convert.ToDouble(sheet.Range(sprintf "I%d" r).Value2))
                      if v <= 0.0 then yield sprintf "I%d=%.4f" r v ]

            Report.line output "零报价行" (sprintf "%d 处" zeroRows.Length)
            Should.equal 0 zeroRows.Length

            let total = STA.run(fun () -> Convert.ToDouble(sheet.Range("I49").Value2))
            Report.line output "报价合计" (sprintf "I49 = %.4f 万元（SUM I3:I48）" total)

            let errors =
                [ for r in 3 .. 43 do
                      let v = STA.run(fun () -> string (sheet.Range(sprintf "I%d" r).Value2))
                      if v.StartsWith "#" then yield sprintf "I%d=%s" r v ]

            Report.line output "错误值" (sprintf "%d 处　%s" errors.Length (String.concat ", " errors))
            Should.equal 0 errors.Length

            // 写前复核 mtime：期间另存过就停手
            let mtimeNow = File.GetLastWriteTime fullName
            Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
            Should.equal savedAt mtimeNow

            STA.run(fun () -> book.Save() |> ignore)
            Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))
            Report.conclusion output "通过：10 处 F 单价 + 7 行 G/H/I 报价链补齐，改前留空逐格核对，其余单元格未动"
        }
