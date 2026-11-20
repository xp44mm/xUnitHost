/// 按《湖北群有-赛科化工SCR协同处理二噁英催化剂方案11.20》全面对齐赛科SCR计算书。
/// Word 权威值：反应器截面 3000×2000mm(3×2m)、催化剂 150℃10.109m³ / 170℃8.359m³、
/// 床层 2+1、单元长度 1040/860mm、设计温度 150/170℃、含湿 0.13%、氨水 20%浓度 6.65kg/h。
/// 做法：自起一个正常 Excel（XLL 可用，用户实例不碰）→ 改输入格（公式连锁）→
///       读连锁结果 → 同步设备表规格文本 → 逐格读回 → 存盘 → 只关自己起的实例。
/// 改前备份到临时目录、mtime 复核、_xll. 公式文本改前改后核对。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal ScrAlign =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    type Edit =
        { Sheet: string
          Addr: string
          Old: obj
          New: obj
          Note: string }

    /// 阶段一：直接输入格。Old 用浮点数比对，防误改他人已改过的值。
    let inputs =
        [ { Sheet = "截面计算"; Addr = "D7"; Old = box 200.0; New = box 150.0; Note = "设计温度 200→150℃（Word 150/170；表头本就标 150℃）" }
          { Sheet = "计算书"; Addr = "D10"; Old = box 2.0; New = box 0.13; Note = "入口含湿量 2%→0.13%（Word 参数表第 8 项）" }
          { Sheet = "氨区"; Addr = "D12"; Old = box 0.1; New = box 0.2; Note = "氨水质量分数 10%→20%（Word 20% 浓度）" }
          { Sheet = "钢结构"; Addr = "D4"; Old = box 4.0; New = box 2.0; Note = "反应器截面长 4→2m（Word 3000×2000mm）" }
          { Sheet = "保温"; Addr = "D3"; Old = box 4.0; New = box 3.0; Note = "反应器直管段宽 4→3m" }
          { Sheet = "保温"; Addr = "D4"; Old = box 4.0; New = box 2.0; Note = "反应器直管段高 4→2m" } ]

    let sameNum (a: obj) (b: float) =
        not (isNull a) && abs (Convert.ToDouble a - b) < 1e-6

type ScrWordAlignTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科计算书 按11.20方案全面对齐尺寸与催化剂量``() : Task =
        task {
            Report.title output "赛科计算书：按 11.20 方案全面对齐（3×2m 截面、10.109/8.359 m³ 催化剂）"
            let beforeExcel = Process.ids "EXCEL"
            Report.line output "改前 EXCEL" (sprintf "%A" (Set.toList beforeExcel))

            // 自起一个正常 Excel（/x），XLL 才会加载；用户那只实例一个字不动。
            let! result = STA.runAsync(fun () -> ExcelHost.Host.LaunchNewOnSta())
            let app =
                match result with
                | Error message -> failwith message
                | Ok a -> a

            let pid = STA.run(fun () -> ExcelHost.Host.pidOf app) |> Option.defaultValue 0
            Report.line output "自起实例 PID" (string pid)
            Should.equal true (pid > 0 && (beforeExcel |> Set.contains pid |> not))

            let mutable bookOpt: Workbook option = None

            try
                // XLL 必须先真生效，否则 _xll. 公式缓存会被 #NAME? 污染
                let area = STA.run(fun () -> string (app.Evaluate("area(2,3)"))).Trim()
                Report.line output "XLL 自检" (sprintf "area(2,3)=%s" area)
                Should.equal "6" area

                let savedAt = File.GetLastWriteTime ScrAlign.target
                Report.line output "mtime" (savedAt.ToString "yyyy-MM-dd HH:mm:ss.fff")

                let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
                let backup = Path.Combine(Path.GetTempPath(), sprintf "赛科SCR计算书[对齐11.20前]%s.xlsx" stamp)
                File.Copy(ScrAlign.target, backup, true)
                Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

                let book = STA.run(fun () -> ExcelHost.BookIO.openBook app ScrAlign.target false)
                bookOpt <- Some book
                let fullName = STA.run(fun () -> book.FullName)
                Report.line output "认人" fullName
                Should.equal true (fullName.Contains "赛科SCR计算书.xlsx")
                Should.equal savedAt (File.GetLastWriteTime fullName)

                let sheetOf name = STA.run(fun () -> book.Worksheets.Item(name) :?> Worksheet)
                let valOf (ws: Worksheet) addr = STA.run(fun () -> ws.Range(addr).Value2)
                let numOf (ws: Worksheet) addr = STA.run(fun () -> Convert.ToDouble(ws.Range(addr).Value2))
                let strOf (ws: Worksheet) addr = STA.run(fun () -> string (ws.Range(addr).Value2))
                let setNum (ws: Worksheet) addr (v: float) = STA.run(fun () -> ws.Range(addr).Value2 <- box v)
                let setStr (ws: Worksheet) addr (v: string) = STA.run(fun () -> ws.Range(addr).Value2 <- box v)
                let formulaOf (ws: Worksheet) addr = STA.run(fun () -> string (ws.Range(addr).Formula2))

                let insul = sheetOf "保温"
                let xllAddrs = [ "C6"; "D6"; "E6"; "C14"; "D22"; "E22" ]
                let xllBefore = xllAddrs |> List.map (fun a -> a, formulaOf insul a)
                Report.line output "XLL公式文本(改前)" (xllBefore |> List.map (fun (a, v) -> sprintf "%s=%s" a v) |> String.concat " ; ")

                // 阶段一：输入格，逐格校验旧值、改、读回
                Report.line output "阶段一" "改输入格（公式连锁）"
                for edit in ScrAlign.inputs do
                    let ws = sheetOf edit.Sheet
                    let before = valOf ws edit.Addr
                    Report.line2 output "改前" edit.Addr (sprintf "%s　|　%s　|　%s" edit.Sheet (string before) edit.Note)

                    if not (ScrAlign.sameNum before (Convert.ToDouble edit.Old)) then
                        failwithf "停手：%s!%s 现值 %s ≠ 预期 %s，可能已被改过" edit.Sheet edit.Addr (string before) (string edit.Old)

                    setNum ws edit.Addr (Convert.ToDouble edit.New)
                    let after = numOf ws edit.Addr
                    Report.line2 output "读回" edit.Addr (sprintf "%s!%s = %.6g" edit.Sheet edit.Addr after)
                    Should.equal (Convert.ToDouble edit.New) after

                // 说明文字随浓度改
                let ammo = sheetOf "氨区"
                let b12 = strOf ammo "B12"
                if b12.Contains "10%" then
                    setStr ammo "B12" "20% 氨水"
                    Report.line2 output "读回" "B12" (strOf ammo "B12")

                // 阶段二：读连锁结果，同步设备表规格文本
                Report.line output "阶段二" "读连锁结果 → 同步设备表规格"
                let steel = sheetOf "钢结构"
                let equip = sheetOf "设备表"

                let scrT = numOf steel "D31"          // SCR 总重（外壳+内件）
                let platT = numOf steel "D49"         // 平台扶梯重
                let woolArea = numOf insul "G32"      // 保温外护板面积
                let aqTank = numOf ammo "D21"         // 储罐有效容积
                let aqPump = numOf ammo "D37"         // 供给泵选型流量
                Report.line output "连锁" (sprintf "SCR总重 %.3ft｜平台扶梯 %.3ft｜外护板 %.2fm²｜氨罐 %.3fm³｜氨泵 %.2fL/h" scrT platT woolArea aqTank aqPump)

                // 连锁值不得是错误值
                for label, v in [ "SCR总重", scrT; "平台扶梯", platT; "外护板", woolArea; "氨罐", aqTank; "氨泵", aqPump ] do
                    if Double.IsNaN v || Double.IsInfinity v || v < 0.0 then
                        failwithf "停手：连锁值 %s = %g 异常，不落笔" label v

                let specs =
                    [ "C11", sprintf "3×2×13m；%.1ft" scrT, "SCR反应器：截面按 Word 3×2m，高度 13m 沿用原估值（Word 未给），重量取钢结构 D31"
                      "C12", sprintf "3层；%.1ft" platT, "钢平台支架：层数 2+1，重量取钢结构 D49"
                      "C16", "150℃10.109m³；170℃8.359m³；30孔蜂窝150×150×1040/860；2+1层", "催化剂：Word 11.20 供货清单与方案表"
                      "C27", sprintf "%.0fm2;保温+外护板+施工" woolArea, "烟道保温：面积取保温 G32"
                      "C3", sprintf "%.1fm3；1.2x1.5m；ss304" aqTank, "氨水储罐：容积取氨区 D21"
                      "C4", sprintf "计量泵；%.0fL/h，100m" aqPump, "氨水供给泵：流量取氨区 D37" ]

                for addr, text, note in specs do
                    let before = strOf equip addr
                    Report.line2 output "改前" addr (sprintf "%s　|　来源 %s" before note)
                    setStr equip addr text
                    let after = strOf equip addr
                    Report.line2 output "读回" addr after
                    Should.equal text after

                // mtime 复核：期间若另存过就停手
                let mtimeNow = File.GetLastWriteTime fullName
                Report.line output "mtime复核" (mtimeNow.ToString "yyyy-MM-dd HH:mm:ss.fff")
                Should.equal savedAt mtimeNow

                STA.run(fun () -> book.Save() |> ignore)
                Report.line output "存盘" (sprintf "%s　%s" fullName (DateTime.Now.ToString "HH:mm:ss"))

                // 保存后读回：XLL 公式文本必须原样
                let xllAfter = xllAddrs |> List.map (fun a -> a, formulaOf insul a)
                Report.line output "XLL公式文本(改后)" (xllAfter |> List.map (fun (a, v) -> sprintf "%s=%s" a v) |> String.concat " ; ")
                Should.equal xllBefore xllAfter

                // 缓存值读回（XLL 可用，应是实数而非 #NAME?）
                let d8 = numOf insul "D8"
                let g32 = numOf insul "G32"
                Report.line output "XLL缓存读回" (sprintf "保温 D8=%.3ft｜G32=%.2fm²" d8 g32)
                Should.equal true (d8 > 0.0 && g32 > 0.0)

                let eq11 = strOf equip "C11"
                let eq16 = strOf equip "C16"
                Report.line output "读回设备表" (sprintf "C11=%s｜C16=%s" eq11 eq16)
                Report.line output "关键尺寸" (sprintf "钢结构 D3×D4=%.0f×%.0fm｜保温 D3×D4=%.0f×%.0fm" (numOf steel "D3") (numOf steel "D4") (numOf insul "D3") (numOf insul "D4"))
                Should.equal true (eq11.Contains "3×2×13m" && not (eq11.Contains "-21468"))
                Should.equal true (eq16.Contains "10.109" && eq16.Contains "8.359")

                Report.conclusion output "通过：按 11.20 方案对齐 3×2m 截面、10.109/8.359m³ 催化剂、150℃、0.13% 含湿、20% 氨水；XLL 缓存正常，规格文本随连锁重算同步，逐格读回在案"
            finally
                (try
                    match bookOpt with
                    | Some b -> STA.run(fun () -> ExcelHost.BookIO.closeBook b)
                    | None -> ()
                 with _ -> ())
                (try
                    STA.run(fun () -> ExcelHost.Host.QuitWithoutSaving app)
                 with _ -> ())
                Process.kill (Process.waitGone "EXCEL" (Set.singleton pid) 10000)
                Report.line output "收尾 EXCEL" (sprintf "%A" (Set.toList (Process.ids "EXCEL")))
        }
