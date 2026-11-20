/// ExcelHost.ExcelTask 常用工具的端到端验证：
///   工具2 ReadBookAsync         —— 读整个 xlsx → 结构化快照
///   工具4 BatchWriteAndReadAsync —— 批量写（副本）→ Save → 读回
///   工具3 RestoreExcelAsync      —— 恢复 Excel（关全部 + 重起 + XLL/VSTO 自检）
/// 全程 Excel COM，不用 python，不碰真表（写操作只在临时副本上）。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

module internal ExcelToolsProbe =

    let target = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    let copyToTemp () =
        let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss-fff"
        let dst = Path.Combine(Path.GetTempPath(), sprintf "ExcelTask工具验证-%s.xlsx" stamp)
        File.Copy(target, dst, true)
        dst

type ExcelToolsTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``工具2 读取整个xlsx生成结构化快照``() : Task =
        task {
            Report.title output "ReadBookAsync：读整本 xlsx → 快照（含公式原文、错误值转文本）"
            let! snap = ExcelHost.ExcelTask.ReadBookAsync ExcelToolsProbe.target

            Report.line output "工作表" (String.concat " / " snap.Sheets)
            Report.line output "非空格子" (string snap.Cells.Length)

            // COM 的 Formula2 显示裸名（perimeter/area），_xll. 只是磁盘 XML 存储前缀
            let xllCells = snap.Cells |> List.filter(fun c -> c.HasFormula && (c.Formula.Contains "perimeter" || c.Formula.Contains "area("))
            Report.line output "XLL函数公式格" (sprintf "%d 个，样例 %s" xllCells.Length (match xllCells with h :: _ -> sprintf "%s!%s %s" h.Sheet h.Address h.Formula | [] -> "无"))
            let preview = snap.ToText()
            Report.line output "文本预览" (preview.Substring(0, min 400 preview.Length).Replace("\r", "").Replace("\n", " ⏎ "))

            Should.equal true (snap.Sheets.Length >= 5)
            Should.equal true (snap.Cells.Length > 100)
            Should.equal true (xllCells.Length > 0)
            Should.equal true (snap.Cells |> List.exists(fun c -> c.Sheet = "保温" && c.Address = "D6" && c.HasFormula))
            Report.conclusion output (sprintf "通过：%d 表 / %d 格 / %d 个 XLL 函数公式格" snap.Sheets.Length snap.Cells.Length xllCells.Length)
        }

    [<GuardedFact>]
    member this.``工具4 批量写副本后读回``() : Task =
        task {
            Report.title output "BatchWriteAndReadAsync：副本上批量写 → Save → 读回（不碰真表）"
            let! app = ExcelHost.ExcelTask.GetOrCreateApplicationAsync ()
            let xllOk = OsHost.STA.run(fun () -> string (app.Evaluate("area(2,3)"))).Trim() = "6"
            Report.line output "XLL 自检" (string xllOk)
            Should.equal true xllOk

            let copy = ExcelToolsProbe.copyToTemp ()
            Report.line output "副本" copy

            let mkWrite sheet addr value : ExcelHost.ExcelTask.WriteCommand =
                { Sheet = sheet
                  Address = addr
                  Value = value }

            let writes =
                [ mkWrite "截面计算" "D7" (box 175.0)
                  mkWrite "截面计算" "H2" (box "工具验证标记") ]

            try
                let! result = ExcelHost.ExcelTask.BatchWriteAndReadAsync copy writes
                Report.line output "备份" result.Backup
                Report.line output "回执" (result.Receipts |> List.map(fun r -> sprintf "%s!%s %s→%s" r.Sheet r.Address r.Before r.After) |> String.concat " ; ")

                let d7 = result.Snapshot.Cells |> List.tryFind(fun c -> c.Sheet = "截面计算" && c.Address = "D7")
                Report.line output "读回 D7" (match d7 with Some c -> c.Value | None -> "缺失")

                Should.equal true (File.Exists result.Backup)
                Should.equal 2 result.Receipts.Length
                Should.equal true (result.Receipts |> List.exists(fun r -> r.Address = "D7" && r.After = "175"))
                Should.equal true (result.Snapshot.Cells |> List.exists(fun c -> c.Sheet = "截面计算" && c.Address = "D7" && c.Value = "175"))

                Report.conclusion output "通过：批量写 → Save → 读回全链，XLL 自检通过，备份留痕"
            finally
                (try File.Delete copy with _ -> ())
        }

    [<GuardedFact>]
    member this.``工具3 恢复Excel确保XLL与VSTO加载``() : Task =
        task {
            Report.title output "RestoreExcelAsync：关全部 Excel → 正常重起 → XLL/VSTO 自检"
            Report.line output "⚠ 影响" "会关闭当前所有 Excel（丢弃未保存改动），仅在此工具验证单独运行时使用"
            let! result = ExcelHost.ExcelTask.RestoreExcelAsync ()

            Report.line output "关闭的 PID" (result.ClosedPids |> List.map string |> String.concat ", ")
            Report.line output "新实例 PID" (string result.Pid)
            Report.line output "XLL" (string result.XllOk)
            Report.line output "VSTO" (string result.VstoConnected)
            Report.line output "详情" result.Detail

            Should.equal true (result.Pid > 0)
            Should.equal true result.XllOk
            Should.equal true result.VstoConnected
            Report.conclusion output "通过：恢复后 area(2,3)=6 且 ExcelVSTO Connect=true"
        }
