/// 任务专用 Fact：设备清单仪表规格补齐（规格口径对齐 SNCR阀门采购清单-字段表）。
/// 1 挂回并打开；2 备份；3 写入并读回（不存盘）；4 保存；5 副本复核。
/// 打开、保存各自单列；读写段不兜底打开，没打开就由编排层补一次再重跑。
/// 工作簿路径由 XUNITHOST_EXCEL_FILE 覆盖；Excel PID 由 XUNITHOST_EXCEL_PID 指定（默认要求机器上恰好一只）。
namespace ExcelTest

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open ExcelHost
open OsHost

module internal DeviceSpec =

    let source () =
        match Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_FILE" with
        | null
        | "" -> @"C:\崔胜利\群有\林博士\设备清单.xlsx"
        | value -> value.Trim([| '"' |])

    let sheetName = "Sheet1"

    let addr col row = sprintf "%s%d" col row

    let pid () =
        match Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID" with
        | null
        | "" ->
            match Process.ids ExcelHost.Host.SelfImage |> Set.toList with
            | [ only ] -> only
            | [] -> failwith "没有正在运行的 Excel：本任务挂回已打开设备清单的那只，绝不新建"
            | many -> failwithf "机器上有 %d 只 Excel，请设置 XUNITHOST_EXCEL_PID 指明" many.Length
        | value -> int (value.Trim([| '"' |]))

    let backupPath (path: string) =
        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-devicespec")
        Directory.CreateDirectory dir |> ignore
        let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
        Path.Combine(dir, sprintf "%s[补规格前]%s.xlsx" (Path.GetFileNameWithoutExtension path) stamp)

    /// 待写单元格：行号 × 列 × 值。规格写法对齐参考表（量程，电源，输出，线制）。
    let writes: (int * string * obj) list =
        [ // 一 除盐水进水：气动开关阀
          5, "H", box "常闭型，带限位开关"
          // 二 氨气供给：气动开关阀 / 流量控制阀 / 流量变送器
          9, "H", box "常闭型，带限位开关"
          10, "H", box "直线行程，流量范围：0~650Nm3/h（量程待确认）"
          11, "E", box 80
          11, "F", box "SS304"
          11, "G", box 1
          11, "H", box "0~650Nm3/h（量程待确认），24VDC，4~20mA输出，二线制"
          // 三 冷却水：温度检测元件 ×2、温度指示报警 ×2
          14, "H", box "Pt100，A级，插入深度150mm，M27×2"
          15, "E", box 125
          15, "F", box "SS304"
          15, "G", box 1
          15, "H", box "0~100℃，HL报警，24VDC，4~20mA输出，二线制"
          17, "H", box "Pt100，A级，插入深度150mm，M27×2"
          18, "E", box 125
          18, "F", box "SS304"
          18, "G", box 1
          18, "H", box "0~100℃，HL报警，24VDC，4~20mA输出，二线制"
          // 四 氨水循环：泵参数补单位、压力表、流量控制阀、流量变送器
          24, "H", box "Q=4m3/h，H=32m"
          27, "E", box 15
          27, "F", box "SS304"
          27, "G", box 1
          27, "H", box "0-6barg,φ60mm，径向接口"
          29, "H", box "直线行程，流量范围：0~4m3/h"
          30, "E", box 25
          30, "F", box "SS304"
          30, "G", box 1
          30, "H", box "0~5m3/h，24VDC，4~20mA输出，二线制"
          // 五 氨水冷凝管：温度指示、温度变送器、密度报警、密度变送器
          32, "H", box "双金属温度计，0~100℃，φ100mm，万向型"
          33, "H", box "0~100℃，24VDC，4~20mA输出，二线制"
          34, "H", box "0~1.100g/cm3（0~30%），HL报警，24VDC，4~20mA输出，二线制"
          35, "H", box "0~1.100g/cm3（0~30%），24VDC，4~20mA输出，二线制"
          // 六 氨水罐：液位变送器 ×2、液位指示控制报警、分析指示控制报警
          37, "F", box "SS304"
          37, "H", box "0~4.5m，24VDC，4~20mA输出，二线制"
          38, "F", box "SS304"
          38, "H", box "0~4.5m，HL报警，24VDC，4~20mA输出，二线制"
          39, "F", box "SS304"
          39, "H", box "0~4.5m，24VDC，4~20mA输出，二线制"
          40, "H", box "NH3 0~250ppm，HL报警，24VDC，4~20mA输出，二线制"
          // 七 氨水排出：材料代码归一、泵补单位、压力表、止回阀
          42, "F", box "SS304"
          43, "F", box "SS304"
          44, "F", box "SS304"
          45, "F", box "SS304"
          45, "H", box "Q=2.5m3/h，H=50m"
          46, "F", box "SS304"
          46, "H", box "0-10barg,φ60mm，径向接口"
          47, "F", box "SS304"
          47, "H", box "旋启式"
          48, "F", box "SS304"
          49, "F", box "SS304" ]

type DeviceSpecTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``1设备规格 挂回并打开设备清单``() : Task =
        task {
            Report.title output "准备段：挂回已打开的设备清单，没开才 Open；打开单列，开完即返回"
            let path = DeviceSpec.source ()
            let! session = ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some(DeviceSpec.pid ())))
            let! book = ExcelTask.OpenBatchBookAsync session path
            Report.line output "现场" (sprintf "PID=%d 入口=%s" session.Pid session.Entry)
            Report.line output "文件" path
            Report.line output "动作" (if book.OpenedByUs then "本次打开，已等到完成" else "已在现场，认领同一个本")
            Report.line output "下一步" "-method \"*2设备规格 备份*\""
            Report.conclusion output "准备完成：设备清单已在 Excel 里打开，本 Fact 到此结束，不接着写"
        }

    [<GuardedFact>]
    member this.``2设备规格 备份``() : Task =
        task {
            Report.title output "备份段：写用户真文件之前先复制一份到 %TEMP%"
            let path = DeviceSpec.source ()

            if not (File.Exists path) then
                Assert.Skip("找不到设备清单：" + path)

            let backup = DeviceSpec.backupPath path
            File.Copy(path, backup, true)
            Report.line output "源" path
            Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
            Report.line output "下一步" "-method \"*3设备规格 写入并读回*\""
            Report.conclusion output "通过：备份已落盘，回退靠它"
        }

    [<GuardedFact>]
    member this.``3设备规格 写入并读回``() : Task =
        task {
            Report.title output "操作段：挂回已打开的设备清单 → 逐格写入 → 读回核对；不存盘"
            let path = DeviceSpec.source ()
            let! session = ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some(DeviceSpec.pid ())))
            Report.line output "现场" (sprintf "PID=%d 入口=%s" session.Pid session.Entry)
            let! book = ExcelTask.FindOpenBatchBookAsync session path

            let targets =
                DeviceSpec.writes |> List.map (fun (row, col, _) -> (DeviceSpec.sheetName, DeviceSpec.addr col row))

            let! cells = ExcelTask.ReadCellsAsync book targets
            let before = cells |> List.map (fun c -> (c.Address), c.Value) |> Map.ofList

            let cmds: ExcelTask.WriteCommand list =
                DeviceSpec.writes
                |> List.map (fun (row, col, value) ->
                    { Sheet = DeviceSpec.sheetName
                      Address = DeviceSpec.addr col row
                      Value = value })

            Report.line output "写命令" (string cmds.Length)
            let! receipts = ExcelTask.WriteCellsAsync book cmds
            let problems = ResizeArray<string>()

            for receipt in receipts do
                let want = string receipt.After
                let was = match Map.tryFind receipt.Address before with Some v -> v | None -> ""
                let desired =
                    DeviceSpec.writes
                    |> List.pick (fun (row, col, value) ->
                        if DeviceSpec.addr col row = receipt.Address then Some(string value) else None)

                Report.line2 output receipt.Address (sprintf "[%s]" was) (sprintf "→ [%s]" receipt.After)

                if want <> desired then
                    problems.Add(sprintf "%s 写回不符 期望[%s] 实得[%s]" receipt.Address desired want)

            if problems.Count > 0 then
                failwithf "写回校验未通过，未存盘：%s" (String.concat " | " problems)

            Report.line output "读写格数" (string receipts.Length)
            Report.line output "下一步" "-method \"*4设备规格 保存*\"（确认对照表无误后再跑）"
            Report.conclusion output (sprintf "完成：%d 格已写入并在内存读回一致；尚未保存，现场保留" receipts.Length)
        }

    [<GuardedFact>]
    member this.``4设备规格 保存``() : Task =
        task {
            Report.title output "落盘段：单独保存设备清单 → 报告真实落盘值"
            let path = DeviceSpec.source ()
            let! session = ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some(DeviceSpec.pid ())))
            let! book = ExcelTask.FindOpenBatchBookAsync session path
            do! ExcelTask.SaveBatchBookAsync book

            let info = FileInfo path
            info.Refresh()
            Report.line output "存盘" path
            Report.line output "字节" (string info.Length)
            Report.line output "保存时刻" (info.LastWriteTime.ToString "yyyy-MM-dd HH:mm:ss")
            Report.line output "下一步" "-method \"*5设备规格 副本复核*\""
            Report.conclusion output "完成：设备清单已保存；Excel 实例与工作簿保留，不收摊"
        }

    [<GuardedFact>]
    member this.``5设备规格 副本复核``() : Task =
        task {
            Report.title output "复核段：复制到临时副本后只读重开，逐格核对落盘结果"
            let source = DeviceSpec.source ()

            let copy =
                Path.Combine(
                    Path.GetTempPath(),
                    sprintf "xUnitHost-devicespec-check-%s.xlsx" (DateTime.Now.ToString "yyyyMMdd-HHmmss")
                )

            File.Copy(source, copy, true)
            let! snap = ExcelTask.ReadBookAsync copy
            let map = snap.Cells |> List.map (fun c -> c.Address, c.Value) |> Map.ofList
            let failures = ResizeArray<string>()

            for (row, col, value) in DeviceSpec.writes do
                let address = DeviceSpec.addr col row
                let want = string value
                let got = match Map.tryFind address map with Some v -> v | None -> ""

                if got <> want then
                    failures.Add(sprintf "%s 期望[%s] 实得[%s]" address want got)

            Report.line output "核对格数" (string DeviceSpec.writes.Length)
            Report.line output "不合格" (string failures.Count)

            for f in failures do
                Report.line output "FAIL" f

            if failures.Count > 0 then
                failwithf "落盘复核未通过：%s" (String.concat " | " failures)

            Report.conclusion output "通过：磁盘文件已按口径落盘"
        }
