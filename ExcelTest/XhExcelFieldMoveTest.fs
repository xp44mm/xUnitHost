/// 任务专用 Fact：字段表「带限位开关 → 规格」「镀锌钢 → 材料」整理。
/// 1 只读清点；2 挂回并打开字段表；3 备份；4 写入并读回；5 保存；6 独立重开副本复核。
/// 打开、保存各自单列；读写段不兜底打开，没打开就由编排层补一次再重跑。
/// 工作簿路径可由 XUNITHOST_EXCEL_FILE 覆盖；Excel PID 由 XUNITHOST_EXCEL_PID 指定（默认要求机器上恰好一只）。
namespace ExcelTest

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open ExcelHost
open OsHost

module internal XhExcelFieldMove =

    let source () =
        match Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_FILE" with
        | null
        | "" -> @"C:\崔胜利\群有\中源化学\SNCR阀门采购清单-字段表.xlsx"
        | value -> value.Trim([| '"' |])

    /// 带限位开关：误放在备注(M)，要移到规格(L)
    let limitRows = [ 6; 24; 36; 37; 39; 41; 50; 51; 53; 55; 155 ]

    /// 镀锌钢：误放在规格(L)，要移到材料(H)
    let zincRows = [ 32; 33 ] @ [ 162 .. 167 ] @ [ 170 .. 184 ]

    let sheetName = "氨区"
    let addr col row = sprintf "%s%d" col row

    let pid () =
        match Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID" with
        | null
        | "" ->
            match Process.ids ExcelHost.Host.SelfImage |> Set.toList with
            | [ only ] -> only
            | [] -> failwith "没有正在运行的 Excel：本任务挂回已打开字段表的那只，绝不新建"
            | many -> failwithf "机器上有 %d 只 Excel，请设置 XUNITHOST_EXCEL_PID 指明" many.Length
        | value -> int (value.Trim([| '"' |]))

    let cellMap (cells: ExcelTask.CellEntry list) =
        cells |> List.map (fun c -> (c.Sheet, c.Address), c) |> Map.ofList

    let valueOf (map: Map<string * string, ExcelTask.CellEntry>) col row =
        match Map.tryFind (sheetName, addr col row) map with
        | Some c -> c.Value
        | None -> ""
    let textOf (map: Map<string * string, string>) col row =
        match Map.tryFind (sheetName, addr col row) map with
        | Some v -> v
        | None -> ""

    let backupPath (path: string) =
        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-fieldmove")
        Directory.CreateDirectory dir |> ignore
        let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
        Path.Combine(dir, sprintf "%s[字段移动前]%s.xlsx" (Path.GetFileNameWithoutExtension path) stamp)

    /// 规格里去掉「镀锌钢」后剩下的文字：兼容全角/半角逗号
    let stripZinc (text: string) =
        text.Replace("镀锌钢", "").Trim().TrimEnd([| '，'; ',' |]).Trim()

type XhExcelFieldMoveTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``1字段移动 只读清点目标单元格``() : Task =
        task {
            Report.title output "只读清点：确认待迁移的两列单元格现状，不改动文件"
            let! snap = ExcelTask.ReadBookAsync(XhExcelFieldMove.source ())
            let map =
                snap.Cells
                |> List.map (fun c -> (c.Sheet, c.Address), c.Value)
                |> Map.ofList

            Report.line output "文件" snap.Path
            Report.line output "工作表" (String.concat ";" snap.Sheets)
            Report.line output "非空格数" (string snap.Cells.Length)

            Report.line output "带限位开关待移" (string XhExcelFieldMove.limitRows.Length)

            for r in XhExcelFieldMove.limitRows do
                Report.line output (XhExcelFieldMove.addr "M" r) (XhExcelFieldMove.textOf map "M" r)
                Report.line output (XhExcelFieldMove.addr "L" r) (XhExcelFieldMove.textOf map "L" r)

            Report.line output "镀锌钢待移" (string XhExcelFieldMove.zincRows.Length)

            for r in XhExcelFieldMove.zincRows do
                Report.line output (XhExcelFieldMove.addr "L" r) (XhExcelFieldMove.textOf map "L" r)
                Report.line output (XhExcelFieldMove.addr "H" r) (XhExcelFieldMove.textOf map "H" r)

            Report.conclusion output "只读完成：未写入、未存盘"
        }

    [<GuardedFact>]
    member this.``2字段移动 挂回并打开字段表``() : Task =
        task {
            Report.title output "准备段：挂回已打开的字段表，没开才 Open；打开单列，开完即返回"
            let path = XhExcelFieldMove.source ()
            let! session = ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some(XhExcelFieldMove.pid ())))
            let! book = ExcelTask.OpenBatchBookAsync session path
            Report.line output "现场" (sprintf "PID=%d 入口=%s" session.Pid session.Entry)
            Report.line output "文件" path
            Report.line output "动作" (if book.OpenedByUs then "本次打开，已等到完成" else "已在现场，认领同一个本")
            Report.line output "下一步" "-method \"*3字段移动 备份*\""
            Report.conclusion output "准备完成：字段表已在 Excel 里打开，本 Fact 到此结束，不接着写"
        }

    [<GuardedFact>]
    member this.``3字段移动 备份``() : Task =
        task {
            Report.title output "备份段：写用户真文件之前先复制一份"
            let path = XhExcelFieldMove.source ()

            if not (File.Exists path) then
                Assert.Skip("找不到字段表：" + path)

            let backup = XhExcelFieldMove.backupPath path
            File.Copy(path, backup, true)
            Report.line output "源" path
            Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
            Report.line output "下一步" "-method \"*4字段移动 写入并读回*\""
            Report.conclusion output "通过：备份已落盘，回退靠它"
        }

    [<GuardedFact>]
    member this.``4字段移动 写入并读回``() : Task =
        task {
            Report.title output "操作段：挂回已打开的字段表 → 逐格读写 → 读回核对；不存盘"
            let path = XhExcelFieldMove.source ()
            let! session = ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some(XhExcelFieldMove.pid ())))
            Report.line output "现场" (sprintf "PID=%d 入口=%s" session.Pid session.Entry)
            let! book = ExcelTask.FindOpenBatchBookAsync session path

            let targets =
                [ for r in XhExcelFieldMove.limitRows do
                    yield (XhExcelFieldMove.sheetName, XhExcelFieldMove.addr "M" r)
                    yield (XhExcelFieldMove.sheetName, XhExcelFieldMove.addr "L" r) ]
                @ [ for r in XhExcelFieldMove.zincRows do
                        yield (XhExcelFieldMove.sheetName, XhExcelFieldMove.addr "L" r)
                        yield (XhExcelFieldMove.sheetName, XhExcelFieldMove.addr "H" r) ]

            let! cells = ExcelTask.ReadCellsAsync book targets
            let before: Map<string * string, ExcelTask.CellEntry> = XhExcelFieldMove.cellMap cells
            let problems = ResizeArray<string>()

            for r in XhExcelFieldMove.limitRows do
                let m = XhExcelFieldMove.valueOf before "M" r
                let l = XhExcelFieldMove.valueOf before "L" r

                if m <> "带限位开关" then
                    problems.Add(sprintf "M%d 期望[带限位开关] 实得[%s]" r m)

                if l <> "" && l <> "常闭型" then
                    problems.Add(sprintf "L%d 规格现值不在预期内[%s]" r l)

            for r in XhExcelFieldMove.zincRows do
                let l = XhExcelFieldMove.valueOf before "L" r
                let h = XhExcelFieldMove.valueOf before "H" r

                if not (l.Contains "镀锌钢") then
                    problems.Add(sprintf "L%d 未含镀锌钢[%s]" r l)

                if h <> "" then
                    problems.Add(sprintf "H%d 材料非空，拒绝覆盖[%s]" r h)

            if problems.Count > 0 then
                failwithf "写入前校验未通过：%s" (String.concat " | " problems)

            let writes = ResizeArray<ExcelTask.WriteCommand>()

            for r in XhExcelFieldMove.limitRows do
                let l = XhExcelFieldMove.valueOf before "L" r
                let merged =
                    if String.IsNullOrWhiteSpace l then "带限位开关" else l.Trim() + "，" + "带限位开关"

                writes.Add
                    { Sheet = XhExcelFieldMove.sheetName
                      Address = XhExcelFieldMove.addr "L" r
                      Value = box merged }

                writes.Add
                    { Sheet = XhExcelFieldMove.sheetName
                      Address = XhExcelFieldMove.addr "M" r
                      Value = box "" }

            for r in XhExcelFieldMove.zincRows do
                let rest = XhExcelFieldMove.stripZinc (XhExcelFieldMove.valueOf before "L" r)

                writes.Add
                    { Sheet = XhExcelFieldMove.sheetName
                      Address = XhExcelFieldMove.addr "L" r
                      Value = box rest }

                writes.Add
                    { Sheet = XhExcelFieldMove.sheetName
                      Address = XhExcelFieldMove.addr "H" r
                      Value = box "镀锌钢" }

            Report.line output "写命令" (string writes.Count)
            let! receipts = ExcelTask.WriteCellsAsync book (List.ofSeq writes)

            let expected =
                writes |> Seq.map (fun w -> (w.Sheet, w.Address), string w.Value) |> Map.ofSeq

            for receipt in receipts do
                let want = expected.[(receipt.Sheet, receipt.Address)]
                Report.line2 output receipt.Address receipt.Before (sprintf "%s → 期望[%s]" receipt.After want)

                if receipt.After <> want then
                    problems.Add(sprintf "%s 写回不符 期望[%s] 实得[%s]" receipt.Address want receipt.After)

            if problems.Count > 0 then
                failwithf "写回校验未通过，未存盘：%s" (String.concat " | " problems)

            Report.line output "读写格数" (string receipts.Length)
            Report.line output "下一步" "-method \"*5字段移动 保存*\""
            Report.conclusion output "完成：带限位开关已入规格、镀锌钢已入材料，原格清空；改动只在内存，尚未保存"
        }

    [<GuardedFact>]
    member this.``5字段移动 保存``() : Task =
        task {
            Report.title output "落盘段：单独保存字段表 → 报告真实落盘值"
            let path = XhExcelFieldMove.source ()
            let! session = ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some(XhExcelFieldMove.pid ())))
            let! book = ExcelTask.FindOpenBatchBookAsync session path
            do! ExcelTask.SaveBatchBookAsync book

            let info = FileInfo path
            info.Refresh()
            Report.line output "存盘" path
            Report.line output "字节" (string info.Length)
            Report.line output "保存时刻" (info.LastWriteTime.ToString "yyyy-MM-dd HH:mm:ss")
            Report.line output "下一步" "-method \"*6字段移动 独立重开副本复核*\""
            Report.conclusion output "完成：字段表已保存；Excel 实例与工作簿保留，不收摊"
        }

    [<GuardedFact>]
    member this.``6字段移动 独立重开副本复核``() : Task =
        task {
            Report.title output "复核段：复制到临时副本后只读重开，逐格核对落盘结果"
            let source = XhExcelFieldMove.source ()
            let copy =
                Path.Combine(
                    Path.GetTempPath(),
                    sprintf "xUnitHost-fieldmove-check-%s.xlsx" (DateTime.Now.ToString "yyyyMMdd-HHmmss")
                )

            File.Copy(source, copy, true)
            let! snap = ExcelTask.ReadBookAsync copy
            let map =
                snap.Cells
                |> List.map (fun c -> (c.Sheet, c.Address), c.Value)
                |> Map.ofList

            let value col row = XhExcelFieldMove.textOf map col row
            let failures = ResizeArray<string>()

            for r in XhExcelFieldMove.limitRows do
                let l = value "L" r
                let m = value "M" r
                let want = if r = 6 || r = 24 then "带限位开关" else "常闭型，带限位开关"

                if l <> want then
                    failures.Add(sprintf "L%d 期望[%s] 实得[%s]" r want l)

                if m <> "" then
                    failures.Add(sprintf "M%d 期望空 实得[%s]" r m)

            for r in XhExcelFieldMove.zincRows do
                let l = value "L" r
                let h = value "H" r
                let want =
                    if r = 170 then "旋启式"
                    elif r >= 171 then "可调范围：0-4barg"
                    else ""

                if h <> "镀锌钢" then
                    failures.Add(sprintf "H%d 期望[镀锌钢] 实得[%s]" r h)

                if l <> want then
                    failures.Add(sprintf "L%d 期望[%s] 实得[%s]" r want l)

            Report.line2 output "核对" "带限位开关" (string XhExcelFieldMove.limitRows.Length)
            Report.line2 output "核对" "镀锌钢" (string XhExcelFieldMove.zincRows.Length)
            Report.line output "不合格" (string failures.Count)

            for f in failures do
                Report.line output "FAIL" f

            if failures.Count > 0 then
                failwithf "落盘复核未通过：%s" (String.concat " | " failures)

            Report.conclusion output "通过：磁盘文件已按口径落盘，源列已清空"
        }
