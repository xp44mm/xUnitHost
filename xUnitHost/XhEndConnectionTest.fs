/// 氨区规格列拆出 EndConnection（连接形式）字段。
/// Fact 分步：0 探查现场 → 1 备份 → 2 插列填充 → 3 保存 → 4 外部落盘复核（脚本）。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open ExcelHost
open OsHost
open Microsoft.Office.Interop.Excel

module internal EndConnRule =

    /// 匹配顺序：长词在前。值按用户口径统一为“XX连接”。
    let private pairs =
        [ "国标FF法兰", "法兰连接"
          "DP型快接", "快接连接"
          "NPT外螺纹", "螺纹连接"
          "内螺纹", "螺纹连接"
          "外螺纹", "螺纹连接"
          "NPT", "螺纹连接"
          "法兰", "法兰连接"
          "快接", "快接连接" ]

    let split (text: string) : string * string =
        if String.IsNullOrWhiteSpace text then
            "", ""
        else
            let hits =
                pairs
                |> List.choose (fun (word, kind) -> if text.Contains word then Some(word, kind) else None)

            match hits with
            | [] -> "", text
            | _ ->
                let kind = hits.Head |> snd
                let mutable rest = text
                for word, _ in hits do
                    rest <- rest.Replace(word, "")

                let joined = Regex.Replace(rest, "[，,]{2,}", fun m -> string m.Value.[0])
                kind, joined.Trim([| ' '; '，'; ','; ';'; '；' |])

module internal EcHandoff =

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string }

    let dir () = Path.Combine(Path.GetTempPath(), "xUnitHost-endconn")
    let statePath () = Path.Combine(dir (), "state.txt")
    let changesPath () = Path.Combine(dir (), "changes.txt")

    let save (state: State) =
        Directory.CreateDirectory(dir ()) |> ignore

        [ sprintf "PID=%d" state.Pid
          sprintf "TARGET=%s" state.Target
          sprintf "BACKUP=%s" state.Backup
          sprintf "STAMP=%s" state.Stamp ]
        |> fun lines -> String.concat "\r\n" lines + "\r\n"
        |> fun text -> File.WriteAllText(statePath (), text, UTF8Encoding(true))

    let load () : State =
        if not (File.Exists(statePath ())) then
            failwithf "没有交接状态 %s：先跑 EC1备份" (statePath ())

        let kv =
            File.ReadAllLines(statePath ())
            |> Array.choose (fun line ->
                match line.Split([| '=' |], 2) with
                | [| key; value |] -> Some(key, value)
                | _ -> None)
            |> dict

        { Pid = int kv.["PID"]
          Target = kv.["TARGET"]
          Backup = kv.["BACKUP"]
          Stamp = kv.["STAMP"] }

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | value -> value.Trim([| '"' |])

    let findBook (app: Application) (path: string) : Workbook =
        let same (a: string) (b: string) =
            String.Equals(a.Replace('/', '\\'), b.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase)

        let mutable found = null: Workbook

        for i in 1 .. app.Workbooks.Count do
            let wb = app.Workbooks.Item(i)
            if same wb.FullName path then found <- wb

        if isNull found then
            failwithf "目标工作簿没在 Excel 里打开：%s（读写段不兜底打开）" path

        found

    let cellText (sh: Worksheet) (row: int) (col: int) =
        let v = (sh.Cells.Item(row, col) :?> Range).Value2
        if isNull v then "" else string v

    let writeCell (sh: Worksheet) (row: int) (col: int) (value: string) =
        let cell = sh.Cells.Item(row, col) :?> Range
        cell.Value2 <- (if String.IsNullOrEmpty value then null else box value)

type XhEndConnectionTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``EC0探查 挂回现场列出工作簿与选中区域``() : Task =
        task {
            Report.title output "只读探查：挂回现有 Excel，列出工作簿、活动表、选中区域、表头与规格样本"
            let pidText = EcHandoff.env "XUNITHOST_EXCEL_PID"

            if String.IsNullOrWhiteSpace pidText then
                Assert.Skip("没设 XUNITHOST_EXCEL_PID：需要挂回已打开目标文件的 Excel")

            let pid = int pidText
            let! app = ExcelTask.GetApplicationAsync pid

            let report =
                STA.run(fun () ->
                    let sb = StringBuilder()

                    sb.AppendLine(sprintf "PID=%d Version=%s" pid app.Version) |> ignore

                    for i in 1 .. app.Workbooks.Count do
                        let wb = app.Workbooks.Item(i)
                        sb.AppendLine(sprintf "BOOK %d Name=%s Saved=%b Full=%s" i wb.Name wb.Saved wb.FullName) |> ignore

                    let selText =
                        try
                            match app.Selection with
                            | :? Range as r -> sprintf "Range %s" (r.Address())
                            | :? Worksheet as sh -> sprintf "Worksheet %s" sh.Name
                            | other -> sprintf "Other %s" (other.GetType().Name)
                        with ex -> sprintf "ERR %s" ex.Message

                    sb.AppendLine(sprintf "SELECTION %s" selText) |> ignore

                    let active = try app.ActiveWorkbook with _ -> null

                    if not (isNull active) then
                        sb.AppendLine(sprintf "ACTIVE %s" active.Name) |> ignore

                        for i in 1 .. active.Worksheets.Count do
                            let sh = active.Worksheets.Item(i) :?> Worksheet
                            sb.AppendLine(sprintf "SHEET %d %s Used=%s" i sh.Name (sh.UsedRange.Address())) |> ignore

                        let sh = active.Worksheets.Item("氨区") :?> Worksheet

                        for r in 1 .. 12 do
                            let cells = [ for c in 1 .. 12 -> EcHandoff.cellText sh r c ]
                            sb.AppendLine(sprintf "ROW %d %s" r (String.concat "|" cells)) |> ignore

                    sb.ToString())

            Report.line output "现场" report
            Report.conclusion output "探查完成：未写任何单元格、未保存、未关闭"
        }

    [<GuardedFact>]
    member this.``EC1备份 复制原件并落盘交接状态``() : Task =
        task {
            Report.title output "备份段：复制原件到 %TEMP% → 落盘交接状态；不改 Excel 现场"
            let pidText = EcHandoff.env "XUNITHOST_EXCEL_PID"
            let target = EcHandoff.env "XUNITHOST_EXCEL_FILE"

            if String.IsNullOrWhiteSpace pidText || not (File.Exists target) then
                Assert.Skip("需要 XUNITHOST_EXCEL_PID 和有效的 XUNITHOST_EXCEL_FILE")

            let pid = int pidText
            let! app = ExcelTask.GetApplicationAsync pid
            let back = STA.run(fun () -> Host.pidOf app)
            Should.equal (Some pid) back

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            Directory.CreateDirectory(EcHandoff.dir ()) |> ignore
            let backup = Path.Combine(EcHandoff.dir (), sprintf "backup-%s.xlsx" stamp)
            File.Copy(target, backup, true)
            let state: EcHandoff.State = { Pid = pid; Target = target; Backup = backup; Stamp = stamp }
            EcHandoff.save state
            let info = FileInfo backup

            Report.line output "目标" target
            Report.line output "备份" backup
            Report.line output "备份字节" (string info.Length)
            Report.line output "交接" (EcHandoff.statePath ())
            Report.conclusion output "备份完成：原件未动，Excel 现场保留；下一步 -method \"*EC2插列*\""
        }

    [<GuardedFact>]
    member this.``EC2插列并拆分规格 逐行写回读回``() : Task =
        task {
            Report.title output "操作段：氨区 K 列前插 EndConnection → 拆分规格 → 读回断言；不存盘、不关本"
            let state = EcHandoff.load ()
            let! app = ExcelTask.GetApplicationAsync state.Pid

            let result =
                STA.run(fun () ->
                    let back = Host.pidOf app
                    if back <> Some state.Pid then failwithf "身份漂移：期望 PID %d，实得 %A" state.Pid back

                    let wb = EcHandoff.findBook app state.Target
                    let sh = wb.Worksheets.Item("氨区") :?> Worksheet

                    if EcHandoff.cellText sh 1 11 <> "规格" || EcHandoff.cellText sh 2 11 <> "Specification" then
                        failwithf "K 列不是规格列，拒绝插列：K1=%s K2=%s" (EcHandoff.cellText sh 1 11) (EcHandoff.cellText sh 2 11)

                    (sh.Columns.Item(11) :?> Range).Insert() |> ignore
                    EcHandoff.writeCell sh 1 11 "连接形式"
                    EcHandoff.writeCell sh 2 11 "EndConnection"

                    let used = sh.UsedRange
                    let lastRow = used.Row + used.Rows.Count - 1
                    let data = sh.Range(sprintf "A1:M%d" lastRow).Value2 :?> obj[,]
                    let changes = ResizeArray<int * string * string * string>()
                    let expected = ResizeArray<int * string * string>()

                    for r in 3 .. lastRow do
                        let raw = data.[r, 12]
                        let old = if isNull raw then "" else string raw
                        let kind, remain = EndConnRule.split old
                        EcHandoff.writeCell sh r 11 kind
                        EcHandoff.writeCell sh r 12 remain
                        changes.Add(r, old, kind, remain)
                        expected.Add(r, kind, remain)

                    let mutable bad = 0

                    for i in 0 .. expected.Count - 1 do
                        let r, expectKind, expectSpec = expected.[i]

                        if EcHandoff.cellText sh r 11 <> expectKind || EcHandoff.cellText sh r 12 <> expectSpec then
                            bad <- bad + 1

                    let lines =
                        changes
                        |> Seq.map (fun (r, old, kind, remain) -> sprintf "%d|%s|%s|%s" r old kind remain)
                        |> Seq.toList

                    File.WriteAllText(EcHandoff.changesPath (), String.concat "\r\n" lines + "\r\n", UTF8Encoding(true))

                    let kinds =
                        changes
                        |> Seq.filter (fun (_, _, kind, _) -> kind <> "")
                        |> Seq.countBy (fun (_, _, kind, _) -> kind)
                        |> Seq.map (fun (kind, n) -> sprintf "%s=%d" kind n)
                        |> String.concat " "

                    lastRow, changes.Count, bad, kinds, EcHandoff.cellText sh 1 11, EcHandoff.cellText sh 2 11)

            let lastRow, count, bad, kinds, h1, h2 = result
            Report.line output "末行" (string lastRow)
            Report.line output "处理行" (string count)
            Report.line output "提取分布" kinds
            Report.line output "逐格读回不一致" (string bad)
            Report.line output "新表头" (sprintf "%s / %s" h1 h2)
            Report.line output "明细" (EcHandoff.changesPath ())
            Should.equal 0 bad
            Should.equal "连接形式" h1
            Should.equal "EndConnection" h2
            Report.conclusion output "填充完成：改动只在内存，未存盘；下一步 -method \"*EC3保存*\""
        }

    [<GuardedFact>]
    member this.``EC3保存 原件落盘并读回确认``() : Task =
        task {
            Report.title output "落盘段：保存原件 → 读回确认；现场保留，不关本、不退进程"
            let state = EcHandoff.load ()
            let! app = ExcelTask.GetApplicationAsync state.Pid

            let saved =
                STA.runAsync(fun () ->
                    let back = Host.pidOf app
                    if back <> Some state.Pid then failwithf "身份漂移：期望 PID %d，实得 %A" state.Pid back

                    let wb = EcHandoff.findBook app state.Target
                    wb.Save()
                    let sh = wb.Worksheets.Item("氨区") :?> Worksheet
                    (wb.Saved, sh.UsedRange.Address(), EcHandoff.cellText sh 1 11, EcHandoff.cellText sh 2 11, EcHandoff.cellText sh 3 11, EcHandoff.cellText sh 3 12))

            let! r = saved
            let savedFlag, used, h1, h2, k3, l3 = r
            let info = FileInfo state.Target
            info.Refresh()

            Report.line output "文件" state.Target
            Report.line output "字节" (string info.Length)
            Report.line output "保存时间" (info.LastWriteTime.ToString "yyyy-MM-dd HH:mm:ss")
            Report.line output "Saved 标志" (string savedFlag)
            Report.line output "已用区域" used
            Report.line output "新表头" (sprintf "%s / %s" h1 h2)
            Report.line output "首行样例" (sprintf "K3=%s L3=%s" k3 l3)
            Should.equal true savedFlag
            Report.conclusion output "保存完成：原件已落盘且读回一致；Excel 现场、备份与交接状态都保留"
        }
