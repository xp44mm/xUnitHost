/// 饿汉式打开、懒汉式关闭的跨 Fact 范例：宿主按 PID 挂回，交接落盘，每个 Fact 一个决策单元。
///
/// 输入由环境变量给，不写死任何客户文件：
///   XUNITHOST_EXCEL_FILE  任意 .xlsx/.xls 源文件（程序复制到 %TEMP% 副本后再打开）
///   XUNITHOST_EXCEL_PID   可选；设置时借用现成 Excel，不设时自起一只
///
/// 四段依次单跑；没有「关本 / Quit / kill」收摊 Fact，完成后活现场与副本都留着。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open ExcelHost
open OsHost

module internal OnlyOpenHandoff =

    type State =
        { Pid: int
          StartedMs: int64
          Owned: bool
          Path: string
          AlertsBefore: bool }

    let private dir = Path.Combine(Path.GetTempPath(), "xUnitHost-ExcelOnlyOpen")
    let private statePath = Path.Combine(dir, "state.txt")

    let save (state: State) : unit =
        Directory.CreateDirectory dir |> ignore
        let text =
            [ sprintf "pid=%d" state.Pid
              sprintf "started=%d" state.StartedMs
              sprintf "owned=%b" state.Owned
              sprintf "alerts=%b" state.AlertsBefore
              sprintf "path=%s" state.Path ]
            |> String.concat "\r\n"
        File.WriteAllText(statePath, text + "\r\n", UTF8Encoding(true))

    let load () : State =
        if not (File.Exists statePath) then
            Assert.Skip "没有交接状态：先跑「1启动或挂回」"

        let kv =
            File.ReadAllLines statePath
            |> Array.choose (fun line ->
                match line.Split([| '=' |], 2) with
                | [| key; value |] -> Some(key, value)
                | _ -> None)
            |> dict

        { Pid = int kv.["pid"]
          StartedMs = int64 kv.["started"]
          Owned = bool.Parse kv.["owned"]
          AlertsBefore = bool.Parse kv.["alerts"]
          Path = kv.["path"] }

module internal ExcelOnlyOpen =

    let marker = "xUnitHost-only-open"

    let source () =
        match Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_FILE" with
        | null
        | "" -> ""
        | value -> value.Trim([| '"' |])

    let copyToTemp (source: string) : string =
        let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss-fff"
        let name = Path.GetFileNameWithoutExtension source
        let ext = Path.GetExtension source
        let dst = Path.Combine(Path.GetTempPath(), sprintf "ExcelOnlyOpen-%s-%s%s" name stamp ext)
        File.Copy(source, dst, true)
        dst

    let beginSession () : Task<ExcelTask.BatchSession> =
        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"
        match Int32.TryParse(defaultArg (Option.ofObj pidText) "") with
        | true, pid when pid > 0 ->
            ExcelTask.BeginBatchAsync(ExcelTask.BatchEntry.BorrowRunning(Some pid))
        | _ -> ExcelTask.BeginBatchAsync ExcelTask.BatchEntry.StartOwn

    let resume (state: OnlyOpenHandoff.State) : Task<ExcelTask.BatchSession> =
        ExcelTask.BeginBatchAsync(
            ExcelTask.BatchEntry.Resume(state.Pid, state.StartedMs, state.Owned, state.AlertsBefore)
        )

    let firstSheet (book: ExcelTask.BatchBook) : string =
        STA.run(fun () ->
            let sheet = book.Book.Worksheets.[1] :?> Microsoft.Office.Interop.Excel.Worksheet
            sheet.Name)

    let mkWrite sheet addr value : ExcelTask.WriteCommand =
        { Sheet = sheet
          Address = addr
          Value = value }

    let stateOfSession (session: ExcelTask.BatchSession) (path: string) : OnlyOpenHandoff.State =
        { Pid = session.Pid
          StartedMs = session.StartedMs
          Owned = session.Owned
          Path = path
          AlertsBefore = session.AlertsBefore }

    let nextStep (name: string) =
        sprintf "下一步：-method \"*%s*\"（另一次进程，凭交接文件续接）" name

type ExcelBatchTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``1启动或挂回``() : Task =
        task {
            Report.title output "准备段其一：启动或挂回 Excel，复制副本，交接落盘；不打开工作簿"
            let source = ExcelOnlyOpen.source ()

            if String.IsNullOrWhiteSpace source || not (File.Exists source) then
                Assert.Skip "没设有效的 XUNITHOST_EXCEL_FILE：给一份任意工作簿路径即可"

            let copy = ExcelOnlyOpen.copyToTemp source
            let! session = ExcelOnlyOpen.beginSession ()
            Report.line output "进入" (sprintf "%s PID=%d Started=%d Owned=%b" session.Entry session.Pid session.StartedMs session.Owned)

            OnlyOpenHandoff.save (ExcelOnlyOpen.stateOfSession session copy)

            Report.line output "源文件" source
            Report.line output "副本" copy
            Report.line output "交接文件" (Path.Combine(Path.GetTempPath(), "xUnitHost-ExcelOnlyOpen", "state.txt"))
            Report.line output "下一步" (ExcelOnlyOpen.nextStep "1b打开副本")
            Report.conclusion output "准备完成：Excel 实例就位、副本已复制，工作簿尚未打开"
        }

    [<GuardedFact>]
    member this.``1b打开副本``() : Task =
        task {
            Report.title output "准备段其二：按交接 PID 挂回 → 打开副本 → 交接落盘；打开单列，开完即返回"
            let state = OnlyOpenHandoff.load ()
            let! session = ExcelOnlyOpen.resume state
            Should.equal state.Pid session.Pid
            Should.equal state.StartedMs session.StartedMs

            let! book = ExcelTask.OpenBatchBookAsync session state.Path
            Report.line output "动作" (if book.OpenedByUs then "本次打开，已等到完成" else "已在现场，认领同一个本")
            Report.line output "副本" state.Path
            Report.line output "下一步" (ExcelOnlyOpen.nextStep "2批量写读")
            Report.conclusion output "准备完成：副本已在 Excel 里打开，本 Fact 到此结束，不接着写"
        }

    [<GuardedFact>]
    member this.``2批量写读 只改副本的一个格并读回``() : Task =
        task {
            Report.title output "操作段：按交接 PID 续接 → 写 A1 → 读回；不存盘、不关本、不退进程"
            let state = OnlyOpenHandoff.load ()
            let! session = ExcelOnlyOpen.resume state
            Should.equal state.Pid session.Pid
            Should.equal state.StartedMs session.StartedMs

            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path
            let sheet = ExcelOnlyOpen.firstSheet book
            let! receipts =
                ExcelTask.WriteCellsAsync book [ ExcelOnlyOpen.mkWrite sheet "A1" (box ExcelOnlyOpen.marker) ]

            Report.line output "工作表" sheet
            Report.line output "写回执" (sprintf "%d 条" receipts.Length)
            Should.equal 1 receipts.Length
            Should.equal ExcelOnlyOpen.marker receipts.Head.After

            let! reads = ExcelTask.ReadCellsAsync book [ sheet, "A1" ]
            Report.line output "读回" (sprintf "%s!%s=%s" sheet "A1" reads.Head.Value)
            Should.equal 1 reads.Length
            Should.equal ExcelOnlyOpen.marker reads.Head.Value

            Report.line output "下一步" (ExcelOnlyOpen.nextStep "3保存")
            Report.conclusion output "读写完成：改动只在内存，磁盘未动，工作簿仍开着"
        }

    [<GuardedFact>]
    member this.``3保存 副本落盘``() : Task =
        task {
            Report.title output "落盘段：保存副本 → 读回；饿汉式打开、懒汉式关闭，现场保留交差"
            let state = OnlyOpenHandoff.load ()
            let! session = ExcelOnlyOpen.resume state
            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path

            do! ExcelTask.SaveBatchBookAsync book
            let info = FileInfo state.Path
            info.Refresh()
            Report.line output "副本" state.Path
            Report.line output "字节" (string info.Length)
            Report.line output "保存时间" (info.LastWriteTime.ToString "yyyy-MM-dd HH:mm:ss")
            Should.equal true (info.Exists && info.Length > 0L)
            Report.conclusion output "完成：副本已落盘；Excel 实例、工作簿和交接状态都保留，不收摊"
        }
