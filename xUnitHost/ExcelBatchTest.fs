/// ExcelTask 批量基础操作的真机验证：按「建场 Fact → 读写 Fact → 收摊 Fact」拆开。
///   ① 自起 Excel / ② 借用别人已起的 Excel / ③ 别人已打开的文件
/// 每个 Fact 只是大模型和 Excel 的一次对话；交接靠 %TEMP% 状态文件（PID + 启动毫秒 + 归属 + 文件全名）。
/// 写操作只在 %TEMP% 副本上，真表只读复制；全程 Excel COM，不用 python。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost
open ExcelHost

module internal Handoff =

    type State =
        { Pid: int
          StartedMs: int64
          Owned: bool
          Mode: string
          Path: string }

    let pathOf (case: string) =
        Path.Combine(Path.GetTempPath(), sprintf "xh-batch-%s.handoff.txt" case)

    let save (case: string) (state: State) : unit =
        let text =
            [ sprintf "pid=%d" state.Pid
              sprintf "started=%d" state.StartedMs
              sprintf "owned=%b" state.Owned
              sprintf "mode=%s" state.Mode
              sprintf "path=%s" state.Path ]
            |> String.concat "\r\n"

        File.WriteAllText(pathOf case, text + "\r\n", UTF8Encoding(true))

    let load (case: string) : State =
        let path = pathOf case

        if not (File.Exists path) then
            Assert.Skip(sprintf "没有 %s 的交接状态：先跑对应的「启动」Fact" case)

        let kv =
            File.ReadAllLines path
            |> Array.choose (fun line ->
                match line.Split([| '=' |], 2) with
                | [| key; value |] -> Some(key, value)
                | _ -> None)
            |> dict

        { Pid = int kv.["pid"]
          StartedMs = int64 kv.["started"]
          Owned = bool.Parse kv.["owned"]
          Mode = kv.["mode"]
          Path = kv.["path"] }

    let clear (case: string) =
        (try File.Delete(pathOf case) with _ -> ())

module internal ExcelBatchProbe =

    let source = @"C:\崔胜利\群有\赛科化工SCR\赛科SCR计算书.xlsx"

    let copyToTemp (tag: string) : string =
        let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss-fff"
        let dst = Path.Combine(Path.GetTempPath(), sprintf "ExcelBatch-%s-%s.xlsx" tag stamp)
        File.Copy(source, dst, true)
        dst

    let beginOwn () = ExcelTask.BeginBatchAsync ExcelTask.BatchEntry.StartOwn
    let beginBorrow (pid: int) = ExcelTask.BeginBatchAsync (ExcelTask.BatchEntry.BorrowRunning(Some pid))

    let resume (state: Handoff.State) =
        ExcelTask.BeginBatchAsync (ExcelTask.BatchEntry.Resume(state.Pid, state.StartedMs, state.Owned))

    let stateOf (session: ExcelTask.BatchSession) (mode: string) (path: string) : Handoff.State =
        { Pid = session.Pid
          StartedMs = session.StartedMs
          Owned = session.Owned
          Mode = mode
          Path = path }

    let mkWrite sheet addr value : ExcelTask.WriteCommand =
        { Sheet = sheet
          Address = addr
          Value = value }

    let receiptsText (receipts: ExcelTask.WriteReceipt list) =
        receipts
        |> List.map(fun r -> sprintf "%s!%s %s→%s" r.Sheet r.Address r.Before r.After)
        |> String.concat " ; "

    let readsText (cells: ExcelTask.CellEntry list) =
        cells
        |> List.map(fun c -> sprintf "%s=%s" c.Address c.Value)
        |> String.concat " ; "

    let nextStep (methodName: string) =
        sprintf "下一步：-method \"*%s*\"（另一次 exe 运行，凭交接文件续接）" methodName

type ExcelBatchTest(output: ITestOutputHelper) =

    // ── 情况1：自己起 Excel ────────────────────────────────────────────────

    [<GuardedFact>]
    member this.``批量①启动 自起Excel并开副本``() : Task =
        task {
            Report.title output "情况1 建场：自起 Excel → 开副本 → 留下交接状态；不读写、不关本、不退进程"
            if not (File.Exists ExcelBatchProbe.source) then
                Assert.Skip("源表不在，跳过")

            let! session = ExcelBatchProbe.beginOwn ()
            Report.line output "进入" (sprintf "%s PID=%d Started=%d Owned=%b" session.Entry session.Pid session.StartedMs session.Owned)
            Should.equal true session.Owned

            let! xll = ExcelTask.EnsureXllAsync session
            Report.line output "XLL" (string xll)
            Should.equal true xll

            let copy = ExcelBatchProbe.copyToTemp "case1"
            let! book = ExcelTask.OpenBatchBookAsync session copy
            Report.line output "开本" (sprintf "%s OpenedByUs=%b" (Path.GetFileName copy) book.OpenedByUs)
            Should.equal true book.OpenedByUs

            let state = ExcelBatchProbe.stateOf session "①自起" copy
            Handoff.save "case1" state
            Report.line output "交接文件" (Handoff.pathOf "case1")
            Report.line output "下一步" (ExcelBatchProbe.nextStep "批量①操作")
            Report.conclusion output "建场完成：进程和文件都在场，本 Fact 没读写也没收摊"
        }

    [<GuardedFact>]
    member this.``批量①操作 在自起实例多轮读写``() : Task =
        task {
            Report.title output "情况1 干活：续接自起实例 → 多轮读写 → 不存盘、不关本、不碰进程"
            let state = Handoff.load "case1"
            let! session = ExcelBatchProbe.resume state
            Report.line output "续接" (sprintf "%s PID=%d Started=%d Owned=%b" session.Entry session.Pid session.StartedMs session.Owned)
            Should.equal state.Pid session.Pid

            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path
            Report.line output "认本" (sprintf "OpenedByUs=%b" book.OpenedByUs)
            Should.equal false book.OpenedByUs

            let! receipts =
                ExcelTask.WriteCellsAsync
                    book
                    [ ExcelBatchProbe.mkWrite "截面计算" "D7" (box 171.0)
                      ExcelBatchProbe.mkWrite "截面计算" "H2" (box "批量情况1") ]

            Report.line output "轮1 写回执" (ExcelBatchProbe.receiptsText receipts)
            Should.equal 2 receipts.Length

            let! reads = ExcelTask.ReadCellsAsync book [ "截面计算", "D7"; "截面计算", "H2" ]
            Report.line output "轮2 读回" (ExcelBatchProbe.readsText reads)
            Should.equal "171" reads.[0].Value
            Should.equal "批量情况1" reads.[1].Value

            Report.line output "下一步" (ExcelBatchProbe.nextStep "批量①收摊")
            Report.conclusion output "读写完成：改动只在内存，磁盘未动、工作簿还开着"
        }

    [<GuardedFact>]
    member this.``批量①收摊 存盘关本退出只结束自己``() : Task =
        task {
            Report.title output "情况1 收摊：存盘 → 关本 → 退出自起实例，只结束自己 PID"
            let state = Handoff.load "case1"
            let! session = ExcelBatchProbe.resume state
            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path

            do! ExcelTask.SaveBatchBookAsync book
            Report.line output "存盘" ((File.GetLastWriteTime state.Path).ToString())

            do! ExcelTask.CloseOpenedBookAsync session state.Path false
            Report.line output "关本" (Path.GetFileName state.Path)

            let! finish = ExcelTask.FinishBatchAsync session
            Report.line output "收尾" (sprintf "Quit=%b %s" finish.Quit finish.Note)
            Should.equal true finish.Quit
            Should.equal true (Process.ids "EXCEL" |> Set.contains state.Pid |> not)

            Handoff.clear "case1"
            do (try File.Delete state.Path with _ -> ())
            Report.conclusion output "收摊完成：自起 PID 已结束，副本存盘留档"
        }

    // ── 情况2：借用别人已起的 Excel ────────────────────────────────────────

    [<GuardedFact>]
    member this.``批量②启动 借用别人Excel并开副本``() : Task =
        task {
            Report.title output "情况2 建场：借用别人已起的 Excel → 开自己的副本 → 留下交接状态；不动对方"
            if not (File.Exists ExcelBatchProbe.source) then
                Assert.Skip("源表不在，跳过")

            let pidText = Environment.GetEnvironmentVariable "XUNITHOST_EXCEL_PID"
            let pid =
                if not (String.IsNullOrWhiteSpace pidText) then
                    int pidText
                else
                    match Process.ids "EXCEL" |> Set.toList with
                    | [ only ] -> only
                    | [] ->
                        Assert.Skip("没有正在运行的 Excel：情况2 要借用现成的一只")
                        0
                    | many ->
                        Assert.Skip(sprintf "有 %d 只 Excel，请设 XUNITHOST_EXCEL_PID 指明借用哪只" many.Length)
                        0

            let! session = ExcelBatchProbe.beginBorrow pid
            Report.line output "进入" (sprintf "%s PID=%d Started=%d Owned=%b" session.Entry session.Pid session.StartedMs session.Owned)
            Should.equal false session.Owned

            let! xll = ExcelTask.EnsureXllAsync session
            Report.line output "XLL" (string xll)
            Should.equal true xll

            let copy = ExcelBatchProbe.copyToTemp "case2"
            let! book = ExcelTask.OpenBatchBookAsync session copy
            Report.line output "开本" (sprintf "%s OpenedByUs=%b" (Path.GetFileName copy) book.OpenedByUs)
            Should.equal true book.OpenedByUs

            let state = ExcelBatchProbe.stateOf session "②借用" copy
            Handoff.save "case2" state
            Report.line output "交接文件" (Handoff.pathOf "case2")
            Report.line output "下一步" (ExcelBatchProbe.nextStep "批量②操作")
            Report.conclusion output "建场完成：借用别人的进程开着，只多了一本自己的副本"
        }

    [<GuardedFact>]
    member this.``批量②操作 借用实例里多轮读写``() : Task =
        task {
            Report.title output "情况2 干活：续接借用的实例 → 多轮读写 → 不存盘、不关本、不碰进程"
            let state = Handoff.load "case2"
            let! session = ExcelBatchProbe.resume state
            Report.line output "续接" (sprintf "%s PID=%d Started=%d Owned=%b" session.Entry session.Pid session.StartedMs session.Owned)
            Should.equal false session.Owned

            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path

            let! receipts =
                ExcelTask.WriteCellsAsync
                    book
                    [ ExcelBatchProbe.mkWrite "截面计算" "D7" (box 172.0)
                      ExcelBatchProbe.mkWrite "截面计算" "H2" (box "批量情况2") ]

            Report.line output "轮1 写回执" (ExcelBatchProbe.receiptsText receipts)
            Should.equal 2 receipts.Length

            let! reads = ExcelTask.ReadCellsAsync book [ "截面计算", "D7"; "截面计算", "H2" ]
            Report.line output "轮2 读回" (ExcelBatchProbe.readsText reads)
            Should.equal "172" reads.[0].Value
            Should.equal "批量情况2" reads.[1].Value

            Report.line output "下一步" (ExcelBatchProbe.nextStep "批量②收摊")
            Report.conclusion output "读写完成：只改自己那本副本，对方的工作簿和进程没动"
        }

    [<GuardedFact>]
    member this.``批量②收摊 存盘关本不动对方进程``() : Task =
        task {
            Report.title output "情况2 收摊：存盘 → 关自己的副本 → 借用的 Excel 原样留着"
            let state = Handoff.load "case2"
            let before = Process.ids "EXCEL"
            let! session = ExcelBatchProbe.resume state
            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path

            do! ExcelTask.SaveBatchBookAsync book
            Report.line output "存盘" ((File.GetLastWriteTime state.Path).ToString())

            do! ExcelTask.CloseOpenedBookAsync session state.Path false
            Report.line output "关本" (Path.GetFileName state.Path)

            let! finish = ExcelTask.FinishBatchAsync session
            Report.line output "收尾" (sprintf "Quit=%b %s" finish.Quit finish.Note)
            Should.equal false finish.Quit
            Should.equal before (Process.ids "EXCEL")

            Handoff.clear "case2"
            do (try File.Delete state.Path with _ -> ())
            Report.conclusion output "收摊完成：自己的副本存盘关掉，借用的进程一个字没动"
        }

    // ── 情况3：别人已打开文件（由建场 Fact 扮演别人） ────────────────────────

    [<GuardedFact>]
    member this.``批量③启动 以别人身份打开副本``() : Task =
        task {
            Report.title output "情况3 建场：另起一只 Excel 当别人并打开副本 → 留下交接状态；不读写"
            if not (File.Exists ExcelBatchProbe.source) then
                Assert.Skip("源表不在，跳过")

            let copy = ExcelBatchProbe.copyToTemp "case3"
            let! owner = ExcelBatchProbe.beginOwn ()
            let! opened = ExcelTask.OpenBatchBookAsync owner copy
            Report.line output "现场" (sprintf "别人 PID=%d Started=%d 已打开 %s" owner.Pid owner.StartedMs (Path.GetFileName copy))
            Should.equal true opened.OpenedByUs

            let state = ExcelBatchProbe.stateOf owner "③已打开" copy
            Handoff.save "case3" state
            Report.line output "交接文件" (Handoff.pathOf "case3")
            Report.line output "下一步" (ExcelBatchProbe.nextStep "批量③操作")
            Report.conclusion output "建场完成：别人那只 Excel 开着文件，我们只读写，不关本不退进程"
        }

    [<GuardedFact>]
    member this.``批量③操作 只读写别人已打开的本``() : Task =
        task {
            Report.title output "情况3 干活：续接到别人已打开的本 → 多轮读写 → 不关本、不退进程"
            let state = Handoff.load "case3"
            let! session = ExcelBatchProbe.resume state
            Report.line output "续接" (sprintf "%s PID=%d Started=%d Owned=%b" session.Entry session.Pid session.StartedMs session.Owned)

            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path
            Report.line output "认本" (sprintf "OpenedByUs=%b" book.OpenedByUs)
            Should.equal false book.OpenedByUs

            let! receipts =
                ExcelTask.WriteCellsAsync
                    book
                    [ ExcelBatchProbe.mkWrite "截面计算" "D7" (box 173.0)
                      ExcelBatchProbe.mkWrite "截面计算" "H2" (box "批量情况3") ]

            Report.line output "轮1 写回执" (ExcelBatchProbe.receiptsText receipts)
            Should.equal 2 receipts.Length

            let! reads = ExcelTask.ReadCellsAsync book [ "截面计算", "D7"; "截面计算", "H2" ]
            Report.line output "轮2 读回" (ExcelBatchProbe.readsText reads)
            Should.equal "173" reads.[0].Value
            Should.equal "批量情况3" reads.[1].Value

            // 守卫自检：试图按「自己开的本」去关，必须被拒（没有实际关掉任何东西）
            let! refused =
                task {
                    try
                        do! ExcelTask.CloseBatchBookAsync book true
                        return false
                    with _ ->
                        return true
                }

            Report.line output "关本被拒" (string refused)
            Should.equal true refused

            Report.line output "下一步" (ExcelBatchProbe.nextStep "批量③收摊")
            Report.conclusion output "读写完成：只动别人已打开的那本，关本守卫拦住了越界动作"
        }

    [<GuardedFact>]
    member this.``批量③收摊 存盘后由建场者退出``() : Task =
        task {
            Report.title output "情况3 收摊：先存自己的改动 → 由建场者关本退出；收摊前不碰本"
            let state = Handoff.load "case3"
            let! session = ExcelBatchProbe.resume state
            let! book = ExcelTask.FindOpenBatchBookAsync session state.Path

            do! ExcelTask.SaveBatchBookAsync book
            Report.line output "存盘" ((File.GetLastWriteTime state.Path).ToString())

            // 收摊：QuitWithoutSaving 会关掉全部工作簿；上面已存盘，丢不了东西
            let! finish = ExcelTask.FinishBatchAsync session
            Report.line output "收尾" (sprintf "Quit=%b %s" finish.Quit finish.Note)
            Should.equal true finish.Quit
            Should.equal true (Process.ids "EXCEL" |> Set.contains state.Pid |> not)

            Handoff.clear "case3"
            do (try File.Delete state.Path with _ -> ())
            Report.conclusion output "收摊完成：改动已落盘，建场者那份进程也退干净了"
        }
