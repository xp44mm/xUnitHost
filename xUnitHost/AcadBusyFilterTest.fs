/// 消息过滤器探测：验证 OsHost.ComFilter 能不能把 RPC_E_CALL_REJECTED 自动吃掉。
///
/// OsHost.STA 那条自建线程启动时就会挂上过滤器（ComFilter.install）。这条 Fact 做的
/// 是把它摘掉 / 挂回来，做三组对照：
///   A 负载：LISP 自旋 3 秒期间读属性 —— 证明「对方有活干」不等于「对方会拒绝」
///   B 基线：Documents.Add 返回后立刻读属性（过滤器摘掉）—— 这才是真会甩 0x80010001 的窗口
///   C 过滤器：同一窗口、过滤器挂回 —— 看拒绝会不会被 COM 自动重试吃掉
///
/// 跑法：
///   XUNITHOST_ACAD_PID=12345 xUnitHost.exe -method "*消息过滤器*" -noColor -showLiveOutput
namespace XUnitHost

open System
open System.Diagnostics
open System.Threading
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open AutoCADHost
open OsHost

/// 库里的 `AutoCADHost.AutoCADTask` 与 `System.Threading.Tasks.Task` 同名，起个别名
module AutoCADTask = AutoCADHost.AutoCADTask

type AcadBusyFilterTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``AutoCAD 探测消息过滤器能否吃掉 COM 拒绝``() : Task = task {
        Report.title output "acad　探测：OsHost.ComFilter 能不能把 RPC_E_CALL_REJECTED 自动吃掉"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let! acad = AutoCADTask.GetApplicationAsync(int pidText)

        // 发 LISP 要有自己的文档：走库里的入口，Add 之后自带探活
        let! doc = AutoCADTask.addDrawingAsync 20000 acad
        Report.line output "现场" (sprintf "PID %s｜自己的新图 %s" pidText (STA.run(fun () -> doc.Name)))

        /// 读一个属性，把「成功 / 异常」压成一行
        let read (work: unit -> string) =
            let clock = Stopwatch.StartNew()

            let text =
                match (try
                           Ok(work ())
                       with ex ->
                           Error ex) with
                | Ok value -> sprintf "成功（%s）" value
                | Error ex -> sprintf "抛 %s（0x%08X）" ex.Message (uint32 ex.HResult)

            clock.ElapsedMilliseconds, text

        // 每次 Add 一份新文档，读它自己的 Name，然后登记待关
        let leftover = ResizeArray<IAcadDocument>()

        let addAndRead () =
            let fresh =
                Busy.retry 20000 (fun () -> STA.run(fun () -> acad.Documents.Add(Type.Missing) :> IAcadDocument))

            leftover.Add fresh
            read (fun () -> STA.run(fun () -> fresh.Name))

        try
            // ── A 负载：先摘掉过滤器，让 acad 在 LISP 里自旋 3 秒，这期间读属性
            //
            // 这一组用意是**否掉一个想当然**：别以为「acad 有活干」就会拒绝外部调用。
            // 用 MILLISECS 控时长，不靠循环次数猜机器快慢。
            STA.run(fun () -> ComFilter.uninstall ())

            let spin =
                "(progn (setq xb-k 0 xb-t0 (getvar \"MILLISECS\")) "
                + "(while (< (- (getvar \"MILLISECS\") xb-t0) 3000) (setq xb-k (1+ xb-k))) (princ))"

            Busy.retry 20000 (fun () -> STA.run(fun () -> acad.Documents.Count)) |> ignore
            STA.run(fun () -> doc.SendCommand(spin + "\n"))
            Thread.Sleep 500

            let msA, textA = read (fun () -> string (STA.run(fun () -> acad.Documents.Count)))
            Report.line output "负载" (sprintf "LISP 自旋中读属性 %dms ｜ %s" msA textA)

            // 自旋还剩 2 秒多，等它跑完再进下一组
            do! Task.Delay 3200

            // ── B 基线：Documents.Add 返回后立刻读属性，过滤器仍是摘掉状态
            //
            // Add 返回的那一刻 acad 还在给新文档做初始化，这一步是实测反复撞
            // RPC_E_CALL_REJECTED 的那一步（addDrawingAsync 里那句探活就是为它加的）。
            let msB, textB = addAndRead ()
            Report.line output "基线" (sprintf "摘掉过滤器：Add 后立刻读属性 %dms ｜ %s" msB textB)

            // 等这轮初始化彻底收尾，别让残余忙碌污染下一组
            do! Task.Delay 1500

            // ── C 过滤器：挂回过滤器，同一个窗口再来一次
            STA.run(fun () -> ComFilter.install ())

            let before = ComFilter.rejectedCount ()
            let msC, textC = addAndRead ()
            let eaten = ComFilter.rejectedCount () - before

            Report.line output "过滤器" (sprintf "挂上过滤器：Add 后立刻读属性 %dms ｜ %s" msC textC)
            Report.line output "记账" (sprintf "这一组 RetryRejectedCall 被叫 %d 次（最近一次等 %dms）" eaten (ComFilter.lastWait ()))

            // 三组数据一起下结论，不预设哪一组该成
            let rejected = textB.Contains "0x80010001" || textB.Contains "0x8001010A"

            if eaten > 0 && textC.StartsWith "成功" then
                Report.conclusion output (sprintf "过滤器生效：%d 次拒绝被 COM 自动重试吃掉，业务层不必自己套循环" eaten)
            elif rejected then
                Report.conclusion output "基线确实被拒，但过滤器没被叫到：这条 STA 线程上 CoRegisterMessageFilter 吃不到拒绝"
            else
                Report.conclusion output "基线就没复现拒绝，这一轮的过滤器数据不作数（Add 窗口没撞上）"
        finally
            // 不管成败都把过滤器挂回去：后面别的 Fact 还要用这条线程
            try
                STA.run(fun () -> ComFilter.install ())
            with _ ->
                ()

            for item in leftover do
                try
                    // finally 里不能 await，就地等：当前线程不是 STA，不会自等
                    (AutoCADTask.closeDrawingAsync 5000 item).GetAwaiter().GetResult()
                with _ ->
                    ()

            try
                (AutoCADTask.closeDrawingAsync 5000 doc).GetAwaiter().GetResult()
            with _ ->
                ()
    }
