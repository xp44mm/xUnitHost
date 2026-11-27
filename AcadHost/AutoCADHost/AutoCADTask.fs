/// 线程规约（与 SendCommand 一致，下面全部适用）：必须在挂着 RCW 的那条 STA 线程上调用，
/// start 也在调用线程上同步执行。Async 版不改变这条 —— 它只把结果转成 Async，不替你切 STA；
/// 要排进固定 STA，套 `OsHost.Sta.runAsync(fun () -> AutoCADHost.AutoCADTask.xxx ...)`。
module AutoCADHost.AutoCADTask
open System
open System.Diagnostics
open System.Runtime.ExceptionServices
open System.Threading
open System.Threading.Tasks
open Autodesk.AutoCAD.Interop
open OsHost


/// 挂回活着的 AutoCAD 的 COM Application，按 .NET 命名约定加 Async 后缀。
/// checkPid 不合格直接交回一个已完成且 faulted 的 Task（连 STA 队列都不用排）；合格才把
/// findOnSta 排进 OsHost.Sta.runAsync 那条**固定 STA 线程**，COM 对象仍只在那里创建；
/// 队列里若报 Error，unwrap 抛的异常由 runAsync 的 TaskCompletionSource 置成 faulted。
/// await 之后要用这个 RCW，请包一层 OsHost.Sta.run。
let GetApplicationAsync (pid: int) : Task<IAcadApplication> =
    match Application.checkPid pid with
    | Error message -> Task.FromException<IAcadApplication>(InvalidOperationException(message) :> exn)
    | Ok() -> STA.runAsync(fun () -> Application.findOnSta pid |> Result.map fst |> Application.unwrap)

// ── 忙重试：一句调用行不行，先看对方是不是「忙」 ────────────────
//
// 挂回活着的 acad 时，任何一次 COM 调用都可能被拒：新文档正在初始化、命令正在跑、
// 界面正在重生成。这类拒绝（ComBusy）重试就好，别当失败处理 —— 但**必须带时限**，
// 真卡死时要把最后一次的真实 HRESULT 抛出来，不能无限等。
//
// 正常的拒绝已经被 `OsHost.ComFilter`（挂在 STA 线程上）自动重试掉了，走不到这里。
// 留着是因为：过滤器能关、预算会耗尽，而且「重试后成没成」这件事需要调用方自己确认。
// 所以这里是**兜底**，不是主路径。
//
// 这里的重试是同步的、跑在**调用方线程**上：每次尝试自己排队进 STA，间隔也睡在调用方。
// 所以调用方不能是 STA 线程本身（那是自等），跟 STA.run 的规矩一样。

/// 反复做一件事直到不忙。忙就退避重试（200ms→1s）；超时或碰上真错误就把最后一次异常抛出。
let private retryWhileBusy (timeoutMs: int) (action: unit -> unit) : unit =
    let clock = Stopwatch.StartNew()
    let mutable succeeded = false
    let mutable failure: exn = null
    let mutable attempt = 0

    while not succeeded && isNull failure do
        try
            action ()
            succeeded <- true
        with
        | ex when ComBusy.test ex && clock.ElapsedMilliseconds < int64 timeoutMs ->
            attempt <- attempt + 1
            Thread.Sleep(min 1000 (200 * attempt))
        | ex -> failure <- ex

    if not (isNull failure) then
        ExceptionDispatchInfo.Capture(failure).Throw()

// ── 新建文档：Documents.Add 返回的那一刻，新文档还不能用 ──────
//
// 2026-11-15 踩到的：Add 一返回就去订阅 EndLisp，订阅被 RPC_E_CALL_REJECTED 顶回来 ——
// acad 那边的 STA 还在给新文档做初始化，这期间任何跨线程调用都会被拒。
//
// 现在有两道防线，分工不同：
//   1. `OsHost.ComFilter`（STA 线程启动时挂上）让 COM 自己重试这类拒绝 —— 实测 Add 后
//      立刻读属性的那次调用，被拒后等 500ms 再发就过了（数据见 ComFilter.fs）。
//      它是**主**机制：不需要在每个调用点各写一遍循环。
//   2. 下面这句探活仍然保留：过滤器可以关（XUNITHOST_NO_COM_FILTER=1）、预算也会耗尽；
//      而且「读得动」比「没抛异常」更接近调用方真正想知道的事 —— 此刻能不能用。
//
// 漏掉第 2 步的症状很难认：文档拿得到，紧接着发命令就炸，看着像「事件订阅写错了」。
// （EventPair 那边对订阅本身也做了忙重试 —— 探活过关不等于连接点一定挂得上。）

/// 新建一个文档，**等它能应答了再交回**。
///
/// Add 返回到调用方时，AutoCAD 那边的 STA 还在给新文档做初始化；紧接着订阅 EndLisp /
/// 发命令会被 RPC_E_CALL_REJECTED 顶回来。这里 Add 完就地探活：反复读一个只读属性
/// （Documents.Count），忙就退避重试，直到能应答才返回。探活是**只读**的，重试无副作用。
///
/// 探活最终没过（超时 / 非忙异常）：这个文档交出去也发不了命令，**就地关掉**再抛，
/// 不给用户 acad 里留空白 tab。
///
/// 线程：必须在**非 STA** 的调用方 await（内部排 STA.runAsync，同 GetApplicationAsync）；
/// 返回的文档只有包一层 OsHost.STA.run 才能用。
let addDrawingAsync (timeoutMs: int) (app: IAcadApplication) : Task<IAcadDocument> =
    task {
        // Documents.Add 不派 EndCommand，套不进 commandAsync，只能直接调 COM
        let! doc = STA.runAsync(fun () -> app.Documents.Add(Type.Missing) :> IAcadDocument)

        try
            retryWhileBusy timeoutMs (fun () -> STA.run(fun () -> app.Documents.Count) |> ignore)
            return doc
        with ex ->
            try
                // 半成品也关，闹脾气时重试几次；还是不行就认了（现场有清场那条兜底）
                retryWhileBusy 5000 (fun () -> STA.run(fun () -> doc.Close(box false, Type.Missing)))
            with _ ->
                ()

            // 原始异常原样抛回（保住栈），调用方看到的还是那个 HRESULT
            ExceptionDispatchInfo.Capture(ex).Throw()
            return Unchecked.defaultof<IAcadDocument>
    }

// ── 按路径找回已打开的图纸：只找，绝不打开 ──────────────────────
//
// 读写段不兜底打开：目标没开就把异常抛给编排层，由它补一次饿汉式打开再重跑。
// 同一路径可能同时开着只读与可写两份，优先可写那份；两份都没有才算没开。
//
/// 在 app 里按绝对路径找已打开的图纸。找不到抛异常，不新建、不加载。
let findOpenDoc (app: IAcadApplication) (path: string) : IAcadDocument =
    let same (a: string) (b: string) =
        String.Equals(a.Replace('/', '\\'), b.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase)

    let mutable found = null: IAcadDocument

    for i in 0 .. int app.Documents.Count - 1 do
        let doc = app.Documents.Item(i) :> IAcadDocument

        if same doc.FullName path && (isNull found || (found.ReadOnly && not doc.ReadOnly)) then
            found <- doc

    if isNull found then
        failwithf "目标图纸没在 acad 里打开：%s（读写段不兜底打开）" path

    found

/// 关掉一个文档，**丢掉改动**（绝不弹保存框）。
///
/// 关闭同样会被拒，正常路径已由 `OsHost.ComFilter` 自动重试兜住；这里的 `retryWhileBusy`
/// 是过滤器关掉 / 预算耗尽时的兜底。
///
/// 关完还要收拾一阵（切活动文档、重生成）：实测关闭后立刻读 `Documents.Count` 也会被拒
/// （2026-11-15）。所以这里顺手探活，调用方拿回来就能接着用 acad。
///
/// 只用来关自己 Add / Open 的那个；用户自己打开的图纸不该走到这里。
/// 线程规矩同 addDrawingAsync：在非 STA 的调用方 await。
let closeDrawingAsync (timeoutMs: int) (doc: IAcadDocument) : Task =
    task {
        // doc 关掉之后就不能再向它要 Application 了，先取出来
        let app = STA.run(fun () -> doc.Application)

        retryWhileBusy timeoutMs (fun () -> STA.run(fun () -> doc.Close(box false, Type.Missing)))
        retryWhileBusy timeoutMs (fun () -> STA.run(fun () -> app.Documents.Count) |> ignore)
    }
    :> Task

// ── 送进命令行：一次只送一行「干净」的输入 ──────────────────────
//
// 命令行收到**空行**不是「什么也不做」，而是**重复上一条命令**：刚新建的文档里上一条
// 正好是 HELP，一个空回车就直接弹出帮助窗口 —— 纯属多余动作。而尾随多一个 `\n`
// 就等于一次空回车，所以送进去之前必须裁掉首尾空白。首部同样要裁：多行输入的首行
// 若只剩空白，效果和空回车一样。
//
// 空串直接拒：那本来就是「重复上一条命令」，不该当成「发了个空命令」混过去。
let private sendLine (doc: IAcadDocument) (text: string) : unit =
    let trimmed = text.Trim()

    if trimmed = "" then
        invalidArg "text" "空的命令行输入：空回车等于「重复上一条命令」，新建文档里就是 HELP"

    doc.SendCommand(trimmed + "\n")


/// 任意启动动作，等 EndCommand；结果就是那条命令的名字。
let commandAsync
    (options: EventPair.Options)
    (app: IAcadApplication)
    (start: unit -> unit)
    : Task<string> =
    AcadBeginEnd.runWith options (AcadBeginEnd.command app) start


/// 一步到位：发一条命令，等它真的结束。
///
/// **SendCommand 返回 ≠ 命令跑完**。SendCommand 是同步返回的（命令已交给 AutoCAD），
/// EndCommand 要等命令真正结束后才到；这个 Task 只有收到 EndCommand 才完成，
/// 调用方才好接着发下一条。
///
/// 结尾的换行由库补：调用方给不给都行，给了也会被裁掉再统一补一个 ——
/// 尾随多出来的空行会被命令行当成空回车（重复上一条命令），见 `sendLine`。
let sendCommandAsync
    (options: EventPair.Options)
    (doc: IAcadDocument)
    (commandLine: string)
    : Task<string> =
    commandAsync options doc.Application (fun () -> sendLine doc commandLine)

// ── modal：BeginModal → EndModal ───────────────────────────────

/// 等一个模态对话框关掉。modal 没有「启动动作」——开始由开对话框的一方触发，
/// 这里只等 EndModal（对话框关掉后 AutoCAD 才真正空下来）。
let modalAsync (options: EventPair.Options) (app: IAcadApplication) : Task =
    AcadBeginEnd.runWith options (AcadBeginEnd.modal app) ignore
        :> Task

// ── open：BeginOpen → EndOpen ─────────────────────────────────

/// start 里发 Documents.Open（或命令行 OPEN），等 EndOpen 才算真的开完；结果是图纸全名。
/// 比「撞忙就重试」可靠：Open 期间发什么都会被拒。
let openDrawingAsync
    (options: EventPair.Options)
    (app: IAcadApplication)
    (start: unit -> unit)
    : Task<string> =
    AcadBeginEnd.runWith options (AcadBeginEnd.openDrawing app) start


/// 打开一个 dwg 文件，**等 EndOpen 真的到了**再交回打开的文档。
///
/// 「打开图纸」是独立的一步：不给 start，也不走命令行 / LISP —— 打开就是打开，
/// 跟之后在文档里跑什么无关。用 start 版自己拼，容易顺手塞进 SendCommand 或 LISP，
/// 那就成了「打开 + 干活」搅在一起，出事时看不出是哪一步。
///
/// 只读打开（ReadOnly=true）：绝不改源文件。若这个文件已经开着，acad 返回已打开的那份。
///
/// 与 addDrawingAsync 的分工：新建（Documents.Add）派的是 NewDrawing、**不派 EndOpen**
/// （实测，见 `AutoCAD 探测新建文档会派哪些事件`），所以这两条路各有各的信号，别互串。
///
/// EndOpen 到了不等于 acad 空下来了：实测打开后立刻读 doc.Name 仍被 RPC_E_CALL_REJECTED 拒
/// （2026-11-15，同一份 pipa-11 副本）。所以跟新建一样，交回前先探活 —— 事件解决「什么时候
/// 算开完」，探活解决「此刻能不能受理」，两件事，谁也不能替谁。
let openDrawingFileAsync
    (options: EventPair.Options)
    (app: IAcadApplication)
    (fileName: string)
    : Task<IAcadDocument> =
    task {
        let opened = ref (null: IAcadDocument)

        let readyMs =
            match options.Timeout with
            | Some limit -> int limit.TotalMilliseconds
            | None -> 20000

        let start () =
            opened.Value <- app.Documents.Open(fileName, box true, Type.Missing)

        try
            // STA.runAsync 交回的是「订阅那一步」的 Task，.Unwrap() 才是等 EndOpen 的那条
            let! _ =
                (STA.runAsync(fun () -> AcadBeginEnd.runWith options (AcadBeginEnd.openDrawing app) start))
                    .Unwrap()

            retryWhileBusy readyMs (fun () -> STA.run(fun () -> app.Documents.Count) |> ignore)

            return opened.Value
        with ex ->
            // 开了一半也算：别把一份只读副本留在用户的 acad 里（临时目录回头就删了）
            if not (isNull opened.Value) then
                try
                    retryWhileBusy 5000 (fun () -> STA.run(fun () -> opened.Value.Close(box false, Type.Missing)))
                with _ ->
                    ()

            ExceptionDispatchInfo.Capture(ex).Throw()
            return Unchecked.defaultof<IAcadDocument>
    }


// ── 特殊输入：LISP ────────────────────────────────────────────
//
// LISP 走的是**应用级 / 文档级**事件：BeginLisp / EndLisp / LispCancelled（见 AcadBeginEnd.lisp），
// 没有 BeginCommand/EndCommand 那条命令事件 —— 除非代码里自己 (command "_.LINE" ...) 调起命令。
// 下面这一对分工：
//   · sendLispAsync      —— 只交出去，不等（调用方自己想办法确认，比如让 LISP 写结果文件）；
//   · runLispAsync 等    —— 等 EndLisp：整段求值真的结束了才返回。

/// 发一行 LISP 表达式，**不等它跑完**。
///
/// 返回只代表「已交给 AutoCAD」。要「跑完了再发下一条」，用下面的 runLispAsync：
/// 它订阅 EndLisp，等整段求值结束才返回。
///
/// 首尾空白由库裁掉、结尾换行由库补（见 `sendLine`）：尾随空行会被当成空回车，
/// 在刚新建的文档里就是重复上一条命令 HELP。
let sendLispAsync (doc: IAcadDocument) (expression: string) : Task =
    try
        sendLine doc expression
        Task.CompletedTask
    with ex ->
        Task.FromException ex


/// 载入一个 .lsp 文件（不等它跑完）：路径给绝对路径（(load) 不认相对路径），反斜杠换成斜杠。
///
/// 两个坑：① AutoCAD 2020 的 AutoLISP 按本地 ANSI(GBK) 读 .lsp，文件里有中文就可能读坏；
/// ② SECURELOAD 非 0 时会拦路径 —— 纯 ASCII 且落在受信目录最省事。
let loadLispAsync (doc: IAcadDocument) (lispPath: string) : Task =
    sendLispAsync doc (sprintf "(load \"%s\")" (lispPath.Replace('\\', '/')))


// ── LISP：等整段求值结束（EndLisp） ────────────────────────────
//
// 「同一时刻只有一个 LISP 在等」必须由库保证，不能指望调用方自觉。
// 两段同时订阅时不报错也不卡住，而是**静默拿错信号**：第一段的 EndLisp 被两个 Task 抢，
// 一个提前返回（后面在别人的信号上继续跑），最坏是拼图只插了一半就当成功。
// 按 acad 实例（HWND）各一把锁：不同 acad 互不影响，同一个 acad 上严格排队。
// 锁只覆盖「订阅 + 发送 + 等 EndLisp」，不含调用方之后的业务。

let private lispGates = System.Collections.Concurrent.ConcurrentDictionary<int64, SemaphoreSlim>()

let private gateOf (hwnd: int64) =
    lispGates.GetOrAdd(hwnd, fun _ -> new SemaphoreSlim(1, 1))

/// 发一行 LISP，等**整段求值结束**才返回。
///
/// 判据是应用级的 EndLisp，不是某条命令的 EndCommand：SendCommand 送进去的整段表达式
/// 算一个整体 —— 里面 (command "_.LINE" ...) 的 Begin/EndCommand 先各自走完，最后才来 EndLisp。
/// 用户按 Esc 时代替 EndLisp 来的是 LispCancelled，这里交回 Cancelled，不冒充成功。
///
/// **只认自己那条 BeginLisp**（`AcadBeginEnd.lispMatching`）：FirstLine 与本次发送的首行比对，
/// acad 自己的启动脚本、用户手敲的 LISP 都冒充不了。实测 FirstLine 逐字等于发出的首行。
///
/// 多行必须自带括号：首行括号已闭合而后面还有行，命令行会逐行执行、各是一对 Begin/End，
/// 那这个入口只等得到第一段 —— 所以这种情况**直接报错**，不静默只跑一半。
/// 要发多行就把整段包进 `(progn ...)`，或写 .lsp 用 `(load "...")`。
///
/// 只代表「求值结束」，不代表「成功」：AutoLISP 的求值错误不会回报给调用方
/// （命令行打印一行错误就过去了），要拿结论就让代码自己写结果文件。
///
/// 线程：内部自己排 STA（订阅与 SendCommand 都要在挂 RCW 的那条线程上），
/// 所以**在非 STA 的调用方 await**，不要再套 OsHost.STA.run。
let sendLispAndWaitAsync
    (options: EventPair.Options)
    (doc: IAcadDocument)
    (code: string)
    : Task<LispOutcome> =
    task {
        let trimmed = code.Trim()

        if trimmed = "" then
            invalidArg "code" "空代码：命令行把空回车当成「重复上一个命令」，什么也等不到"

        if AcadLisp.willSplit trimmed then
            invalidArg
                "code"
                "多行代码会被命令行拆成多次求值，这个入口只等得到第一段。整段包进 (progn ...) 再发，或写 .lsp 用 (load \"...\")"

        let firstLine = AcadLisp.firstLine trimmed

        let! app = STA.runAsync(fun () -> doc.Application)
        let! hwnd = STA.runAsync(fun () -> int64 app.HWND)

        // 同一个 acad 上严格串行：等前一个 LISP 收口，再发下一个
        let gate = gateOf hwnd
        do! gate.WaitAsync()

        try
            try
                // STA.runAsync 交回的是「订阅那一步」的 Task，.Unwrap() 才是等 EndLisp 的那条
                let! outcome =
                    (STA.runAsync(fun () ->
                        AcadBeginEnd.runWith
                            options
                            (AcadBeginEnd.lispMatching app firstLine)
                            (fun () -> sendLine doc trimmed)))
                        .Unwrap()

                return outcome
            with :? TimeoutException as ex ->
                // 认不到自己的 BeginLisp 时，这条比「超时 30 秒」有用得多
                return
                    raise (
                        TimeoutException(
                            sprintf
                                "等 EndLisp 超时：期望 BeginLisp 的 FirstLine 是「%s」。若这版 acad 的 FirstLine 格式不同或不派 BeginLisp，用 { EventPair.defaults with RequireBegin = false } 换回宽松匹配。"
                                firstLine,
                            ex
                        )
                    )
        finally
            gate.Release() |> ignore
    }


/// sendLispAndWaitAsync 的默认策略版：认 BeginLisp、30 秒时限、不取消
let runLispAsync (doc: IAcadDocument) (code: string) : Task<LispOutcome> =
    sendLispAndWaitAsync EventPair.defaults doc code


/// (load "...") 的等待版：文件里的代码全部跑完（EndLisp）才算完
let runLispFileAsync (doc: IAcadDocument) (lispPath: string) : Task<LispOutcome> =
    runLispAsync doc (sprintf "(load \"%s\")" (lispPath.Replace('\\', '/')))
