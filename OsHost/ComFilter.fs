/// COM 消息过滤器（IMessageFilter + CoRegisterMessageFilter）。
///
/// 干什么：COM 调用被「对方忙」拒掉（RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER）时，
/// Windows 会回来问**发起调用的那条线程**的过滤器「等会儿再试行不行」。回一个等待毫秒数，
/// COM 就自己重发同一次调用 —— 业务代码不必在每个调用点各套一遍 try-catch 循环
/// （漏一处就是一记莫名其妙的崩溃，而且症状很难认：看着像「事件订阅写错了」）。
///
/// 为什么放在 OsHost 而不是某一家 host 库：这是**线程**的能力。四家的 COM 调用全排在
/// `OsHost.STA` 那条固定 STA 线程上，注册一次就覆盖全部；放进 AutoCADHost 的话，
/// Word / Excel / PPT 还得各自再注册一遍。
///
/// 实测（2026-11-15，AutoCAD 2020 / PID 14852，见 `AutoCAD 探测消息过滤器能否吃掉 COM 拒绝`）：
///   · `Documents.Add` 返回后立刻读 `doc.Name` → 抛 0x80010001，29ms
///   · 同一步骤、同一条线程上先挂过滤器 → 成功，532ms，`RetryRejectedCall` 被叫 1 次
///     （rejectType=2 SERVERCALL_RETRYLATER，等 500ms 再发就过了）
///   · 顺带否掉一个想当然：让 acad 在 LISP 里自旋 3 秒期间读属性**照样成功**（86ms）——
///     「对方有活干」≠「对方会拒绝」，只有它处在初始化 / 收尾这类状态才拒。
///
/// 所以「没有 Win32 消息循环就不生效」在这条通道上不成立：拒绝是**同步立即返回**的，
/// COM 直接查线程注册的过滤器，不需要线程此刻在泵消息。
///
/// 但它只管「重试」，不管「等多久算完」：预算耗尽时回 -1 让调用失败。该失败得照样失败，
/// 所以调用方的忙重试（`AutoCADTask.retryWhileBusy`、`Busy.retry`）保留作兜底，不是主路径。
module OsHost.ComFilter

open System
open System.Diagnostics
open System.Runtime.InteropServices
open System.Threading

/// COM 的 IMessageFilter（**不是** WinForms 里那个同名托管接口）。
///
/// 三个方法都必须 PreserveSig：真实签名是 `int Method(...)`，返回值就是 SERVERCALL_* /
/// 重试毫秒数 / PENDINGMSG_*。CLR 默认会把首个返回值当 HRESULT 藏起来、另补一个 out retval，
/// 那样 vtable 跟 COM 期望的对不上，对方一调就崩。
[<ComImport>]
[<Guid("00000016-0000-0000-C000-000000000046")>]
[<InterfaceType(ComInterfaceType.InterfaceIsIUnknown)>]
type IMessageFilter =
    [<PreserveSig>]
    abstract HandleInComingCall: int * nativeint * int * nativeint -> int

    [<PreserveSig>]
    abstract RetryRejectedCall: nativeint * int * int -> int

    [<PreserveSig>]
    abstract MessagePending: nativeint * int * int -> int

[<DllImport("ole32.dll", ExactSpelling = true)>]
extern int CoRegisterMessageFilter(IMessageFilter, nativeint&)

/// 拒绝后隔多久再发一次（毫秒）。500ms 是实测一次就够的档位，也不至于把响应用户的操作拖太久。
let private intervalMs = 500

/// 从第一次被拒算起最多陪它等多久。超了回 -1 让这次调用失败 —— 不回 -1 就是无限等，
/// 调用方永远等不到结果，比抛异常还糟。
let private budgetMs = 20000

/// 本线程上「被拒 → 又重试」发生过几次；最近一次给的等待毫秒数。
/// 只给报告 / 排障看，不参与控制流。
let mutable private rejected = 0
let mutable private lastWaitMs = 0

let rejectedCount () : int = Volatile.Read &rejected

let lastWait () : int = Volatile.Read &lastWaitMs

/// 过滤器本体：记账 + 给等待毫秒；预算用完就交回 -1。
[<ComVisible(true)>]
[<ClassInterface(ClassInterfaceType.None)>]
type private BusyFilter() =
    let clock = Stopwatch.StartNew()

    interface IMessageFilter with
        // 入站调用（对方反过来调我们，比如 acad 送事件）：0 = SERVERCALL_ISHANDLED，照常处理。
        // 这里返 1 / 2（拒绝、稍后）会让事件再也送不进来 —— EventPair 那一整套就废了。
        member _.HandleInComingCall(_, _, _, _) = 0

        member _.RetryRejectedCall(_, _, _) =
            Interlocked.Increment &rejected |> ignore

            let wait = if clock.ElapsedMilliseconds > int64 budgetMs then -1 else intervalMs
            Volatile.Write(&lastWaitMs, wait)
            wait

        // 0 = PENDINGMSG_WAITDEFPROCESS：等待入站调用时按默认方式处理（含泵消息）
        member _.MessagePending(_, _, _) = 0

/// 常驻引用：CCW 被 GC 收走，COM 那边的指针就悬空了，之后每次调用都可能崩
let mutable private alive: IMessageFilter = Unchecked.defaultof<IMessageFilter>

let mutable private installed = false

/// 在当前线程挂上过滤器。只对 STA 生效；`XUNITHOST_NO_COM_FILTER=1` 可关掉（对照实验用）。
/// 重复调用无副作用。
let install () : unit =
    if
        not installed
        && Thread.CurrentThread.GetApartmentState() = ApartmentState.STA
        && Environment.GetEnvironmentVariable "XUNITHOST_NO_COM_FILTER" <> "1"
    then
        let filter = BusyFilter() :> IMessageFilter
        alive <- filter
        installed <- true
        let mutable previous = 0n
        CoRegisterMessageFilter(filter, &previous) |> ignore

/// 摘掉当前线程的过滤器，回到「不重试、直接抛」的状态。给对照实验和排障用。
let uninstall () : unit =
    alive <- Unchecked.defaultof<IMessageFilter>
    installed <- false
    let mutable ignored = 0n
    CoRegisterMessageFilter(Unchecked.defaultof<IMessageFilter>, &ignored) |> ignore
