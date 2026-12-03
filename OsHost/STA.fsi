/// 用途：把 COM 活儿固定到一条 STA 线程上执行，或就地短跑；进程级单例，不重启。
/// 调用：长活用 run (fun () -> ...)；要交回 Task 用 runAsync；当前线程已是 STA 用 here；
///        收尾用 shutdown()（幂等，之后不可再用）。

[<RequireQualifiedAccess>]
module OsHost.STA

open System.Threading.Tasks

val run: work: (unit -> 'T) -> 'T

val runAsync: work: (unit -> 'T) -> Task<'T>

val here: work: (unit -> 'T) -> 'T

val shutdown: unit -> unit
