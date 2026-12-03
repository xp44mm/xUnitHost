/// 用途：按映像名查/等/结束进程，收尾时给宽限退出。
/// 调用：ids image；startedMs pid；waitGone image pids timeout；shutdown image grace before quit。

[<RequireQualifiedAccess>]
module OsHost.Process

val ids: image: string -> Set<int>

val startedMs: pid: int -> int64 option

val exePath: pid: int -> string option

val waitGone: image: string -> pids: Set<int> -> timeoutMs: int -> Set<int>

val kill: pids: Set<int> -> unit

val shutdown:
  image: string ->
    graceMs: int -> before: Set<int> -> quit: (unit -> unit) -> string option
