/// 用途：Unix 毫秒时间戳与日志时间文本。
/// 调用：Clock.unixMs dt 取毫秒；Clock.show ms 取展示文本。

[<RequireQualifiedAccess>]
module OsHost.Clock

val unixMs: t: System.DateTime -> int64

val show: ms: int64 -> string
