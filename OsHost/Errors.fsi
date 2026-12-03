/// 用途：把异常转成可汇报的一行文本。
/// 调用：Errors.explain ex。

[<RequireQualifiedAccess>]
module OsHost.Errors

val explain: ex: exn -> string
