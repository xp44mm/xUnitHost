/// 用途：路径规范化与文件保存时间读取。
/// 调用：Paths.canonical raw 得 option；Paths.savedMs pathOpt 得毫秒。

[<RequireQualifiedAccess>]
module OsHost.Paths

val canonical: raw: string -> string option

val savedMs: path: string option -> int64
