/// 用途：ROT 注册名与 PID 互转。
/// 调用：Rot.parse rotName 得 (prefix, pid) option；Rot.build prefix pid 得注册名。

namespace OsHost
    
    [<RequireQualifiedAccess>]
    module Rot =
        
        val parse: rotName: string -> (string * int) option
        
        val build: prefix: string -> pid: int -> string option
