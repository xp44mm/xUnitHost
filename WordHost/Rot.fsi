/// 用途：Word ROT 名前缀与 PID 互转。
/// 调用：Rot.pidOf rotName；Rot.nameOf pid；前缀取 Rot.Prefix。

namespace WordHost
    
    [<RequireQualifiedAccess>]
    module Rot =
        
        [<Literal>]
        val Prefix: string = "!WordVSTO.Instance."
        
        val pidOf: rotName: string -> int option
        
        val nameOf: pid: int -> string option
