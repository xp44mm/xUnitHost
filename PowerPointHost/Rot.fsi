/// 用途：PPT ROT 名前缀与 PID 互转。
/// 调用：Rot.pidOf rotName；Rot.nameOf pid；前缀取 Rot.Prefix。

namespace PowerPointHost
    
    [<RequireQualifiedAccess>]
    module Rot =
        
        [<Literal>]
        val Prefix: string = "!PowerPointVSTO.Instance."
        
        val pidOf: rotName: string -> int option
        
        val nameOf: pid: int -> string option
