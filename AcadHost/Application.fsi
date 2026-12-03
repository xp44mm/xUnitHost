/// 用途：AutoCAD 实例按 PID 挂回与校验。
/// 调用：findOnSta pid 得 Result；checkPid pid → unwrap。

namespace InterOp
    
    [<RequireQualifiedAccess>]
    module Application =
        
        val findOnSta:
          pid: int ->
            Result<(Autodesk.AutoCAD.Interop.IAcadApplication * string),string>
        
        val checkPid: pid: int -> Result<unit,string>
        
        val unwrap: result: Result<'T,string> -> 'T
