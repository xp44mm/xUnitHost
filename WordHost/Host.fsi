/// 用途：Word 实例获取、PID 校验、身份、安全开关与退出不保存。
/// 调用：GetOrCreateApplication() / TryGetRunningApplication()；checkPid pid → unwrap；identity app；确实需要时 QuitWithoutSaving app。

namespace WordHost
    
    [<RequireQualifiedAccess>]
    module Host =
        
        val GetOrCreateApplication:
          unit -> Microsoft.Office.Interop.Word.Application
        
        val TryGetRunningApplication:
          unit -> Microsoft.Office.Interop.Word.Application option
        
        val pidOf: app: Microsoft.Office.Interop.Word.Application -> int option
        
        val SelfImage: string
        
        val findOnSta:
          pid: int -> Result<Microsoft.Office.Interop.Word.Application,string>
        
        val checkPid: pid: int -> Result<unit,string>
        
        val unwrap: result: Result<'T,string> -> 'T
        
        val identity:
          app: Microsoft.Office.Interop.Word.Application -> OsHost.Identity
        
        val QuitWithoutSaving:
          app: Microsoft.Office.Interop.Word.Application -> unit
        
        module Security =
            
            val apply:
              app: Microsoft.Office.Interop.Word.Application ->
                Microsoft.Office.Core.MsoAutomationSecurity option
            
            val restore:
              app: Microsoft.Office.Interop.Word.Application ->
                previous: Microsoft.Office.Core.MsoAutomationSecurity option ->
                unit
        
        val exec:
          action: (Microsoft.Office.Interop.Word.Application -> unit) ->
            Result<unit,string>
        
        val execQuery:
          query: (Microsoft.Office.Interop.Word.Application -> 'T) ->
            Result<'T,string>
