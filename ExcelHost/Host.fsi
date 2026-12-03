/// 用途：Excel 实例获取、PID 校验、身份、安全开关与收尾。
/// 调用：TryGetRunningApplication() / LaunchNewOnSta()；checkPid pid → unwrap；identity app；确实需要时 QuitWithoutSaving app。

namespace ExcelHost
    
    [<RequireQualifiedAccess>]
    module Host =
        
        val progIds: string list
        
        val TryGetRunningApplication:
          unit -> Microsoft.Office.Interop.Excel.Application option
        
        val SelfImage: string
        
        val pidOf: app: Microsoft.Office.Interop.Excel.Application -> int option
        
        val findOnSta:
          pid: int -> Result<Microsoft.Office.Interop.Excel.Application,string>
        
        val LaunchNewOnSta:
          unit -> Result<Microsoft.Office.Interop.Excel.Application,string>
        
        val checkPid: pid: int -> Result<unit,string>
        
        val unwrap: result: Result<'T,string> -> 'T
        
        val identity:
          app: Microsoft.Office.Interop.Excel.Application -> OsHost.Identity
        
        val CloseAllWorkbooksWithoutSaving:
          app: Microsoft.Office.Interop.Excel.Application -> int
        
        val QuitWithoutSaving:
          app: Microsoft.Office.Interop.Excel.Application -> unit
        
        module Security =
            
            val apply:
              app: Microsoft.Office.Interop.Excel.Application ->
                Microsoft.Office.Core.MsoAutomationSecurity option
            
            val restore:
              app: Microsoft.Office.Interop.Excel.Application ->
                previous: Microsoft.Office.Core.MsoAutomationSecurity option ->
                unit
        
        val exec:
          action: (Microsoft.Office.Interop.Excel.Application -> unit) ->
            Result<unit,string>
        
        val execQuery:
          query: (Microsoft.Office.Interop.Excel.Application -> 'T) ->
            Result<'T,string>
