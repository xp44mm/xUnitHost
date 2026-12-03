/// 用途：PPT 实例获取、PID 校验、挂回、身份与安全开关/收尾。
/// 调用：GetApplication pid 得 Result；checkPid pid → unwrap；identity app；确实需要时 QuitWithoutSaving app。

namespace PowerPointHost
    
    [<RequireQualifiedAccess>]
    module Host =
        
        val GetOrCreateApplication:
          unit -> Microsoft.Office.Interop.PowerPoint.Application
        
        val TryGetRunningApplication:
          unit -> Microsoft.Office.Interop.PowerPoint.Application option
        
        val pidOf:
          app: Microsoft.Office.Interop.PowerPoint.Application -> int option
        
        val SelfImage: string
        
        val checkPid: pid: int -> Result<unit,string>
        
        val GetApplication:
          pid: int ->
            Result<Microsoft.Office.Interop.PowerPoint.Application,string>
        
        val CloseAllPresentations:
          app: Microsoft.Office.Interop.PowerPoint.Application -> int
        
        val QuitWithoutSaving:
          app: Microsoft.Office.Interop.PowerPoint.Application -> unit
        
        module Security =
            
            val apply:
              app: Microsoft.Office.Interop.PowerPoint.Application ->
                Microsoft.Office.Core.MsoAutomationSecurity option
            
            val restore:
              app: Microsoft.Office.Interop.PowerPoint.Application ->
                previous: Microsoft.Office.Core.MsoAutomationSecurity option ->
                unit
        
        val exec:
          action: (Microsoft.Office.Interop.PowerPoint.Application -> unit) ->
            Result<unit,string>
        
        val execQuery:
          query: (Microsoft.Office.Interop.PowerPoint.Application -> 'T) ->
            Result<'T,string>
