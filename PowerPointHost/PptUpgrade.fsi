/// 用途：.ppt 升级到 pptx/pptm，按是否含宏路由。
/// 调用：PptUpgrade.convert app source；指定格式用 PptToPptx / PptToPptm 的 convert。

namespace PowerPointHost
    
    module PptToPptx =
        
        val format: Microsoft.Office.Interop.PowerPoint.PpSaveAsFileType
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.PowerPoint.Application ->
            source: string -> string * string * string
    
    module PptToPptm =
        
        val format: Microsoft.Office.Interop.PowerPoint.PpSaveAsFileType
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.PowerPoint.Application ->
            source: string -> string * string * string
    
    module PptUpgrade =
        
        type Route =
            | Pptx
            | Pptm
        
        val route: hasMacro: bool -> Route
        
        val keepMacro: unit -> bool
        
        val pptUpgrade:
          app: Microsoft.Office.Interop.PowerPoint.Application ->
            source: string -> string * string * string
        
        val convert:
          (Microsoft.Office.Interop.PowerPoint.Application ->
             string -> string * string * string)
