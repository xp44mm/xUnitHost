/// 用途：PPT 打开/另存/关闭、幻灯片文本与宏探测。
/// 调用：openPpt app path readOnly → savePptAs fmt pres target → closePpt pres；只读检查用 readPrint / detectMacro。

namespace PowerPointHost
    
    module PptIO =
        
        val openPpt:
          app: Microsoft.Office.Interop.PowerPoint.Application ->
            path: string ->
            readOnly: bool -> Microsoft.Office.Interop.PowerPoint.Presentation
        
        val savePptAs:
          fmt: Microsoft.Office.Interop.PowerPoint.PpSaveAsFileType ->
            pres: Microsoft.Office.Interop.PowerPoint.Presentation ->
            target: string -> unit
        
        val closePpt:
          pres: Microsoft.Office.Interop.PowerPoint.Presentation -> unit
        
        val normalize: text: string -> string
        
        val slidePrint:
          pres: Microsoft.Office.Interop.PowerPoint.Presentation -> string
        
        val hasVba:
          pres: Microsoft.Office.Interop.PowerPoint.Presentation -> bool
        
        val stageFor: exists: bool -> target: string -> string
        
        val cleanupStage: exists: bool -> stage: string -> unit
        
        val readPrint:
          app: Microsoft.Office.Interop.PowerPoint.Application ->
            path: string -> string
        
        val detectMacro:
          app: Microsoft.Office.Interop.PowerPoint.Application ->
            source: string -> Result<bool,string>
