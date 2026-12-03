/// 用途：Word 文档打开/另存/关闭、正文读取与宏探测。
/// 调用：openDoc app path readOnly → saveDocAs fmt doc target → closeDoc doc；只读检查用 readText / detectMacro。

namespace WordHost
    
    module DocIO =
        
        val openDoc:
          app: Microsoft.Office.Interop.Word.Application ->
            path: string ->
            readOnly: bool -> Microsoft.Office.Interop.Word.Document
        
        val saveDocAs:
          fmt: obj ->
            doc: Microsoft.Office.Interop.Word.Document ->
            target: string -> unit
        
        val closeDoc: doc: Microsoft.Office.Interop.Word.Document -> unit
        
        val normalize: text: string -> string
        
        val bodyText: doc: Microsoft.Office.Interop.Word.Document -> string
        
        val hasVba: doc: Microsoft.Office.Interop.Word.Document -> bool
        
        val vbaLines: doc: Microsoft.Office.Interop.Word.Document -> int option
        
        val hasRealVba: doc: Microsoft.Office.Interop.Word.Document -> bool
        
        val stageFor: exists: bool -> target: string -> string
        
        val cleanupStage: exists: bool -> stage: string -> unit
        
        val readText:
          app: Microsoft.Office.Interop.Word.Application ->
            path: string -> string
        
        val detectMacro:
          app: Microsoft.Office.Interop.Word.Application ->
            source: string -> Result<bool,string>
