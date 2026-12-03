/// 用途：Excel 工作簿打开/关闭、打印文本读取与宏探测。
/// 调用：openBook app path readOnly；readPrint app path；detectMacro app source 得 Result<bool,string>。

namespace ExcelHost
    
    module BookIO =
        
        val openBook:
          app: Microsoft.Office.Interop.Excel.Application ->
            path: string ->
            readOnly: bool -> Microsoft.Office.Interop.Excel.Workbook
        
        val closeBook: book: Microsoft.Office.Interop.Excel.Workbook -> unit
        
        val bookPrint: book: Microsoft.Office.Interop.Excel.Workbook -> string
        
        val hasVba: book: Microsoft.Office.Interop.Excel.Workbook -> bool
        
        val stageFor: exists: bool -> target: string -> string
        
        val cleanupStage: exists: bool -> stage: string -> unit
        
        val readPrint:
          app: Microsoft.Office.Interop.Excel.Application ->
            path: string -> string
        
        val detectMacro:
          app: Microsoft.Office.Interop.Excel.Application ->
            source: string -> Result<bool,string>
