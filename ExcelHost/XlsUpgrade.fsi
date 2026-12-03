/// 用途：.xls 升级到 xlsx/xlsm，按是否含宏路由。
/// 调用：XlsUpgrade.convert app source；指定格式用 XlsToXlsx / XlsToXlsm 的 convert。

namespace ExcelHost
    
    module XlsToXlsx =
        
        val format: obj
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.Excel.Application ->
            source: string -> string * string * string
    
    module XlsToXlsm =
        
        val format: obj
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.Excel.Application ->
            source: string -> string * string * string
    
    module XlsUpgrade =
        
        type Route =
            | Xlsx
            | Xlsm
        
        val route: hasMacro: bool -> Route
        
        val convert:
          app: Microsoft.Office.Interop.Excel.Application ->
            source: string -> string * string * string
