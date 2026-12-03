/// 用途：工作表事实清点、清除与整表另存/转换。
/// 调用：factsOf ws 得 Facts；purge 清理；wholeSave 另存；convert 转换。

namespace ExcelHost
    
    module SheetCopy =
        
        type Facts =
            {
              Name: string
              Origin: string
              Rows: int
              Cols: int
              Formulas: int
              Shapes: int
              Charts: int
              Ole: int
              Comments: int
              CondFormats: int
              Validations: int
              Pivots: int
              Lists: int
              Queries: int
              Hyperlinks: int
            }
        
        val factsOf: ws: Microsoft.Office.Interop.Excel.Worksheet -> Facts
        
        val purge:
          ws: Microsoft.Office.Interop.Excel.Worksheet -> (string * int) list
        
        val describePurge: items: (string * int) list -> string
        
        val wholeSave:
          app: Microsoft.Office.Interop.Excel.Application ->
            source: string ->
            target: string -> string * (string * string) list * string * string
        
        val convert:
          app: Microsoft.Office.Interop.Excel.Application ->
            source: string ->
            target: string -> string * (string * string) list * string * string
