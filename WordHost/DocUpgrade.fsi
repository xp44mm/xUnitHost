/// 用途：.doc 升级到 docx/docm，按是否含宏自动路由。
/// 调用：DocUpgrade.convert app source；指定格式用 DocToDocx / DocToDocm / DocForceDocx 的 convert。

namespace WordHost
    
    module DocToDocx =
        
        val format: obj
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.Word.Application ->
            source: string -> string * string * string
    
    module DocToDocm =
        
        val format: obj
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.Word.Application ->
            source: string -> string * string * string
    
    module DocForceDocx =
        
        val format: obj
        
        val targetOf: source: string -> string
        
        val convert:
          app: Microsoft.Office.Interop.Word.Application ->
            source: string -> string * string * string
    
    /// 用途：.doc 升级为 .docx；pandoc 不读 .doc，必须先走这一步。
    /// 调用：convert app source；再进 Word → HTML 链路。
    module DocUpgrade =
        
        type Route =
            | Docx
            | Docm
        
        val route: hasMacro: bool -> Route
        
        val keepMacro: unit -> bool
        
        val convert:
          app: Microsoft.Office.Interop.Word.Application ->
            source: string -> string * string * string
