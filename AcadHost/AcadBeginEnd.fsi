/// 用途：LISP 代码预检与 AutoCAD 事件配对（命令/开图/模态/LISP 完成）。
/// 调用：AcadLisp.willSplit code 先判是否需分段；AcadBeginEnd.lisp app 得事件对，配 EventPair.runTaskWith 等待。

namespace InterOp
    
    type LispOutcome =
        
        | Completed
        
        | Cancelled
    
    [<RequireQualifiedAccess>]
    module AcadLisp =
        
        val bracketsBalanced: line: string -> bool
        
        val firstLine: code: string -> string
        
        val willSplit: code: string -> bool
    
    [<RequireQualifiedAccess>]
    module AcadBeginEnd =
        
        val modal:
          app: Autodesk.AutoCAD.Interop.IAcadApplication ->
            EventPairSource<unit,unit>
        
        val openDrawing:
          app: Autodesk.AutoCAD.Interop.IAcadApplication ->
            EventPairSource<string,string>
        
        val command:
          app: Autodesk.AutoCAD.Interop.IAcadApplication ->
            EventPairSource<string,string>
        
        val lisp:
          app: Autodesk.AutoCAD.Interop.IAcadApplication ->
            EventPairSource<string,LispOutcome>
        
        val lispMatching:
          app: Autodesk.AutoCAD.Interop.IAcadApplication ->
            firstLine: string -> EventPairSource<string,LispOutcome>
        
        val runWith:
          options: EventPair.Options ->
            source: EventPairSource<'Begin,'End> ->
            start: (unit -> unit) -> System.Threading.Tasks.Task<'End>
