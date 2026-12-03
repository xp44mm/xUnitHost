/// 用途：AutoCAD 挂回、开图/关图、发命令与 LISP 的 Task 入口。
/// 调用：GetApplicationAsync pid；commandAsync options app start；sendLispAndWaitAsync；runLispFileAsync。

module InterOp.AutoCADTask

val GetApplicationAsync:
  pid: int ->
    System.Threading.Tasks.Task<Autodesk.AutoCAD.Interop.IAcadApplication>

val addDrawingAsync:
  timeoutMs: int ->
    app: Autodesk.AutoCAD.Interop.IAcadApplication ->
    System.Threading.Tasks.Task<Autodesk.AutoCAD.Interop.IAcadDocument>

val findOpenDoc:
  app: Autodesk.AutoCAD.Interop.IAcadApplication ->
    path: string -> Autodesk.AutoCAD.Interop.IAcadDocument

val closeDrawingAsync:
  timeoutMs: int ->
    doc: Autodesk.AutoCAD.Interop.IAcadDocument -> System.Threading.Tasks.Task

val commandAsync:
  options: EventPair.Options ->
    app: Autodesk.AutoCAD.Interop.IAcadApplication ->
    start: (unit -> unit) -> System.Threading.Tasks.Task<string>

val sendCommandAsync:
  options: EventPair.Options ->
    doc: Autodesk.AutoCAD.Interop.IAcadDocument ->
    commandLine: string -> System.Threading.Tasks.Task<string>

val modalAsync:
  options: EventPair.Options ->
    app: Autodesk.AutoCAD.Interop.IAcadApplication ->
    System.Threading.Tasks.Task

val openDrawingAsync:
  options: EventPair.Options ->
    app: Autodesk.AutoCAD.Interop.IAcadApplication ->
    start: (unit -> unit) -> System.Threading.Tasks.Task<string>

val openDrawingFileAsync:
  options: EventPair.Options ->
    app: Autodesk.AutoCAD.Interop.IAcadApplication ->
    fileName: string ->
    System.Threading.Tasks.Task<Autodesk.AutoCAD.Interop.IAcadDocument>

val sendLispAsync:
  doc: Autodesk.AutoCAD.Interop.IAcadDocument ->
    expression: string -> System.Threading.Tasks.Task

val loadLispAsync:
  doc: Autodesk.AutoCAD.Interop.IAcadDocument ->
    lispPath: string -> System.Threading.Tasks.Task

val sendLispAndWaitAsync:
  options: EventPair.Options ->
    doc: Autodesk.AutoCAD.Interop.IAcadDocument ->
    code: string -> System.Threading.Tasks.Task<LispOutcome>

val runLispAsync:
  doc: Autodesk.AutoCAD.Interop.IAcadDocument ->
    code: string -> System.Threading.Tasks.Task<LispOutcome>

val runLispFileAsync:
  doc: Autodesk.AutoCAD.Interop.IAcadDocument ->
    lispPath: string -> System.Threading.Tasks.Task<LispOutcome>
