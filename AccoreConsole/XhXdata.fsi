/// 用途：Xdata 读写、比对、迁移与列表/按句柄查看。
/// 调用：命令里走 writeXdata / verifyXdata / migrateWriteXdata / listXdata；parseRecipeLine line 解析配方行。

module AccoreConsole.XhXdata

val dumpBlocks: unit -> unit

val parseRecipeLine:
  line: string ->
    string * string * Autodesk.AutoCAD.DatabaseServices.TypedValue array

val sameXdata:
  app: string ->
    expect: Autodesk.AutoCAD.DatabaseServices.TypedValue array ->
    back: Autodesk.AutoCAD.DatabaseServices.TypedValue array -> bool

val dbgTypes: unit -> unit

val writeXdata: unit -> unit

val verifyXdata: unit -> unit

val parseRouteRecipeLine:
  line: string ->
    string * string * Autodesk.AutoCAD.DatabaseServices.TypedValue array

val routeWriteXdata: unit -> unit

val routeVerifyXdata: unit -> unit

val migrateWriteXdata: unit -> unit

val migrateVerifyXdata: unit -> unit

val listXdata: unit -> unit

val showXdata: unit -> unit

val stripXdata: unit -> unit

val dbgClear: unit -> unit

val showByHandle: unit -> unit
