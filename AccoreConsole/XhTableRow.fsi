/// 用途：表行块定义与校验。
/// 调用：define() 建块；verify() 校验；尺寸取 BlockName / RowHeight / TextHeight / Margin 等常量。

module AccoreConsole.XhTableRow

val fields: (string * string * float) list

[<Literal>]
val BlockName: string = "TABLE_ROW"

[<Literal>]
val RowHeight: float = 4.0

[<Literal>]
val TextHeight: float = 3.0

[<Literal>]
val Margin: float = 0.5

val define: unit -> unit

val verify: unit -> unit
