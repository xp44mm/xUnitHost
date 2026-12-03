/// 用途：插件加载与数据库状态探测，写报告行。
/// 调用：Probe.banner()；Probe.database()；Probe.line label value。

module AccoreConsole.Probe

val line: label: string -> value: string -> unit

val banner: unit -> unit

val database: unit -> unit
