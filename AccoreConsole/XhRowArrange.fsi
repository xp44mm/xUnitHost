/// 用途：按句柄清单把 PID_ELEMENT_ROW 表行集中成一列，另存 DWG 并独立核验。
/// 调用：NETLOAD 后脚本里跑 XH_ROW_ARRANGE，或 Initialize 自动执行。
module AccoreConsole.XhRowArrange

val arrange: unit -> unit
val verify: unit -> unit
