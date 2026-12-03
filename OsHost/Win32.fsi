/// 用途：窗口到 PID、置前等 Win32 小工具。
/// 调用：pidOfWindow hwnd 得 option；bringToFront pid 置前。

[<RequireQualifiedAccess>]
module OsHost.Win32

val GetAncestor: hwnd: nativeint * flags: uint32 -> nativeint

val GetWindowThreadProcessId: hwnd: nativeint * pid: byref<uint32> -> uint32

val root: hwnd: nativeint -> nativeint

val pidOfWindow: hwnd: nativeint -> int option

[<Literal>]
val SwRestore: int = 9

val ShowWindow: hwnd: nativeint * cmdShow: int -> bool

val SetForegroundWindow: hwnd: nativeint -> bool

val bringToFront: pid: int -> bool
