/// 用途：在固定 STA 上装 COM 忙碌重试过滤器，避免“服务器忙”直接失败。
/// 调用：STA 启动时 install()；诊断用 rejectedCount() / lastWait()；收尾 uninstall()。

module OsHost.ComFilter

[<System.Runtime.InteropServices.ComImport;
  System.Runtime.InteropServices.Guid ("00000016-0000-0000-C000-000000000046");
  System.Runtime.InteropServices.InterfaceType
  (enum<System.Runtime.InteropServices.ComInterfaceType> (1))>]
type IMessageFilter =
    
    [<System.Runtime.InteropServices.PreserveSig>]
    abstract HandleInComingCall: int * nativeint * int * nativeint -> int
    
    [<System.Runtime.InteropServices.PreserveSig>]
    abstract MessagePending: nativeint * int * int -> int
    
    [<System.Runtime.InteropServices.PreserveSig>]
    abstract RetryRejectedCall: nativeint * int * int -> int

val CoRegisterMessageFilter: IMessageFilter * byref<nativeint> -> int

val rejectedCount: unit -> int

val lastWait: unit -> int

val install: unit -> unit

val uninstall: unit -> unit
