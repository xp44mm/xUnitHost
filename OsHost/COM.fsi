/// 用途：COM/ROT 底层入口：按 ProgID 找运行实例、新建实例、登记/撤销 ROT 名、列 ROT 条目。
/// 调用：Com.running ["Word.Application"]；Com.create progIds；runningEntries()；register/revoke 管理 ROT 名。

[<RequireQualifiedAccess>]
module OsHost.Com

val CLSIDFromProgID: progId: string * clsid: byref<System.Guid> -> int

val GetActiveObject:
  clsid: byref<System.Guid> * reserved: nativeint * punk: byref<nativeint> ->
    int

val CoCreateInstance:
  clsid: byref<System.Guid> * outer: nativeint * context: uint32 *
  iid: byref<System.Guid> * punk: byref<nativeint> -> int

val GetRunningObjectTable: reserved: int * pprot: byref<nativeint> -> int

val CreateItemMoniker:
  delim: string * name: string * ppmk: byref<nativeint> -> int

val running: progIds: string list -> obj option

val create: progIds: string list -> obj

val CreateBindCtx: reserved: int * ppbc: byref<nativeint> -> int

val runningEntries: unit -> (string * obj) list

val runningAt: rotName: string -> obj option

val register: rotName: string -> value: obj -> Result<int,string>

val revoke: cookie: int -> unit
