/// 用途：Excel 挂回、恢复、批读批写的 Task 入口。
/// 调用：GetApplicationAsync pid 挂回；GetOrCreateApplicationAsync()；RestoreExcelAsync()；批量用 BeginBatchAsync → OpenBatchBookAsync → ReadCellsAsync / WriteCellsAsync → FinishBatchAsync。

module ExcelHost.ExcelTask

val GetApplicationAsync:
  pid: int ->
    System.Threading.Tasks.Task<Microsoft.Office.Interop.Excel.Application>

val getOrCreateOnSta: unit -> Microsoft.Office.Interop.Excel.Application

val GetOrCreateApplicationAsync:
  unit ->
    System.Threading.Tasks.Task<Microsoft.Office.Interop.Excel.Application>

type RestoreResult =
    {
      ClosedPids: int list
      Pid: int
      XllOk: bool
      VstoConnected: bool
      Detail: string
    }

val RestoreExcelAsync: unit -> System.Threading.Tasks.Task<RestoreResult>

type BatchSession =
    {
      App: Microsoft.Office.Interop.Excel.Application
      Pid: int
      
      StartedMs: int64
      
      Owned: bool
      Entry: string
      
      AlertsBefore: bool
    }

val EnsureXllAsync: session: BatchSession -> System.Threading.Tasks.Task<bool>

type CellEntry =
    {
      Sheet: string
      Address: string
      Value: string
      Formula: string
      HasFormula: bool
    }

type BookSnapshot =
    {
      Path: string
      Sheets: string list
      Cells: CellEntry list
    }
    
    member ToText: unit -> string

type WriteCommand =
    {
      Sheet: string
      Address: string
      Value: obj
    }

type WriteReceipt =
    {
      Sheet: string
      Address: string
      Before: string
      After: string
    }

type BatchWriteResult =
    {
      Path: string
      Backup: string
      Receipts: WriteReceipt list
      Snapshot: BookSnapshot
    }

val ReadBookAsync: path: string -> System.Threading.Tasks.Task<BookSnapshot>

val BatchWriteAndReadAsync:
  path: string ->
    writes: WriteCommand list -> System.Threading.Tasks.Task<BatchWriteResult>

type BatchEntry =
    
    | StartOwn
    
    | BorrowRunning of pid: int option
    
    | AlreadyOpen of pid: int
    
    | Resume of pid: int * startedMs: int64 * owned: bool * alertsBefore: bool

type BatchBook =
    {
      Session: BatchSession
      Path: string
      Book: Microsoft.Office.Interop.Excel.Workbook
      
      OpenedByUs: bool
    }

type BatchFinish =
    {
      Pid: int
      Owned: bool
      Quit: bool
      Note: string
    }

val BeginBatchAsync:
  entry: BatchEntry -> System.Threading.Tasks.Task<BatchSession>

val OpenBatchBookAsync:
  session: BatchSession ->
    path: string -> System.Threading.Tasks.Task<BatchBook>

val FindOpenBatchBookAsync:
  session: BatchSession ->
    path: string -> System.Threading.Tasks.Task<BatchBook>

val ReadCellsAsync:
  book: BatchBook ->
    targets: (string * string) list ->
    System.Threading.Tasks.Task<CellEntry list>

val WriteCellsAsync:
  book: BatchBook ->
    writes: WriteCommand list -> System.Threading.Tasks.Task<WriteReceipt list>

val SaveBatchBookAsync: book: BatchBook -> System.Threading.Tasks.Task<unit>

val CloseBatchBookAsync:
  book: BatchBook -> save: bool -> System.Threading.Tasks.Task<unit>

val CloseOpenedBookAsync:
  session: BatchSession ->
    path: string -> save: bool -> System.Threading.Tasks.Task<unit>

val FinishBatchAsync:
  session: BatchSession -> System.Threading.Tasks.Task<BatchFinish>
