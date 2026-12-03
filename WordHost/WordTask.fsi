/// 用途：按 PID 挂回 Word 的标准 Task 入口。
/// 调用：WordTask.GetApplicationAsync pid |> Async.AwaitTask（或 await）。

module WordHost.WordTask

val GetApplicationAsync:
  pid: int ->
    System.Threading.Tasks.Task<Microsoft.Office.Interop.Word.Application>
