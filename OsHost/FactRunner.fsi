/// 用途：Fact 编排辅助：进程现场快照、前后差异、跑法参数与结果汇报。
/// 调用：findRoot start 定位根；defaults 配参数；snapshot() 前后取样；added before after 算新增；describe outcome 生成报告。

[<RequireQualifiedAccess>]
module OsHost.FactRunner

val images: string list

type Options =
    {
      
      Method: string
      
      All: bool
      
      Build: bool
      
      StartDirectory: string
    }

val defaults: Options

type Row =
    {
      Image: string
      Pid: int
    }

type Outcome =
    {
      
      Before: Row list
      
      Added: Row list
      
      BuildExitCode: int
      
      ExitCode: int
    }

val snapshot: unit -> Row list

val added: before: Row list -> after: Row list -> Row list

val findRoot: start: string -> string option

val describe: o: Outcome -> string list

val run: opts: Options -> System.Threading.Tasks.Task<Result<Outcome,string>>
