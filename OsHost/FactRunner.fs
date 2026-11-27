/// 跑 Fact 的编排：找根 → 编译 → 起 xUnitHost.exe → 对比现场。
/// 对应原 scripts/run-facts.sh 的职责，供 xUnitHost 的 Fact 或命令行入口调用。
[<RequireQualifiedAccess>]
module OsHost.FactRunner

open System
open System.Diagnostics
open System.IO
open System.Threading.Tasks

/// 现场里会统计的映像（不带 .exe）：用户手上的实例与本次新起的分开报。
let images = [ "WINWORD"; "EXCEL"; "acad" ]

type Options =
    { /// 对应 -method；All=true 时忽略
      Method: string
      /// 全量跑（对应 -a）
      All: bool
      /// 是否先编译（对应缺少 -n）
      Build: bool
      /// 从这个目录向上找 xUnitHost.slnx
      StartDirectory: string }

let defaults =
    { Method = "*"
      All = false
      Build = true
      StartDirectory = AppContext.BaseDirectory }

type Row = { Image: string; Pid: int }

type Outcome =
    { /// 跑之前就在的（用户手上的，测试没碰）
      Before: Row list
      /// 跑完新出现的（自己起的，默认留着交差）
      Added: Row list
      /// 编译退出码；未编译时为 0
      BuildExitCode: int
      /// 测试进程退出码
      ExitCode: int }

/// 当前现场：三个映像的现成进程
let snapshot () : Row list =
    [ for image in images do
          for pid in OsHost.Process.ids image |> Set.toList do
              { Image = image; Pid = pid } ]
    |> List.sortBy(fun r -> r.Image, r.Pid)

/// after 里相对 before 新出现的进程（按 pid 判）
let added (before: Row list) (after: Row list) : Row list =
    let known = before |> List.map(fun r -> r.Pid) |> Set.ofList
    after |> List.filter(fun r -> not (known.Contains r.Pid))

/// 从 start 向上找含 xUnitHost.slnx 的目录；找不到返回 None
let findRoot (start: string) : string option =
    let rec up (dir: DirectoryInfo) =
        if isNull dir then
            None
        elif File.Exists(Path.Combine(dir.FullName, "xUnitHost.slnx")) then
            Some dir.FullName
        else
            up dir.Parent

    if Directory.Exists start then
        up (DirectoryInfo start)
    elif File.Exists start then
        up (FileInfo(start).Directory)
    else
        up (DirectoryInfo start)

let private runSync (fileName: string) (args: string) (workDir: string) : int =
    use p = new Process()
    p.StartInfo.FileName <- fileName
    p.StartInfo.Arguments <- args
    p.StartInfo.WorkingDirectory <- workDir
    p.StartInfo.UseShellExecute <- false

    if not (p.Start()) then
        -1
    else
        p.WaitForExit()
        p.ExitCode

/// 「现场」段落，供 Report.line 直接写
let describe (o: Outcome) : string list =
    [ if not o.Before.IsEmpty then
          yield "开始前就开着（你手上的，测试没碰）："
          for r in o.Before do
              yield sprintf "  %s.exe (%d)" r.Image r.Pid

      if o.Added.IsEmpty then
          yield "跑完没多出任何进程"
      else
          yield "跑完多出来的（自己起的实例默认留着交差；确认不是意外泄漏即可）："
          for r in o.Added do
              yield sprintf "  %s.exe (%d)" r.Image r.Pid ]

/// 编译 → 跑 → 对比现场。找不到根、编译失败、exe 不存在都返回 Error。
/// 根先按 StartDirectory 向上找，找不到再试当前工作目录（FSI 等宿主的 BaseDirectory 不在仓库里）。
let run (opts: Options) : Task<Result<Outcome, string>> =
    let root =
        match findRoot opts.StartDirectory with
        | Some r -> Some r
        | None -> findRoot (Directory.GetCurrentDirectory())

    Task.Run(fun () ->
        match root with
        | None -> Error(sprintf "找不到 xUnitHost.slnx（从 %s 与当前目录向上找）" opts.StartDirectory)
        | Some root ->
            let sln = Path.Combine(root, "xUnitHost.slnx")
            let exe = Path.Combine(root, "xUnitHost", "bin", "Debug", "net10.0", "xUnitHost.exe")
            let before = snapshot ()

            let buildCode =
                if opts.Build then
                    Console.Out.WriteLine(sprintf "编译：%s" root)
                    runSync "dotnet" (sprintf "build \"%s\" -v q" sln) root
                else
                    0

            if opts.Build && buildCode <> 0 then
                Error(sprintf "编译失败，先修代码（退出码 %d）" buildCode)
            elif not (File.Exists exe) then
                Error(sprintf "找不到 %s（先编译一次）" exe)
            else
                let args =
                    if opts.All then
                        "-noColor -showLiveOutput"
                    else
                        sprintf "-method \"%s\" -noColor -showLiveOutput" opts.Method

                let code = runSync exe args root
                let after = snapshot ()

                Ok
                    { Before = before
                      Added = added before after
                      BuildExitCode = buildCode
                      ExitCode = code })
