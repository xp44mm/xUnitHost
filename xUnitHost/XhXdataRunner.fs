/// 块定义 Xdata 的**主机侧驱动**：起 accoreconsole 无头跑 acadmgd 插件的 XH_XD_* 命令。
///
/// 两种模式：
///   Dump  —— 导出块定义内部实体几何（XH_XD_DUMP），只读副本；
///   Write —— 按 recipe 写 Xdata 并读回（XH_XD_WRITE），改副本 + QSAVE。
/// 原件从头到尾只读；改的是 %TEMP% 里的副本。返回副本路径供调用方核对/拷回。
///
/// 沿用 DwgProbeHost / PidApply 的踩坑结论：路径正斜杠、scr 纯 ASCII+CRLF、
/// stdout UTF-16LE 按字节落盘、命令名直接写命令行、netload 后跑命令。
namespace XUnitHost

open System
open System.Diagnostics
open System.IO
open System.Text
open System.Threading.Tasks
open OsHost

module internal XhXdataRunner =

    type Mode =
        /// 导出指定块（竖线分隔；空=全部非匿名块）
        | Dump of blockFilter: string
        /// 写 Xdata；recipe 每行见 XhXdata.parseRecipeLine
        | Write of recipeText: string
        /// 独立持久化验证：重开图纸读 Xdata 核对（只读，不 QSAVE）
        | Verify of recipeText: string
        /// 读指定块 Xdata，按原始组码逐行打印（只读，不 QSAVE）
        | Show of blockFilter: string
        /// 紧凑导出块定义接入点：一行一个块 `X|块名|KIND|px,py|dx,dy|…`（只读，不 QSAVE）
        | Ports of blockFilter: string
        /// 删除块定义上非 PID_PORTS 的系统 Xdata（改副本 + QSAVE）
        | Strip
        /// 诊断：整体清空指定块的 XData（改副本 + QSAVE）
        | Clear of blockName: string
        /// 从库图替换块定义实体 + 写入 PID_PORTS Xdata（recipe 每行 目标块|源图|源块）
        | Swap of recipeText: string
        /// 只读清点块定义内属性定义（XH_ATTR_DUMP；空=全部非匿名块）
        | AttrDump of blockFilter: string
        /// 删除块定义内所有 AttributeDefinition（XH_ATTR_DEL；改副本 + QSAVE）
        | AttrDelete of blockFilter: string
        /// 只读清点块参照上的属性（XH_ATTRREF_DUMP；空=全部块）
        | RefAttrDump of blockFilter: string
        /// 删除块参照上指定 tag 的属性（XH_ATTRREF_DEL；改副本 + QSAVE）
        | RefAttrDelete of blockFilter: string * tag: string

    type Result =
        { Work: string
          Copy: string
          Log: string
          Script: string
          Stdout: string
          ExitCode: int
          TimedOut: bool
          ConsoleDone: bool
          ConsoleTail: string
          Lines: string[] }

    let consolePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_ACCORECONSOLE" with
        | null
        | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        | value -> value.Trim([| '"' |])

    let pluginPath () =
        let root =
            Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."))

        Path.Combine(root, "AcadMgdHost", "bin", "Debug", "netstandard2.0", "AcadMgdHost.dll")

    let private posix (path: string) = path.Replace('\\', '/')

    let private workDir (tag: string) =
        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-xdata-" + tag)
        Directory.CreateDirectory dir |> ignore
        dir

    let private isUtf16 (path: string) =
        let raw = File.ReadAllBytes path
        let oddZeros = [ 1 .. 2 .. min (raw.Length - 1) 199 ] |> List.filter (fun i -> raw.[i] = 0uy) |> List.length
        raw.Length >= 4 && oddZeros >= 50

    /// 在副本上执行。source 只读；结果副本留在 work 里供核对/拷回。
    let runAsync (mode: Mode) (source: string) : Task<Result> = task {
        let tag =
            match mode with
            | Dump _ -> "Dump"
            | Write _ -> "Write"
            | Verify _ -> "Verify"
            | Show _ -> "Show"
            | Ports _ -> "Ports"
            | Strip -> "Strip"
            | Clear _ -> "Clear"
            | Swap _ -> "Swap"
            | AttrDump _ -> "AttrDump"
            | AttrDelete _ -> "AttrDel"
            | RefAttrDump _ -> "RefAttrDump"
            | RefAttrDelete _ -> "RefAttrDel"

        let work = workDir tag
        let copy = Path.Combine(work, "work.dwg")
        let recipe = Path.Combine(work, "recipe.txt")
        let scr = Path.Combine(work, "run.scr")
        let log = Path.Combine(work, "result.txt")
        let stdoutPath = Path.Combine(work, "stdout.bin")

        for path in [ copy; recipe; scr; log; stdoutPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, copy, true)
        File.SetAttributes(copy, FileAttributes.Normal)

        let dll = pluginPath ()
        let command, envSetup, save =
            match mode with
            | Dump filter ->
                "XH_XD_DUMP", [ "XH_XD_BLOCKS", filter ], false
            | Write recipeText ->
                File.WriteAllText(recipe, recipeText, Encoding.UTF8)
                "XH_XD_WRITE", [ "XH_XD_RECIPE", recipe ], true
            | Verify recipeText ->
                File.WriteAllText(recipe, recipeText, Encoding.UTF8)
                "XH_XD_VERIFY", [ "XH_XD_RECIPE", recipe ], false
            | Show blockFilter ->
                "XH_XD_SHOW", [ "XH_XD_BLOCKS", blockFilter ], false
            | Ports blockFilter ->
                "XH_XD_LIST", [ "XH_XD_BLOCKS", blockFilter ], false
            | Strip ->
                "XH_XD_STRIP", [], true
            | Clear blockName ->
                "XH_XD_CLR", [ "XH_XD_BLOCKS", blockName ], true
            | Swap recipeText ->
                File.WriteAllText(recipe, recipeText, Encoding.UTF8)
                "XH_BLK_REPLACE", [ "XH_BLK_RECIPE", recipe ], true
            | AttrDump blockFilter ->
                "XH_ATTR_DUMP", [ "XH_ATTR_BLOCKS", blockFilter ], false
            | AttrDelete blockFilter ->
                "XH_ATTR_DEL", [ "XH_ATTR_BLOCKS", blockFilter ], true
            | RefAttrDump blockFilter ->
                "XH_ATTRREF_DUMP", [ "XH_ATTRREF_BLOCKS", blockFilter ], false
            | RefAttrDelete (blockFilter, tag) ->
                "XH_ATTRREF_DEL", [ "XH_ATTRREF_BLOCKS", blockFilter; "XH_ATTRREF_TAG", tag ], true

        let scriptLines =
            [ "(setvar \"secureload\" 0)"
              "(setvar \"filedia\" 0)"
              sprintf "(command \"_.netload\" \"%s\")" (posix dll)
              command
              (if save then "_.QSAVE" else "")
              "_.quit _y" ]
            |> List.filter (fun s -> s <> "")

        File.WriteAllText(scr, String.concat "\r\n" scriptLines + "\r\n", Encoding.ASCII)

        let psi = ProcessStartInfo(consolePath ())
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" copy scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true
        psi.EnvironmentVariables.["ACADMGDHOST_LOG"] <- log
        psi.EnvironmentVariables.["ACADMGDHOST_AUTORUN"] <- "0"
        for k, v in envSetup do psi.EnvironmentVariables.[k] <- v

        use proc = Process.Start psi
        use outFs = File.Create stdoutPath
        let sink = proc.StandardOutput.BaseStream.CopyToAsync outFs
        let sinkErr = proc.StandardError.BaseStream.CopyToAsync Stream.Null
        let exitTask = proc.WaitForExitAsync()
        let! _ = Task.WhenAny(exitTask, Task.Delay(180000))
        let timedOut = not exitTask.IsCompleted
        if timedOut then proc.Kill(true)
        do! exitTask
        do! Task.WhenAll([| sink; sinkErr |])
        outFs.Flush()
        outFs.Dispose()

        let! _, lines =
            if File.Exists log then TextFile.decodeAllLinesAsync log
            else Task.FromResult<string * string[]>(("(无日志)", [||]))

        // 日志里出现 DONE 标记 = 命令真的跑完了（stdout 命令名一定出现，不能当完成证据）
        let consoleDone = lines |> Array.exists (fun l -> l.Contains "DONE" || l.Contains "ERR ")
        let tail = lines |> Array.rev |> Array.truncate 5 |> Array.rev |> String.concat " | "

        return
            { Work = work
              Copy = copy
              Log = log
              Script = scr
              Stdout = stdoutPath
              ExitCode = proc.ExitCode
              TimedOut = timedOut
              ConsoleDone = consoleDone
              ConsoleTail = tail
              Lines = lines }
    }
