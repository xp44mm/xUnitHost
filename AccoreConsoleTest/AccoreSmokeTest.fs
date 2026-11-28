/// 插件 AccoreConsole.dll 的真机冒烟：验证 NETLOAD 后 mgd 侧能打开块定义表。
///
/// 只读：复制 XUNITHOST_DWG 到 %TEMP%，脚本与日志也只写 %TEMP%；
/// 原图不动，也不碰用户开着的 acad.exe（走独立 accoreconsole）。
namespace AccoreConsoleTest

open System
open System.Diagnostics
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type AccoreSmokeTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``插件 mgd 块定义表获取 冒烟``() : Task = task {
        Report.title output "AccoreConsole 插件　mgd 块定义表获取（只读冒烟）"

        let source = DwgProbe.targetDwg ()
        if String.IsNullOrWhiteSpace source || not (File.Exists source) then
            Assert.Skip("设 XUNITHOST_DWG=<待验证.dwg>，且文件必须存在")

        let before = Report.procIds "accoreconsole"
        let work = Path.Combine(Path.GetTempPath(), "AccoreConsole-smoke")
        Directory.CreateDirectory work |> ignore

        let seed = Path.Combine(work, "seed.dwg")
        let scr = Path.Combine(work, "netload.scr")
        let log = Path.Combine(work, "plugin.log")
        let stdoutPath = Path.Combine(work, "acad-stdout.bin")
        let stderrPath = Path.Combine(work, "acad-stderr.bin")
        // NETLOAD 必须从插件自己的输出目录加载：那里有 System.Memory / System.Buffers 等
        // netstandard2.0 依赖。AccoreConsoleTest 的 bin 里没有这些副本，加载会静默失败。
        let root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."))
        let dll = Path.Combine(root, "AccoreConsole", "bin", "Debug", "netstandard2.0", "AccoreConsole.dll")

        for path in [ seed; scr; log; stdoutPath; stderrPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, seed, true)
        File.SetAttributes(seed, FileAttributes.Normal)

        let dllPosix = dll.Replace('\\', '/')

        let script =
            [ "(setvar \"secureload\" 0)"
              "(setvar \"filedia\" 0)"
              sprintf "(command \"_.netload\" \"%s\")" dllPosix
              "XH_HELLO"
              "XH_DB"
              "XH_XD_DUMP"
              "_.quit _y" ]
            |> String.concat "\r\n"

        // accoreconsole 按本地 ANSI 读 .scr：纯 ASCII + CRLF + 无 BOM
        File.WriteAllText(scr, script + "\r\n", Encoding.ASCII)

        Report.line output "源图" source
        Report.line output "副本" seed
        Report.line output "插件" dll
        Report.line output "日志" log

        for row in script.Split([| '\r'; '\n' |]) |> Array.filter (fun s -> s <> "") do
            Report.line2 output "脚本" "" row

        let psi = ProcessStartInfo(DwgProbe.consolePath ())
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" seed scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true
        // AUTORUN=0：Initialize 只报 loaded，命令是否注册全看下面的脚本行
        psi.EnvironmentVariables.["ACADMGDHOST_LOG"] <- log
        psi.EnvironmentVariables.["ACADMGDHOST_AUTORUN"] <- "0"

        use proc = Process.Start psi
        use outFs = File.Create stdoutPath
        use errFs = File.Create stderrPath
        let copyOut = proc.StandardOutput.BaseStream.CopyToAsync outFs
        let copyErr = proc.StandardError.BaseStream.CopyToAsync errFs

        let exitTask = proc.WaitForExitAsync()
        let! _ = Task.WhenAny(exitTask, Task.Delay(180000))
        let timedOut = not exitTask.IsCompleted
        if timedOut then proc.Kill(true)
        do! exitTask
        do! Task.WhenAll([| copyOut; copyErr |])
        outFs.Flush()
        errFs.Flush()
        outFs.Dispose()
        errFs.Dispose()

        let exitCode = proc.ExitCode
        let stderrText = File.ReadAllText(stderrPath, Encoding.Default)
        Report.line output "退出码" (string exitCode)
        Report.line output "stderr" (if String.IsNullOrWhiteSpace stderrText then "(空)" else stderrText.Trim())

        let! enc, lines =
            if File.Exists log then
                TextFile.decodeAllLinesAsync log
            else
                Task.FromResult<string * string[]>(("(无日志)", [||]))

        Report.line2 output "日志" "编码" enc
        Report.line2 output "日志" "行数" (string lines.Length)

        let contains (word: string) = lines |> Array.exists (fun row -> row.Contains word)
        let blocks = lines |> Array.filter (fun row -> row.Contains "] BLOCK ")
        let ents = lines |> Array.filter (fun row -> row.Contains "] E ")
        let errs =
            lines
            |> Array.filter (fun row ->
                (row.Contains "] dump" && row.Contains "ERR ") || row.Contains "读不了")

        Report.line2 output "块表" "BLOCK 行" (string blocks.Length)
        Report.line2 output "块表" "E 行" (string ents.Length)
        Report.line2 output "块表" "ERR 行" (string errs.Length)

        for row in errs do
            Report.line2 output "错误" "" row

        Report.line output "块定义（前 30）" ""

        for row in blocks |> Array.truncate 30 do
            Report.line2 output "BLOCK" "" (row.Trim())

        Should.equal false timedOut
        Should.equal 0 exitCode
        Should.equal true (contains "loaded")
        Should.equal true (contains "assembly")
        Should.equal true (contains "modelspace")
        Should.equal true (contains "] dump" && contains "DONE")
        Should.equal true (blocks.Length > 0)
        Should.equal 0 errs.Length

        let leftovers = Set.difference (Report.procIds "accoreconsole") before
        Report.line output "现场" (if leftovers.IsEmpty then "无新增 accoreconsole 残留" else string leftovers)
        Should.equal Set.empty<int> leftovers

        Report.conclusion output (sprintf "通过：AccoreConsole 插件可 NETLOAD，mgd 读到 %d 个块定义" blocks.Length)
    }

    [<GuardedFact>]
    member this.``插件 mgd 写命令 TABLE_ROW 冒烟``() : Task = task {
        Report.title output "AccoreConsole 插件　mgd 写命令 TABLE_ROW（副本）"

        let seedSource =
            match DwgProbe.targetDwg () with
            | null
            | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\Express\brkline.dwg"
            | value -> value.Trim([| '"' |])

        if not (File.Exists seedSource) then Assert.Skip("找不到种子 DWG：" + seedSource)

        let root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."))
        let dll = Path.Combine(root, "AccoreConsole", "bin", "Debug", "netstandard2.0", "AccoreConsole.dll")
        if not (File.Exists dll) then Assert.Skip("插件还没编译：" + dll)

        let before = Report.procIds "accoreconsole"
        let work = Path.Combine(Path.GetTempPath(), "AccoreConsole-write")
        Directory.CreateDirectory work |> ignore

        let seed = Path.Combine(work, "seed.dwg")
        let out = Path.Combine(work, "table-row.dwg")
        let scr = Path.Combine(work, "netload.scr")
        let log = Path.Combine(work, "plugin.log")

        for path in [ seed; out; scr; log ] do
            if File.Exists path then File.Delete path

        File.Copy(seedSource, seed, true)
        File.SetAttributes(seed, FileAttributes.Normal)

        let script =
            [ "(setvar \"secureload\" 0)"
              "(setvar \"filedia\" 0)"
              sprintf "(command \"_.netload\" \"%s\")" (dll.Replace('\\', '/'))
              "_.quit _y" ]
            |> String.concat "\r\n"

        File.WriteAllText(scr, script + "\r\n", Encoding.ASCII)

        Report.line output "插件" dll
        Report.line output "种子" seedSource
        Report.line output "输出" out

        let psi = ProcessStartInfo(DwgProbe.consolePath ())
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" seed scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true
        psi.EnvironmentVariables.["ACADMGDHOST_LOG"] <- log
        // CommandMethod 在无头控制台不注册；Initialize 直接跑 define + verify
        psi.EnvironmentVariables.["ACADMGDHOST_AUTORUN"] <- "0"
        psi.EnvironmentVariables.["XH_TBLROW_AUTORUN"] <- "1"
        psi.EnvironmentVariables.["XH_TBLROW_OUT"] <- out

        use proc = Process.Start psi
        let outTask = proc.StandardOutput.ReadToEndAsync()
        let errTask = proc.StandardError.ReadToEndAsync()
        let exitTask = proc.WaitForExitAsync()
        let! _ = Task.WhenAny(exitTask, Task.Delay(180000))
        let timedOut = not exitTask.IsCompleted
        if timedOut then proc.Kill(true)
        do! exitTask
        let! _ = Task.WhenAll<string>([| outTask; errTask |])

        let! enc, lines =
            if File.Exists log then TextFile.decodeAllLinesAsync log
            else Task.FromResult<string * string[]>(("(无日志)", [||]))

        Report.line2 output "日志" "编码" enc
        Report.line2 output "日志" "行数" (string lines.Length)

        for row in lines do
            Report.line2 output "插件日志" "" (row.Trim())

        let contains (word: string) = lines |> Array.exists (fun row -> row.Contains word)
        let errs = lines |> Array.filter (fun row -> row.Contains "ERR")

        Should.equal false timedOut
        Should.equal 0 proc.ExitCode
        Should.equal 0 errs.Length
        Should.equal true (contains "] tblrow" && contains "OK|TABLE_ROW")
        Should.equal true (contains "] verify" && contains "MATCH=true")
        Should.equal true (File.Exists out && FileInfo(out).Length > 0L)

        let leftovers = Set.difference (Report.procIds "accoreconsole") before
        Report.line output "现场" (if leftovers.IsEmpty then "无新增 accoreconsole 残留" else string leftovers)
        Should.equal Set.empty<int> leftovers

        Report.conclusion output "通过：插件写命令在副本里定义 TABLE_ROW 并独立重开核验"
    }
