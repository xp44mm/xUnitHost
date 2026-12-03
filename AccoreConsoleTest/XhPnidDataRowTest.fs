/// PNID_DATA_ROW 块定义真机 Fact：外部起 accoreconsole → NETLOAD 插件 → 只读转储参考块 → 定义新块 → 独立重开核验。
/// 原图只读；副本进 %TEMP%；输出 DWG 由 XUNITHOST_PNIDROW_OUT 指定；最后备份原件再落盘。
namespace AccoreConsoleTest

open System
open System.Diagnostics
open System.Globalization
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type XhPnidDataRowTest(output: ITestOutputHelper) =

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    /// 起一次 accoreconsole：NETLOAD 插件 → 执行一条命令 → 读插件日志。
    let runPlugin (commandLines: string list) (extras: (string * string) list) (sourceOverride: string) : Task<string[]> = task {
        let source = if String.IsNullOrWhiteSpace sourceOverride then DwgProbe.targetDwg () else sourceOverride
        let dll =
            Path.GetFullPath(
                Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "AccoreConsole", "bin", "Debug", "netstandard2.0", "AccoreConsole.dll")
            )

        if source = "" || not (File.Exists source) then
            Assert.Skip("设 XUNITHOST_DWG=<源图.dwg>")
        if not (File.Exists dll) then
            Assert.Skip("插件还没编译：" + dll)

        Report.line output "源图" source
        Report.line output "插件" dll

        let work = Path.Combine(Path.GetTempPath(), "AccoreConsole-pnidrow")
        Directory.CreateDirectory work |> ignore

        let seed = Path.Combine(work, "source.dwg")
        let scr = Path.Combine(work, "run.scr")
        let log = Path.Combine(work, "plugin.log")
        let stdoutPath = Path.Combine(work, "acad-stdout.bin")
        let stderrPath = Path.Combine(work, "acad-stderr.bin")

        for path in [ seed; scr; log; stdoutPath; stderrPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, seed, true)
        File.SetAttributes(seed, FileAttributes.Normal)

        let script =
            [ "(setvar \"secureload\" 0)"
              "(setvar \"filedia\" 0)"
              sprintf "(command \"_.netload\" \"%s\")" (dll.Replace('\\', '/')) ]
            @ commandLines @ [ "_.quit _y" ]
            |> String.concat "\r\n"

        File.WriteAllText(scr, script + "\r\n", Encoding.ASCII)

        let psi = ProcessStartInfo(DwgProbe.consolePath ())
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" seed scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true
        psi.EnvironmentVariables.["ACADMGDHOST_LOG"] <- log
        psi.EnvironmentVariables.["ACADMGDHOST_AUTORUN"] <- "0"

        for key, value in extras do
            psi.EnvironmentVariables.[key] <- value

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

        Report.line output "退出码" (string proc.ExitCode)
        Report.line output "超时" (string timedOut)
        Should.equal false timedOut
        Should.equal 0 proc.ExitCode

        // 插件日志是约定的 UTF-8 + BOM：按已知编码直读，不探测
        let lines = if File.Exists log then PluginLog.readLines log else [||]

        Report.line2 output "日志" "编码" "utf-8-bom（约定，直读不探测）"
        Report.line2 output "日志" "行数" (string lines.Length)

        for row in lines do
            Report.line2 output "日志" "" row

        Should.equal true (lines |> Array.exists (fun row -> row.Contains "loaded"))
        return lines
    }

    [<GuardedFact>]
    member this.``参考块 PID_ELEMENT_ROW 结构只读转储``() : Task = task {
        Report.title output "参考块　PID_ELEMENT_ROW 结构只读转储（副本，不落盘）"

        let! lines =
            runPlugin
                [ "XH_ELROW_DUMP" ]
                [ "XH_ELROW_BLOCKS", "PID_ELEMENT_ROW" ]
                ""

        let errs = lines |> Array.filter (fun row -> row.Contains "ERR")
        Should.equal 0 errs.Length
        Should.equal true (lines |> Array.exists (fun row -> row.Contains "ELROW" && row.Contains "BLOCK|"))
        Should.equal true (lines |> Array.exists (fun row -> row.Contains "elrow" && row.Contains "DONE"))
        Report.conclusion output (sprintf "通过：参考块转储 %d 行，0 错误" lines.Length)
    }

    [<GuardedFact>]
    member this.``PNID_DATA_ROW 块定义 副本核验并落盘``() : Task = task {
        Report.title output "PNID_DATA_ROW　9 列居中 / 字高 3（副本核验 + 备份落盘）"

        let source = DwgProbe.targetDwg ()

        if source = "" || not (File.Exists source) then
            Assert.Skip("设 XUNITHOST_DWG=<源图.dwg>")

        let work = Path.Combine(Path.GetTempPath(), "AccoreConsole-pnidrow")
        Directory.CreateDirectory work |> ignore

        let out =
            match env "XUNITHOST_PNIDROW_OUT" with
            | "" -> Path.Combine(work, "defined.dwg")
            | v -> v

        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")

        let backup =
            match env "XUNITHOST_PNIDROW_BACKUP" with
            | "" ->
                Path.Combine(
                    Path.GetDirectoryName source,
                    Path.GetFileNameWithoutExtension source + "-bak" + stamp + ".dwg"
                )
            | v -> v

        let commit =
            match env "XUNITHOST_PNIDROW_COMMIT" with
            | "" | "1" | "true" -> true
            | _ -> false

        let before = Report.procIds "accoreconsole"
        Report.line output "输出图" out
        Report.line output "备份图" backup
        Report.line output "落盘" (string commit)

        // ① 副本里定义块
        let! defLines =
            runPlugin
                [ "XH_PNIDROW_DEFINE" ]
                [ "XH_PNIDROW_OUT", out ]
                ""

        let defOk = defLines |> Array.exists (fun r -> r.Contains "] pnidrow" && r.Contains "OK|PNID_DATA_ROW")
        let defErrs = defLines |> Array.filter (fun r -> r.Contains "ERR")

        for r in defErrs do
            Report.line2 output "定义错误" "" r

        Should.equal true defOk
        Should.equal 0 defErrs.Length
        Should.equal true (File.Exists out && FileInfo(out).Length > 0L)
        Report.line output "输出大小" (string (FileInfo(out).Length))

        // ② 独立进程重开输出图核验
        let! verLines =
            runPlugin
                [ "XH_PNIDROW_VERIFY" ]
                [ "XH_PNIDROW_OUT", out ]
                out

        let verOk = verLines |> Array.exists (fun r -> r.Contains "] verify" && r.Contains "OK=true")
        let vRows = verLines |> Array.filter (fun r -> r.Contains "] V ")
        let diffRows = verLines |> Array.filter (fun r -> r.Contains "DIFF|")

        for r in diffRows do
            Report.line2 output "差异" "" r

        Should.equal true verOk
        Should.equal 0 diffRows.Length
        Should.equal 9 vRows.Length

        // 列边界 0/20/40/60/72/82/92/102/130/150 → 居中 X
        let wanted =
            [ "SYSTEM", "系统", "3", "20", "10"
              "TAG", "标记", "3", "20", "30"
              "DESCRIPTION", "描述", "3", "20", "50"
              "SERVICE", "介质", "3", "12", "66"
              "SIZE", "尺寸", "3", "10", "77"
              "MATERIAL", "材质", "3", "10", "87"
              "PRESSURE", "压力", "3", "10", "97"
              "SPECIFICATION", "规格", "3", "28", "116"
              "REMARK", "备注", "3", "20", "140" ]

        for tag, prompt, h, fl, cx in wanted do
            match vRows |> Array.tryFind (fun row -> row.Contains(tag + "|" + prompt + "|")) with
            | None -> failwithf "读回缺属性：%s" tag
            | Some row ->
                Report.line2 output "读回属性" tag row
                Should.equal true (row.Contains(tag + "|" + prompt + "|" + h + "|" + fl + "|"))
                Should.equal true (row.Contains("|" + cx + ","))

        // ③ 备份原件后落盘，再独立重开复核
        if commit then
            File.Copy(source, backup, true)
            File.Copy(out, source, true)
            Report.line output "原件大小" (string (FileInfo(source).Length))

            let! finalLines =
                runPlugin
                    [ "XH_PNIDROW_VERIFY" ]
                    [ "XH_PNIDROW_OUT", source ]
                    source

            let finalOk =
                finalLines
                |> Array.exists (fun r -> r.Contains "] verify" && r.Contains "OK=true")

            Should.equal true finalOk
            Report.line output "落盘复核" "通过（独立重开）"
        else
            Report.line output "落盘复核" "未落盘（XUNITHOST_PNIDROW_COMMIT=0）"

        let leftovers = Set.difference (Report.procIds "accoreconsole") before
        Report.line output "现场" (if leftovers.IsEmpty then "无新增 accoreconsole 残留" else string leftovers)
        Should.equal Set.empty<int> leftovers

        Report.conclusion output (sprintf "通过：PNID_DATA_ROW 9 属性居中字高 3、宽 150，核验 0 差异；备份 %s" backup)
    }
