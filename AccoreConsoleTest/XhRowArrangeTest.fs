/// 表行集中重排的真机 Fact：外部起 accoreconsole → NETLOAD 插件 → XH_ROW_ARRANGE → 读日志。
/// 原图只读（副本进 %TEMP%）；输出另存 DWG；再用 DwgProbe 独立重开核对顺序与坐标。
namespace AccoreConsoleTest

open System
open System.Diagnostics
open System.Globalization
open System.IO
open System.Text
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type XhRowArrangeTest(output: ITestOutputHelper) =

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let envNum (name: string) (fallback: float) =
        match Double.TryParse(env name, NumberStyles.Float, CultureInfo.InvariantCulture) with
        | true, v -> v
        | _ -> fallback

    [<GuardedFact>]
    member this.``表行重排 按系统流程顺序集中并独立复核``() : Task = task {
        Report.title output "表行重排　按清单顺序集中 PID_ELEMENT_ROW（副本 + 独立复核）"

        let source = DwgProbe.targetDwg ()
        let orderPath = env "XUNITHOST_ARRANGE_ORDER"
        let out = env "XUNITHOST_ARRANGE_OUT"
        let blockName = match env "XUNITHOST_ARRANGE_BLOCK" with "" -> "PID_ELEMENT_ROW" | v -> v
        let bx = envNum "XH_ARRANGE_BASE_X" 8100.0
        let by = envNum "XH_ARRANGE_BASE_Y" 2644.0
        let step = envNum "XH_ARRANGE_STEP_Y" 4.0

        if source = "" || not (File.Exists source) then
            Assert.Skip("设 XUNITHOST_DWG=<源图.dwg>")
        if orderPath = "" || not (File.Exists orderPath) then
            Assert.Skip("设 XUNITHOST_ARRANGE_ORDER=<句柄清单.txt>")
        if out = "" then
            Assert.Skip("设 XUNITHOST_ARRANGE_OUT=<输出.dwg>")

        let root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."))
        let dll = Path.Combine(root, "AccoreConsole", "bin", "Debug", "netstandard2.0", "AccoreConsole.dll")

        if not (File.Exists dll) then
            Assert.Skip("插件还没编译：" + dll)

        let before = Report.procIds "accoreconsole"
        let work = Path.Combine(Path.GetTempPath(), "AccoreConsole-rowarrange")
        Directory.CreateDirectory work |> ignore

        let seed = Path.Combine(work, "source.dwg")
        let scr = Path.Combine(work, "arrange.scr")
        let log = Path.Combine(work, "plugin.log")
        let stdoutPath = Path.Combine(work, "acad-stdout.bin")
        let stderrPath = Path.Combine(work, "acad-stderr.bin")

        for path in [ seed; scr; log; stdoutPath; stderrPath; out ] do
            if File.Exists path then File.Delete path

        File.Copy(source, seed, true)
        File.SetAttributes(seed, FileAttributes.Normal)

        let script =
            [ "(setvar \"secureload\" 0)"
              "(setvar \"filedia\" 0)"
              sprintf "(command \"_.netload\" \"%s\")" (dll.Replace('\\', '/'))
              "XH_ROW_ARRANGE"
              "_.quit _y" ]
            |> String.concat "\r\n"

        File.WriteAllText(scr, script + "\r\n", Encoding.ASCII)

        Report.line output "源图" source
        Report.line output "清单" orderPath
        Report.line output "输出" out
        Report.line output "插件" dll

        let psi = ProcessStartInfo(DwgProbe.consolePath ())
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" seed scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true
        psi.EnvironmentVariables.["ACADMGDHOST_LOG"] <- log
        psi.EnvironmentVariables.["ACADMGDHOST_AUTORUN"] <- "0"
        psi.EnvironmentVariables.["XH_ARRANGE_ORDER"] <- orderPath
        psi.EnvironmentVariables.["XH_ARRANGE_OUT"] <- out
        psi.EnvironmentVariables.["XH_ARRANGE_BLOCK"] <- blockName
        psi.EnvironmentVariables.["XH_ARRANGE_BASE_X"] <- string bx
        psi.EnvironmentVariables.["XH_ARRANGE_BASE_Y"] <- string by
        psi.EnvironmentVariables.["XH_ARRANGE_STEP_Y"] <- string step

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
        Report.line output "退出码" (string exitCode)

        // 插件日志是约定的 UTF-8 + BOM：按已知编码直读，不探测
        let lines = if File.Exists log then PluginLog.readLines log else [||]

        Report.line2 output "日志" "编码" "utf-8-bom（约定，直读不探测）"
        Report.line2 output "日志" "行数" (string lines.Length)

        let contains (word: string) = lines |> Array.exists (fun row -> row.Contains word)
        let errs = lines |> Array.filter (fun row -> row.Contains "ERR")
        let moved = lines |> Array.filter (fun row -> row.Contains "] ROW ")

        for row in errs do
            Report.line2 output "错误" "" row

        Should.equal false timedOut
        Should.equal 0 exitCode
        Should.equal true (contains "loaded")
        Should.equal true (lines |> Array.exists (fun row -> row.Contains "] arrange" && row.Contains "DONE|"))
        Should.equal true (lines |> Array.exists (fun row -> row.Contains "] verify" && row.Contains "DONE|"))
        Should.equal true (contains "OK=true")
        Should.equal 0 errs.Length
        Should.equal true (File.Exists out && FileInfo(out).Length > 0L)

        // 独立进程重开输出图：按 Y 倒序读回，核对句柄顺序与落点。
        let probe = DwgProbe.runAsync (DwgProbe.consolePath ()) out
        let! check = probe
        let reHandle = Regex(@"\(5 \. ([0-9A-Fa-f]+)\)")
        let rePoint = Regex(@"\(10 ([-\d.]+) ([-\d.]+)")
        let numOf (s: string) = Double.Parse(s, CultureInfo.InvariantCulture)

        let got =
            check.Sections.Entities
            |> List.choose (fun line ->
                if line.Contains("(0 . INSERT)") && line.Contains("(2 . " + blockName + ")") then
                    let h = reHandle.Match line
                    let p = rePoint.Match line
                    if h.Success && p.Success then
                        Some(h.Groups.[1].Value.ToUpperInvariant(), numOf p.Groups.[1].Value, numOf p.Groups.[2].Value)
                    else None
                else None)
            |> List.sortBy (fun (_, _, y) -> y)

        let wanted =
            File.ReadLines(orderPath, Encoding.Default)
            |> Seq.choose (fun line ->
                let m = Regex.Match(line, @"^\s*'?([0-9A-Fa-f]{2,16})\b")
                if m.Success then Some(m.Groups.[1].Value.ToUpperInvariant()) else None)
            |> List.ofSeq

        Report.line2 output "读回" "表行数" (string got.Length)
        Report.line2 output "清单" "表行数" (string wanted.Length)

        let failures = ResizeArray<string>()

        for i, h in wanted |> List.mapi (fun i h -> i, h) do
            match got |> List.tryItem i with
            | None -> failures.Add(sprintf "第%d行缺参照" (i + 1))
            | Some (gh, gx, gy) ->
                if gh <> h then failures.Add(sprintf "第%d行 句柄=%s 期望=%s" (i + 1) gh h)
                if abs (gx - bx) > 0.01 then failures.Add(sprintf "第%d行 X=%s" (i + 1) (string gx))
                let wy = by + float i * step
                if abs (gy - wy) > 0.01 then failures.Add(sprintf "第%d行 Y=%s 期望=%s" (i + 1) (string gy) (string wy))

        for f in failures do
            Report.line2 output "差异" "" f

        Should.equal wanted.Length got.Length
        Should.equal 0 failures.Count
        Should.equal moved.Length wanted.Length

        let leftovers = Set.difference (Report.procIds "accoreconsole") before
        Report.line output "现场" (if leftovers.IsEmpty then "无新增 accoreconsole 残留" else string leftovers)
        Should.equal Set.empty<int> leftovers

        Report.conclusion output (sprintf "通过：%d 个表行按清单顺序集中到 x=%s, y=%s..，输出 %s" got.Length (string bx) (string by) out)
    }
