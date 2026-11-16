/// 主机侧：用 ISO 公制模板（acadiso.dwt）新建一张图，把某个 .lin 文件里的**全部线型**
/// 加载进线型表，逐条画一段样本线 + 线型名，另存成一份成品 DWG。
///
/// 为什么走 accoreconsole（照 PidApply / DwgProbeHost 的结论）：
///   · 这是批量、可重复、要落盘的动作，不该占用户的图形窗口；
///   · accoreconsole 是同一套图形引擎（AutoCAD 2020 内核），只碰 %TEMP% 里的副本；
///   · 种子是 acadiso.dwt 的副本 —— 单位、图层、标注样式全是 ISO 公制那套。
///
/// 为什么「加载全部线型」交给 LISP 的原生命令，而不是自己逐个读定义：
///   `_.-LINETYPE _Load * <文件>` 就是 AutoCAD 自己的「加载」语义（通配符一次全载），
///   比自己解析图案、拼 spline/shape 组码可靠。绘制这一侧才由 LISP 逐行读文件取名字。
///
/// 已踩过的坑（沿用前两份的结论）：
///   · 复杂 LISP 写成独立源文件 `lisp/ltype-sheet.lsp`，F# 只读文件 + 替换路径占位符，
///     绝不在 F# 源码里拼脚本（一个多余的右括号就够让 accoreconsole 报一句无行号的错）；
///   · .lsp / .scr 纯 ASCII + CRLF 无 BOM（AutoCAD 2020 按本地 ANSI 读）；
///   · LISP 里路径必须正斜杠；含空格的路径（本机 acadiso.lin 在 "AutoCAD 2020" 目录下）
///     一律先复制到纯 ASCII 的临时目录再交给 LISP；
///   · accoreconsole 的 stdout 是 UTF-16LE 无 BOM，按原始字节落盘再判；
///   · 报告文件由 (write-line) 用本地 ANSI 写，交给 OsHost.TextFile 认编码。
namespace XUnitHost

open System
open System.Diagnostics
open System.IO
open System.Text
open System.Threading.Tasks
open OsHost

module LtypeSheet =

    /// 一次运行的全部物证（路径都留着，报告里要贴真实值）
    type Outcome =
        { Work: string
          /// /i 的种子（模板副本）
          Seed: string
          /// .lin 的副本（纯 ASCII 路径，LISP 直接读它）
          LinCopy: string
          Lisp: string
          Script: string
          Report: string
          /// LISP 里 SAVEAS 的落点（纯 ASCII 路径，稍后由调用方拷到中文目标）
          Saved: string
          Stdout: string
          ExitCode: int
          TimedOut: bool
          /// stdout 里看到 LISP 自己的收尾标记 = 脚本确实跑完了
          ConsoleDone: bool
          ConsoleTail: string
          Lines: string[] }

    let consolePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_ACCORECONSOLE" with
        | null
        | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        | value -> value.Trim([| '"' |])

    let private posix (path: string) = path.Replace('\\', '/')

    let private firstExisting (label: string) (candidates: string list) =
        match candidates |> List.tryFind File.Exists with
        | Some path -> path
        | None -> failwithf "找不到%s：%s" label (String.concat "｜" candidates)

    /// ISO 公制模板。本机 2020 把模板放在 LocalAppData（Roaming 里只有 Support）；
    /// 两个位置都试，Program Files 那份作最后兜底。
    let templatePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_LTYPE_TEMPLATE" with
        | null
        | "" ->
            let local = Environment.GetFolderPath Environment.SpecialFolder.LocalApplicationData
            let roaming = Environment.GetFolderPath Environment.SpecialFolder.ApplicationData

            firstExisting
                "acadiso.dwt（ISO 公制模板）"
                [ Path.Combine(local, @"Autodesk\AutoCAD 2020\R23.1\chs\Template\acadiso.dwt")
                  Path.Combine(roaming, @"Autodesk\AutoCAD 2020\R23.1\chs\Template\acadiso.dwt")
                  @"C:\Program Files\Autodesk\AutoCAD 2020\Template\acadiso.dwt" ]
        | value -> value.Trim([| '"' |])

    /// 线型定义文件。同样两处（Roaming\...\Support 是安装后复制过去的那一份）
    let linPath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_LTYPE_LIN" with
        | null
        | "" ->
            let roaming = Environment.GetFolderPath Environment.SpecialFolder.ApplicationData
            let local = Environment.GetFolderPath Environment.SpecialFolder.LocalApplicationData

            firstExisting
                "acadiso.lin"
                [ Path.Combine(roaming, @"Autodesk\AutoCAD 2020\R23.1\chs\Support\acadiso.lin")
                  Path.Combine(local, @"Autodesk\AutoCAD 2020\R23.1\chs\Support\acadiso.lin")
                  @"C:\Program Files\Autodesk\AutoCAD 2020\Support\acadiso.lin" ]
        | value -> value.Trim([| '"' |])

    /// LISP 正文住在独立源文件 `lisp/ltype-sheet.lsp`，不写在 F# 里。
    /// 复杂 LISP 用源文件：编辑器能查括号、能单独跑括号平衡检查；嵌在 F# 字符串里
    /// 拼出来的脚本，一个多余的右括号就只换来 accoreconsole 一句「输入的列表有缺陷」，
    /// 连行号都没有（事故已发生一次）。
    /// 找文件的顺序：可覆盖的环境变量 → 输出目录副本 → 源码目录（本机不部署也能跑）。
    let lispTemplatePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_LTYPE_LISP" with
        | null
        | "" ->
            firstExisting
                "LISP 源文件 ltype-sheet.lsp"
                [ Path.Combine(AppContext.BaseDirectory, "lisp", "ltype-sheet.lsp")
                  Path.Combine(__SOURCE_DIRECTORY__, "lisp", "ltype-sheet.lsp") ]
        | value -> value.Trim([| '"' |])

    /// 只读源文件 + 替换三个位置占位符；不在这里拼任何 LISP 语句。
    /// 报告行格式（`template` / `insunits` / `acadver` / `load sent` /
    /// `ltypes-in-table` / `ok <名> y=` / `fail <名>` / `drawn <n> bad <n>` /
    /// `saveas` / `done`）由 .lsp 自己负责，纯 ASCII（2020 按本地 ANSI 读）。
    /// 对外（不 private）只为让离线 Fact 能把正文过一遍语法闸门，别让 acad 去当第一个读者。
    let lispSource (template: string) (reportPath: string) (linPath: string) (savePath: string) =
        let body = File.ReadAllText(template, Encoding.ASCII)

        for token in [ "XH_OUT"; "XH_LIN"; "XH_SAVE" ] do
            if not (body.Contains token) then
                failwithf "LISP 源文件缺少占位符 %s：%s" token template

        body.Replace("XH_OUT", posix reportPath).Replace("XH_LIN", posix linPath).Replace("XH_SAVE", posix savePath)

    let private scriptSource (lispPath: string) =
        [ "(setvar \"secureload\" 0)"
          "(setvar \"filedia\" 0)"
          sprintf "(load \"%s\")" (posix lispPath)
          "_.quit _y" ]
        |> String.concat "\r\n"

    /// accoreconsole 的 stdout 是 UTF-16LE 且无 BOM：按字节认，顺便回报收尾标记
    let private diagnose (path: string) =
        let raw = if File.Exists path then File.ReadAllBytes path else [||]

        let oddZeros =
            [ 1 .. 2 .. max 0 (min (raw.Length - 1) 199) ]
            |> List.filter (fun i -> raw.[i] = 0uy)
            |> List.length

        let isUtf16 = raw.Length >= 4 && oddZeros >= 50
        let text = if isUtf16 then Encoding.Unicode.GetString raw else Encoding.UTF8.GetString raw

        let rows =
            text.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries)

        let tailText =
            rows |> Array.rev |> Array.truncate 4 |> Array.rev |> String.concat " | "

        let short = if tailText.Length > 220 then tailText.Substring(0, 220) + "…" else tailText
        text.Contains "XH-LTYPE-DONE", short

    /// 画一张新图：模板副本 → 加载 .lin 全部线型 → 逐条画 → SAVEAS 到 %TEMP%。
    /// 中文目标路径由调用方拷过去（LISP 里只出现纯 ASCII 路径）。
    let runAsync (exe: string) (template: string) (lin: string) : Task<Outcome> = task {
        let work = Path.Combine(Path.GetTempPath(), "xUnitHost-ltype")
        Directory.CreateDirectory work |> ignore

        let seed = Path.Combine(work, "seed.dwg")
        let linCopy = Path.Combine(work, "acadiso.lin")
        let lisp = Path.Combine(work, "ltype.lsp")
        let scr = Path.Combine(work, "ltype.scr")
        let report = Path.Combine(work, "ltype.txt")
        let saved = Path.Combine(work, "linetypes.dwg")
        let stdoutPath = Path.Combine(work, "acad-stdout.bin")

        // 先清旧物：绝不能把上一次的字节当成这一次的读数
        for path in [ seed; linCopy; lisp; scr; report; saved; stdoutPath ] do
            if File.Exists path then File.Delete path

        File.Copy(template, seed, true)
        File.SetAttributes(seed, FileAttributes.Normal)
        // 保留原始 GBK 字节：LISP 按本地 ANSI 读，别在这里转码
        File.Copy(lin, linCopy, true)
        // 独立源文件那侧的正文也过闸门：模板里一个括号错位，accoreconsole 只回无行号的错
        LispCheck.writeScript lisp (lispSource (lispTemplatePath ()) report linCopy saved + "\r\n")
        File.WriteAllText(scr, scriptSource lisp + "\r\n", Encoding.ASCII)

        let psi = ProcessStartInfo(exe)
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" seed scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true

        use proc = Process.Start psi
        use outFs = File.Create stdoutPath
        let sink = proc.StandardOutput.BaseStream.CopyToAsync outFs
        let sinkErr = proc.StandardError.BaseStream.CopyToAsync Stream.Null
        let exitTask = proc.WaitForExitAsync()
        let! _ = Task.WhenAny(exitTask, Task.Delay(300000))
        let timedOut = not exitTask.IsCompleted
        if timedOut then proc.Kill(true)
        do! exitTask
        do! Task.WhenAll([| sink; sinkErr |])
        // 先放掉写句柄，下面 TextFile 要按文件读报告
        outFs.Flush()
        outFs.Dispose()

        let consoleDone, consoleTail = diagnose stdoutPath

        let! lines =
            if File.Exists report then
                task {
                    let! _, rows = TextFile.decodeAllLinesAsync report
                    return rows
                }
            else
                Task.FromResult [||]

        return
            { Work = work
              Seed = seed
              LinCopy = linCopy
              Lisp = lisp
              Script = scr
              Report = report
              Saved = saved
              Stdout = stdoutPath
              ExitCode = proc.ExitCode
              TimedOut = timedOut
              ConsoleDone = consoleDone
              ConsoleTail = consoleTail
              Lines = lines }
    }
