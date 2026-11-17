/// 块定义改名的**执行侧**：accoreconsole 无头打开副本 → 按 recipe 改块名 → QSAVE。
///
/// recipe 每行 `old|new`（块名都是 ASCII，文件按 ASCII 写）。
/// 改名走内置 `_.-RENAME` 命令：accoreconsole 里没有 `vlax-get-acad-object`，ActiveX 那条路走不通
/// （2026-11-17 实测报 "no function definition: VLAX-GET-ACAD-OBJECT"）。
/// 每条写结果日志：OK / MISS / FAIL，末尾 AFTER| 列出改后全部块名，
/// 最后 DONE|总/成/败。F# 侧据此核对，核对不过就绝不拷回原件。
///
/// 路径/正斜杠/CRLF 无 BOM/stdout UTF-16LE —— 全部沿用 DwgProbeHost 与 PidApply 的踩坑结论。
namespace XUnitHost

open System
open System.Diagnostics
open System.IO
open System.Text
open System.Threading.Tasks
open OsHost

module internal AcadBlockRename =

    type Result =
        { Work: string
          Copy: string
          Recipe: string
          Log: string
          Stdout: string
          ExitCode: int
          TimedOut: bool
          /// stdout 里看到 LISP 收尾标记
          ConsoleDone: bool
          ConsoleTail: string
          /// 结果日志的各行（改后块名在 AFTER| 里）
          Lines: string[] }

    let consolePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_ACCORECONSOLE" with
        | null
        | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        | value -> value.Trim([| '"' |])

    let private posix (path: string) = path.Replace('\\', '/')

    let private workDir () =
        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-blkrename")
        Directory.CreateDirectory dir |> ignore
        dir

    /// 改名的 LISP 正文（路径占位符 XH_RECIPE / XH_LOG 由调用方替换）。
    /// 对外（不 private）只为让离线 Fact 过语法闸门。
    let lispSource (recipePath: string) (logPath: string) =
        [ @"(defun xh-split (s sep / out pos)"
          @"  (setq out '())"
          @"  (while (setq pos (vl-string-search sep s))"
          @"    (setq out (cons (substr s 1 pos) out))"
          @"    (setq s (substr s (+ pos 1 (strlen sep)))))"
          @"  (reverse (cons s out)))"
          @"(progn"
          @"  (setq lf (open ""XH_LOG"" ""a""))"
          @"  (setq rf (open ""XH_RECIPE"" ""r""))"
          @"  (setq n 0)(setq ok 0)(setq bad 0)"
          @"  (setq line (read-line rf))"
          @"  (while line"
          @"    (setq p (xh-split line ""|""))"
          @"    (setq oldn (car p))"
          @"    (setq newn (cadr p))"
          @"    (setq n (1+ n))"
          @"    ;; 块名带空格：-RENAME 的三个参数分别送，oldn/newn 作为整体字符串不会被拆开"
          @"    ;; 不能用 (vl-catch-all-apply 'command ...) —— accoreconsole 报「排序函数错误: COMMAND」"
          @"    (command ""_.-RENAME"" ""B"" oldn newn)"
          @"    (if (tblsearch ""BLOCK"" newn)"
          @"      (progn (setq ok (1+ ok)) (write-line (strcat ""OK|"" oldn ""|"" newn) lf))"
          @"      (progn (setq bad (1+ bad)) (write-line (strcat ""FAIL|"" oldn ""|"" newn) lf)))"
          @"    (setq line (read-line rf)))"
          @"  (close rf)"
          @"  (setq bk (tblnext ""BLOCK"" T))"
          @"  (while bk"
          @"    (write-line (strcat ""AFTER|"" (cdr (assoc 2 bk))) lf)"
          @"    (setq bk (tblnext ""BLOCK"" nil)))"
          @"  (command ""_.QSAVE"")"
          @"  (write-line (strcat ""DONE|"" (itoa n) ""/"" (itoa ok) ""/"" (itoa bad)) lf)"
          @"  (close lf)"
          @"  (princ ""XH-BLK-RENAME-DONE""))" ]
        |> String.concat "\r\n"
        |> fun text ->
            text.Replace("XH_RECIPE", posix recipePath).Replace("XH_LOG", posix logPath)

    let private scriptSource (lispPath: string) =
        [ "(setvar \"secureload\" 0)"
          "(setvar \"filedia\" 0)"
          sprintf "(load \"%s\")" (posix lispPath)
          "_.quit _y" ]
        |> String.concat "\r\n"

    let private diagnose (path: string) =
        let raw = if File.Exists path then File.ReadAllBytes path else [||]
        let oddZeros =
            [ 1 .. 2 .. max 0 (min (raw.Length - 1) 199) ]
            |> List.filter(fun i -> raw.[i] = 0uy)
            |> List.length
        let isUtf16 = raw.Length >= 4 && oddZeros >= 50
        let text = if isUtf16 then Encoding.Unicode.GetString raw else Encoding.UTF8.GetString raw
        let rows = text.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries)
        let tailText = rows |> Array.rev |> Array.truncate 4 |> Array.rev |> String.concat " | "
        (text.Contains "XH-BLK-RENAME-DONE"), (if tailText.Length > 220 then tailText.Substring(0, 220) + "…" else tailText)

    /// 在副本上执行改名。source 从头到尾只读；改后的副本留在 work 里供核对/拷回。
    let runAsync (exe: string) (source: string) (recipeText: string) : Task<Result> = task {
        let work = workDir ()
        let copy = Path.Combine(work, "rename.dwg")
        let recipe = Path.Combine(work, "recipe.txt")
        let lisp = Path.Combine(work, "rename.lsp")
        let scr = Path.Combine(work, "rename.scr")
        let log = Path.Combine(work, "result.txt")
        let stdoutPath = Path.Combine(work, "stdout.bin")

        for path in [ copy; recipe; lisp; scr; log; stdoutPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, copy, true)
        File.SetAttributes(copy, FileAttributes.Normal)
        File.WriteAllText(recipe, recipeText, Encoding.ASCII)
        LispCheck.writeScript lisp (lispSource recipe log + "\r\n")
        File.WriteAllText(scr, scriptSource lisp + "\r\n", Encoding.ASCII)

        let psi = ProcessStartInfo(exe)
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" copy scr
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
        outFs.Flush()
        outFs.Dispose()

        let consoleDone, tail = diagnose stdoutPath
        let! _, lines =
            if File.Exists log then TextFile.decodeAllLinesAsync log
            else Task.FromResult<string * string[]>(("(无日志)", [||]))

        return
            { Work = work
              Copy = copy
              Recipe = recipe
              Log = log
              Stdout = stdoutPath
              ExitCode = proc.ExitCode
              TimedOut = timedOut
              ConsoleDone = consoleDone
              ConsoleTail = tail
              Lines = lines }
    }
