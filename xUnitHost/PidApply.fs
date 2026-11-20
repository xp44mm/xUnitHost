/// P&ID 管线规整的**执行侧**：拿施工单（PidPipe.recipe 生成的文本）让 accoreconsole 无头改图。
///
/// 三步：
///   ① dump  —— 复制图纸到 %TEMP%\xUnitHost-pidpipe\，导出几何文本（每行一个实体，带句柄）；
///   ② plan  —— 交给 PidPipe.plan（纯规则）算出施工单；
///   ③ apply —— 在副本上执行施工单 + QSAVE，再把副本拷到调用方指定的目标路径。
///
/// 为什么走 accoreconsole 而不是用户开着的 acad：
///   改图这一趟是批量、可重复、要落盘的动作，不该占用户的图形窗口；accoreconsole 是同一套
///   图形引擎（AutoCAD 2020 内核），只碰 %TEMP% 里的副本，出错也不会动用户手上的文件。
///
/// 已踩过的坑（照抄 DwgProbeHost 的结论）：
///   · LISP 里路径必须正斜杠；
///   · .lsp/.scr 纯 ASCII + CRLF 无 BOM；
///   · 施工单里有中文图层名 → 必须按 GBK 写，AutoCAD 2020 按本地 ANSI 读；
///   · accoreconsole 的 stdout 是 UTF-16LE 无 BOM，按原始字节落盘再判；
///   · 命令行参数不能交给 git-bash 拼（/i 会被改成路径），本模块只从 F# 起进程，不经 shell。
namespace XUnitHost

open System
open System.Diagnostics
open System.IO
open System.Text
open System.Threading.Tasks
open OsHost

module PidApply =

    /// 一次 accoreconsole 运行的结果（dump 与 apply 共用）
    type Result =
        { Work: string
          /// 实际被打开/保存的副本
          Copy: string
          /// 施工单（dump 时为空）
          Recipe: string
          Lisp: string
          Script: string
          /// 几何文本（dump 时才有内容）
          Report: string
          Stdout: string
          ExitCode: int
          TimedOut: bool
          /// stdout 里看到 LISP 自己的收尾标记 = 脚本确实跑完了
          ConsoleDone: bool
          ConsoleTail: string }

    let consolePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_ACCORECONSOLE" with
        | null
        | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        | value -> value.Trim([| '"' |])

    let private posix (path: string) = path.Replace('\\', '/')

    let private workDir () =
        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-pidpipe")
        Directory.CreateDirectory dir |> ignore
        dir

    // ───────────────────────── LISP：导出几何 ─────────────────────────

    /// 每行一个实体：`E|句柄|类型|图层|颜色|线宽|线型|…`
    /// 只导出 modelspace 的直线、多段线、块参照（块参照带块名/插入点/旋转/比例）。
    /// 块定义上的接入点（PID_PORTS）不在这一段：AutoLISP 的 (entget (tblobjname "BLOCK" …))
    /// 拿到的是 BLOCK 实体、取不到 BLOCK_RECORD 上的 Xdata，改由插件命令 `XH_XD_LIST` 导出
    /// （见 XhXdataRunner.Ports），两段文本格式一致，PidPipe.parsePorts 只认 `X|` 行。
    /// 对外（不 private）只为让离线 Fact 过语法闸门
    let dumpLisp (reportPath: string) =
        [ @"(defun xh-num (v) (if (numberp v) (vl-princ-to-string (float v)) ""nil""))"
          @"(defun xh-p (pt) (strcat (xh-num (car pt)) "","" (xh-num (cadr pt))))"
          @"(defun xh-s (code e / v) (setq v (cdr (assoc code e))) (if (= (type v) 'STR) v """"))"
          @"(defun xh-n (code e / v) (setq v (cdr (assoc code e))) (if (numberp v) (vl-princ-to-string v) ""-""))"
          @"(defun xh-e (e / d t0 out)"
          @"  (setq d (entget e))"
          @"  (setq t0 (cdr (assoc 0 d)))"
          @"  (setq out (strcat ""E|"" (xh-s 5 d) ""|"" t0 ""|"" (xh-s 8 d) ""|"" (xh-n 62 d) ""|"" (xh-n 370 d) ""|"" (xh-s 6 d)))"
          @"  (cond"
          @"    ((= t0 ""LINE"") (setq out (strcat out ""|"" (xh-p (cdr (assoc 10 d))) ""|"" (xh-p (cdr (assoc 11 d))))))"
          @"    ((= t0 ""LWPOLYLINE"")"
          @"      (setq out (strcat out ""|"" (xh-n 70 d) ""|""))"
          @"      (foreach v (vl-remove-if-not '(lambda (x) (= 10 (car x))) d)"
          @"        (setq out (strcat out (xh-p (cdr v)) "";""))))"
          @"    ((= t0 ""INSERT"")"
          @"      (setq out (strcat out ""|"" (xh-s 2 d) ""|"" (xh-p (cdr (assoc 10 d))) ""|"" (xh-n 50 d) ""|"" (xh-n 41 d) ""|"" (xh-n 42 d))))"
          @"    (T (setq out (strcat out ""|""))))"
          @"  out)"
          @"(progn"
          @"  (setq f (open ""XH_REPORT"" ""w""))"
          @"  (setq en (entnext))"
          @"  (setq n 0)"
          @"  (while (and en (< n 50000))"
          @"    (setq t0 (cdr (assoc 0 (entget en))))"
          @"    (if (member t0 (list ""LINE"" ""LWPOLYLINE"" ""INSERT"")) (write-line (xh-e en) f))"
          @"    (setq n (1+ n))"
          @"    (setq en (entnext en)))"
          @"  (close f)"
          @"  (princ ""XH-PID-DUMP-DONE""))" ]
        |> String.concat "\r\n"
        |> fun text -> text.Replace("XH_REPORT", posix reportPath)

    // ───────────────────────── LISP：执行施工单 ─────────────────────────

    /// 施工单格式见 PidPipe.recipe。这里只做「照单执行」，不做任何几何判断。
    let applyLisp (recipePath: string) =
        [ @"(defun xh-split (s sep / out pos)"
          @"  (setq out '())"
          @"  (while (setq pos (vl-string-search sep s))"
          @"    (setq out (cons (substr s 1 pos) out))"
          @"    (setq s (substr s (+ pos 1 (strlen sep)))))"
          @"  (reverse (cons s out)))"
          @"(defun xh-p1 (s / xy) (setq xy (xh-split s "","")) (list (atof (car xy)) (atof (cadr xy))))"
          @"(defun xh-layer (name color lt lw / d)"
          @"  (if (tblsearch ""LAYER"" name)"
          @"    (progn"
          @"      (setq d (entget (tblobjname ""LAYER"" name)))"
          @"      (setq d (subst (cons 62 color) (assoc 62 d) d))"
          @"      (setq d (subst (cons 6 lt) (assoc 6 d) d))"
          @"      (if (assoc 370 d) (setq d (subst (cons 370 lw) (assoc 370 d) d)) (setq d (append d (list (cons 370 lw)))))"
          @"      (entmod d))"
          @"    (entmake (list '(0 . ""LAYER"") '(100 . ""AcDbSymbolTableRecord"") '(100 . ""AcDbLayerTableRecord"")"
          @"                   (cons 2 name) '(70 . 0) (cons 62 color) (cons 6 lt) (cons 370 lw)))))"
          @"(defun xh-run (layer a b)"
          @"  (entmake (append (list '(0 . ""LWPOLYLINE"") '(100 . ""AcDbEntity"") (cons 8 layer)"
          @"                         '(100 . ""AcDbPolyline"") (cons 90 2) '(70 . 0))"
          @"                   (list (cons 10 a) (cons 10 b)))))"
          @"(defun xh-move (h p / e d old)"
          @"  (setq e (handent h))"
          @"  (if e (progn"
          @"    (setq d (entget e))"
          @"    (setq old (assoc 10 d))"
          @"    ;; INSERT 的组码 10 必须是三维点：z 沿用原值，别给二维点（entmod 会报「DXF 组不正确」）"
          @"    (setq d (subst (cons 10 (list (car p) (cadr p) (caddr old))) old d))"
          @"    (entmod d))))"
          @"(defun xh-stretch (h from dest / e d old out hit q)"
          @"  (setq e (handent h))"
          @"  (if e"
          @"    (progn"
          @"      (setq d (entget e))"
          @"      (setq old (list (car from) (cadr from)))"
          @"      (setq out '() hit 0)"
          @"      (foreach x d"
          @"        (if (and (or (= (car x) 10) (= (car x) 11))"
          @"                 (< (distance (list (car (cdr x)) (cadr (cdr x))) old) 0.001))"
          @"          (progn"
          @"            (setq hit (1+ hit))"
          @"            ;; LWPOLYLINE 的顶点是二维点、LINE 是三维点：按原组码的元素个数还原"
          @"            (if (= (length (cdr x)) 2)"
          @"              (setq q (list (car dest) (cadr dest)))"
          @"              (setq q (list (car dest) (cadr dest) (caddr (cdr x)))))"
          @"            (setq out (cons (cons (car x) q) out)))"
          @"          (setq out (cons x out))))"
          @"      (setq out (reverse out))"
          @"      (if (> hit 0) (progn (entmod out) (entupd e)))"
          @"      hit)))"
          @"(progn"
          @"  (setq f (open ""XH_RECIPE"" ""r""))"
          @"  (setq del 0)(setq run 0)(setq mv 0)(setq st 0)"
          @"  (setq line (read-line f))"
          @"  (while line"
          @"    (setq p (xh-split line ""|""))"
          @"    (cond"
          @"      ((= (car p) ""LAYER"") (xh-layer (cadr p) (atoi (caddr p)) (cadddr p) (atoi (nth 4 p))))"
          @"      ((= (car p) ""DEL"") (if (handent (cadr p)) (progn (entdel (handent (cadr p))) (setq del (1+ del)))))"
          @"      ((= (car p) ""RUN"") (xh-run (cadr p) (xh-p1 (caddr p)) (xh-p1 (cadddr p))) (setq run (1+ run)))"
          @"      ((= (car p) ""MOVEBLK"") (xh-move (cadr p) (xh-p1 (caddr p))) (setq mv (1+ mv)))"
          @"      ((= (car p) ""STRETCH"")"
          @"        (setq st (+ st (xh-stretch (cadr p) (xh-p1 (caddr p)) (xh-p1 (cadddr p))))))"
          @"      ((= (car p) ""SETLAYER"")"
          @"        (setq e (handent (cadr p)))"
          @"        (if e (progn (setq d (entget e)) (setq d (subst (cons 8 (caddr p)) (assoc 8 d) d)) (entmod d)))))"
          @"    (setq line (read-line f)))"
          @"  (close f)"
          @"  (command ""_.QSAVE"")"
          @"  (princ (strcat ""XH-PID-APPLY-DONE "" (itoa del) ""/"" (itoa run) ""/"" (itoa mv) ""/"" (itoa st))))" ]
        |> String.concat "\r\n"
        |> fun text -> text.Replace("XH_RECIPE", posix recipePath)

    let private scriptSource (lispPath: string) =
        [ "(setvar \"secureload\" 0)"
          "(setvar \"filedia\" 0)"
          sprintf "(load \"%s\")" (posix lispPath)
          "_.quit _y" ]
        |> String.concat "\r\n"

    // ───────────────────────── 起进程 ─────────────────────────

    /// accoreconsole 的 stdout 是 UTF-16LE 且无 BOM：按字节认，顺便回报收尾标记
    let private diagnose (path: string) (marker: string) =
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
        text.Contains marker, short

    let private run (exe: string) (dwg: string) (scr: string) (stdoutPath: string) (marker: string) : Task<int * bool * bool * string> =
        task {
            let psi = ProcessStartInfo(exe)
            psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" dwg scr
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

            let done_, tail = diagnose stdoutPath marker
            return proc.ExitCode, timedOut, done_, tail
        }

    // ───────────────────────── 对外两个入口 ─────────────────────────

    /// 导出几何文本（原件只读：只打开 %TEMP% 里的副本）
    let dumpAsync (exe: string) (source: string) : Task<Result> = task {
        let work = workDir ()
        let copy = Path.Combine(work, "dump.dwg")
        let lisp = Path.Combine(work, "dump.lsp")
        let scr = Path.Combine(work, "dump.scr")
        let report = Path.Combine(work, "geom.txt")
        let stdoutPath = Path.Combine(work, "dump-stdout.bin")

        for path in [ copy; lisp; scr; report; stdoutPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, copy, true)
        File.SetAttributes(copy, FileAttributes.Normal)
        // 几何导出那一大段正文先过闸门再写盘
        LispCheck.writeScript lisp (dumpLisp report + "\r\n")
        File.WriteAllText(scr, scriptSource lisp + "\r\n", Encoding.ASCII)

        let! exitCode, timedOut, done_, tail = run exe copy scr stdoutPath "XH-PID-DUMP-DONE"

        return
            { Work = work
              Copy = copy
              Recipe = ""
              Lisp = lisp
              Script = scr
              Report = report
              Stdout = stdoutPath
              ExitCode = exitCode
              TimedOut = timedOut
              ConsoleDone = done_
              ConsoleTail = tail }
    }

    /// 在副本上执行施工单，QSAVE 后再拷到 dest（dest 为空 = 只留在 %TEMP%，供核对）
    let applyAsync (exe: string) (source: string) (recipeText: string) (dest: string) : Task<Result> = task {
        let work = workDir ()
        let copy = Path.Combine(work, "apply.dwg")
        let recipe = Path.Combine(work, "recipe.txt")
        let lisp = Path.Combine(work, "apply.lsp")
        let scr = Path.Combine(work, "apply.scr")
        let stdoutPath = Path.Combine(work, "apply-stdout.bin")

        for path in [ copy; recipe; lisp; scr; stdoutPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, copy, true)
        File.SetAttributes(copy, FileAttributes.Normal)
        // 中文图层名必须 GBK：AutoCAD 2020 按本地 ANSI 读施工单
        Encoding.RegisterProvider CodePagesEncodingProvider.Instance
        File.WriteAllText(recipe, recipeText, Encoding.GetEncoding(936))
        LispCheck.writeScript lisp (applyLisp recipe + "\r\n")
        File.WriteAllText(scr, scriptSource lisp + "\r\n", Encoding.ASCII)

        let! exitCode, timedOut, done_, tail = run exe copy scr stdoutPath "XH-PID-APPLY-DONE"

        if done_ && not timedOut && dest <> "" then
            Directory.CreateDirectory(Path.GetDirectoryName dest) |> ignore
            File.Copy(copy, dest, true)

        return
            { Work = work
              Copy = copy
              Recipe = recipe
              Lisp = lisp
              Script = scr
              Report = ""
              Stdout = stdoutPath
              ExitCode = exitCode
              TimedOut = timedOut
              ConsoleDone = done_
              ConsoleTail = tail }
    }
