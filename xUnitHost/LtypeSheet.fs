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

    /// 报告一行一条事实：
    ///   `template` / `insunits` / `acadver` / `load sent` / `ltypes-in-table` /
    ///   `ok <名> y=` / `fail <名>` / `drawn <n> bad <n>` / `saveas` / `done`
    /// 纯 ASCII：2020 按本地 ANSI 读 .lsp，中文会读坏。
    let private lispSource (reportPath: string) (linPath: string) (savePath: string) =
        // 三引号原样字符串：LISP 里到处都是双引号，不用一层层写 ""。
        // 每个 defun 单独闭合、每行自平衡，省得手工数括号（上一版就是多数一个右括号，
        // accoreconsole 只回一句「错误: 输入的列表有缺陷」，看不出在哪一行）。
        let body =
            """
;; draw every linetype defined in a .lin file; pure ASCII on purpose
(defun xh-log (path text / f)
  (setq f (open path "a"))
  (if f (progn (write-line text f) (close f)))
  (princ)
)
(defun xh-title (txt h y)
  (entmake (list (cons 0 "TEXT") (cons 8 "0") (cons 62 7) (cons 10 (list 0.0 y 0.0)) (cons 40 h) (cons 1 txt)))
)
(defun xh-sample (nm y)
  (entmake (list (cons 0 "LINE") (cons 8 "0") (cons 62 7) (cons 6 nm) (cons 10 (list 60.0 y 0.0)) (cons 11 (list 400.0 y 0.0))))
  (entmake (list (cons 0 "TEXT") (cons 8 "0") (cons 62 7) (cons 10 (list 0.0 (- y 3.0) 0.0)) (cons 40 5.0) (cons 1 nm)))
)
(progn
  (setq xh-out "XH_OUT")
  (setq xh-lin "XH_LIN")
  (setq xh-save "XH_SAVE")
  (xh-log xh-out (strcat "template " (vl-princ-to-string (getvar "DWGNAME"))))
  (xh-log xh-out (strcat "insunits " (vl-princ-to-string (getvar "INSUNITS"))))
  (xh-log xh-out (strcat "acadver " (vl-princ-to-string (getvar "ACADVER"))))
  ;; native LINETYPE Load: the * wildcard loads every definition in the file
  (command "_.-LINETYPE" "_L" "*" xh-lin "")
  (xh-log xh-out "load sent")
  (setq xh-lt (tblnext "LTYPE" T) xh-c 0)
  (while xh-lt (setq xh-c (1+ xh-c)) (setq xh-lt (tblnext "LTYPE" nil)))
  (xh-log xh-out (strcat "ltypes-in-table " (vl-princ-to-string xh-c)))
  (setvar "LTSCALE" 1.0)
  (xh-title "acadiso.lin: every linetype (ISO metric template, AutoCAD 2020)" 12.0 30.0)
  (xh-title "sample length 340 | LTSCALE 1.0 | layer 0 | linetype on the entity" 6.0 12.0)
  (setq xh-y 0.0 xh-n 0 xh-bad 0 xh-f (open xh-lin "r"))
  (while (setq xh-line (read-line xh-f))
    (if (= "*" (substr xh-line 1 1))
      (progn
        (setq xh-nm (substr xh-line 2) xh-p (vl-string-search "," xh-nm))
        (if xh-p (setq xh-nm (substr xh-nm 1 xh-p)))
        (setq xh-nm (vl-string-trim " " xh-nm))
        (if (tblsearch "LTYPE" xh-nm)
          (progn
            (setq xh-y (- xh-y 16.0))
            (xh-sample xh-nm xh-y)
            (setq xh-n (1+ xh-n))
            (xh-log xh-out (strcat "ok " xh-nm " y=" (rtos xh-y 2 0)))
          )
          (progn
            (setq xh-bad (1+ xh-bad))
            (xh-log xh-out (strcat "fail " xh-nm))
          )
        )
      )
    )
  )
  (close xh-f)
  (xh-log xh-out (strcat "drawn " (vl-princ-to-string xh-n) " bad " (vl-princ-to-string xh-bad)))
  (command "_.ZOOM" "_E")
  (command "_.SAVEAS" "" xh-save)
  (xh-log xh-out (strcat "saveas " (vl-princ-to-string (getvar "DWGNAME"))))
  (xh-log xh-out "done")
  (princ "XH-LTYPE-DONE")
)
"""
        body.Trim().Replace("XH_OUT", posix reportPath).Replace("XH_LIN", posix linPath).Replace("XH_SAVE", posix savePath)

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
        File.WriteAllText(lisp, lispSource report linCopy saved + "\r\n", Encoding.ASCII)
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
