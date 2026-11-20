/// 把一堆符号库 dwg 拼进同一张新图。///
/// 语义：源图**只读**（先复制到纯 ASCII 临时目录再插，路径不进 LISP 字符串的编码坑），
/// 在活着的 acad 里**新建一个文档**，每份 dwg 作为一个块插进去，按 7 列网格排布，另存成一份成品。
/// 用户自己开着的图纸一个字不动；做完把新文档关掉（已另存，不留垃圾）。
///
/// 判据：LISP 自己写结果文件（EndLisp 只代表求值结束，不代表成功）。
/// 跑法：
///   XUNITHOST_ACAD_PID=12345 xUnitHost.exe -method "*拼进一张新图*" -noColor -showLiveOutput
/// 可选：XUNITHOST_SYMBOL_DIR（源目录，默认 PID符号库）、XUNITHOST_SYMBOL_OUT（成品全名）。
namespace XUnitHost

open System
open System.Collections.Concurrent
open System.IO
open System.Text
open System.Text.RegularExpressions
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open AutoCADHost
open OsHost

/// 库里的 `AutoCADHost.AutoCADTask` 模块与 `System.Threading.Tasks.Task` 同名，起个别名
module AutoCADTask = AutoCADHost.AutoCADTask

/// 拼图脚本：**纯 ASCII**（AutoCAD 2020 的 AutoLISP 按本地 ANSI(GBK) 读 .lsp，写中文会读坏），
/// 所以源图先复制到纯 ASCII 临时目录，脚本里只出现 ASCII 路径。
/// 两步走：pass 1 逐个 vla-InsertBlock 插到原点并量包围盒；pass 2 把每块左下角搬进 7 列网格的格子。
module internal AcadJoin =

    /// (load "...") 只认绝对路径，AutoLISP 字符串里别留反斜杠
    let lispPath (path: string) = path.Replace('\\', '/')

    /// 一行一条结果：`ok <名> x= y= w= h=` / `fail <名> <阶段>|<原文>`，末尾 `total` / `entities` / `saved` / `done`
    let script (dir: string) (names: string list) (result: string) (save: string) =
        let quoted = names |> List.map(sprintf "\"%s\"") |> String.concat " "
        let dirText = (lispPath dir).TrimEnd('/') + "/"
        // 插块那条路必须给**反斜杠**路径：正斜杠在 acad 2020 上报「Automation 错误。未找到主键」
        // （见同一份文件末尾的探测 Fact）。LISP 字符串里一个 \ 要写两个。
        let dirBackslash = dirText.Replace("/", "\\\\")

        [ ";; join pipa-*.dwg into one drawing; pure ASCII on purpose"
          "(defun xh-log (path text / f)"
          "  (setq f (open path \"a\"))"
          "  (if f (progn (write-line text f) (close f)))"
          "  (princ))"
          sprintf "(setq xh-out \"%s\")" (lispPath result)
          sprintf "(setq xh-save \"%s\")" (lispPath save)
          sprintf "(setq xh-dir \"%s\")" dirText
          sprintf "(setq xh-dirb \"%s\")" dirBackslash
          sprintf "(setq xh-files (list %s))" quoted
          "(setq xh-doc (vla-get-ActiveDocument (vlax-get-acad-object)))"
          "(setq xh-ms (vla-get-ModelSpace xh-doc))"
          "(setq xh-items nil xh-bad 0)"
          ";; pass 1: insert then measure"
          "(foreach xh-nm xh-files"
          "  (setq xh-path (strcat xh-dirb xh-nm \".dwg\"))"
          "  (setq xh-r (vl-catch-all-apply (function (lambda () (vla-InsertBlock xh-ms (vlax-3d-point 0.0 0.0 0.0) xh-path 1.0 1.0 1.0 0.0))) nil))"
          "  (if (vl-catch-all-error-p xh-r)"
          "    (progn (setq xh-bad (1+ xh-bad)) (xh-log xh-out (strcat \"fail \" xh-nm \" insert|\" (vl-catch-all-error-message xh-r))))"
          "    (progn"
          "      (setq xh-mn nil xh-mx nil)"
          "      (setq xh-bb (vl-catch-all-apply (function (lambda () (vla-GetBoundingBox xh-r 'xh-mn 'xh-mx))) nil))"
          "      (if (or (vl-catch-all-error-p xh-bb) (null xh-mn) (null xh-mx))"
          "        (progn (setq xh-bad (1+ xh-bad)) (xh-log xh-out (strcat \"fail \" xh-nm \" bbox\")))"
          "        (progn"
          "          (setq xh-a (vlax-safearray->list xh-mn) xh-b (vlax-safearray->list xh-mx))"
          "          (setq xh-w (- (car xh-b) (car xh-a)) xh-h (- (cadr xh-b) (cadr xh-a)))"
          "          (setq xh-items (append xh-items (list (list xh-r (car xh-a) (cadr xh-a) xh-w xh-h xh-nm))))"
          "        )"
          "      )"
          "    )"
          "  )"
          ")"
          ";; pass 2: 7 per row, each cell sized by the block itself"
          "(setq xh-x 0.0 xh-y 0.0 xh-rowh 0.0 xh-col 0)"
          "(foreach xh-it xh-items"
          "  (setq xh-w (nth 3 xh-it) xh-h (nth 4 xh-it))"
          "  (setq xh-dx (- xh-x (nth 1 xh-it)) xh-dy (- xh-y (nth 2 xh-it)))"
          "  (vl-catch-all-apply 'vla-Move (list (nth 0 xh-it) (vlax-3d-point 0.0 0.0 0.0) (vlax-3d-point xh-dx xh-dy 0.0)))"
          "  (xh-log xh-out (strcat \"ok \" (nth 5 xh-it) \" x=\" (rtos xh-x 2 2) \" y=\" (rtos xh-y 2 2) \" w=\" (rtos xh-w 2 2) \" h=\" (rtos xh-h 2 2)))"
          "  (setq xh-x (+ xh-x xh-w (* 0.35 xh-w)))"
          "  (if (> xh-h xh-rowh) (setq xh-rowh xh-h))"
          "  (setq xh-col (1+ xh-col))"
          "  (if (>= xh-col 7)"
          "    (progn"
          "      (setq xh-y (- xh-y xh-rowh (* 1.00 xh-rowh)))"
          "      (setq xh-x 0.0 xh-col 0 xh-rowh 0.0)"
          "    )"
          "  )"
          ")"
          "(xh-log xh-out (strcat \"total \" (vl-princ-to-string (length xh-files)) \" ok \" (vl-princ-to-string (length xh-items)) \" bad \" (vl-princ-to-string xh-bad)))"
          "(vl-catch-all-apply 'vla-ZoomExtents (list (vlax-get-acad-object)))"
          "(xh-log xh-out (strcat \"entities \" (vl-princ-to-string (vla-get-Count xh-ms))))"
          "(setq xh-saved (vl-catch-all-apply 'vla-SaveAs (list xh-doc xh-save)))"
          "(if (vl-catch-all-error-p xh-saved)"
          "  (xh-log xh-out (strcat \"fail save|\" (vl-catch-all-error-message xh-saved)))"
          "  (xh-log xh-out (strcat \"saved \" (vl-princ-to-string (getvar \"DWGNAME\")))))"
          "(xh-log xh-out \"done\")"
          "(princ)" ]

/// 按文件名里的数字排（pipa-11 < pipa-12 < pipa-21 …），别让字典序把 11 排到 21 后面
module internal AcadJoinName =

    let numberOf (path: string) =
        let name = Path.GetFileNameWithoutExtension path
        let dash = name.IndexOf '-'

        if dash < 0 then
            Int32.MaxValue
        else
            match Int32.TryParse(name.Substring(dash + 1)) with
            | true, value -> value
            | _ -> Int32.MaxValue

type AcadJoinTest(output: ITestOutputHelper) =

    /// 本 Fact 自己 Add 出来的文档。登记在这里，finally 统一关掉 —— 丢改动、绝不弹保存框；
    /// 用户自己开着的图纸不在登记范围内。xUnit 每个 Fact 新建一个实例，所以这字段不会串。
    let mutable mine: IAcadDocument option = None

    /// 关掉自己 Add 的那个文档（幂等）。没登记就什么也不做。
    /// 关闭同样会被 RPC_E_CALL_REJECTED 拒，所以走库里的忙重试版 —— 一次关不掉，
    /// 空白 tab 就留在用户的 acad 里了。
    let closeMine () =
        match mine with
        | Some doc ->
            mine <- None

            try
                // finally 里不能 await，就地等这条 Task：它内部是「排队进 STA + 睡在**当前**线程」，
                // 当前线程不是 STA，所以不会自等（这条规矩只对 Fact 正文适用）
                (AutoCADTask.closeDrawingAsync 5000 doc).GetAwaiter().GetResult()
            with _ ->
                ()
        | None -> ()

    [<GuardedFact>]
    member this.``AutoCAD 把符号库 dwg 拼进一张新图``() : Task = task {
        Report.title output "acad　拼接符号库 dwg（新建一张图 → 网格排布 → 另存）"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let dir =
            match Environment.GetEnvironmentVariable "XUNITHOST_SYMBOL_DIR" with
            | null
            | "" -> @"C:\Application Data\AutoCAD\PID符号库"
            | value -> value

        let target =
            match Environment.GetEnvironmentVariable "XUNITHOST_SYMBOL_OUT" with
            | null
            | "" -> Path.Combine(dir, "pipa-all.dwg")
            | value -> value

        // 绝不覆盖已有的成品：那是用户手上的文件
        if File.Exists target then
            failwithf "成品已存在，不覆盖：%s（先挪走它，或设 XUNITHOST_SYMBOL_OUT 换个名字）" target

        // 只收 pipa-<数字>.dwg：成品 pipa-all.dwg 也在这个目录里，按通配符收会把自己再拼一遍
        let candidates =
            Directory.GetFiles(dir, "pipa-*.dwg")
            |> Array.filter(fun path -> not ((Path.GetFileName path).StartsWith "~$"))

        let sources =
            candidates
            |> Array.filter(fun path ->
                AcadJoinName.numberOf path <> Int32.MaxValue
                && not (String.Equals(path, target, StringComparison.OrdinalIgnoreCase)))
            |> Array.sortBy AcadJoinName.numberOf

        let skipped =
            candidates
            |> Array.filter(fun path -> not (Array.contains path sources))
            |> Array.map Path.GetFileName

        if sources.Length = 0 then
            failwithf "目录里没有 pipa-<数字>.dwg：%s" dir

        Report.line output "源" (sprintf "%s｜%d 份 dwg" dir sources.Length)

        if skipped.Length > 0 then
            Report.line output "跳过" (sprintf "%d 个：%s" skipped.Length (String.concat "、" skipped))
        Report.line output "目标" target

        // 纯 ASCII 临时目录：脚本里只出现 ASCII 路径，躲开 .lsp 的 GBK 读法
        let temp =
            Path.Combine(Path.GetTempPath(), "xunit_pipa_" + Guid.NewGuid().ToString("N").Substring(0, 8))

        Directory.CreateDirectory temp |> ignore

        for path in sources do
            File.Copy(path, Path.Combine(temp, Path.GetFileName path))

        let names =
            sources |> Array.map Path.GetFileNameWithoutExtension |> Array.toList

        let scriptPath = Path.Combine(temp, "join.lsp")
        let resultPath = Path.Combine(temp, "join.txt")
        let savePath = Path.Combine(temp, "pipa-all.dwg")

        // 先过语法闸门再写盘：拼图脚本 30 多行，一个多余的括号就能让 acad 报无行号的错
        LispCheck.writeScript scriptPath (String.Join("\r\n", AcadJoin.script temp names resultPath savePath) + "\r\n")

        // 自己新建的那个文档，无论成败都要关掉（异常时不关，用户 acad 里就会留下一堆空白 tab）
        try
            let! acad = AutoCADTask.GetApplicationAsync pid

            // 只读文档数：ActiveDocument 在「没有活动文档」时会抛 COMException，别把它当现场依据
            let count = STA.run(fun () -> acad.Documents.Count)
            Report.line output "现场" (sprintf "PID %d｜打开着 %d 份文档" pid count)

            // Add 返回的那一刻新文档还不能用（订阅 EndLisp 会被 RPC_E_CALL_REJECTED 顶回来）：
            // 库里那一条把「Add + 等它能应答」当一件事做，探活失败还会把半成品自己关掉
            let! doc = AutoCADTask.addDrawingAsync 20000 acad

            mine <- Some doc

            Report.line output "新图" (STA.run(fun () -> doc.Name))

            Report.line
                output
                "探活"
                (sprintf "再读文档数 %d，acad 已能应答" (STA.run(fun () -> acad.Documents.Count)))

            let options =
                { EventPair.defaults with
                    Timeout = Some(TimeSpan.FromSeconds 180.0)
                    // 退订要回 STA，但不能阻塞等 STA：EndLisp 可能就在 STA 线程上送达 → 自己等自己
                    Unsubscribe = fun s -> STA.runAsync(fun () -> s.Dispose()) |> ignore }

            let! outcome =
                STA.runAsync(fun () ->
                    AutoCADTask.sendLispAndWaitAsync
                        options
                        doc
                        (sprintf "(load \"%s\")" (AcadJoin.lispPath scriptPath)))
                    .Unwrap()

            Report.line output "求值" (sprintf "%A（等的是 EndLisp，不代表成功）" outcome)

            let! encoding, lines = TextFile.decodeAllLinesAsync resultPath

            let oks = lines |> Array.filter(fun line -> line.StartsWith "ok ")
            let fails = lines |> Array.filter(fun line -> line.StartsWith "fail ")
            let tail = lines |> Array.filter(fun line -> not (line.StartsWith "ok " || line.StartsWith "fail "))

            Report.line output "结果文件" (sprintf "%s｜编码 %s｜%d 行" resultPath encoding lines.Length)

            for line in oks do
                Report.line output "插入" line

            for line in fails do
                Report.line output "失败" line

            for line in tail do
                Report.line output "汇总" line

            Should.equal sources.Length oks.Length
            Should.equal 0 fails.Length
            Should.equal true (Array.contains "done" lines)
            Should.equal true (File.Exists savePath)

            let size = FileInfo(savePath).Length
            Report.line output "临时 dwg" (sprintf "%d 字节" size)
            Should.equal true (size > 0L)

            File.Copy(savePath, target)
            Report.line output "成品" (sprintf "%s｜%d 字节" target (FileInfo(target).Length))

            // 已另存，关掉自己新开的这一个（丢改动，绝不弹保存提示）；用户原来的图纸不动
            closeMine ()
            Report.line output "收尾" "新文档已关，用户原来那张图纸一个字没动"

            Report.conclusion output (sprintf "通过：%d 份 dwg 拼进一张，成品 %s" oks.Length target)
        finally
            closeMine ()

            try
                Directory.Delete(temp, true)
            with _ ->
                ()
    }

    // ─────────────────── 探测：从 dwg 文件插入块到底哪种写法能成 ───────────────────
    //
    // 2026-11-15 踩到的：`(vla-InsertBlock ms pt "全路径.dwg" …)` 在 2020 上报
    // 「Automation 错误。未找到主键」，`(command "_.-INSERT" "名=全路径" …)` 直接把
    // 整段求值顶掉。这条 Fact 把四种写法各试一次、各记一行，换 acad 版本先跑它。

    [<GuardedFact>]
    member this.``AutoCAD 探测从 dwg 文件插入块的写法``() : Task = task {
        Report.title output "acad　探测：从文件插入块的四种写法（同一份 pipa-11.dwg）"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let dir =
            match Environment.GetEnvironmentVariable "XUNITHOST_SYMBOL_DIR" with
            | null
            | "" -> @"C:\Application Data\AutoCAD\PID符号库"
            | value -> value

        let sample = Path.Combine(dir, "pipa-11.dwg")

        if not (File.Exists sample) then
            failwithf "探测用的样本不存在：%s" sample

        let temp =
            Path.Combine(Path.GetTempPath(), "xunit_probe_" + Guid.NewGuid().ToString("N").Substring(0, 8))

        Directory.CreateDirectory temp |> ignore

        let copy = Path.Combine(temp, "pipa-11.dwg")
        File.Copy(sample, copy)

        let scriptPath = Path.Combine(temp, "probe.lsp")
        let resultPath = Path.Combine(temp, "probe.txt")

        // 反斜杠版路径：LISP 字符串里一个 \ 要写两个
        let backslash = (AcadJoin.lispPath copy).Replace("/", "\\\\")

        let body =
            [ ";; four ways to insert a dwg as a block; pure ASCII on purpose"
              "(defun xh-log (path text / f)"
              "  (setq f (open path \"a\"))"
              "  (if f (progn (write-line text f) (close f)))"
              "  (princ))"
              "(defun xh-res (r)"
              "  (if (vl-catch-all-error-p r)"
              "    (strcat \"err|\" (vl-catch-all-error-message r))"
              "    \"ok\"))"
              sprintf "(setq xh-out \"%s\")" (AcadJoin.lispPath resultPath)
              sprintf "(setq xh-p \"%s\")" (AcadJoin.lispPath copy)
              sprintf "(setq xh-pb \"%s\")" backslash
              "(setq xh-ms (vla-get-ModelSpace (vla-get-ActiveDocument (vlax-get-acad-object))))"
              "(setq xh-n0 (vla-get-Count xh-ms))"
              "(xh-log xh-out (strcat \"start count=\" (vl-princ-to-string xh-n0)))"
              "(xh-log xh-out (strcat \"A vla-InsertBlock-slash \" (xh-res (vl-catch-all-apply (function (lambda () (vla-InsertBlock xh-ms (vlax-3d-point 0.0 0.0 0.0) xh-p 1.0 1.0 1.0 0.0))) nil))))"
              "(xh-log xh-out (strcat \"B vla-InsertBlock-backslash \" (xh-res (vl-catch-all-apply (function (lambda () (vla-InsertBlock xh-ms (vlax-3d-point 0.0 0.0 0.0) xh-pb 1.0 1.0 1.0 0.0))) nil))))"
              "(xh-log xh-out (strcat \"C vlax-invoke \" (xh-res (vl-catch-all-apply (function (lambda () (vlax-invoke xh-ms 'InsertBlock (vlax-3d-point 0.0 0.0 0.0) xh-p 1.0 1.0 1.0 0.0))) nil))))"
              "(xh-log xh-out (strcat \"D command-name=file \" (xh-res (vl-catch-all-apply (function (lambda () (command \"_.-INSERT\" (strcat \"pipa-11=\" xh-p) \"0,0\" 1.0 1.0 0.0))) nil))))"
              "(xh-log xh-out (strcat \"E command-file \" (xh-res (vl-catch-all-apply (function (lambda () (command \"_.-INSERT\" xh-p \"0,0\" 1.0 1.0 0.0))) nil))))"
              "(xh-log xh-out (strcat \"end count=\" (vl-princ-to-string (vla-get-Count xh-ms))))"
              "(xh-log xh-out \"done\")"
              "(princ)" ]

        LispCheck.writeScript scriptPath (String.Join("\r\n", body) + "\r\n")

        try
            let! acad = AutoCADTask.GetApplicationAsync pid

            let! doc = AutoCADTask.addDrawingAsync 20000 acad
            mine <- Some doc

            Report.line output "新图" (STA.run(fun () -> doc.Name))

            let options =
                { EventPair.defaults with
                    Timeout = Some(TimeSpan.FromSeconds 60.0)
                    Unsubscribe = fun s -> STA.runAsync(fun () -> s.Dispose()) |> ignore }

            let! outcome =
                STA.runAsync(fun () ->
                    AutoCADTask.sendLispAndWaitAsync
                        options
                        doc
                        (sprintf "(load \"%s\")" (AcadJoin.lispPath scriptPath)))
                    .Unwrap()

            Report.line output "求值" (sprintf "%A" outcome)

            let! encoding, lines = TextFile.decodeAllLinesAsync resultPath

            Report.line output "结果文件" (sprintf "%s｜编码 %s｜%d 行" resultPath encoding lines.Length)

            for line in lines do
                Report.line output "探测" line

            Report.line output "样本" copy

            // 探测不判成败：四种里可能全失败（那是写法问题，得换路子），这里只把答案写下来
            let passed = lines |> Array.filter(fun line -> line.EndsWith " ok")

            Report.line output "能成的写法" (sprintf "%d 种" passed.Length)

            closeMine ()
            Report.line output "收尾" "探测文档已关（没保存），用户原来的图纸没动"

            Report.conclusion output (sprintf "探测完成：%d 种写法可用，详见上面的探测行" passed.Length)
        finally
            closeMine ()

            try
                Directory.Delete(temp, true)
            with _ ->
                ()
    }

    // ─────────────────── 探测：Documents.Add 到底派哪些事件 ───────────────────
    //
    // 2026-11-15 的疑问：Add 之后能不能不靠「探活」而靠事件判断新文档已经就绪？
    // 应用级事件里没有 DocumentActivated，最像的是 NewDrawing（还有一种说法是 EndOpen）。
    // 这条把 NewDrawing / BeginOpen·EndOpen / BeginCommand·EndCommand / BeginLisp·EndLisp
    // 全挂上，然后新建一个文档，按时间戳把实际派到的记下来 —— 派什么、什么时候派，
    // 一看就知道等哪个信号靠谱。
    //
    // 注意：handler 里只记一行字符串，绝不做 COM 操作（在事件处理器里关文档 / 发命令会撞锁）。

    [<GuardedFact>]
    member this.``AutoCAD 探测新建文档会派哪些事件``() : Task = task {
        Report.title output "acad　探测：Documents.Add 会派哪些应用级事件"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let! acad = AutoCADTask.GetApplicationAsync pid

        let log = ConcurrentQueue<string>()
        let stamp (label: string) = log.Enqueue(sprintf "%s  %s" (DateTime.Now.ToString "HH:mm:ss.fff") label)

        // 连接点必须与 RCW 同公寓：全在 STA 上挂，退订也回 STA 摘
        let unsubscribe =
            STA.run(fun () ->
                let events = acad :?> _DAcadApplicationEvents_Event

                let newDrawing =
                    _DAcadApplicationEvents_NewDrawingEventHandler(fun () -> stamp "NewDrawing")

                let beginOpen =
                    _DAcadApplicationEvents_BeginOpenEventHandler(fun (_: byref<string>) -> stamp "BeginOpen")

                let endOpen =
                    _DAcadApplicationEvents_EndOpenEventHandler(fun (_: string) -> stamp "EndOpen")

                let beginCommand =
                    _DAcadApplicationEvents_BeginCommandEventHandler(fun (name: string) -> stamp (sprintf "BeginCommand %s" name))

                let endCommand =
                    _DAcadApplicationEvents_EndCommandEventHandler(fun (name: string) -> stamp (sprintf "EndCommand %s" name))

                let beginLisp =
                    _DAcadApplicationEvents_BeginLispEventHandler(fun (_: string) -> stamp "BeginLisp")

                let endLisp = _DAcadApplicationEvents_EndLispEventHandler(fun () -> stamp "EndLisp")

                events.add_NewDrawing newDrawing
                events.add_BeginOpen beginOpen
                events.add_EndOpen endOpen
                events.add_BeginCommand beginCommand
                events.add_EndCommand endCommand
                events.add_BeginLisp beginLisp
                events.add_EndLisp endLisp

                fun () ->
                    events.remove_NewDrawing newDrawing
                    events.remove_BeginOpen beginOpen
                    events.remove_EndOpen endOpen
                    events.remove_BeginCommand beginCommand
                    events.remove_EndCommand endCommand
                    events.remove_BeginLisp beginLisp
                    events.remove_EndLisp endLisp)

        Report.line output "订阅" "NewDrawing / BeginOpen·EndOpen / BeginCommand·EndCommand / BeginLisp·EndLisp"

        let mutable doc: IAcadDocument = null

        try
            stamp "before Add"

            // 直接用 COM 新建，不走 addDrawingAsync：那条中间有探活，时间线会被搅混
            doc <- STA.run(fun () -> acad.Documents.Add(Type.Missing) :> IAcadDocument)

            stamp "Add returned"

            // 回到池线程等两秒：STA 空着才能泵消息、把事件收进来（在 STA 上 Sleep 会堵住自己）
            do! Task.Delay 2000

            let lines = log.ToArray()

            Report.line output "时间线" (sprintf "%d 条事件" lines.Length)

            for line in lines do
                Report.line output "事件" line

            // 两种「就绪信号」各有没有出现
            let has (name: string) = lines |> Array.exists(fun (line: string) -> line.Contains name)

            Report.line output "NewDrawing" (sprintf "%b" (has "NewDrawing"))
            Report.line output "EndOpen" (sprintf "%b" (has "EndOpen"))
            Report.line output "EndCommand" (sprintf "%b" (has "EndCommand"))
            Report.line output "EndLisp" (sprintf "%b" (has "EndLisp"))

            Report.line output "新图" (STA.run(fun () -> doc.Name))

            Report.conclusion output "探测完成：上面就是 Add 期间真实派到的事件（有 NewDrawing 才可能拿它当就绪信号）"
        finally
            if not (isNull doc) then
                try
                    // finally 里不能 await，就地等：当前线程不是 STA，不会自等
                    (AutoCADTask.closeDrawingAsync 5000 doc).GetAwaiter().GetResult()
                with _ ->
                    ()

            try
                STA.run(fun () -> unsubscribe ())
            with _ ->
                ()
    }

    // ─────────────────── 探测：BeginLisp 的 FirstLine 长什么样 ───────────────────
    //
    // 串台（把别人的 EndLisp 当成自己的）想在库里头根治，唯一的路是**认出这条 BeginLisp
    // 是不是我发的**。AcadBeginEnd 的注释说 FirstLine 就是 SendCommand 送进去的第一行，
    // 但那是猜的、没实测。这条把三种情况各抓一遍：
    //   A. Documents.Add 期间 acad 自己跑的那批 —— 「别人的」长什么样
    //   B. 我自己 SendCommand 的一行      —— 「我们的」长什么样，能不能和 A 区分开
    //   C. 前后带空格、内部有多行          —— 会不会被裁剪 / 截断
    // 结论决定库里能不能加 Begin 过滤：认得出来就用文本比对根治，认不出来就只能靠串行。

    [<GuardedFact>]
    member this.``AutoCAD 探测 BeginLisp 的 FirstLine 长什么样``() : Task = task {
        Report.title output "acad　探测：BeginLisp 的 FirstLine 能不能认出「是不是我发的」"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let! acad = AutoCADTask.GetApplicationAsync pid

        let log = ConcurrentQueue<string>()
        // 事件可能来自不同线程，计数用 ref + Interlocked（别用 mutable 局部变量取地址）
        let index = ref 0

        /// 把控制字符摊开看：FirstLine 里到底有没有换行、制表符
        let show (text: string) =
            if isNull text then
                "<null>"
            else
                text.Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t")

        let note (text: string) = log.Enqueue text

        let unsubscribe =
            STA.run(fun () ->
                let events = acad :?> _DAcadApplicationEvents_Event

                let beginLisp =
                    _DAcadApplicationEvents_BeginLispEventHandler(fun (firstLine: string) ->
                        let n = System.Threading.Interlocked.Increment(&index.contents)

                        log.Enqueue(
                            sprintf
                                "BeginLisp #%d len=%d｜%s"
                                n
                                (if isNull firstLine then -1 else firstLine.Length)
                                (show firstLine)
                        )
                    )

                let endLisp = _DAcadApplicationEvents_EndLispEventHandler(fun () -> log.Enqueue "EndLisp")

                events.add_BeginLisp beginLisp
                events.add_EndLisp endLisp

                fun () ->
                    events.remove_BeginLisp beginLisp
                    events.remove_EndLisp endLisp)

        let mutable doc: IAcadDocument = null

        // 三段发文各自长什么样，先记下来，好跟收到的 FirstLine 逐字对照
        let mineB = "(progn (setq xh-fl 1) (princ))"
        // C1 多行（每行各自闭合）：拼接 Fact 发的就是多行代码，这条路到底派不派 BeginLisp 必须确认
        let mineC1 = "(setq xh-fl 2)\n(princ)"
        // C2 单行但前后带空格：现算法是 TrimEnd 后原样送出，前导空格会不会被当成「空回车」要看数据
        let mineC2 = "   (progn (setq xh-fl 3) (princ))   "
        // C3 多行但整段包进一个 (progn ...)：换行落在括号内部，求值器要等括号闭合才动手
        //   —— 如果这也只派一次 BeginLisp，那「多行就拆开」是有解的，库里按这个规范就行
        let mineC3 = "(progn\n  (setq xh-fl 4)\n  (princ)\n)"

        try
            note "── A: Documents.Add 期间，acad 自己跑的那批 ──"
            doc <- STA.run(fun () -> acad.Documents.Add(Type.Missing) :> IAcadDocument)
            do! Task.Delay 2500
            note (sprintf "   A 期间共 %d 条事件" (log.Count - 1))

            note (sprintf "── B: 单行｜%s ──" (show mineB))
            let beforeB = log.Count
            STA.run(fun () -> doc.SendCommand(mineB + "\n"))
            do! Task.Delay 1500
            note (sprintf "   B 期间事件 %d 条" (log.Count - beforeB))

            note (sprintf "── C1: 多行（拼接 Fact 那种）｜%s ──" (show mineC1))
            let beforeC1 = log.Count
            STA.run(fun () -> doc.SendCommand(mineC1 + "\n"))
            do! Task.Delay 1500
            note (sprintf "   C1 期间事件 %d 条" (log.Count - beforeC1))

            note (sprintf "── C2: 单行 + 前后空格｜%s ──" (show mineC2))
            let beforeC2 = log.Count
            STA.run(fun () -> doc.SendCommand(mineC2 + "\n"))
            do! Task.Delay 1500
            note (sprintf "   C2 期间事件 %d 条" (log.Count - beforeC2))

            note (sprintf "── C3: 多行包在 (progn ...) 里｜%s ──" (show mineC3))
            let beforeC3 = log.Count
            STA.run(fun () -> doc.SendCommand(mineC3 + "\n"))
            do! Task.Delay 1500
            note (sprintf "   C3 期间事件 %d 条" (log.Count - beforeC3))

            let lines = log.ToArray()

            Report.line output "事件" (sprintf "%d 条" lines.Length)

            for line in lines do
                Report.line output "行" line

            // 比对：收到的 FirstLine 里有没有逐字等于我发的那三段
            let beginLines =
                lines
                |> Array.filter(fun line -> line.StartsWith "BeginLisp")
                |> Array.map(fun line ->
                    match line.IndexOf '｜' with
                    | -1 -> ""
                    | cut -> line.Substring(cut + 1))

            let hits =
                [ "B", mineB; "C1", mineC1; "C2", mineC2; "C3", mineC3 ]
                |> List.map(fun (label, code) ->
                    sprintf "%s=%b" label (beginLines |> Array.contains (show code)))
                |> String.concat "｜"

            Report.line output "逐字命中" hits

            let looksOurs (text: string) = text.Contains "xh-fl"

            Report.line
                output
                "含 xh-fl"
                (sprintf
                    "%d 条（我们的）/ %d 条（别的）"
                    (beginLines |> Array.filter looksOurs |> Array.length)
                    (beginLines |> Array.filter(looksOurs >> not) |> Array.length))

            Report.conclusion output "探测完成：看上面的 len 与转义，决定库里能不能用 FirstLine 做 Begin 过滤"
        finally
            if not (isNull doc) then
                try
                    // finally 里不能 await，就地等：当前线程不是 STA，不会自等
                    (AutoCADTask.closeDrawingAsync 5000 doc).GetAwaiter().GetResult()
                with _ ->
                    ()

            try
                STA.run(fun () -> unsubscribe ())
            with _ ->
                ()
    }

    // ─────────────────── LISP 收口的三条硬规矩 ───────────────────
    //
    // 2026-11-15 实测出来的三点，这条把它们钉住：
    //   ① 只认自己那条 BeginLisp（FirstLine 比对）—— 首行不符就一直等不到，别人的冒充不了
    //   ② 多行裸发会被命令行拆成多次求值 —— 库直接报错，要求包 (progn ...)
    //   ③ 正常单行照旧 Completed（串行门与过滤都不挡正路）

    [<GuardedFact>]
    member this.``AutoCAD LISP 只认自己的首行、多行必须包 progn``() : Task = task {
        Report.title output "acad　LISP 收口：FirstLine 认人 + 多行必须包 progn"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let! acad = AutoCADTask.GetApplicationAsync pid
        let! doc = AutoCADTask.addDrawingAsync 20000 acad

        try
            let options =
                { EventPair.defaults with
                    Timeout = Some(TimeSpan.FromSeconds 2.0)
                    // 退订要回 STA，但不能阻塞等 STA：EndLisp 可能就在 STA 线程上送达
                    Unsubscribe = fun s -> STA.runAsync(fun () -> s.Dispose()) |> ignore }

            // ① 期望的首行永远不会出现：发的是另一段，过滤生效就该等不到
            let app = STA.run(fun () -> doc.Application)

            let mutable mismatched = ""

            try
                let! _ =
                    (STA.runAsync(fun () ->
                        AcadBeginEnd.runWith
                            options
                            (AcadBeginEnd.lispMatching app "(setq xh-never 1)")
                            (fun () -> doc.SendCommand("(setq xh-other 1)\n"))))
                        .Unwrap()

                mismatched <- "完成了（没按 FirstLine 过滤，串台没挡住）"
            with :? TimeoutException ->
                mismatched <- "超时（正确：别人的 BeginLisp 不算数）"

            Report.line output "首行不符" mismatched
            Should.equal "超时（正确：别人的 BeginLisp 不算数）" mismatched

            // ② 多行裸发：首行括号已闭合，后面还有行 → 会被拆成两次求值
            let mutable splitSay = ""

            try
                let! _ = AutoCADTask.runLispAsync doc "(setq xh-a 1)\n(setq xh-b 2)"
                splitSay <- "没报错（不对：等不到整段）"
            with :? ArgumentException as ex ->
                splitSay <- sprintf "报错：%s" (ex.Message.Split('。').[0])

            Report.line output "多行裸发" splitSay
            Should.equal true (splitSay.StartsWith "报错")

            // ③ 多行包进 progn：一次求值，正常收口
            let! wrapped =
                AutoCADTask.runLispAsync doc "(progn\n  (setq xh-c 1)\n  (setq xh-d 2)\n)"

            Report.line output "包 progn" (sprintf "%A" wrapped)
            Should.equal Completed wrapped

            // ④ 正常单行
            let! plain = AutoCADTask.runLispAsync doc "(setq xh-ok 1)"
            Report.line output "单行" (sprintf "%A" plain)
            Should.equal Completed plain

            Report.conclusion output "三条都对：首行不符等不到、裸多行报错、包 progn 与单行正常收口"
        finally
            try
                (AutoCADTask.closeDrawingAsync 20000 doc).GetAwaiter().GetResult()
            with _ ->
                ()
    }

    // ─────────────────── 并发两条 LISP 会不会串台 ───────────────────
    //
    // 串台的**定义性表现**：短的那条先收口，它的 EndLisp 把长的那条也放行了 ——
    // 长的一侧「Task 返回了，活没干完」。库用 per-HWND 串行门堵这个。
    //
    // 判据不用秒表当尺子（实测同一段自旋第二次跑快 2.5 倍，时长不可比），改用两个硬证据：
    //   ① **副作用**：每条 LISP 自己写结果文件；Task 返回的瞬间文件必须已经存在 ——
    //      被提前放行时活还在跑，文件不在。这一步不经过 acad，COM 过滤器也掩盖不了。
    //   ② **完成时序**：同一个 Stopwatch 记完成时刻，门生效则**长的先完成、短的后完成**；
    //      串台时短的一完成就把长的放行，顺序反过来。
    // ③ 组故意让两条首行**完全一样**（都以 `(progn` 开头）：FirstLine 认人救不了这种，
    // 只剩门能挡 —— 这一组才是门存在的理由。

    [<GuardedFact>]
    member this.``AutoCAD 并发两条 LISP 不串台``() : Task = task {
        Report.title output "acad　并发两条 LISP：串行门挡串台"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做")

        let pid = int pidText
        let! acad = AutoCADTask.GetApplicationAsync pid
        let! doc = AutoCADTask.addDrawingAsync 20000 acad

        let dir = Path.Combine(Path.GetTempPath(), "xunithost-lisp-race")
        Directory.CreateDirectory dir |> ignore

        // AutoLISP 的 open 认正斜杠；反斜杠在 LISP 字符串里要转义，统一换掉
        let slashed (path: string) = path.Replace('\\', '/')

        let reset (name: string) =
            let p = Path.Combine(dir, name + ".txt")
            if File.Exists p then File.Delete p
            p

        // 长任务：**先写 started**（证明它真的开始在跑了），再自旋，最后写 done。
        // 首行是 `(progn` —— ③④ 组让两条首行完全相同，FirstLine 认人就救不了。
        let longCode (n: int) (tag: string) (started: string) (doneFile: string) =
            [ "(progn"
              sprintf "  (setq %s-f (open \"%s\" \"w\"))" tag (slashed started)
              sprintf "  (if %s-f (progn (write-line \"started\" %s-f) (close %s-f)))" tag tag tag
              sprintf "  (setq %s-i 0)" tag
              sprintf "  (while (< %s-i %d) (setq %s-i (1+ %s-i)))" tag n tag tag
              sprintf "  (setq %s-g (open \"%s\" \"w\"))" tag (slashed doneFile)
              sprintf "  (if %s-g (progn (write-line \"done\" %s-g) (close %s-g)))" tag tag tag
              ")" ]
            |> String.concat "\n"

        // 短任务：单行，首行不以 `(progn` 开头 —— ② 组用它让 FirstLine 认人也能生效
        let shortCode (tag: string) (doneFile: string) =
            sprintf
                "(if (setq %s-f (open \"%s\" \"w\")) (progn (write-line \"done\" %s-f) (close %s-f)))"
                tag
                (slashed doneFile)
                tag
                tag

        // 短任务的另一种：首行同样是 `(progn` —— ③④ 组用它把「认人」排除掉，只剩门
        let shortProgn (tag: string) (doneFile: string) =
            [ "(progn"
              sprintf "  (setq %s-f (open \"%s\" \"w\"))" tag (slashed doneFile)
              sprintf "  (if %s-f (progn (write-line \"done\" %s-f) (close %s-f)))" tag tag tag
              ")" ]
            |> String.concat "\n"

        // 等长任务真的跑起来（它自己写了 started）再发第二条：
        // 时序由 acad 决定，不靠 sleep 猜 —— 上版用 Delay 200，结果短任务常常先拿到门
        let waitFile (file: string) (limitMs: int) =
            let sw = System.Diagnostics.Stopwatch.StartNew()

            while not (File.Exists file) && sw.ElapsedMilliseconds < int64 limitMs do
                System.Threading.Thread.Sleep 20

            File.Exists file

        try
            let clock = System.Diagnostics.Stopwatch.StartNew()

            // ② 走门 + 首行不同：长任务先跑起来，再发短任务
            let started2 = reset "started-diff"
            let longDone2 = reset "long-diff"
            let shortDone2 = reset "short-diff"

            let longWork2 =
                task {
                    let! outcome = AutoCADTask.runLispAsync doc (longCode 2000000 "xh-d2" started2 longDone2)
                    return outcome, clock.ElapsedMilliseconds, File.Exists longDone2
                }

            let! startedSeen2 = Task.Run(fun () -> waitFile started2 15000)

            let shortWork2 =
                task {
                    let! outcome = AutoCADTask.runLispAsync doc (shortCode "xh-s2" shortDone2)
                    return outcome, clock.ElapsedMilliseconds, File.Exists shortDone2
                }

            let! (longOutcome2, longEnd2, longDoneSeen2) = longWork2
            let! (shortOutcome2, shortEnd2, shortDoneSeen2) = shortWork2

            Report.line output "② 首行不同·长任务" (sprintf "%A 完成于 %d ms，返回时自己的文件已在=%b" longOutcome2 longEnd2 longDoneSeen2)
            Report.line output "② 首行不同·短任务" (sprintf "%A 完成于 %d ms，返回时自己的文件已在=%b" shortOutcome2 shortEnd2 shortDoneSeen2)

            // ③ 走门 + 首行相同（都是 `(progn`）：FirstLine 认人失效，只剩门能挡
            let started3 = reset "started-same"
            let longDone3 = reset "long-same"
            let shortDone3 = reset "short-same"

            let longWork3 =
                task {
                    let! outcome = AutoCADTask.runLispAsync doc (longCode 2000000 "xh-d3" started3 longDone3)
                    return outcome, clock.ElapsedMilliseconds, File.Exists longDone3
                }

            let! startedSeen3 = Task.Run(fun () -> waitFile started3 15000)

            let shortWork3 =
                task {
                    let! outcome = AutoCADTask.runLispAsync doc (shortProgn "xh-s3" shortDone3)
                    return outcome, clock.ElapsedMilliseconds, File.Exists shortDone3
                }

            let! (longOutcome3, longEnd3, longDoneSeen3) = longWork3
            let! (shortOutcome3, shortEnd3, shortDoneSeen3) = shortWork3

            Report.line output "③ 首行相同·长任务" (sprintf "%A 完成于 %d ms，返回时自己的文件已在=%b" longOutcome3 longEnd3 longDoneSeen3)
            Report.line output "③ 首行相同·短任务" (sprintf "%A 完成于 %d ms，返回时自己的文件已在=%b" shortOutcome3 shortEnd3 shortDoneSeen3)

            // ④ 对照：**绕过串行门**，同样两条首行 `(progn`。这一组故意让串台有机会发生。
            let started4 = reset "started-raw"
            let longDone4 = reset "long-raw"
            let shortDone4 = reset "short-raw"
            let app = STA.run(fun () -> doc.Application)

            let rawOptions =
                { EventPair.defaults with
                    Timeout = Some(TimeSpan.FromSeconds 15.0) }

            let raw (code: string) =
                (STA.runAsync(fun () ->
                    AcadBeginEnd.runWith rawOptions (AcadBeginEnd.lispMatching app "(progn") (fun () ->
                        // 发送形态和库保持一致（裁首尾空白 + 只补一个换行），否则测的不是同一回事
                        doc.SendCommand(code.Trim() + "\n"))))
                    .Unwrap()

            let rawLongWork =
                task {
                    let! outcome = raw (longCode 2000000 "xh-d4" started4 longDone4)
                    return outcome, clock.ElapsedMilliseconds, File.Exists longDone4
                }

            let! startedSeen4 = Task.Run(fun () -> waitFile started4 15000)

            let rawShortWork =
                task {
                    let! outcome = raw (shortProgn "xh-s4" shortDone4)
                    return outcome, clock.ElapsedMilliseconds, File.Exists shortDone4
                }

            let! (rawLongOutcome, rawLongEnd, rawLongDoneSeen) = rawLongWork
            let! (rawShortOutcome, rawShortEnd, rawShortDoneSeen) = rawShortWork

            Report.line output "④ 不过门·长任务" (sprintf "%A 完成于 %d ms，返回时自己的文件已在=%b" rawLongOutcome rawLongEnd rawLongDoneSeen)

            Report.line
                output
                "④ 不过门·短任务"
                (sprintf
                    "%A 完成于 %d ms，返回时自己的文件已在=%b（false = 被长任务的 EndLisp 放行，串台坐实）"
                    rawShortOutcome
                    rawShortEnd
                    rawShortDoneSeen)

            Report.conclusion output "判据：门内的两条，各自返回时自己的文件必须在（活真干完），且短任务不得抢在长任务之前收口"

            Should.equal true startedSeen2
            Should.equal true startedSeen3
            Should.equal true startedSeen4
            Should.equal Completed longOutcome2
            Should.equal true longDoneSeen2
            Should.equal Completed shortOutcome2
            Should.equal true shortDoneSeen2
            Should.equal true (shortEnd2 >= longEnd2)
            Should.equal Completed longOutcome3
            Should.equal true longDoneSeen3
            Should.equal Completed shortOutcome3
            Should.equal true shortDoneSeen3
            Should.equal true (shortEnd3 >= longEnd3)
        finally
            try
                (AutoCADTask.closeDrawingAsync 20000 doc).GetAwaiter().GetResult()
            with _ ->
                ()
    }

    // ─────────────────── 送进命令行前必须裁首尾空白 ───────────────────
    //
    // 空行在命令行里不是「什么都不做」，而是**重复上一条命令**：新建的文档里上一条正好是
    // HELP，一个空回车就直接弹出帮助窗口 —— 纯属多余动作。尾随多一个 `\n` 就等于一次
    // 空回车，所以库统一裁首尾空白、只补一个换行（`AutoCADTask.sendLine`）。
    //
    // 探针用 `_.DIST`：给完两个点就结束、没有任何副作用。要是多余的空白真被送进去，
    // 命令行会重复 DIST 并停在「指定第一个点」，EndCommand 就等不到 —— 这条会超时失败。
    // 超时压到 5 秒，失败也快。

    [<GuardedFact>]
    member this.``AutoCAD 发命令裁掉首尾空白、空输入被拒``() : Task = task {
        Report.title output "acad　命令行输入：裁首尾空白、空输入直接拒"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做")

        let pid = int pidText
        let! acad = AutoCADTask.GetApplicationAsync pid
        let! doc = AutoCADTask.addDrawingAsync 20000 acad

        let options =
            { EventPair.defaults with
                Timeout = Some(TimeSpan.FromSeconds 5.0) }

        try
            // ① 结尾不给换行：库负责补一个
            let! bare = AutoCADTask.sendCommandAsync options doc "_.DIST\n0,0\n100,0"
            Report.line output "① 无尾随换行" bare

            // ② 尾随三个空行：必须裁掉，否则 DIST 被重复、卡在「指定第一个点」
            let! trailing = AutoCADTask.sendCommandAsync options doc "_.DIST\n0,0\n100,0\n\n\n"
            Report.line output "② 尾随 3 个空行" trailing

            // ③ 首部也带空白（多行输入首行只剩空白同样等于空回车）
            let! leading = AutoCADTask.sendCommandAsync options doc "   \n  _.DIST\n0,0\n100,0\n\n"
            Report.line output "③ 首部空白 + 尾随空白" leading

            // ④ 纯空白：直接拒，不发出去（发了就是一次空回车 = HELP）
            let mutable blankSay = ""

            try
                let! _ = AutoCADTask.sendCommandAsync options doc "  \n\t \n "
                blankSay <- "没报错（不对：会被当成空回车）"
            with :? ArgumentException as ex ->
                blankSay <- sprintf "拒绝：%s" (ex.Message.Split('：').[0])

            Report.line output "④ 纯空白" blankSay

            // ⑤ sendLispAsync 也走同一个口：尾随空行不该变成空回车
            do! AutoCADTask.sendLispAsync doc "(setq xh-trim 1)\n\n\n"

            // 还能读实体数，说明没有卡在某个命令的等待输入上
            let! count = STA.runAsync(fun () -> doc.ModelSpace.Count)
            Report.line output "⑤ 发完 LISP 后实体数" (string count)

            Report.conclusion output "判据：带多余空白的命令都能正常收口（没被拆成空回车），纯空白输入被拒"

            Should.equal true (bare.ToUpperInvariant().Contains "DIST")
            Should.equal true (trailing.ToUpperInvariant().Contains "DIST")
            Should.equal true (leading.ToUpperInvariant().Contains "DIST")
            Should.equal true (blankSay.StartsWith "拒绝")
        finally
            // 万一卡在「指定第一个点」，先按 Esc 收场，别把用户的 acad 留在命令里
            try
                (STA.runAsync(fun () -> doc.SendCommand("\u0003"))).GetAwaiter().GetResult()
                |> ignore
            with _ ->
                ()

            try
                (AutoCADTask.closeDrawingAsync 20000 doc).GetAwaiter().GetResult()
            with _ ->
                ()
    }

    // ─────────────────── 探测：打开一份 dwg 是独立的一步 ───────────────────
    //
    // 「打开文档」不掺进 LISP、也不走命令行：COM 的 Documents.Open + 等 EndOpen。
    // 这条拿一份副本只读打开，读回 Name / 实体数，再关掉 —— 证明这条路本身是通的，
    // 跟文档里之后要跑什么无关。

    [<GuardedFact>]
    member this.``AutoCAD 打开一份 dwg 等 EndOpen``() : Task = task {
        Report.title output "acad　打开一份 dwg（COM Open + 等 EndOpen，不经过 LISP）"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let dir =
            match Environment.GetEnvironmentVariable "XUNITHOST_SYMBOL_DIR" with
            | null
            | "" -> @"C:\Application Data\AutoCAD\PID符号库"
            | value -> value

        let sample = Path.Combine(dir, "pipa-11.dwg")

        if not (File.Exists sample) then
            failwithf "样本不存在：%s" sample

        // 纯 ASCII 临时目录里放副本：只读打开，就算写坏也坏在副本上
        let temp =
            Path.Combine(Path.GetTempPath(), "xunit_open_" + Guid.NewGuid().ToString("N").Substring(0, 8))

        Directory.CreateDirectory temp |> ignore
        let copy = Path.Combine(temp, "pipa-11.dwg")
        File.Copy(sample, copy)

        Report.line output "样本" (sprintf "%s｜%d 字节" copy (FileInfo(copy).Length))

        let sourceSize = FileInfo(sample).Length

        try
            let! acad = AutoCADTask.GetApplicationAsync pid

            Report.line output "现场" (sprintf "PID %d｜打开着 %d 份文档" pid (STA.run(fun () -> acad.Documents.Count)))

            let options =
                { EventPair.defaults with
                    Timeout = Some(TimeSpan.FromSeconds 60.0)
                    Unsubscribe = fun s -> STA.runAsync(fun () -> s.Dispose()) |> ignore }

            let! doc = AutoCADTask.openDrawingFileAsync options acad copy

            Report.line output "打开" (sprintf "%s｜%s" (STA.run(fun () -> doc.Name)) (STA.run(fun () -> doc.FullName)))

            Report.line
                output
                "内容"
                (sprintf "模型空间 %d 个实体" (STA.run(fun () -> doc.ModelSpace.Count)))

            // 只读打开：源文件一个字节都不该变
            Should.equal sourceSize (FileInfo(sample).Length)
            Report.line output "源文件" (sprintf "%s｜%d 字节（未动）" sample (FileInfo(sample).Length))

            do! AutoCADTask.closeDrawingAsync 10000 doc

            Report.line
                output
                "收尾"
                (sprintf "已关｜现场剩 %d 份文档" (STA.run(fun () -> acad.Documents.Count)))

            Report.conclusion output "通过：COM 打开 + EndOpen 这条路可用，与文档里跑不跑 LISP 无关"
        finally
            try
                Directory.Delete(temp, true)
            with _ ->
                ()
    }

    // ─────────────────── 清场：关掉历次失败留下的空白未命名文档 ───────────────────
    //
    // Fact 中途失败时新开的.DrawingN 会留在用户的 acad 里。这条只认两个条件**同时**成立：
    // 没落盘（FullName 为空）且模型空间 0 个实体 —— 用户在未命名图里画过东西就一定不会被关。

    [<GuardedFact>]
    member this.``AutoCAD 清掉遗留的空白未命名文档``() : Task = task {
        Report.title output "acad　清场：关掉遗留的空白未命名文档"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做，先看进程号再设环境变量")

        let pid = int pidText

        let! acad = AutoCADTask.GetApplicationAsync pid

        // 先拍快照再关：边迭代边关会动到集合。
        // 索引是 **0 基**（acad 的 Documents.Item 传 1 会报 Unexpected HRESULT）
        let snapshot =
            STA.run(fun () ->
                [ for index in 0 .. acad.Documents.Count - 1 ->
                      let doc = acad.Documents.Item index

                      let saved =
                          if String.IsNullOrEmpty doc.FullName then
                              ""
                          else
                              doc.FullName

                      (doc.Name, saved, doc.ModelSpace.Count) ])

        Report.line output "快照" (sprintf "%d 份文档" snapshot.Length)

        for name, saved, used in snapshot do
            Report.line
                output
                (sprintf "文档 %s" name)
                (sprintf "落盘=%s｜模型空间 %d 个实体" (if saved = "" then "否" else saved) used)

        // 两种垃圾：① 从未落盘的空白 DrawingN；② 落盘在 xunit_* 临时目录里的图
        // —— 那套目录名是 GUID 起的（xunit_pipa_ / xunit_open_ / xunit_probe_），用户不可能往里
        //    存东西，所以那个路径下的文档一律算孤儿，不管模型空间里有几个实体
        let victims =
            snapshot
            |> List.filter(fun (name, saved, used) ->
                if saved = "" then
                    used = 0 && Regex.IsMatch(name, @"^Drawing\d+\.dwg$")
                else
                    saved.Contains "xunit_")
            |> List.map(fun (name, _, _) -> name)

        for name in victims do
            let closed =
                STA.run(fun () ->
                    let target =
                        [ for index in 0 .. acad.Documents.Count - 1 -> acad.Documents.Item index ]
                        |> List.tryFind(fun doc -> doc.Name = name)

                    match target with
                    | Some doc ->
                        doc.Close(box false, Type.Missing)
                        true
                    | None -> false)

            Report.line output "关闭" (sprintf "%s｜%b" name closed)

        Report.conclusion output (sprintf "清场完成：关掉 %d 份空白文档，别的都没动" victims.Length)
    }

    // ───────────── 把显式指定的几份中文名 dwg 拼进一张新图（本次：4 张高安屯 P&ID） ─────────────
    //
    // 与上面「拼符号库」的区别：源图是**显式给定的完整路径**、文件名是中文。
    // AutoLISP 按 GBK 读 .lsp，中文进脚本会坏，所以源图先复制到纯 ASCII 临时目录、
    // 重命名为 p1..p4，脚本里只出现 ASCII；结果文件里也是 p1..p4，F# 侧再映射回中文名报告。
    // 源图只读；在活着的 acad 里新建一张图，各 dwg 作为块插进去、网格排布、另存成品；
    // 做完关掉自己新建的文档，用户手上的图纸与源图一个字不动。
    //
    // 跑法（两个环境变量都可省，省了用本次默认值）：
    //   XUNITHOST_ACAD_PID=<pid> XUNITHOST_JOIN_SOURCES="路径1|路径2|..." XUNITHOST_JOIN_OUT="成品.dwg" \
    //   xUnitHost.exe -method "*四张图拼进一张*" -noColor -showLiveOutput

    [<GuardedFact>]
    member this.``把四张图拼进一张新图``() : Task = task {
        Report.title output "acad　把显式指定的 4 份中文名 dwg 拼进一张新图"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要在活着的 acad 上做")

        let pid = int pidText

        // 本次默认值：4 张高安屯 P&ID；可用环境变量覆盖为任意「|」分隔的完整路径
        let defaultDir = @"C:\崔胜利\群有\京城环保"

        let defaultNames =
            [ "高安屯PID-尿素溶液输送系统.dwg"
              "高安屯PID-尿素热解系统.dwg"
              "高安屯PID-SGH加热蒸汽及疏水系统接口.dwg"
              "高安屯PID-SGH加热蒸汽及疏水系统.dwg" ]

        let sources =
            match Environment.GetEnvironmentVariable "XUNITHOST_JOIN_SOURCES" with
            | null
            | "" -> defaultNames |> List.map(fun n -> Path.Combine(defaultDir, n)) |> Array.ofList
            | text -> text.Split('|') |> Array.map(fun s -> s.Trim()) |> Array.filter(fun s -> s <> "")

        let target =
            match Environment.GetEnvironmentVariable "XUNITHOST_JOIN_OUT" with
            | null
            | "" -> Path.Combine(defaultDir, "高安屯PID-四图合并.dwg")
            | value -> value

        if File.Exists target then
            failwithf "成品已存在，不覆盖：%s（先挪走它，或设 XUNITHOST_JOIN_OUT 换个名字）" target

        for src in sources do
            if not (File.Exists src) then
                failwithf "源图不存在：%s" src

        Report.line output "源" (sprintf "%d 份" sources.Length)

        for src in sources do
            Report.line output "源图" src

        Report.line output "目标" target

        // 纯 ASCII 临时目录：中文名 → p1..p4，躲开 .lsp 的 GBK 读法
        let temp =
            Path.Combine(Path.GetTempPath(), "xunit_join4_" + Guid.NewGuid().ToString("N").Substring(0, 8))

        Directory.CreateDirectory temp |> ignore

        let asciiNames = sources |> Array.mapi(fun i _ -> sprintf "p%d" (i + 1)) |> Array.toList

        let nameMap =
            sources |> Array.mapi(fun i src -> sprintf "p%d" (i + 1), Path.GetFileName src) |> Map.ofArray

        Array.iter2 (fun src ascii -> File.Copy(src, Path.Combine(temp, ascii + ".dwg"))) sources (Array.ofList asciiNames)

        let scriptPath = Path.Combine(temp, "join.lsp")
        let resultPath = Path.Combine(temp, "join.txt")
        let savePath = Path.Combine(temp, "merged.dwg")

        LispCheck.writeScript scriptPath (String.Join("\r\n", AcadJoin.script temp asciiNames resultPath savePath) + "\r\n")

        /// 结果行里的 pN 换回中文名，报告里看得懂
        let showLine (line: string) =
            if line.StartsWith "ok " || line.StartsWith "fail " then
                let toks = line.Split(' ')

                if toks.Length >= 2 then
                    match nameMap |> Map.tryFind toks.[1] with
                    | Some cn -> toks.[0] + " " + cn + line.Substring(toks.[0].Length + 1 + toks.[1].Length)
                    | None -> line
                else
                    line
            else
                line

        try
            let! acad = AutoCADTask.GetApplicationAsync pid

            let count = STA.run(fun () -> acad.Documents.Count)
            Report.line output "现场" (sprintf "PID %d｜打开着 %d 份文档" pid count)

            // Add + 等它能应答；探活失败库会自己关掉半成品
            let! doc = AutoCADTask.addDrawingAsync 20000 acad
            mine <- Some doc

            Report.line output "新图" (STA.run(fun () -> doc.Name))

            let options =
                { EventPair.defaults with
                    Timeout = Some(TimeSpan.FromSeconds 300.0)
                    // 退订要回 STA，但不能阻塞等 STA：EndLisp 可能就在 STA 线程上送达
                    Unsubscribe = fun s -> STA.runAsync(fun () -> s.Dispose()) |> ignore }

            let! outcome =
                STA.runAsync(fun () ->
                    AutoCADTask.sendLispAndWaitAsync
                        options
                        doc
                        (sprintf "(load \"%s\")" (AcadJoin.lispPath scriptPath)))
                    .Unwrap()

            Report.line output "求值" (sprintf "%A（等的是 EndLisp，不代表成功）" outcome)

            let! encoding, lines = TextFile.decodeAllLinesAsync resultPath

            Report.line output "结果文件" (sprintf "%s｜编码 %s｜%d 行" resultPath encoding lines.Length)

            for line in lines do
                Report.line output "结果" (showLine line)

            let oks = lines |> Array.filter(fun line -> line.StartsWith "ok ")
            let fails = lines |> Array.filter(fun line -> line.StartsWith "fail ")
            let tail = lines |> Array.filter(fun line -> not (line.StartsWith "ok " || line.StartsWith "fail "))

            for line in tail do
                Report.line output "汇总" line

            Should.equal sources.Length oks.Length
            Should.equal 0 fails.Length
            Should.equal true (Array.contains "done" lines)
            Should.equal true (File.Exists savePath)

            let size = FileInfo(savePath).Length
            Report.line output "临时 dwg" (sprintf "%d 字节" size)
            Should.equal true (size > 0L)

            File.Copy(savePath, target)
            Report.line output "成品" (sprintf "%s｜%d 字节" target (FileInfo(target).Length))

            // 已另存，关掉自己新开的这一个（丢改动，绝不弹保存提示）；源图与用户图纸不动
            closeMine ()
            Report.line output "收尾" "新文档已关，源图与用户原来那张图纸一个字没动"

            Report.conclusion output (sprintf "通过：%d 份 dwg 拼进一张，成品 %s" oks.Length target)
        finally
            closeMine ()

            try
                Directory.Delete(temp, true)
            with _ ->
                ()
    }
