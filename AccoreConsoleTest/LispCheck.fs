/// 送 LISP 进 accoreconsole / AutoCAD 之前的**语法闸门**。
///
/// 为什么要有这一道：AutoCAD 2020 的 AutoLISP 读到语法错误只回一句
/// `malformed list on input`，不给行号；accoreconsole 那条线更糟 —— 错话混在
/// UTF-16LE 的 stdout 里，得先把字节落盘再认，而且脚本已经交出去了，副本也白跑一趟。
///
/// 现在所有 `.lsp` 在**写盘之前**都先过一遍 `FSharp.AutoLisp`（fslex/fsyacc 生成的
/// 词法器 + S-表达式读入器 + AutoLISP 特殊形式检查，见 ../../FSharp.AutoLisp）：
///   · 词法：字符串转义、数字、注释、符号字符集；
///   · 语法：括号是否配平、S-表达式结构（LALR 表驱动，出错能拿到当前位置）；
///   · 语义：defun 参数表 / setq 成对 / if·cond·while 的形状 / 常用内置函数的参数个数。
///
/// 有错就带着 `行:列`、出错那一行原文、尖号一起抛出来 —— 在测试进程里当场失败，
/// 绝不会把坏脚本交给 acad。合法脚本一律放行（只报结构上确定无疑的问题，不做类型推断）。
///
/// 关掉：环境变量 `XUNITHOST_LISP_CHECK=off`（确认是工具误报时才用，别当常规开关）。
///
/// 与 `xUnitHost/LispCheck.fs` 同源：acad.exe COM 那条线也要用同一道闸门。
/// 两个项目各自持有一份，是为了谁都不必引用对方的测试工程；改一处就同步改另一处。
namespace AccoreConsoleTest

open System
open System.IO
open System.Text
open FSharp.AutoLisp

module internal LispCheck =

    /// 闸门开关。默认开：这个工具的价值就在「默认拦一手」。
    let private disabled =
        match Environment.GetEnvironmentVariable "XUNITHOST_LISP_CHECK" with
        | null
        | "" -> false
        | value ->
            match value.Trim().ToLowerInvariant() with
            | "off"
            | "0"
            | "false"
            | "no" -> true
            | _ -> false

    /// 行切分：诊断里的行号是 1 起的，和文件里看到的一致
    let private splitLines (text: string) =
        text.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n')

    /// 一条诊断画成三行：`位置: 说明` / 出错那一行 / 尖号。
    /// 括号问题全是结构性的，不画出来人就只能去数括号。
    let private show (lines: string array) (diagnostic: Diagnostic) =
        let pos = diagnostic.Range.Start
        let original = if pos.Line >= 1 && pos.Line <= lines.Length then lines.[pos.Line - 1] else ""

        // Tab 摊成 4 格再算尖号位置，否则对不上
        let text = original.Replace("\t", "    ").TrimEnd()
        let column = max 1 pos.Column

        let width =
            if diagnostic.Range.End.Line = pos.Line then
                max 1 (diagnostic.Range.End.Column - pos.Column)
            else
                max 1 (text.Length - column + 1)

        [ sprintf "%d:%d: %s %s: %s" pos.Line pos.Column diagnostic.Severity.Text diagnostic.Code diagnostic.Message
          "    " + text
          "    " + String(' ', min (column - 1) text.Length) + String('^', min width (max 1 (text.Length - column + 1))) ]

    /// 正文里的非 ASCII 行号（1 起）。
    /// 这些字本身不是语法错，但 .lsp 是按 ASCII 写盘的（AutoCAD 2020 按本地 ANSI 读），
    /// 写出去会变成 `?`：注释里无所谓，字符串里就是真 bug。只报告，不拦。
    let nonAsciiLines (text: string) : int list =
        splitLines text
        |> Array.indexed
        |> Array.choose(fun (index, line) -> if line |> Seq.exists(fun c -> int c > 127) then Some(index + 1) else None)
        |> List.ofArray

    /// 全部诊断（错误 + 警告），供报告里逐条贴出来
    let diagnostics (text: string) : Diagnostic list =
        if disabled then
            []
        else
            (FSharp.AutoLisp.AutoLisp.checkWithDefaults text).Diagnostics

    /// 查一遍，返回一行摘要：`12 个顶层表达式｜0 错 0 警告｜非 ASCII 2 行`。
    /// **有错误就抛**，消息里带 行:列、出错那一行、尖号 —— 调用方不用另外拼报告。
    let check (name: string) (text: string) : string =
        if disabled then
            "闸门已关（XUNITHOST_LISP_CHECK=off），未检查"
        else
            let result = FSharp.AutoLisp.AutoLisp.checkWithDefaults text

            let errors =
                result.Diagnostics |> List.filter(fun d -> d.Severity = Severity.Error)

            let warnings =
                result.Diagnostics |> List.filter(fun d -> d.Severity = Severity.Warning)

            if not errors.IsEmpty then
                let lines = splitLines text
                let detail = errors |> List.collect(show lines) |> String.concat Environment.NewLine

                failwithf
                    "AutoLISP 语法检查没过：%s（%d 个错误）%s%s%s（这是送进 AutoCAD 之前的闸门；确认是工具误报可设 XUNITHOST_LISP_CHECK=off 跳过）"
                    name
                    errors.Length
                    Environment.NewLine
                    detail
                    Environment.NewLine

            let nonAscii = nonAsciiLines text

            sprintf
                "%d 个顶层表达式｜%d 错 %d 警告%s"
                result.Expressions.Length
                errors.Length
                warnings.Length
                (if nonAscii.IsEmpty then
                     ""
                 else
                     sprintf "｜非 ASCII %d 行（写盘后成 ?）" nonAscii.Length)

    /// 写 .lsp：**先查后写**。AutoCAD 2020 按本地 ANSI 读 .lsp，
    /// 所以正文一律 ASCII + CRLF（这条规矩在本项目里反复踩过，别再各写一份）。
    let writeScript (path: string) (text: string) : unit =
        check (Path.GetFileName path) text |> ignore

        let normalized =
            text.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n")

        File.WriteAllText(path, normalized, Encoding.ASCII)
