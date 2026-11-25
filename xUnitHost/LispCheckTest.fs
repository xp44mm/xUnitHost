/// 语法闸门自己的验证（离线，不碰 AutoCAD）。
///
/// 三件事：
///   ① 正常脚本放行，并给出「几个顶层表达式 / 几错几警告」；
///   ② 坏脚本被拦下，消息里带 行:列 和出错那一行 —— acad 只回一句 malformed list，不给行号；
///   ③ 保留下来的宿主侧 LISP 正文构造器逐份过闸门，别让 acad 当第一个读者。
namespace XUnitHost

open System
open System.IO
open Xunit
open FSharp.xUnit

type LispCheckTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``闸门放行合法脚本并给出摘要``() : unit =
        Report.title output "LISP　语法闸门：合法脚本放行"

        let text =
            [ "(defun c:demo ( / p1 p2 n)"
              "  (setq n 0)"
              "  (while (< n 3)"
              "    (setq p1 (getpoint \"\\nFirst point: \"))"
              "    (command \"_.line\" p1 (list 0.0 0.0 0.0) \"\")"
              "    (setq n (1+ n)))"
              "  (princ))" ]
            |> String.concat "\r\n"

        let summary = LispCheck.check "合法脚本" text
        Report.line output "摘要" summary

        Should.equal true (summary.StartsWith "1 个顶层表达式")
        Should.equal true (summary.Contains "0 错 0 警告")
        Report.conclusion output "通过：合法脚本放行，摘要里能看出查了什么"

    [<GuardedFact>]
    member this.``闸门拒绝坏脚本并指出行号``() : unit =
        Report.title output "LISP　语法闸门：坏脚本带行号拒绝"

        let text =
            [ "(defun c:bad ( / n)"
              "  (setq n 0)"
              "  (while (< n 3)"
              "    (setq n (1+ n)))"
              "  (princ)" ]
            |> String.concat "\r\n"

        let mutable message = ""

        try
            LispCheck.check "坏脚本" text |> ignore
        with ex ->
            message <- ex.Message

        Report.line output "已拦下" (sprintf "%b（消息 %d 字）" (message <> "") message.Length)

        for line in message.Split('\n') |> Array.truncate 6 do
            Report.line output "" (line.TrimEnd())

        Should.equal true (message.Contains "AutoLISP 语法检查没过")
        Should.equal true (message.Contains "AL0002")
        Should.equal true (message.Contains "^")
        Report.conclusion output "通过：有错就在送进 acad 之前炸掉，消息里有 行:列 与出错那一行"

    [<GuardedFact>]
    member this.``坏脚本连文件都不会写出去``() : unit =
        Report.title output "LISP　语法闸门：坏脚本不落盘"

        let work = Path.Combine(Path.GetTempPath(), "xunithost-lispcheck")
        Directory.CreateDirectory work |> ignore
        let path = Path.Combine(work, "bad.lsp")

        if File.Exists path then
            File.Delete path

        try
            LispCheck.writeScript path "(defun c:bad ( / n)\r\n  (setq n (1+ n)\r\n" |> ignore
        with _ ->
            ()

        Report.line output "落盘" (sprintf "%b（%s）" (File.Exists path) path)
        Should.equal false (File.Exists path)
        Report.conclusion output "通过：查不过就连文件都不写，acad 那边不会留下半个坏脚本"

    [<GuardedFact>]
    member this.``保留的 LISP 正文构造器逐份过闸门``() : unit =
        Report.title output "LISP　语法闸门：保留的正文构造器（离线，逐份过一遍）"

        let work = Path.Combine(Path.GetTempPath(), "xunithost-lispcheck")
        Directory.CreateDirectory work |> ignore
        let p (name: string) = Path.Combine(work, name)

        let sources =
            [ "DwgProbe 探针", DwgProbe.lispSource (p "probe.txt")
              "AcadAttach 最后实体", String.Join("\r\n", AcadScript.lastEntityLines)
              "AcadAttach 命令通道脚本",
              String.Join("\r\n", AcadScript.scriptLines AcadScript.lastEntityLines (p "acadattach.txt")) ]

        let failed = ResizeArray<string * exn>()

        for name, text in sources do
            try
                let summary = LispCheck.check name text
                Report.line output name summary

                for diagnostic in LispCheck.diagnostics text |> List.filter(fun d -> d.Severity = FSharp.AutoLisp.Severity.Warning) do
                    Report.line output "" (FSharp.AutoLisp.Diagnostic.render "  " diagnostic)
            with ex ->
                failed.Add(name, ex)
                Report.line output name (sprintf "没过：%s" (ex.Message.Split('\n').[0]))

        if failed.Count > 0 then
            let detail =
                failed
                |> Seq.map(fun (name, ex) -> sprintf "【%s】%s" name ex.Message)
                |> String.concat (Environment.NewLine + Environment.NewLine)

            failwithf "%d 份 LISP 正文没通过语法闸门：%s%s%s" failed.Count Environment.NewLine detail Environment.NewLine

        Report.conclusion output (sprintf "通过：%d 份正文全部过闸门，没有一份要靠 acad 去发现括号错" sources.Length)
