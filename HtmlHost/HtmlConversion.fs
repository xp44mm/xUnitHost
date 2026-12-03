namespace HtmlHost

open System
open System.Diagnostics
open System.IO
open System.Text
open System.Xml.Linq

/// 只读原 HTML、只写临时副本：剥掉会让外部转换器误判的头声明，原文件不动。
/// 调用：prepare htmlPath；返回临时副本路径，用完由调用方删。
[<RequireQualifiedAccess>]
module HtmlConversion =

    /// 转换副本要剥掉的头声明：
    ///   · `<title>`：pandoc 当文档标题，会多出一个 Title 段落（与 h1 重复）；
    ///   · `word.css` 的 `<link>`：那是给浏览器看的预览样式，不该回流进 docx。
    /// 只改临时副本，`v_plus.html` 本体保留工具引用。
    let private isPreviewLink (e: XElement) =
        e.Name.LocalName = "link"
        && (match Option.ofObj (e.Attribute(XName.Get "href")) with
            | Some href -> href.Value.Contains "word.css"
            | None -> false)

    /// 复制一份剥掉 title / preview 样式链接的临时 HTML，原文件不动。
    /// 落在 `%TEMP%\xUnitHost-html2docx`，名字带进程号，并行转换互不踩。
    let prepare (htmlPath: string) : string =
        let doc, _ = PlainHtmlDoc.load htmlPath

        for title in doc.Descendants() |> Seq.filter (fun e -> e.Name.LocalName = "title") |> List.ofSeq do
            title.Remove()

        for link in doc.Descendants() |> Seq.filter isPreviewLink |> List.ofSeq do
            link.Remove()

        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-html2docx")
        Directory.CreateDirectory dir |> ignore

        let path =
            Path.Combine(
                dir,
                sprintf "%s.%d.html" (Path.GetFileNameWithoutExtension htmlPath) (Process.GetCurrentProcess().Id)
            )

        File.WriteAllBytes(path, UTF8Encoding(false).GetBytes(doc.ToString(SaveOptions.DisableFormatting)))
        path
