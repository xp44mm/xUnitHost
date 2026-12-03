namespace HtmlHost

open System.IO
open System.Text
open System.Xml
open System.Xml.Linq

[<RequireQualifiedAccess>]
module PlainHtmlDoc =

    /// 探原文件换行风格：CRLF > LF > 默认 LF。
    let detectNewline (raw: string) =
        if raw.Contains "\r\n" then "\r\n"
        elif raw.Contains "\n" then "\n"
        else "\n"

    /// 写回：UTF-8 with BOM、不重排缩进、换行统一成 newline、XML 声明跟随原文档。
    let writeFile (newline: string) (path: string) (doc: XDocument) =
        let settings = XmlWriterSettings()
        settings.Encoding <- UTF8Encoding(true) :> Encoding
        settings.Indent <- false
        settings.NewLineHandling <- NewLineHandling.Replace
        settings.NewLineChars <- newline
        settings.OmitXmlDeclaration <- isNull doc.Declaration
        settings.CloseOutput <- false

        let bytes =
            use ms = new MemoryStream()

            (use writer = XmlWriter.Create(ms, settings)
             doc.Save writer
             writer.Flush())

            ms.ToArray()

        File.WriteAllBytes(path, bytes)

    /// 读 → 解析，返回（文档，换行风格）。改盘自己调 writeFile。
    let load (path: string) =
        let raw = File.ReadAllText path
        XDocument.Parse(raw, LoadOptions.PreserveWhitespace), detectNewline raw
