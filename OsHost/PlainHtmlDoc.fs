/// 无格式 HTML 的读写底座：读文本、探换行、按 XML 解析（PreserveWhitespace）、写回（UTF-8 BOM + 指定换行）。
/// PlainHtmlClean / PlainHtmlIds 共用这一份 XmlWriterSettings，避免两套写法在 BOM 与 CRLF 上漂移。
/// XML 解析器会把 CRLF 规范成 LF，写回时用 NewLineHandling.Replace 还原。
namespace OsHost

open System.IO
open System.Text
open System.Xml
open System.Xml.Linq

[<RequireQualifiedAccess>]
module PlainHtmlDoc =

    /// 读入：BOM 优先，无 BOM 时按 UTF-8 解（与 File.ReadAllText 同口径）。
    let readText (path: string) = File.ReadAllText path

    /// 探原文件换行风格：CRLF > LF > 默认 LF。
    let detectNewline (raw: string) =
        if raw.Contains "\r\n" then "\r\n"
        elif raw.Contains "\n" then "\n"
        else "\n"

    /// 良构解析：保留空白节点，否则块间换行与缩进会被吃掉。
    let parse (raw: string) = XDocument.Parse(raw, LoadOptions.PreserveWhitespace)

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
        let raw = readText path
        parse raw, detectNewline raw
