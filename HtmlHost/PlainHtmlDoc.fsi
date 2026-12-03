namespace HtmlHost

/// 无格式 HTML 的读写底座：读文本、探换行、按 XML 解析（PreserveWhitespace）、写回（UTF-8 BOM + 指定换行）。
/// PlainHtmlClean / PlainHtmlIds 共用这一份 XmlWriterSettings，避免两套写法在 BOM 与 CRLF 上漂移。
/// XML 解析器会把 CRLF 规范成 LF，写回时用 NewLineHandling.Replace 还原。
/// 用途：无格式 HTML 读写底座：按 XML 解析、探测换行、按约定写回文件。
/// 调用：load path 得 (doc, newline)；writeFile newline path doc。
[<RequireQualifiedAccess>]
module PlainHtmlDoc =

    val detectNewline: raw: string -> string

    val writeFile: newline: string -> path: string -> doc: System.Xml.Linq.XDocument -> unit

    val load: path: string -> System.Xml.Linq.XDocument * string
