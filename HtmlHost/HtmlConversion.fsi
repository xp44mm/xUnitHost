namespace HtmlHost

[<RequireQualifiedAccess>]
module HtmlConversion =

    /// 用pandoc把 HTML 转成 docx 之前，预处理HTML清洗。
    val prepare: htmlPath: string -> string
