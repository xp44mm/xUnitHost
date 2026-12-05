namespace HtmlHost

[<RequireQualifiedAccess>]
module HtmlConversion =

    /// 用pandoc把 HTML 转成 docx 之前，预处理HTML清洗。
    /// 剥掉 `<title>` 与 `word.css` 预览链接，副本写在源 HTML 同一目录（`<名字>.pandoc.html`），原文件不动；
    /// 同一份源产出固定，故名字不带进程号；同目录是为了 pandoc 按工作目录解析 `media/` 相对路径。用完由调用方删。
    val prepare: htmlPath: string -> string
