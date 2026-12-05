namespace WordHost

/// DOCX → HTML 的 pandoc 输入准备：建 HTML 文件夹、复制临时 docx 副本。
type WordToHtmlPreprocessor =
    { DocxPath: string
      FolderOfHtml: string
      HtmlPath: string
      MediaDir: string }

    /// 由 docx 路径生成准备阶段路径清单。
    static member ofPath: docxPath: string -> WordToHtmlPreprocessor

    /// 原文件不动，在临时文件复制一个原件副本。
    member GetTempDocxPath: unit -> string

    /// 建 HTML 文件夹与临时目录，复制 docx 副本。
    member prepare: unit -> unit
