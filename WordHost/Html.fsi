/// 用途：DOCX ↔ 无格式 HTML 转换与 DOCX XML 操作，含目录、外部转换器、样式清洗与参考文档。
/// 调用：WordToHtml 侧走 Word；HtmlToDocx 侧可直出；Pandoc 为外部转换入口。

namespace WordHost
/// 内部辅助：OOXML 名字与子元素顺序契约，同程序集内开放给各转换模块。
[<AutoOpen>]
module internal DocxXml =

    val wNs: System.Xml.Linq.XNamespace
    val w: name: string -> System.Xml.Linq.XName
    val wpNs: System.Xml.Linq.XNamespace
    val aNs: System.Xml.Linq.XNamespace
    val wp: name: string -> System.Xml.Linq.XName
    val a: name: string -> System.Xml.Linq.XName
    val pPrOrder: string list
    val tcPrOrder: string list
    val tblPrOrder: string list
    val rPrOrder: string list
    val styleOrder: string list
    val tblStylePrOrder: string list
    val sectPrOrder: string list
    val insertOrdered: order: string list -> parent: System.Xml.Linq.XElement -> child: System.Xml.Linq.XElement -> unit
    val ensureChild: order: string list -> parent: System.Xml.Linq.XElement -> name: string -> System.Xml.Linq.XElement
    val attrVal: e: System.Xml.Linq.XElement -> name: string -> string option
    val childValue: e: System.Xml.Linq.XElement -> child: string -> name: string -> string option

/// 内部辅助：落盘与 JSON 文本，统一 UTF-8 with BOM 加 CRLF。
[<AutoOpen>]
module internal DocxText =

    val jsonString: s: string -> string
    val jsonObject: fields: (string * string) list -> string
    val writeText: path: string -> text: string -> unit

/// 用途：docx 按 zip 包做内存改写与原子替换：保留条目顺序与时间戳，先写 .tmp 自检通过才替换；备份落 %TEMP%。
/// 范围：不操作 HTML，只处理 docx zip 包。
/// 调用：edit path parts；backup path stage。
[<RequireQualifiedAccess>]
module DocxPackage =

    /// 正文（document.xml）的部件名。
    val documentPart: string

    /// 样式（styles.xml）的部件名。
    val stylesPart: string

    /// 文档设置（settings.xml）的部件名。
    val settingsPart: string

    /// 包内全部条目及其原始字节。
    val entries: path: string -> (string * byte array) list

    /// 某个部件的字节；部件不存在时为空。
    val readPart: path: string -> part: string -> byte array option

    /// 部件字节对应的 XML 文档。
    val parseXml: bytes: byte array -> System.Xml.Linq.XDocument

    /// 某个部件的 XML 文档；部件不存在时为空。
    val readXml: path: string -> part: string -> System.Xml.Linq.XDocument option

    /// 改动后的 XML 对应的部件字节。
    val serialize: original: byte array -> doc: System.Xml.Linq.XDocument -> byte array

    /// docx 包的完整性检查结论；包不可用时为问题描述。
    val test: path: string -> string option

    /// 对若干部件做 XML 改写并回写整个包，返回被改动的部件名或错误信息。
    val edit:
        path: string -> edits: (string * (System.Xml.Linq.XDocument -> bool)) list -> Result<string list, string>

    /// docx 的备份副本路径。
    val backup: path: string -> stage: string -> string

    /// 按给定部件新建的 docx，返回写入的部件名或错误信息。
    val create: path: string -> parts: (string * byte array) list -> Result<string list, string>

/// 范围：不直接读写 HTML；操作 pandoc 输入副本的 TOC 域。
/// 用途：删 TOC 域并在原位留〔目录〕占位段；返回删除段数，无目录域返回 0。
/// 调用：strip inputPath；写回时按占位段删掉并在 Word 里重建目录。
[<RequireQualifiedAccess>]
module Toc =

    /// 目录处的占位文字 `〔目录〕`。
    val placeholder: string

    /// 删除 TOC 域并在原位留下占位段，返回删掉的段数（本来没有目录域则为 0）。
    val strip: inputPath: string -> int
