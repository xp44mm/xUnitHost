namespace WordHost

open System
open System.Collections.Generic
open System.Diagnostics
open System.IO
open System.IO.Compression
open System.Security.Cryptography
open System.Text
open System.Text.RegularExpressions
open System.Xml
open System.Xml.Linq

/// 无格式 HTML 与 Word 之间的两个方向的工具化实现（契约见 HtmlTest/docx-to-html.md、
/// HtmlTest/html-to-docx.md，那两份文档里的代码以本文件为唯一实现）。
///
///
/// 本文件 docx 侧与两侧衔接。
/// OOXML 主命名空间的短名字：`w "p"` 就是 `{…/wordprocessingml/2006/main}p`。
/// 属性、元素都按 XName 处理，不裸拼字符串——docx 里前缀会变，命名空间不会。



[<AutoOpen>]
module internal DocxXml =

    let wNs = XNamespace.Get "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    let w (name: string) = wNs + name

    /// 图片：`wp:extent` 是画布上的框（EMU），`a:ext` 是图形内部的同一尺寸，两处必须同步。
    let wpNs =
        XNamespace.Get "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

    let aNs = XNamespace.Get "http://schemas.openxmlformats.org/drawingml/2006/main"

    let wp (name: string) = wpNs + name

    let a (name: string) = aNs + name

    /// pPr / tcPr / tblPr 的子元素顺序是 schema 契约，顺序错了 Word 会报「内容有问题」。
    let pPrOrder =
        [ "pStyle"; "keepNext"; "keepLines"; "pageBreakBefore"; "framePr"; "widowControl"; "numPr"
          "suppressLineNumbers"; "pBdr"; "shd"; "tabs"; "suppressAutoHyphens"; "kinsoku"
          "wordWrap"; "overflowPunct"; "topLinePunct"; "autoSpaceDE"; "autoSpaceDN"; "bidi"
          "adjustRightInd"; "snapToGrid"; "spacing"; "ind"; "contextualSpacing"; "mirrorIndents"
          "jc"; "textDirection"; "textAlignment"; "textboxTightWrap"; "outlineLvl"; "divId"
          "cnfStyle"; "rPr"; "sectPr"; "pPrChange" ]

    let tcPrOrder =
        [ "cnfStyle"; "tcW"; "gridSpan"; "hMerge"; "vMerge"; "tcBorders"; "shd"; "noWrap"
          "tcMar"; "textDirection"; "tcFitText"; "vAlign"; "hideMark" ]

    let tblPrOrder =
        [ "tblStyle"; "tblpPr"; "tblOverlap"; "bidiVisual"; "tblStyleRowBandSize"
          "tblStyleColBandSize"; "tblW"; "jc"; "tblCellSpacing"; "tblInd"; "tblBorders"; "shd"
          "tblLayout"; "tblCellMar"; "tblLook"; "tblCaption"; "tblDescription" ]

    let rPrOrder =
        [ "rStyle"; "rFonts"; "b"; "bCs"; "i"; "iCs"; "caps"; "smallCaps"; "strike"; "dstrike"
          "outline"; "shadow"; "emboss"; "imprint"; "noProof"; "snapToGrid"; "vanish"; "webHidden"
          "color"; "spacing"; "w"; "kern"; "position"; "sz"; "szCs"; "highlight"; "u"; "effect"
          "bdr"; "shd"; "fitText"; "vertAlign"; "rtl"; "cs"; "em"; "lang"; "eastAsianLayout"
          "specVanish"; "oMath" ]

    /// 样式元素的子元素顺序（CT_Style）：pPr 必须排在 rPr 之前，tblPr 又在其后。
    let styleOrder =
        [ "name"; "aliases"; "basedOn"; "next"; "link"; "autoRedefine"; "hidden"; "uiPriority"
          "semiHidden"; "unhideWhenUsed"; "qFormat"; "locked"; "personal"; "personalCompose"
          "personalReply"; "rsid"; "pPr"; "rPr"; "tblPr"; "trPr"; "tcPr"; "tblStylePr" ]

    let tblStylePrOrder = [ "pPr"; "rPr"; "tblPr"; "trPr"; "tcPr" ]

    /// sectPr 顺序：页面尺寸与边距在 footnotePr 之后、cols 之前，插错 Word 会说「内容有问题」。
    let sectPrOrder =
        [ "headerReference"; "footerReference"; "footnotePr"; "endnotePr"; "type"; "pgSz"; "pgMar"
          "paperSrc"; "pgBorders"; "lnNumType"; "pgNumType"; "cols"; "formProt"; "vAlign"
          "noEndnote"; "titlePg"; "textDirection"; "bidi"; "rtlGutter"; "docGrid"; "sectPrChange" ]

    /// 按 schema 顺序插子元素：找到第一个排在它后面的兄弟就插在前面。
    let insertOrdered (order: string list) (parent: XElement) (child: XElement) =
        let rank (e: XElement) =
            match order |> List.tryFindIndex ((=) e.Name.LocalName) with
            | Some i -> i
            | None -> order.Length

        let mine = rank child

        match parent.Elements() |> Seq.tryFind (fun e -> rank e > mine) with
        | Some next -> next.AddBeforeSelf child
        | None -> parent.Add child

    /// 取（必要时按顺序新建）子元素。改样式时几乎每个节点都要「有就改、没有就插」，避免顺序错。
    let ensureChild (order: string list) (parent: XElement) (name: string) : XElement =
        match parent.Element(w name) with
        | null ->
            let created = XElement(w name)
            insertOrdered order parent created
            created
        | existing -> existing

    /// 取 `w:*` 属性；元素为 null 时给 None（省掉调用方的 null 判断）。
    let attrVal (e: XElement) (name: string) =
        if isNull e then
            None
        else
            match e.Attribute(w name) with
            | null -> None
            | a -> Some a.Value

    /// 子元素的 `w:*` 属性：`childValue p "pPr" "val"`。
    let childValue (e: XElement) (child: string) (name: string) =
        if isNull e then
            None
        else
            attrVal (e.Element(w child)) name

/// 落盘与 JSON 的小工具：给人看的文本一律 UTF-8 with BOM + CRLF。
[<AutoOpen>]
module internal DocxText =

    /// JSON 字符串字面量（含转义）。
    let jsonString (s: string) =
        let sb = StringBuilder("\"")

        for c in s do
            match c with
            | '"' -> sb.Append("\\\"") |> ignore
            | '\\' -> sb.Append("\\\\") |> ignore
            | '\n' -> sb.Append("\\n") |> ignore
            | '\r' -> sb.Append("\\r") |> ignore
            | '\t' -> sb.Append("\\t") |> ignore
            | c when c < ' ' -> sb.AppendFormat("\\u{0:x4}", int c) |> ignore
            | c -> sb.Append(c) |> ignore

        sb.Append('"').ToString()

    /// 扁平 JSON 对象：一行一个字段，值由调用方转好（数字 / jsonString）。
    let jsonObject (fields: (string * string) list) =
        let lines = fields |> List.map (fun (k, v) -> sprintf "  %s: %s" (jsonString k) v)
        "{\r\n" + String.concat ",\r\n" lines + "\r\n}"

    /// 写给人看的文本：UTF-8 with BOM，换行统一 CRLF，末尾一个 CRLF。
    let writeText (path: string) (text: string) =
        let normalized = text.Replace("\r\n", "\n").Replace("\n", "\r\n")
        let final = if normalized.EndsWith "\r\n" then normalized else normalized + "\r\n"
        File.WriteAllText(path, final, UTF8Encoding(true))

///   · `DocxPackage`  docx 的 zip 层：按 part 读 XML / 原地改多个 part / 原子替换 / 结构自检 / 改前备份
/// docx 的 zip 层：只认 part 名，不认 COM。
/// 改写走「同目录临时文件 + 原子替换」，条目顺序与时间戳原样搬；写完自己跑一遍结构自检。
[<RequireQualifiedAccess>]
module DocxPackage =

    let documentPart = "word/document.xml"
    let stylesPart = "word/styles.xml"
    let settingsPart = "word/settings.xml"

    let private zipSettings () =
        XmlReaderSettings(DtdProcessing = DtdProcessing.Ignore, XmlResolver = null, CloseInput = true)

    /// 整包条目（保持 zip 里的顺序）：名字 + 字节。
    let entries (path: string) : (string * byte[]) list =
        use stream = File.OpenRead path
        use zip = new ZipArchive(stream, ZipArchiveMode.Read)
        let items = ResizeArray<string * byte[]>()

        for e in zip.Entries do
            use entry = e.Open()
            use buffer = new MemoryStream()
            entry.CopyTo buffer
            items.Add(e.FullName, buffer.ToArray())

        List.ofSeq items

    /// 单个 part 的原始字节；不存在返回 None（docx 允许缺 styles / settings）。
    let readPart (path: string) (part: string) : byte[] option =
        use stream = File.OpenRead path
        use zip = new ZipArchive(stream, ZipArchiveMode.Read)

        match zip.GetEntry part with
        | null -> None
        | entry ->
            use s = entry.Open()
            use buffer = new MemoryStream()
            s.CopyTo buffer
            Some(buffer.ToArray())

    let parseXml (bytes: byte[]) : XDocument =
        use stream = new MemoryStream(bytes)
        use reader = XmlReader.Create(stream, zipSettings ())
        XDocument.Load(reader)

    let readXml (path: string) (part: string) : XDocument option =
        readPart path part |> Option.map parseXml

    /// 原文件的 XML 声明原样留着：Word 写的是 `standalone="yes"`，重写不该换掉它。
    let private declarationPrefix (original: byte[]) =
        let text = UTF8Encoding(false).GetString original

        if text.StartsWith("<?xml", StringComparison.Ordinal) then
            match text.IndexOf("?>", StringComparison.Ordinal) with
            | -1 -> ""
            | i -> text.Substring(0, i + 2)
        else
            ""

    /// 不缩进、不加 BOM、不动空白；声明按原文补回。
    let serialize (original: byte[]) (doc: XDocument) : byte[] =
        let settings = XmlWriterSettings()
        settings.Encoding <- UTF8Encoding(false) :> Encoding
        settings.Indent <- false
        settings.OmitXmlDeclaration <- true
        settings.NewLineHandling <- NewLineHandling.None

        let body =
            use stream = new MemoryStream()
            (use writer = XmlWriter.Create(stream, settings)
             doc.Save writer
             writer.Flush())

            stream.ToArray()

        Array.append (UTF8Encoding(false).GetBytes(declarationPrefix original)) body

    /// 结构自检（`zipfile.testzip()` 的等价物）：逐条目读到尾，返回第一处错误；None = 完好。
    let test (path: string) : string option =
        try
            use stream = File.OpenRead path
            use zip = new ZipArchive(stream, ZipArchiveMode.Read)
            let mutable error = None

            for e in zip.Entries do
                if error.IsNone then
                    try
                        use s = e.Open()
                        let buffer = Array.zeroCreate<byte> 8192
                        let mutable go = true

                        while go do
                            if s.Read(buffer, 0, buffer.Length) <= 0 then go <- false
                    with ex ->
                        error <- Some(sprintf "%s：%s" e.FullName ex.Message)

            error
        with ex ->
            Some ex.Message

    let private entryTimes (path: string) =
        let times = Dictionary<string, DateTimeOffset>(StringComparer.Ordinal)
        use stream = File.OpenRead path
        use zip = new ZipArchive(stream, ZipArchiveMode.Read)

        for e in zip.Entries do
            times.[e.FullName] <- e.LastWriteTime

        times

    /// 同一个 zip 里改多个 part：`f` 原地改 XDocument，返回 true 表示有变化。
    /// 缺失的 part 静默跳过（document.xml 之外的 part 在个别 docx 里可以没有）。
    /// 先把新包写到 `<path>.tmp`，自检通过才替换原文件；替换失败原文件仍在。
    let edit (path: string) (edits: (string * (XDocument -> bool)) list) : Result<string list, string> =
        let items = entries path
        let payloads = Dictionary<string, byte[]>(StringComparer.Ordinal)
        let times = entryTimes path
        let changed = ResizeArray<string>()

        for part, f in edits do
            match items |> List.tryFind (fun (name, _) -> name = part) with
            | None -> ()
            | Some (_, bytes) ->
                let doc = parseXml bytes

                if f doc then
                    payloads.[part] <- serialize bytes doc
                    changed.Add part

        if changed.Count = 0 then
            Ok []
        else
            let tmp = path + ".tmp"

            (use out = new FileStream(tmp, FileMode.Create, FileAccess.Write)
             use target = new ZipArchive(out, ZipArchiveMode.Create)

             for name, bytes in items do
                 let entry = target.CreateEntry(name, CompressionLevel.Optimal)

                 match times.TryGetValue name with
                 | true, t -> entry.LastWriteTime <- t
                 | _ -> ()

                 let data = match payloads.TryGetValue name with
                            | true, replaced -> replaced
                            | _ -> bytes

                 use s = entry.Open()
                 s.Write(data, 0, data.Length))

            match test tmp with
            | Some error ->
                try
                    File.Delete tmp
                with _ ->
                    ()

                Error(sprintf "改写后的包结构自检不过：%s" error)
            | None ->
                try
                    File.Replace(tmp, path, null)
                with _ ->
                    File.Delete path
                    File.Move(tmp, path)

                Ok(List.ofSeq changed)

    /// 改前备份到 %TEMP%，文件名带时间戳与阶段名：回退靠它，不靠记忆。
    let backup (path: string) (stage: string) : string =
        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-docx")
        Directory.CreateDirectory dir |> ignore

        let name =
            sprintf
                "%s.%s.%s.docx"
                (Path.GetFileNameWithoutExtension path)
                (DateTime.Now.ToString "yyyyMMdd-HHmmss")
                stage

        let target = Path.Combine(dir, name)
        File.Copy(path, target, true)
        target

    /// 从零建一个 docx：parts 按给定顺序写入（测试样本用）。
    /// 传进去的是已编好的 XML 字节，不做编码转换；写完跑结构自检，过了才算建成。
    let create (path: string) (parts: (string * byte[]) list) : Result<string list, string> =
        try
            (use out = new FileStream(path, FileMode.Create, FileAccess.Write)
             use zip = new ZipArchive(out, ZipArchiveMode.Create)

             for name, bytes in parts do
                 let entry = zip.CreateEntry(name, CompressionLevel.Optimal)
                 use s = entry.Open()
                 s.Write(bytes, 0, bytes.Length))

            match test path with
            | Some error ->
                try
                    File.Delete path
                with _ ->
                    ()

                Error(sprintf "新建的包结构自检不过：%s" error)
            | None -> Ok(parts |> List.map fst)
        with ex ->
            Error ex.Message

///   · `Toc`          删 TOC 域整段，原位留 `〔目录〕` 占位段（pandoc 前的预处理）
/// 目录（TOC 域）整段删掉，原位留一个 `〔目录〕` 占位段。
/// 按段落删、不按字符串删：域字符留下会变成孤段，页码 span 也删不干净。
[<RequireQualifiedAccess>]
module Toc =

    let placeholder = "〔目录〕"

    /// 段内域深度变化：begin 数 - end 数。
    let private fieldDelta (p: XElement) =
        let kinds =
            p.Descendants(w "fldChar")
            |> Seq.map (fun f -> defaultArg (attrVal f "fldCharType") "")
            |> List.ofSeq

        (kinds |> List.filter ((=) "begin") |> List.length)
        - (kinds |> List.filter ((=) "end") |> List.length)

    let private isTocInstruction (p: XElement) =
        p.Descendants(w "instrText")
        |> Seq.exists (fun i -> Regex.IsMatch(i.Value.Trim(), @"^TOC\b"))

    let private textOf (p: XElement) =
        p.Descendants(w "t") |> Seq.map (fun t -> t.Value) |> Array.ofSeq |> String.Concat

    /// 目录标题段：没有 pStyle 时只能按文字认（`目  录` / `目 录`）。
    let private looksLikeTocHeading (p: XElement) =
        let style = (defaultArg (childValue p "pPr" "val") "").ToUpperInvariant()
        Regex.IsMatch(textOf p, @"^\s*目\s*录\s*$") || style.StartsWith("TOCH", StringComparison.Ordinal)

    /// 在 pandoc 输入副本上删 TOC 域；返回删掉的段数（0 = 本来没有目录域）。
    let strip (inputPath: string) : int =
        let mutable removed = 0

        let edit (doc: XDocument) =
            match doc.Root with
            | null -> false
            | root ->
                match root.Element(w "body") with
                | null -> false
                | body ->
                    let kids = body.Elements() |> Array.ofSeq

                    let start =
                        kids
                        |> Array.mapi (fun i e -> i, e)
                        |> Array.tryFind (fun (_, e) -> e.Name = w "p" && isTocInstruction e)

                    match start with
                    | None -> false
                    | Some (startIndex, startParagraph) ->
                        let mutable depth = fieldDelta startParagraph
                        let mutable last = if depth <= 0 then startIndex else -1
                        let mutable i = startIndex + 1

                        while last < 0 && i < kids.Length do
                            if kids.[i].Name = w "p" then
                                depth <- depth + fieldDelta kids.[i]

                                if depth <= 0 then last <- i

                            i <- i + 1

                        if last < 0 then last <- kids.Length - 1

                        // 起点前紧邻的「目 录」文字段 / TOC Heading 段一并吃进删除范围
                        let mutable first = startIndex
                        let mutable go = true

                        while go && first > 0 && kids.[first - 1].Name = w "p" do
                            if looksLikeTocHeading kids.[first - 1] then
                                first <- first - 1
                            else
                                go <- false

                        let ph = XElement(w "p", XElement(w "r", XElement(w "t", placeholder)))
                        kids.[first].AddBeforeSelf ph

                        for k in first .. last do
                            kids.[k].Remove()

                        removed <- last - first + 1
                        true

        match DocxPackage.edit inputPath [ DocxPackage.documentPart, edit ] with
        | Ok _ -> removed
        | Error message -> failwithf "删目录失败：%s" message
