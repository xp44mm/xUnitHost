/// 把 pandoc 输出的 polyglot HTML 当 XML 处理：补稳定块级 id，并默认在 head 写入预览/定位工具引用。
/// 对应 WordHost/inject_ids.py；只用系统内置 System.Xml / System.Xml.Linq，不引第三方包。
///
/// XHTML 默认命名空间要按 XName 处理，不能按字符串裸拼标签；id 用无命名空间的属性。
/// 解析用 LoadOptions.PreserveWhitespace，写回用 XmlWriterSettings.NewLineHandling.Replace，
/// 让 CRLF 与 UTF-8 BOM 与原文件一致（XML 解析器会把 CRLF 规范成 LF，写回时要还原）。
namespace OsHost

open System
open System.Collections.Generic
open System.IO
open System.Text
open System.Text.RegularExpressions
open System.Xml
open System.Xml.Linq

[<RequireQualifiedAccess>]
module PlainHtmlIds =

    type Options =
        { /// id 序号位数，默认 3（p-001）
          Width: int
          /// 是否给 li 补 id；对应 Python 的 --no-li
          IncludeLi: bool
          /// 是否写 head 工具引用；对应 Python 的 --no-tools
          InjectTools: bool }

    type Stats =
        { AddedIds: int
          AddedTools: int }

    /// 默认行为与 inject_ids.py 一致。
    let defaults =
        { Width = 3
          IncludeLi = true
          InjectTools = true }

    let private prefixes =
        dict [ "h1", "h"
               "h2", "h"
               "h3", "h"
               "h4", "h"
               "h5", "h"
               "h6", "h"
               "p", "p"
               "ul", "ul"
               "ol", "ol"
               "li", "li"
               "table", "tbl"
               "blockquote", "bq"
               "pre", "pre"
               "figure", "fig" ]

    let private cssToken = "xUnitHost/html/word.css"
    let private jsToken = "xUnitHost/html/word.js"
    let private cssUrl = "file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.css"
    let private jsUrl = "file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.js"

    let private numberedId = Regex(@"^([a-z]+)-(\d+)$", RegexOptions.CultureInvariant)
    let private idName = XName.Get "id"

    let private localName (e: XElement) =
        e.Name.LocalName.ToLowerInvariant()

    /// 扫已有 id 的最大序号，续号不撞车；只看无命名空间 id="..."。
    let private collectSequence (doc: XDocument) =
        let seq = Dictionary<string, int>(StringComparer.Ordinal)

        for e in doc.Descendants() do
            let attr = e.Attribute idName

            if not (isNull attr) then
                let m = numberedId.Match attr.Value

                if m.Success then
                    let prefix = m.Groups.[1].Value
                    let n = Int32.Parse(m.Groups.[2].Value)

                    match seq.TryGetValue prefix with
                    | true, old when old >= n -> ()
                    | _ -> seq.[prefix] <- n

        seq

    let private formatId (width: int) (prefix: string) (n: int) =
        let format = if width <= 0 then "D1" else "D" + string width
        prefix + "-" + n.ToString(format, Globalization.CultureInfo.InvariantCulture)

    /// 按文档顺序给缺 id 的块补号；已有 id 原样不动。
    let private injectBlockIds (options: Options) (doc: XDocument) =
        let seq = collectSequence doc
        let mutable added = 0

        for e in doc.Descendants() do
            let name = localName e

            match prefixes.TryGetValue name with
            | true, prefix when isNull (e.Attribute idName) && (options.IncludeLi || name <> "li") ->
                let n =
                    match seq.TryGetValue prefix with
                    | true, old -> old + 1
                    | _ -> 1

                seq.[prefix] <- n
                e.Add(XAttribute(idName, formatId options.Width prefix n))
                added <- added + 1
            | _ -> ()

        added

    let private hasToolToken (doc: XDocument) token =
        doc.Descendants()
        |> Seq.exists (fun e ->
            e.Attributes()
            |> Seq.exists (fun a -> a.Value.Contains token))

    let private findHead (doc: XDocument) =
        doc.Descendants() |> Seq.tryFind (fun e -> localName e = "head")

    let private makeElement (head: XElement) (local: string) (attributes: (string * string) list) =
        let ns = head.Name.NamespaceName
        let name = XName.Get(local, ns)
        let attrs = attributes |> List.map (fun (k, v) -> box (XAttribute(XName.Get k, v))) |> List.toArray
        XElement(name, attrs)

    /// 幂等写 head 引用；脚本用 defer="defer" 保持 XML/XHTML polyglot 兼容。
    let private injectHeadTools (newline: string) (doc: XDocument) =
        let cssMissing = not (hasToolToken doc cssToken)
        let jsMissing = not (hasToolToken doc jsToken)

        if not cssMissing && not jsMissing then
            0
        else
            match findHead doc with
            | None -> 0
            | Some head ->
                if cssMissing then
                    head.Add(XText newline)
                    head.Add(makeElement head "link" [ "rel", "stylesheet"; "href", cssUrl ])

                if jsMissing then
                    head.Add(XText newline)
                    head.Add(makeElement head "script" [ "src", jsUrl; "defer", "defer" ])

                head.Add(XText newline)

                [ cssMissing; jsMissing ] |> List.filter id |> List.length

    /// 在内存中的 XDocument 上原地注入。newline 传 "\r\n" / "\n"，影响新增引用的缩进换行。
    let inject (options: Options) (newline: string) (doc: XDocument) =
        let addedIds = injectBlockIds options doc
        let addedTools = if options.InjectTools then injectHeadTools newline doc else 0
        { AddedIds = addedIds; AddedTools = addedTools }

    let private detectNewline (raw: string) =
        if raw.Contains "\r\n" then "\r\n"
        elif raw.Contains "\n" then "\n"
        else "\n"

    let private writeXml (newline: string) (path: string) (doc: XDocument) =
        let settings = XmlWriterSettings()

        settings.Encoding <- UTF8Encoding(true) :> Encoding
        settings.Indent <- false
        settings.NewLineHandling <- NewLineHandling.Replace
        settings.NewLineChars <- newline
        settings.OmitXmlDeclaration <- isNull doc.Declaration
        settings.CloseOutput <- false

        let bytes =
            use ms = new MemoryStream()
            use writer = XmlWriter.Create(ms, settings)

            try
                doc.Save writer
                writer.Flush()
                ms.ToArray()
            finally
                writer.Dispose()

        File.WriteAllBytes(path, bytes)

    /// 文件版入口：读入 → 注入 → 写回。outputPath = None 时原地改写。
    /// 返回（实际输出路径，统计）。
    let injectFile (options: Options) (inputPath: string) (outputPath: string option) =
        let raw = File.ReadAllText inputPath
        let newline = detectNewline raw
        let doc = XDocument.Parse(raw, LoadOptions.PreserveWhitespace)
        let stats = inject options newline doc
        let destination = defaultArg outputPath inputPath
        writeXml newline destination doc
        destination, stats

    /// 良构校验的首处错误位置与原因；Line / Position 为 0 表示非解析错误（如文件打不开）。
    type ValidationIssue =
        { Line: int
          Position: int
          Message: string }

    /// 用内置 XmlReader 严格解析整份文件，验证 polyglot HTML 是否良构。
    /// 忽略 DTD 并禁用外部实体，避免 XXE；裸布尔属性、未闭合 void 标签、
    /// 未定义实体、裸 & 都会在严格解析下报错。Ok () 表示通过。
    let validate (path: string) : Result<unit, ValidationIssue> =
        let settings = XmlReaderSettings()
        settings.DtdProcessing <- DtdProcessing.Ignore
        settings.XmlResolver <- null
        settings.IgnoreWhitespace <- false
        settings.CloseInput <- true

        try
            use reader = XmlReader.Create(path, settings)

            while reader.Read() do
                ()

            Ok()
        with
        | :? XmlException as ex ->
            Error
                { Line = ex.LineNumber
                  Position = ex.LinePosition
                  Message = ex.Message }
        | :? IOException as ex ->
            Error { Line = 0; Position = 0; Message = ex.Message }
