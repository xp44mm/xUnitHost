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

    /// 在输入快照上删 TOC 域；返回删掉的段数（0 = 本来没有目录域）。
    let strip (snapshotPath: string) : int =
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

        match DocxPackage.edit snapshotPath [ DocxPackage.documentPart, edit ] with
        | Ok _ -> removed
        | Error message -> failwithf "删目录失败：%s" message

///   · `Pandoc`       找 pandoc、固定的参数表、按工作目录跑
/// pandoc：可执行位置、固定参数、按工作目录跑。
/// 一律 `media/` + 相对路径（`--extract-media=.`），不用 `--embed-resources` / `--self-contained`。
[<RequireQualifiedAccess>]
module Pandoc =

    /// pandoc 位置：PATH → `%LOCALAPPDATA%\Pandoc` → `%ProgramFiles%\Pandoc`。
    let exe () : string option =
        let pathDirs =
            match Environment.GetEnvironmentVariable "PATH" with
            | null -> []
            | value -> value.Split(Path.PathSeparator) |> Array.toList

        let candidates =
            (pathDirs
             |> List.filter (fun d -> not (String.IsNullOrWhiteSpace d))
             |> List.map (fun d -> Path.Combine(d.Trim(), "pandoc.exe")))
            @ [ Path.Combine(
                    Environment.GetFolderPath Environment.SpecialFolder.LocalApplicationData,
                    @"Pandoc\pandoc.exe"
                )
                Path.Combine(
                    Environment.GetFolderPath Environment.SpecialFolder.ProgramFiles,
                    @"Pandoc\pandoc.exe"
                ) ]

        candidates |> List.tryFind (fun p -> File.Exists p)

    /// 固定参数：`-s` 补 head、`--wrap=none` 不折行、`--track-changes=accept` 按接受全部修订、
    /// `--extract-media=.` 把图落到工作目录的 `media/`（写 `=media` 会多一层）。
    let args (input: string) (output: string) =
        [ input
          "-f"
          "docx"
          "-t"
          "html"
          "-s"
          "--wrap=none"
          "--track-changes=accept"
          "--metadata"
          "lang=zh-CN"
          "--extract-media=."
          "-o"
          output ]

    let private quote (value: string) = "\"" + value.Replace("\"", "\\\"") + "\""

    let private runRaw (workDir: string) (arguments: string) : Result<string, string> =
        match exe () with
        | None ->
            Error "找不到 pandoc：PATH 与 %LOCALAPPDATA%\\Pandoc、%ProgramFiles%\\Pandoc 都没有 pandoc.exe"
        | Some exePath ->
            let info = ProcessStartInfo(exePath)
            info.Arguments <- arguments
            info.WorkingDirectory <- workDir
            info.UseShellExecute <- false
            info.RedirectStandardOutput <- true
            info.RedirectStandardError <- true
            info.CreateNoWindow <- true
            info.StandardOutputEncoding <- UTF8Encoding(false)
            info.StandardErrorEncoding <- UTF8Encoding(false)

            use proc = Process.Start info
            let stdout = proc.StandardOutput.ReadToEndAsync()
            let stderr = proc.StandardError.ReadToEndAsync()
            proc.WaitForExit()
            let error = stderr.Result.Trim()

            if proc.ExitCode <> 0 then
                Error(sprintf "pandoc 退出码 %d：%s" proc.ExitCode error)
            else
                ignore stdout.Result
                Ok error

    /// 在工作目录里跑一次转换；返回 Ok 时 stderr 里的非致命提示（如 zh-CN 翻译警告）。
    let run (workDir: string) (input: string) (output: string) : Result<string, string> =
        runRaw workDir (args input output |> List.map quote |> String.concat " ")

    /// HTML → docx 的固定参数：`--reference-doc` 必给——不给就是 pandoc 内置样式，
    /// 宋体/黑体/A4 全丢（CSS 一个字节都不会带过来）。docx 输出把图直接嵌进包里，不用 `--extract-media`。
    let docxArgs (input: string) (output: string) (reference: string) =
        [ input
          "-f"
          "html"
          "-t"
          "docx"
          "--reference-doc"
          reference
          "--metadata"
          "lang=zh-CN"
          "-o"
          output ]

    /// 工作目录传 HTML 文件夹：`media/` 里的相对路径靠它解析（输入文件可以在别处）。
    let convertToDocx (workDir: string) (input: string) (output: string) (reference: string) : Result<string, string> =
        runRaw workDir (docxArgs input output reference |> List.map quote |> String.concat " ")

    /// 版本原文（`pandoc --version` 首行）：登记进 conv.json，重跑对照用。取不到给 None。
    let version () : string option =
        match exe () with
        | None -> None
        | Some exePath ->
            try
                let info = ProcessStartInfo(exePath, "--version")
                info.UseShellExecute <- false
                info.RedirectStandardOutput <- true
                info.CreateNoWindow <- true
                info.StandardOutputEncoding <- UTF8Encoding(false)

                use proc = Process.Start info
                let text = proc.StandardOutput.ReadToEnd()

                if proc.WaitForExit 20000 && proc.ExitCode = 0 then
                    match text.Replace("\r\n", "\n").Split('\n') with
                    | lines when lines.Length > 0 && lines.[0].Trim() <> "" -> Some(lines.[0].Trim())
                    | _ -> None
                else
                    None
            with _ ->
                None

///   · `WordToHtml`   建 HTML 文件夹与输入快照 → 删 TOC → pandoc → 洗残渣 → 注 id → 登记 conv.json
/// Word（.docx）→ 无格式 HTML 的整条链路：建文件夹与输入快照 → 删 TOC → pandoc →
/// 洗残渣 → 注 id → 登记。
/// 工作目录就是 HTML 文件夹：`<源文件所在目录>\<源文件名>\`，pandoc 原始 HTML 不落盘。
[<RequireQualifiedAccess>]
module WordToHtml =

    /// 这条链路的全部路径。名字固定，别在调用处另起。
    type Snapshot =
        { DocPath: string
          HtmlDir: string
          InputPath: string
          HtmlPath: string
          MediaDir: string
          ConvJsonPath: string
          NonBodyPath: string }

    /// 文件指纹：复用缓存前先核 mtime，对不上就重读（不许拿旧缓存接着改）。
    type Fingerprint =
        { Path: string
          MtimeUtc: string
          Sha256: string
          Bytes: int64 }

    type Build =
        { Snapshot: Snapshot
          TocParagraphs: int
          Clean: HtmlHost.PlainHtmlClean.Stats
          Ids: HtmlHost.PlainHtmlIds.Stats
          Doc: Fingerprint
          Input: Fingerprint
          Html: Fingerprint
          PandocVersion: string
          Stderr: string }

    /// HTML 文件夹：与源文件同目录、同名（不含扩展名）。
    let folderOf (docPath: string) =
        let full = Path.GetFullPath docPath
        Path.Combine(Path.GetDirectoryName full, Path.GetFileNameWithoutExtension full)

    let snapshotOf (docPath: string) : Snapshot =
        let full = Path.GetFullPath docPath
        let dir = folderOf full

        { DocPath = full
          HtmlDir = dir
          InputPath = Path.Combine(dir, "pandoc-input.docx")
          HtmlPath = Path.Combine(dir, "v_plus.html")
          MediaDir = Path.Combine(dir, "media")
          ConvJsonPath = Path.Combine(dir, "conv.json")
          NonBodyPath = Path.Combine(dir, "nonbody.md") }

    /// 建文件夹 + 复制输入快照。源文件本体不动；样式规范之后的版本才该复制进来。
    let prepare (docPath: string) : Snapshot =
        let snapshot = snapshotOf docPath
        Directory.CreateDirectory snapshot.HtmlDir |> ignore

        let same =
            String.Equals(Path.GetFullPath docPath, Path.GetFullPath snapshot.InputPath, StringComparison.OrdinalIgnoreCase)

        if not same then
            File.Copy(docPath, snapshot.InputPath, true)

        snapshot

    let fingerprint (path: string) : Fingerprint =
        use stream = File.OpenRead path
        use sha = SHA256.Create()
        let hash = sha.ComputeHash stream
        let hex = hash |> Array.map (fun b -> b.ToString "x2") |> String.concat ""

        { Path = Path.GetFullPath path
          MtimeUtc = File.GetLastWriteTimeUtc(path).ToString("o")
          Sha256 = hex
          Bytes = (FileInfo path).Length }

    let private cleanText (s: HtmlHost.PlainHtmlClean.Stats) =
        jsonObject
            [ "styleElements", string s.StyleElements
              "styleAttributes", string s.StyleAttributes
              "layoutAttributes", string s.LayoutAttributes
              "colElements", string s.ColElements
              "titleBlockHeaders", string s.TitleBlockHeaders
              "emptySpans", string s.EmptySpans
              "unwrappedDivs", string s.UnwrappedDivs
              "unwrappedMarks", string s.UnwrappedMarks
              "imageAltDropped", string s.ImageAltDropped
              "headingEdgeBreaks", string s.HeadingEdgeBreaks
              "emptyParagraphs", string s.EmptyParagraphs
              "total", string s.Total ]

    let private convJson
        (snapshot: Snapshot)
        (toc: int)
        (clean: HtmlHost.PlainHtmlClean.Stats)
        (ids: HtmlHost.PlainHtmlIds.Stats)
        (doc: Fingerprint)
        (input: Fingerprint)
        (html: Fingerprint)
        (pandocVersion: string)
        (stderr: string)
        =
        let command =
            Pandoc.args "<HTML文件夹>\\pandoc-input.docx" "<HTML文件夹>\\v_plus.html"
            |> List.map (fun a -> "\"" + a + "\"")
            |> String.concat " "

        jsonObject
            [ "docPath", jsonString doc.Path
              "htmlDir", jsonString snapshot.HtmlDir
              "pandocInputPath", jsonString input.Path
              "pandocInputMtimeUtc", jsonString input.MtimeUtc
              "pandocInputSha256", jsonString input.Sha256
              "mediaDir", jsonString snapshot.MediaDir
              "docMtimeUtc", jsonString doc.MtimeUtc
              "docSha256", jsonString doc.Sha256
              "htmlPath", jsonString html.Path
              "htmlMtimeUtc", jsonString html.MtimeUtc
              "htmlSha256", jsonString html.Sha256
              "headTools", jsonString "由 HtmlHost.PlainHtmlIds 写入：HtmlHost/word.css 预览样式引用（InjectTools=false 可关）"
              "pandocPath", jsonString (defaultArg (Pandoc.exe ()) "")
              "pandocVersion", jsonString pandocVersion
              "cmd", jsonString command
              "tocStripped", string toc
              "nonBodyList", jsonString snapshot.NonBodyPath
              "residueCleaned", cleanText clean
              "idInjected", string ids.AddedIds
              "warnings", jsonString stderr
              "notes", jsonString "目录域已在快照上整段删掉，原位留〔目录〕占位段；写回时删占位并重建目录"
              "round", "0"
              "status", jsonString "html-ready"
              "nextMethod", jsonString "进入修改轮（只碰 HTML）" ]

    let private nonBodyText (toc: int) (snapshot: Snapshot) =
        let lines =
            [ "# 非正文清单"
              ""
              "- 源文件：" + snapshot.DocPath
              "- 输入快照：" + snapshot.InputPath
              ""
              "## 目录"
              ""
              sprintf "- 删掉 TOC 域 %d 段，原位留一段 `〔目录〕` 占位" toc
              "- 写回时：删占位段，在 Word 里「引用 → 目录」重建；页码按新内容自动算"
              ""
              "## 批注 / 修订 / 域 / 页眉页脚 / 脚注尾注"
              ""
              "- 本工具未解析这几项（pandoc 只按「接受全部修订」出正文）；交付前需人工核对原件"
              "" ]

        String.concat "\n" lines

    /// 整条链路。`docPath` 必须是 .docx：pandoc 不读 .doc，先用 `DocUpgrade.convert` 升级。
    let build (docPath: string) : Result<Build, string> =
        if not (File.Exists docPath) then
            Error(sprintf "源文件不存在：%s" docPath)
        elif Path.GetExtension(docPath).ToLowerInvariant() <> ".docx" then
            Error(sprintf "pandoc 不读 %s：先用 WordHost.DocUpgrade.convert 升级成 .docx" (Path.GetExtension docPath))
        else
            let docBefore = fingerprint docPath
            let snapshot = prepare docPath
            let toc = Toc.strip snapshot.InputPath
            let input = fingerprint snapshot.InputPath

            match Pandoc.run snapshot.HtmlDir snapshot.InputPath snapshot.HtmlPath with
            | Error message -> Error message
            | Ok stderr ->
                if not (File.Exists snapshot.HtmlPath) then
                    Error "pandoc 声称成功但没有产出 v_plus.html"
                else
                    // 清洗与注 id 串在同一份 DOM 上，只落一次盘
                    let doc, newline = HtmlHost.PlainHtmlDoc.load snapshot.HtmlPath
                    let clean = HtmlHost.PlainHtmlClean.clean doc
                    let ids = HtmlHost.PlainHtmlIds.inject HtmlHost.PlainHtmlIds.defaults newline doc
                    HtmlHost.PlainHtmlDoc.writeFile newline snapshot.HtmlPath doc

                    let html = fingerprint snapshot.HtmlPath
                    let pandocVersion = defaultArg (Pandoc.version ()) "（取不到版本）"

                    writeText snapshot.NonBodyPath (nonBodyText toc snapshot)

                    writeText
                        snapshot.ConvJsonPath
                        (convJson snapshot toc clean ids docBefore input html pandocVersion stderr)

                    Ok
                        { Snapshot = snapshot
                          TocParagraphs = toc
                          Clean = clean
                          Ids = ids
                          Doc = docBefore
                          Input = input
                          Html = html
                          PandocVersion = pandocVersion
                          Stderr = stderr }

///   · `HtmlToDocx`   无格式 HTML → docx 全链路：原位引用冻结 reference → pandoc → 表宽/表头底纹/超宽图收尾 → 登记
/// 无格式 HTML → docx 的整条链路：原位引用冻结 reference.docx → pandoc → 表宽拉满 / 表头底纹 / 超宽图收尾 → 登记。
[<RequireQualifiedAccess>]
module HtmlToDocx =

    /// 冻结模板路径：无条件使用独立方案 PandocZhDocxTemplate 的生成结果。
    let TemplatePath = @"C:\Application Data\GitHub\xp44mm\PandocZhDocxTemplate\output\reference-zh.docx"


    let PageWidthTwips = 11906
    let PageHeightTwips = 16838
    let MarginTwips = 1134
    let ContentWidthTwips = PageWidthTwips - 2 * MarginTwips
    let EmuPerTwip = 635L

    type Paths =
        { HtmlPath: string
          DocxPath: string
          ReferencePath: string
          ReportPath: string }

    let pathsOf (htmlPath: string) (docxPath: string option) : Paths =
        let html = Path.GetFullPath htmlPath
        let dir = Path.GetDirectoryName html
        let folder = Path.GetFileName dir
        let parent = Path.GetDirectoryName dir

        { HtmlPath = html
          DocxPath = defaultArg docxPath (Path.Combine(parent, folder + "-pandoc.docx"))
          ReferencePath = TemplatePath
          ReportPath = Path.Combine(dir, "html-to-docx.json") }

    type Changes =
        { TablesNormalized: int
          HeaderCellsShaded: int
          ImagesFitted: int }

    type Conversion =
        { Paths: Paths
          Html: WordToHtml.Fingerprint
          Docx: WordToHtml.Fingerprint
          PandocVersion: string
          Stderr: string
          Changes: Changes
          Report: string }

    type private Counters =
        { mutable Tables: int
          mutable HeaderCells: int
          mutable Images: int }

    let private zero () =
        { Tables = 0
          HeaderCells = 0
          Images = 0 }

    let private intOf (e: XElement) (name: string) (fallback: int) =
        match attrVal e name with
        | Some value ->
            match Int32.TryParse value with
            | true, n -> n
            | _ -> fallback
        | None -> fallback

    /// 正文宽（twip）：从产物自己的 sectPr 读，reference 换页宽也不用改调用处。
    let private contentWidth (doc: XDocument) =
        match doc.Descendants(w "sectPr") |> Seq.tryLast with
        | None -> ContentWidthTwips
        | Some sect ->
            match sect.Element(w "pgSz"), sect.Element(w "pgMar") with
            | null, _ | _, null -> ContentWidthTwips
            | pg, mar ->
                intOf pg "w" PageWidthTwips
                - intOf mar "left" 0
                - intOf mar "right" 0

    let private setAttr (e: XElement) (name: string) (value: string) =
        match e.Attribute(w name) with
        | null -> e.SetAttributeValue(w name, value)
        | at -> at.Value <- value

    /// 表宽 100% + 网格等比拉到正文宽。pandoc 从 HTML 算出的网格很窄（三列各 2640 twip，正文宽 9638），
    /// 不拉满的话表格缩在左侧，和原 Word 排版对不上。
    let private normalizeTables (counter: Counters) (doc: XDocument) =
        let width = contentWidth doc

        for tbl in doc.Descendants(w "tbl") |> List.ofSeq do
            let tblPr =
                match tbl.Element(w "tblPr") with
                | null ->
                    let created = XElement(w "tblPr")
                    tbl.AddFirst created
                    created
                | existing -> existing

            let tblW = ensureChild tblPrOrder tblPr "tblW"
            setAttr tblW "type" "pct"
            setAttr tblW "w" "5000"
            setAttr (ensureChild tblPrOrder tblPr "tblLayout") "type" "fixed"

            let cols =
                match tbl.Element(w "tblGrid") with
                | null -> []
                | grid -> grid.Elements(w "gridCol") |> List.ofSeq

            let widths = cols |> List.map (fun c -> intOf c "w" 0)
            let total = List.sum widths

            if not cols.IsEmpty && total > 0 then
                let scaled =
                    widths
                    |> List.map (fun v -> int (float v * float width / float total))

                // 取整误差补到最后一列，合计正好等于正文宽
                let drift = width - List.sum scaled

                let final =
                    scaled
                    |> List.mapi (fun i v -> if i = scaled.Length - 1 then v + drift else v)

                for col, v in List.zip cols final do
                    setAttr col "w" (string v)

            counter.Tables <- counter.Tables + 1

    /// 表头底纹：Table 样式里已有 firstRow 条件格式，但那要靠 tblLook 才生效；
    /// 显式写到单元格上更保险，也和 §8 校验清单的 F2F2F2 计数对得上。
    let private shadeHeaders (counter: Counters) (doc: XDocument) =
        for tbl in doc.Descendants(w "tbl") |> List.ofSeq do
            for tr in tbl.Elements(w "tr") do
                let isHeader =
                    match tr.Element(w "trPr") with
                    | null -> false
                    | trPr -> not (isNull (trPr.Element(w "tblHeader")))

                if isHeader then
                    for tc in tr.Elements(w "tc") do
                        let tcPr =
                            match tc.Element(w "tcPr") with
                            | null ->
                                let created = XElement(w "tcPr")
                                tc.AddFirst created
                                created
                            | existing -> existing

                        if isNull (tcPr.Element(w "shd")) then
                            insertOrdered
                                tcPrOrder
                                tcPr
                                (XElement(
                                    w "shd",
                                    XAttribute(w "val", "clear"),
                                    XAttribute(w "color", "auto"),
                                    XAttribute(w "fill", "F2F2F2")
                                ))

                            counter.HeaderCells <- counter.HeaderCells + 1

    /// 超正文宽的图按比例压回去。pandoc 已按页面宽截过，这里兜的是换页宽或图源自带尺寸的情况；
    /// `wp:extent` 与图内 `a:ext` 必须同改，只改一处 Word 里会变形。
    let private fitImages (counter: Counters) (doc: XDocument) =
        let limit = int64 (contentWidth doc) * EmuPerTwip

        let emuOf (e: XElement) (name: string) =
            match e.Attribute(XName.Get name) with
            | null -> 0L
            | at ->
                match Int64.TryParse at.Value with
                | true, v -> v
                | _ -> 0L

        for extent in doc.Descendants(wp "extent") |> List.ofSeq do
            let cx = emuOf extent "cx"
            let cy = emuOf extent "cy"

            if cx > limit && cy > 0L then
                let scaled = int64 (float cy * float limit / float cx)
                extent.SetAttributeValue(XName.Get "cx", string limit)
                extent.SetAttributeValue(XName.Get "cy", string scaled)

                for inner in extent.Parent.Descendants(a "ext") |> List.ofSeq do
                    inner.SetAttributeValue(XName.Get "cx", string limit)
                    inner.SetAttributeValue(XName.Get "cy", string scaled)

                counter.Images <- counter.Images + 1

    /// 转换 + 收尾 + 登记，一条命令出 docx。pandoc 是硬前提（没有就直接报错，不降级回手工另存）。
    let convert (htmlPath: string) (docxPath: string option) : Result<Conversion, string> =
        let paths = pathsOf htmlPath docxPath

        if not (File.Exists paths.HtmlPath) then
            Error(sprintf "找不到 HTML：%s" paths.HtmlPath)
        else
            let referencePath = TemplatePath
            match Pandoc.exe () with
                | None ->
                    Error "找不到 pandoc：PATH 与 %LOCALAPPDATA%\\Pandoc、%ProgramFiles%\\Pandoc 都没有 pandoc.exe"
                | Some _ ->
                    let workDir = Path.GetDirectoryName paths.HtmlPath
                    let html = WordToHtml.fingerprint paths.HtmlPath
                    let copy = HtmlHost.HtmlConversion.prepare paths.HtmlPath
                    let tmp = paths.DocxPath + ".tmp"

                    Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath paths.DocxPath)) |> ignore

                    if File.Exists tmp then
                        File.Delete tmp

                    let result =
                        match Pandoc.convertToDocx workDir copy tmp referencePath with
                        | Error message -> Error message
                        | Ok stderr ->
                            let counter = zero ()

                            let edits =
                                [ DocxPackage.documentPart,
                                  fun (doc: XDocument) ->
                                      normalizeTables counter doc
                                      shadeHeaders counter doc
                                      fitImages counter doc
                                      true ]

                            match DocxPackage.edit tmp edits with
                            | Error message -> Error(sprintf "收尾失败：%s" message)
                            | Ok _ ->
                                try
                                    if File.Exists paths.DocxPath then
                                        File.Replace(tmp, paths.DocxPath, null)
                                    else
                                        File.Move(tmp, paths.DocxPath)
                                with _ ->
                                    File.Delete paths.DocxPath
                                    File.Move(tmp, paths.DocxPath)

                                let docx = WordToHtml.fingerprint paths.DocxPath

                                let changes =
                                    { TablesNormalized = counter.Tables
                                      HeaderCellsShaded = counter.HeaderCells
                                      ImagesFitted = counter.Images }

                                let text =
                                    jsonObject
                                        [ "htmlPath", jsonString paths.HtmlPath
                                          "htmlMtimeUtc", jsonString html.MtimeUtc
                                          "htmlSha256", jsonString html.Sha256
                                          "docxPath", jsonString paths.DocxPath
                                          "docxMtimeUtc", jsonString docx.MtimeUtc
                                          "docxSha256", jsonString docx.Sha256
                                          "docxBytes", string docx.Bytes
                                          "referencePath", jsonString paths.ReferencePath
                                          "route", jsonString "pandoc"
                                          "pandocVersion", jsonString (defaultArg (Pandoc.version ()) "")
                                          "changes",
                                          jsonObject
                                              [ "tablesNormalized", string changes.TablesNormalized
                                                "headerCellsShaded", string changes.HeaderCellsShaded
                                                "imagesFitted", string changes.ImagesFitted ]
                                          "status", jsonString "docx-ready"
                                          "nextMethod", jsonString "人工复核（Word 打开：标题层级、表格线、图宽）" ]

                                writeText paths.ReportPath text

                                Ok
                                    { Paths = paths
                                      Html = html
                                      Docx = docx
                                      PandocVersion = defaultArg (Pandoc.version ()) ""
                                      Stderr = stderr
                                      Changes = changes
                                      Report = paths.ReportPath }

                    try
                        File.Delete copy
                    with _ ->
                        ()

                    result
