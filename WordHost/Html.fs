/// 无格式 HTML 与 Word 之间的两个方向的工具化实现（契约见 html/docx-to-html.md、
/// html/html-to-docx.md，那两份文档里的代码以本文件为唯一实现）。
///
///   · `DocxPackage`  docx 的 zip 层：按 part 读 XML / 原地改多个 part / 原子替换 / 结构自检 / 改前备份
///   · `Toc`          删 TOC 域整段，原位留 `〔目录〕` 占位段（pandoc 前的预处理）
///   · `Pandoc`       找 pandoc、固定的参数表、按工作目录跑
///   · `WordToHtml`   建 HTML 文件夹与输入快照 → 删 TOC → pandoc → 洗残渣 → 注 id → 良构校验 → 登记 conv.json
///   · `DocxClean`    Word 另存后的 docx：普查五项计数 → 清白字/底色/灰框/单元格段距/`Normal (Web)` → 校验清单
///   · `DocxReference` HTML → docx 的样式源（reference.docx）：版式由代码生成，不手工维护二进制
///   · `HtmlToDocx`   无格式 HTML → docx 全链路：造 reference → pandoc → 表宽/表头底纹/超宽图收尾 → 登记
///
/// 「另存为」不再是必经步骤：`HtmlToDocx.convert` 直接从 HTML 出 docx。`DocxClean` 只留给别人给的历史文件。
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

    /// 从零建一个 docx：parts 按给定顺序写入（造 reference.docx 与测试样本用）。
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

/// pandoc：可执行位置、固定参数、按工作目录跑。参数表就是契约，别在调用处临时加。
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

    /// pandoc 自带的默认 reference.docx（写到 path）。版本跟随本机 pandoc，不冻结：
    /// 升级 pandoc 后重新取一次，样式基线也跟着走，不会留一份和引擎对不上的旧样式表。
    /// 输出是二进制 zip，必须走 `BaseStream`——任何文本编码都会把包毁掉。
    let defaultReference (path: string) : Result<unit, string> =
        match exe () with
        | None ->
            Error "找不到 pandoc：PATH 与 %LOCALAPPDATA%\\Pandoc、%ProgramFiles%\\Pandoc 都没有 pandoc.exe"
        | Some exePath ->
            try
                let info = ProcessStartInfo(exePath, "--print-default-data-file reference.docx")
                info.UseShellExecute <- false
                info.RedirectStandardOutput <- true
                info.RedirectStandardError <- true
                info.CreateNoWindow <- true

                use proc = Process.Start info
                let error = proc.StandardError.ReadToEndAsync()

                (use out = File.Create path
                 proc.StandardOutput.BaseStream.CopyTo out)

                proc.WaitForExit()

                if proc.ExitCode <> 0 then
                    Error(
                        sprintf
                            "pandoc --print-default-data-file 退出码 %d：%s"
                            proc.ExitCode
                            (error.Result.Trim())
                    )
                else
                    Ok()
            with ex ->
                Error ex.Message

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

/// Word（.docx）→ 无格式 HTML 的整条链路：建文件夹与输入快照 → 删 TOC → pandoc →
/// 洗残渣 → 注 id → 良构校验 → 计数与登记。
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

    /// 结构计数：验「结构对得上」用数字，不靠肉眼。
    type Counts =
        { Headings: string list
          Paragraphs: int
          Lists: int
          Items: int
          Tables: int
          Images: int
          Links: int
          Ids: int
          DuplicateIds: string list
          /// pandoc 自带的文字派生 id（非 `h-00N` 这类注入 id）
          PandocIds: int }

    type Build =
        { Snapshot: Snapshot
          TocParagraphs: int
          Clean: OsHost.PlainHtmlClean.Stats
          Ids: OsHost.PlainHtmlIds.Stats
          Counts: Counts
          Validation: Result<unit, OsHost.PlainHtmlIds.ValidationIssue>
          Doc: Fingerprint
          Input: Fingerprint
          Html: Fingerprint
          PandocVersion: string
          Stderr: string }

    let private numberedId = Regex(@"^(h|p|ul|ol|li|tbl|bq|pre|fig)-\d+$", RegexOptions.CultureInvariant)

    let private localName (e: XElement) = e.Name.LocalName.ToLowerInvariant()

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

    /// 结构计数：标题层级序列、列表/表格/图片/链接数、id 唯一性。
    let counts (htmlPath: string) : Counts =
        let doc, _ = OsHost.PlainHtmlDoc.load htmlPath
        let all = doc.Descendants() |> List.ofSeq
        let pick (names: string list) = all |> List.filter (fun e -> names |> List.contains (localName e))

        let ids =
            all
            |> List.choose (fun e ->
                match e.Attribute(XName.Get "id") with
                | null -> None
                | a -> Some a.Value)

        let duplicates =
            ids |> List.countBy id |> List.filter (fun (_, n) -> n > 1) |> List.map fst

        { Headings = pick [ "h1"; "h2"; "h3"; "h4"; "h5"; "h6" ] |> List.map localName
          Paragraphs = pick [ "p" ] |> List.length
          Lists = pick [ "ul"; "ol" ] |> List.length
          Items = pick [ "li" ] |> List.length
          Tables = pick [ "table" ] |> List.length
          Images = pick [ "img" ] |> List.length
          Links = pick [ "a" ] |> List.length
          Ids = List.length ids
          DuplicateIds = duplicates
          PandocIds = ids |> List.filter (fun i -> not (numberedId.IsMatch i)) |> List.length }

    let private countsText (c: Counts) =
        jsonObject
            [ "headings", jsonString (String.concat "" c.Headings)
              "headingCount", string c.Headings.Length
              "paragraphs", string c.Paragraphs
              "lists", string c.Lists
              "items", string c.Items
              "tables", string c.Tables
              "images", string c.Images
              "links", string c.Links
              "ids", string c.Ids
              "duplicateIds", jsonString (String.concat "," c.DuplicateIds)
              "pandocDerivedIds", string c.PandocIds ]

    let private cleanText (s: OsHost.PlainHtmlClean.Stats) =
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
        (clean: OsHost.PlainHtmlClean.Stats)
        (ids: OsHost.PlainHtmlIds.Stats)
        (counts: Counts)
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
              "headTools", jsonString "由 OsHost.PlainHtmlIds 写入：html/word.css + html/word.js（InjectTools=false 可关）"
              "pandocPath", jsonString (defaultArg (Pandoc.exe ()) "")
              "pandocVersion", jsonString pandocVersion
              "cmd", jsonString command
              "tocStripped", string toc
              "nonBodyList", jsonString snapshot.NonBodyPath
              "counts", countsText counts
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
                    let doc, newline = OsHost.PlainHtmlDoc.load snapshot.HtmlPath
                    let clean = OsHost.PlainHtmlClean.clean doc
                    let ids = OsHost.PlainHtmlIds.inject OsHost.PlainHtmlIds.defaults newline doc
                    OsHost.PlainHtmlDoc.writeFile newline snapshot.HtmlPath doc

                    let validation = OsHost.PlainHtmlIds.validate snapshot.HtmlPath
                    let html = fingerprint snapshot.HtmlPath
                    let counted = counts snapshot.HtmlPath
                    let pandocVersion = defaultArg (Pandoc.version ()) "（取不到版本）"

                    writeText snapshot.NonBodyPath (nonBodyText toc snapshot)

                    writeText
                        snapshot.ConvJsonPath
                        (convJson snapshot toc clean ids counted docBefore input html pandocVersion stderr)

                    Ok
                        { Snapshot = snapshot
                          TocParagraphs = toc
                          Clean = clean
                          Ids = ids
                          Counts = counted
                          Validation = validation
                          Doc = docBefore
                          Input = input
                          Html = html
                          PandocVersion = pandocVersion
                          Stderr = stderr }

/// Word 另存出的 docx 清洗：另存把 CSS 全固化成直接格式，所以交付前必须开箱验数。
/// 五项（字色 / 段落标记色 / 页面底色 / 表格边框 / 表格内段距）+ `Normal (Web)` 降级为直接格式。
/// 只动颜色、底纹、边框、内联段落残渣；标题字号、正文缩进、列宽、合并、sectPr、块数一律不动。
[<RequireQualifiedAccess>]
module DocxClean =

    /// 普查结果：`docx-clean.json` 的 countsBefore / countsAfter 从这里取。
    type Survey =
        { RunColors: (string * int) list
          ParagraphMarkColors: (string * int) list
          BorderStyles: (string * int) list
          Fills: (string * int) list
          Background: string list
          CellSpacings: (string * int) list
          ParagraphStyles: (string * int) list
          Blocks: int
          Tables: int
          Sizes: (string * int) list
          Bytes: int64 }

    type Options =
        { /// 只清白字（`FFFFFF`）；false = 清 rPr 里所有字色，交回自动色
          WhiteOnly: bool
          /// 表首行底纹，None = 不动；Word「浅色网格」是 F2F2F2
          HeaderShading: string option
          /// 把 `Normal (Web)` 降级为直接格式并删样式定义
          DemoteWebStyle: bool }

    let defaults =
        { WhiteOnly = true
          HeaderShading = Some "F2F2F2"
          DemoteWebStyle = true }

    type Changes =
        { ColorsCleared: int
          ParagraphMarkColorsCleared: int
          BordersNormalized: int
          BackgroundRemoved: int
          DisplayBackgroundRemoved: int
          CellSpacingsCleared: int
          CellIndentsCleared: int
          CellStylesCleared: int
          WebStyleDemoted: int
          HeaderCellsShaded: int }

    type Clean =
        { Path: string
          Backup: string
          Before: Survey
          After: Survey
          Changes: Changes }

    type private Counters =
        { mutable Colors: int
          mutable MarkColors: int
          mutable Borders: int
          mutable Background: int
          mutable DisplayBackground: int
          mutable CellSpacings: int
          mutable CellIndents: int
          mutable CellStyles: int
          mutable Demoted: int
          mutable Shaded: int }

    let private zero () =
        { Colors = 0
          MarkColors = 0
          Borders = 0
          Background = 0
          DisplayBackground = 0
          CellSpacings = 0
          CellIndents = 0
          CellStyles = 0
          Demoted = 0
          Shaded = 0 }

    let private top (n: int) (values: string list) =
        values |> List.countBy id |> List.sortByDescending snd |> List.truncate n

    let private valOf (e: XElement) = defaultArg (attrVal e "val") "—"

    let private inTable (p: XElement) = not (Seq.isEmpty (p.Ancestors(w "tbl")))

    /// 普查：一项一条数字，看清现状，不靠肉眼看 Word。
    let survey (path: string) : Survey =
        match DocxPackage.readXml path DocxPackage.documentPart with
        | None -> failwithf "读不到 %s" DocxPackage.documentPart
        | Some doc ->
            let inRPr (e: XElement) = not (isNull e.Parent) && e.Parent.Name = w "rPr"

            let isMark (e: XElement) =
                inRPr e && not (isNull e.Parent.Parent) && e.Parent.Parent.Name = w "pPr"

            let colors = doc.Descendants(w "color") |> Seq.filter inRPr |> List.ofSeq
            let all = doc.Descendants() |> List.ofSeq

            let borderStyles =
                all
                |> List.filter (fun e -> not (isNull (e.Attribute(w "color"))) && not (isNull (e.Attribute(w "sz"))))
                |> List.map (fun e ->
                    sprintf
                        "%s/%s"
                        (defaultArg (attrVal e "color") "—")
                        (defaultArg (attrVal e "sz") "—"))

            { RunColors = colors |> List.filter (isMark >> not) |> List.map valOf |> top 6
              ParagraphMarkColors = colors |> List.filter isMark |> List.map valOf |> top 3
              BorderStyles = top 6 borderStyles
              Fills = doc.Descendants(w "shd") |> Seq.map (fun s -> defaultArg (attrVal s "fill") "auto") |> List.ofSeq |> top 6
              Background =
                doc.Descendants(w "background")
                |> Seq.map (fun b -> defaultArg (attrVal b "color") "auto")
                |> List.ofSeq
              CellSpacings =
                doc.Descendants(w "pPr")
                |> Seq.filter inTable
                |> Seq.collect (fun p -> p.Elements(w "spacing"))
                |> Seq.map (fun s ->
                    sprintf
                        "before=%s after=%s"
                        (defaultArg (attrVal s "before") "0")
                        (defaultArg (attrVal s "after") "0"))
                |> List.ofSeq
                |> top 4
              ParagraphStyles =
                doc.Descendants(w "pPr")
                |> Seq.choose (fun p -> p.Element(w "pStyle") |> Option.ofObj |> Option.map valOf)
                |> List.ofSeq
                |> top 6
              Blocks = Seq.length (doc.Descendants(w "p"))
              Tables = doc.Descendants(w "tbl") |> Seq.length
              Sizes = doc.Descendants(w "sz") |> Seq.map valOf |> List.ofSeq |> top 6
              Bytes = (FileInfo path).Length }

    /// `Normal (Web)` 的 styleId 每次 save() 都会重排（实测 a9 → 00001b → 000003），
    /// 只能按 `w:name` 现查，不跨轮复用。
    let webStyle (path: string) : (string * XElement list) option =
        DocxPackage.readXml path DocxPackage.stylesPart
        |> Option.bind (fun styles ->
            styles.Descendants(w "style")
            |> Seq.tryFind (fun s ->
                match childValue s "name" "val" with
                | Some name -> String.Equals(name.Trim(), "Normal (Web)", StringComparison.OrdinalIgnoreCase)
                | None -> false)
            |> Option.bind (fun style ->
                match attrVal style "styleId" with
                | None -> None
                | Some id when id = "" -> None
                | Some id ->
                    let props =
                        match style.Element(w "pPr") with
                        | null -> []
                        | pPr -> pPr.Elements() |> Seq.map (fun e -> XElement(e)) |> List.ofSeq

                    Some(id, props)))

    let private cleanDocument (options: Options) (web: (string * XElement list) option) (counter: Counters) (doc: XDocument) =
        let isMark (c: XElement) =
            not (isNull c.Parent) && c.Parent.Name = w "rPr" && not (isNull c.Parent.Parent) && c.Parent.Parent.Name = w "pPr"

        // 1. 清字色：rPr 与 pPr/rPr 两级都清（只清 rPr 是本流程最常见的返工点）
        let colors =
            doc.Descendants(w "color")
            |> List.ofSeq
            |> List.filter (fun c ->
                not (isNull c.Parent)
                && c.Parent.Name = w "rPr"
                && (not options.WhiteOnly
                    || String.Equals(defaultArg (attrVal c "val") "", "FFFFFF", StringComparison.OrdinalIgnoreCase)))

        for c in colors do
            let mark = isMark c
            c.Remove()

            if mark then
                counter.MarkColors <- counter.MarkColors + 1
            else
                counter.Colors <- counter.Colors + 1

        // 2. 页面底色：w:background 删掉（settings 里的开关在另一份 part）
        for b in doc.Descendants(w "background") |> List.ofSeq do
            b.Remove()
            counter.Background <- counter.Background + 1

        // 3. 表格边框：#555555 / sz=6（0.75pt 灰）→ #000000 / sz=4（0.5pt 黑，Word 默认）
        for e in doc.Descendants() |> List.ofSeq do
            if not (isNull (e.Attribute(w "color"))) && not (isNull (e.Attribute(w "sz"))) then
                let color = defaultArg (attrVal e "color") ""
                let size = defaultArg (attrVal e "sz") ""

                if String.Equals(color, "555555", StringComparison.OrdinalIgnoreCase) && size = "6" then
                    (e.Attribute(w "color")).Value <- "000000"
                    (e.Attribute(w "sz")).Value <- "4"
                    counter.Borders <- counter.Borders + 1

        // 4. 表格内段落：清 spacing / ind / pStyle（内联型节点不该带段落特有格式）
        let cellParagraphs =
            doc.Descendants(w "pPr") |> List.ofSeq |> List.filter inTable

        for pPr in cellParagraphs do
            for name, bump in [ "spacing", (fun () -> counter.CellSpacings <- counter.CellSpacings + 1)
                                "ind", (fun () -> counter.CellIndents <- counter.CellIndents + 1)
                                "pStyle", (fun () -> counter.CellStyles <- counter.CellStyles + 1) ] do
                let targets = pPr.Elements(w name) |> List.ofSeq

                for t in targets do
                    t.Remove()
                    bump ()

        // 5. 表首行底纹：CSS 的 th 底色不一定被带进来，显式设一遍最稳
        match options.HeaderShading with
        | None -> ()
        | Some fill ->
            for tbl in doc.Descendants(w "tbl") |> List.ofSeq do
                match tbl.Elements(w "tr") |> Seq.tryHead with
                | None -> ()
                | Some row ->
                    for tc in row.Elements(w "tc") do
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
                                    XAttribute(w "fill", fill)
                                ))

                            counter.Shaded <- counter.Shaded + 1

        // 6. Normal (Web) 降级：样式属性搬进段落直接格式，删 pStyle（样式定义在 styles part 里删）
        match (if options.DemoteWebStyle then web else None) with
        | None -> ()
        | Some (styleId, props) ->
            for p in doc.Descendants(w "p") |> List.ofSeq do
                match p.Element(w "pPr") with
                | null -> ()
                | pPr ->
                    match pPr.Element(w "pStyle") with
                    | null -> ()
                    | style when (defaultArg (attrVal style "val") "") = styleId ->
                        let existing = pPr.Elements() |> Seq.map (fun e -> e.Name.LocalName) |> Set.ofSeq

                        for prop in props do
                            if not (existing.Contains prop.Name.LocalName) then
                                insertOrdered pPrOrder pPr (XElement(prop))

                        style.Remove()
                        counter.Demoted <- counter.Demoted + 1
                    | _ -> ()

        let total =
            counter.Colors
            + counter.MarkColors
            + counter.Background
            + counter.Borders
            + counter.Shaded
            + counter.Demoted
            + counter.CellSpacings
            + counter.CellIndents
            + counter.CellStyles

        ignore colors
        total > 0

    let private cleanStyles (web: (string * XElement list) option) (doc: XDocument) =
        match web with
        | None -> false
        | Some (styleId, _) ->
            let targets =
                doc.Descendants(w "style")
                |> List.ofSeq
                |> List.filter (fun s -> (defaultArg (attrVal s "styleId") "") = styleId)

            for s in targets do
                s.Remove()

            not targets.IsEmpty

    let private cleanSettings (counter: Counters) (doc: XDocument) =
        let targets = doc.Descendants(w "displayBackgroundShape") |> List.ofSeq

        for t in targets do
            t.Remove()
            counter.DisplayBackground <- counter.DisplayBackground + 1

        not targets.IsEmpty

    let private changesOf (counter: Counters) =
        { ColorsCleared = counter.Colors
          ParagraphMarkColorsCleared = counter.MarkColors
          BordersNormalized = counter.Borders
          BackgroundRemoved = counter.Background
          DisplayBackgroundRemoved = counter.DisplayBackground
          CellSpacingsCleared = counter.CellSpacings
          CellIndentsCleared = counter.CellIndents
          CellStylesCleared = counter.CellStyles
          WebStyleDemoted = counter.Demoted
          HeaderCellsShaded = counter.Shaded }

    /// 清洗：先备份到 %TEMP%，再一次改 zip 里的三份 XML，改完跑结构自检。
    /// 不走 COM / 编辑器 API：逐 run 设色实测 1.1 s/run，两千多个 run 是小时级。
    let clean (options: Options) (path: string) : Result<Clean, string> =
        let before = survey path
        let web = if options.DemoteWebStyle then webStyle path else None
        let counter = zero ()
        let backup = DocxPackage.backup path "clean"

        let edits =
            [ DocxPackage.documentPart, cleanDocument options web counter
              DocxPackage.stylesPart, cleanStyles web
              DocxPackage.settingsPart, cleanSettings counter ]

        match DocxPackage.edit path edits with
        | Error message -> Error message
        | Ok _ ->
            match DocxPackage.test path with
            | Some error -> Error(sprintf "改完结构自检不过：%s" error)
            | None ->
                Ok
                    { Path = path
                      Backup = backup
                      Before = before
                      After = survey path
                      Changes = changesOf counter }

    /// §8 校验清单：每项 (项, 是否通过, 实测值)。
    let verify (before: Survey) (path: string) : (string * bool * string) list =
        let after = survey path
        let zip = DocxPackage.test path
        let white = after.RunColors |> List.filter (fun (v, _) -> v.ToUpperInvariant() = "FFFFFF") |> List.sumBy snd
        let whiteMark = after.ParagraphMarkColors |> List.filter (fun (v, _) -> v.ToUpperInvariant() = "FFFFFF") |> List.sumBy snd
        let fills = after.Fills |> List.filter (fun (v, _) -> v.ToUpperInvariant() = "F2F2F2") |> List.sumBy snd
        let cellResidue = after.CellSpacings |> List.sumBy snd

        [ "zip 结构", zip.IsNone, defaultArg zip "None"
          "白字清零（rPr）", white = 0, string white
          "段落标记字色清零（pPr/rPr）", whiteMark = 0, string whiteMark
          "页面底色", after.Background.IsEmpty, String.concat "," after.Background
          "表头底纹 F2F2F2", fills > 0, string fills
          "表格内段距", cellResidue = 0, string cellResidue
          "块数一致", before.Blocks = after.Blocks, sprintf "%d → %d" before.Blocks after.Blocks
          "表数一致", before.Tables = after.Tables, sprintf "%d → %d" before.Tables after.Tables
          "字号分布一致",
          ((before.Sizes |> List.map fst |> List.sort) = (after.Sizes |> List.map fst |> List.sort)),
          (after.Sizes |> List.map (fun (s, n) -> s + "×" + string n) |> String.concat " ")
          "文件大小", true, sprintf "%d → %d B" before.Bytes after.Bytes ]

    /// 文件版入口：清洗 + 在 `reportDir` 写 `docx-clean.json`（默认与 docx 同目录）。
    let cleanFile (options: Options) (path: string) (reportDir: string option) : Result<Clean * string, string> =
        match clean options path with
        | Error message -> Error message
        | Ok result ->
            let dir = defaultArg reportDir (Path.GetDirectoryName(Path.GetFullPath path))
            let report = Path.Combine(dir, "docx-clean.json")
            let fingerprintOf (s: Survey) =
                jsonObject
                    [ "runColors", jsonString (s.RunColors |> List.map (fun (v, n) -> v + "×" + string n) |> String.concat " ")
                      "paragraphMarkColors",
                      jsonString (s.ParagraphMarkColors |> List.map (fun (v, n) -> v + "×" + string n) |> String.concat " ")
                      "borderStyles", jsonString (s.BorderStyles |> List.map (fun (v, n) -> v + "×" + string n) |> String.concat " ")
                      "fills", jsonString (s.Fills |> List.map (fun (v, n) -> v + "×" + string n) |> String.concat " ")
                      "background", jsonString (String.concat "," s.Background)
                      "cellSpacings", jsonString (s.CellSpacings |> List.map (fun (v, n) -> v + "×" + string n) |> String.concat " ")
                      "blocks", string s.Blocks
                      "tables", string s.Tables
                      "sizes", jsonString (s.Sizes |> List.map (fun (v, n) -> v + "×" + string n) |> String.concat " ")
                      "bytes", string s.Bytes ]

            let changes = result.Changes

            let text =
                jsonObject
                    [ "docxPath", jsonString (Path.GetFullPath path)
                      "docxMtimeUtc", jsonString (File.GetLastWriteTimeUtc(path).ToString("o"))
                      "docxSha256", jsonString (WordToHtml.fingerprint path).Sha256
                      "backupPath", jsonString result.Backup
                      "sourceHtml", jsonString ""
                      "sourceHtmlMtimeUtc", jsonString ""
                      "route", jsonString "word-saveas"
                      "countsBefore", fingerprintOf result.Before
                      "countsAfter", fingerprintOf result.After
                      "blocks", string result.After.Blocks
                      "tables", string result.After.Tables
                      "changes",
                      jsonObject
                          [ "colors", string changes.ColorsCleared
                            "paragraphMarkColors", string changes.ParagraphMarkColorsCleared
                            "borders", string changes.BordersNormalized
                            "background", string changes.BackgroundRemoved
                            "displayBackground", string changes.DisplayBackgroundRemoved
                            "cellSpacings", string changes.CellSpacingsCleared
                            "cellIndents", string changes.CellIndentsCleared
                            "cellStyles", string changes.CellStylesCleared
                            "webStyleDemoted", string changes.WebStyleDemoted
                            "headerCellsShaded", string changes.HeaderCellsShaded ]
                      "round", "1"
                      "status", jsonString "docx-ready"
                      "nextMethod", jsonString "人工复核（Word 打开：白底黑字、段末续打字黑字）" ]

            writeText report text
            Ok(result, report)

/// HTML → docx 的样式源。
/// 基底直接取本机 pandoc 自带的默认 reference.docx（版本跟随 pandoc，不冻结）：
/// pandoc 会挂的 styleId 那里全都有，theme / numbering / footnotes / docProps 也齐。
/// 这里只覆盖中文排版特有的那几项——页面、正文、六级标题、表格框线；
/// Title / Subtitle / Author / 脚注 / 题注 / 目录标题一律继承，不再自己维护一份残缺的样式表。
[<RequireQualifiedAccess>]
module DocxReference =

    /// A4 与 2 cm 页边距；正文宽给 HtmlToDocx 拉表格、压图片用。
    let PageWidthTwips = 11906
    let PageHeightTwips = 16838
    let MarginTwips = 1134
    let ContentWidthTwips = PageWidthTwips - 2 * MarginTwips

    /// 1 twip = 635 EMU（1/20 pt，1/914400 in）。
    let EmuPerTwip = 635L

    let private aNs = XNamespace.Get "http://schemas.openxmlformats.org/drawingml/2006/main"

    let private setAttr (e: XElement) (name: string) (value: string) =
        e.SetAttributeValue(w name, value)

    let private dropAttr (e: XElement) (name: string) =
        match e.Attribute(w name) with
        | null -> ()
        | at -> at.Remove()

    let private styleOf (styles: XDocument) (id: string) =
        styles.Root.Elements(w "style")
        |> Seq.tryFind (fun s -> (defaultArg (attrVal s "styleId") "") = id)

    /// 主题属性一旦存在就压过绝对字体名（`asciiTheme` 赢 `ascii`），必须删干净再写。
    let private useFont (rPr: XElement) (latin: string) (eastAsia: string) =
        let rFonts = ensureChild rPrOrder rPr "rFonts"

        for name in [ "asciiTheme"; "hAnsiTheme"; "eastAsiaTheme"; "cstheme" ] do
            dropAttr rFonts name

        setAttr rFonts "ascii" latin
        setAttr rFonts "hAnsi" latin
        setAttr rFonts "cs" latin
        setAttr rFonts "eastAsia" eastAsia

    let private setSize (rPr: XElement) (halfPoints: int) =
        setAttr (ensureChild rPrOrder rPr "sz") "val" (string halfPoints)
        setAttr (ensureChild rPrOrder rPr "szCs") "val" (string halfPoints)

    let private setSpacing (pPr: XElement) (before: int option) (after: int) (line: int) =
        let spacing = ensureChild pPrOrder pPr "spacing"

        match before with
        | Some value -> setAttr spacing "before" (string value)
        | None -> dropAttr spacing "before"

        setAttr spacing "after" (string after)
        setAttr spacing "line" (string line)
        setAttr spacing "lineRule" "auto"

    /// 首行缩进（twip + 百分之一字符）；缩进为 0 时把悬挂缩进一并清掉。
    let private setIndent (pPr: XElement) (firstLine: int) =
        let ind = ensureChild pPrOrder pPr "ind"

        for name in [ "left"; "right"; "hanging"; "hangingChars" ] do
            dropAttr ind name

        setAttr ind "firstLine" (string firstLine)
        setAttr ind "firstLineChars" (if firstLine = 0 then "0" else "200")

    let private setAlign (pPr: XElement) (value: string) =
        setAttr (ensureChild pPrOrder pPr "jc") "val" value

    /// 正文：docDefaults 与 Normal 各写一遍。docDefaults 管没挂 pStyle 的段（表格单元格里常见），
    /// Normal 管显式挂 Normal 的段；两处不同值时按 Normal 生效，所以必须同值。
    let private overrideBody (styles: XDocument) =
        match styles.Root.Element(w "docDefaults") with
        | null -> ()
        | defaults ->
            let rPrDefault =
                match defaults.Element(w "rPrDefault") with
                | null ->
                    let created = XElement(w "rPrDefault")
                    defaults.AddFirst created
                    created
                | existing -> existing

            let rPr =
                match rPrDefault.Element(w "rPr") with
                | null ->
                    let created = XElement(w "rPr")
                    rPrDefault.Add created
                    created
                | existing -> existing

            useFont rPr "Times New Roman" "宋体"
            setSize rPr 24

            let pPrDefault =
                match defaults.Element(w "pPrDefault") with
                | null ->
                    let created = XElement(w "pPrDefault")
                    defaults.Add created
                    created
                | existing -> existing

            let pPr = ensureChild [ "pPr" ] pPrDefault "pPr"
            setSpacing pPr None 120 360
            setAlign pPr "both"

        match styleOf styles "Normal" with
        | None -> ()
        | Some normal ->
            let pPr = ensureChild styleOrder normal "pPr"
            setSpacing pPr None 120 360
            setIndent pPr 480
            setAlign pPr "both"

            let rPr = ensureChild styleOrder normal "rPr"
            useFont rPr "Times New Roman" "宋体"
            setSize rPr 24

    /// BodyText 是 pandoc 给正文段挂的样式，自己带 before/after 180。不压回去，
    /// docDefaults 写的段后 6pt 就白写了（实测正文会变成 9pt）。
    let private overrideBodyText (styles: XDocument) =
        match styleOf styles "BodyText" with
        | None -> ()
        | Some style ->
            let pPr = ensureChild styleOrder style "pPr"
            setSpacing pPr (Some 0) 120 360

    /// Normal 一有 2 字符缩进，所有没显式设 ind 的段落样式都会跟着缩（`firstLineChars` 按各自字号放大：
    /// 28pt 的 Title 缩 56pt、14pt 的 Subtitle 缩 28pt、列表项首行也缩）。正文三件套之外一律清零。
    let private overrideIndent (styles: XDocument) =
        let keeps = set [ "Normal"; "BodyText"; "FirstParagraph" ]

        for style in styles.Root.Elements(w "style") do
            let id = defaultArg (attrVal style "styleId") ""
            let isParagraph = (defaultArg (attrVal style "type") "") = "paragraph"

            if isParagraph && not (keeps.Contains id) then
                let ind = ensureChild pPrOrder (ensureChild styleOrder style "pPr") "ind"

                for name in [ "firstLine"; "firstLineChars"; "hanging"; "hangingChars" ] do
                    dropAttr ind name

                setAttr ind "firstLine" "0"
                setAttr ind "firstLineChars" "0"

    /// 题目区：pandoc 默认 28pt 不加粗、还带主题色，按中文交付物的层级重排。
    let private overrideFrontMatter (styles: XDocument) =
        let spec =
            [ "Title", 44, "SimHei", "黑体", true
              "Subtitle", 28, "SimHei", "黑体", false
              "Author", 24, "Times New Roman", "宋体", false
              "Date", 24, "Times New Roman", "宋体", false ]

        for (id, halfPoints, latin, eastAsia, bold) in spec do
            match styleOf styles id with
            | None -> ()
            | Some style ->
                let pPr = ensureChild styleOrder style "pPr"
                setSpacing pPr (Some 0) 120 312
                setAlign pPr "center"

                let rPr = ensureChild styleOrder style "rPr"
                useFont rPr latin eastAsia

                // Subtitle / Author 都是 basedOn Title，不显式关掉加粗就会跟着标题一起粗
                let weight = ensureChild rPrOrder rPr "b"
                setAttr weight "val" (if bold then "1" else "0")

                match rPr.Element(w "color") with
                | null -> ()
                | element -> element.Remove()

                setSize rPr halfPoints

    /// 代码块：pandoc 写 docx 时会挂 `SourceCode`，但它自己的基底里偏偏没有这个 styleId，
    /// 缺了就退化成 Normal（宋体 12pt 带首行缩进）。这里补一条等价定义。
    let private overrideCode (styles: XDocument) =
        let root = styles.Root

        if (styleOf styles "SourceCode").IsNone then
            root.Add(
                XElement.Parse(
                    """<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:type="paragraph" w:styleId="SourceCode"><w:name w:val="Source Code"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="60" w:after="60" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0" w:firstLineChars="0" w:left="240"/></w:pPr><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>"""
                )
            )

        // 行内代码：基底的 VerbatimChar 是 22 半磅，和代码块统一成 10pt
        match styleOf styles "VerbatimChar" with
        | None -> ()
        | Some style -> setSize (ensureChild styleOrder style "rPr") 20

    /// 九级标题：黑体加粗、字号逐级降（7 级起 10.5pt）、h1 居中其余左对齐。
    /// 深蓝 `accent1` 与斜体是西文标题的习惯，中文交付物里一律去掉。
    let private overrideHeadings (styles: XDocument) =
        let spec =
            [ 1, 36, "center", 240, 120
              2, 32, "left", 240, 120
              3, 28, "left", 200, 100
              4, 24, "left", 160, 80
              5, 24, "left", 160, 80
              6, 24, "left", 160, 80
              7, 21, "left", 120, 60
              8, 21, "left", 120, 60
              9, 21, "left", 120, 60 ]

        for (level, halfPoints, align, before, after) in spec do
            match styleOf styles (sprintf "Heading%d" level) with
            | None -> ()
            | Some style ->
                let pPr = ensureChild styleOrder style "pPr"
                setSpacing pPr (Some before) after 312
                setIndent pPr 0
                setAlign pPr align
                setAttr (ensureChild pPrOrder pPr "outlineLvl") "val" (string (level - 1))

                let rPr = ensureChild styleOrder style "rPr"
                useFont rPr "SimHei" "黑体"
                ignore (ensureChild rPrOrder rPr "b")

                for name in [ "color"; "i"; "iCs" ] do
                    match rPr.Element(w name) with
                    | null -> ()
                    | element -> element.Remove()

                setSize rPr halfPoints

    /// 表格：全框 0.5pt 黑 + 首行 F2F2F2。pandoc 默认只画表头下横线，没有外框。
    let private overrideTable (styles: XDocument) =
        match styleOf styles "Table" with
        | None -> ()
        | Some table ->
            let tblPr = ensureChild styleOrder table "tblPr"
            let borders = ensureChild tblPrOrder tblPr "tblBorders"
            let sides = [ "top"; "left"; "bottom"; "right"; "insideH"; "insideV" ]

            for side in sides do
                let line = ensureChild sides borders side
                setAttr line "val" "single"
                setAttr line "sz" "4"
                setAttr line "space" "0"
                setAttr line "color" "000000"

            let firstRow =
                match
                    table.Elements(w "tblStylePr")
                    |> Seq.tryFind (fun s -> (defaultArg (attrVal s "type") "") = "firstRow")
                with
                | Some existing -> existing
                | None ->
                    let created = XElement(w "tblStylePr", XAttribute(w "type", "firstRow"))
                    table.Add created
                    created

            let tcPr = ensureChild tblStylePrOrder firstRow "tcPr"
            let shd = ensureChild tcPrOrder tcPr "shd"
            setAttr shd "val" "clear"
            setAttr shd "color" "auto"
            setAttr shd "fill" "F2F2F2"

    /// theme 是字体总闸：样式里写的是 `+中文正文` / `+中文标题`，改这一处全部跟着变。
    /// 保留主题引用比逐个 rFonts 硬写更稳——pandoc 将来新增的样式会自动继承中文设置。
    let private overrideTheme (theme: XDocument) =
        match theme.Descendants(aNs + "fontScheme") |> Seq.tryHead with
        | None -> ()
        | Some scheme ->
            let setKind kind latin eastAsia =
                match scheme.Element(aNs + kind) with
                | null -> ()
                | node ->
                    for child in [ "latin"; "ea"; "cs" ] do
                        match node.Element(aNs + child) with
                        | null -> ()
                        | element ->
                            let face = if child = "ea" then eastAsia else latin
                            element.SetAttributeValue(XName.Get "typeface", face)

                            for name in [ "panose"; "pitchFamily"; "charset" ] do
                                match element.Attribute(XName.Get name) with
                                | null -> ()
                                | at -> at.Remove()

                    // `script="Hans"` 决定中文回退字体，不改它，中文仍是等线
                    for element in node.Elements(aNs + "font") do
                        match element.Attribute(XName.Get "script") with
                        | null -> ()
                        | script when script.Value = "Hans" || script.Value = "Hant" ->
                            element.SetAttributeValue(XName.Get "typeface", eastAsia)
                        | _ -> ()

            setKind "majorFont" "SimHei" "黑体"
            setKind "minorFont" "Times New Roman" "宋体"

    /// 页面：A4 + 四边 2 cm。pandoc 基底里 sectPr 只有 footnotePr，尺寸由这里补。
    let private overridePage (doc: XDocument) =
        match doc.Root.Element(w "body") with
        | null -> ()
        | body ->
            let sect =
                match body.Elements(w "sectPr") |> Seq.tryLast with
                | Some existing -> existing
                | None ->
                    let created = XElement(w "sectPr")
                    body.Add created
                    created

            let pgSz = ensureChild sectPrOrder sect "pgSz"
            setAttr pgSz "w" (string PageWidthTwips)
            setAttr pgSz "h" (string PageHeightTwips)

            let pgMar = ensureChild sectPrOrder sect "pgMar"
            setAttr pgMar "top" (string MarginTwips)
            setAttr pgMar "right" (string MarginTwips)
            setAttr pgMar "bottom" (string MarginTwips)
            setAttr pgMar "left" (string MarginTwips)
            setAttr pgMar "header" "851"
            setAttr pgMar "footer" "992"
            setAttr pgMar "gutter" "0"

            let grid = ensureChild sectPrOrder sect "docGrid"
            setAttr grid "type" "lines"
            setAttr grid "linePitch" "312"

    /// 每次重写：取本机 pandoc 的默认 reference → 覆盖上面几项 → 落盘。
    /// 基底取不到就报错，不退回「自己拼一份」——两份样式表迟早对不上。
    let build (path: string) : Result<unit, string> =
        //https://three-corner.xyz/blog/blogdetail/1816
        //https://claudeatlas.com/skills/huangwb8/md-to-word/
        //参考上面两个文章，看看本函数是否可有改进之处？
        let basePath = path + ".pandoc-reference.docx"

        let cleanup () =
            try
                File.Delete basePath
            with _ ->
                ()

        try
            match Pandoc.defaultReference basePath with
            | Error message ->
                cleanup ()
                Error(sprintf "取 pandoc 默认 reference 失败：%s" message)
            | Ok () ->
                let overridden =
                    DocxPackage.entries basePath
                    |> List.map (fun (name, bytes) ->
                        let edit (apply: XDocument -> unit) =
                            let document = DocxPackage.parseXml bytes
                            apply document
                            DocxPackage.serialize bytes document

                        match name with
                        | "word/styles.xml" ->
                            name,
                            edit (fun d ->
                                overrideBody d
                                overrideBodyText d
                                overrideIndent d
                                overrideFrontMatter d
                                overrideHeadings d
                                overrideCode d
                                overrideTable d)
                        | "word/theme/theme1.xml" -> name, edit (fun d -> overrideTheme d)
                        | "word/document.xml" -> name, edit (fun d -> overridePage d)
                        | _ -> name, bytes)

                let result = DocxPackage.create path overridden
                cleanup ()
                result |> Result.map ignore
        with ex ->
            cleanup ()
            Error ex.Message

/// 无格式 HTML → docx 的整条链路：造 reference.docx → pandoc → 表宽拉满 / 表头底纹 / 超宽图收尾 → 登记。
/// 不经过 Word：没有「另存为」这个黑箱，也就没有 CSS 被固化成直接格式那一类事故。
/// 产物默认叫 `<HTML 文件夹名>-pandoc.docx`，不覆盖原始 .docx，两条路线可以摆在一起对照。
[<RequireQualifiedAccess>]
module HtmlToDocx =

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
          ReferencePath = Path.Combine(dir, "reference.docx")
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
          Before: DocxClean.Survey
          After: DocxClean.Survey
          Changes: Changes
          Checks: (string * bool * string) list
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
        | None -> DocxReference.ContentWidthTwips
        | Some sect ->
            match sect.Element(w "pgSz"), sect.Element(w "pgMar") with
            | null, _ | _, null -> DocxReference.ContentWidthTwips
            | pg, mar ->
                intOf pg "w" DocxReference.PageWidthTwips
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
        let limit = int64 (contentWidth doc) * DocxReference.EmuPerTwip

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

    /// pandoc 把 `<title>` 当文档标题，会多出一个 Title 段落（与 h1 重复）。
    /// 复制一份去掉 title 的临时 HTML 去转，`v_plus.html` 本体不动。
    let private conversionCopy (htmlPath: string) : string =
        let doc, _ = OsHost.PlainHtmlDoc.load htmlPath

        for title in doc.Descendants() |> Seq.filter (fun e -> e.Name.LocalName = "title") |> List.ofSeq do
            title.Remove()

        let dir = Path.Combine(Path.GetTempPath(), "xUnitHost-html2docx")
        Directory.CreateDirectory dir |> ignore

        let path =
            Path.Combine(
                dir,
                sprintf "%s.%d.html" (Path.GetFileNameWithoutExtension htmlPath) (Process.GetCurrentProcess().Id)
            )

        File.WriteAllBytes(path, UTF8Encoding(false).GetBytes(doc.ToString(SaveOptions.DisableFormatting)))
        path

    let private headingLevels (doc: XDocument) =
        doc.Descendants(w "pPr")
        |> Seq.choose (fun p ->
            p.Element(w "pStyle")
            |> Option.ofObj
            |> Option.bind (fun s -> attrVal s "val")
            |> Option.filter (fun v -> Regex.IsMatch(v, "^Heading[1-6]$")))
        |> List.ofSeq

    /// §8 式的校验清单：结构对得上、颜色没跑偏，就不靠肉眼翻 Word。
    let private checksOf
        (path: string)
        (before: DocxClean.Survey)
        (after: DocxClean.Survey)
        (html: WordToHtml.Counts)
        (doc: XDocument)
        =
        let zip = DocxPackage.test path

        let white =
            after.RunColors @ after.ParagraphMarkColors
            |> List.filter (fun (v, _) -> v.ToUpperInvariant() = "FFFFFF")
            |> List.sumBy snd

        let fills =
            after.Fills
            |> List.filter (fun (v, _) -> v.ToUpperInvariant() = "F2F2F2")
            |> List.sumBy snd

        let headings = headingLevels doc |> List.countBy id |> List.sortBy fst

        let expected =
            html.Headings
            |> List.countBy id
            |> List.map (fun (h, n) -> "Heading" + h.Substring 1, n)
            |> List.sortBy fst

        let images = doc.Descendants(wp "inline") |> Seq.length

        [ "zip 结构", zip.IsNone, defaultArg zip "None"
          "白字清零", white = 0, string white
          "页面底色", after.Background.IsEmpty, String.concat "," after.Background
          "表头底纹 F2F2F2",
          (html.Tables = 0 || fills > 0),
          (if html.Tables = 0 then "无表" else string fills)
          "表数与 HTML 一致", after.Tables = html.Tables, sprintf "%d / HTML %d" after.Tables html.Tables
          "标题层级与 HTML 一致",
          headings = expected,
          (headings |> List.map (fun (name, n) -> name + "×" + string n) |> String.concat " ")
          "图数与 HTML 一致", images = html.Images, sprintf "%d / HTML %d" images html.Images
          "块数与转换后一致", before.Blocks = after.Blocks, sprintf "%d → %d" before.Blocks after.Blocks
          "字号分布与转换后一致",
          ((before.Sizes |> List.map fst |> List.sort) = (after.Sizes |> List.map fst |> List.sort)),
          (after.Sizes |> List.map (fun (s, n) -> s + "×" + string n) |> String.concat " ") ]

    /// 转换 + 收尾 + 登记，一条命令出 docx。pandoc 是硬前提（没有就直接报错，不降级回手工另存）。
    let convert (htmlPath: string) (docxPath: string option) : Result<Conversion, string> =
        let paths = pathsOf htmlPath docxPath

        if not (File.Exists paths.HtmlPath) then
            Error(sprintf "找不到 HTML：%s" paths.HtmlPath)
        else
            match DocxReference.build paths.ReferencePath with
            | Error message -> Error message
            | Ok () ->
                match Pandoc.exe () with
                | None ->
                    Error "找不到 pandoc：PATH 与 %LOCALAPPDATA%\\Pandoc、%ProgramFiles%\\Pandoc 都没有 pandoc.exe"
                | Some _ ->
                    let workDir = Path.GetDirectoryName paths.HtmlPath
                    let html = WordToHtml.fingerprint paths.HtmlPath
                    let counts = WordToHtml.counts paths.HtmlPath
                    let copy = conversionCopy paths.HtmlPath
                    let tmp = paths.DocxPath + ".tmp"

                    Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath paths.DocxPath)) |> ignore

                    if File.Exists tmp then
                        File.Delete tmp

                    let result =
                        match Pandoc.convertToDocx workDir copy tmp paths.ReferencePath with
                        | Error message -> Error message
                        | Ok stderr ->
                            let before = DocxClean.survey tmp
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

                                let doc = (DocxPackage.readXml paths.DocxPath DocxPackage.documentPart).Value
                                let after = DocxClean.survey paths.DocxPath
                                let docx = WordToHtml.fingerprint paths.DocxPath

                                let checks = checksOf paths.DocxPath before after counts doc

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
                                          "blocks", string after.Blocks
                                          "tables", string after.Tables
                                          "changes",
                                          jsonObject
                                              [ "tablesNormalized", string changes.TablesNormalized
                                                "headerCellsShaded", string changes.HeaderCellsShaded
                                                "imagesFitted", string changes.ImagesFitted ]
                                          "checks",
                                          jsonObject
                                              [ for name, ok, detail in checks ->
                                                    name,
                                                    jsonString (
                                                        if ok then
                                                            "过（" + detail + "）"
                                                        else
                                                            "不过（" + detail + "）"
                                                    ) ]
                                          "status", jsonString "docx-ready"
                                          "nextMethod", jsonString "人工复核（Word 打开：标题层级、表格线、图宽）" ]

                                writeText paths.ReportPath text

                                Ok
                                    { Paths = paths
                                      Html = html
                                      Docx = docx
                                      PandocVersion = defaultArg (Pandoc.version ()) ""
                                      Stderr = stderr
                                      Before = before
                                      After = after
                                      Changes = changes
                                      Checks = checks
                                      Report = paths.ReportPath }

                    try
                        File.Delete copy
                    with _ ->
                        ()

                    result
