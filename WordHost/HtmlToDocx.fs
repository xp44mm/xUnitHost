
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

open DocxXml
open DocxText

///   · `HtmlToDocx`   已预处理的 HTML → docx：`runPandoc` 出草稿，`normalizeTables` / `shadeHeaders` / `fitImages` 三个 docx 原位映射收尾
/// 已预处理 HTML → docx 的拆步链路：原位引用冻结 reference.docx → pandoc（runPandoc）→ 表宽拉满 / 表头底纹 / 超宽图三个原位映射 → 登记。
/// 预处理（剥 `<title>` 与预览样式链接）在 HtmlHost 侧完成，副本与源 HTML 同目录，本模块只收产物、不读原 HTML、不依赖 HtmlHost。
[<RequireQualifiedAccess>]
module HtmlToDocx =

    let PageWidthTwips = 11906
    let PageHeightTwips = 16838
    let MarginTwips = 1134
    let ContentWidthTwips = PageWidthTwips - 2 * MarginTwips
    let EmuPerTwip = 635L

    type Paths =
        { HtmlPath: string
          DocxPath: string
          ReportPath: string }

    let pathsOf (htmlPath: string) (docxPath: string option) : Paths =
        let html = Path.GetFullPath htmlPath
        let dir = Path.GetDirectoryName html
        let folder = Path.GetFileName dir
        let parent = Path.GetDirectoryName dir

        { HtmlPath = html
          DocxPath = defaultArg docxPath (Path.Combine(parent, folder + "-pandoc.docx"))
          ReportPath = Path.Combine(dir, "html-to-docx.json") }

    type Changes =
        { TablesNormalized: int
          HeaderCellsShaded: int
          ImagesFitted: int }

    type Conversion =
        { Paths: Paths
          Html: Fingerprint
          Docx: Fingerprint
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
    /// 写值前先比一次，只有真改动才计数：重复跑同一份 docx 返回 0，也不重写包。
    let private tablesIn (counter: Counters) (doc: XDocument) =
        let width = contentWidth doc

        for tbl in doc.Descendants(w "tbl") |> List.ofSeq do
            let mutable touched = false

            let put (e: XElement) (name: string) (value: string) =
                let current =
                    match e.Attribute(w name) with
                    | null -> None
                    | at -> Some at.Value

                if current <> Some value then
                    touched <- true

                setAttr e name value

            let tblPr =
                match tbl.Element(w "tblPr") with
                | null ->
                    let created = XElement(w "tblPr")
                    tbl.AddFirst created
                    created
                | existing -> existing

            let tblW = ensureChild tblPrOrder tblPr "tblW"
            put tblW "type" "pct"
            put tblW "w" "5000"
            put (ensureChild tblPrOrder tblPr "tblLayout") "type" "fixed"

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
                    put col "w" (string v)

            if touched then
                counter.Tables <- counter.Tables + 1

    /// 表头底纹：Table 样式里已有 firstRow 条件格式，但那要靠 tblLook 才生效；
    /// 显式写到单元格上更保险，也和 §8 校验清单的 F2F2F2 计数对得上。
    let private headersIn (counter: Counters) (doc: XDocument) =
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
    let private imagesIn (counter: Counters) (doc: XDocument) =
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

    /// pandoc 执行：把已经预处理过的 HTML 转成 docx 草稿，不做收尾。
    /// htmlPath 传 `HtmlHost.HtmlConversion.prepare` 的产物；工作目录取它所在目录（`media/` 按那里解析）。
    let runPandoc (htmlPath: string) (docxPath: string) : Result<string, string> =
        let html = Path.GetFullPath htmlPath
        let target = Path.GetFullPath docxPath

        if not (File.Exists html) then
            Error(sprintf "找不到 HTML：%s" html)
        else
            match Pandoc.exe () with
            | None ->
                Error "找不到 pandoc：PATH 与 %LOCALAPPDATA%\\Pandoc、%ProgramFiles%\\Pandoc 都没有 pandoc.exe"
            | Some _ ->
                Directory.CreateDirectory(Path.GetDirectoryName target) |> ignore
                Pandoc.fromHtmlToDocx (Path.GetDirectoryName html) html target

    /// docx 原位映射：表宽 100% + 网格等比拉到正文宽。
    let normalizeTables (docxPath: string) : Result<int, string> =
        let counter = zero ()

        let edit (doc: XDocument) =
            tablesIn counter doc
            counter.Tables > 0

        match DocxPackage.edit docxPath [ DocxPackage.documentPart, edit ] with
        | Ok _ -> Ok counter.Tables
        | Error message -> Error message

    /// docx 原位映射：表头行逐格 `F2F2F2` 底纹。
    let shadeHeaders (docxPath: string) : Result<int, string> =
        let counter = zero ()

        let edit (doc: XDocument) =
            headersIn counter doc
            counter.HeaderCells > 0

        match DocxPackage.edit docxPath [ DocxPackage.documentPart, edit ] with
        | Ok _ -> Ok counter.HeaderCells
        | Error message -> Error message

    /// docx 原位映射：超正文宽的图按比例压回。
    let fitImages (docxPath: string) : Result<int, string> =
        let counter = zero ()

        let edit (doc: XDocument) =
            imagesIn counter doc
            counter.Images > 0

        match DocxPackage.edit docxPath [ DocxPackage.documentPart, edit ] with
        | Ok _ -> Ok counter.Images
        | Error message -> Error message

    /// 三个原位映射串起来，返回各自改动量。
    let private finish (docxPath: string) : Result<Changes, string> =
        match normalizeTables docxPath with
        | Error message -> Error message
        | Ok tables ->
            match shadeHeaders docxPath with
            | Error message -> Error message
            | Ok headerCells ->
                match fitImages docxPath with
                | Error message -> Error message
                | Ok images ->
                    Ok
                        { TablesNormalized = tables
                          HeaderCellsShaded = headerCells
                          ImagesFitted = images }

    /// 转换 + 收尾 + 登记，一条命令出 docx。pandoc 是硬前提（没有就直接报错，不降级回手工另存）。
    /// htmlPath 必须是已预处理的 HTML，本模块不做预处理。
    let convert (htmlPath: string) (docxPath: string option) : Result<Conversion, string> =
        let paths = pathsOf htmlPath docxPath
        let tmp = paths.DocxPath + ".tmp"

        if not (File.Exists paths.HtmlPath) then
            Error(sprintf "找不到 HTML：%s" paths.HtmlPath)
        else
            if File.Exists tmp then
                File.Delete tmp

            let html = Fingerprint.ofPath paths.HtmlPath

            match runPandoc paths.HtmlPath tmp with
            | Error message -> Error message
            | Ok stderr ->
                match finish tmp with
                | Error message -> Error(sprintf "收尾失败：%s" message)
                | Ok changes ->
                    try
                        if File.Exists paths.DocxPath then
                            File.Replace(tmp, paths.DocxPath, null)
                        else
                            File.Move(tmp, paths.DocxPath)
                    with _ ->
                        File.Delete paths.DocxPath
                        File.Move(tmp, paths.DocxPath)

                    let docx = Fingerprint.ofPath paths.DocxPath
                    let version = defaultArg (Pandoc.version ()) ""

                    let text =
                        jsonObject
                            [ "htmlPath", jsonString paths.HtmlPath
                              "htmlMtimeUtc", jsonString html.MtimeUtc
                              "htmlSha256", jsonString html.Sha256
                              "docxPath", jsonString paths.DocxPath
                              "docxMtimeUtc", jsonString docx.MtimeUtc
                              "docxSha256", jsonString docx.Sha256
                              "docxBytes", string docx.Bytes
                              "route", jsonString "pandoc"
                              "pandocVersion", jsonString version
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
                          PandocVersion = version
                          Stderr = stderr
                          Changes = changes
                          Report = paths.ReportPath }
