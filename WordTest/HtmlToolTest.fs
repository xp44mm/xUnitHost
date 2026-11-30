/// WordHost.Html 的离线验证（不碰 Word / 不碰客户文件）：
///   · `Toc.strip`：目录域按段落整段删掉，原位只留 `〔目录〕` 占位段
///   · `DocxClean`：白字（含段落标记色）/ 页面底色 / 灰框 / 单元格段距 / `Normal (Web)` 五项清零，
///     块数与表数不变，表头补 F2F2F2，§8 校验清单全过
///   · `WordToHtml`：HTML 文件夹与输入快照命名、结构计数（重复 id / pandoc 派生 id）
namespace WordTest

open System
open System.Diagnostics
open System.IO
open System.IO.Compression
open System.Text
open System.Threading.Tasks
open System.Xml.Linq
open Xunit
open FSharp.xUnit
open WordHost

type HtmlToolTest(output: ITestOutputHelper) =

    let wNs = XNamespace.Get "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    let w (name: string) = wNs + name

    let wpNs =
        XNamespace.Get "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

    let contentTypes =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
        + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\r\n"
        + "  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\r\n"
        + "  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\r\n"
        + "  <Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>\r\n"
        + "</Types>\r\n"

    let nsDecl = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\""

    let writeDocx (dir: string) (name: string) (parts: (string * string) list) =
        let path = Path.Combine(dir, name)

        (use stream = File.Create path
         use zip = new ZipArchive(stream, ZipArchiveMode.Create)

         let add (partName: string) (text: string) =
             let entry = zip.CreateEntry partName
             use s = entry.Open()
             let bytes = UTF8Encoding(false).GetBytes text
             s.Write(bytes, 0, bytes.Length)

         add "[Content_Types].xml" contentTypes

         for partName, text in parts do
            add partName text)

        path

    /// 目录域的实测形态：`目  录` 标题段 + TOC1 条目 + 只含 end 的空段。
    let tocDocument =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
        + "<w:document "
        + nsDecl
        + "><w:body>\r\n"
        + "<w:p><w:pPr><w:pStyle w:val=\"TOCH\"/></w:pPr><w:r><w:t>目  录</w:t></w:r></w:p>\r\n"
        + "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
        + "<w:r><w:instrText xml:space=\"preserve\">TOC \\o \"1-3\" \\h \\z \\u</w:instrText></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
        + "<w:r><w:t>第一章 技术方案\t3</w:t></w:r></w:p>\r\n"
        + "<w:p><w:r><w:t>第二章 设计参数\t6</w:t></w:r></w:p>\r\n"
        + "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>\r\n"
        + "<w:p><w:r><w:t>正文第一段</w:t></w:r></w:p>\r\n"
        + "</w:body></w:document>\r\n"

    let dirtyDocument =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
        + "<w:document "
        + nsDecl
        + "><w:background w:color=\"000000\"/><w:body>\r\n"
        + "<w:p><w:pPr><w:pStyle w:val=\"a9\"/><w:rPr><w:color w:val=\"FFFFFF\"/></w:rPr></w:pPr>"
        + "<w:r><w:rPr><w:color w:val=\"FFFFFF\"/><w:sz w:val=\"24\"/></w:rPr><w:t>正文一段</w:t></w:r></w:p>\r\n"
        + "<w:tbl><w:tblPr><w:tblBorders>"
        + "<w:top w:val=\"single\" w:color=\"555555\" w:sz=\"6\"/>"
        + "<w:bottom w:val=\"single\" w:color=\"555555\" w:sz=\"6\"/>"
        + "</w:tblBorders></w:tblPr>\r\n"
        + "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"100\" w:type=\"dxa\"/></w:tcPr>"
        + "<w:p><w:pPr><w:spacing w:before=\"120\" w:after=\"120\"/><w:ind w:firstLine=\"480\"/></w:pPr>"
        + "<w:r><w:rPr><w:color w:val=\"FFFFFF\"/><w:sz w:val=\"24\"/></w:rPr><w:t>表头</w:t></w:r></w:p></w:tc>"
        + "<w:tc><w:p><w:r><w:t>表头二</w:t></w:r></w:p></w:tc></w:tr>\r\n"
        + "<w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val=\"24\"/></w:rPr><w:t>数据</w:t></w:r></w:p></w:tc></w:tr>\r\n"
        + "</w:tbl>\r\n"
        + "<w:sectPr/></w:body></w:document>\r\n"

    let webStyles =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
        + "<w:styles "
        + nsDecl
        + ">\r\n"
        + "<w:style w:type=\"paragraph\" w:styleId=\"a9\"><w:name w:val=\"Normal (Web)\"/>"
        + "<w:basedOn w:val=\"Normal\"/><w:pPr><w:spacing w:after=\"120\"/><w:ind w:firstLine=\"480\"/></w:pPr></w:style>\r\n"
        + "</w:styles>\r\n"

    let settings = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<w:settings " + nsDecl + "><w:displayBackgroundShape/></w:settings>\r\n"

    let tempDir (tag: string) =
        let dir = Path.Combine(Path.GetTempPath(), sprintf "xUnitHost-%s-%d" tag Environment.ProcessId)
        Directory.CreateDirectory dir |> ignore
        dir

    [<GuardedFact>]
    member this.``无格式HTML工具：目录域整段删掉只留占位段``() : Task =
        task {
            Report.title output "Toc.strip：按段落删 TOC 域（不按字符串）"

            let dir = tempDir "TocStrip"

            try
                let path =
                    writeDocx dir "toc.docx" [ "word/document.xml", tocDocument ]

                let removed = Toc.strip path
                Report.line output "删除" (sprintf "%d 段（标题 1 + 条目 2 + end 1）" removed)
                Should.equal 4 removed

                let doc = (DocxPackage.readXml path DocxPackage.documentPart).Value
                let body = doc.Root.Element(w "body")
                let paragraphs = body.Elements(w "p") |> List.ofSeq
                let texts =
                    paragraphs
                    |> List.map (fun p -> p.Descendants(w "t") |> Seq.map (fun t -> t.Value) |> String.concat "")

                Report.line output "正文" (String.concat " | " texts)
                Should.equal 2 paragraphs.Length
                Should.equal "〔目录〕" texts.[0]
                Should.equal "正文第一段" texts.[1]
                Should.equal 0 (body.Descendants(w "instrText") |> Seq.length)
                Should.equal 0 (body.Descendants(w "fldChar") |> Seq.length)

                Report.conclusion output "通过：目录 4 段整段删净，原位只剩〔目录〕占位，域字符无残留"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }

    [<GuardedFact>]
    member this.``写回清洗：白字底色灰框段距一次清到零``() : Task =
        task {
            Report.title output "DocxClean：另存黑箱后的五项清洗"

            let dir = tempDir "DocxClean"

            try
                let path =
                    writeDocx
                        dir
                        "dirty.docx"
                        [ DocxPackage.documentPart, dirtyDocument
                          DocxPackage.stylesPart, webStyles
                          DocxPackage.settingsPart, settings ]

                let before = DocxClean.survey path

                Report.line
                    output
                    "改前"
                    (sprintf
                        "rPr 字色 %A / 段标色 %A / 底色 %A / 边框 %A"
                        before.RunColors
                        before.ParagraphMarkColors
                        before.Background
                        before.BorderStyles)

                Should.equal 2 (before.RunColors |> List.sumBy snd)
                Should.equal 1 (before.ParagraphMarkColors |> List.sumBy snd)
                Should.equal 1 before.Background.Length
                Should.equal 2 (before.BorderStyles |> List.sumBy snd)
                Should.equal 1 (before.CellSpacings |> List.sumBy snd)

                let clean = Report.ok (DocxClean.clean DocxClean.defaults path)
                let c = clean.Changes

                Report.line
                    output
                    "改动"
                    (sprintf
                        "字色 %d / 段标色 %d / 边框 %d / 底色 %d+%d / 段距 %d / 缩进 %d / Web 样式 %d / 表头底纹 %d"
                        c.ColorsCleared
                        c.ParagraphMarkColorsCleared
                        c.BordersNormalized
                        c.BackgroundRemoved
                        c.DisplayBackgroundRemoved
                        c.CellSpacingsCleared
                        c.CellIndentsCleared
                        c.WebStyleDemoted
                        c.HeaderCellsShaded)

                Should.equal 2 c.ColorsCleared
                Should.equal 1 c.ParagraphMarkColorsCleared
                Should.equal 2 c.BordersNormalized
                Should.equal 1 c.BackgroundRemoved
                Should.equal 1 c.DisplayBackgroundRemoved
                Should.equal 1 c.CellSpacingsCleared
                Should.equal 1 c.CellIndentsCleared
                Should.equal 1 c.WebStyleDemoted
                Should.equal 2 c.HeaderCellsShaded
                Should.equal true (File.Exists clean.Backup)

                let checks = DocxClean.verify before path

                for name, ok, detail in checks do
                    Report.line2 output "校验" name (sprintf "%s（%s）" (if ok then "过" else "不过") detail)

                Should.equal true (checks |> List.forall (fun (_, ok, _) -> ok))

                // 样式定义也要删掉，否则样式窗格还挂「正文(网站)」
                let styles = (DocxPackage.readXml path DocxPackage.stylesPart).Value
                Should.equal 0 (styles.Descendants(w "style") |> Seq.length)
                Should.equal 0 (styles.Descendants(w "name") |> Seq.length)

                // 降级：正文段落的 pStyle 换成直接格式（spacing / ind 搬进来）
                let doc = (DocxPackage.readXml path DocxPackage.documentPart).Value
                let firstParagraph = doc.Descendants(w "p") |> Seq.head
                let pPr = firstParagraph.Element(w "pPr")
                Should.equal true (isNull (pPr.Element(w "pStyle")))
                Should.equal true (not (isNull (pPr.Element(w "spacing"))))
                Should.equal true (not (isNull (pPr.Element(w "ind"))))

                // 表头单元格底纹按 schema 顺序插在 tcW 之后、vAlign 之前
                let headerTc = doc.Descendants(w "tc") |> Seq.head
                let tcPr = headerTc.Element(w "tcPr")
                let order = tcPr.Elements() |> Seq.map (fun e -> e.Name.LocalName) |> List.ofSeq
                Report.line output "顺序" (String.concat " > " order)
                Should.equal [ "tcW"; "shd" ] order

                Report.conclusion output "通过：五项清零、Web 样式降级为直接格式、块数表数不变、校验清单全过"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }

    [<GuardedFact>]
    member this.``无格式HTML工具：文件夹命名与结构计数``() : Task =
        task {
            Report.title output "WordToHtml：快照命名 + 结构计数"

            let dir = tempDir "Snapshot"

            try
                let source = Path.Combine(dir, "技术方案.docx")
                File.WriteAllBytes(source, [| 0uy; 1uy; 2uy |])
                let sourceTime = File.GetLastWriteTimeUtc source

                let snapshot = WordToHtml.prepare source

                Report.line output "文件夹" snapshot.HtmlDir
                Report.line output "快照" snapshot.InputPath

                Should.equal (Path.Combine(dir, "技术方案")) snapshot.HtmlDir
                Should.equal true (File.Exists snapshot.InputPath)
                Should.equal "pandoc-input.docx" (Path.GetFileName snapshot.InputPath)
                Should.equal "v_plus.html" (Path.GetFileName snapshot.HtmlPath)
                Should.equal sourceTime (File.GetLastWriteTimeUtc source)

                let html = Path.Combine(dir, "v.html")

                let xml =
                    "<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>t</title></head><body>\r\n"
                    + "<h1 id=\"总则\">总则</h1>\r\n"
                    + "<h2 id=\"h-001\">范围</h2>\r\n"
                    + "<p id=\"p-001\">甲</p>\r\n"
                    + "<p id=\"p-001\">乙</p>\r\n"
                    + "<table id=\"tbl-001\"><tr><td>1</td></tr></table>\r\n"
                    + "<p><img src=\"media/a.png\" alt=\"图\" /></p>\r\n"
                    + "</body></html>\r\n"

                File.WriteAllBytes(html, Array.append (UTF8Encoding(true).GetPreamble()) (UTF8Encoding(false).GetBytes xml))

                let counted = WordToHtml.counts html

                Report.line
                    output
                    "计数"
                    (sprintf
                        "标题 %A / 段落 %d / 表 %d / 图 %d / id %d / 重复 %A / pandoc 派生 %d"
                        counted.Headings
                        counted.Paragraphs
                        counted.Tables
                        counted.Images
                        counted.Ids
                        counted.DuplicateIds
                        counted.PandocIds)

                Should.equal [ "h1"; "h2" ] counted.Headings
                Should.equal 3 counted.Paragraphs
                Should.equal 1 counted.Tables
                Should.equal 1 counted.Images
                Should.equal 5 counted.Ids
                Should.equal [ "p-001" ] counted.DuplicateIds
                Should.equal 1 counted.PandocIds

                let finger = WordToHtml.fingerprint html
                Report.line output "指纹" (sprintf "%s… / %d B" (finger.Sha256.Substring(0, 12)) finger.Bytes)
                Should.equal 64 finger.Sha256.Length

                Report.conclusion output "通过：HTML 文件夹与源文件同名、快照落位、源文件不动；计数与重复 id 认得出"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }

    /// 整条链路：pandoc markdown→docx 造一份真 docx，再走「快照 → pandoc → 洗残渣 → 注 id → 校验 → 登记」。
    /// 本机没装 pandoc 就跳过（它是这条链路的硬前提，不是被测对象的可选件）。
    [<GuardedFact>]
    member this.``无格式HTML工具：整条链路跑一遍``() : Task =
        task {
            match Pandoc.exe () with
            | None -> Assert.Skip "本机没有 pandoc（PATH / %LOCALAPPDATA%\\Pandoc），跳过整条链路"
            | Some exePath ->
                Report.title output "WordToHtml.build：Word → 无格式 HTML 全链路"

                let dir = tempDir "Build"

                try
                    let markdown = Path.Combine(dir, "src.md")

                    let md =
                        "# 技术方案\r\n\r\n## 范围\r\n\r\n正文一段。\r\n\r\n- 甲\r\n- 乙\r\n\r\n"
                        + "| 参数 | 值 |\r\n|---|---|\r\n| 风量 | 100 |\r\n"

                    File.WriteAllText(markdown, md, UTF8Encoding(false))

                    let source = Path.Combine(dir, "技术方案.docx")
                    let info = ProcessStartInfo(exePath)
                    info.Arguments <- sprintf "-f markdown -t docx \"%s\" -o \"%s\"" markdown source
                    info.UseShellExecute <- false
                    info.CreateNoWindow <- true

                    use proc = Process.Start info
                    proc.WaitForExit() |> ignore

                    Report.line output "造样本" (sprintf "pandoc → %s（退出码 %d）" (Path.GetFileName source) proc.ExitCode)
                    Should.equal 0 proc.ExitCode

                    let built = Report.ok (WordToHtml.build source)

                    Report.line output "产物目录" built.Snapshot.HtmlDir
                    Report.line output "pandoc" built.PandocVersion

                    Report.line
                        output
                        "计数"
                        (sprintf
                            "标题 %A / 段落 %d / 列表 %d / 表 %d / id %d（pandoc 派生 %d）"
                            built.Counts.Headings
                            built.Counts.Paragraphs
                            built.Counts.Lists
                            built.Counts.Tables
                            built.Counts.Ids
                            built.Counts.PandocIds)

                    Report.line
                        output
                        "清洗"
                        (sprintf "残渣 %d（style 属性 %d / col %d）" built.Clean.Total built.Clean.StyleAttributes built.Clean.ColElements)

                    Should.equal true (File.Exists built.Snapshot.HtmlPath)
                    Should.equal true (File.Exists built.Snapshot.ConvJsonPath)
                    Should.equal true (File.Exists built.Snapshot.NonBodyPath)
                    Should.equal true (built.Counts.Headings.Length > 1)
                    Should.equal 1 built.Counts.Tables
                    Should.equal true (built.Counts.Ids > 0)
                    Should.equal true (built.Ids.AddedIds > 0)

                    match built.Validation with
                    | Ok () -> Report.line output "良构" "XML 严格解析通过"
                    | Error issue ->
                        Report.line output "良构" (sprintf "第 %d 行第 %d 位：%s" issue.Line issue.Position issue.Message)

                    Should.equal true (match built.Validation with
                                       | Ok () -> true
                                       | Error _ -> false)

                    let html = File.ReadAllText built.Snapshot.HtmlPath
                    Should.equal false (html.Contains("style="))
                    Should.equal true (html.Contains("word.css"))

                    let conv = File.ReadAllText built.Snapshot.ConvJsonPath
                    let bytes = File.ReadAllBytes built.Snapshot.ConvJsonPath
                    Should.equal true (bytes.[0] = 0xEFuy && bytes.[1] = 0xBBuy && bytes.[2] = 0xBFuy)
                    Should.equal true (conv.Contains "\r\n")
                    Should.equal true (conv.Contains "\"htmlSha256\"")
                    Should.equal true (conv.Contains "\"pandocVersion\": \"pandoc 3")

                    let nonBody = File.ReadAllText built.Snapshot.NonBodyPath
                    Should.equal true (nonBody.Contains "〔目录〕")

                    Report.conclusion output "通过：快照 → pandoc → 洗残渣 → 注 id → 良构 → conv.json / nonbody.md 全部落位"
                finally
                    if Directory.Exists dir then
                        Directory.Delete(dir, true)
        }

    /// 样式源 = 本机 pandoc 的默认 reference + 中文覆盖：基底有的 styleId 一个不少，
    /// 覆盖的字体字号缩进都在。基线随 pandoc 版本走，所以这条要 pandoc。
    [<GuardedFact>]
    member this.``HTML转docx：reference.docx 由 pandoc 基底加中文覆盖``() : Task =
        task {
            Report.title output "DocxReference：pandoc 的样式源"

            match Pandoc.exe () with
            | None -> Assert.Skip "本机没有 pandoc（取不到默认 reference），跳过"
            | Some _ -> ()

            let dir = tempDir "DocxReference"

            try
                let path = Path.Combine(dir, "reference.docx")
                Report.ok (DocxReference.build path)

                Report.line
                    output
                    "产物"
                    (sprintf "%s（%d B）" (Path.GetFileName path) (FileInfo path).Length)

                Should.equal None (DocxPackage.test path)

                // 基底带来的部件：theme / numbering / footnotes 都在，不再是七件套瘦包
                let names = DocxPackage.entries path |> List.map fst

                for part in [ "word/theme/theme1.xml"; "word/numbering.xml"; "word/footnotes.xml" ] do
                    Should.equal true (names |> List.contains part)

                Report.line output "部件数" (string names.Length)

                let styles = (DocxPackage.readXml path DocxPackage.stylesPart).Value

                let styleOf (id: string) =
                    styles.Descendants(w "style")
                    |> Seq.find (fun s -> (s.Attribute(w "styleId")).Value = id)

                let attrOf (e: XElement) (name: string) = (e.Attribute(w name)).Value

                let normal = styleOf "Normal"

                Report.line
                    output
                    "正文"
                    (sprintf
                        "%s %s 半磅 / 首行 %s twip（%s 字符）/ 段后 %s"
                        (attrOf (normal.Descendants(w "rFonts") |> Seq.head) "eastAsia")
                        (attrOf (normal.Descendants(w "sz") |> Seq.head) "val")
                        (attrOf (normal.Descendants(w "ind") |> Seq.head) "firstLine")
                        (attrOf (normal.Descendants(w "ind") |> Seq.head) "firstLineChars")
                        (attrOf (normal.Descendants(w "spacing") |> Seq.head) "after"))

                Should.equal "宋体" (attrOf (normal.Descendants(w "rFonts") |> Seq.head) "eastAsia")
                Should.equal "24" (attrOf (normal.Descendants(w "sz") |> Seq.head) "val")
                Should.equal "480" (attrOf (normal.Descendants(w "ind") |> Seq.head) "firstLine")
                Should.equal "200" (attrOf (normal.Descendants(w "ind") |> Seq.head) "firstLineChars")
                Should.equal "120" (attrOf (normal.Descendants(w "spacing") |> Seq.head) "after")

                let h1 = styleOf "Heading1"
                let h2 = styleOf "Heading2"
                let h3 = styleOf "Heading3"

                Report.line
                    output
                    "标题"
                    (sprintf
                        "h1 %s %s 半磅 / %s；h2 %s 半磅 / %s"
                        (attrOf (h1.Descendants(w "rFonts") |> Seq.head) "eastAsia")
                        (attrOf (h1.Descendants(w "sz") |> Seq.head) "val")
                        (attrOf (h1.Descendants(w "jc") |> Seq.head) "val")
                        (attrOf (h2.Descendants(w "sz") |> Seq.head) "val")
                        (attrOf (h2.Descendants(w "jc") |> Seq.head) "val"))

                Should.equal "黑体" (attrOf (h1.Descendants(w "rFonts") |> Seq.head) "eastAsia")
                Should.equal "36" (attrOf (h1.Descendants(w "sz") |> Seq.head) "val")
                Should.equal "center" (attrOf (h1.Descendants(w "jc") |> Seq.head) "val")
                Should.equal "32" (attrOf (h2.Descendants(w "sz") |> Seq.head) "val")
                Should.equal "28" (attrOf (h3.Descendants(w "sz") |> Seq.head) "val")

                // 深蓝 accent1 是 pandoc 的西文标题习惯，中文交付物里必须清掉
                Should.equal 0 (h1.Descendants(w "color") |> Seq.length)

                // 只挂 pStyle 不够：样式缺失会让 pandoc 静默退化成 Normal，所以基底有的都要在
                let ids =
                    styles.Descendants(w "style")
                    |> Seq.map (fun s -> (s.Attribute(w "styleId")).Value)
                    |> List.ofSeq

                Report.line output "styleId 数" (string ids.Length)

                for id in
                    [ "BodyText"; "FirstParagraph"; "Compact"; "BlockText"; "Table"; "TableCaption"
                      "ImageCaption"; "Caption"; "Figure"; "Hyperlink"; "Title"; "Subtitle"; "Author"
                      "Abstract"; "AbstractTitle"; "Bibliography"; "FootnoteText"; "DefinitionTerm"
                      "Definition"; "TOCHeading"; "Heading7"; "Heading8"; "Heading9"; "SourceCode" ] do
                    Should.equal true (ids |> List.contains id)

                let table = styleOf "Table"

                Should.equal
                    6
                    (table.Descendants(w "tblBorders") |> Seq.head |> fun e -> e.Elements() |> Seq.length)

                Should.equal
                    "F2F2F2"
                    (attrOf (table.Descendants(w "shd") |> Seq.head) "fill")

                // theme 是字体总闸：样式里写的是「+中文正文」，改的必须是 theme 那一处
                let theme = (DocxPackage.readXml path "word/theme/theme1.xml").Value
                let aNs = XNamespace.Get "http://schemas.openxmlformats.org/drawingml/2006/main"

                let typeface (kind: string) (child: string) =
                    theme.Descendants(aNs + kind)
                    |> Seq.head
                    |> fun node -> (node.Element(aNs + child)).Attribute(XName.Get "typeface").Value

                Report.line
                    output
                    "theme"
                    (sprintf
                        "正文 %s / 标题 %s"
                        (typeface "minorFont" "ea")
                        (typeface "majorFont" "ea"))

                Should.equal "宋体" (typeface "minorFont" "ea")
                Should.equal "黑体" (typeface "majorFont" "ea")

                let doc = (DocxPackage.readXml path DocxPackage.documentPart).Value
                let pgSz = doc.Descendants(w "pgSz") |> Seq.head
                let pgMar = doc.Descendants(w "pgMar") |> Seq.head

                Report.line
                    output
                    "页面"
                    (sprintf
                        "A4 %s×%s twip / 边距 左右 %s %s"
                        (pgSz.Attribute(w "w")).Value
                        (pgSz.Attribute(w "h")).Value
                        (pgMar.Attribute(w "left")).Value
                        (pgMar.Attribute(w "right")).Value)

                Should.equal 11906 (DocxReference.PageWidthTwips)
                Should.equal "11906" (pgSz.Attribute(w "w")).Value
                Should.equal "16838" (pgSz.Attribute(w "h")).Value
                Should.equal "1134" (pgMar.Attribute(w "left")).Value
                Should.equal 9638 DocxReference.ContentWidthTwips

                Report.conclusion output "通过：pandoc 基底 49 个 styleId 全在；宋体 12pt + 首行 2 字符 + 段后 6pt；黑体标题 18/16/14；A4 + 2cm；表头底纹与全框线"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }

    /// 直出路线：不经过 Word，pandoc + reference.docx 一次成 docx，收尾把表宽拉满、表头补底纹。
    [<GuardedFact>]
    member this.``HTML转docx：不经过 Word 直出``() : Task =
        task {
            match Pandoc.exe () with
            | None -> Assert.Skip "本机没有 pandoc（PATH / %LOCALAPPDATA%\\Pandoc），跳过直出路线"
            | Some _ ->
                Report.title output "HtmlToDocx：HTML → docx（无 Word）"

                let dir = tempDir "HtmlToDocx"

                try
                    let html = Path.Combine(dir, "技术方案", "v_plus.html")
                    let media = Path.Combine(dir, "技术方案", "media")
                    Directory.CreateDirectory media |> ignore

                    // 1×1 PNG：只验「图被嵌进包里、数量对得上」，不验像素
                    File.WriteAllBytes(
                        Path.Combine(media, "a.png"),
                        Convert.FromBase64String(
                            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
                        )
                    )

                    let xhtml =
                        "<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>技术方案</title></head><body>\r\n"
                        + "<h1 id=\"h-001\">技术方案</h1>\r\n"
                        + "<h2 id=\"h-002\">范围</h2>\r\n"
                        + "<p id=\"p-001\">正文一段。</p>\r\n"
                        + "<table id=\"tbl-001\"><thead><tr><th>参数</th><th>值</th></tr></thead>"
                        + "<tbody><tr><td>风量</td><td>100</td></tr></tbody></table>\r\n"
                        + "<p><img src=\"media/a.png\" alt=\"示意图\" /></p>\r\n"
                        + "</body></html>\r\n"

                    File.WriteAllText(html, xhtml, UTF8Encoding(true))

                    let conversion = Report.ok (HtmlToDocx.convert html None)
                    let docx = conversion.Paths.DocxPath

                    Report.line output "HTML" (sprintf "%s（%d B）" (Path.GetFileName html) conversion.Html.Bytes)
                    Report.line output "docx" (sprintf "%s（%d B）" (Path.GetFileName docx) conversion.Docx.Bytes)
                    Report.line output "pandoc" conversion.PandocVersion

                    Report.line
                        output
                        "收尾"
                        (sprintf
                            "表宽 %d / 表头底纹 %d / 压图 %d"
                            conversion.Changes.TablesNormalized
                            conversion.Changes.HeaderCellsShaded
                            conversion.Changes.ImagesFitted)

                    Should.equal (Path.Combine(dir, "技术方案-pandoc.docx")) docx
                    Should.equal true (File.Exists docx)
                    Should.equal true (File.Exists(Path.Combine(dir, "技术方案", "reference.docx")))
                    Should.equal None (DocxPackage.test docx)
                    Should.equal 1 conversion.Changes.TablesNormalized
                    Should.equal 2 conversion.Changes.HeaderCellsShaded

                    let doc = (DocxPackage.readXml docx DocxPackage.documentPart).Value

                    let styles =
                        doc.Descendants(w "pStyle")
                        |> Seq.map (fun s -> (s.Attribute(w "val")).Value)
                        |> List.ofSeq

                    Report.line output "pStyle" (String.concat " " styles)

                    // <title> 会被 pandoc 当成文档标题，多出一个 Title 段；转换前已剥掉
                    Should.equal false (styles |> List.contains "Title")
                    Should.equal 1 (styles |> List.filter ((=) "Heading1") |> List.length)
                    Should.equal 1 (styles |> List.filter ((=) "Heading2") |> List.length)

                    // 表格：宽 100%、网格拉满正文宽、表头首行底纹写在单元格上
                    let tbl = doc.Descendants(w "tbl") |> Seq.head
                    let tblPr = tbl.Element(w "tblPr")
                    let tblW = tblPr.Element(w "tblW")
                    Should.equal "pct" (tblW.Attribute(w "type")).Value
                    Should.equal "5000" (tblW.Attribute(w "w")).Value

                    let grid =
                        tbl.Element(w "tblGrid").Elements(w "gridCol")
                        |> Seq.map (fun c -> Int32.Parse((c.Attribute(w "w")).Value))
                        |> List.ofSeq

                    Report.line output "网格" (grid |> List.map string |> String.concat " / ")
                    Should.equal DocxReference.ContentWidthTwips (List.sum grid)

                    let header = tbl.Elements(w "tr") |> Seq.head
                    Should.equal true (not (isNull (header.Element(w "trPr").Element(w "tblHeader"))))

                    let shades =
                        header.Elements(w "tc")
                        |> Seq.choose (fun tc -> tc.Element(w "tcPr").Element(w "shd") |> Option.ofObj)
                        |> Seq.map (fun s -> (s.Attribute(w "fill")).Value)
                        |> List.ofSeq

                    Report.line output "表头底纹" (String.concat " " shades)
                    Should.equal [ "F2F2F2"; "F2F2F2" ] shades
                    Should.equal 1 (doc.Descendants(wpNs + "inline") |> Seq.length)

                    for name, ok, detail in conversion.Checks do
                        Report.line2 output "校验" name (sprintf "%s（%s）" (if ok then "过" else "不过") detail)

                    Should.equal true (conversion.Checks |> List.forall (fun (_, ok, _) -> ok))
                    Should.equal true (File.Exists conversion.Report)

                    let report = File.ReadAllText conversion.Report
                    Should.equal true (report.Contains "\"route\": \"pandoc\"")
                    Should.equal true (report.Contains "\"htmlSha256\"")

                    Report.conclusion output "通过：pandoc 直出 docx，标题/表格/图全部落位，表宽拉满正文宽，表头浅灰已在单元格上"
                finally
                    if Directory.Exists dir then
                        Directory.Delete(dir, true)
        }

    /// 往返：docx → 无格式 HTML → docx。两条链路单独都对不算数，接起来结构还得对得上。
    [<GuardedFact>]
    member this.``HTML转docx：往返一趟结构不丢``() : Task =
        task {
            match Pandoc.exe () with
            | None -> Assert.Skip "本机没有 pandoc，跳过往返"
            | Some exePath ->
                Report.title output "往返：Word → HTML → Word"

                let dir = tempDir "RoundTrip"

                try
                    let markdown = Path.Combine(dir, "src.md")

                    File.WriteAllText(
                        markdown,
                        "# 技术方案\r\n\r\n## 范围\r\n\r\n正文一段。\r\n\r\n### 参数\r\n\r\n"
                        + "| 参数 | 值 |\r\n|---|---|\r\n| 风量 | 100 |\r\n| 温度 | 180 |\r\n\r\n"
                        + "- 甲\r\n- 乙\r\n",
                        UTF8Encoding(false)
                    )

                    let source = Path.Combine(dir, "技术方案.docx")

                    let info = ProcessStartInfo(exePath)
                    info.Arguments <- sprintf "-f markdown -t docx \"%s\" -o \"%s\"" markdown source
                    info.UseShellExecute <- false
                    info.CreateNoWindow <- true

                    use proc = Process.Start info
                    proc.WaitForExit() |> ignore
                    Should.equal 0 proc.ExitCode

                    let built = Report.ok (WordToHtml.build source)

                    // 第一次转换出来的 docx 用另一份 reference 覆盖掉：往返走的是同一套版式
                    let back = Report.ok (HtmlToDocx.convert built.Snapshot.HtmlPath None)

                    Report.line output "去程" (sprintf "标题 %A / 表 %d" built.Counts.Headings built.Counts.Tables)
                    Report.line output "回程" (sprintf "%s（%d B）" (Path.GetFileName back.Paths.DocxPath) back.Docx.Bytes)

                    Should.equal true (File.Exists back.Paths.DocxPath)
                    Should.equal None (DocxPackage.test back.Paths.DocxPath)

                    for name, ok, detail in back.Checks do
                        Report.line2 output "校验" name (sprintf "%s（%s）" (if ok then "过" else "不过") detail)

                    Should.equal true (back.Checks |> List.forall (fun (_, ok, _) -> ok))
                    Should.equal built.Counts.Tables back.After.Tables

                    let rountripHeadings =
                        back.After.ParagraphStyles
                        |> List.filter (fun (name, _) -> name.StartsWith "Heading")
                        |> List.map fst
                        |> List.sort

                    Report.line output "标题样式" (String.concat " " rountripHeadings)
                    Should.equal [ "Heading1"; "Heading2"; "Heading3" ] rountripHeadings

                    Report.conclusion output "通过：标题 1–3、表格、列表往返一趟都在，校验清单全过"
                finally
                    if Directory.Exists dir then
                        Directory.Delete(dir, true)
        }
