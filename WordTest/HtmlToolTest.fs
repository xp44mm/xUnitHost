/// WordHost.Html 的离线验证（不碰 Word / 不碰客户文件）：
///   · `Toc.strip`：目录域按段落整段删掉，原位只留 `〔目录〕` 占位段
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

    /// 样式源 = 独立方案 PandocZhDocxTemplate 原位冻结的 reference-zh.docx：
    /// xUnitHost 无条件使用该绝对路径，不复制模板、不校验、不调用 pandoc。
    [<GuardedFact>]
    member this.``HTML转docx：reference.docx 原位引用冻结中文模板``() : Task =
        task {
            Report.title output "HtmlToDocx：原位冻结的中文样式源"

            let path = HtmlToDocx.TemplatePath
            Report.line output "原位路径" path

            Report.line
                output
                "模板"
                (sprintf "%s（%d B）" (Path.GetFileName path) (FileInfo path).Length)

            Should.equal None (DocxPackage.test path)

            // 冻结模板自带的部件：theme / numbering / footnotes 都在，不再是七件套瘦包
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

            // 题注：基底是 12pt 斜体正文，中文交付物要宋体五号居中、不斜
            let caption = styleOf "Caption"

            Report.line
                output
                "题注"
                (sprintf
                    "%s %s 半磅 / %s / 斜体 %d"
                    (attrOf (caption.Descendants(w "rFonts") |> Seq.head) "eastAsia")
                    (attrOf (caption.Descendants(w "sz") |> Seq.head) "val")
                    (attrOf (caption.Descendants(w "jc") |> Seq.head) "val")
                    (caption.Descendants(w "i") |> Seq.length))

            Should.equal "宋体" (attrOf (caption.Descendants(w "rFonts") |> Seq.head) "eastAsia")
            Should.equal "21" (attrOf (caption.Descendants(w "sz") |> Seq.head) "val")
            Should.equal "center" (attrOf (caption.Descendants(w "jc") |> Seq.head) "val")
            Should.equal 0 (caption.Descendants(w "i") |> Seq.length)

            Should.equal
                "18"
                (attrOf ((styleOf "FootnoteText").Descendants(w "sz") |> Seq.head) "val")

            // 表头加粗只能落在 firstRow 条件格式里（单元格上没有显式 b）
            Should.equal
                1
                (table.Descendants(w "tblStylePr")
                 |> Seq.filter (fun s -> (attrOf s "type") = "firstRow")
                 |> Seq.head
                 |> fun s -> s.Descendants(w "b") |> Seq.length)

            // docGrid linePitch 会把 1.5 倍行距量化成整数格，正文必须关对齐网格
            Should.equal
                "0"
                (attrOf (normal.Descendants(w "snapToGrid") |> Seq.head) "val")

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

            Should.equal 11906 (HtmlToDocx.PageWidthTwips)
            Should.equal "11906" (pgSz.Attribute(w "w")).Value
            Should.equal "16838" (pgSz.Attribute(w "h")).Value
            Should.equal "1134" (pgMar.Attribute(w "left")).Value
            Should.equal 9638 HtmlToDocx.ContentWidthTwips

            Report.conclusion output "通过：无条件使用原位冻结中文模板；宋体 12pt + 首行 2 字符 + 段后 6pt + 不对齐网格；黑体标题 18/16/14；题注宋体五号居中不斜；脚注 9pt；表头底纹加粗加全框线；A4 + 2cm"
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
                    Should.equal HtmlToDocx.TemplatePath conversion.Paths.ReferencePath
                    Should.equal false (File.Exists(Path.Combine(dir, "技术方案", "reference.docx")))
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
                    Should.equal HtmlToDocx.ContentWidthTwips (List.sum grid)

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


                    Should.equal true (File.Exists conversion.Report)

                    let report = File.ReadAllText conversion.Report
                    Should.equal true (report.Contains "\"route\": \"pandoc\"")
                    Should.equal true (report.Contains "\"htmlSha256\"")

                    Report.conclusion output "通过：pandoc 直出 docx，标题/表格/图全部落位，表宽拉满正文宽，表头浅灰已在单元格上"
                finally
                    if Directory.Exists dir then
                        Directory.Delete(dir, true)
        }
