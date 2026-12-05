/// 业务 Fact：把一份手写的无格式 HTML（气氨制备氨水系统说明）预处理后直出 docx，不经过 Word。
/// 三段固定顺序：
///   ① 预处理 —— 洗残渣 → 补块级 id → 只落一次盘；写盘前备份到 %TEMP%\xUnitHost-系统说明\，复跑应为零变化
///   ② 直出   —— `HtmlToDocx.convert`：`HtmlConversion.prepare` 出剥掉 title/预览样式的副本（WordHost 不碰 HTML）→ pandoc → 表宽/表头/图宽收尾 → html-to-docx.json
///   ③ 核对   —— HTML 每个叶子文本块都在 docx 正文里找得到（空白不计），标题层级与表数对得上
/// 输入路径由环境变量 XUNITHOST_HTML 指定，产出由 XUNITHOST_DOCX 指定（缺省 = 同目录同名 .docx）。
namespace WordTest

open System
open System.IO
open System.Threading.Tasks
open System.Xml.Linq
open Xunit
open FSharp.xUnit
open HtmlHost
open WordHost

type SystemDocxTest(output: ITestOutputHelper) =

    let wNs = XNamespace.Get "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    let w (name: string) = wNs + name

    /// 去掉全部空白再比：pandoc 会重排空白与换行，字符序列才是「内容」本身
    let flat (text: string) =
        String(text |> Seq.filter (fun c -> not (Char.IsWhiteSpace c)) |> Array.ofSeq)

    /// 叶子块级元素：表格单元格、段落、标题、列表项。取「不含其它块级元素」的那些，避免 li 里套 p 时重复计一遍
    let blockNames =
        set [ "p"; "h1"; "h2"; "h3"; "h4"; "h5"; "h6"; "li"; "td"; "th"; "caption"; "dt"; "dd" ]

    let blockTexts (body: XElement) =
        body.Descendants()
        |> Seq.filter (fun e -> blockNames.Contains e.Name.LocalName)
        |> Seq.filter (fun e -> not (e.Descendants() |> Seq.exists (fun d -> blockNames.Contains d.Name.LocalName)))
        |> Seq.map (fun e -> e.Value)
        |> Seq.filter (fun t -> not (String.IsNullOrWhiteSpace t))
        |> List.ofSeq

    /// docx 正文的段落文本（按文档顺序），段落之间用换行隔开
    let docxParagraphs (docxPath: string) =
        let doc = (DocxPackage.readXml docxPath DocxPackage.documentPart).Value

        doc.Descendants(w "p")
        |> Seq.map (fun p -> String.concat "" (p.Descendants(w "t") |> Seq.map (fun t -> t.Value)))
        |> List.ofSeq

    [<GuardedFact>]
    member this.``系统说明：预处理 HTML 后直出 docx``() : Task =
        task {
            Report.title output "气氨制备氨水系统说明：预处理 HTML → pandoc 直出 docx（不经 Word）"

            let html = Environment.GetEnvironmentVariable "XUNITHOST_HTML"

            if String.IsNullOrWhiteSpace html then
                failwith "未设置 XUNITHOST_HTML（要转换的无格式 HTML 绝对路径）"

            Should.equal true (File.Exists html)

            let docxTarget =
                match Environment.GetEnvironmentVariable "XUNITHOST_DOCX" with
                | null
                | "" -> Path.ChangeExtension(html, ".docx")
                | path -> path

            // ── ① 预处理：先备份，再洗残渣、补 id，只落一次盘 ────────────────
            let backupDir = Path.Combine(Path.GetTempPath(), "xUnitHost-系统说明")
            Directory.CreateDirectory backupDir |> ignore

            let backup =
                Path.Combine(backupDir, sprintf "backup-%s.html" (DateTime.Now.ToString "yyyyMMddHHmmss"))

            File.Copy(html, backup, true)
            Report.line output "备份" backup
            Report.line output "输入" (sprintf "%s（%d B）" html (FileInfo(html)).Length)

            let doc, newline = PlainHtmlDoc.load html
            let clean = PlainHtmlClean.clean doc
            let ids = PlainHtmlIds.inject PlainHtmlIds.defaults newline doc
            PlainHtmlDoc.writeFile newline html doc

            Report.line2
                output
                "预处理"
                "洗残渣"
                (sprintf
                    "合计 %d（样式元素 %d / 样式属性 %d / 布局属性 %d / 空段 %d）"
                    clean.Total
                    clean.StyleElements
                    clean.StyleAttributes
                    clean.LayoutAttributes
                    clean.EmptyParagraphs)

            Report.line2 output "预处理" "id/引用" (sprintf "补 id %d 个，head 引用 %d 条，展开空元素 %d 个" ids.AddedIds ids.AddedTools ids.ExpandedEmpty)

            let counts = HtmlCounts.counts html

            Report.line2
                output
                "预处理"
                "结构"
                (sprintf
                    "标题 %d 级 / 段 %d / 列表 %d 项 %d / 表 %d / 图 %d / id %d"
                    counts.Headings.Length
                    counts.Paragraphs
                    counts.Lists
                    counts.Items
                    counts.Tables
                    counts.Images
                    counts.Ids)

            // 复跑一次：洗与注都是幂等的，有变化说明中间有人动过文件
            let again = PlainHtmlClean.cleanFile html
            let _, againIds = PlainHtmlIds.injectFile PlainHtmlIds.defaults html None
            Report.line2 output "预处理" "复跑" (sprintf "残渣 %d，补 id %d" again.Total againIds.AddedIds)

            Should.equal 0 again.Total
            Should.equal 0 againIds.AddedIds
            Should.equal true counts.DuplicateIds.IsEmpty
            Should.equal 7 counts.Tables

            // ── ② 直出：造模板 → pandoc → 收尾 ──────────────────────────────
            match Pandoc.exe () with
            | None -> Assert.Skip "本机没有 pandoc（PATH / %LOCALAPPDATA%\\Pandoc），直出路线需要它"
            | Some _ ->

                // 预处理副本由 HtmlHost 出、落在源 HTML 同目录：WordHost 只收剥掉 title 的 HTML，media/ 按同目录解析
                let prepared = HtmlConversion.prepare html

                let conversion =
                    try
                        Report.ok (HtmlToDocx.convert prepared (Some docxTarget))
                    finally
                        try
                            File.Delete prepared
                        with _ ->
                            ()

                Report.line
                    output
                    "模板"
                    (sprintf "%s（%d B）" Pandoc.TemplatePath (FileInfo(Pandoc.TemplatePath)).Length)

                Report.line
                    output
                    "docx"
                    (sprintf "%s（%d B，%s）"
                        conversion.Paths.DocxPath
                        conversion.Docx.Bytes
                        (conversion.Docx.Sha256.Substring(0, 12)))

                Report.line output "pandoc" conversion.PandocVersion

                Report.line
                    output
                    "收尾"
                    (sprintf
                        "表宽拉满 %d / 表头底纹 %d 格 / 压图 %d"
                        conversion.Changes.TablesNormalized
                        conversion.Changes.HeaderCellsShaded
                        conversion.Changes.ImagesFitted)

                Should.equal 7 conversion.Changes.TablesNormalized
                Should.equal None (DocxPackage.test conversion.Paths.DocxPath)

                // ── ③ 核对：标题层级、表数、逐块内容 ────────────────────────
                let docx = (DocxPackage.readXml conversion.Paths.DocxPath DocxPackage.documentPart).Value

                let styles =
                    docx.Descendants(w "pStyle")
                    |> Seq.map (fun s -> (s.Attribute(w "val")).Value)
                    |> Seq.countBy id
                    |> Seq.sortBy fst
                    |> List.ofSeq

                Report.line output "pStyle" (styles |> List.map (fun (s, n) -> sprintf "%s×%d" s n) |> String.concat " ")

                let styleOf name =
                    styles |> List.tryFind (fun (s, _) -> s = name) |> Option.map snd |> Option.defaultValue 0

                Report.line
                    output
                    "表"
                    (sprintf "%d 张（网格合计 %d twip × 表数）" (docx.Descendants(w "tbl") |> Seq.length) HtmlToDocx.ContentWidthTwips)

                Should.equal 0 (styleOf "Title")
                Should.equal 1 (styleOf "Heading1")
                Should.equal 7 (styleOf "Heading2")
                Should.equal 18 (styleOf "Heading3")
                Should.equal 7 (docx.Descendants(w "tbl") |> Seq.length)

                // HTML 带 XHTML 默认命名空间，元素只能按 LocalName 认
                let body =
                    doc.Descendants()
                    |> Seq.tryFind (fun e -> e.Name.LocalName = "body")
                    |> Option.defaultWith (fun () -> failwith "HTML 里没有 body")
                let htmlBlocks = blockTexts body
                let docxFlat = flat (String.concat "" (docxParagraphs conversion.Paths.DocxPath))
                let missing = htmlBlocks |> List.filter (fun t -> not (docxFlat.Contains(flat t)))

                let htmlChars = flat (String.concat "" htmlBlocks)

                Report.line2
                    output
                    "内容"
                    "块/字符"
                    (sprintf "HTML %d 块 / %d 字；docx %d 字（空白不计）" htmlBlocks.Length htmlChars.Length docxFlat.Length)

                Report.line2 output "内容" "缺失" (sprintf "%d 块" missing.Length)

                for t in missing |> List.truncate 5 do
                    Report.line2 output "缺失" "摘录" (t.Substring(0, min 40 t.Length))

                Should.equal 0 missing.Length
                Should.equal true (docxFlat.Contains(flat "上述设定已批准，按此执行"))
                Should.equal true (docxFlat.Contains(flat "液位设定见下表"))

                Report.conclusion
                    output
                    (sprintf "通过：HTML 预处理已定稿且复跑零变化，pandoc 直出 %d 表 %d 块全落位，正文逐块核对无缺失"
                        (docx.Descendants(w "tbl") |> Seq.length)
                        htmlBlocks.Length)
        }
