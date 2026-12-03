namespace HtmlHost

open System
open System.Collections.Generic
open System.Xml.Linq

/// 无格式 HTML 的残渣清洗（DOM 级，不做正则替换）：删 style/colgroup/title-block 外壳，
/// 剥属性（style/class/表格布局属性），拆 mark/div 保留文字，删空 span 与空段落。
///
/// 契约（与 HtmlTest/docx-to-html.md 3.2 一致）：
/// - 只动「格式」，不动「结构」；`<strong>` / `<em>` / 非空 `<span>` / `blockquote` / `pre` 一律保留。
/// - **空 `<tr></tr>` 不许删**：带 rowspan 的表里，vMerge 续行就是一个没有单元格的空行；
///   删掉它 rowspan 会吃掉下一行，整表右移一格。
/// - 幂等：重复跑，第二次的计数全为 0。
[<RequireQualifiedAccess>]
module PlainHtmlClean =

    /// 各类残渣的清除计数；全 0 表示输入已是干净文档。
    type Stats =
        { StyleElements: int
          StyleAttributes: int
          LayoutAttributes: int
          ColElements: int
          TitleBlockHeaders: int
          EmptySpans: int
          UnwrappedDivs: int
          UnwrappedMarks: int
          ImageAltDropped: int
          HeadingEdgeBreaks: int
          EmptyParagraphs: int }

        /// 清除总数；断言「残渣为 0」用这个。
        member this.Total =
            this.StyleElements
            + this.StyleAttributes
            + this.LayoutAttributes
            + this.ColElements
            + this.TitleBlockHeaders
            + this.EmptySpans
            + this.UnwrappedDivs
            + this.UnwrappedMarks
            + this.ImageAltDropped
            + this.HeadingEdgeBreaks
            + this.EmptyParagraphs

    let private localName (e: XElement) = e.Name.LocalName.ToLowerInvariant()

    /// 表格布局属性：都在 style 之外单独出现时才需要删。
    let private layoutAttributes =
        set [ "width"; "border"; "align"; "valign"; "bgcolor" ]

    let private headings =
        set [ "h1"; "h2"; "h3"; "h4"; "h5"; "h6" ]

    /// 删掉节点后常留下两段相邻的纯空白文本（各自带一个换行），会多出空行；
    /// 相邻两段纯空白只留前一段（前一段通常带着下一块的缩进）。
    let private mergeWhitespace (parent: XElement) =
        let mutable previousIsBlankText = false

        for node in parent.Nodes() |> List.ofSeq do
            match node with
            | :? XText as t when t.Value.Trim() = "" ->
                if previousIsBlankText then
                    t.Remove()
                else
                    previousIsBlankText <- true
            | _ -> previousIsBlankText <- false

    let private drop (e: XElement) =
        let parent = e.Parent
        e.Remove()

        if not (isNull parent) then
            mergeWhitespace parent

    /// 拆标签保内容：子节点按序挪到它前面，再删它自己（LINQ to XML 没有 tail，文字是独立节点）。
    let private unwrap (e: XElement) =
        match e.Parent with
        | null -> ()
        | parent ->
            for node in e.Nodes() |> List.ofSeq do
                node.Remove()
                e.AddBeforeSelf node

            e.Remove()
            mergeWhitespace parent

    let private textOf (e: XElement) = e.Value.Trim()

    /// 空容器：没有子元素、文字为空。`<span></span>` 解析后可能带一个空文本节点，
    /// 所以不能只认 `IsEmpty`。
    let private isBlankContainer (e: XElement) =
        not (e.HasElements) && textOf e = ""

    /// 标题首尾的空白文本节点（`<h1><strong>2. 技术方案</strong> </h1>` 那个尾空格）剪掉。
    let private trimHeadingEdges (h: XElement) =
        match h.FirstNode with
        | :? XText as t when t.Value.Trim() = "" -> t.Remove()
        | :? XText as t -> t.Value <- t.Value.TrimStart()
        | _ -> ()

        match h.LastNode with
        | :? XText as t ->
            let value = t.Value.TrimEnd()

            if value = "" then t.Remove() else t.Value <- value
        | _ -> ()

    /// 图片 alt 若是 Word 的临时路径（`D:\…\temp\….jpg`），属残渣；正常替代文字保留。
    let private looksLikePath (value: string) =
        value.Contains "\\" || value.Contains "/" || value.Contains ":/" || value.Contains ":\\"

    /// 原地清洗；返回各类计数。
    let clean (doc: XDocument) =
        let mutable stats =
            { StyleElements = 0
              StyleAttributes = 0
              LayoutAttributes = 0
              ColElements = 0
              TitleBlockHeaders = 0
              EmptySpans = 0
              UnwrappedDivs = 0
              UnwrappedMarks = 0
              ImageAltDropped = 0
              HeadingEdgeBreaks = 0
              EmptyParagraphs = 0 }

        let snapshot = doc.Descendants() |> List.ofSeq

        // 1. <style> 整块删
        for e in snapshot do
            if localName e = "style" then
                drop e
                stats <- { stats with StyleElements = stats.StyleElements + 1 }

        // 2. <header id="title-block-header"> 外壳拆掉，里面的 h1 留着
        for e in snapshot do
            if localName e = "header" then
                let id = e.Attribute(XName.Get "id")

                if not (isNull id) && id.Value = "title-block-header" then
                    unwrap e
                    stats <- { stats with TitleBlockHeaders = stats.TitleBlockHeaders + 1 }

        // 3. colgroup / col 删（列宽属格式）
        for e in snapshot do
            if localName e = "colgroup" || localName e = "col" then
                drop e
                stats <- { stats with ColElements = stats.ColElements + 1 }

        // 4. 属性层清洗
        for e in snapshot do
            let name = localName e

            for a in e.Attributes() |> List.ofSeq do
                let key = a.Name.LocalName.ToLowerInvariant()

                if key = "style" || key = "class" then
                    a.Remove()
                    stats <- { stats with StyleAttributes = stats.StyleAttributes + 1 }
                elif layoutAttributes.Contains key
                     && (name = "table" || name = "th" || name = "td" || name = "tr") then
                    a.Remove()
                    stats <- { stats with LayoutAttributes = stats.LayoutAttributes + 1 }
                elif name = "a" && key <> "href" && key <> "id" then
                    a.Remove()
                    stats <- { stats with StyleAttributes = stats.StyleAttributes + 1 }
                elif name = "img" && key = "alt" && looksLikePath a.Value then
                    a.Remove()
                    stats <- { stats with ImageAltDropped = stats.ImageAltDropped + 1 }

        // 5. 空 span 删；div / mark 拆（mark 是 Word 突出显示，属格式）
        for e in snapshot do
            match localName e with
            | "span" when isBlankContainer e ->
                drop e
                stats <- { stats with EmptySpans = stats.EmptySpans + 1 }
            | "div" ->
                unwrap e
                stats <- { stats with UnwrappedDivs = stats.UnwrappedDivs + 1 }
            | "mark" ->
                unwrap e
                stats <- { stats with UnwrappedMarks = stats.UnwrappedMarks + 1 }
            | _ -> ()

        // 6. 标题首尾的 <br />（段落边界残留）；删元素不影响其后的文字节点
        for e in snapshot do
            if headings.Contains(localName e) then
                let mutable go = true

                while go do
                    match e.Elements() |> Seq.tryHead with
                    | Some first when localName first = "br" ->
                        drop first
                        stats <- { stats with HeadingEdgeBreaks = stats.HeadingEdgeBreaks + 1 }
                    | _ -> go <- false

                let mutable back = true

                while back do
                    match e.Elements() |> Seq.tryLast with
                    | Some last when localName last = "br" ->
                        drop last
                        stats <- { stats with HeadingEdgeBreaks = stats.HeadingEdgeBreaks + 1 }
                    | _ -> back <- false

                trimHeadingEdges e

        // 7. 空段落剔除（只含空白或 <br />）；含图片/表格的段落是内容，留着
        for e in snapshot do
            if localName e = "p" then
                let hasObject =
                    e.Descendants()
                    |> Seq.exists (fun d -> localName d = "img" || localName d = "table")

                if not hasObject && textOf e = "" then
                    drop e
                    stats <- { stats with EmptyParagraphs = stats.EmptyParagraphs + 1 }

        stats

    /// 文件版入口：读 → 清洗 → 原地写回；返回计数。
    let cleanFile (path: string) =
        let doc, newline = PlainHtmlDoc.load path
        let stats = clean doc
        PlainHtmlDoc.writeFile newline path doc
        stats
