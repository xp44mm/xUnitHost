namespace HtmlHost

open System.Text.RegularExpressions
open System.Xml.Linq

/// 只读 HTML，不写回：结构计数（标题序列、段落/列表/表/图/链接数、id 唯一性），替代肉眼核对。
/// 调用：counts htmlPath。
[<RequireQualifiedAccess>]
module HtmlCounts =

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

    let private numberedId = Regex(@"^(h|p|ul|ol|li|tbl|bq|pre|fig)-\d+$", RegexOptions.CultureInvariant)

    let private localName (e: XElement) = e.Name.LocalName.ToLowerInvariant()

    /// 读 HTML 做结构计数：标题层级序列、列表/表格/图片/链接数、id 唯一性。
    let counts (htmlPath: string) : Counts =
        let doc, _ = PlainHtmlDoc.load htmlPath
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
