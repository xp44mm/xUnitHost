namespace HtmlHost

/// 只读 HTML，不写回：结构计数（标题序列、段落/列表/表/图/链接数、id 唯一性）。
/// 调用：counts htmlPath → Counts。
[<RequireQualifiedAccess>]
module HtmlCounts =

    /// 结构计数：验「结构对得上」用数字，不靠肉眼。
    type Counts =
        {
            Headings: string list
            Paragraphs: int
            Lists: int
            Items: int
            Tables: int
            Images: int
            Links: int
            Ids: int
            DuplicateIds: string list
            /// pandoc 自带的文字派生 id（非 `h-00N` 这类注入 id）
            PandocIds: int
        }

    /// 读 HTML 做结构计数：标题层级序列、列表/表格/图片/链接数、id 唯一性。
    val counts: htmlPath: string -> Counts
