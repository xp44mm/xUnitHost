namespace HtmlHost

/// 用途：无格式 HTML 残渣清洗（去 style/布局属性、保留 class、拆 mark/div、删空段）并给出统计。
/// 调用：PlainHtmlClean.clean options doc；文件版 cleanFile options path。
/// pandoc 出 HTML 后的清洗入口；不在 Html.fs 内，由调用方在 pandoc 之后调用。
[<RequireQualifiedAccess>]
module PlainHtmlClean =

    /// 用途：残渣统计；Total = 0 即「残渣清零」。
    type Stats =
        {
            StyleElements: int
            StyleAttributes: int
            LayoutAttributes: int
            ColElements: int
            TitleBlockHeaders: int
            EmptySpans: int
            UnwrappedDivs: int
            UnwrappedMarks: int
            ImageAltDropped: int
            HeadingEdgeBreaks: int
            EmptyParagraphs: int
        }

        member Total: int

    /// 用途：按无格式契约清洗 DOM：删 <style>/<colgroup>/title-block-header 外壳与 style、width/border/align/valign/bgcolor 属性（class 保留）；空 span 删、非空保留；拆 mark 留字；删 Word 临时图片 alt；保留空 tr（vMerge 续行）。
    /// 调用：clean doc；与注 id 共用同一份 DOM，避免多次落盘。写回 UTF-8 BOM + CRLF。
    /// 示例：let stats = PlainHtmlClean.clean doc
    val clean: doc: System.Xml.Linq.XDocument -> Stats

    /// 用途：文件版清洗；幂等，重复跑不再变化。
    /// 调用：cleanFile path。
    val cleanFile: path: string -> Stats
