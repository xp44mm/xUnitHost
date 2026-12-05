namespace HtmlHost

/// 用途：给无格式 HTML 补块级 id、注入 head 工具引用。
/// 调用：inject options doc 得文档与统计；injectFile 走文件。
/// pandoc 出 HTML 后的注 id 入口；不在 Html.fs 内，由调用方在 pandoc 之后调用。
[<RequireQualifiedAccess>]
module PlainHtmlIds =

    /// 用途：补 id 的开关记录。
    /// 调用：{ PlainHtmlIds.defaults with IncludeLi = false; Width = 4; InjectTools = false }.
    type Options =
        {

            Width: int

            IncludeLi: bool

            InjectTools: bool
        }

    /// 用途：注入统计：AddedIds / AddedTools / ExpandedEmpty。
    type Stats =
        {
            AddedIds: int
            AddedTools: int

            ExpandedEmpty: int
        }

    /// 用途：默认补 li、序号宽 3、写 word.css 预览引用。
    /// 调用：原样用，或记录副本改字段。
    val defaults: Options

    /// 用途：给缺 id 的块补号（已有 id 原样不动、可续号），写 head 工具引用；展开非 void 空元素，避免 text/html 下 <script/> 吞掉 body。
    /// 调用：inject options newline doc；pandoc 产出即良构，XDocument.Parse 兜底。Stats.ExpandedEmpty 记展开数，重跑应为 0。
    /// 已有 id（含 pandoc 按标题文字派生的 id）默认保留；统一重排前先确认正文无交叉引用。
    val inject: options: Options -> newline: string -> doc: System.Xml.Linq.XDocument -> Stats

    /// 用途：文件版注 id。
    /// 调用：injectFile options path None 原地改；给输出路径则留中间态。
    val injectFile: options: Options -> inputPath: string -> outputPath: string option -> string * Stats
