
namespace WordHost

/// HTML 经过pandoc转换成docx
/// 调用：convert preparedHtml None（默认 <HTML 文件夹名>-pandoc.docx）或 Some target；
/// htmlPath 必须是已预处理的 HTML（`HtmlHost.HtmlConversion.prepare` 的产物：剥掉 title 与预览样式链接，
/// 与源 HTML 同目录，pandoc 就按该目录解析 `media/`）。本模块不碰 HTML、不依赖 HtmlHost。
/// 分步：runPandoc 出 docx 草稿，再按需跑 normalizeTables / shadeHeaders / fitImages 三个 docx 原位映射。
[<RequireQualifiedAccess>]
module HtmlToDocx =

    /// 版式宽度：A4 页宽（twip）。
    val PageWidthTwips: int

    /// 版式高度：A4 页高（twip）。
    val PageHeightTwips: int

    /// 版式边距：左右各一侧的边距（twip）。
    val MarginTwips: int

    /// 版式宽度：正文可用宽度（twip）。
    val ContentWidthTwips: int

    /// 版式换算：每 twip 对应的 EMU（图片尺寸用）。
    val EmuPerTwip: int64

    /// 直出 docx 用到的三条路径：HTML、docx、转换登记。
    type Paths =
        {
            HtmlPath: string
            DocxPath: string
            ReportPath: string
        }

    /// HTML 路径对应的产物路径；不给目标时 docx 用默认名。
    val pathsOf: htmlPath: string -> docxPath: string option -> Paths

    /// 直出后的收尾改动量：表宽、表头底纹、超宽图。
    type Changes =
        {
            TablesNormalized: int
            HeaderCellsShaded: int
            ImagesFitted: int
        }

    /// 一次直出的登记：路径、HTML 与 docx 指纹、pandoc 版本与错误输出、收尾改动量、登记文件路径。
    type Conversion =
        {
            Paths: Paths
            Html: Fingerprint
            Docx: Fingerprint
            PandocVersion: string
            Stderr: string
            Changes: Changes
            Report: string
        }

    /// pandoc 执行：把已经预处理过的 HTML 转成 docx 草稿，不做表宽/底纹/图宽收尾。
    /// htmlPath 传 `HtmlHost.HtmlConversion.prepare` 的产物（剥掉 `<title>` 与预览样式链接，与源 HTML 同目录）；
    /// 工作目录取它所在目录，`media/` 相对路径按那里解析。
    /// 成功值为 pandoc 标准错误里的非致命提示；失败值为找不到 HTML、找不到 pandoc 或退出码非零的原因。
    val runPandoc: htmlPath: string -> docxPath: string -> Result<string, string>

    /// docx 原位映射：表宽 100%、表格布局 fixed、网格等比拉到正文宽；返回拉过的表数。
    /// 正文宽从产物自己的 sectPr 读，换 reference 页宽不用改调用处。
    val normalizeTables: docxPath: string -> Result<int, string>

    /// docx 原位映射：表头行（`tblHeader`）逐格写 `F2F2F2` 底纹，已有 shd 的不覆盖；返回上底纹的单元格数。
    val shadeHeaders: docxPath: string -> Result<int, string>

    /// docx 原位映射：超正文宽的图按比例压回，`wp:extent` 与图内 `a:ext` 同改；返回压过的图数。
    val fitImages: docxPath: string -> Result<int, string>

    /// 把 HTML 直出成 docx（runPandoc + 三个原位映射 + 登记），返回转换登记或错误信息。
    /// htmlPath 必须是已预处理的 HTML，本模块不做预处理。
    val convert: htmlPath: string -> docxPath: string option -> Result<Conversion, string>
