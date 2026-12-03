/// 用途：DOCX ↔ 无格式 HTML 转换与 DOCX XML 操作，含目录、外部转换器、样式清洗与参考文档。
/// 调用：WordToHtml 侧走 Word；HtmlToDocx 侧可直出；Pandoc 为外部转换入口。

namespace WordHost

/// 用途：docx 按 zip 包做内存改写与原子替换：保留条目顺序与时间戳，先写 .tmp 自检通过才替换；备份落 %TEMP%。
/// 范围：不操作 HTML，只处理 docx zip 包。
/// 调用：edit path parts；backup path stage。
[<RequireQualifiedAccess>]
module DocxPackage =

    val documentPart: string

    val stylesPart: string

    val settingsPart: string

    val entries: path: string -> (string * byte array) list

    val readPart: path: string -> part: string -> byte array option

    val parseXml: bytes: byte array -> System.Xml.Linq.XDocument

    val readXml: path: string -> part: string -> System.Xml.Linq.XDocument option

    val serialize: original: byte array -> doc: System.Xml.Linq.XDocument -> byte array

    val test: path: string -> string option

    val edit:
        path: string -> edits: (string * (System.Xml.Linq.XDocument -> bool)) list -> Result<string list, string>

    val backup: path: string -> stage: string -> string

    val create: path: string -> parts: (string * byte array) list -> Result<string list, string>

/// 范围：不直接读写 HTML；操作 pandoc-input.docx 的 TOC 域。
/// 用途：删 TOC 域并在原位留〔目录〕占位段；返回删除段数，无目录域返回 0。
/// 调用：strip snapshotPath；写回时按占位段删掉并在 Word 里重建目录。
[<RequireQualifiedAccess>]
module Toc =

    val placeholder: string

    /// HTML 链路预处理：输入 docx 快照，输出删除段数（无目录域返回 0）。
    val strip: snapshotPath: string -> int

/// 用途：固定 pandoc 参数与执行：docx → html 用 -s --wrap=none --track-changes=accept --extract-media=.；工作目录 = HTML 文件夹。
/// 调用：run workDir input output；
/// 直出用 convertToDocx workDir input output reference；reference 由 HtmlToDocx 原位引用冻结模板。
[<RequireQualifiedAccess>]
module Pandoc =

    val exe: unit -> string option

    /// 【HTML 操作】docx → html 固定参数。
    val args: input: string -> output: string -> string list

    /// 【HTML 操作】执行 docx → html。
    val run: workDir: string -> input: string -> output: string -> Result<string, string>

    /// 【HTML 操作】html → docx 固定参数。
    val docxArgs: input: string -> output: string -> reference: string -> string list

    /// 【HTML 操作】执行 html → docx。
    val convertToDocx:
        workDir: string -> input: string -> output: string -> reference: string -> Result<string, string>

    /// 不操作 HTML：取 pandoc 版本。
    val version: unit -> string option

/// 用途：Word → 无格式 HTML 整条链路：建快照 → 删 TOC → pandoc → 洗残渣 → 注 id → 校验 → conv.json / nonbody.md。
/// 调用：build docPath；.doc 直接报错，先走 DocUpgrade.convert。
[<RequireQualifiedAccess>]
module WordToHtml =

    type Snapshot =
        {
            DocPath: string
            HtmlDir: string
            InputPath: string
            HtmlPath: string
            MediaDir: string
            ConvJsonPath: string
            NonBodyPath: string
        }

    type Fingerprint =
        {
            Path: string
            MtimeUtc: string
            Sha256: string
            Bytes: int64
        }

    type Build =
        {
            Snapshot: Snapshot
            TocParagraphs: int
            Clean: HtmlHost.PlainHtmlClean.Stats
            Ids: HtmlHost.PlainHtmlIds.Stats
            Doc: Fingerprint
            Input: Fingerprint
            Html: Fingerprint
            PandocVersion: string
            Stderr: string
        }

    /// 【通用】由 doc 路径推 HTML 文件夹路径。调用：folderOf docPath。
    val folderOf: docPath: string -> string

    /// 用途：HTML 文件夹路径与产物路径清单。调用：snapshotOf docPath。
    /// 【HTML 操作】给出 HTML 文件夹与产物路径。
    val snapshotOf: docPath: string -> Snapshot

    /// 用途：建 HTML 文件夹 + pandoc-input.docx 快照，源文件不动。调用：prepare docPath。
    /// 【HTML 操作】建 HTML 文件夹与 pandoc 输入快照。
    val prepare: docPath: string -> Snapshot

    /// 用途：路径的 mtime / SHA256 / 字节数指纹，供复用前核对。调用：fingerprint path。
    /// 【通用】HTML / docx 路径指纹，不专属于 HTML。
    val fingerprint: path: string -> Fingerprint

    /// 用途：整条链路一次跑完并落 v_plus.html / conv.json / nonbody.md（不记结构计数，需要时调 HtmlHost.HtmlCounts）。
    /// 调用示例：
    ///   match WordToHtml.build @"C:\…\技术方案.docx" with
    ///   | Ok built -> built.Clean.Total; built.Snapshot.HtmlPath
    ///   | Error message -> ()
    /// 【HTML 操作】生成 v_plus.html 的整条链路。
    val build: docPath: string -> Result<Build, string>

/// 用途：HTML 直出 docx，不经过 Word。
/// 调用：convert htmlPath None（默认 <HTML 文件夹名>-pandoc.docx）或 Some target；转前剥 <title> 用临时副本，原文件不动。
[<RequireQualifiedAccess>]
module HtmlToDocx =

    /// 版式常量：供页面尺寸、表格宽度与图片尺寸收尾使用。
    val PageWidthTwips: int
    val PageHeightTwips: int
    val MarginTwips: int
    val ContentWidthTwips: int
    val EmuPerTwip: int64

    /// 冻结模板的绝对路径：无条件使用 PandocZhDocxTemplate 的生成结果。
    val TemplatePath: string

    type Paths =
        {
            HtmlPath: string
            DocxPath: string
            ReferencePath: string
            ReportPath: string
        }

    /// 用途：产物路径（默认 <HTML 文件夹名>-pandoc.docx）。调用：pathsOf htmlPath None。
    /// 【HTML 操作】由 HTML 路径推产物路径。
    val pathsOf: htmlPath: string -> docxPath: string option -> Paths

    type Changes =
        {
            TablesNormalized: int
            HeaderCellsShaded: int
            ImagesFitted: int
        }

    /// 用途：转换登记。
    type Conversion =
        {
            Paths: Paths
            Html: WordToHtml.Fingerprint
            Docx: WordToHtml.Fingerprint
            PandocVersion: string
            Stderr: string
            Changes: Changes
            Report: string
        }

    /// 用途：原位引用冻结 reference → pandoc 直出 → 表宽拉满 / 表头 F2F2F2 / 超宽图压回 → html-to-docx.json。
    /// 调用示例：
    ///   let result = HtmlToDocx.convert @"…\技术方案\v_plus.html" None
    ///   match result with Ok c -> c.Paths.DocxPath | Error message -> ()
    /// 【HTML 操作】读 HTML，pandoc 直出 docx。
    val convert: htmlPath: string -> docxPath: string option -> Result<Conversion, string>
