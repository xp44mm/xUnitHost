
namespace WordHost

/// 包装docx/html互相转换的 pandoc 命令行工具。
[<RequireQualifiedAccess>]
module Pandoc =

    /// 冻结中文模板的绝对路径；HTML 转 docx 时固定作为 `--reference-doc`。
    val TemplatePath: string

    /// 可用的 pandoc 可执行文件路径；本机没有 pandoc 时为空。
    val exe: unit -> string option

    /// 从 docx 产出 html：成功值为 pandoc 标准错误里的非致命提示（如 zh-CN 翻译警告），失败值为找不到 pandoc 或退出码非零的原因。
    val fromDocxToHtml: workDir: string -> docxPath: string -> htmlPath: string -> Result<string, string>

    /// 从 html 产出 docx：成功值为 pandoc 标准错误里的非致命提示，失败值为找不到 pandoc 或退出码非零的原因。
    /// 工作目录传 HTML 文件夹：`media/` 里的相对路径是相对于工作目录的。
    val fromHtmlToDocx: workDir: string -> htmlPath: string -> docxPath: string -> Result<string, string>

    /// pandoc 的版本号；取不到时为空。
    val version: unit -> string option
