namespace WordHost

open System
open System.Diagnostics
open System.IO
open System.Text

open FSharp.Idioms

///   · `Pandoc`       找 pandoc、固定的参数表、按工作目录跑
/// pandoc：可执行位置、固定参数、按工作目录跑。
/// 一律 `media/` + 相对路径（`--extract-media=.`），不用 `--embed-resources` / `--self-contained`。
[<RequireQualifiedAccess>]
module Pandoc =

    /// 冻结中文模板路径：无条件使用独立方案 PandocZhDocxTemplate 的生成结果。
    let TemplatePath = @"C:\Application Data\GitHub\xp44mm\PandocZhDocxTemplate\output\reference-zh.docx"

    /// pandoc 位置：PATH → `%LOCALAPPDATA%\Pandoc` → `%ProgramFiles%\Pandoc`。
    let exe () : string option =
        let pathDirs =
            match Environment.GetEnvironmentVariable "PATH" with
            | null -> []
            | value -> value.Split(Path.PathSeparator) |> Array.toList

        let candidates =
            (pathDirs
             |> List.filter (fun d -> not (String.IsNullOrWhiteSpace d))
             |> List.map (fun d -> Path.Combine(d.Trim(), "pandoc.exe")))
            @ [ Path.Combine(
                    Environment.GetFolderPath Environment.SpecialFolder.LocalApplicationData,
                    @"Pandoc\pandoc.exe"
                )
                Path.Combine(
                    Environment.GetFolderPath Environment.SpecialFolder.ProgramFiles,
                    @"Pandoc\pandoc.exe"
                ) ]

        candidates |> List.tryFind (fun p -> File.Exists p)

    let private runRaw (workDir: string) (arguments: string) : Result<string, string> =
        match exe () with
        | None ->
            Error "找不到 pandoc：PATH 与 %LOCALAPPDATA%\\Pandoc、%ProgramFiles%\\Pandoc 都没有 pandoc.exe"
        | Some exePath ->
            let info = ProcessStartInfo(exePath)
            info.Arguments <- arguments
            info.WorkingDirectory <- workDir
            info.UseShellExecute <- false
            info.RedirectStandardOutput <- true
            info.RedirectStandardError <- true
            info.CreateNoWindow <- true
            info.StandardOutputEncoding <- UTF8Encoding(false)
            info.StandardErrorEncoding <- UTF8Encoding(false)

            use proc = Process.Start info
            let stdout = proc.StandardOutput.ReadToEndAsync()
            let stderr = proc.StandardError.ReadToEndAsync()
            proc.WaitForExit()
            let error = stderr.Result.Trim()

            if proc.ExitCode <> 0 then
                Error(sprintf "pandoc 退出码 %d：%s" proc.ExitCode error)
            else
                ignore stdout.Result
                Ok error

    /// 固定参数：`-s` 补 head、`--wrap=none` 不折行、`--track-changes=accept` 按接受全部修订、
    /// `--extract-media=.` 把图落到工作目录的 `media/`（写 `=media` 会多一层）、`--mathml` 让公式输出为 MathML，无需脚本。
    /// 在工作目录里跑一次转换；返回 Ok 时 stderr 里的非致命提示（如 zh-CN 翻译警告）。
    let fromDocxToHtml (workDir: string) (docxPath: string) (htmlPath: string) : Result<string, string> =
        [ docxPath
          "-f"
          "docx"
          "-t"
          "html"
          "-s"
          "--wrap=none"
          "--track-changes=accept"
          "--metadata"
          "lang=zh-CN"
          "--extract-media=."
          "--mathml"
          "-o"
          htmlPath ]
        |> List.map JsonString.quote
        |> String.concat " "
        |> runRaw workDir

    /// HTML → docx 的固定参数：`--reference-doc` 必给——不给就是 pandoc 内置样式，
    /// 宋体/黑体/A4 全丢（CSS 一个字节都不会带过来）。docx 输出把图直接嵌进包里，不用 `--extract-media`。
    let fromHtmlToDocx (workDir: string) (htmlPath: string) (docxPath: string) : Result<string, string> =
        [ htmlPath
          "-f"
          "html"
          "-t"
          "docx"
          "--reference-doc"
          TemplatePath
          "--metadata"
          "lang=zh-CN"
          "-o"
          docxPath ]
        |> List.map JsonString.quote
        |> String.concat " "
        |> runRaw workDir

    /// 版本原文（`pandoc --version` 首行）：登记进 conv.json，重跑对照用。取不到给 None。
    let version () : string option =
        match exe () with
        | None -> None
        | Some exePath ->
            try
                let info = ProcessStartInfo(exePath, "--version")
                info.UseShellExecute <- false
                info.RedirectStandardOutput <- true
                info.CreateNoWindow <- true
                info.StandardOutputEncoding <- UTF8Encoding(false)

                use proc = Process.Start info
                let text = proc.StandardOutput.ReadToEnd()

                if proc.WaitForExit 20000 && proc.ExitCode = 0 then
                    match text.Replace("\r\n", "\n").Split('\n') with
                    | lines when lines.Length > 0 && lines.[0].Trim() <> "" -> Some(lines.[0].Trim())
                    | _ -> None
                else
                    None
            with _ ->
                None
