namespace WordHost

open System.Diagnostics
open System.IO

type WordToHtmlPreprocessor =
    {
        DocxPath: string
        FolderOfHtml: string
        HtmlPath: string
        MediaDir: string
    }

    /// 由 docx 路径生成准备阶段路径清单。
    static member ofPath(docxPath: string) : WordToHtmlPreprocessor =
        let full = Path.GetFullPath docxPath
        let dir =
            Path.Combine(Path.GetDirectoryName full, Path.GetFileNameWithoutExtension full)

        {
            DocxPath = full
            FolderOfHtml = dir
            HtmlPath = Path.Combine(dir, "v_plus.html")
            MediaDir = Path.Combine(dir, "media")
        }

    /// 原文件不动，在临时文件复制一个原件副本。
    member this.GetTempDocxPath() : string =
        let tempPath =
            Path.Combine(Path.GetTempPath(), "xUnitHost-docx2html")
        let filename =
            let a = Path.GetFileNameWithoutExtension this.DocxPath
            let b = Process.GetCurrentProcess().Id
            sprintf "%s.%d.docx" a b
        Path.Combine(tempPath, filename)

    /// 建HTML文件夹、复制临时副本
    member snapshot.prepare() =
        let full = snapshot.DocxPath
        Directory.CreateDirectory snapshot.FolderOfHtml
        |> ignore
        let inputPath = snapshot.GetTempDocxPath()
        let inputTempDir = Path.GetDirectoryName(inputPath)
        Directory.CreateDirectory inputTempDir
        |> ignore
        File.Copy(full, inputPath, true)
