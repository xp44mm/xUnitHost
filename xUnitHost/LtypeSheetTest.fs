/// 用 ISO 公制模板新建一张图，把 acadiso.lin 里的**全部线型**加载并逐条画出来，另存成品。
///
/// 判据（照「转一份、读回比一份」的口径）：
///   ① 源文件里的线型名（本进程自己数 .lin、独立于 LISP 那份解析）必须全部出现在 LTYPE 表；
///   ② 画出来的 LINE 条数 = 线型条数，每条 LINE 的组码 6 就是对应线型名；
///   ③ 成品是一个真 DWG（文件头 AC1032 = 2020 格式），并用 DWG 探针从磁盘读回核对。
///
/// 跑法：
///   xUnitHost.exe -method "*acadiso 线型*" -noColor -showLiveOutput
/// 可覆盖：XUNITHOST_LTYPE_OUT（成品全名）、XUNITHOST_LTYPE_TEMPLATE、XUNITHOST_LTYPE_LIN、
///         XUNITHOST_LTYPE_LISP（LISP 源文件，默认 lisp/ltype-sheet.lsp）
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type LtypeSheetTest(output: ITestOutputHelper) =

    /// 报告里 `键 值` 那个键的值
    let field (prefix: string) (lines: string array) =
        lines
        |> Array.tryPick (fun line ->
            if line.StartsWith(prefix, StringComparison.Ordinal) then
                Some(line.Substring prefix.Length |> fun text -> text.Trim())
            else
                None)

    [<GuardedFact>]
    member this.``acad 用 ISO 模板新建图纸并绘制 acadiso 全部线型``() : Task = task {
        Report.title output "acad　ISO 模板新建 → 加载 acadiso.lin 全部线型 → 逐条绘制 → 另存"

        let template = LtypeSheet.templatePath ()
        let lin = LtypeSheet.linPath ()
        let lispTemplate = LtypeSheet.lispTemplatePath ()

        let target =
            match Environment.GetEnvironmentVariable "XUNITHOST_LTYPE_OUT" with
            | null
            | "" -> @"C:\Application Data\AutoCAD\acadiso线型一览.dwg"
            | value -> value.Trim([| '"' |])

        // 绝不覆盖已有的成品：那是用户手上的文件
        if File.Exists target then
            failwithf "成品已存在，不覆盖：%s（先挪走它，或设 XUNITHOST_LTYPE_OUT 换个名字）" target

        // ① 源文件里的线型名：本进程自己数一遍（LISP 那边也数，两边独立，好互相对照）
        let! linEncoding, linLines = TextFile.decodeAllLinesAsync lin

        let expected =
            linLines
            |> Array.choose (fun line ->
                let text = line.Trim()

                if text.StartsWith("*", StringComparison.Ordinal) && text.Length > 1 then
                    let name = text.Substring 1

                    match name.IndexOf ',' with
                    | -1 -> Some(name.Trim())
                    | cut -> Some(name.Substring(0, cut).Trim())
                else
                    None)
            |> Array.filter (fun name -> name.Length > 0)

        Report.line output "模板" (sprintf "%s｜%d 字节" template (FileInfo(template).Length))
        Report.line output "线型源" (sprintf "%s｜%d 字节｜编码 %s" lin (FileInfo(lin).Length) linEncoding)
        Report.line output "LISP 源" (sprintf "%s｜%d 字节（独立源文件，非 F# 内嵌）" lispTemplate (FileInfo(lispTemplate).Length))
        Report.line output "期望" (sprintf "%d 条线型｜首 %s｜末 %s" expected.Length expected.[0] expected.[expected.Length - 1])
        Report.line output "成品" target

        let exe = LtypeSheet.consolePath ()
        Report.line output "引擎" (sprintf "%s｜%d 字节" exe (FileInfo(exe).Length))
        Should.equal true (expected.Length > 0)

        let! run = LtypeSheet.runAsync exe template lin

        Report.line output "种子" (sprintf "%s｜模板副本（/i）｜%d 字节" (Path.GetFileName run.Seed) (FileInfo(run.Seed).Length))
        Report.line
            output
            "脚本"
            (sprintf "%s｜stdout 收尾标记 %b｜%s" (Path.GetFileName run.Script) run.ConsoleDone run.ConsoleTail)

        // 报告文件一行一条事实，原样贴出来（失败时这份就在上面）
        let interesting =
            run.Lines
            |> Array.filter (fun line ->
                not (line.StartsWith("ok ", StringComparison.Ordinal)))

        for line in interesting do
            Report.line output "报告" line

        let okLines = run.Lines |> Array.filter (fun line -> line.StartsWith("ok ", StringComparison.Ordinal))
        Report.line output "画上" (sprintf "%d 条（ok 行）" okLines.Length)

        // 生成的临时 .lsp 必须来自那份源文件，且三个占位符都已替换
        let generated = File.ReadAllText(run.Lisp, Encoding.ASCII)

        Should.equal true (generated.Contains "(defun xh-sample")
        Should.equal false (generated.Contains "XH_OUT")

        let drawn =
            match field "drawn " run.Lines with
            | Some text ->
                text.Split([| ' ' |], StringSplitOptions.RemoveEmptyEntries)
                |> Array.tryHead
                |> Option.bind (fun value ->
                    match Int32.TryParse value with
                    | true, n -> Some n
                    | _ -> None)
            | None -> None

        let bad =
            run.Lines
            |> Array.filter (fun line -> line.StartsWith("fail ", StringComparison.Ordinal))
            |> Array.length

        Report.line output "统计" (sprintf "drawn=%A｜fail=%d" drawn bad)
        Report.line output "线型表" (sprintf "%A 条（含 Continuous）" (field "ltypes-in-table " run.Lines))
        Report.line output "ISO 单位" (sprintf "INSUNITS=%A（4 = 毫米）" (field "insunits " run.Lines))
        Report.line output "另存" (sprintf "%A" (field "saveas " run.Lines))

        Should.equal false run.TimedOut
        Should.equal 0 run.ExitCode
        Should.equal true run.ConsoleDone
        Should.equal (Some expected.Length) drawn
        Should.equal 0 bad
        Should.equal (Some "4") (field "insunits " run.Lines)
        Should.equal true (Array.contains "done" run.Lines)
        Should.equal true (File.Exists run.Saved)

        // ② 拷到目标（LISP 只认纯 ASCII 路径，目标目录/文件名带中文，所以在这里落地）
        Directory.CreateDirectory(Path.GetDirectoryName target) |> ignore
        File.Copy(run.Saved, target, false)

        let size = FileInfo(target).Length

        let header =
            use fs = File.OpenRead target
            let buffer = Array.zeroCreate<byte> 6
            let read = fs.Read(buffer, 0, 6)
            Encoding.ASCII.GetString(buffer, 0, read)

        Report.line output "落盘" (sprintf "%s｜%d 字节｜DWG 头 %s" target size header)
        Should.equal true (size > 0L)
        Should.equal "AC1032" header

        // ③ 从磁盘读回：线型表里应有全部 59 条，模型空间里应有同样多的「带线型的 LINE」
        let! probe = DwgProbe.runAsync exe target

        Report.line output "读回" (sprintf "退出码 %d｜收尾标记 %b｜%d 行报告" probe.ExitCode probe.ConsoleDone probe.Lines.Length)

        let tableNames = DwgProbe.names probe.Sections.Ltypes
        let missing = expected |> Array.filter (fun name -> not (List.contains name tableNames))

        Report.line output "线型表读回" (sprintf "%d 条｜缺 %d 条" tableNames.Length missing.Length)
        Should.equal 0 missing.Length

        let entities = DwgProbe.entities probe.Sections

        let lines =
            entities
            |> List.filter (fun ent -> ent.Kind = "LINE" && ent.Linetype <> "(ByLayer)")

        let texts =
            entities
            |> List.filter (fun ent -> ent.Kind = "TEXT")

        let drawnNames =
            lines |> List.map (fun ent -> ent.Linetype) |> List.distinct

        let notDrawn = expected |> Array.filter (fun name -> not (List.contains name drawnNames))

        Report.line
            output
            "实体读回"
            (sprintf "LINE（带线型）%d 条｜不同线型 %d 种｜TEXT %d 条" lines.Length drawnNames.Length texts.Length)

        Report.line output "未画到" (if notDrawn.Length = 0 then "0 条" else String.concat "、" notDrawn)

        Should.equal expected.Length drawnNames.Length
        Should.equal 0 notDrawn.Length
        Should.equal true (texts.Length >= expected.Length)

        Report.conclusion
            output
            (sprintf "通过：ISO 模板新建，%d 条线型全部加载并画出，成品 %s" expected.Length target)
    }
