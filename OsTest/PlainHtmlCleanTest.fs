/// PlainHtmlClean 的 .NET/XML 验证：临时造一份带残渣的 polyglot 文档，
/// 验 style/colgroup/title-block 外壳清除、属性剥除、mark/div 拆分留文字、空 span 与空段剔除、
/// **空 <tr></tr> 必须保留**（rowspan 的 vMerge 续行）、幂等、BOM+CRLF。
/// 另验 PlainHtmlIds 把非 void 空元素展开成 `<script></script>`，避免 text/html 下吞掉 body。
/// 离线跑，不碰 Office / Word / 客户文件。
namespace OsTest

open System
open System.IO
open System.Text
open System.Threading.Tasks
open System.Xml.Linq
open Xunit
open FSharp.xUnit
open OsHost

type PlainHtmlCleanTest(output: ITestOutputHelper) =

    let dirtyXml =
        "<!DOCTYPE html>\r\n"
        + "<html xmlns=\"http://www.w3.org/1999/xhtml\">\r\n"
        + "<head>\r\n  <meta charset=\"utf-8\" />\r\n"
        + "  <style>body { color: red; }</style>\r\n"
        + "  <title>t</title>\r\n</head>\r\n"
        + "<body>\r\n"
        + "<header id=\"title-block-header\">\r\n<h1 class=\"title\">题头</h1>\r\n</header>\r\n"
        + "<h2><br />\r\n标题 </h2>\r\n"
        + "<p></p>\r\n"
        + "<p>正文<mark>强调</mark><span></span><div>拆开</div>尾</p>\r\n"
        + "<p><img src=\"media/a.png\" style=\"width:1in\" alt=\"D:\\temp\\a.jpg\" /></p>\r\n"
        + "<table style=\"width:100%\" border=\"1\">\r\n"
        + "<colgroup><col style=\"width:10%\" /><col /></colgroup>\r\n"
        + "<tbody>\r\n"
        + "<tr><td rowspan=\"2\" align=\"center\">甲</td><td style=\"color:red\">乙</td></tr>\r\n"
        + "<tr>\r\n</tr>\r\n"
        + "<tr><td colspan=\"2\">丙</td></tr>\r\n"
        + "</tbody>\r\n</table>\r\n"
        + "</body>\r\n</html>\r\n"

    let writeDirty (dir: string) (name: string) =
        let path = Path.Combine(dir, name)
        let utf8 = UTF8Encoding(true)
        let bytes = Array.append (utf8.GetPreamble()) (UTF8Encoding(false).GetBytes dirtyXml)
        File.WriteAllBytes(path, bytes)
        path

    let localName (e: XElement) = e.Name.LocalName.ToLowerInvariant()

    [<GuardedFact>]
    member this.``无格式HTML：洗残渣保留结构且幂等``() : Task =
        task {
            Report.title output "PlainHtmlClean：DOM 级洗残渣"

            let dir =
                Path.Combine(Path.GetTempPath(), sprintf "xUnitHost-PlainHtmlClean-%d" Environment.ProcessId)

            Directory.CreateDirectory dir |> ignore

            try
                let path = writeDirty dir "dirty.html"
                let stats = PlainHtmlClean.cleanFile path

                Report.line output "统计" (sprintf "残渣合计 %d" stats.Total)
                Should.equal 1 stats.StyleElements
                Should.equal 3 stats.ColElements        // 1 个 colgroup + 2 个 col
                Should.equal 1 stats.TitleBlockHeaders
                Should.equal 1 stats.EmptySpans
                Should.equal 1 stats.UnwrappedDivs
                Should.equal 1 stats.UnwrappedMarks
                Should.equal 1 stats.ImageAltDropped
                Should.equal 1 stats.HeadingEdgeBreaks
                Should.equal 1 stats.EmptyParagraphs
                Should.equal true (stats.StyleAttributes > 0 && stats.LayoutAttributes > 0)

                let doc = XDocument.Load path
                let raw = File.ReadAllText path

                // 结构标签不能用字符串比较的都在这里逐条盯
                Should.equal 0 (doc.Descendants() |> Seq.filter(fun e -> localName e = "style") |> Seq.length)
                Should.equal 0 (doc.Descendants() |> Seq.filter(fun e -> localName e = "col") |> Seq.length)
                Should.equal 0 (doc.Descendants() |> Seq.filter(fun e -> localName e = "header") |> Seq.length)
                Should.equal 0 (doc.Descendants() |> Seq.filter(fun e -> localName e = "mark") |> Seq.length)
                Should.equal 0 (doc.Descendants() |> Seq.filter(fun e -> localName e = "span") |> Seq.length)
                Should.equal 0 (doc.Descendants() |> Seq.filter(fun e -> localName e = "div") |> Seq.length)

                Should.equal true (raw.Contains "正文强调拆开尾")
                Should.equal true (raw.Contains "<h1>题头</h1>")
                Should.equal true (raw.Contains "<h2>标题</h2>")
                Should.equal false (raw.Contains "color:red")
                Should.equal false (raw.Contains "width:10%")
                Should.equal false (raw.Contains "alt=")

                // 空 tr 是 rowspan 的 vMerge 续行，必须留着
                let rows = doc.Descendants() |> Seq.filter(fun e -> localName e = "tr") |> Seq.toArray
                Report.line output "表格" (sprintf "tr 行数 %d（含 1 个 rowspan 续行）" rows.Length)
                Should.equal 3 rows.Length
                Should.equal 0 (rows.[1].Elements() |> Seq.length)

                let bytes = File.ReadAllBytes path
                Should.equal true (bytes.[0] = 0xEFuy && bytes.[1] = 0xBBuy && bytes.[2] = 0xBFuy)
                Should.equal true (raw.Contains "\r\n")

                let second = PlainHtmlClean.cleanFile path
                Report.line output "统计" (sprintf "重跑残渣 %d" second.Total)
                Should.equal 0 second.Total

                Report.conclusion output "通过：残渣清零、mark/div 拆而留字、空 tr 保留、幂等、BOM+CRLF 保留"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }

    [<GuardedFact>]
    member this.``无格式HTML：非void空元素展开成开闭两段``() : Task =
        task {
            Report.title output "PlainHtmlIds：script/td 不自闭合（text/html 下会吞正文）"

            let dir =
                Path.Combine(Path.GetTempPath(), sprintf "xUnitHost-ExpandVoid-%d" Environment.ProcessId)

            Directory.CreateDirectory dir |> ignore

            let path = Path.Combine(dir, "voids.html")

            let xml =
                "<html xmlns=\"http://www.w3.org/1999/xhtml\">\r\n"
                + "<head>\r\n  <title>t</title>\r\n</head>\r\n"
                + "<body>\r\n<p>a</p>\r\n<table><tr><td /><td>x</td></tr></table>\r\n</body>\r\n</html>\r\n"

            File.WriteAllBytes(
                path,
                Array.append (UTF8Encoding(true).GetPreamble()) (UTF8Encoding(false).GetBytes xml)
            )

            try
                let _, stats = PlainHtmlIds.injectFile PlainHtmlIds.defaults path None
                let raw = File.ReadAllText path

                Report.line output "统计" (sprintf "展开 %d 个空元素" stats.ExpandedEmpty)
                Should.equal true (stats.ExpandedEmpty >= 2)
                Should.equal false (raw.Contains "defer=\"defer\" />")
                Should.equal false (raw.Contains "<td />")

                let _, again = PlainHtmlIds.injectFile { PlainHtmlIds.defaults with InjectTools = false } path None
                Should.equal 0 again.ExpandedEmpty

                let rawScript = File.ReadAllText path
                Should.equal true (rawScript.Contains "</script>")

                Report.conclusion output "通过：空 script/td 展开成开闭两段，重跑不再展开，head 引用可 </script> 收尾"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }
