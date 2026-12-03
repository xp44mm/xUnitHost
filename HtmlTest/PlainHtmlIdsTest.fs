namespace HtmlTest

open System
open System.IO
open System.Text
open System.Threading.Tasks
open System.Xml.Linq
open Xunit
open FSharp.xUnit
open HtmlHost

/// PlainHtmlIds 的 .NET/XML 验证：临时造一份 XHTML polyglot 文档，
/// 验 id 续号、跳过已有 id、head 工具引用、幂等、InjectTools=false 与 BOM+CRLF。
/// 离线跑，不碰 Office / Word / 客户文件。
type PlainHtmlIdsTest(output: ITestOutputHelper) =

    let sampleXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n"
        + "<html xmlns=\"http://www.w3.org/1999/xhtml\">\r\n"
        + "<head>\r\n  <title>t</title>\r\n</head>\r\n"
        + "<body>\r\n"
        + "<h1>标题</h1>\r\n"
        + "<p id=\"p-007\">已有</p>\r\n"
        + "<p>新段</p>\r\n"
        + "<ul><li>项</li></ul>\r\n"
        + "<table><tr><td>x</td></tr></table>\r\n"
        + "</body>\r\n</html>\r\n"

    let writeSample (dir: string) (name: string) =
        let path = Path.Combine(dir, name)
        let utf8 = UTF8Encoding(true)
        let bytes = Array.append (utf8.GetPreamble()) (UTF8Encoding(false).GetBytes sampleXml)
        File.WriteAllBytes(path, bytes)
        path

    let attribute (e: XElement) (name: string) =
        let a = e.Attribute(XName.Get name)
        if isNull a then None else Some a.Value

    let allIds (doc: XDocument) =
        doc.Descendants()
        |> Seq.choose (fun e -> attribute e "id")
        |> Seq.toArray

    let byLocal (doc: XDocument) (name: string) =
        doc.Descendants() |> Seq.find (fun e -> e.Name.LocalName = name)

    [<GuardedFact>]
    member this.``无格式HTML当XML：补id与head引用且幂等``() : Task =
        task {
            Report.title output "PlainHtmlIds：System.Xml.Linq 补 id + head 工具引用"

            let dir =
                Path.Combine(Path.GetTempPath(), sprintf "xUnitHost-PlainHtmlIds-%d" Environment.ProcessId)

            Directory.CreateDirectory dir |> ignore

            try
                let path = writeSample dir "with-tools.html"
                let outputPath, stats = PlainHtmlIds.injectFile PlainHtmlIds.defaults path None

                Report.line2 output "统计" "默认注入" (sprintf "ids=%d tools=%d" stats.AddedIds stats.AddedTools)
                Should.equal path outputPath
                Should.equal 5 stats.AddedIds
                Should.equal 1 stats.AddedTools

                let doc = XDocument.Load outputPath
                let ids = allIds doc

                Should.equal (Some "h-001") (attribute (byLocal doc "h1") "id")
                Should.equal true (ids |> Array.contains "p-007")
                Should.equal true (ids |> Array.contains "p-008")
                Should.equal true (ids |> Array.contains "ul-001")
                Should.equal true (ids |> Array.contains "li-001")
                Should.equal true (ids |> Array.contains "tbl-001")

                let head = byLocal doc "head"
                let link = head.Elements() |> Seq.find(fun e -> e.Name.LocalName = "link")

                Should.equal (Some "stylesheet") (attribute link "rel")
                Should.equal true ((attribute link "href").Value.Contains "xUnitHost/HtmlHost/word.css")

                let bytes = File.ReadAllBytes outputPath
                let raw = File.ReadAllText outputPath

                Should.equal true (bytes.[0] = 0xEFuy && bytes.[1] = 0xBBuy && bytes.[2] = 0xBFuy)
                Should.equal true (raw.Contains "\r\n")

                let _, second = PlainHtmlIds.injectFile PlainHtmlIds.defaults outputPath None

                Report.line2 output "统计" "重跑" (sprintf "ids=%d tools=%d" second.AddedIds second.AddedTools)
                Should.equal 0 second.AddedIds
                Should.equal 0 second.AddedTools

                let noToolsPath = writeSample dir "no-tools.html"
                let _, noTools = PlainHtmlIds.injectFile { PlainHtmlIds.defaults with InjectTools = false } noToolsPath None
                let noToolsDoc = XDocument.Load noToolsPath
                let toolNodes =
                    noToolsDoc.Descendants()
                    |> Seq.filter(fun e -> e.Name.LocalName = "link" || e.Name.LocalName = "script")
                    |> Seq.length

                Report.line2 output "统计" "no-tools" (sprintf "ids=%d tools=%d" noTools.AddedIds noTools.AddedTools)
                Should.equal 5 noTools.AddedIds
                Should.equal 0 noTools.AddedTools
                Should.equal 0 toolNodes

                Report.conclusion output "通过：XML 解析下续号、已有 id 不动、head 引用幂等；no-tools 只补 id；BOM+CRLF 保留"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }
