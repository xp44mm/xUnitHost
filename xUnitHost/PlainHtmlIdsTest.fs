/// PlainHtmlIds 的 .NET/XML 验证：临时造一份 XHTML polyglot 文档，
/// 验 id 续号、跳过已有 id、head 工具引用、幂等、InjectTools=false 与 BOM+CRLF。
/// 离线跑，不碰 Office / Word / 客户文件。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open System.Xml.Linq
open Xunit
open FSharp.xUnit
open OsHost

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
                Should.equal 2 stats.AddedTools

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
                let script = head.Elements() |> Seq.find(fun e -> e.Name.LocalName = "script")

                Should.equal (Some "stylesheet") (attribute link "rel")
                Should.equal true ((attribute link "href").Value.Contains "xUnitHost/html/word.css")
                Should.equal true ((attribute script "src").Value.Contains "xUnitHost/html/word.js")
                Should.equal (Some "defer") (attribute script "defer")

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

    [<GuardedFact>]
    member this.``无格式HTML当XML：良构校验拒绝非polyglot写法``() : Task =
        task {
            Report.title output "PlainHtmlIds.validate：XmlReader 严格良构校验"

            let dir =
                Path.Combine(Path.GetTempPath(), sprintf "xUnitHost-Validate-%d" Environment.ProcessId)

            Directory.CreateDirectory dir |> ignore

            let writeRaw (name: string) (content: string) =
                let path = Path.Combine(dir, name)
                File.WriteAllText(path, content, UTF8Encoding(false))
                path

            try
                let good = writeSample dir "good.html"
                let goodResult = PlainHtmlIds.validate good

                Should.equal true (Result.isOk goodResult)
                Report.line2 output "校验" "polyglot 样例" "通过"

                let bareBr =
                    writeRaw "bare-br.html" "<html xmlns=\"http://www.w3.org/1999/xhtml\"><body><p>a<br>b</p></body></html>"

                let brResult = PlainHtmlIds.validate bareBr

                Should.equal true (Result.isError brResult)

                match brResult with
                | Error issue ->
                    Should.equal true (issue.Line > 0)
                    Report.line2 output "拒绝" "裸 <br>" (sprintf "line=%d %s" issue.Line issue.Message)
                | Ok _ -> failwith "裸 <br> 应被判非良构"

                let bareDefer =
                    writeRaw "bare-defer.html" "<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><script defer></script></head><body/></html>"

                let deferResult = PlainHtmlIds.validate bareDefer

                Should.equal true (Result.isError deferResult)

                match deferResult with
                | Error issue ->
                    Report.line2 output "拒绝" "裸 defer" (sprintf "line=%d %s" issue.Line issue.Message)
                | Ok _ -> failwith "裸 defer 应被判非良构"

                let quotedDefer =
                    writeRaw "quoted-defer.html" "<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><script defer=\"defer\"></script></head><body/></html>"

                let quotedResult = PlainHtmlIds.validate quotedDefer

                Should.equal true (Result.isOk quotedResult)
                Report.line2 output "校验" "defer=\"defer\"" "通过"

                Report.conclusion output "通过：良构校验接受 polyglot 与 defer=\"defer\"，拒绝裸 <br> 与裸 defer"
            finally
                if Directory.Exists dir then
                    Directory.Delete(dir, true)
        }
