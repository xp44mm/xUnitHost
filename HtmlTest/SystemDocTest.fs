namespace HtmlTest

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open HtmlHost

/// 业务 Fact：把一份手写的无格式 HTML 压成最终态。
/// 顺序固定：洗残渣 → 补块级 id / head 预览引用 / 展开空元素 → 只落一次盘 → 结构计数验收 → 幂等复跑。
/// 输入路径由各自的环境变量指定；写盘前备份到 %TEMP%\xUnitHost-系统说明\。
type SystemDocTest(output: ITestOutputHelper) =

    /// 一条文档的通用处理与验收：多份文档共用，只有表数/章数/最小 id 数不同。
    member private this.Process(label: string, envName: string, expectTables: int, expectH2: int, minIds: int) : Task =
        task {
            Report.title output label

            let path = Environment.GetEnvironmentVariable envName

            if String.IsNullOrWhiteSpace path then
                failwithf "未设置 %s（要处理的 HTML 绝对路径）" envName

            Should.equal true (File.Exists path)

            let backupDir =
                Path.Combine(Path.GetTempPath(), "xUnitHost-系统说明")

            Directory.CreateDirectory backupDir |> ignore

            let backup =
                Path.Combine(backupDir, sprintf "backup-%s.html" (DateTime.Now.ToString "yyyyMMddHHmmss"))

            File.Copy(path, backup, true)
            Report.line output "备份" backup

            // 1) 读；2) 洗；3) 注 id；4) 落一次盘
            let doc, newline = PlainHtmlDoc.load path
            let clean = PlainHtmlClean.clean doc
            let ids = PlainHtmlIds.inject PlainHtmlIds.defaults newline doc
            PlainHtmlDoc.writeFile newline path doc

            Report.line2
                output
                "清洗"
                "残渣"
                (sprintf
                    "合计 %d（样式元素 %d / 样式属性 %d / 布局属性 %d / 空段 %d）"
                    clean.Total
                    clean.StyleElements
                    clean.StyleAttributes
                    clean.LayoutAttributes
                    clean.EmptyParagraphs)

            Report.line2
                output
                "注入"
                "id/引用"
                (sprintf "补 id %d 个，head 引用 %d 条，展开空元素 %d 个" ids.AddedIds ids.AddedTools ids.ExpandedEmpty)

            // 5) 结构计数验收
            let c = HtmlCounts.counts path

            Report.line output "结构" (sprintf "标题 %d 个：%s" c.Headings.Length (String.Join(" / ", c.Headings)))

            Report.line2
                output
                "结构"
                "计数"
                (sprintf
                    "段 %d 列表 %d 项 %d 表 %d 图 %d 链 %d id %d"
                    c.Paragraphs
                    c.Lists
                    c.Items
                    c.Tables
                    c.Images
                    c.Links
                    c.Ids)

            Should.equal true c.DuplicateIds.IsEmpty
            Should.equal 0 c.DuplicateIds.Length
            Should.equal true (c.Ids >= minIds)
            Should.equal expectTables c.Tables
            Should.equal expectH2 (c.Headings |> List.filter(fun h -> h = "h2") |> List.length)
            Should.equal 0 c.Images

            // 正文仍无样式：浏览器只靠 head 里那一条 word.css 看版式
            let raw = File.ReadAllText path

            Should.equal false (raw.Contains "style=")
            Should.equal false (raw.Contains "<style")
            Should.equal false (raw.Contains "class=")
            Should.equal false (raw.Contains "border=")
            Should.equal false (raw.Contains " <td />")

            let bytes = File.ReadAllBytes path

            Should.equal true (bytes.[0] = 0xEFuy && bytes.[1] = 0xBBuy && bytes.[2] = 0xBFuy)
            Should.equal true (raw.Contains "\r\n")

            // 6) 幂等复跑
            let again = PlainHtmlClean.cleanFile path
            let _, againIds = PlainHtmlIds.injectFile PlainHtmlIds.defaults path None

            Report.line2 output "复跑" "变化" (sprintf "残渣 %d，补 id %d" again.Total againIds.AddedIds)
            Should.equal 0 again.Total
            Should.equal 0 againIds.AddedIds

            Report.conclusion
                output
                (sprintf "通过：残渣清零、块级 id 齐备、%d 表 %d 章结构对得上、正文零样式、BOM+CRLF、复跑零变化" expectTables expectH2)
        }

    [<GuardedFact>]
    member this.``系统说明：洗残渣补id并结构验收``() : Task =
        this.Process("气氨制备氨水系统说明：无格式 HTML 清洗 + 注 id + 结构验收", "XUNITHOST_HTML", 7, 7, 40)

    [<GuardedFact>]
    member this.``热平衡计算书：洗残渣补id并结构验收``() : Task =
        this.Process("气氨制备氨水系统热平衡计算书：无格式 HTML 清洗 + 注 id + 结构验收", "XUNITHOST_HTML_HEAT", 15, 8, 30)
