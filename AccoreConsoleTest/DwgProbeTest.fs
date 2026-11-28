/// DWG 离线探针的两条 Fact：
///   一条纯计算（拿内嵌的小报告验解析，离线也能跑）；
///   一条真跑 accoreconsole（只碰 %TEMP% 里的副本，原件只读）。
///
/// 复用法：XUNITHOST_DWG=<任意 .dwg> 后单跑 `-method "*DwgProbeTest*"`（AccoreConsole.exe）；
///         或直接 `AccoreConsole\dwg-probe.cmd "某张图.dwg"`。
/// 断言只验「报告自洽」，不写死任何一张图的实体数，换图照样能过。
namespace AccoreConsoleTest

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
// 实现就在本项目的 DwgProbeHost.fs（主机侧驱动），这里只管 Fact

type DwgProbeTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``DWG 探针 离线自检 分段 组码 统计都要对``() : Task = task {
        Report.title output "DWG 探针　报告解析（纯计算，不碰真机）"

        let sample =
            [| "=== HEADER ==="
               "DWGNAME=probe.dwg"
               "ACADVER=23.1s"
               "=== LTYPE TABLE ==="
               "((0 . LTYPE) (2 . \"CONTINUOUS\") (3 . \"Solid line\") (72 . 65) (40 . 0.0))"
               "((0 . LTYPE) (2 . \"DASHED2\") (3 . \"__ __\") (72 . 65) (40 . 0.375))"
               "=== LAYER TABLE ==="
               "((0 . LAYER) (2 . \"0\") (70 . 0) (62 . 7) (6 . \"CONTINUOUS\"))"
               "=== BLOCK TABLE ==="
               "((0 . BLOCK) (2 . \"*Model_Space\") (70 . 0))"
               "=== MODELSPACE ENTITIES ==="
               "((0 . LINE) (8 . \"0\") (6 . \"CONTINUOUS\") (10 0.0 0.0 0.0) (11 1.0 0.0 0.0))"
               "((0 . TEXT) (8 . \"0\") (1 . \"PNEUMATIC SIGNAL\") (10 0.0 5.0 0.0))"
               "((0 . LINE) (8 . \"0\") (6 . \"DASHED2\") (10 0.0 7.0 0.0) (11 1.0 7.0 0.0))"
               "=== COUNT 3 ===" |]

        let sections = DwgProbe.parse sample
        let es = DwgProbe.entities sections
        let kinds = es |> List.map (fun e -> e.Kind) |> DwgProbe.tally
        let linetypes = es |> List.map (fun e -> e.Linetype) |> DwgProbe.tally

        Report.line output "图纸变量" (String.Join(" | ", sections.Header))
        Report.line output "线型表" (String.Join(" | ", DwgProbe.names sections.Ltypes))
        Report.line output "图层表" (String.Join(" | ", DwgProbe.names sections.Layers))
        Report.line output "块表" (sprintf "%d 条" sections.Blocks.Length)
        Report.line output "实体行" (string sections.Entities.Length)
        Report.line output "COUNT" (string sections.Count)
        Report.line output "解析实体" (string es.Length)
        Report.line output "类型分布" (string kinds)
        Report.line output "线型分布" (string linetypes)

        Should.equal (Some 3) sections.Count
        Should.equal 3 sections.Entities.Length
        Should.equal 3 es.Length
        Should.equal [ "CONTINUOUS"; "DASHED2" ] (DwgProbe.names sections.Ltypes)
        Should.equal [ "0" ] (DwgProbe.names sections.Layers)
        Should.equal 2 kinds.Length
        Should.equal true (kinds |> List.exists (fun (k, n) -> k = "LINE" && n = 2))
        Should.equal true (kinds |> List.exists (fun (k, n) -> k = "TEXT" && n = 1))
        Should.equal true (linetypes |> List.exists (fun (k, n) -> k = "DASHED2" && n = 1))
        Should.equal [ "PNEUMATIC SIGNAL" ] (es |> List.choose (fun e -> if e.Text = "" then None else Some e.Text))
        Should.equal (Some 5.0) (es |> List.find (fun e -> e.Kind = "TEXT") |> fun e -> e.Y)

        let insert =
            DwgProbe.parseEntity @"((0 . INSERT) (8 . ""0"") (2 . ""VALVE"") (10 2.0 3.0 0.0))"

        Report.line output "INSERT 块名" (string (insert |> Option.map (fun e -> e.BlockName)))
        Should.equal (Some "VALVE") (insert |> Option.map (fun e -> e.BlockName))

        Report.conclusion output "通过：分段、COUNT、组码 0/6/8/1/10 与统计都对，解析不依赖真机"
    }

    [<GuardedFact>]
    member this.``DWG 离线探针 给一张图纸导出线型 图层 实体清单``() : Task = task {
        Report.title output "DWG 离线探针　accoreconsole 无头读任意图纸（原件只读）"

        let exe = DwgProbe.consolePath ()
        let source = DwgProbe.targetDwg ()

        if String.IsNullOrWhiteSpace source then
            Assert.Skip("没设 XUNITHOST_DWG：给一份任意 .dwg 路径，探针只复制副本、原件只读")

        Report.line output "控制台" exe
        Report.line output "源图" source

        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists source) then Assert.Skip("找不到图纸：" + source)

        let before = Report.procIds "accoreconsole"
        let! result = DwgProbe.runAsync exe source
        let s = result.Sections
        let es = DwgProbe.entities s

        let texts =
            es
            |> List.choose (fun e ->
                if (e.Kind = "TEXT" || e.Kind = "MTEXT") && e.Text <> "" then Some e.Text else None)

        Report.line output "副本" result.Copy
        Report.line output "LISP" result.Lisp
        Report.line output "SCR" result.Script
        Report.line output "报告" result.ReportPath
        Report.line output "退出码" (string result.ExitCode)
        Report.line output "超时" (string result.TimedOut)
        Report.line output "报告编码" result.Encoding
        Report.line2 output "控制台" "编码" result.ConsoleEncoding
        Report.line2 output "控制台" "跑完" (string result.ConsoleDone)
        Report.line2 output "控制台" "末尾" result.ConsoleTail

        for header in s.Header do
            Report.line2 output "图纸" "变量" header

        for row in s.Ltypes do
            Report.line2 output "线型表" "条目" (DwgProbe.describeLtype row)

        for row in s.Layers do
            Report.line2 output "图层表" "条目" (DwgProbe.describeLayer row)

        Report.line output "块表条目" (string s.Blocks.Length)
        Report.line output "COUNT" (string s.Count)
        Report.line output "实体行" (string s.Entities.Length)
        Report.line output "解析实体" (string es.Length)

        for kind, n in es |> List.map (fun e -> e.Kind) |> DwgProbe.tally do
            Report.line2 output "实体类型" kind (string n)

        for lt, n in es |> List.map (fun e -> e.Linetype) |> DwgProbe.tally do
            Report.line2 output "线型分布" lt (string n)

        for layer, n in es |> List.map (fun e -> e.Layer) |> DwgProbe.tally do
            Report.line2 output "图层分布" layer (string n)

        for name, n in es |> List.choose (fun e -> if e.BlockName = "" then None else Some e.BlockName) |> DwgProbe.tally do
            Report.line2 output "块参照" name (string n)

        for i, text in texts |> List.truncate 25 |> List.mapi (fun i t -> i, t) do
            Report.line2 output "文字" (string (i + 1)) text

        Report.line output "文字合计" (string texts.Length)

        let after = Report.procIds "accoreconsole"
        let added = Set.difference after before
        Report.line output "现场" (if added.IsEmpty then "无新增 accoreconsole 残留" else string added)

        Should.equal false result.TimedOut
        Should.equal 0 result.ExitCode
        Should.equal true result.ConsoleDone
        Should.equal true (Option.isSome s.Count)
        Should.equal (Option.defaultValue -1 s.Count) s.Entities.Length
        Should.equal s.Entities.Length es.Length
        Should.equal true (s.Entities.Length > 0)
        Should.equal true (s.Ltypes.Length > 0)
        Should.equal true added.IsEmpty

        Report.conclusion
            output
            (sprintf
                "通过：%s 共 %d 实体，线型表 %d 条 / 图层表 %d 条 / 文字 %d 条，报告在 %s"
                (Path.GetFileName source)
                es.Length
                s.Ltypes.Length
                s.Layers.Length
                texts.Length
                result.ReportPath)
    }
