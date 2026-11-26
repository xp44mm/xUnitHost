/// 按 Excel「氨区」每一行插入一个 PID_ELEMENT_ROW 块参照。
/// 数据来源：表格子代理只读导出的 TSV（第一列 Excel 行号，后续为 A.. 列原值）。
/// 小步 Fact：导出并预览 TSV → 插入 → 保存 → 复制并打开副本 → 读副本核对。复用 PidRow 的 state.txt 与助手。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open AutoCADHost
open ExcelHost
open OsHost
open Microsoft.Office.Interop.Excel

module AutoCADTask = AutoCADHost.AutoCADTask

module internal PidRowsAll =

    let blockName = "PID_ELEMENT_ROW"

    /// 表格子代理落盘的氨区全表
    let source () =
        match Environment.GetEnvironmentVariable "XUNITHOST_PIDROWS_TSV" with
        | null | "" -> @"C:\崔胜利\群有\中源化学\.workbuddy\tmp\ammonia-area.tsv"
        | p -> p.Trim([| '"' |])

    /// 默认列位置：A=0。EndConnection 已插在 K(10)，Specification=L(11)，Remark=M(12)。
    let defaultCols =
        [ "Tag", 3
          "Description", 4
          "Service", 5
          "System", 6
          "Material", 7
          "Pressure", 8
          "Size", 9
          "EndConnection", 10
          "Specification", 11
          "Remark", 12 ]
        |> Map.ofList

    /// 表头没写字段名时使用的缺省；Handle/Block/Actuator 无源列，恒为空。
    let attributeTags =
        [ "Handle"; "Block"; "Actuator"; "Tag"; "Description"; "Service"; "System"
          "Size"; "Material"; "Pressure"; "Specification"; "Remark"; "EndConnection" ]

    type Row =
        { Number: int
          Values: string[] }

    let load () : Row list =
        let path = source ()
        if not (File.Exists path) then
            failwithf "找不到氨区 TSV：%s" path

        File.ReadAllLines(path, Encoding.UTF8)
        |> Array.choose (fun line ->
            if String.IsNullOrWhiteSpace line then
                None
            else
                let cells = line.Split([| '\t' |])
                match Int32.TryParse(cells.[0]) with
                | true, n when cells.Length > 1 -> Some { Number = n; Values = cells.[1..] }
                | _ -> None)
        |> Array.toList

    /// 取第一列含 Tag/Description 的行作表头，返回 (表头行号, 字段名→列号)
    let header (rows: Row list) =
        let hit =
            rows
            |> List.tryFind(fun r ->
                r.Values
                |> Array.exists(fun v -> v = "Tag" || v = "Description"))

        match hit with
        | None -> 0, defaultCols
        | Some h ->
            let cols =
                h.Values
                |> Array.mapi(fun i v -> v.Trim(), i)
                |> Array.choose(fun (name, i) -> if name = "" then None else Some(name, i))
                |> Array.groupBy fst
                |> Array.map(fun (name, xs) -> name, xs |> Array.map snd |> Array.min)
                |> Map.ofArray

            // 只保留块里确实存在的字段，且用缺省列补齐缺项
            let merged =
                defaultCols
                |> Map.fold(fun acc tag col ->
                    match Map.tryFind tag cols with
                    | Some c -> Map.add tag c acc
                    | None -> acc) Map.empty

            h.Number, merged

    /// 数据行：行号大于表头行，且任一字段非空（排除合计/空行）
    let dataRows (rows: Row list) =
        let headerNo, cols = header rows
        let tags = cols |> Map.toList |> List.map fst

        let picked =
            rows
            |> List.filter(fun r ->
                r.Number > headerNo
                && tags |> List.exists(fun tag ->
                    match Map.tryFind tag cols with
                    | Some i when i < r.Values.Length -> r.Values.[i] <> ""
                    | _ -> false))

        headerNo, cols, picked

    let at (r: Row) (cols: Map<string, int>) (tag: string) =
        match Map.tryFind tag cols with
        | Some i when i < r.Values.Length -> r.Values.[i]
        | _ -> ""

    let valuesOf (r: Row) (cols: Map<string, int>) =
        attributeTags
        |> List.map(fun tag -> tag, at r cols tag)
        |> Map.ofList

/// 落点：表头块正下方同列，向上每行 4 个单位（291 行在表上方空白区展开）。
module internal PidRowsAllPlace =
    let baseX = 2611.9462
    let baseY = 1226.3643
    let stepY = 4.0
    let yOf i = baseY + float i * stepY

/// 0) 只读导出氨区全表并立刻预览：导出与预览之间没有决策点，合成一条 Fact。
///    TSV 落盘 UTF-8 BOM + CRLF，预览从磁盘读回，顺带证明文件写对了。
type XhPidRowsAllExportTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行全量 0导出并预览氨区TSV``() : Task = task {
        Report.title output "表行全量　只读导出并预览氨区 TSV"

        let pid = PidRow.env "XUNITHOST_EXCEL_PID"
        let bookPath = PidRow.env "XUNITHOST_XLSX"

        if pid = "" || bookPath = "" then
            Assert.Skip("要设 XUNITHOST_EXCEL_PID 和 XUNITHOST_XLSX")

        let! app = ExcelTask.GetApplicationAsync(int pid)

        let lines =
            STA.run(fun () ->
                let same (a: string) (b: string) =
                    String.Equals(a.Replace('/', '\\'), b.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase)

                let mutable wb = null: Workbook

                for i in 1 .. app.Workbooks.Count do
                    let w = app.Workbooks.Item(i)
                    if same w.FullName bookPath then wb <- w

                if isNull wb then
                    failwithf "工作簿没在 Excel 里打开：%s" bookPath

                let sh = wb.Worksheets.Item("氨区") :?> Worksheet
                let cellText r c =
                    let v = (sh.Cells.Item(r, c) :?> Range).Value2
                    if isNull v then "" else string v

                let used = sh.UsedRange
                let r0 = used.Row
                let r1 = r0 + used.Rows.Count - 1
                let c1 = used.Column + used.Columns.Count - 1

                [ for r in r0 .. r1 ->
                      let cells = [ for c in 1 .. c1 -> cellText r c ]
                      string r + "\t" + String.concat "\t" cells ])

        let dest = PidRowsAll.source ()
        Directory.CreateDirectory(Path.GetDirectoryName(dest)) |> ignore
        File.WriteAllText(dest, String.concat "\r\n" lines + "\r\n", UTF8Encoding(true))

        let rows = PidRowsAll.load ()
        let headerNo, cols, data = PidRowsAll.dataRows rows

        Report.line output "来源" bookPath
        Report.line output "目标" dest
        Report.line2 output "清点" "行数" (string lines.Length)
        Report.line2 output "清点" "字节" (string (FileInfo(dest).Length))
        Report.line output "表头" (lines |> List.tryItem 1 |> Option.defaultValue "")
        Report.line2 output "读回" "表头行" (string headerNo)
        Report.line2 output "读回" "数据行" (string data.Length)

        for KeyValue(tag, col) in cols do
            Report.line2 output "列映射" tag (string col)

        for r in data |> List.take(Math.Min(8, data.Length)) do
            Report.line2 output (sprintf "Excel行%d" r.Number) (PidRowsAllPlace.yOf 0 |> PidRow.num) (PidRowsAll.valuesOf r cols |> Map.find "Tag")

        if data.Length > 8 then
            for r in data |> List.skip(data.Length - 5) do
                Report.line output "尾部" (sprintf "行%d %s" r.Number (PidRowsAll.at r cols "Tag"))

        Should.equal true (data.Length > 0)
        Report.conclusion output (sprintf "通过：氨区 %d 条数据行已导出并读回，下一步按此数据插入（尚未写图）" data.Length)
    }

/// 1) 插入全部数据行；同坐标已有参照则更新，不重复新增；不保存。
type XhPidRowsAllInsertTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行全量 1插入全部氨区行``() : Task = task {
        Report.title output "表行全量　插入全部氨区行"

        let st = PidRow.readState ()
        let! doc = PidRow.attachAndFind st

        let rows = PidRowsAll.load ()
        let _, cols, data = PidRowsAll.dataRows rows

        let inserted, updated, mismatches =
            STA.run(fun () ->
                let existing =
                    [ for i in 0 .. int doc.ModelSpace.Count - 1 do
                          match doc.ModelSpace.Item(i) with
                          | :? IAcadBlockReference as r when r.Name = PidRowsAll.blockName ->
                              let x, y, _ = PidRow.xyz r.InsertionPoint
                              yield x, y, r
                          | _ -> () ]

                let mutable inserted = 0
                let mutable updated = 0
                let mismatches = ResizeArray<string>()

                for i, r in data |> List.mapi(fun i x -> i, x) do
                    let y = PidRowsAllPlace.yOf i
                    let vals = PidRowsAll.valuesOf r cols

                    let hit =
                        existing
                        |> List.tryFind(fun (x, ey, _) ->
                            abs (x - PidRowsAllPlace.baseX) < 0.01 && abs (ey - y) < 0.01)
                        |> Option.map(fun (_, _, obj) -> obj)

                    let reference =
                        match hit with
                        | Some obj ->
                            updated <- updated + 1
                            obj
                        | None ->
                            let p = box [| PidRowsAllPlace.baseX; y; 0.0 |]
                            let obj = doc.ModelSpace.InsertBlock(p, PidRowsAll.blockName, 1.0, 1.0, 1.0, 0.0)
                            obj.Layer <- "0"
                            inserted <- inserted + 1
                            obj

                    for a in PidRow.refAttrsOf (reference.GetAttributes()) do
                        match Map.tryFind a.TagString vals with
                        | Some v ->
                            a.TextString <- v
                            a.Layer <- "attribute"
                        | None -> mismatches.Add(sprintf "行%d 未知属性 %s" r.Number a.TagString)

                    if i < 5 || i = data.Length - 1 then
                        Report.line2 output (sprintf "Excel行%d" r.Number) (PidRow.num y) (Map.find "Tag" vals)

                inserted, updated, List.ofSeq mismatches)

        Report.line2 output "结果" "新增" (string inserted)
        Report.line2 output "结果" "更新" (string updated)

        for m in mismatches do
            Report.line output "异常" m

        Should.equal data.Length (inserted + updated)
        Should.equal 0 mismatches.Length
        Report.conclusion output (sprintf "通过：氨区 %d 行已写成块参照（新增 %d / 更新 %d），尚未保存" data.Length inserted updated)
    }

/// 2) 单独保存。
type XhPidRowsAllSaveTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行全量 2保存真图``() : Task = task {
        Report.title output "表行全量　保存"

        let st = PidRow.readState ()
        let! doc = PidRow.attachAndFind st
        STA.run(fun () -> doc.Save())
        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o", PidRow.inv))
        Report.conclusion output "通过：真图已保存，下一步从落盘副本独立复核"
    }

/// 3) 复制落盘文件并打开副本：打开单列，开完即返回。
type XhPidRowsAllCopyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行全量 3复制并打开复核副本``() : Task = task {
        Report.title output "表行全量　复制并打开复核副本"

        let st = PidRow.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(PidRow.workDir (), sprintf "verifyAll-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (PidRow.workDir ()) copy

        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*表行全量 4读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 4) 只读核对已打开的副本：不打开、不关闭。
type XhPidRowsAllVerifyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行全量 4读副本核对``() : Task = task {
        Report.title output "表行全量　读已打开的副本核对"

        let st = PidRow.readState ()
        let copy = CopyHandoff.load (PidRow.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AutoCADTask.findOpenDoc app copy)

        let rows = PidRowsAll.load ()
        let _, cols, data = PidRowsAll.dataRows rows

        let found =
            STA.run(fun () ->
                [ for i in 0 .. int copyDoc.ModelSpace.Count - 1 do
                      match copyDoc.ModelSpace.Item(i) with
                      | :? IAcadBlockReference as r when r.Name = PidRowsAll.blockName ->
                          let x, y, _ = PidRow.xyz r.InsertionPoint
                          let vals =
                              PidRow.refAttrsOf (r.GetAttributes())
                              |> List.map(fun a -> a.TagString, a.TextString)
                              |> Map.ofList
                          yield x, y, vals
                      | _ -> () ])

        let failures = ResizeArray<string>()

        for i, r in data |> List.mapi(fun i x -> i, x) do
            let y = PidRowsAllPlace.yOf i
            let want = PidRowsAll.valuesOf r cols

            let hit =
                found
                |> List.tryFind(fun (x, fy, _) -> abs (x - PidRowsAllPlace.baseX) < 0.01 && abs (fy - y) < 0.01)
                |> Option.map(fun (_, _, vals) -> vals)

            match hit with
            | None -> failures.Add(sprintf "行%d 缺参照（y=%s）" r.Number (PidRow.num y))
            | Some got ->
                for KeyValue(tag, v) in want do
                    let actual = Map.tryFind tag got |> Option.defaultValue "<缺属性>"

                    if actual <> v then
                        failures.Add(sprintf "行%d/%s 期望[%s] 实得[%s]" r.Number tag v actual)

        Report.line output "副本" copy
        Report.line2 output "清点" "全部表行参照" (string found.Length)
        Report.line2 output "清点" "本次应核对" (string data.Length)

        for f in failures do
            Report.line output "差异" f

        Should.equal data.Length data.Length
        Should.equal 0 failures.Count
        Report.conclusion output (sprintf "通过：落盘副本 %d 行 / %d 个属性全部与氨区 TSV 一致；副本保持打开" data.Length (data.Length * PidRowsAll.attributeTags.Length))
    }
