/// 继续把 Excel「氨区」34:47（氨罐 A 系统）写入 PID－rev04.dwg。
/// 复用 XhPidRowInsertTest.fs 的 PidRow 助手与 state.txt；本文件只新增本批数据与两条 Fact。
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
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

module internal PidRowsA =

    let baseX = 3177.2715
    let baseY = 1316.0
    let stepY = 4.0

    let values tag desc service system material pressure size spec remark =
        [ "Handle", ""
          "Block", ""
          "Actuator", ""
          "Tag", tag
          "Description", desc
          "Service", service
          "System", system
          "Material", material
          "Pressure", pressure
          "Size", size
          "Specification", spec
          "Remark", remark ]
        |> Map.ofList

    /// (Excel 行号, 插入点 Y, 12 个属性值)
    let data =
        [ 34, values "0HSK11 BB010" "氨水储罐A" "氨水" "氨罐A" "SS304" "" "" "φ×H=4900×5600mm,100m3，单层" ""
          35, values "0HSJ11 AA850" "呼吸阀" "氨气" "氨罐A" "SS304" "" "DN100" "-30～+500mmH2O,带阻火" ""
          36, values "0HSJ11 AA101" "气动球阀" "氨气" "氨罐A" "SS304" "PN6" "DN80" "国标FF法兰，常闭型" "带限位开关"
          37, values "0HSJ11 AA102" "气动球阀" "氨水" "氨罐A" "SS304" "PN6" "DN80" "国标FF法兰，常闭型" "带限位开关"
          38, values "0HSJ11 AA001" "手动球阀" "氨水" "氨罐A" "SS304" "" "DN100" "国标FF法兰,-30～+500mmH2O,带阻火" ""
          39, values "0HSJ11 AA103" "气动球阀" "氨水" "氨罐A" "SS304" "PN16" "1\"" "内螺纹，常闭型" "带限位开关"
          40, values "0HSJ20 AA002" "手动球阀" "氨水" "氨罐A" "SS304" "PN6" "DN40" "国标FF法兰" ""
          41, values "0HSJ20 AA102" "气动球阀" "氨水" "氨罐A" "SS304" "PN6" "DN40" "国标FF法兰，常闭型" "带限位开关"
          42, values "0HSJ11 CP001" "压力变送器" "氨气" "氨罐A" "SS304" "" "1/8\"" "0-10Kpa,外螺纹，24VDC,4~20mA输出，二线制" ""
          43, values "0HSJ11 AA301" "仪表阀" "氨气" "氨罐A" "SS304" "PN6" "1/2\"" "内螺纹" ""
          44, values "0HSJ11 CL002" "磁翻板液位计" "氨水" "氨罐A" "SS304" "PN6" "" "上下孔中心距5.3m，24VDC,4~20ma，二线制" ""
          45, values "0HSJ11 AA302" "磁翻板阀门" "氨水" "氨罐A" "SS304" "PN6" "1/2\"" "内螺纹" ""
          46, values "0HSJ11 AA303" "磁翻板阀门" "氨水" "氨罐A" "SS304" "PN6" "1/2\"" "内螺纹" ""
          47, values "0HSJ11 CL101" "溢流保护" "" "氨罐A" "SS304" "" "3/4\"" "NPT外螺纹，24VDC,二线制" "" ]
        |> List.mapi(fun i (row, vals) -> row, baseY + float i * stepY, vals)

/// 2A) 插入或更新氨罐 A 的 14 个块参照及属性；不保存。
type XhPidRowInsert2Test(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 2A插入氨罐A十四行``() : Task = task {
        Report.title output "表行写入　氨罐 A 14 行"

        let st = PidRow.readState ()
        let! doc = PidRow.attachAndFind st

        let inserted, updated, mismatches =
            STA.run(fun () ->
                let existing =
                    [ for i in 0 .. int doc.ModelSpace.Count - 1 do
                          match doc.ModelSpace.Item(i) with
                          | :? IAcadBlockReference as r when r.Name = PidRow.blockName ->
                              let x, y, _ = PidRow.xyz r.InsertionPoint
                              yield x, y, r
                          | _ -> () ]

                let mutable inserted = 0
                let mutable updated = 0
                let mismatches = ResizeArray<string>()

                for row, y, vals in PidRowsA.data do
                    let found =
                        existing
                        |> List.tryFind(fun (x, ey, _) -> abs (x - PidRowsA.baseX) < 0.01 && abs (ey - y) < 0.01)
                        |> Option.map(fun (_, _, r) -> r)

                    let r =
                        match found with
                        | Some r ->
                            updated <- updated + 1
                            r
                        | None ->
                            let p = box [| PidRowsA.baseX; y; 0.0 |]
                            let r = doc.ModelSpace.InsertBlock(p, PidRow.blockName, 1.0, 1.0, 1.0, 0.0)
                            r.Layer <- "0"
                            inserted <- inserted + 1
                            r

                    for a in PidRow.refAttrsOf (r.GetAttributes()) do
                        match Map.tryFind a.TagString vals with
                        | Some v ->
                            a.TextString <- v
                            a.Layer <- "attribute"
                        | None -> mismatches.Add(sprintf "行%d 未知属性 %s" row a.TagString)

                    Report.line2 output (sprintf "Excel行%d" row) (PidRow.num y) (sprintf "%s | %s | %s | %s" (Map.find "Tag" vals) (Map.find "Description" vals) (Map.find "Service" vals) (Map.find "System" vals))

                inserted, updated, List.ofSeq mismatches)

        Report.line2 output "结果" "新增" (string inserted)
        Report.line2 output "结果" "更新" (string updated)

        for m in mismatches do
            Report.line output "异常" m

        Should.equal 14 (inserted + updated)
        Should.equal 0 mismatches.Length
        Report.conclusion output (sprintf "通过：氨罐 A 新增 %d / 更新 %d 个参照，每个 12 个属性已填值（尚未保存）" inserted updated)
    }

/// 4A) 复制落盘文件并打开副本：打开单列，开完即返回。
type XhPidRowCopy2Test(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 4A复制并打开复核副本``() : Task = task {
        Report.title output "表行写入　复制并打开复核副本（氨罐 A）"

        let st = PidRow.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(PidRow.workDir (), sprintf "verifyA-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (PidRow.workDir ()) copy

        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*表行写入 4B读副本核对氨罐A*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 4B) 只读核对已打开的副本（氨罐 A）：不打开、不关闭。
type XhPidRowVerify2Test(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 4B读副本核对氨罐A``() : Task = task {
        Report.title output "表行写入　读已打开的副本核对（氨罐 A）"

        let st = PidRow.readState ()
        let copy = CopyHandoff.load (PidRow.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AutoCADTask.findOpenDoc app copy)

        let found =
            STA.run(fun () ->
                [ for i in 0 .. int copyDoc.ModelSpace.Count - 1 do
                      match copyDoc.ModelSpace.Item(i) with
                      | :? IAcadBlockReference as r when r.Name = PidRow.blockName ->
                          let x, y, _ = PidRow.xyz r.InsertionPoint
                          let vals =
                              PidRow.refAttrsOf (r.GetAttributes())
                              |> List.map(fun a -> a.TagString, a.TextString)
                              |> Map.ofList
                          yield x, y, vals
                      | _ -> () ])

        let failures = ResizeArray<string>()

        for row, y, want in PidRowsA.data do
            let hit =
                found
                |> List.tryFind(fun (x, fy, _) -> abs (x - PidRowsA.baseX) < 0.01 && abs (fy - y) < 0.01)
                |> Option.map(fun (_, _, vals) -> vals)

            match hit with
            | None -> failures.Add(sprintf "行%d 缺参照" row)
            | Some got ->
                for KeyValue(tag, v) in want do
                    let actual = Map.tryFind tag got |> Option.defaultValue "<缺属性>"

                    if actual <> v then
                        failures.Add(sprintf "行%d/%s 期望[%s] 实得[%s]" row tag v actual)

        Report.line output "副本" copy
        Report.line2 output "清点" "全部表行参照" (string found.Length)
        Report.line2 output "清点" "本次应核对" (string PidRowsA.data.Length)

        for f in failures do
            Report.line output "差异" f

        Should.equal 14 PidRowsA.data.Length
        Should.equal 0 failures.Count
        Report.conclusion output (sprintf "通过：落盘副本氨罐 A 14 行 / %d 个属性全部与 Excel 一致；副本保持打开" (14 * 12))
    }
