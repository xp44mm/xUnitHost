/// PID_ELEMENT_ROW 视觉顺序调整的后续步骤：平移 → 保存 → 复制并打开副本 → 读副本核对。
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

type XhVisualOrderApplyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``视觉顺序 2平移三列对齐点``() : Task = task {
        Report.title output "视觉顺序　块定义 + 参照三属性对齐点平移（不保存）"
        let st = VisualOrder.readState ()
        let! doc = VisualOrder.attachAndFind st
        let result =
            STA.run(fun () ->
                let blk = doc.Blocks.Item(VisualOrder.blockName)
                let deltas = VisualOrder.deltasOf blk
                let changed = ResizeArray<string>()

                // 块定义 ATTDEF：对齐点 + 插入点
                for a in SpecAttr.attrsOf blk do
                    match Map.tryFind a.TagString deltas with
                    | Some dx ->
                        let beforeAT = SpecAttr.rawGet "TextAlignmentPoint" a |> SpecAttr.ptText
                        VisualOrder.shiftX dx "TextAlignmentPoint" a
                        VisualOrder.shiftX dx "InsertionPoint" a
                        changed.Add(sprintf "定义/%s AT %s→%s (dx=%s)" a.TagString beforeAT (SpecAttr.rawGet "TextAlignmentPoint" a |> SpecAttr.ptText) (VisualOrder.num dx))
                    | None -> ()

                // 参照 ATTRIB：同样平移对齐点 + 插入点
                for i in 0 .. int doc.ModelSpace.Count - 1 do
                    match doc.ModelSpace.Item(i) with
                    | :? IAcadBlockReference as r when r.Name = VisualOrder.blockName ->
                        for a in SpecAttr.refAttrsOf (r.GetAttributes()) do
                            match Map.tryFind a.TagString deltas with
                            | Some dx ->
                                let beforeAT = SpecAttr.rawGet "TextAlignmentPoint" a |> SpecAttr.ptText
                                VisualOrder.shiftX dx "TextAlignmentPoint" a
                                VisualOrder.shiftX dx "InsertionPoint" a
                                changed.Add(sprintf "参照%d/%s AT %s→%s (dx=%s)" i a.TagString beforeAT (SpecAttr.rawGet "TextAlignmentPoint" a |> SpecAttr.ptText) (VisualOrder.num dx))
                            | None -> ()
                    | _ -> ()

                deltas |> Map.toList, List.ofSeq changed)

        let deltas, changed = result
        Report.line2 output "平移量" "Tag→dx" (deltas |> List.map (fun (t, d) -> sprintf "%s:%s" t (VisualOrder.num d)) |> String.concat ";")
        for c in changed do Report.line output "调整" c
        let missing = VisualOrder.moving |> List.filter (fun t -> deltas |> List.forall (fun (k, _) -> k <> t))
        if missing.Length > 0 then
            failwithf "未找到目标属性：%s" (String.concat ";" missing)
        Report.conclusion output "通过：块定义与参照的三属性对齐点已平移，尚未保存"
    }

type XhVisualOrderSaveTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``视觉顺序 3保存真图``() : Task = task {
        Report.title output "视觉顺序　保存"
        let st = VisualOrder.readState ()
        let! doc = VisualOrder.attachAndFind st
        STA.run(fun () -> doc.Save())
        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o", VisualOrder.inv))
        Report.conclusion output "通过：真图已保存"
    }

type XhVisualOrderCopyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``视觉顺序 4复制并打开复核副本``() : Task = task {
        Report.title output "视觉顺序　复制并打开复核副本"
        let st = VisualOrder.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(VisualOrder.workDir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (VisualOrder.workDir ()) copy
        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*视觉顺序 4b读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

type XhVisualOrderVerifyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``视觉顺序 4b读副本核对``() : Task = task {
        Report.title output "视觉顺序　读已打开的副本核对"
        let st = VisualOrder.readState ()
        let copy = CopyHandoff.load (VisualOrder.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AutoCADTask.findOpenDoc app copy)

        let rows = STA.run(fun () -> VisualOrder.snapshot copyDoc)
        File.WriteAllLines(Path.Combine(VisualOrder.workDir (), "verify-dump.txt"), rows, UTF8Encoding(true))
        let beforeRows = File.ReadAllLines(VisualOrder.probePath st.Stamp) |> Array.toList
        let failures = ResizeArray<string>()

        // 1) 块定义三属性对齐点 X
        let atOf tag =
            rows
            |> List.tryPick (fun r ->
                match r.Split([| '|' |]) with
                | [| "ATT"; n; kv |] when kv = "Tag=" + tag ->
                    rows
                    |> List.tryPick (fun r2 ->
                        match r2.Split([| '|' |]) with
                        | [| "ATT"; n2; kv2 |] when n2 = n && kv2.StartsWith "AT=" -> Some(kv2.Substring(3))
                        | _ -> None)
                | _ -> None)
            |> Option.defaultValue "<缺>"

        for tag in VisualOrder.moving do
            let want = sprintf "%s,2,0" (VisualOrder.num VisualOrder.targetX.[tag])
            let got = atOf tag
            Report.line2 output (sprintf "定义AT/%s" tag) "期望/实得" (sprintf "%s / %s" want got)
            if got <> want then failures.Add(sprintf "定义AT/%s 期望[%s] 实得[%s]" tag want got)

        // 2) 参照三属性相对对齐点
        let refMap = STA.run(fun () -> VisualOrder.refATMap copyDoc)
        for tag in VisualOrder.moving do
            let want = VisualOrder.targetX.[tag]
            match refMap |> Map.tryPick (fun (_, t) v -> if t = tag then Some v else None) with
            | Some got ->
                Report.line2 output (sprintf "参照AT/%s" tag) "期望/实得" (sprintf "%s / %s" (VisualOrder.num want) (VisualOrder.num got))
                if abs (got - want) > 0.001 then failures.Add(sprintf "参照AT/%s 期望%s 实得%s" tag (VisualOrder.num want) (VisualOrder.num got))
            | None -> failures.Add(sprintf "参照缺属性 %s" tag)

        // 3) 参照值不变
        let beforeRefs = beforeRows |> List.filter (fun r -> r.StartsWith "REF|")
        let afterRefs = rows |> List.filter (fun r -> r.StartsWith "REF|")
        Report.line2 output "参照值" "改前=改后" (string (beforeRefs = afterRefs))
        if beforeRefs <> afterRefs then
            failures.Add(sprintf "参照值变化：改前[%s] 改后[%s]" (String.concat ";" beforeRefs) (String.concat ";" afterRefs))

        // 4) 属性序列与非坐标字段不变
        let scalarKeys = [ "Tag"; "Prompt"; "Value"; "Layer"; "Style"; "Height"; "Mode"; "Align"; "FieldLength"; "Rotation"; "Oblique"; "Invisible" ]
        let scalarOf (rs: string list) n =
            rs
            |> List.choose (fun r ->
                match r.Split([| '|' |]) with
                | [| "ATT"; idx; kv |] when idx = n ->
                    match kv.Split([| '=' |], 2) with
                    | [| k; v |] when List.contains k scalarKeys -> Some(k, v)
                    | _ -> None
                | _ -> None)
            |> Map.ofList

        for n in 0 .. 12 do
            let b = scalarOf beforeRows (string n)
            let a = scalarOf rows (string n)
            if b <> a then failures.Add(sprintf "属性%d 非坐标字段变化" n)

        // 5) 分隔线不变
        let linesBefore = beforeRows |> List.filter (fun r -> r.StartsWith "LINE|")
        let linesAfter = rows |> List.filter (fun r -> r.StartsWith "LINE|")
        Report.line2 output "分隔线" "改前=改后" (string (linesBefore = linesAfter))
        if linesBefore <> linesAfter then failures.Add("分隔线变化")

        Report.line output "副本" copy
        if failures.Count > 0 then
            failwithf "复核未通过：%s" (String.concat " | " failures)

        Report.conclusion output "通过：三列视觉顺序为尺寸/材料/压力，参照值与配置不变，0 不合格"
    }
