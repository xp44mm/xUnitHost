/// PID_ELEMENT_ROW 属性顺序调整：Size / Material / Pressure 三者换序，其余属性不动。
/// 真机小步 Fact：备份清点 → 重建 ATTDEF → ATTSYNC + 恢复参照值 → 保存 → 复制并打开副本 → 读副本核对。
/// 环境变量：XUNITHOST_DWG / XUNITHOST_ACAD_PID
namespace XUnitHost

open System
open System.Globalization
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

module internal AttrOrder =

    let blockName = "PID_ELEMENT_ROW"
    let inv = CultureInfo.InvariantCulture
    let moving = [ "Size"; "Material"; "Pressure" ]

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let workDir () = Path.Combine(Path.GetTempPath(), "xUnitHost-attrorder")
    let statePath () = Path.Combine(workDir (), "state.txt")
    let probePath stamp = Path.Combine(workDir (), sprintf "probe-%s.txt" stamp)
    let refsPath () = Path.Combine(workDir (), "refs.txt")

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string }

    let writeState (st: State) =
        Directory.CreateDirectory(workDir ()) |> ignore

        File.WriteAllLines(
            statePath (),
            [ sprintf "PID=%d" st.Pid
              sprintf "TARGET=%s" st.Target
              sprintf "BACKUP=%s" st.Backup
              sprintf "STAMP=%s" st.Stamp ],
            UTF8Encoding(true)
        )

    let readState () : State =
        let lines = File.ReadAllLines(statePath ())

        let get key =
            lines
            |> Array.tryFind (fun row -> row.StartsWith(key + "="))
            |> Option.map (fun row -> row.Substring(key.Length + 1))
            |> Option.defaultValue ""

        { Pid = get "PID" |> int
          Target = get "TARGET"
          Backup = get "BACKUP"
          Stamp = get "STAMP" }

    /// 去掉三者后，在 Material 原位置插入 Size / Material / Pressure
    let desiredOrder (tags: string list) =
        let rest = tags |> List.filter (fun t -> not (List.contains t moving))
        let anchor = tags |> List.tryFindIndex ((=) "Material") |> Option.defaultValue rest.Length

        let before =
            tags
            |> List.take anchor
            |> List.filter (fun t -> not (List.contains t moving))
            |> List.length

        List.append (List.append (List.take before rest) moving) (List.skip before rest)

    let attachAndFind (st: State) =
        task {
            let! app = AutoCADTask.GetApplicationAsync st.Pid
            return STA.run(fun () -> SpecAttr.findDoc app st.Target)
        }

    /// 属性定义字段：尽量多抓，重建时逐项写回
    let propNames =
        [ "PromptString"; "TextString"; "TagString"; "StyleName"; "Layer"; "Height"; "Mode"
          "Alignment"; "TextAlignmentPoint"; "InsertionPoint"; "FieldLength"; "Rotation"
          "ObliqueAngle"; "Invisible"; "LockPosition"; "Constant"; "Verify"; "Preset"
          "Annotation"; "ScaleFactor"; "Normal"; "Thickness"; "Color"; "LineWeight"
          "Linetype"; "LinetypeScale"; "TrueColor"; "Material"; "PlotStyleName" ]

    /// 设置顺序：对齐先于对齐点
    let setOrder =
        [ "StyleName"; "Layer"; "Mode"; "FieldLength"; "Rotation"; "ObliqueAngle"
          "Invisible"; "LockPosition"; "Constant"; "Verify"; "Preset"; "Annotation"
          "ScaleFactor"; "Normal"; "Thickness"; "Color"; "LineWeight"; "Linetype"
          "LinetypeScale"; "TrueColor"; "Material"; "PlotStyleName"
          "Alignment"; "TextAlignmentPoint"; "InsertionPoint" ]

    let snap (a: IAcadAttribute) : Map<string, obj> =
        propNames
        |> List.choose (fun p ->
            try
                Some(p, SpecAttr.rawGet p a)
            with _ ->
                None)
        |> Map.ofList

    let create (blk: IAcadBlock) (m: Map<string, obj>) : IAcadAttribute =
        let get p = Map.find p m
        let height = Convert.ToDouble(get "Height", inv)
        let mode = enum<AcAttributeMode> (Convert.ToInt32(get "Mode", inv))
        let prompt = string (get "PromptString")
        let tag = string (get "TagString")
        let value = string (get "TextString")
        let ip = get "InsertionPoint"
        let added = blk.AddAttribute(height, mode, prompt, ip, tag, value) :> IAcadAttribute

        for p in setOrder do
            match Map.tryFind p m with
            | Some v ->
                (try
                    SpecAttr.rawSet p v added
                 with _ ->
                    ())
            | None -> ()

        added

    /// 参照值快照：idx / tag / value
    let refLines (doc: IAcadDocument) =
        SpecAttr.refsOf doc
        |> List.collect (fun (i, _, vals) ->
            vals |> List.map (fun (tag, value) -> sprintf "%d\t%s\t%s" i tag value))

    let parseRefLines (lines: string seq) =
        lines
        |> Seq.choose (fun line ->
            match line.Split([| '\t' |]) with
            | [| idx; tag; value |] -> Some(int idx, tag, value)
            | _ -> None)
        |> Seq.toList

    /// 从 dump 行取 ATT 表的 tag → 字段字典
    let attTable (rows: string list) =
        rows
        |> List.choose (fun r ->
            match r.Split([| '|' |]) with
            | [| "ATT"; n; kv |] ->
                match kv.Split([| '=' |], 2) with
                | [| k; v |] -> Some(n, k, v)
                | _ -> None
            | _ -> None)
        |> List.groupBy (fun (n, _, _) -> n)
        |> List.map (fun (n, fields) ->
            n, fields |> List.map (fun (_, k, v) -> k, v) |> Map.ofList)
        |> Map.ofList

    let attOfTag (rows: string list) (tag: string) =
        let table = attTable rows

        table
        |> Map.tryPick (fun _ fields ->
            match Map.tryFind "Tag" fields with
            | Some t when t = tag -> Some fields
            | _ -> None)
        |> Option.defaultValue Map.empty

    let field rows tag key =
        attOfTag rows tag |> Map.tryFind key |> Option.defaultValue "<缺>"

    let fieldByIndex (rows: string list) (idx: string) (key: string) =
        attTable rows
        |> Map.tryFind idx
        |> Option.bind (Map.tryFind key)
        |> Option.defaultValue "<缺>"

type XhAttrOrderProbeTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``属性顺序 1备份并只读清点``() : Task = task {
        Report.title output "属性顺序　备份 + 只读清点"
        let target = AttrOrder.env "XUNITHOST_DWG"
        let pidText = AttrOrder.env "XUNITHOST_ACAD_PID"
        if target = "" || pidText = "" then Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")
        let pid = int pidText
        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)
        let! app = AutoCADTask.GetApplicationAsync pid
        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")
        Directory.CreateDirectory(AttrOrder.workDir ()) |> ignore
        let backup = Path.Combine(AttrOrder.workDir (), sprintf "backup-%s.dwg" stamp)
        File.Copy(target, backup, true)
        let doc = STA.run(fun () -> SpecAttr.findDoc app target)
        let rows = STA.run(fun () -> SpecAttr.dump doc)
        let refs = STA.run(fun () -> AttrOrder.refLines doc)
        File.WriteAllLines(AttrOrder.probePath stamp, rows, UTF8Encoding(true))
        File.WriteAllLines(AttrOrder.refsPath (), refs, UTF8Encoding(true))
        AttrOrder.writeState { Pid = pid; Target = target; Backup = backup; Stamp = stamp }
        let tags = rows |> List.choose (fun r -> if r.StartsWith "ATT|" && r.Contains "Tag=" then Some(r.Substring(r.IndexOf("Tag=") + 4)) else None)
        Report.line output "目标" target
        Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
        Report.line output "明细" (AttrOrder.probePath stamp)
        Report.line output "参照值" (string refs.Length)
        Report.line2 output "清点" "Tag序列" (String.concat ";" tags)
        Report.line2 output "清点" "期望序列" (AttrOrder.desiredOrder tags |> String.concat ";")
        Report.conclusion output "通过：已备份并导出属性/参照快照"
    }

type XhAttrOrderRebuildTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``属性顺序 2重建属性定义换序``() : Task = task {
        Report.title output "属性顺序　删除 13 个 ATTDEF 后按目标顺序重建（不保存）"
        let st = AttrOrder.readState ()
        let! doc = AttrOrder.attachAndFind st
        let result =
            STA.run(fun () ->
                let blk = doc.Blocks.Item(AttrOrder.blockName)
                let atts = SpecAttr.attrsOf blk
                let before = atts |> List.map (fun a -> a.TagString)
                let wanted = AttrOrder.desiredOrder before

                let snaps =
                    atts
                    |> List.map (fun a -> a.TagString, AttrOrder.snap a)
                    |> Map.ofList

                for a in atts do
                    a.Delete()

                let created = wanted |> List.map (fun tag -> AttrOrder.create blk snaps.[tag])
                let after = created |> List.map (fun a -> a.TagString)
                before, wanted, after, created.Length)

        let before, wanted, after, count = result
        Report.line output "改前" (String.concat ";" before)
        Report.line output "目标" (String.concat ";" wanted)
        Report.line output "改后" (String.concat ";" after)
        Report.line2 output "清点" "属性数" (string count)

        if after <> wanted then
            failwithf "重建后顺序不符：%s" (String.concat ";" after)

        if (before |> List.sort) <> (after |> List.sort) then
            failwith "重建前后 Tag 集合不一致"

        Report.conclusion output "通过：13 个属性已按 Size / Material / Pressure 换序重建，尚未保存"
    }

type XhAttrOrderSyncTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``属性顺序 3同步参照并恢复属性值``() : Task = task {
        Report.title output "属性顺序　ATTSYNC + 按 Tag 恢复参照值"
        let st = AttrOrder.readState ()
        let! doc = AttrOrder.attachAndFind st
        let beforeCounts = STA.run(fun () -> SpecAttr.refsOf doc |> List.map (fun (i, _, vals) -> i, vals.Length))
        let! reply = AutoCADTask.sendCommandAsync EventPair.defaults doc "_.ATTSYNC\nN\nPID_ELEMENT_ROW\n"
        Report.line output "命令回执" reply

        let expected = AttrOrder.parseRefLines (File.ReadAllLines(AttrOrder.refsPath ()))
        let restored =
            STA.run(fun () ->
                let changed = ResizeArray<string>()

                for (i, _) in beforeCounts do
                    let entity = doc.ModelSpace.Item(i) :?> IAcadBlockReference
                    let refs = SpecAttr.refAttrsOf (entity.GetAttributes())

                    for (expectedIdx, tag, value) in expected |> List.filter (fun (idx, _, _) -> idx = i) do
                        match refs |> List.tryFind (fun a -> a.TagString = tag) with
                        | Some a when a.TextString <> value ->
                            changed.Add(sprintf "REF%d/%s [%s]→[%s]" i tag a.TextString value)
                            a.TextString <- value
                        | _ -> ()

                List.ofSeq changed)

        let after = STA.run(fun () -> SpecAttr.refsOf doc)

        for (i, pt, vals) in after do
            Report.line2 output (sprintf "参照%d" i) "属性数" (sprintf "%d→%d BASE=%s" (beforeCounts |> List.find (fun (j, _) -> j = i) |> snd) vals.Length pt)

        for c in restored do
            Report.line output "恢复" c

        let expectedMap =
            expected
            |> List.map (fun (i, tag, value) -> (i, tag), value)
            |> Map.ofList

        let bad = ResizeArray<string>()

        for (i, _, vals) in after do
            for tag, value in vals do
                match Map.tryFind (i, tag) expectedMap with
                | Some want when want <> value -> bad.Add(sprintf "REF%d/%s 期望[%s] 实得[%s]" i tag want value)
                | None -> bad.Add(sprintf "REF%d 多了 %s" i tag)
                | _ -> ()

        if bad.Count > 0 then
            failwithf "参照值复核未通过：%s" (String.concat " | " bad)

        Report.conclusion output (sprintf "通过：ATTSYNC 完成，%d 个参照的属性值全部与改前一致" after.Length)
    }

type XhAttrOrderSaveTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``属性顺序 4保存真图``() : Task = task {
        Report.title output "属性顺序　保存"
        let st = AttrOrder.readState ()
        let! doc = AttrOrder.attachAndFind st
        STA.run(fun () -> doc.Save())
        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o", AttrOrder.inv))
        Report.conclusion output "通过：真图已保存，下一步从落盘副本独立复核"
    }

type XhAttrOrderCopyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``属性顺序 5复制并打开复核副本``() : Task = task {
        Report.title output "属性顺序　复制并打开复核副本"
        let st = AttrOrder.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(AttrOrder.workDir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (AttrOrder.workDir ()) copy
        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*属性顺序 6读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

type XhAttrOrderVerifyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``属性顺序 6读副本核对``() : Task = task {
        Report.title output "属性顺序　读已打开的副本核对"
        let st = AttrOrder.readState ()
        let copy = CopyHandoff.load (AttrOrder.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AutoCADTask.findOpenDoc app copy)

        let rows = STA.run(fun () -> SpecAttr.dump copyDoc)
        File.WriteAllLines(Path.Combine(AttrOrder.workDir (), "verify-dump.txt"), rows, UTF8Encoding(true))
        let expectedRows = File.ReadAllLines(AttrOrder.probePath st.Stamp) |> Array.toList
        let tags = [ for i in 0 .. 12 -> AttrOrder.fieldByIndex rows (string i) "Tag" ]
        let wantTags = AttrOrder.desiredOrder [ for i in 0 .. 12 -> AttrOrder.fieldByIndex expectedRows (string i) "Tag" ]
        Report.line output "副本" copy
        Report.line2 output "清点" "Tag序列" (String.concat ";" tags)
        Report.line2 output "清点" "期望序列" (String.concat ";" wantTags)
        let failures = ResizeArray<string>()

        if tags <> wantTags then
            failures.Add(sprintf "属性序列不符：%s" (String.concat ";" tags))

        let keys = [ "Prompt"; "Value"; "Layer"; "Style"; "Height"; "Mode"; "Align"; "AT"; "FieldLength"; "Rotation"; "Oblique"; "Invisible" ]

        for tag in wantTags do
            for key in keys do
                let want = AttrOrder.field expectedRows tag key
                let got = AttrOrder.field rows tag key

                if want <> got then
                    failures.Add(sprintf "%s/%s 期望[%s] 实得[%s]" tag key want got)

        let expectedRefs =
            AttrOrder.parseRefLines (File.ReadAllLines(AttrOrder.refsPath ()))
            |> List.map (fun (i, tag, value) -> (i, tag), value)
            |> Map.ofList

        let refRows =
            rows
            |> List.collect (fun r ->
                match r.Split([| '|' |]) with
                | [| "REF"; idx; _; vals |] ->
                    let i = int idx
                    vals.Split([| ';' |])
                    |> Array.choose (fun kv ->
                        match kv.Split([| '=' |], 2) with
                        | [| tag; value |] -> Some(i, tag, value)
                        | _ -> None)
                    |> Array.toList
                | _ -> [])

        for (i, tag, value) in refRows do
            match Map.tryFind (i, tag) expectedRefs with
            | Some want when want <> value -> failures.Add(sprintf "REF%d/%s 期望[%s] 实得[%s]" i tag want value)
            | None -> failures.Add(sprintf "REF%d 多了 %s" i tag)
            | _ -> ()

        if refRows.Length <> Map.count expectedRefs then
            failures.Add(sprintf "参照属性数不符：%d / %d" refRows.Length (Map.count expectedRefs))

        Report.line output "不合格" (string failures.Count)

        for f in failures do
            Report.line output "FAIL" f

        if failures.Count > 0 then
            failwithf "落盘复核未通过：%s" (String.concat " | " failures)

        Report.conclusion output "通过：序列换序、属性配置与参照值全部符合；副本保持打开"
    }
