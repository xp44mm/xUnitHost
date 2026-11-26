/// PID_ELEMENT_ROW 在 Specification(规格) 前新增 EndConnection(连接形式) 属性。
/// xUnitHost 真机小步 Fact：备份清点 → 插 ATTDEF + 让位 → 同步参照 → 保存 → 复制并打开副本 → 读副本核对。
/// 环境变量：XUNITHOST_DWG / XUNITHOST_ACAD_PID
namespace XUnitHost

open System
open System.Globalization
open System.IO
open System.Reflection
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open AutoCADHost
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

module internal SpecAttr =

    let blockName = "PID_ELEMENT_ROW"
    let newTag = "EndConnection"
    let newPrompt = "连接形式"
    let beforeTag = "Specification"
    let shiftX = 30.0
    let inv = CultureInfo.InvariantCulture

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let num (d: float) = d.ToString("0.####", inv)

    let workDir () = Path.Combine(Path.GetTempPath(), "xUnitHost-specattr")
    let statePath () = Path.Combine(workDir (), "state.txt")
    let probePath stamp = Path.Combine(workDir (), sprintf "probe-%s.txt" stamp)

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
        if not (File.Exists(statePath ())) then
            failwithf "没有状态文件 %s" (statePath ())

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

    /// COM 属性按名字取/设，避开编译期接口成员差异。
    let rawGet (name: string) (o: obj) =
        o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, [||])

    let rawSet (name: string) (value: obj) (o: obj) =
        o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, [| value |]) |> ignore

    let copyRaw (names: string list) (src: obj) (dst: obj) =
        for name in names do
            rawSet name (rawGet name src) dst

    let prop (name: string) (o: obj) =
        try
            match rawGet name o with
            | null -> "<null>"
            | v -> string v
        with ex -> "<ERR " + ex.GetType().Name + ">"

    let coord (v: obj) (index: int) =
        match v with
        | :? (float[]) as a when a.Length > index -> a.[index]
        | :? (double[]) as a when a.Length > index -> a.[index]
        | :? (obj[]) as a when a.Length > index -> Convert.ToDouble(a.[index], inv)
        | _ -> failwithf "坐标不是数值数组：%A" v

    let xyz (v: obj) = coord v 0, coord v 1, coord v 2

    let ptText (v: obj) =
        let x, y, z = xyz v
        sprintf "%s,%s,%s" (num x) (num y) (num z)

    let entities (blk: IAcadBlock) : IAcadEntity list =
        [ for i in 0 .. int blk.Count - 1 -> blk.Item(i) ]

    let attrsOf (blk: IAcadBlock) : IAcadAttribute list =
        entities blk
        |> List.choose (function
            | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" -> Some a
            | _ -> None)

    let refAttrsOf (v: obj) : IAcadAttributeReference list =
        match v with
        | :? (IAcadAttributeReference[]) as a -> a |> Array.toList
        | :? (obj[]) as a -> a |> Array.map (fun x -> x :?> IAcadAttributeReference) |> Array.toList
        | _ -> failwithf "属性引用集合不是数组：%A" v

    let refsOf (doc: IAcadDocument) =
        [ for i in 0 .. int doc.ModelSpace.Count - 1 do
              match doc.ModelSpace.Item(i) with
              | :? IAcadBlockReference as r when r.Name = blockName ->
                  yield i, ptText r.InsertionPoint, (refAttrsOf (r.GetAttributes()) |> List.map (fun a -> a.TagString, a.TextString))
              | _ -> () ]

    let findDoc (app: IAcadApplication) (path: string) =
        let mutable found = null : IAcadDocument

        for i in 0 .. int app.Documents.Count - 1 do
            let d = app.Documents.Item(i) :> IAcadDocument

            if
                String.Equals(d.FullName.Replace('/', '\\'), path.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase)
                && (isNull found || (found.ReadOnly && not d.ReadOnly))
            then
                found <- d

        if isNull found then
            failwithf "目标图纸没在 acad 里打开：%s" path

        found

    let attachAndFind (st: State) : Task<IAcadDocument> = task {
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        return STA.run(fun () -> findDoc app st.Target)
    }

    let dump (doc: IAcadDocument) =
        let rows = ResizeArray<string>()
        let blk = doc.Blocks.Item(blockName)
        let es = entities blk
        rows.Add(sprintf "DOC|%s|SAVED=%b|READONLY=%b" doc.FullName doc.Saved doc.ReadOnly)
        rows.Add(sprintf "BLOCK|%s|ENTITIES=%d" blk.Name es.Length)

        let mutable i = 0

        for e in es do
            match e with
            | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                let fields =
                    [ "Tag", a.TagString
                      "Prompt", prop "PromptString" a
                      "Value", a.TextString
                      "Layer", a.Layer
                      "Style", prop "StyleName" a
                      "Height", num (float a.Height)
                      "IP", ptText a.InsertionPoint
                      "Align", string (int a.Alignment)
                      "AT", ptText a.TextAlignmentPoint
                      "Mode", prop "Mode" a
                      "FieldLength", prop "FieldLength" a
                      "Rotation", prop "Rotation" a
                      "Oblique", prop "ObliqueAngle" a
                      "Invisible", prop "Invisible" a
                      "Handle", a.Handle ]

                fields |> List.iter (fun (k, v) -> rows.Add(sprintf "ATT|%d|%s=%s" i k v))
                i <- i + 1
            | :? IAcadLine as l -> rows.Add(sprintf "LINE|%s|%s|%s" l.Layer (ptText l.StartPoint) (ptText l.EndPoint))
            | other -> rows.Add(sprintf "ENT|%s|%s" other.EntityName other.Layer)

        for i, basePt, vals in refsOf doc do
            rows.Add(sprintf "REF|%d|%s|%s" i basePt (vals |> List.map (fun (k, v) -> k + "=" + v) |> String.concat ";"))

        rows.Add(sprintf "END|ATT=%d|REF=%d" i (refsOf doc).Length)
        List.ofSeq rows

/// 1) 备份 + 只读清点，写状态与明细。
type XhSpecAttrProbeTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``规格属性 1备份并只读清点块定义``() : Task = task {
        Report.title output "规格属性　备份 + 只读清点"
        let target = SpecAttr.env "XUNITHOST_DWG"
        let pidText = SpecAttr.env "XUNITHOST_ACAD_PID"
        if target = "" || pidText = "" then Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")
        let pid = int pidText
        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)
        let! app = AutoCADTask.GetApplicationAsync pid
        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")
        Directory.CreateDirectory(SpecAttr.workDir ()) |> ignore
        let backup = Path.Combine(SpecAttr.workDir (), sprintf "backup-%s.dwg" stamp)
        File.Copy(target, backup, true)
        let rows = STA.run(fun () -> SpecAttr.dump (SpecAttr.findDoc app target))
        let probe = SpecAttr.probePath stamp
        File.WriteAllLines(probe, rows, UTF8Encoding(true))
        SpecAttr.writeState { Pid = pid; Target = target; Backup = backup; Stamp = stamp }
        let atts = rows |> List.filter (fun r -> r.StartsWith "ATT|")
        Report.line output "目标" target
        Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
        Report.line output "明细" probe
        Report.line2 output "清点" "属性字段行" (string atts.Length)
        for r in rows do Report.line output "DUMP" r
        Should.equal true (atts.Length > 0)
        Report.conclusion output "通过：已备份并导出块定义明细"
    }

/// 2) 新增 EndConnection/连接形式，放在 Specification 前；让位原有两列并补列边界。不保存。
type XhSpecAttrInsertTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``规格属性 2在规格列前插入EndConnection``() : Task = task {
        Report.title output "连接形式属性　插 ATTDEF + 让位"
        let st = SpecAttr.readState ()
        let! doc = SpecAttr.attachAndFind st

        let addedInfo =
            STA.run(fun () ->
                let blk = doc.Blocks.Item(SpecAttr.blockName)
                let atts = SpecAttr.attrsOf blk

                if atts |> List.exists (fun a -> a.TagString = SpecAttr.newTag) then
                    failwith "块里已有 EndConnection，勿重复插入"

                let spec = atts |> List.find (fun a -> a.TagString = SpecAttr.beforeTag)
                let oldIP = spec.InsertionPoint
                let oldAT = spec.TextAlignmentPoint

                let added =
                    blk.AddAttribute(
                        float spec.Height,
                        enum<AcAttributeMode> (int spec.Mode),
                        SpecAttr.newPrompt,
                        oldIP,
                        SpecAttr.newTag,
                        SpecAttr.newTag
                    ) :> IAcadAttribute

                SpecAttr.copyRaw [ "StyleName"; "Mode"; "FieldLength"; "Rotation"; "ObliqueAngle"; "Invisible" ] spec added
                SpecAttr.rawSet "PromptString" SpecAttr.newPrompt added
                added.Height <- spec.Height
                added.Layer <- spec.Layer
                added.Alignment <- spec.Alignment
                added.TextAlignmentPoint <- oldAT

                for a in atts do
                    if a.TagString = "Specification" || a.TagString = "Remark" then
                        let x, y, z = SpecAttr.xyz a.InsertionPoint
                        a.InsertionPoint <- box [| x + SpecAttr.shiftX; y; z |]
                        let ax, ay, az = SpecAttr.xyz a.TextAlignmentPoint
                        a.TextAlignmentPoint <- box [| ax + SpecAttr.shiftX; ay; az |]
                        Report.line2 output a.TagString "平移+30" (sprintf "IP=%s AT=%s" (SpecAttr.ptText a.InsertionPoint) (SpecAttr.ptText a.TextAlignmentPoint))

                // 右边界 200→230；顶/底线 200→230；在 206 补一条列分隔线
                for e in SpecAttr.entities blk do
                    match e with
                    | :? IAcadLine as l ->
                        let x1, y1, _ = SpecAttr.xyz l.StartPoint
                        let x2, y2, _ = SpecAttr.xyz l.EndPoint

                        if abs x1 < 0.000001 && abs (x2 - 200.0) < 0.000001 && abs (y1 - y2) < 0.000001 then
                            l.EndPoint <- box [| 230.0; y2; 0.0 |]
                        elif abs (x1 - 200.0) < 0.000001 && abs (x2 - 200.0) < 0.000001 then
                            l.StartPoint <- box [| 230.0; y1; 0.0 |]
                            l.EndPoint <- box [| 230.0; y2; 0.0 |]
                    | _ -> ()

                let divider = blk.AddLine(box [| 206.0; 0.0; 0.0 |], box [| 206.0; 4.0; 0.0 |])
                divider.Layer <- "0"
                added.Handle, SpecAttr.ptText oldIP, SpecAttr.ptText oldAT, added.TagString, SpecAttr.prop "PromptString" added)

        let handle, ip, at, tag, prompt = addedInfo
        Report.line2 output "新属性" tag (sprintf "HANDLE=%s PROMPT=%s IP=%s AT=%s" handle prompt ip at)
        Report.conclusion output "通过：新属性已就位，Specification/Remark 各右移 30，尚未保存"
    }

/// 3) 用 ATTSYNC 把新属性同步到现有 INSERT；核对引用属性数。
type XhSpecAttrSyncTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``规格属性 3同步已有参照的新属性``() : Task = task {
        Report.title output "连接形式属性　ATTSYNC 同步参照"
        let st = SpecAttr.readState ()
        let! doc = SpecAttr.attachAndFind st
        let before = STA.run(fun () -> SpecAttr.refsOf doc |> List.map (fun (i, _, vals) -> i, vals.Length))
        let! reply = AutoCADTask.sendCommandAsync EventPair.defaults doc "_.ATTSYNC\nN\nPID_ELEMENT_ROW\n"
        let after = STA.run(fun () -> SpecAttr.refsOf doc)
        Report.line output "命令回执" reply

        for i, basePt, vals in after do
            let hit = vals |> List.tryFind (fun (k, _) -> k = SpecAttr.newTag)
            Report.line2 output (sprintf "参照%d" i) "属性数" (sprintf "%d→%d BASE=%s NEW=%s" (before |> List.find (fun (j, _) -> j = i) |> snd) vals.Length basePt (string hit))

        Should.equal before.Length after.Length
        Report.conclusion output "通过：ATTSYNC 已执行，下一步单独保存"
    }

/// 4) 单独保存。
type XhSpecAttrSaveTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``规格属性 4保存真图``() : Task = task {
        Report.title output "连接形式属性　保存"
        let st = SpecAttr.readState ()
        let! doc = SpecAttr.attachAndFind st
        STA.run(fun () -> doc.Save())
        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o", SpecAttr.inv))
        Report.conclusion output "通过：真图已保存，下一步从落盘副本独立复核"
    }

/// 5) 复制落盘文件并打开副本：打开单列，开完即返回。
type XhSpecAttrCopyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``规格属性 5复制并打开复核副本``() : Task = task {
        Report.title output "连接形式属性　复制并打开复核副本"
        let st = SpecAttr.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(SpecAttr.workDir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (SpecAttr.workDir ()) copy
        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*规格属性 6读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 6) 只读核对已打开的副本：不打开、不关闭。
type XhSpecAttrVerifyTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``规格属性 6读副本核对``() : Task = task {
        Report.title output "连接形式属性　读已打开的副本核对"
        let st = SpecAttr.readState ()
        let copy = CopyHandoff.load (SpecAttr.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AutoCADTask.findOpenDoc app copy)

        let rows = STA.run(fun () -> SpecAttr.dump copyDoc)
        let attRow i key =
            rows
            |> List.tryPick (fun r ->
                match r.Split([| '|' |]) with
                | [| "ATT"; n; kv |] when n = string i && kv.StartsWith(key + "=") -> Some(kv.Substring(key.Length + 1))
                | _ -> None)
            |> Option.defaultValue "<缺>"

        let tags =
            [ for i in 0 .. 12 -> attRow i "Tag" ]

        let indexOf tag =
            tags |> List.tryFindIndex ((=) tag) |> Option.defaultValue -1

        let attBy tag key =
            let i = indexOf tag
            if i < 0 then "<缺>" else attRow i key

        Report.line output "副本" copy
        Report.line2 output "清点" "属性数" (string tags.Length)
        Report.line2 output "清点" "Tag序列" (String.concat ";" tags)

        let failures = ResizeArray<string>()

        if tags.Length <> 13 || indexOf SpecAttr.newTag < 0 || indexOf "Specification" < 0 || indexOf "Remark" < 0 then
            failures.Add(sprintf "属性序列不符：%s" (String.concat ";" tags))

        for key, want in [ "Prompt", SpecAttr.newPrompt; "Layer", "attribute"; "Style", "Standard"; "Height", "3"; "AT", "161,2,0"; "Mode", "16"; "Align", "10"; "FieldLength", "30" ] do
            let got = attBy SpecAttr.newTag key
            Report.line2 output "新属性" key (sprintf "期望=%s 实得=%s" want got)

            if got <> want then
                failures.Add(sprintf "EndConnection/%s 期望[%s] 实得[%s]" key want got)

        Report.line2 output "新属性" "IP(ATTSYNC重算)" (attBy SpecAttr.newTag "IP")

        let specIP = attBy "Specification" "IP"
        let specAT = attBy "Specification" "AT"
        let remarkIP = attBy "Remark" "IP"

        if specIP <> "181.4,0.5,0" || specAT <> "191,2,0" || remarkIP <> "212.4,0.5,0" then
            failures.Add(sprintf "让位不符 Specification IP=%s AT=%s Remark IP=%s" specIP specAT remarkIP)

        let newAtX = attBy SpecAttr.newTag "AT" |> fun s -> s.Split([| ',' |]).[0] |> float
        let specAtX = specAT.Split([| ',' |]).[0] |> float

        if not (newAtX < specAtX) then
            failures.Add(sprintf "新属性未在规格前：AT x=%s / 规格 x=%s" (SpecAttr.num newAtX) (SpecAttr.num specAtX))

        let verticals =
            rows
            |> List.choose (fun r ->
                match r.Split([| '|' |]) with
                | [| "LINE"; _; p1; p2 |] ->
                    let x1, _, _ = SpecAttr.xyz (box (p1.Split([| ',' |]) |> Array.map float))
                    let x2, _, _ = SpecAttr.xyz (box (p2.Split([| ',' |]) |> Array.map float))
                    if abs (x1 - x2) < 0.000001 then Some x1 else None
                | _ -> None)

        for x in [ 206.0; 230.0 ] do
            if not (verticals |> List.exists (fun v -> abs (v - x) < 0.0001)) then
                failures.Add(sprintf "缺竖线 x=%s" (SpecAttr.num x))

        let refs = SpecAttr.refsOf copyDoc

        for i, _, vals in refs do
            let found = vals |> List.tryFind (fun (k, _) -> k = SpecAttr.newTag)
            Report.line2 output (sprintf "参照%d" i) "新属性" (string found)

            match found with
            | None -> failures.Add(sprintf "参照%d 缺 EndConnection" i)
            | Some (_, v) when v <> SpecAttr.newTag -> failures.Add(sprintf "参照%d EndConnection 期望[%s]，实得[%s]" i SpecAttr.newTag v)
            | _ -> ()

        Should.equal 2 refs.Length
        Should.equal 0 failures.Count

        for f in failures do
            Report.line output "差异" f

        Report.conclusion output "通过：落盘副本 13 属性 / 2 参照全部符合；副本保持打开"
    }
