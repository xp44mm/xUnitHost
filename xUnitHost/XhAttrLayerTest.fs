/// 全部块定义 ATTDEF 移到 attribute 图层：xUnitHost 真机小步 Fact。
/// 步骤：备份清点 → 改全部块定义 → 同步现有参照 → 保存 → 复制并打开副本 → 读副本核对。
/// 读写段不兜底打开：目标没开就直接抛错。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open AutoCADHost
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

module internal AttrLayer =

    let layerName = "attribute"

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let workDir () = Path.Combine(Path.GetTempPath(), "xUnitHost-attrlayer")
    let statePath () = Path.Combine(workDir (), "state.txt")

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string
          Defs: (string * string * string) list
          Refs: (int * string * string) list }

    let writeState (st: State) =
        Directory.CreateDirectory(workDir ()) |> ignore

        let lines =
            [ sprintf "PID=%d" st.Pid
              sprintf "TARGET=%s" st.Target
              sprintf "BACKUP=%s" st.Backup
              sprintf "STAMP=%s" st.Stamp ]
            @ (st.Defs |> List.map(fun (b, t, l) -> sprintf "DEF|%s|%s|%s" b t l))
            @ (st.Refs |> List.map(fun (i, t, v) -> sprintf "REF|%d|%s|%s" i t v))

        File.WriteAllLines(statePath (), lines, System.Text.Encoding.UTF8)

    let readState () : State =
        if not (File.Exists(statePath ())) then
            failwithf "没有状态文件 %s，先跑备份清点那一步" (statePath ())

        let lines = File.ReadAllLines(statePath ())
        let get key =
            lines
            |> Array.tryFind(fun row -> row.StartsWith(key + "="))
            |> Option.map(fun row -> row.Substring(key.Length + 1))
            |> Option.defaultValue ""

        let defs =
            lines
            |> Array.choose(fun row ->
                if not (row.StartsWith "DEF|") then None
                else
                    match row.Split([| '|' |]) with
                    | [| _; b; t; l |] -> Some(b, t, l)
                    | _ -> None)
            |> List.ofArray

        let refs =
            lines
            |> Array.choose(fun row ->
                if not (row.StartsWith "REF|") then None
                else
                    match row.Split([| '|' |]) with
                    | [| _; i; t; v |] -> Some(int i, t, v)
                    | _ -> None)
            |> List.ofArray

        { Pid = get "PID" |> int
          Target = get "TARGET"
          Backup = get "BACKUP"
          Stamp = get "STAMP"
          Defs = defs
          Refs = refs }

    let entities (blk: IAcadBlock) : IAcadEntity list =
        [ for i in 0 .. int blk.Count - 1 -> blk.Item(i) ]

    /// 块定义里的 ATTDEF 用 IAcadAttribute；INSERT 上的引用是 IAcadAttributeReference。
    let attrsOf (v: obj) : IAcadAttribute list =
        match v with
        | :? (IAcadAttribute[]) as a -> a |> Array.toList
        | :? (obj[]) as a -> a |> Array.map (fun x -> x :?> IAcadAttribute) |> Array.toList
        | _ -> failwithf "属性定义集合不是数组：%A" v

    let refAttrsOf (v: obj) : IAcadAttributeReference list =
        match v with
        | :? (IAcadAttributeReference[]) as a -> a |> Array.toList
        | :? (obj[]) as a -> a |> Array.map (fun x -> x :?> IAcadAttributeReference) |> Array.toList
        | _ -> failwithf "属性引用集合不是数组：%A" v

    /// 遍历所有块定义（含其中的 ATTDEF）。
    let allDefs (doc: IAcadDocument) : (string * IAcadAttribute) list =
        [ for i in 0 .. int doc.Blocks.Count - 1 do
              let blk = doc.Blocks.Item(i)

              for e in entities blk do
                  match e with
                  | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                      yield blk.Name, a
                  | _ -> () ]

    /// 模型空间所有 INSERT 上的属性引用。
    let allRefs (doc: IAcadDocument) : (int * string * IAcadAttributeReference) list =
        [ let mutable n = 0

          for i in 0 .. int doc.ModelSpace.Count - 1 do
              let e = doc.ModelSpace.Item(i)

              match e with
              | :? IAcadBlockReference as r ->
                  for a in refAttrsOf (r.GetAttributes()) do
                      yield n, r.Name, a

                  n <- n + 1
              | _ -> () ]

    let findDoc (app: IAcadApplication) (path: string) =
        let mutable found = null

        for i in 0 .. int app.Documents.Count - 1 do
            let d = app.Documents.Item(i) :> IAcadDocument

            if String.Equals(d.FullName, path, StringComparison.OrdinalIgnoreCase) then
                found <- d

        if isNull found then
            failwithf "目标图纸没在 acad 里打开：%s（读写段不兜底打开）" path

        found

    let attachAndFind (st: State) : Task<IAcadDocument> = task {
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        return STA.run(fun () -> findDoc app st.Target)
    }

/// 1) 备份 + 只读清点，写状态文件。
type XhAttrLayerPrepTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``属性图层 备份并清点全部块定义``() : Task = task {
        Report.title output "属性图层　备份 + 只读清点"

        let target = AttrLayer.env "XUNITHOST_DWG"
        let pidText = AttrLayer.env "XUNITHOST_ACAD_PID"

        if target = "" || pidText = "" then
            Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")

        let pid = int pidText

        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)

        let! app = AutoCADTask.GetApplicationAsync pid
        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")
        let backup = Path.Combine(AttrLayer.workDir (), sprintf "backup-%s.dwg" stamp)
        Directory.CreateDirectory(AttrLayer.workDir ()) |> ignore
        File.Copy(target, backup, true)

        let snapshot =
            STA.run(fun () ->
                let doc = AttrLayer.findDoc app target
                let lyr = doc.Layers.Item(AttrLayer.layerName)
                let defs = AttrLayer.allDefs doc |> List.map(fun (b, a) -> b, a.TagString, a.Layer)
                let refs = AttrLayer.allRefs doc |> List.map(fun (i, _, a) -> i, a.TagString, a.TextString)
                let refCount = AttrLayer.allRefs doc |> List.groupBy(fun (i, _, _) -> i) |> List.length
                let layerOk = not lyr.Lock && lyr.LayerOn && not lyr.Freeze
                defs, refs, refCount, layerOk, doc.Saved)

        let defs, refs, refCount, layerOk, saved = snapshot
        let state: AttrLayer.State =
            { Pid = pid; Target = target; Backup = backup; Stamp = stamp; Defs = defs; Refs = refs }
        AttrLayer.writeState state

        let blockCount = defs |> List.map(fun (b, _, _) -> b) |> List.distinct |> List.length
        Report.line output "目标" target
        Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
        Report.line2 output "宿主" "PID" (string pid)
        Report.line2 output "宿主" "已保存" (string saved)
        Report.line2 output "图层" AttrLayer.layerName (sprintf "存在且可用=%b" layerOk)
        Report.line2 output "清点" "ATTDEF" (sprintf "%d 个 / %d 个块" defs.Length blockCount)
        Report.line2 output "清点" "参照属性" (sprintf "%d 个 / %d 个 INSERT" refs.Length refCount)
        Report.line output "原图层" (defs |> List.map(fun (_, _, l) -> l) |> List.distinct |> String.concat ",")

        Should.equal true layerOk
        Should.equal true saved
        Should.equal 61 defs.Length
        Should.equal 73 refs.Length
        Should.equal 10 blockCount
        Should.equal 11 refCount
        Report.conclusion output (sprintf "通过：已备份并清点 %d ATTDEF / %d 参照属性" defs.Length refs.Length)
    }

/// 2) 只改所有块定义里的 ATTDEF，不保存。
type XhAttrLayerDefineTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``属性图层 改全部块定义的ATTDEF``() : Task = task {
        Report.title output "属性图层　所有块定义"

        let st = AttrLayer.readState ()
        let! doc = AttrLayer.attachAndFind st

        let changed =
            STA.run(fun () ->
                let mutable n = 0

                for blk, a in AttrLayer.allDefs doc do
                    let before = a.Layer
                    a.Layer <- AttrLayer.layerName
                    Report.line2 output (sprintf "%s/%s" blk a.TagString) "图层" (sprintf "%s→%s" before a.Layer)
                    n <- n + 1

                n)

        Should.equal 61 changed
        Report.conclusion output (sprintf "通过：%d 个块定义 ATTDEF 已移到 %s（尚未保存）" changed AttrLayer.layerName)
    }

/// 3) 同步现有参照的属性图层，值不动。
type XhAttrLayerSyncTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``属性图层 同步全部参照的属性``() : Task = task {
        Report.title output "属性图层　现有 INSERT"

        let st = AttrLayer.readState ()
        let! doc = AttrLayer.attachAndFind st

        let changed =
            STA.run(fun () ->
                let mutable n = 0

                for i, blk, a in AttrLayer.allRefs doc do
                    let before = a.Layer
                    a.Layer <- AttrLayer.layerName
                    Report.line2 output (sprintf "参照%d/%s/%s" i blk a.TagString) "图层" (sprintf "%s→%s 值=%s" before a.Layer a.TextString)
                    n <- n + 1

                n)

        Should.equal 73 changed
        Report.conclusion output (sprintf "通过：同步 %d 个属性引用的图层" changed)
    }

/// 4) 单独保存。
type XhAttrLayerSaveTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``属性图层 保存真图``() : Task = task {
        Report.title output "属性图层　保存"

        let st = AttrLayer.readState ()
        let! doc = AttrLayer.attachAndFind st
        STA.run(fun () -> doc.Save())

        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o"))
        Report.conclusion output "通过：真图已保存，下一步独立读回落盘副本"
    }

/// 5) 复制落盘文件并打开只读副本：打开单列，开完即返回。
type XhAttrLayerCopyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``属性图层 5复制并打开复核副本``() : Task = task {
        Report.title output "属性图层　复制并打开复核副本"

        let st = AttrLayer.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(AttrLayer.workDir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (AttrLayer.workDir ()) copy

        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*属性图层 6读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 6) 只读核对已打开的副本：不打开、不关闭。
type XhAttrLayerVerifyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``属性图层 6读副本核对``() : Task = task {
        Report.title output "属性图层　读已打开的副本核对"

        let st = AttrLayer.readState ()
        let copy = CopyHandoff.load (AttrLayer.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AutoCADTask.findOpenDoc app copy)

        let defs, refs =
            STA.run(fun () ->
                let d = AttrLayer.allDefs copyDoc |> List.map(fun (b, a) -> b, a.TagString, a.Layer)
                let r = AttrLayer.allRefs copyDoc |> List.map(fun (i, _, a) -> i, a.TagString, a.Layer, a.TextString)
                d, r)

        for blk, tag, lyr in defs do
            Report.line2 output (sprintf "%s/%s" blk tag) "图层" lyr
            Should.equal AttrLayer.layerName lyr

        Should.equal 61 defs.Length

        let values = st.Refs |> List.map(fun (i, t, v) -> (i, t), v) |> Map.ofList

        for i, tag, lyr, text in refs do
            let want = Map.find (i, tag) values
            Report.line2 output (sprintf "参照%d/%s" i tag) "图层/值" (sprintf "%s / %s" lyr text)
            Should.equal AttrLayer.layerName lyr
            Should.equal want text

        Should.equal 73 refs.Length
        Report.line output "副本" copy
        Report.conclusion output (sprintf "通过：落盘副本 %d/%d ATTDEF、%d/%d 参照属性均在 %s 且值未变；副本保持打开" defs.Length defs.Length refs.Length refs.Length AttrLayer.layerName)
    }
