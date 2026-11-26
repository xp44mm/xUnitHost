/// PID_ELEMENT_ROW 块定义属性居中：xUnitHost 真机小步 Fact。
/// 环境：XUNITHOST_DWG=目标图纸，XUNITHOST_ACAD_PID=活着的 acad。
/// 步骤：备份清点 → 改定义 → 同步参照 → 保存 → 复制并打开副本 → 读副本核对。
/// 读写段不兜底打开：目标没开就直接抛错，由编排层补一次打开再重跑。
namespace XUnitHost

open System
open System.Globalization
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open AutoCADHost
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

module internal AttrCenter =

    let blockName = "PID_ELEMENT_ROW"
    let inv = CultureInfo.InvariantCulture
    let middleCenter = enum<AcAlignment> 10

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let num (d: float) = d.ToString("0.####", inv)

    let workDir () = Path.Combine(Path.GetTempPath(), "xUnitHost-attrcenter")
    let statePath () = Path.Combine(workDir (), "state.txt")

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string
          RefValues: (int * string * string) list }

    let writeState (st: State) =
        Directory.CreateDirectory(workDir ()) |> ignore

        let lines =
            [ sprintf "PID=%d" st.Pid
              sprintf "TARGET=%s" st.Target
              sprintf "BACKUP=%s" st.Backup
              sprintf "STAMP=%s" st.Stamp ]
            @ (st.RefValues
               |> List.map(fun (i, tag, text) -> sprintf "REFVAL|%d|%s|%s" i tag text))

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

        let pid = get "PID" |> int
        let target = get "TARGET"
        let backup = get "BACKUP"
        let stamp = get "STAMP"

        let values =
            lines
            |> Array.choose(fun row ->
                if not (row.StartsWith "REFVAL|") then
                    None
                else
                    match row.Split([| '|' |]) with
                    | [| _; i; tag; text |] -> Some(int i, tag, text)
                    | _ -> None)
            |> List.ofArray

        { Pid = pid
          Target = target
          Backup = backup
          Stamp = stamp
          RefValues = values }

    /// 坐标从 COM 的 Variant 数组里取，既接受 float[] 也接受 obj[]。
    let coord (v: obj) (index: int) =
        match v with
        | :? (float[]) as a when a.Length > index -> a.[index]
        | :? (double[]) as a when a.Length > index -> a.[index]
        | :? (obj[]) as a when a.Length > index -> Convert.ToDouble(a.[index], inv)
        | _ -> failwithf "坐标不是数值数组：%A" v

    let xyz (v: obj) = coord v 0, coord v 1, coord v 2

    let entities (blk: IAcadBlock) : IAcadEntity list =
        [ for i in 0 .. int blk.Count - 1 -> blk.Item(i) ]

    /// 块定义里的 ATTDEF 用 IAcadAttribute；INSERT 上的引用是另一个接口。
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

    let blockOf (doc: IAcadDocument) : IAcadBlock = doc.Blocks.Item(blockName)

    /// 用块定义里的竖线求列边界，用竖线两端求行高中心；不写死坐标。
    let geometry (es: IAcadEntity list) =
        let verticals =
            es
            |> List.choose(function
                | :? IAcadLine as l ->
                    let x1, y1, _ = xyz l.StartPoint
                    let x2, y2, _ = xyz l.EndPoint
                    if abs (x1 - x2) < 0.000001 then Some(x1, y1, y2)
                    else None
                | _ -> None)

        let xs = verticals |> List.map(fun (x, _, _) -> x) |> List.distinct |> List.sort
        let ys = verticals |> List.collect(fun (_, y1, y2) -> [ y1; y2 ])
        let y0 = ys |> List.min
        let y1 = ys |> List.max
        xs, (y0 + y1) / 2.0

    let cellIndex (xs: float list) (x: float) =
        let mutable found = -1

        for i in 0 .. xs.Length - 2 do
            if x >= xs.[i] && x < xs.[i + 1] then found <- i

        if found < 0 then xs.Length - 2 else found

    let centers (xs: float list) (cy: float) =
        [ for i in 0 .. xs.Length - 2 -> (xs.[i] + xs.[i + 1]) / 2.0, cy ]

    /// 按当前插入点落在哪个列区间，把属性与单元格对应起来。
    let cellOf (xs: float list) (cy: float) (a: IAcadAttribute) =
        let x, _, _ = xyz a.InsertionPoint
        centers xs cy |> List.item(cellIndex xs x)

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

    /// 参照序号 + INSERT 基点 + 该参照上的属性引用。
    let refsWithBase (doc: IAcadDocument) : (int * (float * float * float) * IAcadAttributeReference) list =
        [ let mutable n = 0

          for i in 0 .. int doc.ModelSpace.Count - 1 do
              let e = doc.ModelSpace.Item(i)

              match e with
              | :? IAcadBlockReference as r when r.Name = blockName ->
                  let basePt = xyz r.InsertionPoint

                  for a in refAttrsOf (r.GetAttributes()) do
                      yield n, basePt, a

                  n <- n + 1
              | _ -> () ]

    let refAttrs (doc: IAcadDocument) : (int * IAcadAttributeReference) list =
        refsWithBase doc |> List.map(fun (i, _, a) -> i, a)

/// 1) 备份 + 只读清点，写状态文件。
type XhAttrCenterPrepTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行属性居中 备份并清点块定义与两个参照``() : Task = task {
        Report.title output "表行属性居中　备份 + 只读清点"

        let target = AttrCenter.env "XUNITHOST_DWG"
        let pidText = AttrCenter.env "XUNITHOST_ACAD_PID"

        if target = "" || pidText = "" then
            Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")

        let pid = int pidText

        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)

        let! app = AutoCADTask.GetApplicationAsync pid
        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")
        let backup = Path.Combine(AttrCenter.workDir (), sprintf "backup-%s.dwg" stamp)
        Directory.CreateDirectory(AttrCenter.workDir ()) |> ignore
        File.Copy(target, backup, true)

        let snapshot =
            STA.run(fun () ->
                let doc = AttrCenter.findDoc app target
                let es = AttrCenter.entities (AttrCenter.blockOf doc)
                let xs, cy = AttrCenter.geometry es

                let defs =
                    es
                    |> List.choose(function
                        | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                            let cx, y = AttrCenter.cellOf xs cy a
                            Some(a.TagString, cx, y, int a.Alignment)
                        | _ -> None)

                let vals =
                    AttrCenter.refAttrs doc
                    |> List.map(fun (i, a) -> i, a.TagString, a.TextString)

                let refs =
                    AttrCenter.refAttrs doc
                    |> List.groupBy fst
                    |> List.length

                xs, cy, defs, vals, refs, doc.Saved)

        let xs, cy, defs, vals, refs, saved = snapshot
        let state: AttrCenter.State = { Pid = pid; Target = target; Backup = backup; Stamp = stamp; RefValues = vals }
        AttrCenter.writeState state

        Report.line output "目标" target
        Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
        Report.line2 output "宿主" "PID" (string pid)
        Report.line2 output "宿主" "已保存" (string saved)
        Report.line output "列边界" (xs |> List.map AttrCenter.num |> String.concat ",")
        Report.line output "行中心Y" (AttrCenter.num cy)
        Report.line output "参照数" (string refs)
        Report.line2 output "块定义" "属性数" (string defs.Length)

        for tag, cx, y, align in defs do
            Report.line2 output "属性" tag (sprintf "中心=(%s,%s) 对齐=%d" (AttrCenter.num cx) (AttrCenter.num y) align)

        Should.equal 12 defs.Length
        Should.equal 2 refs
        Should.equal true saved
        Report.conclusion output (sprintf "通过：已备份并清点 12 属性 / 2 参照，状态在 %s" (AttrCenter.statePath ()))
    }

/// 2) 只改块定义，不保存。
type XhAttrCenterDefineTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行属性居中 改块定义十二个属性为中心对齐``() : Task = task {
        Report.title output "表行属性居中　块定义 12 个 ATTDEF"

        let st = AttrCenter.readState ()
        let! doc = AttrCenter.attachAndFind st

        let changed =
            STA.run(fun () ->
                let es = AttrCenter.entities (AttrCenter.blockOf doc)
                let xs, cy = AttrCenter.geometry es
                let mutable n = 0

                for e in es do
                    match e with
                    | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                        let cx, y = AttrCenter.cellOf xs cy a
                        let before = int a.Alignment
                        a.Alignment <- AttrCenter.middleCenter
                        a.TextAlignmentPoint <- box [| cx; y; 0.0 |]
                        Report.line2 output a.TagString "定义" (sprintf "%d→10, 对齐点=(%s,%s)" before (AttrCenter.num cx) (AttrCenter.num y))
                        n <- n + 1
                    | _ -> ()

                n)

        Should.equal 12 changed
        Report.conclusion output (sprintf "通过：块定义 %d 个属性已居中（尚未保存）" changed)
    }

/// 3) 同步两个参照：ATTSYNC 命令行在本机不生效，按定义坐标直接改引用属性。
type XhAttrCenterSyncTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行属性居中 同步两个参照的十二个属性``() : Task = task {
        Report.title output "表行属性居中　模型空间 2 个 INSERT"

        let st = AttrCenter.readState ()
        let! doc = AttrCenter.attachAndFind st

        let changed =
            STA.run(fun () ->
                let es = AttrCenter.entities (AttrCenter.blockOf doc)
                let xs, cy = AttrCenter.geometry es

                let defCenters =
                    es
                    |> List.choose(function
                        | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                            let x, y, _ = AttrCenter.xyz a.TextAlignmentPoint
                            Some(a.TagString, (x, y))
                        | _ -> None)
                    |> Map.ofList

                let mutable n = 0

                for i, basePt, a in AttrCenter.refsWithBase doc do
                    let cx, cyLocal = Map.find a.TagString defCenters
                    let bx, by, _ = basePt
                    let before = int a.Alignment
                    a.Alignment <- AttrCenter.middleCenter
                    a.TextAlignmentPoint <- box [| bx + cx; by + cyLocal; 0.0 |]
                    Report.line2 output (sprintf "参照%d/%s" i a.TagString) "同步" (sprintf "%d→10, 值=%s" before a.TextString)
                    n <- n + 1

                n)

        Should.equal 24 changed
        Report.conclusion output (sprintf "通过：同步 %d 个引用属性" changed)
    }

/// 4) 单独保存。
type XhAttrCenterSaveTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行属性居中 保存真图``() : Task = task {
        Report.title output "表行属性居中　保存"

        let st = AttrCenter.readState ()
        let! doc = AttrCenter.attachAndFind st
        STA.run(fun () -> doc.Save())

        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o", AttrCenter.inv))
        Report.conclusion output "通过：真图已保存，下一步独立读回落盘副本"
    }

/// 5) 复制落盘文件并打开只读副本：打开单列，开完即返回。
type XhAttrCenterCopyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行属性居中 5复制并打开复核副本``() : Task = task {
        Report.title output "表行属性居中　复制并打开复核副本"

        let st = AttrCenter.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(AttrCenter.workDir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then
            failwith "打开返回空文档对象"

        CopyHandoff.save (AttrCenter.workDir ()) copy

        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line output "打开" "已等到 EndOpen；不再读文档属性"
        Report.line output "下一步" "-method \"*表行属性居中 6读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 6) 只读核对已打开的副本：不打开、不关闭。
type XhAttrCenterVerifyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行属性居中 6读副本核对``() : Task = task {
        Report.title output "表行属性居中　读已打开的副本核对"

        let st = AttrCenter.readState ()
        let copy = CopyHandoff.load (AttrCenter.workDir ())
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copyDoc = STA.run(fun () -> AttrCenter.findDoc app copy)

        let result =
            STA.run(fun () ->
                let es = AttrCenter.entities (AttrCenter.blockOf copyDoc)
                let xs, cy = AttrCenter.geometry es

                let defs =
                    es
                    |> List.choose(function
                        | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                            let want = AttrCenter.cellOf xs cy a
                            let got = AttrCenter.xyz a.TextAlignmentPoint |> fun (x, y, _) -> x, y
                            Some(a.TagString, want, got, int a.Alignment)
                        | _ -> None)

                let refs = AttrCenter.refAttrs copyDoc
                defs, refs)

        let defs, refs = result

        for tag, want, got, align in defs do
            Report.line2 output "定义" tag (sprintf "期望=(%s,%s) 实得=(%s,%s) 对齐=%d" (AttrCenter.num (fst want)) (AttrCenter.num (snd want)) (AttrCenter.num (fst got)) (AttrCenter.num (snd got)) align)

        Should.equal 12 defs.Length
        Should.equal true (defs |> List.forall(fun (_, want, got, align) -> align = 10 && abs (fst want - fst got) < 0.0001 && abs (snd want - snd got) < 0.0001))

        let valueMap =
            st.RefValues
            |> List.map(fun (i, tag, text) -> (i, tag), text)
            |> Map.ofList

        for i, a in refs do
            let wantText = Map.find (i, a.TagString) valueMap
            Report.line2 output (sprintf "参照%d" i) a.TagString (sprintf "值=%s 对齐=%d" a.TextString (int a.Alignment))
            Should.equal wantText a.TextString
            Should.equal 10 (int a.Alignment)

        Should.equal 24 refs.Length
        Report.line output "副本" copy
        Report.conclusion output "通过：落盘副本 12/12 定义居中、24/24 参照属性居中且值未变；副本保持打开"
    }
