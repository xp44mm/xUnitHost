/// 把 Excel 氨区第 26-33 行写入 PID－rev04.dwg 的 PID_ELEMENT_ROW 块参照。
/// 小步 Fact：备份 → 打开 → 只读探查 → 插参照 → 保存 → 复制并打开副本 → 读副本核对。
/// 打开、关闭各自单列；读写段不兜底开关文件：目标没开就由编排层补一次打开。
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

module internal PidRow =

    let blockName = "PID_ELEMENT_ROW"
    let inv = CultureInfo.InvariantCulture

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let num (d: float) = d.ToString("0.####", inv)

    let workDir () = Path.Combine(Path.GetTempPath(), "xUnitHost-pidrow")
    let statePath () = Path.Combine(workDir (), "state.txt")
    let probePath stamp = Path.Combine(workDir (), sprintf "probe-%s.txt" stamp)

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string }

    let writeState (st: State) =
        Directory.CreateDirectory(workDir ()) |> ignore

        let lines =
            [ sprintf "PID=%d" st.Pid
              sprintf "TARGET=%s" st.Target
              sprintf "BACKUP=%s" st.Backup
              sprintf "STAMP=%s" st.Stamp ]

        File.WriteAllLines(statePath (), lines, UTF8Encoding(true))

    let readState () : State =
        if not (File.Exists(statePath ())) then
            failwithf "没有状态文件 %s，先跑备份探查那一步" (statePath ())

        let lines = File.ReadAllLines(statePath ())

        let get key =
            lines
            |> Array.tryFind(fun row -> row.StartsWith(key + "="))
            |> Option.map(fun row -> row.Substring(key.Length + 1))
            |> Option.defaultValue ""

        { Pid = get "PID" |> int
          Target = get "TARGET"
          Backup = get "BACKUP"
          Stamp = get "STAMP" }

    let coord (v: obj) (index: int) =
        match v with
        | :? (float[]) as a when a.Length > index -> a.[index]
        | :? (double[]) as a when a.Length > index -> a.[index]
        | :? (obj[]) as a when a.Length > index -> Convert.ToDouble(a.[index], inv)
        | _ -> failwithf "坐标不是数值数组：%A" v

    let xyz (v: obj) = coord v 0, coord v 1, coord v 2

    let entities (blk: IAcadBlock) : IAcadEntity list =
        [ for i in 0 .. int blk.Count - 1 -> blk.Item(i) ]

    let refAttrsOf (v: obj) : IAcadAttributeReference list =
        match v with
        | :? (IAcadAttributeReference[]) as a -> a |> Array.toList
        | :? (obj[]) as a -> a |> Array.map (fun x -> x :?> IAcadAttributeReference) |> Array.toList
        | _ -> failwithf "属性引用集合不是数组：%A" v

    let tryBounding (e: IAcadEntity) =
        try
            let mutable mn = box [| 0.0; 0.0; 0.0 |]
            let mutable mx = box [| 0.0; 0.0; 0.0 |]
            e.GetBoundingBox(&mn, &mx)
            let x0, y0, _ = xyz mn
            let x1, y1, _ = xyz mx
            sprintf "%s,%s" (num x0) (num y0), sprintf "%s,%s" (num x1) (num y1)
        with ex -> "ERR", ex.Message.Replace('|', '/')

    let findDocOpt (app: IAcadApplication) (path: string) =
        let mutable found = null: IAcadDocument

        for i in 0 .. int app.Documents.Count - 1 do
            let d = app.Documents.Item(i) :> IAcadDocument

            let a = d.FullName.Replace('/', '\\')
            let b = path.Replace('/', '\\')

            if String.Equals(a, b, StringComparison.OrdinalIgnoreCase) then
                if isNull found || (found.ReadOnly && not d.ReadOnly) then
                    found <- d

        found

    let findDoc (app: IAcadApplication) (path: string) = AutoCADTask.findOpenDoc app path

    let attachAndFind (st: State) : Task<IAcadDocument> = task {
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        return STA.run(fun () -> findDoc app st.Target)
    }

    /// 只读导出：文档身份、块定义、模型空间分布、已有参照。
    let collect (doc: IAcadDocument) =
        let rows = ResizeArray<string>()

        let docs =
            [ for i in 0 .. int doc.Application.Documents.Count - 1 ->
                let d = doc.Application.Documents.Item(i) :> IAcadDocument
                d.Name ]
            |> String.concat ";"

        rows.Add(sprintf "DOCS|%s" docs)
        rows.Add(sprintf "DOC|%s|SAVED=%b" doc.FullName doc.Saved)

        let exMin = doc.GetVariable("EXTMIN")
        let exMax = doc.GetVariable("EXTMAX")
        let ax0, ay0, _ = xyz exMin
        let ax1, ay1, _ = xyz exMax
        rows.Add(sprintf "EXT|%s,%s|%s,%s" (num ax0) (num ay0) (num ax1) (num ay1))

        let mutable blkFound = false

        for i in 0 .. int doc.Blocks.Count - 1 do
            let blk = doc.Blocks.Item(i)

            if blk.Name = blockName then
                blkFound <- true
                let es = entities blk
                rows.Add(sprintf "BLOCK|%s|ENTITIES=%d" blk.Name es.Length)

                for e in es do
                    match e with
                    | :? IAcadLine as l ->
                        let x0, y0, _ = xyz l.StartPoint
                        let x1, y1, _ = xyz l.EndPoint
                        rows.Add(sprintf "BENT|LINE|%s|%s,%s|%s,%s" l.Layer (num x0) (num y0) (num x1) (num y1))
                    | :? IAcadAttribute as a when a.EntityName = "AcDbAttributeDefinition" ->
                        let ix, iy, _ = xyz a.InsertionPoint
                        rows.Add(sprintf "BENT|ATT|%s|TAG=%s|TEXT=%s|H=%s|ALIGN=%d|AT=%s|IP=%s,%s" a.Layer a.TagString a.TextString (num (float a.Height)) (int a.Alignment) (let x, y, _ = xyz a.TextAlignmentPoint in sprintf "%s,%s" (num x) (num y)) (num ix) (num iy))
                    | _ -> rows.Add(sprintf "BENT|%s|%s" e.EntityName e.Layer)

        if not blkFound then rows.Add(sprintf "BLOCK|MISSING|%s" blockName)

        rows.Add(sprintf "MS|COUNT=%d" (int doc.ModelSpace.Count))

        let mutable refNo = -1

        for i in 0 .. int doc.ModelSpace.Count - 1 do
            let e = doc.ModelSpace.Item(i)
            let lo, hi = tryBounding e

            match e with
            | :? IAcadBlockReference as r ->
                let bx, by, _ = xyz r.InsertionPoint
                rows.Add(sprintf "MENT|%s|%s|%s|%s|NAME=%s|BASE=%s,%s" e.EntityName e.Layer lo hi r.Name (num bx) (num by))

                if r.Name = blockName then
                    refNo <- refNo + 1

                    for a in refAttrsOf (r.GetAttributes()) do
                        rows.Add(sprintf "REF|%d|%s|%s" refNo a.TagString a.TextString)
            | _ -> rows.Add(sprintf "MENT|%s|%s|%s|%s" e.EntityName e.Layer lo hi)

        rows.Add(sprintf "REFS|COUNT=%d" (refNo + 1))
        List.ofSeq rows

/// 0) 列出 acad 中所有打开的图纸及其只读状态（诊断保存失败）。
type XhPidRowDocListTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 0列出图纸文档``() : Task = task {
        Report.title output "表行写入　列出 acad 文档"

        let pidText = PidRow.env "XUNITHOST_ACAD_PID"

        if pidText = "" then Assert.Skip("要设 XUNITHOST_ACAD_PID")

        let! app = AutoCADTask.GetApplicationAsync(int pidText)

        let rows =
            STA.run(fun () ->
                [ for i in 0 .. int app.Documents.Count - 1 do
                      let d = app.Documents.Item(i) :> IAcadDocument
                      yield sprintf "%s|READONLY=%b|SAVED=%b" d.FullName d.ReadOnly d.Saved ])

        Report.line2 output "宿主" "PID" pidText
        Report.line2 output "文档数" "" (string rows.Length)

        for r in rows do
            Report.line output "文档" r

        Report.conclusion output "通过：已列出 acad 全部文档"
    }

/// 0b) 关掉探查时自己以只读方式打开的那份图纸，丢弃内存改动；不碰用户原有可写文档。
type XhPidRowCloseReadOnlyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 0b关闭探查的只读文档``() : Task = task {
        Report.title output "表行写入　关闭探查只读文档"

        let st = PidRow.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid

        let targets =
            STA.run(fun () ->
                [ for i in 0 .. int app.Documents.Count - 1 do
                      let d = app.Documents.Item(i) :> IAcadDocument

                      if d.ReadOnly && String.Equals(d.FullName.Replace('/', '\\'), st.Target.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase) then
                          yield d ])

        Report.line2 output "命中" "只读文档" (string targets.Length)

        for d in targets do
            Report.line output "关闭" d.FullName
            do! AutoCADTask.closeDrawingAsync 20000 d

        Report.conclusion output (sprintf "通过：已关闭 %d 份只读文档，保留用户原有可写文档" targets.Length)
    }

/// 1) 备份真图并落下交接状态；不打开、不探查。
type XhPidRowBackupTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 1备份``() : Task = task {
        Report.title output "表行写入　备份"

        let target = PidRow.env "XUNITHOST_DWG"
        let pidText = PidRow.env "XUNITHOST_ACAD_PID"

        if target = "" || pidText = "" then
            Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")

        let pid = int pidText

        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)

        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")
        let backup = Path.Combine(PidRow.workDir (), sprintf "backup-%s.dwg" stamp)
        Directory.CreateDirectory(PidRow.workDir ()) |> ignore
        File.Copy(target, backup, true)

        let st: PidRow.State =
            { Pid = pid
              Target = target
              Backup = backup
              Stamp = stamp }

        PidRow.writeState st

        Report.line output "目标" target
        Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
        Report.line2 output "宿主" "PID" (string pid)
        Report.line output "下一步" "-method \"*表行写入 1b打开目标图纸*\""
        Report.conclusion output "通过：真图已备份，交接状态已落盘；本 Fact 不打开图纸"
    }

/// 1b) 打开目标图纸：打开单列，开完即返回。
type XhPidRowOpenTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 1b打开目标图纸``() : Task = task {
        Report.title output "表行写入　打开目标图纸"

        let st = PidRow.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let existing = STA.run(fun () -> PidRow.findDocOpt app st.Target)

        if isNull existing then
            let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app st.Target

            if isNull opened then
                failwith "打开返回空文档对象"

            Report.line output "动作" "本次打开，已等到 EndOpen"
        else
            Report.line output "动作" "已在现场，未重复打开"

        Report.line output "目标" st.Target
        Report.line2 output "宿主" "PID" (string st.Pid)
        Report.line output "下一步" "-method \"*表行写入 1c只读探查*\""
        Report.conclusion output "通过：目标图纸已在 acad 里打开，本 Fact 到此结束，不接着读"
    }

/// 1c) 只读探查：假定目标已开，找不回就把异常抛给编排层。
type XhPidRowProbeTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 1c只读探查``() : Task = task {
        Report.title output "表行写入　只读探查"

        let st = PidRow.readState ()
        let! doc = PidRow.attachAndFind st
        let rows = STA.run(fun () -> PidRow.collect doc)
        let probe = PidRow.probePath st.Stamp
        File.WriteAllLines(probe, rows, UTF8Encoding(true))

        let ents = rows |> List.filter(fun r -> r.StartsWith "MENT|")
        let atts = rows |> List.filter(fun r -> r.StartsWith "BENT|ATT|")
        let refs = rows |> List.tryFind(fun r -> r.StartsWith "REFS|") |> Option.defaultValue ""
        let ext = rows |> List.tryFind(fun r -> r.StartsWith "EXT|") |> Option.defaultValue ""

        Report.line output "目标" st.Target
        Report.line output "备份" st.Backup
        Report.line output "范围" ext
        Report.line output "模型空间实体" (string ents.Length)
        Report.line output "块属性定义" (string atts.Length)
        Report.line output "已有表行参照" refs
        Report.line output "明细" probe

        for r in atts do
            Report.line output "属性" r

        Should.equal true (atts.Length > 0)
        Report.conclusion output (sprintf "通过：只读探查 %d 行已落盘，下一步按坐标写插入 Fact" rows.Length)
    }

/// Excel「氨区」26:33，按行从下往上排；未提供的字段留空。
module internal PidRows =

    let baseX = 3177.2715
    let baseY = 1204.0
    let stepY = 4.0

    let values tag desc service system material pressure size spec =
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
          "Remark", "" ]
        |> Map.ofList

    /// (行号, 插入点Y, 12 个属性值)
    let data =
        [ 26, values "0HSJ15 AP001" "液下泵" "废液" "废水收集系统" "SS304" "" "" "Q=15m3/h,H=28m"
          27, values "0HSJ15 CP501" "压力表" "废液" "废水收集系统" "不锈钢" "" "1/8\"" "0-6barg,φ60mm，外螺纹，径向接口"
          28, values "0HSJ15 AA002" "压力表阀" "废液" "废水收集系统" "SS304" "PN6" "1/2\"" "内螺纹"
          29, values "0HSJ15 AA801" "止回阀" "废液" "废水收集系统" "SS304" "PN6" "DN50" "国标FF法兰，旋启式"
          30, values "0HSJ15 AA001" "手动球阀" "废液" "废水收集系统" "SS304" "PN6" "DN50" "国标FF法兰"
          31, values "0HSJ15 CL001" "浮球开关" "废液" "废水收集系统" "" "" "" ""
          32, values "0QEB10 AA001" "手动球阀" "压空" "废水收集系统" "" "PN10" "1\"" "内螺纹，镀锌钢"
          33, values "0HSL10 AA001" "手动球阀" "自来水" "废水收集系统" "" "PN10" "1\"" "内螺纹，镀锌钢" ]
        |> List.mapi(fun i (row, vals) -> row, baseY + float i * stepY, vals)

    let pointY row = data |> List.find(fun (r, _, _) -> r = row) |> fun (_, y, _) -> y

/// 2) 插入或更新 8 个块参照及属性；不保存。
type XhPidRowInsertTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 2插入八个块参照并填属性``() : Task = task {
        Report.title output "表行写入　插入 8 个 PID_ELEMENT_ROW"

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

                for row, y, vals in PidRows.data do
                    let found =
                        existing
                        |> List.tryFind(fun (x, ey, _) -> abs (x - PidRows.baseX) < 0.01 && abs (ey - y) < 0.01)
                        |> Option.map(fun (_, _, r) -> r)

                    let r =
                        match found with
                        | Some r ->
                            updated <- updated + 1
                            r
                        | None ->
                            let p = box [| PidRows.baseX; y; 0.0 |]
                            let r = doc.ModelSpace.InsertBlock(p, PidRow.blockName, 1.0, 1.0, 1.0, 0.0)
                            r.Layer <- "0"
                            inserted <- inserted + 1
                            r

                    let attrs = PidRow.refAttrsOf (r.GetAttributes())

                    for a in attrs do
                        match Map.tryFind a.TagString vals with
                        | Some v ->
                            a.TextString <- v
                            a.Layer <- "attribute"
                        | None -> mismatches.Add(sprintf "行%d 未知属性 %s" row a.TagString)

                    Report.line2 output (sprintf "Excel行%d" row) (PidRow.num y) (sprintf "%s | %s | %s" (Map.find "Tag" vals) (Map.find "Description" vals) (Map.find "Service" vals))

                inserted, updated, List.ofSeq mismatches)

        Report.line2 output "结果" "新增" (string inserted)
        Report.line2 output "结果" "更新" (string updated)

        for m in mismatches do
            Report.line output "异常" m

        Should.equal 8 (inserted + updated)
        Should.equal 0 mismatches.Length
        Report.conclusion output (sprintf "通过：新增 %d / 更新 %d 个参照，每个 12 个属性已填值（尚未保存）" inserted updated)
    }

/// 3) 单独保存。
type XhPidRowSaveTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 3保存真图``() : Task = task {
        Report.title output "表行写入　保存"

        let st = PidRow.readState ()
        let! doc = PidRow.attachAndFind st
        STA.run(fun () -> doc.Save())
        let info = FileInfo(st.Target)
        Report.line output "路径" st.Target
        Report.line output "字节" (string info.Length)
        Report.line output "保存时刻" (info.LastWriteTime.ToString("o", PidRow.inv))
        Report.conclusion output "通过：真图已保存，下一步从落盘副本独立复核"
    }

/// 4) 复制落盘文件并打开副本：打开单列，开完即返回。
type XhPidRowCopyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 4复制并打开复核副本``() : Task = task {
        Report.title output "表行写入　复制并打开复核副本"

        let st = PidRow.readState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(PidRow.workDir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! copyDoc = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy
        CopyHandoff.save (PidRow.workDir ()) copy

        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line2 output "副本" "文档名" (STA.run(fun () -> copyDoc.Name))
        Report.line output "下一步" "-method \"*表行写入 4b读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 4b) 只读核对已打开的副本（不碰活图）：不打开、不关闭。
type XhPidRowVerifyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``表行写入 4b读副本核对``() : Task = task {
        Report.title output "表行写入　读已打开的副本核对"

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

        for row, y, want in PidRows.data do
            let hit =
                found
                |> List.tryFind(fun (x, fy, _) -> abs (x - PidRows.baseX) < 0.01 && abs (fy - y) < 0.01)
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
        Report.line2 output "清点" "本次应核对" (string PidRows.data.Length)

        for f in failures do
            Report.line output "差异" f

        Should.equal 8 PidRows.data.Length
        Should.equal 0 failures.Count
        Report.conclusion output (sprintf "通过：落盘副本 8 行 / %d 个属性全部与 Excel 一致；副本保持打开" (8 * 12))
    }
