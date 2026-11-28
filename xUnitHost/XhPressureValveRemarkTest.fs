/// 任务：所有块参照里 Description="压力表阀" 改为 "球阀"，原值写入 Remark。
/// Fact 分段：0 只读清点 → 1 备份 → 2 打开认领 → 3 只读核对命中 → 4 写入 → 5 保存 → 6 复制并打开副本 → 7 读副本核对。
/// 打开、保存各自单列；读写段不兜底打开；写真图前备份，改前/核验都核对磁盘 mtime。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open InterOp
open OsHost

module AutoCADTask = InterOp.AutoCADTask

module internal PvRemark =

    let oldDesc = "压力表阀"
    let newDesc = "球阀"

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | value -> value.Trim([| '"' |])

    let dir () = Path.Combine(Path.GetTempPath(), "xUnitHost-pvremark")
    let statePath () = Path.Combine(dir (), "state.txt")
    let changesPath () = Path.Combine(dir (), "changes.txt")
    let scanPath () = Path.Combine(dir (), "scan.txt")
    let verifyPath () = Path.Combine(dir (), "verify.txt")

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string
          MtimeUtc: int64 }

    let saveState (state: State) =
        Directory.CreateDirectory(dir ()) |> ignore
        let lines =
            [ sprintf "PID=%d" state.Pid
              sprintf "TARGET=%s" state.Target
              sprintf "BACKUP=%s" state.Backup
              sprintf "STAMP=%s" state.Stamp
              sprintf "MTIME=%d" state.MtimeUtc ]
        File.WriteAllText(statePath (), String.concat "\r\n" lines + "\r\n", UTF8Encoding(true))

    let loadState () : State =
        if not (File.Exists(statePath ())) then
            failwithf "没有交接状态 %s：先跑 1备份" (statePath ())
        let kv =
            File.ReadAllLines(statePath ())
            |> Array.choose(fun line ->
                match line.Split([| '=' |], 2) with
                | [| key; value |] -> Some(key, value.Trim([| '\r'; '\n' |]))
                | _ -> None)
            |> dict
        { Pid = int kv.["PID"]
          Target = kv.["TARGET"]
          Backup = kv.["BACKUP"]
          Stamp = kv.["STAMP"]
          MtimeUtc = int64 kv.["MTIME"] }

    /// 读写段接手前核对磁盘 mtime，防止现场在中途被别人改动
    let checkMtime (state: State) =
        let info = FileInfo(state.Target)
        info.Refresh()
        if not info.Exists then
            failwithf "目标图纸已不存在：%s" state.Target
        if info.LastWriteTimeUtc.Ticks <> state.MtimeUtc then
            failwithf "目标图纸 mtime 已变：备份时刻 %d，当前 %d；停止，先查原因" state.MtimeUtc info.LastWriteTimeUtc.Ticks

    let findDocOpt (app: IAcadApplication) (path: string) =
        let mutable found = null: IAcadDocument
        for i in 0 .. int app.Documents.Count - 1 do
            let d = app.Documents.Item(i) :> IAcadDocument
            let a = d.FullName.Replace('/', '\\')
            let b = path.Replace('/', '\\')
            if String.Equals(a, b, StringComparison.OrdinalIgnoreCase) then
                if isNull found || (found.ReadOnly && not d.ReadOnly) then found <- d
        found

    let findDoc (app: IAcadApplication) (path: string) =
        let doc = findDocOpt app path
        if isNull doc then failwithf "目标图纸没在 acad 里打开：%s（读写段不兜底打开）" path
        doc

    let refAttrsOf (value: obj) : IAcadAttributeReference list =
        match value with
        | :? (IAcadAttributeReference[]) as a -> a |> Array.toList
        | :? (obj[]) as a -> a |> Array.map (fun x -> x :?> IAcadAttributeReference) |> Array.toList
        | _ -> failwithf "属性引用集合不是数组：%A" value

    let attrText (attrs: IAcadAttributeReference list) (tag: string) =
        attrs
        |> List.tryFind(fun a -> String.Equals(a.TagString, tag, StringComparison.OrdinalIgnoreCase))
        |> Option.map(fun a -> a.TextString)
        |> Option.defaultValue ""

    /// 一次扫描建句柄索引（避免逐句柄反复遍历 COM）
    let scanRefs (doc: IAcadDocument) =
        let map = System.Collections.Generic.Dictionary<string, IAcadBlockReference>()

        let addBlock (blk: IAcadBlock) =
            for i in 0 .. int blk.Count - 1 do
                match blk.Item(i) with
                | :? IAcadBlockReference as r -> map.[string r.Handle] <- r
                | _ -> ()

        addBlock doc.ModelSpace
        addBlock doc.PaperSpace

        for i in 0 .. int doc.Layouts.Count - 1 do
            let layout = doc.Layouts.Item(i)
            if layout.Name <> "Model" then addBlock layout.Block

        map

    /// 按句柄找块参照（模型空间 + 图纸空间 + 各布局），用于写入逐一定位
    let findRefByHandle (doc: IAcadDocument) (handle: string) =
        let mutable found = null: IAcadBlockReference
        let scanBlock (blk: IAcadBlock) =
            if isNull found then
                for i in 0 .. int blk.Count - 1 do
                    match blk.Item(i) with
                    | :? IAcadBlockReference as r when string r.Handle = handle -> found <- r
                    | _ -> ()
        scanBlock doc.ModelSpace
        if isNull found then scanBlock doc.PaperSpace
        if isNull found then
            for i in 0 .. int doc.Layouts.Count - 1 do
                let layout = doc.Layouts.Item(i)
                if layout.Name <> "Model" && isNull found then scanBlock layout.Block
        found

    type Scan =
        { Rows: string list
          RefCount: int
          HitCount: int
          DescCount: int
          RemarkMissing: int }

    /// 扫描所有块参照（模型空间、图纸空间、各布局），记录 Description / Remark 原值
    let scan (doc: IAcadDocument) : Scan =
        let rows = ResizeArray<string>()
        let mutable refCount = 0
        let mutable hitCount = 0
        let mutable descCount = 0
        let mutable remarkMissing = 0

        let scanBlock (space: string) (blk: IAcadBlock) =
            for i in 0 .. int blk.Count - 1 do
                match blk.Item(i) with
                | :? IAcadBlockReference as r ->
                    refCount <- refCount + 1
                    let attrs = r.GetAttributes() |> refAttrsOf
                    let desc = attrText attrs "Description"
                    let remark = attrText attrs "Remark"
                    if desc <> "" then descCount <- descCount + 1
                    let hasRemark =
                        attrs |> List.exists(fun a -> String.Equals(a.TagString, "Remark", StringComparison.OrdinalIgnoreCase))
                    if not hasRemark then remarkMissing <- remarkMissing + 1
                    rows.Add(sprintf "%s|%s|%s|%s|%s" space r.Name (string r.Handle) desc remark)
                    if desc.Trim() = oldDesc then
                        hitCount <- hitCount + 1
                        rows.Add(sprintf "HIT|%s|%s|%s|%s|%s" space r.Name (string r.Handle) desc remark)
                | _ -> ()

        scanBlock "MS" doc.ModelSpace
        scanBlock "PS" doc.PaperSpace

        for i in 0 .. int doc.Layouts.Count - 1 do
            let layout = doc.Layouts.Item(i)
            if layout.Name <> "Model" then scanBlock ("LY:" + layout.Name) layout.Block

        { Rows = List.ofSeq rows
          RefCount = refCount
          HitCount = hitCount
          DescCount = descCount
          RemarkMissing = remarkMissing }

/// 0) 只读清点：挂回 acad，列出文档，扫描所有块参照；不写盘、不写图
type XhPvRemarkScanTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 0只读清点现场``() : Task = task {
        Report.title output "只读清点：挂回 acad，列出文档并扫描所有块参照的 Description/Remark"

        let pidText = PvRemark.env "XUNITHOST_ACAD_PID"
        if pidText = "" then Assert.Skip("要设 XUNITHOST_ACAD_PID")

        let pid = int pidText
        let! app = AutoCADTask.GetApplicationAsync pid
        let target = PvRemark.env "XUNITHOST_DWG"

        let docs, opened, scanResult =
            STA.run(fun () ->
                let docs =
                    [ for i in 0 .. int app.Documents.Count - 1 do
                          let d = app.Documents.Item(i) :> IAcadDocument
                          yield sprintf "%s|RO=%b|SAVED=%b" d.FullName d.ReadOnly d.Saved ]
                let doc =
                    if target = "" then null else PvRemark.findDocOpt app target
                if isNull doc then docs, false, None
                else docs, true, Some(PvRemark.scan doc))

        Report.line2 output "宿主" "PID" (string pid)
        for d in docs do Report.line output "文档" d
        Report.line output "目标" target
        Report.line output "目标已打开" (string opened)

        match scanResult with
        | None -> Report.line output "结论" "目标图纸未在 acad 里找到，先跑打开 Fact"
        | Some s ->
            Report.line2 output "清点" "块参照" (string s.RefCount)
            Report.line2 output "清点" "带Description" (string s.DescCount)
            Report.line2 output "清点" "压力表阀命中" (string s.HitCount)
            Report.line2 output "清点" "无Remark属性" (string s.RemarkMissing)

            let hits = s.Rows |> List.filter(fun r -> r.StartsWith "HIT|")
            for r in hits |> List.take(Math.Min(40, hits.Length)) do
                Report.line output "命中" r
            if hits.Length > 40 then Report.line output "命中" (sprintf "... 其余 %d 条" (hits.Length - 40))

            let others =
                s.Rows
                |> List.filter(fun r -> not (r.StartsWith "HIT|"))
                |> List.groupBy(fun r -> let p = r.Split([| '|' |]) in p.[3])
                |> List.map(fun (desc, xs) -> sprintf "[%s]=%d" desc xs.Length)
            Report.line output "其它Description" (String.concat " " others)

        Report.conclusion output "只读清点完成：未写盘、未写图"
    }

/// 1) 备份真图并落盘交接状态；不打开、不探查
type XhPvRemarkBackupTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 1备份真图``() : Task = task {
        Report.title output "备份段：复制真图到 %TEMP%，核对字节与 mtime，落盘交接状态"

        let target = PvRemark.env "XUNITHOST_DWG"
        let pidText = PvRemark.env "XUNITHOST_ACAD_PID"
        if target = "" || pidText = "" then Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")
        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)

        let pid = int pidText
        let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"
        Directory.CreateDirectory(PvRemark.dir ()) |> ignore
        let backup = Path.Combine(PvRemark.dir (), sprintf "backup-%s.dwg" stamp)
        File.Copy(target, backup, true)
        let sourceInfo = FileInfo(target)
        sourceInfo.Refresh()
        let backupInfo = FileInfo(backup)

        let state: PvRemark.State =
            { Pid = pid
              Target = target
              Backup = backup
              Stamp = stamp
              MtimeUtc = sourceInfo.LastWriteTimeUtc.Ticks }
        PvRemark.saveState state

        Report.line output "目标" target
        Report.line output "备份" backup
        Report.line2 output "备份" "源字节" (string sourceInfo.Length)
        Report.line2 output "备份" "备份字节" (string backupInfo.Length)
        Report.line2 output "备份" "源mtime" (sourceInfo.LastWriteTimeUtc.ToString("o"))
        Report.line2 output "宿主" "PID" (string pid)
        Report.line output "下一步" "-method \"*压力表阀改球阀 2打开认领*\""
        Should.equal sourceInfo.Length backupInfo.Length
        Report.conclusion output "通过：真图已备份、交接状态已落盘；本 Fact 未打开图纸"
    }
/// 2) 按交接 PID 挂回；图纸没开才打开（可写），开完即返回
type XhPvRemarkOpenTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 2打开认领图纸``() : Task = task {
        Report.title output "准备段：按交接 PID 挂回；目标没开才打开，开完即返回"

        let st = PvRemark.loadState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let existing = STA.run(fun () -> PvRemark.findDocOpt app st.Target)

        let action =
            if not (isNull existing) then "已在现场，未重复打开"
            else
                let! opened =
                    STA.runAsync(fun () ->
                        AutoCADTask.openDrawingAsync
                            EventPair.defaults
                            app
                            (fun () -> app.Documents.Open(st.Target, box false, Type.Missing) |> ignore))
                        .Unwrap()
                if isNull opened then failwith "打开返回空结果"
                "本次打开（可写），已等到 EndOpen"

        Report.line2 output "宿主" "PID" (string st.Pid)
        Report.line output "目标" st.Target
        Report.line output "动作" action
        Report.line output "下一步" "-method \"*压力表阀改球阀 3只读核对命中*\""
        Report.conclusion output "通过：目标图纸已在 acad 里，本 Fact 到此结束，不接着读"
    }

/// 3) 只读核对命中，落盘待改清单与全量扫描快照；不写图、不保存
type XhPvRemarkInspectTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 3只读核对命中``() : Task = task {
        Report.title output "只读探查：核对磁盘 mtime，扫描全部块参照并落盘待改清单"

        let st = PvRemark.loadState ()
        PvRemark.checkMtime st
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let doc = STA.run(fun () -> PvRemark.findDoc app st.Target)
        let snapshot = STA.run(fun () -> PvRemark.scan doc)

        let hits =
            snapshot.Rows
            |> List.filter(fun r -> r.StartsWith "HIT|")
            |> List.map(fun r -> r.Substring(4))

        // 命中行格式：SPACE|BLOCK|HANDLE|OLD_DESC|OLD_REMARK → 追加新值
        let changes =
            hits
            |> List.map(fun r ->
                let p = r.Split([| '|' |])
                sprintf "%s|%s|%s|%s|%s|%s|%s" p.[0] p.[1] p.[2] p.[3] p.[4] PvRemark.newDesc PvRemark.oldDesc)

        let scanLines = snapshot.Rows |> List.filter(fun r -> not (r.StartsWith "HIT|"))
        File.WriteAllText(PvRemark.changesPath (), String.concat "\r\n" changes + "\r\n", UTF8Encoding(true))
        File.WriteAllText(PvRemark.scanPath (), String.concat "\r\n" scanLines + "\r\n", UTF8Encoding(true))

        Report.line output "目标" st.Target
        Report.line2 output "清点" "块参照" (string snapshot.RefCount)
        Report.line2 output "清点" "命中" (string hits.Length)
        Report.line2 output "清点" "无Remark属性" (string snapshot.RemarkMissing)
        Report.line output "清单" (PvRemark.changesPath ())
        Report.line output "快照" (PvRemark.scanPath ())
        Report.line output "下一步" "-method \"*压力表阀改球阀 4写入并读回*\""
        Should.equal true (hits.Length > 0)
        Should.equal 0 snapshot.RemarkMissing
        Report.conclusion output (sprintf "通过：%d 个待改块参照已落盘，尚未写图" hits.Length)
    }

/// 4) 按清单写入 Description/Remark 并读回；不保存
type XhPvRemarkWriteTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 4写入并读回``() : Task = task {
        Report.title output "操作段：按清单逐一定位块参照，Description→球阀、Remark→压力表阀，读回核对；不保存"

        let st = PvRemark.loadState ()
        PvRemark.checkMtime st
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let doc = STA.run(fun () -> PvRemark.findDoc app st.Target)

        let changes =
            File.ReadAllLines(PvRemark.changesPath (), Encoding.UTF8)
            |> Array.choose(fun line ->
                if String.IsNullOrWhiteSpace line then None
                else
                    let p = line.Split([| '|' |])
                    if p.Length = 7 then Some(p.[2], p.[3], p.[4], p.[5], p.[6]) else None)
            |> Array.toList

        let changed, missing, mismatch, afterHits =
            STA.run(fun () ->
                let mutable changed = 0
                let missing = ResizeArray<string>()
                let mismatch = ResizeArray<string>()

                for handle, oldDesc, oldRemark, newDesc, remarkValue in changes do
                    let r = PvRemark.findRefByHandle doc handle
                    if isNull r then
                        missing.Add handle
                    else
                        let attrs = r.GetAttributes() |> PvRemark.refAttrsOf
                        let currentDesc = PvRemark.attrText attrs "Description"
                        let currentRemark = PvRemark.attrText attrs "Remark"

                        if currentDesc <> oldDesc || currentRemark <> oldRemark then
                            mismatch.Add(sprintf "%s 现场已变 [%s|%s]" handle currentDesc currentRemark)
                        else
                            let descAttr = attrs |> List.find(fun a -> String.Equals(a.TagString, "Description", StringComparison.OrdinalIgnoreCase))
                            let remarkAttr = attrs |> List.find(fun a -> String.Equals(a.TagString, "Remark", StringComparison.OrdinalIgnoreCase))
                            descAttr.TextString <- newDesc
                            remarkAttr.TextString <- remarkValue
                            changed <- changed + 1

                let after = PvRemark.scan doc
                changed, List.ofSeq missing, List.ofSeq mismatch, after.HitCount)

        Report.line2 output "结果" "清单" (string changes.Length)
        Report.line2 output "结果" "已改" (string changed)
        Report.line2 output "结果" "残留压力表阀" (string afterHits)
        for m in missing do Report.line output "缺参照" m
        for m in mismatch do Report.line output "现场已变" m
        Report.line output "下一步" "-method \"*压力表阀改球阀 5保存真图*\""
        Should.equal changes.Length changed
        Should.equal 0 missing.Length
        Should.equal 0 mismatch.Length
        Should.equal 0 afterHits
        Report.conclusion output (sprintf "通过：%d 个块参照已改并读回一致；改动只在内存，尚未保存" changed)
    }

/// 5) 单独保存真图，保存后更新交接状态里的 mtime
type XhPvRemarkSaveTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 5保存真图``() : Task = task {
        Report.title output "落盘段：单独保存真图，报告路径/字节/mtime；更新交接状态"

        let st = PvRemark.loadState ()
        PvRemark.checkMtime st
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let doc = STA.run(fun () -> PvRemark.findDoc app st.Target)
        STA.run(fun () -> doc.Save())

        let info = FileInfo(st.Target)
        info.Refresh()
        let updated = { st with MtimeUtc = info.LastWriteTimeUtc.Ticks }
        PvRemark.saveState updated

        Report.line output "路径" st.Target
        Report.line2 output "落盘" "字节" (string info.Length)
        Report.line2 output "落盘" "mtime" (info.LastWriteTimeUtc.ToString("o"))
        Report.line output "下一步" "-method \"*压力表阀改球阀 6复制并打开副本*\""
        Report.conclusion output "通过：真图已保存，acad 现场保留；下一步从落盘副本独立核验"
    }

/// 6) 复制落盘文件并打开副本：打开单列，开完即返回
type XhPvRemarkCopyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 6复制并打开副本``() : Task = task {
        Report.title output "复核准备：复制已落盘真图并打开副本，开完即返回"

        let st = PvRemark.loadState ()
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let copy = Path.Combine(PvRemark.dir (), sprintf "verify-%s.dwg" (Guid.NewGuid().ToString("N").Substring(0, 8)))
        File.Copy(st.Target, copy, true)
        let! opened = AutoCADTask.openDrawingFileAsync EventPair.defaults app copy

        if isNull opened then failwith "打开副本返回空文档对象"

        File.WriteAllText(PvRemark.verifyPath (), copy + "\r\n", UTF8Encoding(true))
        Report.line output "源" st.Target
        Report.line output "副本" copy
        Report.line2 output "副本" "字节" (string (FileInfo(copy).Length))
        Report.line output "下一步" "-method \"*压力表阀改球阀 7读副本核对*\""
        Report.conclusion output "通过：复核副本已打开，本 Fact 到此结束，不接着读"
    }

/// 7) 只读核对已打开副本：逐参照比对扫描快照，命中项必须是新值
type XhPvRemarkVerifyTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``压力表阀改球阀 7读副本核对``() : Task = task {
        Report.title output "复核段：只读核对落盘副本，全部块参照逐项对照快照"

        let st = PvRemark.loadState ()
        let copy = File.ReadAllText(PvRemark.verifyPath (), Encoding.UTF8).Trim([| '\r'; '\n' |])
        let! app = AutoCADTask.GetApplicationAsync st.Pid
        let doc = STA.run(fun () -> PvRemark.findDoc app copy)

        let changes =
            File.ReadAllLines(PvRemark.changesPath (), Encoding.UTF8)
            |> Array.choose(fun line ->
                if String.IsNullOrWhiteSpace line then None
                else
                    let p = line.Split([| '|' |])
                    if p.Length = 7 then Some(p.[2], p.[3], p.[4]) else None)
            |> Array.toList

        let changedHandles = changes |> List.map(fun (h, _, _) -> h) |> Set.ofList
        let snapshot =
            File.ReadAllLines(PvRemark.scanPath (), Encoding.UTF8)
            |> Array.filter(fun line -> not (String.IsNullOrWhiteSpace line))
            |> Array.toList

        let checkedCount, failures =
            STA.run(fun () ->
                let refs = PvRemark.scanRefs doc
                let mutable checkedCount = 0
                let failures = ResizeArray<string>()

                for line in snapshot do
                    let p = line.Split([| '|' |])

                    if p.Length = 5 then
                        let handle = p.[2]
                        let mutable found = null: IAcadBlockReference

                        if not (refs.TryGetValue(handle, &found)) then
                            failures.Add(sprintf "句柄 %s 在落盘副本中丢失" handle)
                        else
                            let attrs = found.GetAttributes() |> PvRemark.refAttrsOf
                            let desc = PvRemark.attrText attrs "Description"
                            let remark = PvRemark.attrText attrs "Remark"
                            let wantDesc, wantRemark =
                                if Set.contains handle changedHandles then PvRemark.newDesc, PvRemark.oldDesc
                                else p.[3], p.[4]
                            checkedCount <- checkedCount + 1

                            if desc <> wantDesc || remark <> wantRemark then
                                failures.Add(sprintf "%s 期望[%s|%s] 实得[%s|%s]" handle wantDesc wantRemark desc remark)

                let mutable remaining = 0

                for KeyValue(_, r) in refs do
                    let attrs = r.GetAttributes() |> PvRemark.refAttrsOf
                    if PvRemark.attrText attrs "Description" = PvRemark.oldDesc then remaining <- remaining + 1

                if remaining <> 0 then failures.Add(sprintf "残留压力表阀 %d 个" remaining)
                if refs.Count <> snapshot.Length then failures.Add(sprintf "块参照数 期望%d 实得%d" snapshot.Length refs.Count)
                checkedCount, List.ofSeq failures)

        Report.line output "副本" copy
        Report.line2 output "核对" "应改" (string changedHandles.Count)
        Report.line2 output "核对" "全量对照" (string checkedCount)
        Report.line2 output "核对" "不合格" (string failures.Length)
        for f in failures do Report.line output "FAIL" f
        Should.equal snapshot.Length checkedCount
        Should.equal 0 failures.Length
        Report.conclusion output (sprintf "通过：落盘副本 %d 个块参照全部对照一致，%d 处已改为球阀/Remark" checkedCount changedHandles.Count)
    }
