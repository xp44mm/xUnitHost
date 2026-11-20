/// 块定义内属性定义（AttributeDefinition / ATTDEF）的清点与删除。只在 accoreconsole 里跑。
/// 只引用 acdbmgd + accoremgd；输出一律走 Probe.line。
///
/// XH_ATTR_DUMP  只读清点：逐块列出属性定义数量与 tag；XH_ATTR_BLOCKS 可过滤（竖线分隔，空=全部非匿名块）
/// XH_ATTR_DEL   删除块定义内所有 AttributeDefinition（改 WorkingDatabase 的副本），逐块报删除数
///
/// 只动块定义内部的 AttributeDefinition 实体，不碰：几何实体、块表记录本身的 Xdata（PID_PORTS）、
/// 块参照（INSERT）及其 AttributeReference、块名。任一异常整体 Abort，改后的副本不落盘。
module AcadMgdHost.XhBlockAttr

open System
open Autodesk.AutoCAD.DatabaseServices

let private env (name: string) =
    match Environment.GetEnvironmentVariable name with
    | null -> ""
    | v -> v

let private filterSet () =
    (env "XH_ATTR_BLOCKS").Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> Set.ofArray

/// 从块定义里取出所有 AttributeDefinition
let private attrDefs (tr: Transaction) (btr: BlockTableRecord) =
    [ for eid in btr do
        match tr.GetObject(eid, OpenMode.ForRead) with
        | :? AttributeDefinition as a -> yield a
        | _ -> () ]

/// 只读清点。输出 ATTR|块名|属性数|tag1;tag2;...；末尾 attr DONE。
let dumpAttrs () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "attr" "WorkingDatabase = null"
        else
            let filter = filterSet ()
            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let mutable blocks = 0
            let mutable attrBlocks = 0
            let mutable total = 0

            for btrId in bt do
                let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord

                if not btr.IsAnonymous && (Set.isEmpty filter || Set.contains btr.Name filter) then
                    blocks <- blocks + 1
                    let defs = attrDefs tr btr

                    if not defs.IsEmpty then
                        attrBlocks <- attrBlocks + 1
                        total <- total + defs.Length
                        let tags = defs |> List.map (fun a -> a.Tag) |> String.concat ";"
                        Probe.line "ATTR" (sprintf "%s|%d|%s" btr.Name defs.Length tags)

            tr.Commit()
            Probe.line "attr" (sprintf "DONE|blocks=%d|attrBlocks=%d|attrs=%d" blocks attrBlocks total)
    with ex ->
        Probe.line "attr" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 删除块定义内所有 AttributeDefinition（改副本）。输出 DEL|块名|删除数；末尾 del DONE。
let deleteAttrs () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "del" "WorkingDatabase = null"
        else
            let filter = filterSet ()
            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let changed = ResizeArray<string * int>()
            let problems = ResizeArray<string>()

            for btrId in bt do
                try
                    let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord

                    if not btr.IsAnonymous && (Set.isEmpty filter || Set.contains btr.Name filter) then
                        // 先收集再删，避免边遍历边改集合
                        let ids = [ for eid in btr -> eid ]

                        let attrIds =
                            ids
                            |> List.filter (fun id -> tr.GetObject(id, OpenMode.ForRead) :? AttributeDefinition)

                        if not attrIds.IsEmpty then
                            btr.UpgradeOpen()

                            for id in attrIds do
                                (tr.GetObject(id, OpenMode.ForWrite) :?> Entity).Erase() |> ignore

                            changed.Add(btr.Name, attrIds.Length)
                            Probe.line "DEL" (sprintf "%s|%d" btr.Name attrIds.Length)
                with ex ->
                    problems.Add(string btrId + "|" + ex.GetType().Name + " " + ex.Message)

            if problems.Count > 0 then
                tr.Abort()
                for p in problems do Probe.line "FAIL" p
            else
                tr.Commit()

            let removed = changed |> Seq.sumBy snd
            Probe.line "del" (sprintf "DONE|blocks=%d|removed=%d|fail=%d" changed.Count removed problems.Count)
    with ex ->
        Probe.line "del" ("ERR " + ex.GetType().Name + " " + ex.Message)

// ── 块参照（INSERT）上的属性 ────────────────────────────────────────────
// 与上面的 AttributeDefinition 不同：这里动的是每个插入实例上的 AttributeReference。
// XH_ATTRREF_DUMP 只读清点；XH_ATTRREF_DEL 删除 tag 命中的属性参照（改副本）。
// 不碰块定义、几何实体、块名与 Xdata；任一异常整体 Abort，副本不落盘。

/// XH_ATTRREF_BLOCKS：竖线分隔块名，空=全部
let private refFilter () =
    (env "XH_ATTRREF_BLOCKS").Split([| '|' |], StringSplitOptions.RemoveEmptyEntries)
    |> Set.ofArray

/// XH_ATTRREF_TAG：要删的属性 tag，默认 HOST
let private tagWanted () =
    match env "XH_ATTRREF_TAG" with
    | "" -> "HOST"
    | v -> v

/// 动态块的匿名实例对外报原块名（*U12 → Diaphragm Actuator）
let private shownName (tr: Transaction) (br: BlockReference) =
    if br.IsDynamicBlock then
        let src = tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead) :?> BlockTableRecord
        src.Name
    else
        br.Name

/// 逐个块表记录（含模型/布局空间、块定义内部）枚举块参照。
/// 回调内不要改集合：先收集，再统一改。
let private eachRef (tr: Transaction) (db: Database) (body: string -> BlockReference -> unit) =
    let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable

    for btrId in bt do
        try
            let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
            let space = btr.Name
            let ids = [ for eid in btr -> eid ]

            for eid in ids do
                match tr.GetObject(eid, OpenMode.ForRead) with
                | :? BlockReference as br -> body space br
                | _ -> ()
        with ex ->
            Probe.line "skip" (string btrId + "|" + ex.GetType().Name + " " + ex.Message)

let private refAttrs (tr: Transaction) (br: BlockReference) =
    [ for aid in br.AttributeCollection do
        match tr.GetObject(aid, OpenMode.ForRead) with
        | :? AttributeReference as ar -> yield aid, ar.Tag, ar.TextString
        | _ -> () ]

/// 只读清点。输出 REF|空间|handle|块名|属性数|tag=value;...；末尾 ref DONE。
let dumpRefAttrs () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "ref" "WorkingDatabase = null"
        else
            let filter = refFilter ()
            use tr = db.TransactionManager.StartTransaction()
            let mutable refs = 0
            let mutable withAttr = 0
            let mutable total = 0

            eachRef tr db (fun space (br: BlockReference) ->
                let name = shownName tr br

                if Set.isEmpty filter || Set.contains name filter then
                    refs <- refs + 1
                    let attrs = refAttrs tr br

                    if not attrs.IsEmpty then
                        withAttr <- withAttr + 1
                        total <- total + attrs.Length

                        Probe.line
                            "REF"
                            (sprintf
                                "%s|%s|%s|%d|%s"
                                space
                                (br.Handle.ToString())
                                name
                                attrs.Length
                                (attrs |> List.map (fun (_, t, v) -> t + "=" + v) |> String.concat ";")))

            tr.Commit()
            Probe.line "ref" (sprintf "DONE|refs=%d|withAttr=%d|attrs=%d" refs withAttr total)
    with ex ->
        Probe.line "ref" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 删除块参照上 tag 命中的属性参照（改副本）。输出 REFDEL|空间|handle|块名|删除数|剩余tag；
/// 末尾 refdel DONE|refs=|removed=|fail=。
let deleteRefAttrs () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "refdel" "WorkingDatabase = null"
        else
            let filter = refFilter ()
            let wanted = tagWanted ()
            use tr = db.TransactionManager.StartTransaction()
            let changed = ResizeArray<string * int * string>()

            let problems = ResizeArray<string>()

            eachRef tr db (fun space (br: BlockReference) ->
                try
                    let name = shownName tr br

                    if Set.isEmpty filter || Set.contains name filter then
                        let hits = refAttrs tr br |> List.filter (fun (_, t, _) -> t = wanted)

                        if not hits.IsEmpty then
                            br.UpgradeOpen()

                            for aid, _, _ in hits do
                                (tr.GetObject(aid, OpenMode.ForWrite) :?> AttributeReference).Erase() |> ignore

                            changed.Add(sprintf "%s|%s|%s" space (br.Handle.ToString()) name, hits.Length, "")
                with ex ->
                    problems.Add(br.Handle.ToString() + "|" + ex.GetType().Name + " " + ex.Message))

            if problems.Count > 0 then
                tr.Abort()

                for p in problems do
                    Probe.line "FAIL" p
            else
                tr.Commit()

                for (who, n, _) in changed do
                    Probe.line "REFDEL" (sprintf "%s|%d" who n)

            let removed = changed |> Seq.sumBy (fun (_, n, _) -> n)
            Probe.line "refdel" (sprintf "DONE|refs=%d|removed=%d|fail=%d" changed.Count removed problems.Count)
    with ex ->
        Probe.line "refdel" ("ERR " + ex.GetType().Name + " " + ex.Message)
