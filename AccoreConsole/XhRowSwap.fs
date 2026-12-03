/// 行块替换：清点块参照（只读），并把指定块名的块参照换成库图里的行块（属性按同名或映射迁移）。
/// 只在 accoreconsole / Core Console 里跑；只引 acdbmgd + accoremgd；输出一律走 Probe.line。
///
/// XH_SWAP_FROM   要被替换的源块名，默认 PID_ELEMENT_ROW（`*` = 不限块名）
/// XH_SWAP_LAYER  可选的图层限制，空 = 不限图层
/// XH_SWAP_SOURCE 库图全路径（含目标行块定义）
/// XH_SWAP_BLOCK  目标行块名，默认 PNID_DATA_ROW
/// XH_SWAP_OUT    输出 DWG 全路径（替换后另存，原图不动）
/// XH_SWAP_MAP    属性映射清单 `源tag=目标tag`，每行一条；不写则只按同名对应
/// XH_SWAP_REMARK_TO_TAG=1 时，把 Remark 里纯字母代号（XV/FV/TIA…）搬到 TAG，Remark 置空
/// XH_SWAP_TAG_FIELD / XH_SWAP_REMARK_FIELD 字段名，默认 TAG / REMARK
/// XH_SWAP_DY     新参照在 Y 方向的微调量，默认 0
module AccoreConsole.XhRowSwap

open System
open System.Collections.Generic
open System.Globalization
open System.IO
open System.Text
open System.Text.RegularExpressions
open Autodesk.AutoCAD.DatabaseServices
open Autodesk.AutoCAD.Geometry

let private inv = CultureInfo.InvariantCulture

let private env (name: string) =
    match Environment.GetEnvironmentVariable name with
    | null -> ""
    | v -> v.Trim([| '"' |])

let private num (d: float) = d.ToString("0.####", inv)

let private pt (p: Point3d) = sprintf "%s,%s,%s" (num p.X) (num p.Y) (num p.Z)

/// 被替换的源块名；空=全部块参照
let private fromWanted () =
    match env "XH_SWAP_FROM" with
    | "" -> "PID_ELEMENT_ROW"
    | "*" -> ""
    | v -> v

/// 可选的图层限制；空=不限图层
let private layerWanted () = env "XH_SWAP_LAYER"

let private blockWanted () =
    match env "XH_SWAP_BLOCK" with
    | "" -> "PNID_DATA_ROW"
    | v -> v

/// 动态块的匿名实例对外报原块名（*U12 -> Diaphragm Actuator）
let private shownName (tr: Transaction) (br: BlockReference) =
    if br.IsDynamicBlock then
        (tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead) :?> BlockTableRecord).Name
    else
        br.Name

let private refAttrs (tr: Transaction) (br: BlockReference) =
    [ for aid in br.AttributeCollection do
          match tr.GetObject(aid, OpenMode.ForRead) with
          | :? AttributeReference as ar -> yield ar.Tag, ar.TextString
          | _ -> () ]

type private Hit =
    { Space: string
      Handle: string
      Name: string
      Layer: string
      Attrs: (string * string) list
      Br: BlockReference }

/// 只读枚举全库（块表里每个记录，含模型空间、布局）中块名/图层命中的块参照。
let private hits (tr: Transaction) (db: Database) (layer: string) (block: string) =
    let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
    let out = ResizeArray<Hit>()

    for btrId in bt do
        try
            let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
            let space = (if btr.IsLayout then btr.Name else "[" + btr.Name + "]")
            let ids = [ for eid in btr -> eid ]

            for eid in ids do
                match tr.GetObject(eid, OpenMode.ForRead) with
                | :? BlockReference as br when
                    btr.IsLayout
                    && (layer = ""
                     || String.Equals(br.Layer, layer, StringComparison.OrdinalIgnoreCase))
                    && (block = ""
                        || String.Equals(shownName tr br, block, StringComparison.OrdinalIgnoreCase))
                    && not br.IsErased
                    ->
                    out.Add
                        { Space = space
                          Handle = br.Handle.ToString().ToUpperInvariant()
                          Name = shownName tr br
                          Layer = br.Layer
                          Attrs = refAttrs tr br
                          Br = br }
                | _ -> ()
        with ex ->
            Probe.line "skip" (string btrId + "|" + ex.GetType().Name + " " + ex.Message)

    List.ofSeq out

/// 只读清点：图内指定图层的块参照 + 库图里目标行块的属性定义。
/// 输出 `HIT|空间|handle|块名|属性数|tag=value;...`、`SRCATT|tag|提示|字高|字段长`，末尾 `dump DONE`。
let dump () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "dump" "ERR WorkingDatabase=null"
        else
            let layer = layerWanted ()
            let block = blockWanted ()
            use tr = db.TransactionManager.StartTransaction()
            let found = hits tr db layer (fromWanted ())
            // 图层与块参照分布：命中为空时用来看清图上到底有什么
            let lt = tr.GetObject(db.LayerTableId, OpenMode.ForRead) :?> LayerTable

            let layerNames =
                [ for lid in lt -> (tr.GetObject(lid, OpenMode.ForRead) :?> LayerTableRecord).Name ]

            let rowLayers =
                layerNames |> List.filter (fun n -> n.ToUpperInvariant().Contains "ROW")

            Probe.line
                "dump"
                (sprintf "LAYERS|total=%d|rowlike=%s" layerNames.Length (String.concat ";" rowLayers))

            let allRefs = hits tr db "" ""

            let dist =
                allRefs
                |> List.countBy (fun h -> h.Name + "@" + h.Layer)
                |> List.sortByDescending snd

            Probe.line
                "dump"
                (sprintf
                    "ALLREFS|refs=%d|%s"
                    allRefs.Length
                    (dist |> List.map (fun (k, c) -> sprintf "%s=%d" k c) |> String.concat ";"))

            if found.IsEmpty then
                for h in allRefs |> List.truncate 60 do
                    Probe.line
                        "ANY"
                        (sprintf
                            "%s|%s|%s|%s|%d|%s"
                            h.Space
                            h.Handle
                            h.Name
                            h.Layer
                            h.Attrs.Length
                            (h.Attrs |> List.map (fun (t, v) -> t + "=" + v) |> String.concat ";"))

            // 源块定义基准：原点与属性数（判断新旧行块是否同基准）
            let bt0 = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let from0 = fromWanted ()

            if from0 <> "" && bt0.Has from0 then
                let fb = tr.GetObject(bt0.[from0], OpenMode.ForRead) :?> BlockTableRecord

                let mutable defCount = 0

                for eid in fb do
                    match tr.GetObject(eid, OpenMode.ForRead) with
                    | :? AttributeDefinition -> defCount <- defCount + 1
                    | _ -> ()

                let o = fb.Origin

                Probe.line
                    "dump"
                    (sprintf "FROMBLOCK|%s|origin=%s|attdefs=%d" from0 (pt o) defCount)

            let byName = found |> List.countBy (fun h -> h.Name)
            let tagged = found |> List.collect (fun h -> h.Attrs |> List.map fst) |> List.distinct

            for h in found do
                Probe.line
                    "HIT"
                    (sprintf
                        "%s|%s|%s|%s|%d|%s"
                        h.Space
                        h.Handle
                        h.Name
                        h.Layer
                        h.Attrs.Length
                        (h.Attrs |> List.map (fun (t, v) -> t + "=" + v) |> String.concat ";"))

            Probe.line "dump" (sprintf "FROM|%s|refs=%d|blocks=%s" (fromWanted ()) found.Length (byName |> List.map (fun (n, c) -> sprintf "%s=%d" n c) |> String.concat ";"))

            Probe.line "dump" (sprintf "TAGS|%s" (String.concat ";" tagged))
            tr.Commit()

            let src = env "XH_SWAP_SOURCE"

            if src <> "" then
                if not (File.Exists src) then
                    Probe.line "dump" ("ERR 库图不存在：" + src)
                else
                    use side = new Database(false, true)
                    side.ReadDwgFile(src, FileOpenMode.OpenForReadAndAllShare, false, null)
                    use st = side.TransactionManager.StartTransaction()
                    let sbt = st.GetObject(side.BlockTableId, OpenMode.ForRead) :?> BlockTable

                    if not (sbt.Has block) then
                        Probe.line "dump" ("ERR 库图无块：" + block)
                    else
                        let btr = st.GetObject(sbt.[block], OpenMode.ForRead) :?> BlockTableRecord
                        let mutable n = 0

                        for eid in btr do
                            match st.GetObject(eid, OpenMode.ForRead) with
                            | :? AttributeDefinition as ad ->
                                n <- n + 1

                                Probe.line
                                    "SRCATT"
                                    (sprintf "%s|%s|%s|%d|%s,%s" ad.Tag ad.Prompt (num ad.Height) ad.FieldLength (num ad.AlignmentPoint.X) (num ad.AlignmentPoint.Y))
                            | :? Entity as e -> Probe.line "SRCENT" (sprintf "%s|%s|%s" (e.GetType().Name) e.Layer (e.Handle.ToString()))
                            | _ -> ()

                        let o = btr.Origin

                        Probe.line
                            "dump"
                            (sprintf "SRC|%s|%s|attdefs=%d|origin=%s" (Path.GetFileName src) block n (pt o))

                        st.Commit()
    with ex ->
        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
        Probe.line "dump" ("ERR " + msg)

// ── 替换 ────────────────────────────────────────────────────────────────────

/// XH_SWAP_MAP 每行 `源tag=目标tag`；返回 源tag(大写) -> 目标tag(大写)
let private readMap () =
    let path = env "XH_SWAP_MAP"

    if path = "" || not (File.Exists path) then
        Map.empty
    else
        File.ReadLines(path, Encoding.Default)
        |> Seq.map (fun l -> l.Trim())
        |> Seq.filter (fun l -> l <> "" && not (l.StartsWith "#"))
        |> Seq.choose (fun l ->
            let p = l.Split([| '=' |])

            if p.Length >= 2 && p.[0].Trim() <> "" && p.[1].Trim() <> "" then
                Some(p.[0].Trim().ToUpperInvariant(), p.[1].Trim().ToUpperInvariant())
            else
                Probe.line "map" ("跳过字段不足的行：" + l)
                None)
        |> Map.ofSeq

/// 把库图里的块定义克隆进当前库（不带任何块参照）。返回是否新导入。
let private importBlock (db: Database) (srcPath: string) (block: string) =
    use side = new Database(false, true)
    side.ReadDwgFile(srcPath, FileOpenMode.OpenForReadAndAllShare, false, null)
    use st = side.TransactionManager.StartTransaction()
    let sbt = st.GetObject(side.BlockTableId, OpenMode.ForRead) :?> BlockTable

    if not (sbt.Has block) then
        failwithf "库图无块：%s" block
    else
        let ids = new ObjectIdCollection()
        ids.Add(sbt.[block]) |> ignore
        let mapping = new IdMapping()
        side.WblockCloneObjects(ids, db.BlockTableId, mapping, DuplicateRecordCloning.Replace, false)
        st.Commit()

/// 库里的块定义其属性定义（顺序即定义顺序）。
let private defsOf (tr: Transaction) (btr: BlockTableRecord) =
    [ for eid in btr do
          match tr.GetObject(eid, OpenMode.ForRead) with
          | :? AttributeDefinition as ad -> yield ad
          | _ -> () ]

let private dy () =
    match Double.TryParse(env "XH_SWAP_DY", NumberStyles.Float, inv) with
    | true, v -> v
    | _ -> 0.0

/// 把图层上的块参照换成目标行块并迁移属性，另存 XH_SWAP_OUT。
/// 输出 `SWAP|handle|旧块名|新坐标|属性n`；末尾 `swap DONE`，失败 `FAIL`。
let swap () =
    try
        let src = env "XH_SWAP_SOURCE"
        let out = env "XH_SWAP_OUT"
        let layer = layerWanted ()
        let block = blockWanted ()
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "swap" "ERR WorkingDatabase=null"
        elif src = "" || out = "" || not (File.Exists src) then
            Probe.line "swap" ("ERR 库图或输出未设/不存在|" + src + "|" + out)
        else
            let maps = readMap ()

            // 1) 块定义先就位（独立一步，避免与外层事务抢块表）
            let imported =
                let has =
                    use pre = db.TransactionManager.StartTransaction()
                    let bt0 = pre.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
                    let h = bt0.Has block
                    pre.Commit()
                    h

                if not has then importBlock db src block
                not has

            Probe.line "swap" (sprintf "BLOCK|%s|%s" block (if imported then "新导入" else "图中已有"))

            // 2) 替换
            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let tbtr = tr.GetObject(bt.[block], OpenMode.ForRead) :?> BlockTableRecord
            let defs = defsOf tr tbtr
            let defTags = defs |> List.map (fun ad -> ad.Tag.ToUpperInvariant()) |> Set.ofList
            let found = hits tr db layer (fromWanted ())
            let problems = ResizeArray<string>()
            let delta = Vector3d(0.0, dy (), 0.0)
            let mutable done' = 0

            for h in found do
                try
                    let old = h.Br
                    let srcMap =
                        h.Attrs
                        |> List.map (fun (t, v) -> t.ToUpperInvariant(), v)
                        |> Map.ofSeq

                    // 目标 tag -> 值：先按映射取，再按同名兜底
                    let values = Dictionary<string, string>()

                    for KeyValue(srcTag, dstTag) in maps do
                        match Map.tryFind srcTag srcMap with
                        | Some v -> values.[dstTag] <- v
                        | None -> ()

                    for KeyValue(t, v) in srcMap do
                        if Set.contains t defTags && not (values.ContainsKey t) then
                            values.[t] <- v

                    // 位号迁移：Remark 里纯字母代号搬到 TAG，Remark 置空（中文备注不动）
                    if env "XH_SWAP_REMARK_TO_TAG" = "1" then
                        let remarkField =
                            match env "XH_SWAP_REMARK_FIELD" with
                            | "" -> "REMARK"
                            | v -> v.Trim().ToUpperInvariant()

                        let tagField =
                            match env "XH_SWAP_TAG_FIELD" with
                            | "" -> "TAG"
                            | v -> v.Trim().ToUpperInvariant()

                        let has k = values.ContainsKey k

                        let remark =
                            if has remarkField then values.[remarkField].Trim() else ""

                        let tagNow = if has tagField then values.[tagField].Trim() else ""

                        if remark <> "" && tagNow = "" && Regex.IsMatch(remark, "^[A-Za-z]{1,8}$") then
                            values.[tagField] <- remark
                            values.[remarkField] <- ""

                    let pos = old.Position + delta
                    let rot = old.Rotation
                    let scale = old.ScaleFactors
                    let layerName = old.Layer
                    let owner = tr.GetObject(old.OwnerId, OpenMode.ForWrite) :?> BlockTableRecord

                    old.UpgradeOpen()
                    old.Erase() |> ignore

                    let nr = new BlockReference(pos, tbtr.ObjectId)
                    nr.Layer <- layerName
                    nr.Rotation <- rot
                    nr.ScaleFactors <- scale
                    owner.AppendEntity nr |> ignore
                    tr.AddNewlyCreatedDBObject(nr, true)

                    for ad in defs do
                        let ar = new AttributeReference()
                        ar.SetAttributeFromBlock(ad, nr.BlockTransform)

                        match values.TryGetValue(ad.Tag.ToUpperInvariant()) with
                        | true, v -> ar.TextString <- v
                        | _ -> ar.TextString <- ""

                        nr.AttributeCollection.AppendAttribute ar |> ignore
                        tr.AddNewlyCreatedDBObject(ar, true)

                    done' <- done' + 1

                    Probe.line
                        "SWAP"
                        (sprintf
                            "%s|%s|%s|%d|%s"
                            h.Handle
                            h.Name
                            (pt pos)
                            nr.AttributeCollection.Count
                            (values |> Seq.map (fun kv -> kv.Key + "=" + kv.Value) |> String.concat ";"))
                with ex ->
                    problems.Add(h.Handle + "|" + h.Name + "|" + ex.GetType().Name + " " + ex.Message)

            if problems.Count > 0 then
                tr.Abort()

                for p in problems do
                    Probe.line "FAIL" p
            else
                tr.Commit()

                let dir = Path.GetDirectoryName out

                if not (String.IsNullOrWhiteSpace dir) && not (Directory.Exists dir) then
                    Directory.CreateDirectory dir |> ignore

                db.SaveAs(out, DwgVersion.Current)

                Probe.line
                    "swap"
                    (sprintf
                        "DONE|%s|from=%s|to=%s|refs=%d|swapped=%d|map=%d|dy=%s"
                        out
                        (fromWanted ())
                        block
                        found.Length
                        done'
                        maps.Count
                        (num (dy ())))
    with ex ->
        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
        Probe.line "swap" ("ERR " + msg)

/// 独立重开 XH_SWAP_OUT 核验：命中的源块应已清零，目标行块数量与属性 tag 齐全。
let verifyOutput () =
    try
        let out = env "XH_SWAP_OUT"
        let layer = layerWanted ()
        let block = blockWanted ()
        let from = fromWanted ()

        if not (File.Exists out) then
            Probe.line "verify" ("ERR 找不到输出图：" + out)
        else
            use check = new Database(false, true)
            check.ReadDwgFile(out, FileOpenMode.OpenForReadAndAllShare, false, null)
            use tr = check.TransactionManager.StartTransaction()
            let after = hits tr check layer block
            let before = if from = "" then [] else hits tr check layer from
            let bt = tr.GetObject(check.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let defTags =
                if bt.Has block then
                    let btr = tr.GetObject(bt.[block], OpenMode.ForRead) :?> BlockTableRecord
                    defsOf tr btr |> List.map (fun ad -> ad.Tag) |> Set.ofList
                else
                    Set.empty

            let badAttrs = after |> List.filter (fun h -> h.Attrs |> List.map fst |> Set.ofList <> defTags)
            let empties = after |> List.filter (fun h -> h.Attrs |> List.forall (fun (_, v) -> v = ""))

            Probe.line
                "verify"
                (sprintf
                    "DONE|after=%d|before=%d|badAttrs=%d|allEmpty=%d|attdefs=%d|OK=%b"
                    after.Length
                    before.Length
                    badAttrs.Length
                    empties.Length
                    defTags.Count
                    (before.IsEmpty && badAttrs.IsEmpty && after.Length > 0))

            for h in before do
                Probe.line "VERIFYBAD" (sprintf "LEFTOVER|%s|%s|%s" h.Handle h.Name h.Layer)

            for h in badAttrs do
                Probe.line
                    "VERIFYBAD"
                    (sprintf "ATTR|%s|%s" h.Handle (h.Attrs |> List.map fst |> String.concat ","))

            tr.Commit()
    with ex ->
        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
        Probe.line "verify" ("ERR " + msg)
