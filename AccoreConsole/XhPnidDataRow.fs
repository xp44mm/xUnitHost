/// P&ID 数据行块 PNID_DATA_ROW：照参考块 PID_ELEMENT_ROW 的样式，在 WorkingDatabase 里新建块定义。
/// 只在 accoreconsole / Core Console 里跑；只引 acdbmgd + accoremgd；输出一律走 Probe.line。
///   · 行高 4，块原点 (0,2)，左边界 x=0；
///   · 9 列：SYSTEM/TAG/DESCRIPTION/SERVICE/SIZE/MATERIAL/PRESSURE/SPECIFICATION/REMARK；
///   · 属性：字高 3、居中（MiddleCenter）、字段长=列宽、图层 attribute、样式 Standard、宽度系数 0.7；
///   · XH_PNIDROW_OUT 指定另存的 DWG；XH_PNIDROW_VERIFY 独立重开核验。
module AccoreConsole.XhPnidDataRow

open System
open System.Globalization
open System.IO
open Autodesk.AutoCAD.DatabaseServices
open Autodesk.AutoCAD.Geometry

let private inv = CultureInfo.InvariantCulture

let private env (name: string) =
    match Environment.GetEnvironmentVariable name with
    | null -> ""
    | v -> v

let private num (d: float) = d.ToString("0.####", inv)

/// 标记|提示|列宽（用户给定口径）
let fields : (string * string * float) list =
    [ "SYSTEM", "系统", 20.0
      "TAG", "标记", 20.0
      "DESCRIPTION", "描述", 20.0
      "SERVICE", "介质", 12.0
      "SIZE", "尺寸", 10.0
      "MATERIAL", "材质", 10.0
      "PRESSURE", "压力", 10.0
      "SPECIFICATION", "规格", 28.0
      "REMARK", "备注", 20.0 ]

[<Literal>]
let BlockName = "PNID_DATA_ROW"

[<Literal>]
let RowHeight = 4.0

[<Literal>]
let TextHeight = 3.0

[<Literal>]
let AttrLayer = "attribute"

[<Literal>]
let TextStyle = "Standard"

[<Literal>]
let WidthFactor = 0.7

let private totalWidth = fields |> List.sumBy (fun (_, _, w) -> w)

/// 每列的左右边界（含最左 0 与最右 totalWidth）
let boundaries () =
    (0.0, [ for _, _, w in fields -> w ])
    ||> List.scan (+)

let private addLine (tr: Transaction) (btr: BlockTableRecord) (p1: Point3d) (p2: Point3d) =
    let line = new Line(p1, p2)
    line.Layer <- "0"
    btr.AppendEntity line |> ignore
    tr.AddNewlyCreatedDBObject(line, true)

/// 居中属性的插入点：视觉中心在 AlignmentPoint，插入点按参考块惯例略偏左下。
let private insertionPoint (centerX: float) (tag: string) =
    Point3d(centerX - 0.8 * float tag.Length, (RowHeight - TextHeight) / 2.0, 0.0)

/// 在 WorkingDatabase 里定义块、插一个可见参照、另存到 XH_PNIDROW_OUT。
let define () =
    try
        let out = env "XH_PNIDROW_OUT"

        if String.IsNullOrWhiteSpace out then
            Probe.line "pnidrow" "ERR 未设 XH_PNIDROW_OUT"
        else
            let db = HostApplicationServices.WorkingDatabase

            if isNull db then
                Probe.line "pnidrow" "ERR WorkingDatabase=null"
            else
                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForWrite) :?> BlockTable

                if bt.Has BlockName then
                    Probe.line "pnidrow" ("ERR 块已存在：" + BlockName)
                else
                    let btr = new BlockTableRecord()
                    btr.Name <- BlockName
                    btr.Origin <- Point3d(0.0, RowHeight / 2.0, 0.0)
                    bt.Add btr |> ignore
                    tr.AddNewlyCreatedDBObject(btr, true)

                    // 上下两条长线 + 每条列边界一条竖线（含左右两端）
                    addLine tr btr (Point3d(0.0, 0.0, 0.0)) (Point3d(totalWidth, 0.0, 0.0))
                    addLine tr btr (Point3d(0.0, RowHeight, 0.0)) (Point3d(totalWidth, RowHeight, 0.0))

                    for x in boundaries () do
                        addLine tr btr (Point3d(x, 0.0, 0.0)) (Point3d(x, RowHeight, 0.0))

                    // 9 个属性定义：居中，字高 3，字段长=列宽
                    let defs = ResizeArray<AttributeDefinition>()
                    let styles = tr.GetObject(db.TextStyleTableId, OpenMode.ForRead) :?> TextStyleTable
                    let styleId = if styles.Has TextStyle then styles.[TextStyle] else db.Textstyle

                    let mutable left = 0.0

                    for tag, prompt, w in fields do
                        let centerX = left + w / 2.0
                        let ad = new AttributeDefinition()
                        ad.TextStyleId <- styleId
                        // 先设对齐模式，AlignmentPoint 的 setter 才可用（默认对齐下会抛 eNotApplicable）
                        ad.HorizontalMode <- TextHorizontalMode.TextCenter
                        ad.VerticalMode <- TextVerticalMode.TextVerticalMid
                        ad.Justify <- AttachmentPoint.MiddleCenter
                        ad.Position <- insertionPoint centerX tag
                        ad.AlignmentPoint <- Point3d(centerX, RowHeight / 2.0, 0.0)
                        ad.Height <- TextHeight
                        ad.Tag <- tag
                        ad.Prompt <- prompt
                        ad.TextString <- tag
                        ad.FieldLength <- int w
                        ad.WidthFactor <- WidthFactor
                        ad.Rotation <- 0.0
                        ad.Oblique <- 0.0
                        ad.IsMTextAttributeDefinition <- false
                        ad.Invisible <- false
                        ad.Layer <- AttrLayer
                        btr.AppendEntity ad |> ignore
                        tr.AddNewlyCreatedDBObject(ad, true)
                        defs.Add ad
                        left <- left + w

                    // 模型空间插一个参照并带上属性值：打开 DWG 就能看到这一行
                    let model =
                        tr.GetObject(bt.[BlockTableRecord.ModelSpace], OpenMode.ForWrite) :?> BlockTableRecord

                    let br = new BlockReference(Point3d(0.0, RowHeight / 2.0, 0.0), btr.ObjectId)
                    model.AppendEntity br |> ignore
                    tr.AddNewlyCreatedDBObject(br, true)

                    for ad in defs do
                        let ar = new AttributeReference()
                        ar.SetAttributeFromBlock(ad, br.BlockTransform)
                        ar.TextString <- ad.TextString
                        br.AttributeCollection.AppendAttribute ar |> ignore
                        tr.AddNewlyCreatedDBObject(ar, true)

                    tr.Commit()

                    let dir = Path.GetDirectoryName out

                    if not (String.IsNullOrWhiteSpace dir) && not (Directory.Exists dir) then
                        Directory.CreateDirectory dir |> ignore

                    db.SaveAs(out, DwgVersion.Current)

                    Probe.line
                        "pnidrow"
                        (sprintf
                            "OK|%s|%s|w=%s|h=%s|ATT=%d|LINE=%d"
                            BlockName
                            out
                            (num totalWidth)
                            (num RowHeight)
                            defs.Count
                            ((boundaries ()).Length + 2))
    with ex ->
        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
        Probe.line "pnidrow" ("ERR " + msg)

/// 独立重开 XH_PNIDROW_OUT：核对块名/原点/边界线/9 个属性定义/参照属性，逐项给 V 行。
let verify () =
    try
        let out = env "XH_PNIDROW_OUT"

        if String.IsNullOrWhiteSpace out || not (File.Exists out) then
            Probe.line "verify" ("ERR 找不到输出图：" + out)
        else
            use check = new Database(false, true)
            check.ReadDwgFile(out, FileOpenMode.OpenForReadAndAllShare, false, null)
            use tr = check.TransactionManager.StartTransaction()
            let bt = tr.GetObject(check.BlockTableId, OpenMode.ForRead) :?> BlockTable

            if not (bt.Has BlockName) then
                Probe.line "verify" ("ERR 块不存在：" + BlockName)
            else
                let btr = tr.GetObject(bt.[BlockName], OpenMode.ForRead) :?> BlockTableRecord
                let problems = ResizeArray<string>()
                let attrs = ResizeArray<AttributeDefinition>()
                let lines = ResizeArray<Line>()

                for id in btr do
                    match tr.GetObject(id, OpenMode.ForRead) with
                    | :? AttributeDefinition as ad -> attrs.Add ad
                    | :? Line as l -> lines.Add l
                    | _ -> ()

                let wantBounds = boundaries ()
                let gotBounds =
                    lines
                    |> Seq.filter (fun l -> abs (l.StartPoint.X - l.EndPoint.X) < 0.001)
                    |> Seq.map (fun l -> l.StartPoint.X)
                    |> Seq.sort
                    |> List.ofSeq

                let expectedLines = wantBounds.Length + 2
                let org = btr.Origin

                if abs org.X > 0.001 || abs (org.Y - RowHeight / 2.0) > 0.001 then
                    problems.Add(sprintf "原点=%s,%s" (num org.X) (num org.Y))
                if lines.Count <> expectedLines then
                    problems.Add(sprintf "线数=%d 期望=%d" lines.Count expectedLines)
                if gotBounds <> wantBounds then
                    problems.Add("竖线边界不符：" + String.concat "," (gotBounds |> List.map num))

                if attrs.Count <> fields.Length then
                    problems.Add(sprintf "属性数=%d 期望=%d" attrs.Count fields.Length)
                else
                    let byTag =
                        attrs
                        |> Seq.map (fun ad -> ad.Tag, ad)
                        |> Map.ofSeq

                    let mutable left = 0.0

                    for tag, prompt, w in fields do
                        match Map.tryFind tag byTag with
                        | None -> problems.Add("缺属性：" + tag)
                        | Some ad ->
                            let centerX = left + w / 2.0

                            if ad.Prompt <> prompt then
                                problems.Add(sprintf "%s 提示=%s" tag ad.Prompt)
                            if abs (ad.Height - TextHeight) > 0.001 then
                                problems.Add(sprintf "%s 字高=%s" tag (num ad.Height))
                            if ad.FieldLength <> int w then
                                problems.Add(sprintf "%s 字段长=%d" tag ad.FieldLength)
                            if ad.Justify <> AttachmentPoint.MiddleCenter then
                                problems.Add(sprintf "%s 对齐=%s" tag (string ad.Justify))
                            if abs (ad.AlignmentPoint.X - centerX) > 0.001 then
                                problems.Add(sprintf "%s 中心X=%s" tag (num ad.AlignmentPoint.X))
                            if ad.Layer <> AttrLayer then
                                problems.Add(sprintf "%s 图层=%s" tag ad.Layer)
                            if ad.TextStyleName <> TextStyle then
                                problems.Add(sprintf "%s 样式=%s" tag ad.TextStyleName)
                            if abs (ad.WidthFactor - WidthFactor) > 0.001 then
                                problems.Add(sprintf "%s 宽度系数=%s" tag (num ad.WidthFactor))

                            Probe.line
                                "V"
                                (sprintf
                                    "%s|%s|%s|%d|%s|%s,%s|%s|%s"
                                    ad.Tag
                                    ad.Prompt
                                    (num ad.Height)
                                    ad.FieldLength
                                    (string ad.Justify)
                                    (num ad.AlignmentPoint.X)
                                    (num ad.AlignmentPoint.Y)
                                    ad.Layer
                                    ad.TextStyleName)

                        left <- left + w

                // 模型空间参照 + 参照属性
                let model = tr.GetObject(bt.[BlockTableRecord.ModelSpace], OpenMode.ForRead) :?> BlockTableRecord
                let refs = [ for id in model -> id ]
                let mine =
                    refs
                    |> List.choose (fun id ->
                        match tr.GetObject(id, OpenMode.ForRead) with
                        | :? BlockReference as br when br.Name = BlockName -> Some br
                        | _ -> None)

                if mine.Length <> 1 then
                    problems.Add(sprintf "参照数=%d" mine.Length)
                else
                    let arCount = mine.[0].AttributeCollection.Count

                    if arCount <> fields.Length then
                        problems.Add(sprintf "参照属性数=%d" arCount)

                Probe.line
                    "verify"
                    (sprintf
                        "DONE|OK=%b|ATT=%d|LINE=%d|REF=%d|W=%s|H=%s|问题=%d"
                        (problems.Count = 0)
                        attrs.Count
                        lines.Count
                        mine.Length
                        (num totalWidth)
                        (num RowHeight)
                        problems.Count)

                for p in problems do
                    Probe.line "verify" ("DIFF|" + p)

                tr.Commit()
    with ex ->
        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
        Probe.line "verify" ("ERR " + msg)
