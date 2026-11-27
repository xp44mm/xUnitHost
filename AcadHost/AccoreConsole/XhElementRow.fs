/// P&ID 表行块：只读探查模板块定义（PID_DATAROW），供新建 PID_ELEMENT_ROW 参照。
/// 只在 accoreconsole 里跑；只引 acdbmgd + accoremgd；输出一律走 Probe.line。
/// XH_ELROW_BLOCKS：竖线分隔的块名，空=PID_DATAROW。
module AccoreConsole.XhElementRow

open System
open System.Globalization
open Autodesk.AutoCAD.DatabaseServices
open Autodesk.AutoCAD.Geometry

let private inv = CultureInfo.InvariantCulture

let private env (name: string) =
    match Environment.GetEnvironmentVariable name with
    | null -> ""
    | v -> v

let private num (d: float) = d.ToString("0.####", inv)

let private pt (p: Point3d) = sprintf "%s,%s,%s" (num p.X) (num p.Y) (num p.Z)
let private pt2 (p: Point2d) = sprintf "%s,%s" (num p.X) (num p.Y)

let private blockNames () =
    match env "XH_ELROW_BLOCKS" with
    | "" -> [ "PID_DATAROW" ]
    | v -> v.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> List.ofArray

/// 只读列出模板块：原点、每个实体的类型/图层/样式/坐标/属性字段。
/// 输出前缀 `ELROW`，末尾 `ELROW DONE`。
let dump () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "elrow" "ERR WorkingDatabase=null"
        else
            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable

            for name in blockNames () do
                if not (bt.Has name) then
                    Probe.line "elrow" ("MISS|" + name)
                else
                    let btr = tr.GetObject(bt.[name], OpenMode.ForRead) :?> BlockTableRecord
                    let ids = [ for eid in btr -> eid ]

                    Probe.line
                        "ELROW"
                        (sprintf
                            "BLOCK|%s|ORG|%s|ENT|%d|ANON=%b"
                            btr.Name
                            (pt btr.Origin)
                            ids.Length
                            btr.IsAnonymous)

                    for eid in ids do
                        let e = tr.GetObject(eid, OpenMode.ForRead)

                        match e with
                        | :? AttributeDefinition as ad ->
                            Probe.line
                                "ELROW"
                                (sprintf
                                    "ATT|TAG=%s|PROMPT=%s|DEF=%s|H=%s|P=%s|AP=%s|FL=%d|STYLE=%s|LAYER=%s|JUST=%s|ROT=%s|WF=%s|OB=%s|MTEXT=%b|INVIS=%b"
                                    ad.Tag
                                    ad.Prompt
                                    ad.TextString
                                    (num ad.Height)
                                    (pt ad.Position)
                                    (pt ad.AlignmentPoint)
                                    ad.FieldLength
                                    ad.TextStyleName
                                    ad.Layer
                                    (string ad.Justify)
                                    (num ad.Rotation)
                                    (num ad.WidthFactor)
                                    (num ad.Oblique)
                                    ad.IsMTextAttributeDefinition
                                    ad.Invisible)
                        | :? Line as l ->
                            Probe.line
                                "ELROW"
                                (sprintf
                                    "LINE|LAYER=%s|LT=%s|P1=%s|P2=%s"
                                    l.Layer
                                    l.Linetype
                                    (pt l.StartPoint)
                                    (pt l.EndPoint))
                        | :? Polyline as pl ->
                            let verts =
                                [ for i in 0 .. pl.NumberOfVertices - 1 -> pt (pl.GetPoint3dAt i) ]
                                |> String.concat ";"

                            Probe.line
                                "ELROW"
                                (sprintf "POLY|LAYER=%s|CLOSED=%b|V=%s" pl.Layer pl.Closed verts)
                        | :? MText as mt ->
                            Probe.line
                                "ELROW"
                                (sprintf
                                    "MTEXT|LAYER=%s|H=%s|P=%s|TXT=%s"
                                    mt.Layer
                                    (num mt.TextHeight)
                                    (pt mt.Location)
                                    mt.Contents)
                        | :? DBText as tx ->
                            Probe.line
                                "ELROW"
                                (sprintf
                                    "TEXT|LAYER=%s|H=%s|P=%s|TXT=%s"
                                    tx.Layer
                                    (num tx.Height)
                                    (pt tx.Position)
                                    tx.TextString)
                        | _ ->
                            Probe.line
                                "ELROW"
                                (sprintf
                                    "ENT|%s|HANDLE=%s|LAYER=%s"
                                    (e.GetType().Name)
                                    (string e.Handle)
                                    (e :?> Entity).Layer)

            tr.Commit()
            Probe.line "elrow" "DONE"
    with ex ->
        Probe.line "elrow" ("ERR " + ex.GetType().Name + " " + ex.Message)
