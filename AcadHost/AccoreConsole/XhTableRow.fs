/// 表行块定义（只在 accoreconsole / Core Console 里跑，绝不碰用户开着的图）。
/// 在 WorkingDatabase 里新建块 TABLE_ROW：
///   · 块原点 = (0, 行高/2) —— 左边中间；
///   · 几何 y=0..4，x 按 12 列列宽累加，上下边线 + 每列一条分隔线；
///   · 12 个 AttributeDefinition（单行文字），字高 3，字段长度 = 列宽；
///   · 保存一份块参照到模型空间，打开图即可看见这一行；
///   · 用 XH_TBLROW_OUT 指定输出 DWG 全路径。
module AccoreConsole.XhTableRow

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

/// 标记|提示|列宽（与 SNCR P&ID 字段表一致）
let fields : (string * string * float) list =
    [ "Handle", "句柄", 10.0
      "Block", "块名称", 10.0
      "Actuator", "执行器", 10.0
      "Description", "描述", 16.0
      "Tag", "位号", 15.0
      "Service", "介质", 10.0
      "Material", "材料", 10.0
      "Pressure Rating", "压力等级", 17.0
      "Size", "尺寸", 10.0
      "System", "所属系统", 20.0
      "Specification", "规格", 60.0
      "Remark", "备注", 12.0 ]

[<Literal>]
let BlockName = "TABLE_ROW"

[<Literal>]
let RowHeight = 4.0

[<Literal>]
let TextHeight = 3.0

/// 文字离列左边界的距离
[<Literal>]
let Margin = 0.5

let private num (d: float) = d.ToString("0.####", inv)

let private addLine (tr: Transaction) (btr: BlockTableRecord) (p1: Point3d) (p2: Point3d) =
    let line = new Line(p1, p2)
    line.Layer <- "0"
    btr.AppendEntity line |> ignore
    tr.AddNewlyCreatedDBObject(line, true)

/// 在新图里定义块并另存为 DWG。
let define () =
    try
        let out = env "XH_TBLROW_OUT"

        if String.IsNullOrWhiteSpace out then
            Probe.line "tblrow" "ERR 未设 XH_TBLROW_OUT"
        else
            let db = HostApplicationServices.WorkingDatabase

            if isNull db then
                Probe.line "tblrow" "ERR WorkingDatabase=null"
            else
                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForWrite) :?> BlockTable

                if bt.Has BlockName then
                    Probe.line "tblrow" ("ERR 块已存在：" + BlockName)
                else
                    let totalWidth = fields |> List.sumBy (fun (_, _, w) -> w)
                    let btr = new BlockTableRecord()
                    btr.Name <- BlockName
                    btr.Origin <- Point3d(0.0, RowHeight / 2.0, 0.0)
                    bt.Add btr |> ignore
                    tr.AddNewlyCreatedDBObject(btr, true)

                    // 行边框：上下两条长线 + 13 条列分隔线（含左右两端）
                    addLine tr btr (Point3d(0.0, 0.0, 0.0)) (Point3d(totalWidth, 0.0, 0.0))
                    addLine tr btr (Point3d(0.0, RowHeight, 0.0)) (Point3d(totalWidth, RowHeight, 0.0))
                    addLine tr btr (Point3d(0.0, 0.0, 0.0)) (Point3d(0.0, RowHeight, 0.0))

                    let mutable sx = 0.0

                    for _, _, w in fields do
                        sx <- sx + w
                        addLine tr btr (Point3d(sx, 0.0, 0.0)) (Point3d(sx, RowHeight, 0.0))

                    // 属性定义：单行文字，字高 3，基线放在行高中线略下（视觉居中）
                    let mutable ax = 0.0

                    for tag, prompt, w in fields do
                        let ad = new AttributeDefinition()
                        ad.Position <- Point3d(ax + Margin, (RowHeight - TextHeight) / 2.0, 0.0)
                        ad.Height <- TextHeight
                        ad.Tag <- tag
                        ad.Prompt <- prompt
                        ad.TextString <- ""
                        ad.FieldLength <- int w
                        ad.IsMTextAttributeDefinition <- false
                        ad.Layer <- "0"
                        btr.AppendEntity ad |> ignore
                        tr.AddNewlyCreatedDBObject(ad, true)
                        ax <- ax + w

                    // 插一个参照到模型空间：打开 DWG 直接看得见这一行
                    let model =
                        tr.GetObject(bt.[BlockTableRecord.ModelSpace], OpenMode.ForWrite) :?> BlockTableRecord

                    let br = new BlockReference(Point3d(0.0, RowHeight / 2.0, 0.0), btr.ObjectId)
                    model.AppendEntity br |> ignore
                    tr.AddNewlyCreatedDBObject(br, true)
                    tr.Commit()

                    let dir = Path.GetDirectoryName out

                    if not (String.IsNullOrWhiteSpace dir) && not (Directory.Exists dir) then
                        Directory.CreateDirectory dir |> ignore

                    db.SaveAs(out, DwgVersion.Current)
                    Probe.line "tblrow" (sprintf "OK|%s|%s|w=%s|h=%s|attrs=%d" BlockName out (num totalWidth) (num RowHeight) fields.Length)
    with ex ->
        Probe.line "tblrow" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 独立重开核验：块名 / 原点 / 属性数量 / 每个 tag|prompt|字高|字段长。
let verify () =
    try
        let out = env "XH_TBLROW_OUT"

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
                let attrs = ResizeArray<string * string * float * int>()
                let mutable lines = 0

                for id in btr do
                    match tr.GetObject(id, OpenMode.ForRead) with
                    | :? AttributeDefinition as ad ->
                        attrs.Add(ad.Tag, ad.Prompt, ad.Height, ad.FieldLength)
                    | :? Line ->
                        lines <- lines + 1
                    | _ -> ()

                let expected =
                    fields |> List.map (fun (t, p, w) -> t, p, TextHeight, int w)

                let same = List.ofSeq attrs = expected
                let org = btr.Origin

                Probe.line
                    "verify"
                    (sprintf
                        "BLOCK=%s|ORG=%s,%s|ATTR=%d|LINE=%d|MATCH=%b"
                        btr.Name
                        (num org.X)
                        (num org.Y)
                        attrs.Count
                        lines
                        same)

                for tag, prompt, h, fl in attrs do
                    Probe.line "V" (sprintf "%s|%s|%s|%d" tag prompt (num h) fl)

                tr.Commit()
    with ex ->
        Probe.line "verify" ("ERR " + ex.GetType().Name + " " + ex.Message)
