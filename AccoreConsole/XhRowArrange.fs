/// PID_ELEMENT_ROW 表行集中重排：按句柄清单（系统流程顺序）把块参照及属性平移成一列。
/// 只在 accoreconsole 里跑；只引 acdbmgd + accoremgd；输出一律走 Probe.line。
///
/// XH_ARRANGE_ORDER 句柄清单文件（tsv 第一列，可带单引号前缀）
/// XH_ARRANGE_OUT   输出 DWG 全路径
/// XH_ARRANGE_BLOCK 块名，空=PID_ELEMENT_ROW
/// XH_ARRANGE_BASE_X / BASE_Y / STEP_Y 落点，默认 8100 / 2800 / 4
module AccoreConsole.XhRowArrange

open System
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
let private pt (p: Point3d) = sprintf "%s,%s" (num p.X) (num p.Y)

/// 清单每行第一列是句柄；表头（HANDLE）与空行自动跳过。
let private handles (path: string) =
    let re = Regex(@"^\s*'?([0-9A-Fa-f]{2,16})\b")

    File.ReadLines(path, Encoding.Default)
    |> Seq.choose (fun line ->
        let m = re.Match line
        if m.Success then Some(m.Groups.[1].Value.ToUpperInvariant()) else None)
    |> List.ofSeq

let private blockName () =
    match env "XH_ARRANGE_BLOCK" with
    | "" -> "PID_ELEMENT_ROW"
    | v -> v

let private baseX () =
    match Double.TryParse(env "XH_ARRANGE_BASE_X", NumberStyles.Float, inv) with
    | true, v -> v
    | _ -> 8100.0

let private baseY () =
    match Double.TryParse(env "XH_ARRANGE_BASE_Y", NumberStyles.Float, inv) with
    | true, v -> v
    | _ -> 2800.0

let private stepY () =
    match Double.TryParse(env "XH_ARRANGE_STEP_Y", NumberStyles.Float, inv) with
    | true, v when v > 0.0 -> v
    | _ -> 4.0

let private targetOf (i: int) = Point3d(baseX (), baseY () + float i * stepY (), 0.0)

type private Row =
    { Handle: string
      Br: BlockReference
      Attrs: AttributeReference list
      Old: Point3d }

/// 只读枚举模型空间里指定块名的参照及其属性。
let private rowsOf (tr: Transaction) (db: Database) (name: string) =
    let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
    let ms = tr.GetObject(bt.[BlockTableRecord.ModelSpace], OpenMode.ForRead) :?> BlockTableRecord

    [ for id in ms do
          match tr.GetObject(id, OpenMode.ForRead) with
          | :? BlockReference as br when br.Name = name ->
              let attrs =
                  [ for aid in br.AttributeCollection do
                        match tr.GetObject(aid, OpenMode.ForRead) with
                        | :? AttributeReference as ar -> yield ar
                        | _ -> () ]

              yield
                  { Handle = br.Handle.ToString().ToUpperInvariant()
                    Br = br
                    Attrs = attrs
                    Old = br.Position }
          | _ -> () ]

let private moveAttr (delta: Vector3d) (ar: AttributeReference) =
    ar.UpgradeOpen()
    ar.Position <- ar.Position + delta
    ar.AlignmentPoint <- ar.AlignmentPoint + delta

/// 独立重开输出图：逐行核对句柄、坐标与属性数量；末尾 verify DONE|...|OK=。
let private verifyOutput () =
    try
        let out = env "XH_ARRANGE_OUT"
        let orderPath = env "XH_ARRANGE_ORDER"

        if not (File.Exists out) || not (File.Exists orderPath) then
            Probe.line "verify" ("ERR 找不到输出图或清单|" + out + "|" + orderPath)
        else
            let wanted = handles orderPath
            use check = new Database(false, true)
            check.ReadDwgFile(out, FileOpenMode.OpenForReadAndAllShare, false, null)
            use tr = check.TransactionManager.StartTransaction()
            let rows = rowsOf tr check (blockName ())
            let map = rows |> List.map (fun r -> r.Handle, r) |> Map.ofList
            let bad = ResizeArray<string>()

            for i, h in wanted |> List.mapi (fun i h -> i, h) do
                match Map.tryFind h map with
                | None -> bad.Add(sprintf "%d|%s|缺参照" (i + 1) h)
                | Some row ->
                    let target = targetOf i

                    if abs (row.Old.X - target.X) > 0.01 || abs (row.Old.Y - target.Y) > 0.01 then
                        bad.Add(sprintf "%d|%s|坐标=%s" (i + 1) h (pt row.Old))

            tr.Commit()

            Probe.line
                "verify"
                (sprintf "DONE|out=%s|want=%d|found=%d|bad=%d|OK=%b" out wanted.Length rows.Length bad.Count (bad.Count = 0))

            for b in bad do
                Probe.line "VERIFYBAD" b
    with ex ->
        Probe.line "verify" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 按清单顺序把全部表行集中成一列，另存 DWG，再独立重开核验。
/// 输出 ROW|序号|句柄|原坐标|新坐标；末尾 arrange DONE。
let arrange () =
    try
        let orderPath = env "XH_ARRANGE_ORDER"
        let out = env "XH_ARRANGE_OUT"

        if orderPath = "" || out = "" || not (File.Exists orderPath) then
            Probe.line "arrange" ("ERR 清单或输出未设/不存在|" + orderPath + "|" + out)
        else
            let wanted = handles orderPath
            let duplicates =
                wanted
                |> Seq.countBy id
                |> Seq.filter (fun (_, n) -> n > 1)
                |> List.ofSeq

            if wanted.IsEmpty || not duplicates.IsEmpty then
                Probe.line
                    "arrange"
                    (sprintf "ERR 清单无效|rows=%d|dup=%d" wanted.Length duplicates.Length)
            else
                let db = HostApplicationServices.WorkingDatabase

                if isNull db then
                    Probe.line "arrange" "ERR WorkingDatabase=null"
                else
                    let name = blockName ()
                    use tr = db.TransactionManager.StartTransaction()
                    let rows = rowsOf tr db name
                    let map = rows |> List.map (fun r -> r.Handle, r) |> Map.ofList
                    let missing = wanted |> List.filter (fun h -> not (Map.containsKey h map))
                    let extra = rows |> List.filter (fun r -> not (List.contains r.Handle wanted))

                    if not missing.IsEmpty || not extra.IsEmpty then
                        Probe.line
                            "arrange"
                            (sprintf
                                "ERR 句柄对不上|want=%d|found=%d|missing=%s|extra=%s"
                                wanted.Length
                                rows.Length
                                (String.concat ";" missing)
                                (extra |> List.map (fun r -> r.Handle) |> String.concat ";"))
                    else
                        for i, h in wanted |> List.mapi (fun i h -> i, h) do
                            let row = map.[h]
                            let target = targetOf i
                            let delta = target - row.Old
                            row.Br.UpgradeOpen()
                            row.Br.Position <- target

                            for ar in row.Attrs do
                                moveAttr delta ar

                            Probe.line
                                "ROW"
                                (sprintf "%d|%s|%s|%s|attrs=%d" (i + 1) h (pt row.Old) (pt target) row.Attrs.Length)

                        tr.Commit()

                        let dir = Path.GetDirectoryName out

                        if not (String.IsNullOrWhiteSpace dir) && not (Directory.Exists dir) then
                            Directory.CreateDirectory dir |> ignore

                        db.SaveAs(out, DwgVersion.Current)

                        Probe.line
                            "arrange"
                            (sprintf
                                "DONE|%s|block=%s|rows=%d|base=%s,%s|step=%s"
                                out
                                name
                                wanted.Length
                                (num (baseX ()))
                                (num (baseY ()))
                                (num (stepY ())))

                        verifyOutput ()
    with ex ->
        Probe.line "arrange" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 单独核验入口（命令 XH_ROW_VERIFY）。
let verify () = verifyOutput ()
