/// 块定义 Xdata 读写（只在 accoreconsole / Core Console 里跑）。
/// 引用面仍然只有 acdbmgd + accoremgd；输出一律走 Probe.line（Console + ACADMGDHOST_LOG）。
///
/// 命令：
///   XH_XD_DUMP    导出块定义内部实体几何（每行一个实体），供离线分析接入点。
///                 参数走环境变量 XH_XD_BLOCKS（块名，竖线分隔；空=全部非匿名块）。
///   XH_XD_WRITE   按 recipe 给块定义写 Xdata，写完立刻读回逐条比对。
///   XH_XD_VERIFY  全新进程重开图纸读 Xdata，做持久化验证。
///   XH_XD_SHOW    读指定块 Xdata，按原始组码逐行打印（人工核对格式用）。
///   三者 recipe 均走环境变量 XH_XD_RECIPE（UTF-8）。
///
/// Xdata 结构（用户 2026-11-17 定的点向式格式，2026-11-22 应用名改为 PID_CONNECTION）：
///   1001  PID_CONNECTION            ; 注册应用名
///   1000  VALVE                     ; 块类型标识
///   1070  2                         ; 接入点数量（int16）
///   1000  ATTACHMENTPOINT1
///   1010  x / 1020  y / 1030  z      ; 位置（Xdata 三维点）
///   1010  dx/ 1020  dy/ 1030  dz     ; 方向（单位矢量，指向块内）
///   1000  ATTACHMENTPOINT2 ...       ; 重复 N 次
///
/// recipe 每行（竖线分隔，字段数可变）：
///   blockName|appName|KIND|AP1x,AP1y|AP1dx,AP1dy|AP2x,AP2y|AP2dx,AP2dy|...
///   接入点数量 N = (字段数 - 3) / 2；Z 恒为 0.0（二维图）。
module AccoreConsole.XhXdata

open System
open System.Globalization
open System.IO
open System.Text
open Autodesk.AutoCAD.DatabaseServices
open Autodesk.AutoCAD.Geometry

let private inv = CultureInfo.InvariantCulture
let private f (v: float) = v.ToString("0.########", inv)

let private env (name: string) =
    match Environment.GetEnvironmentVariable name with
    | null -> ""
    | v -> v

/// 从 "x,y" 解析二维点；无效返回 (0,0)
let private xy (text: string) : float * float =
    let parts = text.Split([| ',' |])
    if parts.Length >= 2 then
        match Double.TryParse(parts.[0], NumberStyles.Float, inv),
              Double.TryParse(parts.[1], NumberStyles.Float, inv) with
        | (true, a), (true, b) -> a, b
        | _ -> 0.0, 0.0
    else 0.0, 0.0

/// 导出块定义内部实体几何。
/// 只导出定位相关实体：LINE / LWPOLYLINE / CIRCLE / ARC / INSERT / POINT。
let dumpBlocks () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "dump" "WorkingDatabase = null"
        else
            let filter =
                (env "XH_XD_BLOCKS").Split([| '|' |], StringSplitOptions.RemoveEmptyEntries)
                |> Set.ofArray

            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable

            for btrId in bt do
                let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord

                if (not btr.IsAnonymous) && (Set.isEmpty filter || Set.contains btr.Name filter) then
                    Probe.line "BLOCK" (btr.Name + "|origin=" + f btr.Origin.X + "," + f btr.Origin.Y)

                    for eid in btr do
                        let e = tr.GetObject(eid, OpenMode.ForRead) :?> Entity
                        let kind = e.GetType().Name

                        let detail =
                            match e with
                            | :? Line as l ->
                                sprintf "L|%s,%s|%s,%s" (f l.StartPoint.X) (f l.StartPoint.Y) (f l.EndPoint.X) (f l.EndPoint.Y)
                            | :? Circle as c ->
                                sprintf "C|%s,%s|r=%s" (f c.Center.X) (f c.Center.Y) (f c.Radius)
                            | :? Arc as a ->
                                sprintf "A|%s,%s|r=%s|ang=%s,%s" (f a.Center.X) (f a.Center.Y) (f a.Radius) (f a.StartAngle) (f a.EndAngle)
                            | :? DBPoint as pt ->
                                sprintf "P|%s,%s" (f pt.Position.X) (f pt.Position.Y)
                            | :? Polyline as pl ->
                                let vs =
                                    [ for i in 0 .. pl.NumberOfVertices - 1 ->
                                        let p = pl.GetPoint3dAt i
                                        sprintf "%s,%s" (f p.X) (f p.Y) ]
                                "PL|" + String.concat ";" vs
                            | :? BlockReference as br ->
                                sprintf "I|%s|%s,%s" br.Name (f br.Position.X) (f br.Position.Y)
                            | _ -> ""

                        if detail <> "" then Probe.line "E" (btr.Name + "|" + kind + "|" + detail)

            tr.Commit()
            Probe.line "dump" "DONE"
    with ex ->
        Probe.line "dump" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 把一条 recipe 行转成新格式 Xdata 的 TypedValue 列表。
/// 返回值：块名、appName、TypedValue 数组；解析失败抛异常。
let parseRecipeLine (line: string) : string * string * TypedValue array =
    let parts = line.Split([| '|' |])
    if parts.Length < 5 then failwithf "字段不足 5：%s" line
    if (parts.Length - 3) % 2 <> 0 then failwithf "接入点字段不成对：%s" line

    let block = parts.[0]
    let app = parts.[1]
    let kind = parts.[2]
    let n = (parts.Length - 3) / 2
    if n < 1 then failwithf "接入点数量为 0：%s" line

    // 1001 必须是第一段；1070 值是 int16；1010/1020/1030 是 Xdata 点的三个双精度分量
    let vs = ResizeArray<TypedValue>()
    vs.Add(TypedValue(1001, app))
    vs.Add(TypedValue(1000, kind))
    vs.Add(TypedValue(1070, int16 n))

    for i in 0 .. n - 1 do
        let px, py = xy parts.[3 + i * 2]
        let dx, dy = xy parts.[4 + i * 2]
        vs.Add(TypedValue(1000, sprintf "ATTACHMENTPOINT%d" (i + 1)))
        // 一个 1010 + Point3d 会由 AutoCAD 展开成 1010/1020/1030 三个组码（Z=0）
        vs.Add(TypedValue(1010, Point3d(px, py, 0.0)))
        vs.Add(TypedValue(1010, Point3d(dx, dy, 0.0)))

    block, app, vs.ToArray()

/// 从 Xdata 数组里切出目标 app 的那一段（含开头 1001，不含下一段 1001）
let private xdataOfApp (app: string) (arr: TypedValue array) : TypedValue array =
    match arr |> Array.tryFindIndex (fun tv -> tv.TypeCode = 1001s && string tv.Value = app) with
    | None -> [||]
    | Some i ->
        let endIdx =
            arr.[i + 1 ..]
            |> Array.tryFindIndex (fun tv -> tv.TypeCode = 1001s)
            |> Option.map (fun k -> i + 1 + k)
            |> Option.defaultValue arr.Length
        arr.[i .. endIdx - 1]

/// AutoCAD 写 Xdata 时把一个 1010+Point3d 展开成连续 1010/1020/1030 三个双精度。
/// 归一化：把这样的三元组折叠回单个 (1010, Point3d)，便于期望值逐项比对。
let private foldPoints (arr: TypedValue array) : TypedValue array =
    let out = ResizeArray<TypedValue>()
    let mutable i = 0
    while i < arr.Length do
        if i + 2 < arr.Length
           && arr.[i].TypeCode = 1010s && arr.[i].Value :? Point3d
           && arr.[i + 1].TypeCode = 1020s && arr.[i + 2].TypeCode = 1030s then
            // 期望侧：Point3d 已是一个 TypedValue
            out.Add arr.[i]
            i <- i + 1
        elif i + 2 < arr.Length
             && arr.[i].TypeCode = 1010s && arr.[i].Value :? float
             && arr.[i + 1].TypeCode = 1020s && arr.[i + 2].TypeCode = 1030s then
            // 读回侧：三个 double → 折叠成 Point3d
            let x = arr.[i].Value :?> float
            let y = arr.[i + 1].Value :?> float
            let z = arr.[i + 2].Value :?> float
            out.Add(TypedValue(1010, Point3d(x, y, z)))
            i <- i + 3
        else
            out.Add arr.[i]
            i <- i + 1
    out.ToArray()

/// 单个 TypedValue 值比较：Point3d 按坐标比，浮点用 1e-9 容差，其余直接比
let private tvEqual (a: TypedValue) (b: TypedValue) =
    if a.TypeCode <> b.TypeCode then false
    else
        match a.Value with
        | :? Autodesk.AutoCAD.Geometry.Point3d as pa ->
            match b.Value with
            | :? Autodesk.AutoCAD.Geometry.Point3d as pb ->
                abs (pa.X - pb.X) < 1e-9 && abs (pa.Y - pb.Y) < 1e-9 && abs (pa.Z - pb.Z) < 1e-9
            | _ -> false
        | :? float as da ->
            match b.Value with
            | :? float as db -> abs (da - db) < 1e-9
            | _ -> false
        | va -> va = b.Value

/// 核对读回的 Xdata 与期望是否逐项一致（只比较目标 app 段）
let sameXdata (app: string) (expect: TypedValue array) (back: TypedValue array) =
    let e = expect |> xdataOfApp app |> foldPoints
    let b = back |> xdataOfApp app |> foldPoints
    b.Length = e.Length && Array.forall2 tvEqual e b

/// 诊断：逐个 TypedValue 单元素构造 ResultBuffer，定位 Autodesk 不接受的类型/组码。
let dbgTypes () =
    let cases : (string * TypedValue) list =
        [ "1001 string", TypedValue(1001, "PID_CONNECTION")
          "1000 string", TypedValue(1000, "VALVE")
          "1070 int16", TypedValue(1070, int16 2)
          "1070 int32", TypedValue(1070, 2)
          "1010 double", TypedValue(1010, -2.0)
          "1040 double", TypedValue(1040, 0.0)
          "1010 Point3d", TypedValue(1010, Point3d(-2.0, 0.0, 0.0))
          "1010 Vector3d", TypedValue(1010, Vector3d(1.0, 0.0, 0.0)) ]
    for label, tv in cases do
        try
            use rb = new ResultBuffer([| tv |])
            Probe.line "DBG" (label + " -> OK code=" + string tv.TypeCode)
        with ex ->
            Probe.line "DBG" (label + " -> ERR " + ex.GetType().Name + " " + ex.Message)
    Probe.line "dbg" "DONE"

/// 按 recipe 写 Xdata，写完读回比对每个 TypedValue。
let writeXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "write" "WorkingDatabase = null"
        else
            let recipePath = env "XH_XD_RECIPE"
            if String.IsNullOrWhiteSpace recipePath || not (File.Exists recipePath) then
                Probe.line "write" ("ERR recipe 不存在：" + recipePath)
            else
                let rows =
                    File.ReadAllLines(recipePath, Encoding.UTF8)
                    |> Array.map (fun l -> l.Trim())
                    |> Array.filter (fun l -> l <> "" && not (l.StartsWith "#"))

                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable

                // 确保注册应用名都在 RegAppTable
                let appIds = tr.GetObject(db.RegAppTableId, OpenMode.ForWrite) :?> RegAppTable

                let ensureApp (app: string) =
                    if not (appIds.Has app) then
                        let rec' = new RegAppTableRecord()
                        rec'.Name <- app
                        appIds.Add rec' |> ignore
                        tr.AddNewlyCreatedDBObject(rec', true)

                let mutable ok = 0
                let mutable bad = 0

                for row in rows do
                    try
                        let block, app, vs = parseRecipeLine row
                        ensureApp app

                        if not (bt.Has block) then
                            Probe.line "MISS" (block + "|" + app)
                            bad <- bad + 1
                        else
                            let btr = tr.GetObject(bt.[block], OpenMode.ForWrite) :?> BlockTableRecord
                            use rb = new ResultBuffer(vs)
                            btr.XData <- rb

                            // 读回：按目标 app 段逐项比对
                            let back = btr.XData
                            if isNull back then
                                Probe.line "FAIL" (block + "|读回 null")
                                bad <- bad + 1
                            elif sameXdata app vs (back.AsArray()) then
                                Probe.line "OK" (block + "|" + app + "|" + string vs.Length + " tvs")
                                ok <- ok + 1
                            else
                                Probe.line "FAIL" (block + "|读回不一致")
                                bad <- bad + 1
                    with ex ->
                        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
                        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
                        Probe.line "FAIL" (row + "|" + msg)
                        bad <- bad + 1

                tr.Commit()
                Probe.line "write" (sprintf "DONE|%d/%d" ok bad)
    with ex ->
        Probe.line "write" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 独立持久化验证：在全新进程里重开图纸读 Xdata，核对 recipe 期望。
let verifyXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "verify" "WorkingDatabase = null"
        else
            let recipePath = env "XH_XD_RECIPE"
            if String.IsNullOrWhiteSpace recipePath || not (File.Exists recipePath) then
                Probe.line "verify" ("ERR recipe 不存在：" + recipePath)
            else
                let rows =
                    File.ReadAllLines(recipePath, Encoding.UTF8)
                    |> Array.map (fun l -> l.Trim())
                    |> Array.filter (fun l -> l <> "" && not (l.StartsWith "#"))

                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
                let mutable ok = 0
                let mutable bad = 0

                for row in rows do
                    try
                        let block, app, vs = parseRecipeLine row

                        if not (bt.Has block) then
                            Probe.line "V/NONE" (block + "|块不存在")
                            bad <- bad + 1
                        else
                            let btr = tr.GetObject(bt.[block], OpenMode.ForRead) :?> BlockTableRecord
                            let back = btr.XData
                            if isNull back then
                                Probe.line "V/NONE" (block + "|无 Xdata")
                                bad <- bad + 1
                            elif sameXdata app vs (back.AsArray()) then
                                Probe.line "V/OK" (block + "|" + app + "|" + string vs.Length + " tvs")
                                ok <- ok + 1
                            else
                                Probe.line "V/FAIL" (block + "|读回不一致")
                                bad <- bad + 1
                    with ex ->
                        Probe.line "V/FAIL" (row + "|" + ex.GetType().Name + " " + ex.Message)
                        bad <- bad + 1

                tr.Commit()
                Probe.line "verify" (sprintf "DONE|%d/%d" ok bad)
    with ex ->
        Probe.line "verify" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 从 "x,y" / "x,y,z" 解析三维点；z 缺省 0。
let private pt3 (text: string) : float * float * float =
    let parts = text.Split([| ',' |])
    let at i = if parts.Length > i then parts.[i] else "0"
    match Double.TryParse(at 0, NumberStyles.Float, inv),
          Double.TryParse(at 1, NumberStyles.Float, inv),
          Double.TryParse(at 2, NumberStyles.Float, inv) with
    | (true, x), (true, y), (true, z) -> x, y, z
    | _ -> 0.0, 0.0, 0.0

/// 新版 recipe（连接线示例，应用名含下划线）：
///   blockName|appName|text1~text2~...|pipeName1|start(x,y,z)|end(x,y,z)|...
/// 第 3 字段是说明文本：用 ~ 分隔，每段写成一条 1000 字符串；
/// 后面每 3 字段一条线。无 KIND、无 USAGE 键；1070 N 写在说明段之后。
/// 每条线两个点，写入时由 AutoCAD 展开成
/// 1010/1020/1030（起点）+ 1010/1020/1030（终点），共六个数字。
let parseRouteRecipeLine (line: string) : string * string * TypedValue array =
    let parts = line.Split([| '|' |])
    if parts.Length < 6 then failwithf "字段不足 6：%s" line
    if (parts.Length - 3) % 3 <> 0 then failwithf "连接线字段不成三元组：%s" line

    let block = parts.[0]
    let app = parts.[1]
    let texts = parts.[2].Split([| '~' |], StringSplitOptions.RemoveEmptyEntries)
    let n = (parts.Length - 3) / 3
    if n < 1 then failwithf "连接线数量为 0：%s" line

    let vs = ResizeArray<TypedValue>()
    vs.Add(TypedValue(1001, app))
    for t in texts do
        if t <> "" then vs.Add(TypedValue(1000, t))
    vs.Add(TypedValue(1070, int16 n))

    for i in 0 .. n - 1 do
        let name = parts.[3 + i * 3]
        let sx, sy, sz = pt3 parts.[4 + i * 3]
        let ex, ey, ez = pt3 parts.[5 + i * 3]
        vs.Add(TypedValue(1000, name))
        vs.Add(TypedValue(1010, Point3d(sx, sy, sz)))
        vs.Add(TypedValue(1010, Point3d(ex, ey, ez)))

    block, app, vs.ToArray()

/// 新版连接线示例 Xdata：写入 Pipe_Routing 段并立即读回比对。
/// 注：XData<- 只按应用名覆盖/追加；删除应用段须赋「仅含 1001 的 ResultBuffer」，
/// 已验证对动态块系统段同样有效（null 赋值无效）。
let routeWriteXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "route" "WorkingDatabase = null"
        else
            let recipePath = env "XH_XD_ROUTE_RECIPE"
            if String.IsNullOrWhiteSpace recipePath || not (File.Exists recipePath) then
                Probe.line "route" ("ERR recipe 不存在：" + recipePath)
            else
                let rows =
                    File.ReadAllLines(recipePath, Encoding.UTF8)
                    |> Array.map (fun l -> l.Trim())
                    |> Array.filter (fun l -> l <> "" && not (l.StartsWith "#"))

                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
                let appIds = tr.GetObject(db.RegAppTableId, OpenMode.ForWrite) :?> RegAppTable

                let ensureApp (app: string) =
                    if not (appIds.Has app) then
                        let rec' = new RegAppTableRecord()
                        rec'.Name <- app
                        appIds.Add rec' |> ignore
                        tr.AddNewlyCreatedDBObject(rec', true)

                let mutable ok = 0
                let mutable bad = 0

                for row in rows do
                    try
                        let block, app, vs = parseRouteRecipeLine row
                        ensureApp app
                        if not (bt.Has block) then
                            Probe.line "MISS" (block + "|" + app)
                            bad <- bad + 1
                        else
                            let btr = tr.GetObject(bt.[block], OpenMode.ForWrite) :?> BlockTableRecord
                            // 只含 1001 的 ResultBuffer = 删除该应用全部 Xdata，其他应用不受影响。
                            // 先删旧业务应用与同名旧段（幂等），再写新段。
                            let dropApps =
                                [ "PID_PORTS"; app ]
                                @ (if env "XH_XD_ROUTE_DROP_SYS" = "1" then
                                       [ "AcDbBlockRepETag"; "AcDbDynamicBlockGUID" ]
                                   else [])
                            for a in dropApps do
                                use del = new ResultBuffer([| TypedValue(1001, a) |])
                                btr.XData <- del
                            use rb = new ResultBuffer(vs)
                            btr.XData <- rb
                            let back = btr.XData
                            if isNull back then
                                Probe.line "FAIL" (block + "|读回 null")
                                bad <- bad + 1
                            elif sameXdata app vs (back.AsArray()) then
                                Probe.line "OK" (block + "|" + app + "|" + string vs.Length + " tvs")
                                ok <- ok + 1
                            else
                                Probe.line "FAIL" (block + "|读回不一致")
                                bad <- bad + 1
                    with ex ->
                        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
                        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
                        Probe.line "FAIL" (row + "|" + msg)
                        bad <- bad + 1

                tr.Commit()
                Probe.line "route" (sprintf "DONE|%d/%d" ok bad)
    with ex ->
        Probe.line "route" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 新版连接线示例 Xdata：独立进程重开读回核对（只读）。
let routeVerifyXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "routeverify" "WorkingDatabase = null"
        else
            let recipePath = env "XH_XD_ROUTE_RECIPE"
            if String.IsNullOrWhiteSpace recipePath || not (File.Exists recipePath) then
                Probe.line "routeverify" ("ERR recipe 不存在：" + recipePath)
            else
                let rows =
                    File.ReadAllLines(recipePath, Encoding.UTF8)
                    |> Array.map (fun l -> l.Trim())
                    |> Array.filter (fun l -> l <> "" && not (l.StartsWith "#"))

                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
                let mutable ok = 0
                let mutable bad = 0

                for row in rows do
                    try
                        let block, app, vs = parseRouteRecipeLine row
                        if not (bt.Has block) then
                            Probe.line "V/NONE" (block + "|块不存在")
                            bad <- bad + 1
                        else
                            let btr = tr.GetObject(bt.[block], OpenMode.ForRead) :?> BlockTableRecord
                            let back = btr.XData
                            if isNull back then
                                Probe.line "V/NONE" (block + "|无 Xdata")
                                bad <- bad + 1
                            elif sameXdata app vs (back.AsArray()) then
                                Probe.line "V/OK" (block + "|" + app + "|" + string vs.Length + " tvs")
                                ok <- ok + 1
                            else
                                Probe.line "V/FAIL" (block + "|读回不一致")
                                bad <- bad + 1
                    with ex ->
                        Probe.line "V/FAIL" (row + "|" + ex.GetType().Name + " " + ex.Message)
                        bad <- bad + 1

                tr.Commit()
                Probe.line "routeverify" (sprintf "DONE|%d/%d" ok bad)
    with ex ->
        Probe.line "routeverify" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 按 1001 把 Xdata 切成 (应用名, 该段 TypedValue) 列表。
let private appSegments (arr: TypedValue array) =
    [ for i in 0 .. arr.Length - 1 do
        if arr.[i].TypeCode = 1001s then
            let e =
                arr.[i + 1 ..]
                |> Array.tryFindIndex (fun tv -> tv.TypeCode = 1001s)
                |> Option.map (fun k -> i + 1 + k)
                |> Option.defaultValue arr.Length
            yield (string arr.[i].Value, arr.[i .. e - 1]) ]

/// 从环境变量读竖线分隔的应用名集合。
let private appSet name (fallback: string list) =
    match env name with
    | "" -> Set.ofList fallback
    | v -> v.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> Set.ofArray

let private migrateDrops () =
    appSet "XH_XD_MIGRATE_DROP"
        [ "AcDbBlockRepETag"; "AcDbDynamicBlockGUID"; "AcDbDynamicBlockTrueName"; "Pipe_Routing"; "PID_PORTS" ]

let private migrateRename () =
    (match env "XH_XD_MIGRATE_FROM" with | "" -> "PID_PORTS" | v -> v),
    (match env "XH_XD_MIGRATE_TO" with | "" -> "PID_CONNECTION" | v -> v)

/// 批量迁移：删系统段（含 AcDbDynamicBlockTrueName）/Pipe_Routing/旧业务应用；
/// 把旧应用段原样改名为 PID_CONNECTION；
/// 可选 recipe（同 parseRecipeLine 格式）为指定块补回点向式数据。
/// 删除仍用「仅含 1001 的 ResultBuffer」这一已验证方法，写回后逐段比对。
let migrateWriteXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "migrate" "WorkingDatabase = null"
        else
            let recipePath = env "XH_XD_MIGRATE_RECIPE"
            let adds =
                if String.IsNullOrWhiteSpace recipePath || not (File.Exists recipePath) then
                    Map.empty
                else
                    File.ReadAllLines(recipePath, Encoding.UTF8)
                    |> Array.map (fun l -> l.Trim())
                    |> Array.filter (fun l -> l <> "" && not (l.StartsWith "#"))
                    |> Array.choose (fun l ->
                        try
                            let block, _, vs = parseRecipeLine l
                            Some (block, vs)
                        with ex ->
                            Probe.line "MIGRCP" (l + "|" + ex.Message)
                            None)
                    |> Array.groupBy fst
                    |> Array.map (fun (block, rows) -> block, rows |> Array.map snd |> Array.toList)
                    |> Map.ofArray
            let drops = migrateDrops ()
            let fromApp, toApp = migrateRename ()

            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let appIds = tr.GetObject(db.RegAppTableId, OpenMode.ForWrite) :?> RegAppTable
            let ensureApp (app: string) =
                if not (appIds.Has app) then
                    let rec' = new RegAppTableRecord()
                    rec'.Name <- app
                    appIds.Add rec' |> ignore
                    tr.AddNewlyCreatedDBObject(rec', true)
            ensureApp toApp
            for KeyValue (_, segs) in adds do
                for vs in segs do ensureApp (string vs.[0].Value)

            let mutable blocks = 0
            let mutable changed = 0
            let mutable okCount = 0
            let mutable badCount = 0

            for btrId in bt do
                blocks <- blocks + 1
                try
                    let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
                    let arr0 = if isNull btr.XData then [||] else btr.XData.AsArray()
                    let segs = appSegments arr0
                    let presentDrops =
                        segs |> List.map fst |> List.filter (fun a -> Set.contains a drops) |> List.distinct
                    let renamed =
                        segs
                        |> List.choose (fun (a, s) ->
                            if a = fromApp then
                                Some (toApp, s |> Array.mapi (fun i tv -> if i = 0 then TypedValue(1001, toApp) else tv))
                            else None)
                    let added =
                        match Map.tryFind btr.Name adds with
                        | Some vsList -> vsList |> List.map (fun vs -> (string vs.[0].Value, vs))
                        | None -> []
                    if not presentDrops.IsEmpty || not renamed.IsEmpty || not added.IsEmpty then
                        btr.UpgradeOpen()
                        for a in presentDrops do
                            use del = new ResultBuffer([| TypedValue(1001, a) |])
                            btr.XData <- del
                        for (_, vs) in renamed @ added do
                            use rb = new ResultBuffer(vs)
                            btr.XData <- rb
                        let back = if isNull btr.XData then [||] else btr.XData.AsArray()
                        let left = appSegments back |> List.map fst |> List.filter (fun a -> Set.contains a drops)
                        let kept = segs |> List.filter (fun (a, _) -> not (Set.contains a drops) && a <> fromApp)
                        let expect = kept @ renamed @ added
                        let same =
                            left.IsEmpty
                            && (expect |> List.forall (fun (a, vs) -> sameXdata a vs back))
                        changed <- changed + 1
                        if same then okCount <- okCount + 1 else badCount <- badCount + 1
                        Probe.line "MIG"
                            (sprintf "%s|%s|删:%s|存:%s"
                                btr.Name
                                (if same then "OK" else "FAIL")
                                (String.Join(",", presentDrops))
                                (String.Join(",", expect |> List.map fst |> List.distinct)))
                with ex ->
                    badCount <- badCount + 1
                    Probe.line "MIGERR" (string btrId + "|" + ex.GetType().Name + " " + ex.Message)

            tr.Commit()
            Probe.line "migrate" (sprintf "DONE|blocks=%d changed=%d ok=%d bad=%d" blocks changed okCount badCount)
    with ex ->
        Probe.line "migrate" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 独立进程复核：扫描所有块定义（含匿名块），报告残留应用，断言无待删应用。
let migrateVerifyXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "migrateverify" "WorkingDatabase = null"
        else
            let drops = migrateDrops ()
            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let mutable blocks = 0
            let mutable bad = 0
            for btrId in bt do
                blocks <- blocks + 1
                let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
                let apps =
                    if isNull btr.XData then []
                    else btr.XData.AsArray() |> appSegments |> List.map fst |> List.distinct
                let left = apps |> List.filter (fun a -> Set.contains a drops)
                if not left.IsEmpty then bad <- bad + 1
                Probe.line "MIGV"
                    (sprintf "%s|%s|%s|残:%s"
                        btr.Name
                        (if left.IsEmpty then "OK" else "FAIL")
                        (String.Join(",", apps))
                        (String.Join(",", left)))
            tr.Commit()
            Probe.line "migrateverify" (sprintf "DONE|blocks=%d bad=%d" blocks bad)
    with ex ->
        Probe.line "migrateverify" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 紧凑导出块定义上的接入点：一行一个块，格式与 PidPipe.parsePorts 的 `X|` 行完全一致。
///   X|块名|KIND|px,py|dx,dy|px,py|dx,dy|…
/// 位置与方向都是块内局部坐标（方向指向块内）。只认 PID_CONNECTION 段，ATTACHMENTPOINTi 标记字符串不输出。
/// 为什么要这条命令：AutoLISP 的 (entget (tblobjname "BLOCK" …)) 拿到的是 BLOCK 实体，
/// 拿不到 BLOCK_RECORD 上的 Xdata（实测三种取法都是 N），只能走 .NET。
let listXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "list" "WorkingDatabase = null"
        else
            let rawFilter = env "XH_XD_BLOCKS"
            let all = rawFilter = "*" || String.IsNullOrWhiteSpace rawFilter
            let filter = rawFilter.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> Set.ofArray

            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let mutable written = 0
            let mutable empty = 0

            for btrId in bt do
                let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
                if (not btr.IsAnonymous) && (all || Set.contains btr.Name filter) then
                    let back = btr.XData
                    let tvs = if isNull back then [||] else back.AsArray()

                    let start =
                        tvs |> Array.tryFindIndex (fun tv -> tv.TypeCode = 1001s && string tv.Value = "PID_CONNECTION")

                    match start with
                    | None -> empty <- empty + 1
                    | Some i ->
                        let sb = StringBuilder()
                        sb.Append("X|").Append(btr.Name) |> ignore
                        let mutable j = i + 1

                        while j < tvs.Length && tvs.[j].TypeCode <> 1001s do
                            let tv = tvs.[j]

                            if tv.TypeCode = 1000s then
                                let s = string tv.Value
                                // ATTACHMENTPOINTi 只是点位名字，坐标在紧跟的 1010 里
                                if not (s.StartsWith("ATTACHMENTPOINT", StringComparison.Ordinal)) then
                                    sb.Append("|").Append(s) |> ignore
                            elif tv.TypeCode = 1070s then
                                sb.Append("|").Append(Convert.ToInt32(tv.Value)) |> ignore
                            elif tv.TypeCode = 1010s then
                                match tv.Value with
                                | :? Point3d as p -> sb.Append("|").Append(f p.X).Append(",").Append(f p.Y) |> ignore
                                | v -> sb.Append("|").Append(string v) |> ignore

                            j <- j + 1

                        Probe.line "L" (sb.ToString())
                        written <- written + 1

            tr.Commit()
            Probe.line "list" (sprintf "DONE|%d|无 Xdata %d" written empty)
    with ex ->
        Probe.line "list" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 读指定块 Xdata，按原始组码逐行打印（人工核对格式用）。
/// XH_XD_BLOCKS 传块名（竖线分隔多个）；XH_XD_RECIPE 可选，用于过滤到目标 app。
let showXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "show" "WorkingDatabase = null"
        else
            let rawFilter = env "XH_XD_BLOCKS"
            let all = rawFilter = "*" || String.IsNullOrWhiteSpace rawFilter
            let filter =
                rawFilter.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries)
                |> Set.ofArray
            let appFilter = env "XH_XD_APP"

            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable

            for btrId in bt do
                let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
                if (not btr.IsAnonymous) && (all || Set.contains btr.Name filter) then
                    Probe.line "SHOW" ("=== " + btr.Name + " ===")
                    let back = btr.XData
                    if isNull back then
                        Probe.line "SHOW" "(无 Xdata)"
                    else
                        for tv in back.AsArray() do
                            if appFilter = "" || tv.TypeCode = 1001s || tv.TypeCode = 1070s || tv.TypeCode = 1000s || tv.TypeCode = 1010s || tv.TypeCode = 1020s || tv.TypeCode = 1030s then
                                let valText =
                                    match tv.Value with
                                    | :? float as d -> f d
                                    | v -> string v
                                Probe.line "TV" (sprintf "%d|%s" tv.TypeCode valText)

            tr.Commit()
            Probe.line "show" "DONE"
    with ex ->
        Probe.line "show" ("ERR " + ex.GetType().Name + " " + ex.Message)

let private btrNameOf (id: ObjectId) =
    try
        let db = HostApplicationServices.WorkingDatabase
        use t = db.TransactionManager.StartTransaction()
        let b = t.GetObject(id, OpenMode.ForRead) :?> BlockTableRecord
        let n = b.Name
        t.Commit()
        n
    with _ -> string id

/// 删除块定义上非 PID_CONNECTION 的 Xdata 应用段，只保留 PID_CONNECTION。
/// 按 1001 分段：保留 XH_XD_KEEP 指定的 app（默认 PID_CONNECTION），其余段丢弃。
/// 若某块有非目标段、但无目标段，则清空其 Xdata。
/// 输出 STRIP|块名|删:app1,app2；末尾 DONE|changed/kept/cleared/skipped。
let stripXdata () =
    try
        let db = HostApplicationServices.WorkingDatabase
        if isNull db then
            Probe.line "strip" "WorkingDatabase = null"
        else
            let keepRaw = env "XH_XD_KEEP"
            let keepApps =
                if String.IsNullOrWhiteSpace keepRaw then Set.singleton "PID_CONNECTION"
                else keepRaw.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> Set.ofArray
            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let mutable changed = 0
            let mutable kept = 0
            let mutable cleared = 0
            let mutable skipped = 0
            for btrId in bt do
                try
                    let btr = tr.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
                    let back = btr.XData
                    if not (isNull back) && back.AsArray().Length > 0 then
                        let arr = back.AsArray()
                        let marks =
                            arr |> Array.mapi (fun i tv -> i, tv)
                                |> Array.filter (fun (_, tv) -> tv.TypeCode = 1001s)
                                |> Array.map fst
                        let segs =
                            [ for k in 0 .. marks.Length - 1 do
                                let s = marks.[k]
                                let e = if k + 1 < marks.Length then marks.[k + 1] - 1 else arr.Length - 1
                                let appName = string arr.[s].Value
                                yield (appName, arr.[s..e]) ]
                        let removedApps =
                            segs |> List.filter (fun (a, _) -> not (Set.contains a keepApps)) |> List.map fst
                        let keptSegs = segs |> List.filter (fun (a, _) -> Set.contains a keepApps)
                        if removedApps.IsEmpty then
                            skipped <- skipped + 1
                        else
                            btr.UpgradeOpen()
                            if keptSegs.IsEmpty then
                                btr.XData <- null
                                cleared <- cleared + 1
                            else
                                let merged = keptSegs |> List.map snd |> Array.concat
                                btr.XData <- new ResultBuffer(merged)
                                kept <- kept + 1
                            changed <- changed + 1
                            Probe.line "STRIP" (btr.Name + "|删:" + String.Join(",", removedApps |> Array.ofList))
                with ex ->
                    Probe.line "STRIPERR" (btrNameOf btrId + "|" + ex.GetType().Name + " " + ex.Message)
            tr.Commit()
            Probe.line "strip" (sprintf "DONE|changed=%d kept=%d cleared=%d skipped=%d" changed kept cleared skipped)

            // 诊断：同进程内 commit 后立刻读回几个块的应用名，看系统段是否真被移除
            use tr2 = db.TransactionManager.StartTransaction()
            let bt2 = tr2.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let mutable sample = 0
            for btrId in bt2 do
                if sample < 3 then
                    let b = tr2.GetObject(btrId, OpenMode.ForRead) :?> BlockTableRecord
                    if not b.IsAnonymous && not (isNull b.XData) then
                        let apps =
                            b.XData.AsArray()
                            |> Array.filter (fun tv -> tv.TypeCode = 1001s)
                            |> Array.map (fun tv -> string tv.Value)
                        Probe.line "AFTER" (b.Name + "|" + String.Join(",", apps))
                        sample <- sample + 1
            tr2.Commit()
    with ex ->
        Probe.line "strip" ("ERR " + ex.GetType().Name + " " + ex.Message)

/// 诊断：对指定块做 XData<-null 整体清空，commit 前后读应用名。
let dbgClear () =
    let db = HostApplicationServices.WorkingDatabase
    let bn = env "XH_XD_BLOCKS"
    use tr = db.TransactionManager.StartTransaction()
    let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
    let appsOf (b: BlockTableRecord) =
        if isNull b.XData then [||]
        else b.XData.AsArray() |> Array.filter (fun tv -> tv.TypeCode = 1001s) |> Array.map (fun tv -> string tv.Value)
    if bt.Has bn then
        let b = tr.GetObject(bt.[bn], OpenMode.ForRead) :?> BlockTableRecord
        Probe.line "CLR" ("BEFORE|" + String.Join(",", appsOf b))
        b.UpgradeOpen()
        b.XData <- null
        Probe.line "CLR" ("AFTERNULL|" + String.Join(",", appsOf b))
        tr.Commit()
        use tr2 = db.TransactionManager.StartTransaction()
        let bt2 = tr2.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
        let b2 = tr2.GetObject(bt2.[bn], OpenMode.ForRead) :?> BlockTableRecord
        Probe.line "CLR" ("AFTERCOMMIT|" + String.Join(",", appsOf b2))
        tr2.Commit()
    else
        Probe.line "CLR" ("NONE|" + bn)
    Probe.line "clr" "DONE"

/// 按句柄定位块参照，打印它引用的块定义 XData 原始组码（只读）。
/// 句柄走 XH_XD_HANDLE，十六进制、不带 0x。AutoLISP 拿不到 BLOCK_RECORD 的 Xdata，这里走 .NET。
let showByHandle () =
    try
        let db = HostApplicationServices.WorkingDatabase
        let h = env "XH_XD_HANDLE"

        if isNull db then
            Probe.line "handle" "WorkingDatabase = null"
        elif String.IsNullOrWhiteSpace h then
            Probe.line "handle" "ERR 未给 XH_XD_HANDLE"
        else
            let id = db.GetObjectId(false, Handle(Convert.ToInt64(h, 16)), 0)
            use tr = db.TransactionManager.StartTransaction()
            let e = tr.GetObject(id, OpenMode.ForRead)

            match e with
            | :? BlockReference as br ->
                let btr = tr.GetObject(br.BlockTableRecord, OpenMode.ForRead) :?> BlockTableRecord
                Probe.line "HANDLE" (sprintf "%s|%s|%s" h (e.GetType().Name) btr.Name)
                Probe.line "SHOW" ("=== " + btr.Name + " ===")
                let back = btr.XData

                if isNull back then
                    Probe.line "SHOW" "(无 Xdata)"
                else
                    for tv in back.AsArray() do
                        let valText =
                            match tv.Value with
                            | :? float as d -> f d
                            | v -> string v

                        Probe.line "TV" (sprintf "%d|%s" tv.TypeCode valText)
            | other -> Probe.line "HANDLE" (sprintf "%s|NOT INSERT|%s" h (other.GetType().Name))

            tr.Commit()
            Probe.line "handle" "DONE"
    with ex ->
        Probe.line "handle" ("ERR " + ex.GetType().Name + " " + ex.Message)
