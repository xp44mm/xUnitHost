/// 块定义替换（只在 accoreconsole / Core Console 里跑）。
/// 只引用 acdbmgd + accoremgd，输出走 Probe.line。
///
/// recipe 每行：`目标块名|源 DWG 全路径|源块名`
///   - 只替换目标块定义**内部的实体**，不新建块参照，也不动目标图纸里已有的 INSERT；
///   - 目标块名保持不变（执行机构在目标图里去掉了 Topology 后缀，源块名可不同）；
///   - 从源块定义读取 PID_CONNECTION Xdata，注册应用名后写到目标块定义，读回逐项核对；
///   - 任一条失败就整体 Abort，改后的副本不落盘。
module AccoreConsole.XhBlockReplace

open System
open System.Collections.Generic
open System.Globalization
open System.IO
open System.Text
open Autodesk.AutoCAD.DatabaseServices

let private inv = CultureInfo.InvariantCulture
let private appName = "PID_CONNECTION"

/// 块定义上要清掉的旧应用段：旧业务名 + 动态块系统段。
/// 删除法：赋一个只含 1001 的 ResultBuffer，其他应用的段不受影响（已实测）。
let private dropApps =
    [ "PID_PORTS"
      "AcDbBlockRepETag"
      "AcDbDynamicBlockGUID"
      "AcDbDynamicBlockTrueName" ]

/// 列出块定义上仍存在的待删应用。
let private leftovers (btr: BlockTableRecord) =
    if isNull btr.XData then
        [||]
    else
        btr.XData.AsArray()
        |> Array.filter (fun tv -> tv.TypeCode = 1001s)
        |> Array.map (fun tv -> string tv.Value)
        |> Array.filter (fun a -> List.contains a dropApps)
        |> Array.distinct

let private env (name: string) =
    match Environment.GetEnvironmentVariable name with
    | null -> ""
    | v -> v

type Mapping =
    { Target: string
      SourcePath: string
      SourceBlock: string
      /// 空＝不改名；非空＝替换后把目标块定义改名（图内参照自动跟随）
      Rename: string }

/// recipe 文件：`目标块|源DWG|源块[|新块名]`，# 开头为注释
let parseRecipe (path: string) : Mapping array =
    File.ReadAllLines(path, Encoding.UTF8)
    |> Array.map (fun l -> l.Trim())
    |> Array.filter (fun l -> l <> "" && not (l.StartsWith "#"))
    |> Array.choose (fun l ->
        let p = l.Split([| '|' |])

        if p.Length >= 3 then
            Some
                { Target = p.[0]
                  SourcePath = p.[1]
                  SourceBlock = p.[2]
                  Rename = if p.Length >= 4 then p.[3].Trim() else "" }
        else
            Probe.line "RECIPE" ("跳过字段不足的行：" + l)
            None)

/// 从 Xdata 数组里切出目标 app 的一段（含 1001，不含下一段 1001）
let private appSegment (app: string) (arr: TypedValue array) =
    match arr |> Array.tryFindIndex (fun tv -> tv.TypeCode = 1001s && string tv.Value = app) with
    | None -> [||]
    | Some i ->
        let endIdx =
            arr.[i + 1 ..]
            |> Array.tryFindIndex (fun tv -> tv.TypeCode = 1001s)
            |> Option.map (fun k -> i + 1 + k)
            |> Option.defaultValue arr.Length

        arr.[i .. endIdx - 1]

/// TypedValue 比较用的稳定字符串（读回后 double 是 1010/1020/1030 三行）
let private tvKey (tv: TypedValue) =
    let text =
        match tv.Value with
        | null -> ""
        | :? float as d -> d.ToString("0.########", inv)
        | :? int16 as i -> string i
        | :? int32 as i -> string i
        | other -> string other

    sprintf "%d|%s" tv.TypeCode text

let private sameSegment (a: TypedValue array) (b: TypedValue array) =
    a.Length = b.Length && Array.forall2 (fun x y -> tvKey x = tvKey y) a b

let private ensureApp (tr: Transaction) (db: Database) (app: string) =
    let table = tr.GetObject(db.RegAppTableId, OpenMode.ForWrite) :?> RegAppTable

    if not (table.Has app) then
        let rec' = new RegAppTableRecord()
        rec'.Name <- app
        table.Add rec' |> ignore
        tr.AddNewlyCreatedDBObject(rec', true)

let private activeEntities (tr: Transaction) (btr: BlockTableRecord) =
    let mutable n = 0

    for id in btr do
        let e = tr.GetObject(id, OpenMode.ForRead) :?> Entity
        if not e.IsErased then n <- n + 1

    n

/// 执行替换：改的是 WorkingDatabase（accoreconsole 打开的临时副本），源图只读侧载。
let replaceBlocks () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            Probe.line "replace" "WorkingDatabase = null"
        else
            let recipePath = env "XH_BLK_RECIPE"

            if String.IsNullOrWhiteSpace recipePath || not (File.Exists recipePath) then
                Probe.line "replace" ("ERR recipe 不存在：" + recipePath)
            else
                let maps = parseRecipe recipePath
                use tr = db.TransactionManager.StartTransaction()
                let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
                let sources = Dictionary<string, Database>(StringComparer.OrdinalIgnoreCase)
                let problems = ResizeArray<string>()

                for m in maps do
                    try
                        if not (sources.ContainsKey m.SourcePath) then
                            if not (File.Exists m.SourcePath) then
                                failwithf "源图不存在：%s" m.SourcePath

                            let side = new Database(false, true)
                            side.ReadDwgFile(m.SourcePath, FileOpenMode.OpenForReadAndAllShare, false, null)
                            sources.[m.SourcePath] <- side

                        let srcDb = sources.[m.SourcePath]
                        use st = srcDb.TransactionManager.StartTransaction()
                        let sbt = st.GetObject(srcDb.BlockTableId, OpenMode.ForRead) :?> BlockTable

                        if not (sbt.Has m.SourceBlock) then
                            failwithf "源块不存在：%s｜%s" (Path.GetFileName m.SourcePath) m.SourceBlock

                        if not (bt.Has m.Target) then
                            failwithf "目标块不存在：%s" m.Target

                        let sbtr = st.GetObject(sbt.[m.SourceBlock], OpenMode.ForRead) :?> BlockTableRecord
                        let tbtr = tr.GetObject(bt.[m.Target], OpenMode.ForWrite) :?> BlockTableRecord

                        // 先收集再删，避免边遍历边改集合
                        let oldIds = [ for id in tbtr -> id ]

                        for id in oldIds do
                            (tr.GetObject(id, OpenMode.ForWrite) :?> Entity).Erase() |> ignore

                        let newIds = new ObjectIdCollection()

                        for id in sbtr do
                            newIds.Add(id) |> ignore

                        if newIds.Count > 0 then
                            let mapping = new IdMapping()

                            srcDb.WblockCloneObjects(
                                newIds,
                                tbtr.ObjectId,
                                mapping,
                                DuplicateRecordCloning.Ignore,
                                false
                            )

                        let srcX = sbtr.XData

                        if isNull srcX then
                            failwithf "源块无 Xdata：%s" m.SourceBlock

                        let seg = appSegment appName (srcX.AsArray())

                        if seg.Length = 0 then
                            failwithf "源块无 %s：%s" appName m.SourceBlock

                        // 先删旧业务段与动态块系统段，再写新段；只含 1001 的 buffer 即删除该应用全部数据。
                        for a in dropApps do
                            use del = new ResultBuffer([| TypedValue(1001, a) |])
                            tbtr.XData <- del

                        ensureApp tr db appName
                        tbtr.XData <- new ResultBuffer(seg)

                        let back = tbtr.XData

                        if isNull back || not (sameSegment seg (appSegment appName (back.AsArray()))) then
                            failwithf "Xdata 读回不一致：%s" m.Target

                        let left = leftovers tbtr
                        if left.Length > 0 then
                            failwithf "旧应用段残留：%s|%s" m.Target (String.Join(",", left))

                        // 改名放在最后：块定义内容已就位，参照按块表记录自动跟随
                        if m.Rename <> "" && not (String.Equals(m.Rename, m.Target, StringComparison.Ordinal)) then
                            if bt.Has m.Rename then
                                failwithf "新块名已存在：%s" m.Rename

                            tbtr.Name <- m.Rename

                        let count = activeEntities tr tbtr
                        let finalName = tbtr.Name

                        Probe.line
                            "OK"
                            (sprintf
                                "%s|%s|%s|%d|%d|%s"
                                m.Target
                                (Path.GetFileName m.SourcePath)
                                m.SourceBlock
                                count
                                seg.Length
                                finalName)
                        st.Commit()
                    with ex ->
                        problems.Add(sprintf "%s|%s|%s|%s" m.Target m.SourcePath m.SourceBlock (ex.GetType().Name + " " + ex.Message))

                if problems.Count > 0 then
                    tr.Abort()
                    for p in problems do Probe.line "FAIL" p
                else
                    tr.Commit()

                for KeyValue (_, side) in sources do
                    side.Dispose()

                Probe.line "replace" (sprintf "DONE|%d/%d" (maps.Length - problems.Count) problems.Count)
    with ex ->
        let raw = ex.ToString().Replace("\r", " ").Replace("\n", " / ")
        let msg = if raw.Length > 600 then raw.Substring(0, 600) else raw
        Probe.line "replace" ("ERR " + msg)
