/// P&ID 管线规整（**纯规则**，不碰 AutoCAD）。
///
/// 输入是「离线探针读回来的几何」（PidApply 负责跑 accoreconsole 拿这份文本），
/// 输出是一张**施工单**：删哪些、按什么坐标重画哪些、哪些块要挪到管轴上。
/// 所有几何判断都在这里，离线可测；执行只认施工单，不再做任何判断。
///
/// 【为什么按「轴线」重建，而不是就地改顶点】
///   P&ID 强制横平竖直（HG/T 20519 / GB/T 50949），同一根直管只允许一个走向、一个坐标：
///   先用「块端子 + 现有线段」聚类出全部横轴（y）与竖轴（x），把每段线吸附到轴上，
///   再按轴合并区间、扣掉符号占位，最后一条区间出一根多段线。
///   就地改顶点救不了三件事：碎段拼接（同轴 4 段要并成 1 段）、往返重叠（同轴重复区间）、
///   端点差一点点没接上端子（要按端子吸附）。
///
/// 【块端子表就是「对齐到块的轴线」的依据】
///   每个符号在块内坐标系里给出两个接线端子；BlocksSymbol=true 的符号**占住**这段管线
///   （管线在两端子处断开，和现有画法一致），false 的是骑在管线上的叠加符号（保温、箭头、离页接头）。
///   端子长度取自各块的实际几何：阀/止回阀/过滤器 ±2、调节阀 ±1.5、泵 ±3、保温管 ±6。
namespace XUnitHost

open System
open System.Globalization
open System.Text

module PidPipe =

    // ───────────────────────── 基础类型 ─────────────────────────

    type Point = { X: float; Y: float }

    let pt (x: float) (y: float) = { X = x; Y = y }

    let private num (v: float) = v.ToString("0.####", CultureInfo.InvariantCulture)

    /// 坐标文本：x,y（施工单与报告共用）
    let text (p: Point) = num p.X + "," + num p.Y

    /// 走向。管线只有这两种，斜的一律吸附成横或竖。
    type AxisKind =
        | Horizontal
        | Vertical

    let axisName kind =
        match kind with
        | Horizontal -> "横"
        | Vertical -> "竖"

    /// 从图纸读回来的一个实体（只留规整用得上的字段）
    type Ent =
        { Handle: string
          Kind: string
          Layer: string
          /// LINE 两个点 / LWPOLYLINE 全部顶点；其余为空
          Verts: Point list
          /// INSERT 的块名，非块参照为空
          Block: string
          Ins: Point
          Rot: float
          Sx: float
          Sy: float }

    /// 一个符号的接线端子（**块内局部坐标**）
    type Ports =
        { A: Point
          B: Point
          /// true = 符号占住管线（管线在两端子处断开）；false = 骑在管线上
          Holds: bool }

    /// 符号 → 端子。长度全部来自块定义里的实际几何，改块尺寸要同步改这里。
    let portTable =
        [ "Valve Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          "Check Valve Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          "Y-TYPE STRAINER", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          "Regulator1", { A = pt -1.5 0.0; B = pt 1.5 0.0; Holds = true }
          "Regulator", { A = pt -1.75 0.0; B = pt 1.75 0.0; Holds = true }
          "Pump Topology", { A = pt 0.0 -3.0; B = pt 0.0 3.0; Holds = true }
          // 下面四条按热解系统那张图实测：扩张节 ±1.00、异径管 ±4.00、流量元件 ±4.00、
          // 执行机构与阀门插入点重合（d=0.00），给同样的 ±2.00 才不会把执行机构挪开阀体。
          "Expansion Joint", { A = pt -1.0 0.0; B = pt 1.0 0.0; Holds = true }
          "Reducer Topology", { A = pt -4.0 0.0; B = pt 4.0 0.0; Holds = true }
          "Flow Element Topology", { A = pt -4.0 0.0; B = pt 4.0 0.0; Holds = true }
          "Piston Actuator Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          "Diaphragm Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          // 下面六条按 SGH 加热蒸汽及疏水系统那张图实测（间隙是「插入点到同轴最近线端」的最小值）。
          // 前两组写成 Topology 后缀，跟 Y-TYPE STRAINER 是两套块名，不能合并。
          "Butterfly Valve Topology", { A = pt -1.0 0.0; B = pt 1.0 0.0; Holds = true }
          "Strainer Topology", { A = pt -1.0 0.0; B = pt 1.0 0.0; Holds = true }
          "Steam Trap Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          "Swing Check Valve Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          "Solenoid Actuator Topology", { A = pt -2.0 0.0; B = pt 2.0 0.0; Holds = true }
          // 电动执行机构与蝶阀同点 3/4、与闸阀同点 1/4，沿管轴占位以阀体为准，取 ±1.0。
          "Motor Actuator Topology", { A = pt -1.0 0.0; B = pt 1.0 0.0; Holds = true }
          // 注意：`sensing tap`（取压口标记）**故意不登记**。它确实占 1.0 的位（SGH 图上 21 处
          // 1.00 的缝全部正对它），但它的插入点普遍不在管轴上（实测偏 0.58 / 0.67 / 1.00），
          // 一旦作为 Holds=true 端子，就会以 priority 3 把簇代表值拽到自己身上，
          // 结果整条主管被平移 1.0 到引线的 y 上。缝本来就在图上，MERGE 只要 < 1.0 就会保留。
          "Insulated Pipe", { A = pt -6.0 0.0; B = pt 6.0 0.0; Holds = false }
          "Flow Arrow", { A = pt 0.0 0.0; B = pt 1.0 0.0; Holds = false }
          "Offpage CONNECTOR", { A = pt 0.0 0.0; B = pt 1.0 0.0; Holds = false } ]
        |> Map.ofList

    /// 目标图层标准：颜色号 / 线型名 / 线宽（1/100 mm）
    type LayerStd =
        { Name: string
          Color: int
          Linetype: string
          Lineweight: int }

    /// 三个容差。不同图纸的碎片程度不一样，参数表里可覆盖（TOL| / JOIN| / MERGE|）。
    ///   Tolerance 轴线聚类：端点差多少以内认成同一条轴线
    ///   JoinGap   吸附：端点离符号端子（或占位边界）多近就并过去
    ///   MergeGap  合并：同一条轴线上接缝多大以内算**一条**直管；比它大的空隙当真空隙
    type Tolerance =
        { Tolerance: float
          JoinGap: float
          MergeGap: float }

    /// 默认值来自高安屯尿素溶液输送系统那张图（最大碎片偏差 0.25、最大接缝 0.06）。
    let defaultTolerance =
        { Tolerance = 0.35
          JoinGap = 0.6
          MergeGap = 0.06 }

    /// 施工单里的一条动作
    type Change =
        /// 删掉旧管线段（碎段、斜段、重叠段都从这儿消失）
        | Delete of handle: string
        /// 新建一根直管段：目标图层 + 两个端点
        | Run of layer: string * from: Point * ``to``: Point
        /// 把块参照沿垂直管轴方向挪到轴上
        | MoveBlock of handle: string * at: Point
        /// 把块参照换到某个图层（符号与管线同色同线宽，靠 ByBlock 生效）
        | SetLayer of handle: string * layer: string

    /// 一块横轴/竖轴（同一条轴线上的所有线段与端子都会吸附到 Rep）
    type Axis =
        { Kind: AxisKind
          Rep: float
          Lo: float
          Hi: float }

    /// 规整结果
    type Plan =
        { Changes: Change list
          Axes: Axis list
          /// 合并后的区间：(轴, 图层, 起, 止)
          Runs: (AxisKind * float * string * float * float) list
          /// 没有接任何东西的悬空端点
          FreeEnds: Point list
          /// 横竖交叉点（standard 要求断开，这里只报出来）
          Crossings: Point list
          Warnings: string list }

    let layersOf (spec: LayerStd list) = spec

    // ───────────────────────── 读探针报告 ─────────────────────────
    let private parsePoint (s: string) =
        match s.Split(',') with
        | [| x; y |] ->
            match Double.TryParse(x, NumberStyles.Float, CultureInfo.InvariantCulture),
                  Double.TryParse(y, NumberStyles.Float, CultureInfo.InvariantCulture) with
            | (true, vx), (true, vy) -> Some(pt vx vy)
            | _ -> None
        | _ -> None

    /// 解析 PidApply 导出的几何文本：每行 `E|句柄|类型|图层|颜色|线宽|线型|…`
    ///   LINE          → …|x1,y1|x2,y2
    ///   LWPOLYLINE    → …|闭合标志|x1,y1;x2,y2;…
    ///   INSERT        → …|块名|x,y|旋转|X比例|Y比例
    let parseDump (lines: string seq) : Ent list =
        let field (parts: string[]) (i: int) = if i < parts.Length then parts.[i] else ""

        lines
        |> Seq.choose (fun line ->
            match line.Trim() with
            | "" -> None
            | s when not (s.StartsWith("E|", StringComparison.Ordinal)) -> None
            | s ->
                let parts = s.Split('|')
                // 句柄统一大写：参数表和报告里都按大写写，避免大小写对不上
                let handle = (field parts 1).ToUpperInvariant()
                let kind = field parts 2

                if handle = "" then
                    None
                else
                    let layer = field parts 3

                    match kind with
                    | "LINE" ->
                        match parsePoint (field parts 7), parsePoint (field parts 8) with
                        | Some a, Some b ->
                            Some
                                { Handle = handle
                                  Kind = kind
                                  Layer = layer
                                  Verts = [ a; b ]
                                  Block = ""
                                  Ins = pt 0.0 0.0
                                  Rot = 0.0
                                  Sx = 1.0
                                  Sy = 1.0 }
                        | _ -> None
                    | "LWPOLYLINE" ->
                        let verts =
                            (field parts 8).Split(';')
                            |> Array.choose parsePoint
                            |> List.ofArray

                        Some
                            { Handle = handle
                              Kind = kind
                              Layer = layer
                              Verts = verts
                              Block = ""
                              Ins = pt 0.0 0.0
                              Rot = 0.0
                              Sx = 1.0
                              Sy = 1.0 }
                    | "INSERT" ->
                        let parseOr (d: float) (s: string) =
                            match Double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture) with
                            | true, v -> v
                            | _ -> d

                        Some
                            { Handle = handle
                              Kind = kind
                              Layer = layer
                              Verts = []
                              Block = field parts 7
                              Ins = (parsePoint (field parts 8) |> Option.defaultValue (pt 0.0 0.0))
                              // entget 给的是弧度（不是 DXF 文档里写的度），直接用
                              Rot = parseOr 0.0 (field parts 9)
                              Sx = parseOr 1.0 (field parts 10)
                              Sy = parseOr 1.0 (field parts 11) }
                    | _ -> None)
        |> List.ofSeq

    // ───────────────────────── 轴线聚类 ─────────────────────────

    // 三个容差的含义见 Tolerance；plan 从 Spec.Tol 里取（参数表 TOL| / JOIN| / MERGE| 可覆盖）。

    /// 候选坐标 → 轴线。第三项是权重：线段给**段长**，块端子给 0。
    let private cluster (tol: float) (cands: (AxisKind * float * float) list) : Axis list =
        cands
        |> List.groupBy (fun (k, _, _) -> k)
        |> List.collect (fun (kind, rows) ->
            let sorted = rows |> List.map (fun (_, v, w) -> v, w) |> List.sortBy fst
            let groups = ResizeArray<ResizeArray<float * float>>()

            for v, w in sorted do
                if groups.Count = 0 then
                    groups.Add(ResizeArray([ (v, w) ]))
                else
                    let last = groups.[groups.Count - 1]
                    // 单链：跟组内**最大值**比（sorted 之后就是跟相邻值比）。
                    // 不能跟最小值比——那是「直径聚类」，容差被组跨度吃掉，会随组内成员增减而
                    // 改变分组，规整过的图再规整一次就会多出一档 0.3 的错位（不幂等）。
                    let prev = last |> Seq.map fst |> Seq.max

                    if v - prev <= tol then
                        last.Add((v, w))
                    else
                        groups.Add(ResizeArray([ (v, w) ]))

            groups
            |> Seq.map (fun g ->
                let rows = List.ofSeq g
                let avg = rows |> List.averageBy fst

                // 代表值：该位置上**最长单段**最大的那个。主管是连续的，单段就长；引线是碎段，
                // 段数多但每段都短——所以用「最长一段」而不是「段数」或「总长」，否则一串碎引线
                // 会凭数量/长度之和把主管拽到自己身上。
                // 块端子权重 0，只负责"这块所在的轴必须存在"，不参与定轴。
                let scored =
                    rows
                    |> List.map (fun (v, _) ->
                        let w = rows |> List.filter (fun (v2, _) -> abs (v2 - v) < 1e-9) |> List.map snd |> List.max
                        (w, -abs (v - avg), v))
                    |> List.sortDescending

                let rep =
                    match scored with
                    | (_, _, v) :: _ -> v
                    | [] -> avg

                { Kind = kind
                  Rep = rep
                  Lo = rows |> List.map fst |> List.min
                  Hi = rows |> List.map fst |> List.max })
            |> List.ofSeq)

    let private snapTo (tol: float) (axes: Axis list) (kind: AxisKind) (v: float) : float =
        axes
        |> List.filter (fun a -> a.Kind = kind && v >= a.Lo - tol && v <= a.Hi + tol)
        |> List.sortBy (fun a -> abs (a.Rep - v))
        |> List.tryHead
        |> Option.map (fun a -> a.Rep)
        |> Option.defaultValue v

    // ───────────────────────── 块的端子（换到世界坐标） ─────────────────────────

    /// 块内局部点 → 世界坐标（只做旋转 + 比例 + 平移）
    /// 旋转角多是 1.5708 / 4.71239 这种四位小数近似值，cos/sin 会留下 1e-6 的尾巴：
    /// 不清掉，泵的两个端子就永远差那么一点点，每次规整都要"再挪一次"，收敛不了。
    let private trig (rot: float) =
        let clean (v: float) = if abs v < 1e-3 then 0.0 else v
        clean (cos rot), clean (sin rot)

    let toWorld (e: Ent) (p: Point) : Point =
        let c, s = trig e.Rot
        let x = p.X * e.Sx
        let y = p.Y * e.Sy
        { X = e.Ins.X + x * c - y * s
          Y = e.Ins.Y + x * s + y * c }

    /// 一个块参照的两端子在世界上落在哪条轴、占哪一段
    let symbolSpan (e: Ent) : (AxisKind * float * float * float * bool) option =
        match Map.tryFind e.Block portTable with
        | None -> None
        | Some ports ->
            let a = toWorld e ports.A
            let b = toWorld e ports.B
            let horizontal = abs (b.X - a.X) >= abs (b.Y - a.Y)

            let kind, perp, startAlong, endAlong =
                if horizontal then
                    AxisKind.Horizontal, a.Y, min a.X b.X, max a.X b.X
                else
                    AxisKind.Vertical, a.X, min a.Y b.Y, max a.Y b.Y

            Some(kind, perp, startAlong, endAlong, ports.Holds)

    // ───────────────────────── 施工单 ─────────────────────────

    /// 规整参数：哪些句柄按哪张图层重建、哪些块跟着换图层
    type Spec =
        { /// 句柄 → 目标图层名（这些线会被删掉按轴线重画）
          Assign: (string * string) list
          /// 块参照句柄 → 目标图层名（只换图层，不动位置；符号靠 ByBlock 跟管线同色）
          Blocks: (string * string) list
          /// 要保证存在的图层标准
          Layers: LayerStd list
          /// 三个容差（图纸之间的碎片程度不同，按图覆盖）
          Tol: Tolerance }

    /// 参数文本 → Spec。空行与 # 开头是注释；认不出的行整行忽略（但要能看出来没人吃它）。
    ///   LAYER|名字|颜色|线型|线宽(1/100mm)
    ///   PIPE|句柄|图层
    ///   BLOCK|句柄|图层
    ///   TOL|0.35    轴线聚类容差
    ///   JOIN|0.6    端子吸附容差
    ///   MERGE|0.06  同轴合并允许缝（碎片图里有固定断口就要放大）
    let parseSpec (lines: string seq) : Spec * string list =
        let bad = ResizeArray<string>()
        let layers = ResizeArray<LayerStd>()
        let pipes = ResizeArray<string * string>()
        let blocks = ResizeArray<string * string>()
        let mutable tol = defaultTolerance

        for raw in lines do
            let line = raw.Trim()

            if line <> "" && not (line.StartsWith("#", StringComparison.Ordinal)) then
                let f = line.Split('|')
                let at i = if i < f.Length then f.[i].Trim() else ""

                match at 0 with
                | "LAYER" when f.Length >= 5 ->
                    layers.Add
                        { Name = at 1
                          Color = int (at 2)
                          Linetype = at 3
                          Lineweight = int (at 4) }
                | "PIPE" when f.Length >= 3 -> pipes.Add((at 1).ToUpperInvariant(), at 2)
                | "BLOCK" when f.Length >= 3 -> blocks.Add((at 1).ToUpperInvariant(), at 2)
                | "TOL" when f.Length >= 2 ->
                    match Double.TryParse(at 1, NumberStyles.Float, CultureInfo.InvariantCulture) with
                    | true, v -> tol <- { tol with Tolerance = v }
                    | _ -> bad.Add line
                | "JOIN" when f.Length >= 2 ->
                    match Double.TryParse(at 1, NumberStyles.Float, CultureInfo.InvariantCulture) with
                    | true, v -> tol <- { tol with JoinGap = v }
                    | _ -> bad.Add line
                | "MERGE" when f.Length >= 2 ->
                    match Double.TryParse(at 1, NumberStyles.Float, CultureInfo.InvariantCulture) with
                    | true, v -> tol <- { tol with MergeGap = v }
                    | _ -> bad.Add line
                | _ -> bad.Add line

        { Assign = List.ofSeq pipes
          Blocks = List.ofSeq blocks
          Layers = List.ofSeq layers
          Tol = tol }, List.ofSeq bad

    let specText (spec: Spec) : string =
        let lines = ResizeArray<string>()

        lines.Add(sprintf "TOL|%g" spec.Tol.Tolerance)
        lines.Add(sprintf "JOIN|%g" spec.Tol.JoinGap)
        lines.Add(sprintf "MERGE|%g" spec.Tol.MergeGap)

        for l in spec.Layers do
            lines.Add(sprintf "LAYER|%s|%d|%s|%d" l.Name l.Color l.Linetype l.Lineweight)

        for h, layer in spec.Assign do
            lines.Add(sprintf "PIPE|%s|%s" h layer)

        for h, layer in spec.Blocks do
            lines.Add(sprintf "BLOCK|%s|%s" h layer)

        String.Join("\r\n", lines) + "\r\n"

    let private segmentOf (a: Point) (b: Point) =
        let horizontal = abs (b.X - a.X) >= abs (b.Y - a.Y)

        if horizontal then
            AxisKind.Horizontal, (a.Y + b.Y) / 2.0, (a.X, b.X)
        else
            AxisKind.Vertical, (a.X + b.X) / 2.0, (a.Y, b.Y)

    let private union (mergeGap: float) (intervals: (float * float) list) : (float * float) list =
        intervals
        |> List.map (fun (a, b) -> min a b, max a b)
        |> List.sortBy fst
        |> List.fold
            (fun acc (a, b) ->
                match acc with
                | (x, y) :: rest when a <= y + mergeGap -> (x, max y b) :: rest
                | _ -> (a, b) :: acc)
            []
        |> List.rev

    let private subtract (from: float * float) (holes: (float * float) list) : (float * float) list =
        let a, b = from

        holes
        |> List.sortBy fst
        |> List.fold
            (fun acc (h1, h2) ->
                acc
                |> List.collect (fun (x, y) ->
                    if h2 <= x || h1 >= y then
                        [ (x, y) ]
                    else
                        [ (x, min y h1); (max x h2, y) ]
                        |> List.filter (fun (p, q) -> q - p > 0.05)))
            [ (a, b) ]

    /// 规整主函数：几何进、施工单出。
    let plan (spec: Spec) (dump: Ent list) : Plan =
        let assign = spec.Assign |> Map.ofList
        let warnings = ResizeArray<string>()

        let pipes =
            dump
            |> List.filter (fun e ->
                (e.Kind = "LINE" || e.Kind = "LWPOLYLINE")
                && Map.containsKey e.Handle assign
                && e.Verts.Length >= 2)

        let symbols = dump |> List.filter (fun e -> e.Kind = "INSERT" && Map.containsKey e.Block portTable)

        // 1) 候选坐标：现有线段的中点走向 + 块端子（端子权重更高）
        let segCands =
            pipes
            |> List.collect (fun e ->
                e.Verts
                |> List.pairwise
                |> List.map (fun (a, b) ->
                    let kind, perp, (p, q) = segmentOf a b
                    // 权重 = 段长：定轴看的是"管子画在哪"，不是"谁的点多"
                    kind, perp, abs (q - p)))

        let portCands =
            symbols
            |> List.choose symbolSpan
            // 端子权重 0：只保证这块所在的轴存在，不参与定轴
            |> List.map (fun (kind, perp, _, _, _) -> kind, perp, 0.0)

        let tol = spec.Tol
        let axes = cluster tol.Tolerance (segCands @ portCands)

        // 2) 线段吸附到轴
        let snapped =
            pipes
            |> List.collect (fun e ->
                let layer = assign.[e.Handle]

                e.Verts
                |> List.pairwise
                |> List.choose (fun (a, b) ->
                    let kind, perp, (p, q) = segmentOf a b

                    match kind with
                    | AxisKind.Horizontal ->
                        let y = snapTo tol.Tolerance axes AxisKind.Horizontal perp
                        let x1 = snapTo tol.Tolerance axes AxisKind.Vertical p
                        let x2 = snapTo tol.Tolerance axes AxisKind.Vertical q

                        if abs (x2 - x1) < 0.05 then None else Some(kind, y, layer, min x1 x2, max x1 x2, e.Handle)
                    | AxisKind.Vertical ->
                        let x = snapTo tol.Tolerance axes AxisKind.Vertical perp
                        let y1 = snapTo tol.Tolerance axes AxisKind.Horizontal p
                        let y2 = snapTo tol.Tolerance axes AxisKind.Horizontal q

                        if abs (y2 - y1) < 0.05 then None else Some(kind, x, layer, min y1 y2, max y1 y2, e.Handle)))

        // 3) 符号占位（同一条轴上，Holds=true 的端子之间不给画管）
        let spans =
            symbols
            |> List.choose symbolSpan
            |> List.filter (fun (_, _, _, _, holds) -> holds)
            |> List.map (fun (kind, perp, a, b, _) -> kind, snapTo tol.Tolerance axes kind perp, (a, b))

        // 4) 同轴同图层合并，扣掉符号占位，端点按端子吸附
        let groups =
            snapped
            |> List.groupBy (fun (kind, perp, layer, _, _, _) -> kind, perp, layer)

        let runs =
            groups
            |> List.collect (fun ((kind, perp, layer), rows) ->
                let axisSpans = spans |> List.filter (fun (k, p, _) -> k = kind && abs (p - perp) < 1e-6) |> List.map (fun (_, _, iv) -> iv)

                let edges =
                    axisSpans |> List.collect (fun (a, b) -> [ a; b ])

                let absorb v =
                    edges
                    |> List.filter (fun e -> abs (e - v) <= tol.JoinGap)
                    |> List.sortBy (fun e -> abs (e - v))
                    |> List.tryHead
                    |> Option.defaultValue v

                rows
                |> List.map (fun (_, _, _, a, b, _) -> absorb a, absorb b)
                |> union tol.MergeGap
                |> List.collect (fun iv -> subtract iv axisSpans)
                |> List.filter (fun (a, b) -> b - a > 0.05)
                |> List.map (fun (a, b) -> kind, perp, layer, a, b))

        // 5) 块沿垂直管轴方向挪到轴上
        let moves =
            symbols
            |> List.choose (fun e ->
                match symbolSpan e with
                | None -> None
                | Some(kind, perp, _, _, _) ->
                    let snappedPerp = snapTo tol.Tolerance axes kind perp

                    let target =
                        match kind with
                        | AxisKind.Horizontal -> pt e.Ins.X snappedPerp
                        | AxisKind.Vertical -> pt snappedPerp e.Ins.Y

                    // 0.001 单位（=0.001mm）以下就当已经在轴上，别为了浮点尾巴反复挪
                    if abs (snappedPerp - perp) > 1e-3 then
                        Some(MoveBlock(e.Handle, target))
                    else
                        None)

        // 4) 块参照换到管线图层（符号内部是 ByBlock，跟着管线同色同线宽）
        let relayer =
            spec.Blocks
            |> List.choose (fun (handle, layer) ->
                match dump |> List.tryFind (fun e -> e.Handle = handle) with
                | Some e when e.Kind = "INSERT" && e.Layer <> layer -> Some(SetLayer(handle, layer))
                | Some e when e.Kind <> "INSERT" ->
                    warnings.Add(sprintf "参数表里的 BLOCK|%s 不是块参照（实为 %s），跳过" handle e.Kind)
                    None
                | Some _ -> None
                | None ->
                    warnings.Add(sprintf "参数表里的 BLOCK|%s 这张图上找不到，跳过" handle)
                    None)

        // 5) 报告：悬空端点 / 横竖交叉
        // 端点落在任何符号端子上（含保温/箭头/离页接头这类不断管的锚点）都算接上了
        let allPorts =
            symbols
            |> List.collect (fun e ->
                match Map.tryFind e.Block portTable with
                | Some p -> [ toWorld e p.A; toWorld e p.B ]
                | None -> [])

        let freeEnds =
            runs
            |> List.collect (fun (kind, perp, _, a, b) ->
                [ a; b ]
                |> List.filter (fun along ->
                    let touchesSpan =
                        spans
                        |> List.exists (fun (k, p, (s1, s2)) -> k = kind && abs (p - perp) < 1e-6 && (abs (along - s1) < 1e-6 || abs (along - s2) < 1e-6))

                    let touchesRun =
                        runs
                        |> List.exists (fun (k2, p2, _, a2, b2) ->
                            k2 <> kind && abs (p2 - along) < 1e-6 && perp >= a2 - 1e-6 && perp <= b2 + 1e-6)

                    let point =
                        match kind with
                        | AxisKind.Horizontal -> pt along perp
                        | AxisKind.Vertical -> pt perp along

                    let touchesPort =
                        allPorts |> List.exists (fun p -> abs (p.X - point.X) < 1e-6 && abs (p.Y - point.Y) < 1e-6)

                    not (touchesSpan || touchesRun || touchesPort))
                |> List.map (fun along ->
                    match kind with
                    | AxisKind.Horizontal -> pt along perp
                    | AxisKind.Vertical -> pt perp along))

        let crossings =
            let hs = runs |> List.filter (fun (k, _, _, _, _) -> k = AxisKind.Horizontal)
            let vs = runs |> List.filter (fun (k, _, _, _, _) -> k = AxisKind.Vertical)

            [ for (_, hy, _, ha, hb) in hs do
                for (_, vx, _, va, vb) in vs do
                    if vx > ha + 1e-6 && vx < hb - 1e-6 && hy > va + 1e-6 && hy < vb - 1e-6 then
                        yield pt vx hy ]

        if runs.IsEmpty then warnings.Add "一条管线段都没算出来：检查 Assign 句柄是否还在这张图里"

        { Changes =
            [ for e in pipes -> Delete e.Handle ]
            @ [ for (kind, perp, layer, a, b) in runs ->
                    match kind with
                    | AxisKind.Horizontal -> Run(layer, pt a perp, pt b perp)
                    | AxisKind.Vertical -> Run(layer, pt perp a, pt perp b) ]
            @ moves
            @ relayer
          Axes = axes
          Runs = runs
          FreeEnds = freeEnds
          Crossings = crossings
          Warnings = List.ofSeq warnings }

    // ───────────────────────── 施工单文本 ─────────────────────────

    /// 施工单（apply 侧只认这个文本，不再做判断）
    ///   LAYER|名字|颜色|线型|线宽(1/100mm)
    ///   DEL|句柄
    ///   RUN|图层|x1,y1|x2,y2
    ///   MOVEBLK|句柄|x,y
    ///   SETLAYER|句柄|图层
    let recipe (spec: Spec) (p: Plan) : string =
        let lines = ResizeArray<string>()

        for layer in spec.Layers do
            lines.Add(sprintf "LAYER|%s|%d|%s|%d" layer.Name layer.Color layer.Linetype layer.Lineweight)

        for change in p.Changes do
            match change with
            | Delete h -> lines.Add(sprintf "DEL|%s" h)
            | Run(layer, a, b) -> lines.Add(sprintf "RUN|%s|%s|%s" layer (text a) (text b))
            | MoveBlock(h, at) -> lines.Add(sprintf "MOVEBLK|%s|%s" h (text at))
            | SetLayer(h, layer) -> lines.Add(sprintf "SETLAYER|%s|%s" h layer)

        String.Join("\r\n", lines) + "\r\n"

    /// 规整后的自检：零长度段、同轴同图层还互相重叠（说明没合并干净）
    let verify (p: Plan) : string list =
        let zero =
            p.Runs
            |> List.filter (fun (_, _, _, a, b) -> b - a <= 0.05)
            |> List.map (fun (kind, perp, layer, a, b) -> sprintf "零长度段：%s %s %.3f→%.3f" layer (axisName kind) a b)

        let overlaps =
            p.Runs
            |> List.groupBy (fun (kind, perp, layer, _, _) -> kind, perp, layer)
            |> List.collect (fun ((_, _, layer), rows) ->
                let sorted = rows |> List.sortBy (fun (_, _, _, a, _) -> a)

                sorted
                |> List.pairwise
                |> List.filter (fun ((_, _, _, _, b1), (_, _, _, a2, _)) -> a2 < b1 - 1e-6)
                |> List.map (fun ((_, _, _, a1, b1), (_, _, _, a2, b2)) ->
                    sprintf "同轴未合并：%s %.3f→%.3f 与 %.3f→%.3f" layer a1 b1 a2 b2))

        zero @ overlaps
