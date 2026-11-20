/// 块定义几何同源比对：只看几何实体，忽略块名、属性定义与实体顺序。
/// 数据来自 XH_XD_DUMP / XH_ATTR_DUMP 的日志；纯计算部分离线可测，真机部分只碰 %TEMP% 副本。
///
/// 判定口径：
///   · 跳过 *Model_Space / *Paper_Space / 匿名块；
///   · AttributeDefinition 不进入几何签名（XH_XD_DUMP 本就不导出，这里再兜一层）；
///   · 坐标按块基点平移归零，数值量化到 1e-4；
///   · LINE 两端点排序，LWPOLYLINE 顶点支持循环位移与反向；
///   · 严格签名保留嵌套 INSERT 的块名，宽松签名把嵌套块名替换成 *（只作辅助，不混为一谈）。
namespace XUnitHost

open System
open System.Collections.Generic
open System.Globalization
open System.IO
open System.Security.Cryptography
open System.Text
open System.Text.RegularExpressions

module internal BlockGeometryDup =

    let private inv = CultureInfo.InvariantCulture
    let private pluginLine = Regex(@"^\[AcadMgdHost\]\s+(BLOCK|E|ATTR)\s+(.*)$", RegexOptions.Compiled)
    let private number = Regex(@"[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?", RegexOptions.Compiled)

    type Block =
        { File: string
          Name: string
          OriginX: float
          OriginY: float
          Entities: string list
          AttrCount: int
          AttrTags: string }

    type Hit =
        { Base: Block
          Other: Block
          Mode: string }

    let private parseDouble (s: string) =
        match Double.TryParse(s, NumberStyles.Float, inv) with
        | true, v -> Some v
        | _ -> None

    let private q (v: float) =
        let x = if Math.Abs v < 0.00005 then 0.0 else v
        Math.Round(x, 4, MidpointRounding.AwayFromZero).ToString("0.####", inv)

    let private numbers (s: string) =
        number.Matches s
        |> Seq.cast<Match>
        |> Seq.map (fun m -> parseDouble m.Value |> Option.defaultValue 0.0)
        |> Seq.toArray

    let private point (text: string) (ox: float) (oy: float) =
        let ns = numbers text
        if ns.Length >= 2 then sprintf "%s,%s" (q (ns.[0] - ox)) (q (ns.[1] - oy)) else text.Trim()

    let private normName (s: string) =
        let text = Regex.Replace(s.ToLowerInvariant(), @"[^a-z0-9]+", "")
        if text = "" then "-" else text

    let private split3 (s: string) =
        let i = s.IndexOf('|')

        if i < 0 then
            s, "", ""
        else
            let a = s.Substring(0, i)
            let rest = s.Substring(i + 1)
            let j = rest.IndexOf('|')

            if j < 0 then a, rest, "" else a, rest.Substring(0, j), rest.Substring(j + 1)

    let private normAngle (a: float) =
        let tau = 2.0 * Math.PI
        let r = a % tau
        if r < 0.0 then r + tau else r

    /// 把一条 XH_XD_DUMP 的 E 明细规整成可比较字符串；属性/文字/空明细一律不参与。
    let private canonicalEntity (includeInsertName: bool) (b: Block) (detail: string) =
        if String.IsNullOrWhiteSpace detail then
            None
        else
            let parts = detail.Split([| '|' |])
            let code = parts.[0]

            match code with
            | "L" ->
                let ps =
                    parts.[1..]
                    |> Array.map (fun p -> point p b.OriginX b.OriginY)
                    |> Array.sort

                Some("L|" + String.concat "|" ps)
            | "C" ->
                let ns = numbers detail

                if ns.Length >= 3 then
                    Some(sprintf "C|%s,%s|r=%s" (q (ns.[0] - b.OriginX)) (q (ns.[1] - b.OriginY)) (q ns.[2]))
                else
                    None
            | "A" ->
                let ns = numbers detail

                if ns.Length >= 5 then
                    Some(
                        sprintf
                            "A|%s,%s|r=%s|ang=%s,%s"
                            (q (ns.[0] - b.OriginX))
                            (q (ns.[1] - b.OriginY))
                            (q ns.[2])
                            (q (normAngle ns.[3]))
                            (q (normAngle ns.[4]))
                    )
                else
                    None
            | "P" ->
                let ns = numbers detail

                if ns.Length >= 2 then
                    Some(sprintf "P|%s,%s" (q (ns.[0] - b.OriginX)) (q (ns.[1] - b.OriginY)))
                else
                    None
            | "PL" ->
                let pts =
                    parts.[1..]
                    |> Array.collect (fun token -> token.Split([| ';' |]))
                    |> Array.map (fun p -> point p b.OriginX b.OriginY)

                if pts.Length = 0 then
                    None
                else
                    let rotations (arr: string[]) =
                        [ for i in 0 .. arr.Length - 1 ->
                            Array.init arr.Length (fun k -> arr.[(i + k) % arr.Length])
                            |> String.concat ";" ]

                    let candidates = rotations pts @ rotations (Array.rev pts)
                    let best = candidates |> List.sort |> List.head
                    Some("PL|" + best)
            | "I" ->
                let _, name, pos = split3 detail
                let token = if includeInsertName then normName name else "*"
                Some(sprintf "I|%s|%s" token (point pos b.OriginX b.OriginY))
            | _ -> None

    /// 返回 (短 SHA256, 规整实体清单)。清单排序，实体先后不影响指纹。
    let signature (includeInsertName: bool) (b: Block) =
        let parts =
            b.Entities
            |> List.choose (canonicalEntity includeInsertName b)
            |> List.sort

        let text = String.concat "\n" parts
        let bytes = Encoding.UTF8.GetBytes text
        let hex = SHA256.HashData bytes |> Convert.ToHexString
        hex.Substring(0, 12), parts

    // ── 同源变换指纹：平移 / 旋转 / 镜像 / 等比缩放不变 ─────────────────────

    let private q3 (v: float) =
        let x = if Math.Abs v < 0.0005 then 0.0 else v
        Math.Round(x, 3, MidpointRounding.AwayFromZero).ToString("0.###", inv)

    type private Prim =
        | L of float * float * float * float
        | C of float * float * float
        | A of float * float * float * float * float
        | P of float * float
        | PL of (float * float) list
        | I of float * float

    let private xy (text: string) =
        let ns = numbers text
        if ns.Length >= 2 then Some(ns.[0], ns.[1]) else None

    let private parsePrim (detail: string) =
        if String.IsNullOrWhiteSpace detail then
            None
        else
            let parts = detail.Split([| '|' |])

            match parts.[0] with
            | "L" when parts.Length >= 3 ->
                match xy parts.[1], xy parts.[2] with
                | Some(x1, y1), Some(x2, y2) -> Some(L(x1, y1, x2, y2))
                | _ -> None
            | "C" ->
                let ns = numbers detail
                if ns.Length >= 3 then Some(C(ns.[0], ns.[1], ns.[2])) else None
            | "A" ->
                let ns = numbers detail
                if ns.Length >= 5 then Some(A(ns.[0], ns.[1], ns.[2], ns.[3], ns.[4])) else None
            | "P" ->
                match xy detail with
                | Some(x, y) -> Some(P(x, y))
                | _ -> None
            | "PL" ->
                let pts =
                    parts.[1..]
                    |> Array.collect (fun token -> token.Split([| ';' |]))
                    |> Array.choose xy

                if pts.Length = 0 then None else Some(PL (List.ofArray pts))
            | "I" ->
                let _, _, pos = split3 detail

                match xy pos with
                | Some(x, y) -> Some(I(x, y))
                | _ -> None
            | _ -> None

    let private arcPoint (x: float) (y: float) (r: float) (a: float) =
        x + r * Math.Cos a, y + r * Math.Sin a

    /// 外接框用圆/弧的完整包围盒，保证旋转后尺度不变。
    let private primBoxPoints prim =
        match prim with
        | L(x1, y1, x2, y2) -> [ (x1, y1); (x2, y2) ]
        | C(x, y, r) -> [ (x - r, y); (x + r, y); (x, y - r); (x, y + r) ]
        | A(x, y, r, a1, a2) ->
            [ arcPoint x y r a1
              arcPoint x y r a2
              (x - r, y)
              (x + r, y)
              (x, y - r)
              (x, y + r) ]
        | P(x, y) -> [ (x, y) ]
        | PL pts -> pts
        | I(x, y) -> [ (x, y) ]

    /// 定参考方向只用真实几何点（不拿外接框角点），旋转/缩放后仍可复现。
    let private primRefPoints prim =
        match prim with
        | L(x1, y1, x2, y2) -> [ (x1, y1); (x2, y2) ]
        | C(x, y, _) -> [ (x, y) ]
        | A(x, y, r, a1, a2) -> [ arcPoint x y r a1; arcPoint x y r a2; (x, y) ]
        | P(x, y) -> [ (x, y) ]
        | PL pts -> pts
        | I(x, y) -> [ (x, y) ]

    let private referenceAngle (pts: (float * float) list) =
        let arr = List.toArray pts
        let mutable bestLen = -1.0
        let mutable best = 0.0

        for i in 0 .. arr.Length - 1 do
            for j in i + 1 .. arr.Length - 1 do
                let dx = fst arr.[j] - fst arr.[i]
                let dy = snd arr.[j] - snd arr.[i]
                let len = dx * dx + dy * dy

                if len > bestLen then
                    bestLen <- len
                    best <- Math.Atan2(dy, dx)

        if bestLen <= 0.0 then 0.0 else best

    let private pointText (x: float, y: float) = sprintf "%s,%s" (q3 x) (q3 y)

    let private transformedPoint (cx: float) (cy: float) (scale: float) (theta: float) (mirror: bool) (x: float, y: float) =
        let dx = x - cx
        let dy = y - cy
        let c = Math.Cos(-theta)
        let s = Math.Sin(-theta)
        let u = (dx * c - dy * s) / scale
        let v = (dx * s + dy * c) / scale
        if mirror then (u, -v) else (u, v)

    let private descriptorFor (mirror: bool) (cx: float) (cy: float) (scale: float) (theta: float) (prims: Prim list) =
        let tf = transformedPoint cx cy scale theta mirror

        prims
        |> List.map (fun prim ->
            match prim with
            | L(x1, y1, x2, y2) ->
                let a = pointText (tf (x1, y1))
                let b = pointText (tf (x2, y2))
                if String.CompareOrdinal(a, b) <= 0 then sprintf "L|%s|%s" a b else sprintf "L|%s|%s" b a
            | C(x, y, r) -> sprintf "C|%s|r=%s" (pointText (tf (x, y))) (q3 (r / scale))
            | A(x, y, r, a1, a2) ->
                let start = if mirror then normAngle (-(a2 - theta)) else normAngle (a1 - theta)
                let finish = if mirror then normAngle (-(a1 - theta)) else normAngle (a2 - theta)

                sprintf
                    "A|%s|r=%s|ang=%s,%s"
                    (pointText (tf (x, y)))
                    (q3 (r / scale))
                    (q3 start)
                    (q3 finish)
            | P(x, y) -> "P|" + pointText (tf (x, y))
            | PL pts ->
                let vs =
                    pts
                    |> List.map (tf >> pointText)
                    |> List.toArray

                let rotations (arr: string[]) =
                    [ for i in 0 .. arr.Length - 1 ->
                        Array.init arr.Length (fun k -> arr.[(i + k) % arr.Length])
                        |> String.concat ";" ]

                let candidates = rotations vs @ rotations (Array.rev vs)
                "PL|" + (candidates |> List.sort |> List.head)
            | I(x, y) -> "I|" + pointText (tf (x, y)))
        |> List.sort
        |> String.concat "\n"

    /// 返回 (短 SHA256, 规整实体清单)。镜像取两种里字典序小者，避免镜像重复命中失败。
    let shapeSignature (b: Block) =
        let prims = b.Entities |> List.choose parsePrim

        if prims.IsEmpty then
            "", []
        else
            let allPts = prims |> List.collect primBoxPoints
            let xs = allPts |> List.map fst
            let ys = allPts |> List.map snd
            let minX = List.min xs
            let maxX = List.max xs
            let minY = List.min ys
            let maxY = List.max ys
            let cx = (minX + maxX) / 2.0
            let cy = (minY + maxY) / 2.0
            let extent = max (maxX - minX) (maxY - minY)
            let scale = if extent < 1e-9 then 1.0 else extent
            let theta = referenceAngle (prims |> List.collect primRefPoints)

            let text =
                [ false; true ]
                |> List.map (fun m -> descriptorFor m cx cy scale theta prims)
                |> List.sort
                |> List.head

            let hex = SHA256.HashData(Encoding.UTF8.GetBytes text) |> Convert.ToHexString
            hex.Substring(0, 12), (text.Split([| '\n' |]) |> Array.toList)

    // ── 结构口径：部件类型数量、逐位相同部件数、多重集合包含 ──────────────

    let private codeOf (part: string) =
        let i = part.IndexOf('|')
        if i < 0 then part else part.Substring(0, i)

    /// 部件类型与数量的指纹，如 "C25|L5"；不含坐标，用于找「同结构」的块。
    let structureKey (parts: string list) =
        parts
        |> List.countBy codeOf
        |> List.sort
        |> List.map (fun (code, n) -> sprintf "%s%d" code n)
        |> String.concat "|"

    /// 两块逐位相同（坐标量化后一致）的部件数，按多重集合计数。
    let commonCount (aParts: string list) (bParts: string list) =
        let pool = Dictionary<string, int>(StringComparer.Ordinal)

        for p in bParts do
            pool.[p] <- (match pool.TryGetValue p with
                         | true, n -> n + 1
                         | _ -> 1)

        let mutable n = 0

        for p in aParts do
            match pool.TryGetValue p with
            | true, c when c > 0 ->
                pool.[p] <- c - 1
                n <- n + 1
            | _ -> ()

        n

    /// aParts 是否全部含于 bParts（多重集合包含）。
    let contains (aParts: string list) (bParts: string list) =
        not aParts.IsEmpty && commonCount aParts bParts = aParts.Length

    let private payload (line: string) =
        let m = pluginLine.Match line
        if m.Success then Some(m.Groups.[1].Value, m.Groups.[2].Value) else None

    /// 从 XH_XD_DUMP / XH_ATTR_DUMP 日志解析块清单；属性只登记，不进几何签名。
    let parse (file: string) (dumpLines: string[]) (attrLines: string[]) : Block list =
        let attrs = Dictionary<string, int * string>(StringComparer.OrdinalIgnoreCase)

        for line in attrLines do
            match payload line with
            | Some("ATTR", p) ->
                let parts = p.Split([| '|' |])

                if parts.Length >= 3 then
                    let name = parts.[0].Trim()
                    let count = match Int32.TryParse(parts.[1]) with true, n -> n | _ -> 0
                    attrs.[name] <- (count, parts.[2])
            | _ -> ()

        let blocks = Dictionary<string, Block>(StringComparer.OrdinalIgnoreCase)
        let mutable current = ""

        for line in dumpLines do
            match payload line with
            | Some("BLOCK", p) ->
                let parts = p.Split([| '|' |])
                let name = parts.[0].Trim()

                if name.StartsWith("*", StringComparison.Ordinal) then
                    current <- ""
                else
                    current <- name
                    let mutable ox = 0.0
                    let mutable oy = 0.0

                    if parts.Length >= 2 && parts.[1].StartsWith("origin=", StringComparison.Ordinal) then
                        let xy = parts.[1].Substring(7).Split([| ',' |])
                        ox <- xy.[0] |> parseDouble |> Option.defaultValue 0.0

                        if xy.Length >= 2 then
                            oy <- xy.[1] |> parseDouble |> Option.defaultValue 0.0

                    if not (blocks.ContainsKey name) then
                        blocks.[name] <-
                            { File = file
                              Name = name
                              OriginX = ox
                              OriginY = oy
                              Entities = []
                              AttrCount = 0
                              AttrTags = "" }
            | Some("E", p) when current <> "" ->
                let name, kind, detail = split3 p

                let isAttr =
                    kind = "AttributeDefinition" || kind = "ATTDEF" || kind = "AcDbAttributeDefinition"

                if String.Equals(name, current, StringComparison.OrdinalIgnoreCase)
                   && not isAttr
                   && not (String.IsNullOrWhiteSpace detail) then
                    let b = blocks.[current]
                    blocks.[current] <- { b with Entities = b.Entities @ [ detail ] }
            | _ -> ()

        blocks.Values
        |> Seq.map (fun b ->
            let count, tags =
                match attrs.TryGetValue b.Name with
                | true, v -> v
                | _ -> 0, ""

            { b with AttrCount = count; AttrTags = tags })
        |> Seq.sortBy (fun b -> b.Name)
        |> List.ofSeq

    let private sameBlock (a: Block) (b: Block) =
        String.Equals(a.File, b.File, StringComparison.OrdinalIgnoreCase)
        && String.Equals(a.Name, b.Name, StringComparison.OrdinalIgnoreCase)

    /// 严格命中优先；严格不同但宽松签名相同才记为「忽略嵌套块名」；
    /// 仍不同再看平移/旋转/镜像/等比缩放不变的同源指纹。
    let hits (baseBlocks: Block list) (all: Block list) =
        [ for b in baseBlocks do
            let strict, _ = signature true b
            let loose, _ = signature false b
            let source, _ = shapeSignature b

            for o in all do
                if not (sameBlock b o) then
                    let os, _ = signature true o
                    let ol, _ = signature false o
                    let op, _ = shapeSignature o

                    if os = strict then
                        yield { Base = b; Other = o; Mode = "严格" }
                    elif ol = loose then
                        yield { Base = b; Other = o; Mode = "忽略嵌套块名" }
                    elif source <> "" && source = op then
                        yield { Base = b; Other = o; Mode = "同源变换" } ]
