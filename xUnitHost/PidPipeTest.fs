/// P&ID 管线规整的三条 Fact：
///   ① 纯规则自检（离线，不碰真机）：碎段合并、吸附到块端子、斜段拉直；
///   ② 真图清点（只读）：读一张图、算出施工单、把轴线/悬空端点/交叉点全报出来，一个字都不改；
///   ③ 真图执行（另存）：在副本上执行施工单，再读回来核对——旧段没了、新段横平竖直、块都落在轴上。
///
/// 复用法：
///   XUNITHOST_PID_DWG=某张.dwg XUNITHOST_PID_SPEC=某.pidspec.txt → `-m "*P&ID*清点*"`
///   再加 XUNITHOST_PID_OUT=输出.dwg → `-m "*P&ID*执行*"`
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost
open PidPipe

type PidPipeTest(output: ITestOutputHelper) =

    let env name =
        match Environment.GetEnvironmentVariable name with
        | null
        | "" -> None
        | value -> Some(value.Trim([| '"' |]))

    let readLines path =
        task {
            let! _, lines = TextFile.decodeAllLinesAsync path
            return lines
        }

    let round (v: float) = Math.Round(v, 3)

    let describeRun (kind, perp, layer, a, b) =
        match kind with
        | AxisKind.Horizontal -> sprintf "y=%.2f  x %.2f→%.2f  %s" perp a b layer
        | AxisKind.Vertical -> sprintf "x=%.2f  y %.2f→%.2f  %s" perp a b layer

    /// 把 XH_XD_LIST 的日志行收成 `X|…` 端子行（插件在前面加了 "[AcadMgdHost] L "）
    let portsOfLog (lines: string array) =
        lines
        |> Array.choose (fun l ->
            let at = l.IndexOf("X|", StringComparison.Ordinal)
            if at < 0 then None else Some(l.Substring at))

    /// 占位符号的端子，以及其中没有管端落上的那些。管端 = 图上现有线的两个端点。
    let terminalState (dump: Ent list) (ports: Map<string, XPorts>) =
        let ends =
            dump
            |> List.filter (fun e -> (e.Kind = "LINE" || e.Kind = "LWPOLYLINE") && e.Verts.Length >= 2)
            |> List.collect (fun e -> [ e.Verts.Head; List.last e.Verts ])

        let terms =
            dump
            |> List.filter (fun e -> e.Kind = "INSERT")
            |> List.collect (fun e ->
                match Map.tryFind e.Block ports with
                | Some xp when PidPipe.holdsPipe e.Block xp.Kind ->
                    xp.Atts |> List.map (fun (p, _) -> e.Block, PidPipe.toWorld e p)
                | _ -> [])

        let loose =
            terms
            |> List.filter (fun (_, p) ->
                not (ends |> List.exists (fun q -> abs (q.X - p.X) < 0.02 && abs (q.Y - p.Y) < 0.02)))

        terms, loose

    // ───────────────────────── ① 纯规则 ─────────────────────────

    [<GuardedFact>]
    member this.``P&ID 管线规整 规则自检 碎段合并 端子吸附 斜段拉直``() : Task = task {
        Report.title output "P&ID 管线规整　纯规则自检（不碰 AutoCAD）"

        // 一张编出来的小图：阀在 (100,10)，两侧管线各差 0.1 且离端子差 0.3；
        // 竖管从 (80,10.2) 斜着走到 (80.05,40)；y=40 的横管被拆成两段，接缝差 0.02。
        let dump =
            [ "E|001|LWPOLYLINE|PDF_几何图形|-|25||0|80,10.1;97.7,10.1"
              "E|002|LINE|0|-|-||102.3,10.1|120,10.1"
              "E|003|LWPOLYLINE|PDF_几何图形|-|25||0|80,10.2;80.05,40"
              "E|004|LWPOLYLINE|PDF_几何图形|-|25||0|80.05,40;90,40"
              "E|005|LWPOLYLINE|PDF_几何图形|-|25||0|90.02,40;110,40"
              "E|100|INSERT|0|0|-2|ByBlock|Valve Topology|100,10|0.0|1.0|1.0" ]
            |> PidPipe.parseDump

        Report.line output "读回实体" (string dump.Length)

        let spec =
            { Assign = [ "001", "工艺管道"; "002", "工艺管道"; "003", "工艺管道"; "004", "工艺管道"; "005", "工艺管道" ]
              Blocks = []
              Layers =
                [ { Name = "工艺管道"
                    Color = 3
                    Linetype = "Continuous"
                    Lineweight = 50 } ]
              Tol = PidPipe.defaultTolerance }

        let plan = PidPipe.plan spec dump

        Report.line output "轴线" (string plan.Axes.Length)

        for axis in plan.Axes do
            Report.line2 output "轴线" (PidPipe.axisName axis.Kind) (sprintf "%.3f（簇 %.3f..%.3f）" axis.Rep axis.Lo axis.Hi)

        for run in plan.Runs do
            Report.line2 output "新管段" "run" (describeRun run)

        for p in plan.FreeEnds do
            Report.line2 output "悬空端点" "free" (text p)

        for msg in PidPipe.verify plan do
            Report.line2 output "自检" "问题" msg

        // 端点应被端子吃掉：97.7→98、102.3→102；两段 y=40 要并成一段；斜段拉成竖线
        let y10 = plan.Runs |> List.filter (fun (_, perp, _, _, _) -> abs (perp - 10.0) < 1e-6)
        let y40 = plan.Runs |> List.filter (fun (_, perp, _, _, _) -> abs (perp - 40.0) < 1e-6)
        let xs = plan.Runs |> List.filter (fun (kind, _, _, _, _) -> kind = AxisKind.Vertical)

        Report.line output "y=10 管段" (string y10.Length)
        Report.line output "y=40 管段" (string y40.Length)
        Report.line output "竖管段" (string xs.Length)
        Report.line output "挪块" (plan.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> string)

        Should.equal 4 plan.Runs.Length
        Should.equal 2 y10.Length
        Should.equal 1 y40.Length
        Should.equal 1 xs.Length
        Should.equal [ (80.025, 98.0); (102.0, 120.0) ] (y10 |> List.sortBy (fun (_, _, _, a, _) -> a) |> List.map (fun (_, _, _, a, b) -> round a, round b))
        Should.equal [ (80.025, 110.0) ] (y40 |> List.map (fun (_, _, _, a, b) -> round a, round b))
        Should.equal [] (PidPipe.verify plan)
        Should.equal 2 plan.FreeEnds.Length

        // 施工单：删 5 段、建 4 段；阀本来就在轴上，不该被挪
        let recipe = PidPipe.recipe spec plan
        Report.line2 output "施工单" "行数" (string (recipe.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries).Length))
        Should.equal 5 (plan.Changes |> List.filter (function Delete _ -> true | _ -> false) |> List.length)
        Should.equal 0 (plan.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> List.length)

        Report.line2 output "施工单" "首行" (recipe.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries).[0])

        Report.conclusion output "通过：碎段合成整段、端点吸到阀门端子、斜管拉直，规则不依赖真机"
    }

    // ───────────────────────── ② 真图清点（只读） ─────────────────────────

    [<GuardedFact>]
    member this.``P&ID 管线规整 真图清点 只读``() : Task = task {
        Report.title output "P&ID 管线规整　真图清点（只读，一个字都不改）"

        let exe = PidApply.consolePath ()

        match env "XUNITHOST_PID_DWG", env "XUNITHOST_PID_SPEC" with
        | Some dwg, Some specPath ->
            Report.line output "控制台" exe
            Report.line output "源图" dwg
            Report.line output "参数表" specPath

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists dwg) then Assert.Skip("找不到图纸：" + dwg)
            if not (File.Exists specPath) then Assert.Skip("找不到参数表：" + specPath)

            let! specLines = readLines specPath
            let spec, unknown = PidPipe.parseSpec specLines
            Report.line output "图层标准" (string spec.Layers.Length)
            Report.line output "管线句柄" (string spec.Assign.Length)
            Report.line output "符号句柄" (string spec.Blocks.Length)

            for line in unknown |> List.truncate 5 do
                Report.line2 output "参数表" "认不出的行" line

            let! dumped = PidApply.dumpAsync exe dwg
            Report.line output "几何文本" dumped.Report
            Report.line output "退出码" (string dumped.ExitCode)
            Report.line output "跑完" (string dumped.ConsoleDone)
            Report.line2 output "控制台" "末尾" dumped.ConsoleTail

            let! geoLines = readLines dumped.Report
            let dump = PidPipe.parseDump geoLines
            let lines = dump |> List.filter (fun e -> e.Kind = "LINE" || e.Kind = "LWPOLYLINE")
            let inserts = dump |> List.filter (fun e -> e.Kind = "INSERT")

            Report.line output "实体" (sprintf "线 %d 条 / 块 %d 个" lines.Length inserts.Length)

            // 参数表里的句柄必须还在图上，否则说明参数表过期了
            let present = dump |> List.map (fun e -> e.Handle) |> Set.ofList
            let missing = spec.Assign @ spec.Blocks |> List.map fst |> List.filter (fun h -> not (present.Contains h))
            Report.line output "参数表缺句柄" (if missing.IsEmpty then "无" else String.Join(",", missing))

            // 句柄是一次性的：规整时旧线被删掉重建成新实体，句柄全变。
            // 若参数表里的管线段句柄一个都不在图上，但图上已经有标准图层的线，说明拿到的是「已规整」的图，
            // 这不是参数表错，是这条 Fact 该指向原件 —— 报清楚原因后跳过，别让下游看到「一条线都没算出来」去瞎查算法。
            let assignMissing = spec.Assign |> List.map fst |> List.filter (fun h -> not (present.Contains h))
            let stdLayers = spec.Layers |> List.map (fun l -> l.Name) |> Set.ofList
            let alreadyStd = dump |> List.filter (fun e -> stdLayers.Contains e.Layer) |> List.length

            if not spec.Assign.IsEmpty && assignMissing.Length = spec.Assign.Length && alreadyStd > 0 then
                Report.line2 output "判定" "已规整" (sprintf "参数表 %d 条管线段句柄全部不在图上，而图上已有标准图层实体 %d 个" spec.Assign.Length alreadyStd)
                Report.line2 output "判定" "怎么办" "句柄一次性有效：请把 XUNITHOST_PID_DWG 指向规整前的原件（本图是「[备份]20261116.dwg」）"

                Assert.Skip(
                    sprintf
                        "这张图已经规整过了（标准图层实体 %d 个），参数表里的旧句柄按设计已失效；清点请指向原件"
                        alreadyStd
                )

            let plan = PidPipe.plan spec dump
            Report.line output "轴线" (sprintf "横 %d / 竖 %d" (plan.Axes |> List.filter (fun a -> a.Kind = AxisKind.Horizontal) |> List.length) (plan.Axes |> List.filter (fun a -> a.Kind = AxisKind.Vertical) |> List.length))
            Report.line output "新管段" (string plan.Runs.Length)

            for layer, n in plan.Runs |> List.map (fun (_, _, layer, _, _) -> layer) |> DwgProbe.tally do
                Report.line2 output "新管段" layer (string n)

            for run in plan.Runs do
                Report.line2 output "管段" "run" (describeRun run)

            for p in plan.FreeEnds do
                Report.line2 output "悬空端点" "free" (text p)

            for p in plan.Crossings do
                Report.line2 output "横竖交叉" "cross" (text p)

            for msg in plan.Warnings @ PidPipe.verify plan do
                Report.line2 output "自检" "问题" msg

            Should.equal 0 dumped.ExitCode
            Should.equal true dumped.ConsoleDone
            Should.equal false dumped.TimedOut
            Should.equal [] missing
            Should.equal true (plan.Runs.Length > 0)
            Should.equal [] (PidPipe.verify plan)

            Report.conclusion
                output
                (sprintf
                    "通过：%s 出 %d 条管段（工艺 %d / 仪表 %d），悬空端点 %d 个、交叉 %d 处，未改动原图"
                    (Path.GetFileName dwg)
                    plan.Runs.Length
                    (plan.Runs |> List.filter (fun (_, _, l, _, _) -> l = "工艺管道") |> List.length)
                    (plan.Runs |> List.filter (fun (_, _, l, _, _) -> l = "仪表信号线") |> List.length)
                    plan.FreeEnds.Length
                    plan.Crossings.Length)
        | _ -> Assert.Skip("没设 XUNITHOST_PID_DWG / XUNITHOST_PID_SPEC：这条要在真图上做")
    }

    // ───────────────────────── ③ 真图执行（另存） ─────────────────────────

    [<GuardedFact>]
    member this.``P&ID 管线规整 真图执行 另存并读回核对``() : Task = task {
        Report.title output "P&ID 管线规整　真图执行（另存，不覆盖源图）"

        let exe = PidApply.consolePath ()

        match env "XUNITHOST_PID_DWG", env "XUNITHOST_PID_SPEC", env "XUNITHOST_PID_OUT" with
        | Some dwg, Some specPath, Some outPath ->
            Report.line output "控制台" exe
            Report.line output "源图" dwg
            Report.line output "参数表" specPath
            Report.line output "输出" outPath

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists dwg) then Assert.Skip("找不到图纸：" + dwg)
            if not (File.Exists specPath) then Assert.Skip("找不到参数表：" + specPath)
            // 源图只读：输出路径绝不许等于源图
            if String.Equals(Path.GetFullPath dwg, Path.GetFullPath outPath, StringComparison.OrdinalIgnoreCase) then
                Assert.Skip("输出路径不能等于源图，请另给 XUNITHOST_PID_OUT")

            let! specLines = readLines specPath
            let spec, _ = PidPipe.parseSpec specLines

            let! before = PidApply.dumpAsync exe dwg
            let! beforeLines = readLines before.Report
            let plan = PidPipe.plan spec (PidPipe.parseDump beforeLines)

            Report.line output "旧管段" (string (plan.Changes |> List.filter (function Delete _ -> true | _ -> false) |> List.length))
            Report.line output "新管段" (string plan.Runs.Length)
            Report.line output "挪块" (string (plan.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> List.length))
            Report.line output "换层块" (string (plan.Changes |> List.filter (function SetLayer _ -> true | _ -> false) |> List.length))

            let recipe = PidPipe.recipe spec plan
            Report.line output "施工单" (Path.Combine(before.Work, "recipe-for-run.txt"))
            do! File.WriteAllTextAsync(Path.Combine(before.Work, "recipe-for-run.txt"), recipe, Text.Encoding.GetEncoding(936))

            let! applied = PidApply.applyAsync exe dwg recipe outPath
            Report.line output "退出码" (string applied.ExitCode)
            Report.line output "跑完" (string applied.ConsoleDone)
            Report.line2 output "控制台" "末尾" applied.ConsoleTail

            Should.equal 0 applied.ExitCode
            Should.equal true applied.ConsoleDone
            Should.equal true (File.Exists outPath)

            // 读回核对：旧句柄应当全部消失，新段必须横平竖直、且沿轴线
            let! after = PidApply.dumpAsync exe outPath
            let! afterLines = readLines after.Report
            let dump = PidPipe.parseDump afterLines
            let afterHandles = dump |> List.map (fun e -> e.Handle) |> Set.ofList
            let survivors = spec.Assign |> List.map fst |> List.filter (fun h -> afterHandles.Contains h)
            let layerOf h =
                dump |> List.tryFind (fun e -> e.Handle = h) |> Option.map (fun e -> e.Layer) |> Option.defaultValue "(无)"

            Report.line output "残留旧段" (if survivors.IsEmpty then "无" else String.Join(",", survivors))

            let newLines =
                dump
                |> List.filter (fun e -> (e.Kind = "LINE" || e.Kind = "LWPOLYLINE") && (e.Layer = "工艺管道" || e.Layer = "仪表信号线"))

            let tilted =
                newLines
                |> List.collect (fun e ->
                    e.Verts
                    |> List.pairwise
                    |> List.filter (fun (a, b) -> abs (a.X - b.X) > 1e-6 && abs (a.Y - b.Y) > 1e-6)
                    |> List.map (fun (a, b) -> sprintf "%s %s→%s" e.Handle (text a) (text b)))

            let layers =
                newLines |> List.map (fun e -> e.Layer) |> DwgProbe.tally

            for layer, n in layers do
                Report.line2 output "读回图层" layer (string n)

            Report.line output "斜段" (if tilted.IsEmpty then "无" else String.Join(" | ", tilted))
            Report.line output "旧句柄抽样" (spec.Assign |> List.truncate 3 |> List.map (fun (h, _) -> sprintf "%s→%s" h (layerOf h)) |> String.concat "；")

            // 二次规整应当「无事可做」：把新图上的线再交给同一套规则，算出来的段必须与图上现有的一模一样
            let spec2 =
                { Assign = newLines |> List.map (fun e -> e.Handle, e.Layer)
                  Blocks = []
                  Layers = spec.Layers
                  Tol = spec.Tol }

            let again = PidPipe.plan spec2 (PidPipe.parseDump afterLines)

            let actual =
                newLines
                |> List.collect (fun e ->
                    e.Verts
                    |> List.pairwise
                    |> List.map (fun (a, b) ->
                        if abs (a.Y - b.Y) < 1e-6 then AxisKind.Horizontal, round a.Y, e.Layer, round (min a.X b.X), round (max a.X b.X)
                        else AxisKind.Vertical, round a.X, e.Layer, round (min a.Y b.Y), round (max a.Y b.Y)))
                |> List.sort

            let replanned =
                again.Runs
                |> List.map (fun (k, p, l, a, b) -> k, round p, l, round a, round b)
                |> List.sort

            Report.line output "二次规整" (sprintf "%d 段（图上 %d 段，挪块 %d）" again.Runs.Length newLines.Length (again.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> List.length))

            Should.equal [] survivors
            Should.equal [] tilted
            Should.equal true (layers |> List.exists (fun (l, n) -> l = "工艺管道" && n > 0))
            Should.equal newLines.Length plan.Runs.Length
            Should.equal actual replanned
            Should.equal 0 (again.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> List.length)

            Report.conclusion
                output
                (sprintf
                    "通过：%s → %s，%d 条旧段换成 %d 条直管段，斜段 0、残留旧段 0，二次规整不动"
                    (Path.GetFileName dwg)
                    (Path.GetFileName outPath)
                    (plan.Changes |> List.filter (function Delete _ -> true | _ -> false) |> List.length)
                    plan.Runs.Length)
        | _ -> Assert.Skip("没设 XUNITHOST_PID_DWG / XUNITHOST_PID_SPEC / XUNITHOST_PID_OUT：这条要落盘才做")
    }

    // ───────────────────────── ④ XDATA 端子（块定义自带接入点） ─────────────────────────

    [<GuardedFact>]
    member this.``P&ID XDATA端子 规则自检 端子来自块定义 换块名照样占位``() : Task = task {
        Report.title output "P&ID 管线规整　XDATA 端子自检（不碰 AutoCAD）"

        let ports =
            PidPipe.parsePorts
                [ "X|Valve|VALVE|2|-2,0|1,0|2,0|-1,0"
                  "X|Pump|PUMP|4|-3,0|1,0|3,0|-1,0|0,3|0,-1|0,-3|0,1"
                  "X|Spring Angle Safety Valve|ANGLE_VALVE|2|-2,0|1,0|0,-2|0,1"
                  "X|Flow Arrow|FLOWMETER|2|0,0|1,0|0,0|-1,0"
                  "X|Insulated Pipe|SYMBOL|2|-6,0|1,0|6,0|-1,0"
                  "X|Offpage CONNECTOR|PIPE_COMPONENT|2|0,0|1,0|20,0|-1,0" ]

        Report.line output "读到端子的块" (string ports.Count)

        for (name, xp) in ports |> Map.toList do
            Report.line2 output "块" name (sprintf "%s　接入点 %d　占位 %b" xp.Kind xp.Atts.Length (PidPipe.holdsPipe name xp.Kind))

        let insert name x y rot =
            { Handle = "A1"
              Kind = "INSERT"
              Layer = "工艺管道"
              Verts = []
              Block = name
              Ins = pt x y
              Rot = rot
              Sx = 1.0
              Sy = 1.0 }

        let spans name x y rot =
            let xp = ports.[name]
            PidPipe.spansOf xp (PidPipe.holdsPipe name xp.Kind) (insert name x y rot)

        let valve = spans "Valve" 100.0 10.0 0.0
        let pump = spans "Pump" 200.0 50.0 (Math.PI / 2.0)
        let angle = spans "Spring Angle Safety Valve" 300.0 30.0 0.0
        let arrow = spans "Flow Arrow" 400.0 20.0 0.0
        let insulated = spans "Insulated Pipe" 500.0 20.0 0.0
        let offpage = spans "Offpage CONNECTOR" 600.0 20.0 0.0

        for s in valve @ pump @ angle @ insulated @ offpage do
            let k, perp, a, b, holds = s
            Report.line2 output "占位" (PidPipe.axisName k) (sprintf "%.2f　%.2f→%.2f　占位 %b" perp a b holds)

        // 横阀：两端子之间 98..102（跟块名无关，只认端子）
        Should.equal [ (AxisKind.Horizontal, 10.0, 98.0, 102.0, true) ] valve
        // 竖放的泵：转过 90° 后横竖各一段 47..53 / 197..203
        Should.equal
            [ (AxisKind.Horizontal, 50.0, 197.0, 203.0, true); (AxisKind.Vertical, 200.0, 47.0, 53.0, true) ]
            (pump |> List.sortBy (fun (k, _, _, _, _) -> PidPipe.axisName k))
        // 角阀：一横一竖，各自从插入点量到端子
        Should.equal
            [ (AxisKind.Horizontal, 30.0, 298.0, 300.0, true); (AxisKind.Vertical, 300.0, 28.0, 30.0, true) ]
            (angle |> List.sortBy (fun (k, _, _, _, _) -> PidPipe.axisName k))
        // 两个端子都落在插入点上的叠加符号不占位
        Should.equal [] arrow
        // 保温/离页接头：端子有长度，但不断管（holds=false）
        Should.equal [ (AxisKind.Horizontal, 20.0, 494.0, 506.0, false) ] insulated
        Should.equal [ (AxisKind.Horizontal, 20.0, 600.0, 620.0, false) ] offpage

        // 端到端：一根直管穿过阀，阀的端子处必须断开，两个端子都要接上
        let dump =
            [ "E|001|LWPOLYLINE|工艺管道|-|25||0|80,10;120,10"
              "E|100|INSERT|0|-|-||Valve|100,10|0.0|1.0|1.0" ]
            |> PidPipe.parseDump

        let spec =
            { Assign = [ "001", "工艺管道" ]
              Blocks = []
              Layers = []
              Tol = PidPipe.defaultTolerance }

        let plan = PidPipe.planWith ports spec dump

        for run in plan.Runs do
            Report.line2 output "新管段" "run" (describeRun run)

        Report.line output "端子/未接" (sprintf "%d / %d" plan.Terminals.Length plan.OpenTerminals.Length)

        Should.equal 2 plan.Runs.Length
        Should.equal [ (80.0, 98.0); (102.0, 120.0) ] (plan.Runs |> List.map (fun (_, _, _, a, b) -> round a, round b) |> List.sort)
        Should.equal 2 plan.Terminals.Length
        Should.equal [] plan.OpenTerminals

        Report.conclusion output "通过：端子全来自块定义 Xdata，横阀/竖泵/角阀/叠加符号各按端子定轴与扣占位"
    }

    /// 真图跑一遍：端子取块定义 XDATA，参数表按图层自动生成，成品另存。
    ///   XUNITHOST_PID_DWG=源图  XUNITHOST_PID_OUT=成品（不给就只清点，不动手）
    ///   XUNITHOST_PID_LAYERS="工艺管道=工艺管道;仪表信号线=仪表信号线"（默认这一组）
    ///   XUNITHOST_PID_TOL / _JOIN / _MERGE 覆盖三个容差
    [<GuardedFact>]
    member this.``P&ID 管线规整 XDATA端子 真图清点与另存``() : Task = task {
        Report.title output "P&ID 管线规整　XDATA 端子真图（清点 / 另存，源图只读）"

        let exe = PidApply.consolePath ()

        match env "XUNITHOST_PID_DWG" with
        | None -> Assert.Skip("没设 XUNITHOST_PID_DWG：这条要在真图上做")
        | Some dwg ->
            let outPath = env "XUNITHOST_PID_OUT"
            let layerPairs =
                match env "XUNITHOST_PID_LAYERS" with
                | None -> [ "工艺管道", "工艺管道"; "仪表信号线", "仪表信号线" ]
                | Some s ->
                    s.Split(';', StringSplitOptions.RemoveEmptyEntries)
                    |> Array.choose (fun row ->
                        match row.Split('=') with
                        | [| a; b |] -> Some(a.Trim(), b.Trim())
                        | _ -> None)
                    |> List.ofArray

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists dwg) then Assert.Skip("找不到图纸：" + dwg)

            Report.line output "控制台" exe
            Report.line output "源图" dwg
            Report.line output "输出" (defaultArg outPath "（只清点）")
            Report.line output "图层对" (layerPairs |> List.map (fun (a, b) -> a + "→" + b) |> String.concat "；")

            let tol0 = PidPipe.defaultTolerance
            let num (name: string) (d: float) =
                match env name with
                | Some v ->
                    match Double.TryParse(v, Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture) with
                    | true, f -> f
                    | _ -> d
                | None -> d

            let tol =
                { tol0 with
                    Tolerance = num "XUNITHOST_PID_TOL" tol0.Tolerance
                    JoinGap = num "XUNITHOST_PID_JOIN" tol0.JoinGap
                    MergeGap = num "XUNITHOST_PID_MERGE" tol0.MergeGap }

            Report.line output "容差" (sprintf "TOL %g　JOIN %g　MERGE %g" tol.Tolerance tol.JoinGap tol.MergeGap)

            let! before = PidApply.dumpAsync exe dwg
            Report.line output "几何文本" before.Report
            Report.line output "退出码/跑完" (sprintf "%d / %b" before.ExitCode before.ConsoleDone)
            Report.line2 output "控制台" "末尾" before.ConsoleTail

            let! beforeLines = readLines before.Report
            let dump = PidPipe.parseDump beforeLines

            // 端子走插件命令 XH_XD_LIST（LISP 拿不到 BLOCK_RECORD 上的 Xdata）
            let! portRun0 = XhXdataRunner.runAsync (XhXdataRunner.Ports "*") dwg
            let portRun: XhXdataRunner.Result = portRun0
            Report.line output "端子导出" (sprintf "退出码 %d　跑完 %b　%s" portRun.ExitCode portRun.ConsoleDone portRun.ConsoleTail)
            let ports = PidPipe.parsePorts (portsOfLog portRun.Lines)
            let spec = PidPipe.autoSpec dump layerPairs tol

            Report.line output "实体" (sprintf "线 %d / 块 %d / 有端子的块 %d" (dump |> List.filter (fun e -> e.Kind = "LINE" || e.Kind = "LWPOLYLINE") |> List.length) (dump |> List.filter (fun e -> e.Kind = "INSERT") |> List.length) ports.Count)
            Report.line output "参数表句柄" (string spec.Assign.Length)

            for (name, xp) in ports |> Map.toList |> List.sortBy fst do
                Report.line2 output "端子" name (sprintf "%s　%d 个　%s" xp.Kind xp.Atts.Length (if PidPipe.holdsPipe name xp.Kind then "断管" else "不断管"))

            let termsBefore, looseBefore = terminalState dump ports
            Report.line output "端子贴合 前" (sprintf "%d / %d（未接 %d）" (termsBefore.Length - looseBefore.Length) termsBefore.Length looseBefore.Length)

            // 两种施工方式：
            //   connect（默认）只把差一点点的管端沿轴拉过去，不删不画不换层
            //   replan         整图重画（旧算法），斜段/碎段一起收拾
            let mode = defaultArg (env "XUNITHOST_PID_MODE") "connect"
            Report.line output "方式" mode

            let conn = PidPipe.connect ports spec dump
            Report.line output "补接" (sprintf "%d 处（未接端子 %d → %d）" conn.Changes.Length conn.OpenBefore.Length conn.OpenAfter.Length)

            for ch in conn.Changes do
                match ch with
                | Stretch(h, f, t) ->
                    Report.line2 output "补接" h (sprintf "%s → %s　%.2f" (PidPipe.text f) (PidPipe.text t) (abs (t.X - f.X) + abs (t.Y - f.Y)))
                | _ -> ()

            let plan = PidPipe.planWith ports spec dump

            Report.line output "轴线" (sprintf "横 %d / 竖 %d" (plan.Axes |> List.filter (fun a -> a.Kind = AxisKind.Horizontal) |> List.length) (plan.Axes |> List.filter (fun a -> a.Kind = AxisKind.Vertical) |> List.length))
            Report.line output "旧管段" (string (plan.Changes |> List.filter (function Delete _ -> true | _ -> false) |> List.length))
            Report.line output "新管段" (string plan.Runs.Length)
            Report.line output "挪块" (string (plan.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> List.length))
            Report.line output "端子接上" (sprintf "%d / %d（未接 %d）" (plan.Terminals.Length - plan.OpenTerminals.Length) plan.Terminals.Length plan.OpenTerminals.Length)

            for b, p in plan.OpenTerminals |> List.truncate 20 do
                let nearest =
                    plan.Runs
                    |> List.collect (fun (kind, perp, _, a, b) ->
                        match kind with
                        | AxisKind.Horizontal -> [ pt a perp; pt b perp ]
                        | AxisKind.Vertical -> [ pt perp a; pt perp b ])
                    |> List.map (fun q -> sqrt ((q.X - p.X) ** 2.0 + (q.Y - p.Y) ** 2.0))
                    |> List.sort
                    |> List.tryHead
                    |> Option.defaultValue -1.0

                Report.line2 output "未接端子" b (sprintf "%s　最近管端 %.2f" (PidPipe.text p) nearest)

            for p in plan.FreeEnds |> List.truncate 20 do
                Report.line2 output "悬空端点" "free" (PidPipe.text p)

            for p in plan.Crossings |> List.truncate 10 do
                Report.line2 output "横竖交叉" "cross" (PidPipe.text p)

            for msg in plan.Warnings @ PidPipe.verify plan do
                Report.line2 output "自检" "问题" msg

            Should.equal 0 before.ExitCode
            Should.equal true before.ConsoleDone
            // 整图重画那条才要求重画方案本身自洽；最小改动那条不落这套方案
            if mode = "replan" then Should.equal [] (PidPipe.verify plan)
            Should.equal true (ports.Count > 0)

            match outPath with
            | None ->
                Report.conclusion output "清点完成：源图一个字没改；要给 XUNITHOST_PID_OUT 才落盘"
            | Some out ->
                if String.Equals(Path.GetFullPath dwg, Path.GetFullPath out, StringComparison.OrdinalIgnoreCase) then
                    Assert.Skip("输出路径不能等于源图，请另给 XUNITHOST_PID_OUT")

                let recipeText =
                    if mode = "replan" then
                        PidPipe.recipe spec plan
                    else
                        // 只动管端：图层不重建、实体一个不删
                        PidPipe.recipeOf { spec with Layers = [] } conn.Changes

                let recipePath = Path.Combine(before.Work, "recipe-for-run.txt")
                do! File.WriteAllTextAsync(recipePath, recipeText, Text.Encoding.GetEncoding(936))
                Report.line output "施工单" recipePath

                let! applied = PidApply.applyAsync exe dwg recipeText out
                Report.line output "执行" (sprintf "退出码 %d　跑完 %b" applied.ExitCode applied.ConsoleDone)
                Report.line2 output "控制台" "末尾" applied.ConsoleTail

                Should.equal 0 applied.ExitCode
                Should.equal true applied.ConsoleDone
                Should.equal true (File.Exists out)

                let! after = PidApply.dumpAsync exe out
                let! afterLines = readLines after.Report
                let dumpAfter = PidPipe.parseDump afterLines
                let afterHandles = dumpAfter |> List.map (fun e -> e.Handle) |> Set.ofList
                let survivors = spec.Assign |> List.map fst |> List.filter (fun h -> afterHandles.Contains h)

                let stdLayers = layerPairs |> List.map snd |> Set.ofList

                let newLines =
                    dumpAfter
                    |> List.filter (fun e -> (e.Kind = "LINE" || e.Kind = "LWPOLYLINE") && stdLayers.Contains e.Layer)

                let tilted =
                    newLines
                    |> List.collect (fun e ->
                        e.Verts
                        |> List.pairwise
                        |> List.filter (fun (a, b) -> abs (a.X - b.X) > 1e-6 && abs (a.Y - b.Y) > 1e-6)
                        |> List.map (fun (a, b) -> sprintf "%s %s→%s" e.Handle (PidPipe.text a) (PidPipe.text b)))

                let termsAfter, looseAfter = terminalState dumpAfter ports

                Report.line output "读回管段" (sprintf "%d 条（工艺 %d / 仪表 %d）" newLines.Length (newLines |> List.filter (fun e -> e.Layer = "工艺管道") |> List.length) (newLines |> List.filter (fun e -> e.Layer = "仪表信号线") |> List.length))
                Report.line output "斜段" (if tilted.IsEmpty then "无" else String.Join(" | ", tilted))
                Report.line output "残留旧段" (if survivors.IsEmpty then "无" else String.Join(",", survivors))
                Report.line output "端子贴合 后" (sprintf "%d / %d（未接 %d）" (termsAfter.Length - looseAfter.Length) termsAfter.Length looseAfter.Length)

                // 二次补接：管端已经在端子上，再算一遍不该再有任何动作
                let spec2 =
                    { Assign = newLines |> List.map (fun e -> e.Handle, e.Layer)
                      Blocks = []
                      Layers = []
                      Tol = tol }

                let again = PidPipe.connect ports spec2 dumpAfter

                // 二次规整（整图重画那条才有意义）：新图再算一遍应当完全不动
                let replanAgain = PidPipe.planWith ports spec2 dumpAfter
                let moved2 = replanAgain.Changes |> List.filter (function MoveBlock _ -> true | _ -> false) |> List.length

                Report.line output "二次补接" (sprintf "%d 处（未接端子 %d → %d）" again.Changes.Length again.OpenBefore.Length again.OpenAfter.Length)
                Report.line output "二次规整" (sprintf "%d 段（图上 %d 段，挪块 %d，端子未接 %d）" replanAgain.Runs.Length newLines.Length moved2 replanAgain.OpenTerminals.Length)

                Should.equal [] tilted
                Should.equal 0 again.Changes.Length
                Should.equal true (looseAfter.Length <= looseBefore.Length)

                if mode = "replan" then
                    Should.equal [] survivors
                    Should.equal 0 moved2
                    Should.equal newLines.Length replanAgain.Runs.Length

                Report.conclusion
                    output
                    (sprintf
                        "通过：%s → %s　%s；端子未接 %d→%d，斜段 0，二次补接 0 处"
                        (Path.GetFileName dwg)
                        (Path.GetFileName out)
                        (if mode = "replan" then
                             sprintf "%d 条旧段换成 %d 条直管段" (plan.Changes |> List.filter (function Delete _ -> true | _ -> false) |> List.length) plan.Runs.Length
                         else
                             sprintf "%d 处管端伸缩（删 0 画 0）" conn.Changes.Length)
                        looseBefore.Length
                        looseAfter.Length)
    }
