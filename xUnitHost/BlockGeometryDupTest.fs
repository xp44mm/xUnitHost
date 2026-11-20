/// 块定义几何同源比对 Fact。
///   离线自检：名字不同、属性行、实体顺序、折线反向、块基点平移都不改变签名。
///   真机批量：以 Cuishengli Actuators.dwg 为基准，逐张只读导出其余 DWG 的块几何与属性，
///             输出重复命中、候选块名、属性差异；原件一概不动。
namespace XUnitHost

open System
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type BlockGeometryDupTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``块几何同源 指纹规则离线自检``() : Task = task {
        Report.title output "块几何同源　指纹规则（纯计算，不碰真机）"

        let dump =
            [| "[AcadMgdHost] BLOCK      Alpha|origin=0,0"
               "[AcadMgdHost] E          Alpha|Line|L|0,0|1,0"
               "[AcadMgdHost] E          Alpha|Line|L|2,0|1,0"
               "[AcadMgdHost] E          Alpha|AttributeDefinition|ATTR|TAG1"
               "[AcadMgdHost] BLOCK      Beta 01|origin=0,0"
               "[AcadMgdHost] E          Beta 01|Line|L|1,0|2,0"
               "[AcadMgdHost] E          Beta 01|Line|L|1,0|0,0"
               "[AcadMgdHost] BLOCK      Shifted|origin=10,5"
               "[AcadMgdHost] E          Shifted|Line|L|10,5|11,5"
               "[AcadMgdHost] E          Shifted|Line|L|12,5|11,5"
               "[AcadMgdHost] BLOCK      Polyline A|origin=0,0"
               "[AcadMgdHost] E          Polyline A|Polyline|PL|0,0;1,0;1,1"
               "[AcadMgdHost] BLOCK      Polyline B|origin=0,0"
               "[AcadMgdHost] E          Polyline B|Polyline|PL|1,1;1,0;0,0"
               "[AcadMgdHost] BLOCK      Circle|origin=0,0"
               "[AcadMgdHost] E          Circle|Circle|C|0,0|r=1"
               "[AcadMgdHost] BLOCK      Rotated 2x|origin=0,0"
               "[AcadMgdHost] E          Rotated 2x|Line|L|0,0|0,-2"
               "[AcadMgdHost] E          Rotated 2x|Line|L|0,-2|0,-4" |]

        let attrs =
            [| "[AcadMgdHost] ATTR      Alpha|1|TAG1" |]

        let blocks = BlockGeometryDup.parse "sample.dwg" dump attrs
        let alpha = blocks |> List.find (fun b -> b.Name = "Alpha")
        let beta = blocks |> List.find (fun b -> b.Name = "Beta 01")
        let shifted = blocks |> List.find (fun b -> b.Name = "Shifted")
        let pa = blocks |> List.find (fun b -> b.Name = "Polyline A")
        let pb = blocks |> List.find (fun b -> b.Name = "Polyline B")
        let circle = blocks |> List.find (fun b -> b.Name = "Circle")
        let rotated = blocks |> List.find (fun b -> b.Name = "Rotated 2x")

        let sa, paParts = BlockGeometryDup.signature true alpha
        let sb, _ = BlockGeometryDup.signature true beta
        let ss, _ = BlockGeometryDup.signature true shifted
        let spa, _ = BlockGeometryDup.signature true pa
        let spb, _ = BlockGeometryDup.signature true pb
        let sc, _ = BlockGeometryDup.signature true circle
        let saShape, _ = BlockGeometryDup.shapeSignature alpha
        let srShape, _ = BlockGeometryDup.shapeSignature rotated

        Report.line output "解析块数" (string blocks.Length)
        Report.line2 output "Alpha" "实体/属性" (sprintf "%d/%d" alpha.Entities.Length alpha.AttrCount)
        Report.line2 output "Alpha" "签名" sa
        Report.line2 output "Beta 01" "签名" sb
        Report.line2 output "Shifted" "签名" ss
        Report.line2 output "折线A/B" "签名" (sprintf "%s/%s" spa spb)
        Report.line2 output "Circle" "签名" sc
        Report.line2 output "Alpha/旋转2倍" "同源签名" (sprintf "%s/%s" saShape srShape)

        for p in paParts do
            Report.line2 output "规整实体" "" p

        Should.equal 7 blocks.Length
        Should.equal 1 alpha.AttrCount
        Should.equal 2 alpha.Entities.Length
        Should.equal sa sb
        Should.equal sa ss
        Should.equal spa spb
        Should.equal true (sa <> sc)
        Should.equal true (saShape = srShape)
        Report.conclusion output "通过：改名/属性/顺序/折线反向/基点平移不改变几何指纹；旋转等比缩放仍同源；几何不同则不同"
    }

    [<GuardedFact>]
    member this.``执行机构图 五图批量几何同源重复清点``() : Task = task {
        Report.title output "执行机构库图　跨图块几何同源重复清点（原件只读）"

        let baseFile =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null
            | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli Actuators.dwg"
            | v -> v.Trim([| '"' |])

        let dir = Path.GetDirectoryName baseFile
        let exe = XhXdataRunner.consolePath ()
        let plugin = XhXdataRunner.pluginPath ()

        Report.line output "基准图" baseFile
        Report.line output "目录" dir
        Report.line output "控制台" exe
        Report.line output "插件" plugin

        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists plugin) then Assert.Skip("找不到 AcadMgdHost.dll：" + plugin)
        if not (File.Exists baseFile) then Assert.Skip("找不到基准图：" + baseFile)

        let files =
            Directory.GetFiles(dir, "*.dwg")
            |> Array.filter (fun f -> not (Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal)))
            |> Array.sort

        let all = ResizeArray<BlockGeometryDup.Block>()
        let bad = ResizeArray<string>()

        for file in files do
            let name = Path.GetFileName file
            let! dump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") file
            let! attrs = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") file

            let dumpErr =
                dump.Lines
                |> Array.filter (fun l -> l.Contains "ERR " || l.Contains "ERR\n")
                |> Array.tryFind (fun _ -> true)

            let attrErr =
                attrs.Lines
                |> Array.filter (fun l -> l.Contains "ERR ")
                |> Array.tryFind (fun _ -> true)

            let ok = not dump.TimedOut && dump.ExitCode = 0 && dump.ConsoleDone && dumpErr.IsNone
                     && not attrs.TimedOut && attrs.ExitCode = 0 && attrs.ConsoleDone && attrErr.IsNone

            if not ok then
                bad.Add name
                Report.line2 output name "状态" "导出失败，未纳入比对"
                Report.line2 output name "几何日志" dump.Log
                Report.line2 output name "属性日志" attrs.Log
            else
                let blocks = BlockGeometryDup.parse file dump.Lines attrs.Lines
                all.AddRange blocks
                let attrBlocks = blocks |> List.filter (fun b -> b.AttrCount > 0) |> List.length
                Report.line2 output name "块/带属性块/实体行"
                    (sprintf "%d/%d/%d" blocks.Length attrBlocks (dump.Lines |> Array.filter (fun l -> l.Contains "] E ") |> Array.length))

        let baseBlocks =
            all
            |> Seq.filter (fun b -> String.Equals(b.File, baseFile, StringComparison.OrdinalIgnoreCase))
            |> Seq.sortBy (fun b -> b.Name)
            |> List.ofSeq

        let hits = BlockGeometryDup.hits baseBlocks (List.ofSeq all)
        let crossHits = hits |> List.filter (fun h -> not (String.Equals(h.Base.File, h.Other.File, StringComparison.OrdinalIgnoreCase)))

        Report.line output "图纸数" (string files.Length)
        Report.line output "总块数" (string all.Count)
        Report.line output "基准块数" (string baseBlocks.Length)
        Report.line output "命中合计/跨图" (sprintf "%d/%d" hits.Length crossHits.Length)

        for b in baseBlocks do
            let sigText, _ = BlockGeometryDup.signature true b
            let mine = hits |> List.filter (fun h -> Object.ReferenceEquals(h.Base, b))

            Report.line2 output b.Name "实体/属性/签名"
                (sprintf "%d/%d/%s" b.Entities.Length b.AttrCount sigText)

            if mine.IsEmpty then
                Report.line2 output b.Name "重复" "无"
            else
                for h in mine do
                    Report.line2 output b.Name "重复"
                        (sprintf "%s｜%s｜%s｜实体%d｜属性%d｜tags=%s"
                            (Path.GetFileName h.Other.File)
                            h.Other.Name
                            h.Mode
                            h.Other.Entities.Length
                            h.Other.AttrCount
                            (if h.Other.AttrTags = "" then "—" else h.Other.AttrTags))

        // 报告落盘：UTF-8 BOM + CRLF，末尾 CRLF。
        let reportDir = Path.Combine(Path.GetTempPath(), "xUnitHost-block-dup")
        Directory.CreateDirectory reportDir |> ignore
        let reportPath = Path.Combine(reportDir, "Actuator-Block-Geometry-Dup.txt")

        let report =
            [ "■ 执行机构库图 块几何同源重复清点（原件只读）"
              "--------------------------------------------------------------------"
              sprintf "基准图|%s" baseFile
              sprintf "目录|%s" dir
              sprintf "图纸数|%d" files.Length
              sprintf "总块数|%d" all.Count
              sprintf "基准块数|%d" baseBlocks.Length
              sprintf "命中合计|%d" hits.Length
              sprintf "跨图命中|%d" crossHits.Length
              ""
              "■ 基准块"
              "--------------------------------------------------------------------" ]
            @ (baseBlocks
                |> List.collect (fun b ->
                    let sigText, _ = BlockGeometryDup.signature true b
                    let mine = hits |> List.filter (fun h -> Object.ReferenceEquals(h.Base, b))

                    [ sprintf "%s|实体=%d|属性=%d|签名=%s" b.Name b.Entities.Length b.AttrCount sigText ]
                    @ (if mine.IsEmpty then [ sprintf "  └ 重复|无" ]
                       else
                           mine
                           |> List.map (fun h ->
                               sprintf
                                   "  └ 重复|%s|%s|%s|实体%d|属性%d|tags=%s"
                                   (Path.GetFileName h.Other.File)
                                   h.Other.Name
                                   h.Mode
                                   h.Other.Entities.Length
                                   h.Other.AttrCount
                                   (if h.Other.AttrTags = "" then "—" else h.Other.AttrTags)))))
            @ [ ""
                "■ 图块清单"
                "--------------------------------------------------------------------" ]
            @ (all
                |> Seq.sortBy (fun b -> (Path.GetFileName b.File, b.Name))
                |> Seq.map (fun b ->
                    let sigText, _ = BlockGeometryDup.signature true b
                    sprintf "%s|%s|实体=%d|属性=%d|签名=%s" (Path.GetFileName b.File) b.Name b.Entities.Length b.AttrCount sigText)
                |> List.ofSeq)

        File.WriteAllText(reportPath, String.concat "\r\n" report + "\r\n", UTF8Encoding(true))
        Report.line output "报告文件" reportPath

        Should.equal 0 bad.Count
        Should.equal true (baseBlocks.Length > 0)
        Report.conclusion
            output
            (sprintf
                "通过：%d 图 / %d 块，基准图 %d 块，几何同源命中 %d（跨图 %d），报告在 %s"
                files.Length
                all.Count
                baseBlocks.Length
                hits.Length
                crossHits.Length
                reportPath)
    }

    [<GuardedFact>]
    member this.``执行机构库与PID 跨图几何同源重复清点``() : Task = task {
        Report.title output "执行机构库 × PID　跨图块几何同源重复清点（两图原件只读）"

        let pid =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null
            | "" -> @"C:\崔胜利\群有\京城环保\高安屯PID-四图合并.dwg"
            | v -> v.Trim([| '"' |])

        let lib =
            match Environment.GetEnvironmentVariable "XH_ACT_BASE" with
            | null
            | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli Actuators.dwg"
            | v -> v.Trim([| '"' |])

        let exe = XhXdataRunner.consolePath ()
        let plugin = XhXdataRunner.pluginPath ()

        Report.line output "执行机构库" lib
        Report.line output "PID" pid

        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists plugin) then Assert.Skip("找不到 AcadMgdHost.dll：" + plugin)
        if not (File.Exists lib) then Assert.Skip("找不到执行机构库：" + lib)
        if not (File.Exists pid) then Assert.Skip("找不到 PID：" + pid)

        let! baseDump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") lib
        let! baseAttrs = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") lib
        let! pidDump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") pid
        let! pidAttrs = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") pid

        let bad (r: XhXdataRunner.Result) =
            r.TimedOut
            || r.ExitCode <> 0
            || not r.ConsoleDone
            || (r.Lines |> Array.exists (fun l -> l.Contains "ERR "))

        let ok = not (bad baseDump) && not (bad baseAttrs) && not (bad pidDump) && not (bad pidAttrs)

        if not ok then
            Report.line2 output "导出" "状态" "失败"
            Report.line output "库几何日志" baseDump.Log
            Report.line output "PID几何日志" pidDump.Log

        Should.equal true ok

        let baseBlocks = BlockGeometryDup.parse lib baseDump.Lines baseAttrs.Lines
        let pidBlocks = BlockGeometryDup.parse pid pidDump.Lines pidAttrs.Lines
        let all = baseBlocks @ pidBlocks
        let sigOf (b: BlockGeometryDup.Block) = BlockGeometryDup.signature true b
        let hits = BlockGeometryDup.hits baseBlocks all

        // 每个库块的最近候选：逐位相同部件数，用于判断「同一符号但被改过」。
        let nearest (b: BlockGeometryDup.Block) =
            let _, pa = sigOf b

            pidBlocks
            |> List.map (fun o ->
                let _, pb = sigOf o
                o, BlockGeometryDup.commonCount pa pb, pa.Length, pb.Length)
            |> List.filter (fun (_, common, _, _) -> common > 0)
            |> List.sortByDescending (fun (_, common, _, _) -> common)

        Report.line output "库块数/PID块数" (sprintf "%d/%d" baseBlocks.Length pidBlocks.Length)
        Report.line output "命中合计" (string hits.Length)

        for h in hits do
            Report.line2 output h.Base.Name "命中"
                (sprintf "%s｜%s｜实体%d｜属性%d" h.Other.Name h.Mode h.Other.Entities.Length h.Other.AttrCount)

        // 报告落盘：UTF-8 BOM + CRLF，末尾 CRLF。
        let reportDir = Path.Combine(Path.GetTempPath(), "xUnitHost-block-dup")
        Directory.CreateDirectory reportDir |> ignore
        let reportPath = Path.Combine(reportDir, "Actuator-vs-PID-Block-Dup.txt")

        let byMode mode = hits |> List.filter (fun h -> h.Mode = mode)

        let report =
            [ "■ 执行机构库 × PID 块几何同源重复清点（两图原件只读）"
              "--------------------------------------------------------------------"
              sprintf "执行机构库|%s" lib
              sprintf "PID|%s" pid
              sprintf "库块数|%d" baseBlocks.Length
              sprintf "PID块数|%d" pidBlocks.Length
              sprintf "命中合计|%d" hits.Length
              sprintf "  严格|%d" (byMode "严格").Length
              sprintf "  忽略嵌套块名|%d" (byMode "忽略嵌套块名").Length
              sprintf "  同源变换|%d" (byMode "同源变换").Length
              ""
              "判定口径"
              "  严格      ＝ 归一化后实体逐项一致（含嵌套块名），忽略块名/属性/顺序/基点"
              "  忽略嵌套块名 ＝ 仅嵌套 INSERT 的块名不同，其余一致"
              "  同源变换   ＝ 平移/旋转/镜像/等比缩放后一致"
              "  最相似候选 ＝ 逐位相同部件数最多的 PID 块（未命中时供人工判断）"
              ""
              "■ 逐个库块"
              "--------------------------------------------------------------------" ]
            @ (baseBlocks
               |> List.collect (fun b ->
                   let _, parts = sigOf b
                   let mine = hits |> List.filter (fun h -> Object.ReferenceEquals(h.Base, b))

                   [ sprintf "%s｜实体=%d｜属性=%d｜tags=%s" b.Name parts.Length b.AttrCount (if b.AttrTags = "" then "—" else b.AttrTags) ]
                   @ (if not mine.IsEmpty then
                          mine
                          |> List.map (fun h ->
                              sprintf
                                  "  ├ 命中｜%s｜%s｜实体=%d｜属性=%d｜tags=%s"
                                  h.Other.Name
                                  h.Mode
                                  h.Other.Entities.Length
                                  h.Other.AttrCount
                                  (if h.Other.AttrTags = "" then "—" else h.Other.AttrTags))
                      else
                          let near = nearest b |> List.truncate 3

                          if near.IsEmpty then
                              [ "  └ 命中｜无（PID 中无逐位相同的部件）" ]
                          else
                              near
                              |> List.map (fun (o, common, na, nb) ->
                                  sprintf
                                      "  └ 最相似｜%s｜逐位相同=%d/%d(%.0f%%)｜实体=%d/%d｜属性=%d"
                                      o.Name
                                      common
                                      na
                                      (if na = 0 then 0.0 else 100.0 * float common / float na)
                                      na
                                      nb
                                      o.AttrCount))))
            @ [ ""
                "■ 所有命中（库块 → PID 块）"
                "--------------------------------------------------------------------" ]
            @ (if hits.IsEmpty then
                   [ "无" ]
               else
                   hits
                   |> List.map (fun h ->
                       sprintf "%s → %s｜%s｜实体=%d→%d｜属性=%d→%d"
                           h.Base.Name
                           h.Other.Name
                           h.Mode
                           h.Base.Entities.Length
                           h.Other.Entities.Length
                           h.Base.AttrCount
                           h.Other.AttrCount))

        File.WriteAllText(reportPath, String.concat "\r\n" report + "\r\n", UTF8Encoding(true))
        Report.line output "报告文件" reportPath

        Should.equal true (baseBlocks.Length > 0)
        Report.conclusion
            output
            (sprintf
                "通过：库 %d 块 / PID %d 块，几何同源命中 %d（严格 %d / 忽略嵌套块名 %d / 同源变换 %d），报告在 %s"
                baseBlocks.Length
                pidBlocks.Length
                hits.Length
                (byMode "严格").Length
                (byMode "忽略嵌套块名").Length
                (byMode "同源变换").Length
                reportPath)
    }

    [<GuardedFact>]
    member this.``单图内部 块几何同源重复清点``() : Task = task {
        Report.title output "单图内部　块几何同源重复清点（原件只读）"

        let dwg =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null
            | "" -> @"C:\崔胜利\群有\京城环保\高安屯PID-四图合并.dwg"
            | v -> v.Trim([| '"' |])

        let exe = XhXdataRunner.consolePath ()
        let plugin = XhXdataRunner.pluginPath ()

        Report.line output "图纸" dwg
        Report.line output "控制台" exe

        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists plugin) then Assert.Skip("找不到 AcadMgdHost.dll：" + plugin)
        if not (File.Exists dwg) then Assert.Skip("找不到图纸：" + dwg)

        let! dump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") dwg
        let! attrs = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") dwg

        let dumpErr = dump.Lines |> Array.filter (fun l -> l.Contains "ERR ") |> Array.tryFind (fun _ -> true)

        let attrErr = attrs.Lines |> Array.filter (fun l -> l.Contains "ERR ") |> Array.tryFind (fun _ -> true)

        let ok =
            not dump.TimedOut && dump.ExitCode = 0 && dump.ConsoleDone && dumpErr.IsNone
            && not attrs.TimedOut && attrs.ExitCode = 0 && attrs.ConsoleDone && attrErr.IsNone

        if not ok then
            Report.line2 output "导出" "状态" "失败"
            Report.line output "几何日志" dump.Log
            Report.line output "属性日志" attrs.Log

        Should.equal true ok

        let blocks = BlockGeometryDup.parse dwg dump.Lines attrs.Lines
        let sigOf (b: BlockGeometryDup.Block) = BlockGeometryDup.signature true b
        let shpOf (b: BlockGeometryDup.Block) = BlockGeometryDup.shapeSignature b

        let geo =
            blocks
            |> List.filter (fun b ->
                let _, parts = sigOf b
                not parts.IsEmpty)

        let blank =
            blocks
            |> List.filter (fun b ->
                let _, parts = sigOf b
                parts.IsEmpty)

        // 同源变换指纹相同即归为一组；组内再区分严格 / 忽略嵌套块名 / 同源变换。
        let groups =
            geo
            |> List.groupBy (fun b -> fst (shpOf b))
            |> List.filter (fun (key, xs) -> key <> "" && xs.Length > 1)
            |> List.sortBy (fun (_, xs) -> xs |> List.map (fun b -> b.Name) |> List.min)

        let modeOf (a: BlockGeometryDup.Block) (b: BlockGeometryDup.Block) =
            let sa, _ = sigOf a
            let sb, _ = sigOf b

            if sa = sb then
                "严格"
            else
                let la, _ = BlockGeometryDup.signature false a
                let lb, _ = BlockGeometryDup.signature false b
                if la = lb then "忽略嵌套块名" else "同源变换"

        // 同结构 / 包含：不判为重复，但把「同一符号的改版」挑出来供人工确认。
        let arr = List.toArray geo
        let structOf (b: BlockGeometryDup.Block) = sigOf b |> snd |> BlockGeometryDup.structureKey

        let sameStruct = ResizeArray<BlockGeometryDup.Block * BlockGeometryDup.Block * int>()
        let contained = ResizeArray<BlockGeometryDup.Block * BlockGeometryDup.Block * int>()

        for i in 0 .. arr.Length - 1 do
            for j in i + 1 .. arr.Length - 1 do
                let a = arr.[i]
                let b = arr.[j]
                let pa = sigOf a |> snd
                let pb = sigOf b |> snd
                let common = BlockGeometryDup.commonCount pa pb

                if fst (shpOf a) <> fst (shpOf b) then
                    if structOf a = structOf b then
                        sameStruct.Add(a, b, common)
                    else
                        let small, big, cs, ls =
                            if pa.Length <= pb.Length then a, b, pa, pb else b, a, pb, pa

                        if cs.Length >= 3
                           && ls.Length <= cs.Length * 2
                           && BlockGeometryDup.contains cs ls then
                            contained.Add(small, big, common)

        let pairCount = groups |> List.sumBy (fun (_, xs) -> xs.Length * (xs.Length - 1) / 2)

        Report.line output "块总数/有几何/空块" (sprintf "%d/%d/%d" blocks.Length geo.Length blank.Length)
        Report.line output "同源组数/组内对数" (sprintf "%d/%d" groups.Length pairCount)
        Report.line output "同结构对/包含对" (sprintf "%d/%d" sameStruct.Count contained.Count)

        for (_, xs) in groups do
            Report.line2 output (xs |> List.map (fun b -> b.Name) |> String.concat " ／ ") "同源" "组"

        for b in blank do
            Report.line2 output b.Name "空块" "无几何实体"

        // 报告落盘：UTF-8 BOM + CRLF，末尾 CRLF。
        let reportDir = Path.Combine(Path.GetTempPath(), "xUnitHost-block-dup")
        Directory.CreateDirectory reportDir |> ignore
        let reportPath = Path.Combine(reportDir, "Gaoantun-4in1-Block-Dup.txt")

        let descOf (b: BlockGeometryDup.Block) =
            let sigText, parts = sigOf b
            let shape, _ = shpOf b

            sprintf "%s｜实体=%d｜属性=%d｜签名=%s｜同源签名=%s" b.Name parts.Length b.AttrCount sigText shape

        let groupLines =
            groups
            |> List.mapi (fun idx (_, xs) ->
                let ordered = xs |> List.sortBy (fun b -> b.Name)

                [ sprintf "组%d｜成员=%d｜实体数=%s"
                      (idx + 1)
                      ordered.Length
                      (ordered |> List.map (fun b -> string (sigOf b |> snd).Length) |> String.concat "/") ]
                @ (ordered
                   |> List.map (fun b ->
                       sprintf
                           "  ├ %s｜实体=%d｜属性=%d｜tags=%s｜签名=%s"
                           b.Name
                           (sigOf b |> snd).Length
                           b.AttrCount
                           (if b.AttrTags = "" then "—" else b.AttrTags)
                           (sigOf b |> fst)))
                @ [ "  └ 组内口径｜"
                    + (xs
                       |> List.mapi (fun i a -> xs |> List.skip (i + 1) |> List.map (fun b -> sprintf "%s↔%s=%s" a.Name b.Name (modeOf a b)))
                       |> List.concat
                       |> String.concat "；") ])
                |> List.concat

        let report =
            [ "■ 单图内部 块几何同源重复清点（原件只读）"
              "--------------------------------------------------------------------"
              sprintf "图纸|%s" dwg
              sprintf "块总数|%d" blocks.Length
              sprintf "有几何|%d" geo.Length
              sprintf "空块|%d" blank.Length
              sprintf "同源组数|%d" groups.Length
              sprintf "组内对数|%d" pairCount
              sprintf "同结构对|%d" sameStruct.Count
              sprintf "包含对|%d" contained.Count
              ""
              "判定口径"
              "  严格      ＝ 归一化后实体逐项一致（含嵌套块名），忽略块名/属性/顺序/基点"
              "  忽略嵌套块名 ＝ 仅嵌套 INSERT 的块名不同，其余一致"
              "  同源变换   ＝ 平移/旋转/镜像/等比缩放后一致"
              "  同结构     ＝ 部件类型与数量一致但坐标不同（同一符号的改版，不计重复）"
              "  包含       ＝ 某块的全部部件在另一块中逐位相同（多为套用基底图元）"
              ""
              "■ 几何同源分组"
              "--------------------------------------------------------------------" ]
            @ groupLines
            @ [ ""
                "■ 同结构不同几何（部件类型/数量一致，坐标不同；按逐位相同比例降序）"
                "--------------------------------------------------------------------" ]
            @ (if sameStruct.Count = 0 then
                   [ "无" ]
               else
                   [ for (a, b, common) in sameStruct |> Seq.sortByDescending (fun (_, _, c) -> c) do
                       let na = (sigOf a |> snd).Length
                       let nb = (sigOf b |> snd).Length
                       let small = min na nb
                       sprintf
                           "%s｜%s｜逐位相同=%d/%d(%.0f%%)｜实体=%d/%d｜属性=%d/%d｜结构=%s"
                           a.Name
                           b.Name
                           common
                           small
                           (if small = 0 then 0.0 else 100.0 * float common / float small)
                           na
                           nb
                           a.AttrCount
                           b.AttrCount
                           (structOf a) ])
            @ [ ""
                "■ 包含关系（小块的部件在大块中逐位相同；大块多出部件）"
                "--------------------------------------------------------------------" ]
            @ (if contained.Count = 0 then
                   [ "无" ]
               else
                   [ for (small, big, common) in contained do
                       sprintf
                           "%s ⊂ %s｜相同=%d/%d｜实体=%d/%d｜属性=%d/%d"
                           small.Name
                           big.Name
                           common
                           (sigOf small |> snd).Length
                           (sigOf small |> snd).Length
                           (sigOf big |> snd).Length
                           small.AttrCount
                           big.AttrCount ])
            @ [ ""
                "■ 空块（无几何实体，不参与比对）"
                "--------------------------------------------------------------------" ]
            @ (if blank.IsEmpty then [ "无" ] else blank |> List.map (fun b -> sprintf "%s｜属性=%d" b.Name b.AttrCount))
            @ [ ""
                "■ 全部块清单"
                "--------------------------------------------------------------------" ]
            @ (geo |> List.map descOf)

        File.WriteAllText(reportPath, String.concat "\r\n" report + "\r\n", UTF8Encoding(true))
        Report.line output "报告文件" reportPath

        Should.equal true (blocks.Length > 0)
        Should.equal true (groups.Length >= 0)
        Report.conclusion
            output
            (sprintf
                "通过：%d 块（有几何 %d / 空 %d），同源组 %d 组、组内 %d 对；同结构 %d 对、包含 %d 对；报告在 %s"
                blocks.Length
                geo.Length
                blank.Length
                groups.Length
                pairCount
                sameStruct.Count
                contained.Count
                reportPath)
    }
