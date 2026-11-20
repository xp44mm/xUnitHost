/// 高安屯四图合并件：把 32 个标准块的**定义实体 + PID_PORTS Xdata**从库图替换进来。
/// 原件只读 → %TEMP% 副本上执行 → 源图 Xdata 预检 / 几何逐块比对 / 目标块名集合不变 →
/// XH_XD_VERIFY 独立重开核对 →（XH_BLK_COMMIT=1 才）备份原件并拷回 → 再独立复核。
/// 全程走 accoreconsole + acadmgd，不碰用户开着的 acad。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type XhBlockSwapTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``块替换清单 三十二映射唯一且规则齐全``() : Task =
        task {
            Report.title output "块替换清单　32 条目标映射 / 源块规则 / 同名去重"

            let targets = PidBlockSwap.mappings |> List.map (fun m -> m.Target)
            let uniq = targets |> Set.ofList

            let rules =
                PidBlockSwap.mappings
                |> List.choose (fun m ->
                    match PidPorts.all |> Map.tryFind m.File |> Option.bind (Map.tryFind m.Source) with
                    | Some _ -> None
                    | None -> Some(sprintf "%s|%s|%s" m.Target m.File m.Source))

            let expected = PidBlockSwap.expectedXdata ()
            let recipe = PidBlockSwap.replaceRecipe @"C:\Application Data\AutoCAD\Cuishengli PnID"

            Report.line output "映射数" (string targets.Length)
            Report.line output "唯一目标" (string uniq.Count)
            Report.line output "缺规则" (if rules.IsEmpty then "0" else String.concat "、" rules)
            Report.line output "Xdata 行数" (string (expected.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries).Length))
            Report.line output "recipe 行数" (string (recipe.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries).Length))

            Should.equal 32 targets.Length
            Should.equal 32 uniq.Count
            Should.equal 0 rules.Length
            Should.equal 32 (expected.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries).Length)
            Report.conclusion output "通过：32 条目标块映射唯一，5 份库图的 PidPorts 规则全部对得上"
        }

    [<GuardedFact>]
    member this.``执行机构四块 按库同步并改名清属性``() : Task =
        task {
            Report.title output "执行机构四块　按库同步（换定义 / 删 HOST 属性 / 改名 / 落盘复核）"

            let exe = XhXdataRunner.consolePath ()

            let dir =
                match Environment.GetEnvironmentVariable "XUNITHOST_SWAP_DIR" with
                | null | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID"
                | v -> v.Trim([| '"' |])

            let target =
                match Environment.GetEnvironmentVariable "XUNITHOST_SWAP_DWG" with
                | null
                | "" -> @"C:\崔胜利\群有\京城环保\高安屯PID-四图合并.dwg"
                | v -> v.Trim([| '"' |])

            let commit = Environment.GetEnvironmentVariable "XH_BLK_COMMIT" = "1"
            let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"

            let sync = PidBlockSwap.actuatorSync
            let n = sync.Length
            let oldNames = sync |> List.map (fun m -> m.Target) |> String.concat "|"
            let newNames = sync |> List.map PidBlockSwap.effectiveName |> String.concat "|"

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists target) then Assert.Skip("找不到目标图：" + target)

            let mtime = (FileInfo target).LastWriteTimeUtc
            let size = (FileInfo target).Length
            Report.line output "模式" (if commit then "COMMIT（备份 + 拷回）" else "预演（只写副本）")
            Report.line output "目标" (sprintf "%s｜%d 字节" target size)
            Report.line output "同步块" oldNames
            Report.line output "改后名" newNames

            // 改前基线：块名集合、属性定义
            let! beforeDump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") target
            let! beforeAttr = XhXdataRunner.runAsync (XhXdataRunner.AttrDump oldNames) target
            let beforeNames = PidBlockSwap.dumpBlockNames beforeDump.Lines

            let beforeAttrs =
                beforeAttr.Lines
                |> Array.filter (fun l -> l.Contains " ATTR ")

            Report.line output "改前块数/带属性块" (sprintf "%d/%d" beforeNames.Length beforeAttrs.Length)

            for l in beforeAttrs do
                Report.line output "改前属性" (l.Substring(l.LastIndexOf(" ATTR ") + 6))

            // 1) 副本替换（换定义 + 写 PID_PORTS + 改名）
            let recipe = PidBlockSwap.actuatorSyncRecipe dir
            let! swapped = XhXdataRunner.runAsync (XhXdataRunner.Swap recipe) target
            let oks = swapped.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] OK ")

            let fails =
                swapped.Lines
                |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] FAIL " || l.StartsWith "[AcadMgdHost] ERR ")

            Report.line output "替换副本" swapped.Copy
            Report.line output "替换 OK/FAIL" (sprintf "%d/%d" oks.Length fails.Length)

            for l in fails do
                Report.line output "替换失败" (l.Replace("[AcadMgdHost] ", ""))

            // 2) 副本 Xdata 独立重开核验
            let expected = PidBlockSwap.expectedActuatorSyncXdata ()
            let! verified = XhXdataRunner.runAsync (XhXdataRunner.Verify expected) swapped.Copy
            let vOKs = verified.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/OK ")

            let vFails =
                verified.Lines
                |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")

            Report.line output "重开 Xdata OK/FAIL" (sprintf "%d/%d" vOKs.Length vFails.Length)

            for l in vFails do
                Report.line output "Xdata 失败" (l.Replace("[AcadMgdHost] ", ""))

            // 3) 属性定义应清零（库块无 ATTDEF）
            let! afterAttr = XhXdataRunner.runAsync (XhXdataRunner.AttrDump newNames) swapped.Copy

            let afterAttrs =
                afterAttr.Lines
                |> Array.filter (fun l -> l.Contains " ATTR ")

            Report.line output "改后带属性块" (string afterAttrs.Length)

            for l in afterAttrs do
                Report.line output "残留属性" (l.Substring(l.LastIndexOf(" ATTR ") + 6))

            // 4) 块名集合：只应发生 Diaphragm → Diaphragm Actuator
            let! afterDump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") swapped.Copy
            let afterNames = PidBlockSwap.dumpBlockNames afterDump.Lines

            let added = afterNames |> Array.except beforeNames
            let removed = beforeNames |> Array.except afterNames
            let addedClean = added |> Array.map (fun s -> s.Trim()) |> Array.filter (fun s -> s <> "")
            let removedClean = removed |> Array.map (fun s -> s.Trim()) |> Array.filter (fun s -> s <> "")

            Report.line output "块数 改前/改后" (sprintf "%d/%d" beforeNames.Length afterNames.Length)
            Report.line output "新增名" (if addedClean.Length = 0 then "无" else String.concat "、" addedClean)
            Report.line output "消失名" (if removedClean.Length = 0 then "无" else String.concat "、" removedClean)

            // 5) 几何：副本内最终块 vs 库源块
            let! libDump =
                XhXdataRunner.runAsync
                    (XhXdataRunner.Dump(sync |> List.map (fun m -> m.Source) |> String.concat "|"))
                    (Path.Combine(dir, "Cuishengli Actuators.dwg"))

            let! dstDump = XhXdataRunner.runAsync (XhXdataRunner.Dump newNames) swapped.Copy
            let libRows = PidBlockSwap.dumpRows libDump.Lines
            let dstRows = PidBlockSwap.dumpRows dstDump.Lines
            let mutable geomBad = 0

            for m in sync do
                let want =
                    libRows
                    |> Array.tryPick (fun (b, rows) -> if b = m.Source then Some rows else None)
                    |> Option.defaultValue [||]

                let got =
                    dstRows
                    |> Array.tryPick (fun (b, rows) -> if b = PidBlockSwap.effectiveName m then Some rows else None)
                    |> Option.defaultValue [||]

                if want <> got then
                    geomBad <- geomBad + 1
                    Report.line2 output "几何不符" (PidBlockSwap.effectiveName m) (sprintf "库 %d / 目标 %d 行" want.Length got.Length)

            Report.line output "几何比对" (sprintf "%d 块，不符 %d" n geomBad)

            Report.line2 output "诊断 替换" "退出码/跑完/超时"
                (sprintf "%d/%b/%b" swapped.ExitCode swapped.ConsoleDone swapped.TimedOut)

            Report.line2 output "诊断 核验" "退出码/跑完/超时"
                (sprintf "%d/%b/%b" verified.ExitCode verified.ConsoleDone verified.TimedOut)

            Report.line2 output "诊断 命名" "增/删" (sprintf "%s/%s" addedClean.[0] removedClean.[0])

            let allGood =
                not swapped.TimedOut
                && swapped.ExitCode = 0
                && swapped.ConsoleDone
                && oks.Length = n
                && fails.Length = 0
                && not verified.TimedOut
                && verified.ExitCode = 0
                && verified.ConsoleDone
                && vOKs.Length = n
                && vFails.Length = 0
                && afterAttrs.Length = 0
                && geomBad = 0
                && beforeNames.Length = afterNames.Length
                && addedClean.Length = 1
                && removedClean.Length = 1
                && removedClean.[0] = "Diaphragm"
                && addedClean.[0] = "Diaphragm Actuator"

            if not allGood then
                Report.line output "状态" "核验不过，原件不动"
            else
                Report.line output "状态" "核验通过"

                if commit then
                    let now = FileInfo target

                    if now.LastWriteTimeUtc <> mtime || now.Length <> size then
                        failwithf "原件在执行期间变动，拒绝拷回：%s" target

                    let backup = target.Replace(".dwg", "-bak" + stamp + ".dwg")
                    File.Copy(target, backup, true)
                    File.Copy(swapped.Copy, target, true)
                    Report.line output "备份" (sprintf "%s｜%d 字节" backup (FileInfo backup).Length)
                    Report.line output "落盘" (sprintf "%s｜%d 字节" target (FileInfo target).Length)

                    let! finalVerify = XhXdataRunner.runAsync (XhXdataRunner.Verify expected) target
                    let! finalAttr = XhXdataRunner.runAsync (XhXdataRunner.AttrDump newNames) target
                    let! finalDump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") target
                    let fOKs = finalVerify.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/OK ")

                    let fBad =
                        finalVerify.Lines
                        |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")

                    let fAttr = finalAttr.Lines |> Array.filter (fun l -> l.Contains " ATTR ")
                    let fNames = PidBlockSwap.dumpBlockNames finalDump.Lines

                    Report.line output "落盘复核 Xdata OK/FAIL" (sprintf "%d/%d" fOKs.Length fBad.Length)
                    Report.line output "落盘复核 属性块/块数" (sprintf "%d/%d" fAttr.Length fNames.Length)
                    Should.equal n fOKs.Length
                    Should.equal 0 fBad.Length
                    Should.equal 0 fAttr.Length
                    Should.equal true (fNames = afterNames)
                else
                    Report.line output "预演副本" (swapped.Copy + "（设 XH_BLK_COMMIT=1 才落盘）")

            Should.equal n oks.Length
            Should.equal 0 fails.Length
            Should.equal n vOKs.Length
            Should.equal 0 vFails.Length
            Should.equal 0 afterAttrs.Length
            Should.equal 0 geomBad

            Report.conclusion
                output
                (sprintf
                    "%s：%d 块按库同步 + Diaphragm 改名 + HOST 属性清除，Xdata/几何/块名/属性四验全过"
                    (if commit then "COMMIT" else "预演")
                    n)
        }

    [<GuardedFact>]
    member this.``四图合并件 替换标准块并核验Xdata``() : Task =
        task {
            Report.title output "四图合并件　32 块替换：源图预检 → 副本替换 → 几何/Xdata 核验 → 备份落盘"

            let exe = XhXdataRunner.consolePath ()
            let dir =
                match Environment.GetEnvironmentVariable "XUNITHOST_SWAP_DIR" with
                | null | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID"
                | v -> v.Trim([| '"' |])

            let target =
                match Environment.GetEnvironmentVariable "XUNITHOST_SWAP_DWG" with
                | null | "" -> @"C:\崔胜利\群有\京城环保\高安屯PID-四图合并.dwg"
                | v -> v.Trim([| '"' |])

            let commit = Environment.GetEnvironmentVariable "XH_BLK_COMMIT" = "1"
            let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists target) then Assert.Skip("找不到目标图：" + target)

            let mtime = (FileInfo target).LastWriteTimeUtc
            let size = (FileInfo target).Length
            Report.line output "模式" (if commit then "COMMIT（备份 + 拷回）" else "预演（只写副本）")
            Report.line output "目标" (sprintf "%s｜%d 字节｜UTC %s" target size (mtime.ToString "o"))
            Report.line output "库目录" dir

            // 0) 5 份源图 Xdata 预检：不改动库图
            let mutable sourceBad = 0

            for file, recipe in PidBlockSwap.sourceXdataByFile () do
                let source = Path.Combine(dir, file)

                if not (File.Exists source) then
                    Report.line2 output file "状态" "源图不存在"
                    sourceBad <- sourceBad + 1
                else
                    let! vr = XhXdataRunner.runAsync (XhXdataRunner.Verify recipe) source
                    let oks = vr.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] V/OK ")
                    let bad = vr.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")
                    Report.line2 output file "预检 OK/FAIL" (sprintf "%d/%d" oks.Length bad.Length)
                    sourceBad <- sourceBad + bad.Length

            // 1) 替换到副本
            let recipe = PidBlockSwap.replaceRecipe dir
            let! swapped = XhXdataRunner.runAsync (XhXdataRunner.Swap recipe) target
            let oks = swapped.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] OK ")
            let fails = swapped.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] FAIL " || l.StartsWith "[AcadMgdHost] ERR ")

            Report.line output "替换副本" swapped.Copy
            Report.line output "退出码/跑完" (sprintf "%d / %b" swapped.ExitCode swapped.ConsoleDone)
            Report.line output "替换 OK/FAIL" (sprintf "%d/%d" oks.Length fails.Length)

            for l in fails do
                Report.line output "替换失败" (l.Replace("[AcadMgdHost] ", ""))

            // 2) 副本 Xdata 独立重开核验
            let expected = PidBlockSwap.expectedXdata ()
            let! verified = XhXdataRunner.runAsync (XhXdataRunner.Verify expected) swapped.Copy
            let vOKs = verified.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] V/OK ")
            let vFails = verified.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")

            Report.line output "重开 Xdata OK/FAIL" (sprintf "%d/%d" vOKs.Length vFails.Length)
            Report.line output "重开跑完" (string verified.ConsoleDone)

            for l in vFails do
                Report.line output "Xdata 失败" (l.Replace("[AcadMgdHost] ", ""))

            // 3) 几何：逐块比对副本内实体与源块实体（按文件串行，避免 XhXdataRunner 固定目录互相覆盖）
            let dstNames = PidBlockSwap.mappings |> List.map(fun m -> m.Target) |> String.concat "|"
            let srcRows = ResizeArray<string * XhXdataRunner.Result>()

            for file, _ in PidBlockSwap.sourceXdataByFile () do
                let source = Path.Combine(dir, file)
                let names = PidBlockSwap.mappings |> List.filter(fun m -> m.File = file) |> List.map(fun m -> m.Source) |> String.concat "|"

                if File.Exists source then
                    let! r = XhXdataRunner.runAsync (XhXdataRunner.Dump names) source
                    srcRows.Add(file, r)

            let! dstDump = XhXdataRunner.runAsync (XhXdataRunner.Dump dstNames) swapped.Copy
            let dstRows = PidBlockSwap.dumpRows dstDump.Lines
            let mutable geomBad = 0

            for m in PidBlockSwap.mappings do
                let want =
                    srcRows
                    |> Seq.tryFind (fun (f, _) -> f = m.File)
                    |> Option.bind (fun (_, r) ->
                        PidBlockSwap.dumpRows r.Lines
                        |> Array.tryPick (fun (b, row) -> if b = m.Source then Some row else None))
                    |> Option.defaultValue [||]

                let got =
                    dstRows
                    |> Array.tryPick (fun (b, row) -> if b = m.Target then Some row else None)
                    |> Option.defaultValue [||]

                if want <> got then
                    geomBad <- geomBad + 1
                    Report.line2 output "几何不符" m.Target (sprintf "源 %d / 目标 %d 行" want.Length got.Length)

            Report.line output "几何比对" (sprintf "目标 %d 块，不符 %d" ((dstRows |> Array.map fst |> Set.ofArray).Count) geomBad)

            // 4) 目标块名集合不变（块替换不应新增/删掉块定义）
            // XH_XD_BLOCKS 传 "*" 不是通配，而是 XhXdataTest 侧约定；runner 要传空串才是全部块
            let! beforeAll = XhXdataRunner.runAsync (XhXdataRunner.Dump "") target
            let! afterAll = XhXdataRunner.runAsync (XhXdataRunner.Dump "") swapped.Copy
            let beforeNames = PidBlockSwap.dumpBlockNames beforeAll.Lines
            let afterNames = PidBlockSwap.dumpBlockNames afterAll.Lines
            Report.line output "块名集合" (sprintf "改前 %d / 改后 %d" beforeNames.Length afterNames.Length)

            let allGood =
                sourceBad = 0
                && not swapped.TimedOut
                && swapped.ExitCode = 0
                && swapped.ConsoleDone
                && oks.Length = 32
                && fails.Length = 0
                && not verified.TimedOut
                && verified.ExitCode = 0
                && verified.ConsoleDone
                && vOKs.Length = 32
                && vFails.Length = 0
                && geomBad = 0
                && beforeNames = afterNames

            if not allGood then
                Report.line output "状态" "核验不过，原件不动"
            else
                Report.line output "状态" "核验通过"

                if commit then
                    // 防止执行期间用户/其它进程改了原件：mtime + 大小双闸门
                    let now = FileInfo target
                    let unchanged = now.LastWriteTimeUtc = mtime && now.Length = size

                    if not unchanged then
                        failwithf "原件在执行期间变动，拒绝拷回：%s" target

                    let backup = target.Replace(".dwg", "-bak" + stamp + ".dwg")
                    File.Copy(target, backup, true)
                    File.Copy(swapped.Copy, target, true)

                    Report.line output "备份" (sprintf "%s｜%d 字节" backup (FileInfo backup).Length)
                    Report.line output "落盘" (sprintf "%s｜%d 字节｜%s" target (FileInfo target).Length (DateTime.Now.ToString "HH:mm:ss"))

                    let! final = XhXdataRunner.runAsync (XhXdataRunner.Verify expected) target
                    let fOKs = final.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] V/OK ")
                    let fBad = final.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")
                    Report.line output "落盘复核 OK/FAIL" (sprintf "%d/%d" fOKs.Length fBad.Length)
                    Should.equal 32 fOKs.Length
                    Should.equal 0 fBad.Length
                else
                    Report.line output "预演副本" (swapped.Copy + "（设 XH_BLK_COMMIT=1 才落盘）")

            Should.equal 0 sourceBad
            Should.equal false swapped.TimedOut
            Should.equal 0 swapped.ExitCode
            Should.equal true swapped.ConsoleDone
            Should.equal 32 oks.Length
            Should.equal 0 fails.Length
            Should.equal 0 vFails.Length
            Should.equal 32 vOKs.Length
            Should.equal 0 geomBad
            Should.equal true (beforeNames = afterNames)

            Report.conclusion
                output
                (sprintf
                    "%s：32 块定义替换 + Xdata 落盘，源预检/几何/块名/独立复核全过"
                    (if commit then "COMMIT" else "预演"))
        }

    /// 执行机构块参照上的 HOST 属性：清点 → 副本删除 → 重开核验 → 备份落盘。
    /// 与上一条 Fact 的区别：这里删的是每个 INSERT 上的 AttributeReference，
    /// 不是块定义里的 AttributeDefinition。
    [<GuardedFact>]
    member this.``执行机构块参照 删除HOST属性``() : Task =
        task {
            Report.title output "执行机构块参照　HOST 属性：清点 → 副本删除 → 核验 → 备份落盘"

            let exe = XhXdataRunner.consolePath ()

            let target =
                match Environment.GetEnvironmentVariable "XUNITHOST_SWAP_DWG" with
                | null
                | "" -> @"C:\崔胜利\群有\京城环保\高安屯PID-四图合并.dwg"
                | v -> v.Trim([| '"' |])

            let commit = Environment.GetEnvironmentVariable "XH_BLK_COMMIT" = "1"
            let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists target) then Assert.Skip("找不到目标图：" + target)

            // REF|空间|handle|块名|属性数|tag=value;...
            let refRows (lines: string array) =
                let marker = "[AcadMgdHost] REF "

                lines
                |> Array.choose (fun l ->
                    let at = l.IndexOf(marker, StringComparison.Ordinal)

                    if at < 0 then
                        None
                    else
                        let p = l.Substring(at + marker.Length).Split([| '|' |])

                        if p.Length < 5 then
                            None
                        else
                            match Int32.TryParse(p.[3].Trim()) with
                            | true, n -> Some(p.[0].Trim(), p.[1].Trim(), p.[2].Trim(), n, p.[4])
                            | _ -> None)

            let hostOf (tags: string) =
                tags.Split([| ';' |], StringSplitOptions.RemoveEmptyEntries)
                |> Array.filter (fun t -> t.StartsWith("HOST=", StringComparison.OrdinalIgnoreCase))
                |> Array.length

            let hostCount (rows: (string * string * string * int * string) array) =
                rows |> Array.sumBy (fun (_, _, _, _, t) -> hostOf t)

            /// ref DONE|refs=…|withAttr=…|attrs=…（label 后补空格对齐，故从 DONE 起截）
            let refDone (lines: string array) =
                let marker = "DONE|refs="

                lines
                |> Array.tryPick (fun l ->
                    let at = l.IndexOf(marker, StringComparison.Ordinal)

                    if at < 0 then
                        None
                    else
                        let p = l.Substring(at).Split([| '|' |])

                        let pick (key: string) =
                            p
                            |> Array.tryPick (fun s ->
                                if s.StartsWith(key + "=", StringComparison.Ordinal) then
                                    match Int32.TryParse(s.Substring(key.Length + 1).Trim()) with
                                    | true, v -> Some v
                                    | _ -> None
                                else
                                    None)

                        match pick "refs", pick "withAttr", pick "attrs" with
                        | Some a, Some b, Some c -> Some(a, b, c)
                        | _ -> None)

            let attrCount (rows: (string * string * string * int * string) array) =
                rows |> Array.sumBy (fun (_, _, _, n, _) -> n)

            let refDelCount (lines: string array) =
                let marker = "[AcadMgdHost] REFDEL "

                lines
                |> Array.sumBy (fun l ->
                    let at = l.IndexOf(marker, StringComparison.Ordinal)

                    if at < 0 then
                        0
                    else
                        let p = l.Substring(at + marker.Length).Split([| '|' |])

                        if p.Length >= 4 then
                            match Int32.TryParse(p.[3].Trim()) with
                            | true, n -> n
                            | _ -> 0
                        else
                            0)

            let mtime = (FileInfo target).LastWriteTimeUtc
            let size = (FileInfo target).Length
            Report.line output "模式" (if commit then "COMMIT（备份 + 拷回）" else "预演（只写副本）")
            Report.line output "目标" (sprintf "%s｜%d 字节" target size)

            // 1) 找出图里所有名字含 Actuator 的块
            let! nameDump = XhXdataRunner.runAsync (XhXdataRunner.Dump "") target

            let actuators =
                PidBlockSwap.dumpBlockNames nameDump.Lines
                |> Array.map (fun n -> n.Trim())
                |> Array.filter (fun n -> n <> "")
                |> Array.filter (fun n -> n.IndexOf("Actuator", StringComparison.OrdinalIgnoreCase) >= 0)
                |> Array.distinct

            if actuators.Length = 0 then
                failwithf "图中没有名字含 Actuator 的块定义：%s" target

            let nameText = String.concat "|" actuators
            Report.line output "执行机构块" nameText

            // 2) 改前清点（只读原件）
            let! before = XhXdataRunner.runAsync (XhXdataRunner.RefAttrDump nameText) target
            let beforeRows = refRows before.Lines
            let beforeAttrs = attrCount beforeRows
            let beforeHost = hostCount beforeRows

            let beforeRefs =
                match refDone before.Lines with
                | Some(r, _, _) -> r
                | None -> 0

            Report.line output "改前 参照/带属性/属性总数/HOST" (sprintf "%d/%d/%d/%d" beforeRefs beforeRows.Length beforeAttrs beforeHost)

            for (space, handle, name, n, tags) in beforeRows |> Array.truncate 15 do
                Report.line2 output name (sprintf "%s｜%s" space handle) (sprintf "%d|%s" n tags)

            // 3) 副本删除
            let! deleted = XhXdataRunner.runAsync (XhXdataRunner.RefAttrDelete(nameText, "HOST")) target

            let delRows =
                deleted.Lines |> Array.filter (fun l -> l.IndexOf("[AcadMgdHost] REFDEL ", StringComparison.Ordinal) >= 0)

            let delFails =
                deleted.Lines
                |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] FAIL " || l.StartsWith "[AcadMgdHost] ERR ")

            let removed = refDelCount deleted.Lines
            Report.line output "删除副本" deleted.Copy
            Report.line output "删除参照数/属性数" (sprintf "%d/%d" delRows.Length removed)

            for l in delRows do
                Report.line output "删除明细" (l.Substring(l.IndexOf("[AcadMgdHost] REFDEL ") + 25))

            for l in delFails do
                Report.line output "删除失败" (l.Replace("[AcadMgdHost] ", ""))

            // 4) 重开副本核验：HOST 必须为 0，其余属性一条不少
            let! after = XhXdataRunner.runAsync (XhXdataRunner.RefAttrDump nameText) deleted.Copy
            let afterRows = refRows after.Lines
            let afterAttrs = attrCount afterRows
            let afterHost = hostCount afterRows

            let afterRefs =
                match refDone after.Lines with
                | Some(r, _, _) -> r
                | None -> 0

            Report.line output "改后 参照/带属性/属性总数/HOST" (sprintf "%d/%d/%d/%d" afterRefs afterRows.Length afterAttrs afterHost)

            let allGood =
                not deleted.TimedOut
                && deleted.ExitCode = 0
                && deleted.ConsoleDone
                && delFails.Length = 0
                && removed = beforeHost
                && afterRefs = beforeRefs
                && afterHost = 0
                && afterAttrs = beforeAttrs - removed

            if not allGood then
                Report.line output "状态" "核验不过，原件不动"
            else
                Report.line output "状态" "核验通过"

                if commit then
                    let now = FileInfo target

                    if now.LastWriteTimeUtc <> mtime || now.Length <> size then
                        failwithf "原件在执行期间变动，拒绝拷回：%s" target

                    let backup = target.Replace(".dwg", "-bak" + stamp + ".dwg")
                    File.Copy(target, backup, true)
                    File.Copy(deleted.Copy, target, true)
                    Report.line output "备份" (sprintf "%s｜%d 字节" backup (FileInfo backup).Length)
                    Report.line output "落盘" (sprintf "%s｜%d 字节" target (FileInfo target).Length)

                    let! final = XhXdataRunner.runAsync (XhXdataRunner.RefAttrDump nameText) target
                    let fRows = refRows final.Lines

                    let fRefs =
                        match refDone final.Lines with
                        | Some(r, _, _) -> r
                        | None -> 0

                    Report.line output "落盘复核 参照/HOST/属性总数" (sprintf "%d/%d/%d" fRefs (hostCount fRows) (attrCount fRows))
                    Should.equal beforeRefs fRefs
                    Should.equal 0 (hostCount fRows)
                    Should.equal (beforeAttrs - removed) (attrCount fRows)
                else
                    Report.line output "预演副本" (deleted.Copy + "（设 XH_BLK_COMMIT=1 才落盘）")

            Should.equal 0 delFails.Length
            Should.equal beforeHost removed
            Should.equal beforeRefs afterRefs
            Should.equal 0 afterHost
            Should.equal (beforeAttrs - removed) afterAttrs

            Report.conclusion
                output
                (sprintf
                    "%s：%d 个执行机构参照（改前改后 %d/%d）删除 HOST 属性 %d 条，其余属性 %d → %d，核验全过"
                    (if commit then "COMMIT" else "预演")
                    delRows.Length
                    beforeRefs
                    afterRefs
                    removed
                    beforeAttrs
                    afterAttrs)
        }
