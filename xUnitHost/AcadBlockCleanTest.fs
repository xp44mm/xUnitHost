/// 清理块定义名末尾的 "Topology" 与空白。
///
/// 只动**块定义名**，只动**末尾**：
///   先去尾部空白 → 若以 "Topology" 结尾则连同它前面的空白一并去掉 → 再去尾部空白。
///   "Valve Topology  " → "Valve"；"Pump  " → "Pump"；"Regulator" 不变。
/// 不改大小写、不改中间空格、不碰块内实体。
///
/// 目标图纸默认 "C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli PnID Symbol Library.dwg"，
/// 可用 XUNITHOST_BLOCK_DWG 覆盖。真机 Fact 要 XUNITHOST_ACAD_PID（挂回活着的 acad）。
///
/// 跑法：
///   xUnitHost.exe -method "*块名清理规则*" -noColor -showLiveOutput
///   XUNITHOST_ACAD_PID=18956 xUnitHost.exe -method "*只读列出块定义名*" -noColor -showLiveOutput
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open AutoCADHost
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

/// 纯规则：给定块名 → 清理后的名字（离线可测）。
module internal AcadBlockName =

    let private suffix = "Topology"

    /// 只去末尾：空白 → "Topology" → 空白。精确匹配大小写，不碰中间。
    let clean (name: string) : string =
        if isNull name then
            name
        else
            let t = name.TrimEnd(' ', '\t', '\r', '\n')
            let t2 =
                if t.EndsWith(suffix, StringComparison.Ordinal) then
                    t.Substring(0, t.Length - suffix.Length).TrimEnd(' ', '\t', '\r', '\n')
                else
                    t

            t2

    let needsClean (name: string) : bool =
        not (isNull name) && clean name <> name

    /// 目标图纸路径。
    let target () =
        match Environment.GetEnvironmentVariable "XUNITHOST_BLOCK_DWG" with
        | null
        | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli PnID Symbol Library.dwg"
        | value -> value

/// 在活 acad 里按 FullName 找文档（只读定位）。找不到返回 None。
module internal AcadBlockDoc =

    let find (acad: IAcadApplication) (fullName: string) : IAcadDocument option =
        STA.run(fun () ->
            [ for i in 0 .. acad.Documents.Count - 1 -> acad.Documents.Item i ]
            |> List.tryFind(fun doc ->
                try
                    String.Equals(doc.FullName, fullName, StringComparison.OrdinalIgnoreCase)
                with _ ->
                    false))
        |> Option.map(fun doc -> doc :> IAcadDocument)

type AcadBlockCleanTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``块名清理规则 离线自检``() : Task = task {
        Report.title output "块定义名清理　纯规则自检（只去末尾 Topology 与空白）"

        let cases =
            [ "Valve Topology", "Valve"
              "Check Valve Topology  ", "Check Valve"
              "Pump Topology", "Pump"
              "Pump  ", "Pump"
              "Regulator", "Regulator"
              "Topology", ""
              "Valvetopology", "Valvetopology"
              "Topology Valve", "Topology Valve"
              "  Valve Topology", "  Valve" ]
        // 末条说明：只去末尾，前导空格保留（规则不碰开头）

        for raw, wanted in cases do
            let got = AcadBlockName.clean raw
            Report.line2 output "清理" raw (sprintf "→ [%s]" got)
            Should.equal wanted got

        Report.line output "命中判定" (sprintf "%b / %b" (AcadBlockName.needsClean "Valve Topology") (AcadBlockName.needsClean "Regulator"))
        Should.equal true (AcadBlockName.needsClean "Valve Topology")
        Should.equal false (AcadBlockName.needsClean "Regulator")

        Report.line output "目标图" (AcadBlockName.target ())
        Report.conclusion output "通过：只去末尾 Topology 与空白，大小写/中间/开头都不动"
    }

    [<GuardedFact>]
    member this.``只读列出目标图纸的块定义名``() : Task = task {
        Report.title output "acad　只读探查：列出目标图纸全部块定义名，标记待清理"

        let pidText = Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID"

        if String.IsNullOrWhiteSpace pidText then
            Assert.Skip("没设 XUNITHOST_ACAD_PID：这条要挂回活着的 acad")

        let pid = int pidText
        let target = AcadBlockName.target ()
        Report.line output "目标图" target

        if not (File.Exists target) then
            failwithf "目标图纸不存在：%s" target

        let! acad = AutoCADTask.GetApplicationAsync pid
        let count = STA.run(fun () -> acad.Documents.Count)
        Report.line output "现场" (sprintf "PID %d｜打开着 %d 份文档" pid count)

        let doc =
            match AcadBlockDoc.find acad target with
            | Some d -> d
            | None -> failwithf "目标图纸没在 acad 里打开：%s" target

        Report.line output "认人" (sprintf "%s｜FullName=%s" (STA.run(fun () -> doc.Name)) (STA.run(fun () -> doc.FullName)))

        // 快照：块名 + 清理后名字，只读不改
        let rows =
            STA.run(fun () ->
                let blocks = doc.Blocks
                [ for i in 0 .. blocks.Count - 1 ->
                      let nm = blocks.Item(i).Name
                      nm, AcadBlockName.clean nm ])

        let hits = rows |> List.filter(fun (a, b) -> a <> b)

        Report.line output "块定义" (sprintf "共 %d 个" rows.Length)
        Report.line output "待清理" (sprintf "%d 个" hits.Length)

        for raw, cleaned in rows do
            let mark = if raw <> cleaned then "  ← 改" else ""
            Report.line2 output "块" raw (sprintf "→ [%s]%s" cleaned mark)

        // 冲突：新名已被别的块占用（或两条清理后同名）
        let existing = rows |> List.map fst |> Set.ofList
        let proposed = hits |> List.map snd
        let collisions =
            proposed
            |> List.filter(fun n -> existing.Contains n || (proposed |> List.filter((=) n)).Length > 1)
            |> List.distinct

        Report.line output "冲突" (if collisions.IsEmpty then "无" else String.concat "、" collisions)
        Report.line output "存盘时间" (File.GetLastWriteTime(target).ToString "yyyy-MM-dd HH:mm:ss")

        Report.conclusion output (sprintf "探查完成：%d 个块定义，%d 个待清理（含空名 %d），冲突 %d —— 未改任何东西" rows.Length hits.Length (hits |> List.filter(fun (_, b) -> b = "") |> List.length) collisions.Length)
    }

    [<GuardedFact>]
    member this.``清理块定义名 预演与执行``() : Task = task {
        Report.title output "acad　清理块定义名：导出 → 算映射 → 改名 → 核验（默认预演）"

        let target = AcadBlockName.target ()
        if not (File.Exists target) then
            failwithf "目标图纸不存在：%s" target

        let stamp = File.GetLastWriteTimeUtc target
        Report.line output "原图" (sprintf "%s｜mtime %s｜%d 字节" target (stamp.ToString "yyyy-MM-dd HH:mm:ss") (FileInfo(target).Length))

        let exe = AcadBlockRename.consolePath ()
        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)

        // 1) 无头导出块名（原件只读）
        let! probe = DwgProbe.runAsync exe target
        if probe.TimedOut || probe.ExitCode <> 0 || not probe.ConsoleDone then
            failwithf "导出块名失败：退出码 %d / 超时 %b / 收尾 %b｜%s" probe.ExitCode probe.TimedOut probe.ConsoleDone probe.ConsoleTail

        let names = DwgProbe.names probe.Sections.Blocks
        Report.line output "块定义" (sprintf "%d 个" names.Length)

        // 2) 算映射 + 查冲突
        let hits = names |> List.filter AcadBlockName.needsClean |> List.map(fun n -> n, AcadBlockName.clean n)
        let taken = names |> Set.ofList
        let dupNew =
            hits |> List.map snd
            |> List.groupBy id
            |> List.choose(fun (n, xs) -> if xs.Length > 1 then Some n else None)
        let bad =
            hits
            |> List.filter(fun (_, n) -> n = "" || taken.Contains n)
            |> List.map snd
        let conflicts = dupNew @ bad |> List.distinct
        Report.line output "待改" (sprintf "%d 个" hits.Length)
        for old, newName in hits do
            Report.line2 output "改名" old (sprintf "→ [%s]" newName)
        Report.line output "冲突" (if conflicts.IsEmpty then "无" else String.concat "、" conflicts)

        if not conflicts.IsEmpty then
            failwithf "清理后的名字有冲突，拒绝执行：%s" (String.concat "、" conflicts)

        let recipeText =
            hits |> List.map(fun (o, n) -> sprintf "%s|%s" o n) |> String.concat "\r\n" |> fun s -> s + "\r\n"

        let mode =
            match Environment.GetEnvironmentVariable "XUNITHOST_BLOCK_COMMIT" with
            | null | "" -> "dry"
            | v when v.Trim() = "1" -> "commit"
            | v when v.Trim() = "trial" -> "trial"
            | _ -> "dry"

        if mode = "dry" then
            Report.line output "模式" "预演：只在临时副本算映射，未改任何文件（要真做设 XUNITHOST_BLOCK_COMMIT=1）"
            Report.conclusion output (sprintf "预演完成：%d 个块待改名，无冲突 —— 原件一个字节没动" hits.Length)
        else
            // 3) 核对 mtime 没变（缓存过期保护）
            if File.GetLastWriteTimeUtc target <> stamp then
                failwith "原图 mtime 在本次运行中被改过，拒绝覆盖"

            // 4) 备份原件（同目录，带时间戳）；trial 只在临时副本跑，不备份不拷回
            let backup =
                if mode = "trial" then
                    "(trial：不备份)"
                else
                    let dir = Path.GetDirectoryName target
                    let baseName = Path.GetFileNameWithoutExtension target
                    let ext = Path.GetExtension target
                    let path = Path.Combine(dir, sprintf "%s-bak%s%s" baseName (DateTime.Now.ToString "yyyyMMddHHmmss") ext)
                    File.Copy(target, path, false)
                    sprintf "%s｜%d 字节" path (FileInfo(path).Length)
            Report.line output "备份" backup

            // 5) 在副本上改名
            let! result = AcadBlockRename.runAsync exe target recipeText
            Report.line output "执行" (sprintf "退出码 %d｜超时 %b｜收尾 %b｜%s" result.ExitCode result.TimedOut result.ConsoleDone result.ConsoleTail)
            for line in result.Lines do
                Report.line2 output "结果" (line.Split('|').[0]) line
            Report.line output "日志" result.Log

            // 6) 核验：DONE 的 ok 数 = 命中数、bad=0；AFTER 含全部新名、不含任何旧名
            let doneLine = result.Lines |> Array.tryFind(fun l -> l.StartsWith "DONE|")
            let oks = result.Lines |> Array.filter(fun l -> l.StartsWith "OK|" || l.StartsWith "RENAMED|")
            let fails = result.Lines |> Array.filter(fun l -> l.StartsWith "FAIL|" || l.StartsWith "MISS|")
            let afterNames = result.Lines |> Array.choose(fun l -> if l.StartsWith "AFTER|" then Some(l.Substring 6) else None) |> Set.ofArray

            let expectedNew = hits |> List.map snd |> Set.ofList
            let missingAfter = expectedNew |> Set.filter(fun n -> not (afterNames.Contains n))
            let oldStillThere = hits |> List.map fst |> List.filter(fun o -> afterNames.Contains o)

            Report.line output "核对" (sprintf "DONE=%s｜成功 %d｜失败 %d｜AFTER 缺 %d｜旧名残留 %d" (Option.defaultValue "-" doneLine) oks.Length fails.Length missingAfter.Count oldStillThere.Length)

            Should.equal false result.TimedOut
            Should.equal 0 result.ExitCode
            Should.equal true result.ConsoleDone
            Should.equal 0 fails.Length
            Should.equal hits.Length oks.Length
            Should.equal 0 missingAfter.Count
            Should.equal 0 oldStillThere.Length

            if mode = "trial" then
                Report.line output "演练" "核验在临时副本上完成，未备份、未拷回 —— 原件一个字节没动"
                Report.conclusion output (sprintf "演练通过：%d 个块名在副本上改名成功，可以设 XUNITHOST_BLOCK_COMMIT=1 真做" hits.Length)
            else
                // 7) 核验通过才拷回原件
                File.Copy(result.Copy, target, true)
                Report.line output "落盘" (sprintf "%s｜mtime %s｜%d 字节" target (File.GetLastWriteTimeUtc(target).ToString "yyyy-MM-dd HH:mm:ss") (FileInfo(target).Length))

                // 8) 从落盘文件再读一遍，确认真的写进去了
                let! verify = DwgProbe.runAsync exe target
                let finalNames = DwgProbe.names verify.Sections.Blocks |> Set.ofList
                let notLanded = expectedNew |> Set.filter(fun n -> not (finalNames.Contains n))
                Report.line output "读回" (sprintf "%d 个块，新名全在=%b" finalNames.Count notLanded.IsEmpty)
                Should.equal true verify.ConsoleDone
                Should.equal 0 notLanded.Count

                Report.conclusion output (sprintf "通过：%d 个块名已去尾部 Topology，备份在 %s" hits.Length backup)
    }
