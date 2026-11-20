/// 执行机构标准库图：删除**块定义内部**的属性定义（AttributeDefinition / ATTDEF）。
/// 原件只读 → %TEMP% 副本执行 → 独立重开核验属性归零 / 几何与块名不变 /
/// PID_PORTS Xdata 不变 →（XH_ATTR_COMMIT=1 才）备份原件并拷回 → 再独立复核。
/// 全程走 accoreconsole + acadmgd，不碰用户开着的 acad。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type XhBlockAttrTest(output: ITestOutputHelper) =

    /// 从 XH_ATTR_DUMP 的 ATTR 行解析 (块名, 属性数, tags)
    static member private attrsOf (lines: string array) =
        let marker = "[AcadMgdHost] ATTR "

        lines
        |> Array.choose (fun line ->
            let at = line.IndexOf(marker, StringComparison.Ordinal)

            if at < 0 then
                None
            else
                let p = line.Substring(at + marker.Length).Split([| '|' |])
                if p.Length >= 3 then Some(p.[0], int p.[1], p.[2]) else None)

    /// 从 DONE 行取 attrs= 数字
    static member private doneAttrs (lines: string array) =
        lines
        |> Array.tryPick (fun line ->
            let at = line.IndexOf("attrs=", StringComparison.Ordinal)

            if at < 0 then
                None
            else
                let rest = line.Substring(at + "attrs=".Length)
                match Int32.TryParse rest with
                | true, n -> Some n
                | _ -> None)
        |> Option.defaultValue -1

    [<GuardedFact>]
    member this.``执行机构库图 删除块定义属性并核验``() : Task =
        task {
            Report.title output "执行机构库图　删除块定义属性：清点 → 副本删除 → 属性归零/几何/Xdata 核验 → 备份落盘"

            let exe = XhXdataRunner.consolePath ()
            let target =
                match Environment.GetEnvironmentVariable "XUNITHOST_ATTR_DWG" with
                | null
                | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli Actuators.dwg"
                | v -> v.Trim([| '"' |])

            let commit = Environment.GetEnvironmentVariable "XH_ATTR_COMMIT" = "1"
            let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"

            if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
            if not (File.Exists target) then Assert.Skip("找不到目标图：" + target)

            let mtime = (FileInfo target).LastWriteTimeUtc
            let size = (FileInfo target).Length
            Report.line output "模式" (if commit then "COMMIT（备份 + 拷回）" else "预演（只写副本）")
            Report.line output "目标" (sprintf "%s｜%d 字节｜UTC %s" target size (mtime.ToString "o"))

            // 0) 只读清点原件：哪些块有属性、各几个、tag 是什么
            let! before = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") target
            let beforeAttrs = XhBlockAttrTest.attrsOf before.Lines
            let beforeTotal = XhBlockAttrTest.doneAttrs before.Lines
            Report.line output "原件属性清点" (sprintf "%d 块含属性，合计 %d 个（DONE=%d）" beforeAttrs.Length (beforeAttrs |> Array.sumBy (fun (_, n, _) -> n)) beforeTotal)

            for name, n, tags in beforeAttrs do
                Report.line2 output "块" name (sprintf "%d 个｜%s" n tags)

            // 1) 原件几何 + 块名 + Xdata 基线（只读）
            let! beforeGeom = XhXdataRunner.runAsync (XhXdataRunner.Dump "") target
            let beforeRows = PidBlockSwap.dumpRows beforeGeom.Lines
            let beforeNames = PidBlockSwap.dumpBlockNames beforeGeom.Lines
            let! beforeXdata = XhXdataRunner.runAsync (XhXdataRunner.Show "") target

            let xdLines (ls: string array) =
                ls
                |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] SHOW " || l.StartsWith "[AcadMgdHost] TV ")

            let beforeXlines = xdLines beforeXdata.Lines

            // 2) 副本上删除属性定义
            let! deleted = XhXdataRunner.runAsync (XhXdataRunner.AttrDelete "") target
            let dels = deleted.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] DEL ")
            let delFails = deleted.Lines |> Array.filter(fun l -> l.StartsWith "[AcadMgdHost] FAIL " || l.StartsWith "[AcadMgdHost] ERR ")

            Report.line output "删除副本" deleted.Copy
            Report.line output "退出码/跑完" (sprintf "%d / %b" deleted.ExitCode deleted.ConsoleDone)
            Report.line output "删除块/FAIL" (sprintf "%d/%d" dels.Length delFails.Length)

            for l in delFails do
                Report.line output "删除失败" (l.Replace("[AcadMgdHost] ", ""))

            // 3) 独立重开副本核验：属性归零
            let! after = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") deleted.Copy
            let afterTotal = XhBlockAttrTest.doneAttrs after.Lines
            let afterAttrs = XhBlockAttrTest.attrsOf after.Lines
            Report.line output "重开属性" (sprintf "合计 %d 个（DONE=%d）" (afterAttrs |> Array.sumBy (fun (_, n, _) -> n)) afterTotal)

            // 4) 副本几何 / 块名 / Xdata 与原件比对（删属性不应动其它）
            let! afterGeom = XhXdataRunner.runAsync (XhXdataRunner.Dump "") deleted.Copy
            let afterRows = PidBlockSwap.dumpRows afterGeom.Lines
            let afterNames = PidBlockSwap.dumpBlockNames afterGeom.Lines
            let! afterXdata = XhXdataRunner.runAsync (XhXdataRunner.Show "") deleted.Copy
            let afterXlines = xdLines afterXdata.Lines
            Report.line output "几何" (sprintf "改前 %d 块 / 改后 %d 块，一致=%b" beforeRows.Length afterRows.Length (beforeRows = afterRows))
            Report.line output "块名集合" (sprintf "改前 %d / 改后 %d，一致=%b" beforeNames.Length afterNames.Length (beforeNames = afterNames))
            Report.line output "Xdata" (sprintf "改前 %d 行 / 改后 %d 行，一致=%b" beforeXlines.Length afterXlines.Length (beforeXlines = afterXlines))

            let expectedDelBlocks = beforeAttrs.Length
            let expectedDelTotal = beforeAttrs |> Array.sumBy (fun (_, n, _) -> n)
            let geomSame = beforeRows = afterRows
            let namesSame = beforeNames = afterNames
            let xdataSame = beforeXlines = afterXlines
            let attrGone = afterTotal = 0 && afterAttrs.Length = 0

            let allGood =
                beforeTotal = expectedDelTotal
                && expectedDelTotal > 0
                && not deleted.TimedOut
                && deleted.ExitCode = 0
                && deleted.ConsoleDone
                && delFails.Length = 0
                && dels.Length = expectedDelBlocks
                && attrGone
                && after.ConsoleDone
                && geomSame
                && namesSame
                && xdataSame

            if not allGood then
                Report.line output "状态" "核验不过，原件不动"
            else
                Report.line output "状态" "核验通过"

                if commit then
                    let now = FileInfo target
                    let unchanged = now.LastWriteTimeUtc = mtime && now.Length = size

                    if not unchanged then
                        failwithf "原件在执行期间变动，拒绝拷回：%s" target

                    let backup = target.Replace(".dwg", "-bak" + stamp + ".dwg")
                    File.Copy(target, backup, true)
                    File.Copy(deleted.Copy, target, true)
                    Report.line output "备份" (sprintf "%s｜%d 字节" backup (FileInfo backup).Length)
                    Report.line output "落盘" (sprintf "%s｜%d 字节｜%s" target (FileInfo target).Length (DateTime.Now.ToString "HH:mm:ss"))

                    let! final = XhXdataRunner.runAsync (XhXdataRunner.AttrDump "") target
                    let fTotal = XhBlockAttrTest.doneAttrs final.Lines
                    Report.line output "落盘复核 属性合计" (string fTotal)
                    Should.equal 0 fTotal
                else
                    Report.line output "预演副本" (deleted.Copy + "（设 XH_ATTR_COMMIT=1 才落盘）")

            Should.equal expectedDelTotal beforeTotal
            Should.equal true (expectedDelTotal > 0)
            Should.equal false deleted.TimedOut
            Should.equal 0 deleted.ExitCode
            Should.equal true deleted.ConsoleDone
            Should.equal 0 delFails.Length
            Should.equal expectedDelBlocks dels.Length
            Should.equal true attrGone
            Should.equal true geomSame
            Should.equal true namesSame
            Should.equal true xdataSame

            Report.conclusion
                output
                (sprintf
                    "%s：%d 个块定义内 %d 个属性定义删除，重开归零 / 几何 / 块名 / Xdata 全核验通过"
                    (if commit then "COMMIT" else "预演")
                    expectedDelBlocks
                    expectedDelTotal)
        }
