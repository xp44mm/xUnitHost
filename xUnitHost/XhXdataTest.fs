/// 块定义 Xdata 读写 Fact（真机走 accoreconsole + acadmgd 插件，原件只读）。
///   XH_XD_DUMP  一条：导出块定义内部几何，验证插件能读块表。
///   XH_XD_WRITE 一条：按 recipe 写 Xdata + 读回核对，验证写入链。
/// 两份都只碰 %TEMP% 副本。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type XhXdataTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``块定义Xdata 导出块内几何 插件能读块表``() : Task = task {
        Report.title output "块定义 Xdata　XH_XD_DUMP 导出块内实体几何（原件只读）"

        let exe = XhXdataRunner.consolePath ()
        let source =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli pipe component.dwg"
            | v -> v.Trim([| '"' |])
        let filter =
            match Environment.GetEnvironmentVariable "XH_XD_BLOCKS" with
            | null | "" -> "Gate Valve|Check Valve|Valve"
            | "*" -> ""   // 显式 * = 全部非匿名块
            | v -> v

        Report.line output "控制台" exe
        Report.line output "源图" source
        Report.line output "块过滤" filter

        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists source) then Assert.Skip("找不到图纸：" + source)

        let! result = XhXdataRunner.runAsync (XhXdataRunner.Dump filter) source

        Report.line output "副本" result.Copy
        Report.line output "日志" result.Log
        Report.line output "退出码" (string result.ExitCode)
        Report.line output "超时" (string result.TimedOut)
        Report.line output "跑完" (string result.ConsoleDone)

        let blocks = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] BLOCK ")
        let ents = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] E ")
        Report.line output "块数" (string blocks.Length)
        Report.line output "实体行" (string ents.Length)

        for l in blocks |> Array.truncate 40 do
            Report.line2 output "块" "" (l.Replace("[AcadMgdHost] BLOCK ", ""))

        for l in ents |> Array.truncate 60 do
            Report.line2 output "实体" "" (l.Replace("[AcadMgdHost] E ", ""))

        Report.line2 output "日志" "末尾" result.ConsoleTail
        Should.equal false result.TimedOut
        Should.equal 0 result.ExitCode
        Should.equal true result.ConsoleDone
        Should.equal true (blocks.Length > 0)
        Report.conclusion output (sprintf "通过：%d 块 / %d 实体行，日志在 %s" blocks.Length ents.Length result.Log)
    }

    [<GuardedFact>]
    member this.``块定义Xdata 写recipe 读回逐条核对``() : Task = task {
        Report.title output "块定义 Xdata　XH_XD_WRITE 写块定义 + 读回核对（副本）"

        let exe = XhXdataRunner.consolePath ()
        let source =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli pipe component.dwg"
            | v -> v.Trim([| '"' |])
        let recipePath =
            match Environment.GetEnvironmentVariable "XH_XD_RECIPE_FILE" with
            | null | "" -> ""
            | v -> v.Trim([| '"' |])

        Report.line output "控制台" exe
        Report.line output "源图" source
        Report.line output "recipe" recipePath

        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists source) then Assert.Skip("找不到图纸：" + source)
        if not (File.Exists recipePath) then Assert.Skip("没给 recipe 文件：XH_XD_RECIPE_FILE")

        let recipeText = File.ReadAllText recipePath
        Report.line output "recipe 字节" (string recipeText.Length)

        let! result = XhXdataRunner.runAsync (XhXdataRunner.Write recipeText) source

        Report.line output "副本" result.Copy
        Report.line output "日志" result.Log
        Report.line output "退出码" (string result.ExitCode)
        Report.line output "超时" (string result.TimedOut)
        Report.line output "跑完" (string result.ConsoleDone)

        let oks = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] OK ")
        let fails = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] FAIL " || l.StartsWith "[AcadMgdHost] MISS ")
        Report.line output "OK" (string oks.Length)
        Report.line output "FAIL/MISS" (string fails.Length)

        for l in oks |> Array.truncate 60 do
            Report.line2 output "OK" "" (l.Replace("[AcadMgdHost] OK ", ""))

        for l in fails do
            Report.line2 output "FAIL" "" (l.Replace("[AcadMgdHost] ", ""))

        Should.equal false result.TimedOut
        Should.equal 0 result.ExitCode
        Should.equal true result.ConsoleDone
        Should.equal 0 fails.Length
        Should.equal true (oks.Length > 0)
        Report.conclusion output (sprintf "通过：%d 块写入并读回一致，改后副本在 %s" oks.Length result.Copy)
    }

    /// 展示指定块的 Xdata 原始组码（人工核对格式用）。
    /// XUNITHOST_DWG=图  XH_XD_BLOCKS=块名（竖线分隔）
    [<GuardedFact>]
    member this.``展示Xdata原始组码 SHOW指定块``() : Task = task {
        Report.title output "展示 Xdata　XH_XD_SHOW 原始组码（副本只读）"

        let source =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null | "" -> @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli pipe component.dwg"
            | v -> v.Trim([| '"' |])
        let filter =
            match Environment.GetEnvironmentVariable "XH_XD_BLOCKS" with
            | null | "" -> "Gate Valve"
            | v -> v.Trim([| '"' |])

        if not (File.Exists source) then Assert.Skip("找不到图纸：" + source)

        let! result = XhXdataRunner.runAsync (XhXdataRunner.Show filter) source
        Report.line output "源图" source
        Report.line output "块" filter
        Report.line output "退出码/跑完" (sprintf "%d / %b" result.ExitCode result.ConsoleDone)

        for l in result.Lines |> Array.filter (fun l -> l.Contains "[AcadMgdHost] SHOW " || l.Contains "[AcadMgdHost] TV ") do
            Report.line output "TV" (l.Substring(l.IndexOf("[AcadMgdHost] ") + 14))

        Should.equal false result.TimedOut
        Should.equal 0 result.ExitCode
        Should.equal true result.ConsoleDone
        Report.conclusion output "已输出原始组码"
    }

    /// 独立复核：对磁盘上已落盘的原件跑 XH_XD_VERIFY（重开读 Xdata）。
    /// XUNITHOST_DWG=原件  XH_XD_RECIPE_FILE=recipe 文件路径
    [<GuardedFact>]
    member this.``独立复核 对磁盘原件重开读Xdata``() : Task = task {
        Report.title output "独立复核　对磁盘原件重开读 Xdata（不写不改）"

        let source =
            match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
            | null | "" -> ""
            | v -> v.Trim([| '"' |])
        if String.IsNullOrWhiteSpace source || not (File.Exists source) then Assert.Skip("没给源图：XUNITHOST_DWG")
        let fileName = Path.GetFileName source
        let recipeText = PidPorts.recipeFor fileName

        if String.IsNullOrWhiteSpace recipeText then Assert.Skip("该文件无 PidPorts 规则：" + fileName)

        Report.line output "原件" source
        Report.line output "文件" fileName
        let expect = recipeText.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries)
                     |> Array.filter (fun l -> not (l.StartsWith "#")) |> Array.length

        let! result = XhXdataRunner.runAsync (XhXdataRunner.Verify recipeText) source
        let vOKs = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/OK ")
        let vFails = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")

        Report.line output "退出码/跑完" (sprintf "%d / %b" result.ExitCode result.ConsoleDone)
        Report.line output "期望/OK/FAIL" (sprintf "%d / %d / %d" expect vOKs.Length vFails.Length)
        for l in vFails do
            Report.line2 output "FAIL" "" (l.Replace("[AcadMgdHost] ", ""))

        Should.equal false result.TimedOut
        Should.equal 0 result.ExitCode
        Should.equal true result.ConsoleDone
        Should.equal expect vOKs.Length
        Should.equal 0 vFails.Length
        Report.conclusion output (sprintf "通过：磁盘原件 %s 重开读到 %d 块 Xdata，0 FAIL" (Path.GetFileName source) vOKs.Length)
    }

    /// 批量执行：遍历 5 个 DWG 写 Xdata。默认预演（只写副本、不拷回）；
    /// XH_XD_COMMIT=1 才备份原件并拷回。
    [<GuardedFact>]
    member this.``五份DWG批量写入Xdata 预演与落盘``() : Task = task {
        Report.title output "五份 DWG 批量写 Xdata　BLOCK_RECORD / PID_PORTS"

        let dir = @"C:\Application Data\AutoCAD\Cuishengli PnID"
        let allFiles =
            [ "Cuishengli pipe component.dwg"
              "Cuishengli Actuators.dwg"
              "Cuishengli Instruments.dwg"
              "Cuishengli PnID Symbol Library.dwg"
              "Non Engineering Items.dwg" ]
        // XH_XD_FILES 用竖线分隔文件名；不设=全部 5 份
        let files =
            match Environment.GetEnvironmentVariable "XH_XD_FILES" with
            | null | "" -> allFiles
            | v ->
                let sel = v.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> Set.ofArray
                allFiles |> List.filter (fun f -> sel.Contains f)

        let commit = Environment.GetEnvironmentVariable "XH_XD_COMMIT" = "1"
        let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"
        Report.line output "模式" (if commit then "COMMIT 落盘（备份+拷回）" else "预演（只写副本）")
        Report.line output "时间戳" stamp

        let mutable totalOk = 0
        let mutable totalBad = 0
        let mutable touched = 0

        for file in files do
            let source = Path.Combine(dir, file)
            let recipe = PidPorts.recipeFor file
            let expect = PidPorts.countFor file

            Report.line2 output file "规则块数" (string expect)

            if not (File.Exists source) then
                Report.line2 output file "状态" "源图不存在，跳过"
            elif String.IsNullOrWhiteSpace recipe then
                Report.line2 output file "状态" "无规则，跳过"
            else
                let! result = XhXdataRunner.runAsync (XhXdataRunner.Write recipe) source
                let oks = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] OK ")
                let fails = result.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] FAIL " || l.StartsWith "[AcadMgdHost] MISS ")
                totalOk <- totalOk + oks.Length
                totalBad <- totalBad + fails.Length

                Report.line2 output file "退出码/超时" (sprintf "%d / %b" result.ExitCode result.TimedOut)
                Report.line2 output file "OK/FAIL" (sprintf "%d / %d" oks.Length fails.Length)
                Report.line2 output file "跑完" (string result.ConsoleDone)

                for l in fails do
                    Report.line2 output file "FAIL" (l.Replace("[AcadMgdHost] ", ""))

                let writeGood =
                    not result.TimedOut && result.ExitCode = 0 && result.ConsoleDone
                    && oks.Length = expect && fails.Length = 0

                // 独立持久化验证：全新进程重开副本，确认 Xdata 真的落进 DWG 文件
                let mutable verifyOk = 0
                let mutable verifyBad = 0

                if writeGood then
                    let! vr = XhXdataRunner.runAsync (XhXdataRunner.Verify recipe) result.Copy
                    let vOKs = vr.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/OK ")
                    let vFails = vr.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] V/FAIL " || l.StartsWith "[AcadMgdHost] V/NONE ")
                    verifyOk <- vOKs.Length
                    verifyBad <- vFails.Length
                    Report.line2 output file "重开核验 OK/FAIL" (sprintf "%d / %d" vOKs.Length vFails.Length)
                    Report.line2 output file "核验跑完" (string vr.ConsoleDone)

                    for l in vFails do
                        Report.line2 output file "V/FAIL" (l.Replace("[AcadMgdHost] ", ""))

                let allGood = writeGood && verifyOk = expect && verifyBad = 0

                if not allGood then
                    Report.line2 output file "状态" "核对不过，原件不动"
                else
                    touched <- touched + 1

                    if commit then
                        let backup = source.Replace(".dwg", "-bak" + stamp + ".dwg")
                        File.Copy(source, backup, true)
                        File.Copy(result.Copy, source, true)
                        Report.line2 output file "备份" backup
                        Report.line2 output file "状态" ("已落盘 " + DateTime.Now.ToString "HH:mm:ss")
                    else
                        Report.line2 output file "状态" ("预演通过，副本在 " + result.Copy)

        Report.line output "合计 OK" (string totalOk)
        Report.line output "合计 FAIL" (string totalBad)
        Report.line output "可落盘份数" (string touched)
        Should.equal 0 totalBad
        Should.equal true (totalOk > 0)
        Report.conclusion output (sprintf "%s：%d 份 / %d 块 OK，0 FAIL" (if commit then "落盘" else "预演") touched totalOk)
    }


    /// 清理块定义上的系统 Xdata，只保留 PID_PORTS。
    /// 【已停用】2026-11-17 实测：AcDbDynamicBlockGUID/ETag/TrueName 是 AutoCAD
    /// 动态块内部维护的 Xdata，.NET 的 XData API（含设为 null）删不掉——事务内
    /// 读回仍在，保存后更会被自动重建。强行用 DXF 往返强删风险大，用户决定保持
    /// DWG 现状，只在导出报告里过滤掉这些系统应用。此 Fact 保留作踩坑记录。
    [<GuardedFact>]
    member this.``清理系统Xdata 只保留PID_PORTS``() : Task = task {
        Assert.Skip("系统 Xdata 由 AutoCAD 动态块内部维护，API 不可删；已改为报告层过滤")
        Report.title output "清理块定义系统 Xdata（只保留 PID_PORTS）"

        let dir = @"C:\Application Data\AutoCAD\Cuishengli PnID"
        let commit = Environment.GetEnvironmentVariable "XH_XD_COMMIT" = "1"
        let stamp = DateTime.Now.ToString "yyyyMMddHHmmss"
        let rawFiles = Environment.GetEnvironmentVariable "XH_XD_FILES"
        let files =
            if String.IsNullOrWhiteSpace rawFiles then [ "Cuishengli pipe component.dwg" ]
            else rawFiles.Split([| '|' |], StringSplitOptions.RemoveEmptyEntries) |> Array.toList

        let sysApps = [ "AcDbDynamicBlockGUID"; "AcDbBlockRepETag"; "AcDbDynamicBlockTrueName" ]
        let mutable totalRemoved = 0
        let mutable totalBad = 0

        for file in files do
            let source = Path.Combine(dir, file)
            if not (File.Exists source) then
                Report.line2 output file "状态" "源图不存在，跳过"
            else
                Report.line2 output file "模式" (if commit then "落盘" else "预演")
                let! stripped = XhXdataRunner.runAsync XhXdataRunner.Strip source
                let stripLines = stripped.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] STRIP|")
                let stripErrs = stripped.Lines |> Array.filter (fun l -> l.StartsWith "[AcadMgdHost] STRIPERR")
                let doneLine =
                    stripped.Lines |> Array.tryFind (fun l -> l.StartsWith "[AcadMgdHost] strip|DONE|")
                    |> Option.defaultValue ""
                Report.line2 output file "清理明细" (sprintf "改 %d 块，删应用：%s" stripLines.Length (String.Join("; ", stripLines |> Array.map (fun l -> l.Replace("[AcadMgdHost] STRIP|", "")))))
                Report.line2 output file "清理跑完" (string stripped.ConsoleDone)
                Report.line2 output file "结果行" doneLine

                // 读回：SHOW 全部块，统计 1001 各应用
                let! shown = XhXdataRunner.runAsync (XhXdataRunner.Show "*") stripped.Copy
                let tvLines =
                    shown.Lines
                    |> Array.choose (fun l ->
                        if l.StartsWith "[AcadMgdHost] TV|1001|" then Some (l.Replace("[AcadMgdHost] TV|1001|", "").Trim())
                        else None)
                let pid = tvLines |> Array.filter (fun v -> v = "PID_PORTS") |> Array.length
                let sys = tvLines |> Array.filter (fun v -> sysApps |> List.exists (fun a -> v = a)) |> Array.length
                let other = tvLines.Length - pid - sys
                Report.line2 output file "读回 1001" (sprintf "PID_PORTS=%d 系统=%d 其它=%d" pid sys other)
                Report.line2 output file "核对" (sprintf "系统残留应为0，实际=%d" sys)

                let good = stripped.ConsoleDone && stripErrs.Length = 0 && sys = 0 && pid > 0
                if not good then
                    Report.line2 output file "状态" "核对不过，原件不动"
                    totalBad <- totalBad + 1
                else
                    totalRemoved <- totalRemoved + stripLines.Length
                    if commit then
                        let backup = source.Replace(".dwg", "-bak" + stamp + ".dwg")
                        File.Copy(source, backup, true)
                        File.Copy(stripped.Copy, source, true)
                        Report.line2 output file "备份" backup
                        Report.line2 output file "状态" ("已落盘 " + DateTime.Now.ToString "HH:mm:ss")
                    else
                        Report.line2 output file "状态" ("预演通过，副本在 " + stripped.Copy)

        Should.equal 0 totalBad
        Report.conclusion output (sprintf "%s：%d 份，清掉 %d 块的系统 Xdata，0 FAIL" (if commit then "落盘" else "预演") files.Length totalRemoved)
    }

    /// 诊断：整体清空某块 XData，看系统应用是否可删。
    [<GuardedFact>]
    member this.``诊断 整体清空块XData看系统应用``() : Task = task {
        Report.title output "诊断 XData<-null 系统应用是否可删"
        let source = @"C:\Application Data\AutoCAD\Cuishengli PnID\Cuishengli pipe component.dwg"
        let bn =
            match Environment.GetEnvironmentVariable "XH_XD_BLOCKS" with
            | null | "" -> "Gate Valve"
            | v -> v
        let! r = XhXdataRunner.runAsync (XhXdataRunner.Clear bn) source
        let clr = r.Lines |> Array.filter (fun l -> l.Contains "CLR|")
        for l in clr do Report.line output "CLR" (l.Replace("[AcadMgdHost] ", ""))
        Report.line output "跑完" (string r.ConsoleDone)
    }
