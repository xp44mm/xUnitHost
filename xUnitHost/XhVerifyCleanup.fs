/// 复核副本收摊：只关 xUnitHost 工作目录下的 verify*.dwg 临时副本，真图与用户文档原样留着。
/// 懒汉式关闭：默认不跑；副本攒多了（文件太多）才单独跑这一条，关闭动作自成一 Fact。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open AutoCADHost
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

module internal VerifyCopies =

    /// 只认 %TEMP%\xUnitHost-* 下、名字以 verify 开头的 .dwg；真图和用户文件一律不碰
    let isVerifyCopy (fullName: string) =
        let dir = Path.GetDirectoryName fullName
        let name = Path.GetFileName fullName

        not (String.IsNullOrEmpty dir)
        && name.StartsWith("verify", StringComparison.OrdinalIgnoreCase)
        && name.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase)
        && Path.GetFileName(dir).StartsWith("xUnitHost-", StringComparison.OrdinalIgnoreCase)

type XhVerifyCleanupTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``复核副本 关闭全部临时图纸``() : Task = task {
        Report.title output "复核副本　关闭全部临时图纸"

        let pidText =
            match Environment.GetEnvironmentVariable "XUNITHOST_ACAD_PID" with
            | null
            | "" -> ""
            | value -> value.Trim([| '"' |])

        if pidText = "" then Assert.Skip("要设 XUNITHOST_ACAD_PID")

        let! app = AutoCADTask.GetApplicationAsync(int pidText)

        let targets =
            STA.run(fun () ->
                [ for i in 0 .. int app.Documents.Count - 1 do
                      let d = app.Documents.Item(i) :> IAcadDocument
                      if VerifyCopies.isVerifyCopy d.FullName then
                          yield d ])

        Report.line2 output "清点" "待关副本" (string targets.Length)

        for d in targets do
            let path = d.FullName
            do! AutoCADTask.closeDrawingAsync 15000 d
            Report.line output "已关" path

        let remain =
            STA.run(fun () ->
                [ for i in 0 .. int app.Documents.Count - 1 do
                      yield (app.Documents.Item(i) :> IAcadDocument).FullName ])

        Report.line2 output "剩余文档" "数量" (string remain.Length)

        for r in remain do
            Report.line output "在开" r

        Report.conclusion output "通过：复核副本已关闭，真图与用户文档保留"
    }
