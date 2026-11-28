/// PowerPoint 的 ROT 前缀：`!PowerPointVSTO.Instance.<pid>` 固化在本 host 里，别人的登记名不认。
///
/// 从 OsTest → WordTest → 本项目一路搬来：断言谁的行为，就住在谁的测试项目里。
/// `OsHost.Rot` 的通用切/拼在 OsTest；Word 的那半在 WordTest/RotPrefixTest.fs。
///
/// 离线跑，不碰 COM、不启任何 Office 进程：
///   PowerPointTest.exe -method "*ROT 前缀*" -noColor -showLiveOutput
namespace PowerPointTest

open Xunit
open FSharp.xUnit
open OsHost

type RotPrefixTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``ROT 前缀：只认 PowerPoint 自己的前缀``() : unit =
        Report.title output "ROT　PowerPoint 前缀"

        let pid = PowerPointHost.Rot.pidOf "!PowerPointVSTO.Instance.27232"

        Report.line2 output "PowerPoint" "!PowerPointVSTO.Instance.27232" (sprintf "%A" pid)
        Should.equal (Some 27232) pid
        Should.equal None (PowerPointHost.Rot.pidOf "!WordVSTO.Instance.27232")
        Should.equal None (PowerPointHost.Rot.pidOf "!ExcelVSTO.Instance.27232")
        Should.equal (Some "!PowerPointVSTO.Instance.27232") (PowerPointHost.Rot.nameOf 27232)

        Report.conclusion output "通过：前缀由 PowerPoint 自己固化，别家的登记名不会被认成本家的"
