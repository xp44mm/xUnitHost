/// PowerPoint 的挂回闸门：PID 不合格就地拒绝，绝不退化成「起一个给你」。
///
/// 离线跑，不碰 COM、不启任何 Office 进程：
///   PowerPointTest.exe -method "*PID 闸门*" -noColor -showLiveOutput
///
/// 挂回是同步 `Result`（与 Word 的 Task 版不同）：前置闸门同步判，不合格立刻交回 `Error`，
/// 连 STA 队列都不排。Word 那半在同名文件里（WordTest）。
namespace PowerPointTest

open System
open System.Diagnostics
open Xunit
open FSharp.xUnit
open OsHost

type AttachGateTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``PowerPoint 挂回 PID 闸门 不合格就地拒绝``() : unit =
        Report.title output "PowerPoint 挂回　PID 闸门（不碰 COM）"

        let me = Process.GetCurrentProcess().Id
        Report.line output "本进程 PID" (sprintf "%d（不是 POWERPNT）" me)

        // 同步 Result：闸门不合格一律 Error，消息要带清楚原因
        for pid in [ 0; -1; me ] do
            match PowerPointHost.Host.GetApplication pid with
            | Ok _ -> failwithf "PID %d 居然挂上了" pid
            | Error message ->
                Report.line2 output "PowerPoint" (sprintf "PID %d" pid) message
                Should.equal true (message.Length > 0)

        Report.conclusion output "通过：闸门就地拒绝，不排 STA 队列、绝不新建"
