/// Word 的挂回闸门：PID 不合格就地拒绝，绝不退化成「起一个给你」。
///
/// 离线跑，不碰 COM、不启任何 Office 进程：
///   WordTest.exe -method "*PID 闸门*" -noColor -showLiveOutput
///
/// 2026-11-13 删掉 GeneralAppInfo 后，挂回改成「只认 pid」（与 Excel / AutoCAD 同形）：
/// 前置闸门同步判、不合格立刻交回已完成且 faulted 的 Task，连 STA 队列都不排。
/// PowerPoint 那半已拆到 PowerPointTest（同步 `Result` 版）。
namespace WordTest

open System
open System.Diagnostics
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

/// 期待 faulted：把异常原样交回，没抛就是这条 Fact 写错了
module internal GateCheck =

    let fault (work: Task) : exn =
        let mutable caught: exn option = None

        try
            work.GetAwaiter().GetResult()
        with ex ->
            caught <- Some ex

        match caught with
        | Some ex -> ex
        | None -> failwith "居然没抛异常"

type AttachGateTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``Word 挂回 PID 闸门 不合格就地拒绝``() : Task = task {
        Report.title output "Word 挂回　PID 闸门（不碰 COM）"

        let me = Process.GetCurrentProcess().Id
        Report.line output "本进程 PID" (sprintf "%d（不是 WINWORD）" me)

        // Task 版：闸门不合格 → 已完成且 faulted，消息与同步版一致
        for pid in [ 0; me ] do
            let work = WordHost.WordTask.GetApplicationAsync pid

            Report.line
                output
                (sprintf "Word PID %d" pid)
                (sprintf "IsCompleted=%b IsFaulted=%b" work.IsCompleted work.IsFaulted)

            Should.equal true work.IsCompleted
            Should.equal true work.IsFaulted

            let ex = GateCheck.fault work
            Report.line2 output "Word" "异常" (sprintf "%s：%s" (ex.GetType().Name) ex.Message)
            Should.equal true (ex :? InvalidOperationException)

        Report.conclusion output "通过：闸门就地拒绝，不排 STA 队列、绝不新建"
    }
