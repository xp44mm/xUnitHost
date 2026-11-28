/// Word 的 ROT 前缀：`!WordVSTO.Instance.<pid>` 固化在本 host 里，别人的登记名不认；
/// 再加一条端到端：把自己按这个前缀登记进 ROT，枚举回来能认出 pid。
///
/// 从 OsTest 搬来（验的是 `WordHost.Rot` 的行为，不是 `OsHost.Rot` 通用层）。
/// 通用切/拼在 OsTest/RotTest.fs；PowerPoint 的那半在 PowerPointTest/RotPrefixTest.fs。
///
/// 离线跑，不碰 Office、不启任何进程（只在 ROT 里登记一条自己的名字再撤掉）：
///   WordTest.exe -method "*ROT 前缀*" -noColor -showLiveOutput
namespace WordTest

open System
open System.Diagnostics
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type RotPrefixTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``ROT 前缀：只认 Word 自己的前缀``() : unit =
        Report.title output "ROT　Word 前缀"

        let pid = WordHost.Rot.pidOf "!WordVSTO.Instance.27232"

        Report.line2 output "Word" "!WordVSTO.Instance.27232" (sprintf "%A" pid)
        Should.equal (Some 27232) pid
        Should.equal None (WordHost.Rot.pidOf "!ExcelVSTO.Instance.27232")
        Should.equal None (WordHost.Rot.pidOf "!PowerPointVSTO.Instance.27232")
        Should.equal (Some "!WordVSTO.Instance.27232") (WordHost.Rot.nameOf 27232)

        Report.conclusion output "通过：前缀由 Word 自己固化，别家的登记名不会被认成本家的"

    [<GuardedFact>]
    member this.``ROT 前缀：按 Word 前缀登记一次，枚举回来能认出 pid``() : Task =
        task {
            Report.title output "ROT　端到端登记（自己按 Word 前缀登记 → 从枚举认回）"

            let me = Process.GetCurrentProcess().Id
            let wanted = WordHost.Rot.nameOf me

            Report.line2 output "本进程" (sprintf "pid %d" me) (sprintf "按 Word 前缀应叫 %A" wanted)
            Should.equal true wanted.IsSome

            let found =
                STA.here (fun () ->
                    let name = wanted.Value

                    match Com.register name (obj ()) with
                    | Error message ->
                        Report.line2 output "登记" name ("失败：" + message)
                        None
                    | Ok cookie ->
                        try
                            Report.line2 output "登记" name (sprintf "cookie=%d" cookie)

                            Com.runningEntries ()
                            |> List.tryFind(fun (entry, _) -> entry = name)
                            |> Option.bind(fun (entry, _) -> WordHost.Rot.pidOf entry)
                        finally
                            Com.revoke cookie)

            Report.line2 output "枚举回来" (sprintf "pid %d" me) (sprintf "%A" found)
            Should.equal (Some me) found

            Report.conclusion output "通过：登记名带自家前缀，枚举回来能原样认回本进程 pid"
        }
