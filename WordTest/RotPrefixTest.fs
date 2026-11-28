/// 各家的 ROT 前缀：前缀固化在各 host 项目里，别人的登记名不会被认成本家的。
///
/// 从 OsTest 搬来 —— 这验的是 `WordHost.Rot` / `PowerPointHost.Rot` 的行为，不是 OsHost 通用层的行为，
/// 所以跟 Word / PowerPoint 自己的 Fact 住在一起；OsTest 只留 `OsHost.Rot` 的通用切/拼。
///
/// 离线跑，不碰 Office、不启任何进程（只在 ROT 里登记一条自己的名字再撤掉）：
///   WordTest.exe -method "*各家 ROT 前缀*" -noColor -showLiveOutput
namespace WordTest

open System
open System.Diagnostics
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open OsHost

type RotPrefixTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``各家 ROT 前缀：固化在前缀里，别人的名字不认``() : unit =
        Report.title output "ROT　各家前缀（Word / PowerPoint）"

        // Word：只认 !WordVSTO.Instance.<pid>
        let word = WordHost.Rot.pidOf "!WordVSTO.Instance.27232"

        Report.line2 output "Word" "!WordVSTO.Instance.27232" (sprintf "%A" word)
        Should.equal (Some 27232) word
        Should.equal None (WordHost.Rot.pidOf "!ExcelVSTO.Instance.27232")
        Should.equal None (WordHost.Rot.pidOf "!PowerPointVSTO.Instance.27232")
        Should.equal (Some "!WordVSTO.Instance.27232") (WordHost.Rot.nameOf 27232)

        // PowerPoint：只认 !PowerPointVSTO.Instance.<pid>
        let ppt = PowerPointHost.Rot.pidOf "!PowerPointVSTO.Instance.27232"

        Report.line2 output "PowerPoint" "!PowerPointVSTO.Instance.27232" (sprintf "%A" ppt)
        Should.equal (Some 27232) ppt
        Should.equal None (PowerPointHost.Rot.pidOf "!WordVSTO.Instance.27232")
        Should.equal (Some "!PowerPointVSTO.Instance.27232") (PowerPointHost.Rot.nameOf 27232)

        Report.conclusion output "通过：前缀由各家固化，别人的登记名不会被认成本家的"

    [<GuardedFact>]
    member this.``各家 ROT 前缀：按 Word 前缀登记一次，枚举回来能认出 pid``() : Task =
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
