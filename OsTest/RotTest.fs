/// ROT 前缀的通用层：只做「切 / 拼」，不认任何一家。
/// 各家的前缀（`WordHost.Rot` / `PowerPointHost.Rot`）与端到端登记在 WordTest/RotPrefixTest.fs。
///
/// 离线跑，不碰 COM、不启任何进程：
///   OsTest.exe -method "*ROT 前缀*" -noColor -showLiveOutput
namespace OsTest

open Xunit
open FSharp.xUnit
open OsHost

type RotTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``ROT 前缀：通用层只做切与拼``() : unit =
        Report.title output "ROT　通用切 / 拼"

        // 只认「<前缀><pid>」这个形状，不碰 COM，也不知道前缀属于谁
        let cases =
            [ "!WordVSTO.Instance.27232", Some("!WordVSTO.Instance.", 27232)
              "!ExcelVSTO.Instance.8", Some("!ExcelVSTO.Instance.", 8)
              "!Foo", None
              "!Foo.", None
              "", None ]

        for name, expected in cases do
            let actual = OsHost.Rot.parse name
            Report.line2 output "parse" (sprintf "%A" name) (sprintf "%A" actual)
            Should.equal expected actual

        let built = OsHost.Rot.build "!WordVSTO.Instance." 27232
        Report.line2 output "build" "!WordVSTO.Instance. + 27232" (sprintf "%A" built)
        Should.equal (Some "!WordVSTO.Instance.27232") built
        Should.equal None (OsHost.Rot.build "!WordVSTO.Instance." 0)

        Report.conclusion output "通过：通用层按形状切 / 拼，不合法的一律 None"
