/// 只读读出「1113二噁英催化剂问题(群有答疑).docx」全文，供设计输入取值。
/// 独立模式：一次进程、一个实例，读完关掉自己的实例，不保存任何东西。
namespace XUnitHost

open System
open Xunit
open FSharp.xUnit

type ScrDocReadTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``赛科答疑文档 只读读全文``() =
        let file = @"C:\崔胜利\群有\赛科化工SCR\1113二噁英催化剂问题(群有答疑).docx"
        Report.title output "赛科答疑文档：只读读全文"

        if not (IO.File.Exists file) then
            Assert.Skip("文档不在： " + file)

        Report.line output "文件" file
        let text = Report.ok (WordHost.Host.execQuery(fun app -> WordHost.DocIO.readText app file))
        let lines = text.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries)
        Report.line output "行数" (sprintf "%d" lines.Length)

        for line in lines do
            if not (String.IsNullOrWhiteSpace line) then
                output.WriteLine("  " + line.Trim())

        Report.conclusion output "读完即关，未保存"
