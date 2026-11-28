/// 测试项目前部的公用件：accoreconsole 这条线要反复用的杂活，只留这一份。
///
///   · `Report` —— 把发生的事写成报告。**写进 `output` 的那份就是交回给人的返回信息**。
///
/// Office 会话、COM 忙重试、文档认人、副本交接这些与 accoreconsole 无关的件不在这里：
/// 它们留在 xUnitHost（Word/Excel/acad.exe COM 那条线），本项目不引 WordHost / ExcelHost / PowerPointHost。
namespace AccoreConsoleTest

open System
open System.Diagnostics
open Xunit
open OsHost

/// 报告：标题一行 → 事实若干行 → 最后一行结论。
module internal Report =

    /// 当前同名进程的进程号集合（转给操作系统层，测试里少写一层名字）
    let procIds (name: string) : Set<int> = Process.ids name

    /// 这几个 Fact 要求「自己从零起一个实例」：机器上已经有 accoreconsole 在跑就没法做。
    /// 这种情况直接跳过，别报失败，也不去动别人的进程。
    let requireClean (image: string) : unit =
        let running = procIds image

        if not running.IsEmpty then
            let ids = running |> Set.toList |> List.map string |> String.concat ", "

            Assert.Skip(
                sprintf
                    "本机已经有 %s 在跑（pid %s），这个 Fact 要从零起一个实例；先关掉它再跑"
                    image
                    ids
            )

    /// 中文按两格宽算，「标签」那一列在等宽字体里才对得齐
    let private displayWidth (s: string) =
        s |> Seq.sumBy(fun c -> if int c >= 0x2E80 then 2 else 1)

    let private pad (width: int) (s: string) = String(' ', max 2 (width - displayWidth s))

    /// 报告标题
    let title (output: ITestOutputHelper) (text: string) =
        output.WriteLine ""
        output.WriteLine("■ {0}", text)
        output.WriteLine(String('-', 68))

    /// 报告里的一行：`  标签   内容`
    let line (output: ITestOutputHelper) (label: string) (text: string) =
        output.WriteLine("  {0}{1}{2}", label, pad 8 label, text)

    /// 二级行：`  标签   子标签   内容`
    let line2 (output: ITestOutputHelper) (label: string) (sub: string) (text: string) =
        output.WriteLine("  {0}{1}{2}{3}{4}", label, pad 8 label, sub, pad 10 sub, text)

    /// 一句话结论（放最后一行）
    let conclusion (output: ITestOutputHelper) (text: string) = line output "结论" text
