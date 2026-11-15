/// 本测试项目自己的报告辅助：只留 accoreconsole 这几条 Fact 真正用到的函数。
///
/// 不链接 xUnitHost/Common.fs —— 文件物理放在哪个项目，就在哪个项目本地编译。
/// 主测试项目的 Common.fs 另有 Busy / Doc / Acad（COM 相关），这边用不上，不复制过来。
namespace AcadMgdHostXUnit

open System
open Xunit
open OsHost

/// 报告：标题一行 → 事实若干行 → 最后一行结论。
module internal Report =

    /// 当前同名进程的进程号集合（转给操作系统层，测试里少写一层名字）
    let procIds (name: string) : Set<int> = Process.ids name

    /// 中文按两格宽算，「标签」那一列在等宽字体里才对得齐
    let private displayWidth (s: string) =
        s |> Seq.sumBy(fun c -> if int c >= 0x2E80 then 2 else 1)

    let private pad (width: int) (s: string) = String(' ', max 2 (width - displayWidth s))

    let title (output: ITestOutputHelper) (text: string) =
        output.WriteLine ""
        output.WriteLine("■ {0}", text)
        output.WriteLine(String('-', 68))

    let line (output: ITestOutputHelper) (label: string) (text: string) =
        output.WriteLine("  {0}{1}{2}", label, pad 8 label, text)

    let line2 (output: ITestOutputHelper) (label: string) (sub: string) (text: string) =
        output.WriteLine("  {0}{1}{2}{3}{4}", label, pad 8 label, sub, pad 10 sub, text)

    let conclusion (output: ITestOutputHelper) (text: string) = line output "结论" text
