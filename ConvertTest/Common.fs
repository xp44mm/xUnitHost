/// 测试项目前部的公用件：批量转换（Word / Excel / PowerPoint 三家） 这条线要反复用的杂活，只留这一份。
///
///   · `Report` —— 把发生的事写成报告。**写进 `output` 的那份就是交回给人的返回信息**。
///
/// 操作系统功课（线程、进程账本、窗口 → 进程号、时间）在 `OsHost` 里；本项目不引其他 Test 项目。
namespace ConvertTest

open System
open System.Diagnostics
open System.IO
open System.Threading
open System.Threading.Tasks
open Xunit
open OsHost

/// 报告：标题一行 → 事实若干行 → 最后一行结论。
module internal Report =

    /// 当前同名进程的进程号集合（转给操作系统层，测试里少写一层名字）
    let procIds (name: string) : Set<int> = Process.ids name

    /// Word 正文末尾带段落标记，读回来统一去掉
    let marks = [| '\r'; '\a'; '\n'; ' ' |]

    /// 「第二个进程」就是**这个测试程序自己**：再起一份、只跑其中那一条 Fact。
    /// 所以要的是自己的可执行文件 —— 不用去目录里翻别人的 exe，更不用为「另一个进程」另编一个程序。
    let selfExe () : string =
        match Environment.ProcessPath with
        | null
        | "" -> Path.Combine(AppContext.BaseDirectory, "ConvertTest.exe")
        | path -> path

    /// Result 拆开：失败就把原因当异常抛出去（测试里 Error 就是失败）
    let ok (result: Result<'T, string>) : 'T =
        match result with
        | Ok value -> value
        | Error message -> failwith message

    /// 等一个 Task 拿结果：失败就抛它自己带的异常（信息原样，不再包一层）。
    /// **只能在固定 STA 线程之外等** —— 在 `Sta.run` 的活儿里等，等于自己等自己，会死锁；
    /// 那种场合要用 `Sta.runAsync` 交回 Task，让调用方在外面等。
    let await (work: Task<'T>) : 'T = work.GetAwaiter().GetResult()

    /// 本地时间 → Unix 毫秒（和地址里的算法一致，用来核对「最后保存」那一刻）
    let unixMs (t: DateTime) : int64 = Clock.unixMs t

    /// Unix 毫秒 → 人能读的时刻（报告里不摆裸时间戳）
    let clock (ms: int64) : string = Clock.show ms

    /// 这几个 Fact 要求「自己从零起一个实例」：机器上已经有同类进程在跑就没法做
    /// （也绝不能去碰你手上的那份图纸/工作簿）。这种情况直接跳过，别报失败。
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

