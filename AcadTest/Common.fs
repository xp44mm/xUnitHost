/// 测试项目前部的公用件：AutoCAD 这条线要反复用的杂活，只留这一份。
///
///   · `Report` —— 把发生的事写成报告。**写进 `output` 的那份就是交回给人的返回信息**。
///   · `Doc`    —— 动笔之前先认人：文件名 + 最后实质保存时间。
///   · `CopyHandoff` —— 复核副本交接：打开副本落路径，读副本按路径接手。
///   · `AccorePath`  —— accoreconsole 与目标图纸的入口地址（插件冒烟用）。
///
/// 操作系统功课（线程、进程账本、窗口 → 进程号、时间）在 `OsHost` 里；本项目不引其他 Test 项目。
namespace AcadTest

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
        | "" -> Path.Combine(AppContext.BaseDirectory, "AcadTest.exe")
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

/// 认人：动手之前先确认「这就是我要改的那一份」。
/// 判据跟地址指纹一个道理 —— **文件名 + 最后实质保存时间**。
module internal Doc =

    /// 一份文档的身份
    type Identity =
        { Name: string
          /// 文档落在磁盘上的目录；空 = 还没落盘（就是这次新建的临时文档）
          Path: string
          /// 磁盘上那份的最后写入时刻；没落盘为 None
          SavedAt: DateTime option }

    /// 取 COM 属性，取不到就给默认值（新建文档有些属性会抛）
    let private safeGet (get: unit -> 'T) (fallback: 'T) : 'T =
        try
            let value = get ()

            if isNull (box value) then fallback else value
        with _ ->
            fallback

    /// 取身份。`path` 为空 = 还没落到磁盘上。
    let identify (fullName: string) (path: string) : Identity =
        let savedAt =
            if String.IsNullOrEmpty path || not (File.Exists fullName) then
                None
            else
                Some(File.GetLastWriteTime fullName)

        { Name = (if String.IsNullOrEmpty fullName then "（还没有名字）" else fullName)
          Path = path
          SavedAt = savedAt }

    /// 报告里那句话
    let describe (id: Identity) =
        match id.SavedAt with
        | None -> sprintf "「%s」还没落盘（最后保存 —）" id.Name
        | Some t -> sprintf "「%s」最后保存 %s" id.Name (t.ToString "yyyy-MM-dd HH:mm:ss")

    /// 从 COM 对象上取身份（Word 的 doc / Excel 的 book / AutoCAD 的 doc 都是这么问）
    let ofCom (fullName: unit -> string) (path: unit -> string) : Identity =
        identify (safeGet fullName "") (safeGet path "")

    /// **只允许往「没落盘的新文档」里写**。落到磁盘上的一律停手 ——
    /// 那是用户手上的文件，写进去就是把别人的东西弄脏了。
    let ensureFresh (what: string) (id: Identity) =
        match id.SavedAt with
        | Some _ ->
            failwithf "停手：%s %s 是磁盘上的文件，不是这次新建的临时文档，一个字都不写" what (describe id)
        | None -> ()

/// 复核副本交接：打开副本的 Fact 落一行路径，读副本的 Fact 按这一行接手。
/// 打开与读取分成两条 Fact，中间只传路径，不传 COM 句柄。
module internal CopyHandoff =

    let private pathOf (dir: string) = Path.Combine(dir, "verify.txt")

    /// 打开副本成功后落下副本绝对路径
    let save (dir: string) (copy: string) =
        Directory.CreateDirectory dir |> ignore
        File.WriteAllText(pathOf dir, copy + "\r\n", Text.UTF8Encoding(true))

    /// 接手副本路径；没跑过打开那一步就明确报错，不猜
    let load (dir: string) =
        let path = pathOf dir

        if not (File.Exists path) then
            failwithf "没有复核副本交接文件 %s，先跑「复制并打开复核副本」那一步" path

        File.ReadAllText(path).Trim()

/// accoreconsole 的两个入口地址：插件冒烟 / 合规守卫 Facts 只要这两样，
/// 不为此引用主机侧探针项目（DwgProbeHost 在 AccoreConsole 项目里）。
/// 环境变量口径与那边保持一致，同一台机器上换个控制台或换张图不用改两边。
module internal AccorePath =

    let console () =
        match Environment.GetEnvironmentVariable "XUNITHOST_ACCORECONSOLE" with
        | null
        | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        | value -> value.Trim([| '"' |])

    /// 目标图纸必须由调用方给出；没有内置客户图纸
    let targetDwg () =
        match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
        | null
        | "" -> ""
        | value -> value.Trim([| '"' |])

