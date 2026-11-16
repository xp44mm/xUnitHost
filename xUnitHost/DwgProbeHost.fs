/// DWG 离线探针（**主机侧驱动**）：把「用 accoreconsole 无头读一张图纸」固定成一件可复用的事。
///
///   复制副本到 %TEMP% → 生成 .lsp/.scr → accoreconsole /i + /s → 报告落盘 → 解析成表。
///   原件只读；不碰用户开着的 acad.exe；整条链只依赖 accoreconsole.exe。
///
/// 【为什么归在 xUnitHost，而不是 AcadMgdHost.dll】
///   这是**主机侧**代码：运行在你自己的进程里，负责「另起一个 accoreconsole.exe」；
///   而 AcadMgdHost.dll 是「被 accoreconsole NETLOAD 加载」的插件，方向正好相反。
///   插件是 netstandard2.0、只引用 acdbmgd/accoremgd、明确不引用 OsHost；
///   这一份却要用 OsHost.TextFile 和 .NET 5+ 的 WaitForExitAsync，编进插件既编不过也不该编。
///   归属：物理就在 xUnitHost/ 目录，由 xUnitHost.fsproj 的 <Compile Include="DwgProbeHost.fs" /> 本地编译；
///   不用 Link 链接到别的项目，插件 fsproj 完全不登记它。
///   合规守卫 CoreGuard 断言插件的 <Compile> 清单里不得出现本文件。
///
/// 【为什么和 Office 的 Fact 住在同一个 exe】
///   跨软件传数据是常事（Excel 里读出的参数直接拿去画 DWG），同进程就是一个 task {} 顺序调用，
///   不用跨进程传。这里只起外部 accoreconsole 进程，与本进程加载的 AutoCAD COM Interop 互不相干。
///
/// 内建避开几个已踩过的坑：
///   · LISP 里 (load ...) / (open ...) 的路径必须用正斜杠（反斜杠会被吃掉，LOAD 失败）；
///   · .lsp 与 .scr 都写纯 ASCII + CRLF 且无 BOM（AutoCAD 2020 按本地 ANSI 读）；
///   · accoreconsole 的 stdout 是 UTF-16LE，重定向时按原始字节落盘，别按 cp936 解；
///   · report.txt 由 (write-line) 用本地 ANSI 写，交给 OsHost.TextFile 认编码。
///
/// 报告分段一律是「=== 段名 ===」独占一行；实体每行一条 (entget ...) 关联表。
namespace XUnitHost

open System
open System.Collections.Generic
open System.Diagnostics
open System.Globalization
open System.IO
open System.Text
open System.Text.RegularExpressions
open System.Threading.Tasks
open OsHost

module DwgProbe =

    // ───────────────────────── 报告解析（纯函数，离线可测） ─────────────────────────

    type Sections =
        { Header: string list
          Ltypes: string list
          Layers: string list
          Blocks: string list
          Entities: string list
          Count: int option }

    type Entity =
        { Kind: string
          Linetype: string
          Layer: string
          Color: string
          Text: string
          /// INSERT 引用的块名（组码 2）；非 INSERT 为空
          BlockName: string
          X: float option
          Y: float option }

    let private clean (s: string) = s.Trim().Trim([| '"' |])

    /// 「=== 段名 ===」→ 段名；COUNT 行的段名是「COUNT 145」，数字由 count 单独认。
    let private marker (line: string) =
        let s = line.Trim()

        if s.StartsWith("=== ", StringComparison.Ordinal) && s.EndsWith(" ===", StringComparison.Ordinal) then
            Some(s.Substring(4, s.Length - 8))
        else
            None

    let parse (lines: string seq) : Sections =
        let bag = Dictionary<string, ResizeArray<string>>(StringComparer.Ordinal)
        let mutable current = ""

        for line in lines do
            match marker line with
            | Some name ->
                current <- name

                if not (bag.ContainsKey name) then
                    bag.[name] <- ResizeArray<string>()
            | None ->
                if current <> "" && not (String.IsNullOrWhiteSpace line) then
                    bag.[current].Add line

        let get name =
            match bag.TryGetValue name with
            | true, rows -> List.ofSeq rows
            | _ -> []

        let count =
            bag.Keys
            |> Seq.tryPick (fun name ->
                let m = Regex.Match(name, @"^COUNT (\d+)$")
                if m.Success then Some(int m.Groups.[1].Value) else None)

        { Header = get "HEADER"
          Ltypes = get "LTYPE TABLE"
          Layers = get "LAYER TABLE"
          Blocks = get "BLOCK TABLE"
          Entities = get "MODELSPACE ENTITIES"
          Count = count }

    /// 从一条 (entget ...) 关联表里取组码。字符串值会带引号，统一去掉。
    let private group (code: string) (line: string) : string option =
        let m = Regex.Match(line, @"\(" + code + @" \. ([^)]*)\)")
        if m.Success then Some(clean m.Groups.[1].Value) else None

    let private coordinate (index: int) (line: string) : float option =
        let m = Regex.Match(line, @"\(10\s+(-?[0-9.eE+-]+)\s+(-?[0-9.eE+-]+)")

        if m.Success then
            match Double.TryParse(m.Groups.[index + 1].Value, NumberStyles.Float, CultureInfo.InvariantCulture) with
            | true, v -> Some v
            | _ -> None
        else
            None

    let parseEntity (line: string) : Entity option =
        match group "0" line with
        | None -> None
        | Some kind ->
            Some
                { Kind = kind
                  Linetype = group "6" line |> Option.defaultValue "(ByLayer)"
                  Layer = group "8" line |> Option.defaultValue "(ByLayer)"
                  Color = group "62" line |> Option.defaultValue "(ByLayer)"
                  Text = group "1" line |> Option.defaultValue ""
                  BlockName = group "2" line |> Option.defaultValue ""
                  X = coordinate 0 line
                  Y = coordinate 1 line }

    let entities (s: Sections) : Entity list = s.Entities |> List.choose parseEntity

    let tally (xs: string seq) : (string * int) list =
        xs |> Seq.countBy id |> Seq.sortByDescending snd |> List.ofSeq

    /// tblnext 的行里 (2 . 名字) 就是表名
    let private tableName (row: string) =
        let m = Regex.Match(row, @"\(2 \. ([^)]+)\)")
        if m.Success then Some(clean m.Groups.[1].Value) else None

    let names (rows: string list) : string list = rows |> List.choose tableName

    let describeLtype (row: string) : string =
        let name = tableName row |> Option.defaultValue "?"
        let desc = Regex.Match(row, @"\(3 \. ([^)]*)\)")
        let length = Regex.Match(row, @"\(40 \. ([^)]*)\)")

        sprintf
            "%s　%s　段长 %s"
            name
            (if desc.Success then clean desc.Groups.[1].Value else "—")
            (if length.Success then clean length.Groups.[1].Value else "—")

    let describeLayer (row: string) : string =
        let name = tableName row |> Option.defaultValue "?"
        let lt = Regex.Match(row, @"\(6 \. ([^)]*)\)")
        let color = Regex.Match(row, @"\(62 \. ([^)]*)\)")

        sprintf
            "%s　线型 %s　色 %s"
            name
            (if lt.Success then clean lt.Groups.[1].Value else "—")
            (if color.Success then clean color.Groups.[1].Value else "—")

    // ───────────────────────── 无头 accoreconsole ─────────────────────────

    type ProbeResult =
        { Source: string
          Copy: string
          Work: string
          Script: string
          Lisp: string
          ReportPath: string
          StdoutPath: string
          StderrPath: string
          ExitCode: int
          TimedOut: bool
          Encoding: string
          Lines: string[]
          ConsoleEncoding: string
          ConsoleTail: string
          /// stdout 里能看到 LISP 自己打印的收尾标记 = 脚本确实跑完了
          ConsoleDone: bool
          Sections: Sections }

    let consolePath () =
        match Environment.GetEnvironmentVariable "XUNITHOST_ACCORECONSOLE" with
        | null
        | "" -> @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        | value -> value.Trim([| '"' |])

    /// 不给参数就用那张 PIP PIC001 图例当回归样本；命令行传进来的引号要剥掉。
    let targetDwg () =
        match Environment.GetEnvironmentVariable "XUNITHOST_DWG" with
        | null
        | "" -> @"C:\Application Data\AutoCAD\PID符号库\pipa-44.dwg"
        | value -> value.Trim([| '"' |])

    let private posix (path: string) = path.Replace('\\', '/')

    /// 对外（不 private）只为让离线 Fact 过语法闸门
    let lispSource (reportPath: string) =
        [ @"(progn"
          @"  (setq f (open ""XH_REPORT"" ""w""))"
          @"  (write-line ""=== HEADER ==="" f)"
          @"  (write-line (strcat ""DWGNAME="" (vl-princ-to-string (getvar ""DWGNAME""))) f)"
          @"  (write-line (strcat ""ACADVER="" (vl-princ-to-string (getvar ""ACADVER""))) f)"
          @"  (write-line (strcat ""INSUNITS="" (vl-princ-to-string (getvar ""INSUNITS""))) f)"
          @"  (write-line (strcat ""LTSCALE="" (vl-princ-to-string (getvar ""LTSCALE""))) f)"
          @"  (write-line ""=== LTYPE TABLE ==="" f)"
          @"  (setq lt (tblnext ""LTYPE"" T))"
          @"  (while lt"
          @"    (write-line (vl-princ-to-string lt) f)"
          @"    (setq lt (tblnext ""LTYPE"" nil)))"
          @"  (write-line ""=== LAYER TABLE ==="" f)"
          @"  (setq la (tblnext ""LAYER"" T))"
          @"  (while la"
          @"    (write-line (vl-princ-to-string la) f)"
          @"    (setq la (tblnext ""LAYER"" nil)))"
          @"  (write-line ""=== BLOCK TABLE ==="" f)"
          @"  (setq bk (tblnext ""BLOCK"" T))"
          @"  (while bk"
          @"    (write-line (vl-princ-to-string bk) f)"
          @"    (setq bk (tblnext ""BLOCK"" nil)))"
          @"  (write-line ""=== MODELSPACE ENTITIES ==="" f)"
          @"  (setq en (entnext))"
          @"  (setq n 0)"
          @"  (while en"
          @"    (write-line (vl-princ-to-string (entget en)) f)"
          @"    (setq n (1+ n))"
          @"    (setq en (entnext en)))"
          @"  (write-line (strcat ""=== COUNT "" (vl-princ-to-string n) "" ==="") f)"
          @"  (close f)"
          @"  (princ ""XH-DWGPROBE-DONE""))" ]
        |> String.concat "\r\n"
        |> fun text -> text.Replace("XH_REPORT", posix reportPath)

    let private scriptSource (lispPath: string) =
        [ "(setvar \"secureload\" 0)"
          "(setvar \"filedia\" 0)"
          sprintf "(load \"%s\")" (posix lispPath)
          "_.quit _y" ]
        |> String.concat "\r\n"

    /// accoreconsole 的 stdout 是 UTF-16LE 且**没有 BOM**：按字节认，别交给通用文本编码
    /// 猜测（那会认成 gbk，报告里全是乱码）。顺便回报 LISP 收尾标记，作为「真跑完了」的硬证据。
    let private consoleDiagnosis (path: string) : string * string * bool =
        let raw = File.ReadAllBytes path

        let oddZeros =
            [ 1 .. 2 .. min (raw.Length - 1) 199 ]
            |> List.filter (fun i -> raw.[i] = 0uy)
            |> List.length

        let isUtf16 = raw.Length >= 4 && oddZeros >= 50
        let text = if isUtf16 then Encoding.Unicode.GetString raw else Encoding.UTF8.GetString raw
        let rows = text.Split([| '\r'; '\n' |], StringSplitOptions.RemoveEmptyEntries)

        let tailText =
            rows |> Array.rev |> Array.truncate 5 |> Array.rev |> String.concat " | "

        let short = if tailText.Length > 220 then tailText.Substring(0, 220) + "…" else tailText
        let enc = if isUtf16 then "utf-16le" else "utf-8"
        (enc, short, text.Contains "XH-DWGPROBE-DONE")

    /// 跑一次探针。只写 %TEMP% 里自己的副本与脚本；source 从头到尾没有打开过。
    let runAsync (exe: string) (source: string) : Task<ProbeResult> = task {
        let work = Path.Combine(Path.GetTempPath(), "xUnitHost-dwgprobe")
        Directory.CreateDirectory work |> ignore

        let copy = Path.Combine(work, "probe.dwg")
        let lisp = Path.Combine(work, "probe.lsp")
        let scr = Path.Combine(work, "probe.scr")
        let reportPath = Path.Combine(work, "report.txt")
        let stdoutPath = Path.Combine(work, "acad-stdout.bin")
        let stderrPath = Path.Combine(work, "acad-stderr.bin")

        // 先清旧报告：绝不能把上一次的字节当成这一次的读数
        for path in [ copy; lisp; scr; reportPath; stdoutPath; stderrPath ] do
            if File.Exists path then File.Delete path

        File.Copy(source, copy, true)
        File.SetAttributes(copy, FileAttributes.Normal)
        LispCheck.writeScript lisp (lispSource reportPath + "\r\n")
        File.WriteAllText(scr, scriptSource lisp + "\r\n", Encoding.ASCII)

        let psi = ProcessStartInfo(exe)
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" copy scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true

        use proc = Process.Start psi
        use outFs = File.Create stdoutPath
        use errFs = File.Create stderrPath
        // stdout 是 UTF-16LE：按原始字节落盘，编码交给读回那一侧去认
        let copyOut = proc.StandardOutput.BaseStream.CopyToAsync outFs
        let copyErr = proc.StandardError.BaseStream.CopyToAsync errFs

        let exitTask = proc.WaitForExitAsync()
        let! _ = Task.WhenAny(exitTask, Task.Delay(180000))
        let timedOut = not exitTask.IsCompleted
        if timedOut then proc.Kill(true)
        do! exitTask
        do! Task.WhenAll([| copyOut; copyErr |])
        // 先关掉写句柄：下面 TextFile 要按文件读 stdout，File.Create 的独占句柄会挡住自己
        outFs.Flush()
        errFs.Flush()
        outFs.Dispose()
        errFs.Dispose()

        let exitCode = proc.ExitCode

        let! enc, lines =
            if File.Exists reportPath then
                TextFile.decodeAllLinesAsync reportPath
            else
                Task.FromResult<string * string[]>(("(无报告)", [||]))

        let consoleEnc, consoleTail, consoleDone = consoleDiagnosis stdoutPath

        return
            { Source = source
              Copy = copy
              Work = work
              Script = scr
              Lisp = lisp
              ReportPath = reportPath
              StdoutPath = stdoutPath
              StderrPath = stderrPath
              ExitCode = exitCode
              TimedOut = timedOut
              Encoding = enc
              Lines = lines
              ConsoleEncoding = consoleEnc
              ConsoleTail = consoleTail
              ConsoleDone = consoleDone
              Sections = parse lines }
    }
