/// 全库只读登记：C:\崔胜利\群有 下全部 .xlsx/.xls/.xlsm 的表名 + 每表前 300 行文本，
/// 按「SCR 烟气计算 / 烟道截面计算 / 设备选型」的需求分出
///   核心设计计算表 / 报价清单 / 烟气量参数 / 催化剂氨耗 / 资料备份，
/// 并对核心表抽出「截面、流速、内径、管径、壁厚、选型」命中的原文行作证据。
///
/// 只读口径：每本都 readOnly 打开、绝不 Save；自己起的 Excel 实例跑完自己 Quit。
/// 递归跳过 `.` 开头目录（含 .idx_cache）与 `~$` 锁文件。
namespace XUnitHost

open System
open System.Globalization
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal ScrScan =

    let root = @"C:\崔胜利\群有"
    let indexFile = @"C:\崔胜利\群有\赛科化工SCR\SCR烟气计算xlsx索引.md"

    /// 烟道 / 选型这一族词
    let tierA =
        [ "烟道"; "截面"; "流速"; "规格"; "选型"; "管径"; "内径"; "壁厚"
          "膨胀节"; "挡板门"; "导流"; "均布"; "格栅"; "反应器"; "塔径"; "烟囱"; "支架" ]

    /// 截面计算的入口参数
    let tierB =
        [ "烟气量"; "标态"; "过量空气"; "空气过剩"; "湿基"; "干基"; "组分"; "含氧"
          "NOx"; "燃烧"; "温降"; "引风机"; "热量"; "焓"; "Nm3"; "Nm³" ]

    /// 选型的下游：催化剂 / 还原剂
    let tierC =
        [ "催化剂"; "空速"; "面速度"; "压降"; "氨耗"; "喷氨"; "吹灰"; "布置"; "SO2"; "SO3"; "氨逃逸" ]

    /// 抽证据行只看这几个词：真正算烟道截面时用得上的
    let coreKeys = [ "截面"; "流速"; "内径"; "管径"; "壁厚"; "选型"; "烟道尺寸"; "当量直径" ]

    let hits (keys: string list) (text: string) = keys |> List.filter text.Contains

    type Kind =
        | Core     // 设计计算 / 选型计算：能直接套
        | Quote    // 报价单、设备清单、预算：选型价格参考
        | Param    // 只有烟气量 / 燃烧 / 组分
        | Catal    // 只有催化剂 / 氨耗 / 压降
        | Ref      // 管道手册、阀门样本一类通用资料
        | Backup   // 备份 / 历史覆盖件
        | Other

    let kindName =
        function
        | Core -> "核心计算"
        | Quote -> "报价清单"
        | Param -> "烟气参数"
        | Catal -> "催化剂氨耗"
        | Ref -> "通用资料"
        | Backup -> "备份副本"
        | Other -> "无关"

    let isCopy (path: string) =
        let name = Path.GetFileName path
        let dir = Path.GetDirectoryName path

        name.Contains "[原件备份]"
        || name.Contains "[覆盖前]"
        || name.Contains "[生成前]"
        || name.Contains "[填价前]"
        || name.Contains "[原稿]"
        || name.Contains "-bak"
        || dir.Contains "_备份"

    let isCalc (path: string) (sheets: string list) =
        let name = Path.GetFileName path
        let calcWords = [ "计算"; "设计"; "选型"; "提资"; "估算"; "核算" ]
        let inName = calcWords |> List.exists name.Contains
        let inSheet = sheets |> List.exists(fun s -> calcWords |> List.exists s.Contains)
        inName || inSheet

    let isQuote (path: string) =
        let name = Path.GetFileName path
        [ "报价"; "清单"; "预算"; "询价" ] |> List.exists name.Contains

    /// 分档：先判备份，再判「有没有算烟道截面要用的词」，最后按计算/报价分开
    let classify (path: string) (sheets: string list) (text: string) (a: string list) (b: string list) (c: string list) =
        let coreHit = hits coreKeys text

        if isCopy path then
            Backup
        elif a.IsEmpty then
            if not b.IsEmpty then Param
            elif not c.IsEmpty then Catal
            else Other
        elif (isCalc path sheets && (not coreHit.IsEmpty || a.Length >= 2)) then
            Core
        elif isQuote path then
            Quote
        elif path.Contains "技术文件" && a.Length <= 2 then
            Ref
        else
            Quote

    /// 递归枚举目标表：跳过 . 开头目录、.idx_cache、~$ 锁文件
    let enumerate () : string list =
        let rec walk (dir: string) =
            seq {
                for sub in Directory.EnumerateDirectories dir do
                    let name = Path.GetFileName sub

                    if not (name.StartsWith ".") && not (name.Equals(".idx_cache", StringComparison.OrdinalIgnoreCase)) then
                        yield! walk sub

                for file in Directory.EnumerateFiles dir do
                    let name = Path.GetFileName file
                    let ext = Path.GetExtension(file).ToLowerInvariant()

                    if (ext = ".xlsx" || ext = ".xls" || ext = ".xlsm") && not (name.StartsWith "~$") then
                        yield file
            }

        walk root |> Seq.sort |> List.ofSeq

    /// 一本工作簿：表名清单 + 前 300 行 × 16 列的值（只取子区间，别把大表整块搬回内存）
    let readBook (app: Application) (path: string) : string list * string =
        let book = ExcelHost.BookIO.openBook app path true

        try
            let names = [ for i in 1 .. book.Worksheets.Count -> (book.Worksheets.Item i :?> Worksheet).Name ]
            let body = StringBuilder()

            for i in 1 .. book.Worksheets.Count do
                let sheet = book.Worksheets.Item i :?> Worksheet
                let used = sheet.UsedRange
                let r0 = used.Row
                let c0 = used.Column
                let rows = min used.Rows.Count 300
                let cols = min used.Columns.Count 16
                // \u0001 起头的是分段标记，正文里不会出现这种字符
                body.Append('\n').Append('\u0001').Append(sheet.Name).Append('\u0002') |> ignore

                if rows > 0 && cols > 0 then
                    let range = sheet.Range(sheet.Cells.Item(r0, c0), sheet.Cells.Item(r0 + rows - 1, c0 + cols - 1))
                    let value = range.Value2

                    match value with
                    | :? (obj[,]) as grid ->
                        // Excel 返回的二维数组下界是 1，按 0 起算必越界
                        for r in grid.GetLowerBound 0 .. grid.GetUpperBound 0 do
                            for c in grid.GetLowerBound 1 .. grid.GetUpperBound 1 do
                                let cell = grid.[r, c]

                                if not (isNull cell) then
                                    body.Append(Convert.ToString(cell, CultureInfo.InvariantCulture)).Append(' ')
                                    |> ignore

                            body.Append('\n') |> ignore
                    | null -> ()
                    | single -> body.Append(Convert.ToString(single, CultureInfo.InvariantCulture)) |> ignore

            names, body.ToString()
        finally
            ExcelHost.BookIO.closeBook book

    /// 核心表证据：把「截面 / 流速 / 内径 / 管径 / 壁厚 / 选型」所在的行连表名抽出来
    let evidence (body: string) : string list =
        let acc = ResizeArray<string>()
        let mutable sheet = ""
        let mutable n = 0

        for raw in body.Split('\n') do
            let line = raw.Trim()

            if line.Length > 0 && line.[0] = '\u0001' then
                let seg = line.Substring(1)
                let cut = seg.IndexOf '\u0002'
                sheet <- (if cut >= 0 then seg.Substring(0, cut) else seg).Trim()
            elif line.Length > 0 && coreKeys |> List.exists line.Contains then
                let clipped = if line.Length > 100 then line.Substring(0, 100) + "…" else line
                acc.Add(sprintf "%s｜%s" sheet clipped)
                n <- n + 1

        // 同一张表里重复的说明文字只留一条，最多八条
        acc |> Seq.distinct |> Seq.truncate 8 |> List.ofSeq

type ScrXlsxScanTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``全库 xlsx 只读登记 按烟道截面与选型分档``() : Task =
        task {
            Report.title output "群有全库 xlsx 只读登记：按「烟道截面 / 设备选型」分档取证"
            let files = ScrScan.enumerate ()
            Report.line output "范围" (sprintf "%s　共 %d 本" ScrScan.root files.Length)

            let existed = (ExcelHost.Host.TryGetRunningApplication()).IsSome
            let! app = ExcelHost.ExcelTask.GetOrCreateApplicationAsync ()

            // 只读扫描不改计算模式：某些实例状态下 get_Calculation 会报 DISP_E_TYPEMISMATCH
            let alertsBefore = STA.run(fun () -> app.DisplayAlerts)
            STA.run(fun () -> app.ScreenUpdating <- false)
            STA.run(fun () -> app.DisplayAlerts <- false)

            // 路径 / 修改时间 / 大小 / 表名 / A / B / C / 分档 / 证据
            let rows =
                ResizeArray<string * DateTime * int64 * string list * string list * string list * string list * ScrScan.Kind * string list>()

            let failed = ResizeArray<string * string>()

            try
                for i, path in List.indexed files do
                    try
                        let names, body = ScrScan.readBook app path
                        let text = String.concat " " names + " " + body
                        let a = ScrScan.hits ScrScan.tierA text
                        let b = ScrScan.hits ScrScan.tierB text
                        let c = ScrScan.hits ScrScan.tierC text
                        let kind = ScrScan.classify path names text a b c
                        let ev = if kind = ScrScan.Kind.Core then ScrScan.evidence body else []
                        let info = FileInfo path
                        rows.Add(path, info.LastWriteTime, info.Length, names, a, b, c, kind, ev)

                        if (i + 1) % 25 = 0 then
                            Report.line output "进度" (sprintf "%d / %d" (i + 1) files.Length)
                    with ex ->
                        failed.Add(path, Errors.explain ex)
            finally
                STA.run(fun () -> app.ScreenUpdating <- true)
                STA.run(fun () -> app.DisplayAlerts <- alertsBefore)

                if not existed then
                    let closed = STA.run(fun () -> ExcelHost.Host.CloseAllWorkbooksWithoutSaving app)
                    Report.line output "收尾" (sprintf "关掉本次打开的工作簿 %d 本" closed)
                    STA.run(fun () -> ExcelHost.Host.QuitWithoutSaving app)
                    Report.line output "收尾" "已退出本次自起的 Excel 实例"
                // 复用了用户原有的实例时，只恢复屏幕刷新/提示框两项开关，其余一个字不动

            let pick (kind: ScrScan.Kind) =
                rows
                |> Seq.filter(fun (_, _, _, _, _, _, _, k, _) -> k = kind)
                |> Seq.sortBy(fun (path, mtime, _, _, a, _, _, _, _) -> (if path.Contains "_备份" then 1 else 0), mtime.Ticks, a.Length)
                |> Seq.rev
                |> Seq.toList

            let core = pick ScrScan.Kind.Core
            let quote = pick ScrScan.Kind.Quote
            let param = pick ScrScan.Kind.Param
            let catal = pick ScrScan.Kind.Catal
            let refs = pick ScrScan.Kind.Ref
            let backup = pick ScrScan.Kind.Backup
            let other = pick ScrScan.Kind.Other

            Report.line
                output
                "分档"
                (sprintf
                    "核心计算 %d　报价清单 %d　烟气参数 %d　催化剂氨耗 %d　资料 %d　备份 %d　无关 %d"
                    core.Length
                    quote.Length
                    param.Length
                    catal.Length
                    refs.Length
                    backup.Length
                    other.Length)

            for path, mtime, size, names, a, b, c, _, ev in core do
                Report.line2 output "核心" (mtime.ToString "MM-dd HH:mm") (sprintf "%s　%dKB" (path.Replace(ScrScan.root + "\\", "")) (size / 1024L))
                Report.line2 output "" "表" (String.concat "/" names)

                if not ev.IsEmpty then
                    Report.line2 output "" "证据" ev.Head

            let sb = StringBuilder()
            let stamp = DateTime.Now.ToString "yyyy-MM-dd HH:mm:ss"
            let rel (path: string) = path.Replace(ScrScan.root + "\\", "").Replace("|", "/")

            let table (items: (string * DateTime * int64 * string list * string list * string list * string list * ScrScan.Kind * string list) list) =
                sb.AppendLine("| 文件 | 修改时间 | KB | 工作表 | 命中 |").AppendLine("|---|---|---|---|---|") |> ignore

                for path, mtime, size, names, a, b, c, _, _ in items do
                    let hit =
                        [ "A:" + String.concat "、" a; "B:" + String.concat "、" b; "C:" + String.concat "、" c ]
                        |> List.filter(fun s -> s.Length > 2)
                        |> String.concat "；"

                    sb.AppendLine(
                        sprintf "| %s | %s | %d | %s | %s |" (rel path) (mtime.ToString "yyyy-MM-dd HH:mm") (size / 1024L) (String.concat "、" names) hit
                    )
                    |> ignore

                sb.AppendLine() |> ignore

            sb.AppendLine("# 群有 SCR 烟气 / 烟道计算 xlsx 索引").AppendLine() |> ignore

            sb.AppendLine(
                sprintf "扫描 %s　范围 `%s`　共 %d 本（Excel 只读打开，未改动任何源表）" stamp ScrScan.root rows.Count
            )
            |> ignore

            sb.AppendLine() |> ignore

            sb.AppendLine("## 一、核心设计计算表（可直接套烟道截面 / 设备选型）").AppendLine() |> ignore
            sb.AppendLine("抽出的是「截面 / 流速 / 内径 / 管径 / 壁厚 / 选型」命中的原文行，先看这些行判断这张表能不能用。").AppendLine() |> ignore

            for path, mtime, size, names, _, _, _, _, ev in core do
                sb.AppendLine(sprintf "### %s" (rel path)).AppendLine() |> ignore
                sb.AppendLine(sprintf "- 修改时间 %s　%d KB" (mtime.ToString "yyyy-MM-dd HH:mm") (size / 1024L)) |> ignore
                sb.AppendLine(sprintf "- 工作表：%s" (String.concat "、" names)) |> ignore

                for e in ev do
                    sb.AppendLine(sprintf "  - %s" e) |> ignore

                sb.AppendLine() |> ignore

            sb.AppendLine("## 二、报价 / 设备清单（选型价格与配置参考）").AppendLine() |> ignore
            table quote
            sb.AppendLine("## 三、烟气量 / 燃烧计算（截面与选型的入口参数）").AppendLine() |> ignore
            table param
            sb.AppendLine("## 四、催化剂 / 氨耗 / 压降").AppendLine() |> ignore
            table catal
            sb.AppendLine("## 五、通用资料（管道壁厚、阀门样本一类，不是 SCR 计算）").AppendLine() |> ignore
            table refs
            sb.AppendLine("## 六、备份 / 历史覆盖件（同一批表的旧版本，除非追改不改看）").AppendLine() |> ignore
            table backup
            sb.AppendLine("## 七、无关").AppendLine() |> ignore
            table other

            if failed.Count > 0 then
                sb.AppendLine("## 打不开的文件").AppendLine() |> ignore

                for path, message in failed do
                    sb.AppendLine(sprintf "- %s —— %s" (rel path) message) |> ignore

            let text = sb.ToString().Replace("\r\n", "\n").Replace("\n", "\r\n")
            File.WriteAllText(ScrScan.indexFile, text, UTF8Encoding true)
            Report.line output "清单" ScrScan.indexFile
            Report.line output "失败" (sprintf "%d 本" failed.Count)

            Report.conclusion
                output
                (sprintf "登记 %d 本；核心计算 %d 本，报价清单 %d 本可作选型价格参考" rows.Count core.Length quote.Length)
        }
