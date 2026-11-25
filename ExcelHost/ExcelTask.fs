/// 线程规约（与 AutoCADTask.fs 同口径，下面全部适用）：COM 对象只在挂着 RCW 的那条 STA 线程上
/// 创建 / 使用 —— start 也在调用线程上同步执行；Async 版不替你切 STA，只把结果转成 Task。
/// 要排进固定 STA，套 `OsHost.Sta.runAsync(fun () -> ExcelHost.ExcelTask.xxx ...)`。
///
/// 这一份放**成品入口**：判定链（checkPid / findOnSta / unwrap）、取实例、认人、收尾
/// 全留在 Host.fs 里，这里只做「前置闸门同步判 + 排进固定 STA + Result 抛成 faulted」这一层，
/// 保持一眼能读完；唯一的例外是「起或取」—— 那段取/建逻辑就在本文件（`getOrCreateOnSta`），
/// 因为它的两个调用形态（同步排不进 STA 的、Task 的）都在这儿，放在 Host 只是多一跳。
module ExcelHost.ExcelTask

open System
open System.Globalization
open System.IO
open System.Runtime.InteropServices
open System.Text
open System.Text.RegularExpressions
open System.Threading.Tasks
open Microsoft.Win32
open Microsoft.Office.Interop.Excel
open OsHost


/// 挂回活着的 Excel 的 COM Application，按 .NET 命名约定加 Async 后缀。
///
/// 只认现成对象：绝不 CoCreateInstance、绝不 GetOrCreateApplication、绝不 Quit ——
/// 认人靠 `Application.Hwnd` → PID 硬核对，对不上就是错误，不猜、不顺手新建。
///
/// checkPid 不合格直接交回一个已完成且 faulted 的 Task（连 STA 队列都不用排）；
/// 合格才把 Host.findOnSta 排进 OsHost.Sta.runAsync 那条**固定 STA 线程**，COM 对象仍只在那里创建；
/// 队列里若报 Error，Host.unwrap 抛的异常由 runAsync 的 TaskCompletionSource 置成 faulted，
/// await 时抛 InvalidOperationException，文案与同步版的 Error 一致。
///
/// await 之后要用这个 RCW，请包一层 OsHost.Sta.run。
let GetApplicationAsync (pid: int) : Task<Application> =
    match Host.checkPid pid with
    | Error message -> Task.FromException<Application>(InvalidOperationException(message) :> exn)
    | Ok() -> STA.runAsync(fun () -> Host.findOnSta pid |> Host.unwrap)

/// 有实例就交回那个实例，没有就新建一个（并补一张空白工作簿：一本都没有的自动化实例会自己退出）。
///
/// 做法长在这儿（2026-11-13 从 `Host.GetOrCreateApplication` 内联过来）：ROT 直取，拿不到才
/// 正常启动一只 EXCEL.EXE（/x），再按 PID 从 ROT 挂回 —— 不用 `CoCreateInstance`，
/// 自动化方式起的实例 XLL 函数实际是 #NAME?、ExcelVSTO 也不注册黑板 ROT。
/// 这是**对外签约**入口 —— 真会起进程。按地址回来（harness 内部交接）别用它，用 `GetApplicationAsync`
/// （那条绝不新建，人不在就报错）。
///
/// **必须已经在那条固定 STA 线程上**才调（`Session.openSession` 就在 `Sta.run` 里直接调它）；
/// 不在 STA 的调用方用下面的 `GetOrCreateApplicationAsync`。
let getOrCreateOnSta () : Application =
    match Com.running Host.progIds with
    | Some running -> running :?> Application
    | None ->
        match Host.LaunchNewOnSta () with
        | Error message -> raise (InvalidOperationException(message) :> exn)
        | Ok app ->
            (try
                if app.Workbooks.Count = 0 then
                    app.Workbooks.Add() |> ignore
             with _ ->
                 ())

            app

/// 同一件事的 Task 版：活儿排进 OsHost.Sta.runAsync 那条**固定 STA 线程**，
/// COM 对象仍只在那里创建；异常由 TaskCompletionSource 置成 faulted，await 时抛出。
/// await 之后要用这个 RCW，请包一层 OsHost.Sta.run。
let GetOrCreateApplicationAsync () : Task<Application> = STA.runAsync getOrCreateOnSta


/// 从注册表 OPEN=/R "....xll" 解析 ExcelDNA 加载项路径（恢复时 RegisterXLL 兜底用）
let private xllPathFromRegistry () : string option =
    try
        use key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Excel\Options")

        if isNull key then
            None
        else
            let openValue = string (key.GetValue("OPEN", ""))
            let m = Regex.Match(openValue, "/R\\s+\"([^\"]+\\.xll)\"", RegexOptions.IgnoreCase)
            if m.Success then Some m.Groups.[1].Value else None
    with _ ->
        None


/// COMAddIns 里 ExcelVSTO 是否 Connect=true（**必须在 STA 上就地调用**）
let private vstoConnectedOnSta (app: Application) : bool =
    let mutable found = false

    for i in 1..app.COMAddIns.Count do
        let mutable index: obj = box i
        let addin = app.COMAddIns.Item(&index)

        if String.Equals(addin.ProgId, "ExcelVSTO", StringComparison.OrdinalIgnoreCase) && addin.Connect then
            found <- true

    found

/// XLL 是否真能求值（**必须在 STA 上就地调用**）。判据是 area(2,3)=6，
/// 不是 Installed 勾 —— automation 实例 Installed=true 但函数仍 #NAME?。
let private xllWorksOnSta (app: Application) : bool =
    try
        (string (app.Evaluate("area(2,3)"))).Trim() = "6"
    with _ ->
        false

/// Excel 恢复结果：关掉哪些、新实例、加载项是否真生效
type RestoreResult =
    { ClosedPids: int list
      Pid: int
      XllOk: bool
      VstoConnected: bool
      Detail: string }


/// 【工具 3】恢复 Excel：关掉所有 EXCEL → 正常启动一只干净实例 → 确保 XLL/VSTO 真加载。
/// ⚠ 危险：会关闭当前所有 Excel 实例、丢弃未保存改动。调用方负责确认没有正在编辑的表。
/// 判据：area(2,3)=6（XLL）与 ExcelVSTO Connect（VSTO）；XLL 没起来时从注册表读路径 RegisterXLL 兜底。
let RestoreExcelAsync () : Task<RestoreResult> =
    // 整件事做成**一件** STA 活：关进程（非 COM）+ 起实例 + 自检全在同一固定 STA 线程上。
    // 不拆成多个 STA.runAsync —— 那几次 let! 的续体若被同步上下文抓回 STA 线程，
    // 下一个 runAsync 就是自己等自己（死锁）。进程 kill/waitGone 不是 COM，在 STA 线程里调无妨。
    STA.runAsync(fun () ->
        let before = Process.ids Host.SelfImage

        // ① 关闭：强关所有 EXCEL。不用 COM Quit —— 它对 automation 实例可能触发加载项事件回调而挂死。
        //    用户要的就是"关闭所有 Excel"，强关符合语义；丢弃未保存改动是此操作的已知代价。
        Process.kill before
        let stuck = Process.waitGone Host.SelfImage before 10000
        Process.kill stuck
        Process.waitGone Host.SelfImage stuck 5000 |> ignore

        // ② 正常 /x 起一只，自检两项加载项
        match Host.LaunchNewOnSta () with
        | Error message -> raise (InvalidOperationException(message))
        | Ok app ->
            let pid = Host.pidOf app |> Option.defaultValue 0

            // 空实例补一张空白簿，防它自己退出
            (try
                if app.Workbooks.Count = 0 then
                    app.Workbooks.Add() |> ignore
             with _ ->
                 ())

            let mutable xllOk = xllWorksOnSta app

            // ③ XLL 没起来就按注册表 OPEN 路径补注册（area 判据，不看 Installed 勾）
            if not xllOk then
                match xllPathFromRegistry () with
                | Some xll ->
                    (try
                        app.RegisterXLL(xll) |> ignore
                     with _ ->
                         ())

                    xllOk <- xllWorksOnSta app
                | None -> ()

            let vstoOk = vstoConnectedOnSta app
            let result =
                { ClosedPids = before |> Set.toList
                  Pid = pid
                  XllOk = xllOk
                  VstoConnected = vstoOk
                  Detail = sprintf "关闭 %d 只；XLL=%b；VSTO=%b" before.Count xllOk vstoOk }

            if not xllOk then
                raise (
                    InvalidOperationException(
                        sprintf "恢复后 XLL 仍不可用（area(2,3)≠6）；注册表 OPEN 项：%A。%s" (xllPathFromRegistry ()) result.Detail
                    )
                )

            result)

let private normalizePath (path: string) : string =
    try
        Path.GetFullPath(path).TrimEnd('\\', '/').ToLowerInvariant()
    with _ ->
        path

/// 这只实例里找已经打开的工作簿（大小写 / 斜杠归一）。不 Open、不新建。
let private findOpenBookOnSta (app: Application) (path: string) : Workbook option =
    let wanted = normalizePath path
    let mutable found: Workbook option = None
    let mutable i = 1

    while found.IsNone && i <= app.Workbooks.Count do
        let book: Workbook = app.Workbooks.Item(i)
        let full = try book.FullName with _ -> ""

        if normalizePath full = wanted then
            found <- Some book

        i <- i + 1

    found

/// XLL 自检；没生效就从注册表 OPEN=/R 路径补注册（挂回用户实例时用）。
let private ensureXllOnSta (app: Application) : bool =
    if xllWorksOnSta app then
        true
    else
        match xllPathFromRegistry () with
        | Some xll ->
            (try app.RegisterXLL(xll) |> ignore with _ -> ())
            xllWorksOnSta app
        | None -> false

/// 批量工作台。RCW 只允许在固定 STA 线程上用；跨轮次交回后包 OsHost.STA.run。
type BatchSession =
    { App: Application
      Pid: int
      /// PID 复用检测用：地址交接时核对进程启动毫秒
      StartedMs: int64
      /// 只有本次自己起的实例才为 true —— 收尾据此决定能不能 Quit / kill
      Owned: bool
      Entry: string
      /// 接管前 DisplayAlerts 的原值；FinishBatchAsync 归还时据此还原
      AlertsBefore: bool }


/// 【批量 0】加载项自检：area(2,3)=6；没生效就从注册表 OPEN 路径补注册。
/// 返回 true 才允许后续 WriteCellsAsync。
let EnsureXllAsync (session: BatchSession) : Task<bool> =
    STA.runAsync(fun () -> ensureXllOnSta session.App)

// ── 常用工具的结构化返回类型（纯数据，不放 RCW，可安全跨 STA 交回） ────────

/// 一个格子的现场：值与公式原文。HasFormula=false 时 Formula 为空串。
type CellEntry =
    { Sheet: string
      Address: string
      Value: string
      Formula: string
      HasFormula: bool }

/// 整本 xlsx 的结构化快照。ToText() 给人类可读的逐格文本。
type BookSnapshot =
    { Path: string
      Sheets: string list
      Cells: CellEntry list }

    member this.ToText() : string =
        let sb = StringBuilder()
        sb.Append("FILE ").Append(this.Path).AppendLine() |> ignore

        for sh in this.Sheets do
            sb.Append("SHEET ").Append(sh).AppendLine() |> ignore

            for c in this.Cells |> List.filter(fun x -> x.Sheet = sh) do
                sb.Append("  ").Append(c.Address).Append(" : ").Append(c.Value) |> ignore

                if c.HasFormula then
                    sb.Append("  [").Append(c.Formula).Append("]") |> ignore

                sb.AppendLine() |> ignore

        sb.ToString()

/// 一条写命令：目标表 / 地址 / 新值（用 box 传入，数字或文本）
type WriteCommand =
    { Sheet: string
      Address: string
      Value: obj }

/// 一条写命令的回执：改前 / 改后（Value2 文本）
type WriteReceipt =
    { Sheet: string
      Address: string
      Before: string
      After: string }

/// 批量写 + 读回的结果
type BatchWriteResult =
    { Path: string
      Backup: string
      Receipts: WriteReceipt list
      Snapshot: BookSnapshot }

// ── 常用工具 ────────────────────────────────────────────────────────────────
// 全部 COM 操作集中在一件 STA活里就地调用（不包 STA.run —— 那些活已经在固定 STA 线程上，
// 再排一次就是自等死锁）。返回给调用方的都是纯数据快照，不夹带 RCW。

/// 列号 → 字母（1=A、27=AA），给 UsedRange 里逐格拼地址用
let private colName (index: int) =
    let rec loop n acc =
        if n <= 0 then
            acc
        else
            let rem = (n - 1) % 26
            loop ((n - 1) / 26) (string (char (int 'A' + rem)) + acc)

    loop index ""

/// Excel 错误码（CVErr，Value2 里是 int）→ 可读文本；普通值走 InvariantCulture
let private formatValue (value: obj) : string =
    if isNull value then
        ""
    else
        match value with
        | :? string as s -> s
        | :? bool as b -> if b then "TRUE" else "FALSE"
        | :? int as code ->
            match code with
            | -2146826281 -> "#DIV/0!"
            | -2146826246 -> "#N/A"
            | -2146826273 -> "#NULL!"
            | -2146826259 -> "#NAME?"
            | -2146826288 -> "#NUM!"
            | -2146826265 -> "#REF!"
            | -2146826252 -> "#VALUE!"
            | _ -> string code
        | other -> Convert.ToString(other, CultureInfo.InvariantCulture)

/// 把 UsedRange 的 Value2 / Formula2 交回二维数组：单格时 COM 给标量，统一成 1×1。
/// Excel 的二维数组下界是 1，调用方按 GetLowerBound/GetUpperBound 走。
let private gridOf (raw: obj) : obj[,] =
    match raw with
    | :? (obj[,]) as grid -> grid
    | null -> Array2D.zeroCreate 1 1
    | single ->
        let grid = Array2D.create 1 1 null
        grid.[0, 0] <- single
        grid

/// 读整本工作簿的结构化快照（**必须在固定 STA 线程上就地调用**）。
/// 每张表整块读 Value2 + Formula2 两个二维数组，只留「值或公式非空」的格子，避免逐格跨进程。
/// 错误值（#NAME? 等）按 CVErr 码转成可读文本；公式原文（含磁盘存储形态的 _xll.）保留在 Formula。
let private snapshotOnSta (book: Workbook) (path: string) : BookSnapshot =
    let sheets = ResizeArray<string>()
    let cells = ResizeArray<CellEntry>()

    for i in 1..book.Worksheets.Count do
        let sheet = book.Worksheets.Item(i) :?> Worksheet
        sheets.Add sheet.Name
        let used = sheet.UsedRange
        let values = gridOf used.Value2
        let formulas = gridOf used.Formula2
        let row0 = used.Row
        let col0 = used.Column

        for r in values.GetLowerBound 0 .. values.GetUpperBound 0 do
            for c in values.GetLowerBound 1 .. values.GetUpperBound 1 do
                let rawValue = values.[r, c]
                let rawFormula = formulas.[r, c]
                let valueText = formatValue rawValue

                let formulaText =
                    if isNull rawFormula then "" else string rawFormula

                let hasFormula = formulaText.StartsWith("=", StringComparison.Ordinal)

                if valueText <> "" || hasFormula then
                    let addr = colName (col0 + c - values.GetLowerBound 1) + string (row0 + r - values.GetLowerBound 0)

                    cells.Add
                        { Sheet = sheet.Name
                          Address = addr
                          Value = valueText
                          Formula = if hasFormula then formulaText else ""
                          HasFormula = hasFormula }

    { Path = path
      Sheets = List.ofSeq sheets
      Cells = List.ofSeq cells }

/// 【工具 2】读取整个 xlsx 内容 → 结构化快照（ToText() 出人类可读文本）。
/// 复用现有 Excel，没有就正常起一只（GetOrCreateApplicationAsync）。全程只读：
/// openBook(readOnly=true) + 不 Save + closeBook，绝不改盘。
/// 注意：若复用的实例 XLL 未加载，缓存值是 #NAME?（公式原文仍可读）——
/// 需要正确缓存值时先跑 RestoreExcelAsync。
let ReadBookAsync (path: string) : Task<BookSnapshot> =
    if not (File.Exists path) then
        Task.FromException<BookSnapshot>(FileNotFoundException(path) :> exn)
    else
        STA.runAsync(fun () ->
            let app = getOrCreateOnSta ()
            let book = BookIO.openBook app path true

            try
                snapshotOnSta book path
            finally
                BookIO.closeBook book)

/// 【工具 4】执行一次批量写命令 → Save → 读回整个 xlsx 快照。
/// ⚠ 写前强制 XLL 自检（area(2,3)=6）：当前实例 XLL 没加载就拒绝写，
/// 防止 _xll. 连锁缓存被写成 #NAME?（见 excel.md 的污染教训）。先跑 RestoreExcelAsync。
/// 写前备份到临时目录（路径记在结果里）；写后逐条回执 + 整本快照。
let BatchWriteAndReadAsync (path: string) (writes: WriteCommand list) : Task<BatchWriteResult> =
    if not (File.Exists path) then
        Task.FromException<BatchWriteResult>(FileNotFoundException(path) :> exn)
    elif writes.IsEmpty then
        Task.FromException<BatchWriteResult>(ArgumentException("写命令列表为空", "writes") :> exn)
    else
        STA.runAsync(fun () ->
            let app = getOrCreateOnSta ()

            if not (xllWorksOnSta app) then
                invalidOp "当前 Excel 的 XLL 未加载（area(2,3)≠6）：拒绝写入，先跑 RestoreExcelAsync，否则 _xll. 缓存会被写成 #NAME?"

            let savedAt = File.GetLastWriteTime path
            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "%s[批量写前]%s.xlsx" (Path.GetFileNameWithoutExtension path) stamp)
            File.Copy(path, backup, true)

            let book = BookIO.openBook app path false

            try
                let receipts = ResizeArray<WriteReceipt>()

                for w in writes do
                    let sheet = book.Worksheets.Item(w.Sheet) :?> Worksheet
                    let cell = sheet.Range(w.Address)
                    let before = formatValue cell.Value2
                    cell.Value2 <- w.Value
                    let after = formatValue cell.Value2

                    receipts.Add
                        { Sheet = w.Sheet
                          Address = w.Address
                          Before = before
                          After = after }

                if File.GetLastWriteTime path <> savedAt then
                    invalidOp "写期间文件被另存过（mtime 变了）：停手，未 Save"

                book.Save()

                { Path = path
                  Backup = backup
                  Receipts = List.ofSeq receipts
                  Snapshot = snapshotOnSta book path }
            finally
                BookIO.closeBook book)

// ── 批量任务基础操作：三种进入方式 + 可多轮复用（2026-11-20） ───────────────
// 多轮模型：先把进程和相关文件准备好；之后每轮只读写，不负责开关；
// 最后按归属存盘 / 放弃、只关自己开的本、只结束自己起的进程。
// 三种进入方式直接决定「收尾能碰什么」：
//   ① StartOwn      自己启动 Excel（正常 /x，加载项真生效）—— 可 Quit、可结束自己起的 PID
//   ② BorrowRunning 别人已启动 Excel —— 借用实例，只开自己的文件，绝不 Quit 别人的
//   ③ AlreadyOpen   别人已打开文件 —— 只找已打开的那本，连 Open / Close 都不做
//   ④ Resume        下一个 Fact 凭 PID + 启动时间续接，不做任何建场动作

/// 批量任务的进入方式（收尾权限从这里来）
type BatchEntry =
    /// 情况1：自己起一只新 Excel
    | StartOwn
    /// 情况2：借用别人已起的 Excel；pid=None 时要求机器上恰好一只，多只就拒绝猜
    | BorrowRunning of pid: int option
    /// 情况3：别人已经打开了文件，只按 PID 挂回那只实例
    | AlreadyOpen of pid: int
    /// 续接：启动 Fact 交回的身份（PID + 启动毫秒 + 归属 + DisplayAlerts 原值），核对不过就拒接
    | Resume of pid: int * startedMs: int64 * owned: bool * alertsBefore: bool

/// 工作台里的一本工作簿。RCW 只允许在固定 STA 线程上用。
type BatchBook =
    { Session: BatchSession
      Path: string
      Book: Workbook
      /// 只有本次自己 Open 的才为 true —— 情况3 那本永远是 false
      OpenedByUs: bool }

/// 收尾回执：动的是谁的进程，有没有碰别人的实例
type BatchFinish =
    { Pid: int
      Owned: bool
      Quit: bool
      Note: string }


/// 【批量 0】进入批量任务：三种情况共用一件 STA 活。
/// 只认 PID 挂回；情况1 起新进程并比对前后进程表，判不出是新起的就不冒充主人。
let BeginBatchAsync (entry: BatchEntry) : Task<BatchSession> =
    STA.runAsync(fun () ->
        // 全局静默：接管时记 DisplayAlerts 原值并关掉（删表/覆盖不弹框），收尾 Finish 再还原。
        let silence (app: Application) =
            let before = (try app.DisplayAlerts with _ -> true)
            (try app.DisplayAlerts <- false with _ -> ())
            before

        match entry with
        | StartOwn ->
            let before = Process.ids Host.SelfImage

            match Host.LaunchNewOnSta () with
            | Error message -> raise (InvalidOperationException(message))
            | Ok app ->
                let pid = Host.pidOf app |> Option.defaultValue 0

                if pid <= 0 then
                    raise (InvalidOperationException("自起的 Excel 判不出 PID：不接管它的收尾"))

                let own = Set.difference (Process.ids Host.SelfImage) before

                { App = app
                  Pid = pid
                  StartedMs = Process.startedMs pid |> Option.defaultValue 0L
                  Owned = own.Contains pid
                  Entry = "①自起"
                  AlertsBefore = silence app }
        | BorrowRunning pid ->
            let pid =
                match pid with
                | Some p -> p
                | None ->
                    match Process.ids Host.SelfImage |> Set.toList with
                    | [ only ] -> only
                    | [] -> raise (InvalidOperationException("没有正在运行的 Excel：情况2 要借用一只现成的，绝不新建"))
                    | many ->
                        raise (
                            InvalidOperationException(
                                sprintf "机器上有 %d 只 Excel（%s）：请显式给 PID，绝不猜" many.Length (many |> List.map string |> String.concat ", ")
                            )
                        )

            Host.checkPid pid |> Host.unwrap |> ignore
            let app = Host.findOnSta pid |> Host.unwrap

            { App = app
              Pid = pid
              StartedMs = Process.startedMs pid |> Option.defaultValue 0L
              Owned = false
              Entry = "②借用"
              AlertsBefore = silence app }
        | AlreadyOpen pid ->
            Host.checkPid pid |> Host.unwrap |> ignore
            let app = Host.findOnSta pid |> Host.unwrap

            { App = app
              Pid = pid
              StartedMs = Process.startedMs pid |> Option.defaultValue 0L
              Owned = false
              Entry = "③已打开文件"
              AlertsBefore = silence app }
        | Resume (pid, startedMs, owned, alertsBefore) ->
            Host.checkPid pid |> Host.unwrap |> ignore
            let actual = Process.startedMs pid |> Option.defaultValue 0L

            if startedMs > 0L && actual > 0L && startedMs <> actual then
                raise (
                    InvalidOperationException(
                        sprintf "交接失效：PID %d 的启动时间对不上（交回 %d，现场 %d）；换一只或重新建场" pid startedMs actual
                    )
                )

            let app = Host.findOnSta pid |> Host.unwrap
            (try app.DisplayAlerts <- false with _ -> ())

            { App = app
              Pid = pid
              StartedMs = actual
              Owned = owned
              Entry = "④续接"
              AlertsBefore = alertsBefore })

/// 【批量 1】在实例里准备一本工作簿（情况2）。已经开着就直接认领同一本，不重复 Open；
/// 自己 Open 的记 OpenedByUs=true，收尾才允许关。
let OpenBatchBookAsync (session: BatchSession) (path: string) : Task<BatchBook> =
    if not (File.Exists path) then
        Task.FromException<BatchBook>(FileNotFoundException(path) :> exn)
    else
        STA.runAsync(fun () ->
            match findOpenBookOnSta session.App path with
            | Some book ->
                { Session = session
                  Path = path
                  Book = book
                  OpenedByUs = false }
            | None ->
                { Session = session
                  Path = path
                  Book = BookIO.openBook session.App path false
                  OpenedByUs = true })

/// 【批量 1】情况3 专用：只找别人已经打开的那本。找不到就报错，绝不 Open。
let FindOpenBatchBookAsync (session: BatchSession) (path: string) : Task<BatchBook> =
    STA.runAsync(fun () ->
        match findOpenBookOnSta session.App path with
        | Some book ->
            { Session = session
              Path = path
              Book = book
              OpenedByUs = false }
        | None ->
            raise (
                InvalidOperationException(
                    sprintf "PID %d 的 Excel 没有打开 %s：情况3 只操作已打开的工作簿，绝不 Open" session.Pid path
                )
            ))

/// 【批量 2】读若干格（表!地址），只读写、不开关文件。错误值按 CVErr 转文本。
let ReadCellsAsync (book: BatchBook) (targets: (string * string) list) : Task<CellEntry list> =
    STA.runAsync(fun () ->
        targets
        |> List.map (fun (sheet, addr) ->
            let sh = book.Book.Worksheets.Item(sheet) :?> Worksheet
            let cell = sh.Range(addr)
            let formulaRaw = cell.Formula2
            let formulaText = if isNull formulaRaw then "" else string formulaRaw
            let hasFormula = formulaText.StartsWith("=", StringComparison.Ordinal)

            { Sheet = sheet
              Address = addr
              Value = formatValue cell.Value2
              Formula = if hasFormula then formulaText else ""
              HasFormula = hasFormula }))

/// 【批量 2】写若干格，逐条回执改前 / 改后。写前 XLL 自检（不合格直接拒写，
/// 防 _xll. 连锁缓存被写成 #NAME?）；全程不 Save、不 Close，交给后面的收尾动作。
let WriteCellsAsync (book: BatchBook) (writes: WriteCommand list) : Task<WriteReceipt list> =
    if writes.IsEmpty then
        Task.FromException<WriteReceipt list>(ArgumentException("写命令列表为空", "writes") :> exn)
    else
        STA.runAsync(fun () ->
            if not (ensureXllOnSta book.Session.App) then
                invalidOp "XLL 未加载（area(2,3)≠6）：拒绝写入，否则 _xll. 缓存会被写成 #NAME?"

            let savedAt = File.GetLastWriteTime book.Path
            let receipts = ResizeArray<WriteReceipt>()

            for w in writes do
                let sheet = book.Book.Worksheets.Item(w.Sheet) :?> Worksheet
                let cell = sheet.Range(w.Address)
                let before = formatValue cell.Value2

                // 刚 Open 完的簿还在算 XLL 链时，set_Value2 偶发 0x800A03EC；
                // 写格子是幂等的，短重试三次再放弃，并把格子地址写进错误文案。
                let mutable written = false
                let mutable attempt = 0
                let mutable lastError: exn option = None

                while not written && attempt < 3 do
                    (try
                        cell.Value2 <- w.Value
                        written <- true
                     with ex ->
                        lastError <- Some ex
                        attempt <- attempt + 1

                        if attempt < 3 then
                            System.Threading.Thread.Sleep 200)

                if not written then
                    raise (
                        InvalidOperationException(
                            sprintf "写 %s!%s 失败（重试 3 次）：%s" w.Sheet w.Address (Errors.explain lastError.Value),
                            lastError.Value
                        )
                    )

                let after = formatValue cell.Value2

                receipts.Add
                    { Sheet = w.Sheet
                      Address = w.Address
                      Before = before
                      After = after }

            if File.GetLastWriteTime book.Path <> savedAt then
                invalidOp "写期间文件被另存过（mtime 变了）：停手，未 Save"

            List.ofSeq receipts)

/// 【批量 3】存盘。只存点名的这本，不碰同一实例里别人的工作簿。
let SaveBatchBookAsync (book: BatchBook) : Task<unit> =
    STA.runAsync(fun () -> book.Book.Save())

/// 【批量 3】关自己开的本：save=true 先存再关，save=false 丢弃改动关掉。
/// 别人已经打开的那本（情况3）一律拒绝关 —— 文件生命周期不归我们管。
let CloseBatchBookAsync (book: BatchBook) (save: bool) : Task<unit> =
    STA.runAsync(fun () ->
        if not book.OpenedByUs then
            invalidOp "这本不是本次打开的（别人已打开）：按约定不关别人的工作簿"

        if save then
            book.Book.Save()

        BookIO.closeBook book.Book)

/// 【批量 4】收摊专用：关掉指定路径那本**已经开着**的工作簿（含别人先打开的那本）。
/// 只在收摊 Fact 里接手后用；读写阶段仍用 CloseBatchBookAsync 守归属。
let CloseOpenedBookAsync (session: BatchSession) (path: string) (save: bool) : Task<unit> =
    STA.runAsync(fun () ->
        match findOpenBookOnSta session.App path with
        | None -> invalidOp (sprintf "PID %d 的 Excel 没打开 %s：收摊找不到本" session.Pid path)
        | Some book ->
            if save then
                book.Save() |> ignore

            BookIO.closeBook book)

/// 【批量 4】按归属收尾：自起的实例 Quit + 放 RCW + 只清自己那个 PID；
/// 借用 / 已打开的实例原样留着，一个字不动。
let FinishBatchAsync (session: BatchSession) : Task<BatchFinish> =
    STA.runAsync(fun () ->
        // 归还全局静默配置：还原接管前的 DisplayAlerts（自起实例随后退进程，还原无害）
        (try
            session.App.DisplayAlerts <- session.AlertsBefore
         with _ ->
             ())

        if session.Owned then
            let pid = session.Pid

            (try
                Host.QuitWithoutSaving session.App
             with _ ->
                 ())

            (try
                Marshal.FinalReleaseComObject(box session.App) |> ignore
             with _ ->
                 ())

            GC.Collect()
            GC.WaitForPendingFinalizers()
            GC.Collect()

            let pids = Set.singleton pid
            let stuck = Process.waitGone Host.SelfImage pids 5000
            Process.kill stuck
            Process.waitGone Host.SelfImage pids 3000 |> ignore

            { Pid = pid
              Owned = true
              Quit = true
              Note = "只结束自己起的 PID" }
        else
            { Pid = session.Pid
              Owned = false
              Quit = false
              Note = "借用 / 已打开：别人的 Excel 原样留着" })
