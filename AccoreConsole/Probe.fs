/// 只给 Core Console / accoreconsole.exe 用：引用面只有 acdbmgd.dll + accoremgd.dll。
/// 输出一律走 Console.WriteLine —— accoreconsole 是控制台进程，
/// Editor.WriteMessage 和任何 UI 类型都不可用（acmgd.dll 也绝不能引）。

module AccoreConsole.Probe

open System
open System.Reflection
open System.Runtime.Versioning
open Autodesk.AutoCAD.DatabaseServices

let private tag = "[AccoreConsole]"

/// accoreconsole 会把 Console.Out 重定向到 %TEMP%\accc* 临时文件，外层 stdout 里看不到。
/// 所以额外往 ACADMGDHOST_LOG 指定的文件写一份，脚本 / Fact 才有稳定可读的回信。
let private logPath =
    match Environment.GetEnvironmentVariable "ACADMGDHOST_LOG" with
    | null | "" -> None
    | path -> Some path

/// 日志用 UTF-8 + BOM：BOM 让读侧不必探测就知道编码，ACP 为 1252 的机器也不会把中文写成 '?'。
/// 分工：`.scr` / LISP 报告 / 清单这类「给 AutoCAD 读的入参」照旧走 ANSI 传统，本文件只管「给自己看的输出」。
let private logEncoding = System.Text.UTF8Encoding(true)

/// File.AppendAllText 只在新建文件时写 BOM，这里显式补：空文件 / 不存在才前置 BOM，
/// 多次运行追加到同一日志时不会被塞进第二个 BOM。
let private appendLog (path: string) (text: string) =
    let fresh =
        not (System.IO.File.Exists path)
        || (System.IO.FileInfo path).Length = 0L

    let bytes = logEncoding.GetBytes text

    let bytes =
        if fresh then
            Array.append (logEncoding.GetPreamble()) bytes
        else
            bytes

    use stream =
        new System.IO.FileStream(
            path,
            System.IO.FileMode.Append,
            System.IO.FileAccess.Write,
            System.IO.FileShare.ReadWrite
        )

    stream.Write(bytes, 0, bytes.Length)

let line (label: string) (value: string) =
    let text = sprintf "%s %-10s %s" tag label value
    Console.WriteLine text

    match logPath with
    | Some path ->
        try
            appendLog path (text + Environment.NewLine)
        with _ ->
            ()
    | None -> ()

/// 这几行是「程序集真的被 .NET Framework 进程加载了」的证据：
/// 程序集名 / 版本 / 编译时的目标框架 / 宿主进程 / CLR 版本。
let banner () =
    let asm = Assembly.GetExecutingAssembly()

    let tfm =
        match asm.GetCustomAttributes(typeof<TargetFrameworkAttribute>, false) with
        | [| :? TargetFrameworkAttribute as attr |] -> attr.FrameworkName
        | _ -> "(unknown)"

    let name = asm.GetName()
    line "assembly" (name.Name + " " + string name.Version)
    line "framework" tfm
    line "process" (Diagnostics.Process.GetCurrentProcess().ProcessName)
    line "clr" (string Environment.Version)

/// 证明 acdbmgd 的数据库 API 在无头进程里可用：当前图纸 + 模型空间实体数。
/// 取不到就照实打印异常，不吞掉，也不让命令整个崩掉。
let database () =
    try
        let db = HostApplicationServices.WorkingDatabase

        if isNull db then
            line "database" "WorkingDatabase = null"
        else
            line "dwg" (if String.IsNullOrEmpty db.Filename then "(未命名)" else db.Filename)

            use tr = db.TransactionManager.StartTransaction()
            let bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) :?> BlockTable
            let ms = tr.GetObject(bt.[BlockTableRecord.ModelSpace], OpenMode.ForRead) :?> BlockTableRecord
            let mutable count = 0

            for _ in ms do
                count <- count + 1

            tr.Commit()
            line "modelspace" (sprintf "%d 个实体" count)
    with ex ->
        line "database" ("读不了：" + ex.GetType().Name + " " + ex.Message)
