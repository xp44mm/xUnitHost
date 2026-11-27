/// 合并插件 AcadHost.dll 的合规守卫（原 AcadMgdHost 守卫已随合并迁移）。
///
/// 合并契约：AcadHost.dll 同时承载 AutoCADHost（COM 客户端）与 AcadMgdHost（Core Console 插件）。
/// 因此 Interop + OsHost 是合法依赖；铁律收窄为「NETLOAD 运行链绝不碰 acmgd / UI / Editor API」：
///   ① 读编译产物 PE 元数据的 AssemblyRef / TypeRef 表 —— 产物是最终证据；
///   ② 读 fsproj，断言两个 mgd DLL Private=false、两个 Interop DLL Private=true、依赖 OsHost；
///   ③ 扫**实际编译清单**里的源码，断言零 Editor / UI 命名空间；
///   ④ 断言输出目录没有 acmgd / accoremgd / acdbmgd 副本（Interop 副本合法）；
///   ⑤ 真机起一次 accoreconsole，NETLOAD 后跑 XH_HELLO / XH_DB，证明 DLL 真能加载、命令真能注册。
///
/// 全部只读：不新建图纸、不写源 DWG；真机那条只碰 %TEMP% 里自己的副本与脚本。
namespace XUnitHost

open System
open System.Diagnostics
open System.IO
open System.Reflection.Metadata
open System.Reflection.PortableExecutable
open System.Text
open System.Threading.Tasks
open System.Xml.Linq
open Xunit
open FSharp.xUnit
open OsHost

/// 纯函数部分：只读文件，不碰真机，也不起进程。
module internal CoreGuard =

    /// 测试 exe 在 xUnitHost/bin/Debug/net10.0/，上溯四层回到解决方案根
    let root () =
        Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."))

    let projectDir () = Path.Combine(root (), "AcadHost")
    let outputDir () = Path.Combine(projectDir (), "bin", "Debug", "netstandard2.0")
    let pluginDll () = Path.Combine(outputDir (), "AcadHost.dll")
    let projectFile () = Path.Combine(projectDir (), "AcadHost.fsproj")

    /// 合并契约：Core Console 侧两个 mgd DLL 不复制；主机侧两个 Interop DLL 必须复制本地。
    let coreMgd = set [ "accoremgd"; "acdbmgd" ]
    let comInterop = set [ "autodesk.autocad.interop"; "autodesk.autocad.interop.common" ]
    let allowedSpaces =
        set [ "Autodesk.AutoCAD.DatabaseServices"
              "Autodesk.AutoCAD.Geometry"
              "Autodesk.AutoCAD.Runtime"
              "Autodesk.AutoCAD.Interop"
              "Autodesk.AutoCAD.Interop.Common" ]

    let private attr (e: XElement) (name: string) =
        match e.Attribute(XName.Get name) with
        | null -> ""
        | a -> a.Value

    let private child (e: XElement) (name: string) =
        match e.Element(XName.Get name) with
        | null -> ""
        | x -> x.Value

    /// fsproj 里的一份引用：名字 / HintPath / Private
    type Reference =
        { Name: string
          Hint: string
          Private: string }

    type Config =
        { Framework: string
          References: Reference list
          Compiles: string list }

    /// 解析 fsproj。用 XML 而不是文本匹配：文件头的说明注释里本来就写着 acmgd.dll，
    /// 文本扫描会自己误报自己。
    let readConfig () : Config =
        let doc = XDocument.Load(projectFile ())

        let references =
            doc.Descendants(XName.Get "Reference")
            |> Seq.map (fun e ->
                { Name = attr e "Include"
                  Hint = child e "HintPath"
                  Private = child e "Private" })
            |> Seq.toList

        let compiles =
            doc.Descendants(XName.Get "Compile")
            |> Seq.choose (fun e ->
                match attr e "Include" with
                | "" -> None
                | value -> Some value)
            |> Seq.toList

        { Framework =
            doc.Descendants(XName.Get "TargetFramework")
            |> Seq.tryHead
            |> Option.map (fun e -> e.Value)
            |> Option.defaultValue "(缺省)"
          References = references
          Compiles = compiles }

    /// 编译产物的 AssemblyRef 表：这才是「到底链了谁」的最终证据
    let assemblyRefs (dll: string) : string list =
        use stream = File.OpenRead dll
        use pe = new PEReader(stream)
        let md = pe.GetMetadataReader()

        [ for handle in md.AssemblyReferences ->
            let reference = md.GetAssemblyReference handle
            md.GetString reference.Name ]

    /// 产物里出现过的 Autodesk 命名空间（TypeRef 表），UI 程序集一沾就会露出来
    let autodeskNamespaces (dll: string) : string list =
        use stream = File.OpenRead dll
        use pe = new PEReader(stream)
        let md = pe.GetMetadataReader()

        md.TypeReferences
        |> Seq.map (fun handle -> md.GetString(md.GetTypeReference(handle).Namespace))
        |> Seq.filter (fun name -> name.StartsWith "Autodesk.AutoCAD")
        |> Seq.distinct
        |> Seq.sort
        |> Seq.toList

    /// F# 的行注释去掉再扫，否则 Probe.fs 注释里那句「Editor.WriteMessage 不可用」会被当成违规
    let private stripComments (text: string) =
        text.Replace("\r\n", "\n").Split '\n'
        |> Array.map (fun row ->
            let at = row.IndexOf "//"
            if at >= 0 then row.Substring(0, at) else row)
        |> String.concat "\n"

    /// 只准出现在注释里、不准出现在代码里的东西
    let private forbidden =
        [| "Editor."
           "WriteMessage"
           "MdiActiveDocument"
           "acmgd.dll"
           "Autodesk.AutoCAD.EditorInput"
           "Autodesk.AutoCAD.Windows"
           "Autodesk.AutoCAD.ApplicationServices.Application" |]

    /// 顶层 ApplicationServices 的 Application 类型住在 acmgd.dll；
    /// Core Console 要用的是子命名空间 ...ApplicationServices.Core，或干脆 WorkingDatabase。
    let private badOpen = "open Autodesk.AutoCAD.ApplicationServices"

    /// 扫插件编译清单里的源码（不含链接编译的 DwgProbeHost.fs —— 那是主机侧驱动）
    let uiHits (files: string list) : string list =
        files
        |> List.collect (fun path ->
            if not (File.Exists path) then
                [ sprintf "%s (文件缺失)" path ]
            else
                let rows =
                    (File.ReadAllText path |> stripComments).Replace("\r\n", "\n").Split '\n'

                rows
                |> Array.mapi (fun i row -> i + 1, row)
                |> Array.choose (fun (lineNo, row) ->
                    let hit =
                        forbidden
                        |> Array.tryFind (fun word -> row.IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0)

                    if row.Trim() = badOpen then
                        Some(sprintf "%s:%d %s" (Path.GetFileName path) lineNo (badOpen + "（顶层）"))
                    else
                        hit
                        |> Option.map (fun word -> sprintf "%s:%d %s" (Path.GetFileName path) lineNo word))
                |> Array.toList)

    /// 输出目录里绝不该有这些 Autodesk DLL 的副本（Coply Local 必须为 False）
    let private forbiddenCopies =
        [ "acmgd.dll"
          "accoremgd.dll"
          "acdbmgd.dll"
          "acmgdcore.dll"
          "accui.dll"
          "aduimgd.dll" ]

    let autodeskCopies (dir: string) : string list =
        if not (Directory.Exists dir) then
            [ dir + " (目录缺失)" ]
        else
            Directory.GetFiles(dir, "*.dll", SearchOption.AllDirectories)
            |> Array.map (fun path -> Path.GetFileName(path).ToLowerInvariant())
            |> Array.filter (fun name -> forbiddenCopies |> List.contains name)
            |> Array.distinct
            |> Array.toList

/// 两条 Fact：一条离线静态守卫，一条真机 NETLOAD 验收。
type AcadMgdGuardTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``插件合规守卫 产物 配置 源码 输出目录 都绝无 AcMgd``() : Task = task {
        Report.title output "合并插件合规　AcMgd/UI 必无，Interop/OsHost 合法"

        let dll = CoreGuard.pluginDll ()
        let cfg = CoreGuard.readConfig ()

        Report.line output "项目" (CoreGuard.projectFile ())
        Report.line output "目标框架" cfg.Framework
        Report.line output "产物" dll

        // ① fsproj：mgd 两个不复制，Interop 两个复制本地；任何 acmgd 都不许出现
        let names =
            cfg.References
            |> List.map (fun r -> r.Name.ToLowerInvariant())
            |> List.sort

        Should.equal [ "accoremgd"; "acdbmgd"; "autodesk.autocad.interop"; "autodesk.autocad.interop.common" ] names

        for reference in cfg.References do
            let key = reference.Name.ToLowerInvariant()
            let expectedPrivate = if CoreGuard.coreMgd.Contains key then "false" else "true"

            Report.line2 output "引用" reference.Name (sprintf "%s　Private=%s（期望 %s）" reference.Hint reference.Private expectedPrivate)
            Should.equal true (File.Exists reference.Hint)
            Should.equal false (Path.GetFileName(reference.Hint).ToLowerInvariant().StartsWith "acmgd")
            Should.equal expectedPrivate (reference.Private.Trim().ToLowerInvariant())

        // 合并产物依赖 OsHost：主机侧的 STA / COM / 进程账本仍由它提供
        let projectRefs =
            XDocument.Load(CoreGuard.projectFile ()).Descendants(XName.Get "ProjectReference")
            |> Seq.map (fun e ->
                match e.Attribute(XName.Get "Include") with
                | null -> ""
                | a -> a.Value)
            |> Seq.toList

        for row in projectRefs do
            Report.line2 output "项目引用" "" row

        Should.equal true (projectRefs |> List.exists (fun p -> p.Contains "OsHost.fsproj"))

        // 主机侧驱动不编进 NETLOAD 插件（上一轮刚定下的分层，一并守住）
        Report.line2 output "编译清单" "文件数" (string cfg.Compiles.Length)

        for file in cfg.Compiles do
            Report.line2 output "编译清单" "" file

        Should.equal false (cfg.Compiles |> List.exists (fun f -> f.Contains "DwgProbeHost"))

        // ② 源码：零编辑器 / UI API
        let sources =
            cfg.Compiles
            |> List.map (fun f -> Path.GetFullPath(Path.Combine(CoreGuard.projectDir (), f.Replace('/', '\\'))))

        let hits = CoreGuard.uiHits sources
        Report.line2 output "源码" "UI 命中" (if hits.IsEmpty then "0" else String.concat " | " hits)
        Should.equal [] hits

        // ③ 输出目录：Autodesk DLL 一份都不许复制过来
        let copies = CoreGuard.autodeskCopies (CoreGuard.outputDir ())
        Report.line2 output "输出目录" "Autodesk 副本" (if copies.IsEmpty then "0" else String.concat " | " copies)
        Should.equal [] copies

        // ④ 编译产物：AssemblyRef 表是最终证据
        if not (File.Exists dll) then
            Assert.Skip("插件还没编译（先 dotnet build xUnitHost.slnx）：" + dll)
        else
            let refs = CoreGuard.assemblyRefs dll
            let lowered = refs |> List.map (fun name -> name.ToLowerInvariant())

            for name in refs do
                Report.line2 output "AssemblyRef" "" name

            Should.equal false (lowered |> List.exists (fun name -> name.StartsWith "acmgd"))
            Should.equal true (lowered |> List.contains "accoremgd")
            Should.equal true (lowered |> List.contains "acdbmgd")
            Should.equal true (lowered |> List.contains "autodesk.autocad.interop")

            let spaces = CoreGuard.autodeskNamespaces dll
            let bad = spaces |> List.filter (fun space -> not (CoreGuard.allowedSpaces.Contains space))

            for space in spaces do
                Report.line2 output "TypeRef" "" space

            Should.equal [] bad
            Report.conclusion output "通过：Core Console 链只含 mgd/Interop 白名单，引用/源码/输出目录均无 UI 依赖"
    }

    [<GuardedFact>]
    member this.``真机 NETLOAD 加载插件 XH_HELLO 与 XH_DB 都要跑通``() : Task = task {
        Report.title output "合并插件真机　NETLOAD → XH_HELLO / XH_DB"

        let root = CoreGuard.root ()
        let dll = CoreGuard.pluginDll ()
        let exe = @"C:\Program Files\Autodesk\AutoCAD 2020\accoreconsole.exe"
        let seedSource = @"C:\Program Files\Autodesk\AutoCAD 2020\Express\brkline.dwg"

        if not (File.Exists dll) then Assert.Skip("插件还没编译：" + dll)
        if not (File.Exists exe) then Assert.Skip("找不到 accoreconsole.exe：" + exe)
        if not (File.Exists seedSource) then Assert.Skip("找不到种子 DWG：" + seedSource)

        // accoreconsole 是无头独立进程，和用户手上开着的 acad.exe 互不干扰。
        // 不替人关任何实例；只记录前后差集，确认自己起的那个确实退干净了。
        let before = Report.procIds "accoreconsole"

        let work = Path.Combine(Path.GetTempPath(), "xUnitHost-coreguard")
        Directory.CreateDirectory work |> ignore

        let seed = Path.Combine(work, "seed.dwg")
        let scr = Path.Combine(work, "netload.scr")
        let logPath = Path.Combine(work, "plugin.log")
        let stdoutPath = Path.Combine(work, "acad-stdout.txt")

        for path in [ seed; scr; logPath; stdoutPath ] do
            if File.Exists path then File.Delete path

        File.Copy(seedSource, seed, true)
        File.SetAttributes(seed, FileAttributes.Normal)

        // 路径用正斜杠，LISP 字符串里的反斜杠会被吃掉
        let dllPosix = dll.Replace('\\', '/')

        let script =
            [ "(setvar \"secureload\" 0)"
              "(setvar \"filedia\" 0)"
              sprintf "(command \"_.netload\" \"%s\")" dllPosix
              "XH_HELLO"
              "XH_DB"
              "_.quit _y" ]
            |> String.concat "\r\n"

        File.WriteAllText(scr, script + "\r\n", Encoding.ASCII)

        Report.line output "插件" dll
        Report.line output "脚本" scr

        for row in script.Split('\r', '\n') |> Array.filter (fun s -> s <> "") do
            Report.line2 output "脚本" "" row

        let psi = ProcessStartInfo(exe)
        psi.Arguments <- sprintf "/i \"%s\" /s \"%s\"" seed scr
        psi.UseShellExecute <- false
        psi.CreateNoWindow <- true
        psi.RedirectStandardOutput <- true
        psi.RedirectStandardError <- true
        // AUTORUN=0：Initialize 只报「加载了」，不替命令干活 —— 命令注册失败就一定会漏行
        psi.EnvironmentVariables.["ACADMGDHOST_LOG"] <- logPath
        psi.EnvironmentVariables.["ACADMGDHOST_AUTORUN"] <- "0"

        use proc = Process.Start psi
        let outTask = proc.StandardOutput.ReadToEndAsync()
        let errTask = proc.StandardError.ReadToEndAsync()
        let exitTask = proc.WaitForExitAsync()
        let! _ = Task.WhenAny(exitTask, Task.Delay(180000))
        let timedOut = not exitTask.IsCompleted
        if timedOut then proc.Kill(true)
        do! exitTask
        let! _ = Task.WhenAll<string>([| outTask; errTask |])

        let stdoutText = outTask.Result
        let stderrText = errTask.Result
        let exitCode = proc.ExitCode

        File.WriteAllText(stdoutPath, stdoutText, Encoding.UTF8)
        Report.line output "退出码" (string exitCode)
        Report.line output "stdout" (sprintf "%d 字符" stdoutText.Length)
        Report.line output "stderr" (if String.IsNullOrWhiteSpace stderrText then "(空)" else stderrText.Trim())

        // 插件日志由 .NET Framework 的 Console/Encoding.Default 写成系统 ANSI，交给 TextFile 认编码
        let! enc, lines =
            if File.Exists logPath then
                TextFile.decodeAllLinesAsync logPath
            else
                Task.FromResult<string * string[]>(("(无日志)", [||]))

        Report.line2 output "日志" "编码" enc
        Report.line2 output "日志" "行数" (string lines.Length)

        for i, row in lines |> Array.mapi (fun i row -> i, row) do
            Report.line2 output "日志" (string (i + 1)) row

        let contains (word: string) = lines |> Array.exists (fun row -> row.Contains word)

        Should.equal false timedOut
        Should.equal 0 exitCode
        Should.equal true (contains "loaded")           // IExtensionApplication.Initialize
        Should.equal true (contains "assembly")         // XH_HELLO → Probe.banner
        Should.equal true (contains "framework")
        Should.equal true (contains "modelspace")       // XH_DB → Probe.database
        Should.equal false (contains "读不了")

        let leftovers = Set.difference (Report.procIds "accoreconsole") before
        Report.line output "现场" (if leftovers.IsEmpty then "无新增 accoreconsole 残留" else string leftovers)
        Should.equal Set.empty<int> leftovers
        Report.conclusion output "通过：NETLOAD 加载成功，命令注册有效，数据库 API 在无头进程里可用"
    }

    [<GuardedFact>]
    member this.``守卫自检 违规样本必被抓 注释里的同名文字不误报``() : Task = task {
        Report.title output "合规守卫自检　负向样本必须拦得住"

        let work = Path.Combine(Path.GetTempPath(), "xUnitHost-coreguard", "negative")
        Directory.CreateDirectory work |> ignore

        // 注释里出现这些字是允许的（Probe.fs 的说明就这么写），代码里出现就不允许
        let clean = Path.Combine(work, "clean.fs")
        let dirty = Path.Combine(work, "dirty.fs")
        File.WriteAllText(clean, "// Editor.WriteMessage 不可用；acmgd.dll 也绝不能引\r\nlet x = 1\r\n", UTF8Encoding(false))
        File.WriteAllText(dirty, "let run () =\r\n    Editor.WriteMessage \"hi\"\r\n", UTF8Encoding(false))

        let cleanHits = CoreGuard.uiHits [ clean ]
        let dirtyHits = CoreGuard.uiHits [ dirty ]
        Report.line2 output "源码" "纯注释" (if cleanHits.IsEmpty then "0 命中（正确）" else String.concat " | " cleanHits)
        Report.line2 output "源码" "真违规" (String.concat " | " dirtyHits)
        Should.equal [] cleanHits
        Should.equal 1 (List.length dirtyHits)

        // Copy Local 检测也要能抓到真的副本，而不是永远返回空
        let fakeDir = Path.Combine(work, "bin")
        Directory.CreateDirectory fakeDir |> ignore
        let fake = Path.Combine(fakeDir, "AcMgd.dll")
        File.WriteAllBytes(fake, [||])
        let copies = CoreGuard.autodeskCopies fakeDir
        Report.line2 output "输出目录" "假副本" (String.concat " | " copies)
        Should.equal [ "acmgd.dll" ] copies

        // 文件缺失也要报出来，不能静悄悄当通过
        let missing = CoreGuard.uiHits [ Path.Combine(work, "不存在.fs") ]
        Report.line2 output "源码" "缺失文件" (String.concat " | " missing)
        Should.equal 1 (List.length missing)

        Report.conclusion output "通过：违规代码 / DLL 副本 / 文件缺失都会被拦，注释里的说明不误报"
    }
