namespace XUnitHost

open System
open System.Diagnostics
open System.IO
open System.Reflection
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit

/// 五角星：实验代码的纯几何自检 + 一条纪律护栏。
/// StarGeometry / Star 已从 AcadMgdHost 搬进本项目，插件那边不再有 `XH_STAR`，
/// 所以这里只验公式本身，以及「纯几何的公开签名不许沾 AutoCAD 类型」。
/// 真要再画一张图，得把 Star.fs 搬回插件并恢复那个命令 —— 本进程里调不了它。
type AcadMgdStarTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``五角星 十顶点几何自检，不碰真机``() : Task = task {
        Report.title output "五角星　十顶点几何（纯计算，不碰真机）"
        let points = StarGeometry.vertices 0.0 0.0 100.0

        Report.line output "顶点数" (string (List.length points))
        Should.equal 10 (List.length points)

        let (x0, y0) = List.head points
        Report.line output "第一点" (sprintf "(%.6f, %.6f)" x0 y0)
        Should.equal true (Math.Abs x0 < 1e-9 && Math.Abs(y0 - 100.0) < 1e-9)

        let radii = points |> List.mapi (fun i (x, y) -> i, Math.Sqrt(x * x + y * y))
        let outer = radii |> List.filter (fun (i, _) -> i % 2 = 0) |> List.map snd
        let inner = radii |> List.filter (fun (i, _) -> i % 2 = 1) |> List.map snd

        Report.line output "外半径" (sprintf "%.6f" (List.max outer))
        Report.line output "内半径" (sprintf "%.6f" (List.max inner))
        Report.line output "半径比" (sprintf "%.9f" StarGeometry.innerRatio)
        Should.equal true (outer |> List.forall (fun r -> Math.Abs(r - 100.0) < 1e-9))
        Should.equal true (inner |> List.forall (fun r -> Math.Abs(r - 100.0 * StarGeometry.innerRatio) < 1e-9))

        let perimeter = StarGeometry.perimeter points
        Report.line output "闭合周长" (sprintf "%.6f" perimeter)
        Should.equal true (perimeter > 0.0)
        Report.conclusion output "通过：10 点交替内外半径、首点在正上方、闭合周长可算"
    }

    /// 「纯几何不许碰 AutoCAD」的护栏。
    /// xUnitHost 现在引了 acdbmgd（给留档的 Star.fs 编译用），编译期任何 AutoCAD 类型都能解析。
    /// 哪天有人往 StarGeometry 里塞一个 `Database` 参数，编译照样过，但本进程一调用就崩 ——
    /// 那是运行期才炸的坑。所以在签名层面先扫一遍，把「运行期炸」提前成「这条 Fact 红」。
    [<GuardedFact>]
    member this.``五角星 纯几何的公开签名不沾任何 AutoCAD 类型``() : Task = task {
        Report.title output "五角星　纯几何的边界（本进程直接调用它）"

        let asm = Assembly.GetExecutingAssembly()
        Report.line output "程序集" (asm.GetName().Name)

        let geometry = asm.GetType "XUnitHost.StarGeometry"
        Report.line output "类型" (if isNull geometry then "(缺失)" else geometry.FullName)
        Assert.NotNull geometry

        let flags = BindingFlags.Public ||| BindingFlags.Static ||| BindingFlags.DeclaredOnly

        /// 判定一个类型是不是来自 AutoCAD：先看程序集名，再看命名空间兜底
        let isAutodesk (t: Type) =
            match t.Assembly.GetName().Name with
            | "acdbmgd"
            | "accoremgd"
            | "acmgd" -> true
            | _ ->
                not (isNull t.Namespace)
                && t.Namespace.StartsWith("Autodesk.AutoCAD", StringComparison.OrdinalIgnoreCase)

        /// 取一个签名类型；解析不出来就是「它引用了缺失的程序集」，本身也是违规
        let attempt (get: unit -> Type) =
            try Ok(get ()) with ex -> Error ex.Message

        let rows =
            [ for m in geometry.GetMethods flags do
                  yield m.Name, attempt (fun () -> m.ReturnType)
                  for p in m.GetParameters() do
                      yield sprintf "%s 的 %s" m.Name p.Name, attempt (fun () -> p.ParameterType)
              for p in geometry.GetProperties flags do
                  yield p.Name, attempt (fun () -> p.PropertyType)
              for f in geometry.GetFields flags do
                  yield f.Name, attempt (fun () -> f.FieldType) ]

        let cad =
            rows
            |> List.choose (fun (name, resolved) ->
                match resolved with
                | Ok t when isAutodesk t -> Some(sprintf "%s ⇒ %s" name t.FullName)
                | _ -> None)

        let broken =
            rows
            |> List.choose (fun (name, resolved) ->
                match resolved with
                | Error message -> Some(sprintf "%s ⇒ %s" name message)
                | _ -> None)

        Report.line output "签名项" (string rows.Length)
        Report.line output "AutoCAD" (if cad.IsEmpty then "0 处" else String.concat " | " cad)
        Report.line output "解析失败" (if broken.IsEmpty then "0 处" else String.concat " | " broken)
        Report.line output "判定" "纯几何只吃 BCL 类型，本进程可以直接算"
        Assert.Empty cad
        Assert.Empty broken
        Report.conclusion output "通过：公开签名全是 BCL 类型，本进程调用安全"
    }
