/// PID_ELEMENT_ROW 图纸视觉列顺序调整：材料/压力/尺寸 → 尺寸/材料/压力。
/// 真机小步 Fact：只读清点 → 备份改对齐点 + ATTSYNC → 保存 → 复制并打开副本 → 读副本核对。
/// 环境变量：XUNITHOST_DWG / XUNITHOST_ACAD_PID
namespace XUnitHost

open System
open System.Globalization
open System.IO
open System.Text
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Autodesk.AutoCAD.Interop
open Autodesk.AutoCAD.Interop.Common
open AutoCADHost
open OsHost

module AutoCADTask = AutoCADHost.AutoCADTask

module internal VisualOrder =

    let blockName = "PID_ELEMENT_ROW"
    let inv = CultureInfo.InvariantCulture

    /// 目标对齐中心 X：尺寸→原材料的列, 材料→原压力的列, 压力→原尺寸的列
    let targetX =
        [ "Size", 121.0
          "Material", 131.0
          "Pressure", 141.0 ]
        |> Map.ofList

    let moving = [ "Size"; "Material"; "Pressure" ]

    /// 按 X 平移某对象的坐标属性，Y/Z 不变
    let shiftX (dx: float) (name: string) (o: obj) =
        let cur = SpecAttr.rawGet name o
        let x, y, z = SpecAttr.xyz cur
        SpecAttr.rawSet name (box [| x + dx; y; z |]) o

    /// 当前块定义三个目标属性 → 目标 X 的平移量
    let deltasOf (blk: IAcadBlock) =
        SpecAttr.attrsOf blk
        |> List.choose (fun a ->
            match Map.tryFind a.TagString targetX with
            | Some tx ->
                let curX = SpecAttr.coord (SpecAttr.rawGet "TextAlignmentPoint" a) 0
                Some(a.TagString, tx - curX)
            | None -> None)
        |> Map.ofList

    /// 参照里目标属性的对齐点（相对 base 的 X 偏移）
    let refATMap (doc: IAcadDocument) =
        [ for i in 0 .. int doc.ModelSpace.Count - 1 do
              match doc.ModelSpace.Item(i) with
              | :? IAcadBlockReference as r when r.Name = blockName ->
                  let bx, _, _ = SpecAttr.xyz r.InsertionPoint

                  for a in SpecAttr.refAttrsOf (r.GetAttributes()) do
                      if List.contains a.TagString moving then
                          let x, _, _ = SpecAttr.xyz (SpecAttr.rawGet "TextAlignmentPoint" a)
                          yield (i, a.TagString), x - bx
              | _ -> () ]
        |> Map.ofList

    let env (name: string) =
        match Environment.GetEnvironmentVariable name with
        | null -> ""
        | v -> v.Trim([| '"' |])

    let num (d: float) = d.ToString("0.####", inv)

    let workDir () = Path.Combine(Path.GetTempPath(), "xUnitHost-visualorder")
    let statePath () = Path.Combine(workDir (), "state.txt")
    let probePath stamp = Path.Combine(workDir (), sprintf "probe-%s.txt" stamp)

    type State =
        { Pid: int
          Target: string
          Backup: string
          Stamp: string }

    let writeState (st: State) =
        Directory.CreateDirectory(workDir ()) |> ignore

        File.WriteAllLines(
            statePath (),
            [ sprintf "PID=%d" st.Pid
              sprintf "TARGET=%s" st.Target
              sprintf "BACKUP=%s" st.Backup
              sprintf "STAMP=%s" st.Stamp ],
            UTF8Encoding(true)
        )

    let readState () : State =
        let lines = File.ReadAllLines(statePath ())

        let get key =
            lines
            |> Array.tryFind (fun row -> row.StartsWith(key + "="))
            |> Option.map (fun row -> row.Substring(key.Length + 1))
            |> Option.defaultValue ""

        { Pid = get "PID" |> int
          Target = get "TARGET"
          Backup = get "BACKUP"
          Stamp = get "STAMP" }

    let attachAndFind (st: State) =
        task {
            let! app = AutoCADTask.GetApplicationAsync st.Pid
            return STA.run(fun () -> SpecAttr.findDoc app st.Target)
        }

    /// 模型空间里的文字实体（表头），dump 文本 + 插入点
    let textRows (doc: IAcadDocument) =
        [ for i in 0 .. int doc.ModelSpace.Count - 1 do
              let e = doc.ModelSpace.Item(i)

              if e.EntityName = "AcDbText" || e.EntityName = "AcDbMText" then
                  let txt =
                      try
                          string (SpecAttr.rawGet "TextString" e)
                      with _ -> "<ERR>"

                  let ip =
                      try
                          SpecAttr.ptText (SpecAttr.rawGet "InsertionPoint" e)
                      with _ -> "<ERR>"

                  yield sprintf "TEXT|%d|%s|%s|%s" i e.EntityName ip txt ]

    /// 参照内三个目标属性的对齐点坐标
    let refTargetRows (doc: IAcadDocument) =
        [ for i, basePt, vals in SpecAttr.refsOf doc do
              for tag in [ "Size"; "Material"; "Pressure" ] do
                  match vals |> List.tryFind (fun (t, _) -> t = tag) with
                  | Some _ ->
                      // 从原始参照对象取对齐点
                      let mutable r = null : IAcadBlockReference

                      for j in 0 .. int doc.ModelSpace.Count - 1 do
                          match doc.ModelSpace.Item(j) with
                          | :? IAcadBlockReference as br when br.Name = blockName && j = i ->
                              r <- br
                          | _ -> ()

                      if not (isNull r) then
                          let ras =
                              r.GetAttributes()
                              |> SpecAttr.refAttrsOf
                              |> List.tryFind (fun a -> a.TagString = tag)

                          match ras with
                          | Some a ->
                              let at =
                                  try
                                      SpecAttr.ptText (SpecAttr.rawGet "TextAlignmentPoint" a)
                                  with _ -> "<ERR>"

                              yield sprintf "REFAT|%d|%s|%s" i tag at
                          | None -> ()
                  | None -> () ]

    /// 全量快照：块属性 + 模型空间文字 + 参照属性坐标
    let snapshot (doc: IAcadDocument) =
        let rows = SpecAttr.dump doc
        let texts = textRows doc
        let refats = refTargetRows doc
        rows @ texts @ refats

type XhVisualOrderProbeTest(output: ITestOutputHelper) =
    [<GuardedFact>]
    member this.``视觉顺序 1备份并只读清点``() : Task = task {
        Report.title output "视觉顺序　备份 + 只读清点"
        let target = VisualOrder.env "XUNITHOST_DWG"
        let pidText = VisualOrder.env "XUNITHOST_ACAD_PID"
        if target = "" || pidText = "" then Assert.Skip("要设 XUNITHOST_DWG 和 XUNITHOST_ACAD_PID")
        let pid = int pidText
        if not (File.Exists target) then Assert.Skip("找不到图纸：" + target)
        let! app = AutoCADTask.GetApplicationAsync pid
        let stamp = DateTime.Now.ToString("yyyyMMddHHmmss")
        Directory.CreateDirectory(VisualOrder.workDir ()) |> ignore
        let backup = Path.Combine(VisualOrder.workDir (), sprintf "backup-%s.dwg" stamp)
        File.Copy(target, backup, true)
        let doc = STA.run(fun () -> SpecAttr.findDoc app target)
        let rows = STA.run(fun () -> VisualOrder.snapshot doc)
        let probe = VisualOrder.probePath stamp
        File.WriteAllLines(probe, rows, UTF8Encoding(true))
        VisualOrder.writeState { Pid = pid; Target = target; Backup = backup; Stamp = stamp }
        Report.line output "目标" target
        Report.line output "备份" (sprintf "%s（%d 字节）" backup (FileInfo(backup).Length))
        Report.line output "明细" probe
        Report.line2 output "清点" "模型空间文字" (string (rows |> List.filter (fun r -> r.StartsWith "TEXT|")).Length)
        for r in rows do Report.line output "DUMP" r
        Report.conclusion output "通过：已备份并导出视觉顺序快照"
    }
