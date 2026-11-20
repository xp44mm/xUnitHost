/// 云图脱硝：按 HJ 562-2010 与计算书结果，生成《氨空混合器技术规范书》（仅本体设备）docx。
/// 现场无 Word 时用独立模式起自己的实例，新建文档、写内容、SaveAs 到目标路径、只关这份新文档；
/// 稀释风机/氨气计量减压阀组/风道等辅机仅作为接口边界条件，不进入本体设备规范与供货范围。
namespace XUnitHost

open System
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Word
open OsHost
open WordHost

module internal YuntuMixerSpec =

    let target = @"C:\崔胜利\群有\云图\氨空混合器技术规范书.docx"

    type Block =
        | Title of string
        | Head1 of string
        | Head2 of string
        | Para of string
        | Tbl of string[] * string[][]

    let blocks : Block list =
        [ Title "云图控股磷石膏制酸系统脱硝工程"
          Title "氨空混合器技术规范书（本体）"
          Para "编制日期：2026-11-20　　编制依据：技术协议/技术方案、云图计算书.xlsx、HJ 562-2010"
          Para "说明：本规范书仅针对氨空混合器本体设备；稀释风机、氨气计量减压阀组、稀释风道与 AIG 分配管、仪表控制系统均不属于本体供货范围，仅作为接口边界条件列出。标注“设计取值/估算”的参数需在施工图阶段按管路阻力计算与设备选型复核。"

          Head1 "1　总则"
          Head2 "1.1　适用范围"
          Para "本规范书适用于云图控股磷石膏制酸系统 SCR 脱硝工程所用氨空混合器本体（含壳体、静态混合元件、氨气分配与喷入管、接口法兰、氨气入口阻火器、取样与排净接口）的设计、制造、检验与验收。本工程为单台机组配置。"
          Head2 "1.2　设计依据"
          Tbl
            ([| "序号"; "标准/文件"; "适用条款" |],
             [| [| "1"; "HJ 562-2010 火电厂烟气脱硝工程技术规范 选择性催化还原法"; "6.4.3.1 氨浓度≤5%、6.4.3.4 混合方式、6.4.4 混合气体喷射" |]
                [| "2"; "GB/T 150 压力容器"; "壳体设计、制造与检验" |]
                [| "3"; "HG/T 20592 钢制管法兰"; "本体接口法兰等级" |]
                [| "4"; "GB/T 20801 压力管道规范 工业管道"; "氨气侧（进气 0.6 MPa）" |]
                [| "5"; "GB 50264 工业设备及管道绝热工程设计规范"; "本体保温与防结露" |]
                [| "6"; "云图脱硝催化剂技术协议 / 技术方案"; "工艺设计条件" |]
                [| "7"; "云图计算书.xlsx 第五~七章"; "NOx 脱除量、NH3 耗量、稀释风量" |] |])
          Head2 "1.3　一般要求"
          Para "（1）本体按稀释后混合气体中氨气体积浓度不高于 5% 设计（HJ 562-2010 6.4.3.1），正常工况约 4.57%。"
          Para "（2）本体采用管道式静态混合，设螺旋叶片或 SV 型混合元件，喷氨点下游设混合增强措施（6.4.3.4），混合不均匀度按第 3.2 条保证。"
          Para "（3）本体壳体设计压力须覆盖烟道内正压 30 kPa（表压）与稀释风进口压力；氨气侧按进气 0.6 MPa（表压）定级。氨系统严禁使用铜及铜合金构件。"
          Para "（4）本规范书数值取自已完成的工艺计算；接口条件由系统其他设备保证，本体设计不得突破第 2 章边界。"

          Head1 "2　设计边界条件（由系统提供，非本体供货）"
          Head2 "2.1　气体介质条件"
          Tbl
            ([| "序号"; "项目"; "数值"; "单位"; "来源/说明" |],
             [| [| "1"; "稀释风设计风量（进入本体）"; "1563.76"; "Nm³/h"; "计算书第七章，理论风量+10%裕量" |]
                [| "2"; "理论最小稀释空气量（氨 5%）"; "1421.60"; "Nm³/h"; "计算书第七章" |]
                [| "3"; "稀释风温度（设计取值）"; "20"; "℃"; "环境空气典型值，可按实际热源修正" |]
                [| "4"; "氨气进气压力（表压）"; "0.6"; "MPa"; "用户给定，进入本体前" |]
                [| "5"; "实际纯 NH3 耗量"; "56.7839"; "kg/h"; "计算书第六章（理论 56.2386+逃逸 0.5453）" |]
                [| "6"; "标态氨气体积流量"; "74.82"; "Nm³/h"; "56.7839/17×22.4" |]
                [| "7"; "混合气出口压力（表压）"; "≥30+阻力"; "kPa"; "须克服烟道内正压 30 kPa 并克服喷射系统阻力" |]
                [| "8"; "NOx 基准"; "以 NO 计"; "—"; "NH3:NO=1:1，质量比 17/30" |] |])
          Head2 "2.2　安装环境条件"
          Tbl
            ([| "序号"; "项目"; "数值"; "单位"; "来源/说明" |],
             [| [| "1"; "烟道内压力（表压）"; "+30"; "kPa"; "用户给定，混合气喷入点背压" |]
                [| "2"; "当地大气压"; "101.21"; "kPa"; "松滋年均气压" |]
                [| "3"; "工况绝压"; "131.21"; "kPa"; "101.21+30（计算书 D11）" |]
                [| "4"; "烟气温度"; "415~450"; "℃"; "设计 430℃，短时上限 450℃" |]
                [| "5"; "标况烟气量"; "218120"; "Nm³/h"; "技术协议表2/表3，单台" |]
                [| "6"; "SCR 入口 / 出口 NOx"; "≤500 / ≤45"; "mg/Nm³"; "技术协议表2，效率 ≥91%" |]
                [| "7"; "NH3 逃逸"; "≤2.5"; "mg/Nm³"; "技术协议表6" |]
                [| "8"; "年运行小时"; "8000"; "h"; "计算书口径" |] |])

          Head1 "3　本体技术参数与性能保证"
          Head2 "3.1　本体主要技术参数"
          Tbl
            ([| "序号"; "参数"; "数值"; "单位"; "来源/说明" |],
             [| [| "1"; "结构型式"; "管道式静态混合器"; "—"; "风主管与氨支管汇合后经混合元件" |]
                [| "2"; "稀释风进口流量（设计）"; "1563.76"; "Nm³/h"; "系统提供，见 2.1" |]
                [| "3"; "氨气进口流量（设计）"; "74.82"; "Nm³/h（标态）"; "对应实际纯 NH3 56.7839 kg/h" |]
                [| "4"; "混合后氨浓度"; "4.57"; "vol.%"; "≤5%（HJ 562-2010 6.4.3.1）" |]
                [| "5"; "混合不均匀度"; "≤5"; "%（相对均方根）"; "AIG 入口截面测量，设计保证值" |]
                [| "6"; "本体压降"; "≤1.5（设计取值）"; "kPa"; "含静态混合元件，以供货商保证值为准" |]
                [| "7"; "壳体设计压力（表压）"; "0.1"; "MPa"; "覆盖风机出口与烟道背压，设计取值" |]
                [| "8"; "氨气侧设计压力（表压）"; "1.0"; "MPa"; "进气 0.6 MPa，按 GB/T 20801 定级，设计取值" |]
                [| "9"; "设计温度"; "按进口介质温度确定"; "—"; "施工图阶段按实际热源与烟道辐射复核" |] |])
          Head2 "3.2　性能保证"
          Para "（1）稀释后氨气体积浓度 ≤5%，正常工况约 4.57%，满足 HJ 562-2010 6.4.3.1。"
          Para "（2）氨/空气混合不均匀度（相对均方根偏差）≤5%，在 AIG 入口截面测量。"
          Para "（3）本体压降 ≤1.5 kPa（含静态混合元件，设计取值，以供货商保证值为准）。"
          Para "（4）壳体与氨气侧在设计压力下无泄漏；阻火器、取样与排净接口齐全可用。"
          Para "（5）年运行 8000 h，连续稳定；氨逃逸 ≤2.5 mg/Nm³ 由 SCR 系统整体保证。"

          Head1 "4　本体结构与材质"
          Head2 "4.1　结构"
          Para "采用管道式混合器：稀释风主管与氨气支管在进入 AIG 前汇合，经静态混合元件（螺旋叶片或 SV 型，可抽芯检修）充分混合后进入分配管。壳体按表压 0.1 MPa 设计，接口法兰按 HG/T 20592 选取。氨气入口设阻火器，本体设排净口与取样口。氨气计量、减压与调节阀组位于本体上游，不属于本体供货范围。"
          Head2 "4.2　材质"
          Tbl
            ([| "部件"; "推荐材质"; "说明" |],
             [| [| "混合器壳体"; "Q345R 或 304 不锈钢"; "按介质与温度复核，接触氨侧优先 304" |]
                [| "静态混合元件"; "304 不锈钢"; "可抽芯检修" |]
                [| "氨气分配与喷入管"; "304 不锈钢 / 20# 无缝钢管"; "氨侧按 GB/T 20801，设计压力 1.0 MPa" |]
                [| "接口法兰/垫片"; "HG/T 20592 PN16"; "氨用垫片，禁铜合金" |]
                [| "阻火器"; "304 不锈钢"; "设于氨气入口" |]
                [| "取样/排净接口"; "304 不锈钢"; "DN15" |] |])

          Head1 "5　接口条件"
          Tbl
            ([| "接口"; "数量"; "参数"; "备注" |],
             [| [| "稀释风进口"; "1"; "DN250，1563.76 Nm³/h，20℃"; "接稀释风机出口（系统提供）" |]
                [| "氨气进口"; "1"; "DN25（设计取值），0.6 MPa，74.82 Nm³/h"; "接氨气计量减压阀组（系统提供）" |]
                [| "混合气出口"; "1"; "DN250，≥30 kPa"; "接 AIG 分配管（系统提供）" |]
                [| "排净/取样口"; "若干"; "DN15"; "本体自带" |]
                [| "仪表接口"; "1 套"; "压力/温度/流量测点预留"; "信号接 DCS（系统提供）" |] |])

          Head1 "6　检测与控制接口"
          Para "（1）本体预留测点：稀释风进口压力与温度、氨气进口压力与流量、混合气出口压力与温度、取样口。"
          Para "（2）本体不单独设置 PLC，所有信号接入 DCS；联锁逻辑由系统实现，本体提供取源部件与执行元件接口。"
          Para "（3）系统联锁要求（由系统实现）：稀释风机停运或风量低 → 切断氨气；氨气压力低/流量低 → 报警并切断；烟道正压异常升高 → 报警；氨泄漏检测报警 → 切断氨气并启通风。"

          Head1 "7　制造、检验与验收"
          Para "（1）壳体焊接按 GB/T 150 执行，焊缝按相应等级进行无损检测；材质证明与焊接记录随货提供。"
          Para "（2）氨气侧按 GB/T 20801 进行强度试验与气密性试验；氨系统严禁使用铜及铜合金构件。"
          Para "（3）出厂前进行 1.5 倍设计压力水压试验与气密试验，出具检验报告。"
          Para "（4）现场安装后进行吹扫、气密性试验、混合均匀度测试与热态调试，性能考核按技术协议执行。"

          Head1 "8　供货范围"
          Tbl
            ([| "序号"; "设备/材料"; "数量"; "备注" |],
             [| [| "1"; "氨空混合器本体（壳体+静态混合元件）"; "1 台"; "含氨气分配与喷入管" |]
                [| "2"; "氨气入口阻火器"; "1 件"; "304 不锈钢" |]
                [| "3"; "取样口与排净口"; "若干"; "DN15，本体自带" |]
                [| "4"; "接口法兰与垫片"; "1 套"; "HG/T 20592 PN16" |]
                [| "5"; "随机备件与专用工具"; "1 批"; "按供货商清单" |]
                [| "6"; "技术文件"; "1 套"; "材质证明、试验报告、安装维护说明书" |] |])
          Para "不属于本体供货范围：稀释风机及其进出口阀件、氨气计量减压阀组、稀释风道与 AIG 分配管、仪表控制系统及联锁逻辑。"

          Head1 "9　附则"
          Para "本规范书与计算书、技术协议共同构成设计依据；如参数冲突，以技术协议保证值与本规范书设计取值中较严者为准。施工中如需调整设计取值，须经设计方确认并更新计算书。"
          Para "（完）" ]

    let norm (s: string) =
        if isNull s then "" else s.Replace("\r", "").Replace("\a", "").Trim()

open YuntuMixerSpec

type YuntuMixerSpecTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图 生成氨空混合器本体技术规范书``() : System.Threading.Tasks.Task =
        task {
            Report.title output "云图脱硝：生成《氨空混合器技术规范书（本体）》docx（独立模式）"

            // 一次性命令要求现场无 Word；在跑绝不碰用户正开着的文档
            let pids = Report.procIds "WINWORD"
            Report.line output "现场WINWORD" (sprintf "%A" pids)
            Should.equal Set.empty pids

            // 目标若已存在，先备份到临时目录（可重跑）
            if File.Exists YuntuMixerSpec.target then
                let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
                let b = Path.Combine(Path.GetTempPath(), sprintf "氨空混合器本体规范书[重写前]%s.docx" stamp)
                File.Copy(YuntuMixerSpec.target, b, true)
                Report.line output "旧版备份" (sprintf "%s　%d 字节" b (FileInfo(b).Length))

            let summary =
                match WordHost.Host.execQuery(fun app ->
                    let alertsWas = app.DisplayAlerts
                    app.DisplayAlerts <- WdAlertLevel.wdAlertsNone

                    let mutable template: obj = Type.Missing
                    let mutable newTemplate: obj = box false
                    let mutable docType: obj = box WdNewDocumentType.wdNewBlankDocument
                    let mutable visible: obj = box false
                    let doc = app.Documents.Add(&template, &newTemplate, &docType, &visible)

                    let freshPath = try doc.Path with _ -> ""
                    if not (String.IsNullOrWhiteSpace freshPath) then
                        failwithf "新文档却已有路径「%s」，拒绝写入" freshPath

                    let styleJustWritten (text: string) (style: obj option) =
                        match style with
                        | None -> ()
                        | Some s ->
                            let count = doc.Paragraphs.Count
                            let targetPara =
                                [ count .. -1 .. max 1 (count - 3) ]
                                |> List.map(fun i -> doc.Paragraphs.Item(i))
                                |> List.tryFind(fun p -> try YuntuMixerSpec.norm p.Range.Text = YuntuMixerSpec.norm text with _ -> false)
                            match targetPara with
                            | Some p -> let mutable value = s in p.set_Style(&value)
                            | None -> ()

                    let writePara (text: string) (style: obj option) =
                        doc.Content.InsertAfter(text + "\r")
                        styleJustWritten text style

                    let writeTable (header: string[]) (rows: string[][]) =
                        let last = doc.Paragraphs.Item(doc.Paragraphs.Count)
                        let tbl = doc.Tables.Add(last.Range, rows.Length + 1, header.Length)
                        header |> Array.iteri(fun j h -> tbl.Cell(1, j + 1).Range.Text <- h)
                        rows |> Array.iteri(fun i row -> row |> Array.iteri(fun j v -> tbl.Cell(i + 2, j + 1).Range.Text <- v))
                        (try
                            tbl.Borders.InsideLineStyle <- WdLineStyle.wdLineStyleSingle
                            tbl.Borders.OutsideLineStyle <- WdLineStyle.wdLineStyleSingle
                         with _ -> ())
                        doc.Content.InsertAfter("\r")

                    for block in YuntuMixerSpec.blocks do
                        match block with
                        | YuntuMixerSpec.Title t -> writePara t (Some(box WdBuiltinStyle.wdStyleTitle))
                        | YuntuMixerSpec.Head1 t -> writePara t (Some(box WdBuiltinStyle.wdStyleHeading1))
                        | YuntuMixerSpec.Head2 t -> writePara t (Some(box WdBuiltinStyle.wdStyleHeading2))
                        | YuntuMixerSpec.Para t -> writePara t None
                        | YuntuMixerSpec.Tbl(h, rs) -> writeTable h rs

                    let mutable fileName: obj = box YuntuMixerSpec.target
                    let mutable fmt: obj = box 12
                    doc.SaveAs2(&fileName, &fmt) |> ignore

                    let text = doc.Content.Text
                    let result =
                        {| FullName = doc.FullName
                           Saved = (try doc.Saved with _ -> true)
                           Paragraphs = (try doc.Paragraphs.Count with _ -> 0)
                           Tables = (try doc.Tables.Count with _ -> 0)
                           Length = text.Length
                           Text = text |}

                    let mutable saveChanges: obj = box 0
                    doc.Close(&saveChanges) |> ignore
                    app.DisplayAlerts <- alertsWas
                    result) with
                | Ok v -> v
                | Error m -> failwithf "独立模式生成失败：%s" m

            Report.line output "认人" summary.FullName
            Report.line output "存盘" (sprintf "已落盘=%b　段落 %d　表格 %d　正文 %d 字" summary.Saved summary.Paragraphs summary.Tables summary.Length)

            let has (needle: string) = summary.Text.Contains needle
            for key in [ "氨空混合器技术规范书（本体）"; "HJ 562-2010"; "1563.76"; "1421.60"; "56.7839"; "0.6"; "+30"; "4.57"; "阻火器"; "供货范围"; "不属于本体供货范围" ] do
                Report.line2 output "关键内容" key (string (has key))
                Should.equal true (has key)
            for key in [ "稀释风机配置"; "2×100%"; "氨气计量与减压"; "4.2　稀释风机" ] do
                Report.line2 output "不应出现" key (string (has key))
                Should.equal false (has key)

            let diskPlain =
                use stream = new FileStream(YuntuMixerSpec.target, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                use zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read)
                let entry = zip.GetEntry "word/document.xml"
                use reader = new StreamReader(entry.Open())
                Text.RegularExpressions.Regex.Replace(reader.ReadToEnd(), "<[^>]+>", "")

            for key in [ "1563.76"; "1421.60"; "56.7839"; "HJ 562-2010"; "不属于本体供货范围" ] do
                Report.line2 output "磁盘核对" key (string (diskPlain.Contains key))
                Should.equal true (diskPlain.Contains key)

            Report.line output "文件" (sprintf "%s　%d 字节　mtime %s" YuntuMixerSpec.target (FileInfo(YuntuMixerSpec.target).Length) (File.GetLastWriteTime(YuntuMixerSpec.target).ToString "HH:mm:ss"))

            Report.conclusion output (sprintf "通过：已重写《氨空混合器技术规范书（本体）》——9 章 %d 表 %d 字；仅本体设备与接口边界，辅机不进供货范围；壳体 0.1 MPa、氨侧 1.0 MPa、氨浓度 4.57%%、烟道背压 30 kPa、氨气 0.6 MPa" summary.Tables summary.Length)
        }
