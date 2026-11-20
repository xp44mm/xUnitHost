/// 云图计算书：按「松滋 + 烟道内正压 30 kPa」修改「计算书」!D11 工况绝压。
/// D11 原按常压 101.325 kPa；松滋多年平均气压 1012.1 hPa = 101.21 kPa，
/// 表压 +30 kPa 换算绝压：101.21 + 30 = 131.21 kPa。
/// 同步改写 F11 与 A31 的压力依据说明，避免说明与数值矛盾。
/// 独立模式：从零起 Excel，改前备份到系统临时目录，保存后读回并核对 mtime。
namespace XUnitHost

open System
open System.Globalization
open System.IO
open System.Threading.Tasks
open Xunit
open FSharp.xUnit
open Microsoft.Office.Interop.Excel
open OsHost

module internal YuntuPressure =

    let target = @"C:\崔胜利\群有\云图\云图计算书.xlsx"
    let sheetName = "计算书"
    let addr = "D11"
    let oldValue = 101.325
    let localAtm = 101.21
    let gauge = 30.0
    let newValue = localAtm + gauge

    let noteF11 = "松滋年均气压101.21 kPa + 烟道正压30 kPa（表压）"

    let noteA31 =
        "换算假设：Nm³ 按 0℃、101.325 kPa；地点松滋，年均气压101.21 kPa，烟道内正压30 kPa（表压），工况绝压131.21 kPa；水蒸气0%故干湿基一致；实氧无需换算。"

    type Outcome =
        { Before: float
          After: float
          NoteF11: string
          NoteA31: string
          Q19: float
          E19: float
          Backup: string
          FullName: string }

    let text (sheet: Worksheet) (address: string) : string =
        match sheet.Range(address).Value2 with
        | null -> ""
        | v -> string v

    let number (sheet: Worksheet) (address: string) : float =
        Convert.ToDouble(sheet.Range(address).Value2, CultureInfo.InvariantCulture)

open YuntuPressure

type YuntuPressureTest(output: ITestOutputHelper) =

    [<GuardedFact>]
    member this.``云图计算书 D11按松滋正压改绝压131点21``() : Task =
        task {
            Report.title output "云图计算书：D11 按松滋烟道正压 30 kPa 改绝压 131.21 kPa"
            Report.requireClean "EXCEL"

            Assert.True(File.Exists YuntuPressure.target, sprintf "找不到目标文件：%s" YuntuPressure.target)

            let mtimeBefore = File.GetLastWriteTimeUtc YuntuPressure.target
            Report.line output "mtime改前" (mtimeBefore.ToString "o")

            let stamp = DateTime.Now.ToString "yyyyMMdd-HHmmss"
            let backup = Path.Combine(Path.GetTempPath(), sprintf "云图计算书[改压力前]%s.xlsx" stamp)
            File.Copy(YuntuPressure.target, backup, true)
            Assert.True(File.Exists backup, "备份没落成，停手")

            Report.line output "依据" "松滋年均气压1012.1 hPa=101.21 kPa；烟道内正压30 kPa（表压）；绝压=101.21+30=131.21 kPa"
            Report.line output "备份" (sprintf "%s　%d 字节" backup (FileInfo(backup).Length))

            let outcome: YuntuPressure.Outcome =
                Host.execOnceQuery Kind.Excel (fun app ->
                    match app with
                    | ExcelApp xl ->
                        xl.AskToUpdateLinks <- false
                        let book = ExcelHost.BookIO.openBook xl YuntuPressure.target false

                        try
                            let fullName = book.FullName
                            Report.line output "认人" fullName
                            Should.equal true (fullName.Contains "云图计算书.xlsx")

                            let sheet = book.Worksheets.Item(YuntuPressure.sheetName) :?> Worksheet
                            let before = YuntuPressure.number sheet YuntuPressure.addr
                            Report.line2 output "改前" YuntuPressure.addr (string before)

                            if abs (before - YuntuPressure.oldValue) > 0.0001 then
                                failwithf "停手：D11 现值 %.6f ≠ 预期 %.6f" before YuntuPressure.oldValue

                            let f11Before = YuntuPressure.text sheet "F11"
                            let a31Before = YuntuPressure.text sheet "A31"
                            Report.line2 output "改前" "F11" f11Before
                            Report.line2 output "改前" "A31" a31Before

                            sheet.Range(YuntuPressure.addr).Value2 <- box YuntuPressure.newValue
                            sheet.Range("F11").Value2 <- box YuntuPressure.noteF11
                            sheet.Range("A31").Value2 <- box YuntuPressure.noteA31

                            xl.CalculateFull()

                            let after = YuntuPressure.number sheet YuntuPressure.addr
                            let f11After = YuntuPressure.text sheet "F11"
                            let a31After = YuntuPressure.text sheet "A31"
                            let q19 = YuntuPressure.number sheet "D19"
                            let e19 = YuntuPressure.number sheet "E19"

                            Report.line2 output "读回" YuntuPressure.addr (string after)
                            Report.line2 output "读回" "F11" f11After
                            Report.line2 output "读回" "A31" a31After
                            Report.line2 output "联动" "D19" (sprintf "%.2f m³/h" q19)
                            Report.line2 output "联动" "E19" (sprintf "%.2f m³/s" e19)

                            Should.equal YuntuPressure.newValue after
                            Should.equal YuntuPressure.noteF11 f11After
                            Should.equal YuntuPressure.noteA31 a31After

                            book.Save()

                            { Before = before
                              After = after
                              NoteF11 = f11After
                              NoteA31 = a31After
                              Q19 = q19
                              E19 = e19
                              Backup = backup
                              FullName = fullName }
                        finally
                            ExcelHost.BookIO.closeBook book
                    | _ -> failwith "kind 不对：这条只走 Excel")
                |> Report.ok

            let mtimeAfter = File.GetLastWriteTimeUtc YuntuPressure.target
            Report.line output "mtime存盘后" (mtimeAfter.ToString "o")
            Report.line output "存盘" (sprintf "%s　%s" outcome.FullName (DateTime.Now.ToString "HH:mm:ss"))

            Report.conclusion
                output
                (sprintf
                    "通过：D11 %.3f→%.2f kPa（松滋101.21+正压30），F11/A31同步，D19=%.0f m³/h、E19=%.2f m³/s；原件已备份"
                    outcome.Before
                    outcome.After
                    outcome.Q19
                    outcome.E19)
        }
