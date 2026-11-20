# Word 技巧

公共闭环见 [../SKILL.md](../SKILL.md)。只有 Word 任务读本文件；公共会话或底层问题再查 [api.md](api.md) / [gotchas.md](gotchas.md)。

## 入口与身份

```fsharp
WordHost.WordTask.GetApplicationAsync : int -> Task<Application> // 按 PID 挂回，唯一入口
WordHost.Host.GetOrCreateApplication  : unit -> Application
WordHost.Host.TryGetRunningApplication: unit -> Application option
WordHost.Host.exec / execQuery
WordHost.Host.QuitWithoutSaving       : Application -> unit
WordHost.Host.SelfImage = "WINWORD"
WordHost.Rot.Prefix = "!WordVSTO.Instance."
```

- 挂回：前置 PID 闸门 → 固定 STA → ROT 现成实例 → 核 PID；不新建、不 Quit。
- 正常从 `ActiveWindow` 上溯 `OpusApp`；零文档时退到 ROT 名后缀，仍对不上就拒绝。
- 真机闸门 `XUNITHOST_WORD_PID`；验证 `-method "*不合格*"`。
- 合作会话可用 `openSession` / `execWord` / `execByAddress` / `close`；按地址回来绝不新建。

## 常用互操作

```fsharp
let doc = app.Documents.Add()
let current = app.ActiveDocument
current.Content.Text <- "…"
let text = current.Content.Text.Trim [| '\r'; '\a'; '\n'; ' ' |]

let mutable fileName: obj = box path
doc.SaveAs(&fileName) |> ignore
```

- Word interop 中裸 `Task` 可能是 Word 的任务对象；Fact 返回类型写 `System.Threading.Tasks.Task`。
- Open／SaveAs 常是 `obj&`：先声明 `let mutable x: obj = box v`，再 `&x`。
- 集合 `.Item(i)` 常按值收 int：`Tables.Item(i)` / `Rows.Item(i)` / `Cells.Item(i)`；不要写成 `Item(&idx)`。
- `Rows.Add(&beforeRow)` 仍是 `obj&`。分类合并行之后插数据行时，在编号数据行前插，并断言新行单元格数。
- 单元格文本用 `cell.Range.Text`，读回去掉尾部 `\r\a`（可用 `DocIO.normalize`）。
- byref 不在 lambda 里临时取地址；先在外面声明 mutable。
- RCW 后续每一步仍包 `STA.run`；不要 `FinalReleaseComObject` 释放会话地址簿仍持有的同一 RCW。

## 退出与现场

- 未存文档会让 Quit 弹保存框。自己起的实例先 `Document.Close(false)`，再 Quit。
- 只清理自己新起的 PID；用户已有 Word 不动。
- 自己新建的文档收尾关掉，不在用户窗口留下垃圾文档。
- 真文档先备份、核文件名和保存时间；保存后读回，必要时查 `word/document.xml`。
- 不自行生成 PDF 检查，不做未要求的格式修饰。

## DOC 升级

实现：`WordHost/DocIO.fs` + `WordHost/DocUpgrade.fs`（host 库编译列表末尾）。

```fsharp
WordHost.DocIO.openDoc / closeDoc / saveDocAs / normalize / bodyText / hasVba
WordHost.DocIO.readText    : Application -> string -> string
WordHost.DocIO.detectMacro : Application -> string -> Result<bool,string>
WordHost.DocIO.stageFor / cleanupStage

WordHost.DocToDocx.format / targetOf / convert  // 12 → .docx
WordHost.DocToDocm.format / targetOf / convert  // 13 → .docm
WordHost.DocUpgrade.Route = Docx | Docm
WordHost.DocUpgrade.route  : bool -> Route
WordHost.DocUpgrade.convert: Application -> string -> string * string * string
```

- 默认 `.doc` 一律 `.docx`，宏不保留（2026-11-11 用户定）。只有 `XUNITHOST_DOC_KEEP_MACRO=1` 才允许按 route 走 `.docm`。
- 老 `.doc` 的 VBA 工程常被锁定，硬保宏可能仍丢且白卡文件。
- 转完读回正文指纹；`.docm` 可另查 zip 内 `word/vbaProject.bin`。
- Word 接进 `Convert.all`；真目录先 `*真目录*清点*`，再 `*真目录*转*`，环境变量 `XUNITHOST_CONVERT_DIR`，批量默认 10。
- 不一致保留原件；只删 `Convert.canDelete` 通过且已备份者。

## 验证

```bash
dotnet build xUnitHost.slnx -v q
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*不合格*" -noColor -showLiveOutput
xUnitHost/bin/Debug/net10.0/xUnitHost.exe -method "*转换*" -noColor -showLiveOutput
```

只跑与本次 Word 任务相关的 Fact，不用全量把 Excel／AutoCAD 拉起来。
