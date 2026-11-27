# Word 技巧

公共闭环见 [SKILL.md](../.workbuddy/skills/office-host-collaboration/SKILL.md)。代码规范与 API 见 [README.md](../README.md)。只有 Word 任务读本文件。

## 挂回与身份

- 挂回：前置 PID 闸门 → 固定 STA → ROT 现成实例 → 核 PID；不新建、不 Quit。
- 正常从 `ActiveWindow` 上溯 `OpusApp`；零文档时退到 ROT 名后缀，仍对不上就拒绝。
- 真机闸门 `XUNITHOST_WORD_PID`；验证 `-method "*不合格*"`。
- 合作会话可用 `openSession` / `execWord` / `execByAddress` / `close`；按地址回来绝不新建。

## 互操作坑位

- Word interop 中裸 `Task` 可能是 Word 的任务对象；Fact 返回类型写 `System.Threading.Tasks.Task`。
- Open／SaveAs 常是 `obj&`：先声明 `let mutable x: obj = box v`，再 `&x`。
- 集合 `.Item(i)` 常按值收 int：`Tables.Item(i)` / `Rows.Item(i)` / `Cells.Item(i)`；不要写成 `Item(&idx)`。
- `Rows.Add(&beforeRow)` 仍是 `obj&`。分类合并行之后插数据行时，在编号数据行前插，并断言新行单元格数。
- 单元格文本用 `cell.Range.Text`，读回去掉尾部 `\r\a`（可用 `DocIO.normalize`）。
- byref 不在 lambda 里临时取地址；先在外面声明 mutable。
- RCW 后续每一步仍包 `STA.run`；不要 `FinalReleaseComObject` 释放会话地址簿仍持有的同一 RCW。

## 退出与现场

默认不关（懒汉式关闭）；以下只在确实需要关闭时才做。

- 未存文档会让 Quit 弹保存框。自己起的实例先 `Document.Close(false)`，再 Quit。
- 只清理自己新起的 PID；用户已有 Word 不动。
- 自己新建的临时文档在确实需要收尾时关掉，不在用户窗口留下垃圾文档。
- 真文档先备份、核文件名和保存时间；保存后读回，必要时查 `word/document.xml`。
- 不自行生成 PDF 检查，不做未要求的格式修饰。

## DOC 升级

- 默认 `.doc` 一律 `.docx`，宏不保留（2026-11-11 用户定）。只有 `XUNITHOST_DOC_KEEP_MACRO=1` 才允许按 route 走 `.docm`。
- 老 `.doc` 的 VBA 工程常被锁定，硬保宏可能仍丢且白卡文件。
- 转完读回正文指纹；`.docm` 可另查 zip 内 `word/vbaProject.bin`。
- Word 接进 `Convert.all`；真目录先 `*真目录*清点*`，再 `*真目录*转*`，环境变量 `XUNITHOST_CONVERT_DIR`，批量默认 10。
- 不一致保留原件；只删 `Convert.canDelete` 通过且已备份者。
