# Word 长期笔记

只处理 Word 时读本文件；公共规则见 [MEMORY.md](MEMORY.md)，动手前读 [Word 技巧](../skills/office-host-collaboration/references/word.md)。

## 挂回与身份

- 唯一挂回入口：`WordHost.WordTask.GetApplicationAsync pid`，返回 `Task<Application>`；绝不新建、绝不 Quit。
- 映像名 `WordHost.Host.SelfImage = "WINWORD"`。正常用 `ActiveWindow` 上溯 `OpusApp`；零文档时退到 ROT 名后缀 `!WordVSTO.Instance.<pid>`，仍对不上就拒绝。
- 真机闸门：`XUNITHOST_WORD_PID`；挂回闸门验证 `-method "*不合格*"`。
- 可复用 `Host.exec*` 或 Word/Excel 会话层；按地址回来绝不 `GetOrCreateApplication`。

## COM 与 F#

- Word interop 会引入另一个 `Task`；异步 Fact 返回类型写全限定 `System.Threading.Tasks.Task`。
- `Documents.Open`／`SaveAs` 多为 `obj&`：先 `let mutable x: obj = box v`，再传 `&x`。
- 集合 `.Item(i)` 常是按值 int；`Rows.Add(&beforeRow)` 仍是 `obj&`，不要一律取地址。
- 单元格文本读回去掉尾部 `\r\a`；正文指纹同样要规范化。
- 未存改动会在 Quit 时弹框；自己起的实例先 `Document.Close(false)` 再 Quit，用户实例不动。

## 转换与真文件

- `WordHost/DocIO.fs` + `DocUpgrade.fs`；默认 `.doc` 一律 `.docx`，宏不保留。只有 `XUNITHOST_DOC_KEEP_MACRO=1` 才走 `.docm`。
- 转一份、读回比一份；只删 `Convert.canDelete` 判定通过的原件，删前备份。
- 改真文档先核对文件名与最后实质保存时间，备份到项目外；只改点名处，Save 后读回。
- 不自行生成 PDF 检查，不做未要求的排版美化；内容正确性优先。
