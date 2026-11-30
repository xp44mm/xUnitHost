# WordHost

[← 返回根目录 README](../README.md)　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)　｜　HTML 工具链专题：[docx-to-html.md](../html/docx-to-html.md)

**定位**：`netstandard2.0`。Word 取实例、身份、收尾和专属实现。

> 本文档已从 `WordHost/` 移入 `WordTest/wordhost.md`；Word 的 Fact 清单见 [WordTest/README.md](README.md)。

**目录**：[概览](#概览)｜[执行流程](#执行流程)｜[无格式-html-契约](#无格式-html-契约)｜[word-特有原则](#word-特有原则)｜[技巧与坑位](#技巧与坑位)｜[api](#api)｜[进阶](#进阶)

## 概览

| 软件 | 挂回入口 | 映像名 |
|---|---|---|
| Word | `WordHost.WordTask.GetApplicationAsync : int -> Task<Application>` | `WINWORD` |

- 唯一挂回入口 `WordTask.GetApplicationAsync pid`，返回 `Task<Application>`；绝不新建、绝不 Quit。
- 挂回链路：前置 PID 闸门 → 固定 STA → ROT 现成实例 → 核 PID。正常从 `ActiveWindow` 上溯 `OpusApp`；零文档时退到 ROT 名后缀 `!WordVSTO.Instance.<pid>`，仍对不上就拒绝。
- 真机闸门 `XUNITHOST_WORD_PID`；闸门验证 `-method "*不合格*"`。
- 可复用 `Host.exec*` 或 Word/Excel 会话层（`openSession` / `execWord` / `execByAddress` / `close`）；按地址回来绝不 `GetOrCreateApplication`、绝不新建。
- 挂回统一规则见[根目录 README](../README.md)；公共坑位见 [xUnitHost README](../docs/writing-facts.md)。

## 执行流程

适用：读取 Word → 导出无格式 HTML → 人工/大模型多轮修改 HTML → 加格式写回 Word。默认不收摊：不关文档、不退 Word，只有确实需要时才关。七个阶段依次推进。

1. 启动或挂回 Word，记下 PID、进程启动时间、归属（`Owned`）。挂回只认现成实例；按地址回来绝不新建。
2. 打开目标 Word 文档。真文件先备份到项目外，核对文件名和最后保存时间；只读读取正文，形成正文指纹。
3. 把 Word 转成**无格式 HTML**：只留内容结构，去掉字体、颜色、字号、对齐、样式名、页眉页脚样式等非内容信息。落盘为第 0 版 HTML，记路径与 mtime。命令、洗残渣、id 注入与校验见[docx-to-html.md](../html/docx-to-html.md)。
4. 多轮人工 + 大模型修改无格式 HTML：每轮人工给要求，大模型改 HTML，**改完先做一次 XML 良构校验，不过就退回重改**，再人工复核；每轮一份快照、一份变更清单、一份待确认问题。Word 文件在这一段不动。校验用[docx-to-html.md](../html/docx-to-html.md) §3.4 的命令或 `OsHost.PlainHtmlIds.validate`；失败先修源（裸 `<br>`、裸布尔属性、未定义实体、裸 `&`），别在 HTML 里打补丁。
5. 定稿后做内容与差异核对：确认无格式 HTML 是唯一内容源；检查遗漏、重复、错位和未解决问题；人工明确确认后才进入写回。
6. 加格式并写回 Word：以原文档样式或用户指定样式为格式来源，把定稿 HTML 的内容按点写回。保存后读回，逐项核对正文、结构和目标位置；必要时查 `word/document.xml`。
7. **默认不收摊**：收摊动作——关闭自己打开的文件、还原临时全局配置、按归属退出 Word——都只在确实需要时做（人类明确指示、文档太多、内存紧张等）；收摊单独成 Fact，不并进写回，也不作为链路的固定收尾。自己起的才关，用户原有实例和文件一个字不动。

整条链路：启动/挂回 → 读取 Word → 无格式 HTML → 多轮人工/大模型修改 → 定稿核对 → 加格式写回 → 读回验证 →（确实需要时）收摊。

**交接与报告**：

- 状态写入 `%TEMP%` 小状态文件，字段含 `pid`、`startedMs`、`owned`、`docPath`、`htmlPath`、`round`、`htmlMtimeUtc`、`formatPlanPath`、`status`、`nextMethod`。
- 每个中间状态用 `%TEMP%` 下的 HTML 快照承载，不在内存里跨进程硬记。
- 人工/大模型修改轮可以只有文件与报告，不开 Word；需要读回验证时再用新 Fact 挂回。
- 写回轮只读定稿 HTML，不读「聊天记录里的最后一句话」。
- 每个 Fact 的报告写清本段是哪一段、交接给下一步什么，并提示下一步的 `-method` 关键字。

## 无格式 HTML 契约

无格式 HTML 是中间内容载体，不是最终交付物。最终交付仍是 Word。

- 允许保留：`h1`–`h6`、`p`、`ul`/`ol`/`li`、`table`/`tr`/`th`/`td`、`br`、`a` 的链接目标、图片/对象占位。
- 必须从 word 去掉：`style`、字体、颜色、字号、对齐、缩进、边框、主题样式、脚本。
- 可以视情况自行决定 `class`、`id` 是否沿用。
- 必须保留：正文顺序、标题层级、列表顺序、表格行列边界、图片和对象的位置锚点。
- 批注、修订、域、页眉页脚、脚注尾注单独列清单，不混进正文 HTML。
- 文本按 HTML 规则转义：`&`、`<`、`>`、引号不能把结构标签撑破。
- 输出格式每个块级元素单独一行，分配一个与内容无关的不可变 `id`；这个 `id` 只负责在 html 中定位，不必写回 word，会话结束后就同 html 文件一起删除。
- 与 `id` 同理，可自行分配 `class` 做同类标记，有利于选择器操作。
- 每份 HTML 落盘即记 mtime 和哈希；复用缓存前先核硬盘文件的 mtime，变了就重读，不拿旧缓存接着改。
- 每轮修改后的 HTML 都必须通过 XML 良构校验才算有效快照；没通过的轮次不进入定稿和写回。

## Word 特有原则

- **两端是 Word，中间是无格式 HTML**：读取端只负责导出，写回端只消费定稿；人工和大模型只改 HTML，不直接碰 Word 原件。
- **内容与格式分离**：无格式 HTML 只管写什么，格式方案只管长什么样；定稿前不加格式，写回时不改内容。
- **定稿只有一个**：人工确认后的 HTML 是唯一写入源；散落在聊天里的口头改动不算数，先进 HTML 快照。
- **多轮可回撤**：每轮一份快照和变更清单；回退就退到上一份已确认快照，不在当前文件上反复覆盖。
- **归属只用于认人，不用于收摊**：`Owned`、`OpenedByUs`、自己打开的文档只用来判断「谁是主人、能不能动」；本流程默认不据此 Quit 或关闭文档。
- **真文件先保护**：备份 → 核文件名与保存时间 → 只改点名处 → Save → 读回 → 必要时查磁盘 XML。
- **不自行生成 PDF 检查，不做未要求的排版美化**；内容正确、位置正确优先。

## 技巧与坑位

**COM 与 F#**

- `Task` 名称冲突：写全限定 `Microsoft.Office.Interop.Word.Task` 或 `System.Threading.Tasks.Task`；Fact 返回类型写 `System.Threading.Tasks.Task`。
- `Documents.Open`／`SaveAs` 多为 `obj&`：先 `let mutable x: obj = box v`，再传 `&x`；byref 不在 lambda 里临时取地址。
- 集合 `.Item(i)` 常按值收 int：`Tables.Item(i)` / `Rows.Item(i)` / `Cells.Item(i)`；不要写成 `Item(&idx)`。
- `Rows.Add(&beforeRow)` 仍是 `obj&`。分类合并行之后插数据行时，在编号数据行前插，并断言新行单元格数。
- 单元格文本用 `cell.Range.Text`，读回去掉尾部 `\r\a`（可用 `DocIO.normalize`）；正文指纹同样要规范化。
- RCW 后续每一步仍包 `OsHost.STA.run`；不要 `FinalReleaseComObject` 释放会话地址簿仍持有的同一 RCW。

**退出与现场**（默认不关，以下只在确实需要时才做）

- 未存文档会让 Quit 弹保存框：自己起的实例先 `Document.Close(false)`，再 Quit；只清理自己新起的 PID，用户已有 Word 不动。
- 自己新建的临时文档在确实需要收尾时关掉，不在用户窗口留下垃圾文档。
- 真文档先备份、核文件名和保存时间；保存后读回，必要时查 `word/document.xml`。

**DOC 升级**

- 默认 `.doc` 一律 `.docx`，宏不保留（2026-11-11 用户定）。只有 `XUNITHOST_DOC_KEEP_MACRO=1` 才允许走 `.docm`。
- 老 `.doc` 的 VBA 工程常被锁定，硬保宏可能仍丢且白卡文件。
- 转完读回正文指纹；`.docm` 可另查 zip 内 `word/vbaProject.bin`。
- Word 接进 `Convert.all`；真目录先 `*真目录*清点*`，再 `*真目录*转*`，环境变量 `XUNITHOST_CONVERT_DIR`，批量默认 10。
- 不一致保留原件；只删 `Convert.canDelete` 通过且已备份者。

## API

```fsharp
WordTask.GetApplicationAsync   : int -> Task<Application>  // 按 PID 挂回
WordHost.Host.GetOrCreateApplication  : unit -> Application
WordHost.Host.TryGetRunningApplication: unit -> Application option
WordHost.Host.exec / execQuery / QuitWithoutSaving
WordHost.DocIO.openDoc / closeDoc / saveDocAs / normalize / bodyText / hasVba / readText / detectMacro
WordHost.DocUpgrade.convert   // .doc → .docx（默认，宏不保留；XUNITHOST_DOC_KEEP_MACRO=1 才走 .docm）
```

- 导出无格式 HTML、加格式、写回 Word 没有万能入口，按任务写成自定义 Fact。
- `openSession` 与 `resolve` 两条路不能混：前者是首次签约，后者是按地址回来。
- Fact 与代码规范见 [xUnitHost README](../docs/writing-facts.md)。

## 进阶

- 大文档按章节拆分 HTML，逐章定稿、逐章写回；每章单独留快照和读回证据。
- 图片、对象、表格合并、脚注尾注先建占位清单，写回后按清单逐项核。
- `.doc` 默认升级 `.docx`，宏不保留；只有明确允许才按 `.docm` 路线处理。
- 样式来源优先级：用户指定模板 > 原文档已有样式 > 明确的最小格式要求；没有来源就不加格式。
- 写回优先按点修改原文档副本；整篇重建只在用户明确要求且备份完整时做。
- 输出报告固定四段：做了什么、Fact output、代码与 Fact 名、现场进程。
