# xUnitHost 长期笔记

> 代码规范、API、编译运行、通用模式见 [README.md](../../README.md)。本文件负责任务编排与文档路由。

## 按需读取

公共规则只看本文件；处理某个软件时，再读对应 Test 项目的 `README.md` 与专项文档（流程、技巧、API），不预读其他软件。

测试侧已按软件拆成独立项目，一个项目一个 exe：`OsTest` / `HtmlTest` / `WordTest` / `PowerPointTest` / `ExcelTest` / `ConvertTest` / `AcadTest` / `AccoreConsoleTest`（`xUnitHost` 项目已删除）。插件侧另有 `AccoreConsole`（netstandard2.0 NETLOAD 插件）。HTML 的唯一实现在 `HtmlHost`（`PlainHtmlDoc` / `PlainHtmlIds` / `PlainHtmlClean` / `HtmlCounts` / `HtmlConversion`），OsHost 不再碰 HTML。

| 任务 | 文档 |
|---|---|
| Word / DOC / DOCX | [wordhost.md](../../WordTest/wordhost.md)　｜　Word 的 Fact：[WordTest/README.md](../../WordTest/README.md)　｜　HTML 双向：[docx-to-html.md](../../HtmlTest/docx-to-html.md) / [html-to-docx.md](../../HtmlTest/html-to-docx.md)（反向直出 `HtmlToDocx.convert`，不经 Word） |
| Excel / XLS / XLSX / XLL | [excelhost.md](../../ExcelTest/excelhost.md)　｜　Excel 的 Fact：[ExcelTest/README.md](../../ExcelTest/README.md) |
| PowerPoint / PPT / PPTX / PPTM | [powerpointhost.md](../../PowerPointTest/powerpointhost.md)　｜　PPT 的 Fact：[PowerPointTest/README.md](../../PowerPointTest/README.md) |
| AutoCAD / DWG / LISP | [acadhost.md](../../AcadTest/acadhost.md)　｜　AutoCAD 的 Fact：[AcadTest/README.md](../../AcadTest/README.md) |
| accoreconsole 插件（NETLOAD 进 accoreconsole） | [accoreconsole.md](../../AccoreConsoleTest/accoreconsole.md) |
| accoreconsole 的 Fact（外部驱动 / 合规守卫 / NETLOAD 冒烟） | [AccoreConsoleTest/README.md](../../AccoreConsoleTest/README.md) |
| 批量转换（.doc/.xls/.ppt） | [ConvertTest/README.md](../../ConvertTest/README.md) |
| 平台层（STA／进程／文本） | [oshost.md](../../OsTest/oshost.md)　｜　平台 Fact：[OsTest/README.md](../../OsTest/README.md) |
| 无格式 HTML（解析／清洗／注 id／计数／转换副本） | 代码 `HtmlHost/`　｜　HTML 的 Fact：[HtmlTest/README.md](../../HtmlTest/README.md) |
| pandoc 中文 Word 模板 | 生成代码在独立仓库 `C:\Application Data\GitHub\xp44mm\PandocZhDocxTemplate`（`info` 命令输出路径/SHA/版式常量）；xUnitHost 不存副本，`Pandoc.TemplatePath` 无条件使用 `output/reference-zh.docx`，作为 `fromHtmlToDocx` 固定的 `--reference-doc`，不做校验 |
| 通用 xUnit 执行规范 | [docs/xunit-execution-steps.md](../../docs/xunit-execution-steps.md) |
| 写 Fact / 代码规范 | [docs/writing-facts.md](../../docs/writing-facts.md) |

- 各专项 Host / 插件文档已提升为对应 Test 项目根的小写 md（如 `wordhost.md`）；专题规范同在项目根。
- 跨软件任务只读取实际涉及的软件文档。
- 真机操作前先读[根 README](../../README.md) 的「先读哪一份」与「最佳实践」，再按上表读目标项目 README。
- `2026-11-*.md` 是只追加的日期日志；有复用价值的结论归入对应 README，不在 `MEMORY.md` 堆积细节。
- `.fsi` 只列希望暴露的 public 成员；`private` / `protected` / `internal` 声明默认删除。唯一例外：`AcadHost/EventPair.fsi` 的 `module internal ComBusy`（`AutoCADTask.fs` 跨文件调用 `test`），必须保留在签名中才能编译；其 `codes` 仍省略。
