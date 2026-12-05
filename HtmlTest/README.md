# HtmlTest（HTML 一条线的 Fact 项目）

[← 返回根目录 README](../README.md)　｜　被测代码：`HtmlHost/`　｜　通用执行规范：[xunit-execution-steps.md](../docs/xunit-execution-steps.md)

**定位**：`net10.0 Exe`。只装 `HtmlHost` 的离线 Fact：无格式 HTML 当 XML 的 id 注入、残渣清洗、非 void 空元素展开。

- 全部离线：不起 Office、不碰 COM、不读客户文件，临时产物只写 `%TEMP%`。
- 只引 `HtmlHost`，不引 `OsHost` / 任何 Office host —— 这一层与操作系统、Office 无关。
- 只测 HTML 本身的读写与清洗；docx ↔ HTML 的链路 Fact 在 [WordTest](../WordTest/README.md) 的 `HtmlToolTest.fs`。

**目录**：[编译与运行](#编译与运行)｜[Fact 清单](#fact-清单)｜[专题文档与预览样式](#专题文档与预览样式)｜[坑位](#坑位)

## 编译与运行

```bash
cd "C:/Application Data/GitHub/xp44mm/xUnitHost"
dotnet build xUnitHost.slnx -v q        # 必须 0 警告 0 错误

XUNITHOST_RUN_FACTS=1 HtmlTest/bin/Debug/net10.0/HtmlTest.exe -noColor -showLiveOutput
```

- 没有 `XUNITHOST_RUN_FACTS=1` 时全部 Fact 默认 Skip（`GuardedFact`）。
- 单跑一条：`-method "*补id*"`，方法名用中文全名或通配。

## Fact 清单

| Fact | 干什么 |
|---|---|
| `PlainHtmlIdsTest.无格式HTML当XML：补id与head引用且幂等` | 续号补 `h-001` 这类块级 id、已有 id 不动、head 写 `word.css` 引用、重跑不再动（幂等）、`InjectTools=false` 只补 id |
| `PlainHtmlCleanTest.无格式HTML：洗残渣保留结构且幂等` | 剥 style/表格布局属性、`class` 保留，拆 mark/div 留文字，删空 span 与空段，**空 `<tr>` 必须保留**（rowspan 续行），第二次跑计数全 0 |
| `PlainHtmlCleanTest.无格式HTML：非void空元素展开成开闭两段` | 落盘时 `<td />` 之类写成 `<td></td>`（text/html 下自闭合会吞正文） |

报告一律「标题 → 事实行 → 结论」。

## 专题文档与预览样式

三个用途的流程手册放在本项目根（与被测代码 `HtmlHost/` 分工：文档讲流程与约束，代码只留 `///` 注释里的调用契约）：

| 文件 | 用途 |
|---|---|
| [htmlhost.md](htmlhost.md) | **先读这份**：`HtmlHost` 的三个用途（改一份 HTML 成另一份 / 转 docx 前预处理 / 外部 HTML 清格式），每用途一条步骤表 + 调用 + 验收。 |
| [docx-to-html.md](docx-to-html.md) | Word → 无格式 HTML 的完整流程手册（契约、预处理、pandoc 命令、洗残渣、注 id、校验、故障对照、`conv.json`）。 |
| [html-to-docx.md](html-to-docx.md) | 无格式 HTML → Word 的流程与经验（**§0.2 直出路线**：pandoc + 独立方案冻结的 `reference.docx`（中文版式），不经过 Word；直出收尾、内联型段落与写作侧三条规矩、故障对照）。**含原 `word写作规范.md` 全部内容**。 |
| [`../HtmlHost/word.css`](../HtmlHost/word.css) | 给无格式 HTML 套一层接近 Word 版式的最小预览样式（宋体正文、黑体标题、表框、图片自适应、高亮），默认**深色**配暗色编辑器。跟着代码放进 `HtmlHost/`：注入路径与它同源。 |

**word.css 的定位**：只给人看版式。`v_plus.html` 的 `<head>` 由 `PlainHtmlIds` 默认写入它的 `file://` 引用；**不参与 pandoc 转换，不写回 Word 正文**。直出路线（pandoc）CSS 不参与，且转换副本会剥掉 `<link>`（`HtmlConversion`）；只有「Word 打开 HTML 另存 docx」这条旧路线会把它固化成直接格式，走旧路线前先换浅色（`@media print` 已还原白底黑字）。

**默认用法**：pandoc 转换 + 洗残渣 + 注 id 得到 `v_plus.html`，head 已含

```html
<link rel="stylesheet" href="file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/HtmlHost/word.css" />
```

浏览器打开看版式；块坐标用注入的 `#id + 前 24 字摘录` 指认（`#p-012 把「旧内容」改成「新内容」`），控制台兜底命令见 [docx-to-html.md](docx-to-html.md) §5。

**兜底：手动临时注入样式**。只在生成时关了 `InjectTools`、或 HTML 被搬走导致 `file://` 路径失效时用。只改浏览器内存 DOM，不写盘：

```javascript
var l = document.createElement('link');
l.rel = 'stylesheet';
l.href = 'file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/HtmlHost/word.css';
document.head.appendChild(l);
```

**边界**：引用写在 `<head>`，正文仍无 `<style>` / `<link>` / `<script>` / `style=`；CSS 的效果只在浏览器渲染与内存 DOM，写回 Word 前剔除这条引用；严禁把 `word.css` 内联进 `v_plus.html`；HTML 里的 `id` 由固定入口注入，不靠浏览器脚本生成。

## 坑位

- **良构由解析兜底**：pandoc 产出即良构；`PlainHtmlDoc.load` 用 `XDocument.Parse`，不良构输入直接抛异常。失败先修源。
- **换行与 BOM**：读写都走 `PlainHtmlDoc`，写回固定 UTF-8 BOM + CRLF；改别的层别绕过它，否则 diff 会整文件飘。
- **空 `<tr></tr>` 不许删**：带 `rowspan` 的表里它是 `vMerge` 续行，删了整表右移一格。
- 此项目只跑 HTML；要验 pandoc / docx 侧去 WordTest（需要本机 pandoc）。
