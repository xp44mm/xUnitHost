# html/ 文件夹用途

`docx-to-html.md` 流程的**辅助工具与专题文档目录**（浏览器端样式 / 定位脚本 + 双向流程手册 + 回写经验）。生成 `v_plus.html` 时，`OsHost.PlainHtmlIds` 默认把 CSS / JS 两条引用写进 `<head>`：给人看版式，给大模型报块坐标。**不参与 pandoc 转换，不写回 Word 正文**。

## 文件

| 文件 | 用途 |
|---|---|
| `word.css` | 给无格式 HTML 套一层接近 Word 的最小预览样式（宋体正文、黑体标题、表框、图片自适应、高亮）。**样式即交付态**：Word 打开 HTML 另存 docx 会把这套颜色/边框固化，别改成暗色。 |
| `word.js` | 人机定位公共脚本，向浏览器注入 `window.XH`，用于和大模型交换稳定块坐标。 |
| `docx-to-html.md` | Word → 无格式 HTML 的完整流程手册（契约、预处理、pandoc 命令、洗残渣、注 id、校验、故障对照、`conv.json`）。 |
| `html-to-docx.md` | 无格式 HTML → Word 的流程与经验（**§0.2 直出路线**：pandoc + pandoc 基底覆盖出的 `reference.docx`（中文版式），不经过 Word；另存黑箱、五项必查、zip 层清洗手法、内联型段落与写作侧三条规矩、校验与故障对照）。**含原 `word写作规范.md` 全部内容**。 |
| [`../WordHost/Html.fs`](../WordHost/Html.fs) | 上面两份文档里代码的工具化实现：`WordToHtml.build`（建快照 → 删 TOC → pandoc → 洗残渣 → 注 id → 校验 → `conv.json`）、`DocxReference` + `HtmlToDocx.convert`（HTML 直出 docx，含表宽/表头底纹/压图收尾与 `html-to-docx.json`）、`DocxClean`（历史文件的五项清洗与 `docx-clean.json`）。 |

## 默认用法

1. 执行 pandoc 转换 + 洗残渣 + `PlainHtmlIds.injectFile`，得到 `v_plus.html`，head 已含两条引用：

   ```html
   <link rel="stylesheet" href="file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.css" />
   <script src="file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.js" defer="defer"></script>
   ```

2. 浏览器打开 `v_plus.html`，DevTools Console 直接调用 `XH.*`：

| 调用 | 作用 |
|---|---|
| `XH.list()` / `XH.copyList()` | 列出 / 复制 `#id + 前 24 字摘录` |
| `XH.show('p-012')` / `XH.clear()` | 滚动并临时高亮 / 清除高亮 |
| `XH.get('p-012')` | 取该块 `id` / `tag` / `html` / `text` |
| `XH.info()` | 块数、注入 id、pandoc 自带 id、表格 / 图片计数 |
| `XH.check()` | 重复 id、空块、外部图片、style 残留 |

3. 对话里用坐标指认，例如：`#p-012 把「旧内容」改成「新内容」`；多个坐标分行列。

## 兜底：手动临时注入

只在生成时关闭了 `InjectTools`、或 HTML 被搬走导致 `file://` 路径失效时才用。两段都只改浏览器内存 DOM，不写盘：

```javascript
var l = document.createElement('link');
l.rel = 'stylesheet';
l.href = 'file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.css';
document.head.appendChild(l);
var s = document.createElement('script');
s.src = 'file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.js';
document.head.appendChild(s);
```

若不便使用 `file://` 路径，把 `word.js` 全文粘进 Console 回车即可。

## 边界

- 引用写在 `<head>`，正文仍无 `<style>` / `<link>` / `<script>` / `style=`。
- CSS / JS 的效果只在浏览器渲染与内存 DOM；写回 Word 轮忽略或剔除这两条引用。
- 严禁把 `word.css` 的内容内联进 `v_plus.html`。
- HTML 里的 `id` 由 `OsHost.PlainHtmlIds` 注入，不由本目录脚本生成。
- 生成时用 `{ PlainHtmlIds.defaults with InjectTools = false }` 可关闭自动引用；文件搬走后需改路径或走上面的兜底。
- 完整转换、清洗、登记流程见 `docx-to-html.md` §5。
