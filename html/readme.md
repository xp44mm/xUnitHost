# html/ 文件夹用途

> 本 md 原在解决方案根 `html/`，已随 Word 专项文档移入 `WordTest/html/`；CSS / JS 本体仍在根 `html\`，下面的 `file://` 路径不变。

`WordTest/word转换成无格式html.md` 流程的**浏览器端辅助工具目录**。生成 `v_plus.html` 时，`OsHost.PlainHtmlIds` 默认把这两份工具的引用写进 `<head>`：给人看版式，给大模型报块坐标。**不参与 pandoc 转换，不写回 Word 正文**；`v_pandoc.html` 保持无引用。

## 文件

| 文件 | 用途 |
|---|---|
| `word.css` | 给无格式 HTML 套一层接近 Word 的最小预览样式（宋体正文、黑体标题、表框、图片自适应、高亮）。 |
| `word.js` | 人机定位公共脚本，向浏览器注入 `window.XH`，用于和大模型交换稳定块坐标。 |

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
- 严禁把 `word.css` 的内容内联进 `v_pandoc.html` / `v_plus.html`。
- HTML 里的 `id` 由 `OsHost.PlainHtmlIds` 注入，不由本目录脚本生成。
- 生成时用 `{ PlainHtmlIds.defaults with InjectTools = false }` 可关闭自动引用；文件搬走后需改路径或走上面的兜底。
- 完整转换、清洗、登记流程见 `../word转换成无格式html.md` §5。
