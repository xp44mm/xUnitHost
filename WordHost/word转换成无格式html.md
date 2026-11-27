# Word 转无格式 HTML

[← 返回 WordHost](README.md)　｜　这是 [WordHost/README.md](README.md) 执行流程第 3 步的展开。

> 输入：已核过文件名与保存时间的 `.docx`；转换本身只读，进入修改轮回写前必须另做备份。
> 输出：第 0 版无格式 HTML（`v_pandoc.html`）、可寻址版（`v_plus.html`）、`conv.json`（命令 / mtime / 哈希 / 清单）。
> 命令依据 pandoc 自身能力（`-t html`、`-s`、`--wrap=none`、`--embed-resources`），参数取舍逐条列在第 2 节。
> 定位符设计依据「浏览器里的可寻址身份 + 转换后预注入稳定 id」：id 只做锚点，不改内容、不回写 Word。

## 什么是无格式 HTML

**一句话**：只写「有什么内容、内容之间是什么关系」，不写「长什么样」。

判断的唯一分界线是**结构 vs 格式**：

| 属于结构，保留 | 属于格式，删除 |
|---|---|
| `<h2>`：这段是二级标题 | `font-size:18pt`、字体名、字色 |
| `<ul>` / `<li>`：这几项并列 | 项目符号字体、`margin-left` |
| `<table>` / `<tr>` / `<td>`：行列关系 | `border="1"`、列宽、底色、`align` |
| `<strong>` / `<em>`：语义强调 | 加粗字号、倾斜角度 |
| `<a href>`：链接目标 | 下划线、链接颜色 |
| `<br>`：强制换行 | 段前段后、行距、首行缩进 |

标签本身不是格式——`<h2>` 只声明层级，长多大由样式决定。这就是「无格式」仍必须保留标签的原因。

> 强制条款见 [WordHost/README.md](README.md) 的「无格式 HTML 契约」；本节只负责说清它是什么、不是什么。

### 在链路里的位置

| 阶段 | 角色 | 权限 |
|---|---|---|
| Word 原件 | 内容与格式的唯一权威 | 只读，这条链路上不改它 |
| 无格式 HTML | 定稿后**唯一内容源** | 人工与大模型只改这里 |
| 写回后的 Word | 交付物 | 用 HTML 的内容 + 原文档样式重新合成 |

分工是「读一次、改中间、写一次」：格式只在两头出现，中间一律剥掉，避免两份格式源打架。

### 允许 / 禁止

| 允许（结构标签） | 禁止（格式与残渣） |
|---|---|
| `h1`–`h6`、`p`、`ul`/`ol`/`li` | `style=` 属性、`<style>` 块；正文内 `<link>` / `<script>` |
| `table`/`thead`/`tbody`/`tr`/`th`/`td` | `width` / `border` / `align` / `valign` / `bgcolor` |
| `br`、`a`（只留 `href`）、图片 | `<font>`、`<center>`、`<o:p>` 等 Word 残留 |
| `strong`/`em`、非空 `span`、`blockquote`、`pre` | `<colgroup>`/`<col>`、`<header id="title-block-header">` 外壳 |
| 每块一个稳定 `id` | 纯包裹 `<div>`、空 `<span>`、正文内 `<script>` |

具体清洗动作见 3.2；非空 `span` 为什么必须留（实测页码在 `span` 里），也在那里。

唯一例外：`v_plus.html` 的 `<head>` 由 [OsHost/PlainHtmlIds.fs](../OsHost/PlainHtmlIds.fs) 默认写入 `html/word.css`、`html/word.js` 两条工具引用，供预览/定位；它们不进正文、不写回 Word。`v_pandoc.html` 与写回件仍不带这些标签；用 `{ defaults with InjectTools = false }` 可关闭。

### 它不是什么

- **不是交付物**：交付是 Word。HTML 是会话期中间件，收摊可随目录一起删。
- **不是视觉复刻**：不追 Word 版式；预览样式由 head 里的 `word.css` 提供，只影响浏览器显示，不进正文、不写回 Word。
- **不是 Word 备份**：备份是原件副本，不能拿 HTML 顶。
- **不是纯文本 / Markdown**：需要块级标签 + 稳定 id 才能按点定位、按点回写。

### 合格判定

三条硬指标，全过才算第 0 版可用：

1. 无格式残渣——3.2 的 grep 全为 0。
2. 结构对得上——标题层级、列表、表格行列与 Word 大纲一致。
3. 每块可寻址——`id` 唯一，能生成 `#id + 摘录` 清单。

完整清单见第 6 节。一句话收口：**定稿前无格式，写回时才加格式；格式只有一个来源。**

## 全流程

```
doc.docx --pandoc--> v_pandoc.html --洗残渣--> v_plus.html --注id--> v_plus.html --登记--> 交接
```

三份产物分开落盘，坏了能看出断在哪一段。

| 产物 | 内容 | 谁消费 |
|---|---|---|
| `v_pandoc.html` | pandoc 原样输出，改都不改 | 排错对照、重跑基线 |
| `v_plus.html` | 去样式残渣 + 块级稳定 id + head 工具引用 | 修改轮（人工 + 大模型） |
| `conv.json` | 源路径、完整命令、pandoc 版本、mtime、SHA256、非正文清单 | 写回轮与收摊 |

工作目录 = HTML 文件夹 = `<源文件所在目录>\<源文件名>\`（文件夹名取源文件名，不含扩展名；与源文件同目录）。源文件本体不动，**不复制进包**；`v_pandoc` / `v_plus` / `conv.json` / `nonbody.md` 全部落这里。不进项目树，不污染仓库。

## 1. 前置检查

1. **pandoc 在不在**：`pandoc --version`。本机 2026-11-27 已装 3.14（可执行 `%LOCALAPPDATA%\Pandoc\pandoc.exe`，用户 PATH 已含该目录），新开终端即可直接用。换机器时装 `winget install --id JohnMacFarlane.Pandoc`，装完重开终端再验。
2. **版本够不够**：`--embed-resources` 要 ≥ 2.19，老版本只有 `--self-contained`。先看版本再抄命令，别抄完才发现不认参数。
3. **`.doc` 先升级**：pandoc 不读 `.doc`。走 `WordHost.DocUpgrade.convert` 转 `.docx`（宏默认不保留，见 [WordHost README](README.md)）。
4. **Word 里样式先规范**：pandoc 靠**样式名**判语义。要成标题的必须套「标题 1/2/3」，要成列表的必须用列表样式；手工加粗放大只能输出 `<p>`。这步返工代价最高，转换前做完。
5. **原件已备份到项目外**，正文指纹已留（步骤 2 的产物）。

## 2. 转换

先建 HTML 文件夹（与源文件同目录、同名，不含扩展名），后续所有 `-o` 都指向该文件夹：

```powershell
$src = "<源docx>"
$dir = Join-Path (Split-Path $src -Parent) (Get-Item $src).BaseName
New-Item -ItemType Directory -Path $dir -Force | Out-Null
```

```bash
pandoc "D:\work\doc.docx" -f docx -t html -s --wrap=none --embed-resources \
  --track-changes=accept --metadata lang=zh-CN \
  -o "<源文件目录>\<源文件名>\v_pandoc.html"
```

| 参数 | 作用 | 不加会怎样 |
|---|---|---|
| `-s` | 补 `<!DOCTYPE>`、`<head>`、`<meta charset="utf-8">` | 只出 body 片段，直接打开乱码、无编码声明 |
| `--wrap=none` | 段落不按 72 列折行 | 长段落被切成多行，diff 与模型定位都变难 |
| `--embed-resources` | 图片 base64 内嵌，单文件 | 生成 `media/` + 相对路径，文件一动就 404 |
| `--track-changes=accept` | 按「接受全部修订」出正文 | 用默认值且不记录，换机器结果可能不同 |
| `-f docx` | 显式声明输入格式 | 靠扩展名猜，猜错不报错直接出怪结果 |
| `--metadata lang=zh-CN` | 标语言 | 可有可无，不影响正文 |

不要的：`--extract-media`（与单文件目标相反）、`--number-sections`（编号属于格式）、任何 `--css` / `-V` / `-H` 注入（违反无格式契约）。工具引用不用 pandoc 参数，统一由 3.3 的 `OsHost.PlainHtmlIds` 写进 head。

`--metadata lang=zh-CN` 在 3.14 会打两条警告（缺 `translations/zh.yaml`、`Abstract` 无译名），不影响输出，忽略即可。

只看结构、不需要单文件时，用最朴素的一条：

```bash
pandoc doc.docx -t html -s -o v_pandoc.html
```

## 3. 转换后必做的四件事

### 3.1 打开看骨架

浏览器打开 `v_pandoc.html`，只核对四件：标题层级、列表是否成列表、表格行列有没有错位、图片有没有显示。不对就回 Word 修样式重转，**别在 HTML 里打补丁**——手工补的标签下一轮还会丢。

大文件（base64 图片让 HTML 到几十 MB）整页打开会卡，先用正则/脚本计数代替肉眼：标题层级序列、`<table>` / `<img>` / `<a href>` 数量、id 唯一性。计数过了再抽查渲染。

### 3.2 洗残渣

正文的无格式契约只允许 `h1`–`h6`、`p`、`ul`/`ol`/`li`、`table`/`tr`/`th`/`td`、`br`、`a` 的 `href`、图片占位；`<strong>` / `<em>` 等语义内联保留，`blockquote` / `pre` 按原样保留（属于结构）；head 的工具引用例外见本节开头。先查正文残留：

```bash
grep -c -i 'style=' v_pandoc.html
grep -o -i '<span[^>]*>' v_pandoc.html | sort | uniq -c
grep -o -i '<div[^>]*>'  v_pandoc.html | sort | uniq -c
grep -c -i '<style' v_pandoc.html
grep -c -i '<col' v_pandoc.html
grep -c -i 'title-block-header' v_pandoc.html
```

见到 `style=`、空 `<span>`、纯包裹用 `<div>` 就删；`<a>` 只留 `href`；`<table>` / `<th>` / `<td>` 上的 `width` / `border` / `style` 全删；`<style>` 整块、`<colgroup>` / `<col>`、`<header id="title-block-header">` 外壳也删（外壳内的 `h1` 保留）。**非空 `<span>` 保留**——实测目录页码就是 `<span>1</span>`，删了会丢内容。洗完存成 `v_plus.html`，**不覆盖 `v_pandoc.html`**；`v_plus` 写 UTF-8 BOM + CRLF，末尾补 CRLF，`v_pandoc` 保持 pandoc 原样。

### 3.3 注 id

用 [OsHost/PlainHtmlIds.fs](../OsHost/PlainHtmlIds.fs)（Python 版 `inject_ids.py` 已清理，这里是唯一实现）。它给缺 `id` 的块补号（已有 id 原样不动，可反复跑、可续号），并默认在 head 写入 `word.css` / `word.js` 两条工具引用；两条都已存在时不重复写。`System.Xml.Linq` 按 XML 解析，**要求良构输入**（先过 3.4）。

在 xUnit Fact 里调用 `injectFile`；不给输出路径就原地改，给路径则留中间态：

```fsharp
open OsHost

let html = @"<源文件目录>\<源文件名>\v_plus.html"
let _, stats = PlainHtmlIds.injectFile PlainHtmlIds.defaults html None
// stats.AddedIds / stats.AddedTools
```

`defaults` 补 `li`、序号宽 3、写工具引用。要调整用记录副本：`{ PlainHtmlIds.defaults with IncludeLi = false }` 跳过 `li`，`Width = 4` 调位数，`InjectTools = false` 只补 id、不写 head 引用（用不着或要搬走文件时用）。

**坑**：pandoc 3.14 会给标题自动写文本派生 id（如 `id="总则"`），`PlainHtmlIds` 按「已有 id 不动」跳过，所以标题常常拿不到 `h-001`；实测 87 个标题里 86 个是 pandoc 自带 id，只有题头 `h1` 得到 `h-001`。这些 id 与正文文字绑定，改标题就失效，且目录 `href="#总则"` 依赖它们。**默认保留**，别为了统一编号硬删；若必须全用 `h-00N`，要同时重映射所有 TOC `href`，不能只剥 id。

### 3.4 良构校验

pandoc 的 HTML 目标是 HTML5/XHTML polyglot，但 raw HTML 原样透传可能破坏 XML。注完 id 后用 XML 解析器严格验一遍，两份都要过：

```powershell
$f = "<源文件目录>\<源文件名>"
python -c "import xml.etree.ElementTree as ET; ET.parse(r'$f\v_pandoc.html'); ET.parse(r'$f\v_plus.html'); print('OK')"
```

.NET 侧用 `OsHost.PlainHtmlIds.validate`，返回 `Ok ()` 或 `Error { Line; Position; Message }`。报错先修源（裸 `<br>`、裸 `defer`、未定义实体等），别在 HTML 里硬补；良构是 3.3 注入和后续修改轮的前提。

### 3.5 登记

```powershell
$f = "<源文件目录>\<源文件名>\v_plus.html"
Get-FileHash $f -Algorithm SHA256
(Get-Item $f).LastWriteTimeUtc.ToString("o")
```

两个值写进 `conv.json`；head 工具引用路径另记 `headTools` 字段。后续任何一轮复用前先核 mtime，对不上就重读，不拿旧缓存接着改。

## 4. id 契约

| 元素 | 前缀 | 示例 |
|---|---|---|
| `h1`–`h6` | `h` | `h-001`（跨级共用一个序号段） |
| `p` | `p` | `p-012` |
| `ul` / `ol` | `ul` / `ol` | `ul-003` / `ol-002` |
| `li` | `li` | `li-021` |
| `table` | `tbl` | `tbl-002` |
| `blockquote` | `bq` | `bq-001` |
| `pre` | `pre` | `pre-001` |
| `figure` | `fig` | `fig-001` |

规则：

- id 只服务 HTML 内定位，**不回写 Word**；会话结束随 HTML 一起删。
- 与内容无关：注入的 `h-00N` / `p-00N` 不把标题文字、业务词塞进 id，改文案不换坐标。pandoc 自带标题 id（如 `id="总则"`）是例外，见 3.3；它们随文字变，属于待改进项，不在本轮重排。
- 第 0 版注完即**冻结**：后续轮次只给新增块续号，不重排、不改已有 id，否则旧快照里的坐标全部失效。
- 单元格和行不给 id：讨论表格说 `#tbl-003 第 2 行第 3 列`，比给每个 `td` 编号稳。
- `class` 按需加，只用于同类筛选（如 `blk-note`），不用样式词（`red`、`center`）。
- 想按 Word 样式批量打 `class`：`-f docx+styles` 会把样式名带进输出（如 `custom-style-标题1`），再用 Lua filter 映射成自己的 class。这是唯一值得加 filter 的场景，其余情况别把链路搞复杂。

## 5. 人机定位怎么用

这一节是给第 4 步（多轮修改）备的工具，转完就能直接用。项目里放了两个辅助文件，**只作用于浏览器内存，不写回 HTML**；目录用途另见 `html/readme.md`：

| 文件 | 用途 |
|---|---|
| `html/word.css` | 给无格式 HTML 临时套一层接近 Word 的预览样式（解决方案根目录 `html\`） |
| `html/word.js` | 公共定位脚本，暴露 `window.XH`，用于和大模型交换块坐标（解决方案根目录 `html\`） |

### 5.0 加载方式

浏览器直接打开 `v_plus.html` 即可：`PlainHtmlIds` 已把 CSS / JS 引用写进 head。下面两段只在生成时关闭了 `InjectTools`、或文件搬走导致 `file://` 路径失效时手动补，且同样不写盘：

```javascript
var l = document.createElement('link');
l.rel = 'stylesheet';
l.href = 'file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.css';
document.head.appendChild(l);
```

JS 兜底（同样临时注入 head）：

```javascript
var s = document.createElement('script');
s.src = 'file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.js';
document.head.appendChild(s);
```

若不便使用 `file://` 路径，就把 `html/word.js` 全文粘进 Console 回车。常用：

| 调用 | 作用 |
|---|---|
| `XH.list()` / `XH.copyList()` | 列出 / 复制 `#id + 前 24 字摘录` |
| `XH.show('p-012')` / `XH.clear()` | 滚动并临时高亮 / 清除高亮 |
| `XH.get('p-012')` | 取该块 `id` / `tag` / `html` / `text` |
| `XH.info()` | 块数、注入 id、pandoc 自带 id、表格 / 图片计数 |
| `XH.check()` | 重复 id、空块、外部图片、style 残留 |

下面的单行命令是没加载脚本时的兜底。

- **直接跳**：地址栏 `file:///C:/.../v_plus.html#p-012`。
- **列清单**：DevTools 控制台跑一行，id + 摘录进剪贴板，粘到对话里双方指认：
  ```javascript
  copy([...document.querySelectorAll('h1,h2,h3,h4,h5,h6,p,li,table')]
    .filter(e => e.id).map(e => `#${e.id} ${e.textContent.trim().slice(0, 24)}`).join('\n'))
  ```
- **临时高亮**：`document.querySelector('#p-012').style.outline = '3px solid #e0a800'`，先确认「说的是不是同一段」再动手。
- **兜底**：只有没 id 的元素才用右键 Copy → Copy selector / Copy XPath。pandoc 输出加注 id 后基本走不到这一步；Word 直出的脏 HTML 才需要，而那种选择器（`div > p:nth-child(5)`）又长又脆。
- **对话格式**：`#p-012 把「旧内容」改成「新内容」`；多个坐标分行列。禁止「第三段那个表格下面一点」这类描述。

## 6. 校验清单

| 项 | 通过标准 |
|---|---|
| 标题 | `h1`–`h6` 数量、层级与 Word 大纲一致，无跳级 |
| 段落 | 段落数与原文档一致，空段已剔除 |
| 列表 | 有序列/无序列与原文一致，`li` 未串层 |
| 表格 | 行列数与原文一致，合并单元格按清单标注 |
| 图片 | 全部内联可见，无 404 |
| 字符 | `&`、`<`、`>`、引号已转义，中文无 `□` |
| XML 良构 | `v_pandoc` / `v_plus` 严格 XML 解析通过：无裸 `<br>`、裸布尔属性、未定义实体、裸 `&`；.NET 用 `OsHost.PlainHtmlIds.validate` |
| 非正文 | 批注、修订、域、页眉页脚、脚注尾注已单独列清单，未混进正文 |
| 残渣 | `v_plus` 无 `style=`、无 `<style>`、无 `<col>`、无 `title-block-header` 外壳；`<a>` 仅 `href` |
| 工具引用 | `v_plus` head 含 `word.css` / `word.js` 两条引用（`InjectTools = false` 时除外）；正文无 `<link>` / `<script>`；`v_pandoc` 无引用 |
| 定位 | 注入 id 唯一；统计 pandoc 自带标题 id 数量并登记 |
| 编码 | `v_plus` 为 UTF-8 BOM + CRLF，末尾 CRLF |
| 元数据 | `conv.json` 里命令、pandoc 版本、mtime、SHA256 齐全 |
| HTML 文件夹 | 与源文件同目录、同名（不含扩展名）；源 docx 原位不动；`v_pandoc` / `v_plus` / `conv.json` / `nonbody.md` 在内；`htmlDir` 指向该文件夹 |

## 7. 故障对照

| 现象 | 原因 | 处理 |
|---|---|---|
| 中文乱码 | 缺 `<meta charset="utf-8">` | 加 `-s` 重转 |
| 标题全变 `<p>` | Word 里没套标题样式 | 回 Word 套「标题 N」，重转 |
| 图片 404 | `media/` 相对路径随文件移动失效 | 加 `--embed-resources` |
| 长段落被折断 | 默认 72 列折行 | `--wrap=none` |
| 报 `Unknown option --embed-resources` | pandoc < 2.19 | 改用 `--self-contained` 或升级 |
| 表格错列、合并丢失 | pandoc 只做结构转换，覆盖不到复杂合并 | 建占位 + 清单，人工补；别硬猜原表 |
| 修订文字混进正文 | 没指定 `--track-changes` | 显式 `=accept`，修订清单另从 Word 读 |
| 多出 `title-block-header` | Word 用了「标题」样式，`-s` 生成题头块 | 内容并入正文，或留 `h1` 删外壳 |
| `.doc` 直接报错 | pandoc 不读 `.doc` | `DocUpgrade.convert` 升 `.docx` |
| 标题 id 是中文/业务词 | pandoc 自动按标题文字生成 id，`PlainHtmlIds` 不覆盖已有 id | 默认保留（TOC 锚点依赖）；要统一 `h-00N` 必须同时重映射 `href` |
| `zh-CN` 翻译警告 | pandoc 缺 `translations/zh.yaml` | 无害，忽略；不影响正文 |
| 浏览器打开 `v_plus` 卡死 | base64 图片让 HTML 几十 MB | 先用正则计数校验，渲染只抽查 |

## 8. pandoc 做不到的

- **视觉细节**：首行缩进、段前段后、行距、页边距全部不进 HTML。段落只剩 `<p>`，排版细节按设计丢失。
- **复杂元素**：文本框、艺术字、页眉页脚、脚注尾注、复杂合并表格，转出来常缺或变形，先记清单再人工补。
- **定位符**：不注入稳定 id，也不带预览 CSS / 定位 JS；第 3.3 步一起注入。它自带的标题 id 由文字派生，改文案就失效，不能当稳定坐标。
- **批注 / 修订**：批注不导出；修订只有 `--track-changes=all` 时才以 `span` 出现，而那会把修订混进正文——违反契约，所以仍走 `accept` + 单独清单。

一句话：pandoc 是**结构转换**，不是**视觉复刻**。别拿它比 Word 排版，也别指望它替你做语义清洗。

## 9. 交接

HTML 文件夹里的 `conv.json` 至少写这些字段：

| 字段 | 值 |
|---|---|
| `docPath` | `.docx` 绝对路径（转换阶段只读） |
| `htmlDir` | HTML 文件夹绝对路径：`<源文件所在目录>\<源文件名>\` |
| `docMtimeUtc` / `docSha256` | 源文件指纹，证明只读未改 |
| `htmlPath` | `v_plus.html` 绝对路径 |
| `htmlMtimeUtc` | 3.5 取到的值 |
| `htmlSha256` | 3.5 取到的值 |
| `headTools` | head 工具引用路径、生成方式、`optOut`（`InjectTools = false`）与适用范围 |
| `pandocPath` / `pandocSha256` | 转换基线，重跑对照用 |
| `pandocVersion` / `cmd` | 实际执行的那条命令 |
| `nonBodyList` | 批注/修订/域/页眉页脚/脚注尾注清单路径 |
| `counts` / `residueCleaned` / `warnings` / `notes` | 实测计数、清洗量、警告与例外说明（可选，建议写） |
| `round` | `0` |
| `status` / `nextMethod` | `html-ready` / 进入修改轮 |

报告固定四段（另附 HTML 文件夹地址）：做了什么、命令与输出、产物路径与哈希、Word 现场进程。下一步不开 Word——修改轮只碰 HTML。
