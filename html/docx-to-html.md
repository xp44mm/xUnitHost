# Word 转无格式 HTML

[← html/ 目录说明](readme.md)　｜　反向流程：[html-to-docx.md](html-to-docx.md)（HTML 回写 Word 的经验总结、XML 清洗、写作侧三条规矩）

## 什么是无格式 HTML

只写「有什么内容、内容之间是什么关系」，不写「长什么样」。

判断的唯一分界线是**结构 vs 格式**：

| 属于结构，保留 | 属于格式，删除 |
|---|---|
| `<h2>`：这段是二级标题 | `font-size:18pt`、字体名、字色 |
| `<ul>` / `<li>`：这几项并列 | 项目符号字体、`margin-left` |
| `<table>` / `<tr>` / `<td>`：行列关系 | `border="1"`、列宽、底色、`align` |
| `<strong>` / `<em>`：语义强调 | 加粗字号、倾斜角度 |
| `<a href>`：链接目标 | 下划线、链接颜色 |
| `<br>`：强制换行 | 段前段后、行距、首行缩进 |

### 允许 / 禁止

| 允许（结构标签） | 禁止（格式与残渣） |
|---|---|
| `h1`–`h6`、`p`、`ul`/`ol`/`li` | `style=` 属性、`<style>` 块；正文内 `<link>` / `<script>` |
| `table`/`thead`/`tbody`/`tr`/`th`/`td` | `width` / `border` / `align` / `valign` / `bgcolor` |
| `br`、`a`（只留 `href`）、图片 | `<font>`、`<center>`、`<o:p>` 等 Word 残留 |
| `strong`/`em`、非空 `span`、`blockquote`、`pre` | `<colgroup>`/`<col>`、`<header id="title-block-header">` 外壳 |
| 每块一个稳定 `id` | 纯包裹 `<div>`、空 `<span>`、正文内 `<script>` |

具体清洗动作见 3.2。目录不进中间层：TOC 域在预处理时就整段删掉，只留一段 `〔目录〕` 占位——理由与删法见「源文件预处理」。

唯一例外：`v_plus.html` 的 `<head>` 由 [OsHost/PlainHtmlIds.fs](../OsHost/PlainHtmlIds.fs) 默认写入 `html/word.css`、`html/word.js` 两条工具引用，供预览/定位；它们不进正文、不写回 Word。写回件不带这些标签；用 `{ defaults with InjectTools = false }` 可关闭。

### 它不是什么

- **不是交付物**：交付是 Word。HTML 是会话期中间件，收摊可随目录一起删。
- **不是视觉复刻**：不追 Word 版式；预览样式由 head 里的 `word.css` 提供，只影响浏览器显示，不进正文、不写回 Word。
- **不是 Word 备份**：备份是原件副本，不能拿 HTML 顶。
- **不是纯文本 / Markdown**：需要块级标签 + 稳定 id 才能按点定位、按点回写。

### 合格判定

三条硬指标，全过才算第 0 版可用：

1. 无格式残渣——3.2 的 DOM 节点/属性统计为 0。
2. 结构对得上——标题层级、列表、表格行列与 Word 大纲一致。
3. 每块可寻址——`id` 唯一，能生成 `#id + 摘录` 清单。

完整清单见第 6 节。一句话收口：**定稿前无格式，写回时才加格式；格式只有一个来源。**

## Word 转无格式 HTML 步骤

1. 如果是 `.doc` 需先升级为 `.docx`。有些格式需要在 Word 中转换为html标题、列表元素约定格式，避免 pandoc 丢失文档结构信息。目录（TOC 域）反过来要删掉，只留一段 `〔目录〕` 占位——Word 里重建目录是一次点击，中间层留着它只会带进死页码和绑死的锚点。

2. 把样式已规范的 docx 复制为 `pandoc-input.docx`，pandoc 只读这份快照并直接输出 `v_plus.html`。

3. 洗残渣、注 id、校验并登记；pandoc 原始 HTML 不落盘，需要基线就从 `pandoc-input.docx` 重跑。

### 已固化的工具

三步里除「Word 里规范样式」必须人工做，其余都固化在 `WordHost/Html.fs`（命名空间 `WordHost`）。文档里的 PowerShell / Python 片段是参考实现，**以这些入口为唯一实现**：

| 步骤 | 入口 | 说明 |
|---|---|---|
| 建 HTML 文件夹 + `pandoc-input.docx` 快照 | `WordToHtml.prepare` / `snapshotOf` | 文件夹与源文件同目录同名；源文件不动 |
| 删 TOC 域、原位留 `〔目录〕` 占位 | `Toc.strip` | 按段落与域深度扫，不按字符串删；返回删除段数 |
| pandoc 固定参数与执行 | `Pandoc.args` / `Pandoc.run` | `--extract-media=.` 已固定，工作目录 = HTML 文件夹 |
| 结构计数（替代肉眼） | `WordToHtml.counts` | 标题序列、段落/列表/表/图/链接数、重复 id、pandoc 派生 id |
| 洗残渣 → 注 id → 良构 → 登记 | `PlainHtmlClean.clean` → `PlainHtmlIds.inject` → `PlainHtmlIds.validate` → `WordToHtml.fingerprint` | 同一份 DOM 上串起来，只落一次盘 |
| **整条链路** | `WordToHtml.build docxPath` | 一次跑完并落 `v_plus.html` / `conv.json` / `nonbody.md`；`.doc` 直接报错，先走 `DocUpgrade.convert` |
| **反向：写回 docx** | `HtmlToDocx.convert htmlPath None` | pandoc + pandoc 基底覆盖出的 `reference.docx` 直出 `.docx`（不经过 Word），产物 `<HTML 文件夹名>-pandoc.docx`。细节见 [html-to-docx.md](html-to-docx.md) §0.2 |

```fsharp
match WordToHtml.build @"C:\…\技术方案.docx" with
| Ok built ->
    built.Counts            // 结构计数
    built.Clean.Total       // 残渣合计，应为 0
    built.Validation        // Ok () 才算良构
    built.Snapshot.HtmlPath // v_plus.html
| Error message -> ()       // 原件不动，按 message 修
```


## 全流程详解

### 源文件预处理

**pandoc 在不在**：本机已装 3.14（可执行 `%LOCALAPPDATA%\Pandoc\pandoc.exe`，用户 PATH 已含该目录）。

先建 HTML 文件夹（与源文件同目录、同名，不含扩展名）并复制输入快照；后续所有 `-o` 都指向该文件夹：

```powershell
$src = "<源docx>"
$dir = Join-Path (Split-Path $src -Parent) (Get-Item $src).BaseName
New-Item -ItemType Directory -Path $dir -Force | Out-Null
Copy-Item $src (Join-Path $dir 'pandoc-input.docx') -Force
```

- **`.doc` 先升级**：pandoc 不支持 `.doc`文件格式的读取。走 `WordHost.DocUpgrade.convert` 转 `.docx`。
- **Word 里样式先规范**：pandoc 靠**样式名**判语义。要成标题的必须套「标题 1/2/3」，要成列表的必须用列表样式；手工加粗放大只能输出 `<p>`。这步返工代价最高，转换前做完。按全部接受修订，删除修订。
- **样式改不动时，在快照上补**：源文件不方便动（只读、别人给的稿子）就在 `pandoc-input.docx` 上直接改 `w:pStyle`；目标样式不存在时，得先在 `styles.xml` 里造一个 `w:name="heading N"` 的段落样式（`basedOn` 正文，带 `outlineLvl`），pandoc 只认样式名。补了样式必须在 `conv.json.notes` 登记为偏差。
- **分页与浮动对象按「等价 Web 版式」处理**：docx 不存视图模式，页面视图 / Web 版式只是 Word 的显示方式；要得到 Web 版式的效果，就是删 `w:br w:type="page"`（分页符）、删 `w:sectPr`（分节，含页眉页脚引用与页边距）、处理 `wp:anchor`（浮动图片：表格内的删，正文的转 `wp:inline`）。跨页表格因此不会再被页边界切开。
- **目录（TOC 域）整段删掉，只留一个 `〔目录〕` 占位段**。目录是派生内容，留在中间层有三重代价：TOC 是跨段域，结构比正文复杂；页码是转换那一刻的死数，正文一变就假（实测 4 条目录项页码 3/3/6/23，改写成 180℃ 后全不准）；`<a href="#标题文字">` 把 pandoc 的标题 id 绑死在文案上，改标题就断。而 Word 里「引用 → 目录」一次点击就能重建，所以中间层不需要它。

  删法按段落，不按字符串：

  1. 域深度扫描：从含 `TOC \o …` 指令的段落起，到 `fldChar` 深度归 0 的段落止。本文件实测为 6 段——`目  录` 标题 1 段 + `TOC1` 条目 4 段 + 只含 `end` 的空段 1 段。
  2. 起点前紧邻的「目 录」文字段或 `TOC Heading` 样式段，一并吃进删除范围（标题段常常没有 `pStyle`，只能按文字认）。
  3. 整段删，别只删 run——域字符留下会变成孤段。
  4. 原位插 `<w:p><w:r><w:t>〔目录〕</w:t></w:r></w:p>`，pandoc 输出就是 `<p>〔目录〕</p>`；占位文字固定，写回时按它定位。

  参考实现（lxml；已在本文件快照上验证：删 6 段、留 1 段，重转后 `<a>` 与 `<span>` 均为 0，标题 4 / 表格 10 不变）：

  ```python
  # 在 pandoc-input.docx 上删 TOC 域，原位留一个〔目录〕占位段
  import os, re, zipfile
  from lxml import etree
  W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
  def q(t): return W + t

  def strip_toc(path, placeholder='〔目录〕'):
      zin = zipfile.ZipFile(path)
      items = [(i, zin.read(i.filename)) for i in zin.infolist()]
      zin.close()
      k = [n for n, (i, _) in enumerate(items) if i.filename == 'word/document.xml'][0]
      root = etree.fromstring(items[k][1]); body = root.find(q('body')); kids = list(body)

      def fld(el):
          c = [f.get(q('fldCharType')) for f in el.iter(q('fldChar'))]
          return c.count('begin') - c.count('end')
      def toc(el):
          return any(re.match(r'^\s*TOC\b', (x.text or '').strip()) for x in el.iter(q('instrText')))

      start = end = None; depth = 0
      for n, el in enumerate(kids):
          if el.tag != q('p'): continue
          if start is None:
              if toc(el):
                  start, depth = n, fld(el)
                  if depth == 0: end = n; break
              continue
          depth += fld(el)
          if depth <= 0: end = n; break
      if start is None: return 0                      # 无 TOC 域，不动

      first = start                                    # 吃掉目录标题段
      while first > 0 and kids[first - 1].tag == q('p'):
          p = kids[first - 1]
          st = p.find(q('pPr') + '/' + q('pStyle'))
          style = ((st.get(q('val')) if st is not None else '') or '').upper()
          text = ''.join(t.text or '' for t in p.iter(q('t')))
          if re.fullmatch(r'\s*目\s*录\s*', text) or style.startswith('TOCH'): first -= 1
          else: break

      ph = etree.Element(q('p')); r = etree.SubElement(ph, q('r'))
      etree.SubElement(r, q('t')).text = placeholder
      body.insert(list(body).index(kids[first]), ph)
      for el in kids[first:end + 1]: body.remove(el)

      items[k] = (items[k][0], etree.tostring(root, xml_declaration=True,
                                              encoding='UTF-8', standalone=True))
      with zipfile.ZipFile(path + '.tmp', 'w', zipfile.ZIP_DEFLATED) as z:
          for info, data in items: z.writestr(info, data)
      os.replace(path + '.tmp', path)
      return end - first + 1
  ```

  以上是参考实现；等价 F# 版已固化（`Toc.strip`，同样按段落 + 域深度扫，返回删除段数，无目录域时返回 0）。

- **写回时反着来**：删掉 `〔目录〕` 占位段，在 Word 里重新生成目录，页码按新内容自动算；原目录项数、页码与占位段位置记进 `nonbody.md`。

到此处，产物是`<HTML 文件夹>/pandoc-input.docx`

### 转换

输入快照、最终 HTML、登记文件与 `media/` 分开落盘，坏了能看出断在哪一段。pandoc 原始 HTML 不落盘。

| 产物 | 内容 | 谁消费 |
|---|---|---|
| `pandoc-input.docx` | pandoc 输入快照：样式规范完成后的 docx 副本 | 重跑 pandoc、核对输入状态 |
| `v_plus.html` | 唯一保留的 HTML：pandoc 输出经洗残渣 + 块级稳定 id + head 工具引用后的最终版 | 修改轮（人工 + 大模型） |
| `conv.json` | 源路径、输入快照、完整命令、pandoc 版本、mtime、SHA256、非正文清单 | 写回轮与收摊 |
| `media/` | pandoc 从输入快照解出的图片，HTML 用相对路径引用 | 浏览器预览、图片核对 |
| `nonbody.md` | 批注、修订、域、页眉页脚、脚注尾注清单；原目录项数/页码与 `〔目录〕` 占位段位置 | 写回核对 |

`v_plus.html` 这个名字固定给 pandoc 链路的产物。改写版（换工况、换方案口径）另存 `v_plus-<工况>.html`，与主名并列在同一文件夹，**不覆盖主名**：两版路径、哈希、块计数记进 `conv.json.variants`，`htmlPath` 仍指 `v_plus.html`，另用 `currentVariant` 指当前对外的那版。两版都留在文件夹里，别搬到源文件同级——即便当时没有图片，`media/` 的相对路径约定也不该因为「本文件没图」破例。

工作目录 = HTML 文件夹 = `<源文件所在目录>\<源文件名>\`（文件夹名取源文件名，不含扩展名；与源文件同目录）。源文件本体不动；样式规范完成后复制一份为 `pandoc-input.docx` 落这里，作为 pandoc 输入快照。`pandoc-input.docx` / `v_plus.html` / `conv.json` / `nonbody.md` 与 `media/` 全部落这里；pandoc 原始 HTML 不落盘，需要基线时从快照重跑。不进项目树，不污染仓库。

```bash
pandoc "<源文件目录>\<源文件名>\pandoc-input.docx" -f docx -t html -s --wrap=none \
  --track-changes=accept --metadata lang=zh-CN --extract-media=. \
  -o "<源文件目录>\<源文件名>\v_plus.html"
```

| 参数 | 作用 | 不加会怎样 |
|---|---|---|
| `-s` | 补 `<!DOCTYPE>`、`<head>`、`<meta charset="utf-8">` | 只出 body 片段，直接打开乱码、无编码声明 |
| `--wrap=none` | 段落不按 72 列折行 | 长段落被切成多行，diff 与模型定位都变难 |
| `--track-changes=accept` | 按「接受全部修订」出正文 | 用默认值且不记录，换机器结果可能不同 |
| `-f docx` | 显式声明输入格式 | 靠扩展名猜，猜错不报错直接出怪结果 |
| `--metadata lang=zh-CN` | 标语言 | 可有可无，不影响正文 |
| `--extract-media=.` | 把 docx 里的图落盘到工作目录下的 `media/` | 不写：HTML 里 `src="media/x.png"` 是死链，图片全 404；写成 `=media` 会多一层 `media/media/` |

**产物形态**：不用 `--embed-resources` / `--self-contained`。图片由 pandoc 解到 HTML 文件夹下的 `media/`，`v_plus.html` 用相对路径引用；`pandoc-input.docx` / `v_plus.html` / `media/` 必须作为整体保留和搬移，不能只搬 HTML。**`--extract-media=.` 必写**：pandoc 3.14 读 docx 时图片只进内存，不给这个参数根本不落盘，HTML 里 `src="media/…"` 全是死链；写 `=.` 才会落到工作目录的 `media/` 且与 `src` 对得上，写 `=media` 会变成 `media/media/`。

不要的：`--embed-resources` / `--self-contained`（与 `media/` + 相对路径目标相反）、`--number-sections`（编号属于格式）、任何 `--css` / `-V` / `-H` 注入（违反无格式契约）。工具引用不用 pandoc 参数，统一由 3.3 的 `OsHost.PlainHtmlIds` 写进 head。

只看结构时可省略部分参数，但产物形态仍是 `media/` + 相对路径，HTML 文件夹要整体保留：

```bash
pandoc pandoc-input.docx -t html -s -o v_plus.html
```

## 3. 转换后必做的四件事

### 3.1 打开看骨架

浏览器打开 pandoc 直接输出的 `v_plus.html` 草稿，只核对四件：标题层级、列表是否成列表、表格行列有没有错位、图片有没有显示。不对就回 Word 修样式、更新 `pandoc-input.docx` 后重转，**别在 HTML 里打补丁**——手工补的标签下一轮还会丢。

图片多或大时整页打开仍会卡（`media/` 外置后 HTML 本体已变小），先用 DOM 节点计数代替肉眼：标题层级序列、`<table>` / `<img>` / `<a href>` 数量、id 唯一性。计数过了再抽查渲染。

### 3.2 洗残渣（XML DOM 操作）

正文的无格式契约只允许 `h1`–`h6`、`p`、`ul`/`ol`/`li`、`table`/`tr`/`th`/`td`、`br`、`a` 的 `href`、图片占位；`<strong>` / `<em>` 等语义内联保留，`blockquote` / `pre` 按原样保留（属于结构）；head 的工具引用例外见本节开头。

洗残渣和后续所有内容修改都走同一范式：**`System.Xml.Linq` 解析 → 代码改节点 → 严格校验 → 写回**，不做 grep / sed / 正则字符串替换。现有 [OsHost/PlainHtmlIds.fs](../OsHost/PlainHtmlIds.fs) 已是这个范式：`XDocument.Parse(raw, LoadOptions.PreserveWhitespace)` → `XElement` 操作 → `XmlWriterSettings`（UTF-8 BOM + CRLF、`NewLineHandling.Replace`）。清洗动作应在 `OsHost` 封成 `PlainHtmlClean.clean : XDocument -> Stats` / `cleanFile : path -> Stats`，与 `PlainHtmlIds.inject` 串在同一份 DOM 上，避免多次落盘。

已落地：`OsHost/PlainHtmlClean.fs`（`clean : XDocument -> Stats` / `cleanFile : path -> Stats`），读写与 `PlainHtmlIds` 共用 `OsHost/PlainHtmlDoc.fs`；本清单就是它的实现合同，`Stats.Total = 0` 即「残渣清零」。测试在 `OsTest/PlainHtmlCleanTest.fs`，含「空 `<tr>` 必须保留」「幂等」「mark/div 拆而留字」三条硬约束。

```fsharp
open System.Xml.Linq

let raw = System.IO.File.ReadAllText html
let doc = XDocument.Parse(raw, LoadOptions.PreserveWhitespace)

let stats = PlainHtmlClean.clean doc          // 节点/属性级清理
let idStats = PlainHtmlIds.inject PlainHtmlIds.defaults "\r\n" doc
// 写回复用 PlainHtmlIds 同款 XmlWriterSettings：UTF-8 BOM + CRLF，末尾 CRLF
```

`clean` 的节点清单：

- 删节点：`<style>`、`<colgroup>` / `<col>`、`<header id="title-block-header">` 外壳（保留子节点中的 `h1`）。
- 删属性：所有 `style`；`table` / `th` / `td` 的 `width` / `border` / `align` / `valign` / `bgcolor`；`<a>` 只留 `href`。
- 空 `<span>` 删；纯包裹 `<div>` 用子节点替换；**非空 `<span>` 保留**——它可能承载真内容（序号、页码一类），按格式删会丢字。目录已在预处理整段删掉，正文里不该再有目录页码 `span`；若还洗出带数字的非空 `span`，先看它装的是什么，是残留页码就回预处理查 TOC 有没有删净。
- `<mark>`（Word 文本突出显示）按格式拆标签保留文字；`<img>` 的 `alt` 若是 Word 临时图片路径（`D:\…\temp\….jpg`），一并删。
- **空 `<tr></tr>` 不许删**：带 `rowspan` 的表里，vMerge 续行在 pandoc 输出中就是一个没有单元格的空行；删掉它，`rowspan=2` 会吃掉下一行，整表右移一格（实测：技术表从「设计参数」那行起全部错列）。
- 幂等：重复跑不再产生变化；写回前后统计残留节点/属性数并断言为 0。

直接在 `v_plus.html` 上整理成最终版；不再保留 pandoc 原样副本，需要基线就从 `pandoc-input.docx` 重跑。

### 3.3 注 id

用 [OsHost/PlainHtmlIds.fs](../OsHost/PlainHtmlIds.fs)（Python 版 `inject_ids.py` 已清理，这里是唯一实现）。它给缺 `id` 的块补号（已有 id 原样不动，可反复跑、可续号），并默认在 head 写入 `word.css` / `word.js` 两条工具引用；两条都已存在时不重复写。`System.Xml.Linq` 按 XML 解析，**要求良构输入**（先过 3.4）。

**白屏坑（已由代码兜住，勿手改）**：head 那两条引用按 XHTML 写，`script` 会被落盘成自闭合 `<script … />`。**在 `text/html` 下 `<script/>` 不是自闭合标签**，它把后面整段 `</head><body>…` 当脚本内容吞掉，页面全白，而 XML 良构校验照样通过。`PlainHtmlIds.inject` 现在给 `script`/`td`/`th`/`p`/`li`/`blockquote`/`pre` 这类非 void 空元素补一个空文本节点，`XmlWriter` 就写成 `<script></script>`；`Stats.ExpandedEmpty` 记录展开个数（重跑应为 0）。改动前落盘的老 HTML 要重跑一次。

在 xUnit Fact 里调用 `injectFile`；不给输出路径就原地改，给路径则留中间态：

```fsharp
open OsHost

let html = @"<源文件目录>\<源文件名>\v_plus.html"
let _, stats = PlainHtmlIds.injectFile PlainHtmlIds.defaults html None
// stats.AddedIds / stats.AddedTools
```

`defaults` 补 `li`、序号宽 3、写工具引用。要调整用记录副本：`{ PlainHtmlIds.defaults with IncludeLi = false }` 跳过 `li`，`Width = 4` 调位数，`InjectTools = false` 只补 id、不写 head 引用（用不着或要搬走文件时用）。

**坑**：pandoc 3.14 会给标题自动写文本派生 id（如 `id="总则"`），`PlainHtmlIds` 按「已有 id 不动」跳过，所以标题常常拿不到 `h-001`；实测 87 个标题里 86 个是 pandoc 自带 id，只有题头 `h1` 得到 `h-001`。这些 id 与正文文字绑定，改标题就失效。**默认保留**，别为了统一编号硬删；TOC 已随预处理删掉，`href` 不再是约束——真要全用 `h-00N`，先确认正文没有交叉引用 `a href` 指向这些标题，再剥 id 重注。

### 3.4 良构校验

pandoc 的 HTML 目标是 HTML5/XHTML polyglot，但 raw HTML 原样透传可能破坏 XML。注完 id 后用 XML 解析器严格验一遍，最终 `v_plus.html` 必须过：

```powershell
$f = "<源文件目录>\<源文件名>\v_plus.html"
python -c "import xml.etree.ElementTree as ET; ET.parse(r'$f'); print('OK')"
```

.NET 侧用 `OsHost.PlainHtmlIds.validate`，返回 `Ok ()` 或 `Error { Line; Position; Message }`。报错先修 `pandoc-input.docx` 或清洗/注入代码，别在 HTML 里字符串打补丁；良构是 3.3 注入和后续修改轮的前提。

### 3.5 登记

```powershell
$f = "<源文件目录>\<源文件名>\v_plus.html"
Get-FileHash $f -Algorithm SHA256
(Get-Item $f).LastWriteTimeUtc.ToString("o")

$i = "<源文件目录>\<源文件名>\pandoc-input.docx"
Get-FileHash $i -Algorithm SHA256
(Get-Item $i).LastWriteTimeUtc.ToString("o")
```

两组值写进 `conv.json`；head 工具引用路径另记 `headTools` 字段。后续任何一轮复用前先核 mtime，对不上就重读，不拿旧缓存接着改。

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

这一节是给第 4 步（多轮修改）备的工具，转完就能直接用。项目里放了两个辅助文件，**只作用于浏览器内存，不写回 HTML**；目录用途另见 `readme.md`：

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
- **对话格式**：`#p-012 把「旧内容」改成「新内容」`；多个坐标分行列。禁止「第三段那个表格下面一点」这类描述。坐标只用于指认，实际改盘走下面的 DOM 范式。

### 5.1 修改轮的写盘范式

后续每轮换内容，复用 3.2 的 DOM 范式：**`XDocument.Parse` → 按 `#id` 找 `XElement` → 改文本/子节点/属性 → 校验 → 写回**。不用浏览器脚本直接存盘，也不做文本/正则替换。

```fsharp
open System.Xml.Linq

let doc = XDocument.Parse(File.ReadAllText html, LoadOptions.PreserveWhitespace)
let target =
    doc.Descendants()
    |> Seq.tryFind (fun e ->
        let id = e.Attribute(XName.Get "id")
        not (isNull id) && id.Value = "p-012")
// 命中后改节点；再 PlainHtmlIds.validate；写回 UTF-8 BOM + CRLF
```

- `XH.list()` / `XH.get()` 只负责让人和模型说清 `#id`；写盘动作在 F# Fact 里完成。
- 每轮一份快照 + 变更清单；复用前核 mtime，变了重读，不拿旧缓存接着改。
- 写回前跑 `PlainHtmlIds.validate`，写后核 id 唯一、结构计数和残留统计；不通过就退回重改。

## 6. 校验清单

| 项 | 通过标准 |
|---|---|
| 标题 | `h1`–`h6` 数量、层级与 Word 大纲一致，无跳级 |
| 段落 | 段落数与原文档一致，空段已剔除 |
| 列表 | 有序列/无序列与原文一致，`li` 未串层 |
| 表格 | 行列数与原文一致，合并单元格按清单标注 |
| 图片 | `media/` 内图片齐全，相对路径解析正确，浏览器可见无 404；HTML 文件夹整体搬移 |
| 字符 | `&`、`<`、`>`、引号已转义，中文无 `□` |
| XML 良构 | `v_plus` 严格 XML 解析通过：无裸 `<br>`、裸布尔属性、未定义实体、裸 `&`；.NET 用 `OsHost.PlainHtmlIds.validate` |
| 非正文 | 批注、修订、域、页眉页脚、脚注尾注已单独列清单，未混进正文 |
| 目录 | TOC 域已在 `pandoc-input.docx` 上删净：正文只有一个 `〔目录〕` 占位段，无 `TOC` / `PAGEREF` 残留、无目录页码 `span`、无目录 `a href` |
| 残渣 | DOM 节点/属性统计为 0：`v_plus` 无 `style=`、无 `<style>`、无 `<col>`、无 `title-block-header` 外壳；`<a>` 仅 `href` |
| 工具引用 | `v_plus` head 含 `word.css` / `word.js` 两条引用（`InjectTools = false` 时除外）；正文无 `<link>` / `<script>` |
| 定位 | 注入 id 唯一；统计 pandoc 自带标题 id 数量并登记 |
| 渲染 | 真打开一次（浏览器或 `--headless --screenshot`）：正文可见、无白屏、窄窗下表格不横向溢出 |
| script 写法 | head 的 `word.js` 是 `<script …></script>`，不是 `<script … />` |
| 表格错列 | 有 `rowspan` 的表保留了承接空行；各行的 `td` 数与表头列数自洽，无整体右移 |
| 编码 | `v_plus` 为 UTF-8 BOM + CRLF，末尾 CRLF |
| 元数据 | `conv.json` 里命令、pandoc 版本、mtime、SHA256 齐全 |
| HTML 文件夹 | 与源文件同目录、同名（不含扩展名）；源 docx 原位不动；`pandoc-input.docx` / `v_plus` / `conv.json` / `nonbody.md` 与 `media/` 在内；pandoc 原始 HTML 不落盘；`htmlDir` 指向该文件夹 |

## 7. 故障对照

| 现象 | 原因 | 处理 |
|---|---|---|
| 中文乱码 | 缺 `<meta charset="utf-8">` | 加 `-s` 重转 |
| 标题全变 `<p>` | Word 里没套标题样式 | 回 Word 套「标题 N」，重转 |
| 图片 404 | 只搬走 `v_plus.html`、`media/` 缺失或改名 | 保持 HTML 文件夹完整、整包搬移；必要时用 `--extract-media=media` 重转 |
| 长段落被折断 | 默认 72 列折行 | `--wrap=none` |
| 表格错列、合并丢失 | pandoc 只做结构转换，覆盖不到复杂合并 | 建占位 + 清单，人工补；别硬猜原表 |
| 修订文字混进正文 | 没指定 `--track-changes` | 显式 `=accept`，修订清单另从 Word 读 |
| 多出 `title-block-header` | Word 用了「标题」样式，`-s` 生成题头块 | 内容并入正文，或留 `h1` 删外壳 |
| `.doc` 直接报错 | pandoc 不读 `.doc` | `DocUpgrade.convert` 升 `.docx` |
| 标题 id 是中文/业务词 | pandoc 自动按标题文字生成 id，`PlainHtmlIds` 不覆盖已有 id | 默认保留；目录已删，要统一 `h-00N` 只需先确认正文无交叉引用 |
| 目录项连页码混进正文 | 预处理没删 TOC 域，pandoc 按域缓存结果原样输出 `<p><a>…<span>3</span></a></p>` | 在快照上删 TOC 域、原位插 `〔目录〕` 占位段后重转；别在 HTML 里手删条目——页码删不干净，下一轮还会回来 |
| `zh-CN` 翻译警告 | pandoc 缺 `translations/zh.yaml` | 无害，忽略；不影响正文 |
| 浏览器打开 `v_plus` 卡死 | 图片多/大或 `media/` 路径失效 | 先用 DOM 计数校验，确认 `media/` 完整，渲染只抽查 |
| 打开整页全白、DOM 里 body 有内容 | head 的 `word.js` 写成自闭合 `<script/>`，text/html 把 body 吞进脚本 | 展开成 `<script></script>`；XML 校验查不出这个 |
| 图片全 404 | 没给 `--extract-media=.`，或写成 `=media` 多了一层 | 加 `=.` 重转，确认 HTML 文件夹下有 `media/` |
| 整表右移一格、碎片漂到别的列 | 删了 vMerge 续行的空 `<tr></tr>`，`rowspan` 吃掉下一行 | 保留空行；确要删就得同步把 `rowspan` 减 1 |
| 表格里冒出大 logo、行被撑高挤乱 | docx 的 `wp:anchor` 浮动图锚在单元格内 | 表内 anchor 删、正文 anchor 转 `wp:inline`，重转 |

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
| `docPath` | 原始 `.docx` 绝对路径（转换阶段只读） |
| `htmlDir` | HTML 文件夹绝对路径：`<源文件所在目录>\<源文件名>\` |
| `pandocInputPath` | HTML 文件夹下 `pandoc-input.docx` 绝对路径；pandoc 真正输入 |
| `pandocInputMtimeUtc` / `pandocInputSha256` | 输入快照指纹，重跑基线 |
| `mediaDir` | HTML 文件夹下 `media/` 绝对路径；图片相对路径基线 |
| `docMtimeUtc` / `docSha256` | 原始源文件指纹，证明只读未改 |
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

### 在链路里的位置

| 阶段 | 角色 | 权限 |
|---|---|---|
| Word 原件 | 内容与格式的唯一权威 | 只读，这条链路上不改它 |
| 无格式 HTML | 定稿后**唯一内容源** | 人工与大模型只改这里 |
| 写回后的 Word | 交付物 | 用 HTML 的内容 + 原文档样式重新合成 |

分工是「读一次、改中间、写一次」：格式只在两头出现，中间一律剥掉，避免两份格式源打架。
