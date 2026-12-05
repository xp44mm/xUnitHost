# 无格式 HTML 写回 Word（html-to-docx）

[← HtmlTest 说明](README.md)　｜　Word 会话层：[../WordTest/wordhost.md](../WordTest/wordhost.md)　｜　反向流程：[docx-to-html.md](docx-to-html.md)

**定位**：无格式 HTML 转化为 Word 文档。

调用形式与返回值见 `WordHost/HtmlToDocx.fsi` 的 `HtmlToDocx.convert` 注释。


## 0.2 直出路线（默认）：HTML → docx，不经过 Word

调用形式见 `WordHost/HtmlToDocx.fsi`。链路已拆成可单跑的几段：`runPandoc`（只跑 pandoc，出 docx 草稿）+ 三个 docx 到 docx 的原位映射 `normalizeTables` / `shadeHeaders` / `fitImages`（入参都是 `docxPath`，返回改动计数），`convert` 是这四段的串联再把草稿换成正式名。

**预处理不归 WordHost**：`runPandoc` / `convert` 的 `htmlPath` 必须是 `HtmlHost.HtmlConversion.prepare` 的产物（已剥 `<title>` 与 `word.css` 预览链接），WordHost 不引用 HtmlHost。副本写在源 HTML 同一目录（`<名字>.pandoc.html`，同一份源产出固定，名字不带进程号），pandoc 的工作目录就取该目录，`media/` 相对路径才解析得开；副本由调用方在用完后删。


调用职责见 `WordHost/HtmlToDocx.fsi` 中 `convert` 的 `///` 注释；`Pandoc.TemplatePath` 无条件指向冻结模板，并固定为 `--reference-doc` 参数。


**reference.docx 的构成**：由独立方案 `PandocZhDocxTemplate` 生成并冻结，WordHost 无条件使用 `PandocZhDocxTemplate/output/reference-zh.docx`，不在工作目录留副本、不做校验。其余 styleId 连同 theme、docProps、footnotes 都在；numbering 继承不到，改模板 numbering 对产物无效。


## 0.1 已固化的工具

入口、用途与调用见 `WordHost/Html.fsi` 的 `///` 注释。

冻结模板的版式清单见 `WordHost/Html.fsi` 的 `HtmlToDocx` 注释；生成代码与基线在 `C:\Application Data\GitHub\xp44mm\PandocZhDocxTemplate`。


**一个必须处理的连带效应**：`Normal` 一旦有 `firstLineChars=200`，所有没显式设 `ind` 的段落样式都会跟着缩，而且按各自字号放大——28 pt 的 Title 会缩 56 pt、14 pt 的 Subtitle 缩 28 pt、列表项首行也缩。正文三件套之外的段落样式缩进统一清零，新增样式自动覆盖。

**已知差异**（不是 bug，改之前先想清楚代价）：

1. **图片按 72 dpi 折算**：pandoc 对没有物理尺寸信息的 PNG 按 72 dpi 算宽，同样一张图比浏览器里大约 1.33 倍，宽过正文会被压回正文宽。`--dpi` 实测不改变这一行为。
2. **嵌套表格**：pandoc 的 HTML reader 会摊平嵌套表；清洗侧也不保证保留 `colspan/rowspan` 之外的表内结构。原文档有嵌套表时，直出后要在 Word 里复核。
3. **目录**：HTML 里的 `〔目录〕` 占位段会变成普通段落，直出后要在 Word 里「引用 → 目录」重建（标题带 `outlineLvl`，重建后页码自动算）。
4. **`<title>` 会被当成文档标题**：转换前先复制一份去掉 `<title>` 的临时 HTML，`v_plus.html` 本体不动，因此不会多出一个与 h1 重复的 Title 段。
5. **换 pandoc 版本不换样式基线**：模板已冻结，pandoc 升级只改转换行为，不改 `reference.docx`。要更新中文版式，去 `PandocZhDocxTemplate` 改生成代码、跑 `fetch-base` + `build`，更新 `PandocZhDocxTemplate/output/reference-zh.docx` 即可；`PandocZhDocxTemplate info` 可查看路径、SHA 与版式常量，xUnitHost 不需要新增模板文件、也不做校验。
6. 两条路线可以并存对照：`-pandoc` 后缀不与原始 `.docx` 抢名字，旧文件仍在。

## 1. 本次实跑

| 项 | 内容 |
|---|---|
| 输入 | 无格式 HTML → 用户用 Word 手工「另存为 .docx」 |
| 样本 | 湖北群有-赛科化工 SCR 技术方案（143 正文段 / 65 标题段 / 10 表 555 单元格段） |
| 症状 | 白底白字，几乎全篇不可见 |
| 产物 | 56,096 B → 42,580 B，白底黑字、表头浅灰、细黑框 |
| 用时主体 | 定位问题 + XML 普查；清洗本身几秒 |

**结论**：这条路的难点不在"转"，在"转完的 XML 里塞进了什么"。另存是一次黑箱，交付前必须开箱验数（§3）。

## 2. 三道防线（按可靠性排序）

| # | 做法 | 效果 | 代价 |
|---|---|---|---|
| A | 另存前生成一份**不带 head 引用**的副本，拿它去另存 | CSS 完全影响不到交付物，最彻底 | 那份副本无预览样式，人看不清版式；另存动作得在副本上做 |
| B | `word.css` 现为深色（配暗色编辑器）：直出路线下 CSS 不参与转换，深色只是预览 | 直出安全；仅旧路线「打开 HTML → 另存」会把深底浅字固化进 docx | 旧路线需临时换浅色或走 A |
| C | 事后清洗 `word/document.xml` | 兜底，能救回任何来源的脏 docx | 需要一套 XML 手段（§4、§5） |

**旧路线推荐 A+C**：A 让 CSS 不进来（`word.css` 已是深色，B 不再兜得住），C 事后能救。**直出路线**下 A/B 都不必做，见下段。

**走 §0.2 直出路线时**：A 与 B 都不再需要（CSS 根本不参与转换，`word.css` 只写给浏览器看）；C 退化成「接手别人文件时的急救」。别把 A/B 当成直出路线的必做项，那是在为不存在的问题付代价。

## 3. 旧「另存」路线人工复核项（代码已不提供自动清洗）

本节保留为历史复核清单；自动清洗代码已删除，直出路线不需要这些手工步骤。全部在 `word/document.xml`（样式定义在 `word/styles.xml`，页面底色开关在 `word/settings.xml`）。

| # | 查什么 | XML 位置 | 本次实测 | 漏掉的后果 |
|---|---|---|---|---|
| 1 | 正文字色 | `<w:rPr><w:color w:val="FFFFFF"/></w:rPr>` | 2779 处 | 白字不可见 |
| 2 | **段落标记**字色 | `<w:pPr><w:rPr><w:color .../></w:rPr></w:pPr>` | 748 处 | 正文看着清楚了，但在段末回车处接着打字仍是白字——最容易漏的一项 |
| 3 | 页面底色 | `<w:background w:color="000000"/>` + `settings.xml` 的 `<w:displayBackgroundShape/>` | 各 1 处 | 白字清除后仍是黑页 |
| 4 | 表格边框 | `<w:tcBorders>` / `<w:tblBorders>` 里的 `w:color` `w:sz` | 2220 条 `#555555` / `sz=6` | 交付物满篇灰框，打印发虚 |
| 5 | 段落间距 | 表格内段落的 `<w:spacing w:before="120" w:after="120"/>` | 555 处 | 每格上下各多 6pt，32 行设备清单白多出约半页 |

**统计口径**：一条命令看清现状，别靠肉眼看 Word。

```python
import zipfile, re, collections
p = r'<目标>.docx'
z = zipfile.ZipFile(p)
d = z.read('word/document.xml').decode('utf8')
s = z.read('word/styles.xml').decode('utf8')
print('字色', collections.Counter(re.findall(r'<w:color w:val="(\w{6})"', d)).most_common(6))
print('底纹', d.count('<w:shd'), 'fill', re.findall(r'w:fill="(\w{6})"', d)[:5])
print('页面底色', re.findall(r'<w:background[^>]*/>', d))
print('段距形态', collections.Counter(re.findall(r'<w:spacing[^/]*/>', d)).most_common(4))
print('pStyle 分布', collections.Counter(re.findall(r'<w:pStyle w:val="([^"]+)"', d)).most_common(6))
print('样式里的颜色', collections.Counter(re.findall(r'<w:color[^/]*/>', s)).most_common(4))
```

## 4. 清洗路线：改 zip，不走 COM / 编辑器 API

**为什么不用 API**：逐 run 设 `font.color.rgb = None` 实测 **1.1 s/run**——一次调用跨进程过一次宿主，近 2800 个 run 要 50 分钟……不是慢，是不可行。

**批处理接口例外**：`doc_find_and_set`（`action="update_property"`、`match={"color":"FFFFFF"}`、`property={"clear_properties":["color"]}`）一次吃全部匹配，**1 秒级**清完全文 run 色。语义对路、够快，优先用它；但它只认"库里有接口"的属性，段落标记色、`w:background`、边框颜色都没有对应接口，只能回 XML 层。

**推荐分工**：内容级、有接口的（run 字色、单元格底纹）走批处理接口；结构级、无接口的（段落标记色、页面底色、边框、内联段落残渣）走 zip 层。本次就是这样分工的。

**推荐手法**：zip 内存改写 + 原子替换。

```python
import zipfile, os
p = r'<目标>.docx'; tmp = p + '.tmp'
zin = zipfile.ZipFile(p); zout = zipfile.ZipFile(tmp, 'w')
for it in zin.infolist():
    data = zin.read(it.filename)
    if it.filename == 'word/document.xml':
        s = data.decode('utf8')
        s = s.replace('<w:color w:val="FFFFFF"/>', '')
        data = s.encode('utf8')
    zout.writestr(it, data)          # 连 ZipInfo 一起搬，别重建
zin.close(); zout.close()
os.replace(tmp, p)                   # 同盘 rename，原子
```

**坑位**：

- **改前必须让文件不被占用**。Word 开着、或编辑器池里还有该 `file_id`，写回去就是 `PermissionError` 或静默残留。检查编辑器池：`McpClient().call('get_pool_status')['open_editors']`；先 `doc.close()` 再动手。
- **先备份**到 `%TEMP%`，命名带阶段（如 `方案180℃11.30.表头前备份.docx`）。这条流程会连续改好几轮，每轮一个备份，回退才有依据。
- **`writestr(it, data)` 传原 `ZipInfo`**，别重新构造：否则压缩方式、时间戳全变，diff 看不出真实改动。
- **改完用 Word 或编辑器重开一次 `save()`**：让宿主重建内部索引、清掉脏区，也顺便验证文件真能被打开。只改 zip 不重开，文件通常没问题，但"能打开"这件事必须被证实，不能推断。
- **zip 里的 XML 不要加 BOM**。UTF-8 BOM + CRLF 只适用于 `.md` / `.css` / `.js` 这类给人看的文本文件。
- 全部改完跑 `zipfile.ZipFile(p).testzip()`，返回 `None` 才算结构完好。

## 5. 逐项处理手法

### 5.1 清字色：两级都要清

```python
s = s.replace('<w:color w:val="FFFFFF"/>', '')   # 同时命中 rPr 与 pPr/rPr
```

只清 `rPr` 不清 `pPr/rPr`，是本流程最常见的返工点（§3 第 2 项）。清完 `document.xml` 里 `w:color` 计数应为 0 或只剩边框用的黑色。

### 5.2 删页面底色

```python
s = re.sub(r'<w:background[^>]*/>', '', s, count=1)
```

`settings.xml` 的 `<w:displayBackgroundShape/>` 一并删；留着它，某些 Word 版本仍会画出底色。

### 5.3 边框改标准细线

Word 默认表格线是 `single` / `#000000` / `sz=4`（0.5 pt）。HTML 的 `1px` 固化成 `#555555` / `sz=6`（0.75 pt），直接替换：

```python
s = s.replace('w:val="single" w:color="555555" w:sz="6"',
              'w:val="single" w:color="000000" w:sz="4"')
```

顺带解决了"打印发虚"：0.75 pt 灰线在激光打印机上会断点。

### 5.4 表头底纹

`word.css` 的 `th{background:#f2f2f2}` 会被固化成单元格 `w:shd w:fill`，但也有版本不认 CSS 的 `th` 底色（本次就没带进来）。稳妥做法是显式给每个表首行设一遍：编辑器 `cell.shading = "F2F2F2"`，或直接往首行 `tcPr` 里加 `<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>`。

`F2F2F2` 与 Word「表格样式 → 浅色网格」的表头一致，不比手点出来的难看。

### 5.5 `Normal (Web)` 的坑：styleId 是随机十六进制

Word 从 HTML 另存时，正文段落挂的样式叫 `Normal (Web)`（中文界面显示"正文(网站)"），但它的 `w:styleId` **不是**可猜的名字，本次是 `a9`，别的文档可能是 `a5`/`a1`。必须按 `w:name` 反查：

```python
sid = re.search(r'<w:style [^>]*w:styleId="([^"]+)"[^>]*>\s*<w:name w:val="Normal \(Web\)"', s).group(1)
```

硬编码 id 的脚本换一份文档就空跑，而且不报错——最难发现的那类失败。

**更要命的是 id 会变**：编辑器每 `save()` 一次就重排 `styles.xml` 的 `styleId`，实测同一份文档连续三轮是 `a9` → `00001b` → `000003`。上一轮查到的 id 下一轮必然失效，替换计数为 0、无异常。所以**每次动 XML 前现查一次**，不要跨轮复用 id。

改法是"降级为直接格式，再删样式定义"：

1. 把 `document.xml` 里 `<w:pStyle w:val="a9"/>` 换成该样式携带的段落属性（本次只有 `<w:spacing w:after="120"/><w:ind w:firstLine="480"/>`，即段后 6pt、首行缩进 2 字符）。
2. 删掉 `styles.xml` 里 `a9` 的整段定义。

结果：正文段落不再挂任何自定义样式，视觉零变化，样式窗格干净。

### 5.6 表格内段落：清 `spacing` / `ind` / `pStyle`

只清 `tbl` 块内的，别误伤正文。按 `<w:tbl>.*?</w:tbl>` 分段处理：

```python
for m in re.finditer(r'<w:tbl>.*?</w:tbl>', s, re.S):
    blk = m.group(0).replace('<w:spacing w:before="120" w:after="120"/>', '')
```

依据是 §6 的规范：单元格段落是内联型节点，不该带段落特有的格式。清完单元格留白只剩 Word 自带的 `cell margin`，表格更紧凑。

## 6. 内联型段落与写作侧三条规矩

> 本节原文是 `word写作规范.md`，已并入并删除原文件。

### 6.1 什么是内联型段落

内联型段落实际是一个**内联节点**，Word 把它包装成一个段落。符合条件的有：

- 表格单元格里的段落
- 页眉、页脚
- 脚注、尾注
- 目录域的结果（TOC 条目）
- 文本框内的段落

既然后面是内联节点，它就**不该有首行缩进这种段落特有的格式**——缩进、段前段后、对齐、分页控制，在内联语境里没有落点。

### 6.2 三条规矩

| # | 规矩 | 为什么 |
|---|---|---|
| 1 | 内联型段落不套段落特有格式 | 内联节点没有"行"的概念，套上去只会变成固化残渣，HTML ↔ Word 往返一次就多一份 |
| 2 | 内联型段落的缩进、特殊格式一律无 | 同上。缩进只能靠外层容器（`td` 的 `padding`、文档的 `sectPr`）表达 |
| 3 | 谨慎使用 HTML 不兼容的格式 | 文本框、艺术字、分栏、真目录、`framePr`、`snapToGrid`——转 HTML 会丢，转回来补不出，只能人工重做 |

### 6.3 本次实测

| 检查项 | 结果 |
|---|---|
| 表格内段落（555 个）`w:ind` | 0 ✓（HTML 没给缩进） |
| 表格内段落 `w:spacing` | **555 个全带 6pt/6pt** ✗ → 已清 0 |
| 表格内段落 `w:pStyle` | 0 ✓ |
| 正文段落（143 个）首行缩进 2 字符 + 段后 6pt | 有（正文段落允许） |
| 标题段落 `w:pStyle` | heading 1–4 共 65 段 ✓ |
| `w:divId`（Word-HTML 残留） | 0 ✓ |
| 文本框 / `txbxContent` / `framePr` | 0 ✓ |
| 页眉页脚引用 | 0 ✓ |
| 脚注/尾注 | 只有 separator 容器，正文引用 0 ✓ |

那 555 处 6pt 来自 HTML 的 `p{margin:0 0 .5em}` 与 `td{padding:4px 8px}` 被 Word 固化——正是规矩 1 和规矩 3 描述的情形。

### 6.4 一条反面警告：别把缩进加到正文样式上

清掉 `Normal (Web)` 之后，很容易顺手把"首行缩进 2 字符"写进「正文」（`Normal`）样式定义，图省事。**不行**：表格内段落没有 `w:pStyle`，会继承「正文」，一改就整张表全缩进。

缩进只能作为**正文段落的直接格式**存在（本次就是 `<w:ind w:firstLine="480"/>` 逐段挂着）。同理，段前段后也不能上移到 `Normal`。

## 7. 不能动的

清洗只处理"颜色 / 底纹 / 边框 / 内联段落残渣"，以下必须原样保留：

- 标题层级与字号（本次 heading 1–4 = 18/16/14/12 pt 黑体加粗，h1 居中）
- 正文 12 pt 宋体、行距、首行缩进、段后 6pt
- 表格列宽、行数、合并单元格
- A4 页面尺寸与页边距（`sectPr`）
- 全部文字内容、图片、对象
- 块数与结构（本次 218 个块 / 10 张表，改前改后必须相等）

**改前改后各数一次块数、表数、字号分布**。数字对不上就回退，别在脏文件上继续改。

## 8. 校验清单

| # | 项 | 合格值 |
|---|---|---|
| 1 | `zipfile.testzip()` | `None` |
| 2 | `word/document.xml` 中 `w:color` | 仅剩边框用的 `000000`，无 `FFFFFF` |
| 3 | `<w:background>` | 不存在 |
| 4 | `<w:shd w:fill="F2F2F2">` | 等于表头单元格数（本次 44） |
| 5 | 表格内段落 `spacing` / `ind` / `pStyle` | 全 0 |
| 6 | 块数 / 表数 / 标题 pStyle 分布 | 与改前一致 |
| 7 | 字号分布 | 与改前一致 |
| 8 | 用 Word 打开 | 能开、白底黑字、能编辑、段末续打字是黑字 |
| 9 | 文件大小 | 记录在案（本次 56,096 → 42,580 B） |

第 8 项不能省。XML 全对但 Word 打不开的情况，靠前七项查不出来。

## 9. 故障对照

| 现象 | 原因 | 处理 |
|---|---|---|
| 表格每格上下空隙大 | 单元格段落带 `spacing` 6pt/6pt | §5.6 |
| 脚本跑完没变化也不报错 | 硬编码了 `Normal (Web)` 的 styleId | §5.5 按 `w:name` 反查 |
| 上一轮该中的替换这轮 0 命中 | `save()` 重排了 styleId | §5.5 每次现查，不跨轮复用 |
| 表格整列缩进 | 把首行缩进加进了「正文」样式 | §6.4 撤掉，改为逐段直接格式 |
| `PermissionError` / 写不进去 | Word 开着或编辑器池仍持有该文件 | 关文档、查 `get_pool_status`、重试 |
| 改完 Word 打开报"内容有问题" | XML 不良构，或 `writestr` 丢了 `ZipInfo` | 回退备份，按 §4 重做 |
| 样式窗格还显示"正文(网站)" | 只换了 `pStyle` 没删样式定义 | §5.5 第 2 步 |
