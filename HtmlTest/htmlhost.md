# HtmlHost 的三个用途

[← HtmlTest 说明](README.md)　｜　代码：`HtmlHost/`　｜　双向流程：[docx-to-html.md](docx-to-html.md) / [html-to-docx.md](html-to-docx.md)

`HtmlHost` 只做一件事：把无格式 HTML 当 XML 读、改、写。落到业务上分三个用途，彼此不混：**改一份 HTML 成另一份**、**转 docx 前的预处理**、**外部 HTML 进来先清格式**。

## 五个模块与一个入口

| 模块 | 干什么 | 落盘 |
|---|---|---|
| `PlainHtmlDoc` | 读：`XDocument.Parse` + 探换行；写：UTF-8 BOM + 指定换行、不重排缩进 | **唯一写入口**，其他模块都不自己落盘 |
| `PlainHtmlClean` | 剥格式残渣：`style`/布局属性、`<style>`/`<colgroup>`/题头外壳、空 `span`、空段；`class` 保留；拆 `mark`/`div` 留字 | 交给 `PlainHtmlDoc` |
| `PlainHtmlIds` | 补块级 `id`（续号、已有不动）、head 写 `word.css` 预览引用、展开非 void 空元素 | 交给 `PlainHtmlDoc` |
| `HtmlCounts` | 只读结构计数：标题序列、段/列表/表/图/链接数、`id` 唯一性 | 不写 |
| `HtmlConversion` | 生成 pandoc 转换副本：剥 `<title>` 与 `word.css` 的 `<link>` | 写源 HTML 同目录（`<名字>.pandoc.html`） |

## 选路

| 用途 | 起点 | 出口 | 主入口 | 原文件 |
|---|---|---|---|---|
| [1. HTML 改成另一份 HTML](#1-html-改成另一份-html) | 已有 HTML | 新路径的 `.html` | `PlainHtmlDoc.load` → 改 DOM → `writeFile` | 不动 |
| [2. 转 docx 前的预处理](#2-转-docx-前的预处理) | 最终态 `v_plus.html` | 同目录临时副本 | `HtmlConversion.prepare` | 不动 |
| [3. 外部 HTML 清格式](#3-外部-html-清格式) | pandoc 从 docx 产的脏 HTML | 同一路径原地变干净 | `PlainHtmlClean.clean` → `PlainHtmlIds.inject` → `writeFile` | 就地覆盖 |

---

## 1. HTML 改成另一份 HTML

场景：拿一份 `v_plus.html` 改内容或改结构，产出另一份，原文件留着当对照。读写都走 `PlainHtmlDoc`，一次 `writeFile` 写到新路径即可——**这就是「另一个 HTML」的实现方式，不需要复制文件再改**。

### 步骤

| 步 | 动作 | 调用 |
|---|---|---|
| 1 | 定输入/输出两个路径；输入先入 git 或有备份 | — |
| 2 | 读成 DOM 与换行风格 | `PlainHtmlDoc.load input` → `(doc, newline)` |
| 3 | 按 `id` 或 `LocalName` 定位要改的块，增删改节点 | `doc.Descendants()` + `XElement` 操作 |
| 4 | 可选：再洗一遍残渣（改完可能带进新属性） | `PlainHtmlClean.clean doc` |
| 5 | 可选：补 `id`/补 head 预览引用（幂等，重复跑不动） | `PlainHtmlIds.inject PlainHtmlIds.defaults newline doc` |
| 6 | 写到输出路径 | `PlainHtmlDoc.writeFile newline output doc` |
| 7 | 数字验收，不靠肉眼 | `HtmlCounts.counts output` |

```fsharp
open System.Xml.Linq
open HtmlHost

let input  = @"%TEMP%\wordhtml\投标\v_plus.html"
let output = @"%TEMP%\wordhtml\投标\v_plus.edited.html"

let doc, newline = PlainHtmlDoc.load input

// 按注入的 id 找块；元素按 LocalName 找，id 属性走无命名空间的 XName
let byId id =
    doc.Descendants()
    |> Seq.tryFind (fun e ->
        match e.Attribute(XName.Get "id") with
        | Some a -> a.Value = id
        | None -> false)

match byId "p-012" with
| Some p ->
    p.RemoveNodes()
    p.Add(XText "改后的正文")
| None -> failwith "没找到 p-012"

let clean = PlainHtmlClean.clean doc
let ids = PlainHtmlIds.inject PlainHtmlIds.defaults newline doc
PlainHtmlDoc.writeFile newline output doc

let c = HtmlCounts.counts output
if not c.DuplicateIds.IsEmpty then failwithf "id 冲突：%A" c.DuplicateIds
```

只要补 `id` 而不改内容时，有文件版单入口：`PlainHtmlIds.injectFile PlainHtmlIds.defaults input (Some output)`，返回 `(路径, Stats)`；给 `None` 才是原地改。

### 注意

- **命名空间**：pandoc 输出带 XHTML 默认命名空间，元素必须按 `LocalName` 匹配，不能拿字符串裸拼标签；`id` 属性用 `XName.Get "id"`（无命名空间）。
- **换行与 BOM**：`newline` 从 `load` 里来，别自己写 `"\r\n"`；写回固定 UTF-8 BOM，绕过 `writeFile` 手写文件会让整文件 diff 飘。
- **改文本用 `XText`**，别塞 HTML 字符串——那是给 `XElement.Parse` 的活。
- `HtmlCounts` 是只读的，改完拿 `Headings` 序列 + `DuplicateIds` 对照，比肉眼看省事。

---

## 2. 转 docx 前的预处理

场景：`v_plus.html` 已是最终态，要交给 pandoc 出 docx。不能直接把本体丢给 pandoc：`<title>` 会被当成文档标题多出一段 Title，`<link rel=stylesheet href=...word.css>` 是给浏览器看的预览样式、不该进 docx。所以先复制一份剥掉这两样的临时副本，pandoc 只吃副本。

### 步骤

| 步 | 动作 | 调用 |
|---|---|---|
| 1 | 确认本体已清洗 + 已注 `id`（本用途不再洗） | 见[用途 3](#3-外部-html-清格式) |
| 2 | 生成转换副本：剥 `<title>`、剥 `word.css` 的 `<link>` | `HtmlConversion.prepare htmlPath` → 副本路径 |
| 3 | 验副本：标题序列与本体一致、无预览链接、`id` 不重复 | `HtmlCounts.counts copy` |
| 4 | pandoc 以副本为输入出 docx；工作目录 = 副本所在目录（与源 HTML 同一个目录，`media/` 相对路径靠 cwd 解析） | `Pandoc.fromHtmlToDocx`，参数见 `WordHost/Pandoc.fsi` |
| 5 | 删副本（`prepare` 按 `<源名字>.pandoc.html` 落在源 HTML 同目录；名字固定，因为同一份源剥出来字节一样，换进程也不变） | `File.Delete copy` |

```fsharp
open System.IO
open HtmlHost

let html = @"%TEMP%\wordhtml\投标\v_plus.html"
let copy = HtmlConversion.prepare html

try
    // 副本已无 <title> 与 word.css 的 <link>
    let c = HtmlCounts.counts copy

    if not c.DuplicateIds.IsEmpty then
        failwithf "id 冲突：%A" c.DuplicateIds

    // pandoc 出 docx 的完整参数（冻结 reference.docx、表格归一）见 WordHost.Html.fsi
    // 命令行等价的形状：
    //   pandoc "<copy>" -f html -t docx --reference-doc="<reference.docx>" -o "out.docx"
    ()
finally
    File.Delete copy
```

### 注意

- **只动副本**：`prepare` 不碰本体，`v_plus.html` 里的 `word.css` 引用留着——浏览器还要用它看版式。
- **副本无 BOM**：`prepare` 用 `UTF8Encoding(false)` 写，pandoc 读它不需要 BOM；本体才是 BOM + CRLF。
- **`<title>` 是全量剥**：`Descendants()` 里所有 `title` 都删，内联 SVG 里的 `<title>` 也会被删（不影响 docx 正文，但别指望副本还带无障碍标签）。
- **预览链接按名字认**：`href` 含 `word.css` 才算，改成别的名字就漏剥。
- **本用途不洗残渣**：洗在用途 3；这里再洗一次会白读一遍文件，也可能把本体与副本的 `id` 对不上。

---

## 3. 外部 HTML 清格式

场景：HTML 来自外部（pandoc 从 docx 转出来的最典型），带一堆 `style=`、`<style>` 块、`<colgroup>`、`<font>`、题头外壳；`class` 标记保留。要把它压成「只有结构、没有 CSS」的无格式 HTML，并补上稳定 `id` 供后续按块指认。

**顺序固定：先洗、再注 id、最后只落一次盘。** 先注 id 再洗，会被删掉的节点白白占号、留空号。

### 步骤

| 步 | 动作 | 调用 |
|---|---|---|
| 1 | 读成 DOM 与换行风格 | `PlainHtmlDoc.load path` → `(doc, newline)` |
| 2 | 洗残渣，拿统计 | `PlainHtmlClean.clean doc` → `Stats`（`Total = 0` 即清零） |
| 3 | 补块级 `id` + head 写 `word.css` 引用 + 展开非 void 空元素 | `PlainHtmlIds.inject PlainHtmlIds.defaults newline doc` → `Stats` |
| 4 | 一次落盘，BOM + 原换行 | `PlainHtmlDoc.writeFile newline path doc` |
| 5 | 结构计数验收 | `HtmlCounts.counts path` |
| 6 | 幂等复跑验收：`Total = 0`、`AddedIds = 0`、`ExpandedEmpty = 0` | 重复 1–5 |

```fsharp
open HtmlHost

let path = @"%TEMP%\wordhtml\投标\v_plus.html"

let doc, newline = PlainHtmlDoc.load path
let clean = PlainHtmlClean.clean doc                                  // 先洗
let ids = PlainHtmlIds.inject PlainHtmlIds.defaults newline doc       // 再注
PlainHtmlDoc.writeFile newline path doc                               // 只落一次盘

printfn "残渣 %d，补 id %d，head 引用 %d，展开空元素 %d"
    clean.Total ids.AddedIds ids.AddedTools ids.ExpandedEmpty
```

只洗不注时用 `PlainHtmlClean.cleanFile path`；只注不洗时用 `PlainHtmlIds.injectFile PlainHtmlIds.defaults path None`。

### 注意

- **DOM 只解析一次**：清洗与注 `id` 共用同一个 `XDocument`，中间不落盘——落两次盘会白读一次文件，还可能被别的进程读到半成品。
- **空 `<tr></tr>` 必须留着**：带 `rowspan` 的表里它是 `vMerge` 续行，删了整表右移一格。
- **非 void 空元素要展开**：`<td />`、`<script />` 这类在 `text/html` 下会吞掉后续正文，`inject` 会把它们写成开闭两段，`Stats.ExpandedEmpty` 记数，重跑应为 0。
- **已有 `id` 原样不动**：pandoc 会按标题文字派生 `id="总则"` 这种，`HtmlCounts.PandocIds` 单独计数；要统一重排得先确认正文没有交叉引用（TOC 锚点）。
- **良构是前提**：`PlainHtmlDoc.load` 用 `XDocument.Parse`，不良构直接抛 `XmlException`——修源，不做容错解析。
- **幂等**：洗与注都是幂等的，重跑零变化；有变化说明中间有人改过文件。

---

## 三个用途共用的硬规矩

- **读写只走 `PlainHtmlDoc`**：UTF-8 BOM + 原换行，别在别的层手写文件。
- **只认结构不认版式**：`<h2>` / `<table>` / `<a href>` 和 `class` 留，`style=` / `border` / `align` 删；判定线见 [docx-to-html.md](docx-to-html.md)。
- **`id` 是坐标**：块级 `id` + 前 24 字摘录 = 对话里指认仓库外临时文件的方式；`word.css` 只影响浏览器渲染，永远不写回 Word。
- **`v_plus.html` 是唯一最终产物**：pandoc 原始输出不落盘，快照重跑当基线。

## Fact 覆盖

| 用途 | 覆盖的 Fact |
|---|---|
| 1 | `PlainHtmlIdsTest.无格式HTML当XML：补id与head引用且幂等`（含 `InjectTools=false` 只补 id） |
| 2 | `WordTest.HtmlToolTest` 往返 Fact：回程 docx 全包无 `word.css` 残留 |
| 3 | `PlainHtmlCleanTest.无格式HTML：洗残渣保留结构且幂等`、`…非void空元素展开成开闭两段` |

## 相关文档

- 契约与判定线：[docx-to-html.md](docx-to-html.md)（Word → 无格式 HTML）
- 反向直出：[html-to-docx.md](html-to-docx.md)（无格式 HTML → docx，pandoc 直出）
- 各函数的调用契约：`HtmlHost/*.fsi` 的 `///` 注释（本文件只讲流程，不复述签名）
