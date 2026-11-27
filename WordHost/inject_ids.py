#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""给 pandoc 输出的 HTML 补稳定块级 id。

规则见 WordHost/word转换成无格式html.md：
  - 只补缺 id 的块，已有 id 原样保留，可反复执行、可续号；
  - id 与内容无关，只做定位锚点；
  - 同一前缀按文档顺序编号，序号位数默认 3（h-001、p-012、tbl-002）；
  - 默认在 head 写入 html/word.css、html/word.js 的引用（幂等；--no-tools 关闭）。

用法：
  python inject_ids.py v_plus.html            # 原地改写，含 head 工具引用
  python inject_ids.py v_plus.html -o out.html
  python inject_ids.py v_plus.html --no-tools --no-li --width 4
"""

import argparse
import re

PREFIX = {
    "h1": "h", "h2": "h", "h3": "h", "h4": "h", "h5": "h", "h6": "h",
    "p": "p", "ul": "ul", "ol": "ol", "li": "li",
    "table": "tbl", "blockquote": "bq", "pre": "pre", "figure": "fig",
}

TAG_RE = re.compile(r"<(?P<tag>%s)(?P<attr>\s[^<>]*)?>" % "|".join(PREFIX), re.I)
ID_RE = re.compile(r"\bid\s*=", re.I)
NUM_RE = re.compile(r'\bid="([a-z]+)-(\d+)"')
HEAD_RE = re.compile(r"</head\s*>", re.I)

# 生成时默认带上的浏览器端工具引用；只进 head，不进正文。
TOOL_LINKS = (
    (
        "xUnitHost/html/word.css",
        '<link rel="stylesheet" href="file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.css" />',
    ),
    (
        "xUnitHost/html/word.js",
        '<script src="file:///C:/Application%20Data/GitHub/xp44mm/xUnitHost/html/word.js" defer="defer"></script>',
    ),
)


def add_head_tools(src: str) -> tuple:
    """幂等地把预览 CSS / 定位 JS 引用写进 head。返回（文本，新增条数）。"""
    lines = [tag for token, tag in TOOL_LINKS if token not in src]
    if not lines:
        return src, 0
    nl = "\r\n" if "\r\n" in src else "\n"
    ins = nl.join(lines) + nl
    out, n = HEAD_RE.subn(lambda m: ins + m.group(0), src, count=1)
    return (out, len(lines)) if n else (src, 0)


def main() -> int:
    ap = argparse.ArgumentParser(description="给 HTML 块级元素补稳定 id")
    ap.add_argument("html")
    ap.add_argument("-o", "--output", help="输出路径，默认原地改写")
    ap.add_argument("--no-li", action="store_true", help="跳过 li")
    ap.add_argument("--width", type=int, default=3, help="序号位数，默认 3")
    ap.add_argument("--no-tools", action="store_true", help="不在 head 注入 html/word.css 与 html/word.js 引用")
    args = ap.parse_args()

    # newline="" 保留原换行，避免整文件行尾被重写
    with open(args.html, encoding="utf-8", newline="") as f:
        src = f.read()

    # 先扫已有 id 的最大序号，续号不撞车
    seq = {}
    for m in NUM_RE.finditer(src):
        seq[m.group(1)] = max(seq.get(m.group(1), 0), int(m.group(2)))

    added = 0

    def repl(m):
        nonlocal added
        tag, attr = m.group("tag").lower(), m.group("attr") or ""
        if ID_RE.search(attr) or (args.no_li and tag == "li"):
            return m.group(0)
        base = PREFIX[tag]
        seq[base] = seq.get(base, 0) + 1
        added += 1
        return '<%s id="%s-%0*d"%s>' % (tag, base, args.width, seq[base], attr)

    out = TAG_RE.sub(repl, src)
    tools_added = 0
    if not args.no_tools:
        out, tools_added = add_head_tools(out)

    dst = args.output or args.html
    with open(dst, "w", encoding="utf-8", newline="") as f:
        f.write(out)
    print("%s -> %s, 新增 %d 个 id, head 工具引用 %d 条" % (args.html, dst, added, tools_added))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
