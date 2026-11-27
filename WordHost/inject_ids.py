#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""给 pandoc 输出的 HTML 补稳定块级 id。

规则见 WordHost/word转换成无格式html.md：
  - 只补缺 id 的块，已有 id 原样保留，可反复执行、可续号；
  - id 与内容无关，只做定位锚点；
  - 同一前缀按文档顺序编号，序号位数默认 3（h-001、p-012、tbl-002）。

用法：
  python inject_ids.py v1.html            # 原地改写
  python inject_ids.py v1.html -o out.html
  python inject_ids.py v1.html --no-li --width 4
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


def main() -> int:
    ap = argparse.ArgumentParser(description="给 HTML 块级元素补稳定 id")
    ap.add_argument("html")
    ap.add_argument("-o", "--output", help="输出路径，默认原地改写")
    ap.add_argument("--no-li", action="store_true", help="跳过 li")
    ap.add_argument("--width", type=int, default=3, help="序号位数，默认 3")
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

    dst = args.output or args.html
    with open(dst, "w", encoding="utf-8", newline="") as f:
        f.write(out)
    print("%s -> %s, 新增 %d 个 id" % (args.html, dst, added))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
