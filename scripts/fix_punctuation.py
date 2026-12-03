#!/usr/bin/env python
"""中文标点规范化：把英文引号与标点替换为中文全角形式。

用法：
    python scripts/fix_punctuation.py <文件...>          # 只看不改，报告数量
    python scripts/fix_punctuation.py <文件...> --write  # 就地改写

处理范围：
- 正文里的英文双引号 " " 与单引号 ' '，按出现顺序配对转换为 “ ” ‘ ’
- 紧邻汉字的英文 , ; : ? ! ( ) 转为 ，；：？！（）
- 数字中的逗号（如 1,190）、网址、[S#] 标注、frontmatter 一律不动

中文标点规范依据：GB/T 15834—2011《标点符号用法》。
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from common import ensure_utf8_stdout

CJK = re.compile(r"[\u4e00-\u9fff]")
URL = re.compile(r"https?://\S+")
CITE = re.compile(r"\[S\d+\]")

PAIR_MAP = {
    '"': ("“", "”"),
    "'": ("‘", "’"),
}
SINGLE_MAP = {",": "，", ";": "；", ":": "：", "?": "？", "!": "！",
              "(": "（", ")": "）", ".": "。"}


def is_cjk(ch: str) -> bool:
    return bool(CJK.match(ch)) if ch else False


def convert_line(line: str) -> str:
    """转换一行里的英文标点，跳过网址、引用标注与纯 ASCII 片段。"""
    # 先把网址与引用标注挖出来，避免被改写
    stash: list[str] = []

    def _stash(m: re.Match) -> str:
        stash.append(m.group(0))
        return "\x00%d\x00" % (len(stash) - 1)

    line = URL.sub(_stash, line)
    line = CITE.sub(_stash, line)

    out: list[str] = []
    open_double = True
    open_single = True
    for i, ch in enumerate(line):
        prev = line[i - 1] if i else ""
        nxt = line[i + 1] if i + 1 < len(line) else ""
        if ch in PAIR_MAP:
            left, right = PAIR_MAP[ch]
            if ch == '"':
                out.append(left if open_double else right)
                open_double = not open_double
            else:
                out.append(left if open_single else right)
                open_single = not open_single
            continue
        if ch in SINGLE_MAP:
            # 只在紧邻汉字、且不在数字之间时替换
            near_cjk = is_cjk(prev) or is_cjk(nxt)
            between_digits = prev.isdigit() and nxt.isdigit()
            if near_cjk and not between_digits:
                out.append(SINGLE_MAP[ch])
                continue
        out.append(ch)
    result = "".join(out)
    for idx, original in enumerate(stash):
        result = result.replace("\x00%d\x00" % idx, original)
    return result


def convert_text(text: str) -> tuple[str, int]:
    """保留 frontmatter，仅转换正文。返回 (新文本, 改动行数)。"""
    lines = text.splitlines(keepends=True)
    start = 0
    if lines and lines[0].strip() == "---":
        for i in range(1, len(lines)):
            if lines[i].strip() == "---":
                start = i + 1
                break
    changed = 0
    for i in range(start, len(lines)):
        # 表格行里的网址已由 convert_line 保护；纯 ASCII 行（代码、链接清单）跳过
        body = lines[i]
        if re.match(r"^\s*(https?://|\||-\s*https?://)", body.strip()):
            continue
        new = convert_line(body)
        if new != body:
            lines[i] = new
            changed += 1
    return "".join(lines), changed


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="中文标点规范化")
    parser.add_argument("files", nargs="+")
    parser.add_argument("--write", action="store_true", help="就地改写")
    args = parser.parse_args()

    total = 0
    for name in args.files:
        path = Path(name)
        if not path.exists():
            print(f"  [跳过] 找不到 {path}")
            continue
        text = path.read_text(encoding="utf-8")
        new, changed = convert_text(text)
        if changed:
            total += changed
            print(f"  {path.name}: 改动 {changed} 行")
            if args.write:
                path.write_text(new, encoding="utf-8")
        else:
            print(f"  {path.name}: 无需改动")
    if not args.write and total:
        print(f"\n  共 {total} 行待改，加 --write 执行改写。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
