#!/usr/bin/env python
"""语料搭配覆盖率检查：判断句子"像不像"范文的说话方式。

思路：范文里的双字搭配（bigram）集合就是这套公文的"常用搭配库"。
公文句子的搭配大多能命中这个库，口语句子会大量出现库外搭配。

用法：
    # 1. 先从 templates/ 建库（本地，不入库）
    python scripts/style_guard.py build
    # 2. 再检查稿子
    python scripts/style_guard.py check tasks/.../04-定稿.md
    # 3. 只看覆盖率最低的 N 句
    python scripts/style_guard.py check 04-定稿.md --top 10

判定：覆盖率 = 句子双字组中命中库的比例。低于阈值且长度适中的句子列为"可疑"。
实测标定（30 篇留一法）：文档平均 63.0%（最低 43.5%，最高 72.1%）；句子级中位 63.2%，P05 35.5%。
本工具只做提示，不做否决——覆盖率受主题影响，专业领域稿可能整体偏低。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

from common import ROOT, ensure_utf8_stdout

WHITELIST = ROOT / "corpus" / "whitelist.json"
SENTENCE = re.compile(r"[^。！？；\n]+[。！？；]")
CJK = re.compile(r"[\u4e00-\u9fff]")


def read_text(path: Path) -> str:
    if path.suffix.lower() == ".docx":
        from docx import Document
        return "\n".join(p.text for p in Document(str(path)).paragraphs)
    return path.read_text(encoding="utf-8-sig", errors="ignore")


def bigrams(text: str) -> list[str]:
    chars = CJK.findall(text)
    return [chars[i] + chars[i + 1] for i in range(len(chars) - 1)]


def build(dir_path: Path) -> int:
    files = [p for p in dir_path.iterdir()
             if p.suffix.lower() in {".txt", ".docx"}]
    if not files:
        print(f"[错误] {dir_path} 里没有可读的 .txt / .docx")
        return 2
    from collections import Counter
    counter: Counter[str] = Counter()
    for path in files:
        try:
            counter.update(bigrams(read_text(path)))
        except Exception as exc:
            print(f"[跳过] {path.name}：{exc}")
    # 出现 2 次以上的搭配才算"常用"，滤掉偶然组合
    common = {g for g, n in counter.items() if n >= 2}
    WHITELIST.parent.mkdir(parents=True, exist_ok=True)
    WHITELIST.write_text(
        json.dumps({"source_files": len(files), "grams": sorted(common)},
                   ensure_ascii=False),
        encoding="utf-8")
    print(f"[完成] {len(files)} 篇，常用搭配 {len(common)} 条 -> {WHITELIST}")
    return 0


def check(draft: Path, threshold: float, top: int, min_len: int) -> int:
    if not WHITELIST.exists():
        print(f"[错误] 缺少搭配库 {WHITELIST}，先运行：python scripts/style_guard.py build")
        return 2
    lib = set(json.loads(WHITELIST.read_text(encoding="utf-8"))["grams"])
    text = draft.read_text(encoding="utf-8-sig")
    text = re.sub(r"\[S\d+\]", "", text)
    text = re.sub(r"^#+ .*$", "", text, flags=re.M)

    rows = []
    for sentence in SENTENCE.findall(text):
        sentence = sentence.strip()
        if len(CJK.findall(sentence)) < min_len:
            continue
        grams = bigrams(sentence)
        if not grams:
            continue
        hit = sum(1 for g in grams if g in lib)
        rows.append((hit / len(grams), sentence))

    if not rows:
        print("没有可检查的句子")
        return 0
    rows.sort(key=lambda x: x[0])
    avg = sum(r[0] for r in rows) / len(rows)
    print(f"\n搭配覆盖率检查：{draft.name}")
    print(f"  句子数 {len(rows)}，平均覆盖率 {avg * 100:.1f}%，阈值 {threshold * 100:.0f}%")
    low = [r for r in rows if r[0] < threshold]
    print(f"  低于阈值 {len(low)} 句")
    if avg < 0.50:
        print("  [提示] 全文平均覆盖率低于 50%，范文最低为 43.5%，整篇可能偏口语。")
    print()
    for rate, sentence in low[:top]:
        print(f"  [{rate * 100:5.1f}%] {sentence[:70]}")
    print("\n提示：覆盖率低不等于错，可能只是主题词不在范文里；"
          "重点看那些'读起来像聊天'的句子。")
    return 0


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="语料搭配覆盖率检查")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("build", help="从 templates/ 建搭配库")
    p.add_argument("--dir", default=str(ROOT / "templates"))

    p = sub.add_parser("check", help="检查稿子")
    p.add_argument("draft")
    p.add_argument("--threshold", type=float, default=0.35, help="句子覆盖率阈值，默认 0.35")
    p.add_argument("--top", type=int, default=15, help="最多列多少句")
    p.add_argument("--min-len", type=int, default=12, help="只检查不少于 N 个汉字的句子")

    args = parser.parse_args()
    if args.cmd == "build":
        return build(Path(args.dir))
    return check(Path(args.draft), args.threshold, args.top, args.min_len)


if __name__ == "__main__":
    sys.exit(main())
