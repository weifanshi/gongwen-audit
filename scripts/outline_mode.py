#!/usr/bin/env python
"""按用户提供的大纲建立写作任务：解析节点、生成提纲骨架与检索方向。

用法：
    python scripts/outline_mode.py --outline 大纲.md --length 2000
    python scripts/outline_mode.py --outline 大纲.md --title "自定义标题"
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

from common import ROOT, cn_number, ensure_utf8_stdout

HEAD = re.compile(r"^(#{1,5})\s+(.*)$")
BULLET = re.compile(r"^(?:[-*+]|\d+[.、)])\s+(.*)$")
NUMBERING = re.compile(
    r"^\s*(?:[一二三四五六七八九十百]+、|（[一二三四五六七八九十百]+）|\d+[.、)]|（\d+）)\s*"
)
PUNCT = re.compile(r"[\s，。、；：！？“”‘’（）《》〈〉\-—…·|]+", re.UNICODE)

LABELS = ("背景", "现状", "问题", "原因", "分析", "建议", "对策", "措施", "结论", "结语")


def clean_heading(text: str) -> str:
    return NUMBERING.sub("", text).strip()


def keyword(text: str) -> str:
    """从节点标题提炼一个检索用的核心词，去掉「背景：」这类标签。"""
    core = clean_heading(text)
    if "：" in core:
        head, tail = core.split("：", 1)
        if 1 <= len(head) <= 6 and head in LABELS:
            core = tail
    core = PUNCT.sub(" ", core).strip()
    return re.sub(r"\s+", " ", core)


def parse_outline(path: Path) -> tuple[str, list[dict]]:
    title = ""
    nodes: list[dict] = []
    counters = [0, 0, 0, 0, 0]
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.rstrip()
        if not line.strip():
            continue
        m = HEAD.match(line.strip())
        if m:
            level = len(m.group(1))
            text = clean_heading(m.group(2))
            if level == 1 and not title:
                title = text
                continue
            counters[level - 1] += 1
            for deeper in range(level, 5):
                counters[deeper] = 0
            node = {"level": max(1, level - 1), "text": text, "points": []}
            nodes.append(node)
            continue
        b = BULLET.match(line.strip())
        if b and nodes:
            point = clean_heading(b.group(1))
            if point:
                nodes[-1]["points"].append(point)
    # 大纲若没有 # 标题，用文件名兜底
    if not title:
        title = path.stem
    for node in nodes:
        if node["level"] > 4:
            node["level"] = 4
    return title, nodes


def make_slug(title: str) -> str:
    cleaned = re.sub(r"[\\/:*?\"<>|\s，。、；：（）【】《》“”‘’！？·—]+", "", title)
    return cleaned[:18] or "大纲任务"


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="按大纲建立写作任务")
    parser.add_argument("--outline", required=True, help="大纲文件（Markdown）")
    parser.add_argument("--title", help="文章标题，默认取大纲第一个一级标题")
    parser.add_argument("--length", type=int, default=2000, help="目标字数")
    parser.add_argument("--date", default=None)
    args = parser.parse_args()

    src = Path(args.outline).resolve()
    if not src.exists():
        print(f"[错误] 找不到大纲文件：{src}")
        return 2
    title, nodes = parse_outline(src)
    title = args.title or title
    if not nodes:
        print("[错误] 大纲里没有识别到任何标题节点。请用 # / ## / ### 表示层级。")
        return 2

    today = args.date or dt.date.today().isoformat()
    base = ROOT / "tasks" / f"{today.replace('-', '')}-{make_slug(title)}"
    target, n = base, 2
    while target.exists():
        target = base.with_name(f"{base.name}-{n}")
        n += 1
    target.mkdir(parents=True)

    # 原样保留大纲，作为比对基准
    (target / "00-大纲.md").write_text(src.read_text(encoding="utf-8-sig"), encoding="utf-8")

    # 任务卡
    card = ROOT / "assets" / "task-template.md"
    content = card.read_text(encoding="utf-8")
    content = (content.replace("{{TITLE}}", title)
                      .replace("{{DATE}}", today)
                      .replace("{{LENGTH}}", str(args.length))
                      .replace("{{ANGLE}}", f"按用户大纲成文（{src.name}）"))
    content = content.replace("- [ ] 3. 拟提纲", "- [ ] 3. 按大纲补全提纲")
    (target / "00-任务卡.md").write_text(content, encoding="utf-8")

    # 提纲骨架
    lines = [f"# 提纲（依据 {src.name}）", "", f"标题：{title}", ""]
    for node in nodes:
        prefix = "#" * (node["level"] + 1)
        lines.append(f"{prefix} {node['text']}")
        lines.append("")
        lines.append(f"- 检索方向：{keyword(node['text'])}（自行扩充 2—4 条检索式）")
        lines.append("- 拟用素材：待填")
        for point in node["points"]:
            lines.append(f"- 要点：{point}")
        lines.append("")
    (target / "02-提纲.md").write_text("\n".join(lines), encoding="utf-8")

    print(f"[完成] 任务工作区：{target}")
    print(f"  标题：{title}")
    counts = {}
    for node in nodes:
        counts[node["level"]] = counts.get(node["level"], 0) + 1
    print("  节点：" + "，".join(f"{k}级 {v} 个" for k, v in sorted(counts.items())))
    print(f"  大纲原文：{target / '00-大纲.md'}")
    print(f"  提纲骨架：{target / '02-提纲.md'}")
    print("\n节点与检索起点：")
    for i, node in enumerate(nodes, 1):
        print(f"  {i:>2}. [{node['level']}级] {node['text']}  →  {keyword(node['text'])}")
    print("\n下一步：按节点检索 2—4 条素材，写入 01-素材清单.md（拟用位置填节点序号或标题）。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
