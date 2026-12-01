#!/usr/bin/env python
"""为一次写作任务创建独立工作区与任务卡。

用法：
    python scripts/new_task.py --title "科技赋能内部审计" --length 2000 --angle "从数据治理切入"
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

from common import ROOT, ensure_utf8_stdout, load_config

TEMPLATE = ROOT / "assets" / "task-template.md"
TASKS_DIR = ROOT / "tasks"


def make_slug(title: str) -> str:
    cleaned = re.sub(r"[\\/:*?\"<>|\s，。、；：（）【】《》“”‘’！？·—]+", "", title)
    return cleaned[:18] or "未命名任务"


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="创建调研信息写作任务工作区")
    parser.add_argument("--title", required=True, help="文章标题或选题")
    parser.add_argument("--length", type=int, help="目标字数")
    parser.add_argument("--angle", default="", help="写作角度或切入点")
    parser.add_argument("--date", default=None, help="日期 YYYY-MM-DD，默认为今天")
    parser.add_argument("--config")
    args = parser.parse_args()

    cfg = load_config(args.config)
    today = args.date or dt.date.today().isoformat()
    length = args.length or cfg["defaults"]["length"]
    slug = make_slug(args.title)

    base = TASKS_DIR / f"{today.replace('-', '')}-{slug}"
    target = base
    counter = 2
    while target.exists():
        target = base.with_name(f"{base.name}-{counter}")
        counter += 1

    target.mkdir(parents=True)
    content = TEMPLATE.read_text(encoding="utf-8")
    replacements = {
        "{{TITLE}}": args.title,
        "{{DATE}}": today,
        "{{LENGTH}}": str(length),
        "{{ANGLE}}": args.angle or "待定",
    }
    for key, value in replacements.items():
        content = content.replace(key, value)
    (target / "00-任务卡.md").write_text(content, encoding="utf-8")

    print(f"[完成] 任务工作区：{target}")
    print(f"  任务卡：{target / '00-任务卡.md'}")
    print("  下一步：检索素材，写入 01-素材清单.md（格式见 references/material-protocol.md）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
