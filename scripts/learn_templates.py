#!/usr/bin/env python
"""扫描 templates/ 下的范文，输出结构与用词统计，供撰写风格画像。

用法：
    python scripts/learn_templates.py
    python scripts/learn_templates.py --dir templates --out corpus/template-stats.md
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

from docx import Document

from common import ROOT, detect_level, ensure_utf8_stdout

SENTENCE = re.compile(r"[^。！？；\n]+[。！？；]?")
CJK_RUN = re.compile(r"[\u4e00-\u9fff]+")
PHRASES = ["一是", "二是", "三是", "四是", "应当", "建议", "需要", "有利于", "不利于",
           "存在", "表现为", "根源在于", "究其原因", "从实践看", "从审计情况看", "对此",
           "同时", "此外", "因此", "但是", "然而", "一方面", "另一方面", "上述"]


def read_docx(path: Path) -> list[str]:
    doc = Document(str(path))
    return [p.text.strip() for p in doc.paragraphs if p.text.strip()]


def read_text(path: Path) -> list[str]:
    lines = []
    for line in path.read_text(encoding="utf-8-sig", errors="ignore").splitlines():
        stripped = line.strip().lstrip("#").strip()
        if stripped and stripped not in {"---", "***"}:
            lines.append(stripped)
    return lines


def analyze(name: str, paragraphs: list[str]) -> dict:
    text = "".join(paragraphs)
    sentences = [s for s in SENTENCE.findall(text) if s.strip()]
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    levels = Counter()
    headings = []
    for p in paragraphs:
        level = detect_level(p)
        if level:
            levels[level] += 1
            if level == 1:
                headings.append(p)
    para_lens = [len(p) for p in paragraphs]
    return {
        "name": name,
        "chars": cjk,
        "paras": len(paragraphs),
        "sentences": len(sentences),
        "avg_sentence": round(sum(len(s) for s in sentences) / len(sentences), 1) if sentences else 0,
        "avg_para": round(sum(para_lens) / len(para_lens), 1) if para_lens else 0,
        "levels": levels,
        "heading1": headings,
        "title": paragraphs[0] if paragraphs else "",
        "first": paragraphs[1][:60] if len(paragraphs) > 1 else "",
        "last": paragraphs[-1][:60] if paragraphs else "",
        "text": text,
    }


def four_grams(text: str) -> Counter:
    grams: Counter[str] = Counter()
    for run in CJK_RUN.findall(text):
        for i in range(len(run) - 3):
            grams[run[i:i + 4]] += 1
    return grams


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="统计范文结构与用词")
    parser.add_argument("--dir", default=str(ROOT / "templates"))
    parser.add_argument("--out", default=str(ROOT / "corpus" / "template-stats.md"))
    args = parser.parse_args()

    folder = Path(args.dir)
    files = []
    if folder.exists():
        for suffix in ("*.docx", "*.md", "*.txt"):
            files.extend(sorted(folder.glob(suffix)))
    files = [f for f in files if not f.name.startswith("~$")]

    if not files:
        print(f"[提示] {folder} 下没有可学习的范文（支持 .docx/.md/.txt）。")
        print("  把范文放进该目录后重新运行；该目录不会上传 GitHub。")
        return 0

    reports = []
    all_grams: Counter = Counter()
    phrase_counter: Counter = Counter()
    for path in files:
        try:
            paragraphs = read_docx(path) if path.suffix.lower() == ".docx" else read_text(path)
        except Exception as exc:  # noqa: BLE001
            print(f"[跳过] {path.name}：{exc}")
            continue
        if not paragraphs:
            continue
        report = analyze(path.name, paragraphs)
        reports.append(report)
        all_grams.update(four_grams(report["text"]))
        for phrase in PHRASES:
            phrase_counter[phrase] += report["text"].count(phrase)

    if not reports:
        print("[提示] 范文均无法解析出文本，请检查文件是否损坏。")
        return 0

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        "# 范文统计（自动生成）",
        "",
        f"- 生成时间：{__import__('datetime').datetime.now():%Y-%m-%d %H:%M}",
        f"- 样本数：{len(reports)} 篇",
        f"- 目录：`{folder}`（不入库）",
        "",
        "## 一、逐篇结构",
        "",
        "| 文件 | 字数 | 段落 | 平均段长 | 平均句长 | 一级 | 二级 | 三级 | 标题 |",
        "|---|---|---|---|---|---|---|---|---|",
    ]
    for r in reports:
        lines.append(
            f"| {r['name']} | {r['chars']} | {r['paras']} | {r['avg_para']} | {r['avg_sentence']} "
            f"| {r['levels'].get(1, 0)} | {r['levels'].get(2, 0)} | {r['levels'].get(3, 0)} | {r['title'][:24]} |"
        )

    lines += ["", "## 二、层级标题样本", ""]
    for r in reports:
        if not r["heading1"]:
            continue
        lines.append(f"### {r['name']}")
        for h in r["heading1"][:8]:
            lines.append(f"- {h}")
        lines.append("")

    lines += ["## 三、开头与结尾样本", ""]
    for r in reports:
        lines.append(f"- **{r['name']}**")
        lines.append(f"  - 标题：{r['title'][:50]}")
        lines.append(f"  - 首段：{r['first']}")
        lines.append(f"  - 末段：{r['last']}")
    lines.append("")

    top_grams = [(g, n) for g, n in all_grams.most_common(40) if n >= 3][:20]
    lines += ["## 四、高频四字组合", "", "、".join(f"{g}({n})" for g, n in top_grams) or "（样本过少）", ""]

    lines += ["## 五、公文惯用语出现次数", ""]
    hits = [(p, n) for p, n in phrase_counter.most_common() if n]
    lines.append("、".join(f"{p}({n})" for p, n in hits) or "（未出现）")
    lines += [
        "",
        "## 六、给撰写者的提示",
        "",
        "1. 以上只是统计，真正动笔前请通读范文，提炼「标题怎么起、开头怎么切、问题怎么摆、建议怎么落」。",
        "2. 把提炼结果写入 `references/learned-style.md`（不入库），后续写作先读该文件。",
        "3. 不要照抄范文句子，学结构、学语气、学详略。",
        "",
    ]
    out.write_text("\n".join(lines), encoding="utf-8")

    print(f"[完成] 已分析 {len(reports)} 篇范文")
    for r in reports:
        print(f"  - {r['name']}：{r['chars']} 字，{r['paras']} 段，一级标题 {r['levels'].get(1, 0)} 个")
    print(f"  统计写入：{out}")
    print("  下一步：通读范文，写 references/learned-style.md")
    return 0


if __name__ == "__main__":
    sys.exit(main())
