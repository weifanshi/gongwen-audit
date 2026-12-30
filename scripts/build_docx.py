#!/usr/bin/env python
"""把 Markdown 稿转换成符合公文版式的 .docx。

用法：
    python scripts/build_docx.py tasks/xxx/04-定稿.md -o tasks/xxx/05-调研信息.docx
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from common import (
    STYLE_BODY,
    STYLE_EDITOR,
    STYLE_HEADING,
    STYLE_TITLE,
    ensure_utf8_stdout,
    heading_prefix,
    load_config,
    resolve_title_font,
    set_paragraph_layout,
    set_run_font,
    strip_heading_prefix,
)

FRONT_MATTER = re.compile(r"^---\s*\n(.*?)\n---\s*\n?", re.S)
CITE = re.compile(r"\s*\[S\d+(?:\s*[,，]\s*S\d+)*\]")
INLINE = re.compile(r"\*\*(.+?)\*\*|__(.+?)__|`(.+?)`")


def clean_text(text: str) -> str:
    text = CITE.sub("", text)
    text = INLINE.sub(lambda m: next(g for g in m.groups() if g is not None), text)
    text = text.replace("<br>", "").replace("<br/>", "")
    return text.strip()


FOOTNOTE_DEF = re.compile(r"^\[\^(\d+)\]\s*[:：]\s*(.+)$")
FOOTNOTE_REF = re.compile(r"\[\^(\d+)\]")


def parse_markdown(path: Path) -> tuple[dict, list[tuple[int, str]], list[str]]:
    raw = path.read_text(encoding="utf-8-sig")
    meta: dict = {}
    match = FRONT_MATTER.match(raw)
    if match:
        meta = yaml.safe_load(match.group(1)) or {}
        raw = raw[match.end():]

    notes: dict[int, str] = {}
    blocks: list[tuple[int, str]] = []
    for line in raw.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("<!--"):
            continue
        fn = FOOTNOTE_DEF.match(stripped)
        if fn:
            notes[int(fn.group(1))] = fn.group(2).strip()
            continue
        stripped = FOOTNOTE_REF.sub(lambda m: "⟦FN:%s⟧" % m.group(1), stripped)
        if not stripped:
            continue
        if stripped in {"---", "***", "___"}:
            continue
        if stripped.startswith(">"):
            stripped = stripped.lstrip(">").strip()
            if not stripped:
                continue
        if stripped.startswith("|") and stripped.endswith("|"):
            blocks.append((9, stripped))
            continue
        heading = re.match(r"^(#{1,5})\s+(.*)$", stripped)
        if heading:
            blocks.append((len(heading.group(1)), heading.group(2)))
        else:
            blocks.append((0, stripped))

    ordered = [notes[i] for i in sorted(notes)]
    return meta, blocks, ordered
    return meta, blocks


def get_style(doc, name: str):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def setup_styles(doc, cfg: dict) -> None:
    normal = doc.styles["Normal"]
    normal.font.size = Pt(cfg["sizes_pt"]["body"])
    normal.font.name = cfg["fonts"]["latin"]
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), cfg["fonts"]["body"])
    rfonts.set(qn("w:ascii"), cfg["fonts"]["latin"])
    rfonts.set(qn("w:hAnsi"), cfg["fonts"]["latin"])

    roles = {
        STYLE_TITLE: cfg["fonts"]["title"],
        STYLE_BODY: cfg["fonts"]["body"],
        STYLE_EDITOR: cfg["fonts"]["editor_note"],
        STYLE_HEADING[1]: cfg["fonts"]["level1"],
        STYLE_HEADING[2]: cfg["fonts"]["level2"],
        STYLE_HEADING[3]: cfg["fonts"]["level3"],
        STYLE_HEADING[4]: cfg["fonts"]["level4"],
    }
    for name, eastasia in roles.items():
        style = get_style(doc, name)
        style.base_style = normal
        style.font.size = Pt(cfg["sizes_pt"]["body"])
        style.font.name = cfg["fonts"]["latin"]
        srpr = style.element.get_or_add_rPr()
        srfonts = srpr.find(qn("w:rFonts"))
        if srfonts is None:
            srfonts = OxmlElement("w:rFonts")
            srpr.insert(0, srfonts)
        srfonts.set(qn("w:eastAsia"), eastasia)


def setup_page(doc, cfg: dict) -> None:
    sec = doc.sections[0]
    sec.page_width = Cm(cfg["page"]["width_cm"])
    sec.page_height = Cm(cfg["page"]["height_cm"])
    sec.top_margin = Cm(cfg["page"]["margin_top_cm"])
    sec.bottom_margin = Cm(cfg["page"]["margin_bottom_cm"])
    sec.left_margin = Cm(cfg["page"]["margin_left_cm"])
    sec.right_margin = Cm(cfg["page"]["margin_right_cm"])
    sec.header_distance = Cm(cfg["page"]["header_cm"])
    sec.footer_distance = Cm(cfg["page"]["footer_cm"])

    settings = doc.settings.element
    if settings.find(qn("w:evenAndOddHeaders")) is None:
        marker = OxmlElement("w:evenAndOddHeaders")
        compat = settings.find(qn("w:compat"))
        if compat is not None:
            compat.addprevious(marker)
        else:
            settings.append(marker)


def _page_field(paragraph, cfg: dict) -> None:
    font = cfg["fonts"]["page_number"]
    size = cfg["sizes_pt"]["page_number"]
    if cfg["page_number"].get("dash"):
        prefix = paragraph.add_run("— ")
        set_run_font(prefix, font, font, size)
        suffix_text = " —"
    else:
        suffix_text = ""

    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), " PAGE ")
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), font)
    rpr.append(rfonts)
    for tag in ("w:sz", "w:szCs"):
        el = OxmlElement(tag)
        el.set(qn("w:val"), str(int(size * 2)))
        rpr.append(el)
    run.append(rpr)
    text = OxmlElement("w:t")
    text.set(qn("xml:space"), "preserve")
    text.text = "1"
    run.append(text)
    field.append(run)
    paragraph._p.append(field)

    if suffix_text:
        suffix = paragraph.add_run(suffix_text)
        set_run_font(suffix, font, font, size)


def fill_footer(footer, cfg: dict, odd: bool) -> None:
    footer.is_linked_to_previous = False
    para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    para.text = ""
    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT if odd else WD_ALIGN_PARAGRAPH.LEFT
    indent = Pt(cfg["page_number"]["indent_chars"] * cfg["sizes_pt"]["page_number"])
    para.paragraph_format.left_indent = None
    para.paragraph_format.right_indent = None
    if odd:
        para.paragraph_format.right_indent = indent
    else:
        para.paragraph_format.left_indent = indent
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0
    _page_field(para, cfg)


def setup_footers(doc, cfg: dict) -> None:
    sec = doc.sections[0]
    fill_footer(sec.footer, cfg, odd=True)
    fill_footer(sec.even_page_footer, cfg, odd=False)


def add_title(doc, text: str, cfg: dict, font: str) -> None:
    para = doc.add_paragraph(style=STYLE_TITLE)
    set_paragraph_layout(para, cfg, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER,
                         space_after_pt=cfg["paragraph"]["title_space_after_pt"])
    # 用 | 或换行指定标题断行位置，保证回行时词意完整
    lines = [seg.strip() for seg in re.split(r"[|\n]", text) if seg.strip()]
    run = para.add_run(lines[0])
    set_run_font(run, font, font, cfg["sizes_pt"]["title"])
    for line in lines[1:]:
        run.add_break(WD_BREAK.LINE)
        run.add_text(line)


def add_heading(doc, level: int, text: str, cfg: dict, counters: list[int]) -> None:
    counters[level - 1] += 1
    for deeper in range(level, 4):
        counters[deeper] = 0
    prefix = heading_prefix(level, counters[level - 1])
    body = strip_heading_prefix(level, text)
    # 自带编号的标题（如「案例一：……」）不再叠加自动序号
    if re.match(r"^案例[一二三四五六七八九十百零〇]+", body):
        prefix = ""
    para = doc.add_paragraph(style=STYLE_HEADING[level])
    set_paragraph_layout(para, cfg, first_line=True)
    para.paragraph_format.keep_with_next = True
    run = para.add_run(prefix + body)
    set_run_font(run, cfg["fonts"][f"level{level}"], cfg["fonts"]["latin"], cfg["sizes_pt"]["heading"])


def add_editor_note(doc, text: str, cfg: dict) -> None:
    """编者按：楷体三号，仅「编者按：」标签加粗，正文常规字重。"""
    para = doc.add_paragraph(style=STYLE_EDITOR)
    set_paragraph_layout(para, cfg, first_line=True)

    label = ""
    for prefix in ("编者按：", "编者按:"):
        if text.startswith(prefix):
            label = prefix
            break
    if label:
        head = para.add_run(label)
        set_run_font(head, cfg["fonts"]["editor_note"], cfg["fonts"]["latin"],
                     cfg["sizes_pt"]["editor_note"], bold=True)
        rest = text[len(label):]
        if rest:
            run = para.add_run(rest)
            set_run_font(run, cfg["fonts"]["editor_note"], cfg["fonts"]["latin"],
                         cfg["sizes_pt"]["editor_note"], bold=False)
        return

    run = para.add_run(text)
    set_run_font(run, cfg["fonts"]["editor_note"], cfg["fonts"]["latin"],
                 cfg["sizes_pt"]["editor_note"], bold=False)



# ---- 层次标记加粗 ----
ENUM_MARK = r"(一是|二是|三是|四是|五是|六是|七是|八是|一方面|另一方面)"
SENT_SPLIT = re.compile(r"(?<=[。；])")
ASPECT = re.compile(r"^([^，。；：\s]{2,8}(?:层面|方面))([，：])")
# 「××侧」常直接接续动词，不要求后跟标点；排除"侧面""两侧"等
SIDE = re.compile(r"^([^，。；：\s]{1,5}侧)(?!面)")
SIDE_STOP = {"两侧", "一侧", "内侧", "外侧", "单侧"}


def _bold_segments(text: str) -> list[tuple[str, bool]]:
    """把正文切成 (片段, 是否加粗)，用于加粗层次标记。"""
    out: list[tuple[str, bool]] = []
    for sentence in SENT_SPLIT.split(text):
        if not sentence:
            continue
        m = ASPECT.match(sentence)
        if m:
            out.append((m.group(1), True))
            out.append((m.group(2), False))
            sentence = sentence[m.end():]
        else:
            side = SIDE.match(sentence)
            if side and side.group(1) not in SIDE_STOP:
                out.append((side.group(1), True))
                sentence = sentence[len(side.group(1)):]
        for part in re.split(ENUM_MARK, sentence):
            if not part:
                continue
            out.append((part, bool(re.fullmatch(ENUM_MARK, part))))
    return out

def add_body(doc, text: str, cfg: dict) -> None:
    para = doc.add_paragraph(style=STYLE_BODY)
    set_paragraph_layout(para, cfg, first_line=True)
    for seg, bold in _bold_segments(text):
        run = para.add_run(seg)
        set_run_font(run, cfg["fonts"]["body"], cfg["fonts"]["latin"],
                     cfg["sizes_pt"]["body"])
        if bold:
            run.bold = True



def _set_cell_font(cell, cfg: dict, font: str, size: float, bold: bool = False):
    for p in cell.paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        for r in p.runs:
            set_run_font(r, font, cfg["fonts"]["latin"], size)
            r.bold = bold


def _three_line_borders(table):
    """三线表：上下粗线、表头下细线，无竖线。"""
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge, sz in (("top", "12"), ("bottom", "12")):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:color"), "000000")
        borders.append(el)
    for edge in ("left", "right", "insideH", "insideV"):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)


def add_caption(doc, text: str, cfg: dict) -> None:
    para = doc.add_paragraph()  # 表题不套正文样式，避免正文格式校验误判
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.first_line_indent = Pt(0)
    para.paragraph_format.space_before = Pt(6)
    para.paragraph_format.space_after = Pt(3)
    para.paragraph_format.keep_with_next = True
    run = para.add_run(text)
    set_run_font(run, cfg["fonts"]["level1"], cfg["fonts"]["latin"], 12)


def add_table(doc, rows: list[str], cfg: dict) -> None:
    cells = [[c.strip() for c in row.strip().strip("|").split("|")] for row in rows]
    cells = [c for c in cells if not all(re.fullmatch(r":?-{2,}:?", x or "-") for x in c)]
    if not cells:
        return
    width = max(len(r) for r in cells)
    for r in cells:
        r.extend([""] * (width - len(r)))
    table = doc.add_table(rows=len(cells), cols=width)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    _three_line_borders(table)
    for i, row in enumerate(cells):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = ""
            cell.paragraphs[0].add_run(val)
        _set_cell_font_row = table.rows[i]
        for j in range(width):
            cell = table.cell(i, j)
            _set_cell_font(cell, cfg, cfg["fonts"]["level1"] if i == 0 else cfg["fonts"]["body"],
                           12, bold=(i == 0))
        if i == 0:
            for j in range(width):
                tcPr = table.cell(i, j)._tc.get_or_add_tcPr()
                borders = OxmlElement("w:tcBorders")
                bottom = OxmlElement("w:bottom")
                bottom.set(qn("w:val"), "single")
                bottom.set(qn("w:sz"), "6")
                bottom.set(qn("w:color"), "000000")
                borders.append(bottom)
                tcPr.append(borders)
    # 表后留一点空（同样不套正文样式）
    after = doc.add_paragraph()
    after.paragraph_format.first_line_indent = Pt(0)
    after.paragraph_format.space_before = Pt(0)
    after.paragraph_format.space_after = Pt(0)

def build(md_path: Path, out_path: Path, cfg: dict) -> dict:
    meta, blocks, notes = parse_markdown(md_path)
    title_font, font_warning = resolve_title_font(cfg)

    if not blocks:
        raise SystemExit(f"输入文件为空：{md_path}")

    doc = Document()
    setup_styles(doc, cfg)
    setup_page(doc, cfg)
    setup_footers(doc, cfg)

    title = str(meta.get("title", "")).strip()
    counters = [0, 0, 0, 0]
    stats = {"title": "", "headings": 0, "paragraphs": 0, "chars": 0}
    body_chars = 0

    if title:
        title = clean_text(title)
        add_title(doc, title, cfg, title_font)
        stats["title"] = title
        body_chars += len(title)

    table_rows: list[str] = []

    def _flush_table():
        nonlocal table_rows
        if table_rows:
            add_table(doc, table_rows, cfg)
            table_rows = []

    for level, text in blocks:
        if level == 9:
            table_rows.append(text)
            continue
        _flush_table()
        text = clean_text(text)
        if not text:
            continue
        if level == 0 and re.match(r"^表\s*\d+", text):
            add_caption(doc, text, cfg)
            stats["paragraphs"] += 1
            continue
        if level == 0:
            if text.startswith("编者按"):
                add_editor_note(doc, text, cfg)
            else:
                add_body(doc, text, cfg)
            stats["paragraphs"] += 1
            body_chars += len(text)
        elif level == 1:
            if title:
                continue  # front matter 已给出标题
            title = text
            add_title(doc, title, cfg, title_font)
            stats["title"] = title
            body_chars += len(title)
        else:
            add_heading(doc, level - 1, text, cfg, counters)
            stats["headings"] += 1
            body_chars += len(text)

    _flush_table()

    if not stats["title"]:
        raise SystemExit("未找到标题：请在 front matter 写 title，或用 `# 标题` 开头。")

    doc.core_properties.title = stats["title"]
    doc.core_properties.comments = "由 gongwen-audit 生成"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    if notes:
        from footnotes import add_footnotes
        count = add_footnotes(
            out_path, notes,
            size_half_points=int(round(float(cfg["sizes_pt"].get("footnote", 12)) * 2)),
            font_east=cfg["fonts"].get("footnote", "楷体_GB2312"),
            font_ascii=cfg["fonts"].get("latin", "Times New Roman"))
        stats["footnotes"] = count
    stats["chars"] = body_chars
    stats["font_warning"] = font_warning
    return stats


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="Markdown → 公文版式 docx")
    parser.add_argument("input", help="Markdown 文件")
    parser.add_argument("-o", "--output", help="输出 docx（默认同目录同名）")
    parser.add_argument("--config", help="配置文件路径")
    args = parser.parse_args()

    md_path = Path(args.input).resolve()
    if not md_path.exists():
        print(f"[错误] 找不到输入文件：{md_path}")
        return 2
    out_path = Path(args.output).resolve() if args.output else md_path.with_suffix(".docx")

    cfg = load_config(args.config)
    stats = build(md_path, out_path, cfg)

    print(f"[完成] {out_path}")
    print(f"  标题：{stats['title']}")
    print(f"  层级标题 {stats['headings']} 个，正文段落 {stats['paragraphs']} 段，约 {stats['chars']} 字")
    if stats.get("footnotes"):
        print(f"  脚注 {stats['footnotes']} 条")
    if stats["font_warning"]:
        print(f"  [提醒] {stats['font_warning']}")
    print("  下一步：python scripts/check_format.py " + str(out_path))
    return 0


if __name__ == "__main__":
    sys.exit(main())
