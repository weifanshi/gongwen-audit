#!/usr/bin/env python
"""校验 .docx 是否符合公文版式与层级规范。

用法：
    python scripts/check_format.py tasks/xxx/05-调研信息.docx
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn

from common import (
    STYLE_BODY,
    STYLE_EDITOR,
    STYLE_HEADING,
    STYLE_TITLE,
    cn_number,
    ensure_utf8_stdout,
    font_installed,
    load_config,
)

TOL_CM = 0.02
TOL_PT = 0.2

results: list[tuple[str, str, str, bool]] = []


def check(name: str, expected: str, actual: str, ok: bool) -> None:
    results.append((name, expected, actual, ok))


def pt_or_none(value):
    return None if value is None else round(value.pt, 2)


def check_section(sec, idx: int, cfg: dict) -> None:
    page = cfg["page"]
    prefix = f"第{idx + 1}节" if idx else ""
    pairs = [
        ("纸张宽", sec.page_width, page["width_cm"]),
        ("纸张高", sec.page_height, page["height_cm"]),
        ("上边距", sec.top_margin, page["margin_top_cm"]),
        ("下边距", sec.bottom_margin, page["margin_bottom_cm"]),
        ("左边距", sec.left_margin, page["margin_left_cm"]),
        ("右边距", sec.right_margin, page["margin_right_cm"]),
    ]
    for label, actual, expected_cm in pairs:
        actual_cm = actual.cm
        check(f"{prefix}{label}", f"{expected_cm}cm", f"{actual_cm:.2f}cm",
              abs(actual_cm - expected_cm) <= TOL_CM)

    footer_cm = sec.footer_distance.cm
    check(f"{prefix}页脚距边界", f"{page['footer_cm']}cm", f"{footer_cm:.2f}cm",
          abs(footer_cm - page["footer_cm"]) <= TOL_CM)


def _runs_in(element) -> list:
    runs = []
    for r in element.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            continue
        rfonts = rpr.find(qn("w:rFonts"))
        sz = rpr.find(qn("w:sz"))
        runs.append((
            rfonts.get(qn("w:eastAsia")) if rfonts is not None else None,
            int(sz.get(qn("w:val"))) / 2 if sz is not None else None,
        ))
    return runs


def check_footer(sec, cfg: dict) -> None:
    settings = sec._sectPr
    default_ref = settings.find(qn("w:footerReference"))
    check("已定义页脚", "奇数页与偶数页各一个", f"footerReference {len(list(settings.findall(qn('w:footerReference'))))} 个",
          len(list(settings.findall(qn("w:footerReference")))) >= 2)

    page_font = cfg["fonts"]["page_number"]
    page_size = cfg["sizes_pt"]["page_number"]

    for odd, footer, align in (
        (True, sec.footer, WD_ALIGN_PARAGRAPH.RIGHT),
        (False, sec.even_page_footer, WD_ALIGN_PARAGRAPH.LEFT),
    ):
        label = "奇数页" if odd else "偶数页"
        para = footer.paragraphs[0] if footer.paragraphs else None
        if para is None:
            check(f"{label}页码", "存在页码段落", "缺失", False)
            continue
        current = para.paragraph_format.alignment
        check(f"{label}页码对齐", "右对齐" if odd else "左对齐",
              str(current), current == align)

        indent = cfg["page_number"]["indent_chars"] * page_size
        if odd:
            actual = pt_or_none(para.paragraph_format.right_indent) or 0.0
        else:
            actual = pt_or_none(para.paragraph_format.left_indent) or 0.0
        check(f"{label}页码空一字", f"{indent}pt", f"{actual}pt", abs(actual - indent) <= TOL_PT)

        field = para._p.find(qn("w:fldSimple"))
        has_field = field is not None and "PAGE" in (field.get(qn("w:instr")) or "")
        check(f"{label}页码域", "PAGE 域", "存在" if has_field else "缺失", has_field)

        if has_field:
            runs = _runs_in(field)
            fonts = [r for r in runs if r[0]]
            sizes = [r for r in runs if r[1]]
            ok = bool(fonts) and fonts[0][0] == page_font and bool(sizes) and abs(sizes[0][1] - page_size) <= TOL_PT
            check(f"{label}页码字体字号", f"{page_font} {page_size}pt",
                  f"{fonts[0][0] if fonts else '无'} {sizes[0][1] if sizes else '无'}pt", ok)


def check_title_font(p, cfg: dict) -> None:
    runs = [r for r in p.runs if r.text.strip()]
    if not runs:
        check("标题字体", "有文本", "空标题", False)
        return
    run = runs[0]
    rpr = run._element.find(qn("w:rPr"))
    rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    east = rfonts.get(qn("w:eastAsia")) if rfonts is not None else None
    allowed = [cfg["fonts"]["title"], *cfg["fonts"].get("title_fallbacks", [])]
    size = pt_or_none(run.font.size)
    check("标题字体", cfg["fonts"]["title"], str(east), east in allowed)
    check("标题字号", f"{cfg['sizes_pt']['title']}pt", f"{size}pt",
          size is not None and abs(size - cfg["sizes_pt"]["title"]) <= TOL_PT)
    check("标题居中", "居中对齐", str(p.paragraph_format.alignment),
          p.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER)


def check_heading(p, level: int, index: int, cfg: dict) -> None:
    label = f"第{index}个{['一','二','三','四'][level - 1]}级标题"
    run = next((r for r in p.runs if r.text.strip()), None)
    if run is None:
        check(label, "有文本", "空标题", False)
        return
    rpr = run._element.find(qn("w:rPr"))
    rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    east = rfonts.get(qn("w:eastAsia")) if rfonts is not None else None
    size = pt_or_none(run.font.size)
    expected_font = cfg["fonts"][f"level{level}"]
    check(f"{label}字体", expected_font, str(east), east == expected_font)
    check(f"{label}字号", f"{cfg['sizes_pt']['heading']}pt", f"{size}pt",
          size is not None and abs(size - cfg["sizes_pt"]["heading"]) <= TOL_PT)

    text = run.text.strip()
    if level == 1:
        expected = f"{cn_number(index)}、"
        ok = text.startswith(expected)
    elif level == 2:
        # 案例汇编类材料允许「案例一：」这类自带编号作二级标题
        if re.match(r"^案例[一二三四五六七八九十百零〇]+[：:]", text):
            expected = "案例N："
            ok = True
        else:
            expected = f"（{cn_number(index)}）"
            ok = text.startswith(expected)
    elif level == 3:
        expected = f"{index}."
        ok = text.startswith(expected)
    else:
        expected = f"（{index}）"
        ok = text.startswith(expected)
    check(f"{label}编号", expected, text[:8], ok)


def check_editor_note(p, cfg: dict) -> None:
    run = next((r for r in p.runs if r.text.strip()), None)
    if run is None:
        check("编者按格式", "有文本", "空段落", False)
        return
    rpr = run._element.find(qn("w:rPr"))
    rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    east = rfonts.get(qn("w:eastAsia")) if rfonts is not None else None
    size = pt_or_none(run.font.size)
    expected_font = cfg["fonts"]["editor_note"]
    expected_size = cfg["sizes_pt"]["editor_note"]
    check("编者按字体", expected_font, str(east), east == expected_font)
    check("编者按字号", f"{expected_size}pt", f"{size}pt",
          size is not None and abs(size - expected_size) <= TOL_PT)
    check("编者按加粗", "加粗", "加粗" if run.bold else "未加粗", bool(run.bold))


def body_problems(p, cfg: dict) -> list[str]:
    """返回该正文段落的格式问题列表，空列表表示合格。"""
    problems = []
    run = next((r for r in p.runs if r.text.strip()), None)
    if run is None:
        return problems
    rpr = run._element.find(qn("w:rPr"))
    rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    east = rfonts.get(qn("w:eastAsia")) if rfonts is not None else None
    size = pt_or_none(run.font.size)
    if east != cfg["fonts"]["body"]:
        problems.append(f"字体为{east}，应为{cfg['fonts']['body']}")
    if size is None or abs(size - cfg["sizes_pt"]["body"]) > TOL_PT:
        problems.append(f"字号为{size}pt，应为{cfg['sizes_pt']['body']}pt")

    pf = p.paragraph_format
    spacing = pt_or_none(pf.line_spacing)
    expected_spacing = cfg["paragraph"]["line_spacing_pt"]
    if spacing is None or abs(spacing - expected_spacing) > TOL_PT or pf.line_spacing_rule != WD_LINE_SPACING.EXACTLY:
        problems.append(f"行距为{spacing}pt，应为{expected_spacing}pt固定值")

    ind = p._p.get_or_add_pPr().find(qn("w:ind"))
    chars = int(ind.get(qn("w:firstLineChars"))) / 100 if ind is not None and ind.get(qn("w:firstLineChars")) else None
    fallback_pt = pt_or_none(pf.first_line_indent) or 0.0
    expected_chars = cfg["paragraph"]["first_line_chars"]
    ok = (chars == expected_chars) or (
        chars is None and abs(fallback_pt - expected_chars * cfg["sizes_pt"]["body"]) <= TOL_PT
    )
    if not ok:
        problems.append(f"首行缩进{chars}字符，应为{expected_chars}字符")
    return problems


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="校验 docx 公文版式")
    parser.add_argument("docx")
    parser.add_argument("--config")
    args = parser.parse_args()

    path = Path(args.docx).resolve()
    if not path.exists():
        print(f"[错误] 找不到文件：{path}")
        return 2
    cfg = load_config(args.config)
    doc = Document(str(path))

    for idx, sec in enumerate(doc.sections):
        check_section(sec, idx, cfg)

    settings = doc.settings.element
    check("奇偶页不同页脚", "已启用", "已启用" if settings.find(qn("w:evenAndOddHeaders")) is not None else "未启用",
          settings.find(qn("w:evenAndOddHeaders")) is not None)

    title_count = 0
    heading_counters = {1: 0, 2: 0, 3: 0, 4: 0}
    heading_totals = {1: 0, 2: 0, 3: 0, 4: 0}
    body_count = 0
    editor_count = 0
    body_issues: list[str] = []
    text_all = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        text_all.append(text)
        style = para.style.name
        if style == STYLE_TITLE:
            title_count += 1
            check_title_font(para, cfg)
        elif style in STYLE_HEADING.values():
            level = next(k for k, v in STYLE_HEADING.items() if v == style)
            heading_counters[level] += 1
            for deeper in range(level + 1, 5):
                heading_counters[deeper] = 0
            heading_totals[level] += 1
            check_heading(para, level, heading_counters[level], cfg)
        elif style == STYLE_EDITOR:
            editor_count += 1
            check_editor_note(para, cfg)
        elif style == STYLE_BODY:
            body_count += 1
            body_issues.extend(body_problems(para, cfg))

    check("存在公文标题", "1 个", f"{title_count} 个", title_count == 1)
    check("正文段落", "≥1", f"{body_count}", body_count >= 1)
    if editor_count:
        check("编者按段落", "≤1 段", f"{editor_count} 段", editor_count <= 1)
    detail = "；".join(body_issues[:3]) + ("…" if len(body_issues) > 3 else "")
    check("正文格式", "全段合格", detail or "全部合格", not body_issues)
    for level in (1, 2, 3, 4):
        if heading_totals[level]:
            check(f"{level}级标题数量", "已编号", f"{heading_totals[level]} 个", True)

    leftover = [t for t in text_all if re.search(r"\[S\d+", t)]
    check("素材标记已剥离", "无 [S#] 残留", f"{len(leftover)} 处", not leftover)

    for sec in doc.sections:
        check_footer(sec, cfg)

    font_roles = [
        ("标题字体", cfg["fonts"]["title"]),
        ("一级标题字体", cfg["fonts"]["level1"]),
        ("二级标题字体", cfg["fonts"]["level2"]),
        ("正文", cfg["fonts"]["body"]),
        ("页码", cfg["fonts"]["page_number"]),
    ]
    for label, name in font_roles:
        ok = font_installed(name)
        check(f"{label}已安装", name, "已安装" if ok else "未安装（显示会回退）", ok)

    print(f"\n版式校验：{path.name}\n")
    width = max(len(r[0]) for r in results)
    failed = [r for r in results if not r[3]]
    for name, expected, actual, ok in results:
        flag = "PASS" if ok else "FAIL"
        print(f"  [{flag}] {name:<{width}} 期望 {expected:<22} 实际 {actual}")
    print(f"\n共 {len(results)} 项，通过 {len(results) - len(failed)} 项，失败 {len(failed)} 项。")
    if failed:
        print("\n未通过项：")
        for name, expected, actual, _ in failed:
            print(f"  - {name}：期望 {expected}，实际 {actual}")
        return 1
    print("版式符合要求。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
