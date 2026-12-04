#!/usr/bin/env python
"""给已有的 .docx 添加真正的 Word 脚注（页脚注）。

python-docx 没有脚注 API，这里直接操作 OOXML 包：
1. 正文里的占位符 ⟦FN:n⟧ 所在 run 按文本切成"前段 + 引用 + 后段"
2. 新建 word/footnotes.xml，写入分隔符与脚注正文
3. 补 [Content_Types].xml 的 override 与 document.xml.rels 的关系

用法（供 build_docx.py 调用）：

    from footnotes import add_footnotes
    add_footnotes("稿件.docx", ["案例一……", "案例二……"])

单独检查：

    python scripts/footnotes.py 稿件.docx
"""

from __future__ import annotations

import copy
import re
import shutil
import sys
import zipfile
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
TOKEN = re.compile(r"⟦FN:(\d+)⟧")

REL_TYPE = ("http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships/footnotes")
CT_TYPE = ("application/vnd.openxmlformats-officedocument."
           "wordprocessingml.footnotes+xml")


def q(tag: str) -> str:
    return "{%s}%s" % (W, tag)


def _footnote_body_xml(index: int, text: str, font_east: str,
                       font_ascii: str, size_pt: float) -> str:
    esc = (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
    half = int(round(size_pt * 2))
    return (
        '<w:footnote w:id="%d">'
        '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:firstLine="0"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="%s" w:eastAsia="%s" w:hAnsi="%s"/>'
        '<w:vertAlign w:val="superscript"/><w:sz w:val="%d"/></w:rPr>'
        '<w:footnoteRef/></w:r>'
        '<w:r><w:rPr><w:rFonts w:ascii="%s" w:eastAsia="%s" w:hAnsi="%s"/>'
        '<w:sz w:val="%d"/></w:rPr>'
        '<w:t xml:space="preserve"> %s</w:t></w:r>'
        "</w:p></w:footnote>"
        % (index, font_ascii, font_east, font_ascii, half,
           font_ascii, font_east, font_ascii, half, esc)
    )


def _make_ref_run(index: int, size_half_points: int):
    run = etree.Element(q("r"))
    rpr = etree.SubElement(run, q("rPr"))
    fonts = etree.SubElement(rpr, q("rFonts"))
    fonts.set(q("ascii"), "Times New Roman")
    fonts.set(q("hAnsi"), "Times New Roman")
    valign = etree.SubElement(rpr, q("vertAlign"))
    valign.set(q("val"), "superscript")
    sz = etree.SubElement(rpr, q("sz"))
    sz.set(q("val"), str(size_half_points))
    ref = etree.SubElement(run, q("footnoteReference"))
    ref.set(q("id"), str(index))
    return run


def _split_runs(root, size_half_points: int) -> list[int]:
    """把含占位符的 run 拆成 前段 / 引用 / 后段。返回用到的脚注编号。"""
    used: list[int] = []
    for t in list(root.iter(q("t"))):
        text = t.text or ""
        if "⟦FN:" not in text:
            continue
        run = t.getparent()
        para = run.getparent()
        if run is None or para is None:
            continue

        parts = [p for p in re.split(r"(⟦FN:\d+⟧)", text) if p]
        insert_at = list(para).index(run)
        new_nodes = []
        for part in parts:
            match = TOKEN.fullmatch(part)
            if match:
                idx = int(match.group(1))
                new_nodes.append(_make_ref_run(idx, size_half_points))
                used.append(idx)
                continue
            clone = copy.deepcopy(run)
            for child in list(clone):
                if child.tag != q("rPr"):
                    clone.remove(child)
            new_t = etree.SubElement(clone, q("t"))
            new_t.text = part
            new_t.set(XML_SPACE, "preserve")
            new_nodes.append(clone)

        for offset, node in enumerate(new_nodes):
            para.insert(insert_at + offset, node)
        para.remove(run)
    return used


def add_footnotes(docx_path: str | Path, notes: list[str],
                  size_half_points: int = 24,
                  font_east: str = "楷体_GB2312",
                  font_ascii: str = "Times New Roman") -> int:
    """把 ⟦FN:n⟧ 占位符换成脚注引用，并写入 notes[n-1] 的内容。"""
    path = Path(docx_path)
    if not notes:
        return 0

    with zipfile.ZipFile(path) as zin:
        data = {n: zin.read(n) for n in zin.namelist()}

    root = etree.fromstring(data["word/document.xml"])
    used = _split_runs(root, size_half_points)
    if not used:
        return 0
    data["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    ids = sorted(set(used))
    sep = (
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr>'
        '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        "<w:r><w:separator/></w:r></w:p></w:footnote>"
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>'
        '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        "<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"
    )
    size_pt = size_half_points / 2.0
    body = "".join(_footnote_body_xml(i, notes[i - 1], font_east,
                                      font_ascii, size_pt)
                   for i in ids if i <= len(notes))
    data["word/footnotes.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:footnotes xmlns:w="%s">%s%s</w:footnotes>'
        % (W, sep, body)).encode("utf-8")

    ct = data["[Content_Types].xml"].decode("utf-8")
    if "footnotes+xml" not in ct:
        ct = ct.replace("</Types>",
                        '<Override PartName="/word/footnotes.xml" '
                        'ContentType="%s"/></Types>' % CT_TYPE)
        data["[Content_Types].xml"] = ct.encode("utf-8")

    rels = data["word/_rels/document.xml.rels"].decode("utf-8")
    if "footnotes.xml" not in rels:
        existing = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
        new_id = max(existing) + 1 if existing else 1
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="rId%d" Type="%s" Target="footnotes.xml"/>'
            "</Relationships>" % (new_id, REL_TYPE))
        data["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    tmp = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, blob in data.items():
            zout.writestr(name, blob)
    shutil.move(str(tmp), str(path))
    return len(ids)


def main() -> int:
    if len(sys.argv) < 2:
        print("用法：python scripts/footnotes.py 稿件.docx")
        return 2
    path = Path(sys.argv[1])
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    tokens = sorted({int(m) for m in TOKEN.findall(xml)})
    print("占位符：", tokens if tokens else "无")
    return 0


if __name__ == "__main__":
    sys.exit(main())
