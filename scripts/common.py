"""公文写作 Agent 共享工具：配置、字体、编号、字体检测。"""

from __future__ import annotations

import re
import sys
import winreg
from pathlib import Path

import yaml
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = ROOT / "config.yaml"

# 四个层级的编号形态
RE_L1 = re.compile(r"^[（(]?[一二三四五六七八九十百]+[）)]?[、.．]")
RE_L2 = re.compile(r"^[（(][一二三四五六七八九十百]+[）)]")
RE_L3 = re.compile(r"^\d+[.．、]")
RE_L4 = re.compile(r"^[（(]\d+[）)]")

STRIP_PREFIX = {
    1: re.compile(r"^\s*[（(]?[一二三四五六七八九十百]+[）)]?[、.．]\s*"),
    2: re.compile(r"^\s*[（(][一二三四五六七八九十百]+[）)]\s*"),
    3: re.compile(r"^\s*\d+[.．、]\s*"),
    4: re.compile(r"^\s*[（(]\d+[）)]\s*"),
}

CN_DIGITS = "零一二三四五六七八九"

# 段落样式名：生成与校验共用，避免靠字体反推层级
STYLE_TITLE = "GW标题"
STYLE_BODY = "GW正文"
STYLE_EDITOR = "GW编者按"
STYLE_HEADING = {1: "GW一级", 2: "GW二级", 3: "GW三级", 4: "GW四级"}


def ensure_utf8_stdout() -> None:
    """Windows 控制台默认 GBK，统一成 UTF-8 避免中文报错。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def load_config(path: str | Path | None = None) -> dict:
    cfg_path = Path(path) if path else DEFAULT_CONFIG
    with open(cfg_path, "r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def cm_to_pt(value: float) -> float:
    return value * 72 / 2.54


def cn_number(n: int) -> str:
    """1 -> 一，10 -> 十，11 -> 十一，99 -> 九十九。覆盖公文层级所需范围。"""
    if n <= 0:
        return "零"
    if n < 10:
        return CN_DIGITS[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + CN_DIGITS[n % 10]
    if n < 100:
        tens, ones = divmod(n, 10)
        return CN_DIGITS[tens] + "十" + (CN_DIGITS[ones] if ones else "")
    if n < 1000:
        hundreds, rest = divmod(n, 100)
        head = CN_DIGITS[hundreds] + "百"
        if rest == 0:
            return head
        if rest < 10:
            return head + "零" + CN_DIGITS[rest]
        if rest < 20:
            return head + "一" + cn_number(rest)
        return head + cn_number(rest)
    return str(n)


def heading_prefix(level: int, n: int) -> str:
    """按层级返回规范编号前缀。"""
    if level == 1:
        return f"{cn_number(n)}、"
    if level == 2:
        return f"（{cn_number(n)}）"
    if level == 3:
        return f"{n}."
    if level == 4:
        return f"（{n}）"
    raise ValueError(level)


def strip_heading_prefix(level: int, text: str) -> str:
    text = text.strip()
    pattern = STRIP_PREFIX[level]
    while True:
        new = pattern.sub("", text, count=1)
        if new == text:
            return text
        text = new.strip()


def detect_level(text: str) -> int | None:
    """按编号形态判断标题层级；正文段落返回 None。"""
    text = text.strip()
    if not text:
        return None
    if RE_L4.match(text):
        return 4
    if RE_L2.match(text):
        return 2
    if RE_L1.match(text):
        return 1
    if RE_L3.match(text):
        return 3
    return None


def set_run_font(run, eastasia: str, latin: str | None = None, size_pt: float | None = None,
                 bold: bool | None = None) -> None:
    latin = latin or eastasia
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), eastasia)
    rfonts.set(qn("w:cs"), latin)
    rfonts.set(qn("w:hint"), "eastAsia")


def set_paragraph_layout(para, cfg: dict, *, first_line: bool = False,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after_pt: float | None = None) -> None:
    pf = para.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(cfg["paragraph"]["space_before_pt"])
    pf.space_after = Pt(cfg["paragraph"]["space_after_pt"] if space_after_pt is None else space_after_pt)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(cfg["paragraph"]["line_spacing_pt"])
    if first_line:
        chars = cfg["paragraph"]["first_line_chars"]
        body_pt = cfg["sizes_pt"]["body"]
        pf.first_line_indent = Pt(chars * body_pt)
        ind = para._p.get_or_add_pPr().find(qn("w:ind"))
        if ind is not None:
            ind.set(qn("w:firstLineChars"), str(int(chars * 100)))


def east_asia_font(run) -> str | None:
    rpr = run._element.find(qn("w:rPr"))
    if rpr is None:
        return None
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        return None
    return rfonts.get(qn("w:eastAsia"))


def font_size_pt(run) -> float | None:
    if run.font.size is None:
        return None
    return run.font.size.pt


FONT_ALIASES = {
    "黑体": ["SimHei"],
    "宋体": ["SimSun", "SimSun & NSimSun"],
    "楷体": ["KaiTi"],
    "仿宋": ["FangSong"],
    "楷体_GB2312": ["KaiTi_GB2312"],
    "仿宋_GB2312": ["FangSong_GB2312"],
}


def font_installed(name: str) -> bool:
    """检查字体是否在本机注册（HKLM + HKCU），兼容中英文注册名。"""
    wanted = {name, *FONT_ALIASES.get(name, [])}
    keys = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
    ]
    for hive, sub in keys:
        try:
            key = winreg.OpenKey(hive, sub)
        except OSError:
            continue
        try:
            i = 0
            while True:
                try:
                    value_name, _, _ = winreg.EnumValue(key, i)
                except OSError:
                    break
                if value_name.split(" (")[0] in wanted:
                    return True
                i += 1
        finally:
            key.Close()
    return False


def resolve_title_font(cfg: dict) -> tuple[str, str | None]:
    """返回 (实际使用字体, 回退提示)。"""
    primary = cfg["fonts"]["title"]
    if font_installed(primary):
        return primary, None
    for fallback in cfg["fonts"].get("title_fallbacks", []):
        if font_installed(fallback):
            return fallback, f"未检测到「{primary}」，已回退为「{fallback}」；交付前请安装原字体。"
    return primary, f"未检测到「{primary}」及回退字体，Word 打开时可能显示为宋体。"
