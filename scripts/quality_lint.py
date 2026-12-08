#!/usr/bin/env python
"""对调研信息稿做文本质量检查，并对素材引用做机器核对。

用法：
    python scripts/quality_lint.py tasks/xxx/04-定稿.md --materials tasks/xxx/01-素材清单.md
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

from common import ensure_utf8_stdout, load_config

CITE = re.compile(r"\[S(\d+)\]")
FOOTNOTE = re.compile(r"\[\^\d+\]")
DOC_CITE = re.compile(r"《[^》]{4,}》")
SENTENCE = re.compile(r"[^。！？；\n]+[。！？；]?")
HEADING = re.compile(r"^(#{1,5})\s+(.*)$")

SLOGANS = [
    "高度重视", "进一步加强", "不断提升", "切实提高", "深入推进", "扎实做好",
    "全面贯彻", "狠抓落实", "取得显著成效", "再上新台阶", "有力保障", "充分发挥",
    "大力推动", "不断增强", "持续深化", "着力打造", "奋力开创", "保驾护航",
]

# 口语化表述：公文要求权威、规范、程序。正文偶有一两处可接受，成片出现则失体。
# 分两级：重口语按 1 分计，轻口语按 0.5 分计。
COLLOQUIAL_HEAVY = [
    "说白了", "说到底", "换句话说", "简单说", "反正", "搞不好", "搞定", "折腾",
    "甩锅", "扯皮", "头疼", "抓瞎", "一锅粥", "满天飞", "老大难", "老一套",
    "差不多", "一大堆", "一堆", "什么的", "之类", "咱们", "大家", "我觉得", "我们认为",
    "没办法", "不好办", "弄得",
]
# 单字词不再入表：中文无词边界，"整"会命中"整改"、"搞"会命中"搞好"之外的大量合成词。
COLLOQUIAL_LIGHT = [
    "其实", "基本上", "大概", "大致", "非常", "特别", "一点",
    "打通", "卡住", "拖着", "牵扯", "搞定", "搞成", "弄成", "折腾",
]
CATEGORIES = {
    "背景": ["背景", "形势", "现状", "情况", "总体", "环境", "变化", "趋势", "沿革", "依据", "基础", "概况", "概念", "定义"],
    "分析": ["问题", "原因", "短板", "不足", "挑战", "风险", "分析", "症结", "制约", "堵点", "难点", "表现", "关系", "论证", "辨析"],
    "建议": ["建议", "对策", "措施", "思考", "下一步", "改进", "完善", "举措", "办法", "着力点", "思路"],
}

ACTION_VERBS = ["要", "应", "需", "建议", "加强", "完善", "健全", "建立", "推动", "强化",
                "严格", "规范", "优化", "探索", "构建", "压实", "落实", "清理", "整合"]


def split_sentences(text: str) -> list[str]:
    return [s.strip() for s in SENTENCE.findall(text) if s.strip()]


def norm_heading(text: str) -> str:
    """去掉编号与标点，用于大纲节点与成稿标题的比对。"""
    text = text.strip().replace("\u3000", "")
    text = re.sub(r"^(?:[一二三四五六七八九十百]+、|（[一二三四五六七八九十百]+）|[0-9]+[.、)]|（[0-9]+）)", "", text)
    drop = set(" \t\r\n") | set("，。、；：！？“”‘’（）《》〈〉-—…·|#") | {chr(34), "'"}
    return "".join(ch for ch in text if ch not in drop)


def parse_materials(path: Path) -> dict[str, str]:
    """解析素材清单表格，返回 编号 -> 核实状态。"""
    if not path.exists():
        return {}
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    header: list[str] | None = None
    code_idx = status_idx = None
    result: dict[str, str] = {}
    for line in lines:
        if not line.strip().startswith("|"):
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if header is None:
            header = cells
            for i, name in enumerate(cells):
                if name in {"编号", "序号"}:
                    code_idx = i
                if "核实" in name:
                    status_idx = i
            continue
        if all(set(c) <= set("-: ") for c in cells):
            continue
        if code_idx is None or code_idx >= len(cells):
            continue
        code = cells[code_idx].strip()
        code = re.sub(r"[^0-9]", "", code)
        if not code:
            continue
        status = cells[status_idx] if status_idx is not None and status_idx < len(cells) else "未标注"
        result[code] = status
    return result


def main() -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(description="调研信息稿质量检查")
    parser.add_argument("draft")
    parser.add_argument("--materials", help="素材清单 md，用于核对引用与确认状态")
    parser.add_argument("--outline", help="用户大纲 md，用于核对节点是否全部成文")
    parser.add_argument("--config")
    parser.add_argument("--genre", choices=["jianbao", "gongwen"], default="jianbao",
                        help="文体：jianbao 按内审简报体校验（默认，要求编者按与 2—4 个一级标题）；gongwen 跳过简报专项")
    parser.add_argument("--skip-citation", action="store_true",
                        help="人工定稿已删 [S#] 标记时跳过引用覆盖率检查")
    parser.add_argument("--strict", action="store_true", help="口号词等提示项也按失败处理")
    args = parser.parse_args()

    cfg = load_config(args.config)
    path = Path(args.draft).resolve()
    if not path.exists():
        print(f"[错误] 找不到文件：{path}")
        return 2
    raw = path.read_text(encoding="utf-8-sig")
    # 脚注定义不参与正文章节判定
    footnote_count = len(re.findall(r"(?m)^\[\^\d+\]", raw))
    raw = re.sub(r"(?m)^\[\^\d+\].*$", "", raw)

    failures: list[str] = []
    warnings: list[str] = []
    metrics: list[tuple[str, str]] = []

    headings: list[tuple[int, str]] = []
    paragraphs: list[str] = []
    blocks: list[tuple] = []
    for line in raw.splitlines():
        stripped = line.strip()
        if not stripped or stripped in {"---", "***"} or stripped.startswith("<!--"):
            continue
        m = HEADING.match(stripped)
        if m:
            level, text = len(m.group(1)), m.group(2).strip()
            headings.append((level, text))
            blocks.append(("h", level, text))
        else:
            paragraphs.append(stripped)
            blocks.append(("p", stripped))

    body_text = "\n".join(paragraphs)
    clean_body = CITE.sub("", body_text)
    cjk = len(re.findall(r"[\u4e00-\u9fff]", clean_body))
    raw_sentences = split_sentences(body_text)
    sentences = [CITE.sub("", s) for s in raw_sentences]
    avg_len = round(sum(len(s) for s in sentences) / len(sentences), 1) if sentences else 0
    longest = max((len(s) for s in sentences), default=0)

    metrics.append(("正文汉字数", str(cjk)))
    metrics.append(("正文段落数", str(len(paragraphs))))
    metrics.append(("句子数", str(len(sentences))))
    metrics.append(("平均句长", f"{avg_len} 字"))
    metrics.append(("最长句", f"{longest} 字"))
    metrics.append(("层级标题数", str(len(headings))))

    if cjk < 600:
        warnings.append(f"正文仅 {cjk} 字，调研信息一般不少于 1000 字，请确认是否过短。")
    if len(paragraphs) < 8:
        warnings.append(f"正文只有 {len(paragraphs)} 段，段落偏少，层次可能不够。")

    if avg_len > 70:
        failures.append(f"平均句长 {avg_len} 字，超过 70 字基本是没断句；内审简报实测中位 55 字。")
    elif avg_len > 60:
        warnings.append(f"平均句长 {avg_len} 字偏长，简报体实测中位 55 字，建议拆句。")

    # 背景段：引政策后是否解读（目的/导向/趋势）
    m_bg = re.search(r"(?ms)^##\s*一、.*?(?=^##\s|\Z)", raw)
    if m_bg:
        bg = m_bg.group(0)
        if "《" in bg:
            read_marks = sum(bg.count(k) for k in
                             ("目的在于", "旨在", "表明", "凸显", "趋势", "导向", "意味着", "指向"))
            metrics.append(("背景政策解读", str(read_marks)))
            if read_marks < 3:
                warnings.append(
                    "背景段引用政策后缺少解读：应说明文件目的、政策导向与趋势，并收回到本文主题"
                    "（见 style-guide 2.3.10）。")

    # 句式：对举式口语表达
    for m in re.finditer(r"不是[^。；！？]{1,20}(而是|，而是)", clean_body):
        warnings.append(
            "出现「不是……而是……」句式：%s…，公文宜改为判断句直陈。" % clean_body[m.start(): m.start()+24])

    # 标题形态：慎用"对……的……思考"
    fm = re.match(r"^---\s*\n(.*?)\n---", raw, re.S)
    fm_title = ""
    if fm:
        mt = re.search(r"^title:\s*(.+)$", fm.group(1), re.M)
        if mt:
            fm_title = mt.group(1).strip().strip('"').strip("'")
    first_line = next((l.strip() for l in raw.splitlines() if l.strip() and not l.startswith("---")), "")
    title_text = fm_title or first_line.lstrip("#").strip()
    if title_text.startswith("对") and ("的思考" in title_text or "的研究" in title_text):
        warnings.append(
            f"标题「{title_text}」为“关于式”结构，可考虑改为“X 及 Y”或对仗式，见 style-guide 2.3.0。")

    l1 = [t for lv, t in headings if lv == 2]
    l2 = [t for lv, t in headings if lv == 3]
    metrics.append(("一级标题数", str(len(l1))))
    metrics.append(("二级标题数", str(len(l2))))

    # 简报体专项（依据 30 篇内审简报实测）
    editor_text = ""
    if args.genre == "jianbao":
        editor_text = next((p for p in paragraphs if p.startswith("编者按")), "")
        if not editor_text:
            failures.append("简报体缺少「编者按」。模板 30/30 篇都有，需写清背景、范围、主要发现、对读者的要求。")
        else:
            editor_body = re.sub(r"^编者按[：:]?", "", editor_text)
            editor_len = sum(1 for ch in editor_body if 0x4E00 <= ord(ch) <= 0x9FFF)
            metrics.append(("编者按字数", str(editor_len)))
            if not 40 <= editor_len <= 320:
                warnings.append(f"编者按 {editor_len} 字，模板实测中位 90 字（34—239），建议压到 60—200 字。")
        if not 2 <= len(l1) <= 4:
            failures.append(f"一级标题 {len(l1)} 个，简报体要求 2—4 个（模板中位 3 个）。")
    elif "编者按" in raw[:400]:
        metrics.append(("编者按", "有"))
    if l1:
        bad = [t for t in l1 if "关于" in t or t.endswith("？") or t.endswith("?")]
        for t in bad:
            warnings.append(f"一级标题「{t}」是「关于……」或问句，简报体多用名词性/动宾短语。")

    # 每个一级下的二级数量（模板多为 2—4 个）
    per_h1: list[list] = []
    for block in blocks:
        if block[0] == "h":
            _, level, text = block
            if level == 2:
                per_h1.append([text, 0])
            elif level == 3 and per_h1:
                per_h1[-1][1] += 1
    if per_h1:
        metrics.append(("二级分布", "/".join(str(n) for _, n in per_h1)))
        for text, n in per_h1:
            if n == 0 and len(per_h1) > 1:
                warnings.append(f"一级标题「{text}」下没有二级标题，模板多数每节 2—4 个。")
            elif n > 5:
                warnings.append(f"一级标题「{text}」下有 {n} 个二级标题，偏多，模板多为 2—4 个。")

    # 二级标题是否写成"判断 + 具体表现"
    if l2:
        vague = [t for t in l2
                 if re.search(r"(问题分析|存在的问题|有关问题|情况分析|问题研究)$", t)
                 or t in {"问题", "现状", "分析", "建议"}]
        metric_hits = [t for t in l2 if ("，" in t or "表现为" in t or "、" in t)]
        metrics.append(("二级标题判断句", f"{len(metric_hits)}/{len(l2)}"))
        for t in vague:
            warnings.append(f"二级标题「{t}」过于空泛，建议改为「判断 + 具体表现」，如「内控不足，表现为决策失范」。")

    # 用户改稿偏好（2026-12-03 实测）
    if editor_text and re.search(r"[〔\[]20\d\d[〕\]]", editor_text):
        warnings.append("编者按里带具体文号，用户改稿时倾向删掉文号、只保留文件名。")
    section = ""
    method_titles: list[str] = []
    proposal_titles: list[str] = []
    for block in blocks:
        if block[0] != "h":
            continue
        _, level, text = block
        if level == 2:
            section = text
        elif level == 3:
            if "审计方法" in section or "审计思路" in section or "方法和思路" in section:
                method_titles.append(text)
            if "建议" in section or "对策" in section:
                proposal_titles.append(text)
    for title in method_titles:
        if "：" in title or ":" in title:
            warnings.append(f"审计方法类二级标题「{title}」带了冒号说明；用户改稿时倾向只留名称，如「（一）内控审计」。")
    for title in proposal_titles:
        if "、" in title.split("：")[0]:
            warnings.append(f"政策建议小标题「{title}」用顿号列举；用户改稿时倾向动宾对仗，如「明确制度标准，推动登记备案」。")

    # 案例密度：正文案例，或脚注形式案例（案例进脚注时正文只讲原理）
    case_hits = clean_body.count("例如") + clean_body.count("比如")
    footnote_hits = footnote_count
    metrics.append(("案例提示词", str(case_hits)))
    if footnote_hits:
        metrics.append(("脚注案例", str(footnote_hits)))
    if l2 and case_hits == 0 and footnote_hits == 0:
        warnings.append("全文没有案例：正文可用「例如」，或按脚注形式呈现（[^1] + 文末定义）。")

    long_paras = [i + 1 for i, p in enumerate(paragraphs) if len(p) > 300]
    if long_paras:
        warnings.append(f"第 {', '.join(map(str, long_paras[:5]))} 段超过 300 字，建议分段。")

    # 口号式表达
    slogan_hits: Counter[str] = Counter()
    for word in SLOGANS:
        n = clean_body.count(word)
        if n:
            slogan_hits[word] = n
    slogan_total = sum(slogan_hits.values())
    per_1000 = round(slogan_total / max(cjk, 1) * 1000, 1)
    metrics.append(("口号词密度", f"{per_1000} 次/千字"))
    if slogan_hits:
        metrics.append(("口号词明细", "、".join(f"{w}×{n}" for w, n in slogan_hits.most_common(6))))
    if per_1000 > 10:
        failures.append(f"口号式表达过密（{per_1000} 次/千字），建议改为事实与动作描述。")
    elif per_1000 > 5:
        warnings.append(f"口号式表达偏多（{per_1000} 次/千字），可再压缩。")

    # 口语化检测：重口语 1 分、轻口语 0.5 分，按千字密度判定
    heavy_hits: Counter[str] = Counter()
    light_hits: Counter[str] = Counter()
    for word in COLLOQUIAL_HEAVY:
        n = clean_body.count(word)
        if n:
            heavy_hits[word] = n
    for word in COLLOQUIAL_LIGHT:
        n = clean_body.count(word)
        if n:
            light_hits[word] = n
    colloquial_score = sum(heavy_hits.values()) + 0.5 * sum(light_hits.values())
    colloquial_density = round(colloquial_score / max(cjk, 1) * 1000, 1)
    metrics.append(("口语度", f"{colloquial_density} 分/千字"))
    if heavy_hits:
        metrics.append(("重口语明细", "、".join(f"{w}×{n}" for w, n in heavy_hits.most_common(5))))
    if light_hits:
        metrics.append(("轻口语明细", "、".join(f"{w}×{n}" for w, n in light_hits.most_common(5))))
    # 阈值来自 30 篇内审简报实测：中位 0.00，P90 0.42，最大 0.51（分/千字）
    if colloquial_density > 4:
        failures.append(
            f"口语化偏多（{colloquial_density} 分/千字，重口语 {sum(heavy_hits.values())} 处）："
            "范文实测中位 0、最大 0.51，请按 references/style-guide.md 的替换表改为书面表述。")
    elif colloquial_density > 1.5:
        warnings.append(
            f"有口语化倾向（{colloquial_density} 分/千字，范文最大 0.51），建议压缩到 1.5 以内。")
    # 口语句式检测：不查词，查结构。命中即提示（不否决），供人工复核。
    PATTERNS = [
        (r"(谁也不|谁都不|谁也没|没人|没有人|大家)[^。；！？]{0,12}(管|理|碰|愿意|在乎|敢|愿意碰)", "泛指主语＋口语动词"),
        (r"(?:^|[。；！？\n])\s*(这事|那事|这件事|那件事|这事儿|这些事|那些事|这么一)", "指代词开头"),
        (r"[^。！？；\n]{2,40}[吧呢啊嘛呗][。！？；\n]", "句末语气词"),
        (r"把[^。；！？]{0,18}给[^。；！？]{0,18}", "「把……给……」结构"),
        (r"[^。；！？]{2,20}的话[，。；！？]", "「……的话」条件句"),
        (r"挺[^。；！？]{0,10}的", "「挺……的」"),
        (r"(看看|试试|问问|想想|说说|听听|琢磨琢磨|商量商量)", "动词重叠"),
        (r"(啥|咋|咋办|咋样|干啥)", "方言口语词"),
    ]
    colloquial_sentences = []
    for pattern, label in PATTERNS:
        for m in re.finditer(pattern, clean_body):
            snippet = clean_body[max(0, m.start() - 12): m.end() + 12].replace("\n", " ")
            colloquial_sentences.append((label, snippet.strip()))
    if colloquial_sentences:
        metrics.append(("疑似口语句", str(len(colloquial_sentences))))
        if len(colloquial_sentences) >= 3:
            warnings.append(
                "疑似口语句式 %d 处（范文 30 篇零命中），八成是口语句，请逐条改写。" % len(colloquial_sentences))
        seen = set()
        for label, snippet in colloquial_sentences:
            key = (label, snippet[:20])
            if key in seen:
                continue
            seen.add(key)
            warnings.append(f"疑似口语句式（{label}）：…{snippet}…")
    else:
        metrics.append(("疑似口语句", "0"))
    # 中文标点规范（GB/T 15834—2011）
    punct_body = CITE.sub("", body_text)
    punct_body = re.sub(r"https?://\S+", "", punct_body)
    ascii_quotes = sum(punct_body.count(ch) for ch in ('"', "'"))
    ascii_punct = 0
    for m in re.finditer(r"[,;:?!()\.]", punct_body):
        i = m.start()
        prev = punct_body[i - 1] if i else ""
        nxt = punct_body[i + 1] if i + 1 < len(punct_body) else ""
        if re.match(r"[\u4e00-\u9fff]", prev or "") or re.match(r"[\u4e00-\u9fff]", nxt or ""):
            ascii_punct += 1
    metrics.append(("英文引号", str(ascii_quotes)))
    metrics.append(("英文标点", str(ascii_punct)))
    if ascii_quotes:
        failures.append(
            f"正文含 {ascii_quotes} 个英文引号，中文标点须用“”‘’；"
            "运行 python scripts/fix_punctuation.py <文件> --write 可批量转换。")
    if ascii_punct:
        failures.append(
            f"正文含 {ascii_punct} 个紧邻汉字的英文标点，应改为全角，例如 ，；：？！（）")

    # 数据句引用覆盖（在保留标记的句子上判断；人工定稿可跳过）
    if args.skip_citation:
        metrics.append(("引用核对", "已跳过（人工定稿无标记）"))
    else:
        data_sentences = [s for s in raw_sentences if re.search(r"[0-9０-９]", CITE.sub("", s))]
        cited = [s for s in data_sentences if CITE.search(s) or FOOTNOTE.search(s) or DOC_CITE.search(s)]
        coverage = round(len(cited) / len(data_sentences) * 100, 1) if data_sentences else 100.0
        metrics.append(("含数字句子", str(len(data_sentences))))
        metrics.append(("引用覆盖率", f"{coverage}%"))
        if data_sentences and coverage < 90:
            failures.append(f"含数字句子引用覆盖率 {coverage}%，低于 90%；请补充 [S#] 素材编号。")
        uncited = [s for s in data_sentences if not (CITE.search(s) or FOOTNOTE.search(s) or DOC_CITE.search(s))][:3]
        for s in uncited:
            warnings.append(f"未标注来源的数据句：{FOOTNOTE.sub('', CITE.sub('', s))[:40]}…")
    # 结构：三段式
    if len(headings) >= 3:
        joined = "\n".join(f"{t}" for _, t in headings)
        missing = []
        for name, words in CATEGORIES.items():
            if not any(w in joined for w in words):
                missing.append(name)
        if missing:
            failures.append(f"缺少「{'、'.join(missing)}」部分，未体现背景—分析—建议的写作逻辑。")
    else:
        warnings.append("层级标题少于 3 个，无法确认背景—分析—建议结构，请人工核对。")

    # 建议部分的可操作性（只看「建议/对策」一级标题之后的段落）
    suggestion_mode = False
    suggestion_paras: list[str] = []
    for block in blocks:
        if block[0] == "h":
            _, level, text = block
            if level == 2:
                suggestion_mode = any(w in text for w in CATEGORIES["建议"])
        elif suggestion_mode:
            suggestion_paras.append(block[1])
    def _strip_ordinal(text: str) -> str:
        return re.sub(r"^([一二三四五六七八九十]是|首先|其次|再次|最后)[，、]?\s*", "", text.lstrip())

    def _is_action(text: str) -> bool:
        # 段内以「一是/二是……」分条，或段首即是动作词，都算动作句
        if re.search(r"[一二三四五六七八九十]是", text):
            return True
        return _strip_ordinal(text).startswith(tuple(ACTION_VERBS))

    action_hits = sum(1 for p in suggestion_paras if _is_action(p))
    metrics.append(("建议段动作开头", f"{action_hits}/{len(suggestion_paras)}"))
    if suggestion_paras and action_hits / len(suggestion_paras) < 0.5:
        warnings.append("建议部分以「建议/要/应/需」等动作开头的段落偏少，表述可能偏空。")

    # 大纲符合度：用户给的节点必须都成文
    if args.outline:
        outline_file = Path(args.outline)
        if not outline_file.exists():
            failures.append(f"找不到大纲文件：{outline_file}")
        else:
            raw_nodes: list[tuple[int, str]] = []
            for line in outline_file.read_text(encoding="utf-8-sig").splitlines():
                m = HEADING.match(line.strip())
                if m:
                    raw_nodes.append((len(m.group(1)), m.group(2).strip()))
            has_h2 = any(level == 2 for level, _ in raw_nodes)
            wanted = {2, 3} if has_h2 else {1, 2, 3}
            outline_nodes = [(level, text) for level, text in raw_nodes if level in wanted]
            draft_heads = [norm_heading(t) for _, t in headings]
            missing_top, missing_sub = [], []
            for level, text in outline_nodes:
                key = norm_heading(text)
                if any(key in h or h in key for h in draft_heads if h):
                    continue
                (missing_top if level <= 2 else missing_sub).append(text)
            total = len(outline_nodes)
            covered = total - len(missing_top) - len(missing_sub)
            if total:
                metrics.append(("大纲节点", f"{covered}/{total}"))
                metrics.append(("大纲覆盖率", f"{round(covered / total * 100, 1)}%"))
            for text in missing_top:
                failures.append(f"大纲节点未成文：{text}")
            for text in missing_sub:
                failures.append(f"大纲子节点未成文：{text}")

    # 素材核对
    material_status: dict[str, str] = {}
    if args.materials:
        material_status = parse_materials(Path(args.materials))
        metrics.append(("素材清单条目", str(len(material_status))))
        refs = sorted({int(m) for m in CITE.findall(raw)})
        metrics.append(("引用素材编号", "、".join(f"S{r}" for r in refs) if refs else "无"))
        if not refs and footnote_count:
            metrics.append(("引用方式", f"脚注 {footnote_count} 条"))
        if not material_status:
            failures.append("未能从素材清单解析出条目，请检查表格表头是否含「编号」「核实状态」。")
        else:
            unknown = [r for r in refs if str(r) not in material_status]
            if unknown:
                failures.append(f"引用了清单中不存在的素材：{'、'.join(f'S{r}' for r in unknown)}。")
            unconfirmed = [
                r for r in refs
                if str(r) in material_status and not material_status[str(r)].startswith("已确认")
            ]
            if unconfirmed:
                names = "、".join(f"S{r}({material_status[str(r)]})" for r in unconfirmed)
                failures.append(f"引用了未经人工确认的素材：{names}。")
            unused = [] if footnote_count else [k for k in material_status if k not in {str(r) for r in refs}]
            if unused:
                warnings.append(f"素材清单中有 {len(unused)} 条未被引用：{'、'.join('S' + k for k in unused[:8])}。")

    # 结论
    print(f"\n质量检查：{path.name}\n")
    print("【指标】")
    width = max(len(k) for k, _ in metrics)
    for k, v in metrics:
        print(f"  {k:<{width}}  {v}")

    print("\n【检查项】")
    if failures:
        for item in failures:
            print(f"  [FAIL] {item}")
    else:
        print("  [PASS] 硬性检查全部通过")
    if warnings:
        for item in warnings:
            print(f"  [WARN] {item}")
    else:
        print("  [PASS] 无提示项")

    if failures:
        print(f"\n结论：不通过（{len(failures)} 项硬性问题，{len(warnings)} 项提示）。")
        return 1
    if warnings and args.strict:
        print(f"\n结论：严格模式下不通过（{len(warnings)} 项提示）。")
        return 1
    print(f"\n结论：通过（{len(warnings)} 项提示）。可进入排版与人工终审。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
