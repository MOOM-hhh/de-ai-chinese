#!/usr/bin/env python3
"""
audit_ai_tells.py — 中文文本与 PPTX“AI 味”病灶静态检测脚本（零第三方依赖）

支持格式：.pptx / .docx / .md / .txt
检测项：
  1. AI 高频套话、翻译腔与公文黑话（如：赋能、困局、现实边界、固有约束、理性适配、系统解剖、裹挟、周而复始等）
  2. 客话式/金句式/设问式标题（带句号的感慨标题、反问标题、“没有…只有…”“可以…不会消失”等模板）
  3. 标题盘点凑数癖（多处标题出现“四个/四类/三大/五项”等计数词）
  4. 看板式单列大字号数字（PPTX 中 >=28pt 的孤立数字/百分比/年份/速度框，或标题尾缀“/ 24 秒”）
  5. 装饰性双引号滥用（单页/单段多处双引号自造概念或自引金句）
  6. 同页/同段高频词重复 & 生成痕迹残留（如“AI 概念示意”）
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, asdict

AI_BUZZWORDS = [
    "赋能", "抓手", "闭环", "全链路", "链路", "场域", "生态位", "心智",
    "困局", "表层困局", "破局", "解法", "底层逻辑", "顶层设计", "方法论",
    "现实边界", "工程边界", "固有约束", "理性适配", "精准匹配", "放之四海皆准",
    "万能技术", "万能方案", "系统解剖", "核心模块", "如何协同", "定性对照",
    "普适方案", "审慎选型", "全周期视角", "厘清", "承担主体", "裹挟",
    "周而复始", "悄然", "重塑", "范式", "维度", "矩阵",
]

APHORISM_PATTERNS = [
    (re.compile(r"没有.*只有.*"), "“没有…只有…”金句模板"),
    (re.compile(r"(虽然|可以|即便).*(却|但|不会消失|依然)"), "转折感慨式客话标题"),
    (re.compile(r"换来了什么[？?]"), "设问式客话标题"),
    (re.compile(r"如何协同[？?]"), "设问式客话标题"),
    (re.compile(r"(重点看|先问清|先把.*算清楚)"), "说教/过渡水词"),
]

COUNTING_TITLE_RE = re.compile(r"[两三四五六七八九十2-9]\s*[大个类项条重种步](?:核心|关键|日常|现实|主要)?")
QUOTE_PAIR_RE = re.compile(r"“([^”]{1,30})”")
BIG_NUMBER_RE = re.compile(
    r"^\s*(?:约减|约增|高达|超|近|约)?\s*[\d,.]+\s*(?:%|km/h|m/s|倍|年|万|亿|秒|分钟|小时|户|吨)?\s*$",
    re.IGNORECASE,
)
ORDINAL_TWO_DIGIT_RE = re.compile(r"^\s*0?[1-9]|1[0-2]\s*$")
HAS_UNIT_OR_YEAR_RE = re.compile(r"(?:%|km/h|m/s|倍|年|万|亿|秒|分钟|小时|户|吨|^(?:19|20)\d{2}$)", re.IGNORECASE)
DURATION_SUFFIX_RE = re.compile(r"[/｜|·]\s*\d+\s*(?:秒|分钟|s|min)\b", re.IGNORECASE)
ARTIFACT_TRACE_RE = re.compile(r"(AI\s*概念示意|AI\s*生成|由\s*AI\s*辅助)")


@dataclass
class Finding:
    location: str
    category: str
    detail: str
    snippet: str


def extract_pptx_units(path: str):
    """Return list of slide dicts: {index, texts: [{text, max_pt, is_title}]}"""
    ns = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    units = []
    with zipfile.ZipFile(path, "r") as z:
        slide_files = sorted(
            [f for f in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", f)],
            key=lambda x: int(re.search(r"(\d+)", x).group(1)),
        )
        for idx, sf in enumerate(slide_files, 1):
            root = ET.fromstring(z.read(sf))
            items = []
            for sp in root.findall(".//p:sp", ns):
                tx = sp.find("p:txBody", ns)
                if tx is None:
                    continue
                off = sp.find("p:spPr/a:xfrm/a:off", ns)
                y_emu = int(off.attrib.get("y", "9999999")) if off is not None else 9999999
                paras = []
                max_sz = 0
                for p in tx.findall("a:p", ns):
                    p_txt = []
                    for r in p.findall("a:r", ns):
                        rpr = r.find("a:rPr", ns)
                        if rpr is not None and "sz" in rpr.attrib:
                            try:
                                max_sz = max(max_sz, int(rpr.attrib["sz"]) / 100.0)
                            except ValueError:
                                pass
                        t = r.find("a:t", ns)
                        if t is not None and t.text:
                            p_txt.append(t.text)
                    if p_txt:
                        paras.append("".join(p_txt))
                full_text = "\n".join(paras).strip()
                if not full_text:
                    continue
                is_title = (max_sz >= 26.0 and y_emu < 2500000) or (max_sz >= 30.0 and y_emu < 3200000)
                items.append({"text": full_text, "max_pt": max_sz, "is_title": is_title, "y_emu": y_emu})
            units.append({"label": f"Slide {idx}", "items": items})
    return units


def extract_docx_units(path: str):
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    units = []
    with zipfile.ZipFile(path, "r") as z:
        root = ET.fromstring(z.read("word/document.xml"))
        for idx, p in enumerate(root.findall(".//w:p", ns), 1):
            p_style = p.find("w:pPr/w:pStyle", ns)
            style_val = p_style.attrib.get(f"{{{ns['w']}}}val", "") if p_style is not None else ""
            txt = "".join(t.text for t in p.findall(".//w:t", ns) if t.text).strip()
            if not txt:
                continue
            is_title = "Heading" in style_val or "Title" in style_val or len(txt) <= 28 and idx == 1
            units.append({
                "label": f"Para {idx}",
                "items": [{"text": txt, "max_pt": 28.0 if is_title else 12.0, "is_title": is_title, "y_emu": 0}],
            })
    return units


def extract_text_units(path: str):
    with open(path, "r", encoding="utf-8") as f:
        content = f.read()
    blocks = re.split(r"\n\s*\n", content)
    units = []
    for idx, blk in enumerate(blocks, 1):
        blk = blk.strip()
        if not blk:
            continue
        lines = blk.splitlines()
        items = []
        for ln in lines:
            s = ln.strip()
            if not s:
                continue
            is_heading = s.startswith("#")
            clean = re.sub(r"^#+\s*", "", s)
            items.append({"text": clean, "max_pt": 28.0 if is_heading else 12.0, "is_title": is_heading, "y_emu": 0})
        if items:
            units.append({"label": f"Block {idx}", "items": items})
    return units


def audit_units(units) -> list[Finding]:
    findings: list[Finding] = []
    counting_titles = []

    functional_stop = {
        "可以", "可能", "需要", "通过", "进行", "以及", "由于", "因此", "其中", "目前",
        "主要", "部分", "分别", "不同", "相关", "支持", "提供", "使用", "管理", "建设",
        "运行", "系统", "技术", "方案", "情况", "条件", "方式", "过程", "方面", "问题",
        "已经", "同时", "并且", "但是", "或者", "另外", "所以", "关于", "对于", "按照",
        "根据", "结合", "基于", "采用", "实现", "用于", "包含", "包括", "属于", "位于",
        "来自", "参考", "详见", "示意", "单位", "以下", "以上", "左右", "前后", "之间",
    }
    doc_topics: set[str] = set()
    if len(units) >= 4:
        unit_term_df: Counter[str] = Counter()
        for u in units:
            u_txt = "\n".join(it["text"] for it in u["items"])
            seen_in_u = set()
            for ch in re.findall(r"[\u4e00-\u9fff]{2,}", u_txt):
                for n in (2, 3, 4):
                    for i in range(len(ch) - n + 1):
                        seen_in_u.add(ch[i : i + n])
            for w in seen_in_u:
                unit_term_df[w] += 1
        min_df = max(3, len(units) // 3)
        doc_topics = {w for w, df in unit_term_df.items() if df >= min_df} - set(AI_BUZZWORDS)
    stop_words = functional_stop | doc_topics

    for unit in units:
        loc = unit["label"]
        all_unit_text = "\n".join(it["text"] for it in unit["items"])

        # 1. Buzzwords
        for bw in AI_BUZZWORDS:
            if bw in all_unit_text:
                findings.append(Finding(loc, "AI高频套话/黑话", f"命中词：{bw!r}", bw))

        # 2. Artifact trace
        m_art = ARTIFACT_TRACE_RE.search(all_unit_text)
        if m_art:
            findings.append(Finding(loc, "生成痕迹外露", "页面含 AI 生成提示字样", m_art.group(0)))

        # 3. Per-item checks (titles & giant numbers)
        quote_matches = QUOTE_PAIR_RE.findall(all_unit_text)
        if len(quote_matches) >= 2:
            findings.append(
                Finding(loc, "双引号滥用", f"同一单元出现 {len(quote_matches)} 处双引号词汇", "、".join(quote_matches[:4]))
            )

        for it in unit["items"]:
            txt = it["text"]
            flat = txt.replace("\n", " ").strip()
            pt = it["max_pt"]

            # Duration suffix in heading like "/ 24 秒"
            if pt >= 16.0 and DURATION_SUFFIX_RE.search(flat):
                findings.append(Finding(loc, "元数据外露数字", "小标题末尾硬挂时长数字", flat))

            # Giant isolated number KPI callout (ignore simple 2-digit section ordinals 01..12 below 32pt)
            if pt >= 28.0 and BIG_NUMBER_RE.match(flat):
                if not (ORDINAL_TWO_DIGIT_RE.fullmatch(flat) and not HAS_UNIT_OR_YEAR_RE.search(flat) and pt < 32.0):
                    findings.append(Finding(loc, "看板式单列大数字", f"{pt:.0f}pt 超大字号孤立数字", flat))

            if it["is_title"]:
                title_head = txt.splitlines()[0].strip() if "\n" in txt else flat
                if flat.endswith("。") and len(flat) <= 45 and "\n" not in txt:
                    findings.append(Finding(loc, "客话/金句式标题", "大标题以句号结尾，疑似整句感慨或正确的废话", flat))
                elif "\n" in txt and txt.replace("\n", "").endswith("。") and len(flat) <= 36:
                    findings.append(Finding(loc, "客话/金句式标题", "大标题以句号结尾，疑似整句感慨或正确的废话", flat))
                if title_head.endswith("？") or title_head.endswith("?") or flat.endswith("？") or flat.endswith("?"):
                    findings.append(Finding(loc, "设问式客话标题", "章节标题使用设问句", flat))
                for pat, desc in APHORISM_PATTERNS:
                    if pat.search(flat):
                        findings.append(Finding(loc, "客话/金句式标题", desc, flat))
                if QUOTE_PAIR_RE.search(flat) and not loc.endswith("1"):
                    findings.append(Finding(loc, "标题自造引号概念", "非封面标题含双引号比喻词", flat))
                if COUNTING_TITLE_RE.search(flat):
                    counting_titles.append((loc, flat))
            else:
                for pat, desc in APHORISM_PATTERNS:
                    if pat.search(flat):
                        findings.append(Finding(loc, "客套过渡水词", desc, flat))

        # 4. Same-slide / same-block content word repetition
        cjk_chunks = re.findall(r"[\u4e00-\u9fff]{2,}", all_unit_text)
        ngram_counts: Counter[str] = Counter()
        for chunk in cjk_chunks:
            for n in (4, 3, 2):
                for i in range(len(chunk) - n + 1):
                    w = chunk[i : i + n]
                    if w in stop_words:
                        continue
                    ngram_counts[w] += 1
        reported_words = []
        for w, cnt in ngram_counts.most_common():
            if cnt >= 4:
                if any(w in rw or rw in w for rw in reported_words):
                    continue
                reported_words.append(w)
                findings.append(Finding(loc, "同页高频词重复", f"词组“{w}”在同一页/段重复 {cnt} 次", w))

    if len(counting_titles) >= 2:
        for loc, flat in counting_titles:
            findings.append(Finding(loc, "标题盘点凑数癖", f"全篇共 {len(counting_titles)} 处标题使用“X个/X类/X项”计数结构", flat))

    return findings


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="检测中文文档与 PPTX 中的 AI 味病灶")
    parser.add_argument("path", help="待检测文件路径 (.pptx / .docx / .md / .txt)")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出检测结果")
    args = parser.parse_args()

    ext = os.path.splitext(args.path)[1].lower()
    if ext == ".pptx":
        units = extract_pptx_units(args.path)
    elif ext == ".docx":
        units = extract_docx_units(args.path)
    else:
        units = extract_text_units(args.path)

    findings = audit_units(units)

    if args.json:
        print(json.dumps([asdict(f) for f in findings], ensure_ascii=False, indent=2))
        return

    print(f"文件: {args.path}")
    print(f"检测单元数: {len(units)} | 命中疑似 AI 味病灶: {len(findings)} 处")
    print("-" * 60)
    if not findings:
        print("未检出明显 AI 套话、客话标题、孤立看板大数字或高频词堆砌。")
        return

    for f in findings:
        print(f"[{f.location}] {f.category} — {f.detail}")
        print(f"    原文: {f.snippet}")


if __name__ == "__main__":
    main()
