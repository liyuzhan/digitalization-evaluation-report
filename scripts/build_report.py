#!/usr/bin/env python3
"""Build the evaluation report from a template, mapped data, images, and project config."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image


BASE_TITLES = [
    "1.网络建设", "2.设备数字化", "3.设备联网", "4.数据采集", "5.信息系统",
    "6.网络安全", "7.数据安全", "8.规划实施", "9.管理机制", "10.人才建设",
    "11.资金保障", "12.绿色低碳", "13.产品质量", "14.市场表现", "15.价值效益",
]
SCENARIO_TITLES = [
    "1.产品设计", "2.工艺设计", "3.营销管理", "4.售后服务", "5.计划排程",
    "6.生产管控", "7.质量管理", "8.设备管理", "9.安全生产", "10.能耗管理",
    "11.采购管理", "12.仓储物流", "13.财务管理", "14.人力资源", "15.协同办公",
    "16.决策支持",
]
GRADE_DISPLAY = {
    "一级": "一级（初始级）",
    "二级": "二级（规范级）",
    "三级": "三级（集成级）",
    "四级": "四级（协同级）",
}


def fmt_score(value: float) -> str:
    text = f"{value:.4f}".rstrip("0").rstrip(".")
    return text if text else "0"


def replace_text_span(paragraph, old: str, new: str) -> None:
    runs, full = paragraph.runs, "".join(r.text for r in paragraph.runs)
    start = full.find(old)
    if start < 0:
        raise ValueError(f"Text span not found: {old!r}")
    end, offset = start + len(old), 0
    start_run = end_run = None
    start_off = end_off = 0
    for run in runs:
        n = len(run.text)
        if start_run is None and offset <= start < offset + n:
            start_run, start_off = run, start - offset
        if end_run is None and offset < end <= offset + n:
            end_run, end_off = run, end - offset
            break
        offset += n
    if start_run is None or end_run is None:
        raise ValueError(f"Unable to map span: {old!r}")
    if start_run is end_run:
        txt = start_run.text
        start_run.text = txt[:start_off] + new + txt[end_off:]
        return
    start_run.text = start_run.text[:start_off] + new
    seen = False
    for run in runs:
        if run is start_run:
            seen = True
            continue
        if not seen:
            continue
        if run is end_run:
            run.text = run.text[end_off:]
            break
        run.text = ""


def replace_simple(paragraph, text: str) -> None:
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    first = paragraph.runs[0]
    first.text = text
    for run in paragraph.runs[1:]:
        parent = run._r.getparent()
        if parent is not None:
            parent.remove(run._r)


def replace_numeric_runs(paragraph, values: list[float], indices: list[int] | None = None) -> None:
    candidates = [
        run for run in paragraph.runs
        if re.search(r"\d+(?:\.\d+)?", run.text) and run.underline is True
    ]
    selected = candidates if indices is None else [candidates[i] for i in indices]
    if len(selected) != len(values):
        raise ValueError(
            f"Expected {len(values)} formatted numeric runs, found {len(selected)} in {paragraph.text!r}"
        )
    for run, value in zip(selected, values):
        run.text = re.sub(r"\d+(?:\.\d+)?", fmt_score(value), run.text, count=1)


def set_run_font(run, name: str, size_pt: float, bold: bool | None = None) -> None:
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{attr}"), name)
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold


def apply_fangsong(paragraph, size_pt: float) -> None:
    for run in paragraph.runs:
        set_run_font(run, "仿宋_GB2312", size_pt)


def insert_plain_before(anchor, text: str):
    p = anchor.insert_paragraph_before()
    p.add_run(text)
    return p


def insert_labeled_before(anchor, label: str, value: str):
    p = anchor.insert_paragraph_before()
    run = p.add_run(label)
    run.bold = True
    p.add_run(value)
    return p


def insert_basis_before(anchor, value: str):
    p = anchor.insert_paragraph_before()
    label = p.add_run("判定依据：")
    set_run_font(label, "仿宋_GB2312", 16, True)
    run = p.add_run(value)
    set_run_font(run, "仿宋_GB2312", 16, False)
    ppr = p._p.get_or_add_pPr()
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.append(spacing)
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLine"), "640")
    ind.set(qn("w:firstLineChars"), "200")
    return p


def insert_effect_calculation_before(anchor, text: str):
    p = anchor.insert_paragraph_before()
    run = p.add_run(text)
    set_run_font(run, "仿宋_GB2312", 16)
    ppr = p._p.get_or_add_pPr()
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.append(spacing)
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLine"), "640")
    ind.set(qn("w:firstLineChars"), "200")
    return p


def set_scenario_desc(cell, text: str) -> None:
    p = cell.paragraphs[0]
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)
    prefix = next((x for x in ("原有场景", "改造场景") if text.startswith(x)), "")
    if prefix:
        run = p.add_run(prefix)
        set_run_font(run, "仿宋_GB2312", 10.5, True)
        text = text[len(prefix) :]
    run = p.add_run(text)
    set_run_font(run, "仿宋_GB2312", 10.5, False)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def insert_image_before(anchor, path: Path) -> None:
    with Image.open(path) as im:
        w, h = im.size
    scale = min(5.65 / w, 6.65 / h)
    p = anchor.insert_paragraph_before()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ppr = p._p.get_or_add_pPr()
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.append(spacing)
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    for attr in (
        "left", "leftChars", "right", "rightChars",
        "firstLine", "firstLineChars", "hanging", "hangingChars",
    ):
        ind.set(qn(f"w:{attr}"), "0")
    p.add_run().add_picture(str(path), width=Inches(w * scale), height=Inches(h * scale))


def insert_items(anchor, items: list[dict], image_dir: Path) -> None:
    i = 0
    while i < len(items):
        item = items[i]
        if item["type"] == "text":
            i += 1
            continue
        if item["type"] == "missing_image":
            insert_plain_before(anchor, item["caption"])
            i += 1
            continue
        group, j = [item], i + 1
        while (
            j < len(items)
            and items[j]["type"] == "image"
            and items[j]["source_paragraph"] == item["source_paragraph"]
            and items[j]["caption"] == item["caption"]
        ):
            group.append(items[j])
            j += 1
        if item.get("caption"):
            insert_plain_before(anchor, item["caption"])
        for x in group:
            insert_image_before(anchor, image_dir / x["file"])
        i = j


def apply_ch2_format(paragraph, text: str, page_break_after: bool = False) -> None:
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)
    run = paragraph.add_run(text)
    set_run_font(run, "仿宋_GB2312", 16)
    paragraph.style = "Normal"
    ppr = paragraph._p.get_or_add_pPr()
    for tag in ("w:outlineLvl", "w:numPr"):
        for node in list(ppr.findall(qn(tag))):
            ppr.remove(node)
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.append(spacing)
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    for attr in ("left", "leftChars", "right", "rightChars", "hanging", "hangingChars"):
        if ind.get(qn(f"w:{attr}")) is not None:
            del ind.attrib[qn(f"w:{attr}")]
    ind.set(qn("w:firstLine"), "640")
    ind.set(qn("w:firstLineChars"), "200")
    if page_break_after:
        paragraph.add_run().add_break(WD_BREAK.PAGE)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True, type=Path)
    ap.add_argument("--data", required=True, type=Path)
    ap.add_argument("--images", required=True, type=Path)
    ap.add_argument("--config", required=True, type=Path)
    ap.add_argument("--output", required=True, type=Path)
    args = ap.parse_args()

    data = json.loads(args.data.read_text("utf-8"))
    config = json.loads(args.config.read_text("utf-8"))
    doc = Document(args.template.resolve())
    orig = list(doc.paragraphs)
    texts = [p.text.strip() for p in orig]

    def first(pred, label):
        for i, p in enumerate(orig):
            if pred(p):
                return i
        raise ValueError(f"Template paragraph not found: {label}")

    def next_index(start, pred):
        for i in range(start + 1, len(orig)):
            if pred(orig[i]):
                return i
        raise ValueError("Next template paragraph not found")

    # Cover and fixed narrative slots.
    replace_text_span(orig[first(lambda p: p.text.strip() == "XXX", "cover company")], "XXX", config["company"])
    report_p = orig[first(lambda p: p.text.startswith("报告日期："), "report date")]
    replace_text_span(report_p, re.search(r"\d{4}年XX月XX日", report_p.text).group(0), config["report_date"])

    ch21_head = first(lambda p: p.text.strip().startswith("2.1"), "2.1 heading")
    ch21_body_idx = next_index(ch21_head, lambda p: p.text.strip() == "两段固定一页纸")
    ch22_head = first(lambda p: p.text.strip().startswith("2.2"), "2.2 heading")
    ch22_body_idx = next_index(ch22_head, lambda p: not p.text.strip())
    apply_ch2_format(orig[ch21_body_idx], config["ch2_21"])
    apply_ch2_format(orig[ch22_body_idx], config["ch2_22"], page_break_after=True)
    for idx in (ch21_head, ch21_body_idx, ch22_head):
        orig[idx].paragraph_format.keep_with_next = True

    onsite = orig[first(lambda p: "到访XXX" in p.text, "3.1.2 company")]
    replace_text_span(onsite, "XXX", config["company"])

    totals = data["totals"]
    overall_short = str(totals["overall_level"])[:2]
    overall_display = GRADE_DISPLAY.get(overall_short, str(totals["overall_level"]))
    scenario_level = str(totals["scenario_level"])

    p32 = orig[first(lambda p: "最终确定企业数字化水平处于XX水平" in p.text, "3.2")]
    for old, new in (
        ("处于XX水平", f"处于{overall_display}水平"),
        ("评分总分为XX分", f"评分总分为{fmt_score(totals['base_score'])}分"),
        ("判定为XX。", f"判定为{scenario_level}。"),
        ("总体处于XXX。", f"总体处于{overall_display}。"),
    ):
        replace_text_span(p32, old, new)

    # Chapter 4: numeric replacements preserve original run formatting.
    s = [round(float(x["score"]), 4) for x in data["base"]]
    p41 = orig[first(lambda p: p.text.startswith("企业数字化基础得分为"), "4.1")]
    replace_numeric_runs(p41, [sum(s[:7]), sum(s[:3]), s[3], s[4], sum(s[5:7])])
    p42 = orig[first(lambda p: p.text.startswith("企业数字化管理得分为"), "4.2")]
    replace_numeric_runs(p42, [sum(s[7:11]), sum(s[7:9]), sum(s[9:11])])
    p43_total = orig[first(lambda p: p.text.startswith("企业数字化成效得分为"), "4.3 total")]
    replace_numeric_runs(p43_total, [sum(s[11:15])], indices=[0])
    p43_parts = orig[first(lambda p: p.text.startswith("其中，在绿色低碳方面评测得分"), "4.3 parts")]
    replace_numeric_runs(p43_parts, [s[11], s[12], s[13] + s[14]])
    p44 = orig[first(lambda p: "企业数字化经营等级为XX" in p.text, "4.4")]
    replace_text_span(p44, "XX", scenario_level)

    # Locate tables semantically.
    rating_tables = [
        t for t in doc.tables
        if len(t.rows) == 6 and "要求（同时满足）" in t.cell(0, 0).text + t.cell(0, 1).text
    ]
    rating = rating_tables[-1]
    for row in rating.rows[2:]:
        if overall_short in row.cells[0].text:
            for cell in row.cells:
                if not cell.text.strip().startswith("☑"):
                    replace_simple(cell.paragraphs[0], "☑ " + cell.text.strip())

    score_table = next(t for t in doc.tables if t.cell(0, 0).text.strip() == "综合得分")
    total = fmt_score(totals["base_score"])
    values = [
        (total, fmt_score(sum(s[:7])), fmt_score(sum(s[:3])), fmt_score(s[0])),
        (total, fmt_score(sum(s[:7])), fmt_score(sum(s[:3])), fmt_score(s[1])),
        (total, fmt_score(sum(s[:7])), fmt_score(sum(s[:3])), fmt_score(s[2])),
        (total, fmt_score(sum(s[:7])), fmt_score(s[3]), fmt_score(s[3])),
        (total, fmt_score(sum(s[:7])), fmt_score(s[4]), fmt_score(s[4])),
        (total, fmt_score(sum(s[:7])), fmt_score(sum(s[5:7])), fmt_score(s[5])),
        (total, fmt_score(sum(s[:7])), fmt_score(sum(s[5:7])), fmt_score(s[6])),
        (total, fmt_score(sum(s[7:11])), fmt_score(sum(s[7:9])), fmt_score(s[7])),
        (total, fmt_score(sum(s[7:11])), fmt_score(sum(s[7:9])), fmt_score(s[8])),
        (total, fmt_score(sum(s[7:11])), fmt_score(sum(s[9:11])), fmt_score(s[9])),
        (total, fmt_score(sum(s[7:11])), fmt_score(sum(s[9:11])), fmt_score(s[10])),
        (total, fmt_score(sum(s[11:15])), fmt_score(s[11]), fmt_score(s[11])),
        (total, fmt_score(sum(s[11:15])), fmt_score(s[12]), fmt_score(s[12])),
        (total, fmt_score(sum(s[11:15])), fmt_score(sum(s[13:15])), fmt_score(s[13])),
        (total, fmt_score(sum(s[11:15])), fmt_score(sum(s[13:15])), fmt_score(s[14])),
    ]
    for r, row_vals in enumerate(values, 1):
        for c, val in zip((0, 2, 4, 6), row_vals):
            replace_simple(score_table.cell(r, c).paragraphs[0], val)

    scenario_table = next(
        t for t in doc.tables if len(t.rows) == 17 and "产品设计" in t.cell(1, 1).text
    )
    for i, scenario in enumerate(data["scenarios"], 1):
        replace_simple(scenario_table.cell(i, 2).paragraphs[0], scenario["level"])
        set_scenario_desc(scenario_table.cell(i, 3), scenario["summary"])

    # Base 15 sections: locate field paragraphs after each heading.
    base_anchors = {}
    for title in BASE_TITLES:
        h = first(lambda p, t=title: p.text.strip() == t, title)
        anchor = next(
            i for i in range(h + 1, len(orig))
            if orig[i].style.name.startswith("Heading") or any(orig[j].text.strip() == title for j in range(i, i))
        )
        base_anchors[title] = (h, anchor)

    for title, section in zip(BASE_TITLES, data["base"]):
        h, anchor = base_anchors[title]
        opt = next(i for i in range(h + 1, anchor) if orig[i].text.strip().startswith("具体选项"))
        score = next(i for i in range(h + 1, anchor) if orig[i].text.strip().startswith("得分"))
        proof = next(i for i in range(h + 1, anchor) if orig[i].text.strip().startswith("证明材料"))
        for i in range(proof + 1, anchor):
            if not orig[i].text.strip():
                parent = orig[i]._p.getparent()
                if parent is not None:
                    parent.remove(orig[i]._p)
        choices = "；".join(x["label"] for x in section["choices"])
        replace_simple(orig[opt], "具体选项：")
        orig[opt].add_run(choices)
        apply_fangsong(orig[opt], 16)
        replace_simple(orig[score], "得分：")
        orig[score].add_run(fmt_score(section["score"]))
        replace_simple(orig[proof], "证明材料：")
        calculation = (data.get("effect_calculations") or {}).get(section["name"])
        if calculation:
            insert_effect_calculation_before(orig[anchor], calculation)
        insert_items(orig[anchor], section["items"], args.images.resolve())

    # 16 scenarios: only level, basis, image titles/images.
    scenario_anchors = {}
    for title in SCENARIO_TITLES:
        h = first(lambda p, t=title: p.text.strip() == t, title)
        if h + 1 >= len(orig):
            raise ValueError(f"No anchor after {title}")
        scenario_anchors[title] = (h, h + 1)
    for title, scenario in zip(SCENARIO_TITLES, data["scenarios"]):
        h, anchor = scenario_anchors[title]
        insert_labeled_before(orig[anchor], "判定等级：", scenario["level"])
        insert_basis_before(orig[anchor], scenario["definition"])
        insert_items(orig[anchor], scenario["items"], args.images.resolve())

    expected_images = sum(
        1 for sec in data["base"] + data["scenarios"] for x in sec["items"] if x["type"] == "image"
    )
    if len(doc.inline_shapes) != expected_images:
        raise ValueError(f"Image count mismatch: {len(doc.inline_shapes)} != {expected_images}")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(args.output.resolve())
    print(
        json.dumps(
            {
                "output": str(args.output.resolve()),
                "size_bytes": args.output.stat().st_size,
                "inline_shapes": len(doc.inline_shapes),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
