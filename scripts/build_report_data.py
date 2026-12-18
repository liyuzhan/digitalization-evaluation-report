#!/usr/bin/env python3
"""Map scorebook selections and compilation evidence into report data JSON."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from openpyxl import load_workbook


BASE_SPECS = [
    ("网络建设", r"网络建设\s*[（(]\s*8\s*分", 131, 9, 13),
    ("设备数字化", r"设备数字化\s*[（(]\s*6\s*分", 132, 15, 19),
    ("设备联网", r"设备联网\s*[（(]\s*6\s*分", 133, 22, 26),
    ("数据采集", r"数据采集\s*[（(]\s*10\s*分", 134, 29, 43),
    ("信息系统", r"信息系统\s*[（(]\s*10\s*分", 135, 45, 49),
    ("网络安全", r"网络安全\s*[（(]\s*5\s*分", 136, 51, 55),
    ("数据安全", r"数据安全\s*[（(]\s*5\s*分", 137, 56, 60),
    ("规划实施", r"(?:规划管理|规划实施)\s*[（(]\s*7\.5\s*分", 138, 62, 67),
    ("管理机制", r"(?:管理制度|管理机制)\s*[（(]\s*7\.5\s*分", 139, 69, 73),
    ("人才建设", r"人才建设\s*[（(]\s*7\.5\s*分", 140, 75, 80),
    ("资金保障", r"(?:资金保障|要素保障)\s*[（(]\s*7\.5\s*分", 141, 82, 86),
    ("绿色低碳", r"绿色低碳\s*[（(]\s*7\s*分", 142, 89, 91),
    ("产品质量", r"产品质量\s*[（(]\s*7\s*分", 143, 94, 96),
    ("市场表现", r"市场表现\s*[（(]\s*3\s*分", 144, 99, 101),
    ("价值效益", r"价值效益\s*[（(]\s*3\s*分", 145, 104, 106),
]

SCENARIO_NAMES = [
    "产品设计", "工艺设计", "营销管理", "售后服务", "计划排程", "生产管控",
    "质量管理", "设备管理", "安全生产", "能耗管理", "采购管理", "仓储物流",
    "财务管理", "人力资源", "协同办公", "决策支持",
]


def fmt_score(value: float) -> str:
    text = f"{float(value):.2f}".rstrip("0").rstrip(".")
    return text if text else "0"


def clean_visible(text: str) -> str:
    text = (
        text.replace("\x01", " ")
        .replace("\x07", " ")
        .replace("\x0b", " ")
        .replace("\x0c", " ")
        .replace("\x08", " ")
        .replace("[CELL]", " ")
        .replace("[LINE]", " ")
        .replace("[PAGE]", " ")
    )
    text = re.sub(r"[\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]", "", text)
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", text)
    return re.sub(r"\s+", " ", text).strip(" ：:；;，,。")


def is_prompt_block(text: str) -> bool:
    compact = clean_visible(text)
    if not compact or compact == "数字化经营场景":
        return True
    if any(
        marker in text
        for marker in ("企业自评得分", "企业须提供佐证材料", "本选项对应提供", "选项[CELL]", "分值[CELL]")
    ):
        return True
    if "□" in text or "☑" in text:
        return True
    if text.count("[CELL]") >= 8 and "\x01" not in text:
        return True
    if re.fullmatch(r".+（\d+(?:\.\d+)?分，[^）]*题）", compact):
        return True
    return bool(
        re.fullmatch(
            r"(产品设计\*?|工艺设计|营销管理\*?|售后服务|计划排程|生产管控\*?|质量管理\*?|设备管理\*?|安全生产\*?|能耗管理\*?|采购管理\*?|仓储物流\*?|财务管理\*?|人力资源|协同办公|决策支持)\s*[-—]\s*(一级|二级|三级|四级|无)",
            compact,
        )
    )


def caption_from_part(part: str, fallback: str) -> str:
    visible = clean_visible(part)
    if not visible:
        return fallback
    if len(visible) > 90 or part.count("[CELL]") > 4:
        head = clean_visible(part.split("[CELL]", 1)[0])
        if head and len(head) <= 60 and "□" not in head and "☑" not in head:
            return head
        return fallback
    return visible


def parse_args() -> argparse.Namespace:
    ap = argparse.ArgumentParser()
    ap.add_argument("--extracted", required=True, type=Path)
    ap.add_argument("--scorebook", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument(
        "--missing-anchor",
        action="append",
        default=[],
        help="paragraph:anchor_count for anchors without embedded raster data; repeat as needed",
    )
    ap.add_argument(
        "--caption-override",
        action="append",
        default=[],
        help="paragraph|caption; repeat as needed",
    )
    ap.add_argument(
        "--effect-calc-file",
        type=Path,
        help="optional JSON mapping indicator name to calculation explanation; overrides auto-extraction",
    )
    return ap.parse_args()


def concluding_word(delta: float, relative_percent: float, tolerance: float = 1e-9) -> str:
    if abs(relative_percent) <= 1.0:
        return "持平"
    if abs(delta) <= tolerance:
        return "持平"
    return "增加" if delta > 0 else "降低"


def comparison_suffix(calculated: str, selected_labels: list[str]) -> str:
    selected = selected_labels[0] if selected_labels else ""
    if selected == calculated:
        return f"与打分表勾选“{selected}”一致。"
    if selected in {"增加", "降低", "持平"}:
        return (
            f"打分表勾选“{selected}”，与汇编数据计算结果不一致；"
            "本报告具体选项和得分仍按打分表填写。"
        )
    return ""


def build_effect_calculations(paras: list[dict], base: list[dict]) -> tuple[dict[str, str], dict[str, str]]:
    """Extract efficiency calculations only when the compilation contains enough numeric evidence."""
    raw = [x["text"] for x in paras]
    result: dict[str, str] = {}
    conclusions: dict[str, str] = {}
    selected = {
        sec["name"]: [x["label"] for x in sec["choices"]]
        for sec in base
        if sec["name"] in {"绿色低碳", "产品质量", "市场表现", "价值效益"}
    }

    green = next((t for t in raw if "综合能源消费量" in t and "营业收入" in t), "")
    gm = re.search(
        r"消费量[为是]?\[?([\d,.]+)\]?[^。；\n]*?吨标准煤.*?"
        r"数据[为是]?\[?([\d,.]+)\]?[^。；\n]*?吨标准煤.*?"
        r"营业收入[为是]?\[?([\d,.]+)\]?\s*百元.*?"
        r"营业收入[为是]?\[?([\d,.]+)\]?\s*百元",
        green,
    )
    if gm:
        e0, e1, r0, r1 = [float(x.replace(",", "")) for x in gm.groups()]
        if r0 and r1:
            periods = re.findall(r"\d{4}年\d+[-—~至]\d+月", green)
            before_label = f"改造前（{periods[0]}）" if len(periods) >= 1 else "改造前"
            after_label = f"改造后（{periods[1]}）" if len(periods) >= 2 else "改造后"
            m0, m1 = e0 / r0 * 1000, e1 / r1 * 1000  # kgce per 100 yuan revenue
            delta = (m1 - m0) / m0 * 100 if m0 else 0.0
            conclusion = concluding_word(m1 - m0, delta)
            conclusions["绿色低碳"] = conclusion
            direction = f"降低约{abs(delta):.2f}%" if delta < 0 else f"增加约{delta:.2f}%"
            result["绿色低碳"] = (
                f"计算说明：{before_label}综合能源消费量为{e0:,.2f}吨标准煤、营业收入为{r0:,.2f}百元，"
                f"每百元营业收入综合能源消费量＝{e0:,.2f}÷{r0:,.2f}×1000≈{m0:.4f}千克标准煤；"
                f"{after_label}综合能源消费量为{e1:,.2f}吨标准煤、营业收入为{r1:,.2f}百元，"
                f"每百元营业收入综合能源消费量＝{e1:,.2f}÷{r1:,.2f}×1000≈{m1:.4f}千克标准煤。"
                f"改造后较改造前{direction}，结论为{conclusion}；"
                f"{comparison_suffix(conclusion, selected.get('绿色低碳', []))}"
            )

    quality_candidates = [t for t in raw if "改造前" in t and "改造后" in t and "合格率" in t]
    qm = None
    quality_text = ""
    for text in quality_candidates:
        qm = re.search(
            r"改造前产品合格率平均值[为是：:]*\s*(\d+(?:\.\d+)?)\s*%.*?"
            r"改造后产品合格率[为是：:]*\s*(\d+(?:\.\d+)?)\s*%",
            text,
        )
        if qm:
            quality_text = text
            break
    if qm:
        q0, q1 = float(qm.group(1)), float(qm.group(2))
        diff = q1 - q0
        rel = diff / q0 * 100 if q0 else 0.0
        conclusion = concluding_word(diff, rel)
        conclusions["产品质量"] = conclusion
        periods = re.findall(r"\d{4}年\d+[-—~至]\d+月", quality_text)
        before_label = f"改造前（{periods[0]}）" if len(periods) >= 1 else "改造前"
        after_label = f"改造后（{periods[1]}）" if len(periods) >= 2 else "改造后"
        direction = f"提高{diff:.2f}个百分点" if diff > 0 else f"下降{abs(diff):.2f}个百分点" if diff < 0 else "持平"
        result["产品质量"] = (
            f"计算说明：{before_label}月均产品合格率为{q0:.2f}%，{after_label}为{q1:.2f}%，"
            f"改造后较改造前{direction}（相对变化约{rel:.2f}%），结论为{conclusion}；"
            f"{comparison_suffix(conclusion, selected.get('产品质量', []))}"
        )

    market = next((t for t in raw if "人均营业收入" in t and "员工人数" in t), "")
    after_people_m = re.search(r"(?:上年|上年度)员工人数[为是：:]*\s*\[?\s*(\d+)\s*\]?\s*人", market)
    after_rev_m = re.search(r"(?:上年|上年度).{0,80}?营业收入[为是：:]*\s*\[?\s*([\d,.]+)\s*\]?\s*万元", market)
    before_people_m = re.search(r"前年员工人数[为是：:]*\s*\[?\s*(\d+)\s*\]?\s*人", market)
    before_rev_m = re.search(r"前年员工人数.{0,80}?营业收入[为是：:]*\s*\[?\s*([\d,.]+)\s*\]?\s*万元", market)
    if after_people_m and after_rev_m and before_people_m and before_rev_m:
        after_people = float(after_people_m.group(1))
        after_rev = float(after_rev_m.group(1).replace(",", ""))
        before_people = float(before_people_m.group(1))
        before_rev = float(before_rev_m.group(1).replace(",", ""))
        if after_people and before_people:
            before_pc, after_pc = before_rev / before_people, after_rev / after_people
            diff = after_pc - before_pc
            pct = diff / before_pc * 100 if before_pc else 0.0
            conclusion = concluding_word(diff, pct)
            conclusions["市场表现"] = conclusion
            direction = f"增加{diff:.2f}万元/人，增幅约{pct:.2f}%" if diff > 0 else f"减少{abs(diff):.2f}万元/人，降幅约{abs(pct):.2f}%" if diff < 0 else "持平"
            result["市场表现"] = (
                f"计算说明：改造前（前年）人均营业收入＝{before_rev:,.2f}÷{before_people:.0f}≈{before_pc:.2f}万元/人；"
                f"改造后（上年）人均营业收入＝{after_rev:,.2f}÷{after_people:.0f}≈{after_pc:.2f}万元/人，"
                f"改造后较改造前{direction}，结论为{conclusion}；"
                f"{comparison_suffix(conclusion, selected.get('市场表现', []))}"
            )

            value = next((t for t in raw if "每百元营业收入中的成本" in t and "营业成本" in t), "")
            vm = re.search(r"(\d{4})年营业成本([\d,.]+)万元[^。]*?(\d{4})年营业成本([\d,.]+)万元", value)
            if vm:
                y1, c1s, y0, c0s = vm.groups()
                c0, c1 = float(c0s.replace(",", "")), float(c1s.replace(",", ""))
                v0, v1 = c0 / before_rev * 100, c1 / after_rev * 100
                vd = v1 - v0
                vp = vd / v0 * 100 if v0 else 0.0
                vc = concluding_word(vd, vp)
                conclusions["价值效益"] = vc
                vdir = f"增加{vd:.2f}元，增幅约{vp:.2f}%" if vd > 0 else f"减少{abs(vd):.2f}元，降幅约{abs(vp):.2f}%" if vd < 0 else "持平"
                result["价值效益"] = (
                    f"计算说明：改造前（{y0}年）每百元营业收入成本＝{c0:,.2f}÷{before_rev:,.2f}×100≈{v0:.2f}元；"
                    f"改造后（{y1}年）每百元营业收入成本＝{c1:,.2f}÷{after_rev:,.2f}×100≈{v1:.2f}元，"
                    f"改造后较改造前{vdir}，结论为{vc}；"
                    f"{comparison_suffix(vc, selected.get('价值效益', []))}"
                )

    funding_text = " ".join(
        clean_visible(t) for t in raw
        if "数字化投入" in t or "营业收入合计" in t or "平均比例" in t
    )
    avg_inv_m = re.search(
        r"平均数字化投入总额[^。；]{0,40}?\[?\s*([\d,.]+)\s*\]?\s*万元/年",
        funding_text,
    )
    total_rev_m = re.search(
        r"三年营业收入合计[为是：:]*\s*\[?\s*([\d,.]+)\s*\]?\s*万元",
        funding_text,
    )
    total_inv_m = re.search(
        r"三年数字化总投入[为是：:]*\s*\[?\s*([\d,.]+)\s*\]?\s*万元",
        funding_text,
    )
    explicit_ratio_m = re.search(
        r"平均数字化投入总额占营业额的平均比例\s*[为是：:]?\s*([\d.]+)\s*%",
        funding_text,
    )
    if explicit_ratio_m:
        ratio = float(explicit_ratio_m.group(1))
        detail = []
        if avg_inv_m:
            detail.append(f"近三年平均数字化投入总额为{float(avg_inv_m.group(1).replace(',', '')):,.2f}万元/年")
        if total_rev_m:
            detail.append(f"三年营业收入合计为{float(total_rev_m.group(1).replace(',', '')):,.2f}万元")
        if total_inv_m:
            detail.append(f"三年数字化总投入为{float(total_inv_m.group(1).replace(',', '')):,.2f}万元")
        prefix = "；".join(detail) + "。" if detail else ""
        result["资金保障"] = (
            f"计算说明：汇编材料已计算近三年数字化投入占比，{prefix}"
            f"近三年平均数字化投入总额占营业额的平均比例为{ratio:.2f}%。"
        )
    elif total_inv_m and total_rev_m:
        total_inv = float(total_inv_m.group(1).replace(",", ""))
        total_rev = float(total_rev_m.group(1).replace(",", ""))
        if total_rev:
            ratio = total_inv / total_rev * 100
            result["资金保障"] = (
                f"计算说明：近三年数字化总投入为{total_inv:,.2f}万元，三年营业收入合计为{total_rev:,.2f}万元，"
                f"近三年数字化投入占营业额比例＝{total_inv:,.2f}÷{total_rev:,.2f}×100≈{ratio:.2f}%。"
            )
    elif avg_inv_m and total_rev_m:
        avg_inv = float(avg_inv_m.group(1).replace(",", ""))
        total_rev = float(total_rev_m.group(1).replace(",", ""))
        avg_rev = total_rev / 3
        if avg_rev:
            ratio = avg_inv / avg_rev * 100
            result["资金保障"] = (
                f"计算说明：近三年平均数字化投入总额为{avg_inv:,.2f}万元/年，三年营业收入合计为{total_rev:,.2f}万元，"
                f"近三年平均营业额＝{total_rev:,.2f}÷3≈{avg_rev:,.2f}万元/年，"
                f"平均占比＝{avg_inv:,.2f}÷{avg_rev:,.2f}×100≈{ratio:.2f}%。"
            )
    return result, conclusions


def main() -> None:
    args = parse_args()
    extracted = args.extracted.resolve()
    paras = json.loads((extracted / "source_paragraphs.json").read_text("utf-8"))
    image_index = json.loads((extracted / "image_index.json").read_text("utf-8"))
    real_images = [x for x in image_index if not str(x.get("format", "")).startswith("INVALID")]
    missing = {}
    for spec in args.missing_anchor:
        idx, count = spec.split(":", 1)
        missing[int(idx)] = int(count)
    caption_overrides = {}
    for spec in args.caption_override:
        idx, caption = spec.split("|", 1)
        caption_overrides[int(idx)] = caption

    anchor_map, counter = {}, 0
    for idx, para in enumerate(paras):
        count = int(para["pics"])
        if count == 0:
            continue
        if idx in missing:
            if missing[idx] != count:
                raise ValueError(f"Missing-anchor count mismatch at P{idx}")
            anchor_map[idx] = []
            continue
        anchor_map[idx] = list(range(counter + 1, counter + count + 1))
        counter += count
    if counter != len(real_images):
        raise ValueError(
            f"Mapped {counter} anchors but extracted {len(real_images)} valid raster occurrences. "
            "Supply accurate --missing-anchor entries."
        )

    wb = load_workbook(args.scorebook.resolve(), data_only=True)
    ws1 = next(s for s in wb.worksheets if "数字化基础" in s.title)
    ws2 = next(s for s in wb.worksheets if "经营" in s.title and "场景" in s.title)

    # Locate base-section headings semantically.
    search_from = next(
        (i for i, x in enumerate(paras) if "数字化基础、管理及成效" in x["text"]), 0
    )
    starts = []
    for name, pattern, score_row, opt_start, opt_end in BASE_SPECS:
        match = next(
            (i for i in range(search_from + 1, len(paras)) if re.search(pattern, clean_visible(paras[i]["text"]))),
            None,
        )
        if match is None:
            raise ValueError(f"Base heading not found: {name}")
        starts.append(match)
    if starts != sorted(starts):
        raise ValueError(f"Base headings out of order: {list(zip([x[0] for x in BASE_SPECS], starts))}")

    # Parse compilation scenario summary table.
    summary_idx = next(
        i for i, x in enumerate(paras)
        if "场景指标" in x["text"] and "等级" in x["text"] and "描述" in x["text"]
    )
    cells = [clean_visible(v) for v in paras[summary_idx]["text"].split("[CELL]") if clean_visible(v)]
    try:
        offset = cells.index("场景指标") + 3
    except ValueError:
        offset = 3
    summary = {}
    i = offset
    while i + 2 < len(cells):
        name, level, desc = cells[i], cells[i + 1], cells[i + 2]
        if level not in {"一级", "二级", "三级", "四级", "无"}:
            break
        name = name.split("-", 1)[0].replace("*", "").strip()
        if name == "售后管理":
            name = "售后服务"
        summary[name] = {
            "level": level,
            "description": "企业不涉及该场景" if level == "无" else desc,
        }
        i += 3
    if set(SCENARIO_NAMES) - set(summary):
        raise ValueError(f"Scenario summary missing: {sorted(set(SCENARIO_NAMES) - set(summary))}")

    scenario_starts = []
    for name in SCENARIO_NAMES:
        pattern = re.compile(rf"^{re.escape(name)}\*?\s*[-—]\s*(一级|二级|三级|四级|无)$")
        match = next(
            (j for j in range(summary_idx + 3, len(paras)) if pattern.fullmatch(clean_visible(paras[j]["text"]))),
            None,
        )
        if match is None and name == "产品设计":
            # Some compilation exports merge the first scenario heading into the
            # tail of the summary-table paragraph; the details begin immediately after it.
            match = summary_idx + 1
        if match is None:
            raise ValueError(f"Scenario heading not found: {name}")
        scenario_starts.append(match)

    def item_list(start: int, end: int, title: str) -> list[dict]:
        items, pending = [], ""
        for idx in range(start, end + 1):
            raw, count = paras[idx]["text"], int(paras[idx]["pics"])
            visible = clean_visible(raw)
            if count:
                parts, paragraph_caption = raw.split("\x01"), pending or title
                ids = anchor_map.get(idx, [])
                for j in range(count):
                    if idx in caption_overrides:
                        caption = caption_overrides[idx] + (f"（位置{j + 1}）" if count > 1 else "")
                    else:
                        caption = caption_from_part(parts[j] if j < len(parts) else "", paragraph_caption)
                    paragraph_caption = caption
                    if ids:
                        real = real_images[ids[j] - 1]
                        items.append(
                            {
                                "type": "image",
                                "caption": caption,
                                "source_paragraph": idx,
                                "real_index": ids[j],
                                "file": real["file"],
                                "duplicate": bool(real.get("duplicate")),
                            }
                        )
                    else:
                        items.append(
                            {
                                "type": "missing_image",
                                "caption": caption,
                                "source_paragraph": idx,
                            }
                        )
                continue
            if not visible or is_prompt_block(raw):
                continue
            if len(visible) <= 50 and visible != title:
                pending = visible
        return items

    base, all_scores = [], []
    for i, (name, pattern, score_row, opt_start, opt_end) in enumerate(BASE_SPECS):
        choices = []
        for row in range(opt_start, opt_end + 1):
            if str(ws1.cell(row, 10).value or "").strip() == "√":
                label = re.sub(r"^[□☑]\s*", "", clean_visible(str(ws1.cell(row, 11).value or "")))
                choices.append(
                    {
                        "row": row,
                        "label": label,
                        "points": round(float(ws1.cell(row, 13).value or 0), 2),
                    }
                )
        score = round(float(ws1.cell(score_row, 3).value or 0), 2)
        max_score = round(float(ws1.cell(score_row, 4).value or 0), 2)
        end = starts[i + 1] - 1 if i + 1 < len(starts) else summary_idx - 1
        base.append(
            {
                "number": i + 1,
                "name": name,
                "start": starts[i],
                "end": end,
                "score": score,
                "max_score": max_score,
                "choices": choices,
                "items": item_list(starts[i], end, name),
                "anchor_count": sum(int(paras[j]["pics"]) for j in range(starts[i], end + 1)),
            }
        )

    scenarios = []
    for i, name in enumerate(SCENARIO_NAMES):
        start = scenario_starts[i]
        end = scenario_starts[i + 1] - 1 if i + 1 < len(scenario_starts) else len(paras) - 1
        info = summary[name]
        scenarios.append(
            {
                "number": i + 1,
                "name": name,
                "start": start,
                "end": end,
                "level": info["level"],
                "definition": info["description"],
                "summary": info["description"],
                "items": item_list(start, end, name),
                "anchor_count": sum(int(paras[j]["pics"]) for j in range(start, end + 1)),
            }
        )

    scenario_level = ws2["B29"].value or ""
    overall_level = ws1["I5"].value or ""
    effect_calculations, effect_conclusions = build_effect_calculations(paras, base)
    # Policy for questions 12-15: use the calculated direction; relative change
    # within +/-1% is treated as flat rather than increase/decrease.
    for section in base[11:15]:
        conclusion = effect_conclusions.get(section["name"])
        original_labels = [x["label"] for x in section["choices"]]
        if not conclusion or conclusion in original_labels:
            continue
        spec = BASE_SPECS[section["number"] - 1]
        opt_start, opt_end = spec[3], spec[4]
        target_choice = None
        for row in range(opt_start, opt_end + 1):
            label = re.sub(r"^[□☑]\s*", "", clean_visible(str(ws1.cell(row, 11).value or "")))
            if conclusion in label:
                target_choice = {
                    "row": row,
                    "label": label,
                    "points": round(float(ws1.cell(row, 13).value or 0), 2),
                }
                break
        if target_choice is None:
            continue
        old_score = section["score"]
        old_suffix = comparison_suffix(conclusion, original_labels)
        if conclusion == "持平":
            new_suffix = (
                "汇编指标变化幅度不超过1%，按规则判定为持平；"
                f"原打分表勾选“{original_labels[0]}”、得{fmt_score(old_score)}分，"
                f"报告调整为持平，得分按打分表“持平”档{fmt_score(target_choice['points'])}分。"
            )
        else:
            new_suffix = (
                f"根据汇编数据计算结果，报告选择“{conclusion}”；"
                f"原打分表勾选“{original_labels[0]}”、得{fmt_score(old_score)}分，"
                f"报告调整为“{conclusion}”，得分按打分表“{conclusion}”档{fmt_score(target_choice['points'])}分。"
            )
        if old_suffix and old_suffix in effect_calculations.get(section["name"], ""):
            effect_calculations[section["name"]] = effect_calculations[section["name"]].replace(
                old_suffix, new_suffix
            )
        section["scorebook_original_choices"] = section["choices"]
        section["scorebook_original_score"] = old_score
        section["choices"] = [target_choice]
        section["score"] = target_choice["points"]
        section["calculated_result"] = conclusion
        section["score_policy_adjusted"] = "12-15题按计算结果选择；相对变化绝对值不超过1%时按持平处理"

    if args.effect_calc_file:
        effect_calculations.update(
            json.loads(args.effect_calc_file.resolve().read_text("utf-8"))
        )
    all_scores = [round(float(x["score"]), 2) for x in base]
    foundation = round(sum(all_scores[:7]), 2)
    management = round(sum(all_scores[7:11]), 2)
    effectiveness = round(sum(all_scores[11:15]), 2)
    total = round(sum(all_scores), 2)
    data = {
        "base": base,
        "scenarios": scenarios,
        "effect_calculations": effect_calculations,
        "totals": {
            "base_score": total,
            "foundation_score": foundation,
            "management_score": management,
            "effectiveness_score": effectiveness,
            "scenario_level": scenario_level,
            "overall_level": overall_level,
            "scenario_counts": {
                level: sum(1 for x in scenarios if x["level"] == level)
                for level in ("一级", "二级", "三级", "四级", "无")
            },
        },
    }
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        json.dumps(
            {
                "base_sections": len(base),
                "scenarios": len(scenarios),
                "image_items": sum(
                    1 for s in base + scenarios for x in s["items"] if x["type"] == "image"
                ),
                "missing_image_anchors": sum(
                    1 for s in base + scenarios for x in s["items"] if x["type"] == "missing_image"
                ),
                "effect_calculations": sorted(effect_calculations),
                "totals": data["totals"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
