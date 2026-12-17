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
            r"(产品设计\*?|工艺设计|营销管理\*?|售后服务|计划排程|生产管控\*?|质量管理\*?|设备管理\*?|安全生产\*?|能耗管理\*?|采购管理\*?|仓储物流\*?|财务管理\*?|人力资源|协同办公|决策支持)\s*[-—]\s*(一级|二级|三级|四级)",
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
    return ap.parse_args()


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
        if level not in {"一级", "二级", "三级", "四级"}:
            break
        name = name.split("-", 1)[0].replace("*", "").strip()
        if name == "售后管理":
            name = "售后服务"
        summary[name] = {"level": level, "description": desc}
        i += 3
    if set(SCENARIO_NAMES) - set(summary):
        raise ValueError(f"Scenario summary missing: {sorted(set(SCENARIO_NAMES) - set(summary))}")

    scenario_starts = []
    for name in SCENARIO_NAMES:
        pattern = re.compile(rf"^{re.escape(name)}\*?\s*[-—]\s*(一级|二级|三级|四级)$")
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
                choices.append({"row": row, "label": label, "points": float(ws1.cell(row, 13).value or 0)})
        score = round(float(ws1.cell(score_row, 3).value or 0), 4)
        max_score = round(float(ws1.cell(score_row, 4).value or 0), 4)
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
            }
        )
        all_scores.append(score)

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
            }
        )

    foundation = round(sum(all_scores[:7]), 4)
    management = round(sum(all_scores[7:11]), 4)
    effectiveness = round(sum(all_scores[11:15]), 4)
    total = round(sum(all_scores), 4)
    scenario_level = ws2["B29"].value or ""
    overall_level = ws1["I5"].value or ""
    data = {
        "base": base,
        "scenarios": scenarios,
        "totals": {
            "base_score": total,
            "foundation_score": foundation,
            "management_score": management,
            "effectiveness_score": effectiveness,
            "scenario_level": scenario_level,
            "overall_level": overall_level,
            "scenario_counts": {
                level: sum(1 for x in scenarios if x["level"] == level)
                for level in ("一级", "二级", "三级", "四级")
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
                "totals": data["totals"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
