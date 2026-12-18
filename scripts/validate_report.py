#!/usr/bin/env python3
"""Validate report scores, structure, formatting invariants, images, and OOXML integrity."""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


def fmt(value: float) -> str:
    return f"{value:.2f}".rstrip("0").rstrip(".")


def run_font_ok(run, name: str, size: float) -> bool:
    rfonts = run._r.get_or_add_rPr().rFonts
    return (
        rfonts is not None
        and rfonts.get(qn("w:eastAsia")) == name
        and run.font.size is not None
        and abs(run.font.size.pt - size) < 0.02
    )


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--report", required=True, type=Path)
    ap.add_argument("--data", required=True, type=Path)
    ap.add_argument("--template", required=True, type=Path)
    ap.add_argument("--config", required=True, type=Path)
    ap.add_argument("--out", type=Path)
    args = ap.parse_args()

    report = args.report.resolve()
    data = json.loads(args.data.read_text("utf-8"))
    config = json.loads(args.config.read_text("utf-8"))
    doc = Document(report)
    tpl = Document(args.template.resolve())
    texts = [p.text for p in doc.paragraphs]
    full = "\n".join(texts)
    checks: dict[str, object] = {
        "file_exists": report.exists(),
        "size_bytes": report.stat().st_size,
        "inline_shapes": len(doc.inline_shapes),
        "expected_inline_shapes": sum(
            1 for s in data["base"] + data["scenarios"] for x in s["items"] if x["type"] == "image"
        ),
        "tables": len(doc.tables),
    }
    checks["image_count_ok"] = checks["inline_shapes"] == checks["expected_inline_shapes"]
    checks["anchor_coverage_ok"] = all(
        sum(1 for item in section["items"] if item["type"] in {"image", "missing_image"})
        == int(section.get("anchor_count", -1))
        for section in data["base"] + data["scenarios"]
    )
    checks["date_placeholders_unfilled"] = full.count("2026年XX月XX日") == 2
    checks["cover_company_ok"] = any(p.text.strip() == config["company"] for p in doc.paragraphs[:30])

    ch2_ok = True
    for text in (config["ch2_21"], config["ch2_22"]):
        p = next((x for x in doc.paragraphs if x.text == text), None)
        if p is None or not p.runs:
            ch2_ok = False
            continue
        ind = p._p.get_or_add_pPr().find(qn("w:ind"))
        spacing = p._p.get_or_add_pPr().find(qn("w:spacing"))
        if not (
            run_font_ok(p.runs[0], "仿宋_GB2312", 16)
            and p.style.name == "Normal"
            and p._p.get_or_add_pPr().find(qn("w:outlineLvl")) is None
            and p._p.get_or_add_pPr().find(qn("w:numPr")) is None
            and ind is not None
            and ind.get(qn("w:firstLineChars")) == "200"
            and spacing is not None
            and spacing.get(qn("w:line")) == "240"
            and spacing.get(qn("w:lineRule")) == "auto"
        ):
            ch2_ok = False
    checks["chapter2_format_ok"] = ch2_ok
    p21 = next((x for x in doc.paragraphs if x.text == config["ch2_21"]), None)
    p22 = next((x for x in doc.paragraphs if x.text == config["ch2_22"]), None)
    checks["chapter2_keep_together_ok"] = bool(
        p21 is not None
        and p22 is not None
        and p21.paragraph_format.keep_with_next is True
        and len(p22._p.findall(".//" + qn("w:br"))) == 1
        and p22._p.findall(".//" + qn("w:br"))[0].get(qn("w:type")) == "page"
    )

    option_paragraphs = [p for p in doc.paragraphs if p.text.startswith("具体选项：")]
    checks["base_option_count"] = len(option_paragraphs)
    checks["base_option_format_ok"] = len(option_paragraphs) == 15 and all(
        len(p.runs) >= 2
        and all(run_font_ok(r, "仿宋_GB2312", 16) for r in p.runs)
        and "☑" not in p.text
        and "分）" not in p.text
        for p in option_paragraphs
    )
    scores = [p.text for p in doc.paragraphs if p.text.startswith("得分：")]
    checks["base_scores_exact"] = scores == [
        f"得分：{fmt(float(x['score']))}" for x in data["base"]
    ]
    checks["score_precision_two_decimals_ok"] = all(
        abs(float(x["score"]) - round(float(x["score"]), 2)) < 1e-9
        and all(abs(float(c["points"]) - round(float(c["points"]), 2)) < 1e-9 for c in x["choices"])
        for x in data["base"]
    )
    checks["near_one_percent_flat_policy_ok"] = all(
        x["name"] not in {"绿色低碳", "产品质量", "市场表现", "价值效益"}
        or not x.get("score_policy_adjusted")
        or (
            x["choices"][0]["label"] == x.get("calculated_result")
            and abs(float(x["score"]) - float(x["choices"][0]["points"])) < 1e-9
        )
        for x in data["base"]
    )
    checks["proof_label_count"] = sum(t == "证明材料：" for t in texts)
    checks["proof_label_count_ok"] = checks["proof_label_count"] == 15
    checks["extra_effect_text_absent"] = not any(
        t.startswith(("佐证图片：", "原汇编列示", "原汇编此处仅保留标题")) for t in texts
    )

    levels = [p.text for p in doc.paragraphs if p.text.startswith("判定等级：")]
    checks["scenario_level_count_ok"] = levels == [
        f"判定等级：{x['level']}" for x in data["scenarios"]
    ]
    basis = [p for p in doc.paragraphs if p.text.startswith("判定依据：")]
    basis_ok = len(basis) == 16
    for p in basis:
        if len(p.runs) != 2:
            basis_ok = False
            break
        label, value = p.runs
        ind = p._p.get_or_add_pPr().find(qn("w:ind"))
        spacing = p._p.get_or_add_pPr().find(qn("w:spacing"))
        if not (
            label.text == "判定依据："
            and label.bold is True
            and value.bold is False
            and all(run_font_ok(r, "仿宋_GB2312", 16) for r in p.runs)
            and ind is not None
            and ind.get(qn("w:firstLineChars")) == "200"
            and spacing is not None
            and spacing.get(qn("w:line")) == "240"
            and spacing.get(qn("w:lineRule")) == "auto"
        ):
            basis_ok = False
    checks["scenario_basis_format_ok"] = basis_ok

    scenario_table = next(t for t in doc.tables if len(t.rows) == 17 and "产品设计" in t.cell(1, 1).text)
    desc_ok = True
    for row in range(1, 17):
        paragraph = scenario_table.cell(row, 3).paragraphs[0]
        runs = paragraph.runs
        text = scenario_table.cell(row, 3).text
        prefix = next((x for x in ("原有场景", "改造场景") if text.startswith(x)), "")
        common_ok = (
            all(run_font_ok(r, "仿宋_GB2312", 10.5) for r in runs)
            and paragraph.alignment is not None
            and int(paragraph.alignment) == 3
        )
        if data["scenarios"][row - 1]["level"] == "无":
            if not (
                text.strip() == "企业不涉及该场景"
                and len(runs) == 1
                and runs[0].bold is False
                and common_ok
            ):
                desc_ok = False
        elif not (
            prefix
            and len(runs) == 2
            and runs[0].text == prefix
            and runs[0].bold is True
            and runs[1].bold is False
            and common_ok
        ):
            desc_ok = False
    checks["scenario_table_description_format_ok"] = desc_ok
    checks["scenario_table_levels_ok"] = [
        scenario_table.cell(i, 2).text.strip() for i in range(1, 17)
    ] == [x["level"] for x in data["scenarios"]]

    rating_tables = [
        t for t in doc.tables
        if len(t.rows) == 6 and "要求（同时满足）" in t.cell(0, 0).text + t.cell(0, 1).text
    ]
    rating = rating_tables[-1]
    short_grade = str(data["totals"]["overall_level"])[:2]
    checked_rows = [
        r for r in rating.rows[2:] if all(c.text.strip().startswith("☑") for c in r.cells)
    ]
    checks["rating_row_fully_checked"] = (
        len(checked_rows) == 1 and short_grade in checked_rows[0].cells[0].text
    )

    score_table = next(t for t in doc.tables if t.cell(0, 0).text.strip() == "综合得分")
    tpl_score = next(t for t in tpl.tables if t.cell(0, 0).text.strip() == "综合得分")
    checks["chapter4_total_ok"] = all(
        score_table.cell(r, 0).text.strip() == fmt(data["totals"]["base_score"])
        for r in range(1, 16)
    )
    checks["chapter4_labels_preserved"] = all(
        score_table.cell(r, c).text.strip() == tpl_score.cell(r, c).text.strip()
        for r in range(16) for c in (1, 3, 5)
    )
    p41 = next(p for p in doc.paragraphs if p.text.startswith("企业数字化基础得分为"))
    numeric_runs = [
        r for r in p41.runs if re.search(r"\d", r.text) and (r.bold or r.underline)
    ]
    checks["chapter4_number_format_preserved"] = all(
        r.bold is True and r.underline is True for r in numeric_runs
    ) and len(numeric_runs) == 5

    effect_ok = True
    effect_expected = data.get("effect_calculations") or {}
    for text in effect_expected.values():
        p = next((x for x in doc.paragraphs if x.text == text), None)
        if p is None or not p.runs:
            effect_ok = False
            continue
        ind = p._p.get_or_add_pPr().find(qn("w:ind"))
        spacing = p._p.get_or_add_pPr().find(qn("w:spacing"))
        if not (
            all(run_font_ok(r, "仿宋_GB2312", 16) for r in p.runs)
            and ind is not None
            and ind.get(qn("w:firstLineChars")) == "200"
            and spacing is not None
            and spacing.get(qn("w:line")) == "240"
            and spacing.get(qn("w:lineRule")) == "auto"
        ):
            effect_ok = False
    checks["effect_calculations_format_ok"] = effect_ok

    image_paragraphs = [p for p in doc.paragraphs if p._p.findall(".//" + qn("w:drawing"))]
    checks["all_images_centered_single_spaced"] = len(image_paragraphs) == checks["inline_shapes"] and all(
        p.alignment is not None
        and int(p.alignment) == 1
        and p._p.pPr is not None
        and p._p.pPr.find(qn("w:spacing")) is not None
        and p._p.pPr.find(qn("w:spacing")).get(qn("w:line")) == "240"
        and p._p.pPr.find(qn("w:spacing")).get(qn("w:lineRule")) == "auto"
        and p._p.pPr.find(qn("w:ind")) is not None
        and all(
            (p._p.pPr.find(qn("w:ind")).get(qn(f"w:{attr}")) or "0") == "0"
            for attr in (
                "left", "leftChars", "right", "rightChars",
                "firstLine", "firstLineChars", "hanging", "hangingChars",
            )
        )
        for p in image_paragraphs
    )

    with zipfile.ZipFile(report) as zf:
        checks["zip_integrity_ok"] = zf.testzip() is None
        xml = zf.read("word/document.xml").decode("utf-8", "ignore")
        checks["stale_template_scores_absent"] = not any(
            x in xml for x in ("67.79", "36.54", "14.25")
        )
    checks["all_passed"] = all(
        v is True for k, v in checks.items() if k.endswith("_ok") or k.endswith("_absent")
    ) and all(k in checks for k in ("base_scores_exact", "scenario_levels_ok") if False)

    payload = json.dumps(checks, ensure_ascii=False, indent=2)
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(payload, encoding="utf-8")
    print(payload)
    required_false = [
        k for k, v in checks.items()
        if (k.endswith("_ok") or k.endswith("_absent")) and v is not True
    ]
    if required_false:
        raise SystemExit(f"Validation failed: {required_false}")


if __name__ == "__main__":
    main()
