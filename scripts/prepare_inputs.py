#!/usr/bin/env python3
"""Copy report inputs read-only and inventory template/workbook structure."""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
from pathlib import Path

from docx import Document
from openpyxl import load_workbook


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def copy_input(src: Path, dst_dir: Path) -> tuple[Path, dict]:
    if not src.is_file():
        raise FileNotFoundError(src)
    dst = dst_dir / src.name
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    with dst.open("rb") as f:
        magic = f.read(16).hex()
    return dst, {
        "source": str(src.resolve()),
        "copy": str(dst.resolve()),
        "size": dst.stat().st_size,
        "sha256": sha256(dst),
        "magic": magic,
    }


def inspect_template(path: Path, output: Path) -> None:
    doc = Document(path)
    lines = [
        f"SECTIONS={len(doc.sections)} PARAGRAPHS={len(doc.paragraphs)} TABLES={len(doc.tables)}"
    ]
    for i, p in enumerate(doc.paragraphs):
        text = p.text.replace("\t", " ").replace("\n", " ")
        lines.append(f"P{i:04d}\tSTYLE={p.style.name!r}\t{text}")
    for ti, table in enumerate(doc.tables):
        lines.append(f"\nTABLE {ti}: rows={len(table.rows)} cols={len(table.columns)}")
        for ri, row in enumerate(table.rows):
            vals = [
                f"C{ci}=" + repr(cell.text.replace("\n", "\\n").replace("\t", " "))
                for ci, cell in enumerate(row.cells)
            ]
            lines.append(f"R{ri:03d}\t" + "\t".join(vals))
    output.write_text("\n".join(lines), encoding="utf-8")


def inspect_workbook(path: Path, output: Path) -> None:
    wb_f = load_workbook(path, data_only=False, read_only=False)
    wb_v = load_workbook(path, data_only=True, read_only=False)
    lines = ["SHEETS=" + repr(wb_f.sheetnames)]
    for ws in wb_f.worksheets:
        wsv = wb_v[ws.title]
        lines.append(
            f"\n=== SHEET {ws.title!r} state={ws.sheet_state} dim={ws.max_row}x{ws.max_column} ==="
        )
        if ws.merged_cells.ranges:
            lines.append("MERGED=" + ",".join(str(r) for r in ws.merged_cells.ranges))
        for row in ws.iter_rows():
            cells = []
            for cell in row:
                if cell.value is None and cell.comment is None:
                    continue
                vf, vv = cell.value, wsv[cell.coordinate].value
                text = (
                    f"{cell.coordinate}:FORMULA={vf!r} VALUE={vv!r}"
                    if isinstance(vf, str) and vf.startswith("=")
                    else f"{cell.coordinate}:{vf!r}"
                )
                if cell.comment:
                    text += f" COMMENT={cell.comment.text!r}"
                cells.append(text)
            if cells:
                lines.append(" | ".join(cells))
    output.write_text("\n".join(lines), encoding="utf-8")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True, type=Path)
    ap.add_argument("--scorebook", required=True, type=Path)
    ap.add_argument("--compilation", required=True, type=Path)
    ap.add_argument("--workdir", required=True, type=Path)
    args = ap.parse_args()

    work = args.workdir.resolve()
    inputs, extracted = work / "inputs", work / "extracted"
    inputs.mkdir(parents=True, exist_ok=True)
    extracted.mkdir(parents=True, exist_ok=True)

    manifest = {}
    copies = {}
    for key, src in (
        ("template", args.template),
        ("scores", args.scorebook),
        ("compilation", args.compilation),
    ):
        copies[key], manifest[key] = copy_input(src, inputs)
    (extracted / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    inspect_template(copies["template"], extracted / "template_structure.txt")
    inspect_workbook(copies["scores"], extracted / "score_workbook.txt")
    print(json.dumps({"workdir": str(work), "inputs": manifest}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
