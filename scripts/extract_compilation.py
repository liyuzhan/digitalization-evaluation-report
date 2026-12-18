#!/usr/bin/env python3
"""Extract compilation paragraphs, image anchors, and images from .doc or .docx."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from PIL import Image


NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_V = "urn:schemas-microsoft-com:vml"


def clean(s: str) -> str:
    s = re.sub(r"[\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]", "", s)
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", s)


def paragraph_text(p: Paragraph) -> str:
    parts: list[str] = []
    for node in p._p.iter():
        tag = node.tag.rsplit("}", 1)[-1]
        if tag == "t":
            parts.append(node.text or "")
        elif tag == "tab":
            parts.append("\t")
        elif tag in {"br", "cr"}:
            parts.append("\n")
    return clean("".join(parts))


def paragraph_image_ids(p: Paragraph) -> list[str]:
    ids: list[str] = []
    for drawing in p._p.findall(".//" + qn("w:drawing")):
        for blip in drawing.iter(f"{{{NS_A}}}blip"):
            rid = blip.get(f"{{{NS_R}}}embed") or blip.get(f"{{{NS_R}}}link")
            if rid:
                ids.append(rid)
    # Legacy VML pictures that are not inside a DrawingML fallback.
    for pict in p._p.findall(".//" + qn("w:pict")):
        for image in pict.iter(f"{{{NS_V}}}imagedata"):
            rid = image.get(f"{{{NS_R}}}id")
            if rid:
                ids.append(rid)
    return ids


def extract_docx(path: Path, out: Path) -> None:
    doc = Document(path)
    images_dir = out / "images"
    images_dir.mkdir(parents=True, exist_ok=True)
    records: list[dict] = []
    index: list[dict] = []
    seen: dict[str, str] = {}
    serial = 0

    def append_record(text: str, rids: list[str]) -> None:
        nonlocal serial
        resolved: list[str] = []
        for rid in rids:
            rel = doc.part.rels.get(rid)
            if rel is None or rel.is_external:
                continue
            part = rel.target_part
            blob = part.blob
            serial += 1
            digest = hashlib.sha256(blob).hexdigest()
            if digest in seen:
                filename = seen[digest]
                index.append(
                    {
                        "serial": serial,
                        "file": filename,
                        "stream": "docx",
                        "start": None,
                        "format": "DUPLICATE",
                        "size": None,
                        "sha256": digest,
                        "duplicate": True,
                    }
                )
            else:
                ext = Path(str(part.partname)).suffix.lstrip(".").lower() or "bin"
                filename = f"{serial:04d}.{ext}"
                target = images_dir / filename
                target.write_bytes(blob)
                try:
                    with Image.open(target) as im:
                        fmt, size = im.format, [im.width, im.height]
                        im.verify()
                except Exception as exc:
                    fmt, size = f"INVALID:{exc}", None
                seen[digest] = filename
                index.append(
                    {
                        "serial": serial,
                        "file": filename,
                        "stream": "docx",
                        "start": None,
                        "format": fmt,
                        "size": size,
                        "sha256": digest,
                        "duplicate": False,
                    }
                )
            resolved.append(rid)
        records.append(
            {
                "paragraph": len(records),
                "pics": len(resolved),
                "text": clean(text),
            }
        )

    def add_paragraph(p: Paragraph) -> None:
        append_record(paragraph_text(p), paragraph_image_ids(p))

    def add_table(table: Table) -> None:
        cells: list[str] = []
        rids: list[str] = []
        for row in table.rows:
            row_parts: list[str] = []
            for cell in row.cells:
                cell_text = []
                for child in cell._tc.iterchildren():
                    if child.tag == qn("w:p"):
                        p = Paragraph(child, cell)
                        cell_text.append(paragraph_text(p))
                        rids.extend(paragraph_image_ids(p))
                    elif child.tag == qn("w:tbl"):
                        nested = Table(child, cell)
                        for nr in nested.rows:
                            for nc in nr.cells:
                                for np in nc.paragraphs:
                                    cell_text.append(paragraph_text(np))
                                    rids.extend(paragraph_image_ids(np))
                row_parts.append("[LINE]".join(x for x in cell_text if x))
            cells.append("[CELL]".join(row_parts))
        append_record("[CELL]".join(cells), rids)

    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            add_paragraph(Paragraph(child, doc._body))
        elif child.tag == qn("w:tbl"):
            add_table(Table(child, doc._body))

    lines = []
    for rec in records:
        shown = re.sub(
            r"(\x01)+", lambda m: f"[IMAGE_ANCHOR×{len(m.group(0))}]", rec["text"]
        )
        lines.append(f"P{rec['paragraph']:04d}\tPICS={rec['pics']}\t{shown}")
    (out / "source_paragraphs.txt").write_text("\n".join(lines), encoding="utf-8")
    (out / "source_paragraphs.json").write_text(
        json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (out / "image_index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (out / "text_info.json").write_text(
        json.dumps({"format": "docx", "paragraphs": len(records)}, indent=2),
        encoding="utf-8",
    )
    (out / "stream_inventory.json").write_text(
        json.dumps({"docx": path.stat().st_size}, indent=2), encoding="utf-8"
    )
    valid = [x for x in index if not str(x.get("format", "")).startswith("INVALID")]
    print(
        json.dumps(
            {
                "format": "docx",
                "paragraphs": len(records),
                "image_anchors": sum(x["pics"] for x in records),
                "valid_raster_occurrences": len(valid),
                "duplicates": sum(bool(x.get("duplicate")) for x in index),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, type=Path)
    ap.add_argument("--outdir", required=True, type=Path)
    args = ap.parse_args()
    src, out = args.input.resolve(), args.outdir.resolve()
    out.mkdir(parents=True, exist_ok=True)
    suffix = src.suffix.lower()
    if suffix == ".docx":
        extract_docx(src, out)
    elif suffix == ".doc":
        subprocess.run(
            [
                sys.executable,
                str(Path(__file__).with_name("extract_legacy_doc.py")),
                "--doc",
                str(src),
                "--outdir",
                str(out),
            ],
            check=True,
        )
    else:
        raise SystemExit("Only .doc and .docx compilations are supported")


if __name__ == "__main__":
    main()
