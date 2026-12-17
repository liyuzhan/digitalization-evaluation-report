#!/usr/bin/env python3
"""Extract text, paragraph image anchors, and embedded raster images from Word 97 .doc."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import struct
from pathlib import Path

from PIL import Image


FREESECT, ENDOFCHAIN = 0xFFFFFFFF, 0xFFFFFFFE


class CFB:
    def __init__(self, path: Path):
        self.data = path.read_bytes()
        if self.data[:8] != bytes.fromhex("d0cf11e0a1b11ae1"):
            raise ValueError("Not a Word 97 Compound File Binary document")
        self.sector_size = 1 << struct.unpack_from("<H", self.data, 0x1E)[0]
        self.mini_sector_size = 1 << struct.unpack_from("<H", self.data, 0x20)[0]
        self.num_fat = struct.unpack_from("<I", self.data, 0x2C)[0]
        self.first_dir = struct.unpack_from("<I", self.data, 0x30)[0]
        self.mini_cutoff = struct.unpack_from("<I", self.data, 0x38)[0]
        self.first_mini_fat = struct.unpack_from("<I", self.data, 0x3C)[0]
        self.num_mini_fat = struct.unpack_from("<I", self.data, 0x40)[0]
        self.first_difat = struct.unpack_from("<I", self.data, 0x44)[0]
        self.num_difat = struct.unpack_from("<I", self.data, 0x48)[0]
        self._fat()
        self._directory()
        self._mini_fat()

    def u32(self, off: int) -> int:
        return struct.unpack_from("<I", self.data, off)[0]

    def sector(self, sid: int) -> bytes:
        off = (sid + 1) * self.sector_size
        return self.data[off : off + self.sector_size]

    def _fat(self) -> None:
        difat = [self.u32(0x4C + 4 * i) for i in range(109)]
        sid, seen = self.first_difat, set()
        for _ in range(self.num_difat):
            if sid in (FREESECT, ENDOFCHAIN) or sid in seen:
                break
            seen.add(sid)
            sec = self.sector(sid)
            count = self.sector_size // 4 - 1
            difat.extend(struct.unpack_from(f"<{count}I", sec, 0))
            sid = struct.unpack_from("<I", sec, count * 4)[0]
        fat_sids = [s for s in difat if s not in (FREESECT, ENDOFCHAIN)][: self.num_fat]
        self.fat = []
        for sid in fat_sids:
            self.fat.extend(struct.unpack(f"<{self.sector_size // 4}I", self.sector(sid)))

    def _chain(self, start: int, fat: list[int]) -> list[int]:
        result, seen, sid = [], set(), start
        while sid not in (ENDOFCHAIN, FREESECT) and sid < len(fat):
            if sid in seen:
                raise ValueError("CFB chain loop")
            seen.add(sid)
            result.append(sid)
            sid = fat[sid]
        return result

    def _regular(self, start: int, size: int | None = None) -> bytes:
        blob = b"".join(self.sector(s) for s in self._chain(start, self.fat))
        return blob if size is None else blob[:size]

    def _directory(self) -> None:
        raw = self._regular(self.first_dir)
        self.entries = []
        for off in range(0, len(raw), 128):
            ent = raw[off : off + 128]
            if len(ent) < 128 or ent[66] == 0:
                continue
            nlen = struct.unpack_from("<H", ent, 64)[0]
            name = ent[: nlen - 2].decode("utf-16le", "replace") if nlen >= 2 else ""
            self.entries.append(
                {
                    "name": name,
                    "type": ent[66],
                    "start": struct.unpack_from("<I", ent, 116)[0],
                    "size": struct.unpack_from("<Q", ent, 120)[0] & 0xFFFFFFFF,
                }
            )

    def _mini_fat(self) -> None:
        self.mini_fat = []
        if self.num_mini_fat:
            raw = self._regular(self.first_mini_fat)
            self.mini_fat = list(struct.unpack(f"<{len(raw) // 4}I", raw[: len(raw) // 4 * 4]))
        root = next((e for e in self.entries if e["type"] == 5), None)
        self.mini_stream = self._regular(root["start"], root["size"]) if root else b""

    def streams(self) -> dict[str, bytes]:
        result = {}
        for ent in self.entries:
            if ent["type"] != 2:
                continue
            size, start = ent["size"], ent["start"]
            if size < self.mini_cutoff:
                raw = b"".join(
                    self.mini_stream[
                        s * self.mini_sector_size : (s + 1) * self.mini_sector_size
                    ]
                    for s in self._chain(start, self.mini_fat)
                )[:size]
            else:
                raw = self._regular(start, size)
            result[ent["name"]] = raw
        return result


def word_text(word_doc: bytes, table: bytes) -> tuple[str, dict]:
    ident, nfib = struct.unpack_from("<HH", word_doc, 0)
    flags = struct.unpack_from("<H", word_doc, 10)[0]
    fc_clx, lcb_clx = struct.unpack_from("<II", word_doc, 0x1A2)
    clx = table[fc_clx : fc_clx + lcb_clx]
    pos = 0
    while pos < len(clx) and clx[pos] == 1:
        pos += 3 + struct.unpack_from("<H", clx, pos + 1)[0]
    if clx[pos] != 2:
        raise ValueError("Word piece table not found")
    lcb = struct.unpack_from("<I", clx, pos + 1)[0]
    plc = clx[pos + 5 : pos + 5 + lcb]
    n = (lcb - 4) // 12
    cps = struct.unpack_from(f"<{n + 1}I", plc, 0)
    pcd_base = 4 * (n + 1)
    parts = []
    for i in range(n):
        pcd = plc[pcd_base + i * 8 : pcd_base + (i + 1) * 8]
        raw_fc = struct.unpack_from("<I", pcd, 2)[0]
        compressed = bool(raw_fc & 0x40000000)
        addr = (raw_fc & 0x3FFFFFFF) // 2 if compressed else raw_fc
        length = cps[i + 1] - cps[i]
        raw = word_doc[addr : addr + length] if compressed else word_doc[addr : addr + 2 * length]
        parts.append(raw.decode("cp1252", "replace") if compressed else raw.decode("utf-16le", "replace"))
    text = "".join(parts)
    return text, {"ident": hex(ident), "nfib": nfib, "flags": hex(flags), "pieces": n}


def jpeg_end(blob: bytes, start: int) -> int | None:
    i, n = start + 2, len(blob)
    while i < n:
        if blob[i] != 0xFF:
            i += 1
            continue
        while i < n and blob[i] == 0xFF:
            i += 1
        if i >= n:
            return None
        marker = blob[i]
        i += 1
        if marker == 0xD9:
            return i
        if marker == 0xDA:
            while i + 1 < n:
                j = blob.find(b"\xff", i)
                if j < 0 or j + 1 >= n:
                    return None
                k = j + 1
                while k < n and blob[k] == 0xFF:
                    k += 1
                if k >= n:
                    return None
                if blob[k] in (0x00,) or 0xD0 <= blob[k] <= 0xD7:
                    i = k + 1
                    continue
                i = j
                break
            continue
        if marker == 0x01 or 0xD0 <= marker <= 0xD7:
            continue
        if i + 2 > n:
            return None
        seglen = struct.unpack_from(">H", blob, i)[0]
        if seglen < 2 or i + seglen > n:
            return None
        i += seglen
    return None


def raster_images(blob: bytes) -> list[dict]:
    found, start = [], 0
    while True:
        j = blob.find(b"\xff\xd8\xff", start)
        if j < 0:
            break
        end = jpeg_end(blob, j)
        if end and end - j >= 100:
            found.append({"ext": "jpg", "start": j, "data": blob[j:end]})
            start = end
        else:
            start = j + 3
    start = 0
    while True:
        j = blob.find(b"\x89PNG\r\n\x1a\n", start)
        if j < 0:
            break
        iend = blob.find(b"IEND", j + 8)
        if iend > 0:
            end = iend + 8
            found.append({"ext": "png", "start": j, "data": blob[j:end]})
            start = end
        else:
            start = j + 8
    return sorted(found, key=lambda x: x["start"])


def clean(s: str) -> str:
    s = s.replace("\x07", "[CELL]").replace("\x0b", "[LINE]").replace("\x0c", "[PAGE]").replace("\x08", "[DRAW]")
    s = re.sub(r"[\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]", "", s)
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", s)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--doc", required=True, type=Path)
    ap.add_argument("--outdir", required=True, type=Path)
    args = ap.parse_args()
    out = args.outdir.resolve()
    images_dir = out / "images"
    images_dir.mkdir(parents=True, exist_ok=True)

    cfb = CFB(args.doc.resolve())
    streams = cfb.streams()
    (out / "stream_inventory.json").write_text(
        json.dumps({k: len(v) for k, v in streams.items()}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    word_doc = streams["WordDocument"]
    table_name = "1Table" if struct.unpack_from("<H", word_doc, 10)[0] & 0x0200 else "0Table"
    raw_text, info = word_text(word_doc, streams[table_name])
    (out / "text_info.json").write_text(json.dumps(info, indent=2), encoding="utf-8")
    paragraphs = raw_text.split("\r")
    lines, records, anchors = [], [], 0
    for i, para in enumerate(paragraphs):
        n = para.count("\x01")
        anchors += n
        shown = re.sub(r"(\x01)+", lambda m: f"[IMAGE_ANCHOR×{len(m.group(0))}]", clean(para))
        lines.append(f"P{i:04d}\tPICS={n}\t{shown}")
        records.append({"paragraph": i, "pics": n, "text": clean(para)})
    (out / "source_paragraphs.txt").write_text("\n".join(lines), encoding="utf-8")
    (out / "source_paragraphs.json").write_text(
        json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    occurrences, seen, index = 0, {}, []
    for stream_name, blob in sorted(streams.items(), key=lambda kv: (kv[0] != "Data", kv[0])):
        for item in raster_images(blob):
            occurrences += 1
            digest = hashlib.sha256(item["data"]).hexdigest()
            if digest in seen:
                index.append(
                    {
                        "serial": occurrences,
                        "file": seen[digest],
                        "stream": stream_name,
                        "start": item["start"],
                        "format": "DUPLICATE",
                        "size": None,
                        "sha256": digest,
                        "duplicate": True,
                    }
                )
                continue
            name = f"{occurrences:04d}.{item['ext']}"
            path = images_dir / name
            path.write_bytes(item["data"])
            try:
                with Image.open(path) as im:
                    fmt, size = im.format, [im.width, im.height]
                    im.verify()
            except Exception as exc:
                fmt, size = f"INVALID:{exc}", None
            seen[digest] = name
            index.append(
                {
                    "serial": occurrences,
                    "file": name,
                    "stream": stream_name,
                    "start": item["start"],
                    "format": fmt,
                    "size": size,
                    "sha256": digest,
                    "duplicate": False,
                }
            )
    (out / "image_index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    valid = [x for x in index if not str(x.get("format", "")).startswith("INVALID")]
    print(
        json.dumps(
            {
                "paragraphs": len(paragraphs),
                "image_anchors": anchors,
                "raster_occurrences": len(index),
                "valid_raster_occurrences": len(valid),
                "duplicates": sum(bool(x.get("duplicate")) for x in index),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
