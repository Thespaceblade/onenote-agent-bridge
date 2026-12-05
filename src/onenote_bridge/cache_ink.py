"""Render real handwriting (ink strokes) from OneNote for Mac's local cache — fully on-device.

OneNote keeps its working copy of each page in
  .../OneNote/15.0/cache/*.bin
Most blobs are pasted images (PNG/PDF). The rest hold OneNote objects serialised as MS-ONESTORE
property sets (the same encoding as .one files). In a page's blob, every pen stroke is a
property set whose first property is InkPath (0x1C00340B):

  InkPath bytes = LEB128 varints, zig-zag signed:
      [2*N] then N values = C channels of equal length (X, Y, pressure),
      each channel = first absolute value followed by deltas.
  X/Y are absolute page coordinates in HIMETRIC (1/100 mm).

A page's blob is identified by the page GUID (same GUID as the search index's Entities.GUID).
Reverse-engineered on 2026-12-05 against OneNote for Mac 16.x; validated visually on real pages.
Files are only read (byte copies), never modified.
"""

from __future__ import annotations

import io
import os
import struct
import uuid
from dataclasses import dataclass
from pathlib import Path

CACHE_DIR = Path(
    os.environ.get(
        "ONENOTE_CACHE_DIR",
        Path.home()
        / "Library/Containers/com.microsoft.onenote.mac/Data/Library/Application Support"
        / "Microsoft User Data/OneNote/15.0/cache",
    )
)
PRID_INK_PATH = struct.pack("<I", 0x1C00340B)
HIMETRIC_PER_INCH = 2540
_FIXED = {1: 0, 2: 0, 3: 1, 4: 2, 5: 4, 6: 8, 8: 0, 0xA: 0, 0xC: 0}


# ---------------------------------------------------------------- decoding
def _varints(data: bytes) -> list[int]:
    out, v, s = [], 0, 0
    for x in data:
        v |= (x & 0x7F) << s
        s += 7
        if not x & 0x80:
            out.append((v >> 1) ^ -(v & 1))  # zig-zag
            v = s = 0
    return out


def decode_ink_path(data: bytes) -> list[tuple[int, int]] | None:
    vals = _varints(data)
    if not vals:
        return None
    body = vals[1 : 1 + vals[0]]
    for nch in (3, 2, 4):
        if not body or len(body) % nch:
            continue
        m = len(body) // nch
        chans = []
        for c in range(2):
            acc, t = [], 0
            for k, v in enumerate(body[c * m : (c + 1) * m]):
                t = v if k == 0 else t + v
                acc.append(t)
            chans.append(acc)
        pts = list(zip(*chans))
        # sanity: real strokes move smoothly and stay on the page
        jump = max((abs(a[0] - b[0]) + abs(a[1] - b[1]) for a, b in zip(pts, pts[1:])), default=0)
        if jump < 1500 and min(p[1] for p in pts) >= 0 and min(p[0] for p in pts) >= 0:
            return pts
    return None


def _property_set_at(b: bytes, off: int) -> dict[int, bytes] | None:
    """Parse an MS-ONESTORE PropertySet (u16 count, prids, data) starting at `off`."""
    if off < 0 or off + 2 > len(b):
        return None
    cnt = struct.unpack_from("<H", b, off)[0]
    if not 1 <= cnt <= 40 or off + 2 + 4 * cnt > len(b):
        return None
    prids = struct.unpack_from(f"<{cnt}I", b, off + 2)
    p = off + 2 + 4 * cnt
    out: dict[int, bytes] = {}
    for pr in prids:
        t = (pr >> 26) & 0x1F
        if t in _FIXED:
            n = _FIXED[t]
            out[pr & 0x7FFFFFFF] = b[p : p + n]
            p += n
        elif t == 7:
            if p + 4 > len(b):
                return None
            n = struct.unpack_from("<I", b, p)[0]
            p += 4
            if n > len(b) - p:
                return None
            out[pr & 0x7FFFFFFF] = b[p : p + n]
            p += n
        elif t in (9, 0xB, 0xD):
            p += 4
        else:
            return None  # nested types never occur in stroke objects
        if p > len(b):
            return None
    return out


def strokes_in_blob(b: bytes) -> list[list[tuple[int, int]]]:
    strokes = []
    i = b.find(PRID_INK_PATH)
    while i != -1:
        props = _property_set_at(b, i - 2)  # InkPath is the first property of a stroke object
        if props and 0x1C00340B in props:
            pts = decode_ink_path(props[0x1C00340B])
            if pts:
                strokes.append(pts)
        i = b.find(PRID_INK_PATH, i + 4)
    return strokes


# ---------------------------------------------------------------- locating a page
def _read_stable(path: Path) -> bytes:
    for _ in range(3):
        st = path.stat()
        data = path.read_bytes()
        if path.stat().st_mtime_ns == st.st_mtime_ns and len(data) == st.st_size:
            return data
    return data


def find_page_blob(page_guid: str, title: str = "", cache_dir: Path = CACHE_DIR) -> tuple[Path, bytes] | None:
    """Newest cache blob that contains this page's GUID and ink strokes. A blob can also mention
    other pages' GUIDs (links, page lists), so prefer one that also carries the page's title."""
    try:
        key = uuid.UUID(page_guid.strip("{}")).bytes_le
    except ValueError:
        return None
    title_key = title.strip().encode("utf-16-le") if title.strip() else None
    files = sorted(cache_dir.glob("*.bin"), key=lambda f: f.stat().st_mtime, reverse=True)
    fallback = None
    for f in files:
        try:
            with open(f, "rb") as fh:
                head = fh.read(4)
            if head in (b"\x89PNG", b"%PDF"):
                continue
            data = _read_stable(f)
        except OSError:
            continue
        if key in data and PRID_INK_PATH in data:
            if title_key is None or title_key in data:
                return f, data
            fallback = fallback or (f, data)
    return fallback


# ---------------------------------------------------------------- rendering
@dataclass
class InkRender:
    tiles: list[bytes]
    strokes: int
    size_px: tuple[int, int]
    source: str
    source_modified: float


def render_page_ink(page_guid: str, title: str = "", px_per_inch: float = 150,
                    max_tile_px: int = 1400) -> InkRender | None:
    from PIL import Image, ImageDraw, ImageFont

    found = find_page_blob(page_guid, title)
    if not found:
        return None
    path, data = found
    strokes = strokes_in_blob(data)
    if not strokes:
        return None
    sc = px_per_inch / HIMETRIC_PER_INCH
    xs = [x for s in strokes for x, _ in s]
    ys = [y for s in strokes for _, y in s]
    top = max(0, min(ys) * sc - 60)
    W = int(max(xs) * sc + 50)
    H = int(max(ys) * sc - top + 50)
    img = Image.new("RGB", (max(W, 400), max(H, 200)), "white")
    d = ImageDraw.Draw(img)
    width = max(2, round(px_per_inch / 75))
    for s in strokes:
        pts = [(x * sc, y * sc - top) for x, y in s]
        if len(pts) == 1:
            x, y = pts[0]
            d.ellipse([x - width, y - width, x + width, y + width], fill="black")
        else:
            d.line(pts, fill="black", width=width, joint="curve")
    if title:
        try:
            font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 22)
        except Exception:
            font = ImageFont.load_default()
        d.text((12, 8), title, fill=(120, 120, 120), font=font)
    tiles = []
    for y0 in range(0, img.height, max_tile_px):
        buf = io.BytesIO()
        img.crop((0, y0, img.width, min(img.height, y0 + max_tile_px))).save(buf, "PNG", optimize=True)
        tiles.append(buf.getvalue())
    return InkRender(tiles, len(strokes), img.size, path.name, path.stat().st_mtime)
