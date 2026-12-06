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
from array import array
import mmap
import os
import struct
import threading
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


def decode_ink_path(data: bytes) -> array | None:
    """Return a flat array [x0, y0, x1, y1, ...] (HIMETRIC), or None if it doesn't look like a stroke."""
    vals = _varints(data)
    if not vals:
        return None
    body = vals[1 : 1 + vals[0]]
    for nch in (3, 2, 4):
        if not body or len(body) % nch:
            continue
        m = len(body) // nch
        xs, ys = body[0:m], body[m : 2 * m]
        out = array("i", bytes(8 * m))
        x = y = 0
        jump = 0
        ok = True
        for k in range(m):
            dx, dy = xs[k], ys[k]
            if k == 0:
                x, y = dx, dy
            else:
                x += dx
                y += dy
                j = abs(dx) + abs(dy)
                if j > jump:
                    jump = j
            if x < 0 or y < 0 or x > 50_000_000 or y > 50_000_000:  # 500 m of page = garbage
                ok = False
                break
            out[2 * k] = x
            out[2 * k + 1] = y
        # sanity: real strokes move smoothly and stay on the page
        if ok and jump < 1500:
            return out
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


def strokes_in_blob(b: bytes) -> list[array]:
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


# Per-file facts, keyed by (mtime_ns, size) so they're recomputed only when a blob changes.
# Searching uses mmap, so blobs are never loaded into Python memory just to be scanned.
_file_kind: dict[Path, tuple[tuple[int, int], str]] = {}  # "image" | "ink" | "other"
_miss_memo: dict[tuple, tuple] = {}  # (guid, title, require_ink) -> file state at miss
_lock = threading.Lock()


def _kind(path: Path, sig: tuple[int, int]) -> str:
    cached = _file_kind.get(path)
    if cached and cached[0] == sig:
        return cached[1]
    kind = "other"
    try:
        with open(path, "rb") as fh:
            head = fh.read(4)
            if head in (b"\x89PNG", b"%PDF"):
                kind = "image"
            elif sig[1] > 0:
                with mmap.mmap(fh.fileno(), 0, access=mmap.ACCESS_READ) as mm:
                    kind = "ink" if mm.find(PRID_INK_PATH) != -1 else "other"
    except (OSError, ValueError):
        return "other"
    _file_kind[path] = (sig, kind)
    return kind


def cache_files(cache_dir: Path) -> list[Path]:
    """Every cache blob. Content made on this Mac (new ink, pasted images) sits in cache/tmp
    until OneNote has uploaded it, so look there too."""
    return list(cache_dir.glob("*.bin")) + list((cache_dir / "tmp").glob("*.bin"))


def _object_files(cache_dir: Path, kinds: tuple[str, ...] = ("ink",)) -> list[tuple[Path, tuple[int, int], float]]:
    """Cache blobs holding OneNote objects (not pasted images), newest first."""
    out = []
    for f in cache_files(cache_dir):
        try:
            st = f.stat()
        except OSError:
            continue
        sig = (st.st_mtime_ns, st.st_size)
        if _kind(f, sig) in kinds:
            out.append((f, sig, st.st_mtime))
    for gone in [p for p in _file_kind if p.parent in (cache_dir, cache_dir / "tmp") and not p.exists()]:
        del _file_kind[gone]
    return sorted(out, key=lambda t: t[2], reverse=True)


def pages_with_fresh_ink(pages: list, since_ts: float, cache_dir: Path = CACHE_DIR) -> dict[str, float]:
    """{page id: cache mtime} for pages whose ink is in a cache blob written since `since_ts`.
    OneNote's text index recognises handwriting minutes late (or not at all), but ink drawn on
    this Mac lands in cache/tmp within about a minute, so this is how fresh handwriting is found."""
    with _lock:
        files = [(f, mt) for f, _sig, mt in _object_files(cache_dir, ("ink",)) if mt >= since_ts]
    if not files:
        return {}
    keys = []
    for p in pages:
        try:
            keys.append((p, uuid.UUID(p.id.strip("{}")).bytes_le,
                         p.title.strip().encode("utf-16-le") if p.title.strip() else None))
        except ValueError:
            pass
    out: dict[str, float] = {}
    for f, mt in files:
        try:
            with open(f, "rb") as fh, mmap.mmap(fh.fileno(), 0, access=mmap.ACCESS_READ) as mm:
                for p, key, tkey in keys:
                    if p.id in out:
                        continue
                    if mm.find(key) != -1 and (tkey is None or mm.find(tkey) != -1):
                        out[p.id] = mt
        except (OSError, ValueError):
            continue
    return out


def stroke_signature(page_guid: str, title: str = "", cache_dir: Path = CACHE_DIR):
    """Counter of the page's strokes (by their exact points) plus the blob's mtime, or None."""
    from collections import Counter

    found = find_page_blob(page_guid, title, cache_dir)
    if not found:
        return None
    path, data = found
    return Counter(s.tobytes() for s in strokes_in_blob(data)), path.stat().st_mtime


def warm_up(cache_dir: Path = CACHE_DIR) -> None:
    """Classify cache files ahead of the first view_page call (runs in a background thread)."""
    try:
        with _lock:
            _object_files(cache_dir)
    except Exception:
        pass


def find_page_blob(page_guid: str, title: str = "", cache_dir: Path = CACHE_DIR,
                   require_ink: bool = True) -> tuple[Path, bytes] | None:
    """Newest cache blob that contains this page's GUID (and ink strokes, unless require_ink=False).
    A blob can also mention other pages' GUIDs (links, page lists), so prefer one that also
    carries the page's title."""
    try:
        key = uuid.UUID(page_guid.strip("{}")).bytes_le
    except ValueError:
        return None
    title_key = title.strip().encode("utf-16-le") if title.strip() else None
    with _lock:
        files = _object_files(cache_dir, ("ink",) if require_ink else ("ink", "other"))
        state = tuple((f.name, sig) for f, sig, _ in files)
        memo_key = (key, title_key, require_ink)
        if _miss_memo.get(memo_key) == state:
            return None  # nothing changed since we last failed to find this page
        fallback = None
        for f, _sig, _ in files:
            try:
                with open(f, "rb") as fh, mmap.mmap(fh.fileno(), 0, access=mmap.ACCESS_READ) as mm:
                    if mm.find(key) == -1:
                        continue
                    titled = title_key is None or mm.find(title_key) != -1
            except (OSError, ValueError):
                continue
            if titled:
                return f, _read_stable(f)
            fallback = fallback or f
        if fallback:
            return fallback, _read_stable(fallback)
        _miss_memo[memo_key] = state
        return None


# ---------------------------------------------------------------- rendering
PX_PER_INCH = 150
MAX_WIDTH_PX = 2000  # wider pages are scaled down so a tile stays readable and small
TILE_PX = 1400
GAP_PX = 120  # vertical gaps bigger than this (no ink) are skipped between tiles


@dataclass
class PageInk:
    strokes: list[array]  # flat [x0, y0, x1, y1, ...] in HIMETRIC, compact
    spans: list[tuple[int, int]]  # (min_y, max_y) per stroke, HIMETRIC
    scale: float  # px per HIMETRIC
    left_px: int  # left crop
    width_px: int
    tiles: list[list[tuple[int, int]]]  # each tile = stacked bands (top_px, bottom_px) of ink
    source: str
    source_modified: float


@dataclass
class InkRender:
    tiles: list[tuple[int, bytes]]  # (1-based part number, PNG)
    parts: int
    strokes: int
    size_px: tuple[int, int]
    source: str
    source_modified: float


_page_cache: dict[tuple[str, tuple], PageInk] = {}
HEADER_PX = 28
SEP_PX = 16


def load_page_ink(page_guid: str, title: str = "") -> PageInk | None:
    found = find_page_blob(page_guid, title)
    if not found:
        return None
    path, data = found
    st = path.stat()
    ck = (path.name, (st.st_mtime_ns, st.st_size))
    if ck in _page_cache:
        return _page_cache[ck]
    strokes = strokes_in_blob(data)
    del data
    if not strokes:
        return None
    min_x = min(min(s[0::2]) for s in strokes)
    max_x = max(max(s[0::2]) for s in strokes)
    ink_spans = [(min(s[1::2]), max(s[1::2])) for s in strokes]
    scale = PX_PER_INCH / HIMETRIC_PER_INCH
    left = max(0.0, min_x * scale - 40)
    if max_x * scale - left + 40 > MAX_WIDTH_PX:
        scale = (MAX_WIDTH_PX - 80) / max(max_x - min_x, 1)
        left = max(0.0, min_x * scale - 40)
    # vertical stretches that contain ink ("bands"), with empty space between them dropped
    bands: list[list[float]] = []
    for y0, y1 in sorted((a * scale, b * scale) for a, b in ink_spans):
        if bands and y0 <= bands[-1][1] + GAP_PX:
            bands[-1][1] = max(bands[-1][1], y1)
        else:
            bands.append([y0, y1])
    pieces: list[tuple[int, int]] = []
    for y0, y1 in bands:
        top, bottom = int(max(0, y0 - 25)), int(y1 + 25)
        while bottom - top > TILE_PX:  # very tall stretch: cut it
            pieces.append((top, top + TILE_PX))
            top += TILE_PX
        pieces.append((top, bottom))
    tiles: list[list[tuple[int, int]]] = []
    used = TILE_PX + 1
    for t, b in pieces:
        h = b - t + SEP_PX
        if tiles and used + h <= TILE_PX:
            tiles[-1].append((t, b))
            used += h
        else:
            tiles.append([(t, b)])
            used = h
    width = int(max_x * scale - left + 40)
    page = PageInk(strokes, ink_spans, scale, int(left), width, tiles, path.name, st.st_mtime)
    if len(_page_cache) >= 2:
        _page_cache.pop(next(iter(_page_cache)))
    _page_cache[ck] = page
    return page


def _draw_tile(page: PageInk, bands: list[tuple[int, int]], label: str = "") -> bytes:
    from PIL import Image, ImageDraw, ImageFont

    height = HEADER_PX + sum(b - t for t, b in bands) + SEP_PX * (len(bands) - 1)
    img = Image.new("L", (max(page.width_px, 400), max(height, 60)), 255)
    d = ImageDraw.Draw(img)
    w = max(2, round(page.scale * HIMETRIC_PER_INCH / 75))
    sc, lx = page.scale, page.left_px
    y_off = HEADER_PX
    for k, (top, bottom) in enumerate(bands):
        if k:  # dashed divider = skipped empty space
            for x in range(0, img.width, 18):
                d.line([(x, y_off - SEP_PX // 2), (x + 9, y_off - SEP_PX // 2)], fill=180, width=1)
        d_top = y_off - top
        for s, (y0, y1) in zip(page.strokes, page.spans):
            if y1 * sc < top - w or y0 * sc > bottom + w:
                continue
            pts = [(s[i] * sc - lx, s[i + 1] * sc + d_top) for i in range(0, len(s), 2)]
            if len(pts) == 1:
                x, y = pts[0]
                d.ellipse([x - w, y - w, x + w, y + w], fill=0)
            else:
                d.line(pts, fill=0, width=w, joint="curve")
        # keep ink from spilling into neighbours
        y_off += bottom - top
        d.rectangle([0, y_off, img.width, y_off + SEP_PX - 1], fill=255)
        y_off += SEP_PX
    d.rectangle([0, 0, img.width, HEADER_PX - 1], fill=240)
    if label:
        try:
            font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 17)
        except Exception:
            font = ImageFont.load_default()
        d.text((8, 5), label, fill=90, font=font)
    buf = io.BytesIO()
    img.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def render_page_ink(page_guid: str, title: str = "", parts: list[int] | None = None,
                    max_parts: int = 6) -> InkRender | None:
    """Render only the requested parts (1-based; default: the first `max_parts`)."""
    page = load_page_ink(page_guid, title)
    if page is None:
        return None
    n = len(page.tiles)
    wanted = [p for p in (parts or range(1, min(n, max_parts) + 1)) if 1 <= p <= n] or [1]
    out = []
    for p in wanted:
        label = f"{title}  (part {p}/{n})" if n > 1 else title
        if len(page.tiles[p - 1]) > 1:
            label += "  · dashed lines = empty space skipped"
        out.append((p, _draw_tile(page, page.tiles[p - 1], label)))
    height = sum(b - t for tile in page.tiles for t, b in tile)
    return InkRender(out, n, len(page.strokes), (page.width_px, height), page.source, page.source_modified)
