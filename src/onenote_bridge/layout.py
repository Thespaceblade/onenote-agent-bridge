"""Where things sit on a OneNote page, read from OneNote for Mac's local cache (on-device).

Used to place appended images neatly: below everything already on the page, lined up with the
page's left margin, snapped to its grid. Reverse-engineered on 2026-12-09 (OneNote for Mac 16.x):

  * Layout objects (outlines = text boxes, pictures) are MS-ONESTORE property sets with
    OffsetFromParentHoriz/Vert (0x14001C14/15) and LayoutMaxWidth/Height (0x14001C1B/1C),
    all floats in HALF-INCHES. A picture pasted straight onto the canvas carries its own offset
    (top-left, page coordinates); one inside a text box carries only its size.
  * Ink strokes are absolute page coordinates in HIMETRIC (1/100 mm), see cache_ink.
  * On screen at 100% zoom one page inch is 96 points, and the page's (0, 0) is the top-left of
    the "Current page" layout area, whose Accessibility position tracks scrolling exactly.
  * OneNote's scrollable height is (bottom of the lowest content) + 405 pt, never less than one
    11-inch page. So OneNote itself tells us where the page's content ends, text boxes included.
  * OneNote for Mac doesn't store the paper style in its cache and leaves the grid out of Save
    As PDF and thumbnails, so grid sizes were measured from handwriting on the user's own pages
    (paper style read through Accessibility): stroke bottoms repeat at the grid spacing and sit
    ~0.016 inch below a line. Small Grid: 1/6 inch (12 pt), lines at y = 0 mod 1/6 (5 pages).
    Medium Grid: 0.39375 inch (1 cm), lines ~0.145 inch below each multiple (4 pages, +-0.01).
The cache is only ever read.
"""

from __future__ import annotations

import cmath
import math
import struct
from dataclasses import dataclass, field

from . import cache_ink as ci

OFF_H, OFF_V, MAX_W, MAX_H, PIC_W = 0x14001C14, 0x14001C15, 0x14001C1B, 0x14001C1C, 0x140034CD
HIMETRIC_PER_INCH = 2540
PT_PER_INCH = 96  # OneNote for Mac canvas points per page inch at 100% zoom
SCROLL_PAD_PT = 405  # OneNote lets you scroll this far past the lowest content
MIN_PAGE_IN = 11.0  # the scrollable page is never shorter than this
PASTE_DY_IN = 7 / 96  # a paste lands 7 pt above the click point
LEFT_MARGIN_IN = 0.5  # OneNote moves a new text box that starts left of this to it

# Paper style -> (square size, y of the first horizontal line mod the size), inches. Only sizes
# measured on real pages are listed; anything else is read from the handwriting (ink_period).
GRID_IN = {"Small Grid": (1 / 6, 0.0), "Medium Grid": (0.39375, 0.145)}
SIT_IN = 0.016  # handwriting stroke bottoms sit this far below the line they're written on


@dataclass
class Box:
    x: float  # inches from the page's left
    y: float  # inches from the page's top
    w: float
    h: float

    @property
    def bottom(self) -> float:
        return self.y + self.h


@dataclass
class PageLayout:
    pictures: list[Box] = field(default_factory=list)  # pasted straight onto the canvas
    outlines: list[Box] = field(default_factory=list)  # text boxes (height unknown: h = min height)
    inline: list[tuple[float, float]] = field(default_factory=list)  # (w, h) of pictures inside text boxes
    ink: Box | None = None  # bounding box of every stroke
    ink_bottoms: list[float] = field(default_factory=list)  # per stroke, inches

    def cache_bottom(self) -> float:
        """Lowest content the cache knows about (text box heights are only estimated)."""
        b = [p.bottom for p in self.pictures] + [o.y + max(o.h, 0.35) for o in self.outlines]
        if self.ink:
            b.append(self.ink.bottom)
        return max(b, default=0.0)

    def ends_with_image(self, bottom: float) -> bool:
        """Is the lowest thing on the page (ending at `bottom`) an image with no handwriting
        under it yet? Then it still needs its space for work."""
        ink = self.ink.bottom if self.ink else 0.0
        for p in self.pictures:
            if abs(p.bottom - bottom) < 0.5 and ink < p.y + 0.3:
                return True
        if self.outlines and self.inline:
            low = max(self.outlines, key=lambda o: o.y)
            if ink < low.y + 0.3 and any(abs(low.y + h + c - bottom) < 0.35
                                         for _w, h in self.inline for c in (0.0, 0.3, 0.6)):
                return True
        return False

    def first_picture(self) -> Box | None:
        pics = [p for p in self.pictures if p.w > 0.3]
        return min(pics, key=lambda p: p.y) if pics else None

    def title_box(self) -> Box | None:
        return min(self.outlines, key=lambda o: o.y) if self.outlines else None


def _f(ps: dict, k: int) -> float | None:
    v = ps.get(k)
    return struct.unpack("<f", v)[0] if v is not None and len(v) == 4 else None


def _sets_with(b: bytes, prid: int):
    key = struct.pack("<I", prid)
    i = b.find(key)
    seen = set()
    while i != -1:
        for k in range(40):
            o = i - 2 - 4 * k
            if o < 0:
                break
            if struct.unpack_from("<H", b, o)[0] <= k:
                continue
            ps = ci._property_set_at(b, o)
            if ps and prid in ps:
                if o not in seen:
                    seen.add(o)
                    yield o, ps
                break
        i = b.find(key, i + 1)


def read_layout(page_guid: str, title: str = "") -> PageLayout | None:
    """Every revision of every layout object in the page's cache blob (old positions included,
    which only makes 'below everything' more cautious)."""
    found = ci.find_page_blob(page_guid, title) or ci.find_page_blob(page_guid, title, require_ink=False)
    if not found:
        return None
    _path, b = found
    out = PageLayout()
    for _o, ps in _sets_with(b, MAX_W):
        x, y, w, h = _f(ps, OFF_H), _f(ps, OFF_V), _f(ps, MAX_W), _f(ps, MAX_H)
        if w is None or h is None or not (0 < w < 200 and 0 <= h < 400):
            continue
        if PIC_W in ps:
            if x is None or y is None:
                out.inline.append((w / 2, h / 2))
            elif 0 <= x < 200 and 0 <= y < 4000:
                out.pictures.append(Box(x / 2, y / 2, w / 2, h / 2))
        elif x is not None and y is not None and (x, y) != (0.0, 0.0) and 0 <= x < 200 and 0 <= y < 4000:
            out.outlines.append(Box(x / 2, y / 2, w / 2, h / 2))
    strokes = ci.strokes_in_blob(b)
    if strokes:
        xs0 = min(min(s[0::2]) for s in strokes)
        xs1 = max(max(s[0::2]) for s in strokes)
        bots = [max(s[1::2]) / HIMETRIC_PER_INCH for s in strokes]
        ys0 = min(min(s[1::2]) for s in strokes) / HIMETRIC_PER_INCH
        out.ink = Box(xs0 / HIMETRIC_PER_INCH, ys0, (xs1 - xs0) / HIMETRIC_PER_INCH, max(bots) - ys0)
        out.ink_bottoms = [b for s, b in zip(strokes, bots) if len(s) > 8]
    return out


def ink_period(bottoms: list[float]) -> tuple[float, float] | None:
    """(square size in inches, strength) if handwriting baselines repeat on a grid. Writers on
    grid paper put letters on the lines, so stroke bottoms cluster at multiples of the spacing."""
    if len(bottoms) < 200:
        return None
    best = None
    for k in range(12, 0, -1):  # 1 inch .. 1/12 inch; a finer period must clearly win
        p = k / 12
        z = abs(sum(cmath.exp(2j * math.pi * y / p) for y in bottoms)) / len(bottoms)
        if best is None or z > best[1] * 1.25:
            best = (p, z)
    return best if best and best[1] > 0.3 else None


def ink_phase(bottoms: list[float], step: float) -> tuple[float, float] | None:
    """(y of the grid's first line mod step, strength) from where handwriting sits, if clear."""
    if len(bottoms) < 200:
        return None
    z = sum(cmath.exp(2j * math.pi * y / step) for y in bottoms) / len(bottoms)
    if abs(z) < 0.3:
        return None
    return ((cmath.phase(z) / (2 * math.pi)) * step - SIT_IN) % step, abs(z)


def snap(v: float, step: float, how: str = "nearest", origin: float = 0.0) -> float:
    n = (v - origin) / step
    n = math.ceil(n - 1e-6) if how == "up" else round(n)
    return round(origin + n * step, 6)


# A click less than about 0.35 inch under an image lands in the image's box (OneNote keeps an
# empty line under a pasted image), so a new box needs at least this much room below one.
IMAGE_CLEAR_IN = 0.6


def gap_under(gap: float, below_image: bool, work: float = 0.0) -> float:
    """Room to leave under the last thing: `gap`, but at least IMAGE_CLEAR_IN under an image,
    and `work` (blank space for writing, only when asked for) under an image this call added."""
    return max(gap, IMAGE_CLEAR_IN, work) if below_image else gap


def first_y(bottom: float, grid: float, origin: float, gap: float, below_image: bool) -> float:
    """Top of the first new box: `gap` below the lowest content, on a grid line (see gap_under).
    Nothing extra for work under what's already on the page."""
    return snap(bottom + gap_under(gap, below_image), grid, "up", origin)
