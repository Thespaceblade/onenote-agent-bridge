"""MCP server (stdio) exposing OneNote tools: on-device reading, plus adding pages/sections via the app."""

from __future__ import annotations

import json
import os

from mcp.server.fastmcp import FastMCP, Image

from .index import OneNoteIndex

mcp = FastMCP(
    "onenote",
    instructions=(
        "Read-only access to the user's OneNote notebooks on this Mac, including handwriting.\n"
        "Finding things: the user often doesn't label problems, so don't guess from titles. "
        "Use recent_pages (what they're working on now; handwritten_only=true for written work), "
        "skim (one-call preview of many pages: what each starts with, pasted problem text, how much "
        "handwriting) and search (typo-tolerant; matches OneNote's alternate readings of handwriting). "
        "Time filters accept 'today', 'yesterday', '3h', '2d', '1w' or ISO dates.\n"
        "Reading: read_page returns typed text, OCR of pasted images (often the problem statement) "
        "and recognised handwriting, split into numbered blocks that pair each prompt with the "
        "handwriting under it. Recognised handwriting loses math and layout, so to CHECK "
        "handwritten work (math, proofs, diagrams), call view_page to see the real pen strokes "
        "as images (rendered on-device from OneNote's cache). For pasted screenshots, slides and "
        "photos, view_images returns the actual images (read_page only has their OCR text).\n"
        "New handwriting reaches the text index late: if read_page says the cache has "
        "unrecognised pen strokes, or a listing shows handwriting_not_yet_recognised, call "
        "view_page; never conclude a page has no work from read_page alone.\n"
        "If results look stale, call index_status: OneNote for Mac must be running for edits "
        "from other devices to appear.\n"
        "Writing: create_page adds a new page (title + Markdown body) to a section, "
        "create_section adds a section, and append_to_page adds Markdown text and/or images "
        "(file paths or base64, each with an optional caption) at the END of an existing page, "
        "below everything on it, neatly: each item in its own box at the page's left margin, "
        "snapped to the page's grid, with blank squares left under each image for handwritten "
        "work (dry_run=true previews the positions). They drive the OneNote for Mac app itself (it comes to the front "
        "for a few seconds; the clipboard and the user's Draw tool are restored afterwards). They "
        "only ever add: nothing here edits, moves or deletes existing content. Writes need a page "
        "id or exact title (never fuzzy). open_page shows a page in OneNote. Only write when the "
        "user asked you to, and say where you wrote."
    ),
)
_index = OneNoteIndex()


def _j(obj) -> str:
    return json.dumps(obj, indent=1, ensure_ascii=False, default=str)


@mcp.tool()
def list_notebooks() -> str:
    """List open notebooks with their sections and page counts — the map of where things live."""
    out = []
    for n in _index.notebooks():
        secs: dict[str, int] = {}
        for p in n.pages.values():
            secs[p.section] = secs.get(p.section, 0) + 1
        out.append({"notebook": n.title, "id": n.notebook_id, "pages": len(n.pages),
                    "sections": [{"section": s, "pages": c} for s, c in sorted(secs.items())]})
    return _j(out)


@mcp.tool()
def list_pages(notebook: str | None = None, section: str | None = None, since: str | None = None,
               until: str | None = None, limit: int = 100) -> str:
    """List pages (newest edit first). Filter by notebook/section name (substring) and edit time."""
    pages = sorted(_index.all_pages(notebook, section, since, until),
                   key=lambda p: p.modified.isoformat() if p.modified else "", reverse=True)
    return _j([p.summary() for p in pages[:limit]])


@mcp.tool()
def recent_pages(limit: int = 10, notebook: str | None = None, since: str | None = None,
                 handwritten_only: bool = False) -> str:
    """Most recently edited pages — what the user is working on now. handwritten_only=true keeps
    pages that contain handwriting (i.e. written work)."""
    return _j([p.preview() for p in _index.recent_pages(limit, notebook, since, handwritten_only)])


@mcp.tool()
def skim(notebook: str | None = None, section: str | None = None, since: str | None = None,
         until: str | None = None, limit: int = 40) -> str:
    """Preview many pages in one call (newest first): title, what the page starts with (often a
    pasted problem), first handwriting, counts of handwritten words/images/blocks, attachments.
    Use this to find unlabelled work instead of opening pages one by one."""
    return _j(_index.skim(notebook, section, since, until, limit))


@mcp.tool()
def read_page(page: str, notebook: str | None = None, format: str = "markdown") -> str:
    """Read one page. `page` is a page id from any listing, or a title (fuzzy; newest match wins).
    format: 'markdown' (default) or 'text'."""
    p = _index.get_page(page, notebook)
    out = p.to_markdown() if format == "markdown" else f"{p.title}\n\n{p.to_text()}"
    if not p.has_ink():
        from .cache_ink import stroke_signature

        sig = stroke_signature(p.id, p.title)
        if sig and sum(sig[0].values()):
            out += (f"\n\n> Note: OneNote's cache has {sum(sig[0].values())} pen strokes on this "
                    "page that its text index hasn't recognised yet, so the handwriting isn't in "
                    "the text above. Call view_page to see it.")
    return out


@mcp.tool()
def search(query: str, notebook: str | None = None, since: str | None = None,
           until: str | None = None, fuzzy: bool = True, limit: int = 20) -> str:
    """Search titles, typed text, pasted-image OCR and handwriting. All words must match;
    fuzzy=true also accepts near-misses, which helps with misread handwriting."""
    return _j(_index.search(query, notebook, limit, since, until, fuzzy))


@mcp.tool()
def view_page(page: str, notebook: str | None = None, part: int | None = None,
              sync: bool = True) -> list:
    """See the page's actual handwriting — every pen stroke rendered to PNG from OneNote's local
    cache (on-device, live). Use this to check handwritten math, proofs and diagrams. Only ink
    is drawn; get typed text and pasted-image text from read_page. Long pages come back as
    several images top-to-bottom; pass part=N (1-based) for one. sync=true (default) first asks
    OneNote to sync, so work just written or erased on an iPad/phone shows up (adds a few
    seconds)."""
    from datetime import datetime

    from .cache_ink import render_page_ink

    p = _index.get_page(page, notebook)
    synced = None
    if sync:
        from .app_control import sync_and_wait

        synced = sync_and_wait(p)
    r = render_page_ink(p.id, p.title, [part] if part else None)
    if r is None:
        return [f"No handwriting found in OneNote's local cache for {p.notebook} › {p.section} › "
                f"{p.title}. The page may have no ink, or OneNote for Mac hasn't opened/synced it "
                "yet (open the notebook in OneNote for Mac)."]
    when = datetime.fromtimestamp(r.source_modified).strftime("%Y-%m-%d %H:%M:%S")
    shown = ", ".join(str(i) for i, _ in r.tiles)
    out: list = [f"{p.notebook} › {p.section} › {p.title}: {r.strokes} pen strokes in {r.parts} "
                 f"part(s) (stretches of the page with ink, top to bottom; showing {shown}). "
                 f"Cache updated {when}. Ink only — typed text and pasted images are in read_page."
                 + ("" if synced is None else
                    " Synced with OneNote just now." if synced.get("page_updated") else
                    " Asked OneNote to sync; nothing newer arrived for this page." if synced.get("synced")
                    else f" Couldn't sync ({synced.get('reason')}).")
                 + " This is the latest version that has reached this Mac: if the user just wrote "
                   "or erased on another device and it isn't reflected, it hasn't synced yet."]
    for i, png in r.tiles:
        out.append(Image(data=png, format="png"))
    if r.parts > len(r.tiles) and not part:
        out.append(f"More below: call view_page again with part={len(r.tiles) + 1}..{r.parts}.")
    return out


@mcp.tool()
def view_images(page: str, notebook: str | None = None, start: int = 1, limit: int = 6) -> list:
    """See the images pasted into a page (screenshots, slides, photos, problem statements) as the
    actual images, read on-device from OneNote's cache. read_page only has their OCR text; use
    this when a diagram, graph, table or equation in a pasted image matters. Images come in page
    order; use start/limit to page through pages with many images."""
    from .cache_images import encode_for_agent, page_images

    p = _index.get_page(page, notebook)
    imgs = page_images(p.id, p.title)
    if imgs is None:
        return [f"{p.notebook} › {p.section} › {p.title} isn't in OneNote's local cache yet "
                "(open the notebook in OneNote for Mac)."]
    if not imgs:
        return [f"No pasted images found on {p.notebook} › {p.section} › {p.title}."]
    start = max(1, start)
    chosen = imgs[start - 1 : start - 1 + max(1, min(limit, 10))]
    out: list = [f"{p.notebook} › {p.section} › {p.title}: {len(imgs)} pasted image(s); "
                 f"showing {start}–{start + len(chosen) - 1}."]
    for k, im in enumerate(chosen, start):
        data, fmt = encode_for_agent(im)
        out.append(f"image {k}/{len(imgs)} ({im.width}×{im.height})")
        out.append(Image(data=data, format=fmt))
    if start - 1 + len(chosen) < len(imgs):
        out.append(f"More: call view_images again with start={start + len(chosen)}.")
    return out


READ_ONLY = os.environ.get("ONENOTE_BRIDGE_READ_ONLY", "").lower() in ("1", "true", "yes")


def _write_tool(fn):
    return fn if READ_ONLY else mcp.tool()(fn)


@mcp.tool()
def open_page(page: str, notebook: str | None = None) -> str:
    """Show a page in the OneNote for Mac app (e.g. so the user can look at it). Changes nothing."""
    from .app_control import open_page as _open

    return _j(_open(_index, page, notebook))


@_write_tool
def create_page(notebook: str, section: str, title: str, body: str = "",
                body_format: str = "markdown") -> str:
    """Add a NEW page at the end of a section, with a title and optional body. body_format
    'markdown' (default: headings, bullets, numbered lists, **bold**, *italic*, `code`, links
    keep their formatting) or 'text'. Notebook/section are names from list_notebooks (exact or
    unique partial). Uses the OneNote app itself, so it syncs like any page the user makes;
    OneNote comes to the front for a few seconds. Never changes existing pages."""
    from .app_control import create_page as _create

    return _j(_create(_index, notebook, section, title, body, body_format))


@_write_tool
def create_section(notebook: str, name: str) -> str:
    """Add a new section to a notebook (OneNote also gives it one empty page). Then use
    create_page to add pages to it; the new section is usable once OneNote has indexed it,
    usually within a minute."""
    from .app_control import create_section as _create

    return _j(_create(_index, notebook, name))


@_write_tool
def append_to_page(page: str, notebook: str | None = None, section: str | None = None,
                   markdown: str = "", images: list[str] | None = None,
                   captions: list[str] | None = None, image_width: float | None = None,
                   allow_duplicates: bool = False, layout: str = "grid",
                   space_below_squares: int | None = None, gap_squares: int = 2,
                   dry_run: bool = False) -> str:
    """Add to the END of an existing page, below everything already on it (handwriting and
    other content are never touched). `markdown`: text to add first (formatting kept).
    `images`: local PNG/JPEG paths, data: URIs or base64, added in order; `captions`: optional
    bold line above each image (same order). `page` must be a page id or the exact title (use
    notebook/section if titles repeat). Several images in one call is fine, e.g. all problems
    of a practice exam. Images already on the page (same pixels) are skipped unless
    allow_duplicates=true.
    layout="grid" (default) places each item neatly: at the page's left margin (its first
    image's left edge, else the title's), snapped to the page's grid, gap_squares below the
    lowest handwriting/image/text, and each next item gap_squares under the previous one (at
    least 0.6 inch under an image, or it would land in that image's box). No extra room is left
    for work unless space_below_squares is given (blank squares under each image added). All images in one call get the same width:
    image_width points (72 per inch), else the page's first image's width, else 5 inches, rounded
    to whole squares; full resolution is kept. layout="flow" puts everything in one box at the
    bottom left instead. dry_run=true returns where everything would go without writing.
    Returns whether OneNote saved the images, whether the page's existing text and ink are
    unchanged, and where each item was placed (read back from OneNote's saved page)."""
    from .app_control import append_to_page as _append

    return _j(_append(_index, page, notebook, markdown, images, captions, image_width,
                      section=section, allow_duplicates=allow_duplicates, layout=layout,
                      space_below_squares=space_below_squares, gap_squares=gap_squares,
                      dry_run=dry_run))


@mcp.tool()
def index_status() -> str:
    """How fresh the data is: whether OneNote is running and index age per notebook."""
    return _j(_index.status())


def main() -> None:
    import threading

    from . import cache_images, cache_ink

    def warm():
        cache_ink.warm_up()
        cache_images.warm_up()

    threading.Thread(target=warm, daemon=True).start()
    mcp.run()


if __name__ == "__main__":
    main()
