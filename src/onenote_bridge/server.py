"""MCP server (stdio) exposing read-only OneNote tools."""

from __future__ import annotations

import json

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
        "as images (rendered on-device from OneNote's cache).\n"
        "If results look stale, call index_status: OneNote for Mac must be running for edits "
        "from other devices to appear. Nothing here can change notes."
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
    return p.to_markdown() if format == "markdown" else f"{p.title}\n\n{p.to_text()}"


@mcp.tool()
def search(query: str, notebook: str | None = None, since: str | None = None,
           until: str | None = None, fuzzy: bool = True, limit: int = 20) -> str:
    """Search titles, typed text, pasted-image OCR and handwriting. All words must match;
    fuzzy=true also accepts near-misses, which helps with misread handwriting."""
    return _j(_index.search(query, notebook, limit, since, until, fuzzy))


@mcp.tool()
def view_page(page: str, notebook: str | None = None, part: int | None = None) -> list:
    """See the page's actual handwriting — every pen stroke rendered to PNG from OneNote's local
    cache (on-device, live). Use this to check handwritten math, proofs and diagrams. Only ink
    is drawn; get typed text and pasted-image text from read_page. Long pages come back as
    several images top-to-bottom; pass part=N (1-based) for one."""
    from datetime import datetime

    from .cache_ink import render_page_ink

    p = _index.get_page(page, notebook)
    r = render_page_ink(p.id, p.title)
    if r is None:
        return [f"No handwriting found in OneNote's local cache for {p.notebook} › {p.section} › "
                f"{p.title}. The page may have no ink, or OneNote for Mac hasn't opened/synced it "
                "yet (open the notebook in OneNote for Mac)."]
    chosen = list(enumerate(r.tiles, 1))
    if part:
        chosen = [(i, t) for i, t in chosen if i == part] or chosen[:1]
    when = datetime.fromtimestamp(r.source_modified).strftime("%Y-%m-%d %H:%M:%S")
    out: list = [f"{p.notebook} › {p.section} › {p.title}: {r.strokes} pen strokes, "
                 f"{len(r.tiles)} part(s), cache updated {when}. Ink only (typed text and pasted "
                 "images are in read_page)."]
    for i, t in chosen[:6]:
        if len(r.tiles) > 1:
            out.append(f"part {i}/{len(r.tiles)}")
        out.append(Image(data=t, format="png"))
    if len(chosen) > 6:
        out.append(f"(page has {len(r.tiles)} parts; call again with part=7.. for the rest)")
    return out


@mcp.tool()
def index_status() -> str:
    """How fresh the data is: whether OneNote is running and index age per notebook."""
    return _j(_index.status())


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
