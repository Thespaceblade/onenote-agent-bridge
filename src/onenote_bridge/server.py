"""MCP server (stdio) exposing read-only OneNote tools."""

from __future__ import annotations

import json

from mcp.server.fastmcp import FastMCP

from .index import OneNoteIndex

mcp = FastMCP(
    "onenote",
    instructions=(
        "Read-only access to the user's OneNote notebooks on this Mac, including handwritten "
        "notes (as OneNote's own handwriting recognition). Start with recent_pages or search, "
        "then read_page. If results look stale, call index_status: OneNote for Mac must be "
        "running for edits from other devices to appear. Handwriting recognition is a best "
        "guess per word; math and drawings are not captured. Nothing here can change notes."
    ),
)
_index = OneNoteIndex()


def _j(obj) -> str:
    return json.dumps(obj, indent=1, ensure_ascii=False, default=str)


@mcp.tool()
def list_notebooks() -> str:
    """List notebooks that OneNote for Mac currently has open, with section and page counts."""
    return _j(
        [
            {
                "notebook": n.title,
                "id": n.notebook_id,
                "sections": sorted(n.sections.values()),
                "pages": len(n.pages),
            }
            for n in _index.notebooks()
        ]
    )


@mcp.tool()
def list_pages(notebook: str | None = None, section: str | None = None, limit: int = 100) -> str:
    """List pages (newest edit first). Filter by notebook and/or section name (substring match)."""
    pages = sorted(
        _index.all_pages(notebook, section), key=lambda p: p.modified.isoformat() if p.modified else "", reverse=True
    )
    return _j([p.summary() for p in pages[:limit]])


@mcp.tool()
def recent_pages(limit: int = 10, notebook: str | None = None) -> str:
    """Most recently edited pages across all notebooks — use this to find what the user is writing now."""
    return _j([p.summary() for p in _index.recent_pages(limit, notebook)])


@mcp.tool()
def read_page(page: str, notebook: str | None = None, format: str = "markdown") -> str:
    """Read one page. `page` is a page id from list/search results, or a page title.
    format: 'markdown' (default) or 'text'."""
    p = _index.get_page(page, notebook)
    return p.to_markdown() if format == "markdown" else f"{p.title}\n\n{p.to_text()}"


@mcp.tool()
def search(query: str, notebook: str | None = None, limit: int = 20) -> str:
    """Search page titles, typed text and handwriting (all words must appear). Returns snippets."""
    return _j(_index.search(query, notebook, limit))


@mcp.tool()
def index_status() -> str:
    """How fresh the data is: whether OneNote is running and when each notebook's index last updated."""
    return _j(_index.status())


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
