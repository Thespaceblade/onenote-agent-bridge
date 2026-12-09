"""Command-line interface, usable by any agent that can run shell commands."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .index import OneNoteIndex


def _dump(obj) -> None:
    print(json.dumps(obj, indent=1, ensure_ascii=False, default=str))


def _print_rows(rows: list[dict], as_json: bool) -> None:
    if as_json:
        _dump(rows)
        return
    for r in rows:
        print(f"{(r.get('modified') or '')[:16]:16}  {r['notebook']} › {r['section']} › {r['title']}")
        if "snippet" in r:
            print(f"    {r['snippet']}")
        if r.get("starts_with"):
            print(f"    starts: {r['starts_with'][:120]}")
        if r.get("first_handwriting"):
            print(f"    writes: {r['first_handwriting'][:120]}  ({r.get('handwritten_words', 0)} handwritten words)")
        print(f"    id: {r['id']}")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="onenote", description="Read your OneNote notebooks on-device; add pages and sections through the OneNote app.")
    ap.add_argument("--json", action="store_true", help="machine-readable output")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def when(p):
        p.add_argument("--since", help="'today', 'yesterday', '3h', '2d', '1w' or an ISO date")
        p.add_argument("--until")

    sub.add_parser("notebooks", help="list open notebooks and their sections")
    p = sub.add_parser("pages", help="list pages, newest first")
    p.add_argument("-n", "--notebook"); p.add_argument("-s", "--section")
    p.add_argument("-l", "--limit", type=int, default=50); when(p)
    p = sub.add_parser("recent", help="most recently edited pages")
    p.add_argument("-l", "--limit", type=int, default=10); p.add_argument("-n", "--notebook")
    p.add_argument("--since"); p.add_argument("--handwritten", action="store_true")
    p = sub.add_parser("skim", help="preview many pages at once")
    p.add_argument("-n", "--notebook"); p.add_argument("-s", "--section")
    p.add_argument("-l", "--limit", type=int, default=40); when(p)
    p = sub.add_parser("read", help="print a page as Markdown")
    p.add_argument("page", help="page id or title"); p.add_argument("-n", "--notebook")
    p.add_argument("--text", action="store_true", help="plain text instead of Markdown")
    p = sub.add_parser("search", help="search titles, text, image OCR and handwriting")
    p.add_argument("query"); p.add_argument("-n", "--notebook")
    p.add_argument("-l", "--limit", type=int, default=20); p.add_argument("--exact", action="store_true"); when(p)
    p = sub.add_parser("view", help="render a page's real handwriting to PNG files (on-device)")
    p.add_argument("page"); p.add_argument("-n", "--notebook")
    p.add_argument("-o", "--out", default=".", help="folder to write page-N.png into")
    p = sub.add_parser("images", help="save the images pasted into a page (on-device)")
    p.add_argument("page"); p.add_argument("-n", "--notebook")
    p.add_argument("-o", "--out", default=".", help="folder to write image-N files into")
    p = sub.add_parser("open", help="show a page in the OneNote app")
    p.add_argument("page"); p.add_argument("-n", "--notebook")
    p = sub.add_parser("new-page", help="add a new page to a section (via the OneNote app)")
    p.add_argument("notebook"); p.add_argument("section"); p.add_argument("title")
    p.add_argument("-b", "--body", default="", help="page body (Markdown); '-' reads stdin")
    p.add_argument("--body-file", help="read the body from a file")
    p.add_argument("--text", action="store_true", help="body is plain text, not Markdown")
    p = sub.add_parser("append", help="add text/images at the end of an existing page (via the OneNote app)")
    p.add_argument("page", help="page id or exact title"); p.add_argument("-n", "--notebook")
    p.add_argument("-s", "--section")
    p.add_argument("-b", "--body", default="", help="Markdown to add; '-' reads stdin")
    p.add_argument("--body-file", help="read the Markdown from a file")
    p.add_argument("-i", "--image", action="append", default=[], help="image file (repeatable, in order)")
    p.add_argument("-c", "--caption", action="append", default=[], help="caption for each image, in order")
    p.add_argument("--width", type=float, default=None,
                   help="image width in points (72 per inch); default: the page's first image, else 5 in")
    p.add_argument("--layout", choices=["grid", "flow"], default="grid",
                   help="grid: own box per item at the left margin, snapped to the page grid (default)")
    p.add_argument("--space", type=int, default=None, help="blank grid squares to leave under each image added (default: none, just --gap)")
    p.add_argument("--gap", type=int, default=2, help="grid squares between existing content and the first item")
    p.add_argument("--dry-run", action="store_true", help="show where things would go; write nothing")
    p = sub.add_parser("new-section", help="add a new section to a notebook (via the OneNote app)")
    p.add_argument("notebook"); p.add_argument("name")
    sub.add_parser("status", help="freshness of the local index")
    sub.add_parser("serve", help="run the MCP server on stdio")

    a = ap.parse_args(argv)
    if a.cmd == "serve":
        from .server import main as serve
        serve()
        return 0

    idx = OneNoteIndex()
    try:
        if a.cmd == "notebooks":
            rows = []
            for n in idx.notebooks():
                secs: dict[str, int] = {}
                for pg in n.pages.values():
                    secs[pg.section] = secs.get(pg.section, 0) + 1
                rows.append({"notebook": n.title, "pages": len(n.pages), "sections": secs})
            _dump(rows)
        elif a.cmd == "pages":
            pages = sorted(idx.all_pages(a.notebook, a.section, a.since, a.until),
                           key=lambda p: p.modified.isoformat() if p.modified else "", reverse=True)
            _print_rows([p.summary() for p in pages[: a.limit]], a.json)
        elif a.cmd == "recent":
            _print_rows([p.preview() for p in idx.recent_pages(a.limit, a.notebook, a.since, a.handwritten)], a.json)
        elif a.cmd == "skim":
            _print_rows(idx.skim(a.notebook, a.section, a.since, a.until, a.limit), a.json)
        elif a.cmd == "read":
            pg = idx.get_page(a.page, a.notebook)
            print(f"{pg.title}\n\n{pg.to_text()}" if a.text else pg.to_markdown())
        elif a.cmd == "search":
            _print_rows(idx.search(a.query, a.notebook, a.limit, a.since, a.until, not a.exact), a.json)
        elif a.cmd == "view":
            from .cache_ink import render_page_ink
            pg = idx.get_page(a.page, a.notebook)
            r = render_page_ink(pg.id, pg.title, max_parts=10_000)
            if r is None:
                raise LookupError(f"No handwriting in the local cache for {pg.title!r}.")
            out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
            paths = []
            for i, t in r.tiles:
                (out / f"page-{i}.png").write_bytes(t); paths.append(str(out / f"page-{i}.png"))
            _dump({"page": pg.title, "strokes": r.strokes, "size_px": r.size_px, "written": paths})
        elif a.cmd == "images":
            from .cache_images import page_images
            pg = idx.get_page(a.page, a.notebook)
            imgs = page_images(pg.id, pg.title)
            if imgs is None:
                raise LookupError(f"{pg.title!r} isn't in OneNote's local cache yet.")
            out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
            paths = []
            for i, im in enumerate(imgs, 1):
                ext = {b"\x89PNG": "png", b"GIF8": "gif"}.get(im.path.read_bytes()[:4], "jpg")
                dst = out / f"image-{i}.{ext}"
                dst.write_bytes(im.path.read_bytes()); paths.append(str(dst))
            _dump({"page": pg.title, "images": len(imgs), "written": paths})
        elif a.cmd == "open":
            from .app_control import open_page
            _dump(open_page(idx, a.page, a.notebook))
        elif a.cmd == "new-page":
            from .app_control import create_page
            body = Path(a.body_file).read_text() if a.body_file else (
                sys.stdin.read() if a.body == "-" else a.body)
            _dump(create_page(idx, a.notebook, a.section, a.title, body,
                              "text" if a.text else "markdown"))
        elif a.cmd == "append":
            from .app_control import append_to_page
            body = Path(a.body_file).read_text() if a.body_file else (
                sys.stdin.read() if a.body == "-" else a.body)
            _dump(append_to_page(idx, a.page, a.notebook, body, a.image, a.caption, a.width,
                                 section=a.section, layout=a.layout, space_below_squares=a.space,
                                 gap_squares=a.gap, dry_run=a.dry_run))
        elif a.cmd == "new-section":
            from .app_control import create_section
            _dump(create_section(idx, a.notebook, a.name))
        elif a.cmd == "status":
            _dump(idx.status())
    except (KeyError, FileNotFoundError, ValueError, LookupError, PermissionError, RuntimeError) as e:
        print(f"error: {e.args[0] if e.args else e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
