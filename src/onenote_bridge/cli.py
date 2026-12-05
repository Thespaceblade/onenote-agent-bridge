"""Command-line interface, usable by any agent that can run shell commands."""

from __future__ import annotations

import argparse
import json
import sys

from .index import OneNoteIndex


def _print(obj, as_json: bool) -> None:
    if as_json:
        print(json.dumps(obj, indent=1, ensure_ascii=False, default=str))
    elif isinstance(obj, list):
        for row in obj:
            if "snippet" in row:
                print(f"{row['modified'] or '':19.19}  {row['notebook']} › {row['section']} › {row['title']}")
                print(f"    {row['snippet']}")
                print(f"    id: {row['id']}")
            else:
                print(f"{row.get('modified') or '':19.19}  {row['notebook']} › {row['section']} › {row['title']}   [{row['id']}]")
    else:
        print(json.dumps(obj, indent=1, ensure_ascii=False, default=str))


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="onenote", description="Read your OneNote notebooks (read-only).")
    ap.add_argument("--json", action="store_true", help="machine-readable output")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("notebooks", help="list open notebooks")
    p = sub.add_parser("pages", help="list pages, newest first")
    p.add_argument("-n", "--notebook")
    p.add_argument("-s", "--section")
    p.add_argument("-l", "--limit", type=int, default=50)
    p = sub.add_parser("recent", help="most recently edited pages")
    p.add_argument("-l", "--limit", type=int, default=10)
    p.add_argument("-n", "--notebook")
    p = sub.add_parser("read", help="print a page as Markdown")
    p.add_argument("page", help="page id or title")
    p.add_argument("-n", "--notebook")
    p.add_argument("--text", action="store_true", help="plain text instead of Markdown")
    p = sub.add_parser("search", help="search titles, text and handwriting")
    p.add_argument("query")
    p.add_argument("-n", "--notebook")
    p.add_argument("-l", "--limit", type=int, default=20)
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
            _print(
                [{"notebook": n.title, "id": n.notebook_id, "sections": sorted(n.sections.values()), "pages": len(n.pages)} for n in idx.notebooks()],
                True,
            )
        elif a.cmd == "pages":
            pages = sorted(idx.all_pages(a.notebook, a.section), key=lambda p: p.modified.isoformat() if p.modified else "", reverse=True)
            _print([p.summary() for p in pages[: a.limit]], a.json)
        elif a.cmd == "recent":
            _print([p.summary() for p in idx.recent_pages(a.limit, a.notebook)], a.json)
        elif a.cmd == "read":
            pg = idx.get_page(a.page, a.notebook)
            print(f"{pg.title}\n\n{pg.to_text()}" if a.text else pg.to_markdown())
        elif a.cmd == "search":
            _print(idx.search(a.query, a.notebook, a.limit), a.json)
        elif a.cmd == "status":
            _print(idx.status(), True)
    except (KeyError, FileNotFoundError) as e:
        print(f"error: {e.args[0] if e.args else e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
