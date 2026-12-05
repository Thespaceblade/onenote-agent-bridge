"""Read-only access to OneNote for Mac's local full-text search index.

OneNote for Mac keeps one SQLite database per open notebook in
  ~/Library/Containers/com.microsoft.onenote.mac/Data/Library/Application Support/
  Microsoft User Data/OneNote/15.0/FullTextSearchIndex/{GUID}{n}.db

Tables we use:
  Entities(Type, GOID, ParentGOID, GrandparentGOIDs, LastModifiedTime, Title)
      Type 4 = notebook, 2 = section, 1 = page.  LastModifiedTime is a Windows FILETIME.
  PageElements(GOID, Text, Jcid, EntityRowId -> Entities.rowid)
      Jcid 393230 = typed text (incl. title), 393233 = OCR text of a pasted image
      (stored as "X...X", i.e. the text twice),
      131159 = handwriting recognised word ("best...alt2...alt3"), "•" marks a line break,
      393269 = attached file name.

We never open OneNote's files directly with SQLite (that would take locks that
OneNote needs). Instead each database (plus its rollback journal) is byte-copied
into a private temp folder and the copy is queried. Nothing is ever written to
OneNote's container.
"""

from __future__ import annotations

import os
import re
import shutil
import sqlite3
import subprocess
import tempfile
import threading
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

INDEX_DIR = Path(
    os.environ.get(
        "ONENOTE_INDEX_DIR",
        Path.home()
        / "Library/Containers/com.microsoft.onenote.mac/Data/Library/Application Support"
        / "Microsoft User Data/OneNote/15.0/FullTextSearchIndex",
    )
)

TYPE_PAGE, TYPE_SECTION, TYPE_NOTEBOOK = 1, 2, 4
JCID_TEXT, JCID_IMAGE, JCID_INK, JCID_FILE = 393230, 393233, 131159, 393269
LINE_BREAK = "•"  # "•"


def filetime_to_dt(ft: int | None) -> datetime | None:
    if not ft:
        return None
    return datetime.fromtimestamp(ft / 10_000_000 - 11644473600, tz=timezone.utc).astimezone()


def best_alternate(text: str) -> str:
    """Handwriting rows look like 'How...how...HOw'. Return the first (best) reading."""
    if "..." not in text:
        return text
    m = re.match(r"(.+?)\.\.\.", text)
    return m.group(1) if m else text


def image_text(text: str) -> str:
    """Image OCR rows store the recognised text twice: 'X...X'. Return X once."""
    n = (len(text) - 3) // 2
    if n > 0 and text[n : n + 3] == "..." and text[:n].strip() == text[n + 3 :].strip():
        return text[:n]
    return text


def alternates(text: str) -> list[str]:
    return [a for a in text.split("...") if a]


@dataclass
class Element:
    kind: str  # text | image | ink | file | other
    text: str
    raw: str


@dataclass
class Page:
    id: str
    title: str
    notebook: str
    notebook_id: str
    section: str
    section_id: str
    modified: datetime | None
    elements: list[Element] = field(default_factory=list)

    def summary(self) -> dict:
        return {
            "id": self.id,
            "title": self.title or "(untitled)",
            "notebook": self.notebook,
            "section": self.section,
            "modified": self.modified.isoformat(timespec="seconds") if self.modified else None,
        }

    def has_ink(self) -> bool:
        return any(e.kind == "ink" for e in self.elements)

    def to_text(self) -> str:
        """Body as plain text: typed paragraphs on their own lines, ink words joined into lines."""
        out: list[str] = []
        ink_line: list[str] = []

        def flush():
            if ink_line:
                out.append(" ".join(ink_line))
                ink_line.clear()

        for i, e in enumerate(self.elements):
            if i == 0 and e.kind == "text" and e.text.strip() == self.title:
                continue  # page title is shown separately
            if e.kind == "ink":
                if e.text == LINE_BREAK:
                    flush()
                else:
                    ink_line.append(e.text)
            else:
                flush()
                if e.kind == "file":
                    out.append(f"[attachment: {e.text}]")
                elif e.kind == "image":
                    lines = [l.strip() for l in e.text.strip().splitlines() if l.strip()]
                    out.append("[image text]\n" + "\n".join(f"> {l}" for l in lines))
                elif e.text.strip():
                    out.append(e.text.strip())
        flush()
        return "\n".join(out)

    def to_markdown(self, include_meta: bool = True) -> str:
        parts = [f"# {self.title or '(untitled)'}"]
        if include_meta:
            mod = self.modified.strftime("%Y-%m-%d %H:%M") if self.modified else "unknown"
            parts.append(f"*{self.notebook} › {self.section} · last edited {mod}*")
            if any(e.kind == "image" for e in self.elements):
                parts.append("> `[image text]` blocks are OneNote's OCR of pasted images or screenshots.")
            if self.has_ink():
                parts.append(
                    "> Handwritten parts are OneNote's own handwriting recognition "
                    "(best guess per word); math, drawings and layout are not captured."
                )
        body = self.to_text()
        parts.append(body if body else "*(no text or recognised handwriting on this page yet)*")
        return "\n\n".join(parts)


@dataclass
class NotebookDB:
    path: Path
    notebook_id: str
    title: str
    db_mtime: datetime
    pages: dict[str, Page]
    sections: dict[str, str]  # section id -> title


class OneNoteIndex:
    """Loads every notebook index into memory, refreshing a notebook when its file changes."""

    def __init__(self, index_dir: Path = INDEX_DIR):
        self.index_dir = Path(index_dir)
        self._tmp = Path(tempfile.mkdtemp(prefix="onenote-bridge-"))
        self._cache: dict[Path, tuple[tuple, NotebookDB]] = {}
        self._lock = threading.Lock()

    # ---- loading -------------------------------------------------------
    def _db_files(self) -> list[Path]:
        if not self.index_dir.is_dir():
            raise FileNotFoundError(
                f"OneNote index folder not found: {self.index_dir}. Is OneNote for Mac installed "
                "and has it been opened at least once? Your terminal or agent app may also need "
                "Full Disk Access (System Settings › Privacy & Security)."
            )
        return sorted(self.index_dir.glob("*.db"))

    @staticmethod
    def _signature(p: Path) -> tuple:
        st = p.stat()
        j = p.with_name(p.name + "-journal")
        jst = j.stat() if j.exists() else None
        return (st.st_mtime_ns, st.st_size, jst.st_mtime_ns if jst else 0, jst.st_size if jst else 0)

    def _snapshot(self, src: Path) -> Path:
        """Byte-copy the DB (and journal, if any) so we never lock OneNote's live file."""
        dst = self._tmp / src.name
        for suffix in ("", "-journal"):
            s = src.with_name(src.name + suffix)
            d = dst.with_name(dst.name + suffix)
            if d.exists():
                d.unlink()
            if s.exists() and s.stat().st_size > 0:
                shutil.copyfile(s, d)
        return dst

    def _load(self, path: Path) -> NotebookDB:
        last_err: Exception | None = None
        for _ in range(3):  # retry if we copied mid-write
            sig = self._signature(path)
            snap = self._snapshot(path)
            try:
                con = sqlite3.connect(snap)  # copy may roll back a hot journal; that's fine
                try:
                    nb = self._read(con, path)
                finally:
                    con.close()
                if self._signature(path) == sig:
                    return nb
            except sqlite3.DatabaseError as e:
                last_err = e
        if last_err:
            raise last_err
        return nb

    def _read(self, con: sqlite3.Connection, path: Path) -> NotebookDB:
        rows = con.execute(
            "SELECT rowid, Type, GOID, GUID, ParentGOID, LastModifiedTime, Title FROM Entities"
        ).fetchall()
        nb_id, nb_title = path.stem, path.stem
        sections: dict[str, str] = {}
        page_rows = []
        for rowid, typ, goid, guid, parent, mod, title in rows:
            if typ == TYPE_NOTEBOOK:
                nb_id, nb_title = goid, (title or "").strip() or goid
            elif typ == TYPE_SECTION:
                sections[goid] = (title or "").strip() or "(untitled section)"
            elif typ == TYPE_PAGE:
                page_rows.append((rowid, guid or goid, parent, mod, title))

        by_row: dict[int, Page] = {}
        pages: dict[str, Page] = {}
        for rowid, goid, parent, mod, title in page_rows:
            p = Page(
                id=goid,
                title=(title or "").strip(),
                notebook=nb_title,
                notebook_id=nb_id,
                section=sections.get(parent, "(unknown section)"),
                section_id=parent or "",
                modified=filetime_to_dt(mod),
            )
            by_row[rowid] = p
            pages[goid] = p

        kinds = {JCID_TEXT: "text", JCID_IMAGE: "image", JCID_INK: "ink", JCID_FILE: "file"}
        for ent_row, jcid, text in con.execute(
            "SELECT EntityRowId, Jcid, Text FROM PageElements WHERE Text IS NOT NULL ORDER BY rowid"
        ):
            p = by_row.get(ent_row)
            if p is None:
                continue
            kind = kinds.get(jcid, "other")
            clean = best_alternate(text) if kind == "ink" else image_text(text) if kind == "image" else text
            p.elements.append(Element(kind, clean, text))

        return NotebookDB(
            path=path,
            notebook_id=nb_id,
            title=nb_title,
            db_mtime=datetime.fromtimestamp(path.stat().st_mtime).astimezone(),
            pages=pages,
            sections=sections,
        )

    def notebooks(self) -> list[NotebookDB]:
        with self._lock:
            out = []
            files = self._db_files()
            for f in files:
                sig = self._signature(f)
                cached = self._cache.get(f)
                if not cached or cached[0] != sig:
                    self._cache[f] = (sig, self._load(f))
                out.append(self._cache[f][1])
            for gone in set(self._cache) - set(files):
                del self._cache[gone]
            return sorted(out, key=lambda n: n.title.lower())

    # ---- queries -------------------------------------------------------
    def find_notebooks(self, notebook: str | None) -> list[NotebookDB]:
        nbs = self.notebooks()
        if not notebook:
            return nbs
        q = notebook.lower().strip()
        exact = [n for n in nbs if n.notebook_id == notebook or n.title.lower() == q]
        return exact or [n for n in nbs if q in n.title.lower()]

    def all_pages(self, notebook: str | None = None, section: str | None = None) -> list[Page]:
        pages = [p for nb in self.find_notebooks(notebook) for p in nb.pages.values()]
        if section:
            q = section.lower().strip()
            pages = [p for p in pages if p.section_id == section or q in p.section.lower()]
        return pages

    def get_page(self, page: str, notebook: str | None = None) -> Page:
        """Look up by page id, else by title (exact, then substring); newest wins."""
        pages = self.all_pages(notebook)
        for p in pages:
            if p.id == page:
                return p
        q = page.lower().strip()
        matches = [p for p in pages if p.title.lower() == q] or [
            p for p in pages if q in p.title.lower()
        ]
        if not matches:
            raise KeyError(f"No page matching {page!r}. Try search or list_pages.")
        return max(matches, key=lambda p: p.modified or datetime.min.replace(tzinfo=timezone.utc))

    def recent_pages(self, limit: int = 10, notebook: str | None = None) -> list[Page]:
        pages = [p for p in self.all_pages(notebook) if p.modified]
        return sorted(pages, key=lambda p: p.modified, reverse=True)[:limit]

    def search(self, query: str, notebook: str | None = None, limit: int = 20) -> list[dict]:
        terms = [t for t in re.findall(r"\w+", query.lower()) if t]
        if not terms:
            return []
        hits = []
        for p in self.all_pages(notebook):
            body = p.to_text()
            hay = f"{p.title}\n{body}".lower()
            # also match handwriting alternates so a misrecognised word can still be found
            alt_hay = " ".join(a.lower() for e in p.elements if e.kind == "ink" for a in alternates(e.raw))
            if not all(t in hay or t in alt_hay for t in terms):
                continue
            score = sum(hay.count(t) for t in terms) + (5 if all(t in p.title.lower() for t in terms) else 0)
            idx = min((hay.find(t) for t in terms if t in hay), default=0)
            start = max(0, idx - 80)
            snippet = re.sub(r"\s+", " ", f"{p.title}\n{body}"[start : idx + 160]).strip()
            hits.append({**p.summary(), "score": score, "snippet": snippet})
        hits.sort(key=lambda h: (h["score"], h["modified"] or ""), reverse=True)
        return hits[:limit]

    def status(self) -> dict:
        running = onenote_running()
        nbs = self.notebooks()
        now = datetime.now().astimezone()
        return {
            "onenote_running": running,
            "index_dir": str(self.index_dir),
            "note": (
                "OneNote for Mac is running: edits (including ones made on other devices) "
                "usually reach the index within ~20 seconds of syncing."
                if running
                else "OneNote for Mac is NOT running, so the index only reflects what was synced "
                "the last time it was open. Open OneNote (it can stay hidden) for live data."
            ),
            "notebooks": [
                {
                    "notebook": n.title,
                    "id": n.notebook_id,
                    "pages": len(n.pages),
                    "index_updated": n.db_mtime.isoformat(timespec="seconds"),
                    "index_age_minutes": round((now - n.db_mtime).total_seconds() / 60, 1),
                    "latest_page_edit": max(
                        (p.modified for p in n.pages.values() if p.modified), default=None
                    ).isoformat(timespec="seconds")
                    if any(p.modified for p in n.pages.values())
                    else None,
                }
                for n in nbs
            ],
        }


def onenote_running() -> bool:
    try:
        r = subprocess.run(["pgrep", "-x", "Microsoft OneNote"], capture_output=True, timeout=5)
        return r.returncode == 0
    except Exception:
        return False
