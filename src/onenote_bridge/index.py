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
import difflib
import shutil
import sqlite3
import subprocess
import tempfile
import threading
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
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
    ink_saved: datetime | None = None  # when OneNote last wrote this page's ink to its cache

    def last_change(self) -> datetime | None:
        return max((d for d in (self.modified, self.ink_saved) if d), default=None)

    def summary(self) -> dict:
        return {
            "id": self.id,
            "title": self.title or "(untitled)",
            "notebook": self.notebook,
            "section": self.section,
            "modified": self.last_change().isoformat(timespec="seconds") if self.last_change() else None,
            **({"handwriting_not_yet_recognised": True}
               if self.ink_saved and not self.has_ink() else {}),
        }

    def has_ink(self) -> bool:
        return any(e.kind == "ink" for e in self.elements)

    def _body_elements(self) -> list[Element]:
        els = self.elements
        if els and els[0].kind == "text" and els[0].text.strip() == self.title:
            els = els[1:]  # page title is shown separately
        return els

    def blocks(self) -> list[dict]:
        """Split the page into blocks: a 'prompt' (typed text, pasted image OCR, attachments)
        followed by the handwriting written after it. Unlabelled problems usually start with a
        pasted screenshot or typed prompt, so this pairs each prompt with the work under it."""
        blocks: list[dict] = []
        cur = {"prompt": [], "work": []}
        line: list[str] = []

        def flush_line():
            if line:
                cur["work"].append(" ".join(line))
                line.clear()

        for e in self._body_elements():
            if e.kind == "ink":
                if e.text == LINE_BREAK:
                    flush_line()
                else:
                    line.append(e.text)
                continue
            flush_line()
            if cur["work"]:  # new prompt after some handwriting -> start a new block
                blocks.append(cur)
                cur = {"prompt": [], "work": []}
            if e.kind == "file":
                cur["prompt"].append(f"[attachment: {e.text}]")
            elif e.kind == "image":
                lines = [l.strip() for l in e.text.strip().splitlines() if l.strip()]
                if lines:
                    cur["prompt"].append("[image text]\n" + "\n".join(f"> {l}" for l in lines))
            elif e.text.strip():
                cur["prompt"].append(e.text.strip())
        flush_line()
        if cur["prompt"] or cur["work"]:
            blocks.append(cur)
        for i, b in enumerate(blocks, 1):
            b["n"] = i
        return blocks

    def stats(self) -> dict:
        ink_words = sum(1 for e in self.elements if e.kind == "ink" and e.text != LINE_BREAK)
        return {
            "handwritten_words": ink_words,
            "typed_paragraphs": sum(1 for e in self._body_elements() if e.kind == "text"),
            "images": sum(1 for e in self.elements if e.kind == "image"),
            "attachments": [e.text for e in self.elements if e.kind == "file"],
            "blocks": len(self.blocks()),
        }

    def to_text(self) -> str:
        """Plain-text body. Pages with handwriting are split into numbered blocks."""
        blocks = self.blocks()
        out: list[str] = []
        numbered = self.has_ink() and len(blocks) > 1
        for b in blocks:
            if numbered:
                out.append(f"--- block {b['n']} ---")
            out.extend(b["prompt"])
            if b["work"]:
                if numbered or b["prompt"]:
                    out.append("[handwriting]")
                out.extend(b["work"])
        return "\n".join(out)

    def to_markdown(self, include_meta: bool = True) -> str:
        parts = [f"# {self.title or '(untitled)'}"]
        if include_meta:
            mod = self.modified.strftime("%Y-%m-%d %H:%M") if self.modified else "unknown"
            parts.append(f"*{self.notebook} › {self.section} · last edited {mod} · id {self.id}*")
            notes = []
            if any(e.kind == "image" for e in self.elements):
                notes.append("`[image text]` = OneNote's OCR of a pasted image/screenshot (often the problem "
                             "statement); call view_images to see the actual images.")
            if self.has_ink():
                notes.append(
                    "`[handwriting]` = OneNote's handwriting recognition, best guess per word. Math, "
                    "drawings and layout are lost; use view_page to see the actual handwriting."
                )
                if len(self.blocks()) > 1:
                    notes.append("Blocks pair each prompt with the handwriting written under it.")
            if notes:
                parts.append("\n".join(f"> {n}" for n in notes))
        body = self.to_text()
        parts.append(body if body else "*(no text or recognised handwriting on this page yet)*")
        return "\n\n".join(parts)

    def preview(self, chars: int = 240) -> dict:
        """Compact description for skimming many pages at once."""
        blocks = self.blocks()
        first_prompt = next((p for b in blocks for p in b["prompt"]), "")
        first_work = next((w for b in blocks for w in b["work"]), "")
        squash = lambda t: re.sub(r"\s+", " ", t.replace("[image text]", "").replace("> ", "")).strip()[:chars]
        return {
            **self.summary(),
            **self.stats(),
            "starts_with": squash(first_prompt) or None,
            "first_handwriting": squash(first_work) or None,
        }

    def words(self) -> set[str]:
        """Every lower-cased word on the page, including handwriting alternates (for fuzzy search)."""
        ws: set[str] = set(re.findall(r"\w+", self.title.lower()))
        for e in self.elements:
            src = " ".join(alternates(e.raw)) if e.kind == "ink" else e.text
            ws.update(re.findall(r"\w+", src.lower()))
        return ws


@dataclass
class NotebookDB:
    path: Path
    notebook_id: str
    title: str
    db_mtime: datetime
    pages: dict[str, Page]
    sections: dict[str, str]  # section id -> title
    guid: str = ""  # notebook GUID (what OneNote's own links and cache use)
    section_guids: dict[str, str] = field(default_factory=dict)  # section id -> section GUID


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
        nb_id, nb_title, nb_guid = path.stem, path.stem, ""
        sections: dict[str, str] = {}
        section_guids: dict[str, str] = {}
        page_rows = []
        for rowid, typ, goid, guid, parent, mod, title in rows:
            if typ == TYPE_NOTEBOOK:
                nb_id, nb_title, nb_guid = goid, (title or "").strip() or goid, guid or ""
            elif typ == TYPE_SECTION:
                sections[goid] = (title or "").strip() or "(untitled section)"
                section_guids[goid] = guid or ""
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
            guid=nb_guid,
            section_guids=section_guids,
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

    def all_pages(
        self,
        notebook: str | None = None,
        section: str | None = None,
        since: str | None = None,
        until: str | None = None,
    ) -> list[Page]:
        pages = [p for nb in self.find_notebooks(notebook) for p in nb.pages.values()]
        if section:
            q = section.lower().strip()
            pages = [p for p in pages if p.section_id == section or q in p.section.lower()]
        lo, hi = parse_when(since), parse_when(until, end=True)
        if lo:
            pages = [p for p in pages if p.modified and p.modified >= lo]
        if hi:
            pages = [p for p in pages if p.modified and p.modified < hi]
        return pages

    def get_page(self, page: str, notebook: str | None = None) -> Page:
        """Look up by page id, else by title (exact, then substring, then fuzzy); newest wins."""
        pages = self.all_pages(notebook)
        for p in pages:
            if p.id == page:
                return p
        q = page.lower().strip()
        matches = [p for p in pages if p.title.lower() == q] or [
            p for p in pages if q in p.title.lower()
        ]
        if not matches:
            titles = {p.title.lower(): p for p in pages if p.title}
            close = difflib.get_close_matches(q, list(titles), n=3, cutoff=0.75)
            matches = [titles[t] for t in close]
        if not matches:
            raise KeyError(f"No page matching {page!r}. Try search, skim or list_pages.")
        return max(matches, key=_mod_key)

    def recent_pages(
        self,
        limit: int = 10,
        notebook: str | None = None,
        since: str | None = None,
        handwritten_only: bool = False,
    ) -> list[Page]:
        lo = parse_when(since)
        every = self.all_pages(notebook)
        self.mark_fresh_ink(every, lo)
        pages = [p for p in every if p.last_change() and (lo is None or p.last_change() >= lo)]
        if handwritten_only:
            pages = [p for p in pages if p.has_ink() or p.ink_saved]
        return sorted(pages, key=_mod_key, reverse=True)[:limit]

    @staticmethod
    def mark_fresh_ink(pages: list[Page], since: datetime | None = None) -> None:
        """Note pages whose ink OneNote has saved to its cache more recently than the index
        knows (handwriting recognition in the index lags by minutes, sometimes forever)."""
        from .cache_ink import pages_with_fresh_ink

        floor = (since or datetime.now(timezone.utc) - timedelta(days=2)).timestamp()
        try:
            fresh = pages_with_fresh_ink(pages, floor)
        except Exception:
            return
        for p in pages:
            mt = fresh.get(p.id)
            if mt is not None:
                when = datetime.fromtimestamp(mt).astimezone()
                if not p.modified or when > p.modified:
                    p.ink_saved = when

    def skim(
        self,
        notebook: str | None = None,
        section: str | None = None,
        since: str | None = None,
        until: str | None = None,
        limit: int = 40,
    ) -> list[dict]:
        """Preview many pages at once (newest first): what each starts with, how much handwriting, etc."""
        lo, hi = parse_when(since), parse_when(until, end=True)
        pages = self.all_pages(notebook, section)
        self.mark_fresh_ink(pages, lo)
        pages = [p for p in pages if (lo is None or (p.last_change() and p.last_change() >= lo))
                 and (hi is None or (p.last_change() and p.last_change() < hi))]
        pages.sort(key=_mod_key, reverse=True)
        return [p.preview() for p in pages[:limit]]

    def search(
        self,
        query: str,
        notebook: str | None = None,
        limit: int = 20,
        since: str | None = None,
        until: str | None = None,
        fuzzy: bool = True,
    ) -> list[dict]:
        """All query words must appear (title, typed text, image OCR or handwriting incl. alternates).
        With fuzzy=True, a word also matches near-misses (e.g. OneNote misreading 'objective' as
        'bijective'), which matters for handwriting."""
        terms = [t for t in re.findall(r"\w+", query.lower()) if t]
        if not terms:
            return []
        hits = []
        for p in self.all_pages(notebook, since=since, until=until):
            words = p.words()
            body = p.to_text()
            hay = f"{p.title}\n{body}".lower()
            score, matched = 0.0, []
            for t in terms:
                if t in words or t in hay:
                    score += 1 + hay.count(t) * 0.2
                    matched.append(t)
                    continue
                if fuzzy and len(t) >= 4:
                    close = difflib.get_close_matches(t, words, n=1, cutoff=0.8)
                    if close:
                        score += 0.6
                        matched.append(close[0])
                        continue
                break
            else:
                if all(t in p.title.lower() for t in terms):
                    score += 5
                if len(terms) > 1 and " ".join(terms) in re.sub(r"\W+", " ", hay):
                    score += 3  # exact phrase
                low = hay
                idx = min((low.find(m) for m in matched if m in low), default=0)
                start = max(0, idx - 80)
                snippet = re.sub(r"\s+", " ", f"{p.title}\n{body}"[start : idx + 200]).strip()
                hits.append({**p.summary(), "score": round(score, 2), "matched": matched, "snippet": snippet})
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


def _mod_key(p: "Page") -> datetime:
    return p.last_change() or datetime.min.replace(tzinfo=timezone.utc)


def parse_when(value: str | None, end: bool = False) -> datetime | None:
    """Accepts ISO dates/times, 'today', 'yesterday', or relative spans like '3h', '2d', '1w'.
    With end=True a bare date means the end of that day."""
    if not value:
        return None
    v = value.strip().lower()
    now = datetime.now().astimezone()
    midnight = now.replace(hour=0, minute=0, second=0, microsecond=0)
    if v == "today":
        return midnight + timedelta(days=1) if end else midnight
    if v == "yesterday":
        return midnight if end else midnight - timedelta(days=1)
    m = re.fullmatch(r"(\d+)\s*(m|min|h|d|w)", v)
    if m:
        n, unit = int(m.group(1)), m.group(2)
        delta = {"m": timedelta(minutes=n), "min": timedelta(minutes=n), "h": timedelta(hours=n),
                 "d": timedelta(days=n), "w": timedelta(weeks=n)}[unit]
        return now - delta
    try:
        dt = datetime.fromisoformat(value.strip())
    except ValueError as e:
        raise ValueError(f"Can't understand time {value!r}; use e.g. 'today', '2d', or 2026-12-01") from e
    if dt.tzinfo is None:
        dt = dt.astimezone()
    if end and len(value.strip()) == 10:
        dt += timedelta(days=1)
    return dt


def onenote_running() -> bool:
    try:
        r = subprocess.run(["pgrep", "-x", "Microsoft OneNote"], capture_output=True, timeout=5)
        return r.returncode == 0
    except Exception:
        return False
