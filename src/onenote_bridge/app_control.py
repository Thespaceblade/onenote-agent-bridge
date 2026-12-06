"""Write to OneNote by driving the OneNote for Mac app itself, on-device.

There is no write API that works with an organisation account that blocks third-party apps, and
OneNote for Mac has no AppleScript dictionary. What it does have:
  * `onenote:` deep links, which open a notebook section (or page) by its GUID, and
  * a full Accessibility tree: the File menu (New Page, New Section), the "List of Sections"
    and "List of Pages" outlines, and the window title (the current notebook).
So every write here is: open the target section with a deep link, check through Accessibility
that OneNote really is showing that notebook and section, then use OneNote's own menu commands
and paste text in, exactly as a person would. OneNote saves and syncs the change itself.

Nothing here deletes, moves or overwrites existing content. The clipboard is saved before a
paste and put back afterwards. Needs Accessibility permission for the app that runs this
(System Settings › Privacy & Security › Accessibility), and OneNote comes to the front while
it types.
"""

from __future__ import annotations

import base64
import html
import json
import os
import re
import subprocess
import tempfile
import time
import uuid
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote, unquote

from .cache_ink import CACHE_DIR
from .index import NotebookDB, OneNoteIndex, Page

APP = "Microsoft OneNote"
INDEX_FILES = ("00000000.bin", "00000001.bin", "00000002.bin")


class AppControlError(RuntimeError):
    pass


# ---------------------------------------------------------------- osascript plumbing

def _osascript(script: str, *argv: str, lang: str = "AppleScript", timeout: float = 30) -> str:
    try:
        r = subprocess.run(
            ["osascript", "-l", lang, "-", *argv], input=script, capture_output=True,
            text=True, timeout=timeout,
        )
    except subprocess.TimeoutExpired as e:
        raise AppControlError("OneNote didn't respond in time.") from e
    if r.returncode != 0:
        err = r.stderr.strip()
        if "assistive access" in err or "-1743" in err or "-25211" in err:
            raise AppControlError(
                "macOS hasn't given this app Accessibility access. Add the app running the agent "
                "(e.g. Claude, Terminal, Codex) in System Settings › Privacy & Security › "
                "Accessibility, then try again."
            )
        raise AppControlError(err or f"osascript failed ({r.returncode})")
    return r.stdout.rstrip("\n")


def _ax(script: str, *argv: str, tries: int = 6) -> str:
    """Run an AppleScript against OneNote's UI, retrying the brief moments when OneNote's window
    list is empty (it is, now and then, while it redraws)."""
    last: Exception | None = None
    for _ in range(tries):
        try:
            return _osascript(_PRELUDE + script, *argv)
        except AppControlError as e:
            if "-1719" not in str(e) and "-1728" not in str(e) and "no open window" not in str(e):
                raise
            last = e
            time.sleep(0.4)
    raise AppControlError(f"Couldn't read OneNote's window: {last}")


_PRELUDE = r'''
on mainWin()
	tell application "System Events" to tell process "Microsoft OneNote"
		repeat 25 times
			try
				return (first window whose subrole is "AXStandardWindow")
			end try
			delay 0.2
		end repeat
	end tell
	error "OneNote has no open window." number -1719
end mainWin

on listsOf(w)
	tell application "System Events" to return splitter group 1 of splitter group 1 of group 1 of splitter group 1 of w
end listsOf

on pageTitle(r)
	tell application "System Events"
		try
			set t to title of UI element 1 of UI element 1 of r
			if t is not missing value then return t as text
		end try
		try
			set t to title of UI element 1 of r
			if t is not missing value then return t as text
		end try
	end tell
	return ""
end pageTitle
'''

_STATE = r'''
on run argv
	set w to my mainWin()
	tell application "System Events"
		set out to "N" & tab & (name of w) & linefeed
		set lg to my listsOf(w)
		repeat with r in rows of outline 1 of scroll area 1 of group 1 of lg
			set s to "0"
			if selected of r then set s to "1"
			set out to out & "S" & tab & s & tab & (description of UI element 1 of r) & linefeed
		end repeat
		repeat with r in rows of outline 1 of scroll area 1 of group 2 of lg
			set s to "0"
			if selected of r then set s to "1"
			set out to out & "P" & tab & s & tab & my pageTitle(r) & linefeed
		end repeat
	end tell
	return out
end run
'''


@dataclass
class AppState:
    notebook: str
    sections: list[tuple[str, bool]]
    pages: list[tuple[str, bool]]

    @property
    def section(self) -> str | None:
        return next((s for s, sel in self.sections if sel), None)

    @property
    def page(self) -> str | None:
        return next((p for p, sel in self.pages if sel), None)

    @property
    def page_index(self) -> int | None:
        return next((i for i, (_, sel) in enumerate(self.pages) if sel), None)

    def as_dict(self) -> dict:
        return {"notebook": self.notebook, "section": self.section, "page": self.page,
                "sections": [s for s, _ in self.sections], "pages": [p for p, _ in self.pages]}


def _norm(s: str | None) -> str:
    return " ".join((s or "").split()).casefold()


def ensure_running() -> None:
    if subprocess.run(["pgrep", "-x", APP], capture_output=True).returncode != 0:
        subprocess.run(["open", "-g", "-a", APP], check=False)
        for _ in range(60):
            time.sleep(0.5)
            try:
                _ax(_STATE, tries=1)
                return
            except AppControlError:
                pass
        raise AppControlError("Couldn't start OneNote for Mac.")


def state() -> AppState:
    ensure_running()
    nb, secs, pages = "", [], []
    for line in _ax(_STATE).splitlines():
        kind, _, rest = line.partition("\t")
        if kind == "N":
            nb = rest
        elif kind in ("S", "P"):
            sel, _, name = rest.partition("\t")
            (secs if kind == "S" else pages).append((name, sel == "1"))
    return AppState(nb, secs, pages)


def _wait(pred, timeout: float = 10.0, what: str = "OneNote") -> AppState:
    end = time.monotonic() + timeout
    st = None
    while True:
        try:
            st = state()
            if pred(st):
                return st
        except AppControlError:
            if time.monotonic() > end:
                raise
        if time.monotonic() > end:
            raise AppControlError(f"Timed out waiting for {what}. OneNote shows: "
                                  f"{json.dumps(st.as_dict() if st else None, ensure_ascii=False)}")
        time.sleep(0.3)


# ---------------------------------------------------------------- finding targets

def notebook_url(nb: NotebookDB, cache_dir: Path = CACHE_DIR) -> str:
    """The notebook's OneDrive/SharePoint URL, as OneNote's own cache records it next to the
    notebook's GUID."""
    pat = re.compile(rb"h\x00t\x00t\x00p\x00s?\x00:\x00/\x00/\x00(?:[\x21-\x7e]\x00){4,500}")
    votes: Counter[str] = Counter()
    seen: set[str] = set()
    key = uuid.UUID(nb.guid.strip("{}")).bytes_le if nb.guid else None
    for name in INDEX_FILES:
        try:
            blob = (cache_dir / name).read_bytes()
        except OSError:
            continue
        for m in pat.finditer(blob):
            seen.add(m.group().decode("utf-16-le"))
        if key is None:
            continue
        i = blob.find(key)
        while i != -1:
            for m in pat.finditer(blob, max(0, i - 400), i + 400):
                u = m.group().decode("utf-16-le")
                if "/_layouts/" not in u and not u.endswith("/"):
                    votes[u] += 1
            i = blob.find(key, i + 1)
    want = _norm(nb.title)
    named = [u for u, _ in votes.most_common() if _norm(unquote(u.rstrip("/").rsplit("/", 1)[-1])) == want]
    if named:
        return named[0]
    by_name = sorted(u.rstrip("/") for u in seen
                     if _norm(unquote(u.rstrip("/").rsplit("/", 1)[-1])) == want)
    if len(set(by_name)) >= 1:
        return quote(unquote(by_name[0]), safe=":/'")
    raise AppControlError(f"Couldn't find where notebook {nb.title!r} is stored. Open it once in "
                          "OneNote for Mac.")


def find_notebook(idx: OneNoteIndex, notebook: str) -> NotebookDB:
    nbs = idx.find_notebooks(notebook)
    exact = [n for n in nbs if _norm(n.title) == _norm(notebook) or n.notebook_id == notebook]
    if len(exact) == 1 or (exact and len({n.title for n in exact}) == 1):
        return exact[0]
    if len(nbs) == 1:
        return nbs[0]
    names = ", ".join(sorted(n.title for n in idx.notebooks()))
    if not nbs:
        raise KeyError(f"No open notebook called {notebook!r}. Open notebooks: {names}.")
    raise KeyError(f"{notebook!r} matches several notebooks ({', '.join(n.title for n in nbs)}); "
                   "use the full name.")


def find_section(nb: NotebookDB, section: str) -> tuple[str, str, str]:
    """(section id, title, GUID)."""
    secs = list(nb.sections.items())
    hits = [(i, t) for i, t in secs if i == section or _norm(t) == _norm(section)]
    if not hits:
        hits = [(i, t) for i, t in secs if _norm(section) in _norm(t)]
    if len(hits) != 1:
        names = ", ".join(sorted(t for _, t in secs))
        if not hits:
            raise KeyError(f"No section {section!r} in {nb.title}. Sections: {names}. "
                           "Use create_section to add one.")
        raise KeyError(f"{section!r} matches several sections in {nb.title}: "
                       f"{', '.join(t for _, t in hits)}.")
    sid, title = hits[0]
    guid = nb.section_guids.get(sid, "")
    if not guid:
        raise AppControlError(f"OneNote's index has no id for section {title!r} yet.")
    return sid, title, guid


def _link(nb: NotebookDB, section_title: str, section_guid: str, page: Page | None = None) -> str:
    url = notebook_url(nb)
    q = lambda s: quote(s, safe="")  # noqa: E731
    frag = (f"{q(page.title)}&" if page else "") + f"section-id={section_guid}"
    if page:
        frag += f"&page-id={page.id}"
    return f"onenote:{url}/{q(section_title)}.one#{frag}&end"


def _open_link(link: str) -> None:
    subprocess.run(["open", "-g", link], check=True, capture_output=True)


def _goto_section(nb: NotebookDB, section_title: str, section_guid: str) -> AppState:
    _open_link(_link(nb, section_title, section_guid))
    return _wait(lambda s: _norm(s.notebook) == _norm(nb.title) and _norm(s.section) == _norm(section_title),
                 what=f"{nb.title} › {section_title} to open")


# ---------------------------------------------------------------- clipboard, focus, keys

_CLIP_SAVE = r'''
ObjC.import("AppKit");
function run(argv) {
	const pb = $.NSPasteboard.generalPasteboard;
	const items = pb.pasteboardItems;
	const out = [];
	for (let i = 0; i < items.count; i++) {
		const it = items.objectAtIndex(i), types = it.types, d = {};
		for (let j = 0; j < types.count; j++) {
			const t = types.objectAtIndex(j).js, data = it.dataForType(t);
			if (data && !data.isNil()) d[t] = data.base64EncodedStringWithOptions(0).js;
		}
		out.push(d);
	}
	$(JSON.stringify(out)).writeToFileAtomicallyEncodingError(argv[0], true, $.NSUTF8StringEncoding, null);
	return "ok";
}
'''

_CLIP_LOAD = r'''
ObjC.import("AppKit");
function run(argv) {
	const s = $.NSString.stringWithContentsOfFileEncodingError(argv[0], $.NSUTF8StringEncoding, null).js;
	const arr = JSON.parse(s), pb = $.NSPasteboard.generalPasteboard, objs = [];
	pb.clearContents;
	for (const d of arr) {
		const it = $.NSPasteboardItem.alloc.init;
		for (const t in d) it.setDataForType($.NSData.alloc.initWithBase64EncodedStringOptions(d[t], 0), t);
		objs.push(it);
	}
	if (objs.length) pb.writeObjects($(objs));
	return "ok";
}
'''


class _Clipboard:
    """Save the user's clipboard, let us paste our own content, then put theirs back."""

    def __enter__(self):
        fd, self.path = tempfile.mkstemp(prefix="onenote-clip-", suffix=".json")
        os.close(fd)
        os.chmod(self.path, 0o600)
        _osascript(_CLIP_SAVE, self.path, lang="JavaScript")
        return self

    def put(self, text: str, html_text: str | None = None) -> None:
        items = [{"public.utf8-plain-text": base64.b64encode(text.encode()).decode()}]
        if html_text:
            items[0]["public.html"] = base64.b64encode(html_text.encode()).decode()
        fd, p = tempfile.mkstemp(prefix="onenote-put-", suffix=".json")
        try:
            with os.fdopen(fd, "w") as f:
                json.dump(items, f)
            _osascript(_CLIP_LOAD, p, lang="JavaScript")
        finally:
            os.unlink(p)

    def __exit__(self, *exc):
        try:
            time.sleep(0.3)  # let OneNote finish reading the paste
            _osascript(_CLIP_LOAD, self.path, lang="JavaScript")
        finally:
            os.unlink(self.path)
        return False


_FRONT = r'''
tell application "System Events" to return name of first application process whose frontmost is true
'''

_ACTIVATE = r'''
on run argv
	tell application "System Events" to set frontmost of process (item 1 of argv) to true
	tell application "System Events" to tell process (item 1 of argv)
		repeat 30 times
			if frontmost then return "ok"
			delay 0.1
		end repeat
	end tell
	return "not front"
end run
'''


class _Focus:
    """Bring OneNote forward for typing, then give focus back to whatever the user had."""

    def __enter__(self):
        try:
            self.prev = _osascript(_FRONT)
        except AppControlError:
            self.prev = None
        if _osascript(_ACTIVATE, APP) != "ok":
            raise AppControlError("Couldn't bring OneNote to the front.")
        return self

    def __exit__(self, *exc):
        if self.prev and self.prev != APP:
            try:
                _osascript(_ACTIVATE, self.prev)
            except AppControlError:
                pass
        return False


def _menu(menu: str, item: str) -> None:
    _ax(r'''
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		click menu item (item 2 of argv) of menu (item 1 of argv) of menu bar item (item 1 of argv) of menu bar 1
	end tell
	return "ok"
end run
''', menu, item)


def _undo_label() -> str:
    """The first Edit menu item ("Undo Typing", "Undo Paste", ...): it changes as soon as an edit
    has really happened, which is how we confirm a paste took."""
    return _ax(r'''
tell application "System Events" to tell process "Microsoft OneNote"
	set i to menu item 1 of menu "Edit" of menu bar item "Edit" of menu bar 1
	return (name of i) & "|" & (enabled of i)
end tell
''')


def _dismiss_dialog() -> str | None:
    """If OneNote is showing an alert (e.g. "we couldn't paste"), read it, press OK, return it."""
    out = _osascript(r'''
tell application "System Events" to tell process "Microsoft OneNote"
	repeat with w in (windows whose subrole is "AXDialog")
		set t to ""
		repeat with e in (static texts of w)
			try
				set t to t & (value of e as text) & " "
			end try
		end repeat
		try
			click button "OK" of w
		end try
		return t
	end repeat
end tell
return ""
''')
    return out.strip() or None


_TYPE = r'''
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		if frontmost is false then error "OneNote is no longer in front; stopped so nothing is typed elsewhere."
		set what to item 1 of argv
		if what is "text" then
			keystroke (item 2 of argv)
		else if what is "return" then
			key code 36
		else if what is "backspace" then
			repeat ((item 2 of argv) as integer) times
				key code 51
			end repeat
		else if what is "paste" then
			keystroke "v" using command down
		else if what is "clicktitle" then
			-- a brand-new page is empty and scrolled to the top; its title sits at the top left
			set w to my mainWin()
			set sa to scroll area 1 of splitter group 1 of group 1 of splitter group 1 of w
			set la to UI element 1 of sa
			set {x, y} to position of la
			set {sx, sy} to position of sa
			if (y < sy - 5) or (x < sx - 5) then error "The page isn't scrolled to the top; stopped."
			click at {x + 70, y + 40}
			delay 0.3
		end if
	end tell
	return "ok"
end run
'''


_guard: dict = {}  # what the selected page must look like before any keystroke (set per write)


def _typing(*argv: str) -> None:
    """Send keystrokes to OneNote only while it is in front and still showing the page/field we
    created. If another app grabbed focus, bring OneNote back and retry (a few times)."""
    for attempt in range(4):
        check = _guard.get("check")
        if check is not None:
            st = state()
            if not check(st):
                raise AppControlError("OneNote is no longer showing the new page "
                                      f"(it shows {st.page!r}); stopped without typing.")
        try:
            _ax(_TYPE, *argv)
            return
        except AppControlError as e:
            if "no longer in front" not in str(e) or attempt == 3:
                raise
            _osascript(_ACTIVATE, APP)
            time.sleep(0.4)


def _type(text: str) -> None:
    _typing("text", text)


def _paste(clip: _Clipboard, text: str, html_text: str | None = None) -> None:
    """Paste, and only return once OneNote's Undo menu shows the paste happened."""
    before = _undo_label()
    clip.put(text, html_text)
    time.sleep(0.15)
    _typing("paste")
    end = time.monotonic() + 6
    while time.monotonic() < end:
        time.sleep(0.3)
        msg = _dismiss_dialog()
        if msg:
            raise AppControlError(f"OneNote refused the paste: {msg}")
        if _undo_label() != before:
            time.sleep(0.4)  # let OneNote finish reading the clipboard before it is restored
            return
    raise AppControlError("OneNote didn't accept the pasted text (nothing changed).")


def markdown_to_html(md: str) -> str:
    """Small Markdown subset (headings, bullets, numbered lists, bold, italic, code, links,
    paragraphs) to HTML, so pasted notes keep their structure in OneNote."""

    def inline(s: str) -> str:
        s = html.escape(s, quote=False)
        s = re.sub(r"`([^`]+)`", r'<code style="font-family:Consolas,Menlo,monospace">\1</code>', s)
        s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
        s = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", r"<i>\1</i>", s)
        s = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", r'<a href="\2">\1</a>', s)
        return s

    out: list[str] = []
    stack: list[tuple[str, int]] = []  # (tag, indent)
    code: list[str] | None = None

    def close_lists(indent: int = -1) -> None:
        while stack and stack[-1][1] > indent:
            out.append(f"</{stack.pop()[0]}>")

    for raw in md.replace("\r\n", "\n").split("\n"):
        if raw.strip().startswith("```"):
            if code is None:
                close_lists()
                code = []
            else:
                out.append('<pre style="font-family:Consolas,Menlo,monospace">'
                           + html.escape("\n".join(code)) + "</pre>")
                code = None
            continue
        if code is not None:
            code.append(raw)
            continue
        line = raw.rstrip()
        indent = len(line) - len(line.lstrip(" \t"))
        body = line.strip()
        m_b = re.match(r"[-*+]\s+(.*)", body)
        m_n = re.match(r"\d+[.)]\s+(.*)", body)
        if m_b or m_n:
            tag = "ul" if m_b else "ol"
            close_lists(indent)
            if not stack or stack[-1][1] < indent or stack[-1][0] != tag:
                if stack and stack[-1][1] == indent:
                    out.append(f"</{stack.pop()[0]}>")
                out.append(f"<{tag}>")
                stack.append((tag, indent))
            out.append(f"<li>{inline((m_b or m_n).group(1))}</li>")
            continue
        close_lists()
        if not body:
            continue
        m_h = re.match(r"(#{1,6})\s+(.*)", body)
        if m_h:
            n = len(m_h.group(1))
            out.append(f"<h{n}>{inline(m_h.group(2))}</h{n}>")
        else:
            out.append(f"<p>{inline(body)}</p>")
    if code is not None:
        out.append("<pre>" + html.escape("\n".join(code)) + "</pre>")
    close_lists()
    return "<html><body>" + "".join(out) + "</body></html>"


# ---------------------------------------------------------------- the write operations

# ---------------------------------------------------------------- the write operations
#
# Safety rules learned the hard way: these only ever type into a page or section name that was
# created a moment ago by the same call, where the cursor position is known (OneNote puts it in
# the new page's title). They never press select-all, Home/End or Shift+End, which in OneNote can
# reach past the title into the rest of a page, and never touch existing pages.

def open_page(idx: OneNoteIndex, page: str, notebook: str | None = None) -> dict:
    """Show a page in OneNote for Mac (doesn't change anything)."""
    p = idx.get_page(page, notebook)
    nb = find_notebook(idx, p.notebook_id)
    guid = nb.section_guids.get(p.section_id, "")
    if not guid:
        raise AppControlError(f"OneNote's index has no id for section {p.section!r} yet.")
    _open_link(_link(nb, p.section, guid, p))
    st = _wait(lambda s: _norm(s.notebook) == _norm(nb.title) and _norm(s.section) == _norm(p.section),
               what=f"{nb.title} › {p.section} to open")
    return {"opened": f"{nb.title} › {p.section} › {p.title or '(untitled)'}", "showing": st.page}


def _settle(pred, timeout: float = 4.0) -> AppState:
    """OneNote's page list lags the canvas by up to a second; poll until pred holds."""
    end = time.monotonic() + timeout
    while True:
        st = state()
        if pred(st) or time.monotonic() > end:
            return st
        time.sleep(0.3)


def _set_new_title(title: str) -> None:
    """Type the title into a just-created page (cursor is in its empty title) and confirm it via
    the page list. If other keystrokes slipped in (the user typing while OneNote was in front),
    erase exactly what is in this new title and type it again, once."""
    _typing("clicktitle")
    for attempt in range(2):
        _type(title)
        st = _settle(lambda s: s.page == title)
        if st.page == title:
            return
        got = st.page or ""
        if attempt == 0 and got.endswith(title) and len(got) < 4 * len(title) + 40:
            _typing("backspace", str(len(got)))  # still inside the new page's title
            _settle(lambda s: (s.page or "") in ("", "Untitled Page"))
            continue
        raise AppControlError(f"The new page's title came out as {got!r}; stopped before writing "
                              "the body. Keep your hands off the keyboard while OneNote is writing.")


def _wait_indexed(idx: OneNoteIndex, nb_title: str, sec_title: str, title: str, body: str,
                  timeout: float) -> bool:
    words = [w for w in re.findall(r"[A-Za-z0-9]{4,}", body)][:3]
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        for p in idx.all_pages(nb_title, sec_title):
            if p.title == title and (not words or all(w.lower() in p.to_text().lower() for w in words)):
                return True
        time.sleep(3)
    return False


def create_page(idx: OneNoteIndex, notebook: str, section: str, title: str, body: str = "",
                body_format: str = "markdown", confirm_timeout: float = 0) -> dict:
    """Add a new page at the end of a section, with a title and optionally body text."""
    title = " ".join(title.split())
    if not title:
        raise ValueError("A page title is required.")
    nb = find_notebook(idx, notebook)
    _, sec_title, sec_guid = find_section(nb, section)
    _dismiss_dialog()
    _goto_section(nb, sec_title, sec_guid)

    with _Focus(), _Clipboard() as clip:
        # Re-check right before acting: the user may have clicked elsewhere meanwhile.
        st = state()
        if _norm(st.notebook) != _norm(nb.title) or _norm(st.section) != _norm(sec_title):
            raise AppControlError(f"OneNote moved away from {nb.title} › {sec_title}; nothing was written.")
        old = Counter(t for t, _ in st.pages)
        _menu("File", "New Page")
        # The new page is selected and its title is new to the list ("Untitled Page" or blank).
        new = _wait(lambda s: len(s.pages) == len(st.pages) + 1 and _norm(s.section) == _norm(sec_title)
                    and Counter(t for t, _ in s.pages)[s.page or ""] > old[s.page or ""],
                    timeout=8, what="the new page")
        if (new.page or "") not in ("", "Untitled Page"):
            raise AppControlError(f"The new page already has a title ({new.page!r}); stopped.")
        time.sleep(0.4)
        n_pages, at = len(new.pages), new.page_index
        _guard["check"] = lambda s: (_norm(s.section) == _norm(sec_title) and len(s.pages) == n_pages
                                     and s.page_index == at)
        try:
            _set_new_title(title)
            _guard["check"] = lambda s: (s.page == title and s.page_index == at
                                         and _norm(s.section) == _norm(sec_title))
            if body.strip():
                _typing("return")
                time.sleep(0.4)
                if body_format == "markdown":
                    _paste(clip, body, markdown_to_html(body))
                else:
                    _paste(clip, body)
        finally:
            _guard.clear()
        st = state()
    out = {"created": f"{nb.title} › {sec_title} › {title}", "pages_in_section": len(st.pages)}
    if st.page != title:
        out["warning"] = f"OneNote now shows {st.page!r} as the selected page."
    if confirm_timeout and body.strip():
        out["saved_and_indexed"] = _wait_indexed(idx, nb.title, sec_title, title, body, confirm_timeout)
    else:
        out["note"] = ("OneNote saves and syncs it itself; read_page/search see it once OneNote "
                       "re-indexes (usually under a minute).")
    return out


_RENAME_FOCUSED = r'''
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		if frontmost is false then error "OneNote is no longer in front; stopped."
		set f to value of attribute "AXFocusedUIElement"
		if role of f is not "AXTextField" then return "no name field"
		if (value of f as text) is not (item 1 of argv) then return "name field holds " & (value of f as text)
		set value of f to (item 2 of argv)
		delay 0.2
		key code 36
	end tell
	return "ok"
end run
'''


def create_section(idx: OneNoteIndex, notebook: str, name: str) -> dict:
    """Add a new section to a notebook (OneNote also puts an empty page in it)."""
    name = " ".join(name.split())
    if not name or any(c in name for c in '\\/*?"<>|:#%'):
        raise ValueError("Section names can't be empty or contain \\ / * ? \" < > | : # %.")
    nb = find_notebook(idx, notebook)
    if any(_norm(t) == _norm(name) for t in nb.sections.values()):
        raise ValueError(f"{nb.title} already has a section called {name!r}.")
    if not nb.sections:
        raise AppControlError(f"{nb.title} has no sections OneNote's index knows about to open it by.")
    sid, sec_title = next(iter(nb.sections.items()))
    _dismiss_dialog()
    _goto_section(nb, sec_title, nb.section_guids.get(sid, ""))
    with _Focus():
        st = state()
        if _norm(st.notebook) != _norm(nb.title):
            raise AppControlError(f"OneNote moved away from {nb.title}; nothing was written.")
        old = Counter(t for t, _ in st.sections)
        _menu("File", "New Section")
        new = _wait(lambda s: len(s.sections) == len(st.sections) + 1, timeout=8, what="the new section")
        added = [t for t in (Counter(t for t, _ in new.sections) - old).elements()]
        default = added[0] if added else None
        time.sleep(0.5)
        # The new section's name is in edit mode; set it through its text field, no typing.
        renamed = _ax(_RENAME_FOCUSED, default or "", name)
    st = _settle(lambda s: any(_norm(t) == _norm(name) for t, _ in s.sections), timeout=6)
    if not any(_norm(t) == _norm(name) for t, _ in st.sections):
        raise AppControlError(f"Created a section but couldn't name it ({renamed}); it is called "
                              f"{default!r}. Rename it in OneNote.")
    return {"created": f"{nb.title} › {name}", "sections": [t for t, _ in st.sections]}
