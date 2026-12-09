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
    count = 'tell application "System Events" to return count of windows of process "Microsoft OneNote"'
    if _osascript(count) == "0":
        # running with its window closed: reopen it (as clicking its Dock icon would)
        for attempt in (["open", "-a", APP], ["osascript", "-e", f'tell application "{APP}" to reopen']):
            subprocess.run(attempt, check=False, capture_output=True)
            for _ in range(30):
                time.sleep(0.5)
                if _osascript(count) != "0":
                    return
        raise AppControlError("OneNote is running but has no window open, and reopening it "
                              "didn't work; open a OneNote window and try again.")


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
        items = {"public.utf8-plain-text": text.encode()}
        if html_text:
            items["public.html"] = html_text.encode()
        self.put_data(items)

    def put_data(self, types: dict[str, bytes]) -> None:
        items = [{t: base64.b64encode(v).decode() for t, v in types.items()}]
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


# ---------------------------------------------------------------- appending to an existing page
#
# Add-only, at the very end of the page: scroll the page to the bottom and click in the blank
# margin OneNote always keeps below the last item (a few hundred points), which starts a new,
# separate block there. Nothing above it is touched. A real mouse click is needed (System Events'
# "click at" doesn't reach OneNote's page canvas); the pointer is put back afterwards. Before
# clicking, the Draw tab is switched to Text Mode so the click can't leave an ink dot, and the
# previous tool is restored. Afterwards the page's existing typed text is compared with what it
# was before, through OneNote's index.

_REAL_CLICK = r'''
ObjC.import("CoreGraphics");
ObjC.import("Foundation");
function run(argv) {
	const x = parseFloat(argv[0]), y = parseFloat(argv[1]);
	// Only click if the topmost window under the point is OneNote's (never another app's).
	const ref = $.CGWindowListCopyWindowInfo($.kCGWindowListOptionOnScreenOnly | $.kCGWindowListExcludeDesktopElements, 0);
	const list = ObjC.deepUnwrap(ObjC.castRefToObject(ref));
	let owner = "none";
	for (const w of list) {
		const b = w.kCGWindowBounds;
		if (x >= b.X && x < b.X + b.Width && y >= b.Y && y < b.Y + b.Height) { owner = w.kCGWindowOwnerName; break; }
	}
	if (owner !== "Microsoft OneNote") return "blocked:" + owner;
	const back = $.CGEventGetLocation($.CGEventCreate(null));
	const p = $.CGPointMake(x, y);
	for (const t of [$.kCGEventLeftMouseDown, $.kCGEventLeftMouseUp]) {
		$.CGEventPost($.kCGHIDEventTap, $.CGEventCreateMouseEvent(null, t, p, $.kCGMouseButtonLeft));
		delay(0.05);
	}
	delay(0.1);
	$.CGEventPost($.kCGHIDEventTap, $.CGEventCreateMouseEvent(null, $.kCGEventMouseMoved, back, $.kCGMouseButtonLeft));
	return "ok";
}
'''


def _click_in_onenote(x: str, y: str) -> None:
    for _ in range(4):
        r = _osascript(_REAL_CLICK, x, y, lang="JavaScript")
        if r == "ok":
            return
        _osascript(_ACTIVATE, APP)
        time.sleep(0.5)
    raise AppControlError(f"Another window ({r.split(':', 1)[-1]}) stayed on top of OneNote's page; "
                          "nothing was clicked or written.")


_BOTTOM_SPOT = r'''
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		if frontmost is false then error "OneNote is no longer in front; stopped."
		set w to my mainWin()
		set sa to scroll area 1 of splitter group 1 of group 1 of splitter group 1 of w
		try
			set value of (first scroll bar of sa whose orientation is "AXHorizontalOrientation") to 0.0
		end try
		try
			set value of (first scroll bar of sa whose orientation is "AXVerticalOrientation") to 1.0
		end try
		delay 0.6
		set {sx, sy} to position of sa
		set {sw, sh} to size of sa
		return ((sx + 60) as integer as text) & "," & ((sy + sh - 60) as integer as text)
	end tell
end run
'''

_TEXT_MODE = r'''
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		set w to my mainWin()
		set tg to tab group 1 of w
		set prevTab to ""
		repeat with b in (radio buttons of tg)
			if value of b is 1 then set prevTab to title of b
		end repeat
		click radio button "Draw" of tg
		delay 0.5
		set cmds to scroll area 1 of tg
		set want to item 1 of argv
		set prevTool to ""
		repeat with g in (UI elements of cmds)
			repeat with e in (UI elements of g)
				try
					if role of e is "AXCheckBox" and value of e is 1 then set prevTool to title of e
				end try
			end repeat
		end repeat
		if want is "" then set want to "Text Mode"
		if prevTool is not want then
			repeat with g in (UI elements of cmds)
				repeat with e in (UI elements of g)
					try
						if role of e is "AXCheckBox" and title of e is want then click e
					end try
				end repeat
			end repeat
		end if
		if prevTab is not "" and prevTab is not "Draw" then click radio button prevTab of tg
		return prevTool
	end tell
end run
'''


def _load_image(src: str, max_width_pt: float) -> tuple[bytes, tuple[int, int]]:
    """A local path, a data: URI or raw base64 -> PNG bytes whose DPI makes OneNote show it at
    most max_width_pt wide (all pixels are kept, so it stays sharp when zoomed)."""
    import io

    from PIL import Image

    src = src.strip()
    p = Path(os.path.expanduser(src)) if len(src) < 1024 else None
    if p is not None and p.is_file():
        raw = p.read_bytes()
    else:
        b64 = src.split(",", 1)[1] if src.startswith("data:") else src
        try:
            raw = base64.b64decode(b64, validate=False)
        except ValueError as e:
            raise ValueError(f"Not a file path or base64 image: {src[:60]!r}") from e
    try:
        im = Image.open(io.BytesIO(raw))
        im.load()
    except Exception as e:
        raise ValueError(f"Couldn't read the image {src[:60]!r}: {e}") from e
    if max(im.size) > 6000:
        im.thumbnail((6000, 6000))
    if im.mode not in ("RGB", "RGBA", "L", "LA"):
        im = im.convert("RGBA" if "A" in im.getbands() or "transparency" in im.info else "RGB")
    dpi = max(72.0, im.size[0] / max_width_pt * 72.0)
    out = io.BytesIO()
    im.save(out, "PNG", dpi=(dpi, dpi), optimize=True)
    return out.getvalue(), im.size


def _new_image_blobs(since: float, cache_dir: Path = CACHE_DIR) -> list[Path]:
    """Images OneNote has written since `since` (new pastes sit in cache/tmp until uploaded)."""
    out = []
    for d in (cache_dir, cache_dir / "tmp"):
        for f in d.glob("*.bin"):
            try:
                if f.stat().st_mtime >= since:
                    with open(f, "rb") as fh:
                        if fh.read(4).startswith((b"\x89PNG", b"\xff\xd8\xff", b"GIF8")):
                            out.append(f)
            except OSError:
                pass
    return out


def _pixel_key(img) -> str:
    import hashlib

    im = img.convert("RGB")
    return f"{im.size}:" + hashlib.sha1(im.tobytes()).hexdigest()


def _images_on_page(p: Page) -> set[str]:
    from PIL import Image

    from .cache_images import page_images

    keys = set()
    for pi in page_images(p.id, p.title) or []:
        try:
            with Image.open(pi.path) as im:
                keys.add(_pixel_key(im))
        except Exception:
            pass
    return keys


def _typed_text(p: Page) -> Counter:
    return Counter(e.raw for e in p.elements[1:] if e.kind == "text")  # [0] is the title


def _check_ink(out: dict, p: Page, ink_before, started: float, timeout: float) -> None:
    """Every pen stroke that was on the page must still be there, point for point, once OneNote
    has saved the page again (new strokes are fine)."""
    from .cache_ink import stroke_signature

    if not ink_before or not sum(ink_before[0].values()):
        out["existing_ink_unchanged"] = True  # there was no ink to disturb
        return
    end = time.monotonic() + timeout
    while True:
        now = stroke_signature(p.id, p.title)
        if now and now[1] >= started:
            lost = ink_before[0] - now[0]
            out["existing_ink_unchanged"] = not lost
            if lost:
                out["verified"] = False
                out["warning"] = (out.get("warning", "") + f" {sum(lost.values())} existing pen "
                                  "strokes changed or disappeared; check the page (Edit › Undo in "
                                  "OneNote).").strip()
            return
        if time.monotonic() > end:
            out["existing_ink_unchanged"] = None
            out["verified"] = False
            out["note"] = (out.get("note", "") + " OneNote hasn't re-saved the page's ink yet, so "
                           "the ink check couldn't run; look at the page with view_page.").strip()
            return
        time.sleep(3)


def find_page_exact(idx: OneNoteIndex, page: str, notebook: str | None = None,
                    section: str | None = None) -> Page:
    """For writes: a page id, or an exact title (case/spacing-insensitive). Never a fuzzy guess."""
    pages = idx.all_pages(notebook, section)
    hits = [p for p in pages if p.id == page] or [p for p in pages if _norm(p.title) == _norm(page)]
    if not hits:
        raise KeyError(f"No page titled exactly {page!r}" + (f" in {notebook}" if notebook else "")
                       + (f" › {section}" if section else "") + ". Writes need the exact title or "
                       "the page id (from list_pages/search); a just-created page appears once "
                       "OneNote has indexed it (under a minute).")
    if len(hits) > 1:
        where = "; ".join(f"{p.notebook} › {p.section} (id {p.id})" for p in hits[:6])
        raise KeyError(f"Several pages are titled {page!r}: {where}. Pass the page id, or notebook "
                       "and section.")
    return hits[0]


# ---------------------------------------------------------------- grid placement
_GEOM = r"""
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		set w to my mainWin()
		set sa to scroll area 1 of splitter group 1 of group 1 of splitter group 1 of w
		try
			set value of (first scroll bar of sa whose orientation is "AXHorizontalOrientation") to 0.0
		end try
		if (count of argv) > 0 then
			set value of (first scroll bar of sa whose orientation is "AXVerticalOrientation") to ((item 1 of argv) as real)
			delay 0.5
		end if
		set {lx, ly} to position of (UI element 1 of sa)
		set {sx, sy} to position of sa
		set {sw, sh} to size of sa
		return (lx as text) & "," & (ly as text) & "," & (sx as text) & "," & (sy as text) & "," & (sw as text) & "," & (sh as text)
	end tell
end run
"""

_VIEW_INFO = r"""
on run argv
	tell application "System Events" to tell process "Microsoft OneNote"
		if frontmost is false then error "OneNote is no longer in front; stopped."
		set tg to tab group 1 of my mainWin()
		set prevTab to ""
		repeat with b in (radio buttons of tg)
			if value of b is 1 then set prevTab to title of b
		end repeat
		click radio button "View" of tg
		delay 0.5
		set zm to ""
		set pst to ""
		repeat with g in (UI elements of scroll area 1 of tg)
			repeat with e in (UI elements of g)
				try
					if role of e is "AXComboBox" and description of e is "Zoom" then set zm to (value of e) as text
				end try
				set t to ""
				try
					set t to title of e
				end try
				if t is "Paper Style" then
					perform action "AXShowMenu" of e
					delay 0.7
					try
						repeat with grp in (UI elements of (UI element 1 of menu item 1 of menu 1 of e))
							repeat with rb in (radio buttons of grp)
								if value of rb is 1 then set pst to (description of rb) as text
							end repeat
						end repeat
					end try
					if frontmost then key code 53
					delay 0.2
				end if
			end repeat
		end repeat
		if prevTab is not "" and prevTab is not "View" then click radio button prevTab of tg
		return pst & "|" & zm
	end tell
end run
"""


@dataclass
class _Geom:
    lx: float  # screen position of the page's (0, 0)
    ly: float
    sx: float  # visible canvas
    sy: float
    sw: float
    sh: float


def _geom(scroll: float | None = None) -> _Geom:
    return _Geom(*(float(t) for t in _ax(_GEOM, *([f"{scroll:.5f}"] if scroll is not None else [])).split(",")))


def _view_info() -> tuple[str, float]:
    """(paper style, zoom) of the page on screen, e.g. ("Small Grid", 1.0); style "" = plain."""
    style, _, zoom = _ax(_VIEW_INFO).partition("|")
    style = "" if style in ("None", "missing value") else style
    try:
        z = float(zoom.strip().rstrip("%")) / 100
    except ValueError:
        z = 1.0
    return style, z if 0.1 < z < 10 else 1.0


def _content_bottom(scale: float) -> tuple[float | None, _Geom]:
    """Bottom of everything on the page in inches, from OneNote's own layout: it lets you scroll
    exactly SCROLL_PAD_PT past the lowest content (text, images and ink alike). None when the
    page is shorter than one 11-inch screenful (OneNote's minimum), so the cache has to say."""
    from .layout import MIN_PAGE_IN, SCROLL_PAD_PT

    g = _geom(1.0)
    doc = g.sy + g.sh - g.ly  # full scrollable height, screen points
    if doc <= MIN_PAGE_IN * scale + 2:
        return None, g
    # measured at 100% zoom; whether the padding scales with zoom is unknown, so assume the
    # smaller padding (a lower, safer bottom)
    return (doc - SCROLL_PAD_PT * min(1.0, scale / 96)) / scale, g


def _bring_into_view(y_in: float, scale: float, frac: float = 0.7) -> _Geom:
    """Scroll so page height y_in sits `frac` of the way down the visible canvas (well clear of
    menu-bar overlays at the top of the screen) and return the new geometry."""
    g = _geom(1.0)
    rng = g.sy - g.ly  # how far it scrolls, screen points
    if rng <= 0:
        return g
    v = (y_in * scale - frac * g.sh) / rng
    return _geom(max(0.0, min(1.0, v)))


def _plan_grid(p: Page, style: str, zoom: float) -> dict:
    """Grid size, left edge and image width for this page (inches)."""
    from .layout import GRID_IN, ink_period, ink_phase, read_layout

    lay = read_layout(p.id, p.title)
    grid, origin = GRID_IN.get(style, (None, 0.0))
    source = {"Small Grid": "Small Grid: measured (1/6 in)",
              "Medium Grid": "Medium Grid: measured from handwriting on your Medium Grid pages (1 cm)"
              }.get(style, "")
    if grid is None and lay and style:
        per = ink_period(lay.ink_bottoms)
        if per:
            grid, source = per[0], f"estimated from handwriting ({style} isn't measured)"
    if grid is None:
        grid, source = 1 / 6, ("no grid on this page" if not style
                               else f"unknown: {style} isn't measured and there isn't enough handwriting; 1/6 in steps")
    if style and lay:  # where the lines start: this page's own handwriting knows best
        ph = ink_phase(lay.ink_bottoms, grid)
        if ph and (style not in GRID_IN or min(abs(ph[0] - origin), grid - abs(ph[0] - origin)) < 0.05):
            origin = ph[0]
    origin %= grid
    first = lay.first_picture() if lay else None
    title = lay.title_box() if lay else None
    left = first.x if first else (title.x if title else 0.5)
    return {"layout": lay, "grid": grid, "origin": origin, "grid_source": source, "left": left,
            "first_width": first.w if first else None}


def _click_canvas(x: float, y: float) -> None:
    """Real click at screen point (x, y) inside OneNote's page; if another app's window covers
    that spot, the caller scrolls and tries elsewhere."""
    r = _osascript(_REAL_CLICK, f"{x:.1f}", f"{y:.1f}", lang="JavaScript")
    if r != "ok":
        raise _Covered(r.split(":", 1)[-1])


class _Covered(AppControlError):
    pass


def _placed_at(p: Page, targets: list[tuple[float, float]], timeout: float) -> list[tuple[float, float] | None]:
    """Read back, from OneNote's saved copy of the page, the top-left of the text box each paste
    created (matched to its target within 0.3 inch)."""
    from .layout import read_layout

    end = time.monotonic() + timeout
    found: list = [None] * len(targets)
    while True:
        lay = read_layout(p.id, p.title)
        if lay:
            for i, (tx, ty) in enumerate(targets):
                near = [b for b in lay.outlines + lay.pictures
                        if abs(b.x - tx) < 0.3 and abs(b.y - ty) < 0.3]
                if near:
                    b = min(near, key=lambda b: abs(b.x - tx) + abs(b.y - ty))
                    found[i] = (b.x, b.y)
        if all(found) or time.monotonic() > end:
            return found
        time.sleep(3)



def _append_grid(p: Page, on_page, markdown: str, pngs: list, captions: list[str],
                 image_width: float | None, space_below_squares: int | None, gap_squares: int,
                 paste, paste_image, dry_run: bool = False) -> dict:
    """Place each item in its own box at a computed grid point (see append_to_page)."""
    from .layout import IMAGE_CLEAR_IN, LEFT_MARGIN_IN, MIN_PAGE_IN, PASTE_DY_IN, SCROLL_PAD_PT, first_y, snap

    style, zoom = _view_info()
    scale = 96 * zoom  # screen points per page inch
    plan = _plan_grid(p, style, zoom)
    lay, grid, oy = plan["layout"], plan["grid"], plan["origin"]
    # Vertical lines are assumed to start at x = 0. OneNote won't start a text box left of the
    # page's 0.5-inch margin (it moves it there), so use the first grid line from there on.
    x0 = snap(plan["left"], grid)
    if x0 < LEFT_MARGIN_IN - 1e-6:
        x0 = snap(LEFT_MARGIN_IN, grid, "up")
    width_in = image_width / 72 if image_width else (plan["first_width"] or 5.0)
    width_in = max(6, round(width_in / grid)) * grid
    reach = (SCROLL_PAD_PT - 30) / 96  # OneNote can only scroll this far past the content
    work = (space_below_squares if space_below_squares is not None else round(3.5 / grid)) * grid
    notes = []
    if work > reach:
        notes.append(f"Space below each image capped at {int(reach / grid)} squares: OneNote "
                     "doesn't scroll further past the last thing on a page.")
        work = int(reach / grid) * grid
    gap = max(1, gap_squares) * grid

    bottom, _g = _content_bottom(scale)
    if bottom is None:  # short page: OneNote's layout doesn't say, the cache does
        bottom = min(lay.cache_bottom() if lay else 1.5, MIN_PAGE_IN - SCROLL_PAD_PT / 96)
    # Under an image OneNote keeps an empty line in the image's box; a click on it would add to
    # that box, so leave more room than that below any image. Images added in this call get
    # their work space under them; what's already on the page doesn't (the first item goes
    # gap_squares under the lowest content, as the user expects).
    after_image = lambda: max(work, gap, IMAGE_CLEAR_IN)  # noqa: E731
    below_image = bool(lay) and lay.ends_with_image(bottom)
    y = first_y(bottom, grid, oy, gap, below_image)

    items: list[tuple[str, dict[str, bytes], float]] = []  # (label, clipboard, height estimate)
    if markdown.strip():
        items.append(("text", {"public.utf8-plain-text": markdown.encode(),
                               "public.html": markdown_to_html(markdown).encode()},
                      0.3 * (markdown.count("\n") + 1)))
    for k, ((png, (w, h)), cap) in enumerate(zip(pngs, captions), 1):
        tag = f'<img src="data:image/png;base64,{base64.b64encode(png).decode()}" width="{round(width_in * 96)}">'
        head = f"<p><b>{html.escape(cap.strip())}</b></p>" if cap.strip() else ""
        items.append((f"image {k}" + (f" ({cap.strip()})" if cap.strip() else ""),
                      {"public.html": f"<html><body>{head}{tag}</body></html>".encode()},
                      width_in * h / max(w, 1) + (0.35 if head else 0)))

    placed = []
    if dry_run:
        for label, _types, est_h in items:
            placed.append({"item": label, "target_in": [round(x0, 4), round(y, 4)]})
            if label.startswith("image"):
                placed[-1]["width_in"] = round(width_in, 4)
            y = snap(y + est_h + (after_image() if label.startswith("image") else gap), grid, "up", oy)
    for label, types, est_h in ([] if dry_run else items):
        if not on_page(state()):
            raise AppControlError("OneNote moved away from the page; stopped. " + (
                f"Already placed: {', '.join(d['item'] for d in placed)}." if placed else "Nothing was written."))
        covered = ""
        for frac in (0.7, 0.45, 0.9):
            g = _bring_into_view(y, scale, frac)
            # OneNote stores the box at whole screen points: aim at the nearest one
            cx = g.lx + round(x0 * scale) + 0.5
            cy = g.ly + round((y + PASTE_DY_IN) * scale) + 0.5
            if not (g.sy + 4 < cy < g.sy + g.sh - 4 and g.sx + 4 < cx < g.sx + g.sw - 4):
                continue
            try:
                _click_canvas(cx, cy)
                break
            except _Covered as e:
                covered = str(e)
                _osascript(_ACTIVATE, APP)
                time.sleep(0.4)
        else:
            raise AppControlError("Couldn't reach the spot below the page's content "
                                  + (f"(another window, {covered}, covers it)" if covered else "")
                                  + ("; already placed: " + ", ".join(d["item"] for d in placed) if placed
                                     else "; nothing was written."))
        time.sleep(0.4)
        (paste_image if label.startswith("image") else paste)(types)
        placed.append({"item": label, "target_in": [round(x0, 4), round(y, 4)]})
        if label.startswith("image"):
            placed[-1]["width_in"] = round(width_in, 4)
        time.sleep(0.8)
        nb_, _g = _content_bottom(scale)
        bottom = max(nb_ if nb_ is not None else 0.0, y + est_h)
        y = snap(bottom + (after_image() if label.startswith("image") else gap), grid, "up", oy)
    out = {"grid_in": round(grid, 5), "grid_origin_y_in": round(oy, 4), "grid_from": plan["grid_source"], "paper_style": style or "plain",
           "left_in": round(x0, 4), "placed": placed}
    if zoom != 1.0:
        out["zoom"] = zoom
    if notes:
        out["notes"] = notes
    return out


def append_to_page(idx: OneNoteIndex, page: str, notebook: str | None = None, markdown: str = "",
                   images: list[str] | None = None, captions: list[str] | None = None,
                   image_width: float | None = None, verify_timeout: float = 90,
                   section: str | None = None, allow_duplicates: bool = False,
                   layout: str = "grid", space_below_squares: int | None = None,
                   gap_squares: int = 2, dry_run: bool = False) -> dict:
    """Add text and/or images at the end of an existing page, below everything already on it.
    Order: `markdown` first, then each image with its caption (bold, on the line above).

    layout="grid" (default): each item goes in its own box at the page's left margin (the first
    image's left edge, else the title's), snapped to the page's grid, `gap_squares` below the
    lowest content (ink, images and text), and each image added is followed by
    `space_below_squares` blank squares for handwritten work (default about 3.5 inches) before
    the next item it adds. Images in one call share a
    width: `image_width` points (72 per inch), else the width of the page's first image, else
    5 inches, rounded to whole squares. layout="flow" types everything in one box at the
    bottom left, as earlier versions did. dry_run=True (grid only) works out and returns where
    everything would go without writing anything."""
    if layout not in ("grid", "flow"):
        raise ValueError('layout must be "grid" or "flow".')
    if dry_run and layout != "grid":
        raise ValueError("dry_run needs layout=\"grid\".")
    images = list(images or [])
    captions = list(captions or [])
    if not markdown.strip() and not images:
        raise ValueError("Nothing to add: give markdown and/or images.")
    if len(captions) > len(images):
        raise ValueError("More captions than images.")
    captions += [""] * (len(images) - len(captions))
    pngs = [_load_image(s, image_width or 720) for s in images]  # fail early on a bad image

    p = find_page_exact(idx, page, notebook, section)
    nb = find_notebook(idx, p.notebook_id)
    sec_guid = nb.section_guids.get(p.section_id, "")
    if not sec_guid:
        raise AppControlError(f"OneNote's index has no id for section {p.section!r} yet.")
    before = _typed_text(p)
    before_mod = p.modified
    from .cache_ink import stroke_signature

    ink_before = stroke_signature(p.id, p.title)  # (Counter of strokes, blob mtime) or None
    skipped: list[str] = []
    if pngs and not allow_duplicates:
        import io

        from PIL import Image

        on_page = _images_on_page(p)
        keep = []
        for (png, size), cap, src in zip(pngs, captions, images):
            if _pixel_key(Image.open(io.BytesIO(png))) in on_page:
                skipped.append(cap or (src if len(src) < 200 else "an image"))
            else:
                keep.append(((png, size), cap))
        pngs = [k[0] for k in keep]
        captions = [k[1] for k in keep]
        if not pngs and not markdown.strip():
            return {"appended_to": f"{p.notebook} › {p.section} › {p.title}", "text": False,
                    "images": 0, "skipped_already_on_page": skipped,
                    "note": "Every image is already on this page; nothing was added. Pass "
                            "allow_duplicates=true to add another copy."}
    _dismiss_dialog()
    ensure_running()
    _open_link(_link(nb, p.section, sec_guid, p))
    on_page = lambda s: (_norm(s.notebook) == _norm(nb.title) and _norm(s.section) == _norm(p.section)  # noqa: E731
                         and (_norm(s.page) == _norm(p.title)
                              or (not p.title and (s.page or "") in ("", "Untitled Page"))))
    _wait(on_page, what=f"{nb.title} › {p.section} › {p.title} to open")

    started = time.time()
    added_images = 0
    placement: dict | None = None
    with _Focus(), _Clipboard() as clip:
        prev_tool = "" if dry_run else _ax(_TEXT_MODE, "Text Mode")
        try:
            _guard["check"] = on_page
            if not on_page(state()):
                raise AppControlError("OneNote moved away from the page; nothing was written.")

            def paste(types: dict[str, bytes]) -> None:
                clip.put_data(types)
                time.sleep(0.15)
                _typing("paste")
                time.sleep(0.6)
                msg = _dismiss_dialog()
                if msg:
                    raise AppControlError(f"OneNote refused the paste: {msg}")

            def paste_image(types: dict[str, bytes]) -> None:
                nonlocal added_images
                n0 = len(_new_image_blobs(started))
                paste(types)
                for _ in range(20):
                    if len(_new_image_blobs(started)) > n0:
                        added_images += 1
                        break
                    time.sleep(0.25)

            if layout == "grid":
                placement = _append_grid(p, on_page, markdown, pngs, captions, image_width,
                                         space_below_squares, gap_squares, paste, paste_image,
                                         dry_run)
            else:
                x, y = _ax(_BOTTOM_SPOT).split(",")
                if not on_page(state()):
                    raise AppControlError("OneNote moved away from the page; nothing was written.")
                _click_in_onenote(x, y)
                time.sleep(0.4)
                first = True

                def newline() -> None:
                    nonlocal first
                    if not first:
                        _typing("return")
                        time.sleep(0.2)
                    first = False

                if markdown.strip():
                    newline()
                    paste({"public.utf8-plain-text": markdown.encode(),
                           "public.html": markdown_to_html(markdown).encode()})
                for (png, _size), cap in zip(pngs, captions):
                    if cap.strip():
                        newline()
                        paste({"public.utf8-plain-text": cap.encode(),
                               "public.html": markdown_to_html(f"**{cap.strip()}**").encode()})
                    newline()
                    paste_image({"public.png": png})
        finally:
            _guard.clear()
            if prev_tool and prev_tool != "Text Mode":
                try:
                    _ax(_TEXT_MODE, prev_tool)
                except AppControlError:
                    pass

    if dry_run:
        return {"dry_run": True, "page": f"{nb.title} › {p.section} › {p.title}",
                "skipped_already_on_page": skipped, "placement": placement,
                "note": "Nothing was written. Heights of new items are estimates; a real append "
                        "measures each one after pasting it."}
    out: dict = {"appended_to": f"{nb.title} › {p.section} › {p.title}",
                 "text": bool(markdown.strip()), "images": len(pngs)}
    if skipped:
        out["skipped_already_on_page"] = skipped
    if images:
        out["images_confirmed_saved"] = added_images
    if verify_timeout:
        end = time.monotonic() + verify_timeout
        cap_words = [w.lower() for w in re.findall(r"[A-Za-z0-9]{4,}", markdown + " " + " ".join(captions))][:4]
        now = None
        seen_text = not cap_words
        while time.monotonic() < end:
            time.sleep(4)
            now = idx.get_page(p.id)
            if now.modified == before_mod:
                continue
            text = " ".join(_typed_text(now).elements()).lower()
            if all(w in text for w in cap_words):
                seen_text = True
                break
        if now is None or now.modified == before_mod:
            out["verified"] = False
            out["note"] = "OneNote hasn't re-indexed the page yet; check it in a minute."
        else:
            lost = before - _typed_text(now)
            out["existing_text_unchanged"] = not lost
            out["new_text_indexed"] = seen_text
            out["verified"] = not lost and seen_text
            if lost:
                out["warning"] = ("Some text that was already on the page changed: "
                                  + "; ".join(list(lost)[:5]) + ". Check the page (Edit › Undo in OneNote).")
    _check_ink(out, p, ink_before, started, verify_timeout or 30)
    if placement:
        from .layout import snap

        got = _placed_at(p, [tuple(d["target_in"]) for d in placement["placed"]],
                         min(60.0, verify_timeout or 30))
        g, oy = placement["grid_in"], placement["grid_origin_y_in"]
        for d, xy in zip(placement["placed"], got):
            if xy is None:
                d["actual_in"] = None
                continue
            d["actual_in"] = [round(xy[0], 4), round(xy[1], 4)]
            d["on_grid"] = abs(xy[0] - snap(xy[0], g)) < 0.02 and abs(xy[1] - snap(xy[1], g, origin=oy)) < 0.02
        if any(d.get("actual_in") is None for d in placement["placed"]):
            placement.setdefault("notes", []).append(
                "OneNote hasn't saved some new boxes yet, so their position couldn't be read back.")
        out["placement"] = placement
    return out


def sync_and_wait(page: Page, timeout: float = 15.0) -> dict:
    """Ask OneNote for Mac to sync every notebook (File › Sync All Notebooks: no typing, no focus
    change) and wait briefly for this page's ink to be re-saved. Work written on another device
    (iPad, phone, web) only reaches this Mac's cache when OneNote syncs that notebook, which in
    the background can take minutes."""
    from .cache_ink import find_page_blob

    found = find_page_blob(page.id, page.title)
    before = found[0].stat().st_mtime if found else 0.0
    try:
        if subprocess.run(["pgrep", "-x", APP], capture_output=True).returncode != 0:
            return {"synced": False, "reason": "OneNote for Mac isn't running."}
        _menu("File", "Sync All Notebooks")
    except AppControlError as e:
        return {"synced": False, "reason": str(e)}
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        time.sleep(1.5)
        found = find_page_blob(page.id, page.title)
        if found and found[0].stat().st_mtime > before:
            time.sleep(1.0)  # let the write finish
            return {"synced": True, "page_updated": True}
    return {"synced": True, "page_updated": False}
