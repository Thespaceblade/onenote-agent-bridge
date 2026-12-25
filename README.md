<picture>
  <source media="(prefers-reduced-motion: reduce)" srcset=".github/images/cover.jpg">
  <source type="image/avif" srcset=".github/images/cover.avif">
  <img src=".github/images/cover.webp" width="100%" alt="OneNote Agent Bridge: lets AI agents read your handwritten notes">
</picture>

<p align="center">Let AI agents read your OneNote for Mac, handwriting included.</p>

Let AI agents (Claude Code, Claude Desktop, Codex, Cursor and others) **read your OneNote notebooks on a Mac**, including **handwritten notes and math**, **add new pages and sections**, and **add text and images to the end of existing pages**. There are no screenshots, no computer use and no cloud sign-in, so it works with school and work accounts that block third-party apps.

It's **local**. Reading uses two things OneNote for Mac already keeps on disk: its search index (for text) and its page cache (for the actual pen strokes and pasted images). Writing drives the OneNote for Mac app itself through macOS Accessibility, so new pages save and sync exactly like ones you make by hand. It never writes to OneNote's files and never sends your notes anywhere. Your notes only leave the Mac when an agent you're using reads a page into its own conversation.

## How it works

### Text: the search index

OneNote for Mac keeps a SQLite full-text search index for every open notebook:

```
~/Library/Containers/com.microsoft.onenote.mac/Data/Library/Application Support/
  Microsoft User Data/OneNote/15.0/FullTextSearchIndex/{notebook-id}.db
```

That index holds:

| What | How it shows up |
|---|---|
| Notebooks, sections, pages, last-edit times | `Entities` table |
| Typed text | plain paragraphs |
| **Handwriting** | OneNote's own handwriting recognition, one word per row in reading order, with alternate readings. The bridge uses the best guess (search also matches the alternates). |
| Pasted images or screenshots | OneNote's OCR text, shown as `[image text]` blocks |
| Attached files | `[attachment: name.pdf]` |

The bridge **byte-copies** each index into a private temp folder and queries the copy, so it never takes a lock on a file OneNote is writing. It reloads a notebook automatically whenever its index changes.

### Real handwriting: the page cache (`view_page`)

Handwriting recognition turns math into fragments like "min2x; st". To check handwritten work, an agent needs to see the strokes themselves. OneNote's working copy of each page lives in `.../OneNote/15.0/cache/*.bin`. Most of those blobs are pasted images. The rest hold OneNote objects in the MS-ONESTORE property-set encoding, where every pen stroke is an object whose first property is `InkPath` (`0x1C00340B`):

- `InkPath` is a list of LEB128 varints, zig-zag signed: first `2·N`, then `N` values.
- Those values are split into equal-length channels (X, Y, pressure), each one an absolute start value followed by deltas.
- X and Y are **absolute page coordinates in HIMETRIC** (1/100 mm).

The bridge finds the newest cache blob that contains the page's GUID. Blobs are searched with `mmap`, so they aren't loaded into memory, and results are memoized per file (the same GUID the search index uses), decodes every stroke and draws it to PNG with Pillow. It runs entirely on-device and updates within seconds of OneNote syncing the page. This format was reverse-engineered on 2026-12-05 (OneNote for Mac 16.x) and checked visually against real pages.

Long pages are split into images of at most 1,400 px. Only the stretches of the page that have ink are drawn: empty space between them is collapsed and marked with a dashed line. Wide pages are scaled to 2,000 px. `view_page` returns the first 6 parts, and `part=N` gets the rest.

### Performance

Measured on 2026-12-05 across 208 real pages (174 with ink):
- `view_page` takes a median of **0.16 s**, p90 0.3 s, and about 2 s for the largest page (8,300 strokes, 420,000 points). The first call after a cold boot can take a few seconds.
- Peak memory is **about 165 MB**, even when rendering every page in one process.
- Text tools (`search`, `skim`, `read_page`) take under 0.1 s.
- Loading the index takes about 0.1 s and 30 MB.

### Pasted images (`view_images`)

Screenshots, slides, photos and PDF printouts pasted into a page are stored as ordinary image files in the same cache. The bridge links them to pages like this:
- The cache's index file (`cache/00000001.bin`) has records of `[16-byte id][ff ff ff ff][SHA-1 of the image]`.
- A page's blob refers to each image as `[16-byte id][extension in UTF-16, e.g. ".png"]`.

So the path is page, then image id, then hash, then image file. 64×64 attachment icons are skipped. Images are returned in page order, downscaled to 1,400 px and compressed (PNG for compact screenshots, otherwise JPEG), at about 20–160 KB each. `read_page` still has OneNote's OCR text of each image for searching.

### Writing: pages and sections through the app (`create_page`, `create_section`)

There's no write API that a locked-down organisation account allows, and OneNote for Mac has no AppleScript dictionary. It does have `onenote:` links that open a section by its GUID, and a complete Accessibility tree (the File menu, the section and page lists, and the notebook name in the window title). So a write goes like this:

1. Open the target section with an `onenote:` link. The notebook's URL is read from OneNote's cache next to the notebook's GUID.
2. Check through Accessibility that OneNote really shows that notebook and section.
3. Bring OneNote to the front, choose **File › New Page**, and wait until the new, untitled page is selected.
4. Click the new page's title spot, type the title, and check the page list shows exactly that title.
5. Press Return and paste the body: Markdown is converted to HTML, so headings, lists, bold and code keep their formatting. Success is confirmed by OneNote's Edit menu changing to "Undo Paste".
6. Put your clipboard back and return focus to the app you were in.

Guard rails (some learned the hard way while building this):
- It only ever types into a page or section name that the same call has just created.
- It never uses select-all, Home/End or Shift-selection: in OneNote these can run past a title into the rest of a page.
- It never edits, moves or deletes existing pages, and there are no tools for that.
- Before every keystroke it checks that OneNote is still in front and still showing the new page. If another app took focus, it brings OneNote back and retries a few times, and otherwise stops without typing.
- If OneNote shows an error (such as "couldn't paste"), the dialog is read, dismissed and reported.

### Adding to an existing page (`append_to_page`)

Text (Markdown) and images (file paths or base64, each with an optional bold caption) go **at the end of the page, below everything already there**, so handwriting and other content aren't touched:

1. Find the page by its id or **exact** title. Writes never use fuzzy matching; a near-miss once picked the wrong page during testing.
2. Open it with an `onenote:` link and check through Accessibility that it's the page shown.
3. Switch the Draw tab to **Text Mode**, so a click can't leave an ink dot. The tool you had (Pen, Highlighter…) is restored afterwards.
4. Work out where things go (the default, `layout="grid"`):
   - **Grid size.** Read the page's paper style from the View tab's Paper Style menu through Accessibility. OneNote for Mac doesn't store the paper style in its cache, and leaves the grid out of Save As PDF and thumbnails. So the sizes were measured from the user's own pages: handwritten stroke bottoms repeat at the grid spacing and sit about 0.016 inch below a line. **Small Grid** is 1/6 inch (12 pt), with lines at multiples of 1/6 inch from the top of the page (5 pages). **Medium Grid** is 0.39375 inch (1 cm), with lines about 0.145 inch below each multiple (4 pages, ±0.01). On a page with enough handwriting, the line position is refined from that page's own strokes. Other styles (Large, Very Large, ruled) are estimated from the handwriting if there's enough of it, and the result says so (`grid_from`).
   - **Bottom of the page.** OneNote lets you scroll exactly 405 pt past the lowest thing on a page (text, images and ink alike), whatever the window size, and never less than one 11-inch page. So the Accessibility scroll range gives the page's real bottom. On Final Exam Practice it matched the lowest image's bottom to 0.01 inch. For pages shorter than 11 inches, the bottom comes from the cache: pen strokes, pictures and text boxes, read from OneNote's own layout properties (half-inch units).
   - **Where to put each item.** The left edge is the page's first image's left edge, or else the title's, snapped to the grid. OneNote won't start a text box left of the page's 0.5-inch margin, so the edge is never further left than the first grid line at or after 0.5 inch. Every item goes 2 squares (`gap_squares`) under the last thing on the page: your writing, text, or the image added just before it. Under an image it needs at least 0.6 inch, because a click closer than that lands in the image's own box. No room is left for work unless you ask: `space_below_squares` leaves that many blank squares under each image added (up to about 3.9 inches, as far as OneNote scrolls past the last item). Every image in one call has the same width: `image_width`, else the width of the page's first image, else 5 inches, rounded to whole squares.
   - **`dry_run=true`** returns this plan without writing anything.
5. Place each item in its own box. One page inch is 96 points on screen at 100% zoom. The page's (0, 0) is the Accessibility position of OneNote's "Current page" area, which follows scrolling exactly. So the tool scrolls the target into the lower part of the window (clear of menu-bar overlays such as NotchNook) and makes a real click there. A paste lands 7 pt above the click, so the click is moved down to make up for it. OneNote stores positions in whole screen points (1/96 inch), so on Medium Grid, whose lines don't fall on whole points, a box can be up to half a point (0.005 inch) off a line. Images are pasted as HTML `<img width=…>`. This is the only way found to set the width exactly: a plain PNG paste ignores DPI and is shown at 96 px per inch, capped at 5 inches. Every pixel is kept.
6. Read each new box's position back from OneNote's saved copy of the page and report it (`placement`: target, actual, `on_grid`). In testing, every box landed exactly on its target.

   `layout="flow"` keeps the old behaviour: scroll to the bottom, click in the blank margin below the last item, and paste everything into one box. Clicking needs a real mouse click (System Events' `click at` doesn't reach OneNote's page canvas). The pointer is put back, and the click only happens if the topmost window at that point is OneNote's.
7. Images whose pixels already match an image on the page are skipped, unless `allow_duplicates` is set. This was added after a problem image got added a second time to a page where it had already been dragged in by hand.
8. Once OneNote re-indexes the page, check that its existing typed text is unchanged. Once OneNote re-saves the page's ink, check that every pen stroke that was there is still there, point for point. Report both.

New pastes live in `cache/tmp` until OneNote uploads them. The cache readers look there too, so `view_images` and `view_page` show fresh content right away.

While a write runs, OneNote is in front for a few seconds. **Don't type during that time**, or your keystrokes can end up in the new page's title (the title check catches this and retypes it once). The app running the agent (Claude, Terminal, Codex…) needs **Accessibility** permission in System Settings › Privacy & Security › Accessibility. Set `ONENOTE_BRIDGE_READ_ONLY=1` in the server's environment to hide the write tools.

### Finding unlabeled work

- **`skim`** previews many pages in one call: what each page starts with (often a pasted problem), its first handwriting, the number of handwritten words, images and attachments.
- **`read_page`** splits a page into **blocks** that pair each prompt (typed text, pasted-image OCR) with the handwriting under it.
- **`search`** is typo-tolerant. It matches OneNote's alternate readings and near-misses, such as "bijective" for "objective".
- Time filters such as `today`, `yesterday`, `3h`, `2d`, `1w` or ISO dates work on `recent_pages`, `skim`, `search` and `list_pages`. `recent_pages(handwritten_only=true)` finds written work.

### Freshness

Measured on 2026-12-05: while you write (on this Mac or on another device such as an iPad), an edit reaches the index **about 15–20 seconds** after it syncs, **as long as OneNote for Mac is running**. It can sit hidden in the background. If OneNote isn't running, agents see the notes as they were the last time it was open. The `index_status` tool tells agents which case they're in.

Handwriting is the exception: OneNote's index can take many minutes to recognise new ink, or never does. Ink you write on this Mac reaches OneNote's cache (`cache/tmp`, until it uploads) within about a minute. So `view_page` reads the cache directly, and `recent_pages` and `skim` also look at the cache. A page with fresh ink counts as handwritten, is dated by when its ink was saved, and is flagged `handwriting_not_yet_recognised`. `read_page` adds a note when the cache has strokes the index hasn't recognised yet.

### Limits

- **Grid sizes are measured for Small and Medium Grid only.** Large, Very Large and the ruled styles fall back to estimating from handwriting, or to 1/6-inch steps on pages with little writing. Vertical grid lines are assumed to start at the page's left edge; handwriting can't show that. Placement is exact at any zoom (tested at 150%). At zooms other than 100%, the page bottom is estimated on the safe side.
- Only notebooks that are **open in OneNote for Mac** are available. To make one visible to agents, open it (File › Open).
- In *text* form, handwriting is words only: math, diagrams and layout are lost. Use `view_page` to see the real strokes.
- `view_page` draws **ink only**, in black. Typed text and pasted images aren't drawn on it; `read_page` has those. Pen colors and highlighters aren't reproduced.
- **Erased strokes can still appear.** OneNote's cached copy of a page keeps old strokes until OneNote compacts the file, and `view_page` draws every stroke in it. Seen 2026-12-05: an erased line drawn under the text written over it.
- Work written on another device (iPad, phone) shows up only after OneNote for Mac syncs that notebook. `view_page` asks OneNote to sync first (`sync=false` skips this).
- `view_page` needs the page to be in OneNote for Mac's cache, which means a notebook that's open in OneNote for Mac and has synced.
- There's no table structure: tables pasted as images come through as an OCR list.
- Page order within a section isn't stored in the index, so pages are listed newest-edit first.
- Writing only adds: new pages (at the end of a section), new sections (next to the first section), and text/images at the end of an existing page. It can't edit or delete existing content, insert in the middle of a page (e.g. after a heading), or add subpages. New sections show up for `create_page` once OneNote has indexed them, usually within a minute.
- Microsoft could change these undocumented formats, or the app's menus and layout, in a future OneNote update.

## Install

You need macOS, OneNote for Mac and [uv](https://docs.astral.sh/uv/).

```bash
git clone <this repo> ~/Personal\ Code\ Projects/onenote-agent-bridge
cd ~/Personal\ Code\ Projects/onenote-agent-bridge
uv sync
uv run onenote status        # should list your notebooks
```

The first time an agent app launches the server, macOS may ask whether it can **access data from other apps**. Allow it, or the server can't read OneNote's index. If reading fails, give the agent app **Full Disk Access** in System Settings › Privacy & Security.

## Use with agents

All of these run the server locally over stdio. Replace the path if you cloned it somewhere else.

**Claude Code**
```bash
claude mcp add --scope user onenote -- ~/.local/bin/uv run --directory "$HOME/Personal Code Projects/onenote-agent-bridge" onenote-mcp
```

**Claude Desktop**: add this to `~/Library/Application Support/Claude/claude_desktop_config.json` under `mcpServers`, then restart Claude:
```json
"onenote": {
  "command": "/Users/YOU/.local/bin/uv",
  "args": ["run", "--directory", "/Users/YOU/Personal Code Projects/onenote-agent-bridge", "onenote-mcp"]
}
```

**Codex (CLI and app)**: add this to `~/.codex/config.toml`:
```toml
[mcp_servers.onenote]
command = "/Users/YOU/.local/bin/uv"
args = ["run", "--directory", "/Users/YOU/Personal Code Projects/onenote-agent-bridge", "onenote-mcp"]
```

**Cursor**: add the same `command`/`args` under `mcpServers.onenote` in `~/.cursor/mcp.json`.

**ChatGPT (chat app)**: ChatGPT's connectors only reach servers on the public internet. Using one would mean tunnelling your notes out of your Mac, so this project doesn't support it. Use Codex for an OpenAI agent, or paste the output of `onenote read …` into ChatGPT yourself.

**Any agent with a shell**: use the CLI directly.

## Tools (MCP) and CLI

| MCP tool | CLI | What it does |
|---|---|---|
| `list_notebooks` | `onenote notebooks` | open notebooks with their sections |
| `list_pages(notebook?, section?)` | `onenote pages -n "Biology" -s "Unit 2"` | pages, newest first |
| `recent_pages(limit, since?, handwritten_only?)` | `onenote recent --handwritten --since today` | what you edited most recently, with previews |
| `skim(notebook?, section?, since?, until?)` | `onenote skim -n "Biology" --since 1w` | preview many pages at once |
| `read_page(page, notebook?, format)` | `onenote read "Lecture 5"` | page as Markdown, split into prompt/handwriting blocks |
| `view_page(page, notebook?, part?)` | `onenote view "Lecture 5" -o out/` | **real handwriting rendered to PNG** |
| `view_images(page, notebook?, start?, limit?)` | `onenote images "Lecture 5" -o out/` | **the actual images pasted on the page** |
| `search(query, notebook?, since?, fuzzy?)` | `onenote search "cell membrane"` | titles, typed text, handwriting, image OCR (typo-tolerant) |
| `open_page(page, notebook?)` | `onenote open "Lecture 5"` | show the page in the OneNote app |
| `create_page(notebook, section, title, body?, body_format?)` | `onenote new-page "Biology" "Unit 2" "Summary" -b "- point"` | **add a new page** (Markdown or plain text body; `--body-file`, `-b -` for stdin) |
| `append_to_page(page, notebook?, section?, markdown?, images?, captions?, layout?, space_below_squares?, dry_run?)` | `onenote append "Final Exam Practice" -n "Stor 415" -i p1.png -c "Problem 1" --dry-run` | **add text/images at the end of an existing page, placed on its grid** |
| `create_section(notebook, name)` | `onenote new-section "Biology" "Unit 3"` | **add a new section** |
| `index_status` | `onenote status` | whether OneNote is running, and index age per notebook |

`page` can be the page id from any listing, or a title (matched exactly, then as a substring, then fuzzily; the most recently edited match wins). Add `--json` to CLI commands for machine-readable output.

## Privacy

- Nothing is uploaded and there are no network calls. It doesn't use a Microsoft login or the Graph API.
- It never writes to OneNote's container. Only temporary copies of the index are opened, and cache blobs are only read. New pages and sections are made by the OneNote app itself, which syncs them to your account as usual.
- During a write, the clipboard is saved to a private temporary file (mode 600) and restored afterwards; the file is then deleted.
- `.gitignore` excludes `*.db` and `demo-output*` so note content can't be committed by accident.

## Development

```bash
uv run python tests/smoke_mcp.py   # starts the server over stdio and calls recent_pages and view_page (needs your own notes)
```
