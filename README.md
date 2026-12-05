# OneNote Agent Bridge

Let AI agents (Claude Code, Claude Desktop, Codex, Cursor and others) **read your OneNote notebooks on a Mac**, including **handwritten notes**. There are no screenshots, no computer use and no cloud sign-in.

It's **read-only** and **local**: it reads the search index that OneNote for Mac already keeps on disk, and it never writes to OneNote's files or sends your notes anywhere. Your notes only leave the Mac when an agent you're using reads a page into its own conversation.

## How it works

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

### Freshness

Measured on 2026-12-05: while you write (on this Mac or on another device such as an iPad), an edit reaches the index **about 15–20 seconds** after it syncs, **as long as OneNote for Mac is running**. It can sit hidden in the background. If OneNote isn't running, agents see the notes as they were the last time it was open. The `index_status` tool tells agents which case they're in.

### Limits

- Only notebooks that are **open in OneNote for Mac** are available. To make one visible to agents, open it (File › Open).
- Handwriting comes through as words only. **Math notation, diagrams, drawings and spatial layout aren't captured**, and recognition errors happen on messy handwriting.
- There's no table structure: tables pasted as images come through as an OCR list.
- Page order within a section isn't stored in the index, so pages are listed newest-edit first.
- Microsoft could change this undocumented index format in a future OneNote update.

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
| `recent_pages(limit)` | `onenote recent` | what you edited most recently |
| `read_page(page, notebook?, format)` | `onenote read "Lecture 5"` | page as Markdown (or `--text`) |
| `search(query, notebook?)` | `onenote search "cell membrane"` | titles, typed text, handwriting, image OCR |
| `index_status` | `onenote status` | whether OneNote is running, and index age per notebook |

`page` can be the page id from any listing, or a title (the most recently edited match wins). Add `--json` to CLI commands for machine-readable output.

## Privacy

- Nothing is uploaded and there are no network calls. It doesn't use a Microsoft login or the Graph API.
- It never writes to OneNote's container; only temporary copies of the index are opened.
- `.gitignore` excludes `*.db` and `demo-output*` so note content can't be committed by accident.

## Development

```bash
uv run python tests/smoke_mcp.py   # starts the server over stdio and calls a tool
```
