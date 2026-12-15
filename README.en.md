# ppt-review

[简体中文](./README.md) | **English**

A **strictly zero-port** local PPT visual review and AI-assisted editing suite. Render every slide inside a sidebar or a standalone native desktop window, annotate via **click-to-pin, drag-to-box, or slide-level notes**, automatically detect exact `officecli` element paths (`data-path`), save everything to a sibling `.ppt-comments.json`, and connect seamlessly to **Codex, OpenCode, Antigravity, Orca, Claude Code, Cursor**, or any MCP-compatible AI agent.

---

## Key Features

- **Strictly Zero-Port Architecture**:
  - **Orca Sidebar Plugin**: communicates exclusively over Orca's native local IPC (`orca.plugin.request` / `orca.panels.post`).
  - **Standalone Desktop Window**: powered by Windows Edge WebView2 using `SetVirtualHostNameToFolderMapping` + `stdin/stdout` NDJSON pipes.
  - **MCP Server**: pure `stdio` JSON-RPC 2.0 (zero external npm dependencies, supports both NDJSON and `Content-Length` framing).
  - **0 TCP/UDP listening ports** across the entire stack.
- **Dual Render Engines + Optional Embedded `officecli`**:
  - **`officecli` Engine (default & recommended)**: runs `officecli view <pptx> html` to render an entire deck in seconds (~1.3s for 29 slides), without launching PowerPoint or locking open files. Renders inside an isolated Shadow DOM with crisp vector scaling at 100%/150%/200% zoom, and extracts exact `officecli` element selectors (e.g. `/slide[1]/shape[@id=16]`).
  - **`PowerPoint COM` Engine (1-click switch)**: copies the deck to a temporary staging file before silent export via Windows PowerPoint COM so your open PowerPoint window is never disturbed; supports legacy `.ppt` and complex charts.
  - **Image Folder Mode**: directly review any folder of pre-rendered PNG/JPG/WebP slide images.
- **Responsive Adaptive UI**:
  - Gracefully wraps controls at narrow sidebar widths (`< 320px`) with zero clipping.
  - Automatically switches to a 2-column review studio layout (slide stage + filmstrip on the left, dedicated comments pane on the right) when stretched wide (`>= 680px`).
  - Uses `ResizeObserver` to smoothly rescale slides and thumbnails in real time as you drag the window or sidebar edge.
- **Live Two-Way File Sync**:
  - Watches both `.pptx` and `.ppt-comments.json`: when an AI edits and saves the deck, the UI highlights **Re-render**; when comments are marked `resolved`, markers turn green automatically.

---

## Project Architecture

```text
ppt-review/
├── core/                  # Shared core (reused by Orca, standalone CLI, and MCP)
│   ├── types.ts           # Shared data structures & RPC contracts
│   ├── store.ts           # Atomic .ppt-comments.json I/O, shape hit-testing, AI prompt builder
│   ├── renderer.ts        # officecli-html + PowerPoint COM + image-folder + mutex + atomic cache
│   ├── service.ts         # Host-agnostic review service & file watchers
│   └── core.test.ts       # Core unit tests
├── ui/                    # Shared adaptive frontend
│   ├── index.html
│   ├── style.css
│   ├── bridge.js          # Multi-host bridge (auto-detects Orca IPC / WebView2 / extension webview)
│   └── main.js            # Host-agnostic interaction & Shadow DOM vector rendering
├── host-win/              # Zero-port Windows native desktop host (Edge WebView2 + stdio NDJSON)
│   ├── Program.cs         # Minimal C# host source (~11 KB compiled)
│   └── build.ps1          # Compiles via built-in csc.exe & auto-locates system WebView2 DLLs
├── cli/
│   └── index.ts           # Standalone `ppt-review` CLI
├── mcp/
│   ├── server.ts          # Zero-dependency standard stdio MCP server
│   └── mcp.test.ts        # End-to-end stdio MCP protocol tests
├── orca-plugin/           # Orca sidebar plugin manifest, typings & tests
└── scripts/
    ├── setup.ps1          # One-click Windows setup (build host + install shims + sync Orca plugin)
    └── sync-orca-plugin.mjs
```

---

## Quick Start (Windows)

### Prerequisites
- **Node.js** `>= 22.6` (native `.ts` execution, no build step)
- **Edge WebView2 Runtime** (pre-installed on Windows 10/11)
- **OfficeCLI** (recommended: [officecli](https://github.com/iOfficeAI/OfficeCLI); pass `-EmbedOfficeCli` to `setup.ps1` to embed it into `vendor/officecli/`, or fall back to local PowerPoint COM)

### One-Click Setup
```powershell
git clone https://github.com/JinSunny0908/ppt-review.git
cd ppt-review

# Build the zero-port WebView2 host + install global shims to ~/.local/bin + sync Orca plugin
# Add -EmbedOfficeCli to copy your local officecli.exe into vendor/officecli/
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/setup.ps1 -EmbedOfficeCli
```

Verify installation and run tests:
```powershell
ppt-review doctor
npm test
```

### Build Single-File Apple-Style Win x86 Installer (`.exe`)
```powershell
npm run build-installer
# Outputs single-file PE32 (Win x86) installer: release/ppt-review-setup-x86.exe
```

---

## Usage

### 1. Standalone Zero-Port CLI (Works in Any Terminal / AI Platform)
```powershell
# Launch the zero-port native desktop review window
ppt-review open ./presentation.pptx

# List pending comments
ppt-review comments ./presentation.pptx

# Resolve comment IDs (pass --reopen to revert)
ppt-review resolve ./presentation.pptx c-001 c-002

# Print a ready-to-paste revision prompt for any AI
ppt-review prompt ./presentation.pptx

# Force re-render slides and refresh cache
ppt-review render ./presentation.pptx --force
```

### 2. Connect to Any MCP-Compatible AI Platform

#### Codex CLI (`~/.codex/config.toml`)
```toml
[mcp_servers.ppt-review]
command = "ppt-review-mcp"
args = []
```

#### OpenCode (`opencode.json`)
```json
{
  "mcp": {
    "ppt-review": {
      "type": "local",
      "command": ["ppt-review-mcp"],
      "enabled": true
    }
  }
}
```

#### Antigravity / Claude Code / Cursor (`mcp_config.json` / `.mcp.json`)
```json
{
  "mcpServers": {
    "ppt-review": {
      "command": "ppt-review-mcp",
      "args": []
    }
  }
}
```

#### Available MCP Tools
| Tool | Description |
| :--- | :--- |
| `ppt_review_open` | Render a deck and open the strictly zero-port desktop review window |
| `ppt_review_list_comments` | Read comments from `.ppt-comments.json` (filter by status/slide) |
| `ppt_review_resolve` | Mark one or more comment IDs as `resolved` or `open` |
| `ppt_review_add_comment` | Programmatically add a pin/box/slide comment (auto-detects hit shape) |
| `ppt_review_render` | Render/re-render slides and return titles and shape `data-path` entries |
| `ppt_review_prompt` | Build a structured revision prompt from all pending comments |
| `ppt_review_officecli_info` | Return the resolved `officecli` binary path and source (`env` / `embedded` / `system`) |

### 3. Orca Sidebar Plugin
Sync the shared core and UI into `~/.orca/plugins/ppt-review` with `npm run sync-orca`, then load and open it in Orca:
```powershell
orca plugin dev load "$env:USERPROFILE\.orca\plugins\ppt-review"
orca plugin open local.ppt-review
```

---

## Local Comments JSON Schema (`<deck>.ppt-comments.json`)

```json
{
  "schemaVersion": 1,
  "deckPath": "C:\\path\\to\\deck.pptx",
  "deckName": "deck.pptx",
  "commentsPath": "C:\\path\\to\\deck.ppt-comments.json",
  "slideCount": 12,
  "slideSize": { "width": 960, "height": 720, "aspectRatio": "4:3" },
  "summary": { "total": 1, "open": 1, "resolved": 0 },
  "comments": [
    {
      "id": "c-001",
      "slide": 2,
      "kind": "pin",
      "x": 38.5,
      "y": 14.2,
      "category": "排版",
      "text": "Increase title size to 28pt and switch color to navy blue",
      "target": {
        "shapeName": "/slide[2]/shape[@id=16]",
        "textSnippet": "Product Architecture Overview",
        "box": { "x": 4.6, "y": 4.6, "w": 91.1, "h": 8.2 }
      },
      "status": "open",
      "createdAt": "2026-12-15T08:00:00.000Z",
      "updatedAt": "2026-12-15T08:00:00.000Z"
    }
  ]
}
```

## License

MIT
