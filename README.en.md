# ppt-review

[简体中文](./README.md) | **English**

A **strictly zero-port** local PPT visual review and AI-assisted editing suite (`v0.4.0`), available in **two complementary modes**:
1. **Standalone Visual Review App / Orca Sidebar Plugin**: Render slides inside a native Windows WebView2 window or Orca sidebar with **automatic 5-version snapshot history + selective old-module restore + 1-click full rollback**, an **Apple-style Settings Center (Quick Guide, UI Theme/Density, 1-click MCP Install/Uninstall, File Locations & Data Cleanup, GitHub Update Checker)**, **separated Comments vs. Speaker Notes**, smooth wheel navigation, and Before/After curtain comparison.
2. **Microsoft PowerPoint Lightweight Companion + Minimal Ribbon Add-in (`office-addin/`)**: Built for users editing directly inside official Microsoft PowerPoint. Consists of a **~49 KB native Ribbon COM add-in** and a **~65 KB system-tray daemon** with zero external dependencies, zero macro warnings, non-locking snapshot reads, and lock-safe live upgrades—separating **Modern/Classic Comments** from **Speaker Notes** inside the exact same `.ppt-comments.json`.

Both modes share the **exact same `.ppt-comments.json` schema** and connect seamlessly to **Codex, OpenCode, Antigravity, Orca, Claude Code, Cursor**, or any MCP-compatible AI agent via the built-in `stdio` MCP server.

---

## Standalone Review App vs. PowerPoint Background Companion & Add-in

| Dimension | Standalone Review App / Orca Sidebar Plugin | PowerPoint Background Companion + Ribbon Add-in (`office-addin/`) |
| :--- | :--- | :--- |
| **Form Factor** | Dedicated local visual review studio (Windows WebView2 window / Orca sidebar / CLI) | Lightweight Windows system-tray daemon (`ppt-review-tray.exe`) + minimal Ribbon group (`PptReviewRibbonAddin.dll`) inside official Microsoft PowerPoint |
| **Requires PowerPoint Open?** | **No** (default `officecli` engine renders decks in seconds; optional PowerPoint COM fallback) | **Works alongside official PowerPoint** (syncs automatically as you write native comments and speaker notes) |
| **Annotation Sources** | Interactive canvas **click-to-pin, drag-to-box, and slide-level notes** with automatic shape hit-testing | Extracts official PowerPoint **Modern Comments (coordinates + anchored shape + thread replies)**, **Classic Comments**, and **Speaker Notes** |
| **Signature Capabilities** | Wheel slide flipping, filmstrip wheel/drag scrolling, silent auto-refresh, **Before/After curtain comparison** | **Zero disruption to native Office workflow**, 1-click Ribbon buttons (`Extract` / `Copy for AI` / `Tray Companion`), auto-sync on `Ctrl+S`, safe hot-reload returning to your current slide |
| **Footprint & Overhead** | Uses Node.js 22+ and system WebView2 (~120–200 MB while window is open) | Pure built-in `.NET Framework 4.8` (zero runtime downloads): **~65 KB tray EXE + ~49 KB Ribbon DLL**, ~20–30 MB resident RAM, **0% idle CPU** |
| **File Locking & AI Edits** | `officecli` never locks `.pptx`, so AI can edit directly on disk while the viewer silently refreshes | Reads open decks cleanly via detached `SaveCopyAs` snapshots (never interrupts editing); tray offers safe hot-reload after AI edits |
| **Data Interop** | Writes & watches sibling `<deck>.ppt-comments.json` (preserves manual pins/boxes) | Non-destructively merges into the **same** `<deck>.ppt-comments.json` (preserves manual pins/boxes; reconciles PowerPoint items by `externalId`) |
| **Best For** | **AI batch-revision loop**: draw boxes, inspect Before/After diffs without opening PowerPoint | **Native PowerPoint authoring**: stay inside Microsoft PowerPoint during meetings/edits, leave native comments/notes, and send them to AI in 1 click |

> Both modes can be used **together**: comments and notes authored in official PowerPoint sync automatically alongside manual visual pins/boxes from the standalone app—both sharing a single `.ppt-comments.json` and `ppt-review-mcp`.

---

## What's New in v0.4.0

### 5-Version Persistent History & Selective Old-Module Restore
- **Up to 5 Saved Old Versions**: Automatically captures SHA-1 deduplicated `.pptx` backups and rendered slide caches to `%LOCALAPPDATA%\ppt-review\history\` whenever a deck changes (retaining current + up to 5 old versions, auto-pruning older ones). Persists across app restarts!
- **Select & Keep Deleted Modules from Old Versions**: Switch into **Selective Restore (`圈选恢复`)** mode on any of the 5 saved old versions, hover over old deleted shapes, click or drag-box the exact module you want back, and save a structured `[恢复]` instruction embedding the exact backup `.pptx` file path, slide index, and original shape name so AI can restore it verbatim—plus a 1-click **Restore Whole Slide** option.
- **Safe Full-Deck Rollback**: 1-click rollback to any saved old version (automatically snapshots the current deck first so work is never lost).
- **New MCP Tool**: `ppt_review_list_snapshots` exposes backup `.pptx` paths directly to AI agents.

### Apple-Style Settings Center (`⚙ 设置`)
- **Quick Guide**: 4-step workflow guide & complete keyboard shortcuts reference.
- **UI & Preferences**: Instant persisted Theme (`System / Dark / Light`), Density (`Standard / Compact`), default render engine, default AI copy scope, auto-refresh, and resolved-comment visibility.
- **1-Click MCP & Plugin Manager**: Live status detection + 1-click Install / Sync / Uninstall for global CLI/MCP shims, Codex CLI, Antigravity, OpenCode, Claude Code, Orca Sidebar Plugin, and the Microsoft PowerPoint Ribbon Add-in, plus a copyable generic MCP JSON snippet.
- **File Locations & Data Management**: Direct **Open Folder / Copy** links for every local directory (App, History Snapshots, Render Cache, `state.json`, Office Add-in, Orca Plugin, embedded `officecli`, current `.ppt-comments.json`), live disk usage breakdown, and 1-click cleanup for caches, recent decks, and per-deck or all history snapshots.
- **About, Author & Update Check**: Version badge, MIT license, author (`JinSunny0908`), GitHub repo open/copy links, runtime info, and live GitHub Releases **Check for Updates**.

### Instant Startup & Streamlined Toolbar
- Double-clicking the desktop app now lands instantly on the start screen (no forced auto-reopen blocking on a modified previous deck; recent decks stay 1 click away, and you can switch decks even mid-load). Removed the redundant `路径` button and moved a prominent blue **`打开 PPT`** button into its place.

### Clean Separation of Review Comments vs. Speaker Notes (v0.3.1)
- **Decoupled Schema**: `.ppt-comments.json` stores **Review Comments (`comments[]`, IDs `c-NNN`)** and **Speaker Notes (`notes[]`, IDs `n-NNN`)** in separate arrays with independent counters (`summary` and `notesSummary`). Legacy `source: "powerpoint-note"` entries inside `comments[]` are automatically migrated into `notes[]` on read.
- **Comments-Only AI Prompts by Default**: Across the desktop app, PowerPoint Ribbon, system tray, CLI, and MCP server, prompt generation defaults to `scope = "comments"` and explicitly instructs the AI not to alter existing slide speaker notes.
- **Flexible Scope Controls Everywhere**:
  - **Standalone App / Orca Sidebar**: Right pane features 3 tabs (**Slide | Comments | Notes**), toolbar adds an AI scope selector (**Comments Only [default] / Current Slide / Notes Only / Comments + Notes**), plus 4 one-click quick-phrase chips in the comment composer.
  - **Microsoft PowerPoint Ribbon**: Upgraded to a native Office **`splitButton`**—clicking the primary button copies **Comments only**, while the dropdown offers **Notes only** or **Comments + Notes**.
  - **System Tray & CLI**: Tray context menu splits into 3 copy modes; CLI adds `--scope comments|notes|all` and `--slide <n>`.
- **Full-Codebase Audit Fixes**:
  - Synced Windows native titlebar dark/light chrome with system `AppsUseLightTheme` via `DWMWA_USE_IMMERSIVE_DARK_MODE`.
  - Eliminated rapid-wheel slide-navigation race condition in `ui/main.js`.
  - Unescaped HTML sequences (`\u0026`/`\u003c`) and added defensive key lookups + 3-retry COM `SaveCopyAs` backoff in `PptNotesExtractor.cs`.
  - Upgraded `office-addin/install.ps1` to versioned lock-safe DLL deployment so upgrades succeed cleanly even while PowerPoint is open.

### Standalone App & Orca Sidebar
- **Strictly Zero-Port**: Orca IPC, WebView2 `SetVirtualHostNameToFolderMapping` + `stdin/stdout` NDJSON, and pure `stdio` MCP—zero listening TCP/UDP ports anywhere.
- **Smooth Navigation & Filmstrip Scrolling**:
  - **Smart Canvas Wheel**: In `Fit` zoom, scroll wheel flips slides cleanly (debounced for both notched mice and precision touchpads); `Ctrl + Wheel` steps zoom; `Alt + Wheel` flips slides even when zoomed in.
  - **Filmstrip Wheel & Drag**: Vertical mouse wheel automatically scrolls the horizontal thumbnail strip; press-and-drag scrolls smoothly without accidental slide jumps.
  - **Keyboard & Jump-to-Page**: Supports `← / → / ↑ / ↓ / PageUp / PageDown / Home / End`, click `5 / 35` to type a slide number directly, plus background prefetching of adjacent slides (`±2`).
- **Silent Auto-Refresh & Before/After Diff**:
  - **Auto-Refresh Toggle** (enabled by default): Detects `.pptx` updates and refreshes silently without flashing a full-screen spinner (defers automatically while you are typing a comment).
  - **Before / After Curtain Compare**: Automatically snapshots the previous render before refreshing; toggle **Compare** to drag a split curtain across the slide, or **hold `Space`** at any time to peek at the previous version.
- **Fixed Missing `S/s` Characters in PowerPoint COM Shape Extraction**: Fixed a regex escaping bug (`'\s+'` vs `'\\s+'`) in the embedded PowerShell script that previously stripped `S`/`s` characters from extracted shape snippets (e.g., `USB` → `U B`, `Poseidon` → `Po eidon`), and bumped cache schema to v3 so old caches refresh cleanly.

### Official Microsoft PowerPoint Companion & Minimal Ribbon Add-in
- **Minimal Native Ribbon Group (`AI 审阅`)**: Zero-admin `HKCU` COM registration, zero VSTO runtime, zero VBA macro prompts. Adds compact controls to PowerPoint's **Home (`TabHome`)** and **Review (`TabReview`)** tabs:
  - **Extract Comments**: Captures a detached snapshot (even for unsaved edits), extracts Modern Comments, Classic Comments, and Speaker Notes with exact coordinates and hit shapes, and refreshes `comments[]` and `notes[]` separately in ~40–100 ms.
  - **Copy for AI (Split Button)**: Primary click copies **Comments only** (preserving speaker notes); dropdown lets you choose **Notes only** or **Comments + Notes**.
  - **Tray Companion**: Launches the lightweight 65 KB system-tray daemon.
- **Lightweight System-Tray Daemon (`ppt-review-tray.exe`)**:
  - Auto-detects the active `.pptx` in PowerPoint and uses kernel `FileSystemWatcher` to refresh `.ppt-comments.json` whenever you hit `Ctrl+S`.
  - Includes toggle for Speaker Notes extraction, double-click to copy Comments-only AI prompt, safe hot-reload (reopens AI-edited PPT and jumps back to your slide), and fast zero-UI CLI flags (`--extract <file.pptx>` / `--copy-ai <file.pptx> [--scope comments|notes|all]`).

---

## Project Architecture

```text
ppt-review/
├── core/                      # Shared core (reused by Orca, standalone CLI, and MCP)
│   ├── types.ts               # Shared data structures & RPC contracts (incl. Office source fields)
│   ├── store.ts               # Atomic .ppt-comments.json I/O, shape hit-testing, AI prompt builder
│   ├── renderer.ts            # officecli-html + PowerPoint COM + image-folder + mutex + atomic cache
│   ├── service.ts             # Host-agnostic review service & file watchers
│   └── core.test.ts           # Core & regression unit tests
├── ui/                        # Shared adaptive frontend (Apple style + wheel nav + auto-refresh + diff)
│   ├── index.html
│   ├── style.css
│   ├── bridge.js              # Multi-host bridge (Orca IPC / WebView2 / extension webview)
│   └── main.js                # Host-agnostic interaction, Shadow DOM rendering, compare curtain & prefetch
├── host-win/                  # Zero-port Windows native desktop host (Edge WebView2 + stdio NDJSON)
│   ├── Program.cs
│   └── build.ps1
├── office-addin/              # Official Microsoft PowerPoint Companion & Minimal Ribbon Add-in
│   ├── PptNotesExtractor.cs   # Shared zero-dependency OOXML comments/notes extractor
│   ├── PptReviewTray.cs       # Lightweight tray daemon & CLI extractor (~60 KB)
│   ├── PptReviewRibbonAddin.cs# Native PowerPoint COM Ribbon add-in (~43 KB, zero-admin HKCU)
│   ├── build.ps1              # Auto-detects installed Office bitness (x64/x86) and compiles
│   ├── install.ps1            # One-command build & per-user PowerPoint Ribbon registration
│   └── uninstall.ps1          # Clean uninstall & HKCU registry removal
├── installer-win/             # Apple-style single-file Win x86 WebView2 installer source
├── cli/
│   └── index.ts               # Standalone `ppt-review` CLI
├── mcp/
│   ├── server.ts              # Zero-dependency standard stdio MCP server
│   └── mcp.test.ts            # End-to-end stdio MCP protocol tests
├── orca-plugin/               # Orca sidebar plugin manifest, typings & tests
└── scripts/
    ├── setup.ps1              # One-click Windows setup (-EmbedOfficeCli / -InstallOfficeAddin)
    └── sync-orca-plugin.mjs
```

---

## Quick Start (Windows)

### 1. Install Standalone App + CLI + MCP + Orca Plugin
Prerequisites: **Node.js `>= 22.6`**, Windows 10/11 (Edge WebView2 pre-installed), and optionally [officecli](https://github.com/iOfficeAI/OfficeCLI).

```powershell
git clone https://github.com/JinSunny0908/ppt-review.git
cd ppt-review

# Build zero-port WebView2 host + install global shims + sync Orca plugin
# Add -EmbedOfficeCli to bundle local officecli.exe; add -InstallOfficeAddin to install the PowerPoint Ribbon add-in
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/setup.ps1 -EmbedOfficeCli -InstallOfficeAddin
```

Verify installation and run tests:
```powershell
ppt-review doctor
node --test core/core.test.ts mcp/mcp.test.ts
```

### 2. Install / Uninstall Only the PowerPoint Ribbon Add-in & Tray Companion
Requires **no Node.js** and **no Administrator privileges** (auto-detects 64-bit / 32-bit Office and registers per-user under `HKCU`):

```powershell
# Compile & register the minimal Ribbon group in Microsoft PowerPoint (Home & Review tabs)
powershell -NoProfile -ExecutionPolicy Bypass -File office-addin/install.ps1

# Install and immediately start the background system-tray companion
powershell -NoProfile -ExecutionPolicy Bypass -File office-addin/install.ps1 -LaunchTray

# Cleanly uninstall and remove all HKCU registry entries
powershell -NoProfile -ExecutionPolicy Bypass -File office-addin/uninstall.ps1
```

Restart Microsoft PowerPoint to see the minimal **AI 审阅** button group on the **Home** and **Review** tabs.

### 3. Build Single-File Apple-Style Win x86 Installer (`.exe`)
```powershell
npm run build-installer
# Outputs single-file PE32 (Win x86) installer: release/ppt-review-setup-x86.exe
```

---

## Usage

### 1. Standalone Zero-Port CLI
```powershell
ppt-review open ./presentation.pptx                             # Launch zero-port desktop review window
ppt-review comments ./presentation.pptx                         # List pending comments (--scope notes|all available)
ppt-review resolve ./presentation.pptx c-001 n-001              # Resolve comment or note IDs (--reopen to revert)
ppt-review prompt ./presentation.pptx                           # Build comments-only AI revision prompt (notes untouched)
ppt-review prompt ./presentation.pptx --scope notes --slide 5   # Export slide 5 speaker notes / --scope all for both
ppt-review render ./presentation.pptx --force                   # Force re-render and refresh cache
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
| `ppt_review_list_comments` | Read `.ppt-comments.json` (filter by `scope: comments\|notes\|all`, status, or slide; defaults to `comments`) |
| `ppt_review_resolve` | Mark one or more comment (`c-NNN`) or note (`n-NNN`) IDs as `resolved` or `open` |
| `ppt_review_add_comment` | Programmatically add a pin/box/slide comment (auto-detects hit shape) |
| `ppt_review_render` | Render/re-render slides and return titles and shape `data-path` entries |
| `ppt_review_prompt` | Build a structured AI revision prompt (defaults to `scope: "comments"` keeping speaker notes untouched; supports `notes`/`all` and `slide`) |
| `ppt_review_officecli_info` | Return the resolved `officecli` binary path and source (`env` / `embedded` / `system`) |
| `ppt_review_list_snapshots` | List up to 5 saved historical `.pptx` backups for a deck so AI can restore deleted modules verbatim |

### 3. Orca Sidebar Plugin
```powershell
node scripts/sync-orca-plugin.mjs
orca plugin dev load "$env:USERPROFILE\.orca\plugins\ppt-review"
orca plugin open local.ppt-review
```

---

## Shared Comments JSON Schema (`<deck>.ppt-comments.json`)

Both the standalone review app and the Microsoft PowerPoint companion read and write the same schema:

```json
{
  "schemaVersion": 1,
  "deckPath": "C:\\path\\to\\deck.pptx",
  "deckName": "deck.pptx",
  "commentsPath": "C:\\path\\to\\deck.ppt-comments.json",
  "slideCount": 12,
  "slideSize": { "width": 960, "height": 720, "aspectRatio": "4:3" },
  "summary": { "total": 1, "open": 1, "resolved": 0 },
  "notesSummary": { "total": 1, "open": 1, "resolved": 0 },
  "comments": [
    {
      "id": "c-001",
      "slide": 2,
      "kind": "pin",
      "x": 38.5,
      "y": 14.2,
      "category": "排版",
      "text": "Increase title size to 28pt and switch color to navy blue",
      "source": "powerpoint-comment",
      "author": "Sunny",
      "externalId": "ppt-mc-2-{GUID}",
      "target": {
        "shapeName": "HeroTitle",
        "textSnippet": "Product Architecture Overview",
        "box": { "x": 4.6, "y": 4.6, "w": 91.1, "h": 8.2 }
      },
      "status": "open",
      "createdAt": "2026-12-17T01:50:00.000Z",
      "updatedAt": "2026-12-17T01:50:00.000Z"
    }
  ],
  "notes": [
    {
      "id": "n-001",
      "slide": 2,
      "text": "Speaker note: source Q2 2026 analyst report — excluded from AI prompts by default",
      "source": "powerpoint-note",
      "externalId": "ppt-note-2",
      "status": "open",
      "createdAt": "2026-12-17T01:50:00.000Z",
      "updatedAt": "2026-12-17T01:50:00.000Z"
    }
  ]
}
```

## License

MIT
