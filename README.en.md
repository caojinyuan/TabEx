<div align="center">

# TabEx

**Modern Native Multi-Tab File Explorer for Windows**  
Chrome-Style Seamless Tabs · Symmetric Split Panes · Instant Search · Spacebar Preview · Screenshot & Offline OCR

[![Version](https://img.shields.io/badge/Version-v4.61-2563EB?style=flat-square)](https://github.com/caojinyuan/TabEx/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%20x64-0EA5E9?style=flat-square)](https://github.com/caojinyuan/TabEx/releases/latest)
[![Python](https://img.shields.io/badge/Python-3.13-3776AB?style=flat-square)](0_install_requirements.bat)
[![Themes](https://img.shields.io/badge/Themes-16%20Built--in-6366F1?style=flat-square)](#features)

**English** · [简体中文](README.md)

[Download](https://github.com/caojinyuan/TabEx/releases/latest) · [Feature Demos](#demos) · [Features](#features) · [Quick Start](#quickstart) · [Shortcuts](#shortcuts) · [Changelog](docs/DESIGN.md#changes)

</div>

---

TabEx preserves the **native Windows Explorer file view and context-menu ecosystem** while adding a Chrome-inspired two-layer surface UI and fast everyday file workflows.

> **What's new in v4.61**: The title bar shows the preferred terminal by default; other terminals and Calculator can be opened or pinned from Tools. Search is available next to the address bar, and split view shows the destination path. The bottom Task Center can be toggled without interrupting background tasks. Workspace restore previews and file operation recovery summaries help you check what can be restored. Force delete is unbound by default and requires confirmation; folder sync stages replacements, and a failed undo keeps unfinished items. Settings uses sidebar navigation, screenshot tools remain one click away, and menus, toolbars, the command palette and shortcuts share a command registry.
>
> **v4.60**: the CMD / PowerShell / Git Bash / Calculator title-bar buttons are back as four separate one-click buttons instead of a drop-down menu.
>
> **v4.59**: removed the GitHub Actions workflows (CI and release verification) that never passed, so pushes no longer trigger failure emails; full testing runs locally via `3_release.bat`. The release tool now creates a draft and publishes it only after all assets are uploaded.
>
> **v4.58**: packaging is split into two scripts — `2_build_exe.bat` for quick daily builds (no unit tests, about 1.5 minutes) and `3_release.bat` for release builds (all unit tests + native validation + signing).
>
> **v4.57**: fixes the "New version available" window being hidden behind the Settings window (and unusable) when "Check for updates" is clicked from Settings; it now appears on top.
>
> **v4.56**: passes a continuous 5-hour native soak test (18,001 s / 861 cycles, 93.7 MB private-memory growth, no growth in handles, GDI objects or threads, heartbeat P95 30 ms); soak reports keep evenly spaced samples across multi-hour runs, and `soak_report.py` computes memory slopes by cycle number and flags sample gaps. Includes all v4.55 UI improvements.
>
> **v4.55**: the four terminal/calculator buttons in the title bar are merged into one split button; the Tools menu is regrouped into New / File operations / Undo / Basket; the file task panel gains an empty state, a context menu and keyboard control (Space pause, `Delete` cancel, Enter open location), and the speed limit is remembered; one tab can now queue several background tasks; the permanent-delete confirmation defaults to "No"; the settings window is regrouped; "Copy to…" is no longer refused while another background task runs, and `Alt+Q` cancels all background tasks of the current tab. Fixes: terminal drop-down icons stayed white (nearly invisible) after switching from a dark to a light theme; the group and close items in the tab context menu now have icons; long menus such as Tools scroll vertically instead of splitting into a second column when they don't fit on screen.
>
> **v4.54**: **In-app download & install of updates** — every release is verified by an Ed25519-signed manifest plus SHA-256 before it is installed on restart, with automatic rollback on failure (publishing process: [RELEASING.md](docs/RELEASING.md)). **Redesigned file tasks** — a conflict dialog compares size and modified time per item and offers Replace / Skip / Keep Both / Replace if Newer (replaced files go to the Recycle Bin); background tasks can be paused, resumed and speed-limited and show time remaining; **unified undo** (`Alt+U`) covers copy, move, rename, recycle, new file/folder and name swaps, with an Undo History menu to undo any entry.
>
> **v4.53**: `Alt+Delete` is now a force delete — no confirmation, no Recycle Bin; read-only / hidden / system attributes are cleared automatically, items that are denied or locked trigger a single admin prompt and are deleted after taking ownership, still-locked items are scheduled for deletion at restart, and failures list the processes holding them; directory links are removed as links only, and drive roots and system folders are refused. In the search window, Match case / Whole word / Regex / Everything now sit on one always-visible row with the search types, while file types, scope, size and modified time live under "More filters".
>
> **v4.52**: spacebar preview now runs in a resident, pre-warmed process (still crash-isolated, with automatic fallback) instead of cold-starting Python/Qt every time; PDF preview scrolls continuously (only visible pages plus two on each side are rendered, `Ctrl+wheel` zooms, `PageUp/PageDown` jumps a page); copy / move handle directory links (junctions and symlinks are recreated as links, so loops never recurse); idle background tabs hibernate early when system memory use reaches 85%; the fallback directory scan drops to once a minute while the file watcher is active; About shows per-phase startup timing; 33 shadowed duplicate translations were removed and GitHub Actions CI was added.
>
> **v4.51**: the screenshot toolbar now uses uniform vector icons (no more emoji or symbol-font glyphs); annotations are editable objects (click to select, drag to move, recolour / re-width, nudge with arrow keys, `Delete` to remove, double-click text to edit) with undo / redo, plus new line, polyline-arrow, highlighter, Gaussian blur and eraser tools; the selection supports edge snapping (hold `Alt` to bypass), `Shift` / fixed aspect ratios and exact X/Y/W/H input; output can be beautified in one click (padding / rounded corners / shadow / border); pinned images can be annotated again from the right-click menu. Spacebar preview adds `Alt+←/→` to step through files in the same folder (plain arrow keys for images and similar), a unified error / empty state with "Open with default app / Show in folder", system thumbnails for video and audio, sortable CSV headers, a soft fade-in and fuller accessibility names.
>
> **v4.50**: PixPin-style automatic screenshot selection (hover to auto-highlight the innermost control, wheel / ↑↓ to widen to the window or whole screen, sweep the mouse quickly to pick the full screen, `Ctrl+A` for full screen, arrow keys to nudge the selection); much more tolerant text preview (UTF-8 / GBK / Big5 / Shift-JIS / UTF-16/32 auto-detected, no more failures on odd encodings or stray bytes), plus CSV / TSV tables, the tail of large logs, `.gz` text, ODT / ODS / ODP, RTF, SQLite schema, and more archive and code types.
>
> **v4.49**: a brand-new app icon (stacked folders with a forward chevron, drawn in size-specific tiers across 11 sizes from 16 to 256 px so it fills its cell and stays crisp and consistent on the taskbar, title bar, Explorer and high-DPI displays), a slimmer main window (experimental features moved into a separate, lazily loaded module) and a lighter startup; also includes the v4.48 Chrome-style two-layer layout (single pane: *Tab Bar ↔ Pill Address Bar → Minimalist Bookmark Bar → File List*; split view: *Global Bookmark Bar + Symmetric Independent Panes*), 16 built-in themes (adding **Alabaster** and **Obsidian Slate**), unified Fluent styling across every dialog, permanent title-bar drag grips + blank-area window dragging, clickable top CPU/RAM chip with Top 8 process breakdown, middle-click breadcrumbs to open in a new tab, lossless split-pane swapping, and a 3-hour continuous native soak verification. See [Changelog](docs/DESIGN.md#changes).

---

<a id="demos"></a>

## Feature Demos

All clips below are recorded directly from the real **TabEx v4.49** Windows UI (**11 features**; full instructions in [Demo & Maintenance Guide](docs/FEATURE_DEMOS.md)):

### Getting Started

**Tabbed Browsing** — Press `Ctrl+T` to open multiple directories side by side, with the active tab melting seamlessly into the pill address bar below.

![Tabbed browsing demo](docs/demos/tabs.gif)

<details>
<summary><b>Tab Basics</b>: reorder, pin frequent folders, close, and restore</summary>

Drag tabs to reorder; right-click to pin frequent folders; `Ctrl+W` (or middle-click) closes a tab and `Ctrl+Shift+T` restores it.

![Tab basics demo](docs/demos/tab-basics.gif)

</details>

<details>
<summary><b>Bookmarks</b>: organize categories, live-filter, and open from the bookmark bar</summary>

Press `Ctrl+D` to bookmark the current folder and create categories in place, then launch from the minimalist bookmark bar.

![Bookmark management demo](docs/demos/bookmarks.gif)

</details>

<details>
<summary><b>Title-Bar Launcher</b>: drop EXE / LNK files to launch, reorder, or remove</summary>

Drop `.exe`, `.lnk`, or script files onto the title bar; click to launch, drag to reorder, or right-click to remove without touching original files.

![Title-bar launcher demo](docs/demos/launcher.gif)

</details>

<details>
<summary><b>Drop Folder on Tab Bar</b>: release to open in a new tab</summary>

Drop any folder or breadcrumb path onto the tab bar to open a new tab; drop onto an existing tab group to join it automatically.

![Folder drop demo](docs/demos/folder-drop.gif)

</details>

### Productivity Tools

<details>
<summary><b>Screenshot & Annotations</b>: select, annotate, undo, long capture, pin, and offline OCR</summary>

Global hotkey `Ctrl+Alt+Z` for region/window capture, shapes/arrows/mosaic/text annotations, scrolling long capture, history gallery, and local offline OCR.

![Screenshot demo](docs/demos/screenshot.gif)

</details>

<details>
<summary><b>File Content Search</b>: Everything + ripgrep with live filtering and line preview</summary>

`Ctrl+F` pairs Everything instant filename lookup with streaming ripgrep content search, regex/size/date/project filters, and VS Code jump-to-line.

![File content search demo](docs/demos/content-search.gif)

</details>

<details>
<summary><b>Command Palette & Quick Open</b>: VS Code-style top input without hunting menus</summary>

`Ctrl+Shift+P` fuzzy-runs any command; `Ctrl+P` jumps across open tabs, bookmarks, frequent folders, and recently closed tabs.

![Feature search demo](docs/demos/command-palette.gif)

</details>

<details>
<summary><b>File Basket</b>: gather cross-folder references, deduplicate, and verify SHA-256 manifests</summary>

Collect paths from multiple folders or search results, deduplicate automatically, copy together, or export/verify SHA-256 delivery manifests without deleting source files.

![File basket demo](docs/demos/file-basket.gif)

</details>

### Advanced Features

<details>
<summary><b>Tab Groups (F4)</b>: orthogonal bottom color rails with smooth collapse/expand</summary>

Press `F4` to group the current tab with ungrouped tabs to its left; click the group chip to collapse or expand smoothly without closing folders.

![Tab groups demo](docs/demos/groups.gif)

</details>

<details>
<summary><b>Split View & Sync Navigation (F3)</b>: symmetric dual panes with one-click swap</summary>

Press `F3` for independent left/right panes supporting cross-pane drag, synchronized subfolder navigation, directory diff, and lossless pane swap.

![Split view demo](docs/demos/split.gif)

</details>

---

<a id="features"></a>

## Features

| Area | Highlights |
|---|---|
| **UI & Themes** | Chrome-style two-layer surface UI, 16 built-in themes (including **Alabaster** and **Obsidian Slate**, with system-follow & live preview), Fluent typography & unified dialogs, permanent title-bar drag grips + blank-area window drag, main-window bottom-right Toast anchoring, Chinese/English UI |
| **Tabs & Workspaces** | Multi-tab & optional multi-row wrapping, per-tab history, pinned tabs, bottom color-rail grouping (`F4`), mouse gestures, automatic session restore, named workspaces with undo, idle tab hibernation |
| **Split View & Navigation** | Symmetric dual-pane split (`F3` / `F6`), one-click pane swap, sync navigation, directory compare; breadcrumb bar with `›` sibling dropdowns, middle-click open in new tab, `Ctrl+L` / `Alt+D` focus with autocomplete, inline Up & Copy buttons |
| **Fast Search & Jump** | Built-in Everything CLI (millisecond filename search) and ripgrep (streaming content search, line preview, `.gitignore` project scope, presets, and live result filter); `Ctrl+P` Quick Open, `Ctrl+G` current-folder locate, `Ctrl+J` frequent folders |
| **File Workflows** | Multithreaded background copy/delete with Task Panel (pause / speed limit / time remaining), conflict comparison & replace, unified undo with history, Batch Rename (regex/templates/preset chips), Quick New File & New Folder, swap two filenames (`Alt+A`), cross-pane copy/move & undo, background folder size, File Basket & SHA-256 verification |
| **Preview, Capture & Tools** | Spacebar Quick Preview (code highlighting, Markdown, images, archives, BIN/S19/HEX firmware, plus optional PDF/Office); global Screenshot (annotations/long capture/pin/history/optional offline OCR); terminal, Git status & TortoiseGit shortcuts; clickable top RAM/CPU chip showing Top 8 processes |

> For detailed instructions, optional components, network disconnect banners, and crash diagnostic bundles, see the [Design & Detailed Guide](docs/DESIGN.md#usage).

---

<a id="quickstart"></a>

## Quick Start

### 1. Run the Release Build (Recommended)

1. Download the latest **`TabEx.zip`** from [Releases](https://github.com/caojinyuan/TabEx/releases/latest).
2. Extract to any writable folder and double-click **`TabEx\TabEx.exe`** (no Python required; keep `TabEx.exe` next to `TabEx_internal\`).

### 2. Run from Source / Build Yourself

```bat
:: First run: prepares a project-local Python 3.13 runtime and dependencies
0_install_requirements.bat

:: Launch TabEx
1_run_TabEx.bat

:: Quick daily build: no unit tests, just a few-second native smoke check (TabEx.exe + TabEx_internal\ + TabEx.zip)
2_build_exe.bat

:: Release build: dependency check + all unit tests + native validation + release signing (use before publishing)
3_release.bat
```

> **Optional integrations**: Install [Everything](https://www.voidtools.com/), VS Code, WinMerge, or TortoiseGit as needed. **Offline OCR** and **PDF / Office Preview** can be installed on demand under **Settings → Tools** so the core package stays lightweight.

---

<a id="shortcuts"></a>

## Common Shortcuts

> Default bindings — customize, disable, or reset in **Settings → Gestures & Shortcuts**.

| Shortcut | Action | Shortcut | Action |
|---|---|---|---|
| `Ctrl+T` / `Ctrl+W` | New / close tab | `Ctrl+Shift+T` | Reopen closed tab |
| `Ctrl+Shift+D` | Duplicate current tab | `Ctrl+1`…`9` | Switch to tab 1–8 / last tab |
| `Ctrl+L` / `Alt+D` | Focus & edit address bar | `Alt+←` / `Alt+→` / `Alt+↑` | Back / forward / parent folder |
| `F3` / `F6` | Toggle split view / switch pane | `F4` | Group / ungroup tab |
| `Ctrl+P` | Quick Open (tabs/bookmarks/frequent) | `Ctrl+Shift+P` | Command Palette (find feature) |
| `Ctrl+F` / `Ctrl+G` | Search files / locate in folder | `Ctrl+D` / `Ctrl+J` | Add bookmark / frequent folders |
| `Space` | Quick-preview selected item | `Ctrl+Alt+Z` | Global screenshot |
| `Alt+C` / `Alt+V` | Background copy / paste | `Alt+A` / `Alt+Q` | Swap two names / cancel file task |
| `Alt+Z` / `Alt+X` | Copy filename / full path | Unbound | Force delete (requires confirmation; skips Recycle Bin) |
| `Alt+U` | Undo last file operation (copy / move / rename / recycle / new) | | |

---

<a id="data"></a>

## Configuration, Logs & Docs

- **Config directory**: `TabEx_config/` (`config.json`, `bookmarks.json`, `frequent_dirs.json`, screenshot history) next to the app; check exact paths via **Tools → About TabEx**.
- **Logs & diagnostics**: `TabEx_logs/`. For issues or slowness, export a redacted bundle via **Tools → Export crash diagnostics…** and open an [Issue](https://github.com/caojinyuan/TabEx/issues).
- **More docs**: [Demo & Maintenance Guide](docs/FEATURE_DEMOS.md) · [Detailed Usage & Architecture](docs/DESIGN.md) · [Releasing & Signing](docs/RELEASING.md) · [Changelog](docs/DESIGN.md#changes)

