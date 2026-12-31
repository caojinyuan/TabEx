<div align="center">

# TabEx

**Modern Native Multi-Tab File Explorer for Windows**  
Chrome-Style Seamless Tabs · Symmetric Split Panes · Instant Search · Spacebar Preview · Screenshot & Offline OCR

[![Version](https://img.shields.io/badge/Version-v4.67-2563EB?style=flat-square)](https://github.com/caojinyuan/TabEx/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%20x64-0EA5E9?style=flat-square)](https://github.com/caojinyuan/TabEx/releases/latest)
[![Python](https://img.shields.io/badge/Python-3.13-3776AB?style=flat-square)](0_install_requirements.bat)
[![Themes](https://img.shields.io/badge/Themes-16%20Built--in-6366F1?style=flat-square)](#features)

**English** · [简体中文](README.md)

[Download](https://github.com/caojinyuan/TabEx/releases/latest) · [Feature Demos](#demos) · [Features](#features) · [Quick Start](#quickstart) · [Shortcuts](#shortcuts) · [Changelog](docs/DESIGN.md#changes)

</div>

---

TabEx preserves the **native Windows Explorer file view and context-menu ecosystem** while adding a Chrome-inspired two-layer surface UI and fast everyday file workflows.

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
| **Preview, Capture & Tools** | Spacebar Quick Preview (code highlighting, Markdown, images, archives, BIN/S19/HEX firmware, plus optional PDF/Office); global Screenshot (annotations/long capture/pin/history/optional offline OCR); terminal and TortoiseGit shortcuts; hover over the top-left icons for work hours, CPU/RAM or Git status, and click the CPU icon for the top 8 processes by memory usage; [Work Hours](docs/DESIGN.md#worktime) (automatic leave time, monthly history, typed and full-day leave, core-hour gaps, workday / rest-day overtime, monthly backups) |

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

- **Config directory**: `TabEx_config/` (`config.json`, `bookmarks.json`, `frequent_dirs.json`, `worktime.json`, screenshot history) next to the app; check exact paths via **Tools → Help and Diagnostics → About TabEx**.
- **Logs & diagnostics**: `TabEx_logs/`. For issues or slowness, export a redacted bundle via **Tools → Help and Diagnostics → Export crash diagnostics…** and open an [Issue](https://github.com/caojinyuan/TabEx/issues).
- **More docs**: [Demo & Maintenance Guide](docs/FEATURE_DEMOS.md) · [Detailed Usage & Architecture](docs/DESIGN.md) · [Releasing & Signing](docs/RELEASING.md) · [Changelog](docs/DESIGN.md#changes)

