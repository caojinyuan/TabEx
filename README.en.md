# TabEx

### MyBuddy / MCP

The source supports an opt-in, read-only Streamable HTTP MCP server. Enable it under Settings → MCP, then configure MyBuddy with the displayed `/mcp` URL and bearer token. Access is limited to the active directory. For headless operation set `TABEX_MCP_TOKEN` to a secret of at least 24 ASCII characters and run `python .\TabEx.py --mcp-server --root "D:\your-project" --port 8765`; it listens on loopback only. The token must not be committed or shared.

Available tools include `get_context`, `list_folder`, `search`, `get_properties`, `read_file`, and `search_content`. Content search covers UTF-8/GBK files up to 1 MiB, with limits of 32 MiB scanned, 10,000 entries and 100 matches. It reports skipped files, errors and truncation. Write, Git and GUI control tools are not yet available.

English · [简体中文](README.md)

A multi-tab file explorer for **Windows x64**, similar to Clover. It keeps the native Windows file view and adds tab management, split panes, search, and everyday utilities.

**Current source version: v4.47.** Features a Chrome-style two-layer surface UI overhaul, unified Fluent redesign across every dialog, power-user upgrades, and a 3-hour continuous native soak verification: single-pane layout follows “Title Bar → Tab Bar ↔ Seamless Pill Address Bar (Omnibox) → Minimalist Bookmark Bar → File List” (active tab carries an exclusive top focus accent + subtle glow, inverted bottom fillets melting into the address bar, left-aligned leaf folder names, hover-revealed close buttons, and orthogonal bottom colored group rails), while split view places the global bookmark bar above two symmetric independent “[Tab Bar ↔ Address Bar → File List]” panes with one-click lossless pane swapping; unified Fluent styling across Settings, Search, Bookmark Manager (with live filter), Batch Rename (with one-click presets), Directory Compare (with side swap), File Basket, File Tasks, Frequent Folders, Workspaces, External Tools, Screenshot History/OCR, Quick Preview, Network Banner, and About dialogs, with modern Fluent typography, localized context-help-free standard dialogs, and two new themes (**Alabaster** and **Obsidian Slate**); adds middle-click on breadcrumbs to open in a new tab, `Ctrl+L`/`Alt+D` address bar focus, vector-icon tab context menus with “Open Terminal Here” and “Copy Folder Name”, quick New File & New Folder actions, live filtering in Quick Find results, permanent title-bar drag grips + blank-area window dragging, clickable top memory/CPU chip showing detailed RAM and Top 8 processes, bottom-right main-window Toast anchoring, and `ENABLE_AI_MCP = False` by default; fixes `git.exe` orphan process trees, upper-window double-click go-up, and an isolated OCR subprocess PyQt5/ONNX DLL load conflict. Verified with **718 passing unit tests** and a **3-hour continuous native lifecycle soak test (10,801s measured / 1,284 cycles / 34,668 native actions, zero violations and zero handle/GDI/USER/thread/dialog leaks)**. See the [changelog](docs/DESIGN.md#changes); the new EXE has not yet been packaged or released.

[Download](https://github.com/caojinyuan/TabEx/releases/latest) · [Feature demos](#demos) · [Quick start](#quickstart) · [Usage](#usage) · [Shortcuts](#shortcuts) · [Design docs](docs/DESIGN.md)

<a id="demos"></a>

## Feature demos

These are recordings of the real Windows interface covering **11 features**. Each clip is about 10–18 seconds and includes captions. Drag-and-drop demos highlight the pointer, and the system navigation tree is obscured for privacy. The recordings were made with v4.07, so some colors differ from the current version; the interactions are the same. See the [demo and maintenance guide](docs/FEATURE_DEMOS.md) for full steps and instructions for recording new demos.

### Getting started

**Tabbed browsing**: Press `Ctrl+T` to create a tab, open different folders in separate tabs, and click a tab to switch.

![Tabbed browsing demo](docs/demos/tabs.gif)

<details>
<summary>Tab basics: create, reorder, pin, close, and restore</summary>

Drag tabs to reorder them. Right-click a tab to pin a frequently used folder. Press `Ctrl+W` to close a tab and `Ctrl+Shift+T` to restore one you closed by mistake.

![Tab basics demo](docs/demos/tab-basics.gif)

</details>

<details>
<summary>Bookmarks: add folders, create categories, and open saved locations</summary>

Press `Ctrl+D` to bookmark the current folder and optionally create a bookmark folder in place. Open saved locations from the bookmark bar's category menu.

![Bookmark management demo](docs/demos/bookmarks.gif)

</details>

<details>
<summary>Title-bar launcher: drop EXE or LNK files, launch, reorder, and remove</summary>

Drop an `.exe` or `.lnk` onto “+ Drop apps or shortcuts” in the title bar. Click to launch, drag to reorder, or right-click to remove the entry without deleting its original file. In a narrow window, right-side buttons take priority and left-side information and shortcuts may be clipped; widen the window to show them again.

![Title-bar launcher demo](docs/demos/launcher.gif)

</details>

<details>
<summary>Drop a folder on the tab bar to open it in a new tab</summary>

Drop a folder on the tab bar (not the application launcher at the top) to open it in a new tab. The current folder stays open.

![Folder drop demo](docs/demos/folder-drop.gif)

</details>

### Productivity tools

<details>
<summary>Screenshot: select an area, add rectangles and arrows, undo, and pin the image</summary>

Press `Ctrl+Alt+Z` to capture a screenshot. After selecting an area, add annotations, undo, then copy, save, or pin the result. This demo pins the image and does not change the system clipboard.

![Screenshot demo](docs/demos/screenshot.gif)

</details>

<details>
<summary>File content search: filter source files and inspect matching lines</summary>

Press `Ctrl+F` to open search, turn off Everything, enable content search, and enter a keyword and file types. Results can preview matching content.

![File content search demo](docs/demos/content-search.gif)

</details>

<details>
<summary>Feature search: find and run a command without browsing menus</summary>

Press `Ctrl+Shift+P` to open feature search. Type “split”, select “Compare in split view”, and press Enter to run it.

![Feature search demo](docs/demos/command-palette.gif)

</details>

<details>
<summary>File basket: collect references across folders, deduplicate, and clear without deleting files</summary>

Add selected items to the basket from “Tools” to organize files from different folders. Duplicate paths are automatically removed.

![File basket demo](docs/demos/file-basket.gif)

</details>

### Advanced features

<details>
<summary>Tab groups: press F4 to add a color group, then click its marker to collapse or expand it</summary>

Press `F4` to group the current tab and consecutive ungrouped tabs to its left. An unnamed group has an arrow marker at its start to distinguish it from adjacent groups. Click the marker or group name to collapse or expand it with a smooth animation of about 500 ms. Collapsing hides tabs but does not close their folders.

![Tab groups demo](docs/demos/groups.gif)

</details>

<details>
<summary>Split view and synchronized navigation: both sides follow into corresponding subfolders</summary>

Press `F3` to move the current tab to the right pane. With “Sync navigation” enabled, navigating into `src` on one side also navigates the other side to its corresponding folder.

![Split view demo](docs/demos/split.gif)

</details>

<a id="features"></a>

## Features

- ✅ **Tabbed browsing** - VS Code-style flat tabs with independent navigation history, drag-and-drop reordering, and middle-click to close. The tab context menu can copy a path or tab, move a tab to the other pane, or close other tabs / tabs to the right.
- ✅ **Adaptive tab widths** - Widths adjust to tab names and group markers. Tabs without a group name get 1.5 times the usual width; long names are truncated with an ellipsis.
- ✅ **Multi-row tabs** - Single row by default. Enable “Wrap tabs automatically” in Settings → Tab settings; each split pane wraps independently to fit its width.
- ✅ **Scroll to switch tabs** - Scrolling over the tab bar switches at most one tab per step, with a minimum interval of 100 ms; hidden and disabled tabs are skipped.
- ✅ **Side-by-side comparison** - Press `F3` or click the `▫` title-bar button to move the current tab into an independent right-hand tab group. Both groups support the same operations, including double-click to create, close, pin, context menus, and drag-and-drop between groups with a preview. Press `F3` again to move the right-side tabs back and close split view. Split state is saved and restored after restart or an unexpected close. Optional synchronized navigation follows a corresponding subfolder on the other side.
- ✅ **Enhanced tab groups (`F4`)** - Add or remove a color group for the current tab. Removing a group affects only the current tab. Dragging a whole group preserves its color; inserting it into another group splits that group into two. Groups can be named, collapsed or expanded with an approximately 500 ms ease-in/ease-out animation, ungrouped, or closed. Group backgrounds are more visible in dark themes.
- ✅ **Mouse gestures** - Hold the right mouse button and draw in the file area to navigate back/forward, create or close tabs, and more. Gestures have a live trail and direction hint and can be disabled in Settings.
- ✅ **High-DPI support** - Detects display DPI and scales the UI dynamically for crisp high-resolution displays.
- ✅ **Chrome-style two-layer UI and color themes** - Single-pane “Tab Bar ↔ Seamless Pill Address Bar (Omnibox) → Minimalist Bookmark Bar → File List” hierarchy, switching in split view to a global bookmark bar above two symmetric independent “[Tab Bar ↔ Address Bar → File List]” panes. The active tab melts seamlessly into the address bar with inverted bottom fillets, left-aligned leaf folder names, and hover-revealed close buttons on inactive tabs, while tab groups use orthogonal bottom colored rails. Uses modern `Segoe UI Variable / Segoe UI + Microsoft YaHei UI` typography, Fluent dialog cards and controls, full-height sectioned menus, localized standard dialogs without context-help `?` buttons, theme-adaptive icons in the Tools menu and Command Palette, and always-accessible title-bar drag grips plus blank-area window dragging. Includes 16 themes (**Alabaster**, **Obsidian Slate**, Explorer Light/Dark, Light Modern, Dark Modern, Light+, Dark+, Monokai, Monokai Black, Solarized Light/Dark, One Dark Pro, GitHub Dark, high-contrast light/dark, and gray) with system-theme following and live arrow-key preview under Tools → Color theme. The file list and navigation tree remain native Windows views, whose layout and some colors are controlled by the system.
- ✅ **Quick Open** - Press `Ctrl+P` to fuzzy-search open tabs, bookmarks, frequent folders, and recently closed tabs, or enter a path directly. Type `>` to switch to feature search.
- ✅ **Chinese and English UI** - Switch between Chinese and English on the General settings page.
- ✅ **Network location disconnect notice** - If a network or mapped drive cannot be opened or times out, the tab shows the reason and “Retry” / “Reconnect” buttons. The notice disappears when the location is available again.
- ✅ **Pinned tabs** - Pin frequently used folders and restore them at startup.
- ✅ **TortoiseGit integration** - Title-bar shortcuts open Log, Commit, or Git Bash (requires TortoiseGit or Git for Windows). Can also modify icons for changed files.
- ✅ **Title-bar launcher** - Drop apps, shortcuts, or scripts (`.lnk/.exe/.bat/.cmd/.ps1`) onto the title bar; launch, remove via right-click, or reorder by dragging. Supports up to 20 entries and tries to resolve the target application's icon.
- ✅ **Title-bar tools** - Open cmd, PowerShell, or Git Bash at the current tab's path, or launch Calculator.
- ✅ **Windows system tools** - Open Device Manager and advanced system settings from the Tools menu or feature search.
- ✅ **Session restore** - Automatically caches tabs on exit and intelligently restores the workspace at startup, with a restore prompt. Group colors, right-pane tabs, and duplicate tabs for the same path are restored.
- ✅ **Find in current folder** - Press `Ctrl+G` to search files and folders by name in the current directory. Choose among multiple matches in a table and select the target in place.
- ✅ **Feature search** - Press `Ctrl+Shift+P` or choose Tools → Find feature. A VS Code-style input at the top of the window fuzzy-matches and highlights commands, puts recent commands first, and shows shortcuts and unavailable reasons. Use the arrow keys and Enter; click elsewhere or press `Esc` to close.
- ✅ **Frequent folders** - Press `Ctrl+J` to list folders by visit count and recency, filter by keyword, and open one with Enter.
- ✅ **Quick navigation** - Back/forward, breadcrumb navigation (bold active segment, middle-click any segment to open in a new tab, click `›` between segments for sibling folders, inline `↑` Up and Copy Path buttons, and a context menu for slash-variant copying, editing, or opening in a new tab), `Ctrl+L` / `Alt+D` to focus and edit with path autocomplete, and a compact address bar. Text is sized consistently in browse and edit modes.
- ✅ **Everything search** - Millisecond full-disk filename search, typically 100–1000 times faster; supports regular expressions, size and modification-time filters, saved search conditions, and a live keyword filter box beside the result list.
- ✅ **Streaming content search** - ripgrep streams results as it searches and avoids repeated directory scans for content-only searches. Supports matching-line previews and opening a result at its line in VS Code.
- ✅ **Quick new file & folder** - Create an empty file or new folder directly in the active local directory from Tools → New File / New Folder... or Command Palette and select it in place, with invalid-name and duplicate checks; tab context menus also offer one-click “Open Terminal Here” and “Copy Folder Name”.
- ✅ **External tools with context** - Configure parameters for the current folder, selected files, both pane paths, and match locations. Includes WinMerge and VS Code presets; external tools must be installed separately.
- ✅ **Project search scope** - Optionally honor Git/ripgrep ignore rules and exclude build and dependency directories. Custom exclusions can be saved with frequent searches.
- ✅ **File basket** - Collect path references across folders and search results, deduplicate them, then copy files or paths together. Clearing the basket does not delete source files.
- ✅ **Copy/move across panes and undo** - Copy or move selected items to the other pane's current folder. Cross-drive moves copy first and delete the source only after a successful copy. Undo the most recent rename or move to restore the previous location.
- ✅ **Batch rename** - Find and replace (optional regex), change case, numbering templates such as `{name}_{n:3}{ext}`, and one-click preset chips (Number Prefix/Suffix, Spaces to `_`, Lowercase, Reset). Preview each name live and highlight conflicts.
- ✅ **Folder sizes** - Calculate selected folders (or the current folder) in the background. Progress appears at the top and the result in a notification; the operation can be cancelled.
- ✅ **Spacebar preview** - Preview PDFs, spreadsheets, code, images, and firmware. Jump to offsets in BIN files; inspect S19/Intel HEX records; programs and audio/video show file information only.
- ✅ **Bookmark management** - Hierarchical bookmarks with live keyword filtering and import/export. Choose a folder-tree location when adding one (defaults to the bookmark bar) and create folders in place. Corrupt bookmarks or configuration are preserved with a warning instead of being overwritten with defaults.
- ✅ **Lightweight notifications** - Toast cards from any window or dialog anchor uniformly to the bottom-right corner of the main window with a left status accent bar and auto-dismiss after five seconds without obstructing child dialogs.
- ✅ **Automatic Explorer monitoring** - Newly opened Explorer windows are automatically embedded as tabs.
- ✅ **Protection from accidental closes** - Press `Ctrl+Shift+T` to restore a closed tab (up to 20).
- ✅ **Custom shortcuts** - Rebind or disable features in Settings. Duplicate shortcuts and conflicts with Explorer file operations are checked when saving. Use `Ctrl+1…9` to switch tabs.
- ✅ **Screenshots** - Global hotkey `Ctrl+Alt+Z` (or Workspace & File Tools → Screenshot) works even when TabEx is not in the foreground. Drag to select; click to select a window/control (scroll to move through the hierarchy). Annotations include rectangles, ellipses, arrows, freehand, mosaic, text, and numbered markers, with undo. Screenshots are saved to a local history gallery and can be browsed and copied again.
- ✅ **Update checks** - Disabled by default. Check manually at any time or enable daily checks in Settings; the app only notifies you and does not download updates.
- ✅ **File-system monitoring** - File changes refresh automatically (watcher with low-frequency polling as a fallback); supports Recycle Bin restoration.
- ✅ **Smart refresh** - The active tab watches for file changes and refreshes in place without losing selection, scroll position, or view mode. Background tabs refresh less often. A tab's automatic refresh can be paused or resumed from its context menu.
- ✅ **Top resource and Git information** - Optionally display CPU and memory usage; hover over memory usage for used/total capacity, or **click the memory/CPU chip** to open a detailed popup with physical/commit RAM, TabEx process resources, and the Top 8 memory-consuming processes (with a one-click Task Manager launcher). For the active Git repository, show its name, branch, and staged/modified/untracked counts using asynchronous queries (deduplicated per repository with optional locks/`fsmonitor` disabled, Job Object process-tree cleanup on timeout, and automatic backoff).
- ✅ **Drag and drop** - Drop folders or breadcrumb paths on the tab bar to open them in new tabs; dropping on a tab group adds them to that group. Folders can also be dropped in the directory tree.
- ✅ **Multithreaded background copy/delete** - File copy and delete run in the background to reduce UI blocking and can be cancelled.
- ✅ **Single-instance mode** - Opening a folder from the context menu creates a tab in the existing window.
- ✅ **Start with Windows** - Enable in Settings to run `TabEx.exe` at sign-in. If the EXE moves, the startup shortcut is updated.
- ✅ **Performance optimizations** - Large folders load asynchronously, splitter dragging is throttled, and layouts are responsive. Idle background tabs automatically release file-view resources.
- Git overlay icons are preloaded at low priority while the user is idle and CPU usage is low, with at most one background task. The UI is repainted asynchronously afterward; a potentially slow full-view refresh is not triggered. Icons may appear later, and Shell or third-party extensions may still block, so a completely impact-free experience cannot be guaranteed.
- On session restore, only visible tabs load their native views. Other tabs load the first time you switch to them and may take a moment. Optionally enable **Background warm-up (experimental, off by default)** under Settings → Tab settings. When you have been idle for five seconds and total CPU usage is at most 35%, a separate process slowly visits local folders for unopened tabs to warm the system cache (one at a time, up to 12 per launch, using about 1% of total CPU). It stops as soon as you interact, backs off after interruption, and retries at most three times. **Its actual speed benefit has not been proven**, as cold startup caches cannot be reliably simulated; warm-up itself uses a small amount of background CPU.
- Windows Job CPU limits apply only to the warm-up process, not to independent third-party extension processes such as TGitCache.
- To investigate slowness, enable debug output and check `[Performance]` and Shell refresh timings. Debug output and the VS Code debugger can themselves add overhead; for normal use, disable debug output and run outside the debugger.
- ✅ **Long-running stability** - Search windows, Explorer monitoring, tab resources, and timers have cleanup paths to reduce memory and handle accumulation over long sessions.
- ✅ **Crash diagnostics** - Automatically records exceptions and resource counts every 10 minutes (private memory, handles, GDI/USER objects, threads, tabs, etc.). No extra setting is needed; export a redacted ZIP for long-run investigations.

<a id="quickstart"></a>

## Quick start

### Run the release build (recommended)

1. Download a package from [Releases](https://github.com/caojinyuan/TabEx/releases/latest). New builds produce `TabEx.zip`; previously published releases such as v4.37 use `TabExplorer.zip` or `TabExplorer.exe`.
2. Extract it to a writable folder where configuration and logs can remain. For new builds, double-click `TabEx\TabEx.exe`; Python is not required. Keep the whole application folder together. Older releases retain their original names.

### Run from source

1. Download or clone the repository.
2. Run [0_install_requirements.bat](0_install_requirements.bat) the first time to prepare a project-local Python environment and install dependencies.
3. Run [1_run_TabEx.bat](1_run_TabEx.bat) to start the app.

The first setup requires an internet connection. Python and dependencies are stored in the project; no preinstalled Python or manual environment activation is needed.

In source mode, install or uninstall OCR and document preview components under **Settings → Tools**. Uninstalling removes the component's primary packages from the current Python environment and may affect builds and tests; potentially shared dependencies such as NumPy remain. Restart before reinstalling from Settings.

### Build the EXE

Run [2_build_exe.bat](2_build_exe.bat) (or `python tools\build_release.py`). The build machine needs the **Microsoft Visual C++ 2015–2022 Redistributable x64 (14.42 or newer)**. The build bundles the current C++ runtime in both the application and Qt directories to prevent Qt's older bundled libraries from causing ONNX Runtime DLL initialization failures. It stops with a clear error if the runtime is missing or outdated.

The build writes these outputs directly into the project root (the directory containing `2_build_exe.bat`):

- `TabEx.exe` and `TabEx_internal\`: the application. Startup no longer extracts files; run `TabEx.exe` directly, keeping it beside `TabEx_internal\`. A build replaces only these two items and leaves `TabEx_config\`, `TabEx_logs\`, source files, and other contents untouched.
- `TabEx.zip`: the shareable archive. After extraction, it contains a `TabEx\` folder with `TabEx.exe` and `TabEx_internal\`. Extract once; subsequent launches are equally lightweight.

The build reports `BUILD SUCCEEDED` and output paths on success, or `BUILD FAILED` and the error on failure; check the output and any rollback errors. If the build succeeds but old files cannot be cleaned up, it warns with the staging directory path. Close programs using those files before removing that directory manually. `2_build_exe.bat` also shows a green success or red failure window at the end.

The core package includes the feature code but not the OCR models/runtime or PDF/Office preview dependencies. `TabEx.exe`, `TabEx_internal\`, and `TabEx.zip` are replaced only after unit tests and main-window checks pass. If replacement fails, the build attempts to restore the previous release; check for errors if rollback also fails. Close any running old instance before building. The build does not automatically delete the old `TabExplorer.exe`, `_internal\`, or `TabExplorer.zip`. Users can download dependencies from PyPI through **Settings → Tools**, then restart TabEx. No Python installation or extra GitHub Release assets are required. Components are stored in `TabEx_components\` next to the EXE and removed on the next launch. Previously installed components are copied first from the old sibling `components\` directory, then from the old user directory; originals are retained. The EXE directory must be writable.

The first launch may take longer while large legacy components are copied; timing depends on disk speed and file locks, which are retried for a limited time.

A one-file EXE extracts the entire application into `%TEMP%\_MEIxxxxxx` at every startup and deletes it on exit, adding startup CPU and antivirus scanning overhead, so it is not the default. Older builds that included OCR were about 340 MB; that size and the old performance measurements do not apply to the newly split minimal core package, which has not yet been measured. To build a one-file EXE, run `python tools\build_release.py --onefile`; only the core app is a single `TabEx.exe` with no `TabEx_internal` directory or ZIP.

An earlier design embedded an archive in the EXE, extracted it to a fixed location on first run, and reused it. Security software blocked and removed this “embedded archive, write to disk, relaunch” design on a test machine, so it was abandoned. Whether it is blocked depends on each machine's security policy.

### First launch

1. Enter a folder path in the address bar and press Enter, or open a folder from bookmarks.
2. Press `Ctrl+T` to create a tab or drop a folder on the tab bar. Drag tabs to reorder them; right-click to pin, duplicate, or close other tabs.
3. If you cannot find a feature, press `Ctrl+Shift+P` and search for “split”, “compare”, “workspace”, or “screenshot”. Press `Ctrl+P` to jump to an open tab, bookmark, or frequent folder.
4. Preview and choose a theme with the arrow keys under Tools → Color theme. Use Settings to change the language and shortcuts or enable tools. Turn off automatic Explorer monitoring if you do not want TabEx to capture newly opened Explorer windows.

### Optional tools

| Feature | What you need |
|---|---|
| Everything filename search | Install and run [Everything](https://www.voidtools.com/) separately and wait for indexing. Its command-line component is included. |
| File content search | ripgrep is included. |
| VS Code / WinMerge / TortoiseGit | Install the tools you need; check their paths in External tools settings. |

QuickLook integration has been removed. Files and user data downloaded for QuickLook in the past are not automatically deleted.

<a id="usage"></a>

## Usage

ZIP archives can be browsed through the native Windows file view, including opening subfolders and returning to the parent folder, without extracting first.

### Tabs, bookmarks, and workspaces

- `Ctrl+T` creates a tab; `Ctrl+W` closes one (or middle-click its tab). Restore a closed tab with `Ctrl+Shift+T`.
- `Ctrl+P` jumps among open tabs, bookmarks, frequent folders, and recently closed tabs; it also accepts a path.
- `Ctrl+D` bookmarks the current folder. Choose a destination or create a bookmark folder in place. Press `Ctrl+J` to open frequent folders.
- `F4` groups the current tab with consecutive ungrouped tabs to its left. Press it again to ungroup only the current tab. Groups can be named, collapsed, and moved as a unit.
- Choose Tools → Workspace to open the manager. “Open workspace” appends tabs; “Switch workspace” replaces the current layout. If you choose the wrong one, use “Undo” in the notification or Tools → Undo workspace switch during the current run to restore both panes.
- Session restore saves tabs and split-view state on exit. Pinned tabs and tab caching can be configured in Settings.

### Split view and folder comparison

1. Press `F3` to move the current tab to the right pane; press it again to close split view.
2. The split toolbar shows the active pane and provides “Sync navigation” and “Compare folders”.
3. With synchronized navigation enabled, entering a subfolder or going up on one side makes the other side follow the same relative path. If the destination does not exist, TabEx only shows a notice and does not force navigation.
4. “Compare folders” rereads same-sized file contents each time; it does not rely on cached modification times. Changing either folder invalidates the previous result. Compare again before copying.
5. Select files in one pane and use Tools → Copy selected items to other pane / Move selected items to other pane to place them in the other pane's current folder. For name conflicts, choose “Keep both” or “Skip”. Cross-drive moves copy the files completely before deleting the source. Both commands can be assigned shortcuts in Settings.

Synchronized navigation does **not** link scroll position, selection, or file contents. Search, navigation, and terminal actions apply to the active pane.

### Search filenames and file contents

- **Filenames**: Open a real folder and press `Ctrl+F`. Enable Everything to search filenames from its index.
- **File contents**: Turn off Everything and enable “Search file contents”. Results can show matching snippets and open the matching line in VS Code.
- **Narrow the search**: All file types are included by default. “Frequent searches → Project source (file types)” applies the former C/H/XDM/ARXML/XML set. “More filters” includes type, size, date, regex, and project scope; active filter summaries remain visible when the panel is collapsed.
- **Frequent searches**: Save commonly used conditions for reuse; the search path is not saved.
- **Find an item in the current folder**: Press `Ctrl+G`, then select the matching item in the current file list.

### Copying, deleting, and file tasks

- **Create and verify a delivery manifest**: In Tools → File basket, select files (or leave them unselected to use all items), then choose “Export SHA-256 manifest…”. Save the JSON in a common parent folder. Deliver it with the files in the same relative directory structure, then choose “Verify SHA-256 manifest…” in the basket to see the pass count and per-file failures. Only explicitly added files are processed; directories are not traversed recursively. Hashing runs in the background and can be cancelled.
- Native file-list shortcuts such as `Ctrl+C` / `Ctrl+V` keep their system behavior.
- In a filesystem folder, `Delete` recycles selected items in a separate process without an app confirmation. Windows may show prompts in special cases. Use the Windows progress window to pause or cancel the current item; cancelling in File Tasks stops subsequent items after the current one finishes. `Shift+Delete` remains a Windows operation.
- `Alt+C` copies selected items to the internal clipboard; `Alt+V` pastes them into the current folder in the background. `Alt+Delete` permanently deletes selected items after confirmation, without using the Recycle Bin.
- `Alt+A` swaps the filenames of two selected files after confirmation, preserving each file's extension and contents. For example, `A.txt` and `B.jpg` become `B.txt` and `A.jpg`. The operation is refused if another item already occupies a target name, and it attempts to restore the original names if the swap fails.
- Use Tools → File tasks to view progress, failures, cancellation, and retry. Press `Alt+Q` to cancel the current background copy/delete. The panel retains the 50 most recent completed tasks; older records are removed automatically.
- **Batch rename**: Tools → Batch rename… combines find/replace (optional regex; use `\1` for a capture group), filename case conversion, and numbering templates such as `{name}_{n:3}{ext}` to produce `report_001.docx`. Numbering follows filename sort order. Each new name is previewed; conflicts and invalid names are highlighted and block execution.
- **Undo the most recent rename/move**: Use the Tools menu to restore items from the most recent rename, batch rename, or move. Review the preview before applying. Only one operation can be undone; undo is refused if the files have changed since.
- **Calculate folder size**: Tools → Calculate selected folder size runs in the background for selected items, or the current folder if nothing is selected. Progress appears at the top; results appear in a notification. Run it again while it is active to cancel.
- To collect files from multiple folders, add selected items to the basket and then copy files or paths together. Clearing the basket does not delete source files.

**Cancel does not roll back completed work**: completed copies and deletes are not automatically undone. Renames and moves can be reversed with “Undo the most recent rename/move”. Finish or cancel outstanding file tasks before exiting.

### Screenshots

Press `Ctrl+Alt+Z` or choose Workspace & File Tools → Screenshot. Drag to select an area; click to automatically select a window/control (scroll to move through the hierarchy). The annotation toolbar supports rectangles, ellipses, arrows, freehand drawing, mosaic, text, numbered markers, and undo. You can copy or save the screenshot, pin it as a floating image, or browse the local screenshot history. Opening the history does not itself change the system clipboard.

**Long screenshots**: Select the area that actually scrolls and click `↕` (Long screenshot) on the toolbar. Move the pointer back into the selection and scroll slowly; TabEx aligns and joins adjacent frames automatically. Scrolling back over captured content does not add it again. Recognized fixed headers and footers appear only once. During capture, the blue border stays in place, does not block the pointer, and is not included in the resulting image. Click “Copy”, “Save”, or “Save by default” in the floating controls to finish; the image is added to screenshot history. Click “Cancel” to return to the original selection. Leave room outside the selected area for the controls and avoid animations and vertical scrollbars. If alignment repeatedly fails, pause or scroll back slightly; frames that cannot be aligned reliably are not added. Long screenshots capture only the live screen and do not include annotations already on the selection.

**Offline text recognition**: First enable and install the OCR component from **Settings → Tools**, then restart TabEx. After selecting an area, click `OCR` or press `Ctrl+T` to recognize it locally with RapidOCR and ONNX Runtime. Annotations are included, and Chinese and English are recognized automatically without choosing a language. Multicolumn text is returned row by row with tabs between columns. Results can be recognized again, edited, and copied; the clipboard is not overwritten automatically. Images are processed locally and are not uploaded.

OCR models and runtime are downloaded as a separate optional component. **No Windows OCR language pack is needed.** Installing the component requires access to PyPI; recognition works offline afterward. In source mode, enabling it installs the dependencies with pip. Packaged builds download pinned wheels from PyPI and verify their SHA-256 hashes individually. Inference uses the CPU and does not require a graphics card; the component adds disk and runtime memory use. If it is missing, TabEx directs users to Settings rather than downloading it automatically or falling back to the old engine.

Clear printed text and UI text usually work well. Check small or blurry images, handwriting, and complex tables manually. Text is ordered by detected position; full table structure is not guaranteed. Images over 4096 pixels are scaled down proportionally. Recognition runs in a separate process with a 60-second timeout; closing the results window terminates the current job and releases model memory.

### File preview

Select an item in the file list and press Space to open a separate, read-only, always-on-top preview window. The window title and icon show the selected file. It can be maximized or minimized; press `Esc` or Space again to close it. Press `Ctrl+F` to search text; spaces are allowed in the search box. A new search starts at the first match, and previous/next navigation wraps around. Preview does not open during the 0.8 seconds after typing a filename or while renaming.

Supported formats include text and code (UTF-8, UTF-16, GB18030), Markdown, common images, folders, and ZIP/JAR/APK/WHL and TAR archive listings. Code is syntax-highlighted with line numbers and optional word wrap. Markdown loads local images only from within the document folder. Press `F3` / `Shift+F3` for the next / previous match.

Images fit the window while preserving aspect ratio and small images are not enlarged. Double-click an image or click **100%** to see its original pixels; click **Fit to window** to return to the full image.

| File type | Preview features |
|---|---|
| BIN, ROM, EEPROM, IMG, RAW, DUMP | View offsets, hexadecimal bytes, and ASCII. Reads 4 KiB per page; page through, search the current page, or enter a hexadecimal offset such as `0x1000` to jump to its row. |
| Motorola S19, S28, S37, SREC, MOT; Intel HEX, IHEX, IHX | View each record's type, address, data, and checksum result. Search addresses or data, or choose “Show errors only”. Reads at most the first 256 KiB / 1,000 lines; statistics cover only the previewed range and do not validate the entire firmware image. |
| EXE, DLL, SYS, and other programs; audio and video | Shows copyable file information only. Programs show version and publisher when version resources are available; media shows properties Windows provides, such as duration, resolution, and sample rate. Programs are not run and no media player is created. |

PDF / Office preview requires the optional document preview component, enabled and installed from **Settings → Tools**, followed by a restart. PDFs display original pages with page navigation and zoom. Text search switches to extracted text and searches up to the first 30 pages; scanned pages cannot be searched as text. Excel supports XLS, XLSX, XLSM, XLTX, and XLTM, with sheet switching and cell search. It shows at most 200 rows and 50 columns per sheet, up to 30 sheets. Cached formula results are preferred; if unavailable, the formula is shown. Table styling, charts, and images may differ. DOCX uses simplified layout with embedded images and is not guaranteed to match Word. PPTX currently extracts text only. XLSB and legacy Word/PowerPoint formats are not supported. Basic text, image, code, and archive previews do not require this component.

Text previews show up to 5 MiB; syntax highlighting is disabled for code over 512 KiB. Excel/Office files are limited to 32 MiB and PDFs to 256 MiB. Oversized files and unsupported formats show the reason.

Basic previews are included in the core app. Install the optional PDF / Office preview component from Settings → Tools when needed. Source mode installs dependencies with pip; packaged builds download and verify pinned dependencies from PyPI.

<a id="shortcuts"></a>

## Common shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl+T` | Create a tab |
| `Ctrl+Shift+D` | Duplicate the current tab |
| `Ctrl+W` | Close the current tab |
| `Ctrl+Shift+T` | Restore a closed tab |
| `Ctrl+1`…`Ctrl+8` / `Ctrl+9` | Switch to tab 1–8 on the active pane / last tab |
| `Ctrl+L` / `Alt+D` | Focus and edit the address bar |
| `F3` | Toggle side-by-side split view |
| `F6` | Switch the active split pane |
| `F4` | Group tabs / ungroup the current tab |
| `Ctrl+G` | Find a folder or filename in the current directory and select it |
| `Ctrl+J` | Open frequent folders |
| `Alt+←` / `Alt+→` | Back / forward |
| `Alt+↑` | Go to the parent folder |
| `Ctrl+F` | Search files |
| `Ctrl+Shift+P` | Find a feature (command search) |
| `Ctrl+P` | Quick Open: tabs, bookmarks, frequent folders, and recently closed tabs |
| `Ctrl+D` | Bookmark the current path |
| `F5` | Refresh the current folder |
| `Alt+C` | Copy selected items to the internal clipboard for background paste |
| `Alt+V` | Paste internal clipboard contents into the current folder in the background |
| `Alt+Delete` | Permanently delete selected items after confirmation; bypass the Recycle Bin |
| `Alt+A` | Swap filenames of two selected files after confirmation, preserving extensions |
| `Alt+Q` | Cancel the current background copy/delete |
| `Alt+Z` | Copy selected filenames |
| `Alt+X` | Copy file paths\filenames |
| `Ctrl+Alt+Z` | Screenshot (global hotkey, works when TabEx is not in the foreground) |

These are the default shortcuts. Change, disable, or restore them in Settings → Gestures & shortcuts. System file-operation shortcuts keep their original meaning; conflicting bindings are rejected.

<a id="data"></a>

## Configuration and logs

- `TabEx_config/config.json`: app settings and session; `TabEx_config/bookmarks.json`: bookmarks.
- `TabEx_config/frequent_dirs.json`: frequent folders.
- `TabEx_logs/`: debug logs and crash diagnostics.
- Paths are relative to the source project folder or the EXE location by default. Choose Tools → About TabEx to see the actual configuration and log paths.

**Legacy configuration compatibility**: Files in `TabEx_config/` take priority. Missing configuration files and screenshot history are copied from the old `config/`, leaving the originals intact; older root-level files are also migrated when needed. Diagnostic sessions from the old `logs/` are migrated to `TabEx_logs/`. Exit the app before manually editing, migrating, or backing up data.

## FAQ and feedback

- **A path will not open**: Check that the folder exists or edit the address bar to a valid parent folder. When a network location becomes available again, click “Retry”; if authentication is needed, click “Reconnect”.
- **A new feature is missing**: Exit the old process before restarting from source. An existing EXE does not include source changes; rebuild it with [2_build_exe.bat](2_build_exe.bat).
- **Unexpected behavior or slowness**: Choose Workspace & File Tools → Export crash diagnostics…, review the redacted contents, then report the issue at [Issues](https://github.com/caojinyuan/TabEx/issues) with reproduction steps.

## More documentation

- [Feature demos, instructions, and recording maintenance](docs/FEATURE_DEMOS.md)
- [Advanced options and detailed usage](docs/DESIGN.md#usage)
- [Design and module responsibilities](docs/DESIGN.md#architecture)
- [Runtime, configuration migration, and debugging](docs/DESIGN.md#runtime)
- [Logs and diagnostics](docs/DESIGN.md#diagnostics), [tests](docs/DESIGN.md#tests), and [build acceptance](docs/DESIGN.md#development)
- [Changelog](docs/DESIGN.md#changes)
