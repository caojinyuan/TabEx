<div align="center">

# TabEx

**现代 Windows 原生多标签资源管理器**  
Chrome 式无缝标签 · 左右独立分屏 · 毫秒级搜索 · 空格文件预览 · 截图与离线 OCR

[![Version](https://img.shields.io/badge/Version-v4.61-2563EB?style=flat-square)](https://github.com/caojinyuan/TabEx/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%20x64-0EA5E9?style=flat-square)](https://github.com/caojinyuan/TabEx/releases/latest)
[![Python](https://img.shields.io/badge/Python-3.13-3776AB?style=flat-square)](0_install_requirements.bat)
[![Themes](https://img.shields.io/badge/Themes-16%20Built--in-6366F1?style=flat-square)](#features)

[English](README.en.md) · **简体中文**

[下载发布版](https://github.com/caojinyuan/TabEx/releases/latest) · [功能演示](#demos) · [核心功能](#features) · [快速开始](#quickstart) · [快捷键](#shortcuts) · [更新记录](docs/DESIGN.md#changes)

</div>

---

TabEx 在完整保留 **Windows 原生文件视图与右键生态** 的基础上，提供现代化的 Chrome 两层材质界面与高效的日常文件工作流。

> **v4.61 更新亮点**：新增**工时记录**——自动记下每天第一次解锁电脑的时间并算出几点可以下班，重启不会重置，满足工时弹窗提醒，可用日历查询并自动保存为 HTML / TXT，附图表月报和考勤检查（点左上角时钟按钮，默认关闭）。
>
> **v4.60**：标题栏的 CMD / PowerShell / Git Bash / 计算器恢复为四个独立按钮，一键打开，不再收进下拉菜单。
>
> **v4.59**：移除从未跑通的 GitHub Actions（CI 与发布校验），推送不再产生失败邮件，完整测试由本机 `3_release.bat` 执行；发布工具改为先建草稿、附件传完再正式发布。
>
> **v4.58**：打包拆成两个脚本——`2_build_exe.bat` 日常快速打包（不跑单元测试，约 1.5 分钟），`3_release.bat` 发布打包（全部单元测试 + 原生验收 + 签名）。
>
> **v4.57**：修复从设置窗口点「检查更新」时，「发现新版本」窗口被压在设置窗口下面、无法操作的问题，现在它会显示在最前面。
>
> **v4.56**：通过连续 5 小时原生长稳测试（18,001 秒 / 861 轮，私有内存增长 93.7 MB，句柄、GDI、线程无增长，心跳 P95 30 ms）；长稳报告在多小时运行时均匀保留全程采样，`soak_report.py` 按轮次计算内存斜率并标出采样缺口。包含 v4.55 的全部界面改进。
>
> **v4.55**：标题栏把四个终端 / 计算器按钮合并为一个分体按钮；工具菜单拆成「新建 / 文件操作 / 撤销 / 收集篮」四组；文件任务面板增加空状态、右键菜单和键盘操作（空格暂停、`Delete` 取消、回车打开位置），限速设置会被记住；同一标签可以排队多个后台任务；永久删除确认框默认选中「否」；设置窗口重新分组；“复制到…”不再因已有后台任务被拒绝，`Alt+Q` 取消当前标签的全部后台任务。修复：深色切到浅色后终端下拉菜单图标发白看不清；标签右键菜单的分组和关闭项补齐图标；工具等长菜单在屏幕放不下时改为上下滚动，不再分成两列。
>
> **v4.54**：**应用内下载和安装更新**。发布包经 Ed25519 签名清单和 SHA-256 双重校验；确认重启后自动替换，失败自动回滚，发布流程见 [RELEASING.md](docs/RELEASING.md)。**重新设计文件任务**：同名冲突对话框逐项对比大小和修改时间，可选「替换 / 跳过 / 保留两者 / 较新者替换」（被替换的文件进回收站）；后台任务支持暂停 / 继续、全局限速和剩余时间；**统一撤销**（`Alt+U`）覆盖复制、移动、重命名、移到回收站、新建和互换文件名，并可在「撤销历史」中任选一条撤销。
>
> **v4.53**：`Alt+Delete` 改为强制删除——不确认、不进回收站，自动清除只读 / 隐藏 / 系统属性，拒绝访问或被占用的项目只弹一次管理员授权并接管所有权后删除，仍被占用的登记为重启后删除，失败项列出占用程序；目录链接只删链接本身，驱动器根目录与系统目录拒绝删除。搜索窗口的区分大小写 / 全词匹配 / 正则 / Everything 与搜索类型常显在同一行，文件类型、范围、大小与修改时间收进“更多筛选”。
>
> **v4.52**：空格预览改为常驻预热进程（崩溃隔离保留，异常时自动回退），不再每次冷启动 Python/Qt；PDF 预览改为连续滚动（只渲染可见页及前后各 2 页，`Ctrl+滚轮` 缩放，`PageUp/PageDown` 整页翻）；复制 / 移动支持目录链接（Junction / 符号链接按链接本身重建，成环也不会无限递归）；系统内存占用 ≥ 85% 时提前休眠闲置后台标签；目录 watcher 生效时兜底扫描降到 60 秒一次；“关于”中显示启动各阶段耗时；清理 33 条被覆盖的重复译文并新增 GitHub Actions 持续集成。
>
> **v4.51**：截图工具栏改用统一线宽的矢量图标（不再依赖 Emoji 和符号字体）；标注变为可编辑对象（点选、拖动、改色改粗细、方向键微调、`Delete` 删除、双击改文字），支持撤销 / 重做，新增直线、折线箭头、荧光笔、高斯模糊和橡皮；选区支持边缘吸附（`Alt` 临时关闭）、`Shift` 定比例、固定比例和 X/Y/W/H 精确输入；输出可一键美化（留白 / 圆角 / 阴影 / 描边）；贴图可右键再次标注。空格预览支持 `Alt+←/→` 在同目录文件间切换（图片等可直接用方向键），统一的错误 / 空状态页提供“用默认程序打开 / 在文件夹中显示”，视频音频显示系统缩略图，CSV 表格点击表头可排序，窗口淑入动效并补全辅助功能名称。
>
> **v4.50**：截图改为 PixPin 式自动框选（悬停自动高亮最内层控件，滚轮 / ↑↓ 逐级扩到窗口、整屏，鼠标快速划过直接选整屏，`Ctrl+A` 全屏，方向键微调选区）；空格预览大幅增强文本兼容（UTF-8 / GBK / Big5 / Shift-JIS / UTF-16/32 自动识别，不再因编码或零星乱码无法打开），新增 CSV / TSV 表格、大日志末尾、`.gz` 文本、ODT / ODS / ODP、RTF、SQLite 结构与更多压缩包和代码类型预览。
>
> **v4.49**：全新应用图标（文件夹叠层加前进符号，按 16–256 px 共 11 个尺寸分档绘制并撑满格子，任务栏、标题栏、资源管理器及高 DPI 缩放下都清晰统一）、主窗口精简（实验性功能拆出独立模块并按需加载）、启动更轻；同时包含 v4.48 的 Chrome 式两层材质布局（单屏「标签栏 ↔ 胶囊地址栏 → 极简书签栏 → 文件列表」，分屏「全局书签栏 + 左右对称独立工作台」）、16 套内置主题（新增 **Alabaster** / **Obsidian Slate**）、全量弹窗 Fluent 统一重构、标题栏常驻拖动手柄与空白区拖拽、点击顶部内存/CPU 查看 Top 8 进程、面包屑中键新标签打开、一键交换左右分屏，以及 3 小时原生长期浸泡验证。详见 [更新记录](docs/DESIGN.md#changes)。

---

<a id="demos"></a>

## 功能演示

以下均为 **TabEx v4.49** 真实 Windows 界面录制（共 **11 项**，完整教程与维护方式见 [演示与维护指南](docs/FEATURE_DEMOS.md)）：

### 基础上手

**多标签浏览** — `Ctrl+T` 新建标签，在不同标签中同时保留多个目录，活动标签与下方胶囊地址栏无缝衔接。

![多标签浏览演示](docs/demos/tabs.gif)

<details>
<summary><b>标签基础操作</b>：拖拽排序、固定常用目录、关闭与恢复</summary>

拖动标签重排顺序；右键固定常用目录；`Ctrl+W`（或中键）关闭，`Ctrl+Shift+T` 恢复误关标签。

![标签基础操作演示](docs/demos/tab-basics.gif)

</details>

<details>
<summary><b>书签管理</b>：分类保存目录、实时筛选、书签栏一键打开</summary>

`Ctrl+D` 添加当前目录并可就地新建书签文件夹；在书签栏分类菜单中快速打开。

![书签管理演示](docs/demos/bookmarks.gif)

</details>

<details>
<summary><b>标题栏启动区</b>：拖入 EXE / 快捷方式，一键启动、排序和移除</summary>

将 `.exe` / `.lnk` / 脚本拖到标题栏启动区，左键启动、拖动排序、右键移除（不删除原文件）。

![标题栏启动区演示](docs/demos/launcher.gif)

</details>

<details>
<summary><b>文件夹拖入标签栏</b>：松开即在新标签打开</summary>

将文件夹或面包屑路径拖到标签栏即可新建标签打开；拖到已有分组上会自动加入该分组。

![文件夹拖入标签栏演示](docs/demos/folder-drop.gif)

</details>

### 效率工具

<details>
<summary><b>屏幕截图与标注</b>：选区、标注、撤销、长截图、悬浮贴图与离线 OCR</summary>

全局热键 `Ctrl+Alt+Z` 截图，支持窗口/控件吸附、矩形/箭头/马赛克/文字标注、长截图、历史图库与本地离线 OCR。

![屏幕截图演示](docs/demos/screenshot.gif)

</details>

<details>
<summary><b>文件内容搜索</b>：集成 ripgrep 与 Everything，实时过滤并预览匹配行</summary>

`Ctrl+F` 支持 Everything 毫秒级文件名检索与 ripgrep 流式内容搜索，支持正则、大小/时间/工程范围筛选及 VS Code 跳转。

![文件内容搜索演示](docs/demos/content-search.gif)

</details>

<details>
<summary><b>功能搜索与快速打开</b>：VS Code 式顶部输入，不翻菜单直达一切</summary>

`Ctrl+Shift+P` 模糊搜索并执行任意功能；`Ctrl+P` 在已开标签、书签、常用目录和最近关闭标签间秒切。

![功能搜索演示](docs/demos/command-palette.gif)

</details>

<details>
<summary><b>文件收集篮</b>：跨目录汇总引用、去重复制与 SHA-256 清单校验</summary>

从不同目录或搜索结果收集文件引用，自动去重后统一复制或导出/校验 SHA-256 交付清单；清空不删原文件。

![文件收集篮演示](docs/demos/file-basket.gif)

</details>

### 进阶功能

<details>
<summary><b>标签分组（F4）</b>：底部彩色细轨归类，平滑动画折叠或展开</summary>

`F4` 将当前标签及左侧连续未分组标签归为同组；点击组首胶囊以平滑动画折叠/展开，不关闭目录。

![标签分组演示](docs/demos/groups.gif)

</details>

<details>
<summary><b>左右分屏与同步导航（F3）</b>：对称双工作台，支持同步浏览与一键交换</summary>

`F3` 开启左右独立工作台，支持跨侧拖拽、同步浏览、目录差异比较及一键无损交换两侧。

![左右分屏与同步导航演示](docs/demos/split.gif)

</details>

---

<a id="features"></a>

## 核心功能

| 分类 | 核心能力 |
|---|---|
| **界面与主题** | Chrome 式两层材质布局、16 套内置主题（含 **Alabaster** / **Obsidian Slate**，支持跟随系统与实时预览）、现代 Fluent 字体与统一弹窗、常驻拖动手柄与空白区拖拽、右下角统一 Toast、中英文双语 |
| **标签与工作区** | 多标签 / 多行换行、独立历史、固定标签、底部彩色细轨分组（`F4`）、鼠标手势、会话自动恢复、命名工作区切换与撤销、后台标签自动休眠 |
| **分屏与导航** | 对称双工作台分屏（`F3` / `F6`）、一键交换左右分屏、同步浏览、目录差异比较；面包屑支持 `›` 同级下拉、中键新标签打开、`Ctrl+L` / `Alt+D` 聚焦补全、一键返回上级与复制路径 |
| **极速搜索与定位** | 内置 Everything CLI（毫秒级文件名搜索）与 ripgrep（流式内容搜索、行预览、工程忽略规则、常用搜索预设与结果即时过滤）；`Ctrl+P` 快速打开、`Ctrl+G` 当前目录定位、`Ctrl+J` 常用目录 |
| **文件与开发效率** | 多线程后台复制/删除与任务面板（暂停 / 限速 / 剩余时间）、同名冲突对比与替换、统一撤销与撤销历史、批量重命名（正则/模板/一键预设）、快速新建文件/文件夹、两文件互换名称（`Alt+A`）、跨侧复制/移动与撤销、文件夹大小统计、文件收集篮与 SHA-256 校验 |
| **预览、截图与工具** | 空格键快速预览（代码高亮、Markdown、图片、压缩包、BIN/S19/HEX 固件，按需安装 PDF/Office）；全局截图（标注/长截图/贴图/历史图库/按需离线 OCR）；内置终端/Git 摘要/TortoiseGit/外部工具；点击顶部内存/CPU 查看 Top 8 进程；[工时记录](docs/DESIGN.md#worktime)（自动计算下班时间、按月查询） |

> 详细用法与高级选项（如按需组件、可选工具、网络断线提示、崩溃诊断包等）请查阅 [设计文档与详细手册](docs/DESIGN.md#usage)。

---

<a id="quickstart"></a>

## 快速开始

### 1. 直接运行发布版（推荐）

1. 前往 [Releases](https://github.com/caojinyuan/TabEx/releases/latest) 下载最新版 **`TabEx.zip`**。
2. 解压至任意可写目录，双击 **`TabEx\TabEx.exe`** 启动（无需安装 Python，保持 `TabEx.exe` 与 `TabEx_internal\` 同级）。

### 2. 从源码运行 / 自行打包

```bat
:: 首次运行自动准备项目内 Python 3.13 环境与依赖
0_install_requirements.bat

:: 启动 TabEx
1_run_TabEx.bat

:: 日常快速打包：不跑单元测试，只做几秒原生冒烟检查（生成 TabEx.exe、TabEx_internal\ 与 TabEx.zip）
2_build_exe.bat

:: 发布打包：依赖检查 + 全部单元测试 + 原生验收 + 发布签名（发布前必须用这个）
3_release.bat
```

> **可选能力**：[Everything](https://www.voidtools.com/)（全盘文件名加速）、VS Code / WinMerge / TortoiseGit 按需自行安装；**离线 OCR** 与 **PDF / Office 预览** 可在「设置 → 工具集成」按需安装，核心包默认保持轻量。

---

<a id="shortcuts"></a>

## 常用快捷键

> 以下均为默认按键，可在「设置 → 手势与快捷键」中自由修改或停用。

| 快捷键 | 功能 | 快捷键 | 功能 |
|---|---|---|---|
| `Ctrl+T` / `Ctrl+W` | 新建 / 关闭标签页 | `Ctrl+Shift+T` | 恢复最近关闭的标签页 |
| `Ctrl+Shift+D` | 复制当前标签页 | `Ctrl+1`…`9` | 切换到第 1–8 / 最后一个标签 |
| `Ctrl+L` / `Alt+D` | 聚焦并编辑地址栏 | `Alt+←` / `Alt+→` / `Alt+↑` | 后退 / 前进 / 返回上级 |
| `F3` / `F6` | 开启或关闭分屏 / 切换活动侧 | `F4` | 插入或取消标签分组 |
| `Ctrl+P` | 快速打开（标签/书签/常用目录） | `Ctrl+Shift+P` | 查找功能（命令面板） |
| `Ctrl+F` / `Ctrl+G` | 搜索文件 / 当前目录定位 | `Ctrl+D` / `Ctrl+J` | 添加书签 / 常用目录 |
| `Space` | 空格预览选中文件 | `Ctrl+Alt+Z` | 全局屏幕截图 |
| `Alt+C` / `Alt+V` | 后台复制 / 后台粘贴 | `Alt+A` / `Alt+Q` | 互换两文件名 / 取消文件任务 |
| `Alt+Z` / `Alt+X` | 复制选中文件名 / 完整路径 | `Alt+Delete` | 强制删除（不确认、跳过回收站，需要时只弹一次管理员授权） |
| `Alt+U` | 撤销上次文件操作（复制 / 移动 / 重命名 / 回收 / 新建） | | |

---

<a id="data"></a>

## 配置、日志与文档

- **配置目录**：`TabEx_config/`（`config.json`、`bookmarks.json`、`frequent_dirs.json`、`worktime.json`、截图历史），默认位于程序同级目录；通过「工具 → 关于 TabEx」查看实际路径。
- **日志与诊断**：`TabEx_logs/`，遇到异常可通过「工具 → 导出崩溃诊断包...」导出脱敏包后前往 [Issues](https://github.com/caojinyuan/TabEx/issues) 反馈。
- **更多文档**：[功能演示维护指南](docs/FEATURE_DEMOS.md) · [详细用法与架构设计](docs/DESIGN.md) · [发布流程与签名](docs/RELEASING.md) · [更新记录](docs/DESIGN.md#changes)

