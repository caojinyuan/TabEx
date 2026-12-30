"""颜色主题：参照 VS Code 的主题注册表、样式表换色、Qt 调色板与 Windows 原生深色（标题栏、资源管理器视图、原生菜单）。

样式表与自绘颜色一律按浅色主题书写：
- `@令牌`（如 `background: @statusbar-bg`）取当前主题的界面配色，用于标题栏、标签、状态栏等主框架；
- 其余字面颜色由 qss()/fg()/bg()/line() 按用途换算到当前主题（Light Modern、Light+ 保持原样）；
  带强调色板的深色主题（如 Monokai Black）把彩色文字换成色板里色相最近的颜色，红绿蓝等含义不变。
bind_style() 记录原文，切换主题时由 set_theme() 统一重新换算。"""

import ctypes
import ctypes.wintypes
import os
from pathlib import Path
import re
import sys
import tempfile
from functools import lru_cache

from PyQt5.QtCore import QPointF, QRect, QRectF, QSize, Qt
from PyQt5.QtGui import QColor, QFont, QFontDatabase, QPainter, QPalette, QPen
from PyQt5.QtWidgets import (QApplication, QPlainTextEdit, QProxyStyle, QStyle, QStyleOptionButton,
                             QStyleOptionMenuItem, QTextEdit, QToolTip, QWidget)

from .debuglog import debug_print
from .i18n import tr


_STYLE_PROPERTY = 'tabexThemeCss'
_FRAME_PROPERTY = 'tabexDarkFrame'
_CAPTION_PROPERTY = 'tabexCaptionTheme'
# 原生资源管理器视图只有两种固定底色，主题色调靠叠加半透明层实现
_NATIVE_VIEW_DARK = (25, 25, 25)
_NATIVE_VIEW_LIGHT = (255, 255, 255)


def _rgba(value):
    """'#RGB'、'#RRGGBB' 或 VS Code 写法的 '#RRGGBBAA' -> (r, g, b, a)。"""
    text = value.lstrip('#')
    if len(text) == 3:
        text = ''.join(char * 2 for char in text)
    red, green, blue = (int(text[index:index + 2], 16) for index in (0, 2, 4))
    return red, green, blue, int(text[6:8], 16) if len(text) == 8 else 255


def _hex(red, green, blue, alpha=255):
    red, green, blue, alpha = (max(0, min(255, int(round(value)))) for value in (red, green, blue, alpha))
    return f'#{red:02X}{green:02X}{blue:02X}' + ('' if alpha == 255 else f'{alpha:02X}')


def _mix(first, second, amount):
    """按 amount（0 为 first，1 为 second）混合两种颜色，结果不透明。"""
    start, end = _rgba(first), _rgba(second)
    return _hex(*(start[index] + (end[index] - start[index]) * amount for index in range(3)))


def _alpha(value, alpha):
    return _hex(*_rgba(value)[:3], alpha)


def _lightness(value):
    red, green, blue, _alpha_value = _rgba(value)
    return (max(red, green, blue) + min(red, green, blue)) / 510.0


def _luminance(value):
    linear = [channel / 12.92 if channel <= 0.03928 else ((channel + 0.055) / 1.055) ** 2.4
              for channel in (component / 255.0 for component in _rgba(value)[:3])]
    return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]


def _contrast(first, second):
    """WCAG 对比度（1–21）。"""
    high, low = sorted((_luminance(first), _luminance(second)), reverse=True)
    return (high + 0.05) / (low + 0.05)


def _separator(base, toward, target=1.9):
    """从 base 向 toward 逐步混合，直到与 base 的对比度达到 target：各主题的分隔线同样清楚。"""
    for step in range(1, 21):
        color = _mix(base, toward, step / 20.0)
        if _contrast(color, base) >= target:
            return color
    return toward


def _neutral_offset(editor):
    """主题底色与同亮度纯灰的 RGB 差值：中性灰加上它即带上主题色调。"""
    red, green, blue, _alpha_value = _rgba(editor)
    gray = round(_lightness(editor) * 255)
    return red - gray, green - gray, blue - gray


def _dark_remap(editor, **params):
    """深色主题的字面颜色换算参数：浅色背景按亮度反转到以 editor 为底的深色区间。

    accents 为强调色板时，彩色文字不再按亮度换算，而是取色板中色相最近的颜色。"""
    base = _lightness(editor)
    remap = dict(mode='dark', base=base, offset=_neutral_offset(editor), bg_gain=1.05, bg_cap=0.45,
                 line_gain=1.25, line_floor=base + 0.12, line_cap=0.5, fg_top=0.95, fg_gain=0.8,
                 fg_tint=0.35, contrast_line=None, accents=())
    remap.update(params)
    return remap


def _light_remap(editor, **params):
    """带色调或高对比度的浅色主题：白底换成 editor，compress<1 时浅灰更接近白，fg_scale<1 时文字更深。"""
    remap = dict(mode='light', scale=_lightness(editor), offset=_neutral_offset(editor), compress=1.0,
                 fg_scale=1.0, fg_tint=0.5, contrast_line=None)
    remap.update(params)
    return remap


def _complete_colors(dark, prominent, colors):
    """按 VS Code 的默认规则补齐未单独指定的界面令牌。"""
    tokens = dict(colors)
    put = tokens.setdefault
    put('chrome-fg', tokens['fg'])
    put('fg-disabled', _mix(tokens['fg-muted'], tokens['editor-bg'], 0.45))
    put('link-fg', tokens['focus-border'])
    put('icon-fg', tokens['chrome-fg'])
    put('titlebar-bg', tokens['chrome-bg'])
    put('titlebar-fg', tokens['chrome-fg'])
    put('titlebar-border', tokens['chrome-border'])
    put('resource-chip-bg', _mix(tokens['titlebar-bg'], tokens['titlebar-fg'], 0.08))
    put('window-border', None)  # Windows 11 系统窗口边框色；None 为系统默认
    put('toolbar-hover-bg', '#5A5D5E50' if dark else '#B8B8B850')
    put('toolbar-active-bg', '#63666780' if dark else '#A6A6A680')
    put('toolbar-checked-bg', _alpha(tokens['focus-border'], 0x40))
    put('toolbar-checked-border', tokens['focus-border'])
    put('cc-bg', '#FFFFFF0D' if dark else '#0000000A')
    put('cc-hover-bg', '#FFFFFF1A' if dark else '#00000014')
    put('cc-fg', tokens['titlebar-fg'])
    put('cc-border', _alpha(tokens['titlebar-fg'], 0x33))
    put('tab-bar-bg', tokens['chrome-bg'])
    put('tab-active-bg', tokens['editor-bg'])
    put('tab-selected-bg', _mix(tokens['tab-active-bg'], '#FFFFFF', 0.16) if dark else tokens['tab-active-bg'])
    put('toolbar-surface-bg', tokens['tab-selected-bg'])
    put('tab-selected-border', _mix(tokens['tab-selected-bg'], '#FFFFFF', 0.28) if dark
        else _mix(tokens['chrome-border'], '#000000', 0.16))
    put('tab-active-fg', tokens['fg'])
    put('tab-selected-fg', '#FFFFFF' if dark else _mix(tokens['tab-active-fg'], '#000000', 0.45))
    put('tab-active-icon-fg', tokens['tab-active-fg'] if dark else None)
    put('surface-card', _mix(tokens['editor-bg'], tokens['chrome-bg'], 0.65))
    put('dialog-bg', tokens['editor-bg'])
    put('drag-grip-fg', _mix(tokens['titlebar-fg'], tokens['titlebar-bg'], 0.58))
    put('pathbar-bg', _mix(tokens['toolbar-surface-bg'], '#000000', 0.30) if dark
        else _mix(tokens['toolbar-surface-bg'], tokens['tab-bar-bg'], 0.58))
    put('pathbar-border', _mix(tokens['toolbar-surface-bg'], tokens['fg'], 0.16) if dark
        else _mix(tokens['toolbar-surface-bg'], tokens['fg'], 0.12))
    put('tab-inactive-bg', tokens['tab-bar-bg'])
    put('tab-inactive-fg', tokens['fg-muted'])
    put('tab-hover-bg', tokens['editor-bg'] if dark else tokens['tab-active-bg'])
    put('tab-border', tokens['chrome-border'])
    put('tab-active-outline', '#F04438')
    put('tab-separator', tokens['tab-border'] if _contrast(tokens['tab-border'], tokens['tab-inactive-bg']) >= 1.9
        else _separator(tokens['tab-inactive-bg'], tokens['fg']))
    put('tab-active-border-top', tokens['focus-border'])
    put('tab-selected-accent', tokens['tab-active-border-top'])
    put('tab-unfocused-border-top', _mix(tokens['fg-muted'], tokens['tab-active-bg'], 0.4))
    put('tab-unfocused-active-fg', _mix(tokens['tab-active-fg'], tokens['tab-active-bg'], 0.3))
    put('crumb-fg', tokens['fg-muted'])
    put('crumb-separator-fg', tokens['crumb-fg'])
    put('crumb-active-fg', tokens['fg'])
    put('crumb-hover-bg', tokens['toolbar-hover-bg'])
    put('pane-inactive-border', _mix(tokens['fg-muted'], tokens['editor-bg'], 0.45))
    put('statusbar-bg', tokens['chrome-bg'])
    put('statusbar-fg', tokens['fg'])
    put('statusbar-border', tokens['chrome-border'])
    put('statusbar-emphasis-fg', tokens['statusbar-fg'] if prominent else tokens['link-fg'])
    # 状态栏按钮底下是标签页背景，悬停色必须不透明
    put('statusbar-hover-bg', _mix(tokens['statusbar-bg'], '#FFFFFF' if dark or prominent else '#000000', 0.12))
    put('input-bg', _mix(tokens['editor-bg'], '#FFFFFF', 0.08) if dark else '#FFFFFF')
    put('input-fg', tokens['fg'])
    put('input-border', tokens['chrome-border'])
    # 输入框、按钮、勾选框的外框（Fusion 绘制的控件）；浅色主题沿用 Fusion 自己的外框（None）
    put('control-border', tokens['input-border'] if dark else None)
    put('input-placeholder', tokens['fg-muted'])
    put('button-bg', tokens['focus-border'])
    put('button-fg', '#FFFFFF')
    put('button-hover-bg', tokens['button-bg'])
    put('menu-bg', tokens['editor-bg'])
    put('menu-fg', tokens['fg'])
    put('menu-border', tokens['chrome-border'])
    put('menu-selection-bg', tokens['focus-border'])
    put('menu-selection-fg', '#FFFFFF')
    put('menu-selection-border', tokens['menu-selection-bg'])
    put('menu-separator', tokens['menu-border'])
    put('list-hover-bg', '#FFFFFF12' if dark else '#0000000A')
    put('list-active-bg', tokens['menu-selection-bg'])
    put('list-active-fg', tokens['menu-selection-fg'])
    put('list-active-border', tokens['list-active-bg'])
    put('list-highlight-fg', tokens['link-fg'])
    put('list-active-highlight-fg', tokens['list-highlight-fg'])
    # 设置导航、下拉列表和勾选框的选中态：中性色，与标题栏图标和当前标签一致，强调色只留给主按钮和焦点框
    put('choice-active-bg', tokens['tab-selected-bg'] if dark else _mix(tokens['editor-bg'], tokens['fg'], 0.10))
    put('choice-active-fg', tokens['tab-selected-fg'])
    put('choice-active-border', tokens['choice-active-bg'])
    put('check-active-bg', tokens['fg'])
    put('check-active-fg', tokens['editor-bg'])
    put('widget-bg', tokens['menu-bg'])
    put('widget-fg', tokens['fg'])
    put('widget-border', tokens['menu-border'])
    put('widget-shadow', '#0000005C' if dark else '#00000029')
    put('picker-group-fg', tokens['list-highlight-fg'])
    put('picker-group-border', tokens['menu-separator'])
    put('keybinding-bg', '#8080802B' if dark else '#DDDDDD66')
    put('keybinding-fg', tokens['fg'])
    put('keybinding-border', '#33333399' if dark else '#CCCCCC66')
    put('keybinding-bottom-border', '#44444499' if dark else '#BBBBBB66')
    put('scrollbar-bg', '#79797966' if dark else '#64646466')
    put('scrollbar-hover-bg', '#646464B3')
    put('scrollbar-active-bg', '#BFBFBF66' if dark else '#00000099')
    put('tooltip-bg', tokens['widget-bg'])
    put('tooltip-fg', tokens['widget-fg'])
    put('tooltip-border', tokens['widget-border'])
    put('sash-hover', tokens['focus-border'])
    put('selection-bg', '#264F78' if dark else '#ADD6FF')
    put('selection-fg', '#FFFFFF' if dark else '#000000')
    put('palette-window', tokens['editor-bg'])
    put('palette-base', tokens['chrome-bg'] if dark else '#FFFFFF')
    put('palette-alt-base', _mix(tokens['palette-base'], tokens['fg'], 0.05))
    put('palette-button', tokens['input-bg'])
    return tokens


class ColorTheme:
    """一个颜色主题：界面令牌、字面颜色换算参数，以及原生视图上的叠色。"""

    def __init__(self, theme_id, label, kind, colors, remap=None, native_style=False, high_contrast=False,
                 prominent_statusbar=False, tint_view=False):
        self.id = theme_id
        self.label = label
        self.kind = kind
        self.dark = kind == 'dark'
        self.high_contrast = high_contrast
        self.native_style = native_style  # 沿用系统控件风格和调色板（Light Modern / Light+）
        self.prominent_statusbar = prominent_statusbar  # 状态栏是强调色底，彩色文字统一改用状态栏前景色
        self.remap = remap
        self.colors = _complete_colors(self.dark, prominent_statusbar, colors)
        self.view_tint = self._view_tint() if tint_view else None

    @property
    def group(self):
        return 'hc' if self.high_contrast else self.kind

    def _view_tint(self, max_alpha=0.32):
        """把原生视图的固定底色调成主题底色的叠加色 (r, g, b, a)；透明度不超过 max_alpha，避免文字发灰。"""
        native = _NATIVE_VIEW_DARK if self.dark else _NATIVE_VIEW_LIGHT
        target = _rgba(self.colors['editor-bg'])[:3]
        need = 0.0
        for wanted, base in zip(target, native):
            if wanted > base:
                need = max(need, (wanted - base) / (255.0 - base))
            elif wanted < base:
                need = max(need, (base - wanted) / float(base))
        alpha = min(max_alpha, need)
        if alpha < 0.02:
            return None
        channels = [(wanted - (1.0 - alpha) * base) / alpha for wanted, base in zip(target, native)]
        return tuple(max(0, min(255, int(round(value)))) for value in channels) + (int(round(alpha * 255)),)


# Monokai 原色：粉（关键字）、橙（参数）、黄（字符串）、绿（函数名）、青（类型）、紫（常量）
_MONOKAI_ACCENTS = ('#F92672', '#FD971F', '#E6DB74', '#A6E22E', '#66D9EF', '#AE81FF')
# Monokai 注释色：Monokai Black 的输入框、按钮、勾选框及样式表里的浅灰边框统一用它，黑底和深灰底上对比度都 ≥3:1
_MONOKAI_COMMENT = '#75715E'

_THEMES = {theme.id: theme for theme in (
    ColorTheme('light', 'Light Modern', 'light', {
        'editor-bg': '#FFFFFF', 'fg': '#3B3B3B', 'fg-muted': '#596970', 'focus-border': '#087F75',
        'dialog-bg': '#F3F6F7', 'surface-card': '#FFFFFF', 'link-fg': '#076F68',
        'toolbar-hover-bg': '#DDEBE9', 'toolbar-active-bg': '#CBE3DF',
        'choice-active-fg': '#075C55',
        'selection-bg': '#CBEAE5', 'selection-fg': '#093C39',
        'chrome-bg': '#F3F4F6', 'chrome-border': '#E2E5EB', 'titlebar-bg': '#ECEFF4',
        'titlebar-fg': '#1E1E1E', 'icon-fg': None, 'titlebar-border': '#ECEFF4',
        'tab-bar-bg': '#ECEFF4', 'tab-selected-bg': '#FFFFFF', 'toolbar-surface-bg': '#FFFFFF',
        'tab-selected-border': '#D5DAE3', 'tab-selected-fg': '#14171F',
        'tab-inactive-fg': '#5B616C', 'input-border': '#CFD4DD', 'input-placeholder': '#767C87',
        'button-hover-bg': '#056960', 'menu-bg': '#FFFFFF', 'menu-border': '#D5DAE2', 'menu-separator': '#E8EBF0',
        'menu-selection-bg': '#E1F2EF', 'menu-selection-fg': '#084A45', 'choice-active-bg': '#DDF1EE',
        'list-hover-bg': '#EDF6F5', 'list-active-bg': '#DDF1EE', 'list-active-fg': '#093C39',
        'list-active-border': '#087F75', 'list-highlight-fg': '#076F68', 'widget-bg': '#FAFAFC',
        'widget-border': '#DCE0E8', 'tooltip-border': '#CFD4DD',
    }, native_style=True),
    ColorTheme('alabaster', 'Alabaster', 'light', {
        'editor-bg': '#FFFFFF', 'fg': '#1E232B', 'fg-muted': '#646C79', 'focus-border': '#2563EB',
        'chrome-bg': '#F5F6F8', 'chrome-border': '#E3E7EE', 'titlebar-bg': '#E4E8F0',
        'titlebar-fg': '#181C24', 'titlebar-border': '#E4E8F0', 'tab-bar-bg': '#E4E8F0',
        'tab-selected-bg': '#FFFFFF', 'toolbar-surface-bg': '#FFFFFF',
        'tab-selected-border': '#D0D6E2', 'tab-selected-fg': '#0F172A',
        'tab-inactive-fg': '#555E6C', 'link-fg': '#1D4ED8', 'input-bg': '#FFFFFF',
        'input-border': '#CFD6E2', 'input-placeholder': '#7B8494', 'button-bg': '#2563EB',
        'button-hover-bg': '#1D4ED8', 'menu-bg': '#FFFFFF', 'menu-border': '#D5DCE6',
        'menu-selection-bg': '#EBF2FF', 'menu-selection-fg': '#1E3A8A', 'menu-selection-border': '#BFDBFE',
        'menu-separator': '#E8ECF2', 'list-hover-bg': '#F3F5F8', 'list-active-bg': '#E8F0FE',
        'list-active-fg': '#1E3A8A', 'list-active-border': '#2563EB', 'list-highlight-fg': '#1D4ED8',
        'widget-bg': '#FFFFFF', 'widget-border': '#D8DFEA', 'selection-bg': '#DBEAFE',
        'selection-fg': '#1E3A8A', 'palette-window': '#F8F9FB', 'palette-base': '#FFFFFF',
        'palette-button': '#F3F5F8',
    }, remap=_light_remap('#FFFFFF')),
    ColorTheme('light_plus', 'Light+', 'light', {
        'editor-bg': '#FFFFFF', 'fg': '#616161', 'fg-muted': '#717171', 'focus-border': '#0090F1',
        'chrome-bg': '#F3F3F3', 'chrome-border': '#E7E7E7', 'icon-fg': None, 'titlebar-bg': '#DDDDDD',
        'titlebar-fg': '#333333', 'titlebar-border': '#DDDDDD', 'tab-inactive-bg': '#ECECEC',
        'tab-active-fg': '#333333', 'tab-inactive-fg': '#6F6F6F', 'tab-border': '#F3F3F3',
        'tab-active-border-top': '#007ACC', 'tab-hover-bg': '#F6F6F6', 'statusbar-bg': '#007ACC',
        'statusbar-fg': '#FFFFFF', 'statusbar-border': '#007ACC', 'link-fg': '#006AB1',
        'input-border': '#CECECE', 'input-placeholder': '#767676', 'button-bg': '#007ACC',
        'button-hover-bg': '#0062A3', 'menu-bg': '#FFFFFF', 'menu-fg': '#333333', 'menu-border': '#D4D4D4',
        'menu-selection-bg': '#0060C0', 'menu-separator': '#D4D4D4', 'list-hover-bg': '#E8E8E8',
        'list-active-bg': '#0060C0', 'list-active-fg': '#FFFFFF', 'list-highlight-fg': '#0066BF',
        'list-active-highlight-fg': '#BBE7FF', 'widget-bg': '#F3F3F3', 'widget-fg': '#616161',
        'widget-border': '#C8C8C8', 'picker-group-border': '#CCCEDB',
    }, native_style=True, prominent_statusbar=True),
    ColorTheme('explorer_light', 'Explorer Light', 'light', {
        'editor-bg': '#F8F8F8', 'fg': '#25282C', 'fg-muted': '#646970', 'focus-border': '#B8440B',
        'chrome-bg': '#F0F0F0', 'chrome-border': '#DEDEDE', 'titlebar-bg': '#F0F0F0',
        'tab-active-outline': '#DEDEDE',
        'link-fg': '#A83D09', 'input-bg': '#E7E7E7', 'input-border': '#D4D4D4',
        'button-bg': '#A83D09', 'button-hover-bg': '#8F3307',
        'menu-bg': '#F8F8F8', 'menu-border': '#DADADA', 'menu-selection-bg': '#E9E9E9',
        'menu-selection-fg': '#25282C', 'list-hover-bg': '#EDEDED', 'list-active-bg': '#F4E2DA',
        'list-active-fg': '#25282C', 'list-active-border': '#B8440B', 'list-highlight-fg': '#A83D09',
        'widget-bg': '#F8F8F8', 'widget-border': '#DEDEDE', 'selection-bg': '#F4E2DA',
        'selection-fg': '#25282C', 'palette-window': '#F8F8F8', 'palette-base': '#FFFFFF',
        'palette-button': '#EAEAEA',
    }, remap=_light_remap('#F8F8F8')),
    ColorTheme('solarized_light', 'Solarized Light', 'light', {
        'editor-bg': '#FDF6E3', 'fg': '#53686F', 'fg-muted': '#6C8389', 'focus-border': '#B49471',
        'chrome-bg': '#EEE8D5', 'chrome-border': '#DDD6C1', 'tab-bar-bg': '#D9D2C2',
        'tab-inactive-bg': '#D3CBB7', 'tab-active-fg': '#073642', 'tab-inactive-fg': '#586E75',
        'tab-border': '#DDD6C1', 'tab-active-border-top': '#B58900', 'tab-hover-bg': '#E6DFCB',
        'link-fg': '#268BD2', 'input-bg': '#FDF6E3', 'input-border': '#D3CBB7', 'input-placeholder': '#839496',
        'button-bg': '#AC9D57', 'button-hover-bg': '#9B8D4E', 'menu-bg': '#EEE8D5', 'menu-border': '#D3CBB7',
        'menu-selection-bg': '#DFCA88', 'menu-selection-fg': '#4F4F4F', 'menu-separator': '#D3CBB7',
        'list-hover-bg': '#DFCA8844', 'list-active-bg': '#DFCA88', 'list-active-fg': '#4F4F4F',
        'list-highlight-fg': '#B58900', 'list-active-highlight-fg': '#8A6900', 'widget-bg': '#EEE8D5',
        'widget-border': '#D3CBB7', 'picker-group-fg': '#2AA198', 'selection-bg': '#DFCA88',
        'selection-fg': '#4F4F4F', 'palette-window': '#EEE8D5', 'palette-base': '#FDF6E3',
        'palette-button': '#E6DFC8', 'statusbar-emphasis-fg': '#1A6BA0',
    }, remap=_light_remap('#FDF6E3'), tint_view=True),
    ColorTheme('dark', 'Dark Modern', 'dark', {
        'editor-bg': '#1F1F1F', 'fg': '#E3E8EA', 'fg-muted': '#A6B1B8', 'focus-border': '#59CDBE',
        'chrome-bg': '#15171B', 'chrome-border': '#343B40', 'link-fg': '#6EDACB',
        'dialog-bg': '#171B1E', 'surface-card': '#21272B', 'toolbar-hover-bg': '#293D3E',
        'toolbar-active-bg': '#304F4D', 'choice-active-bg': '#304041', 'choice-active-fg': '#C5F4ED',
        'titlebar-bg': '#121317', 'titlebar-border': '#121317', 'tab-bar-bg': '#121317',
        'tab-selected-bg': '#323640', 'toolbar-surface-bg': '#323640',
        'tab-selected-border': '#555C6E', 'tab-selected-fg': '#FFFFFF',
        'input-bg': '#22242A', 'input-border': '#383B44', 'input-placeholder': '#8E939E',
        'button-bg': '#08796F', 'button-hover-bg': '#08685F', 'menu-bg': '#202629',
        'menu-border': '#394146', 'menu-separator': '#323A40', 'menu-selection-bg': '#23423F',
        'menu-selection-fg': '#D3FCF5', 'menu-selection-border': '#30534F',
        'list-hover-bg': '#293538', 'list-active-bg': '#23423F', 'list-active-fg': '#FFFFFF',
        'list-active-border': '#4FB6A8', 'list-highlight-fg': '#6EDACB', 'widget-bg': '#202629',
        'widget-border': '#343740', 'tooltip-bg': '#1E2025', 'tooltip-border': '#3A3E48',
        'picker-group-fg': '#6EDACB', 'picker-group-border': '#343740', 'palette-window': '#1F1F1F',
        'palette-base': '#17181B', 'palette-alt-base': '#23252A', 'palette-button': '#2B2D34',
        'selection-bg': '#21524E',
    }, remap=_dark_remap('#1F1F1F')),
    ColorTheme('obsidian', 'Obsidian Slate', 'dark', {
        'editor-bg': '#181A1F', 'fg': '#E2E6EE', 'fg-muted': '#8890A0', 'focus-border': '#7C9BFF',
        'chrome-bg': '#111318', 'chrome-border': '#2B303D', 'titlebar-bg': '#0D0F14',
        'titlebar-border': '#0D0F14', 'tab-bar-bg': '#0D0F14',
        'tab-selected-bg': '#2B303E', 'toolbar-surface-bg': '#2B303E',
        'tab-selected-border': '#4E576E', 'tab-selected-fg': '#FFFFFF',
        'link-fg': '#8CA8FF', 'input-bg': '#1B1E26', 'input-border': '#323846',
        'input-placeholder': '#7E8696', 'button-bg': '#4B6CF7', 'button-hover-bg': '#5E7CFA',
        'menu-bg': '#1B1E25', 'menu-border': '#313644', 'menu-selection-bg': '#2A3347',
        'menu-selection-fg': '#FFFFFF', 'menu-selection-border': '#47577A', 'menu-separator': '#282D38',
        'list-hover-bg': '#232731', 'list-active-bg': '#283349', 'list-active-fg': '#FFFFFF',
        'list-active-border': '#7C9BFF', 'list-highlight-fg': '#98B2FF',
        'widget-bg': '#1B1E25', 'widget-border': '#313644', 'tooltip-bg': '#1A1D24',
        'tooltip-border': '#363C4C', 'picker-group-fg': '#98B2FF', 'picker-group-border': '#2C313E',
        'palette-window': '#181A1F', 'palette-base': '#121418', 'palette-alt-base': '#1E2128',
        'palette-button': '#252933', 'selection-bg': '#2F436E', 'selection-fg': '#FFFFFF',
    }, remap=_dark_remap('#181A1F')),
    ColorTheme('explorer_dark', 'Explorer Dark', 'dark', {
        'editor-bg': '#151618', 'fg': '#D4D7DC', 'fg-muted': '#969AA3', 'focus-border': '#F68A3C',
        'chrome-bg': '#101113', 'chrome-border': '#292A2D', 'titlebar-bg': '#101113',
        'titlebar-border': '#101113', 'tab-bar-bg': '#101113',
        'tab-active-bg': '#252629', 'tab-selected-bg': '#30333B', 'toolbar-surface-bg': '#30333B',
        'tab-selected-border': '#555A66', 'tab-selected-fg': '#FFFFFF', 'tab-active-outline': '#343538',
        'link-fg': '#F99A58', 'input-bg': '#222326', 'input-border': '#38393C',
        'button-bg': '#A83D09', 'button-hover-bg': '#8F3307',
        'menu-bg': '#202124', 'menu-border': '#37383B', 'menu-selection-bg': '#323336',
        'menu-selection-fg': '#F2F2F2', 'list-hover-bg': '#292A2D', 'list-active-bg': '#303134',
        'list-active-fg': '#F2F2F2', 'list-active-border': '#F68A3C', 'list-highlight-fg': '#F99A58',
        'widget-bg': '#202124', 'widget-border': '#303134', 'selection-bg': '#303134',
        'selection-fg': '#F2F2F2', 'palette-window': '#151618', 'palette-base': '#101113',
        'palette-button': '#242528',
    }, remap=_dark_remap('#151618')),
    ColorTheme('dark_plus', 'Dark+', 'dark', {
        'editor-bg': '#1E1E1E', 'fg': '#CCCCCC', 'fg-muted': '#9D9D9D', 'focus-border': '#007FD4',
        'chrome-bg': '#252526', 'chrome-border': '#333333', 'titlebar-bg': '#3C3C3C',
        'titlebar-border': '#3C3C3C', 'tab-inactive-bg': '#2D2D2D',
        'tab-inactive-fg': '#969696', 'tab-border': '#252526', 'tab-active-border-top': '#007ACC',
        'tab-hover-bg': '#323233', 'statusbar-bg': '#007ACC', 'statusbar-fg': '#FFFFFF',
        'statusbar-border': '#007ACC', 'link-fg': '#3794FF', 'input-bg': '#3C3C3C', 'input-border': '#3C3C3C',
        'input-placeholder': '#A6A6A6', 'button-bg': '#0E639C', 'button-hover-bg': '#1177BB',
        'menu-bg': '#252526', 'menu-border': '#454545', 'menu-selection-bg': '#04395E', 'menu-separator': '#606060',
        'list-hover-bg': '#2A2D2E', 'list-active-bg': '#04395E', 'list-active-fg': '#FFFFFF',
        'list-highlight-fg': '#2AAAFF', 'widget-bg': '#252526', 'widget-border': '#454545',
        'picker-group-fg': '#3794FF', 'picker-group-border': '#3F3F46', 'palette-window': '#252526',
        'palette-base': '#1E1E1E', 'palette-alt-base': '#2A2A2A', 'palette-button': '#3A3D41',
    }, remap=_dark_remap('#1E1E1E'), prominent_statusbar=True),
    ColorTheme('gray', 'Gray', 'dark', {
        'editor-bg': '#404040', 'fg': '#E8E8E8', 'fg-muted': '#B4B4B4', 'focus-border': '#4A9EFF',
        'chrome-bg': '#383838', 'chrome-border': '#4F4F4F',
        'input-bg': '#4A4A4A', 'input-border': '#5A5A5A', 'input-placeholder': '#9A9A9A',
        'button-bg': '#2F6FDB', 'button-hover-bg': '#3A7BE6', 'menu-bg': '#3A3A3A', 'menu-border': '#555555',
        'menu-selection-bg': '#2F6FDB', 'menu-separator': '#555555', 'list-hover-bg': '#FFFFFF14',
        'list-active-bg': '#2F5A8F', 'list-active-fg': '#FFFFFF', 'list-highlight-fg': '#7CC0FF',
        'widget-bg': '#3A3A3A', 'widget-border': '#555555', 'widget-shadow': '#00000066',
        'tooltip-bg': '#4A4A4A', 'tooltip-border': '#606060', 'scrollbar-bg': '#9E9E9E66',
        'scrollbar-hover-bg': '#B0B0B0A0', 'scrollbar-active-bg': '#D0D0D080', 'palette-window': '#404040',
        'palette-base': '#383838', 'palette-alt-base': '#444444', 'palette-button': '#4C4C4C',
        'selection-bg': '#2F6FDB', 'statusbar-emphasis-fg': '#7CC0FF',
    }, remap=_dark_remap('#404040', base=0.25, bg_gain=0.95, bg_cap=0.5, line_floor=0.38, line_cap=0.58),
        tint_view=True),
    ColorTheme('monokai', 'Monokai', 'dark', {
        'editor-bg': '#272822', 'fg': '#F8F8F2', 'fg-muted': '#A59F85', 'focus-border': '#99947C',
        'chrome-bg': '#1E1F1C', 'chrome-border': '#34352F', 'link-fg': '#66D9EF', 'tab-inactive-bg': '#34352F',
        'tab-inactive-fg': '#CCCCC7', 'tab-border': '#1E1F1C', 'tab-active-border-top': '#F92672',
        'tab-hover-bg': '#3E3D32', 'statusbar-bg': '#414339', 'statusbar-border': '#414339',
        'input-bg': '#414339', 'input-border': '#414339', 'input-placeholder': '#90908A',
        'button-bg': '#75715E', 'button-hover-bg': '#8A8570', 'menu-bg': '#1E1F1C', 'menu-fg': '#CCCCCC',
        'menu-border': '#414339', 'menu-selection-bg': '#75715E', 'menu-selection-fg': '#F8F8F2',
        'menu-separator': '#414339', 'list-hover-bg': '#3E3D32', 'list-active-bg': '#75715E',
        'list-active-fg': '#F8F8F2', 'list-highlight-fg': '#E6DB74', 'widget-bg': '#1E1F1C',
        'widget-border': '#414339', 'picker-group-fg': '#A6E22E', 'tooltip-bg': '#3E3D32',
        'tooltip-border': '#75715E', 'palette-window': '#272822', 'palette-base': '#1E1F1C',
        'palette-alt-base': '#2D2E27', 'palette-button': '#414339', 'selection-bg': '#75715E',
        'selection-fg': '#F8F8F2',
    }, remap=_dark_remap('#272822'), tint_view=True),
    # 纯黑底配 Monokai 原色，色彩按代码里的角色使用：粉色是结构标记（活动标签顶线、路径分隔符），
    # 绿色是当前名称（当前文件夹），青色是焦点、链接与分组，橙色是匹配高亮，深蓝是选区；
    # 当前标签沿用黑色主题底色，以红色圆角边框突出显示；
    # 黑底上窗口边框（Windows 11）和标签之间的分隔线用橙色，浅色或深色背景前都看得清；
    # 输入框、按钮、勾选框和样式表里的浅灰边框统一为 Monokai 注释色，看得见又不抢眼。
    # 大面积文字保持中性白/灰，彩色只落在小元素和细线上。原生视图保持系统深色底，不叠色。
    ColorTheme('monokai_black', 'Monokai Black', 'dark', {
        'editor-bg': '#000000', 'fg': '#F8F8F2', 'fg-muted': '#A6A6A0', 'focus-border': '#66D9EF',
        'chrome-bg': '#000000', 'chrome-border': '#242524', 'window-border': '#FD971F', 'link-fg': '#66D9EF',
        'tab-active-border-top': '#F92672', 'tab-separator': '#FD971F',
        'tab-hover-bg': '#161616', 'crumb-active-fg': '#A6E22E', 'crumb-separator-fg': '#F92672',
        'statusbar-fg': '#CFCFC2', 'statusbar-emphasis-fg': '#66D9EF',
        'input-bg': '#161616', 'input-border': _MONOKAI_COMMENT, 'input-placeholder': '#8F8F89',
        'menu-bg': '#121212', 'menu-border': '#333333', 'menu-selection-bg': '#203561',
        'menu-selection-fg': '#FFFFFF', 'menu-separator': '#2E2E2E', 'list-hover-bg': '#FFFFFF14',
        'list-active-bg': '#203561', 'list-active-fg': '#FFFFFF', 'list-highlight-fg': '#FD971F',
        'list-active-highlight-fg': '#FD971F', 'widget-bg': '#121212', 'widget-border': '#333333',
        'picker-group-fg': '#66D9EF', 'tooltip-bg': '#121212', 'tooltip-border': '#3A3A3A',
        'palette-window': '#121212', 'palette-base': '#000000', 'palette-alt-base': '#0D0D0D',
        'palette-button': '#1E1E1E', 'selection-bg': '#203561', 'selection-fg': '#FFFFFF',
    }, remap=_dark_remap('#000000', accents=_MONOKAI_ACCENTS, contrast_line=_MONOKAI_COMMENT)),
    ColorTheme('solarized_dark', 'Solarized Dark', 'dark', {
        'editor-bg': '#002B36', 'fg': '#93A1A1', 'fg-muted': '#6F8A90', 'focus-border': '#2AA198',
        'chrome-bg': '#00212B', 'chrome-border': '#0A3F4C', 'titlebar-bg': '#002C39', 'link-fg': '#268BD2',
        'tab-bar-bg': '#004052', 'tab-inactive-bg': '#004052',
        'tab-inactive-fg': '#93A1A1', 'tab-border': '#003847', 'tab-hover-bg': '#003847',
        'statusbar-bg': '#00212B', 'statusbar-border': '#0A3F4C', 'input-bg': '#003847',
        'input-border': '#0A4B5A', 'input-placeholder': '#6F8A90', 'button-bg': '#197271',
        'button-hover-bg': '#1F8A87', 'menu-bg': '#00212B', 'menu-border': '#0A3F4C',
        'menu-selection-bg': '#005A6F', 'menu-selection-fg': '#EEE8D5', 'menu-separator': '#0A3F4C',
        'list-hover-bg': '#004454', 'list-active-bg': '#005A6F', 'list-active-fg': '#EEE8D5',
        'list-highlight-fg': '#1EBCC5', 'widget-bg': '#00212B', 'widget-border': '#0A3F4C',
        'picker-group-fg': '#2AA198', 'palette-window': '#002B36', 'palette-base': '#00212B',
        'palette-alt-base': '#073642', 'palette-button': '#003847', 'selection-bg': '#005A6F',
        'selection-fg': '#EEE8D5',
    }, remap=_dark_remap('#002B36'), tint_view=True),
    ColorTheme('one_dark_pro', 'One Dark Pro', 'dark', {
        'editor-bg': '#282C34', 'fg': '#ABB2BF', 'fg-muted': '#7F848E', 'focus-border': '#528BFF',
        'chrome-bg': '#21252B', 'chrome-border': '#181A1F', 'titlebar-fg': '#9DA5B4', 'link-fg': '#61AFEF',
        'tab-border': '#181A1F', 'tab-hover-bg': '#323842',
        'statusbar-fg': '#9DA5B4', 'input-bg': '#1D1F23', 'input-border': '#3E4452',
        'input-placeholder': '#5C6370', 'button-bg': '#404754', 'button-fg': '#ECECEC',
        'button-hover-bg': '#4D5565', 'menu-bg': '#21252B', 'menu-border': '#3E4452',
        'menu-selection-bg': '#2C313A', 'menu-selection-fg': '#D7DAE0', 'menu-separator': '#3E4452',
        'list-hover-bg': '#2C313A', 'list-active-bg': '#2C313A', 'list-active-fg': '#D7DAE0',
        'list-active-border': '#528BFF', 'list-highlight-fg': '#61AFEF', 'widget-bg': '#21252B',
        'widget-border': '#3E4452', 'widget-shadow': '#00000066', 'picker-group-fg': '#C678DD',
        'scrollbar-bg': '#4E566660', 'scrollbar-hover-bg': '#5A637580', 'scrollbar-active-bg': '#747D9180',
        'palette-window': '#282C34', 'palette-base': '#21252B', 'palette-alt-base': '#2C313A',
        'palette-button': '#333842', 'selection-bg': '#3E4452',
    }, remap=_dark_remap('#282C34'), tint_view=True),
    ColorTheme('github_dark', 'GitHub Dark', 'dark', {
        'editor-bg': '#0D1117', 'fg': '#E6EDF3', 'fg-muted': '#7D8590', 'focus-border': '#1F6FEB',
        'chrome-bg': '#010409', 'chrome-border': '#30363D', 'link-fg': '#2F81F7',
        'tab-bar-bg': '#080B10', 'tab-selected-bg': '#242C3A', 'toolbar-surface-bg': '#242C3A',
        'tab-selected-border': '#4D5A6E', 'tab-selected-fg': '#FFFFFF',
        'tab-active-border-top': '#F78166', 'statusbar-bg': '#0D1117', 'statusbar-fg': '#7D8590',
        'input-bg': '#0D1117', 'input-border': '#30363D', 'input-placeholder': '#6E7681',
        'button-bg': '#238636', 'button-hover-bg': '#2EA043', 'menu-bg': '#161B22', 'menu-border': '#30363D',
        'menu-selection-bg': '#1F6FEB', 'menu-separator': '#30363D', 'list-hover-bg': '#6E76811A',
        'list-active-bg': '#6E768166', 'list-active-fg': '#E6EDF3', 'list-highlight-fg': '#2F81F7',
        'widget-bg': '#161B22', 'widget-border': '#30363D', 'widget-shadow': '#010409',
        'scrollbar-bg': '#6E768133', 'scrollbar-hover-bg': '#6E768145', 'scrollbar-active-bg': '#6E768187',
        'palette-window': '#0D1117', 'palette-base': '#010409', 'palette-alt-base': '#161B22',
        'palette-button': '#21262D', 'selection-bg': '#1F6FEB',
    }, remap=_dark_remap('#0D1117')),
    ColorTheme('hc_dark', 'Dark High Contrast', 'dark', {
        'editor-bg': '#000000', 'fg': '#FFFFFF', 'fg-muted': '#D0D0D0', 'focus-border': '#F38518',
        'chrome-bg': '#000000', 'chrome-border': '#6FC3DF', 'link-fg': '#21A6FF', 'tab-inactive-fg': '#FFFFFF',
        'tab-border': '#6FC3DF', 'tab-selected-bg': '#141414', 'tab-selected-border': '#F38518',
        'tab-unfocused-border-top': '#6FC3DF', 'tab-hover-bg': '#000000',
        'toolbar-hover-bg': '#FFFFFF1F', 'toolbar-active-bg': '#FFFFFF33', 'toolbar-checked-bg': '#F3851833',
        'cc-bg': '#000000', 'cc-border': '#6FC3DF', 'cc-hover-bg': '#FFFFFF1F', 'input-bg': '#000000',
        'input-border': '#6FC3DF', 'input-placeholder': '#B3B3B3', 'button-bg': '#000000',
        'button-hover-bg': '#000000', 'menu-bg': '#000000', 'menu-border': '#6FC3DF',
        'menu-selection-bg': '#000000', 'menu-selection-border': '#F38518', 'menu-separator': '#6FC3DF',
        'list-hover-bg': '#FFFFFF1A', 'list-active-bg': '#000000', 'list-active-fg': '#FFFFFF',
        'list-active-border': '#F38518', 'choice-active-border': '#F38518',
        'list-highlight-fg': '#F38518', 'widget-bg': '#0C141F',
        'widget-border': '#6FC3DF', 'widget-shadow': '#00000000', 'keybinding-bg': '#000000',
        'keybinding-border': '#6FC3DF', 'keybinding-bottom-border': '#6FC3DF', 'scrollbar-bg': '#6FC3DF99',
        'scrollbar-hover-bg': '#6FC3DFCC', 'scrollbar-active-bg': '#6FC3DF', 'palette-window': '#000000',
        'palette-base': '#000000', 'palette-alt-base': '#0C141F', 'palette-button': '#000000',
        'selection-bg': '#F38518', 'selection-fg': '#000000',
    }, remap=_dark_remap('#000000', bg_gain=0.6, bg_cap=0.18, fg_top=1.0, fg_gain=0.35, contrast_line='#6FC3DF'),
        high_contrast=True),
    ColorTheme('hc_light', 'Light High Contrast', 'light', {
        'editor-bg': '#FFFFFF', 'fg': '#292929', 'fg-muted': '#3D3D3D', 'focus-border': '#006BBD',
        'chrome-bg': '#FFFFFF', 'chrome-border': '#0F4A85', 'link-fg': '#0F4A85', 'tab-inactive-fg': '#292929',
        'tab-selected-border': '#0F4A85',
        'tab-active-border-top': '#B5200D', 'tab-unfocused-border-top': '#0F4A85', 'tab-hover-bg': '#FFFFFF',
        'toolbar-hover-bg': '#0F4A851A', 'toolbar-active-bg': '#0F4A8533', 'toolbar-checked-bg': '#0F4A851A',
        'cc-bg': '#FFFFFF', 'cc-border': '#0F4A85', 'cc-hover-bg': '#0F4A851A', 'input-border': '#0F4A85',
        'input-placeholder': '#6D6D6D', 'button-bg': '#0F4A85', 'button-hover-bg': '#0F4A85',
        'menu-bg': '#FFFFFF', 'menu-border': '#0F4A85', 'menu-selection-bg': '#0F4A85',
        'menu-separator': '#0F4A85', 'list-hover-bg': '#0F4A851A', 'list-active-bg': '#FFFFFF',
        'list-active-fg': '#292929', 'list-active-border': '#006BBD', 'choice-active-border': '#006BBD',
        'list-highlight-fg': '#0F4A85',
        'widget-bg': '#FFFFFF', 'widget-border': '#0F4A85', 'widget-shadow': '#00000000',
        'keybinding-bg': '#FFFFFF', 'keybinding-border': '#0F4A85', 'keybinding-bottom-border': '#0F4A85',
        'scrollbar-bg': '#0F4A8566', 'scrollbar-hover-bg': '#0F4A8599', 'scrollbar-active-bg': '#0F4A85',
        'selection-bg': '#0F4A85', 'selection-fg': '#FFFFFF', 'palette-alt-base': '#F2F2F2',
        'palette-button': '#FFFFFF',
    }, remap=_light_remap('#FFFFFF', compress=0.35, fg_scale=0.45, contrast_line='#0F4A85'), high_contrast=True),
)}

THEME_MODES = ('system',) + tuple(_THEMES)

_current = _THEMES['light']
_applied = False
_dark = False
_gray = False  # 灰色是较浅的深色变体，_dark 同为 True
_original_style = None
_original_palette = None
_widget_hooks = []


def normalize_mode(mode):
    return mode if mode in THEME_MODES else 'system'


def system_prefers_dark():
    """读取 Windows“应用模式”：AppsUseLightTheme 为 0 表示深色。"""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r'Software\Microsoft\Windows\CurrentVersion\Themes\Personalize') as key:
            return winreg.QueryValueEx(key, 'AppsUseLightTheme')[0] == 0
    except OSError:
        return False


def resolve_theme(mode):
    """配置值 -> 实际主题 id；跟随系统时按 Windows 应用模式取 Light Modern 或 Dark Modern。"""
    mode = normalize_mode(mode)
    if mode == 'system':
        return 'dark' if system_prefers_dark() else 'light'
    return mode


def resolve_dark(mode):
    return _THEMES[resolve_theme(mode)].dark


def resolve_gray(mode):
    return normalize_mode(mode) == 'gray'


def current_theme_id():
    return _current.id


def theme_label(theme_id):
    if theme_id == 'system':
        return tr('跟随系统')
    if theme_id == 'gray':
        return tr('灰色')
    theme = _THEMES.get(theme_id)
    return theme.label if theme is not None else theme_id


def theme_group_label(group):
    return {'light': tr('浅色主题'), 'dark': tr('深色主题'), 'hc': tr('高对比度主题')}.get(group, '')


def theme_choices():
    """[(配置值, 显示名, 分组)]：跟随系统在前，其余按浅色、深色、高对比度排列。"""
    return [('system', theme_label('system'), 'system')] + [
        (theme.id, theme_label(theme.id), theme.group) for theme in _THEMES.values()]


def is_dark():
    return _dark


def is_gray():
    return _dark and _gray


def is_high_contrast():
    return _current.high_contrast


def icon_color():
    """当前主题线条图标的颜色；Light Modern/Light+ 返回 None 表示使用图标原色。"""
    return _current.colors.get('icon-fg')


def color(token):
    """当前主题令牌的样式表颜色文本；未定义时返回空字符串。"""
    value = _current.colors.get(token)
    if not value:
        return ''
    red, green, blue, alpha = _rgba(value)
    return f'#{red:02x}{green:02x}{blue:02x}' if alpha == 255 else f'rgba({red}, {green}, {blue}, {alpha})'


def qcolor(token):
    """当前主题令牌的 QColor（含透明度）；未定义时返回无效颜色。"""
    value = _current.colors.get(token)
    return QColor(*_rgba(value)) if value else QColor()


UI_FONT_POINT_SIZE = 9.5
_CJK_UI_FAMILY = 'Microsoft YaHei UI'
_LEGACY_SYSTEM_FONTS = ('MS Shell Dlg', 'SimSun', 'NSimSun', '宋体', '新宋体', 'System', 'Fixedsys')


def ui_font(point_size=UI_FONT_POINT_SIZE):
    """Windows 11 Fluent 界面字体：英文/数字优先 Segoe UI Variable / Segoe UI，中文回退到微软雅黑 UI，避免中文系统退回宋体。"""
    db_families = set(QFontDatabase().families())
    family = QFontDatabase.systemFont(QFontDatabase.GeneralFont).family() or 'Segoe UI'
    if any(family.startswith(prefix) for prefix in _LEGACY_SYSTEM_FONTS):
        if 'Segoe UI Variable Text' in db_families:
            family = 'Segoe UI Variable Text'
        elif 'Segoe UI' in db_families:
            family = 'Segoe UI'
        elif _CJK_UI_FAMILY in db_families:
            family = _CJK_UI_FAMILY
        else:
            family = 'Segoe UI'
    font = QFont(family)
    chain = [family]
    if family != 'Segoe UI' and 'Segoe UI' in db_families:
        chain.append('Segoe UI')
    if _CJK_UI_FAMILY not in chain and _CJK_UI_FAMILY in db_families:
        chain.append(_CJK_UI_FAMILY)
    font.setFamilies(chain)
    font.setPointSizeF(point_size)
    font.setStyleStrategy(QFont.PreferAntialias)
    return font


def boot_font(point_size=UI_FONT_POINT_SIZE):
    """首帧用的单字体：关闭字形回退，免去 Qt 首次排版时约 0.5 s 的系统字体回退扫描；
    窗口显示后由 apply_deferred_ui_font 换回 ui_font。没有微软雅黑 UI 时直接返回 ui_font。"""
    if _CJK_UI_FAMILY not in QFontDatabase().families():
        return ui_font(point_size)
    font = QFont(_CJK_UI_FAMILY)
    font.setPointSizeF(point_size)
    font.setStyleStrategy(QFont.StyleStrategy(QFont.PreferAntialias | QFont.NoFontMerging))
    return font


def apply_deferred_ui_font(window, font):
    """把首帧字体换成正式界面字体。样式表控件在 polish 时固化了字体，需重新 polish 才会更新。"""
    app = QApplication.instance()
    if app is None or app.font() == font:
        return
    app.setFont(font)
    family = font.family()
    for widget in [window] + window.findChildren(QWidget):
        if hasattr(widget, 'apply_app_font'):
            widget.apply_app_font()
        elif widget.font().family() != family:
            # 样式表控件在 polish 时固化了字体，其子控件也继承了旧字体；新建的子控件同样会继承，必须刷新。
            widget.style().unpolish(widget)
            widget.style().polish(widget)
            if widget.font().family() != family and not widget.testAttribute(Qt.WA_SetFont):
                widget.setFont(font)
            widget.update()


def view_tint():
    """叠在原生资源管理器视图上的主题色调；不需要时返回 None。"""
    tint = _current.view_tint
    return QColor(*tint) if tint else None


def _shift(light, offset, amount=1.0):
    return tuple(light * 255 + delta * amount for delta in offset)


def _from_hsl(hue, sat, light):
    result = QColor.fromHslF(max(hue, 0.0), max(0.0, min(1.0, sat)), max(0.0, min(1.0, light)))
    return result.red(), result.green(), result.blue()


def _nearest_accent(hue, accents):
    """强调色板中色相最近的颜色 (r, g, b)：红色提示仍是红，绿色成功仍是绿，只是换成主题的那一种。"""
    def distance(accent):
        gap = abs(hue - QColor(accent).hslHueF()) % 1.0
        return min(gap, 1.0 - gap)
    return _rgba(min(accents, key=distance))[:3]


def _convert_dark(role, hue, sat, light, gray, remap):
    if role == 'fg':
        # 浅色文字本就用于深色/彩色底（如强调按钮上的白字），保持不变
        if light >= (0.8 if gray else 0.75):
            return None
        if gray:
            return _shift(remap['fg_top'] - light * remap['fg_gain'], remap['offset'], remap['fg_tint'])
        if remap['accents']:
            return _nearest_accent(hue, remap['accents'])
        return _from_hsl(hue, sat, max(0.62, remap['fg_top'] - light * remap['fg_gain']))
    if role == 'bg':
        # 深色或强调色背景（L<0.55）保持不变，浅色背景按亮度反转到深色区间
        if light < 0.55:
            return None
        if gray:
            return _shift(min(remap['bg_cap'], remap['base'] + (1.0 - light) * remap['bg_gain']), remap['offset'])
        base = max(remap['base'], 0.118)
        return _from_hsl(hue, sat * 0.45, min(max(remap['bg_cap'], 0.45), base + (1.0 - light) * remap['bg_gain']))
    if light < 0.55 or (not gray and light < 0.75):
        return None
    if gray and remap['contrast_line']:
        return _rgba(remap['contrast_line'])[:3]
    light = min(remap['line_cap'], max(remap['line_floor'], remap['base'] + (1.0 - light) * remap['line_gain']))
    return _shift(light, remap['offset']) if gray else _from_hsl(hue, sat * 0.5, light)


def _convert_light(role, hue, sat, light, gray, remap):
    if role == 'fg':
        if light >= 0.8:
            return None
        light *= remap['fg_scale']
        return _shift(light, remap['offset'], remap['fg_tint']) if gray else _from_hsl(hue, sat, light)
    if light < 0.55:
        return None
    if role == 'line' and gray and remap['contrast_line']:
        return _rgba(remap['contrast_line'])[:3]
    light = (1.0 - (1.0 - light) * remap['compress']) * remap['scale']
    return _shift(light, remap['offset']) if gray else _from_hsl(hue, sat, light)


@lru_cache(maxsize=4096)
def _convert(role, value, theme_id):
    remap = _THEMES[theme_id].remap
    source = QColor(value)
    if remap is None or not source.isValid():
        return value
    hue, sat, light, _alpha_value = source.getHslF()
    gray = hue < 0 or sat < 0.2
    convert = _convert_dark if remap['mode'] == 'dark' else _convert_light
    result = convert(role, hue, sat, light, gray, remap)
    if result is None:
        return value
    red, green, blue = (max(0, min(255, int(round(channel)))) for channel in result)
    if source.alpha() == 255:
        return f'#{red:02x}{green:02x}{blue:02x}'
    return f'rgba({red}, {green}, {blue}, {source.alpha()})'


def fg(value):
    """文字/线条前景色。"""
    return _convert('fg', value, _current.id)


def bg(value):
    """背景填充色。"""
    return _convert('bg', value, _current.id)


def line(value):
    """边框/分隔线颜色。"""
    return _convert('line', value, _current.id)


def status_color(value):
    """状态栏里的彩色文字：强调色底的状态栏（Light+/Dark+）统一用状态栏前景色，否则按主题换算。"""
    return color('statusbar-fg') if _current.prominent_statusbar else fg(value)


def titlebar_text(value, background=None):
    """Keep title-bar text legible while retaining as much of its original color as possible."""
    background = background or color('titlebar-bg')
    if _contrast(value, background) >= 4.5:
        return value
    toward = color('titlebar-fg')
    if _contrast(toward, background) < 4.5:
        toward = max(('#000000', '#FFFFFF'), key=lambda candidate: _contrast(candidate, background))
    for step in range(1, 21):
        adjusted = _mix(value, toward, step / 20.0)
        if _contrast(adjusted, background) >= 4.5:
            return adjusted
    return toward


def group_chip_colors(group_color):
    """Keep the group hue while ensuring the badge text remains readable."""
    source = QColor(group_color)
    if not source.isValid():
        debug_print(f"[Theme] invalid tab group color: {group_color!r}")
        source = qcolor('fg-muted')
    background = _mix(_current.colors['tab-bar-bg'], source.name(), 0.75)
    foreground = max(('#FFFFFF', '#000000'), key=lambda text: _contrast(text, background))
    return background, foreground


def group_tab_fill_alpha(group_color, active):
    """标签分组底色的不透明度（0–255）。

    浅色主题保持 72/52。深色底上同样的透明度只剩一层暗红/暗蓝，看不出是同一组：在不低于原值的前提下逐步加深，
    直到标签文字对比度将低于 4.5（当前标签）/ 3.0（其他标签）或达到上限。"""
    base = 72 if active else 52
    if not _dark:
        return base
    tokens = _current.colors
    text = tokens['tab-active-fg' if active else 'tab-inactive-fg'][:7]
    under = tokens['tab-active-bg' if active else 'tab-inactive-bg'][:7]
    minimum, ceiling = (4.5, 112) if active else (3.0, 84)
    best = base
    for alpha in range(base + 4, ceiling + 1, 4):
        if _contrast(text, _mix(under, group_color, alpha / 255.0)) < minimum:
            break
        best = alpha
    return best


_DECLARATION = re.compile(r'([A-Za-z-]+)(\s*:\s*)([^;{}]*)')
_COLOR = re.compile(r'#[0-9A-Fa-f]{3,8}\b|\b(?:white|black)\b')
_TOKEN = re.compile(r'@([a-z][a-z0-9-]*)')


def _indicator_svg_url(kind, hex_color):
    """按当前主题色生成并缓存复选框勾选/下拉箭头小 SVG，供 QSS `url(...)` 使用。"""
    safe = ''.join(ch for ch in str(hex_color or '#ffffff') if ch.isalnum()) or 'ffffff'
    cache_dir = Path(tempfile.gettempdir()) / 'tabex_ui_assets'
    try:
        cache_dir.mkdir(parents=True, exist_ok=True)
        path = cache_dir / f'{kind}_{safe}.svg'
        if not path.is_file():
            stroke = f'#{safe[:6]}'
            if kind == 'check':
                svg = (
                    '<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 12 12">'
                    f'<path d="M2.2 6.2L4.8 8.8L9.8 3.4" fill="none" stroke="{stroke}" '
                    'stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>'
                )
            elif kind == 'chevron-up':
                svg = (
                    '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10" viewBox="0 0 10 10">'
                    f'<path d="M2.5 6.2L5 3.7L7.5 6.2" fill="none" stroke="{stroke}" '
                    'stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>'
                )
            else:
                svg = (
                    '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10" viewBox="0 0 10 10">'
                    f'<path d="M2.5 3.8L5 6.3L7.5 3.8" fill="none" stroke="{stroke}" '
                    'stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>'
                )
            path.write_text(svg, encoding='utf-8')
        return path.as_posix()
    except OSError:
        return ''


# 主窗口及其子窗口共用的提示、标准输入/消息弹窗与细圆角滚动条样式（菜单外观由 ModernMenuStyle 绘制）
GLOBAL_CSS = """
QToolTip { background-color: @surface-card; color: @fg; border: 1px solid @tooltip-border; border-radius: 8px; padding: 7px 11px; }
QInputDialog, QMessageBox { background-color: @dialog-bg; color: @fg; }
QInputDialog QLabel, QMessageBox QLabel { color: @fg; background: transparent; }
QInputDialog QLineEdit, QInputDialog QComboBox, QInputDialog QSpinBox {
    background-color: @input-bg; color: @input-fg; border: 1px solid @input-border;
    border-radius: 8px; padding: 5px 10px; min-height: 20px; min-width: 280px;
    selection-background-color: @selection-bg; selection-color: @selection-fg;
}
QInputDialog QLineEdit:focus, QInputDialog QComboBox:focus, QInputDialog QSpinBox:focus {
    border: 1.5px solid @focus-border;
}
QInputDialog QPushButton, QMessageBox QPushButton {
    background-color: @palette-button; color: @fg; border: 1px solid @chrome-border;
    border-radius: 8px; padding: 5px 16px; min-width: 68px; min-height: 20px;
}
QInputDialog QPushButton:hover:!disabled, QMessageBox QPushButton:hover:!disabled {
    background-color: @toolbar-hover-bg; border-color: @input-border;
}
QInputDialog QPushButton:default, QMessageBox QPushButton:default {
    background-color: @button-bg; color: @button-fg; border-color: @button-bg; font-weight: 600;
}
QInputDialog QPushButton:default:hover:!disabled, QMessageBox QPushButton:default:hover:!disabled {
    background-color: @button-hover-bg; border-color: @button-hover-bg;
}
QScrollBar:vertical { background: transparent; width: 8px; margin: 2px 1px; border: none; }
QScrollBar:horizontal { background: transparent; height: 8px; margin: 1px 2px; border: none; }
QScrollBar::handle:vertical { background: @scrollbar-bg; min-height: 24px; border: none; border-radius: 4px; }
QScrollBar::handle:horizontal { background: @scrollbar-bg; min-width: 24px; border: none; border-radius: 4px; }
QScrollBar::handle:hover { background: @scrollbar-hover-bg; }
QScrollBar::handle:pressed { background: @scrollbar-active-bg; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0px; height: 0px; border: none; background: none; }
QScrollBar::add-page, QScrollBar::sub-page { background: none; }
"""

# 弹窗与面板共用的 Windows 11 Fluent 卡片/表单样式（跟随主题自动换色）
DIALOG_CSS = GLOBAL_CSS + """
QDialog { background-color: @dialog-bg; color: @fg; }
QScrollArea { background: transparent; border: none; }
QScrollArea > QWidget > QWidget { background: transparent; }
QGroupBox {
    background-color: @surface-card;
    border: 1px solid @chrome-border;
    border-radius: 12px;
    margin-top: 24px;
    padding: 12px 14px 12px 14px;
    color: @fg;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 6px;
    top: 2px;
    padding: 0 2px;
    font-weight: 600;
    color: @fg;
    background: transparent;
}
QLabel { color: @fg; background: transparent; }
QCheckBox, QRadioButton {
    spacing: 8px;
    padding: 3px 0px;
    color: @fg;
    background: transparent;
}
QCheckBox::indicator {
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1.5px solid @input-border;
    background-color: @input-bg;
}
QCheckBox::indicator:hover:!disabled {
    border-color: @focus-border;
}
QCheckBox::indicator:checked {
    background-color: @check-active-bg;
    border-color: @check-active-bg;
    image: url(@ui-check-url);
}
QCheckBox::indicator:disabled {
    background-color: @chrome-bg;
    border-color: @chrome-border;
}
QRadioButton::indicator {
    width: 16px;
    height: 16px;
    border-radius: 8px;
    border: 1.5px solid @input-border;
    background-color: @input-bg;
}
QRadioButton::indicator:checked {
    border: 4.5px solid @check-active-bg;
    background-color: @check-active-fg;
}
QLineEdit, QPlainTextEdit, QTextEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    background-color: @input-bg;
    color: @input-fg;
    border: 1px solid @input-border;
    border-radius: 8px;
    padding: 4px 10px;
    min-height: 20px;
    selection-background-color: @selection-bg;
    selection-color: @selection-fg;
}
QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus,
QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {
    border: 1.5px solid @focus-border;
}
QComboBox { combobox-popup: 0; }
QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: center right;
    width: 22px;
    border: none;
    background: transparent;
}
QComboBox::down-arrow {
    image: url(@ui-chevron-down-url);
    width: 10px;
    height: 10px;
}
QComboBox QAbstractItemView {
    background-color: @menu-bg;
    color: @menu-fg;
    border: 1px solid @menu-border;
    border-radius: 10px;
    padding: 5px;
    selection-background-color: @choice-active-bg;
    selection-color: @choice-active-fg;
    outline: 0;
}
QSpinBox::up-button, QDoubleSpinBox::up-button,
QSpinBox::down-button, QDoubleSpinBox::down-button {
    width: 18px;
    border: none;
    background: transparent;
}
QSpinBox::up-arrow, QDoubleSpinBox::up-arrow {
    image: url(@ui-chevron-up-url);
    width: 9px;
    height: 9px;
}
QSpinBox::down-arrow, QDoubleSpinBox::down-arrow {
    image: url(@ui-chevron-down-url);
    width: 9px;
    height: 9px;
}
QPushButton {
    background-color: @palette-button;
    color: @fg;
    border: 1px solid @chrome-border;
    border-radius: 8px;
    padding: 5px 14px;
    min-height: 20px;
}
QPushButton:hover:!disabled {
    background-color: @toolbar-hover-bg;
    border-color: @input-border;
}
QPushButton:pressed:!disabled {
    background-color: @toolbar-active-bg;
}
QPushButton:default {
    background-color: @button-bg;
    color: @button-fg;
    border-color: @button-bg;
    font-weight: 600;
}
QPushButton:default:hover:!disabled {
    background-color: @button-hover-bg;
    border-color: @button-hover-bg;
}
QPushButton:disabled {
    color: @fg-disabled;
}
QToolButton {
    color: @fg;
    border-radius: 7px;
}
QTabWidget::pane {
    border: 1px solid @chrome-border;
    border-radius: 12px;
    background-color: @surface-card;
    top: -1px;
}
QTabWidget > QTabBar::tab {
    background-color: transparent;
    color: @fg-muted;
    border: 1px solid transparent;
    border-top-left-radius: 9px;
    border-top-right-radius: 9px;
    padding: 7px 15px;
    margin-right: 2px;
}
QTabWidget > QTabBar::tab:hover:!selected {
    background-color: @toolbar-hover-bg;
    color: @fg;
}
QTabWidget > QTabBar::tab:selected {
    background-color: @surface-card;
    color: @fg;
    border: 1px solid @chrome-border;
    border-bottom: 2px solid @focus-border;
    font-weight: 600;
}
QTreeWidget, QTreeView, QTableWidget, QTableView, QListWidget {
    background-color: @editor-bg;
    alternate-background-color: @dialog-bg;
    color: @fg;
    border: 1px solid @chrome-border;
    border-radius: 10px;
    outline: 0;
    selection-background-color: @selection-bg;
    selection-color: @selection-fg;
}
QTreeWidget::item, QTreeView::item, QTableWidget::item, QTableView::item, QListWidget::item {
    padding: 5px 8px;
    border: none;
}
QTreeWidget::item:hover:!selected, QTreeView::item:hover:!selected,
QTableWidget::item:hover:!selected, QTableView::item:hover:!selected,
QListWidget::item:hover:!selected {
    background-color: @list-hover-bg;
}
QTreeWidget::item:selected, QTreeView::item:selected,
QTableWidget::item:selected, QTableView::item:selected,
QListWidget::item:selected {
    background-color: @selection-bg;
    color: @selection-fg;
}
QListWidget#tabexSideNav {
    background-color: @surface-card;
    padding: 6px;
}
QListWidget#tabexSideNav::item {
    color: @fg-muted;
    border: 1px solid transparent;
    border-radius: 8px;
    padding: 7px 10px;
    margin: 1px 0px;
}
QListWidget#tabexSideNav::item:hover:!selected {
    background-color: @list-hover-bg;
    color: @fg;
}
QListWidget#tabexSideNav::item:selected {
    background-color: @choice-active-bg;
    color: @choice-active-fg;
    border-color: @choice-active-border;
    font-weight: 600;
}
QHeaderView::section {
    background-color: @surface-card;
    color: @fg-muted;
    padding: 6px 10px;
    border: none;
    border-bottom: 1px solid @chrome-border;
    font-weight: 600;
}
QFrame#tabexCard {
    background-color: @surface-card;
    border: 1px solid @chrome-border;
    border-radius: 12px;
}
QLabel#tabexHintBanner {
    color: @fg-muted;
    background-color: @surface-card;
    border: 1px solid @chrome-border;
    border-left: 3px solid @focus-border;
    border-radius: 9px;
    padding: 8px 12px;
}
QLabel#tabexMutedLabel {
    color: @fg-muted;
    background: transparent;
}
QPushButton#tabexPrimaryBtn {
    background-color: @button-bg;
    color: @button-fg;
    border-color: @button-bg;
    font-weight: 600;
}
QPushButton#tabexPrimaryBtn:hover:!disabled {
    background-color: @button-hover-bg;
    border-color: @button-hover-bg;
}
QPushButton#tabexDangerBtn {
    color: #DC2626;
    border-color: @chrome-border;
}
QPushButton#tabexDangerBtn:hover:!disabled {
    background-color: #DC26261A;
    border-color: #DC2626;
}
QPushButton#tabexDangerBtn:disabled {
    color: @fg-disabled;
    border-color: @chrome-border;
}
QPushButton#tabexChipBtn {
    background-color: @editor-bg;
    color: @fg-muted;
    border: 1px solid @chrome-border;
    border-radius: 12px;
    padding: 2px 10px;
    min-height: 16px;
    font-size: 8.5pt;
}
QPushButton#tabexChipBtn:hover:!disabled {
    background-color: @toolbar-hover-bg;
    color: @fg;
    border-color: @focus-border;
}
"""


def _resolve_token(name):
    if name == 'ui-check-url':
        return _indicator_svg_url('check', color('check-active-fg') or '#ffffff')
    if name == 'ui-chevron-down-url':
        return _indicator_svg_url('chevron-down', color('fg-muted') or '#666666')
    if name == 'ui-chevron-up-url':
        return _indicator_svg_url('chevron-up', color('fg-muted') or '#666666')
    return color(name)


def _role_for(prop):
    prop = prop.lower()
    if prop in ('color', 'selection-color'):
        return 'fg'
    if prop.startswith('background') or prop == 'alternate-background-color':
        return 'bg'
    if prop.startswith('border') or prop in ('gridline-color', 'outline', 'outline-color'):
        return 'line'
    return None


@lru_cache(maxsize=512)
def _qss_cached(css, theme_id, has_remap):
    if has_remap:
        def convert(match):
            role = _role_for(match.group(1))
            if role is None:
                return match.group(0)
            value = _COLOR.sub(lambda found: _convert(role, found.group(0), theme_id), match.group(3))
            return match.group(1) + match.group(2) + value

        css = _DECLARATION.sub(convert, css)
    if '@' in css:
        css = _TOKEN.sub(lambda found: _resolve_token(found.group(1)) or found.group(0), css)
    return css


def qss(css):
    """把按浅色主题书写的样式表换算为当前主题：先换算字面颜色，再填入 @令牌。

    selection-background-color 等强调色保持不变。"""
    if not css:
        return css
    return _qss_cached(css, _current.id, _current.remap is not None)


def bind_style(widget, css):
    """设置随主题切换自动重新换算的样式表。"""
    widget.setProperty(_STYLE_PROPERTY, css)
    widget.setStyleSheet(qss(css))


def add_widget_hook(hook):
    """登记主题切换后对每个控件执行的刷新函数（如重新着色图标）。"""
    if hook not in _widget_hooks:
        _widget_hooks.append(hook)


def restyle_widgets():
    for widget in QApplication.allWidgets():
        css = widget.property(_STYLE_PROPERTY)
        if css is not None:
            converted = qss(css)
            if widget.styleSheet() != converted:
                widget.setStyleSheet(converted)
        for hook in _widget_hooks:
            hook(widget)


def _windows_build():
    try:
        return sys.getwindowsversion().build
    except AttributeError:
        return 0


def _set_native_app_mode(dark):
    """进程级 Win32 深色（资源管理器视图、原生右键菜单）；已创建的 Shell 视图需重建才完整换色。"""
    if _windows_build() < 18362:
        return
    try:
        uxtheme = ctypes.WinDLL('uxtheme')
        # 未公开导出序号：135 SetPreferredAppMode（2=ForceDark，0=Default）、104 刷新配色策略、136 刷新菜单主题
        ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_int)((135, uxtheme))(2 if dark else 0)
        ctypes.WINFUNCTYPE(None)((104, uxtheme))()
        ctypes.WINFUNCTYPE(None)((136, uxtheme))()
    except (AttributeError, OSError) as error:
        debug_print(f"[Theme] native dark mode unavailable: {error}")


def _set_dwm_dark(hwnd, dark):
    build = _windows_build()
    if build < 17763:
        return False
    value = ctypes.c_int(1 if dark else 0)
    attribute = 20 if build >= 18985 else 19  # DWMWA_USE_IMMERSIVE_DARK_MODE
    try:
        return ctypes.windll.dwmapi.DwmSetWindowAttribute(
            ctypes.wintypes.HWND(hwnd), attribute, ctypes.byref(value), ctypes.sizeof(value)) == 0
    except (AttributeError, OSError):
        return False


def _colorref(value):
    red, green, blue, _alpha_value = _rgba(value)
    return red | (green << 8) | (blue << 16)


def _dwm_frame_colors():
    """Windows 11 系统窗口框架的颜色 [(DWM 属性, COLORREF)]：标题栏底色、标题文字色和窗口边框色。

    主题未指定 window-border 时边框恢复系统默认（DWMWA_COLOR_DEFAULT），从带边框色的主题切走后不残留。"""
    tokens = _current.colors
    border = tokens.get('window-border')
    return [(35, _colorref(tokens['titlebar-bg'])),  # DWMWA_CAPTION_COLOR
            (36, _colorref(tokens['titlebar-fg'])),  # DWMWA_TEXT_COLOR
            (34, _colorref(border) if border else 0xFFFFFFFF)]  # DWMWA_BORDER_COLOR


def _set_dwm_caption(hwnd, colors):
    """Windows 11 起可设置标题栏底色、文字色和边框色，让系统标题栏与下方工具栏连成一体。"""
    if _windows_build() < 22000:
        return False
    for attribute, value in colors:
        colorref = ctypes.c_uint32(value)
        try:
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    ctypes.wintypes.HWND(hwnd), attribute, ctypes.byref(colorref), ctypes.sizeof(colorref)) != 0:
                return False
        except (AttributeError, OSError):
            return False
    return True


def apply_window_frame(widget, force=False):
    """按当前主题设置顶层窗口系统标题栏：深浅色，Windows 11 上同时设置标题栏底色、文字色与窗口边框色。"""
    try:
        if not widget.isWindow() or widget.windowFlags() & Qt.FramelessWindowHint:
            return
        if widget.windowType() in (Qt.Popup, Qt.ToolTip, Qt.SplashScreen, Qt.Desktop):
            return
        dark_stale = force or bool(widget.property(_FRAME_PROPERTY)) != _dark
        caption_stale = force or widget.property(_CAPTION_PROPERTY) != _current.id
        if not (dark_stale or caption_stale):
            return
        hwnd = int(widget.effectiveWinId() or 0)
        if not hwnd:
            return
        changed = False
        if dark_stale and _set_dwm_dark(hwnd, _dark):
            widget.setProperty(_FRAME_PROPERTY, _dark)
            changed = True
        if caption_stale and _set_dwm_caption(hwnd, _dwm_frame_colors()):
            widget.setProperty(_CAPTION_PROPERTY, _current.id)
            changed = True
        if changed and widget.isVisible():
            # RDW_INVALIDATE | RDW_FRAME：已显示的窗口立即重绘标题栏
            ctypes.windll.user32.RedrawWindow(ctypes.wintypes.HWND(hwnd), None, None, 0x0001 | 0x0400)
    except RuntimeError:
        pass


def _build_palette(theme):
    """非系统风格主题的 Qt 调色板（Fusion 风格的按钮、列表、输入框等标准控件使用）。"""
    tokens = theme.colors
    button = tokens['palette-button']
    if theme.dark:
        bevels = (_mix(button, '#FFFFFF', 0.1), _mix(button, '#FFFFFF', 0.05),
                  _mix(button, '#000000', 0.1), _mix(button, '#000000', 0.45))
    else:
        bevels = ('#FFFFFF', _mix(button, '#FFFFFF', 0.5), _mix(button, '#000000', 0.25), _mix(button, '#000000', 0.4))
    roles = {
        QPalette.Window: tokens['palette-window'], QPalette.WindowText: tokens['fg'],
        QPalette.Base: tokens['palette-base'], QPalette.AlternateBase: tokens['palette-alt-base'],
        QPalette.ToolTipBase: tokens['tooltip-bg'], QPalette.ToolTipText: tokens['tooltip-fg'],
        QPalette.PlaceholderText: tokens['input-placeholder'], QPalette.Text: tokens['fg'],
        QPalette.Button: button, QPalette.ButtonText: tokens['fg'], QPalette.BrightText: '#FF6B6B',
        QPalette.Light: bevels[0], QPalette.Midlight: bevels[1], QPalette.Mid: bevels[2], QPalette.Dark: bevels[3],
        QPalette.Shadow: '#000000', QPalette.Highlight: tokens['selection-bg'],
        QPalette.HighlightedText: tokens['selection-fg'], QPalette.Link: tokens['link-fg'],
        QPalette.LinkVisited: '#B39DDB' if theme.dark else '#7B1FA2',
    }
    palette = QPalette()
    for role, value in roles.items():
        palette.setColor(role, QColor(*_rgba(value)))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        palette.setColor(QPalette.Disabled, role, QColor(*_rgba(tokens['fg-disabled'])))
    palette.setColor(QPalette.Disabled, QPalette.Highlight,
                     QColor(*_rgba(_mix(tokens['selection-bg'], tokens['palette-base'], 0.6))))
    palette.setColor(QPalette.Disabled, QPalette.HighlightedText,
                     QColor(*_rgba(_mix(tokens['selection-fg'], tokens['palette-base'], 0.3))))
    return palette


def _control_outline(option, focused):
    """输入框、按钮、勾选框的外框色：获得焦点（或默认按钮）用 focus-border，禁用时 control-border 变淡。"""
    enabled = bool(option.state & QStyle.State_Enabled)
    if focused and enabled:
        return qcolor('focus-border')
    color = qcolor('control-border')
    if not enabled:
        color.setAlphaF(color.alphaF() * 0.45)
    return color


def _stroke(painter, color, draw, dx=0.5, dy=0.5):
    """按 Fusion 的几何（半像素平移、抗锯齿、1px）在它画的外框上重描，正好盖住原来的颜色。"""
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.translate(dx, dy)
    painter.setPen(color)
    painter.setBrush(Qt.NoBrush)
    draw(painter)
    painter.restore()


class _ControlBorderStyle(QProxyStyle):
    """非系统风格主题使用的 Fusion。

    Fusion 的输入框、按钮、勾选框外框由窗口底色加深得到，深色底上几乎看不见。主题定义了 control-border 时，
    在 Fusion 绘制后按相同几何重描外框：常态用 control-border，获得焦点的输入框、键盘焦点所在的按钮/勾选框
    以及默认按钮用 focus-border，禁用时变淡。样式表自己写了边框的控件不经过这里。"""

    def __init__(self):
        super().__init__('Fusion')
        self.setObjectName('fusion')

    def drawPrimitive(self, element, option, painter, widget=None):
        super().drawPrimitive(element, option, painter, widget)
        if not _current.colors.get('control-border'):
            return
        state = option.state
        has_focus = bool(state & QStyle.State_HasFocus)
        keyboard_focus = has_focus and bool(state & QStyle.State_KeyboardFocusChange)
        rect = QRectF(option.rect)
        if element == QStyle.PE_FrameLineEdit:
            _stroke(painter, _control_outline(option, has_focus),
                    lambda p: p.drawRoundedRect(rect.adjusted(0, 0, -1, -1), 2, 2))
        elif element == QStyle.PE_PanelButtonCommand:
            features = int(option.features) if isinstance(option, QStyleOptionButton) else 0
            if features & int(QStyleOptionButton.Flat) and not state & (QStyle.State_Sunken | QStyle.State_On):
                return  # Fusion 不给平面按钮画底框
            default = bool(features & int(QStyleOptionButton.DefaultButton))
            _stroke(painter, _control_outline(option, keyboard_focus or default),
                    lambda p: p.drawRoundedRect(rect.adjusted(0, 1, -1, 0), 2, 2), dy=-0.5)
        elif element == QStyle.PE_IndicatorCheckBox:
            _stroke(painter, _control_outline(option, keyboard_focus),
                    lambda p: p.drawRect(rect.adjusted(0, 0, -1, -1)))
        elif element == QStyle.PE_IndicatorRadioButton:
            width = option.rect.width()
            center = QPointF(option.rect.center()) + QPointF(1, 1)
            radius = (width + (width + 1) % 2) / 2.0 - 1
            _stroke(painter, _control_outline(option, keyboard_focus),
                    lambda p: p.drawEllipse(center, radius, radius), dx=0, dy=0)
        elif element == QStyle.PE_Frame and isinstance(widget, (QTextEdit, QPlainTextEdit)):
            _stroke(painter, _control_outline(option, widget.hasFocus()),
                    lambda p: p.drawRect(rect.adjusted(0, 0, -1, -1)))

    def drawComplexControl(self, control, option, painter, widget=None):
        super().drawComplexControl(control, option, painter, widget)
        # 下拉框由 Fusion 内部调用上面的 PE_FrameLineEdit / PE_PanelButtonCommand，这里只需补数字框
        if control == QStyle.CC_SpinBox and getattr(option, 'frame', True) and _current.colors.get('control-border'):
            rect = QRectF(option.rect)
            _stroke(painter, _control_outline(option, bool(option.state & QStyle.State_HasFocus)),
                    lambda p: p.drawRoundedRect(rect.adjusted(0, 0, -1, -1), 2, 2))


class _ModernMenuStyle(QProxyStyle):
    """仅作用于 QMenu 的现代 Fluent 菜单绘制器：不改动 QApplication 全局风格，完整支持节标题高度与图标/快捷键对齐。"""

    def __init__(self):
        super().__init__('Fusion')
        self.setObjectName('tabexModernMenu')

    def styleHint(self, hint, option=None, widget=None, returnData=None):
        if hint == QStyle.SH_Menu_SupportsSections:
            return 1
        # 屏幕放不下时改为上下滚动（滚轮或上下箭头），而不是另起一列
        if hint == QStyle.SH_Menu_Scrollable:
            return 1
        return super().styleHint(hint, option, widget, returnData)

    def pixelMetric(self, metric, option=None, widget=None):
        if metric == QStyle.PM_MenuPanelWidth:
            return 1
        if metric == QStyle.PM_MenuHMargin:
            return 6
        if metric == QStyle.PM_MenuVMargin:
            return 4
        if metric == QStyle.PM_SmallIconSize:
            return 16
        return super().pixelMetric(metric, option, widget)

    def sizeFromContents(self, contents_type, option, size, widget=None):
        result = super().sizeFromContents(contents_type, option, size, widget)
        if contents_type == QStyle.CT_MenuItem and isinstance(option, QStyleOptionMenuItem):
            if option.menuItemType == QStyleOptionMenuItem.Separator:
                if option.text:
                    return QSize(max(result.width() + 24, 140), 26)
                return QSize(result.width(), 9)
            return QSize(result.width() + 26, max(result.height(), 30))
        return result

    def drawPrimitive(self, element, option, painter, widget=None):
        if element == QStyle.PE_PanelMenu:
            painter.save()
            painter.fillRect(option.rect, qcolor('menu-bg'))
            painter.setPen(QPen(qcolor('menu-border'), 1))
            painter.drawRect(QRect(option.rect).adjusted(0, 0, -1, -1))
            painter.restore()
            return
        if element == QStyle.PE_FrameMenu:
            return
        super().drawPrimitive(element, option, painter, widget)

    def drawControl(self, element, option, painter, widget=None):
        if element != QStyle.CE_MenuItem or not isinstance(option, QStyleOptionMenuItem):
            super().drawControl(element, option, painter, widget)
            return

        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        rect = option.rect
        if option.menuItemType == QStyleOptionMenuItem.Separator:
            if option.text:
                line_y = rect.top() + 5
                painter.setPen(QPen(qcolor('menu-separator'), 1))
                painter.drawLine(rect.left() + 12, line_y, rect.right() - 12, line_y)
                sec_font = QFont(option.font)
                if sec_font.pointSizeF() > 1.5:
                    sec_font.setPointSizeF(sec_font.pointSizeF() - 1.0)
                sec_font.setWeight(QFont.DemiBold)
                painter.setFont(sec_font)
                painter.setPen(qcolor('fg-muted'))
                text_rect = rect.adjusted(12, 7, -12, 0)
                painter.drawText(text_rect, Qt.AlignLeft | Qt.AlignVCenter, option.text)
            else:
                mid_y = rect.center().y()
                painter.setPen(QPen(qcolor('menu-separator'), 1))
                painter.drawLine(rect.left() + 10, mid_y, rect.right() - 10, mid_y)
            painter.restore()
            return

        enabled = bool(option.state & QStyle.State_Enabled)
        selected = enabled and bool(option.state & QStyle.State_Selected)
        pill = QRectF(rect).adjusted(4.0, 1.5, -4.0, -1.5)
        if selected:
            painter.setPen(Qt.NoPen)
            painter.setBrush(qcolor('menu-selection-bg'))
            painter.drawRoundedRect(pill, 8.0, 8.0)
            border_col = qcolor('menu-selection-border')
            if border_col.isValid() and border_col.alpha() > 0:
                painter.setPen(QPen(border_col, 1.0))
                painter.setBrush(Qt.NoBrush)
                painter.drawRoundedRect(pill.adjusted(0.5, 0.5, -0.5, -0.5), 8.0, 8.0)

        fg_col = qcolor('menu-selection-fg') if selected else (qcolor('menu-fg') if enabled else qcolor('fg-disabled'))
        muted_col = qcolor('menu-selection-fg') if selected else qcolor('fg-muted')

        # 左侧勾选标记或图标
        icon_x = rect.left() + 12
        icon_size = 16
        icon_rect = QRect(icon_x, rect.center().y() - icon_size // 2, icon_size, icon_size)
        if not option.icon.isNull():
            mode = (QIcon_Mode := (0 if enabled else 1))
            from PyQt5.QtGui import QIcon
            pixmap = option.icon.pixmap(icon_size, icon_size, QIcon.Normal if enabled else QIcon.Disabled)
            painter.drawPixmap(icon_rect, pixmap)
        if option.checked:
            pen = QPen(fg_col, 1.8)
            pen.setCapStyle(Qt.RoundCap)
            pen.setJoinStyle(Qt.RoundJoin)
            painter.setPen(pen)
            # 左侧已有图标时勾选标记画在行尾，否则看不出开关状态
            cx = icon_rect.center().x() if option.icon.isNull() else rect.right() - 16
            cy = icon_rect.center().y()
            painter.drawLine(QPointF(cx - 4.0, cy + 0.5), QPointF(cx - 1.0, cy + 3.5))
            painter.drawLine(QPointF(cx - 1.0, cy + 3.5), QPointF(cx + 4.5, cy - 3.0))

        # 文本与快捷键列
        text = option.text or ''
        label_text, shortcut_text = (text.split('\t', 1) + [''])[:2]
        label_text = label_text.replace('&', '')
        text_left = icon_rect.right() + 10
        marked = option.menuItemType == QStyleOptionMenuItem.SubMenu or (option.checked and not option.icon.isNull())
        right_pad = 26 if marked else 14
        painter.setFont(option.font)
        if shortcut_text:
            fm = painter.fontMetrics()
            sc_w = fm.horizontalAdvance(shortcut_text)
            sc_rect = QRect(rect.right() - right_pad - sc_w, rect.top(), sc_w, rect.height())
            painter.setPen(muted_col if enabled else qcolor('fg-disabled'))
            painter.drawText(sc_rect, Qt.AlignRight | Qt.AlignVCenter, shortcut_text)
            text_right = sc_rect.left() - 12
        else:
            text_right = rect.right() - right_pad
        painter.setPen(fg_col)
        painter.drawText(QRect(text_left, rect.top(), max(20, text_right - text_left), rect.height()),
                         Qt.AlignLeft | Qt.AlignVCenter, label_text)

        if option.menuItemType == QStyleOptionMenuItem.SubMenu:
            ax = rect.right() - 14
            ay = rect.center().y()
            pen = QPen(muted_col if enabled else qcolor('fg-disabled'), 1.5)
            pen.setCapStyle(Qt.RoundCap)
            pen.setJoinStyle(Qt.RoundJoin)
            painter.setPen(pen)
            painter.drawLine(QPointF(ax - 2.0, ay - 3.5), QPointF(ax + 1.5, ay))
            painter.drawLine(QPointF(ax + 1.5, ay), QPointF(ax - 2.0, ay + 3.5))
        painter.restore()


_modern_menu_style_instance = None


def apply_menu_style(menu):
    """为指定 QMenu（及其子菜单）应用主题自适应现代菜单样式。"""
    global _modern_menu_style_instance
    if menu is None:
        return
    if _modern_menu_style_instance is None:
        _modern_menu_style_instance = _ModernMenuStyle()
    if menu.style() is not _modern_menu_style_instance:
        menu.setStyle(_modern_menu_style_instance)
    for action in menu.actions():
        sub = action.menu()
        if sub is not None:
            apply_menu_style(sub)


def _refresh_menu_widget(widget):
    from PyQt5.QtWidgets import QMenu
    if isinstance(widget, QMenu):
        apply_menu_style(widget)
        widget.update()


add_widget_hook(_refresh_menu_widget)


def set_theme(theme_id):
    """切换到指定主题（可传配置值，system 按 Windows 设置解析）；返回是否发生变化。

    已存在的 Shell 视图只在深浅色变化时需要由调用方重建。"""
    global _current, _applied, _dark, _gray, _original_style, _original_palette
    theme = _THEMES.get(resolve_theme(theme_id), _THEMES['light'])
    if theme is _current and _applied:
        return False
    app = QApplication.instance()
    if _original_style is None:
        _original_style = app.style().objectName() or 'windowsvista'
        _original_palette = QPalette(app.palette())
    native_changed = theme.dark != _dark or not _applied
    _current, _applied, _dark, _gray = theme, True, theme.dark, theme.id == 'gray'
    if native_changed:
        _set_native_app_mode(theme.dark)
    if theme.native_style:
        if app.style().objectName().lower() != _original_style.lower():
            app.setStyle(_original_style)
    elif not isinstance(app.style(), _ControlBorderStyle):
        app.setStyle(_ControlBorderStyle())
    palette = QPalette(_original_palette) if theme.native_style else _build_palette(theme)
    app.setPalette(palette)
    QToolTip.setPalette(palette)
    restyle_widgets()
    for widget in app.topLevelWidgets():
        if widget.isVisible():
            apply_window_frame(widget)
    debug_print(f"[Theme] switched to {theme.id}")
    return True


def set_dark(dark, gray=False):
    """兼容旧接口：深色为 Dark Modern，gray=True 为灰色，浅色为 Light Modern。"""
    return set_theme('gray' if dark and gray else 'dark' if dark else 'light')
