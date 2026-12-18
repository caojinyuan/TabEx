"""轻量动效：尊重 Windows“显示动画”设置的淡入。"""

import ctypes
import os

from PyQt5.QtCore import QAbstractAnimation, QPropertyAnimation

FADE_MS = 140
_cache = {}


def animations_enabled():
    """系统未关闭客户区动画，且未设置 TABEX_NO_ANIMATION 时返回 True。"""
    if os.environ.get('TABEX_NO_ANIMATION'):
        return False
    if 'system' not in _cache:
        enabled = True
        if os.name == 'nt':
            try:
                flag = ctypes.c_int(1)
                if ctypes.windll.user32.SystemParametersInfoW(0x1042, 0, ctypes.byref(flag), 0):  # SPI_GETCLIENTAREAANIMATION
                    enabled = bool(flag.value)
            except (OSError, AttributeError):
                enabled = True
        _cache['system'] = enabled
    return _cache['system']


def fade_in(widget, duration=FADE_MS):
    """把顶层窗口从透明淡入到当前不透明度；动画被关闭时什么也不做。返回动画对象或 None。"""
    if not animations_enabled() or duration <= 0:
        return None
    target = widget.windowOpacity() or 1.0
    widget.setWindowOpacity(0.0)
    animation = QPropertyAnimation(widget, b'windowOpacity', widget)
    animation.setDuration(duration)
    animation.setStartValue(0.0)
    animation.setEndValue(target)
    animation.start(QAbstractAnimation.DeleteWhenStopped)
    return animation
