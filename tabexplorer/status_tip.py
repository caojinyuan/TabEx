"""标题栏状态卡片的纯文本数据，可安全地跨线程传递。"""

from dataclasses import dataclass


@dataclass(frozen=True)
class StatusTip:
    title: str
    caption: str = ''
    rows: tuple[tuple[str, str], ...] = ()
    progress: int | None = None
    warning: bool = False
    critical: bool = False
    hint: str = ''
    warning_rows: tuple[str, ...] = ()
    critical_rows: tuple[str, ...] = ()
    success_rows: tuple[str, ...] = ()
