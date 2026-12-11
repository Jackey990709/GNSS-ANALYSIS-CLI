"""界面深色模式支持：跟随 Windows 系统主题自动切换。

浅色模式下不做任何改动，完全保持原有外观；深色模式下使用 Fusion 深色调色板，
并把 .ui 文件里硬编码的浅色样式（如 rgb(240, 240, 240)、silver）替换为深色配色。
"""

from __future__ import annotations

import re
import sys
from typing import Iterator, Optional

from PySide6.QtCore import QObject, Qt
from PySide6.QtGui import QColor, QGuiApplication, QPalette
from PySide6.QtWidgets import QApplication, QWidget

# 记录 widget 自身 styleSheet 的原始内容，切回浅色时用于完整还原。
_LIGHT_QSS_ATTR = "_theme_light_qss"

# 硬编码的浅色 -> 深色映射，键为归一化后的 "r,g,b"。
_RGB_PATTERN = re.compile(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", re.IGNORECASE)
_RGB_DARK_MAP = {
    "240,240,240": "#2b2b2b",  # 面板背景
    "180,180,180": "#3d3d3d",  # 按钮 hover 背景
    "234,199,152": "#6b4f33",  # 删除按钮 hover 背景
}

# 命名颜色只处理边框灰，避免误改 white/black 文字色。
_NAMED_PATTERN = re.compile(r"\b(silver|gray|grey)\b", re.IGNORECASE)
_NAMED_DARK_MAP = {"silver": "#5a5a5a", "gray": "#5a5a5a", "grey": "#5a5a5a"}

_DARK_COLORS = {
    QPalette.ColorRole.Window: "#2b2b2b",
    QPalette.ColorRole.WindowText: "#e6e6e6",
    QPalette.ColorRole.Base: "#232323",
    QPalette.ColorRole.AlternateBase: "#303030",
    QPalette.ColorRole.ToolTipBase: "#2b2b2b",
    QPalette.ColorRole.ToolTipText: "#e6e6e6",
    QPalette.ColorRole.Text: "#e6e6e6",
    QPalette.ColorRole.Button: "#353535",
    QPalette.ColorRole.ButtonText: "#e6e6e6",
    QPalette.ColorRole.BrightText: "#ff5555",
    QPalette.ColorRole.Link: "#4da3ff",
    QPalette.ColorRole.Highlight: "#2a7fd4",
    QPalette.ColorRole.HighlightedText: "#ffffff",
    QPalette.ColorRole.Light: "#4a4a4a",
    QPalette.ColorRole.Midlight: "#414141",
    QPalette.ColorRole.Mid: "#3a3a3a",
    QPalette.ColorRole.Dark: "#1e1e1e",
    QPalette.ColorRole.Shadow: "#141414",
}

# 深色模式下禁用态的浅色控件需要更暗的文字，保证仍能看出"不可用"。
_DARK_DISABLED_COLORS = {
    QPalette.ColorRole.WindowText: "#7a7a7a",
    QPalette.ColorRole.Text: "#7a7a7a",
    QPalette.ColorRole.ButtonText: "#7a7a7a",
}


def _build_dark_palette() -> QPalette:
    palette = QPalette()
    for role, color in _DARK_COLORS.items():
        palette.setColor(role, QColor(color))
    for role, color in _DARK_DISABLED_COLORS.items():
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor(color))
    return palette


def _windows_apps_use_light_theme() -> Optional[bool]:
    """读取注册表判断 Windows 应用是否使用浅色主题，读不到时返回 None。"""
    if sys.platform != "win32":
        return None
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
    except OSError:
        return None
    return bool(value)


def detect_system_dark() -> bool:
    """系统是否为深色主题；无法判断时按浅色处理，保持原有外观。"""
    hints = QGuiApplication.styleHints()
    if hints is not None:
        scheme = hints.colorScheme()
        if scheme == Qt.ColorScheme.Dark:
            return True
        if scheme == Qt.ColorScheme.Light:
            return False
    return _windows_apps_use_light_theme() is False


def _iter_widgets(root: QWidget) -> Iterator[QWidget]:
    yield root
    yield from root.findChildren(QWidget)


def _contains_light_color(qss: str) -> bool:
    if not qss:
        return False
    for match in _RGB_PATTERN.finditer(qss):
        if ",".join(match.groups()) in _RGB_DARK_MAP:
            return True
    return _NAMED_PATTERN.search(qss) is not None


def _to_dark_qss(qss: str) -> str:
    def replace_rgb(match: re.Match) -> str:
        return _RGB_DARK_MAP.get(",".join(match.groups()), match.group(0))  # type: ignore

    def replace_named(match: re.Match) -> str:
        return _NAMED_DARK_MAP.get(match.group(1).lower(), match.group(0))  # type: ignore

    return _NAMED_PATTERN.sub(replace_named, _RGB_PATTERN.sub(replace_rgb, qss))


def apply_widget_theme(root: QWidget, dark: bool) -> None:
    """替换 root 及其子控件自身 styleSheet 中的硬编码浅色（浅色模式完整还原）。"""
    for widget in _iter_widgets(root):
        qss = getattr(widget, _LIGHT_QSS_ATTR, None)
        if qss is None:
            qss = widget.styleSheet()
            if not _contains_light_color(qss):
                continue
            setattr(widget, _LIGHT_QSS_ATTR, qss)
        widget.setStyleSheet(_to_dark_qss(qss) if dark else qss)


class ThemeManager(QObject):
    """应用级主题管理：深色调色板 + 控件样式，并跟随系统主题变化。"""

    def __init__(self, app: QApplication):
        super().__init__(app)
        self._app = app
        self._dark = False
        self._roots: list[QWidget] = []

    @property
    def dark(self) -> bool:
        return self._dark

    def install(self) -> None:
        self._dark = detect_system_dark()
        if self._dark:
            self._app.setPalette(_build_dark_palette())
        self._app.styleHints().colorSchemeChanged.connect(self.on_color_scheme_changed)

    def register(self, widget: QWidget) -> None:
        if widget not in self._roots:
            self._roots.append(widget)
        apply_widget_theme(widget, self._dark)

    def on_color_scheme_changed(self, scheme: Qt.ColorScheme) -> None:
        dark = scheme == Qt.ColorScheme.Dark
        if dark == self._dark:
            return
        self._dark = dark
        if dark:
            self._app.setPalette(_build_dark_palette())
        else:
            self._app.setPalette(self._app.style().standardPalette())
        for widget in self._roots:
            apply_widget_theme(widget, dark)


_manager: Optional[ThemeManager] = None


def install(app: QApplication) -> ThemeManager:
    global _manager
    _manager = ThemeManager(app)
    _manager.install()
    return _manager


def register(widget: QWidget) -> None:
    if _manager is not None:
        _manager.register(widget)


def is_dark() -> bool:
    if _manager is None:
        return detect_system_dark()
    return _manager.dark
