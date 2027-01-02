#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""应用主题定义、PyQt6 兼容配色切换与可缩放 QSS 样式生成（浅色 / 深色）。

颜色与排版 token 定义在 ``src/ui/theme_tokens.py``（零 PyQt6 依赖），
本模块负责桌面端主题状态、字体缩放比例及现代 QSS 组件样式表生成。
"""

import html
import re
from string import Template

try:
    from PyQt6.QtCore import Qt
    from PyQt6.QtGui import QFont
except ImportError:  # pragma: no cover - headless / non-Qt environments
    Qt = None
    QFont = None

from .theme_tokens import (
    DARK,
    FONT_SCALE_DEFAULT,
    FONT_SCALE_MAX,
    FONT_SCALE_MIN,
    LIGHT,
    SPACING,
    THEMES,
    TYPOGRAPHY,
    clamp_font_scale,
    render_css_variables,
)

_active = "light"
_font_scale = FONT_SCALE_DEFAULT
_APP_QSS_CACHE: dict[tuple[str, float], str] = {}
_COMPONENT_STYLES_CACHE: dict[tuple[str, float], dict[str, str]] = {}
_LAST_APPLIED_APP_QSS: str | None = None
_LAST_APPLIED_APP_FONT_PX: int | None = None
_LAST_APPLIED_SCHEME: str | None = None


def active_name() -> str:
    """返回当前主题名（light / dark）。"""
    return _active


def tokens() -> dict:
    """返回当前主题的颜色 token 表。"""
    return THEMES[_active]


def set_active(name: str) -> str:
    """仅切换内部主题状态，不触碰应用级配色。"""
    global _active
    if name in THEMES:
        _active = name
    return _active


def get_font_scale() -> float:
    """返回当前全局字体缩放比例（0.85 ~ 1.35）。"""
    return _font_scale


def set_font_scale(scale: float) -> float:
    """设置全局字体缩放比例（自动限制在 0.85 ~ 1.35）。"""
    global _font_scale
    _font_scale = clamp_font_scale(scale)
    return _font_scale


def scale_px(value: float, font_scale: float | None = None) -> int:
    """按当前或指定字体缩放比例缩放像素值。"""
    factor = _font_scale if font_scale is None else clamp_font_scale(font_scale)
    return max(1, int(round(float(value) * factor)))


def scale_qss(qss: str, font_scale: float | None = None, *, fonts_only: bool = True) -> str:
    """缩放 QSS 中的字号（默认仅缩放 font-size，保持边框/圆角 crisp）。"""
    factor = _font_scale if font_scale is None else clamp_font_scale(font_scale)
    if abs(factor - 1.0) < 1e-6:
        return qss

    if fonts_only:
        def _repl_font(match):
            val = max(9, int(round(float(match.group(1)) * factor)))
            return f"font-size: {val}px"

        return re.sub(r"font-size\s*:\s*(\d+(?:\.\d+)?)px", _repl_font, qss)

    def _repl_px(match):
        val = max(1, int(round(float(match.group(1)) * factor)))
        return f"{val}px"

    return re.sub(r"(\d+(?:\.\d+)?)px", _repl_px, qss)


_APP_QSS_TEMPLATE = Template(
    """
QMainWindow, QDialog {
    background-color: $bg;
    color: $text;
    font-family: $font_family;
    font-size: ${fs_base}px;
}
QMessageBox {
    background-color: $surface;
    color: $text;
}
QMessageBox QLabel {
    color: $text;
    font-size: ${fs_base}px;
}
QToolTip {
    background-color: $surface;
    color: $text;
    border: 1px solid $border;
    border-radius: 6px;
    padding: 5px 8px;
    font-size: ${fs_sm}px;
}
QMenu {
    background-color: $surface;
    color: $text;
    border: 1px solid $border;
    border-radius: 8px;
    padding: 4px;
}
QMenu::item {
    padding: 6px 14px;
    border-radius: 6px;
}
QMenu::item:selected {
    background-color: $sidebar_active;
    color: $sidebar_active_text;
}
QMenu::separator {
    height: 1px;
    background: $border;
    margin: 4px 8px;
}
QSplitter::handle {
    background-color: $border;
}
QSplitter::handle:hover {
    background-color: $primary;
}
QScrollBar:vertical {
    background: $scrollbar_track;
    width: 10px;
    margin: 2px;
}
QScrollBar::handle:vertical {
    background: $scrollbar_thumb;
    min-height: 28px;
    border-radius: 4px;
}
QScrollBar::handle:vertical:hover {
    background: $scrollbar_thumb_hover;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical,
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {
    background: transparent;
    height: 0px;
}
QScrollBar:horizontal {
    background: $scrollbar_track;
    height: 10px;
    margin: 2px;
}
QScrollBar::handle:horizontal {
    background: $scrollbar_thumb;
    min-width: 28px;
    border-radius: 4px;
}
QScrollBar::handle:horizontal:hover {
    background: $scrollbar_thumb_hover;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal,
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {
    background: transparent;
    width: 0px;
}
QStatusBar {
    background-color: $surface;
    color: $muted;
    border-top: 1px solid $border;
    font-size: ${fs_sm}px;
}
"""
)


_COMPONENT_TEMPLATES = {
    "sidebar": Template(
        "QWidget { background: $sidebar_bg; border-right: 1px solid $border; }"
    ),
    "sidebar_item": Template(
        "QPushButton { background: transparent; color: $text_secondary; border: none;"
        " border-radius: 8px; padding: 8px 12px; text-align: left; font-size: ${fs_md}px; }"
        "QPushButton:hover { background: $sidebar_hover; color: $text; }"
    ),
    "sidebar_item_active": Template(
        "QPushButton { background: $sidebar_active; color: $sidebar_active_text;"
        " border: 1px solid $add_border; border-radius: 8px; padding: 8px 12px;"
        " text-align: left; font-size: ${fs_md}px; font-weight: 600; }"
    ),
    "card": Template(
        "QFrame { background: $surface; border: 1.5px solid $border; border-radius: 10px; }"
    ),
    "card_hover": Template(
        "QFrame { background: $surface; border: 1.5px solid $border; border-radius: 10px; }"
        "QFrame:hover { background: $surface_alt; border-color: $input_border; }"
    ),
    "card_selected": Template(
        "QFrame { background: $accent_bg; border: 2px solid $primary; border-radius: 10px; }"
    ),
    "card_correct": Template(
        "QFrame { background: $ok_bg; border: 1.5px solid $ok_border; border-radius: 10px; }"
    ),
    "card_wrong": Template(
        "QFrame { background: $err_bg; border: 1.5px solid $err_border; border-radius: 10px; }"
    ),
    "card_dimmed": Template(
        "QFrame { background: $bg; border: 1.5px solid $border; border-radius: 10px; }"
    ),
    "badge": Template(
        "QLabel { background: $badge_bg; color: $badge_text; font-size: ${fs_sm}px;"
        " font-weight: 600; padding: 2px 10px; border-radius: 10px; }"
    ),
    "badge_ok": Template(
        "QLabel { background: $ok_bg; color: $ok_text; border: 1px solid $ok_border;"
        " font-size: ${fs_sm}px; font-weight: 600; padding: 2px 10px; border-radius: 10px; }"
    ),
    "badge_err": Template(
        "QLabel { background: $err_bg; color: $err_text; border: 1px solid $err_border;"
        " font-size: ${fs_sm}px; font-weight: 600; padding: 2px 10px; border-radius: 10px; }"
    ),
    "badge_warn": Template(
        "QLabel { background: $warning_bg; color: $warn_text; border: 1px solid $warning_border;"
        " font-size: ${fs_sm}px; font-weight: 600; padding: 2px 10px; border-radius: 10px; }"
    ),
    "pill": Template(
        "QPushButton { background: $surface_alt; color: $text_secondary; border: 1px solid $border;"
        " border-radius: 14px; padding: 4px 12px; font-size: ${fs_sm}px; font-weight: 500; }"
        "QPushButton:hover { background: $surface_hover; color: $text; }"
    ),
    "pill_active": Template(
        "QPushButton { background: $primary; color: #ffffff; border: 1px solid $primary;"
        " border-radius: 14px; padding: 4px 12px; font-size: ${fs_sm}px; font-weight: 600; }"
        "QPushButton:hover { background: $primary_hover; }"
    ),
    "btn_primary": Template(
        "QPushButton { background: $primary; color: #ffffff; border: none;"
        " border-radius: 8px; padding: 8px 20px; font-size: ${fs_base}px; font-weight: 600; }"
        "QPushButton:hover { background: $primary_hover; }"
        "QPushButton:disabled { background: $primary_disabled; color: #ffffff; }"
    ),
    "btn_ghost": Template(
        "QPushButton { background: $surface_alt; color: $text_secondary; border: 1px solid $input_border;"
        " border-radius: 8px; padding: 7px 14px; font-size: ${fs_md}px; font-weight: 500; }"
        "QPushButton:hover { background: $surface_hover; color: $text; }"
        "QPushButton:disabled { color: $faint; }"
    ),
    "btn_danger": Template(
        "QPushButton { background: $err_bg; color: $err_text; border: 1px solid $err_border;"
        " border-radius: 8px; padding: 7px 14px; font-size: ${fs_md}px; font-weight: 600; }"
        "QPushButton:hover { background: $err_bg_hover; }"
        "QPushButton:disabled { background: $surface_alt; color: $faint; border-color: $border; }"
    ),
    "btn_header": Template(
        "QPushButton { background: transparent; color: $muted; border: none;"
        " font-size: ${fs_md}px; padding: 5px 10px; border-radius: 6px; }"
        "QPushButton:hover { color: $text; background: $surface_alt; }"
    ),
    "input": Template(
        "QLineEdit, QPlainTextEdit, QTextEdit { border: 1px solid $input_border; border-radius: 8px;"
        " padding: 7px 11px; font-size: ${fs_base}px; color: $text; background: $surface; }"
        "QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus { border: 1.5px solid $primary; }"
    ),
    "combo": Template(
        "QComboBox { border: 1px solid $input_border; border-radius: 8px; padding: 6px 12px;"
        " font-size: ${fs_md}px; color: $text; background: $surface; }"
        "QComboBox:hover { border-color: $primary; }"
        "QComboBox::drop-down { border: none; width: 22px; }"
        "QComboBox QAbstractItemView { background: $surface; color: $text;"
        " border: 1px solid $border; selection-background-color: $sidebar_active;"
        " selection-color: $sidebar_active_text; }"
    ),
    "table": Template(
        "QTableWidget, QTableView { border: 1px solid $border; border-radius: 8px;"
        " gridline-color: $grid; background: $surface; color: $text; font-size: ${fs_md}px;"
        " selection-background-color: $sidebar_active; selection-color: $sidebar_active_text; }"
        "QHeaderView::section { background: $header_bg; color: $muted; font-size: ${fs_sm}px;"
        " font-weight: 600; padding: 7px 8px; border: none; border-bottom: 1px solid $border; }"
    ),
    "progress": Template(
        "QProgressBar { background: $surface_alt; border-radius: 3px; border: none; }"
        "QProgressBar::chunk { background: $primary; border-radius: 3px; }"
    ),
    "dialog": Template(
        "QDialog { background: $surface; color: $text; }"
    ),
    "banner_warn": Template(
        "QFrame { background: $warning_bg; border: 1px solid $warning_border; border-radius: 8px; }"
        "QLabel { color: $warn_text; font-size: ${fs_md}px; background: transparent; border: none; }"
    ),
}


def _template_vars(tk: dict | None = None, font_scale: float | None = None) -> dict:
    base = dict(tk if tk is not None else tokens())
    factor = _font_scale if font_scale is None else clamp_font_scale(font_scale)
    base.update({
        "font_family": TYPOGRAPHY["font_family"],
        "mono_family": TYPOGRAPHY["mono_family"],
        "fs_xs": max(9, int(round(TYPOGRAPHY["size_xs"] * factor))),
        "fs_sm": max(10, int(round(TYPOGRAPHY["size_sm"] * factor))),
        "fs_md": max(10, int(round(TYPOGRAPHY["size_md"] * factor))),
        "fs_base": max(11, int(round(TYPOGRAPHY["size_base"] * factor))),
        "fs_lg": max(12, int(round(TYPOGRAPHY["size_lg"] * factor))),
        "fs_xl": max(14, int(round(TYPOGRAPHY["size_xl"] * factor))),
        "fs_2xl": max(16, int(round(TYPOGRAPHY["size_2xl"] * factor))),
    })
    return base


def _builtin_theme_key(tk: dict | None) -> str | None:
    if tk is None:
        return _active
    if tk is LIGHT:
        return "light"
    if tk is DARK:
        return "dark"
    return None


def build_app_qss(tk: dict | None = None, font_scale: float | None = None) -> str:
    """构建应用级 QSS（包含窗口、弹窗、滚动条、菜单与提示样式，内置主题自动缓存）。"""
    factor = _font_scale if font_scale is None else clamp_font_scale(font_scale)
    tkey = _builtin_theme_key(tk)
    if tkey is not None:
        cache_key = (tkey, factor)
        cached = _APP_QSS_CACHE.get(cache_key)
        if cached is not None:
            return cached
        rendered = _APP_QSS_TEMPLATE.substitute(_template_vars(THEMES[tkey], factor))
        _APP_QSS_CACHE[cache_key] = rendered
        return rendered
    return _APP_QSS_TEMPLATE.substitute(_template_vars(tk, factor))


def build_component_styles(tk: dict | None = None, font_scale: float | None = None) -> dict:
    """构建现代组件 QSS 样式表字典（内置主题自动缓存，避免高频悬停/点击重复渲染模板）。"""
    factor = _font_scale if font_scale is None else clamp_font_scale(font_scale)
    tkey = _builtin_theme_key(tk)
    if tkey is not None:
        cache_key = (tkey, factor)
        cached = _COMPONENT_STYLES_CACHE.get(cache_key)
        if cached is not None:
            return cached
        tv = _template_vars(THEMES[tkey], factor)
        rendered = {k: tpl.substitute(tv) for k, tpl in _COMPONENT_STYLES_CACHE_SRC.items()}
        _COMPONENT_STYLES_CACHE[cache_key] = rendered
        return rendered
    tv = _template_vars(tk, factor)
    return {k: tpl.substitute(tv) for k, tpl in _COMPONENT_TEMPLATES.items()}


_COMPONENT_STYLES_CACHE_SRC = _COMPONENT_TEMPLATES


def format_readable_html(
    text: str,
    *,
    line_height_pct: int = 165,
    is_code: bool = False,
) -> str:
    """将纯文本安全转换为带舒适行距的 QLabel 富文本（自动转义 HTML 特殊字符）。"""
    raw = str(text or "")
    if not raw:
        return ""
    escaped = html.escape(raw)
    if is_code:
        return (
            f"<pre style='margin:0; white-space:pre-wrap; line-height:{line_height_pct}%;'>"
            f"{escaped}</pre>"
        )
    # 保留多行缩进与空行，同时赋予清晰行距
    body = escaped.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")
    return f"<div style='line-height:{line_height_pct}%;'>{body}</div>"


def apply(app, name: str, font_scale: float | None = None) -> None:
    """切换主题：更新内部 token、同步应用字体与配色方案（兼容 PyQt6 6.5–6.12+）并按需应用全局 QSS。

    对重复相同的 QSS / 配色方案自动跳过，避免无意义的全局控件重绘与卡顿。
    """
    global _LAST_APPLIED_APP_QSS, _LAST_APPLIED_APP_FONT_PX, _LAST_APPLIED_SCHEME

    set_active(name)
    if font_scale is not None:
        set_font_scale(font_scale)

    if app is None:
        return

    if Qt is not None and hasattr(app, "styleHints") and _LAST_APPLIED_SCHEME != _active:
        hints = app.styleHints()
        color_scheme_enum = getattr(Qt, "ColorScheme", None)
        if hints is not None and color_scheme_enum is not None and hasattr(hints, "setColorScheme"):
            scheme = color_scheme_enum.Dark if _active == "dark" else color_scheme_enum.Light
            try:
                hints.setColorScheme(scheme)
                _LAST_APPLIED_SCHEME = _active
            except Exception:
                pass

    target_px = scale_px(TYPOGRAPHY["size_base"], _font_scale)
    if QFont is not None and hasattr(app, "font") and hasattr(app, "setFont") and _LAST_APPLIED_APP_FONT_PX != target_px:
        try:
            f = QFont(app.font())
            f.setPixelSize(target_px)
            app.setFont(f)
            _LAST_APPLIED_APP_FONT_PX = target_px
        except Exception:
            pass

    if hasattr(app, "setStyleSheet"):
        qss = build_app_qss(tokens(), _font_scale)
        if qss != _LAST_APPLIED_APP_QSS:
            try:
                app.setStyleSheet(qss)
                _LAST_APPLIED_APP_QSS = qss
            except Exception:
                pass


def initial(app, saved_name: str | None) -> str:
    """决定启动主题：优先用户上次选择，否则安全跟随系统（兼容 PyQt6 6.5–6.8+）。"""
    if saved_name in THEMES:
        return saved_name
    if app is not None and Qt is not None and hasattr(app, "styleHints"):
        hints = app.styleHints()
        color_scheme_enum = getattr(Qt, "ColorScheme", None)
        if hints is not None and color_scheme_enum is not None and hasattr(hints, "colorScheme"):
            try:
                if hints.colorScheme() == color_scheme_enum.Dark:
                    return "dark"
            except Exception:
                pass
    return "light"


__all__ = [
    "DARK",
    "FONT_SCALE_DEFAULT",
    "FONT_SCALE_MAX",
    "FONT_SCALE_MIN",
    "LIGHT",
    "SPACING",
    "THEMES",
    "TYPOGRAPHY",
    "active_name",
    "apply",
    "build_app_qss",
    "build_component_styles",
    "clamp_font_scale",
    "format_readable_html",
    "get_font_scale",
    "initial",
    "render_css_variables",
    "scale_px",
    "scale_qss",
    "set_active",
    "set_font_scale",
    "tokens",
]
