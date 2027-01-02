#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""纯 Python 主题设计 Token（零 PyQt6 依赖，可供桌面端与 Web 构建脚本共享）。"""

FONT_SCALE_MIN = 0.85
FONT_SCALE_MAX = 1.50
FONT_SCALE_DEFAULT = 1.0

LIGHT = {
    # 基础画布与表面
    "bg": "#f7f9fc",
    "surface": "#ffffff",
    "surface_alt": "#f1f4f9",
    "surface_hover": "#e6ebf3",
    "border": "#e2e8f0",
    "input_border": "#cbd5e1",
    # 文字层级
    "text": "#0f172a",
    "text_secondary": "#334155",
    "muted": "#64748b",
    "faint": "#94a3b8",
    "subtle": "#9aa5b6",
    # 品牌主色与强调色
    "primary": "#1570ef",
    "primary_hover": "#175cd3",
    "primary_disabled": "#a4c8ff",
    "accent_bg": "#eff6ff",
    "accent_text": "#1570ef",
    # 语义反馈：正确 / 错误 / 警告
    "ok_bg": "#ecfdf3",
    "ok_bg_hover": "#d1fae5",
    "ok_border": "#6ce9a6",
    "ok_text": "#027a48",
    "err_bg": "#fff1f2",
    "err_bg_hover": "#ffe4e6",
    "err_border": "#fda4af",
    "err_text": "#b42318",
    "warn_text": "#b54708",
    "warning": "#d97706",
    "warning_bg": "#fffbeb",
    "warning_border": "#fcd34d",
    # 表格与辅助边框
    "grid": "#eef2f6",
    "header_bg": "#f8fafc",
    "add_border": "#a4c8ff",
    # v6 新增：卡片阴影、徽章、侧边栏、代码块与滚动条
    "card_shadow": "rgba(15, 23, 42, 0.06)",
    "badge_bg": "#eef4ff",
    "badge_text": "#1d4ed8",
    "sidebar_bg": "#f2f5fa",
    "sidebar_active": "#e6f0ff",
    "sidebar_active_text": "#1570ef",
    "sidebar_hover": "#e8edf5",
    "scrollbar_track": "transparent",
    "scrollbar_thumb": "#cbd5e1",
    "scrollbar_thumb_hover": "#94a3b8",
    "code_bg": "#f1f5f9",
    "overlay_bg": "rgba(15, 23, 42, 0.45)",
}

DARK = {
    # 基础画布与表面
    "bg": "#0d1117",
    "surface": "#161b22",
    "surface_alt": "#1d242e",
    "surface_hover": "#262f3c",
    "border": "#28313e",
    "input_border": "#3b4554",
    # 文字层级
    "text": "#edf2f7",
    "text_secondary": "#c7d1de",
    "muted": "#94a3b8",
    "faint": "#7a8699",
    "subtle": "#647082",
    # 品牌主色与强调色
    "primary": "#3b82f6",
    "primary_hover": "#60a5fa",
    "primary_disabled": "#2a456b",
    "accent_bg": "#17253e",
    "accent_text": "#7cb3ff",
    # 语义反馈：正确 / 错误 / 警告
    "ok_bg": "#0f241c",
    "ok_bg_hover": "#163528",
    "ok_border": "#2d6f4e",
    "ok_text": "#63d99b",
    "err_bg": "#2b1418",
    "err_bg_hover": "#3b1b21",
    "err_border": "#883d42",
    "err_text": "#ff9ea3",
    "warn_text": "#f0b467",
    "warning": "#f59e0b",
    "warning_bg": "#292011",
    "warning_border": "#7c561b",
    # 表格与辅助边框
    "grid": "#222a35",
    "header_bg": "#1b212b",
    "add_border": "#335382",
    # v6 新增：卡片阴影、徽章、侧边栏、代码块与滚动条
    "card_shadow": "rgba(0, 0, 0, 0.35)",
    "badge_bg": "#1a2944",
    "badge_text": "#8ab8ff",
    "sidebar_bg": "#11161d",
    "sidebar_active": "#1b2c47",
    "sidebar_active_text": "#7cb3ff",
    "sidebar_hover": "#1b222c",
    "scrollbar_track": "transparent",
    "scrollbar_thumb": "#35404f",
    "scrollbar_thumb_hover": "#4d5c70",
    "code_bg": "#11161d",
    "overlay_bg": "rgba(0, 0, 0, 0.65)",
}

THEMES = {"light": LIGHT, "dark": DARK}

TYPOGRAPHY = {
    "font_family": '"Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", "Segoe UI", sans-serif',
    "mono_family": '"JetBrains Mono", "Cascadia Code", "Consolas", "SFMono-Regular", monospace',
    "size_xs": 12,
    "size_sm": 13,
    "size_md": 14,
    "size_base": 15,
    "size_lg": 17,
    "size_xl": 20,
    "size_2xl": 22,
    "line_height": 1.65,
}

SPACING = {
    "xs": 4,
    "sm": 8,
    "md": 12,
    "lg": 16,
    "xl": 20,
    "2xl": 28,
    "radius_sm": 6,
    "radius_md": 8,
    "radius_lg": 10,
    "radius_xl": 12,
    "radius_pill": 999,
}


def clamp_font_scale(scale) -> float:
    """将字体缩放比例限制在 [FONT_SCALE_MIN, FONT_SCALE_MAX] 安全范围内。"""
    try:
        val = float(scale)
    except (TypeError, ValueError):
        return FONT_SCALE_DEFAULT
    if val != val:  # NaN guard
        return FONT_SCALE_DEFAULT
    return round(max(FONT_SCALE_MIN, min(FONT_SCALE_MAX, val)), 2)


def render_css_variables(header_comment: str | None = None) -> str:
    """将 LIGHT / DARK token 渲染为 Web 使用的 CSS 变量表。"""
    def _block(name: str, token_map: dict) -> str:
        lines = [f':root[data-theme="{name}"] {{']
        lines.extend(f'  --{k.replace("_", "-")}: {v};' for k, v in token_map.items())
        lines.append("}")
        return "\n".join(lines)

    banner = (
        header_comment
        if header_comment is not None
        else "/* 本文件由 web/tools/build_assets.py 自动生成（token 来源：src/ui/theme_tokens.py），请勿手改。 */"
    )
    return f"{banner}\n\n{_block('light', LIGHT)}\n\n{_block('dark', DARK)}\n"


__all__ = [
    "DARK",
    "FONT_SCALE_DEFAULT",
    "FONT_SCALE_MAX",
    "FONT_SCALE_MIN",
    "LIGHT",
    "SPACING",
    "THEMES",
    "TYPOGRAPHY",
    "clamp_font_scale",
    "render_css_variables",
]
