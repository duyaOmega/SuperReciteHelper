#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""SuperReciteHelper 桌面 UI 包（PEP 562 惰性导入，确保无 PyQt6 环境可安全导入 theme_tokens）。"""

from importlib import import_module

_LAZY_EXPORTS = {
    # 纯 Python 主题 token（零 PyQt6 依赖）
    "DARK": (".theme_tokens", "DARK"),
    "LIGHT": (".theme_tokens", "LIGHT"),
    "SPACING": (".theme_tokens", "SPACING"),
    "THEMES": (".theme_tokens", "THEMES"),
    "TYPOGRAPHY": (".theme_tokens", "TYPOGRAPHY"),
    # 题型名称映射（零 PyQt6 依赖）
    "TYPE_LABELS": ("src.core.question", "TYPE_LABELS"),
    # PyQt6 主窗口
    "QuizWindow": (".ui_pyqt", "QuizWindow"),
    "normalize_keyboard_text": (".ui_pyqt", "normalize_keyboard_text"),
    # PyQt6 题库管理 / 统计 / 编辑弹窗
    "BankManagerStatsDialog": (".ui_pyqt_dialogs", "BankManagerStatsDialog"),
    "ManualEditsDialog": (".ui_pyqt_dialogs", "ManualEditsDialog"),
    "QuestionDetailDialog": (".ui_pyqt_dialogs", "QuestionDetailDialog"),
    "QuestionEditDialog": (".ui_pyqt_dialogs", "QuestionEditDialog"),
    "show_frequency_stats_dialog": (".ui_pyqt_dialogs", "show_frequency_stats_dialog"),
    "show_manual_edits_dialog": (".ui_pyqt_dialogs", "show_manual_edits_dialog"),
    "show_question_detail_dialog": (".ui_pyqt_dialogs", "show_question_detail_dialog"),
    "show_question_edit_dialog": (".ui_pyqt_dialogs", "show_question_edit_dialog"),
    # PyQt6 预导入预览弹窗
    "ImportPreviewDialog": (".ui_import_dialog", "ImportPreviewDialog"),
    "LLMRepairThread": (".ui_import_dialog", "LLMRepairThread"),
    "ParseFilesThread": (".ui_import_dialog", "ParseFilesThread"),
    "show_import_preview_dialog": (".ui_import_dialog", "show_import_preview_dialog"),
    # PyQt6 设置弹窗
    "LLMConnectionTestThread": (".ui_settings_dialog", "LLMConnectionTestThread"),
    "SettingsDialog": (".ui_settings_dialog", "SettingsDialog"),
    "get_llm_config_from_state": (".ui_settings_dialog", "get_llm_config_from_state"),
    "get_update_settings_from_state": (".ui_settings_dialog", "get_update_settings_from_state"),
    "has_llm_configured": (".ui_settings_dialog", "has_llm_configured"),
    "show_settings_dialog": (".ui_settings_dialog", "show_settings_dialog"),
    # PyQt6 自动更新弹窗与工作线程
    "UpdateAvailableDialog": (".ui_update_dialog", "UpdateAvailableDialog"),
    "UpdateCheckThread": (".ui_update_dialog", "UpdateCheckThread"),
    "UpdateDownloadThread": (".ui_update_dialog", "UpdateDownloadThread"),
    "show_update_dialog": (".ui_update_dialog", "show_update_dialog"),
}

__all__ = sorted(_LAZY_EXPORTS.keys())


def __getattr__(name: str):
    spec = _LAZY_EXPORTS.get(name)
    if spec is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    mod_name, attr_name = spec
    module = (
        import_module(mod_name, __name__)
        if mod_name.startswith(".")
        else import_module(mod_name)
    )
    value = getattr(module, attr_name)
    globals()[name] = value
    return value


def __dir__():
    return sorted(set(globals().keys()) | set(__all__))