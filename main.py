#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""SuperReciteHelper v6 桌面端程序入口（免前置弹窗，直接进入多题库工作区）。"""

import os
import sys

from PyQt6.QtCore import QTimer
from PyQt6.QtGui import QIcon
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.core.parser import build_parse_candidates
from src.core.question_bank import (
    list_banks,
    load_app_state,
    save_bank,
    set_last_active_bank_id,
)
from src.ui import theme
from src.ui.ui_pyqt import QuizWindow
from src.version import APP_NAME, APP_VERSION


def resource_path(relative_path: str) -> str:
    """兼容源码运行与 PyInstaller 单文件打包（sys._MEIPASS）的资源路径解析。"""
    base_dir = getattr(sys, "_MEIPASS", None)
    if not base_dir:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, relative_path)


def _load_app_icon() -> QIcon | None:
    icon_file = resource_path(os.path.join("assets", "icon.ico"))
    if os.path.isfile(icon_file):
        icon = QIcon(icon_file)
        if not icon.isNull():
            return icon
    return None


def _migrate_legacy_last_files(state: dict) -> dict | None:
    """若工作区尚无托管题库但存在旧版 last_open_files，平滑迁移首个有效题库。"""
    legacy_files = [
        p for p in (state.get("last_open_files") or [])
        if isinstance(p, str) and os.path.isfile(p)
    ]
    if not legacy_files:
        return None

    all_questions = []
    valid_sources = []
    for path in legacy_files:
        try:
            candidates = build_parse_candidates(path)
            if candidates and candidates[0][1]:
                all_questions.extend(candidates[0][1])
                valid_sources.append(path)
        except Exception:
            continue

    if not all_questions:
        return None

    for idx, q in enumerate(all_questions, 1):
        q["id"] = idx
    name = os.path.splitext(os.path.basename(valid_sources[0]))[0]
    if len(valid_sources) > 1:
        name = f"{name} 等{len(valid_sources)}个文件"

    meta = save_bank(name, all_questions, source_files=valid_sources)
    set_last_active_bank_id(meta["id"])
    return meta


def _parse_cli_file(file_path: str) -> list[dict]:
    candidates = build_parse_candidates(file_path)
    if not candidates or not candidates[0][1]:
        raise ValueError("未能从该文件中解析出任何题目，请检查题库格式。")
    return candidates[0][1]


def main(argv=None) -> int:
    """应用主入口：应用主题与图标、直接启动现代工作区主窗口并自动恢复上次题库。"""
    args = list(sys.argv if argv is None else argv)
    app = QApplication(args)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)

    icon = _load_app_icon()
    if icon is not None:
        app.setWindowIcon(icon)

    state = load_app_state()
    initial_theme = theme.initial(app, state.get("theme"))
    font_scale = state.get("font_scale", theme.FONT_SCALE_DEFAULT)
    theme.apply(app, initial_theme, font_scale=font_scale)

    cli_path = args[1] if len(args) > 1 and os.path.isfile(args[1]) else ""
    if cli_path:
        try:
            questions = _parse_cli_file(cli_path)
        except Exception as exc:
            QMessageBox.critical(None, "解析失败", f"文件解析失败：\n{exc}")
            return 1
        window = QuizWindow(questions, source_path=cli_path)
    else:
        if not list_banks():
            _migrate_legacy_last_files(state)
        window = QuizWindow()
        window.restore_last_bank()

    if icon is not None:
        window.setWindowIcon(icon)

    if state.get("auto_check_updates", True):
        QTimer.singleShot(1500, window.start_silent_update_check)

    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
