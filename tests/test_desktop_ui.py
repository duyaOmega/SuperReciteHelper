#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Headless PyQt6 desktop UI tests (runs with QT_QPA_PLATFORM=offscreen, isolated temp storage)."""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import time
from http.server import BaseHTTPRequestHandler
from pathlib import Path
from typing import Any, Callable, Dict, List

# Must be set before PyQt6 creates any QGuiApplication/QApplication in headless environments.
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

from src.core import parser
from src.core import question_bank as qb
from src.core.updater import UpdateInfo
from tests.conftest import EXAMPLE_DIR, REPO_ROOT


def _wait_until(qapp, predicate: Callable[[], bool], timeout_s: float = 10.0) -> bool:
    """Pump Qt events until predicate() becomes truthy or timeout expires."""
    deadline = time.monotonic() + timeout_s
    while time.monotonic() < deadline:
        qapp.processEvents()
        if predicate():
            return True
        time.sleep(0.01)
    qapp.processEvents()
    return bool(predicate())


# ─────────────────────────────────────────────────────────────────────────────
# 1. PyQt6-free lazy import contract for src/ui/__init__.py (runs even without PyQt6)
# ─────────────────────────────────────────────────────────────────────────────

class TestUiPackageLazyImport:
    def test_src_ui_lazy_exports_without_pyqt6(self):
        code = """
import importlib.abc
import sys

class BlockPyQt(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path, target=None):
        if fullname.startswith(("PyQt6", "PyQt5", "PySide6")):
            raise ImportError(f"blocked {fullname}")
        return None

sys.meta_path.insert(0, BlockPyQt())

import src.ui as ui_pkg
from src.ui import DARK, LIGHT, SPACING, THEMES, TYPOGRAPHY, TYPE_LABELS
import src.ui.theme_tokens as tt

assert isinstance(ui_pkg.__all__, list)
assert all(isinstance(x, str) for x in ui_pkg.__all__)
assert "QuizWindow" in ui_pkg.__all__
assert "ImportPreviewDialog" in ui_pkg.__all__
assert "light" in THEMES and "dark" in THEMES
assert LIGHT is tt.LIGHT and DARK is tt.DARK
assert TYPE_LABELS["single"] == "单选题"
assert not any(m.startswith("PyQt6") for m in sys.modules)
print("UI_LAZY_IMPORT_OK")
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"stderr: {proc.stderr}"
        assert "UI_LAZY_IMPORT_OK" in proc.stdout


# ─────────────────────────────────────────────────────────────────────────────
# Shared offscreen QApplication fixture (skips cleanly only if PyQt6 unavailable)
# ─────────────────────────────────────────────────────────────────────────────

@pytest.fixture(scope="module")
def qapp():
    QtWidgets = pytest.importorskip("PyQt6.QtWidgets")
    app = QtWidgets.QApplication.instance()
    if app is None:
        app = QtWidgets.QApplication([])
    return app


@pytest.fixture(autouse=True)
def reset_theme_state(request):
    """Restore clean light theme & 1.0 font_scale around PyQt6 tests without redundant QSS reparsing."""
    if "qapp" not in request.fixturenames:
        yield
        return
    from src.ui import theme

    app = request.getfixturevalue("qapp")

    def _ensure_default_theme():
        if theme.active_name() != "light" or abs(theme.get_font_scale() - 1.0) > 1e-6:
            theme.apply(app, "light", font_scale=1.0)

    _ensure_default_theme()
    yield
    _ensure_default_theme()


def _close_widget(qapp, widget) -> None:
    widget.close()
    widget.deleteLater()
    qapp.processEvents()


def _sample_questions() -> List[Dict[str, Any]]:
    return [
        {
            "id": 1,
            "source_no": 1,
            "type": "single",
            "text": "Python 中不可变有序容器是？",
            "options": {"A": "list", "B": "dict", "C": "tuple", "D": "set"},
            "answer": ["C"],
            "explanation": "tuple 创建后元素不可修改。",
        },
        {
            "id": 2,
            "source_no": 2,
            "type": "multi",
            "text": "以下哪些属于关系型数据库？",
            "options": {"A": "MySQL", "B": "PostgreSQL", "C": "Redis", "D": "SQLite"},
            "answer": ["A", "B", "D"],
            "explanation": "Redis 是内存键值数据库。",
        },
        {
            "id": 3,
            "source_no": 3,
            "type": "judge",
            "text": "TCP 是面向连接的可靠传输协议。",
            "options": {"A": "正确", "B": "错误"},
            "answer": ["A"],
            "explanation": "",
        },
        {
            "id": 4,
            "source_no": 4,
            "type": "short",
            "text": "简述进程与线程的区别。",
            "options": {},
            "answer": "进程是资源分配的基本单位，线程是调度的基本单位。",
            "explanation": "同一进程内的线程共享地址空间。",
        },
    ]


# ─────────────────────────────────────────────────────────────────────────────
# 2. QuizWindow Core Workflows & Regression Coverage
# ─────────────────────────────────────────────────────────────────────────────

class TestQuizWindow:
    def test_welcome_empty_state_and_backwards_compat_launch(self, qapp):
        from src.ui.ui_pyqt import QuizWindow

        empty_win = QuizWindow()
        try:
            assert empty_win.view_stack.currentWidget() is empty_win.welcome_page
            assert empty_win.filter_prog_bar.isHidden() is True
            assert empty_win.stats_btn.isEnabled() is False
            assert empty_win.current_q is None
            assert empty_win.sidebar_count_pill.text() == "0"
        finally:
            _close_widget(qapp, empty_win)

        qs = _sample_questions()
        compat_win = QuizWindow(qs, source_path="/tmp/demo_bank.txt")
        try:
            assert compat_win.view_stack.currentWidget() is compat_win.practice_page
            assert compat_win.current_q is not None
            assert compat_win.bank_count_badge.text() == "4 题"
            assert compat_win.stats_btn.isEnabled() is True
        finally:
            _close_widget(qapp, compat_win)

    def test_multi_bank_workspace_switching_with_real_examples(self, qapp):
        from src.ui.ui_pyqt import QuizWindow

        qs_15 = parser.parse_file(str(EXAMPLE_DIR / "15期中选择.docx"))
        qs_bixiu = parser.parse_file(str(EXAMPLE_DIR / "必修总题库（纯文字）.docx"))

        meta_a = qb.save_bank("15期中选择", qs_15, source_files=[str(EXAMPLE_DIR / "15期中选择.docx")])
        meta_b = qb.save_bank("必修总题库", qs_bixiu, source_files=[str(EXAMPLE_DIR / "必修总题库（纯文字）.docx")])

        win = QuizWindow()
        try:
            assert win.load_bank(meta_a["id"]) is True
            assert len(win.questions) == 20
            assert win.active_bank_id == meta_a["id"]
            assert win.source_name == "15期中选择"
            assert win.sidebar_count_pill.text() == "2"
            assert qb.get_last_active_bank_id() == meta_a["id"]

            assert win.load_bank(meta_b["id"]) is True
            assert len(win.questions) == 192
            assert win.active_bank_id == meta_b["id"]
            assert win.bank_count_badge.text() == "192 题"
            assert qb.get_last_active_bank_id() == meta_b["id"]
        finally:
            _close_widget(qapp, win)

        # Fresh window restores last active bank (meta_b)
        win2 = QuizWindow()
        try:
            assert win2.restore_last_bank() is True
            assert win2.active_bank_id == meta_b["id"]
            assert len(win2.questions) == 192
        finally:
            _close_widget(qapp, win2)

    def test_objective_submit_locks_option_widgets_and_cards(self, qapp):
        from PyQt6.QtCore import QEvent, QPointF, Qt
        from PyQt6.QtGui import QMouseEvent
        from src.ui.ui_pyqt import QuizWindow

        win = QuizWindow(_sample_questions())
        try:
            win.jump_to_question(1)
            assert win.submitted is False
            win.option_widgets["C"].setChecked(True)
            win.submit_answer()

            assert win.submitted is True
            assert win.submit_btn.isEnabled() is False
            assert all(not w.isEnabled() for w in win.option_widgets.values())
            assert all(c.is_locked for c in win.option_cards.values())
            assert win.explanation_frame.isHidden() is False
            assert "tuple" in win.explanation_label.text()

            # Clicking a locked OptionCard must NOT alter checked state
            card_a = win.option_cards["A"]
            ev = QMouseEvent(
                QEvent.Type.MouseButtonPress,
                QPointF(5.0, 5.0),
                QPointF(5.0, 5.0),
                Qt.MouseButton.LeftButton,
                Qt.MouseButton.LeftButton,
                Qt.KeyboardModifier.NoModifier,
            )
            card_a.mousePressEvent(ev)
            assert win.option_widgets["A"].isChecked() is False
            assert win.option_widgets["C"].isChecked() is True
        finally:
            _close_widget(qapp, win)

    def test_subjective_self_eval_disables_buttons_and_updates_history_immediately(self, qapp):
        from src.ui.ui_pyqt import QuizWindow

        win = QuizWindow(_sample_questions())
        try:
            win.jump_to_question(4)  # short question
            assert win.history_label.text() == "首次作答"
            assert win.progress_bar.value() == 0

            # First submit reveals reference answer & shows self-eval buttons
            win.submit_answer()
            assert win.answer_revealed is True
            assert win.submitted is False
            assert len(win.subjective_buttons) == 2
            assert all(btn.isEnabled() for btn in win.subjective_buttons)

            # Click "✓ 我答对了 (T)" -> buttons disable AND history_label / progress update immediately
            win.subjective_buttons[0].click()
            qapp.processEvents()

            assert win.submitted is True
            assert all(not btn.isEnabled() for btn in win.subjective_buttons)
            assert "已做 1 次" in win.history_label.text()
            assert "连对 1" in win.history_label.text()
            assert win.progress_bar.value() == 1
            assert win.progress_label.text() == "1/4"
        finally:
            _close_widget(qapp, win)

    def test_scoped_reset_resets_flags_without_wiping_bank_b(self, qapp):
        from src.ui.ui_pyqt import QuizWindow

        bank_a_qs = _sample_questions()[:2]
        bank_b_qs = [
            {
                "id": 1,
                "source_no": 1,
                "type": "single",
                "text": "题库B专属题目，绝不能被题库A重置误删？",
                "options": {"A": "保留", "B": "误删"},
                "answer": ["A"],
                "explanation": "",
            }
        ]
        meta_a = qb.save_bank("题库A", bank_a_qs)
        qb.save_bank("题库B", bank_b_qs)

        # Pre-seed a record for Bank B
        records = qb.load_records()
        qb.update_record(records, bank_b_qs[0], False, persist=True)

        win = QuizWindow()
        try:
            win.load_bank(meta_a["id"])
            win.jump_to_question(1)
            win.option_widgets["A"].setChecked(True)  # wrong
            win.submit_answer()
            assert win.submitted is True
            assert win.session.overall_stats()["attempts"] == 1

            win.reset_records(confirm=False)
            assert win.submitted is False
            assert win.answer_revealed is False
            assert win.session.overall_stats()["attempts"] == 0
            assert all(w.isEnabled() for w in win.option_widgets.values())

            # Bank B record remains completely intact on disk!
            persisted = qb.load_records()
            assert qb.get_record(persisted, bank_b_qs[0])["errors"] == 1
            assert qb.get_record(persisted, bank_a_qs[0])["attempts"] == 0
        finally:
            _close_widget(qapp, win)

    def test_practice_filters_and_sequential_weighted_toggle(self, qapp):
        from src.ui.ui_pyqt import QuizWindow

        win = QuizWindow(_sample_questions())
        try:
            # Make Q1 a wrong question
            win.jump_to_question(1)
            win.option_widgets["A"].setChecked(True)  # wrong (answer is C)
            win.submit_answer()

            # Filter: wrong -> only Q1
            win.filter_wrong_btn.click()
            assert win.session.filter_mode == "wrong"
            assert [q["id"] for q in win.session.filtered_questions()] == [1]
            assert win.current_q["id"] == 1

            # Filter: unseen -> Q2, Q3, Q4
            win.filter_unseen_btn.click()
            assert win.session.filter_mode == "unseen"
            assert [q["id"] for q in win.session.filtered_questions()] == [2, 3, 4]

            # Empty filter state (no "blank" in sample bank)
            idx_blank = win.type_filter_combo.findData("blank")
            win.type_filter_combo.setCurrentIndex(idx_blank)
            assert win.current_q is None
            assert win.empty_filter_box.isHidden() is False

            # Reset to all + switch to sequential order mode
            win._reset_practice_filters()
            idx_seq = win.order_mode_combo.findData("sequential")
            win.order_mode_combo.setCurrentIndex(idx_seq)
            assert win.session.order_mode == "sequential"

            # Sequential progression walks 1 -> 2 -> 3 -> 4 -> 1
            win.jump_to_question(1)
            seq_ids = [win.current_q["id"]]
            for _ in range(4):
                win.next_question()
                seq_ids.append(win.current_q["id"])
            assert seq_ids == [1, 2, 3, 4, 1]

            # Switch back to weighted
            idx_w = win.order_mode_combo.findData("weighted")
            win.order_mode_combo.setCurrentIndex(idx_w)
            assert win.session.order_mode == "weighted"
        finally:
            _close_widget(qapp, win)

    def test_keyboard_shortcuts_modifiers_and_5_option_e_disambiguation(self, qapp, monkeypatch):
        from PyQt6.QtCore import QEvent, Qt
        from PyQt6.QtGui import QKeyEvent
        from src.ui.ui_pyqt import QuizWindow, normalize_keyboard_text

        assert normalize_keyboard_text("ａ，ｃ") == "A,C"

        qs_5opt = [
            {
                "id": 1,
                "source_no": 19,
                "type": "single",
                "text": "五选项测试题（包含选项 E）？",
                "options": {"A": "一", "B": "二", "C": "三", "D": "四", "E": "全都对"},
                "answer": ["E"],
                "explanation": "",
            },
            {
                "id": 2,
                "source_no": 20,
                "type": "single",
                "text": "四选项测试题（不含选项 E）？",
                "options": {"A": "一", "B": "二", "C": "三", "D": "四"},
                "answer": ["A"],
                "explanation": "",
            },
        ]

        win = QuizWindow(qs_5opt)
        edit_calls = {"count": 0}
        monkeypatch.setattr(win, "edit_current_question", lambda: edit_calls.__setitem__("count", edit_calls["count"] + 1))

        try:
            # 1) On 5-option question (A-E)
            win.jump_to_question(1)
            win.setFocus()

            # Ctrl+C and Ctrl+F MUST be ignored (must NOT select C or trigger anything)
            win.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_C, Qt.KeyboardModifier.ControlModifier))
            win.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_F, Qt.KeyboardModifier.ControlModifier))
            assert win.option_widgets["C"].isChecked() is False
            assert edit_calls["count"] == 0

            # Plain 'E' on 5-option question selects option E, does NOT open edit dialog!
            win.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_E, Qt.KeyboardModifier.NoModifier))
            assert win.option_widgets["E"].isChecked() is True
            assert edit_calls["count"] == 0

            # Ctrl+E ALWAYS opens edit dialog even on 5-option question
            win.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_E, Qt.KeyboardModifier.ControlModifier))
            assert edit_calls["count"] == 1

            # 2) On 4-option question (A-D), plain 'E' opens edit dialog
            win.jump_to_question(2)
            win.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_E, Qt.KeyboardModifier.NoModifier))
            assert edit_calls["count"] == 2
        finally:
            _close_widget(qapp, win)


# ─────────────────────────────────────────────────────────────────────────────
# 3. ImportPreviewDialog (Background Parse, Candidates, Dedup, Diagnostics, Edit, LLM Repair)
# ─────────────────────────────────────────────────────────────────────────────

class TestImportPreviewDialog:
    def test_background_parse_real_file_and_candidate_switching(self, qapp, docx_builder):
        from PyQt6.QtWidgets import QAbstractItemView
        from src.ui.ui_import_dialog import ImportPreviewDialog

        # 1) Real file background parse via QThread
        dlg = ImportPreviewDialog(file_paths=[str(EXAMPLE_DIR / "15期中选择.docx")])
        try:
            assert dlg.wait_for_parse(15000) is True
            assert _wait_until(qapp, lambda: len(dlg.questions) == 20)
            assert dlg.table.editTriggers() == QAbstractItemView.EditTrigger.NoEditTriggers
            assert dlg.table.rowCount() == 20
            assert dlg.confirm_btn.isEnabled() is True
        finally:
            _close_widget(qapp, dlg)

        # 2) Candidate switching on synthetic styled DOCX
        styled_path = docx_builder(
            "styled_candidates.docx",
            [
                "1. 红字标出答案的题目？",
                {"runs": [{"text": "A. 错误项"}]},
                {"runs": [{"text": "B. 标红正确项", "color": "FF0000"}]},
                {
                    "runs": [
                        {"text": "操作系统通过"},
                        {"text": "虚拟内存", "underline": True},
                        {"text": "技术扩展逻辑地址空间。"},
                    ]
                },
            ],
        )
        dlg2 = ImportPreviewDialog(file_paths=[str(styled_path)])
        try:
            assert dlg2.wait_for_parse(15000) is True
            assert _wait_until(qapp, lambda: dlg2.candidate_combo.count() >= 2)
            assert dlg2.candidate_row_w.isHidden() is False

            # Candidate 0 (自动识别): choice Q1 has answer ['B']
            first_choice = next(q for q in dlg2.questions if q["options"])
            assert first_choice["answer"] == ["B"]

            # Switch to plain-text candidate (index 1): choice Q1 answer becomes []
            dlg2.candidate_combo.setCurrentIndex(1)
            qapp.processEvents()
            plain_choice = next(q for q in dlg2.questions if q["options"])
            assert plain_choice["answer"] == []
        finally:
            _close_widget(qapp, dlg2)

    def test_dedup_diagnostic_filter_inline_edit_and_llm_repair(
        self, qapp, start_http_server, monkeypatch
    ):
        from PyQt6.QtWidgets import QMessageBox
        from src.ui import ui_import_dialog as imp_mod
        from src.ui.ui_pyqt_dialogs import QuestionEditResult

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: QMessageBox.StandardButton.Ok)

        raw_qs = [
            {
                "id": 1,
                "source_no": 1,
                "type": "single",
                "text": "缺失答案的异常题目需要修复？",
                "options": {"A": "甲", "B": "乙"},
                "answer": [],
                "explanation": "",
            },
            {
                "id": 2,
                "source_no": 2,
                "type": "single",
                "text": "这是一道重复出现的题目？",
                "options": {"A": "一", "B": "二"},
                "answer": ["A"],
                "explanation": "",
            },
            {
                "id": 3,
                "source_no": 3,
                "type": "single",
                "text": "这是一道重复出现的题目？",
                "options": {"A": "一", "B": "二"},
                "answer": ["A"],
                "explanation": "更完整的解析",
            },
            {
                "id": 4,
                "source_no": 4,
                "type": "judge",
                "text": "这是一道完全健康的判断题。",
                "options": {"A": "正确", "B": "错误"},
                "answer": ["A"],
                "explanation": "",
            },
        ]

        # 1) Diagnostic filtering + inline edit live re-diagnosis + dedup toggle
        dlg = imp_mod.ImportPreviewDialog(
            preloaded_candidates=[("自动识别（推荐）", raw_qs, "测试候选")],
            default_bank_name="质检测试题库",
        )
        try:
            assert len(dlg.questions) == 4
            assert "1 道重复题" in dlg.dedup_checkbox.text()
            assert dlg.error_pill.text() == "错误 1"

            # Filter to only issues -> 3 rows (Q1 error + Q2/Q3 duplicate warnings), Q4 hidden
            dlg.set_issue_filter(True)
            assert dlg.table.rowCount() == 3

            # Inline edit row 0 (Q1) -> live re-diagnosis clears the error!
            dlg.table.setCurrentCell(0, 0)
            monkeypatch.setattr(
                imp_mod,
                "show_question_edit_dialog",
                lambda parent, q, title: QuestionEditResult(
                    q["text"], ["B"], "single", dict(q["options"]), "人工补齐解析"
                ),
            )
            dlg.edit_selected_question()
            assert dlg.error_pill.isHidden() is True
            assert dlg.questions[0]["answer"] == ["B"]
            assert dlg.questions[0]["explanation"] == "人工补齐解析"
            # Only the 2 duplicate rows remain in issues filter
            assert dlg.table.rowCount() == 2

            dlg.set_issue_filter(False)
            assert dlg.table.rowCount() == 4

            # Confirm import with dedup ON -> 4 questions deduplicated to 3
            dlg.dedup_checkbox.setChecked(True)
            assert dlg.confirm_import() is True
            assert dlg.result_info is not None
            assert dlg.result_info["removed_duplicates"] == 1
            assert dlg.result_info["bank_meta"]["question_count"] == 3
        finally:
            _close_widget(qapp, dlg)

        # 2) Mocked local-HTTP LLM repair thread fixes missing_answer in background
        class RepairHandler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_POST(self):
                length = int(self.headers.get("Content-Length", "0"))
                _ = self.rfile.read(length)
                fixed = {
                    "choices": [
                        {
                            "message": {
                                "role": "assistant",
                                "content": json.dumps(
                                    {
                                        "questions": [
                                            {
                                                "_item_index": 0,
                                                "source_no": 1,
                                                "type": "single",
                                                "text": "缺失答案的异常题目需要修复？",
                                                "options": {"A": "甲", "B": "乙"},
                                                "answer": ["A"],
                                                "explanation": "LLM 补全解析",
                                            }
                                        ]
                                    },
                                    ensure_ascii=False,
                                ),
                            }
                        }
                    ]
                }
                body = json.dumps(fixed, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

        srv = start_http_server(RepairHandler)
        qb.update_app_state(
            llm_base_url=f"{srv.base_url}/v1",
            llm_model="mock-repair-model",
            llm_api_key="sk-local-mock",
        )

        llm_qs = [raw_qs[0], raw_qs[3]]
        dlg_llm = imp_mod.ImportPreviewDialog(
            preloaded_candidates=[("自动识别（推荐）", llm_qs, "LLM 修复测试")],
            default_bank_name="LLM修复题库",
        )
        try:
            assert dlg_llm.error_pill.text() == "错误 1"
            dlg_llm.run_llm_repair()
            assert _wait_until(
                qapp,
                lambda: dlg_llm.repair_thread is None and dlg_llm.questions[0]["answer"] == ["A"],
            )
            assert dlg_llm.questions[0]["explanation"] == "LLM 补全解析"
            assert dlg_llm.error_pill.isHidden() is True
            assert dlg_llm.health_pill.isHidden() is False
        finally:
            _close_widget(qapp, dlg_llm)


# ─────────────────────────────────────────────────────────────────────────────
# 4. QuestionEditDialog, BankManagerStatsDialog, QuestionDetailDialog,
#    ManualEditsDialog, SettingsDialog, UpdateAvailableDialog
# ─────────────────────────────────────────────────────────────────────────────

class TestDialogs:
    def test_question_edit_dialog_10_options_and_explanation(self, qapp):
        from src.ui.ui_pyqt_dialogs import QuestionEditDialog

        q = {
            "id": 1,
            "type": "multi",
            "text": "十选项测试题？",
            "options": {"A": "选项A", "B": "选项B"},
            "answer": ["A", "B"],
            "explanation": "",
        }
        dlg = QuestionEditDialog(q)
        try:
            assert dlg.option_count() == 2
            # Add 8 more rows -> total 10 (A-J) without crash
            for ch in "CDEFGHIJ":
                assert dlg.add_option_row(f"选项{ch}") is True
            assert dlg.option_count() == 10

            dlg.answer_line.setText("J, A")
            dlg.explanation_edit.setPlainText("选 A 和 J 的详细解析")
            assert dlg.save() is True
            assert dlg.result_value is not None

            # Backwards-compatible 4-tuple unpacking + .explanation attribute
            text, ans, qtype, opts = dlg.result_value
            assert text == "十选项测试题？"
            assert ans == ["A", "J"]
            assert qtype == "multi"
            assert len(opts) == 10 and opts["J"] == "选项J"
            assert dlg.result_value.explanation == "选 A 和 J 的详细解析"
        finally:
            _close_widget(qapp, dlg)

        # Verify 26-option (A-Z) cap refuses 27th safely
        dlg2 = QuestionEditDialog({"id": 2, "type": "multi", "text": "26项", "options": {"A": "1", "B": "2"}, "answer": ["A"]})
        try:
            for i in range(24):
                assert dlg2.add_option_row(f"项{i}") is True
            assert dlg2.option_count() == 26
            assert dlg2.add_option_row("超出") is False
            assert dlg2.option_count() == 26
        finally:
            _close_widget(qapp, dlg2)

    def test_bank_manager_stats_detail_and_manual_edits_dialogs(self, qapp, tmp_path: Path, monkeypatch):
        from PyQt6.QtWidgets import QAbstractItemView, QFileDialog, QMessageBox
        from src.ui.ui_pyqt_dialogs import (
            BankManagerStatsDialog,
            ManualEditsDialog,
            QuestionDetailDialog,
        )

        qs = _sample_questions()
        records: dict = {}
        qb.update_record(records, qs[0], False, persist=True)  # wrong
        qb.update_record(records, qs[1], True, persist=True)   # mastered

        # 1) BankManagerStatsDialog: NoEditTriggers, search/filter, wrong-question export
        dlg = BankManagerStatsDialog(qs, records, bank_name="测试统计库")
        try:
            assert dlg.table.editTriggers() == QAbstractItemView.EditTrigger.NoEditTriggers
            assert dlg.metric_labels["total"].text() == "4"
            assert dlg.metric_labels["wrong"].text() == "1"
            assert dlg.table.rowCount() == 4

            # Search filter
            dlg.search_input.setText("Redis")
            assert dlg.table.rowCount() == 1
            dlg.search_input.clear()

            # Status filter: wrong
            idx_wrong = dlg.status_filter_combo.findData("wrong")
            dlg.status_filter_combo.setCurrentIndex(idx_wrong)
            assert dlg.table.rowCount() == 1

            # Export wrong questions to .md
            export_path = tmp_path / "wrong_export.md"
            monkeypatch.setattr(
                QFileDialog,
                "getSaveFileName",
                lambda *a, **kw: (str(export_path), "Markdown 题库 (*.md)"),
            )
            monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: QMessageBox.StandardButton.Ok)
            dlg.export_wrong_questions()
            assert export_path.is_file()
            exported_qs = parser.parse_file(str(export_path))
            assert len(exported_qs) == 1
            assert "不可变有序容器" in exported_qs[0]["text"]
        finally:
            _close_widget(qapp, dlg)

        # 2) QuestionDetailDialog renders code stem + explanation + original_payload cleanly
        detail_q = {
            "id": 5,
            "source_no": 5,
            "type": "single",
            "text": "int main() {\n    return 0;\n}",
            "options": {"A": "0", "B": "1"},
            "answer": ["A"],
            "explanation": "main 返回 0 表示正常退出。",
        }
        detail_dlg = QuestionDetailDialog(
            detail_q,
            record={"attempts": 3, "errors": 0, "streak": 3},
            original_payload={"orig_type": "single", "orig_text": "原题干", "orig_answer": ["B"]},
        )
        try:
            detail_dlg._copy_to_clipboard()
            assert "第 5 题" in detail_dlg.windowTitle()
        finally:
            _close_widget(qapp, detail_dlg)

        # 3) ManualEditsDialog: NoEditTriggers + search + restore_selected
        edits: dict = {}
        q_mod = qs[0]
        qb.ensure_question_identity_fields(q_mod)
        orig_text = q_mod["text"]
        q_mod["text"] = "已被手工修改的题干"
        qb.upsert_manual_question_edit(edits, q_mod)

        edits_dlg = ManualEditsDialog(qs, edits)
        try:
            assert edits_dlg.table.editTriggers() == QAbstractItemView.EditTrigger.NoEditTriggers
            assert edits_dlg.table.rowCount() == 1

            edits_dlg.search_edit.setText("不存在关键词")
            assert edits_dlg.table.rowCount() == 0
            edits_dlg.search_edit.clear()
            assert edits_dlg.table.rowCount() == 1

            edits_dlg.table.setCurrentCell(0, 0)
            monkeypatch.setattr(QMessageBox, "question", lambda *a, **kw: QMessageBox.StandardButton.Yes)
            edits_dlg.restore_selected()
            assert edits_dlg.table.rowCount() == 0
            assert q_mod["text"] == orig_text
        finally:
            _close_widget(qapp, edits_dlg)

    def test_settings_dialog_live_preview_cancel_revert_and_save(self, qapp):
        from src.ui import theme
        from src.ui.ui_settings_dialog import SettingsDialog

        qb.update_app_state(theme="light", font_scale=1.0)
        theme.apply(qapp, "light", font_scale=1.0)

        # 1) Live preview -> cancel reverts theme & font_scale
        callbacks = {"n": 0}
        dlg = SettingsDialog(on_appearance_changed=lambda: callbacks.__setitem__("n", callbacks["n"] + 1))
        try:
            idx_dark = dlg.theme_combo.findData("dark")
            dlg.theme_combo.setCurrentIndex(idx_dark)
            dlg.scale_slider.setValue(125)
            qapp.processEvents()

            assert theme.active_name() == "dark"
            assert theme.get_font_scale() == 1.25
            assert callbacks["n"] >= 2

            # Reject reverts live preview cleanly!
            dlg.reject()
            qapp.processEvents()
            assert theme.active_name() == "light"
            assert theme.get_font_scale() == 1.0
        finally:
            _close_widget(qapp, dlg)

        # 2) Save persists changes to app_state
        dlg2 = SettingsDialog()
        try:
            idx_dark = dlg2.theme_combo.findData("dark")
            dlg2.theme_combo.setCurrentIndex(idx_dark)
            dlg2.scale_slider.setValue(115)
            dlg2.mirror_edit.setText("https://ghproxy.net/")
            dlg2._on_save()
            qapp.processEvents()

            st = qb.load_app_state()
            assert st["theme"] == "dark"
            assert st["font_scale"] == 1.15
            assert st["update_mirror"] == "https://ghproxy.net/"
        finally:
            _close_widget(qapp, dlg2)

        # 3) Active mouse drag (sliderDown=True) updates preview without rebuilding main window until release
        drag_callbacks = {"n": 0}
        dlg3 = SettingsDialog(
            on_appearance_changed=lambda: drag_callbacks.__setitem__("n", drag_callbacks["n"] + 1)
        )
        try:
            dlg3.scale_slider.setSliderDown(True)
            for pct in range(95, 136, 5):
                dlg3.scale_slider.setValue(pct)
            assert drag_callbacks["n"] == 0
            assert dlg3.scale_value_lbl.text() == "135%"

            dlg3.scale_slider.setSliderDown(False)
            qapp.processEvents()
            assert drag_callbacks["n"] == 1
            assert theme.get_font_scale() == 1.35
            dlg3.reject()
        finally:
            _close_widget(qapp, dlg3)

    def test_update_available_dialog_source_and_frozen_http_download(
        self, qapp, start_http_server, tmp_path: Path, monkeypatch
    ):
        from PyQt6.QtWidgets import QMessageBox
        from src.ui.ui_update_dialog import UpdateAvailableDialog

        payload = b"SuperReciteHelper_v6.1.0_binary_stream" * 2048
        sha_hex = hashlib.sha256(payload).hexdigest()

        class AssetHandler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                if self.path == "/SuperReciteHelper_v6.1.0.exe":
                    self.send_response(200)
                    self.send_header("Content-Type", "application/octet-stream")
                    self.send_header("Content-Length", str(len(payload)))
                    self.end_headers()
                    self.wfile.write(payload)
                else:
                    self.send_response(404)
                    self.end_headers()

        srv = start_http_server(AssetHandler)
        info = UpdateInfo(
            version="6.1.0",
            tag_name="v6.1.0",
            release_name="v6.1.0 Release",
            release_notes="- Faster startup\n- Better diagnostics",
            published_at="2026-12-26T12:00:00Z",
            html_url="https://github.com/duyaOmega/SuperReciteHelper/releases/tag/v6.1.0",
            download_url=f"{srv.base_url}/SuperReciteHelper_v6.1.0.exe",
            asset_name="SuperReciteHelper_v6.1.0.exe",
            asset_size=len(payload),
            sha256=sha_hex,
        )

        # 1) Source mode: banner shown, download button hidden, skip version persists
        src_dlg = UpdateAvailableDialog(info, force_frozen=False)
        try:
            assert src_dlg.can_self_update is False
            assert src_dlg.source_banner.isHidden() is False
            assert src_dlg.download_btn.isHidden() is True

            src_dlg.skip_btn.click()
            assert src_dlg.skipped is True
            assert qb.load_app_state().get("skipped_version") == "6.1.0"
        finally:
            _close_widget(qapp, src_dlg)

        # 2) Frozen mode: downloads over local HTTP, verifies SHA-256, updates progress bar to 100
        dl_temp = tmp_path / "updater_tmp"
        dl_temp.mkdir()
        monkeypatch.setattr(tempfile, "gettempdir", lambda: str(dl_temp))
        monkeypatch.setattr(QMessageBox, "question", lambda *a, **kw: QMessageBox.StandardButton.No)

        frz_dlg = UpdateAvailableDialog(info, force_frozen=True)
        try:
            assert frz_dlg.can_self_update is True
            assert frz_dlg.source_banner.isHidden() is True
            assert frz_dlg.download_btn.isHidden() is False

            frz_dlg._start_download()
            assert _wait_until(qapp, lambda: frz_dlg.downloaded_path is not None)
            assert Path(frz_dlg.downloaded_path).is_file()
            assert Path(frz_dlg.downloaded_path).read_bytes() == payload
            assert frz_dlg.progress_bar.value() == 100
            assert "SHA-256" in frz_dlg.download_status_lbl.text()
        finally:
            _close_widget(qapp, frz_dlg)

    def test_sidebar_refresh_preserves_order_and_dialog_url_security_guards(
        self, qapp, isolate_storage: Path, monkeypatch
    ):
        from PyQt6.QtCore import QUrl
        from PyQt6.QtGui import QDesktopServices
        from PyQt6.QtWidgets import QMessageBox
        from src.ui.ui_pyqt import QuizWindow
        from src.ui.ui_settings_dialog import SettingsDialog
        from src.ui.ui_update_dialog import UpdateAvailableDialog
        from src.version import RELEASES_URL

        # 1) Sidebar refresh must NOT mutate inactive bank last_opened_at or scramble active-first order
        meta_a = qb.save_bank("较早题库A", _sample_questions()[:1])
        meta_b = qb.save_bank("活跃题库B", _sample_questions()[1:2])
        ws_path = isolate_storage / "workspaces.json"
        doc = json.loads(ws_path.read_text(encoding="utf-8"))
        doc["banks"][meta_a["id"]]["last_opened_at"] = "2026-01-01T10:00:00"
        doc["banks"][meta_b["id"]]["last_opened_at"] = "2026-01-02T10:00:00"
        ws_path.write_text(json.dumps(doc, ensure_ascii=False, indent=2), encoding="utf-8")

        win = QuizWindow()
        try:
            assert win.load_bank(meta_b["id"]) is True
            # Force uncached sidebar refresh which reads inactive Bank A via touch=False
            win._bank_summary_cache.clear()
            win._refresh_sidebar()
            banks_after = qb.list_banks()
            assert banks_after[0]["id"] == meta_b["id"]
            bank_a_after = next(b for b in banks_after if b["id"] == meta_a["id"])
            assert bank_a_after["last_opened_at"] == "2026-01-01T10:00:00"
        finally:
            _close_widget(qapp, win)

        # 2) UpdateAvailableDialog blocks non-HTTP(S) links and falls back _open_release_page to RELEASES_URL
        opened_urls: List[str] = []
        monkeypatch.setattr(QDesktopServices, "openUrl", lambda u: opened_urls.append(u.toString()) or True)

        unsafe_info = UpdateInfo(
            version="6.5.0",
            tag_name="v6.5.0",
            release_name="v6.5.0",
            release_notes="[bad](javascript:alert(1)) [ok](https://github.com/duyaOmega/SuperReciteHelper)",
            published_at="2026-12-26T12:00:00Z",
            html_url="javascript:alert(1)",
            download_url="",
            asset_name="",
        )
        upd_dlg = UpdateAvailableDialog(unsafe_info, force_frozen=False)
        try:
            assert upd_dlg.notes_browser.openExternalLinks() is False
            for bad in ("file:///etc/passwd", "javascript:alert(1)", "ftp://example.com/a"):
                upd_dlg._on_notes_anchor_clicked(QUrl(bad))
            assert opened_urls == []

            upd_dlg._on_notes_anchor_clicked(QUrl("https://github.com/duyaOmega/SuperReciteHelper"))
            assert opened_urls == ["https://github.com/duyaOmega/SuperReciteHelper"]

            upd_dlg._open_release_page()
            assert opened_urls[-1] == RELEASES_URL
        finally:
            _close_widget(qapp, upd_dlg)

        # 3) SettingsDialog handles invalid non-HTTP base_url gracefully without unhandled ValueError
        warn_calls: List[str] = []
        monkeypatch.setattr(
            QMessageBox,
            "warning",
            lambda _parent, title, text, *a, **kw: warn_calls.append(f"{title}:{text}") or QMessageBox.StandardButton.Ok,
        )
        st_dlg = SettingsDialog()
        try:
            st_dlg.base_url_edit.setText("file:///etc/passwd")
            st_dlg._test_llm_connection()
            assert st_dlg._test_thread is None
            assert st_dlg.test_status_lbl.text().startswith("✗")

            st_dlg._on_save()
            assert len(warn_calls) == 1
            assert st_dlg.tabs.currentIndex() == 2
            assert qb.load_app_state().get("llm_base_url") != "file:///etc/passwd"
        finally:
            _close_widget(qapp, st_dlg)


# ─────────────────────────────────────────────────────────────────────────────
# 5. main.py helpers (_migrate_legacy_last_files & resource_path)
# ─────────────────────────────────────────────────────────────────────────────

class TestMainEntryHelpers:
    def test_resource_path_source_and_meipass(self, qapp, tmp_path: Path, monkeypatch):
        import main as app_main

        src_icon = Path(app_main.resource_path(os.path.join("assets", "icon.ico")))
        assert src_icon.is_file()
        assert app_main._load_app_icon() is not None

        fake_meipass = tmp_path / "meipass_bundle"
        fake_meipass.mkdir()
        monkeypatch.setattr(sys, "_MEIPASS", str(fake_meipass), raising=False)
        bundled_icon = Path(app_main.resource_path(os.path.join("assets", "icon.ico")))
        assert bundled_icon == fake_meipass / "assets" / "icon.ico"

    def test_migrate_legacy_last_files(self, qapp):
        import main as app_main

        # Missing / empty legacy files -> None
        assert app_main._migrate_legacy_last_files({}) is None
        assert app_main._migrate_legacy_last_files({"last_open_files": ["/nonexistent/file.txt"]}) is None

        # Valid legacy file migrated cleanly into managed workspace bank
        sample_txt = str(EXAMPLE_DIR / "科目一题库.txt")
        meta = app_main._migrate_legacy_last_files(
            {"last_open_files": ["/nonexistent/missing.docx", sample_txt]}
        )
        assert meta is not None
        assert meta["question_count"] == 18
        assert meta["name"] == "科目一题库"
        assert qb.get_last_active_bank_id() == meta["id"]
        assert len(qb.list_banks()) == 1
