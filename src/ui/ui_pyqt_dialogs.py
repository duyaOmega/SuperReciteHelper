#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PyQt6 弹窗集合：题目详情、A–Z 题目编辑、题库管理与考频统计、手动修改管理。"""

import os
import re

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.parser import (
    export_questions_to_json,
    export_questions_to_markdown,
    export_questions_to_text,
)
from src.core.question import (
    OPTION_LETTERS,
    TYPE_LABELS,
    format_answer_text,
    format_options_for_edit,
    parse_manual_answer_for_question,
    parse_manual_options_text,
)
from src.core.question_bank import (
    delete_manual_question_edit,
    ensure_question_identity_fields,
    get_record,
    save_manual_question_edits,
    upsert_manual_question_edit,
)
from src.ui import theme


def _looks_like_code(text: str) -> bool:
    """启发式判断题目文本是否包含多行代码片段（用于等宽字体友好排版）。"""
    s = str(text or "")
    if "\n" not in s:
        return False
    code_markers = (
        "#include",
        "int main",
        "void ",
        "class ",
        "def ",
        "return ",
        "printf(",
        "cout",
        "->",
        ";\n",
        "{\n",
        "\n    ",
        "\n\t",
    )
    return any(m in s for m in code_markers)


def _export_questions_via_dialog(parent, questions: list[dict], default_title: str, dialog_title: str) -> bool:
    """通用题库导出文件对话框（支持 .txt / .md / .json 无损回读导出）。"""
    if not questions:
        QMessageBox.information(parent, "提示", "当前没有可导出的题目。")
        return False

    safe_stem = re.sub(r'[\\/:*?"<>|]+', "_", str(default_title or "题库导出")).strip() or "题库导出"
    file_path, selected_filter = QFileDialog.getSaveFileName(
        parent,
        dialog_title,
        f"{safe_stem}.md",
        "Markdown 题库 (*.md);;纯文本题库 (*.txt);;JSON 题库 (*.json)",
    )
    if not file_path:
        return False

    ext = os.path.splitext(file_path)[1].lower()
    if not ext:
        if "*.json" in selected_filter:
            ext = ".json"
        elif "*.txt" in selected_filter:
            ext = ".txt"
        else:
            ext = ".md"
        file_path += ext

    try:
        if ext == ".json":
            content = export_questions_to_json(questions, title=default_title)
        elif ext == ".txt":
            content = export_questions_to_text(questions, title=default_title)
        else:
            content = export_questions_to_markdown(questions, title=default_title)

        with open(file_path, "w", encoding="utf-8") as f:
            f.write(content)
    except Exception as exc:
        QMessageBox.critical(parent, "导出失败", f"保存文件时发生错误：\n{exc}")
        return False

    QMessageBox.information(
        parent,
        "导出成功",
        f"已导出 {len(questions)} 道题目到：\n{file_path}",
    )
    return True


class QuestionEditResult(tuple):
    """兼容旧版 4 元组解包 ``(text, answer, type, options)`` 的编辑结果对象，同时携带 ``explanation``。"""

    def __new__(cls, text, answer, q_type, options, explanation=""):
        obj = super().__new__(cls, (text, answer, q_type, options))
        obj.text = text
        obj.answer = answer
        obj.type = q_type
        obj.options = options
        obj.explanation = str(explanation or "")
        return obj

    def as_dict(self) -> dict:
        return {
            "text": self.text,
            "answer": list(self.answer) if isinstance(self.answer, list) else self.answer,
            "type": self.type,
            "options": dict(self.options or {}),
            "explanation": self.explanation,
        }


class _NumericTableItem(QTableWidgetItem):
    """支持按数值排序的表格单元格。"""

    def __init__(self, display_text: str, sort_value):
        super().__init__(display_text)
        self._sort_value = sort_value

    def __lt__(self, other):
        if isinstance(other, _NumericTableItem):
            try:
                return self._sort_value < other._sort_value
            except TypeError:
                pass
        return super().__lt__(other)


# ─────────────────────────────────────────────────────────────────────────────
# 1. 可滚动题目详情弹窗（替代会截断长答案的 QMessageBox.information）
# ─────────────────────────────────────────────────────────────────────────────

class QuestionDetailDialog(QDialog):
    """富文本可滚动题目详情弹窗（完整展示长题干、代码、A–Z 选项、长答案与解析）。"""

    def __init__(
        self,
        question: dict,
        parent=None,
        *,
        record: dict | None = None,
        original_payload: dict | None = None,
        on_edit=None,
        on_jump=None,
    ):
        super().__init__(parent)
        self.question = dict(question or {})
        self.record = dict(record or {})
        self.original_payload = dict(original_payload or {}) if original_payload else None
        self._on_edit = on_edit
        self._on_jump = on_jump

        qid = self.question.get("id", "")
        self.setWindowTitle(f"题目详情 · 第 {qid} 题" if qid != "" else "题目详情")
        self.setModal(True)
        self.resize(680, 560)
        self.setMinimumSize(520, 400)

        self._build_ui()

    def _build_ui(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])

        self.setStyleSheet(cs["dialog"])
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # Header
        header = QWidget()
        header.setStyleSheet(f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};")
        hl = QHBoxLayout(header)
        hl.setContentsMargins(20, 14, 20, 14)
        hl.setSpacing(8)

        qid = self.question.get("id", "")
        src_no = self.question.get("source_no")
        title_txt = f"第 {qid} 题" if qid != "" else "题目详情"
        if src_no is not None and str(src_no) != str(qid):
            title_txt += f"（原 #{src_no}）"
        title_lbl = QLabel(title_txt)
        title_lbl.setStyleSheet(f"font-size: {fs_lg}px; font-weight: 700; color: {tk['text']};")
        hl.addWidget(title_lbl)

        q_type = str(self.question.get("type", "") or "")
        type_badge = QLabel(TYPE_LABELS.get(q_type, q_type or "题目"))
        type_badge.setStyleSheet(cs["badge"])
        hl.addWidget(type_badge)

        attempts = int(self.record.get("attempts", 0) or 0)
        errors = int(self.record.get("errors", 0) or 0)
        streak = int(self.record.get("streak", 0) or 0)
        if attempts > 0:
            acc = (1.0 - errors / attempts) * 100.0
            stat_badge = QLabel(f"已做 {attempts} 次 · 错 {errors} 次 · 正确率 {acc:.0f}% · 连对 {streak}")
            stat_badge.setStyleSheet(cs["badge_ok"] if (errors == 0 or streak >= 3) else cs["badge_warn"])
            hl.addWidget(stat_badge)
        elif self.record:
            stat_badge = QLabel("未作答")
            stat_badge.setStyleSheet(cs["badge"])
            hl.addWidget(stat_badge)

        hl.addStretch(1)
        outer.addWidget(header)

        # Scrollable content
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setStyleSheet(f"background: {tk['bg']};")

        body = QWidget()
        body.setStyleSheet(f"background: {tk['bg']};")
        bl = QVBoxLayout(body)
        bl.setContentsMargins(20, 16, 20, 16)
        bl.setSpacing(14)

        # Stem card
        stem_title = QLabel("题干")
        stem_title.setStyleSheet(f"font-size: {fs_sm}px; font-weight: 600; color: {tk['muted']};")
        bl.addWidget(stem_title)

        stem_text = str(self.question.get("text", "") or "")
        stem_is_code = _looks_like_code(stem_text)
        stem_box = QLabel()
        stem_box.setWordWrap(True)
        stem_box.setTextFormat(Qt.TextFormat.RichText)
        stem_box.setText(
            theme.format_readable_html(stem_text, line_height_pct=150 if stem_is_code else 165, is_code=stem_is_code)
        )
        stem_box.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        if stem_is_code:
            stem_box.setStyleSheet(
                f"background: {tk['code_bg']}; border: 1px solid {tk['border']}; border-radius: 10px;"
                f" padding: 14px 16px; color: {tk['text']}; font-size: {fs_base}px;"
                f" font-family: {theme.TYPOGRAPHY['mono_family']};"
            )
        else:
            stem_box.setStyleSheet(
                f"background: {tk['surface']}; border: 1px solid {tk['border']}; border-radius: 10px;"
                f" padding: 14px 16px; color: {tk['text']}; font-size: {fs_base}px;"
            )
        bl.addWidget(stem_box)

        # Options (if any)
        options = self.question.get("options") or {}
        ans_raw = self.question.get("answer")
        correct_keys = set(ans_raw) if isinstance(ans_raw, (list, tuple, set)) else set()
        if options:
            opt_title = QLabel(f"选项（共 {len(options)} 项）")
            opt_title.setStyleSheet(f"font-size: {fs_sm}px; font-weight: 600; color: {tk['muted']};")
            bl.addWidget(opt_title)

            for key in sorted(options.keys()):
                is_ans = key in correct_keys
                card = QFrame()
                card.setStyleSheet(cs["card_correct"] if is_ans else cs["card"])
                cl = QHBoxLayout(card)
                cl.setContentsMargins(12, 9, 12, 9)
                cl.setSpacing(10)

                key_lbl = QLabel(f"{key}.")
                key_lbl.setStyleSheet(
                    f"font-weight: 700; font-size: {fs_base}px;"
                    f" color: {tk['ok_text'] if is_ans else tk['primary']};"
                    " background: transparent; border: none;"
                )
                cl.addWidget(key_lbl, 0, Qt.AlignmentFlag.AlignTop)

                val_lbl = QLabel(str(options.get(key, "")))
                val_lbl.setWordWrap(True)
                val_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
                val_lbl.setStyleSheet(
                    f"font-size: {fs_base}px; color: {tk['ok_text'] if is_ans else tk['text']};"
                    f" font-weight: {'600' if is_ans else '400'}; background: transparent; border: none;"
                )
                cl.addWidget(val_lbl, 1)

                if is_ans:
                    mark = QLabel("✓ 正确选项")
                    mark.setStyleSheet(
                        f"font-size: {fs_sm}px; font-weight: 600; color: {tk['ok_text']};"
                        " background: transparent; border: none;"
                    )
                    cl.addWidget(mark)
                bl.addWidget(card)

        # Answer section
        ans_title = QLabel("参考答案")
        ans_title.setStyleSheet(f"font-size: {fs_sm}px; font-weight: 600; color: {tk['muted']};")
        bl.addWidget(ans_title)

        ans_text = format_answer_text(self.question.get("answer")) or "（暂未提供标准答案）"
        ans_box = QLabel()
        ans_box.setWordWrap(True)
        ans_box.setTextFormat(Qt.TextFormat.RichText)
        ans_box.setText(theme.format_readable_html(ans_text, line_height_pct=165))
        ans_box.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        ans_box.setStyleSheet(
            f"background: {tk['ok_bg']}; border: 1px solid {tk['ok_border']}; border-radius: 10px;"
            f" padding: 12px 16px; color: {tk['ok_text']}; font-size: {fs_base}px; font-weight: 600;"
        )
        bl.addWidget(ans_box)

        # Explanation section
        explanation = str(self.question.get("explanation", "") or "").strip()
        if explanation:
            expl_title = QLabel("题目解析")
            expl_title.setStyleSheet(f"font-size: {fs_sm}px; font-weight: 600; color: {tk['muted']};")
            bl.addWidget(expl_title)

            expl_box = QLabel()
            expl_box.setWordWrap(True)
            expl_box.setTextFormat(Qt.TextFormat.RichText)
            expl_box.setText(theme.format_readable_html(explanation, line_height_pct=165))
            expl_box.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            expl_box.setStyleSheet(
                f"background: {tk['accent_bg']}; border: 1px solid {tk['add_border']}; border-radius: 10px;"
                f" padding: 12px 16px; color: {tk['text']}; font-size: {fs_base}px;"
            )
            bl.addWidget(expl_box)

        # Optional original parsed version (for ManualEditsDialog comparison)
        if self.original_payload:
            orig_title = QLabel("修改前原始解析内容")
            orig_title.setStyleSheet(f"font-size: {fs_sm}px; font-weight: 600; color: {tk['muted']};")
            bl.addWidget(orig_title)

            orig_text = str(self.original_payload.get("orig_text", "") or "")
            orig_ans = format_answer_text(self.original_payload.get("orig_answer", ""))
            orig_type = TYPE_LABELS.get(
                str(self.original_payload.get("orig_type", "") or ""),
                str(self.original_payload.get("orig_type", "") or ""),
            )
            orig_summary = f"题型：{orig_type}\n题干：{orig_text}\n答案：{orig_ans or '（空）'}"
            orig_box = QLabel(orig_summary)
            orig_box.setWordWrap(True)
            orig_box.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            orig_box.setStyleSheet(
                f"background: {tk['surface_alt']}; border: 1px dashed {tk['border']}; border-radius: 10px;"
                f" padding: 12px 16px; color: {tk['text_secondary']}; font-size: {fs_sm}px;"
            )
            bl.addWidget(orig_box)

        bl.addStretch(1)
        scroll.setWidget(body)
        outer.addWidget(scroll, 1)

        # Footer
        footer = QWidget()
        footer.setStyleSheet(f"background: {tk['surface']}; border-top: 1px solid {tk['border']};")
        fl = QHBoxLayout(footer)
        fl.setContentsMargins(20, 12, 20, 12)
        fl.setSpacing(8)

        copy_btn = QPushButton("复制题目")
        copy_btn.setStyleSheet(cs["btn_ghost"])
        copy_btn.clicked.connect(self._copy_to_clipboard)
        fl.addWidget(copy_btn)

        if callable(self._on_edit):
            edit_btn = QPushButton("编辑此题")
            edit_btn.setStyleSheet(cs["btn_ghost"])
            edit_btn.clicked.connect(self._trigger_edit)
            fl.addWidget(edit_btn)

        if callable(self._on_jump):
            jump_btn = QPushButton("定位到此题练习")
            jump_btn.setStyleSheet(cs["btn_primary"])
            jump_btn.clicked.connect(self._trigger_jump)
            fl.addWidget(jump_btn)

        fl.addStretch(1)

        close_btn = QPushButton("关闭")
        close_btn.setStyleSheet(cs["btn_ghost"] if callable(self._on_jump) else cs["btn_primary"])
        close_btn.clicked.connect(self.accept)
        fl.addWidget(close_btn)
        outer.addWidget(footer)

    def _copy_to_clipboard(self):
        parts = [str(self.question.get("text", "") or "")]
        options = self.question.get("options") or {}
        for k in sorted(options.keys()):
            parts.append(f"{k}. {options[k]}")
        parts.append(f"答案：{format_answer_text(self.question.get('answer'))}")
        expl = str(self.question.get("explanation", "") or "").strip()
        if expl:
            parts.append(f"解析：{expl}")
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText("\n".join(parts))

    def _trigger_edit(self):
        self.accept()
        if callable(self._on_edit):
            self._on_edit()

    def _trigger_jump(self):
        self.accept()
        if callable(self._on_jump):
            self._on_jump()


def show_question_detail_dialog(
    parent,
    question: dict,
    *,
    record: dict | None = None,
    original_payload: dict | None = None,
    on_edit=None,
    on_jump=None,
) -> int:
    """打开可滚动题目详情弹窗。"""
    dlg = QuestionDetailDialog(
        question,
        parent=parent,
        record=record,
        original_payload=original_payload,
        on_edit=on_edit,
        on_jump=on_jump,
    )
    return dlg.exec()


# ─────────────────────────────────────────────────────────────────────────────
# 2. 题目编辑弹窗（支持 A–Z 最多 26 选项 + 解析编辑 + 向后兼容返回签名）
# ─────────────────────────────────────────────────────────────────────────────

class QuestionEditDialog(QDialog):
    """题目编辑弹窗：支持 A–Z 选项（修复 >8 选项崩溃）、解析编辑与核心规则校验。"""

    def __init__(self, question: dict | None, parent=None, title: str = "编辑当前题"):
        super().__init__(parent)
        self.question = dict(question or {})
        self.result_value: QuestionEditResult | None = None
        self.option_rows: list[tuple[QLineEdit, QPushButton, QWidget]] = []
        self._prev_type = str(self.question.get("type", "") or "short")

        self.setWindowTitle(title)
        self.setModal(True)
        self.resize(620, 700)
        self.setMinimumSize(500, 520)

        self._build_ui(title)
        self._populate_initial_values()

    def _build_ui(self, title: str):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])

        self._tk = tk
        self._cs = cs
        self._label_style = f"font-size: {fs_md}px; font-weight: 600; color: {tk['text_secondary']};"
        self._opt_prefix_style = f"font-size: {fs_base}px; font-weight: 700; color: {tk['primary']};"
        self._btn_del_style = (
            f"QPushButton {{ background: {tk['err_bg']}; color: {tk['err_text']}; border: 1px solid {tk['err_border']};"
            f" border-radius: 6px; font-size: {fs_lg}px; font-weight: 700; }}"
            f"QPushButton:hover {{ background: {tk['err_bg_hover']}; }}"
            f"QPushButton:disabled {{ background: {tk['surface_alt']}; color: {tk['faint']}; border-color: {tk['border']}; }}"
        )
        self._btn_add_opt_style = (
            f"QPushButton {{ background: transparent; color: {tk['primary']};"
            f" border: 1.5px dashed {tk['add_border']}; border-radius: 8px;"
            f" padding: 7px 14px; font-size: {fs_md}px; font-weight: 600; }}"
            f"QPushButton:hover {{ background: {tk['accent_bg']}; }}"
            f"QPushButton:disabled {{ color: {tk['faint']}; border-color: {tk['border']}; }}"
        )

        self.setStyleSheet(cs["dialog"])
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # Title bar
        title_bar = QWidget()
        title_bar.setStyleSheet(f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};")
        tb = QHBoxLayout(title_bar)
        tb.setContentsMargins(20, 14, 16, 14)
        title_lbl = QLabel(title)
        title_lbl.setStyleSheet(f"font-size: {fs_lg}px; font-weight: 700; color: {tk['text']};")
        tb.addWidget(title_lbl)
        tb.addStretch(1)
        close_x = QPushButton("×")
        x_sz = theme.scale_px(28)
        close_x.setFixedSize(x_sz, x_sz)
        close_x.setStyleSheet(
            f"QPushButton {{ background: transparent; color: {tk['faint']}; border: none; font-size: {theme.scale_px(20)}px; }}"
            f"QPushButton:hover {{ color: {tk['text']}; }}"
        )
        close_x.clicked.connect(self.reject)
        tb.addWidget(close_x)
        outer.addWidget(title_bar)

        # Scrollable form
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        form_w = QWidget()
        form_w.setStyleSheet(f"background: {tk['surface']};")
        form = QVBoxLayout(form_w)
        form.setContentsMargins(20, 18, 20, 16)
        form.setSpacing(12)

        def _add_label(txt: str):
            lbl = QLabel(txt)
            lbl.setStyleSheet(self._label_style)
            form.addWidget(lbl)

        # 题型
        _add_label("题型")
        self.type_combo = QComboBox()
        self._type_items = [
            ("单选题", "single"),
            ("多选题", "multi"),
            ("判断题", "judge"),
            ("填空题", "blank"),
            ("简答题", "short"),
        ]
        for lbl_t, val in self._type_items:
            self.type_combo.addItem(lbl_t, val)
        self.type_combo.setFixedWidth(180)
        self.type_combo.setStyleSheet(cs["combo"])
        form.addWidget(self.type_combo)

        # 题干
        _add_label("题干")
        self.question_text = QPlainTextEdit()
        self.question_text.setMinimumHeight(96)
        self.question_text.setStyleSheet(cs["input"])
        form.addWidget(self.question_text)

        # 答案（客观题单行 / 主观题多行，自动同步）
        _add_label("答案")
        self.answer_line = QLineEdit()
        self.answer_line.setPlaceholderText("单选如 A，多选如 AC")
        self.answer_line.setStyleSheet(cs["input"])
        form.addWidget(self.answer_line)

        self.answer_plain = QPlainTextEdit()
        self.answer_plain.setPlaceholderText("请输入参考答案（支持多行）")
        self.answer_plain.setMinimumHeight(76)
        self.answer_plain.setStyleSheet(cs["input"])
        form.addWidget(self.answer_plain)

        # 选项区
        self.opts_section = QWidget()
        self.opts_section.setStyleSheet("background: transparent;")
        opts_v = QVBoxLayout(self.opts_section)
        opts_v.setContentsMargins(0, 0, 0, 0)
        opts_v.setSpacing(8)

        opts_header = QHBoxLayout()
        opts_lbl = QLabel("选项（支持 A–Z 最多 26 项）")
        opts_lbl.setStyleSheet(self._label_style)
        opts_header.addWidget(opts_lbl)
        opts_header.addStretch(1)
        self.opts_count_lbl = QLabel("0 项")
        self.opts_count_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")
        opts_header.addWidget(self.opts_count_lbl)
        opts_v.addLayout(opts_header)

        self.opts_rows_w = QWidget()
        self.opts_rows_w.setStyleSheet("background: transparent;")
        self.opts_rows_layout = QVBoxLayout(self.opts_rows_w)
        self.opts_rows_layout.setContentsMargins(0, 0, 0, 0)
        self.opts_rows_layout.setSpacing(8)
        opts_v.addWidget(self.opts_rows_w)

        self.add_opt_btn = QPushButton("＋  添加选项")
        self.add_opt_btn.setStyleSheet(self._btn_add_opt_style)
        self.add_opt_btn.clicked.connect(lambda: self.add_option_row())
        opts_v.addWidget(self.add_opt_btn)

        self.hint_label = QLabel()
        self.hint_label.setWordWrap(True)
        self.hint_label.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")
        opts_v.addWidget(self.hint_label)

        form.addWidget(self.opts_section)

        # 解析（可选）
        _add_label("解析（可选）")
        self.explanation_edit = QPlainTextEdit()
        self.explanation_edit.setPlaceholderText("可填写解题思路、知识点说明等（留空则作答后不展示解析框）")
        self.explanation_edit.setMinimumHeight(76)
        self.explanation_edit.setStyleSheet(cs["input"])
        form.addWidget(self.explanation_edit)

        form.addStretch(1)
        scroll.setWidget(form_w)
        outer.addWidget(scroll, 1)

        # Footer
        footer = QWidget()
        footer.setStyleSheet(f"background: {tk['surface']}; border-top: 1px solid {tk['border']};")
        fl = QHBoxLayout(footer)
        fl.setContentsMargins(20, 12, 20, 12)
        fl.setSpacing(10)
        fl.addStretch(1)

        self.cancel_btn = QPushButton("取消")
        self.cancel_btn.setStyleSheet(cs["btn_ghost"])
        self.cancel_btn.clicked.connect(self.reject)
        fl.addWidget(self.cancel_btn)

        self.save_btn = QPushButton("保存")
        self.save_btn.setStyleSheet(cs["btn_primary"])
        self.save_btn.clicked.connect(self.save)
        fl.addWidget(self.save_btn)
        outer.addWidget(footer)

    def _populate_initial_values(self):
        q = self.question
        current_type = str(q.get("type", "") or "short")
        idx = next((i for i, (_, v) in enumerate(self._type_items) if v == current_type), 4)
        self.type_combo.setCurrentIndex(idx)
        self._prev_type = self.type_combo.currentData()

        self.question_text.setPlainText(str(q.get("text", "") or ""))
        ans_str = format_answer_text(q.get("answer"))
        self.answer_line.setText(ans_str)
        self.answer_plain.setPlainText(ans_str)
        self.explanation_edit.setPlainText(str(q.get("explanation", "") or ""))

        raw_options = q.get("options") or {}
        if isinstance(raw_options, dict) and raw_options:
            for k in sorted(raw_options.keys()):
                self.add_option_row(str(raw_options.get(k, "") or ""))
        else:
            existing = format_options_for_edit(raw_options)
            for line in existing.splitlines():
                line = line.strip()
                if not line:
                    continue
                m = re.match(r"^[A-Za-z][:.]\s*(.*)", line)
                self.add_option_row(m.group(1) if m else line)

        self.type_combo.currentIndexChanged.connect(self._refresh_type_ui)
        self._refresh_type_ui(initial=True)

    def option_count(self) -> int:
        return len(self.option_rows)

    def set_question_type(self, q_type: str):
        idx = self.type_combo.findData(q_type)
        if idx >= 0:
            self.type_combo.setCurrentIndex(idx)

    def _refresh_option_labels(self):
        for i, (_, _, row_w) in enumerate(self.option_rows):
            lbl = row_w.findChild(QLabel)
            if lbl is not None and i < len(OPTION_LETTERS):
                lbl.setText(f"{OPTION_LETTERS[i]}.")
        self.opts_count_lbl.setText(f"{len(self.option_rows)} / {len(OPTION_LETTERS)} 项")
        target_type = self.type_combo.currentData()
        if target_type in ("single", "multi"):
            can_add = len(self.option_rows) < len(OPTION_LETTERS)
            self.add_opt_btn.setEnabled(can_add)
            self.add_opt_btn.setToolTip("" if can_add else "最多支持 26 个选项（A–Z）")

    def _clear_all_rows(self):
        while self.option_rows:
            _, _, row_w = self.option_rows.pop(0)
            row_w.setParent(None)
            row_w.deleteLater()
        self._refresh_option_labels()

    def add_option_row(self, text: str = "", enabled: bool = True) -> bool:
        """追加一个选项行（支持 A–Z 共 26 项，超出时安全拒绝不崩溃）。"""
        idx = len(self.option_rows)
        if idx >= len(OPTION_LETTERS):
            return False

        letter = f"{OPTION_LETTERS[idx]}."
        row_w = QWidget()
        row_w.setStyleSheet("background: transparent;")
        rl = QHBoxLayout(row_w)
        rl.setContentsMargins(0, 0, 0, 0)
        rl.setSpacing(8)

        prefix = QLabel(letter)
        prefix.setFixedWidth(theme.scale_px(28))
        prefix.setStyleSheet(self._opt_prefix_style)
        rl.addWidget(prefix)

        edit = QLineEdit(str(text or ""))
        edit.setEnabled(enabled)
        edit.setStyleSheet(self._cs["input"])
        rl.addWidget(edit, 1)

        del_btn = QPushButton("−")
        del_sz = theme.scale_px(34)
        del_btn.setFixedSize(del_sz, del_sz)
        del_btn.setEnabled(enabled)
        del_btn.setStyleSheet(self._btn_del_style)

        def on_remove(*_, rw=row_w):
            for i, (_, _, w) in enumerate(self.option_rows):
                if w is rw:
                    self.option_rows.pop(i)
                    break
            rw.setParent(None)
            rw.deleteLater()
            self._refresh_option_labels()

        del_btn.clicked.connect(on_remove)
        rl.addWidget(del_btn)

        self.opts_rows_layout.addWidget(row_w)
        self.option_rows.append((edit, del_btn, row_w))
        self._refresh_option_labels()
        return True

    def _refresh_type_ui(self, *_args, initial: bool = False):
        target_type = self.type_combo.currentData()
        is_obj = target_type in ("single", "multi", "judge")
        was_obj = self._prev_type in ("single", "multi", "judge")

        if not initial and is_obj != was_obj:
            if is_obj:
                self.answer_line.setText(self.answer_plain.toPlainText().strip().splitlines()[0] if self.answer_plain.toPlainText().strip() else "")
            else:
                self.answer_plain.setPlainText(self.answer_line.text().strip())

        self.answer_line.setVisible(is_obj)
        self.answer_plain.setVisible(not is_obj)
        self.opts_section.setVisible(is_obj)

        if target_type == "judge":
            if self._prev_type != "judge" or not self.option_rows:
                self._clear_all_rows()
                self.add_option_row("正确", enabled=False)
                self.add_option_row("错误", enabled=False)
            else:
                for edit, del_btn, _ in self.option_rows:
                    edit.setEnabled(False)
                    del_btn.setEnabled(False)
            self.add_opt_btn.setEnabled(False)
            self.hint_label.setText("判断题固定使用 A: 正确 / B: 错误，答案请输入 A 或 B（也支持输入“正确/错误”）。")
        elif target_type in ("single", "multi"):
            if self._prev_type == "judge":
                self._clear_all_rows()
            for edit, del_btn, _ in self.option_rows:
                edit.setEnabled(True)
                del_btn.setEnabled(True)
            self.add_opt_btn.setEnabled(len(self.option_rows) < len(OPTION_LETTERS))
            self.hint_label.setText("单选答案如 A，多选答案如 ACJ（支持 A–Z 全部选项字母）。")
        else:
            self.hint_label.setText("主观题不需要选项。")

        self._prev_type = target_type
        self._refresh_option_labels()

    def save(self) -> bool:
        """校验表单并生成结果；通过返回 True 并 accept 弹窗，否则提示并返回 False。"""
        new_q_text = self.question_text.toPlainText().strip()
        if not new_q_text:
            QMessageBox.warning(self, "格式错误", "题目文本不能为空。")
            return False

        target_type = self.type_combo.currentData()
        if target_type == "judge":
            target_options = {"A": "正确", "B": "错误"}
        elif target_type in ("single", "multi"):
            values = [edit.text().strip() for edit, _, _ in self.option_rows if edit.text().strip()]
            if not values:
                QMessageBox.warning(self, "格式错误", "请至少添加一个选项。")
                return False
            if len(values) > len(OPTION_LETTERS):
                QMessageBox.warning(self, "格式错误", f"最多支持 {len(OPTION_LETTERS)} 个选项（A–Z）。")
                return False
            opts_text = "\n".join(f"{OPTION_LETTERS[i]}: {v}" for i, v in enumerate(values))
            target_options, opt_err = parse_manual_options_text(opts_text)
            if opt_err:
                QMessageBox.warning(self, "格式错误", opt_err)
                return False
        else:
            target_options = {}

        raw_answer = (
            self.answer_line.text().strip()
            if target_type in ("single", "multi", "judge")
            else self.answer_plain.toPlainText().strip()
        )
        parsed_answer, err = parse_manual_answer_for_question(
            self.question,
            raw_answer,
            target_type=target_type,
            options_override=target_options,
        )
        if err:
            QMessageBox.warning(self, "格式错误", err)
            return False

        explanation = self.explanation_edit.toPlainText().strip()
        self.result_value = QuestionEditResult(
            new_q_text, parsed_answer, target_type, target_options, explanation
        )
        self.accept()
        return True


def show_question_edit_dialog(
    parent,
    question,
    title: str = "编辑当前题",
    *,
    return_dict: bool = False,
):
    """编辑题目、题型、A–Z 选项、答案与解析。

    默认返回兼容旧版 4 元组解包的 ``QuestionEditResult``（带 ``.explanation`` 属性）；
    传入 ``return_dict=True`` 时返回包含全部字段的字典。
    """
    dlg = QuestionEditDialog(question, parent=parent, title=title)
    if dlg.exec() != QDialog.DialogCode.Accepted or dlg.result_value is None:
        return None
    return dlg.result_value.as_dict() if return_dict else dlg.result_value


# ─────────────────────────────────────────────────────────────────────────────
# 3. 升级版题库管理与考频统计弹窗
# ─────────────────────────────────────────────────────────────────────────────

class BankManagerStatsDialog(QDialog):
    """题库管理与考频统计弹窗：可视化掌握分布、全文检索、多维筛选、编辑/删除/定位/导出。"""

    def __init__(
        self,
        questions: list[dict],
        records: dict,
        question_map: dict | None = None,
        parent=None,
        *,
        manual_edits: dict | None = None,
        bank_name: str = "",
        on_jump=None,
        on_edit=None,
        on_delete=None,
    ):
        super().__init__(parent)
        self.questions = questions if isinstance(questions, list) else list(questions or [])
        self.records = records if isinstance(records, dict) else {}
        self.question_map = (
            question_map
            if isinstance(question_map, dict)
            else {q.get("id"): q for q in self.questions}
        )
        self.manual_edits = manual_edits if isinstance(manual_edits, dict) else None
        self.bank_name = str(bank_name or "").strip() or "当前题库"
        self._on_jump = on_jump
        self._on_edit = on_edit
        self._on_delete = on_delete
        self._visible_rows: list[dict] = []

        self.setWindowTitle(f"题库管理与统计 · {self.bank_name}")
        self.setModal(True)
        self.resize(1060, 700)
        self.setMinimumSize(820, 560)

        self._build_ui()
        self.refresh_all()

    def _build_ui(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_xs = theme.scale_px(theme.TYPOGRAPHY["size_xs"])
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])

        self._tk = tk
        self._cs = cs
        self.setStyleSheet(cs["dialog"])

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        # ── 顶部可视化总览卡片 ──────────────────────────────────────────
        overview_card = QFrame()
        overview_card.setStyleSheet(cs["card"])
        ov_layout = QVBoxLayout(overview_card)
        ov_layout.setContentsMargins(16, 14, 16, 14)
        ov_layout.setSpacing(10)

        # Metric summary row
        metrics_row = QHBoxLayout()
        metrics_row.setSpacing(12)

        self.metric_labels: dict[str, QLabel] = {}
        metric_specs = [
            ("total", "总题数"),
            ("attempted", "已作答"),
            ("mastered", "已掌握"),
            ("wrong", "错题数"),
            ("attempts", "总作答次"),
            ("accuracy", "总正确率"),
        ]
        for key, caption in metric_specs:
            box = QFrame()
            box.setStyleSheet(
                f"QFrame {{ background: {tk['surface_alt']}; border: 1px solid {tk['border']}; border-radius: 8px; }}"
            )
            bl = QVBoxLayout(box)
            bl.setContentsMargins(10, 8, 10, 8)
            bl.setSpacing(2)
            val_lbl = QLabel("0")
            val_lbl.setStyleSheet(
                f"font-size: {fs_lg}px; font-weight: 700; color: {tk['text']}; background: transparent; border: none;"
            )
            cap_lbl = QLabel(caption)
            cap_lbl.setStyleSheet(
                f"font-size: {fs_xs}px; color: {tk['muted']}; background: transparent; border: none;"
            )
            bl.addWidget(val_lbl)
            bl.addWidget(cap_lbl)
            metrics_row.addWidget(box, 1)
            self.metric_labels[key] = val_lbl
        ov_layout.addLayout(metrics_row)

        # Coverage + Accuracy bars
        bars_grid = QGridLayout()
        bars_grid.setHorizontalSpacing(14)
        bars_grid.setVerticalSpacing(6)

        cov_lbl = QLabel("题库覆盖率")
        cov_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['text_secondary']}; border: none; background: transparent;")
        self.coverage_bar = QProgressBar()
        self.coverage_bar.setRange(0, 100)
        self.coverage_bar.setFixedHeight(8)
        self.coverage_bar.setTextVisible(False)
        self.coverage_bar.setStyleSheet(cs["progress"])
        self.coverage_pct_lbl = QLabel("0%")
        self.coverage_pct_lbl.setMinimumWidth(84)
        self.coverage_pct_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']}; border: none; background: transparent;")
        bars_grid.addWidget(cov_lbl, 0, 0)
        bars_grid.addWidget(self.coverage_bar, 0, 1)
        bars_grid.addWidget(self.coverage_pct_lbl, 0, 2)

        acc_lbl = QLabel("综合正确率")
        acc_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['text_secondary']}; border: none; background: transparent;")
        self.accuracy_bar = QProgressBar()
        self.accuracy_bar.setRange(0, 100)
        self.accuracy_bar.setFixedHeight(8)
        self.accuracy_bar.setTextVisible(False)
        self.accuracy_bar.setStyleSheet(
            f"QProgressBar {{ background: {tk['surface_alt']}; border-radius: 4px; border: none; }}"
            f"QProgressBar::chunk {{ background: {tk['ok_text']}; border-radius: 4px; }}"
        )
        self.accuracy_pct_lbl = QLabel("—")
        self.accuracy_pct_lbl.setMinimumWidth(84)
        self.accuracy_pct_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']}; border: none; background: transparent;")
        bars_grid.addWidget(acc_lbl, 1, 0)
        bars_grid.addWidget(self.accuracy_bar, 1, 1)
        bars_grid.addWidget(self.accuracy_pct_lbl, 1, 2)
        bars_grid.setColumnStretch(1, 1)
        ov_layout.addLayout(bars_grid)

        # Per-question-type mastery distribution bars
        self.type_dist_container = QWidget()
        self.type_dist_container.setStyleSheet("background: transparent; border: none;")
        self.type_dist_layout = QGridLayout(self.type_dist_container)
        self.type_dist_layout.setContentsMargins(0, 4, 0, 0)
        self.type_dist_layout.setHorizontalSpacing(14)
        self.type_dist_layout.setVerticalSpacing(5)
        ov_layout.addWidget(self.type_dist_container)

        layout.addWidget(overview_card)

        # ── 搜索与多维筛选栏 ────────────────────────────────────────────
        filter_row = QHBoxLayout()
        filter_row.setSpacing(8)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("全文搜索题干、选项、答案、解析或题号...")
        self.search_input.setClearButtonEnabled(True)
        self.search_input.setStyleSheet(cs["input"])
        self.search_input.textChanged.connect(self.refresh_table)
        filter_row.addWidget(self.search_input, 2)

        self.type_filter_combo = QComboBox()
        self.type_filter_combo.addItem("全部题型", "")
        for code, lbl in TYPE_LABELS.items():
            self.type_filter_combo.addItem(lbl, code)
        self.type_filter_combo.setStyleSheet(cs["combo"])
        self.type_filter_combo.currentIndexChanged.connect(self.refresh_table)
        filter_row.addWidget(self.type_filter_combo)

        self.status_filter_combo = QComboBox()
        self.status_filter_combo.addItem("全部状态", "all")
        self.status_filter_combo.addItem("仅错题", "wrong")
        self.status_filter_combo.addItem("仅未做", "unseen")
        self.status_filter_combo.addItem("已掌握", "mastered")
        self.status_filter_combo.addItem("已手动修改", "edited")
        self.status_filter_combo.setStyleSheet(cs["combo"])
        self.status_filter_combo.currentIndexChanged.connect(self.refresh_table)
        filter_row.addWidget(self.status_filter_combo)

        self.sort_combo = QComboBox()
        self.sort_combo.addItem("按题号", "id")
        self.sort_combo.addItem("按错误次数", "errors")
        self.sort_combo.addItem("按错误率", "error_rate")
        self.sort_combo.addItem("按作答次数", "attempts")
        self.sort_combo.addItem("按连对次数", "streak")
        self.sort_combo.setStyleSheet(cs["combo"])
        self.sort_combo.currentIndexChanged.connect(self.refresh_table)
        filter_row.addWidget(self.sort_combo)

        self.match_count_lbl = QLabel("0 题")
        self.match_count_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")
        filter_row.addWidget(self.match_count_lbl)

        layout.addLayout(filter_row)

        # ── 题目只读表格（禁用单元格内联编辑！）────────────────────────
        self.table = QTableWidget()
        self.table.setColumnCount(9)
        self.table.setHorizontalHeaderLabels(
            ["序号", "题号", "题型", "状态", "作答", "错误", "错误率", "连对", "题干预览"]
        )
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(False)
        self.table.setSortingEnabled(True)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(theme.scale_px(36))
        self.table.setStyleSheet(cs["table"])
        self.table.horizontalHeader().setSectionResizeMode(8, QHeaderView.ResizeMode.Stretch)
        self.table.cellDoubleClicked.connect(lambda _r, _c: self.show_selected_detail())
        layout.addWidget(self.table, 1)

        # ── 底部操作栏 ──────────────────────────────────────────────────
        action_row = QHBoxLayout()
        action_row.setSpacing(8)

        self.detail_btn = QPushButton("查看详情")
        self.detail_btn.setStyleSheet(cs["btn_ghost"])
        self.detail_btn.clicked.connect(self.show_selected_detail)
        action_row.addWidget(self.detail_btn)

        self.edit_btn = QPushButton("编辑题目")
        self.edit_btn.setStyleSheet(cs["btn_ghost"])
        self.edit_btn.clicked.connect(self.edit_selected_question)
        action_row.addWidget(self.edit_btn)

        self.delete_btn = QPushButton("删除题目")
        self.delete_btn.setStyleSheet(cs["btn_danger"])
        self.delete_btn.clicked.connect(self.delete_selected_question)
        action_row.addWidget(self.delete_btn)

        self.jump_btn = QPushButton("定位到此题练习")
        self.jump_btn.setStyleSheet(cs["btn_primary"])
        self.jump_btn.setVisible(callable(self._on_jump))
        self.jump_btn.clicked.connect(self.jump_to_selected)
        action_row.addWidget(self.jump_btn)

        action_row.addStretch(1)

        self.export_wrong_btn = QPushButton("导出错题")
        self.export_wrong_btn.setStyleSheet(cs["btn_ghost"])
        self.export_wrong_btn.clicked.connect(self.export_wrong_questions)
        action_row.addWidget(self.export_wrong_btn)

        self.export_filtered_btn = QPushButton("导出筛选结果")
        self.export_filtered_btn.setStyleSheet(cs["btn_ghost"])
        self.export_filtered_btn.clicked.connect(self.export_filtered_questions)
        action_row.addWidget(self.export_filtered_btn)

        self.close_btn = QPushButton("关闭")
        self.close_btn.setStyleSheet(cs["btn_ghost"])
        self.close_btn.clicked.connect(self.accept)
        action_row.addWidget(self.close_btn)

        layout.addLayout(action_row)

    def _is_question_edited(self, q: dict) -> bool:
        if not self.manual_edits:
            return False
        ensure_question_identity_fields(q)
        return q.get("_base_key") in self.manual_edits

    def _compute_status(self, rec: dict) -> tuple[str, str]:
        attempts = int(rec.get("attempts", 0) or 0)
        errors = int(rec.get("errors", 0) or 0)
        streak = int(rec.get("streak", 0) or 0)
        if attempts <= 0:
            return "unseen", "未做"
        if errors == 0 or streak >= 3:
            return "mastered", "已掌握"
        return "wrong", "待巩固"

    def refresh_overview(self):
        tk = self._tk
        fs_xs = theme.scale_px(theme.TYPOGRAPHY["size_xs"])

        total = len(self.questions)
        attempted = 0
        mastered = 0
        wrong_q_count = 0
        total_attempts = 0
        total_errors = 0

        type_stats: dict[str, dict[str, int]] = {
            k: {"total": 0, "attempted": 0, "attempts": 0, "errors": 0, "mastered": 0}
            for k in TYPE_LABELS
        }

        for q in self.questions:
            rec = get_record(self.records, q)
            att = int(rec.get("attempts", 0) or 0)
            err = int(rec.get("errors", 0) or 0)
            st = int(rec.get("streak", 0) or 0)
            qt = str(q.get("type", "short") or "short")
            bucket = type_stats.setdefault(
                qt, {"total": 0, "attempted": 0, "attempts": 0, "errors": 0, "mastered": 0}
            )
            bucket["total"] += 1
            bucket["attempts"] += att
            bucket["errors"] += err
            if att > 0:
                attempted += 1
                bucket["attempted"] += 1
                if err == 0 or st >= 3:
                    mastered += 1
                    bucket["mastered"] += 1
            if err > 0:
                wrong_q_count += 1
            total_attempts += att
            total_errors += err

        cov_pct = (attempted / total * 100.0) if total else 0.0
        acc_pct = ((1.0 - total_errors / total_attempts) * 100.0) if total_attempts else 0.0

        self.metric_labels["total"].setText(str(total))
        self.metric_labels["attempted"].setText(str(attempted))
        self.metric_labels["mastered"].setText(str(mastered))
        self.metric_labels["wrong"].setText(str(wrong_q_count))
        self.metric_labels["attempts"].setText(str(total_attempts))
        self.metric_labels["accuracy"].setText(f"{acc_pct:.1f}%" if total_attempts else "—")

        self.coverage_bar.setValue(int(round(cov_pct)))
        self.coverage_pct_lbl.setText(f"{attempted}/{total} ({cov_pct:.0f}%)")
        self.accuracy_bar.setValue(int(round(acc_pct)) if total_attempts else 0)
        self.accuracy_pct_lbl.setText(f"{acc_pct:.1f}%" if total_attempts else "暂无记录")

        # Rebuild per-type distribution bars
        while self.type_dist_layout.count():
            item = self.type_dist_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()

        active_types = [(k, v) for k, v in type_stats.items() if v["total"] > 0]
        for idx, (qtype, stat) in enumerate(active_types):
            row = idx // 2
            col_offset = (idx % 2) * 3
            lbl = QLabel(f"{TYPE_LABELS.get(qtype, qtype)} ({stat['total']})")
            lbl.setStyleSheet(
                f"font-size: {fs_xs}px; color: {tk['text_secondary']}; border: none; background: transparent;"
            )
            bar = QProgressBar()
            bar.setRange(0, 100)
            bar.setFixedHeight(6)
            bar.setTextVisible(False)
            if stat["attempts"] > 0:
                t_acc = (1.0 - stat["errors"] / stat["attempts"]) * 100.0
                bar.setValue(int(round(t_acc)))
                info_txt = f"已做 {stat['attempted']}/{stat['total']} · 正确 {t_acc:.0f}%"
            else:
                bar.setValue(0)
                info_txt = f"已做 0/{stat['total']}"
            bar.setStyleSheet(self._cs["progress"])

            info_lbl = QLabel(info_txt)
            info_lbl.setStyleSheet(
                f"font-size: {fs_xs}px; color: {tk['muted']}; border: none; background: transparent;"
            )
            self.type_dist_layout.addWidget(lbl, row, col_offset)
            self.type_dist_layout.addWidget(bar, row, col_offset + 1)
            self.type_dist_layout.addWidget(info_lbl, row, col_offset + 2)
            self.type_dist_layout.setColumnStretch(col_offset + 1, 1)

    def _filtered_rows(self) -> list[dict]:
        query = self.search_input.text().strip().lower()
        t_filter = str(self.type_filter_combo.currentData() or "")
        s_filter = str(self.status_filter_combo.currentData() or "all")
        sort_by = str(self.sort_combo.currentData() or "id")

        rows = []
        for q in self.questions:
            qt = str(q.get("type", "") or "")
            if t_filter and qt != t_filter:
                continue

            rec = get_record(self.records, q)
            attempts = int(rec.get("attempts", 0) or 0)
            errors = int(rec.get("errors", 0) or 0)
            streak = int(rec.get("streak", 0) or 0)
            status_code, status_label = self._compute_status(rec)
            edited = self._is_question_edited(q)

            if s_filter == "wrong" and errors <= 0:
                continue
            elif s_filter == "unseen" and attempts > 0:
                continue
            elif s_filter == "mastered" and status_code != "mastered":
                continue
            elif s_filter == "edited" and not edited:
                continue

            if query:
                haystack = "\n".join([
                    str(q.get("id", "")),
                    str(q.get("source_no", "") or ""),
                    str(q.get("text", "") or ""),
                    " ".join(str(v) for v in (q.get("options") or {}).values()),
                    format_answer_text(q.get("answer")),
                    str(q.get("explanation", "") or ""),
                ]).lower()
                if query not in haystack:
                    continue

            error_rate = (errors / attempts * 100.0) if attempts > 0 else 0.0
            rows.append({
                "question": q,
                "id": q.get("id", 0),
                "type": qt,
                "type_label": TYPE_LABELS.get(qt, qt),
                "status_code": status_code,
                "status_label": f"{status_label}{' · 改' if edited else ''}",
                "attempts": attempts,
                "errors": errors,
                "error_rate": error_rate,
                "streak": streak,
                "text": str(q.get("text", "") or "").replace("\n", " ").strip(),
            })

        def _id_key(r):
            try:
                return (0, int(r["id"]))
            except (TypeError, ValueError):
                return (1, str(r["id"]))

        if sort_by == "attempts":
            rows.sort(key=lambda r: (-r["attempts"], -r["errors"], _id_key(r)))
        elif sort_by == "errors":
            rows.sort(key=lambda r: (-r["errors"], -r["attempts"], _id_key(r)))
        elif sort_by == "error_rate":
            rows.sort(key=lambda r: (-r["error_rate"], -r["attempts"], _id_key(r)))
        elif sort_by == "streak":
            rows.sort(key=lambda r: (-r["streak"], -r["attempts"], _id_key(r)))
        else:
            rows.sort(key=_id_key)
        return rows

    def refresh_table(self):
        tk = self._tk
        data = self._filtered_rows()
        self._visible_rows = data
        self.match_count_lbl.setText(f"显示 {len(data)} / {len(self.questions)} 题")

        was_sorting = self.table.isSortingEnabled()
        self.table.setUpdatesEnabled(False)
        self.table.setSortingEnabled(False)
        try:
            self.table.setRowCount(len(data))

            for row_idx, r in enumerate(data):
                preview = r["text"]
                if len(preview) > 95:
                    preview = preview[:95] + "…"

                qid_int = int(r["id"]) if str(r["id"]).isdigit() else row_idx + 1
                items = [
                    _NumericTableItem(str(row_idx + 1), row_idx + 1),
                    _NumericTableItem(str(r["id"]), qid_int),
                    QTableWidgetItem(r["type_label"]),
                    QTableWidgetItem(r["status_label"]),
                    _NumericTableItem(str(r["attempts"]), r["attempts"]),
                    _NumericTableItem(str(r["errors"]), r["errors"]),
                    _NumericTableItem(f"{r['error_rate']:.0f}%", r["error_rate"]),
                    _NumericTableItem(str(r["streak"]), r["streak"]),
                    QTableWidgetItem(preview),
                ]
                # 在题号列保存题目 id 供点击后精准反查
                items[1].setData(Qt.ItemDataRole.UserRole, r["id"])

                if r["status_code"] == "mastered":
                    items[3].setForeground(QColor(tk["ok_text"]))
                elif r["errors"] > 0:
                    items[3].setForeground(QColor(tk["err_text"]))
                else:
                    items[3].setForeground(QColor(tk["muted"]))

                for col, item in enumerate(items):
                    if col in (0, 1, 4, 5, 6, 7):
                        item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    self.table.setItem(row_idx, col, item)

            self.table.resizeColumnsToContents()
            self.table.horizontalHeader().setSectionResizeMode(8, QHeaderView.ResizeMode.Stretch)
        finally:
            self.table.setSortingEnabled(was_sorting)
            self.table.setUpdatesEnabled(True)

    def refresh_all(self):
        self.question_map = {q.get("id"): q for q in self.questions}
        self.refresh_overview()
        self.refresh_table()

    def _selected_question(self) -> dict | None:
        row = self.table.currentRow()
        if row < 0:
            return None
        item = self.table.item(row, 1)
        if item is None:
            return None
        qid = item.data(Qt.ItemDataRole.UserRole)
        q = self.question_map.get(qid)
        if q is None and str(qid).isdigit():
            q = self.question_map.get(int(qid))
        return q

    def show_selected_detail(self):
        q = self._selected_question()
        if not q:
            QMessageBox.information(self, "提示", "请先选择一道题目。")
            return
        rec = get_record(self.records, q)
        show_question_detail_dialog(
            self,
            q,
            record=rec,
            on_edit=lambda: self._edit_question_obj(q),
            on_jump=(lambda: self._jump_to_question_obj(q)) if callable(self._on_jump) else None,
        )

    def _edit_question_obj(self, q: dict):
        edited = show_question_edit_dialog(self, q, f"编辑第 {q.get('id', '')} 题")
        if not edited:
            return
        q["text"] = edited.text
        q["answer"] = edited.answer
        q["type"] = edited.type
        q["options"] = dict(edited.options or {})
        q["explanation"] = edited.explanation
        if self.manual_edits is not None:
            upsert_manual_question_edit(self.manual_edits, q)
        if callable(self._on_edit):
            self._on_edit(q)
        self.refresh_all()

    def edit_selected_question(self):
        q = self._selected_question()
        if not q:
            QMessageBox.information(self, "提示", "请先选择一道题目。")
            return
        self._edit_question_obj(q)

    def delete_selected_question(self):
        q = self._selected_question()
        if not q:
            QMessageBox.information(self, "提示", "请先选择要删除的题目。")
            return
        reply = QMessageBox.question(
            self,
            "确认删除",
            f"确定从当前题库中删除第 {q.get('id', '')} 题吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        if callable(self._on_delete):
            self._on_delete(q)
        else:
            qid = q.get("id")
            self.questions[:] = [item for item in self.questions if item.get("id") != qid]
        self.refresh_all()

    def _jump_to_question_obj(self, q: dict):
        if callable(self._on_jump):
            self._on_jump(q.get("id"))
            self.accept()

    def jump_to_selected(self):
        q = self._selected_question()
        if not q:
            QMessageBox.information(self, "提示", "请先选择一道题目。")
            return
        self._jump_to_question_obj(q)

    def export_wrong_questions(self):
        wrong_qs = [
            q for q in self.questions if int(get_record(self.records, q).get("errors", 0) or 0) > 0
        ]
        if not wrong_qs:
            QMessageBox.information(self, "提示", "当前题库暂无错题记录。")
            return
        _export_questions_via_dialog(self, wrong_qs, f"{self.bank_name}_错题本", "导出错题本")

    def export_filtered_questions(self):
        filtered_qs = [r["question"] for r in self._visible_rows]
        if not filtered_qs:
            QMessageBox.information(self, "提示", "当前筛选条件下没有可导出的题目。")
            return
        _export_questions_via_dialog(self, filtered_qs, f"{self.bank_name}_筛选导出", "导出筛选结果")


def show_frequency_stats_dialog(
    parent,
    questions,
    records,
    question_map=None,
    *,
    manual_edits=None,
    bank_name: str = "",
    on_jump=None,
    on_edit=None,
    on_delete=None,
):
    """打开题库管理与考频统计弹窗（保持旧版 4 位置参数完全兼容）。"""
    dlg = BankManagerStatsDialog(
        questions,
        records,
        question_map=question_map,
        parent=parent,
        manual_edits=manual_edits,
        bank_name=bank_name,
        on_jump=on_jump,
        on_edit=on_edit,
        on_delete=on_delete,
    )
    return dlg.exec()


# ─────────────────────────────────────────────────────────────────────────────
# 4. 手动修改记录管理弹窗（NoEditTriggers + 搜索 + 可滚动对比详情）
# ─────────────────────────────────────────────────────────────────────────────

class ManualEditsDialog(QDialog):
    """管理已保存的题目手动修改记录。"""

    def __init__(
        self,
        questions: list[dict],
        manual_edits: dict,
        parent=None,
        *,
        current_q: dict | None = None,
        on_refresh_current=None,
    ):
        super().__init__(parent)
        self.questions = questions if isinstance(questions, list) else list(questions or [])
        self.manual_edits = manual_edits if isinstance(manual_edits, dict) else {}
        self.current_q = current_q
        self._on_refresh_current = on_refresh_current
        self._key_by_row: list[str] = []

        self.setWindowTitle("管理手动修改记录")
        self.setModal(True)
        self.resize(920, 560)
        self.setMinimumSize(700, 440)

        self._build_ui()
        self.refresh()

    def _build_ui(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])

        self.setStyleSheet(cs["dialog"])
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        top_row = QHBoxLayout()
        top_row.setSpacing(10)
        self.summary_lbl = QLabel()
        self.summary_lbl.setStyleSheet(f"font-size: {fs_md}px; font-weight: 600; color: {tk['text_secondary']};")
        top_row.addWidget(self.summary_lbl)
        top_row.addStretch(1)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("搜索题干预览、答案或题型...")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.setMinimumWidth(260)
        self.search_edit.setStyleSheet(cs["input"])
        self.search_edit.textChanged.connect(self.refresh)
        top_row.addWidget(self.search_edit)
        layout.addLayout(top_row)

        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels(["序号", "题型", "答案", "更新时间", "题干预览"])
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(theme.scale_px(36))
        self.table.setStyleSheet(cs["table"])
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.table.cellDoubleClicked.connect(lambda _r, _c: self.view_selected())
        layout.addWidget(self.table, 1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)

        self.view_btn = QPushButton("查看对比详情")
        self.view_btn.setStyleSheet(cs["btn_ghost"])
        self.view_btn.clicked.connect(self.view_selected)
        btn_row.addWidget(self.view_btn)

        self.restore_btn = QPushButton("恢复所选默认")
        self.restore_btn.setStyleSheet(cs["btn_ghost"])
        self.restore_btn.clicked.connect(self.restore_selected)
        btn_row.addWidget(self.restore_btn)

        self.clear_btn = QPushButton("清空全部修改")
        self.clear_btn.setStyleSheet(cs["btn_danger"])
        self.clear_btn.clicked.connect(self.clear_all)
        btn_row.addWidget(self.clear_btn)

        btn_row.addStretch(1)

        self.close_btn = QPushButton("关闭")
        self.close_btn.setStyleSheet(cs["btn_primary"])
        self.close_btn.clicked.connect(self.accept)
        btn_row.addWidget(self.close_btn)
        layout.addLayout(btn_row)

    def refresh(self):
        self._key_by_row.clear()
        query = self.search_edit.text().strip().lower()
        items = sorted(
            self.manual_edits.items(),
            key=lambda item: str((item[1] or {}).get("updated_at", "")),
            reverse=True,
        )
        filtered = []
        for key, payload in items:
            pl = payload or {}
            q_type = str(pl.get("type", "") or "")
            type_lbl = TYPE_LABELS.get(q_type, q_type)
            ans = format_answer_text(pl.get("answer", ""))
            preview = str(pl.get("preview", "") or pl.get("text", "")).replace("\n", " ").strip()
            if query:
                hay = f"{type_lbl} {q_type} {ans} {preview} {pl.get('text', '')}".lower()
                if query not in hay:
                    continue
            filtered.append((key, pl, type_lbl, ans, preview))

        self.summary_lbl.setText(f"已保存修改：共 {len(items)} 项（当前显示 {len(filtered)} 项）")
        self.table.setRowCount(len(filtered))
        for row, (key, pl, type_lbl, ans, preview) in enumerate(filtered):
            self._key_by_row.append(key)
            ans_short = ans[:28] + "…" if len(ans) > 28 else ans
            values = [
                str(row + 1),
                type_lbl,
                ans_short,
                str(pl.get("updated_at", "")),
                preview,
            ]
            for col, value in enumerate(values):
                item = QTableWidgetItem(value)
                if col == 0:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(row, col, item)

        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)

    def _selected_key(self) -> str | None:
        row = self.table.currentRow()
        if row < 0 or row >= len(self._key_by_row):
            return None
        return self._key_by_row[row]

    def view_selected(self):
        key = self._selected_key()
        if not key:
            QMessageBox.information(self, "提示", "请先选择一条修改记录。")
            return
        payload = self.manual_edits.get(key) or {}
        q_preview = {
            "id": "",
            "type": payload.get("type", ""),
            "text": payload.get("text", ""),
            "options": payload.get("options", {}),
            "answer": payload.get("answer", ""),
            "explanation": payload.get("explanation", ""),
        }
        show_question_detail_dialog(self, q_preview, original_payload=payload)

    def restore_selected(self):
        key = self._selected_key()
        if not key:
            QMessageBox.information(self, "提示", "请先选择一条修改记录。")
            return
        if (
            QMessageBox.question(
                self,
                "确认恢复",
                "确定删除该条修改并恢复对应题目为原始解析结果吗？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            != QMessageBox.StandardButton.Yes
        ):
            return
        delete_manual_question_edit(self.manual_edits, key, questions=self.questions)
        if self.current_q and self.current_q.get("_base_key") == key and callable(self._on_refresh_current):
            self._on_refresh_current()
        self.refresh()

    def clear_all(self):
        if not self.manual_edits:
            QMessageBox.information(self, "提示", "当前没有可清空的修改。")
            return
        if (
            QMessageBox.question(
                self,
                "确认清空",
                "确定清空全部手动题目修改吗？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            != QMessageBox.StandardButton.Yes
        ):
            return
        keys = list(self.manual_edits.keys())
        for k in keys:
            delete_manual_question_edit(self.manual_edits, k, questions=self.questions)
        save_manual_question_edits(self.manual_edits)
        if self.current_q and callable(self._on_refresh_current):
            self._on_refresh_current()
        self.refresh()


def show_manual_edits_dialog(
    parent,
    questions,
    manual_edits,
    current_q=None,
    on_refresh_current=None,
):
    """打开手动修改记录管理弹窗（保持旧版签名完全兼容）。"""
    dlg = ManualEditsDialog(
        questions,
        manual_edits,
        parent=parent,
        current_q=current_q,
        on_refresh_current=on_refresh_current,
    )
    return dlg.exec()


__all__ = [
    "BankManagerStatsDialog",
    "ManualEditsDialog",
    "QuestionDetailDialog",
    "QuestionEditDialog",
    "QuestionEditResult",
    "TYPE_LABELS",
    "show_frequency_stats_dialog",
    "show_manual_edits_dialog",
    "show_question_detail_dialog",
    "show_question_edit_dialog",
]
