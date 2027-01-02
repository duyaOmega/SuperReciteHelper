#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""预导入预览与诊断弹窗：后台多文件解析、候选策略切换、质检高亮、在线编辑与一键 LLM 修复。"""

import copy
import json
import os

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.llm_parser import LLMConfig, OpenAICompatibleLLMClient
from src.core.parser import (
    SUPPORTED_EXTENSIONS,
    build_parse_candidates,
    deduplicate_questions,
    diagnose_questions,
    extract_text_by_filetype,
)
from src.core.question import TYPE_LABELS, format_answer_text
from src.core.question_bank import (
    import_portable_bundle,
    merge_questions_into_bank,
    save_bank,
)
from src.ui import theme
from src.ui.ui_pyqt_dialogs import show_question_edit_dialog
from src.ui.ui_settings_dialog import (
    SettingsDialog,
    get_llm_config_from_state,
    has_llm_configured,
)

ISSUE_TAGS_ZH = {
    "missing_answer": "缺少答案",
    "missing_options": "缺少选项",
    "single_option": "仅1个选项",
    "invalid_answer_option": "答案超出选项范围",
    "short_stem": "题干过短",
    "duplicate_group": "重复题",
    "unmasked_blank": "填空未挖空",
}


class ParseFilesThread(QThread):
    """后台多文件解析线程（绝不阻塞 Qt 主线程 UI）。"""

    progress = pyqtSignal(int, int, str)
    finished_parse = pyqtSignal(object)  # dict payload
    failed = pyqtSignal(str)

    def __init__(self, file_paths: list[str], parent=None):
        super().__init__(parent)
        self._file_paths = [str(p) for p in (file_paths or []) if str(p or "").strip()]

    def run(self):
        if not self._file_paths:
            self.failed.emit("未选择任何待解析文件。")
            return

        total = len(self._file_paths)
        per_file_candidates: list[tuple[str, list[tuple[str, list[dict], str]]]] = []
        raw_excerpts: list[str] = []
        errors: list[str] = []
        portable_bundles: list[dict] = []

        for idx, path in enumerate(self._file_paths, 1):
            base = os.path.basename(path)
            self.progress.emit(idx - 1, total, f"正在解析（{idx}/{total}）：{base}")
            try:
                ext = os.path.splitext(path)[1].lower()
                # 检测 SuperReciteHelper 便携备份包（含 records/edits）
                if ext == ".json":
                    try:
                        with open(path, "r", encoding="utf-8") as f:
                            raw_obj = json.load(f)
                        if (
                            isinstance(raw_obj, dict)
                            and str(raw_obj.get("schema") or "").startswith("super-recite-helper-bundle/")
                            and isinstance(raw_obj.get("questions"), list)
                        ):
                            portable_bundles.append(raw_obj)
                    except Exception:
                        pass

                cands = build_parse_candidates(path)
                if not cands or not any(qs for _, qs, _ in cands):
                    errors.append(f"{base}：未能识别出任何题目")
                    continue
                per_file_candidates.append((path, cands))

                # 截取少量原文供后续可选 LLM 修复对照
                if sum(len(s) for s in raw_excerpts) < 6000:
                    try:
                        excerpt = extract_text_by_filetype(path)
                        if excerpt:
                            raw_excerpts.append(excerpt[:3500])
                    except Exception:
                        pass
            except Exception as exc:
                errors.append(f"{base}：{exc}")

            self.progress.emit(idx, total, f"已解析（{idx}/{total}）：{base}")

        if not per_file_candidates:
            detail = "\n".join(errors) if errors else "未能从所选文件中解析出任何题目。"
            self.failed.emit(detail)
            return

        # 单文件：直接保留 parser 返回的全部候选解析方案
        if len(per_file_candidates) == 1:
            _, single_cands = per_file_candidates[0]
            candidates = []
            for cname, qs, desc in single_cands:
                copied = copy.deepcopy(qs)
                for i, q in enumerate(copied, 1):
                    q["id"] = i
                candidates.append((cname, copied, desc))
        else:
            # 多文件：组合默认方案 + 若存在纯文本差异方案则额外提供纯文本合并方案
            primary_merged: list[dict] = []
            plain_merged: list[dict] = []
            has_plain_alt = False
            for _, cands in per_file_candidates:
                primary_qs = copy.deepcopy(cands[0][1])
                primary_merged.extend(primary_qs)
                plain_match = next(
                    (qs for name, qs, _ in cands if "纯文本" in name),
                    None,
                )
                if plain_match is not None:
                    has_plain_alt = True
                    plain_merged.extend(copy.deepcopy(plain_match))
                else:
                    plain_merged.extend(copy.deepcopy(primary_qs))

            for i, q in enumerate(primary_merged, 1):
                q["id"] = i
            candidates = [
                ("自动识别（推荐）", primary_merged, f"合并解析 {len(per_file_candidates)} 个文件（含样式与表格线索）")
            ]
            if has_plain_alt:
                for i, q in enumerate(plain_merged, 1):
                    q["id"] = i
                candidates.append(
                    ("纯文本模式（忽略样式）", plain_merged, f"合并解析 {len(per_file_candidates)} 个文件（忽略颜色/高亮线索）")
                )

        default_name = os.path.splitext(os.path.basename(self._file_paths[0]))[0]
        if len(self._file_paths) > 1:
            default_name = f"{default_name} 等{len(self._file_paths)}个文件"
        elif portable_bundles and portable_bundles[0].get("name"):
            default_name = str(portable_bundles[0]["name"]).strip() or default_name

        self.finished_parse.emit({
            "candidates": candidates,
            "raw_excerpt": "\n\n".join(raw_excerpts)[:6000],
            "warnings": errors,
            "default_name": default_name,
            "portable_bundles": portable_bundles,
        })


class LLMRepairThread(QThread):
    """后台调用 OpenAI 兼容 LLM 修复异常题目的工作线程。"""

    progress = pyqtSignal(int, int, str)
    finished_repair = pyqtSignal(list)
    failed = pyqtSignal(str)

    def __init__(
        self,
        questions: list[dict],
        config: LLMConfig,
        *,
        raw_excerpt: str = "",
        force: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self._questions = copy.deepcopy(questions)
        self._config = config
        self._raw_excerpt = raw_excerpt
        self._force = bool(force)

    def run(self):
        try:
            client = OpenAICompatibleLLMClient(self._config)
            repaired = client.repair_questions(
                self._questions,
                raw_excerpt=self._raw_excerpt,
                progress_cb=lambda d, t, m: self.progress.emit(int(d), int(t), str(m)),
                force=self._force,
            )
            self.finished_repair.emit(repaired)
        except Exception as exc:
            self.failed.emit(str(exc))


class ImportPreviewDialog(QDialog):
    """预导入预览与诊断弹窗：解析候选切换、质检高亮、行内编辑/删除、一键 LLM 修复与去重入库。"""

    def __init__(
        self,
        file_paths: list[str] | None = None,
        parent=None,
        *,
        active_bank_id: str | None = None,
        active_bank_name: str = "",
        default_merge: bool = False,
        preloaded_candidates: list[tuple[str, list[dict], str]] | None = None,
        default_bank_name: str = "",
    ):
        super().__init__(parent)
        self.file_paths: list[str] = [str(p) for p in (file_paths or []) if str(p or "").strip()]
        self.active_bank_id = active_bank_id
        self.active_bank_name = str(active_bank_name or "").strip()
        self._default_merge = bool(default_merge and active_bank_id)

        self.candidates: list[tuple[str, list[dict], str]] = []
        self.questions: list[dict] = []
        self.diagnostics: list[dict] = []
        self._raw_excerpt: str = ""
        self._portable_bundles: list[dict] = []
        self._visible_indices: list[int] = []
        self._only_issues: bool = False

        self.parse_thread: ParseFilesThread | None = None
        self.repair_thread: LLMRepairThread | None = None
        self.result_info: dict | None = None

        self.setWindowTitle("导入题库预览与质检")
        self.setModal(True)
        self.resize(1040, 700)
        self.setMinimumSize(820, 560)

        self._build_ui()
        self._apply_styles()

        if preloaded_candidates is not None:
            self._load_parse_result({
                "candidates": copy.deepcopy(preloaded_candidates),
                "raw_excerpt": "",
                "warnings": [],
                "default_name": default_bank_name or (
                    os.path.splitext(os.path.basename(self.file_paths[0]))[0]
                    if self.file_paths
                    else "导入题库"
                ),
                "portable_bundles": [],
            })
        elif self.file_paths:
            self.start_parsing()
        else:
            self.status_lbl.setText("请点击「添加文件」选择要导入的题库文件。")
            self.confirm_btn.setEnabled(False)

    def _build_ui(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # ── Top Config Header ───────────────────────────────────────────
        self.header_bar = QWidget()
        hl = QVBoxLayout(self.header_bar)
        hl.setContentsMargins(20, 14, 20, 12)
        hl.setSpacing(10)

        # File summary row
        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        self.files_lbl = QLabel()
        self.files_lbl.setWordWrap(True)
        file_row.addWidget(self.files_lbl, 1)

        self.add_files_btn = QPushButton("+ 继续添加文件")
        self.add_files_btn.clicked.connect(self._choose_more_files)
        file_row.addWidget(self.add_files_btn)
        hl.addLayout(file_row)

        # Target bank & mode row
        target_row = QHBoxLayout()
        target_row.setSpacing(10)

        mode_lbl = QLabel("导入方式：")
        target_row.addWidget(mode_lbl)
        self.mode_combo = QComboBox()
        self.mode_combo.addItem("新建独立题库", "new")
        if self.active_bank_id:
            merge_title = f"合并追加到当前题库（{self.active_bank_name or self.active_bank_id}）"
            self.mode_combo.addItem(merge_title, "merge")
        if self._default_merge and self.mode_combo.count() > 1:
            self.mode_combo.setCurrentIndex(1)
        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        target_row.addWidget(self.mode_combo)

        name_lbl = QLabel("题库名称：")
        target_row.addWidget(name_lbl)
        self.bank_name_edit = QLineEdit()
        self.bank_name_edit.setPlaceholderText("输入新题库名称")
        target_row.addWidget(self.bank_name_edit, 1)

        self.dedup_checkbox = QCheckBox("自动去重")
        self.dedup_checkbox.setChecked(True)
        target_row.addWidget(self.dedup_checkbox)

        self.bundle_meta_checkbox = QCheckBox("同步导入记录与修改")
        self.bundle_meta_checkbox.setChecked(True)
        self.bundle_meta_checkbox.setVisible(False)
        target_row.addWidget(self.bundle_meta_checkbox)

        hl.addLayout(target_row)

        # Candidate selector row (shown when multiple candidates exist)
        self.candidate_row_w = QWidget()
        crl = QHBoxLayout(self.candidate_row_w)
        crl.setContentsMargins(0, 0, 0, 0)
        crl.setSpacing(8)
        crl.addWidget(QLabel("解析策略："))
        self.candidate_combo = QComboBox()
        self.candidate_combo.currentIndexChanged.connect(self._on_candidate_changed)
        crl.addWidget(self.candidate_combo)
        self.candidate_desc_lbl = QLabel("")
        crl.addWidget(self.candidate_desc_lbl, 1)
        self.candidate_row_w.setVisible(False)
        hl.addWidget(self.candidate_row_w)

        outer.addWidget(self.header_bar)

        # ── Body ────────────────────────────────────────────────────────
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(20, 12, 20, 12)
        bl.setSpacing(10)

        # Background progress bar
        self.progress_frame = QFrame()
        pfl = QHBoxLayout(self.progress_frame)
        pfl.setContentsMargins(12, 8, 12, 8)
        pfl.setSpacing(10)
        self.status_lbl = QLabel("准备解析...")
        pfl.addWidget(self.status_lbl, 1)
        self.progress_bar = QProgressBar()
        self.progress_bar.setFixedWidth(220)
        self.progress_bar.setFixedHeight(8)
        self.progress_bar.setTextVisible(False)
        pfl.addWidget(self.progress_bar)
        self.progress_frame.setVisible(False)
        bl.addWidget(self.progress_frame)

        # Summary pills + filter toggle row
        summary_row = QHBoxLayout()
        summary_row.setSpacing(8)

        self.total_pill = QLabel("共 0 题")
        summary_row.addWidget(self.total_pill)

        self.types_pill = QLabel("")
        summary_row.addWidget(self.types_pill)

        self.error_pill = QLabel("错误 0")
        summary_row.addWidget(self.error_pill)

        self.warn_pill = QLabel("警告 0")
        summary_row.addWidget(self.warn_pill)

        self.health_pill = QLabel("全部健康 ✓")
        summary_row.addWidget(self.health_pill)

        summary_row.addStretch(1)

        self.filter_all_btn = QPushButton("全部题目")
        self.filter_all_btn.clicked.connect(lambda: self.set_issue_filter(False))
        summary_row.addWidget(self.filter_all_btn)

        self.filter_issues_btn = QPushButton("仅看异常与警告题")
        self.filter_issues_btn.clicked.connect(lambda: self.set_issue_filter(True))
        summary_row.addWidget(self.filter_issues_btn)

        bl.addLayout(summary_row)

        # Read-only diagnostics table (NoEditTriggers)
        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels(["#", "原题号", "题型", "诊断状态", "答案", "题干预览"])
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(theme.scale_px(36))
        self.table.setSortingEnabled(False)
        self.table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        self.table.cellDoubleClicked.connect(lambda _r, _c: self.edit_selected_question())
        bl.addWidget(self.table, 1)

        # Row actions + LLM repair bar
        tools_row = QHBoxLayout()
        tools_row.setSpacing(8)

        self.edit_row_btn = QPushButton("✏ 编辑选中题")
        self.edit_row_btn.clicked.connect(self.edit_selected_question)
        tools_row.addWidget(self.edit_row_btn)

        self.delete_row_btn = QPushButton("🗑 删除选中题")
        self.delete_row_btn.clicked.connect(self.delete_selected_question)
        tools_row.addWidget(self.delete_row_btn)

        tools_row.addStretch(1)

        self.llm_repair_btn = QPushButton("✨ 一键 LLM 修复异常题")
        self.llm_repair_btn.clicked.connect(self.run_llm_repair)
        tools_row.addWidget(self.llm_repair_btn)

        bl.addLayout(tools_row)
        outer.addWidget(body, 1)

        # ── Footer ──────────────────────────────────────────────────────
        self.footer_bar = QWidget()
        fl = QHBoxLayout(self.footer_bar)
        fl.setContentsMargins(20, 12, 20, 12)
        fl.setSpacing(10)

        self.footer_hint = QLabel("提示：双击表格行可直接在线修复题目，修复后将自动重新运行质检。")
        fl.addWidget(self.footer_hint, 1)

        self.cancel_btn = QPushButton("取消")
        self.cancel_btn.clicked.connect(self.reject)
        fl.addWidget(self.cancel_btn)

        self.confirm_btn = QPushButton("确认导入")
        self.confirm_btn.clicked.connect(self.confirm_import)
        fl.addWidget(self.confirm_btn)

        outer.addWidget(self.footer_bar)

        self._refresh_files_label()
        self._on_mode_changed()

    def _apply_styles(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])

        self._tk = tk
        self._cs = cs
        self.setStyleSheet(cs["dialog"])
        self.header_bar.setStyleSheet(
            f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};"
        )
        self.footer_bar.setStyleSheet(
            f"background: {tk['surface']}; border-top: 1px solid {tk['border']};"
        )
        self.files_lbl.setStyleSheet(f"font-size: {fs_md}px; font-weight: 600; color: {tk['text']};")
        self.candidate_desc_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")
        self.footer_hint.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")

        self.mode_combo.setStyleSheet(cs["combo"])
        self.candidate_combo.setStyleSheet(cs["combo"])
        self.bank_name_edit.setStyleSheet(cs["input"])
        self.progress_frame.setStyleSheet(cs["card"])
        self.status_lbl.setStyleSheet(
            f"font-size: {fs_sm}px; color: {tk['text_secondary']}; border: none; background: transparent;"
        )
        self.progress_bar.setStyleSheet(cs["progress"])
        self.table.setStyleSheet(cs["table"])

        self.total_pill.setStyleSheet(cs["badge"])
        self.types_pill.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")
        self.error_pill.setStyleSheet(cs["badge_err"])
        self.warn_pill.setStyleSheet(cs["badge_warn"])
        self.health_pill.setStyleSheet(cs["badge_ok"])

        self.add_files_btn.setStyleSheet(cs["btn_ghost"])
        self.edit_row_btn.setStyleSheet(cs["btn_ghost"])
        self.delete_row_btn.setStyleSheet(cs["btn_danger"])
        self.llm_repair_btn.setStyleSheet(cs["btn_ghost"])
        self.cancel_btn.setStyleSheet(cs["btn_ghost"])
        self.confirm_btn.setStyleSheet(cs["btn_primary"])
        self._update_filter_pills()

    def _update_filter_pills(self):
        cs = self._cs
        self.filter_all_btn.setStyleSheet(cs["pill_active"] if not self._only_issues else cs["pill"])
        self.filter_issues_btn.setStyleSheet(cs["pill_active"] if self._only_issues else cs["pill"])

    def _refresh_files_label(self):
        if not self.file_paths:
            self.files_lbl.setText("未选择文件")
            return
        names = [os.path.basename(p) for p in self.file_paths]
        preview = "、".join(names[:3])
        if len(names) > 3:
            preview += f" 等 {len(names)} 个文件"
        self.files_lbl.setText(f"待导入文件（{len(names)}）：{preview}")

    def _on_mode_changed(self):
        is_merge = self.mode_combo.currentData() == "merge"
        self.bank_name_edit.setEnabled(not is_merge)
        if is_merge and self.active_bank_name:
            self.bank_name_edit.setPlaceholderText(f"追加至：{self.active_bank_name}")
        else:
            self.bank_name_edit.setPlaceholderText("输入新题库名称")

    def _choose_more_files(self):
        exts = " ".join(f"*{ext}" for ext in SUPPORTED_EXTENSIONS)
        start_dir = os.path.dirname(self.file_paths[-1]) if self.file_paths else ""
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "添加题库文件",
            start_dir,
            f"支持的题库文件 ({exts});;所有文件 (*)",
        )
        if not files:
            return
        added = False
        for f in files:
            if f not in self.file_paths:
                self.file_paths.append(f)
                added = True
        if added:
            self._refresh_files_label()
            self.start_parsing()

    def _set_busy(self, busy: bool, message: str = ""):
        self.progress_frame.setVisible(busy)
        if message:
            self.status_lbl.setText(message)
        for btn in (
            self.add_files_btn,
            self.edit_row_btn,
            self.delete_row_btn,
            self.llm_repair_btn,
            self.confirm_btn,
            self.candidate_combo,
        ):
            btn.setEnabled(not busy)

    def start_parsing(self):
        if self.parse_thread is not None and self.parse_thread.isRunning():
            return
        self._set_busy(True, f"正在后台解析 {len(self.file_paths)} 个文件...")
        self.progress_bar.setRange(0, max(1, len(self.file_paths)))
        self.progress_bar.setValue(0)

        self.parse_thread = ParseFilesThread(self.file_paths, self)
        self.parse_thread.progress.connect(self._on_parse_progress)
        self.parse_thread.finished_parse.connect(self._on_parse_finished)
        self.parse_thread.failed.connect(self._on_parse_failed)
        self.parse_thread.start()

    def wait_for_parse(self, timeout_ms: int = 15000) -> bool:
        """等待后台解析完成（便于脚本/无头测试同步验证）。"""
        if self.parse_thread is not None and self.parse_thread.isRunning():
            return self.parse_thread.wait(timeout_ms)
        return True

    def _on_parse_progress(self, done: int, total: int, msg: str):
        self.progress_bar.setRange(0, max(1, total))
        self.progress_bar.setValue(done)
        self.status_lbl.setText(msg)

    def _on_parse_failed(self, err: str):
        self._set_busy(False)
        self.confirm_btn.setEnabled(False)
        if self.parse_thread is not None:
            self.parse_thread.deleteLater()
            self.parse_thread = None
        QMessageBox.warning(self, "解析失败", f"未能解析所选文件：\n{err}")

    def _on_parse_finished(self, payload: dict):
        if self.parse_thread is not None:
            self.parse_thread.deleteLater()
            self.parse_thread = None
        self._set_busy(False)
        self._load_parse_result(payload)

    def _load_parse_result(self, payload: dict):
        self.candidates = list(payload.get("candidates") or [])
        self._raw_excerpt = str(payload.get("raw_excerpt") or "")
        self._portable_bundles = list(payload.get("portable_bundles") or [])
        warnings = list(payload.get("warnings") or [])

        if not self.bank_name_edit.text().strip():
            self.bank_name_edit.setText(str(payload.get("default_name") or "导入题库"))

        if self._portable_bundles:
            rec_cnt = sum(len(b.get("records") or {}) for b in self._portable_bundles)
            edit_cnt = sum(len(b.get("edits") or {}) for b in self._portable_bundles)
            if rec_cnt or edit_cnt:
                self.bundle_meta_checkbox.setText(f"同步导入便携包记录({rec_cnt})/修改({edit_cnt})")
                self.bundle_meta_checkbox.setVisible(True)

        self.candidate_combo.blockSignals(True)
        self.candidate_combo.clear()
        for cname, qs, _desc in self.candidates:
            self.candidate_combo.addItem(f"{cname}（{len(qs)} 题）")
        self.candidate_combo.blockSignals(False)

        self.candidate_row_w.setVisible(len(self.candidates) > 1)
        if self.candidates:
            self._select_candidate(0)
        else:
            self.questions = []
            self.refresh_diagnostics()

        if warnings:
            QMessageBox.warning(
                self,
                "部分文件未解析",
                "以下文件未能解析出题目，已自动跳过：\n" + "\n".join(warnings),
            )

    def _select_candidate(self, index: int):
        if index < 0 or index >= len(self.candidates):
            return
        _name, qs, desc = self.candidates[index]
        self.candidate_desc_lbl.setText(desc)
        self.questions = copy.deepcopy(qs)
        for i, q in enumerate(self.questions, 1):
            q["id"] = i
        self.refresh_diagnostics()

    def _on_candidate_changed(self, index: int):
        self._select_candidate(index)

    def set_issue_filter(self, only_issues: bool):
        self._only_issues = bool(only_issues)
        self._update_filter_pills()
        self._render_table()

    def refresh_diagnostics(self):
        """重新运行质检诊断与重复数统计，刷新顶部汇总徽章与预览表格。"""
        for i, q in enumerate(self.questions, 1):
            q["id"] = i
        self.diagnostics = diagnose_questions(self.questions)

        total = len(self.questions)
        type_counts = {k: 0 for k in TYPE_LABELS}
        for q in self.questions:
            qt = str(q.get("type", "short") or "short")
            type_counts[qt] = type_counts.get(qt, 0) + 1

        err_count = sum(1 for d in self.diagnostics if d["severity"] == "error")
        warn_count = sum(1 for d in self.diagnostics if d["severity"] == "warning")
        _, dup_removed = deduplicate_questions(self.questions)

        self.total_pill.setText(f"共 {total} 题")
        type_parts = [f"{TYPE_LABELS[k]} {v}" for k, v in type_counts.items() if v > 0 and k in TYPE_LABELS]
        self.types_pill.setText(" · ".join(type_parts) if type_parts else "无题目")

        self.error_pill.setText(f"错误 {err_count}")
        self.error_pill.setVisible(err_count > 0)
        self.warn_pill.setText(f"警告 {warn_count}")
        self.warn_pill.setVisible(warn_count > 0)
        self.health_pill.setVisible(total > 0 and err_count == 0 and warn_count == 0)

        if dup_removed > 0:
            self.dedup_checkbox.setText(f"自动去重（检测到 {dup_removed} 道重复题）")
        else:
            self.dedup_checkbox.setText("自动去重")

        issue_total = err_count + warn_count
        self.filter_issues_btn.setText(
            f"仅看异常与警告题 ({issue_total})" if issue_total else "仅看异常与警告题"
        )
        self.confirm_btn.setEnabled(total > 0)
        self._render_table()

    def _render_table(self):
        tk = self._tk
        self._visible_indices.clear()

        rows_to_show = []
        for idx, (q, diag) in enumerate(zip(self.questions, self.diagnostics)):
            if self._only_issues and diag["severity"] == "ok":
                continue
            self._visible_indices.append(idx)
            rows_to_show.append((idx, q, diag))

        self.table.setRowCount(len(rows_to_show))
        err_bg = QColor(tk["err_bg"])
        err_fg = QColor(tk["err_text"])
        warn_bg = QColor(tk["warning_bg"])
        warn_fg = QColor(tk["warn_text"])
        ok_fg = QColor(tk["ok_text"])

        for row_i, (orig_idx, q, diag) in enumerate(rows_to_show):
            q_type = str(q.get("type", "") or "")
            type_lbl = TYPE_LABELS.get(q_type, q_type)
            ans_str = format_answer_text(q.get("answer"))
            ans_short = ans_str[:22] + "…" if len(ans_str) > 22 else (ans_str or "（空）")
            stem = str(q.get("text", "") or "").replace("\n", " ").strip()
            stem_short = stem[:92] + "…" if len(stem) > 92 else stem

            if diag["issues"]:
                tag_list = [ISSUE_TAGS_ZH.get(code, code) for code in diag["issues"]]
                diag_txt = "、".join(tag_list)
            else:
                diag_txt = "正常 ✓"

            src_no = q.get("source_no")
            values = [
                str(orig_idx + 1),
                str(src_no) if src_no is not None else "—",
                type_lbl,
                diag_txt,
                ans_short,
                stem_short,
            ]
            for col, val in enumerate(values):
                item = QTableWidgetItem(val)
                if col in (0, 1):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if diag["severity"] == "error":
                    item.setBackground(err_bg)
                    if col == 3:
                        item.setForeground(err_fg)
                elif diag["severity"] == "warning":
                    item.setBackground(warn_bg)
                    if col == 3:
                        item.setForeground(warn_fg)
                elif col == 3:
                    item.setForeground(ok_fg)
                self.table.setItem(row_i, col, item)

        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)

    def _selected_question_index(self) -> int | None:
        row = self.table.currentRow()
        if row < 0 or row >= len(self._visible_indices):
            return None
        return self._visible_indices[row]

    def edit_selected_question(self):
        q_idx = self._selected_question_index()
        if q_idx is None:
            QMessageBox.information(self, "提示", "请先在表格中选择一道题目。")
            return
        q = self.questions[q_idx]
        edited = show_question_edit_dialog(self, q, f"在线修复第 {q_idx + 1} 题")
        if not edited:
            return
        q["text"] = edited.text
        q["answer"] = edited.answer
        q["type"] = edited.type
        q["options"] = dict(edited.options or {})
        q["explanation"] = edited.explanation
        self.refresh_diagnostics()

    def delete_selected_question(self):
        q_idx = self._selected_question_index()
        if q_idx is None:
            QMessageBox.information(self, "提示", "请先选择要删除的题目。")
            return
        self.questions.pop(q_idx)
        self.refresh_diagnostics()

    def run_llm_repair(self):
        if self.repair_thread is not None and self.repair_thread.isRunning():
            return
        if not self.questions:
            return

        flagged = [d for d in self.diagnostics if d["issues"]]
        if not flagged:
            QMessageBox.information(self, "无需修复", "当前所有题目质检均正常，没有发现异常或警告题。")
            return

        if not has_llm_configured():
            reply = QMessageBox.question(
                self,
                "尚未配置 LLM",
                "「一键 LLM 修复异常题」需要配置 OpenAI 兼容接口（或设置环境变量 DEEPSEEK_API_KEY）。\n\n"
                "是否立即打开设置页进行配置？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if reply == QMessageBox.StandardButton.Yes:
                dlg = SettingsDialog(self, initial_tab=2)
                dlg.exec()
            if not has_llm_configured():
                return

        try:
            cfg = get_llm_config_from_state()
        except ValueError as exc:
            QMessageBox.warning(self, "LLM 配置无效", f"请检查设置中的 LLM Base URL：\n{exc}")
            return
        self._pre_repair_issue_count = len(flagged)
        self._set_busy(True, f"正在调用 {cfg.model} 修复 {len(flagged)} 道异常题...")
        self.progress_bar.setRange(0, 0)

        self.repair_thread = LLMRepairThread(
            self.questions,
            cfg,
            raw_excerpt=self._raw_excerpt,
            force=False,
            parent=self,
        )
        self.repair_thread.progress.connect(self._on_repair_progress)
        self.repair_thread.finished_repair.connect(self._on_repair_finished)
        self.repair_thread.failed.connect(self._on_repair_failed)
        self.repair_thread.start()

    def _on_repair_progress(self, done: int, total: int, msg: str):
        if total > 0:
            self.progress_bar.setRange(0, total)
            self.progress_bar.setValue(done)
        self.status_lbl.setText(msg)

    def _on_repair_finished(self, repaired_questions: list):
        if self.repair_thread is not None:
            self.repair_thread.deleteLater()
            self.repair_thread = None
        self._set_busy(False)
        self.questions = repaired_questions
        self.refresh_diagnostics()
        after_cnt = sum(1 for d in self.diagnostics if d["issues"])
        before_cnt = getattr(self, "_pre_repair_issue_count", after_cnt)
        QMessageBox.information(
            self,
            "AI 修复完成",
            f"已完成异常题智能修复：\n异常/警告题目数量由 {before_cnt} 题变为 {after_cnt} 题。",
        )

    def _on_repair_failed(self, err: str):
        if self.repair_thread is not None:
            self.repair_thread.deleteLater()
            self.repair_thread = None
        self._set_busy(False)
        QMessageBox.warning(self, "AI 修复失败", f"调用 LLM 修复失败：\n{err}")

    def confirm_import(self) -> bool:
        if not self.questions:
            QMessageBox.warning(self, "无法导入", "当前题目列表为空。")
            return False

        final_questions = copy.deepcopy(self.questions)
        removed_dups = 0
        if self.dedup_checkbox.isChecked():
            final_questions, removed_dups = deduplicate_questions(final_questions)

        # 若包含便携备份包且用户勾选同步导入记录与修改，则先合并 records / edits
        if self._portable_bundles and self.bundle_meta_checkbox.isVisible() and self.bundle_meta_checkbox.isChecked():
            for bundle in self._portable_bundles:
                try:
                    import_portable_bundle(bundle, merge_records=True, merge_edits=True)
                except Exception:
                    pass

        mode = self.mode_combo.currentData()
        try:
            if mode == "merge" and self.active_bank_id:
                meta, added_count = merge_questions_into_bank(
                    self.active_bank_id,
                    final_questions,
                    new_source_files=self.file_paths,
                    deduplicate=self.dedup_checkbox.isChecked(),
                )
                self.result_info = {
                    "mode": "merge",
                    "bank_meta": meta,
                    "added_count": added_count,
                    "removed_duplicates": removed_dups,
                }
            else:
                bank_name = self.bank_name_edit.text().strip() or "未命名题库"
                meta = save_bank(
                    bank_name,
                    final_questions,
                    source_files=self.file_paths,
                )
                self.result_info = {
                    "mode": "new",
                    "bank_meta": meta,
                    "added_count": len(final_questions),
                    "removed_duplicates": removed_dups,
                }
        except Exception as exc:
            QMessageBox.critical(self, "保存题库失败", f"写入工作区时出错：\n{exc}")
            return False

        self.accept()
        return True

    def _stop_threads(self):
        for attr in ("parse_thread", "repair_thread"):
            t = getattr(self, attr, None)
            if t is not None and t.isRunning():
                t.quit()
                t.wait(3000)

    def reject(self):
        self._stop_threads()
        super().reject()

    def closeEvent(self, event):
        self._stop_threads()
        super().closeEvent(event)


def show_import_preview_dialog(
    parent,
    file_paths: list[str],
    *,
    active_bank_id: str | None = None,
    active_bank_name: str = "",
    default_merge: bool = False,
) -> dict | None:
    """打开预导入预览弹窗，确认导入时返回 result_info 字典，取消返回 None。"""
    dlg = ImportPreviewDialog(
        file_paths=file_paths,
        parent=parent,
        active_bank_id=active_bank_id,
        active_bank_name=active_bank_name,
        default_merge=default_merge,
    )
    if dlg.exec() == QDialog.DialogCode.Accepted:
        return dlg.result_info
    return None


__all__ = [
    "ISSUE_TAGS_ZH",
    "ImportPreviewDialog",
    "LLMRepairThread",
    "ParseFilesThread",
    "show_import_preview_dialog",
]
