#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PyQt6 主刷题窗口：多题库工作区、智能加权会话、现代卡片刷题视图、拖放导入与自动更新。"""

import json
import os
import re
from functools import partial

from PyQt6.QtCore import Qt, QUrl, pyqtSignal
from PyQt6.QtGui import QAction, QDragEnterEvent, QDropEvent
from PyQt6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from src.core.parser import (
    SUPPORTED_EXTENSIONS,
    export_questions_to_json,
    export_questions_to_markdown,
    export_questions_to_text,
    mask_blank_question_text,
)
from src.core.question import OPTION_LETTERS, TYPE_LABELS, format_answer_text
from src.core.question_bank import (
    apply_manual_question_edits,
    delete_bank,
    ensure_question_identity_fields,
    export_portable_bundle,
    get_last_active_bank_id,
    get_record,
    list_banks,
    load_app_state,
    load_bank_questions,
    load_manual_question_edits,
    load_records,
    rename_bank,
    save_bank,
    set_last_active_bank_id,
    update_app_state,
    upsert_manual_question_edit,
)
from src.core.session import PracticeSession
from src.ui import theme
from src.ui.ui_import_dialog import show_import_preview_dialog
from src.ui.ui_pyqt_dialogs import (
    _looks_like_code,
    show_frequency_stats_dialog,
    show_manual_edits_dialog,
    show_question_edit_dialog,
)
from src.ui.ui_settings_dialog import get_update_settings_from_state, show_settings_dialog
from src.ui.ui_update_dialog import UpdateCheckThread, show_update_dialog
from src.version import APP_NAME, APP_VERSION

_FULLWIDTH_UPPER = "".join(chr(ord("Ａ") + i) for i in range(26))
_FULLWIDTH_LOWER = "".join(chr(ord("ａ") + i) for i in range(26))
_KEYBOARD_TRANS = str.maketrans(
    _FULLWIDTH_UPPER + _FULLWIDTH_LOWER + "，。、；：　",
    OPTION_LETTERS + OPTION_LETTERS + ",,,,  ",
)


def normalize_keyboard_text(text: str) -> str:
    """规范化键盘输入，兼容 A–Z 全角/半角字母与中文标点。"""
    normalized = str(text or "").strip().translate(_KEYBOARD_TRANS).upper()
    return normalized


class OptionCard(QFrame):
    """可交互选项卡片（支持 A–Z 快捷键徽章与提交后严格锁定）。"""

    def __init__(self, key: str, text: str, q_type: str, parent=None):
        super().__init__(parent)
        self.key = key
        self.q_type = q_type
        self._locked = False
        self._visual_state: str | None = None
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(theme.scale_px(14), theme.scale_px(10), theme.scale_px(14), theme.scale_px(10))
        layout.setSpacing(theme.scale_px(10))

        if q_type in ("single", "judge"):
            self.indicator = QRadioButton()
        else:
            self.indicator = QCheckBox()
        self.indicator.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        layout.addWidget(self.indicator)

        self.key_badge = QLabel(key)
        self.key_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge_sz = theme.scale_px(24)
        self.key_badge.setFixedSize(badge_sz, badge_sz)
        layout.addWidget(self.key_badge)

        self.text_label = QLabel(str(text or ""))
        self.text_label.setWordWrap(True)
        layout.addWidget(self.text_label, 1)

        ind_sz = theme.scale_px(17)
        self.indicator.setStyleSheet(
            f"QRadioButton::indicator, QCheckBox::indicator {{ width: {ind_sz}px; height: {ind_sz}px; }}"
        )
        self.set_visual_state("default")

    def set_locked(self, locked: bool) -> None:
        self._locked = bool(locked)
        self.indicator.setEnabled(not self._locked)
        self.setCursor(
            Qt.CursorShape.ArrowCursor if self._locked else Qt.CursorShape.PointingHandCursor
        )

    @property
    def is_locked(self) -> bool:
        return self._locked

    def mousePressEvent(self, event):
        if self._locked or not self.indicator.isEnabled():
            event.ignore()
            return
        if self.q_type in ("single", "judge"):
            self.indicator.setChecked(True)
        else:
            self.indicator.setChecked(not self.indicator.isChecked())
        super().mousePressEvent(event)

    def set_visual_state(self, state: str) -> None:
        if state == self._visual_state:
            return
        self._visual_state = state
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])

        if state == "selected":
            self.setStyleSheet(cs["card_selected"])
            self.key_badge.setStyleSheet(
                f"background: {tk['primary']}; color: #ffffff; border-radius: 6px;"
                f" font-size: {fs_sm}px; font-weight: 700; border: none;"
            )
            self.text_label.setStyleSheet(
                f"font-size: {fs_base}px; color: {tk['text']}; font-weight: 500; background: transparent; border: none;"
            )
        elif state == "correct":
            self.setStyleSheet(cs["card_correct"])
            self.key_badge.setStyleSheet(
                f"background: {tk['ok_text']}; color: #ffffff; border-radius: 6px;"
                f" font-size: {fs_sm}px; font-weight: 700; border: none;"
            )
            self.text_label.setStyleSheet(
                f"font-size: {fs_base}px; color: {tk['ok_text']}; font-weight: 600; background: transparent; border: none;"
            )
        elif state == "wrong":
            self.setStyleSheet(cs["card_wrong"])
            self.key_badge.setStyleSheet(
                f"background: {tk['err_text']}; color: #ffffff; border-radius: 6px;"
                f" font-size: {fs_sm}px; font-weight: 700; border: none;"
            )
            self.text_label.setStyleSheet(
                f"font-size: {fs_base}px; color: {tk['err_text']}; font-weight: 600; background: transparent; border: none;"
            )
        elif state == "dimmed":
            self.setStyleSheet(cs["card_dimmed"])
            self.key_badge.setStyleSheet(
                f"background: {tk['surface_alt']}; color: {tk['faint']}; border-radius: 6px;"
                f" font-size: {fs_sm}px; font-weight: 600; border: none;"
            )
            self.text_label.setStyleSheet(
                f"font-size: {fs_base}px; color: {tk['faint']}; background: transparent; border: none;"
            )
        else:
            self.setStyleSheet(cs["card_hover"])
            self.key_badge.setStyleSheet(
                f"background: {tk['surface_alt']}; color: {tk['text_secondary']}; border-radius: 6px;"
                f" font-size: {fs_sm}px; font-weight: 700; border: 1px solid {tk['border']};"
            )
            self.text_label.setStyleSheet(
                f"font-size: {fs_base}px; color: {tk['text']}; background: transparent; border: none;"
            )


class BankSidebarItem(QFrame):
    """左侧工作区中的单个题库卡片（支持点击切换、右键菜单与快捷操作按钮）。"""

    clicked = pyqtSignal(str)
    action_requested = pyqtSignal(str, str)  # bank_id, action_name

    def __init__(self, meta: dict, *, active: bool = False, accuracy_text: str = "未开始", parent=None):
        super().__init__(parent)
        self.bank_id = str(meta.get("id") or "")
        self.meta = dict(meta or {})
        self.active = bool(active)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self._open_context_menu)

        tk = theme.tokens()
        fs_xs = theme.scale_px(theme.TYPOGRAPHY["size_xs"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])

        if self.active:
            self.setStyleSheet(
                f"QFrame {{ background: {tk['sidebar_active']}; border: 1px solid {tk['add_border']}; border-radius: 9px; }}"
            )
        else:
            self.setStyleSheet(
                f"QFrame {{ background: transparent; border: 1px solid transparent; border-radius: 9px; }}"
                f"QFrame:hover {{ background: {tk['sidebar_hover']}; }}"
            )

        layout = QHBoxLayout(self)
        layout.setContentsMargins(10, 8, 6, 8)
        layout.setSpacing(6)

        info_col = QVBoxLayout()
        info_col.setContentsMargins(0, 0, 0, 0)
        info_col.setSpacing(3)

        name = str(meta.get("name") or "未命名题库")
        name_lbl = QLabel(name)
        name_lbl.setToolTip(name)
        name_lbl.setStyleSheet(
            f"font-size: {fs_md}px; font-weight: {'700' if self.active else '500'};"
            f" color: {tk['sidebar_active_text'] if self.active else tk['text']};"
            " background: transparent; border: none;"
        )
        info_col.addWidget(name_lbl)

        q_count = int(meta.get("question_count", 0) or 0)
        self.sub_lbl = QLabel(f"{q_count} 题  ·  {accuracy_text}")
        self.sub_lbl.setStyleSheet(
            f"font-size: {fs_xs}px; color: {tk['muted']}; background: transparent; border: none;"
        )
        info_col.addWidget(self.sub_lbl)
        layout.addLayout(info_col, 1)

        menu_btn = QPushButton("⋯")
        btn_sz = theme.scale_px(26)
        menu_btn.setFixedSize(btn_sz, btn_sz)
        menu_btn.setToolTip("题库操作")
        menu_btn.setStyleSheet(
            f"QPushButton {{ background: transparent; color: {tk['muted']}; border: none; border-radius: 6px; font-size: {theme.scale_px(15)}px; }}"
            f"QPushButton:hover {{ background: {tk['surface_alt']}; color: {tk['text']}; }}"
        )
        menu_btn.clicked.connect(lambda: self._open_context_menu(menu_btn.rect().bottomLeft(), anchor=menu_btn))
        layout.addWidget(menu_btn, 0, Qt.AlignmentFlag.AlignTop)

    def update_summary(self, q_count: int, accuracy_text: str) -> None:
        """原地更新题数与正确率文案，避免每次提交答案重建整个侧边栏导致卡顿。"""
        self.meta["question_count"] = int(q_count)
        self.sub_lbl.setText(f"{int(q_count)} 题  ·  {accuracy_text}")

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit(self.bank_id)
        super().mousePressEvent(event)

    def _open_context_menu(self, pos, anchor=None):
        menu = QMenu(self)
        actions = [
            ("追加题目到此题库", "merge"),
            ("重命名", "rename"),
            ("导出题库...", "export"),
            None,
            ("重置此题库记录", "reset"),
            ("删除题库", "delete"),
        ]
        for entry in actions:
            if entry is None:
                menu.addSeparator()
                continue
            label, code = entry
            act = QAction(label, menu)
            act.triggered.connect(partial(self.action_requested.emit, self.bank_id, code))
            menu.addAction(act)
        target = anchor if anchor is not None else self
        menu.exec(target.mapToGlobal(pos))


class QuizWindow(QMainWindow):
    """SuperReciteHelper v6 主窗口（多题库侧边栏 + 现代刷题卡片 + 筛选/顺序模式 + 拖放导入 + 自动更新）。"""

    def __init__(
        self,
        questions=None,
        source_path: str = "",
        *,
        bank_id: str | None = None,
        bank_meta: dict | None = None,
    ):
        super().__init__()
        self.setAcceptDrops(True)

        self.manual_edits = load_manual_question_edits()
        self.records = load_records()

        self.active_bank_id: str | None = bank_id
        self.active_bank_meta: dict | None = dict(bank_meta) if isinstance(bank_meta, dict) else None
        self.source_path = str(source_path or "")
        if self.active_bank_meta and self.active_bank_meta.get("name"):
            self.source_name = str(self.active_bank_meta["name"])
        elif self.source_path:
            self.source_name = os.path.basename(self.source_path)
        else:
            self.source_name = "未选择题库"

        initial_questions = list(questions) if questions is not None else []
        for q in initial_questions:
            ensure_question_identity_fields(q)
        apply_manual_question_edits(initial_questions, self.manual_edits)

        self.questions: list[dict] = initial_questions
        self.question_map: dict = {q.get("id"): q for q in self.questions}
        self.session = PracticeSession(self.questions, self.records)

        self.option_widgets: dict[str, QWidget] = {}
        self.option_cards: dict[str, OptionCard] = {}
        self.option_group: QButtonGroup | None = None
        self.subjective_buttons: list[QPushButton] = []

        self._graded: dict | None = None
        self._subj_state: tuple | None = None
        self._sidebar_visible: bool = True
        self._sidebar_items: dict[str, BankSidebarItem] = {}
        self._bank_summary_cache: dict[str, tuple[str, str]] = {}
        self._pending_update_info = None
        self._update_check_thread: UpdateCheckThread | None = None

        self.resize(1160, 760)
        self.setMinimumSize(820, 580)

        self._build_ui()
        self._update_window_title()
        self._refresh_sidebar()

        if self.questions:
            self._enter_practice_mode(auto_pick=True)
        else:
            self._show_welcome_hub()

    # ── 与 PracticeSession 严格同步的状态属性（兼顾向后兼容） ───────────────

    @property
    def current_q(self) -> dict | None:
        return self.session.current_question

    @current_q.setter
    def current_q(self, val: dict | None):
        self.session.current_question = val

    @property
    def submitted(self) -> bool:
        return self.session.submitted

    @submitted.setter
    def submitted(self, val: bool):
        self.session.submitted = bool(val)

    @property
    def answer_revealed(self) -> bool:
        return self.session.answer_revealed

    @answer_revealed.setter
    def answer_revealed(self, val: bool):
        self.session.answer_revealed = bool(val)

    def _update_window_title(self):
        base = f"{APP_NAME} v{APP_VERSION}"
        if self.questions and self.source_name and self.source_name != "未选择题库":
            self.setWindowTitle(f"{base} — {self.source_name}")
        else:
            self.setWindowTitle(base)

    # ── UI 构建 ─────────────────────────────────────────────────────────────

    def _build_ui(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        self._tk = tk
        self._cs = cs

        fs_xs = theme.scale_px(theme.TYPOGRAPHY["size_xs"])
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])
        fs_xl = theme.scale_px(theme.TYPOGRAPHY["size_xl"])
        fs_2xl = theme.scale_px(theme.TYPOGRAPHY["size_2xl"])

        root = QWidget()
        root_layout = QHBoxLayout(root)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # ── 1. 左侧可折叠多题库侧边栏 ───────────────────────────────────
        self.sidebar = QWidget()
        self.sidebar.setFixedWidth(min(360, theme.scale_px(256)))
        self.sidebar.setStyleSheet(
            f"QWidget#workspaceSidebar {{ background: {tk['sidebar_bg']}; border-right: 1px solid {tk['border']}; }}"
        )
        self.sidebar.setObjectName("workspaceSidebar")
        sb_layout = QVBoxLayout(self.sidebar)
        sb_layout.setContentsMargins(12, 14, 12, 12)
        sb_layout.setSpacing(10)

        sb_header = QHBoxLayout()
        sb_header.setSpacing(6)
        sb_title = QLabel("我的题库")
        sb_title.setStyleSheet(f"font-size: {fs_base}px; font-weight: 700; color: {tk['text']}; background: transparent;")
        sb_header.addWidget(sb_title)
        self.sidebar_count_pill = QLabel("0")
        self.sidebar_count_pill.setStyleSheet(cs["badge"])
        sb_header.addWidget(self.sidebar_count_pill)
        sb_header.addStretch(1)
        sb_layout.addLayout(sb_header)

        self.sidebar_scroll = QScrollArea()
        self.sidebar_scroll.setWidgetResizable(True)
        self.sidebar_scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        self.sidebar_scroll.setStyleSheet("background: transparent;")

        self.sidebar_list_w = QWidget()
        self.sidebar_list_w.setStyleSheet("background: transparent;")
        self.sidebar_list_layout = QVBoxLayout(self.sidebar_list_w)
        self.sidebar_list_layout.setContentsMargins(0, 0, 0, 0)
        self.sidebar_list_layout.setSpacing(6)
        self.sidebar_scroll.setWidget(self.sidebar_list_w)
        sb_layout.addWidget(self.sidebar_scroll, 1)

        # 侧边栏底部快捷导入按钮
        sb_actions = QVBoxLayout()
        sb_actions.setSpacing(6)
        self.sidebar_import_btn = QPushButton("+ 导入题库")
        self.sidebar_import_btn.setStyleSheet(cs["btn_primary"])
        self.sidebar_import_btn.clicked.connect(lambda: self.open_import_dialog(merge=False))
        sb_actions.addWidget(self.sidebar_import_btn)

        self.sidebar_merge_btn = QPushButton("+ 追加题目到当前题库")
        self.sidebar_merge_btn.setStyleSheet(cs["btn_ghost"])
        self.sidebar_merge_btn.clicked.connect(lambda: self.open_import_dialog(merge=True))
        sb_actions.addWidget(self.sidebar_merge_btn)
        sb_layout.addLayout(sb_actions)

        self.sidebar.setVisible(self._sidebar_visible)
        root_layout.addWidget(self.sidebar)

        # ── 2. 右侧主区域 ───────────────────────────────────────────────
        main_col = QWidget()
        main_col.setStyleSheet(f"background: {tk['bg']};")
        ml = QVBoxLayout(main_col)
        ml.setContentsMargins(0, 0, 0, 0)
        ml.setSpacing(0)

        # 2.1 顶部工具栏
        self.header_bar = QWidget()
        self.header_bar.setStyleSheet(
            f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};"
        )
        hl = QHBoxLayout(self.header_bar)
        hl.setContentsMargins(14, 10, 14, 10)
        hl.setSpacing(6)

        self.sidebar_toggle_btn = QPushButton("☰")
        self.sidebar_toggle_btn.setToolTip("展开/收起题库侧边栏")
        self.sidebar_toggle_btn.setFixedWidth(theme.scale_px(36))
        self.sidebar_toggle_btn.setStyleSheet(cs["btn_header"])
        self.sidebar_toggle_btn.clicked.connect(self.toggle_sidebar)
        hl.addWidget(self.sidebar_toggle_btn)

        self.source_label = QLabel(self.source_name)
        self.source_label.setToolTip(self.source_name)
        self.source_label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.source_label.setMinimumWidth(theme.scale_px(96))
        self.source_label.setStyleSheet(
            f"font-size: {fs_base}px; font-weight: 700; color: {tk['text']}; border: none; background: transparent;"
        )
        hl.addWidget(self.source_label, 1)

        self.bank_count_badge = QLabel("0 题")
        self.bank_count_badge.setStyleSheet(cs["badge"])
        self.bank_count_badge.setVisible(bool(self.questions))
        hl.addWidget(self.bank_count_badge)

        hl.addSpacing(6)

        self.stats_btn = QPushButton("📊 题库管理与统计")
        self.manage_edits_btn = QPushButton("📝 手动修改")
        self.settings_btn = QPushButton("⚙ 设置")
        self.theme_btn = QPushButton("☀️ 浅色" if theme.active_name() == "dark" else "🌙 深色")
        self.update_btn = QPushButton("🔄 检查更新")

        for btn in (
            self.stats_btn,
            self.manage_edits_btn,
            self.settings_btn,
            self.theme_btn,
            self.update_btn,
        ):
            btn.setStyleSheet(cs["btn_header"])
            hl.addWidget(btn)

        self.stats_btn.clicked.connect(self.show_frequency_stats)
        self.manage_edits_btn.clicked.connect(self.manage_manual_edits)
        self.settings_btn.clicked.connect(self.open_settings)
        self.theme_btn.clicked.connect(self.switch_theme)
        self.update_btn.clicked.connect(self._on_update_button_clicked)
        ml.addWidget(self.header_bar)

        # 2.2 筛选栏 + 进度条（刷题视图激活时显示）
        self.filter_prog_bar = QWidget()
        self.filter_prog_bar.setStyleSheet(
            f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};"
        )
        fp_v = QVBoxLayout(self.filter_prog_bar)
        fp_v.setContentsMargins(18, 8, 18, 8)
        fp_v.setSpacing(6)

        filter_row = QHBoxLayout()
        filter_row.setSpacing(6)

        self.filter_all_btn = QPushButton("全部")
        self.filter_wrong_btn = QPushButton("仅错题")
        self.filter_unseen_btn = QPushButton("仅未做")
        self.filter_all_btn.clicked.connect(lambda: self.set_practice_filter(filter_mode="all"))
        self.filter_wrong_btn.clicked.connect(lambda: self.set_practice_filter(filter_mode="wrong"))
        self.filter_unseen_btn.clicked.connect(lambda: self.set_practice_filter(filter_mode="unseen"))
        for b in (self.filter_all_btn, self.filter_wrong_btn, self.filter_unseen_btn):
            filter_row.addWidget(b)

        self.type_filter_combo = QComboBox()
        self.type_filter_combo.addItem("全部题型", None)
        for code, lbl in TYPE_LABELS.items():
            self.type_filter_combo.addItem(lbl, code)
        self.type_filter_combo.setStyleSheet(cs["combo"])
        self.type_filter_combo.currentIndexChanged.connect(self._on_type_filter_changed)
        filter_row.addWidget(self.type_filter_combo)

        self.order_mode_combo = QComboBox()
        self.order_mode_combo.addItem("智能加权", "weighted")
        self.order_mode_combo.addItem("顺序刷题", "sequential")
        self.order_mode_combo.setStyleSheet(cs["combo"])
        self.order_mode_combo.currentIndexChanged.connect(self._on_order_mode_changed)
        filter_row.addWidget(self.order_mode_combo)

        self.pool_count_label = QLabel("")
        self.pool_count_label.setStyleSheet(f"font-size: {fs_xs}px; color: {tk['muted']}; border: none; background: transparent;")
        filter_row.addWidget(self.pool_count_label)
        filter_row.addStretch(1)

        self.progress_label = QLabel("0/0")
        self.progress_label.setStyleSheet(
            f"font-size: {fs_sm}px; font-weight: 600; color: {tk['text_secondary']}; border: none; background: transparent;"
        )
        filter_row.addWidget(self.progress_label)

        self.accuracy_label = QLabel("正确率 —")
        self.accuracy_label.setStyleSheet(cs["badge"])
        filter_row.addWidget(self.accuracy_label)
        fp_v.addLayout(filter_row)

        self.progress_bar = QProgressBar()
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setFixedHeight(6)
        self.progress_bar.setStyleSheet(cs["progress"])
        fp_v.addWidget(self.progress_bar)

        ml.addWidget(self.filter_prog_bar)

        # 2.3 中央页面堆栈：Page 0 欢迎工作区 / Page 1 刷题视图
        self.view_stack = QStackedWidget()
        self.view_stack.setStyleSheet(f"background: {tk['bg']};")

        # ── Page 0: Welcome / Empty Workspace Hub ───────────────────────
        self.welcome_page = QWidget()
        self.welcome_page.setStyleSheet(f"background: {tk['bg']};")
        wl = QVBoxLayout(self.welcome_page)
        wl.setContentsMargins(36, 36, 36, 36)
        wl.setAlignment(Qt.AlignmentFlag.AlignCenter)

        welcome_card = QFrame()
        welcome_card.setMaximumWidth(640)
        welcome_card.setStyleSheet(
            f"QFrame {{ background: {tk['surface']}; border: 2px dashed {tk['add_border']}; border-radius: 16px; }}"
        )
        wcl = QVBoxLayout(welcome_card)
        wcl.setContentsMargins(36, 36, 36, 32)
        wcl.setSpacing(14)
        wcl.setAlignment(Qt.AlignmentFlag.AlignCenter)

        hero_icon = QLabel("📚")
        hero_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hero_icon.setStyleSheet("font-size: 40px; border: none; background: transparent;")
        wcl.addWidget(hero_icon)

        hero_title = QLabel(f"欢迎使用 {APP_NAME} v{APP_VERSION}")
        hero_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hero_title.setStyleSheet(
            f"font-size: {fs_2xl}px; font-weight: 700; color: {tk['text']}; border: none; background: transparent;"
        )
        wcl.addWidget(hero_title)

        hero_sub = QLabel(
            "将题库文件直接拖拽到此窗口，或点击下方按钮导入多份题库。\n"
            "支持多科目工作区切换、智能防连抽加权复习、导入前质检与错题导出。"
        )
        hero_sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hero_sub.setWordWrap(True)
        hero_sub.setStyleSheet(
            f"font-size: {fs_base}px; color: {tk['muted']}; border: none; background: transparent;"
        )
        wcl.addWidget(hero_sub)

        fmt_row = QHBoxLayout()
        fmt_row.setSpacing(6)
        fmt_row.setAlignment(Qt.AlignmentFlag.AlignCenter)
        for ext in SUPPORTED_EXTENSIONS:
            b = QLabel(ext.upper())
            b.setStyleSheet(cs["badge"])
            fmt_row.addWidget(b)
        wcl.addLayout(fmt_row)

        self.welcome_import_btn = QPushButton("+ 导入题库文件（支持多选 / 拖放）")
        self.welcome_import_btn.setStyleSheet(cs["btn_primary"])
        self.welcome_import_btn.setMinimumHeight(theme.scale_px(44))
        self.welcome_import_btn.clicked.connect(lambda: self.open_import_dialog(merge=False))
        wcl.addWidget(self.welcome_import_btn)

        wl.addWidget(welcome_card)
        self.view_stack.addWidget(self.welcome_page)

        # ── Page 1: Modern Card-Based Practice View ─────────────────────
        self.practice_page = QWidget()
        self.practice_page.setStyleSheet(f"background: {tk['bg']};")
        ppl = QVBoxLayout(self.practice_page)
        ppl.setContentsMargins(0, 0, 0, 0)
        ppl.setSpacing(0)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setFrameShape(QScrollArea.Shape.NoFrame)
        self.scroll_area.setStyleSheet(f"background: {tk['bg']};")

        content_wrap = QWidget()
        content_wrap.setStyleSheet(f"background: {tk['bg']};")
        cw_layout = QVBoxLayout(content_wrap)
        cw_layout.setContentsMargins(28, 22, 28, 24)
        cw_layout.setSpacing(14)

        # In-card empty filter notice
        self.empty_filter_box = QFrame()
        self.empty_filter_box.setStyleSheet(cs["card"])
        efl = QVBoxLayout(self.empty_filter_box)
        efl.setContentsMargins(24, 28, 24, 28)
        efl.setSpacing(10)
        efl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.empty_filter_lbl = QLabel("当前筛选条件下暂无符合条件的题目。")
        self.empty_filter_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.empty_filter_lbl.setStyleSheet(
            f"font-size: {fs_base}px; color: {tk['text_secondary']}; border: none; background: transparent;"
        )
        efl.addWidget(self.empty_filter_lbl)
        reset_filter_btn = QPushButton("重置筛选并查看全部题目")
        reset_filter_btn.setStyleSheet(cs["btn_primary"])
        reset_filter_btn.clicked.connect(self._reset_practice_filters)
        efl.addWidget(reset_filter_btn, 0, Qt.AlignmentFlag.AlignCenter)
        self.empty_filter_box.setVisible(False)
        cw_layout.addWidget(self.empty_filter_box)

        # Elevated Question Card
        self.question_card = QFrame()
        self.question_card.setStyleSheet(
            f"QFrame#questionCard {{ background: {tk['surface']}; border: 1.5px solid {tk['border']}; border-radius: 12px; }}"
        )
        self.question_card.setObjectName("questionCard")
        qcl = QVBoxLayout(self.question_card)
        qcl.setContentsMargins(24, 20, 24, 22)
        qcl.setSpacing(14)

        # Card Meta Header
        q_header = QHBoxLayout()
        q_header.setSpacing(8)
        self.title_label = QLabel("第 1 题")
        self.title_label.setStyleSheet(
            f"font-size: {fs_xl}px; font-weight: 700; color: {tk['text']}; border: none; background: transparent;"
        )
        q_header.addWidget(self.title_label)

        self.source_no_label = QLabel("")
        self.source_no_label.setStyleSheet(
            f"font-size: {fs_sm}px; color: {tk['muted']}; border: none; background: transparent;"
        )
        self.source_no_label.setVisible(False)
        q_header.addWidget(self.source_no_label)

        self.type_badge = QLabel("")
        self.type_badge.setStyleSheet(cs["badge"])
        q_header.addWidget(self.type_badge)

        self.history_label = QLabel("首次作答")
        self.history_label.setStyleSheet(
            f"font-size: {fs_sm}px; color: {tk['muted']}; border: none; background: transparent;"
        )
        q_header.addWidget(self.history_label)

        q_header.addStretch(1)

        self.edit_btn = QPushButton("✏ 编辑当前题")
        self.edit_btn.setStyleSheet(cs["btn_header"])
        self.edit_btn.clicked.connect(self.edit_current_question)
        q_header.addWidget(self.edit_btn)

        self.reset_btn = QPushButton("↺ 重置当前题库记录")
        self.reset_btn.setStyleSheet(cs["btn_header"])
        self.reset_btn.clicked.connect(self.reset_records)
        q_header.addWidget(self.reset_btn)

        qcl.addLayout(q_header)

        # Question Stem
        self.question_label = QLabel("")
        self.question_label.setWordWrap(True)
        self.question_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.question_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        qcl.addWidget(self.question_label)

        # Options / Subjective area
        self.options_container = QWidget()
        self.options_container.setStyleSheet("background: transparent; border: none;")
        self.options_layout = QVBoxLayout(self.options_container)
        self.options_layout.setContentsMargins(0, 0, 0, 0)
        self.options_layout.setSpacing(8)
        qcl.addWidget(self.options_container)

        # Result Feedback Banner
        self.result_label = QLabel("")
        self.result_label.setWordWrap(True)
        self.result_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.result_label.setVisible(False)
        qcl.addWidget(self.result_label)

        # Explanation Box (shown after grading/reveal when explanation non-empty)
        self.explanation_frame = QFrame()
        self.explanation_frame.setStyleSheet(
            f"QFrame {{ background: {tk['accent_bg']}; border: 1px solid {tk['add_border']}; border-radius: 10px; }}"
        )
        expl_l = QVBoxLayout(self.explanation_frame)
        expl_l.setContentsMargins(14, 10, 14, 12)
        expl_l.setSpacing(4)
        expl_heading = QLabel("💡 题目解析")
        expl_heading.setStyleSheet(
            f"font-size: {fs_sm}px; font-weight: 700; color: {tk['primary']}; background: transparent; border: none;"
        )
        expl_l.addWidget(expl_heading)
        self.explanation_label = QLabel("")
        self.explanation_label.setWordWrap(True)
        self.explanation_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.explanation_label.setStyleSheet(
            f"font-size: {fs_base}px; color: {tk['text']}; background: transparent; border: none;"
        )
        expl_l.addWidget(self.explanation_label)
        self.explanation_frame.setVisible(False)
        qcl.addWidget(self.explanation_frame)

        cw_layout.addWidget(self.question_card)
        cw_layout.addStretch(1)
        self.scroll_area.setWidget(content_wrap)
        ppl.addWidget(self.scroll_area, 1)

        # Bottom Quick Action & Shortcut Strip
        self.bottom_bar = QWidget()
        self.bottom_bar.setStyleSheet(
            f"background: {tk['surface']}; border-top: 1px solid {tk['border']};"
        )
        bl = QHBoxLayout(self.bottom_bar)
        bl.setContentsMargins(18, 10, 18, 10)
        bl.setSpacing(10)

        self.hint_label = QLabel("A–H 选择 · Enter 提交/下一题 · T/F 主观自评 · E 编辑")
        self.hint_label.setStyleSheet(
            f"font-size: {fs_sm}px; color: {tk['subtle']}; border: none; background: transparent;"
        )
        bl.addWidget(self.hint_label)

        self.keyboard_entry = QLineEdit()
        self.keyboard_entry.setPlaceholderText("快捷输入")
        self.keyboard_entry.setFixedWidth(theme.scale_px(120))
        self.keyboard_entry.setStyleSheet(cs["input"])
        self.keyboard_entry.returnPressed.connect(self._process_keyboard_enter)
        bl.addWidget(self.keyboard_entry)

        bl.addStretch(1)

        self.next_btn = QPushButton("下一题")
        self.next_btn.setStyleSheet(cs["btn_ghost"])
        self.next_btn.clicked.connect(self.next_question)
        bl.addWidget(self.next_btn)

        self.submit_btn = QPushButton("提交答案")
        self.submit_btn.setStyleSheet(cs["btn_primary"])
        self.submit_btn.clicked.connect(self.submit_answer)
        bl.addWidget(self.submit_btn)

        ppl.addWidget(self.bottom_bar)
        self.view_stack.addWidget(self.practice_page)

        ml.addWidget(self.view_stack, 1)
        root_layout.addWidget(main_col, 1)

        self.setCentralWidget(root)
        self._sync_filter_controls()
        self._refresh_update_badge()

    # ── 拖放文件支持 ────────────────────────────────────────────────────────

    def _extract_supported_dropped_paths(self, event) -> list[str]:
        mime = event.mimeData()
        if not mime or not mime.hasUrls():
            return []
        paths = []
        for url in mime.urls():
            if not url.isLocalFile():
                continue
            local = url.toLocalFile()
            ext = os.path.splitext(local)[1].lower()
            if os.path.isfile(local) and ext in SUPPORTED_EXTENSIONS:
                paths.append(local)
        return paths

    def dragEnterEvent(self, event: QDragEnterEvent):
        if self._extract_supported_dropped_paths(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if self._extract_supported_dropped_paths(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent):
        paths = self._extract_supported_dropped_paths(event)
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()
        self.open_import_dialog(file_paths=paths, merge=False)

    # ── 侧边栏与多题库工作区管理 ────────────────────────────────────────────

    def toggle_sidebar(self):
        self._sidebar_visible = not self._sidebar_visible
        self.sidebar.setVisible(self._sidebar_visible)

    def _compute_bank_accuracy_text(self, meta: dict) -> str:
        bid = str(meta.get("id") or "")
        updated_at = str(meta.get("updated_at") or "")

        # 当前激活题库直接实时计算，无需读盘
        if bid and bid == self.active_bank_id:
            stats = self.session.overall_stats()
            if stats["attempts"] > 0:
                txt = f"正确率 {stats['accuracy']:.0f}%"
            else:
                txt = "未开始"
            self._bank_summary_cache[bid] = (updated_at, txt)
            return txt

        cached = self._bank_summary_cache.get(bid)
        if cached and cached[0] == updated_at:
            return cached[1]

        try:
            _, qs = load_bank_questions(bid, touch=False)
            total_att = 0
            total_err = 0
            for q in qs:
                rec = get_record(self.records, q)
                total_att += int(rec.get("attempts", 0) or 0)
                total_err += int(rec.get("errors", 0) or 0)
            txt = f"正确率 {(1 - total_err / total_att) * 100:.0f}%" if total_att > 0 else "未开始"
        except Exception:
            txt = "—"
        self._bank_summary_cache[bid] = (updated_at, txt)
        return txt

    def _update_active_sidebar_summary(self):
        """原地刷新当前激活题库在侧边栏中的正确率与题数，零读盘、零控件重建。"""
        bid = self.active_bank_id
        if not bid:
            return
        item_w = self._sidebar_items.get(bid)
        if item_w is None:
            return
        stats = self.session.overall_stats()
        acc_txt = f"正确率 {stats['accuracy']:.0f}%" if stats["attempts"] > 0 else "未开始"
        updated_at = str((self.active_bank_meta or {}).get("updated_at") or "")
        self._bank_summary_cache[bid] = (updated_at, acc_txt)
        item_w.update_summary(stats["total"], acc_txt)

    def _refresh_sidebar(self):
        self.sidebar_list_w.setUpdatesEnabled(False)
        try:
            self._sidebar_items = {}
            while self.sidebar_list_layout.count():
                item = self.sidebar_list_layout.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()

            banks = list_banks()
            self.sidebar_count_pill.setText(str(len(banks)))
            self.sidebar_merge_btn.setEnabled(bool(self.active_bank_id))

            if not banks:
                tk = self._tk
                fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
                empty_lbl = QLabel("暂无已保存题库\n点击下方按钮或直接拖入文件即可导入")
                empty_lbl.setWordWrap(True)
                empty_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                empty_lbl.setStyleSheet(
                    f"font-size: {fs_sm}px; color: {tk['muted']}; padding: 24px 8px; background: transparent;"
                )
                self.sidebar_list_layout.addWidget(empty_lbl)
                self.sidebar_list_layout.addStretch(1)
                return

            for meta in banks:
                bid = meta["id"]
                acc_txt = self._compute_bank_accuracy_text(meta)
                item_w = BankSidebarItem(
                    meta,
                    active=(bid == self.active_bank_id),
                    accuracy_text=acc_txt,
                    parent=self.sidebar_list_w,
                )
                item_w.clicked.connect(self.load_bank)
                item_w.action_requested.connect(self._handle_sidebar_bank_action)
                self.sidebar_list_layout.addWidget(item_w)
                self._sidebar_items[bid] = item_w

            self.sidebar_list_layout.addStretch(1)
        finally:
            self.sidebar_list_w.setUpdatesEnabled(True)

    def _handle_sidebar_bank_action(self, bank_id: str, action: str):
        if action == "merge":
            if bank_id != self.active_bank_id:
                self.load_bank(bank_id)
            self.open_import_dialog(merge=True)
        elif action == "rename":
            self._rename_bank_interactive(bank_id)
        elif action == "export":
            self._export_bank_interactive(bank_id)
        elif action == "reset":
            self._reset_bank_by_id(bank_id)
        elif action == "delete":
            self._delete_bank_interactive(bank_id)

    def _rename_bank_interactive(self, bank_id: str):
        banks = {b["id"]: b for b in list_banks()}
        meta = banks.get(bank_id)
        if not meta:
            return
        new_name, ok = QInputDialog.getText(
            self,
            "重命名题库",
            "请输入新的题库名称：",
            text=meta.get("name", ""),
        )
        if not ok or not new_name.strip():
            return
        try:
            updated = rename_bank(bank_id, new_name.strip())
        except Exception as exc:
            QMessageBox.warning(self, "重命名失败", str(exc))
            return
        if bank_id == self.active_bank_id:
            self.active_bank_meta = updated
            self.source_name = updated["name"]
            self.source_label.setText(self.source_name)
            self._update_window_title()
        self._bank_summary_cache.pop(bank_id, None)
        self._refresh_sidebar()

    def _export_bank_interactive(self, bank_id: str):
        try:
            if bank_id == self.active_bank_id:
                name = self.source_name
                qs = list(self.questions)
                sources = list((self.active_bank_meta or {}).get("source_files") or [])
            else:
                meta, qs = load_bank_questions(bank_id, touch=False)
                apply_manual_question_edits(qs, self.manual_edits)
                name = meta.get("name", "题库")
                sources = list(meta.get("source_files") or [])
        except Exception as exc:
            QMessageBox.warning(self, "读取失败", str(exc))
            return

        safe_stem = re.sub(r'[\\/:*?"<>|]+', "_", name).strip() or "题库导出"
        file_path, selected_filter = QFileDialog.getSaveFileName(
            self,
            "导出题库",
            f"{safe_stem}.json",
            "JSON 题库 (*.json);;便携备份包（含记录与修改） (*.srh.json);;Markdown 题库 (*.md);;纯文本题库 (*.txt)",
        )
        if not file_path:
            return

        try:
            if "便携备份包" in selected_filter or file_path.lower().endswith(".srh.json"):
                if not file_path.lower().endswith(".json"):
                    file_path += ".srh.json"
                bundle = export_portable_bundle(
                    qs,
                    name=name,
                    records=self.records,
                    edits=self.manual_edits,
                    source_files=sources,
                )
                content = json.dumps(bundle, ensure_ascii=False, indent=2)
            elif file_path.lower().endswith(".md") or "*.md" in selected_filter:
                if not file_path.lower().endswith(".md"):
                    file_path += ".md"
                content = export_questions_to_markdown(qs, title=name)
            elif file_path.lower().endswith(".txt") or "*.txt" in selected_filter:
                if not file_path.lower().endswith(".txt"):
                    file_path += ".txt"
                content = export_questions_to_text(qs, title=name)
            else:
                if not file_path.lower().endswith(".json"):
                    file_path += ".json"
                content = export_questions_to_json(qs, title=name)

            with open(file_path, "w", encoding="utf-8") as f:
                f.write(content)
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", f"保存文件失败：\n{exc}")
            return

        QMessageBox.information(self, "导出完成", f"已导出 {len(qs)} 道题到：\n{file_path}")

    def _reset_bank_by_id(self, bank_id: str):
        if bank_id == self.active_bank_id:
            self.reset_records()
            return
        reply = QMessageBox.question(
            self,
            "重置题库记录",
            "确定仅重置该题库的做题记录吗？（不会影响其他题库）",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        try:
            _, qs = load_bank_questions(bank_id, touch=False)
            tmp_session = PracticeSession(qs, self.records, persist_records=True)
            tmp_session.reset_current_bank_records()
            self._bank_summary_cache.pop(bank_id, None)
            self._refresh_sidebar()
            QMessageBox.information(self, "完成", "该题库记录已重置。")
        except Exception as exc:
            QMessageBox.warning(self, "重置失败", str(exc))

    def _delete_bank_interactive(self, bank_id: str):
        banks = {b["id"]: b for b in list_banks()}
        meta = banks.get(bank_id)
        if not meta:
            return
        box = QMessageBox(self)
        box.setWindowTitle("删除题库")
        box.setIcon(QMessageBox.Icon.Warning)
        box.setText(f"确定要删除题库「{meta.get('name', '')}」吗？")
        box.setInformativeText("此操作仅移除工作区中的题库副本，不会删除您电脑上的原始文档。")
        cb = QCheckBox("同时清除该题库的做题统计记录")
        cb.setChecked(False)
        box.setCheckBox(cb)
        box.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        box.setDefaultButton(QMessageBox.StandardButton.No)
        if box.exec() != QMessageBox.StandardButton.Yes:
            return

        delete_bank(bank_id, delete_records=cb.isChecked())
        self.records = load_records()
        self._bank_summary_cache.pop(bank_id, None)

        if bank_id == self.active_bank_id:
            remaining = list_banks()
            if remaining:
                self.load_bank(remaining[0]["id"])
            else:
                self.active_bank_id = None
                self.active_bank_meta = None
                self.questions = []
                self.question_map = {}
                self.source_name = "未选择题库"
                self.session.reload_questions([])
                self._show_welcome_hub()
        self._refresh_sidebar()

    def load_bank(self, bank_id: str, *, auto_pick: bool = True) -> bool:
        """从托管多题库工作区加载并切换到指定题库。"""
        try:
            meta, qs = load_bank_questions(bank_id)
        except Exception as exc:
            QMessageBox.warning(self, "加载题库失败", f"无法打开该题库：\n{exc}")
            return False

        self.records = load_records()
        self.manual_edits = load_manual_question_edits()
        for q in qs:
            ensure_question_identity_fields(q)
        apply_manual_question_edits(qs, self.manual_edits)

        self.active_bank_id = meta["id"]
        self.active_bank_meta = meta
        self.source_name = meta.get("name", "未命名题库")
        sources = meta.get("source_files") or []
        self.source_path = sources[0] if sources else ""

        self.questions = qs
        self.question_map = {q.get("id"): q for q in self.questions}
        self.session = PracticeSession(
            self.questions,
            self.records,
            filter_mode="all",
            type_filter=None,
            order_mode=self.session.order_mode,
        )
        set_last_active_bank_id(self.active_bank_id)

        self._graded = None
        self._subj_state = None
        self._sync_filter_controls()
        self._update_window_title()
        self._enter_practice_mode(auto_pick=auto_pick)
        self._refresh_sidebar()
        return True

    def restore_last_bank(self) -> bool:
        """恢复上次打开的托管题库（若不存在则展示空工作区欢迎页）。"""
        banks = list_banks()
        if not banks:
            self._show_welcome_hub()
            self._refresh_sidebar()
            return False
        last_id = get_last_active_bank_id()
        target_id = last_id if any(b["id"] == last_id for b in banks) else banks[0]["id"]
        return self.load_bank(target_id, auto_pick=True)

    def open_import_dialog(self, file_paths: list[str] | None = None, *, merge: bool = False):
        """打开多文件选择与预导入预览对话框，导入后自动加载或刷新当前题库。"""
        paths = list(file_paths or [])
        if not paths:
            state = load_app_state()
            last_files = state.get("last_open_files") or []
            start_dir = os.path.dirname(last_files[0]) if last_files else ""
            exts = " ".join(f"*{ext}" for ext in SUPPORTED_EXTENSIONS)
            paths, _ = QFileDialog.getOpenFileNames(
                self,
                "选择题库文件（支持多选）",
                start_dir,
                f"支持的题库文件 ({exts});;Word 文档 (*.docx *.doc);;文本与 Markdown (*.txt *.md);;PDF 文档 (*.pdf);;JSON 题库 (*.json)",
            )
            if not paths:
                return

        update_app_state(last_open_files=paths)
        result = show_import_preview_dialog(
            self,
            paths,
            active_bank_id=self.active_bank_id,
            active_bank_name=self.source_name if self.active_bank_id else "",
            default_merge=bool(merge and self.active_bank_id),
        )
        if not result:
            return

        meta = result.get("bank_meta") or {}
        bid = meta.get("id")
        if bid:
            self._bank_summary_cache.pop(bid, None)
            self.load_bank(bid, auto_pick=True)

    # ── 欢迎态与刷题视图切换 ────────────────────────────────────────────────

    def _show_welcome_hub(self):
        self.current_q = None
        self.submitted = False
        self.answer_revealed = False
        self._graded = None
        self._subj_state = None
        self._clear_options()

        self.source_label.setText(f"{APP_NAME} 工作区")
        self.bank_count_badge.setVisible(False)
        self.filter_prog_bar.setVisible(False)
        self.stats_btn.setEnabled(False)
        self.manage_edits_btn.setEnabled(False)
        self.view_stack.setCurrentWidget(self.welcome_page)
        self._update_window_title()

    def _enter_practice_mode(self, *, auto_pick: bool = True):
        self.source_label.setText(self.source_name)
        self.source_label.setToolTip(self.source_name)
        self.bank_count_badge.setText(f"{len(self.questions)} 题")
        self.bank_count_badge.setVisible(True)
        self.filter_prog_bar.setVisible(True)
        self.stats_btn.setEnabled(True)
        self.manage_edits_btn.setEnabled(True)
        self.view_stack.setCurrentWidget(self.practice_page)
        self._update_stats()
        if auto_pick:
            self.next_question()

    # ── 筛选与顺序模式 ──────────────────────────────────────────────────────

    def _sync_filter_controls(self):
        cs = self._cs
        fm = self.session.filter_mode
        self.filter_all_btn.setStyleSheet(cs["pill_active"] if fm == "all" else cs["pill"])
        self.filter_wrong_btn.setStyleSheet(cs["pill_active"] if fm == "wrong" else cs["pill"])
        self.filter_unseen_btn.setStyleSheet(cs["pill_active"] if fm == "unseen" else cs["pill"])

        self.type_filter_combo.blockSignals(True)
        idx_t = self.type_filter_combo.findData(self.session.type_filter)
        self.type_filter_combo.setCurrentIndex(idx_t if idx_t >= 0 else 0)
        self.type_filter_combo.blockSignals(False)

        self.order_mode_combo.blockSignals(True)
        idx_o = self.order_mode_combo.findData(self.session.order_mode)
        self.order_mode_combo.setCurrentIndex(idx_o if idx_o >= 0 else 0)
        self.order_mode_combo.blockSignals(False)

        pool = self.session.filtered_questions()
        self.pool_count_label.setText(f"当前池 {len(pool)} 题")

    def set_practice_filter(self, *, filter_mode=None, type_filter=..., order_mode=None):
        kwargs = {}
        if filter_mode is not None:
            kwargs["filter_mode"] = filter_mode
        if type_filter is not ...:
            kwargs["type_filter"] = type_filter
        if order_mode is not None:
            kwargs["order_mode"] = order_mode
        self.session.set_filter(**kwargs)
        self._sync_filter_controls()
        if self.questions:
            self.next_question()

    def _on_type_filter_changed(self):
        self.set_practice_filter(type_filter=self.type_filter_combo.currentData())

    def _on_order_mode_changed(self):
        self.set_practice_filter(order_mode=self.order_mode_combo.currentData())

    def _reset_practice_filters(self):
        self.set_practice_filter(filter_mode="all", type_filter=None)

    # ── 统计更新与抽题展示 ──────────────────────────────────────────────────

    def _update_stats(self):
        stats = self.session.overall_stats()
        total = stats["total"]
        attempted = stats["attempted"]
        self.bank_count_badge.setText(f"{total} 题")
        self.progress_bar.setMaximum(max(total, 1))
        self.progress_bar.setValue(attempted)
        self.progress_label.setText(f"{attempted}/{total}")

        if stats["attempts"] > 0:
            self.accuracy_label.setText(f"正确率 {stats['accuracy']:.0f}%")
            self.accuracy_label.setStyleSheet(
                self._cs["badge_ok"] if stats["accuracy"] >= 80 else self._cs["badge"]
            )
        else:
            self.accuracy_label.setText("正确率 —")
            self.accuracy_label.setStyleSheet(self._cs["badge"])

        pool = self.session.filtered_questions()
        self.pool_count_label.setText(f"当前池 {len(pool)} 题")

    def _update_current_history_label(self):
        if not self.current_q:
            self.history_label.setText("")
            return
        tk = self._tk
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        rec = get_record(self.records, self.current_q)
        attempts = int(rec.get("attempts", 0) or 0)
        errors = int(rec.get("errors", 0) or 0)
        streak = int(rec.get("streak", 0) or 0)
        if attempts > 0:
            correct_cnt = max(0, attempts - errors)
            mastered_tag = " · 已掌握 ✓" if streak >= 3 else f" · 连对 {streak}"
            self.history_label.setText(f"已做 {attempts} 次 · 正确 {correct_cnt} 次{mastered_tag}")
            color = tk["ok_text"] if (errors == 0 or streak >= 3) else tk["muted"]
            self.history_label.setStyleSheet(
                f"font-size: {fs_sm}px; color: {color}; font-weight: {'600' if streak >= 3 else '400'};"
                " border: none; background: transparent;"
            )
        else:
            self.history_label.setText("首次作答")
            self.history_label.setStyleSheet(
                f"font-size: {fs_sm}px; color: {tk['faint']}; border: none; background: transparent;"
            )

    def _show_explanation(self, explanation: str):
        text = str(explanation or "").strip()
        if text:
            self.explanation_label.setTextFormat(Qt.TextFormat.RichText)
            self.explanation_label.setText(theme.format_readable_html(text, line_height_pct=165))
            self.explanation_frame.setVisible(True)
        else:
            self.explanation_label.setText("")
            self.explanation_frame.setVisible(False)

    def next_question(self):
        if not self.questions:
            self._show_welcome_hub()
            return

        picked = self.session.pick_next()
        self.keyboard_entry.clear()
        self._graded = None
        self._subj_state = None

        if picked is None:
            self._clear_options()
            self.question_card.setVisible(False)
            self.empty_filter_box.setVisible(True)
            self.submit_btn.setEnabled(False)
            self._update_stats()
            return

        self.empty_filter_box.setVisible(False)
        self.question_card.setVisible(True)
        self._display_question()
        self._update_stats()

    def jump_to_question(self, qid):
        """跳转到指定题号立即练习（由题库管理弹窗调用）。"""
        q = self.session.jump_to(qid)
        if q is None:
            return
        self.keyboard_entry.clear()
        self._graded = None
        self._subj_state = None
        self.empty_filter_box.setVisible(False)
        self.question_card.setVisible(True)
        self._display_question()
        self._update_stats()

    def _display_question(self):
        q = self.current_q
        if q is None:
            return

        self.question_card.setUpdatesEnabled(False)
        try:
            self._display_question_inner(q)
        finally:
            self.question_card.setUpdatesEnabled(True)

    def _display_question_inner(self, q: dict):
        tk = self._tk
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])

        self._clear_options()
        self._graded = None
        self._subj_state = None
        self._show_explanation("")

        q_type = str(q.get("type", "") or "")
        qid = q.get("id", "")
        self.title_label.setText(f"第 {qid} 题")

        src_no = q.get("source_no")
        if src_no is not None and str(src_no) != str(qid):
            self.source_no_label.setText(f"原 #{src_no}")
            self.source_no_label.setVisible(True)
        else:
            self.source_no_label.setVisible(False)

        type_text = TYPE_LABELS.get(q_type, q_type)
        self.type_badge.setText(type_text)
        self.type_badge.setVisible(bool(type_text))

        question_text = str(q.get("text", "") or "")
        if q_type == "blank":
            question_text = mask_blank_question_text(question_text, q.get("answer", ""))

        is_code = _looks_like_code(question_text)
        self.question_label.setTextFormat(Qt.TextFormat.RichText)
        self.question_label.setText(
            theme.format_readable_html(question_text, line_height_pct=150 if is_code else 165, is_code=is_code)
        )

        if is_code:
            self.question_label.setStyleSheet(
                f"background: {tk['code_bg']}; border: 1px solid {tk['border']}; border-radius: 10px;"
                f" padding: 14px 18px; font-size: {fs_base}px; color: {tk['text']};"
                f" font-family: {theme.TYPOGRAPHY['mono_family']};"
            )
        else:
            self.question_label.setStyleSheet(
                f"background: {tk['surface_alt']}; border: 1px solid {tk['border']}; border-radius: 10px;"
                f" padding: 14px 18px; font-size: {fs_lg}px; color: {tk['text']};"
            )

        self._update_current_history_label()

        options = q.get("options") or {}
        if q_type in ("single", "judge"):
            self.option_group = QButtonGroup(self)
            self.option_group.setExclusive(True)
            for key in sorted(options.keys()):
                card = OptionCard(key, options[key], q_type, parent=self.options_container)
                card.indicator.toggled.connect(partial(self._on_option_toggled, key))
                self.options_layout.addWidget(card)
                self.option_group.addButton(card.indicator)
                self.option_widgets[key] = card.indicator
                self.option_cards[key] = card
            self.submit_btn.setText("提交答案")
            self.submit_btn.setEnabled(True)
            self.result_label.setVisible(False)
            self.result_label.setText("")
            keys_sorted = sorted(options.keys())
            span = f"{keys_sorted[0]}–{keys_sorted[-1]}" if len(keys_sorted) >= 2 else "A–D"
            self.hint_label.setText(f"{span} 选择 · Enter 提交/下一题 · E 编辑")
            self.keyboard_entry.setPlaceholderText(f"输入 {span}")
        elif q_type == "multi":
            for key in sorted(options.keys()):
                card = OptionCard(key, options[key], q_type, parent=self.options_container)
                card.indicator.toggled.connect(partial(self._on_option_toggled, key))
                self.options_layout.addWidget(card)
                self.option_widgets[key] = card.indicator
                self.option_cards[key] = card
            self.submit_btn.setText("提交答案")
            self.submit_btn.setEnabled(True)
            self.result_label.setVisible(False)
            self.result_label.setText("")
            self.hint_label.setText("按字母多选（如 ABC）· Enter 提交/下一题 · E 编辑")
            self.keyboard_entry.setPlaceholderText("输入如 ABC")
        else:
            self._set_result_banner('先自行作答，然后点击「显示答案」核对。', kind="info")
            self.submit_btn.setText("显示答案")
            self.submit_btn.setEnabled(True)
            self.hint_label.setText("Enter 显示答案 · T/F 主观自评 · E 编辑")
            self.keyboard_entry.setPlaceholderText("t / f 自评")

        self.scroll_area.verticalScrollBar().setValue(0)

    def _on_option_toggled(self, key: str, checked: bool):
        card = self.option_cards.get(key)
        if card and not self.submitted:
            card.set_visual_state("selected" if checked else "default")

    def _set_result_banner(self, text: str, kind: str = "info"):
        tk = self._tk
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        if kind == "ok":
            style = (
                f"background: {tk['ok_bg']}; color: {tk['ok_text']}; border: 1px solid {tk['ok_border']};"
                f" border-radius: 10px; padding: 11px 15px; font-size: {fs_base}px; font-weight: 700;"
            )
        elif kind == "err":
            style = (
                f"background: {tk['err_bg']}; color: {tk['err_text']}; border: 1px solid {tk['err_border']};"
                f" border-radius: 10px; padding: 11px 15px; font-size: {fs_base}px; font-weight: 700;"
            )
        elif kind == "warn":
            style = (
                f"background: {tk['warning_bg']}; color: {tk['warn_text']}; border: 1px solid {tk['warning_border']};"
                f" border-radius: 10px; padding: 11px 15px; font-size: {fs_base}px; font-weight: 600;"
            )
        elif kind == "reveal":
            style = (
                f"background: {tk['surface_alt']}; color: {tk['text']}; border: 1px solid {tk['border']};"
                f" border-radius: 10px; padding: 12px 16px; font-size: {fs_base}px;"
            )
        else:
            style = (
                f"background: transparent; color: {tk['muted']}; border: none;"
                f" padding: 4px 2px; font-size: {fs_base}px;"
            )
        self.result_label.setStyleSheet(style)
        if text and "\n" in text:
            self.result_label.setTextFormat(Qt.TextFormat.RichText)
            self.result_label.setText(theme.format_readable_html(text, line_height_pct=165))
        else:
            self.result_label.setTextFormat(Qt.TextFormat.PlainText)
            self.result_label.setText(text)
        self.result_label.setVisible(bool(text))

    # ── 客观题 / 主观题判分（修复 Audit Bug #2, #3, #4） ────────────────────

    def _selected_options(self) -> set[str]:
        return {key for key, widget in self.option_widgets.items() if widget.isChecked()}

    def _lock_objective_options(self):
        """立即锁定所有选项控件与卡片点击，提交后不可再修改选项（修复 Audit Bug #3）。"""
        for card in self.option_cards.values():
            card.set_locked(True)
        for widget in self.option_widgets.values():
            widget.setEnabled(False)

    def submit_answer(self):
        if not self.current_q or self.submitted:
            return

        q = self.current_q
        q_type = q.get("type")

        if q_type in ("blank", "short"):
            if not self.answer_revealed:
                res = self.session.reveal_answer()
                if res.get("ok"):
                    self._subj_state = ("revealed",)
                    self._render_subjective_result(self._subj_state)
            return

        selected = self._selected_options()
        res = self.session.submit_objective(selected)
        if not res.get("ok"):
            err_code = res.get("error")
            msg = res.get("message", "无法提交答案。")
            if err_code == "empty_selection":
                QMessageBox.information(self, "提示", msg)
            elif err_code == "no_standard_answer":
                QMessageBox.warning(self, "提示", msg)
            return

        correct = set(res["answer"])
        is_correct = bool(res["correct"])
        self.submit_btn.setEnabled(False)
        self._lock_objective_options()
        self._graded = {
            "correct": correct,
            "selected": set(res["selected"]),
            "correct_flag": is_correct,
        }
        self._mark_objective_result(correct, set(res["selected"]), is_correct)
        self._show_explanation(res.get("explanation", ""))
        self._update_stats()
        self._update_active_sidebar_summary()

    def _mark_objective_result(self, correct: set[str], selected: set[str], is_correct: bool):
        self._lock_objective_options()
        for key, card in self.option_cards.items():
            if key in correct:
                card.set_visual_state("correct")
            elif key in selected:
                card.set_visual_state("wrong")
            else:
                card.set_visual_state("dimmed")

        if is_correct:
            self._set_result_banner("✓  回答正确！", kind="ok")
        else:
            self._set_result_banner(f"✗  回答错误。正确答案：{''.join(sorted(correct))}", kind="err")

        self._update_current_history_label()

    def _add_subjective_buttons(self):
        tk = self._tk
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])

        row = QWidget()
        row.setStyleSheet("background: transparent; border: none;")
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 4, 0, 0)
        layout.setSpacing(10)

        ok_style = (
            f"QPushButton {{ background: {tk['ok_bg']}; color: {tk['ok_text']}; border: 1.5px solid {tk['ok_border']};"
            f" border-radius: 8px; padding: 8px 20px; font-size: {fs_md}px; font-weight: 600; }}"
            f"QPushButton:hover {{ background: {tk['ok_bg_hover']}; }}"
            f"QPushButton:disabled {{ background: {tk['surface_alt']}; color: {tk['faint']}; border-color: {tk['border']}; }}"
        )
        err_style = (
            f"QPushButton {{ background: {tk['err_bg']}; color: {tk['err_text']}; border: 1.5px solid {tk['err_border']};"
            f" border-radius: 8px; padding: 8px 20px; font-size: {fs_md}px; font-weight: 600; }}"
            f"QPushButton:hover {{ background: {tk['err_bg_hover']}; }}"
            f"QPushButton:disabled {{ background: {tk['surface_alt']}; color: {tk['faint']}; border-color: {tk['border']}; }}"
        )

        correct_btn = QPushButton("✓  我答对了 (T)")
        correct_btn.setStyleSheet(ok_style)
        correct_btn.clicked.connect(lambda: self._submit_subjective_result(True))
        layout.addWidget(correct_btn)

        wrong_btn = QPushButton("✗  我答错了 (F)")
        wrong_btn.setStyleSheet(err_style)
        wrong_btn.clicked.connect(lambda: self._submit_subjective_result(False))
        layout.addWidget(wrong_btn)

        layout.addStretch(1)
        self.options_layout.addWidget(row)
        self.subjective_buttons = [correct_btn, wrong_btn]

    def _disable_subjective_buttons(self):
        """自评后立即禁用“我答对了/我答错了”按钮（修复 Audit Bug #4）。"""
        for btn in self.subjective_buttons:
            btn.setEnabled(False)

    def _render_subjective_result(self, state: tuple):
        """渲染主观题状态：("revealed",) 已展示参考答案 / ("graded", bool) 已自评。"""
        self.question_card.setUpdatesEnabled(False)
        try:
            answer = format_answer_text(self.current_q.get("answer")) or "（暂未提供标准答案）"
            explanation = str(self.current_q.get("explanation", "") or "")
            if state[0] == "revealed":
                self._set_result_banner(f"参考答案：\n{answer}", kind="reveal")
                if not self.subjective_buttons:
                    self._add_subjective_buttons()
                self.submit_btn.setEnabled(False)
                self._show_explanation(explanation)
            else:
                is_correct = bool(state[1])
                if not self.subjective_buttons:
                    self._add_subjective_buttons()
                self._disable_subjective_buttons()
                self._set_result_banner(
                    f"参考答案：\n{answer}\n\n已记录：{'答对 ✓' if is_correct else '答错 ✗'}",
                    kind="ok" if is_correct else "err",
                )
                self.submit_btn.setEnabled(False)
                self._show_explanation(explanation)
                self._update_current_history_label()
        finally:
            self.question_card.setUpdatesEnabled(True)

    def _submit_subjective_result(self, is_correct: bool):
        if not self.current_q or self.submitted:
            return
        res = self.session.record_subjective(is_correct)
        if not res.get("ok"):
            return
        self._subj_state = ("graded", bool(is_correct))
        self._render_subjective_result(self._subj_state)
        self._update_current_history_label()
        self._update_stats()
        self._update_active_sidebar_summary()

    # ── 作用域重置、编辑与管理弹窗（修复 Audit Bug #2） ─────────────────────

    def reset_records(self, *, confirm: bool = True):
        """仅重置当前题库的做题记录（绝不误删其他题库），并正确复位当前题提交状态。"""
        if not self.questions:
            return
        if confirm:
            reply = QMessageBox.question(
                self,
                "确认重置当前题库",
                f"确定要重置「{self.source_name}」的做题记录吗？\n其他题库的进度不会被影响，此操作不可撤销。",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

        self.session.reset_current_bank_records()
        self._graded = None
        self._subj_state = None
        if self.active_bank_id:
            self._bank_summary_cache.pop(self.active_bank_id, None)
        self._update_stats()
        if self.current_q:
            self._display_question()
        self._refresh_sidebar()
        if confirm:
            QMessageBox.information(self, "完成", f"「{self.source_name}」的做题记录已重置。")

    def _persist_active_bank_if_managed(self):
        if self.active_bank_id and self.active_bank_meta:
            updated = save_bank(
                self.active_bank_meta.get("name", self.source_name),
                self.questions,
                source_files=self.active_bank_meta.get("source_files"),
                bank_id=self.active_bank_id,
            )
            self.active_bank_meta = updated
            self._bank_summary_cache.pop(self.active_bank_id, None)

    def edit_current_question(self):
        if not self.current_q:
            QMessageBox.information(self, "提示", "当前没有正在作答的题目。")
            return

        edited = show_question_edit_dialog(self, self.current_q, "编辑当前题")
        if not edited:
            return

        self.current_q["text"] = edited.text
        self.current_q["answer"] = edited.answer
        self.current_q["type"] = edited.type
        self.current_q["options"] = dict(edited.options or {})
        self.current_q["explanation"] = edited.explanation
        upsert_manual_question_edit(self.manual_edits, self.current_q)
        self.session.refresh_duplicate_state()
        self.submitted = False
        self.answer_revealed = False
        self._graded = None
        self._subj_state = None
        self._display_question()
        QMessageBox.information(self, "完成", "当前题修改已保存。")

    def manage_manual_edits(self):
        def _refresh_after_restore():
            self.submitted = False
            self.answer_revealed = False
            self._graded = None
            self._subj_state = None
            if self.current_q:
                self._display_question()
            self.session.refresh_duplicate_state()

        show_manual_edits_dialog(
            self,
            self.questions,
            self.manual_edits,
            current_q=self.current_q,
            on_refresh_current=_refresh_after_restore,
        )

    def show_frequency_stats(self):
        if not self.questions:
            return

        def _on_edit_from_stats(edited_q: dict):
            self.session.refresh_duplicate_state()
            if self.current_q and self.current_q.get("id") == edited_q.get("id"):
                self.submitted = False
                self.answer_revealed = False
                self._graded = None
                self._subj_state = None
                self._display_question()

        def _on_delete_from_stats(deleted_q: dict):
            qid = deleted_q.get("id")
            self.questions[:] = [q for q in self.questions if q.get("id") != qid]
            for idx, q in enumerate(self.questions, 1):
                q["id"] = idx
            self.question_map = {q.get("id"): q for q in self.questions}
            self._persist_active_bank_if_managed()
            self.session.reload_questions(self.questions)
            if self.questions:
                self.next_question()
            else:
                self._show_welcome_hub()
            self._refresh_sidebar()

        show_frequency_stats_dialog(
            self,
            self.questions,
            self.records,
            self.question_map,
            manual_edits=self.manual_edits,
            bank_name=self.source_name,
            on_jump=self.jump_to_question,
            on_edit=_on_edit_from_stats,
            on_delete=_on_delete_from_stats,
        )

    # ── 主题、设置与自动更新 ────────────────────────────────────────────────

    def open_settings(self, *, initial_tab: int = 0):
        show_settings_dialog(
            self,
            initial_tab=initial_tab,
            on_appearance_changed=self._rebuild_for_theme,
            on_check_updates=self.check_for_updates_manual,
        )

    def switch_theme(self):
        app = QApplication.instance()
        if app is None:
            return
        name = "light" if theme.active_name() == "dark" else "dark"
        theme.apply(app, name, font_scale=theme.get_font_scale())
        update_app_state(theme=name)
        self._rebuild_for_theme()

    def _rebuild_for_theme(self):
        """主题或字号缩放变更后重建界面，完整保留当前工作区、作答状态与滚动位置（防闪烁卡顿）。"""
        scroll_pos = (
            self.scroll_area.verticalScrollBar().value()
            if hasattr(self, "scroll_area") and self.scroll_area is not None
            else 0
        )
        snapshot = self._view_snapshot()
        self.setUpdatesEnabled(False)
        try:
            if self.option_group is not None:
                self.option_group.setParent(None)
                self.option_group = None
            self._build_ui()
            self._update_window_title()
            self._refresh_sidebar()
            self._restore_view(snapshot)
            if scroll_pos > 0 and hasattr(self, "scroll_area") and self.scroll_area is not None:
                self.scroll_area.verticalScrollBar().setValue(scroll_pos)
        finally:
            self.setUpdatesEnabled(True)

    def adjust_font_scale(self, delta: float | None = None, *, reset: bool = False):
        """快捷调整全局字号缩放（支持 Ctrl++ / Ctrl+- / Ctrl+0）。"""
        app = QApplication.instance()
        current = theme.get_font_scale()
        target = theme.FONT_SCALE_DEFAULT if reset else theme.clamp_font_scale(current + (delta or 0.0))
        if abs(target - current) < 1e-6:
            return
        theme.apply(app, theme.active_name(), font_scale=target)
        update_app_state(font_scale=target)
        self._rebuild_for_theme()

    def _view_snapshot(self) -> dict:
        return {
            "has_questions": bool(self.questions),
            "current_q": self.current_q,
            "selected": self._selected_options(),
            "graded": self._graded,
            "subj": self._subj_state,
            "submitted": self.submitted,
            "revealed": self.answer_revealed,
        }

    def _restore_view(self, snapshot: dict):
        if not snapshot.get("has_questions"):
            self._show_welcome_hub()
            return

        self._enter_practice_mode(auto_pick=False)
        q = snapshot.get("current_q")
        if q is None:
            if not self.session.filtered_questions():
                self.question_card.setVisible(False)
                self.empty_filter_box.setVisible(True)
                self.submit_btn.setEnabled(False)
            return

        self.current_q = q
        self.submitted = False
        self.answer_revealed = False
        self.empty_filter_box.setVisible(False)
        self.question_card.setVisible(True)
        self._display_question()

        for key, widget in self.option_widgets.items():
            widget.setChecked(key in snapshot.get("selected", set()))

        self._graded = snapshot.get("graded")
        self._subj_state = snapshot.get("subj")
        if self._graded:
            self.submitted = True
            self.submit_btn.setEnabled(False)
            g = self._graded
            self._mark_objective_result(g["correct"], g["selected"], g["correct_flag"])
            self._show_explanation(str(q.get("explanation", "") or ""))
        elif self._subj_state:
            self.answer_revealed = True
            self.submitted = self._subj_state[0] == "graded"
            self._render_subjective_result(self._subj_state)

    def _refresh_update_badge(self):
        if self._pending_update_info is not None:
            self.update_btn.setText(f"✨ 新版 {self._pending_update_info.tag_name}")
            self.update_btn.setStyleSheet(self._cs["pill_active"])
        else:
            self.update_btn.setText("🔄 检查更新")
            self.update_btn.setStyleSheet(self._cs["btn_header"])

    def start_silent_update_check(self):
        """启动时后台静默检查更新（遵循 auto_check_updates 与 skipped_version）。"""
        upd_cfg = get_update_settings_from_state()
        if not upd_cfg["auto_check_updates"]:
            return
        if self._update_check_thread is not None and self._update_check_thread.isRunning():
            return

        thread = UpdateCheckThread(
            current_version=APP_VERSION,
            mirror_prefix=upd_cfg["update_mirror"],
            skipped_version=upd_cfg["skipped_version"],
            ignore_skipped=False,
            parent=self,
        )

        def _on_found(info):
            self._pending_update_info = info
            self._refresh_update_badge()

        def _cleanup():
            if self._update_check_thread is thread:
                self._update_check_thread = None
            thread.deleteLater()

        thread.update_found.connect(_on_found)
        thread.finished.connect(_cleanup)
        self._update_check_thread = thread
        thread.start()

    def _on_update_button_clicked(self):
        if self._pending_update_info is not None:
            upd_cfg = get_update_settings_from_state()
            show_update_dialog(self, self._pending_update_info, mirror_prefix=upd_cfg["update_mirror"])
            return
        self.check_for_updates_manual()

    def check_for_updates_manual(self):
        if self._update_check_thread is not None and self._update_check_thread.isRunning():
            return
        upd_cfg = get_update_settings_from_state()
        self.update_btn.setEnabled(False)
        self.update_btn.setText("检查中...")

        thread = UpdateCheckThread(
            current_version=APP_VERSION,
            mirror_prefix=upd_cfg["update_mirror"],
            ignore_skipped=True,
            parent=self,
        )

        def _finish_ui():
            self.update_btn.setEnabled(True)
            self._refresh_update_badge()
            if self._update_check_thread is thread:
                self._update_check_thread = None
            thread.deleteLater()

        def _on_found(info):
            self._pending_update_info = info
            _finish_ui()
            show_update_dialog(self, info, mirror_prefix=upd_cfg["update_mirror"])

        def _on_latest():
            self._pending_update_info = None
            _finish_ui()
            QMessageBox.information(self, "已是最新版本", f"当前已是最新版本 {APP_NAME} v{APP_VERSION}。")

        def _on_fail(err: str):
            _finish_ui()
            QMessageBox.warning(
                self,
                "检查更新失败",
                f"暂时无法连接更新服务器：\n{err}\n\n可在「设置 → 自动更新」中配置 GitHub 镜像加速前缀。",
            )

        thread.update_found.connect(_on_found)
        thread.up_to_date.connect(_on_latest)
        thread.check_failed.connect(_on_fail)
        self._update_check_thread = thread
        thread.start()

    # ── 键盘交互（支持 A–Z、T/F、Enter、E，且不劫持 Ctrl/Alt/Meta 快捷键） ───

    def _select_objective_by_keyboard(self, token: str) -> bool:
        if not self.current_q or self.submitted:
            return False
        if self.current_q.get("type") not in ("single", "multi", "judge"):
            return False

        valid_keys = sorted((self.current_q.get("options") or {}).keys())
        letters = [ch for ch in token if ch in valid_keys]
        if not letters:
            return False

        if self.current_q.get("type") in ("single", "judge"):
            target = {letters[-1]}
        else:
            target = set(letters)

        for key, widget in self.option_widgets.items():
            widget.setChecked(key in target)
        return True

    def _submit_subjective_by_keyboard(self, token: str) -> bool:
        if not self.current_q or self.submitted:
            return False
        if self.current_q.get("type") not in ("blank", "short") or not self.answer_revealed:
            return False

        true_tokens = {"T", "TRUE", "Y", "YES", "对", "正确"}
        false_tokens = {"F", "FALSE", "N", "NO", "错", "错误"}
        if token in true_tokens:
            self._submit_subjective_result(True)
            return True
        if token in false_tokens:
            self._submit_subjective_result(False)
            return True
        return False

    def _process_keyboard_enter(self):
        if not self.questions:
            return
        if self.current_q is None:
            self.next_question()
            return

        token = normalize_keyboard_text(self.keyboard_entry.text())
        self.keyboard_entry.clear()

        if token:
            q_type = self.current_q.get("type")
            if q_type in ("single", "multi", "judge"):
                if not self._select_objective_by_keyboard(token):
                    self._set_result_banner("未识别到有效选项，请输入题目存在的选项字母。", kind="warn")
                    return
                self.submit_answer()
                return
            if q_type in ("blank", "short"):
                if self._submit_subjective_by_keyboard(token):
                    return
                self._set_result_banner("主观题请在显示答案后输入 t / f 自评。", kind="warn")
                return

        if not self.submitted:
            self.submit_answer()
        else:
            self.next_question()

    def keyPressEvent(self, event):
        mods = event.modifiers()
        has_cmd_mod = bool(
            mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.MetaModifier)
        )

        # Ctrl+E 始终打开编辑当前题；Ctrl++ / Ctrl+- / Ctrl+0 快捷缩放字号
        if mods & Qt.KeyboardModifier.ControlModifier:
            if event.key() == Qt.Key.Key_E:
                if self.current_q is not None:
                    self.edit_current_question()
                    return
            elif event.key() in (Qt.Key.Key_Plus, Qt.Key.Key_Equal):
                self.adjust_font_scale(+0.05)
                return
            elif event.key() == Qt.Key.Key_Minus:
                self.adjust_font_scale(-0.05)
                return
            elif event.key() == Qt.Key.Key_0:
                self.adjust_font_scale(reset=True)
                return

        if has_cmd_mod:
            super().keyPressEvent(event)
            return

        focused = QApplication.focusWidget()
        if isinstance(focused, QLineEdit):
            super().keyPressEvent(event)
            return

        key = event.key()
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self._process_keyboard_enter()
            return

        if self.current_q is not None and Qt.Key.Key_A <= key <= Qt.Key.Key_Z:
            ch = chr(ord("A") + (key - Qt.Key.Key_A))
            q_type = self.current_q.get("type")

            # 客观题未提交时：若字母为当前题合法选项，优先选择/切换该选项（避免 E 与 5 选项题冲突）
            if q_type in ("single", "multi", "judge") and not self.submitted and ch in self.option_widgets:
                widget = self.option_widgets[ch]
                if q_type in ("single", "judge"):
                    widget.setChecked(True)
                else:
                    widget.setChecked(not widget.isChecked())
                return

            # 主观题显示答案后未提交：T / F 自评
            if q_type in ("blank", "short") and self.answer_revealed and not self.submitted:
                if ch == "T":
                    self._submit_subjective_result(True)
                    return
                if ch == "F":
                    self._submit_subjective_result(False)
                    return

            # 其余情况下按 E 编辑当前题
            if ch == "E":
                self.edit_current_question()
                return

        super().keyPressEvent(event)

    def _clear_options(self):
        while self.options_layout.count():
            item = self.options_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
        self.option_widgets = {}
        self.option_cards = {}
        self.option_group = None
        self.subjective_buttons = []

    def closeEvent(self, event):
        if self._update_check_thread is not None and self._update_check_thread.isRunning():
            self._update_check_thread.quit()
            self._update_check_thread.wait(1500)
        super().closeEvent(event)


__all__ = [
    "BankSidebarItem",
    "OptionCard",
    "QuizWindow",
    "normalize_keyboard_text",
]
