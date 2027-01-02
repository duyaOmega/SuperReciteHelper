#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""应用设置弹窗：外观与阅读、自动更新配置、轻量 LLM 辅助修复配置。"""

import os

from PyQt6.QtCore import Qt, QThread, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSlider,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.core.llm_parser import (
    DEFAULT_BASE_URL,
    DEFAULT_MODEL,
    DEFAULT_TIMEOUT,
    LLMConfig,
    OpenAICompatibleLLMClient,
)
from src.core.question_bank import load_app_state, update_app_state
from src.core.updater import is_frozen_executable
from src.ui import theme
from src.version import APP_NAME, APP_VERSION, RELEASES_URL


def get_llm_config_from_state(state: dict | None = None) -> LLMConfig:
    """从持久化应用状态构建 LLMConfig（API Key 留空自动回退环境变量 DEEPSEEK_API_KEY）。"""
    st = state if isinstance(state, dict) else load_app_state()
    base_url = str(st.get("llm_base_url") or DEFAULT_BASE_URL).strip() or DEFAULT_BASE_URL
    model = str(st.get("llm_model") or DEFAULT_MODEL).strip() or DEFAULT_MODEL
    api_key = str(st.get("llm_api_key") or "").strip()
    try:
        timeout = float(st.get("llm_timeout") or DEFAULT_TIMEOUT)
    except (TypeError, ValueError):
        timeout = DEFAULT_TIMEOUT
    return LLMConfig(
        api_key=api_key,
        base_url=base_url,
        model=model,
        timeout=timeout,
    )


def has_llm_configured(state: dict | None = None) -> bool:
    """判断当前是否具备可用的 LLM 配置（已设密钥、环境变量或本地端点）。"""
    try:
        cfg = get_llm_config_from_state(state)
    except ValueError:
        return False
    return bool(cfg.api_key or cfg.is_local_endpoint)


def get_update_settings_from_state(state: dict | None = None) -> dict:
    """从持久化应用状态读取自动更新相关配置。"""
    st = state if isinstance(state, dict) else load_app_state()
    auto_check = st.get("auto_check_updates", True)
    return {
        "auto_check_updates": bool(True if auto_check is None else auto_check),
        "update_mirror": str(st.get("update_mirror") or "").strip(),
        "skipped_version": str(st.get("skipped_version") or "").strip(),
    }


class LLMConnectionTestThread(QThread):
    """后台测试 OpenAI 兼容 LLM 连通性的工作线程。"""

    finished_result = pyqtSignal(bool, str)

    def __init__(self, config: LLMConfig, parent=None):
        super().__init__(parent)
        self._config = config

    def run(self):
        try:
            client = OpenAICompatibleLLMClient(self._config)
            ok, msg = client.test_connection()
            self.finished_result.emit(bool(ok), str(msg))
        except Exception as exc:
            self.finished_result.emit(False, f"连接失败：{exc}")


class SettingsDialog(QDialog):
    """现代分标签设置对话框（支持实时预览主题与字号缩放、更新设置、LLM 连接测试）。"""

    def __init__(
        self,
        parent=None,
        *,
        initial_tab: int = 0,
        on_appearance_changed=None,
        on_check_updates=None,
    ):
        super().__init__(parent)
        self._on_appearance_changed = on_appearance_changed
        self._on_check_updates = on_check_updates
        self._test_thread: LLMConnectionTestThread | None = None
        self._saved = False

        self._state = load_app_state()
        self._orig_theme_pref = str(self._state.get("theme") or "system")
        self._orig_active_theme = theme.active_name()
        self._orig_font_scale = theme.clamp_font_scale(
            self._state.get("font_scale", theme.get_font_scale())
        )
        self._skipped_version = str(self._state.get("skipped_version") or "").strip()

        self.setWindowTitle("设置")
        self.setModal(True)
        self.resize(620, 520)
        self.setMinimumSize(540, 460)

        self._build_ui()
        self._load_values()
        self._apply_dialog_styles()

        if 0 <= initial_tab < self.tabs.count():
            self.tabs.setCurrentIndex(initial_tab)

    def _build_ui(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # Header
        self.header_bar = QWidget()
        hl = QHBoxLayout(self.header_bar)
        hl.setContentsMargins(20, 14, 16, 14)
        self.title_lbl = QLabel("应用设置")
        hl.addWidget(self.title_lbl)
        hl.addStretch(1)
        self.ver_badge = QLabel(f"v{APP_VERSION}")
        hl.addWidget(self.ver_badge)
        outer.addWidget(self.header_bar)

        # Tabs
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(18, 14, 18, 12)
        bl.setSpacing(10)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_appearance_tab(), "外观与阅读")
        self.tabs.addTab(self._build_update_tab(), "自动更新")
        self.tabs.addTab(self._build_llm_tab(), "AI 辅助修复（可选）")
        bl.addWidget(self.tabs, 1)
        outer.addWidget(body, 1)

        # Footer
        self.footer_bar = QWidget()
        fl = QHBoxLayout(self.footer_bar)
        fl.setContentsMargins(20, 12, 20, 12)
        fl.setSpacing(10)
        fl.addStretch(1)
        self.cancel_btn = QPushButton("取消")
        self.cancel_btn.clicked.connect(self.reject)
        fl.addWidget(self.cancel_btn)

        self.save_btn = QPushButton("保存设置")
        self.save_btn.clicked.connect(self._on_save)
        fl.addWidget(self.save_btn)
        outer.addWidget(self.footer_bar)

    def _build_appearance_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 16, 14, 14)
        layout.setSpacing(16)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(14)

        self.theme_combo = QComboBox()
        self.theme_combo.addItem("跟随系统", "system")
        self.theme_combo.addItem("浅色模式", "light")
        self.theme_combo.addItem("深色模式", "dark")
        self.theme_combo.setMinimumWidth(180)
        self.theme_combo.currentIndexChanged.connect(self._on_live_appearance_change)
        form.addRow("界面主题：", self.theme_combo)

        scale_row = QWidget()
        sl = QHBoxLayout(scale_row)
        sl.setContentsMargins(0, 0, 0, 0)
        sl.setSpacing(10)

        self.scale_slider = QSlider(Qt.Orientation.Horizontal)
        self.scale_slider.setMinimum(int(round(theme.FONT_SCALE_MIN * 100)))
        self.scale_slider.setMaximum(int(round(theme.FONT_SCALE_MAX * 100)))
        self.scale_slider.setSingleStep(5)
        self.scale_slider.setPageStep(5)
        self.scale_slider.setTickInterval(10)
        self.scale_slider.setTickPosition(QSlider.TickPosition.TicksBelow)
        self.scale_slider.valueChanged.connect(self._on_scale_slider_changed)
        self.scale_slider.sliderReleased.connect(self._on_live_appearance_change)
        sl.addWidget(self.scale_slider, 1)

        self.scale_value_lbl = QLabel("100%")
        self.scale_value_lbl.setMinimumWidth(theme.scale_px(56))
        self.scale_value_lbl.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        sl.addWidget(self.scale_value_lbl)

        self.reset_scale_btn = QPushButton("默认")
        self.reset_scale_btn.clicked.connect(
            lambda: self.scale_slider.setValue(int(round(theme.FONT_SCALE_DEFAULT * 100)))
        )
        sl.addWidget(self.reset_scale_btn)

        form.addRow("字号缩放：", scale_row)
        layout.addLayout(form)

        # Live preview card
        self.preview_card = QFrame()
        pl = QVBoxLayout(self.preview_card)
        pl.setContentsMargins(16, 14, 16, 14)
        pl.setSpacing(6)
        self.preview_title = QLabel("实时阅读预览")
        self.preview_body = QLabel(
            "第 1 题：以下关于 SuperReciteHelper v6 的说法中，正确的是哪一项？\n"
            "A. 支持多题库工作区与智能加权防连抽冷却"
        )
        self.preview_body.setWordWrap(True)
        pl.addWidget(self.preview_title)
        pl.addWidget(self.preview_body)
        layout.addWidget(self.preview_card)

        self.appearance_hint = QLabel("调整主题或字号缩放会立即预览生效；点击「取消」可恢复原状。")
        self.appearance_hint.setWordWrap(True)
        layout.addWidget(self.appearance_hint)
        layout.addStretch(1)
        return page

    def _build_update_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 16, 14, 14)
        layout.setSpacing(14)

        # Version info card
        self.ver_card = QFrame()
        vl = QHBoxLayout(self.ver_card)
        vl.setContentsMargins(16, 12, 16, 12)
        vl.setSpacing(12)

        info_col = QVBoxLayout()
        info_col.setSpacing(3)
        mode_text = "独立打包版 (.exe)" if is_frozen_executable() else "Python 源码运行模式"
        self.app_ver_title = QLabel(f"{APP_NAME} v{APP_VERSION}")
        self.app_ver_sub = QLabel(f"当前运行模式：{mode_text}")
        info_col.addWidget(self.app_ver_title)
        info_col.addWidget(self.app_ver_sub)
        vl.addLayout(info_col, 1)

        self.releases_link_btn = QPushButton("打开发布页")
        self.releases_link_btn.clicked.connect(
            lambda: QDesktopServices.openUrl(QUrl(RELEASES_URL))
        )
        vl.addWidget(self.releases_link_btn)

        self.check_now_btn = QPushButton("立即检查更新")
        self.check_now_btn.clicked.connect(self._handle_check_now)
        vl.addWidget(self.check_now_btn)
        layout.addWidget(self.ver_card)

        # Update options
        self.auto_update_check = QCheckBox("启动时自动检查 GitHub Releases 新版本")
        layout.addWidget(self.auto_update_check)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        form.setHorizontalSpacing(12)
        form.setVerticalSpacing(12)

        self.mirror_edit = QLineEdit()
        self.mirror_edit.setPlaceholderText("例如 https://ghproxy.net/，留空直连 GitHub")
        form.addRow("GitHub 镜像前缀：", self.mirror_edit)

        skip_row = QWidget()
        skl = QHBoxLayout(skip_row)
        skl.setContentsMargins(0, 0, 0, 0)
        skl.setSpacing(8)
        self.skipped_lbl = QLabel("无")
        skl.addWidget(self.skipped_lbl, 1)
        self.clear_skip_btn = QPushButton("清除已跳过版本")
        self.clear_skip_btn.clicked.connect(self._clear_skipped_version)
        skl.addWidget(self.clear_skip_btn)
        form.addRow("已跳过版本：", skip_row)

        layout.addLayout(form)

        self.update_hint = QLabel(
            "镜像前缀仅用于加速 GitHub 资产与更新清单下载；若国内直连较慢可配置常用镜像代理。"
        )
        self.update_hint.setWordWrap(True)
        layout.addWidget(self.update_hint)
        layout.addStretch(1)
        return page

    def _build_llm_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 14, 14, 12)
        layout.setSpacing(12)

        self.llm_banner = QFrame()
        bl = QVBoxLayout(self.llm_banner)
        bl.setContentsMargins(12, 10, 12, 10)
        self.llm_banner_lbl = QLabel(
            "纯本地解析无需配置此项。仅当导入复杂/缺漏题库需要使用「一键 LLM 修复异常题」时，\n"
            "可填写任意 OpenAI 兼容接口（DeepSeek / OpenAI / Gemini 兼容端点 / 本地 Ollama）。"
        )
        self.llm_banner_lbl.setWordWrap(True)
        bl.addWidget(self.llm_banner_lbl)
        layout.addWidget(self.llm_banner)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        form.setHorizontalSpacing(12)
        form.setVerticalSpacing(10)

        self.base_url_edit = QLineEdit()
        self.base_url_edit.setPlaceholderText(DEFAULT_BASE_URL)
        form.addRow("Base URL：", self.base_url_edit)

        self.model_edit = QLineEdit()
        self.model_edit.setPlaceholderText(DEFAULT_MODEL)
        form.addRow("Model：", self.model_edit)

        key_row = QWidget()
        kl = QHBoxLayout(key_row)
        kl.setContentsMargins(0, 0, 0, 0)
        kl.setSpacing(6)
        self.api_key_edit = QLineEdit()
        self.api_key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.api_key_edit.setPlaceholderText("留空则自动读取环境变量 DEEPSEEK_API_KEY")
        kl.addWidget(self.api_key_edit, 1)

        self.toggle_key_btn = QPushButton("显示")
        self.toggle_key_btn.setCheckable(True)
        self.toggle_key_btn.setFixedWidth(theme.scale_px(64))
        self.toggle_key_btn.toggled.connect(self._toggle_api_key_visibility)
        kl.addWidget(self.toggle_key_btn)
        form.addRow("API Key：", key_row)

        self.timeout_spin = QSpinBox()
        self.timeout_spin.setRange(10, 300)
        self.timeout_spin.setSuffix(" 秒")
        self.timeout_spin.setFixedWidth(theme.scale_px(124))
        form.addRow("超时时间：", self.timeout_spin)

        layout.addLayout(form)

        env_present = bool(os.getenv("DEEPSEEK_API_KEY", "").strip())
        self.env_hint = QLabel(
            "已检测到环境变量 DEEPSEEK_API_KEY（API Key 留空时将自动使用）。"
            if env_present
            else "未检测到环境变量 DEEPSEEK_API_KEY；若使用本地 Ollama 可将 API Key 留空。"
        )
        self.env_hint.setWordWrap(True)
        layout.addWidget(self.env_hint)

        test_row = QHBoxLayout()
        test_row.setSpacing(10)
        self.test_conn_btn = QPushButton("测试连接")
        self.test_conn_btn.clicked.connect(self._test_llm_connection)
        test_row.addWidget(self.test_conn_btn)

        self.test_status_lbl = QLabel("")
        self.test_status_lbl.setWordWrap(True)
        test_row.addWidget(self.test_status_lbl, 1)
        layout.addLayout(test_row)
        layout.addStretch(1)
        return page

    def _load_values(self):
        # Appearance
        idx = self.theme_combo.findData(self._orig_theme_pref)
        if idx < 0:
            idx = 0
        self.theme_combo.blockSignals(True)
        self.theme_combo.setCurrentIndex(idx)
        self.theme_combo.blockSignals(False)

        scale_pct = int(round(self._orig_font_scale * 100))
        self.scale_slider.blockSignals(True)
        self.scale_slider.setValue(scale_pct)
        self.scale_slider.blockSignals(False)
        self.scale_value_lbl.setText(f"{scale_pct}%")

        # Updates
        upd = get_update_settings_from_state(self._state)
        self.auto_update_check.setChecked(upd["auto_check_updates"])
        self.mirror_edit.setText(upd["update_mirror"])
        self._skipped_version = upd["skipped_version"]
        self._refresh_skipped_label()

        # LLM
        self.base_url_edit.setText(str(self._state.get("llm_base_url") or DEFAULT_BASE_URL))
        self.model_edit.setText(str(self._state.get("llm_model") or DEFAULT_MODEL))
        self.api_key_edit.setText(str(self._state.get("llm_api_key") or ""))
        try:
            timeout_val = int(round(float(self._state.get("llm_timeout") or DEFAULT_TIMEOUT)))
        except (TypeError, ValueError):
            timeout_val = int(DEFAULT_TIMEOUT)
        self.timeout_spin.setValue(max(10, min(300, timeout_val)))

    def _refresh_skipped_label(self):
        if self._skipped_version:
            self.skipped_lbl.setText(f"v{self._skipped_version.lstrip('vV')}")
            self.clear_skip_btn.setEnabled(True)
        else:
            self.skipped_lbl.setText("无")
            self.clear_skip_btn.setEnabled(False)

    def _clear_skipped_version(self):
        self._skipped_version = ""
        self._refresh_skipped_label()

    def _toggle_api_key_visibility(self, checked: bool):
        self.api_key_edit.setEchoMode(
            QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
        )
        self.toggle_key_btn.setText("隐藏" if checked else "显示")

    def _selected_font_scale(self) -> float:
        return theme.clamp_font_scale(self.scale_slider.value() / 100.0)

    def _resolved_theme_name(self, pref: str) -> str:
        app = QApplication.instance()
        if pref in theme.THEMES:
            return pref
        return theme.initial(app, None)

    def _update_preview_card_scale(self, scale: float):
        """拖动滑块期间仅轻量更新预览卡片与百分比，避免逐像素重建主窗口导致卡顿。"""
        tk = theme.tokens()
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"], scale)
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"], scale)
        self.scale_value_lbl.setText(f"{int(round(scale * 100))}%")
        self.scale_value_lbl.setMinimumWidth(theme.scale_px(56, scale))
        self.preview_title.setStyleSheet(
            f"font-size: {fs_sm}px; font-weight: 600; color: {tk['primary']}; border: none; background: transparent;"
        )
        self.preview_body.setStyleSheet(
            f"font-size: {fs_base}px; color: {tk['text']}; border: none; background: transparent;"
        )

    def _on_scale_slider_changed(self, *_):
        scale = self._selected_font_scale()
        self._update_preview_card_scale(scale)
        # 鼠标拖动中仅更新本地预览卡片，松手（sliderReleased）后一次性应用到全局与主窗口；
        # 点击滑轨 / 键盘步进 / 点击「默认」或脚本调用 setValue() 时立即可见。
        if self.scale_slider.isSliderDown():
            return
        self._on_live_appearance_change()

    def _on_live_appearance_change(self, *_):
        scale = self._selected_font_scale()
        self.scale_value_lbl.setText(f"{int(round(scale * 100))}%")
        pref = str(self.theme_combo.currentData() or "system")
        resolved = self._resolved_theme_name(pref)
        if resolved == theme.active_name() and abs(scale - theme.get_font_scale()) < 1e-6:
            return
        app = QApplication.instance()
        theme.apply(app, resolved, font_scale=scale)
        self._apply_dialog_styles()
        if callable(self._on_appearance_changed):
            self._on_appearance_changed()

    def _apply_dialog_styles(self):
        self.setUpdatesEnabled(False)
        try:
            self._apply_dialog_styles_inner()
        finally:
            self.setUpdatesEnabled(True)

    def _apply_dialog_styles_inner(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])
        self.scale_value_lbl.setMinimumWidth(theme.scale_px(56))
        self.toggle_key_btn.setFixedWidth(theme.scale_px(64))
        self.timeout_spin.setFixedWidth(theme.scale_px(124))

        self.setStyleSheet(
            f"QDialog {{ background: {tk['surface']}; color: {tk['text']}; }}"
            f"QTabWidget::pane {{ border: 1px solid {tk['border']}; border-radius: 8px; background: {tk['surface']}; }}"
            f"QTabBar::tab {{ background: {tk['surface_alt']}; color: {tk['muted']}; border: 1px solid {tk['border']};"
            f" border-bottom: none; border-top-left-radius: 8px; border-top-right-radius: 8px;"
            f" padding: 7px 16px; margin-right: 4px; font-size: {fs_md}px; font-weight: 500; }}"
            f"QTabBar::tab:selected {{ background: {tk['surface']}; color: {tk['primary']}; font-weight: 600; }}"
            f"QLabel {{ color: {tk['text']}; font-size: {fs_md}px; }}"
            f"QCheckBox {{ color: {tk['text']}; font-size: {fs_md}px; spacing: 8px; }}"
            f"QSpinBox {{ border: 1px solid {tk['input_border']}; border-radius: 8px; padding: 6px 10px;"
            f" font-size: {fs_md}px; color: {tk['text']}; background: {tk['surface']}; }}"
        )

        self.header_bar.setStyleSheet(
            f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};"
        )
        self.title_lbl.setStyleSheet(
            f"font-size: {fs_lg}px; font-weight: 700; color: {tk['text']};"
        )
        self.ver_badge.setStyleSheet(cs["badge"])
        self.footer_bar.setStyleSheet(
            f"background: {tk['surface']}; border-top: 1px solid {tk['border']};"
        )

        self.theme_combo.setStyleSheet(cs["combo"])
        self.preview_card.setStyleSheet(cs["card"])
        self.preview_title.setStyleSheet(
            f"font-size: {fs_sm}px; font-weight: 600; color: {tk['primary']}; border: none; background: transparent;"
        )
        self.preview_body.setStyleSheet(
            f"font-size: {fs_base}px; color: {tk['text']}; border: none; background: transparent;"
        )
        self.appearance_hint.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")

        self.ver_card.setStyleSheet(cs["card"])
        self.app_ver_title.setStyleSheet(
            f"font-size: {fs_base}px; font-weight: 700; color: {tk['text']}; border: none; background: transparent;"
        )
        self.app_ver_sub.setStyleSheet(
            f"font-size: {fs_sm}px; color: {tk['muted']}; border: none; background: transparent;"
        )
        self.update_hint.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")

        self.llm_banner.setStyleSheet(
            f"QFrame {{ background: {tk['accent_bg']}; border: 1px solid {tk['add_border']}; border-radius: 8px; }}"
            f"QLabel {{ color: {tk['text_secondary']}; font-size: {fs_sm}px; background: transparent; border: none; }}"
        )
        self.env_hint.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")

        for edit in (self.mirror_edit, self.base_url_edit, self.model_edit, self.api_key_edit):
            edit.setStyleSheet(cs["input"])

        for btn in (
            self.cancel_btn,
            self.reset_scale_btn,
            self.releases_link_btn,
            self.check_now_btn,
            self.clear_skip_btn,
            self.toggle_key_btn,
            self.test_conn_btn,
        ):
            btn.setStyleSheet(cs["btn_ghost"])

        self.save_btn.setStyleSheet(cs["btn_primary"])

    def _current_llm_config(self) -> LLMConfig:
        return LLMConfig(
            api_key=self.api_key_edit.text().strip(),
            base_url=self.base_url_edit.text().strip() or DEFAULT_BASE_URL,
            model=self.model_edit.text().strip() or DEFAULT_MODEL,
            timeout=float(self.timeout_spin.value()),
        )

    def _test_llm_connection(self):
        if self._test_thread is not None and self._test_thread.isRunning():
            return
        tk = theme.tokens()
        try:
            cfg = self._current_llm_config()
        except ValueError as exc:
            fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
            self.test_status_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['err_text']}; font-weight: 600;")
            self.test_status_lbl.setText(f"✗ {exc}")
            return
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        self.test_conn_btn.setEnabled(False)
        self.test_conn_btn.setText("测试中...")
        self.test_status_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")
        self.test_status_lbl.setText(f"正在连接 {cfg.model}...")

        self._test_thread = LLMConnectionTestThread(cfg, self)
        self._test_thread.finished_result.connect(self._on_llm_test_finished)
        self._test_thread.finished.connect(self._on_llm_thread_cleanup)
        self._test_thread.start()

    def _on_llm_test_finished(self, ok: bool, message: str):
        tk = theme.tokens()
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        self.test_conn_btn.setEnabled(True)
        self.test_conn_btn.setText("测试连接")
        color = tk["ok_text"] if ok else tk["err_text"]
        prefix = "✓ " if ok else "✗ "
        self.test_status_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {color}; font-weight: 600;")
        self.test_status_lbl.setText(f"{prefix}{message}")

    def _on_llm_thread_cleanup(self):
        if self._test_thread is not None:
            self._test_thread.deleteLater()
            self._test_thread = None

    def _handle_check_now(self):
        # 先把当前输入的镜像设置临时写回，便于检查更新时立即使用
        mirror = self.mirror_edit.text().strip()
        update_app_state(update_mirror=mirror, skipped_version=self._skipped_version)
        if callable(self._on_check_updates):
            self._on_check_updates()
            return
        # 若独立调用未传回调，直接通过 UpdateCheckThread 发起检查
        from .ui_update_dialog import UpdateCheckThread, show_update_dialog

        self.check_now_btn.setEnabled(False)
        self.check_now_btn.setText("检查中...")
        checker = UpdateCheckThread(
            current_version=APP_VERSION,
            mirror_prefix=mirror,
            ignore_skipped=True,
            parent=self,
        )

        def _done_reset():
            self.check_now_btn.setEnabled(True)
            self.check_now_btn.setText("立即检查更新")
            checker.deleteLater()

        def _on_found(info):
            _done_reset()
            show_update_dialog(self, info, mirror_prefix=mirror)

        def _on_latest():
            _done_reset()
            QMessageBox.information(self, "已是最新版本", f"当前已是最新版本 v{APP_VERSION}。")

        def _on_fail(err):
            _done_reset()
            QMessageBox.warning(self, "检查更新失败", f"暂时无法检查更新：\n{err}")

        checker.update_found.connect(_on_found)
        checker.up_to_date.connect(_on_latest)
        checker.check_failed.connect(_on_fail)
        self._inline_update_checker = checker
        checker.start()

    def _on_save(self):
        try:
            self._current_llm_config()
        except ValueError as exc:
            self.tabs.setCurrentIndex(2)
            QMessageBox.warning(self, "LLM 配置无效", f"请检查 Base URL 设置：\n{exc}")
            return

        pref = str(self.theme_combo.currentData() or "system")
        scale = self._selected_font_scale()
        resolved = self._resolved_theme_name(pref)

        update_app_state(
            theme=pref,
            font_scale=scale,
            auto_check_updates=bool(self.auto_update_check.isChecked()),
            update_mirror=self.mirror_edit.text().strip(),
            skipped_version=self._skipped_version,
            llm_base_url=self.base_url_edit.text().strip() or DEFAULT_BASE_URL,
            llm_model=self.model_edit.text().strip() or DEFAULT_MODEL,
            llm_api_key=self.api_key_edit.text().strip(),
            llm_timeout=int(self.timeout_spin.value()),
        )

        app = QApplication.instance()
        theme.apply(app, resolved, font_scale=scale)
        if callable(self._on_appearance_changed):
            self._on_appearance_changed()

        self._saved = True
        self._stop_threads()
        self.accept()

    def _stop_threads(self):
        for attr in ("_test_thread", "_inline_update_checker"):
            t = getattr(self, attr, None)
            if t is not None and t.isRunning():
                try:
                    t.finished_result.disconnect()
                except Exception:
                    pass
                t.quit()
                t.wait(1500)

    def reject(self):
        self._stop_threads()
        if not self._saved:
            app = QApplication.instance()
            theme.apply(app, self._orig_active_theme, font_scale=self._orig_font_scale)
            if callable(self._on_appearance_changed):
                self._on_appearance_changed()
        super().reject()

    def closeEvent(self, event):
        self._stop_threads()
        super().closeEvent(event)


def show_settings_dialog(
    parent=None,
    *,
    initial_tab: int = 0,
    on_appearance_changed=None,
    on_check_updates=None,
) -> bool:
    """打开设置弹窗，保存返回 True，取消返回 False。"""
    dlg = SettingsDialog(
        parent,
        initial_tab=initial_tab,
        on_appearance_changed=on_appearance_changed,
        on_check_updates=on_check_updates,
    )
    return dlg.exec() == QDialog.DialogCode.Accepted


__all__ = [
    "LLMConnectionTestThread",
    "SettingsDialog",
    "get_llm_config_from_state",
    "get_update_settings_from_state",
    "has_llm_configured",
    "show_settings_dialog",
]
