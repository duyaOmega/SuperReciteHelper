#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""桌面端自动更新后台工作线程与更新弹窗。"""

import threading
import time

from PyQt6.QtCore import Qt, QThread, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices
from PyQt6.QtWidgets import (
    QApplication,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from src.core.question_bank import update_app_state
from src.core.updater import (
    UpdateInfo,
    check_for_updates,
    download_update,
    is_frozen_executable,
    launch_windows_self_update,
)
from src.ui import theme
from src.version import APP_NAME, APP_VERSION, GITHUB_REPO_SLUG, RELEASES_URL


def format_bytes(num_bytes: int | float) -> str:
    """将字节数格式化为易读字符串。"""
    val = float(max(0, num_bytes or 0))
    for unit in ("B", "KB", "MB", "GB"):
        if val < 1024.0 or unit == "GB":
            return f"{val:.1f} {unit}" if unit != "B" else f"{int(val)} B"
        val /= 1024.0
    return f"{val:.1f} GB"


class UpdateCheckThread(QThread):
    """静默或手动检查 GitHub Releases 新版本的后台线程。"""

    update_found = pyqtSignal(object)  # UpdateInfo
    up_to_date = pyqtSignal()
    check_failed = pyqtSignal(str)

    def __init__(
        self,
        *,
        current_version: str = APP_VERSION,
        repo: str = GITHUB_REPO_SLUG,
        mirror_prefix: str = "",
        timeout: int = 12,
        skipped_version: str = "",
        ignore_skipped: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self._current_version = current_version
        self._repo = repo
        self._mirror_prefix = mirror_prefix
        self._timeout = timeout
        self._skipped_version = str(skipped_version or "").strip().lstrip("vV")
        self._ignore_skipped = bool(ignore_skipped)

    def run(self):
        try:
            info = check_for_updates(
                current_version=self._current_version,
                repo=self._repo,
                mirror_prefix=self._mirror_prefix,
                timeout=self._timeout,
            )
            if info is None:
                self.up_to_date.emit()
                return
            remote_clean = str(info.version or "").strip().lstrip("vV")
            if (
                not self._ignore_skipped
                and self._skipped_version
                and remote_clean == self._skipped_version
            ):
                self.up_to_date.emit()
                return
            self.update_found.emit(info)
        except Exception as exc:
            self.check_failed.emit(str(exc))


class UpdateDownloadThread(QThread):
    """流式下载更新安装包并校验 SHA-256 的后台线程。"""

    progress = pyqtSignal(int, int)  # downloaded_bytes, total_bytes
    finished_path = pyqtSignal(str)
    failed = pyqtSignal(str)
    cancelled = pyqtSignal()

    def __init__(
        self,
        update_info: UpdateInfo,
        *,
        dest_dir: str | None = None,
        mirror_prefix: str = "",
        timeout: int = 30,
        parent=None,
    ):
        super().__init__(parent)
        self._update_info = update_info
        self._dest_dir = dest_dir
        self._mirror_prefix = mirror_prefix
        self._timeout = timeout
        self._cancel_event = threading.Event()

    def cancel(self):
        self._cancel_event.set()

    def run(self):
        try:
            path = download_update(
                self._update_info,
                dest_dir=self._dest_dir,
                mirror_prefix=self._mirror_prefix,
                progress_cb=lambda done, total: self.progress.emit(int(done), int(total)),
                cancel_check=self._cancel_event.is_set,
                timeout=self._timeout,
            )
            self.finished_path.emit(path)
        except InterruptedError:
            self.cancelled.emit()
        except Exception as exc:
            self.failed.emit(str(exc))


class UpdateAvailableDialog(QDialog):
    """发现新版本弹窗：支持 Release Notes 展示、一键下载自更新（打包版）或源码提示。"""

    def __init__(
        self,
        update_info: UpdateInfo,
        parent=None,
        *,
        mirror_prefix: str = "",
        force_frozen: bool | None = None,
    ):
        super().__init__(parent)
        self.update_info = update_info
        self.mirror_prefix = str(mirror_prefix or "").strip()
        if force_frozen is not None:
            self._is_frozen = bool(force_frozen)
        else:
            self._is_frozen = bool(
                is_frozen_executable() or getattr(update_info, "is_frozen_exe", False)
            )
        self.skipped = False
        self.downloaded_path: str | None = None
        self._download_thread: UpdateDownloadThread | None = None
        self._download_started_at: float = 0.0

        self.setWindowTitle(f"发现新版本 {update_info.tag_name}")
        self.setModal(True)
        self.resize(580, 500)
        self.setMinimumSize(480, 420)

        self._build_ui()
        self._apply_styles()

    @property
    def can_self_update(self) -> bool:
        return bool(self._is_frozen and (self.update_info.download_url or "").strip())

    def _build_ui(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # Header
        self.header = QWidget()
        hl = QVBoxLayout(self.header)
        hl.setContentsMargins(20, 16, 20, 14)
        hl.setSpacing(6)

        top_row = QHBoxLayout()
        top_row.setSpacing(10)
        self.title_lbl = QLabel(f"发现新版本：{self.update_info.release_name or self.update_info.tag_name}")
        top_row.addWidget(self.title_lbl, 1)

        self.ver_pill = QLabel(f"v{APP_VERSION}  →  {self.update_info.tag_name}")
        top_row.addWidget(self.ver_pill)
        hl.addLayout(top_row)

        meta_parts = []
        if self.update_info.published_at:
            meta_parts.append(f"发布日期：{self.update_info.published_at[:10]}")
        if self.update_info.asset_name:
            meta_parts.append(f"安装包：{self.update_info.asset_name}")
        if self.update_info.asset_size:
            meta_parts.append(f"大小：{format_bytes(self.update_info.asset_size)}")
        if self.update_info.sha256:
            meta_parts.append(f"SHA-256：{self.update_info.sha256[:12]}…")
        self.meta_lbl = QLabel("  ·  ".join(meta_parts) if meta_parts else f"{APP_NAME} 官方发布")
        self.meta_lbl.setWordWrap(True)
        hl.addWidget(self.meta_lbl)
        outer.addWidget(self.header)

        # Body
        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(20, 14, 20, 14)
        bl.setSpacing(12)

        self.notes_heading = QLabel("更新说明（Release Notes）")
        bl.addWidget(self.notes_heading)

        self.notes_browser = QTextBrowser()
        self.notes_browser.setOpenExternalLinks(False)
        self.notes_browser.setOpenLinks(False)
        self.notes_browser.setReadOnly(True)
        self.notes_browser.anchorClicked.connect(self._on_notes_anchor_clicked)
        notes = (self.update_info.release_notes or "").strip() or "本次更新暂无详细说明，请查看 GitHub Releases 页面。"
        if hasattr(self.notes_browser, "setMarkdown"):
            self.notes_browser.setMarkdown(notes)
        else:
            self.notes_browser.setPlainText(notes)
        bl.addWidget(self.notes_browser, 1)

        # Source mode notice banner
        self.source_banner = QFrame()
        sbl = QHBoxLayout(self.source_banner)
        sbl.setContentsMargins(12, 10, 12, 10)
        if not self._is_frozen:
            banner_msg = "当前为源码运行模式，请前往 GitHub Releases 下载新版或执行 git pull 更新。"
        else:
            banner_msg = "未在当前 Release 中找到 Windows 可执行文件（.exe），请前往下载页手动获取。"
        self.source_banner_lbl = QLabel(banner_msg)
        self.source_banner_lbl.setWordWrap(True)
        sbl.addWidget(self.source_banner_lbl, 1)
        self.source_banner.setVisible(not self.can_self_update)
        bl.addWidget(self.source_banner)

        # Download progress section (shown during download)
        self.progress_frame = QFrame()
        pfl = QVBoxLayout(self.progress_frame)
        pfl.setContentsMargins(12, 10, 12, 10)
        pfl.setSpacing(6)

        prog_top = QHBoxLayout()
        self.download_status_lbl = QLabel("准备下载...")
        prog_top.addWidget(self.download_status_lbl, 1)
        self.cancel_dl_btn = QPushButton("取消下载")
        self.cancel_dl_btn.clicked.connect(self._cancel_download)
        prog_top.addWidget(self.cancel_dl_btn)
        pfl.addLayout(prog_top)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setFixedHeight(8)
        self.progress_bar.setTextVisible(False)
        pfl.addWidget(self.progress_bar)

        self.progress_frame.setVisible(False)
        bl.addWidget(self.progress_frame)

        outer.addWidget(body, 1)

        # Footer buttons
        self.footer = QWidget()
        fl = QHBoxLayout(self.footer)
        fl.setContentsMargins(20, 12, 20, 12)
        fl.setSpacing(8)

        self.skip_btn = QPushButton("跳过此版本")
        self.skip_btn.clicked.connect(self._on_skip_version)
        fl.addWidget(self.skip_btn)

        fl.addStretch(1)

        self.later_btn = QPushButton("稍后提醒")
        self.later_btn.clicked.connect(self.reject)
        fl.addWidget(self.later_btn)

        self.open_page_btn = QPushButton("打开下载页")
        self.open_page_btn.clicked.connect(self._open_release_page)
        fl.addWidget(self.open_page_btn)

        self.download_btn = QPushButton("立即下载并更新")
        self.download_btn.clicked.connect(self._start_download)
        self.download_btn.setVisible(self.can_self_update)
        fl.addWidget(self.download_btn)

        outer.addWidget(self.footer)

    def _apply_styles(self):
        tk = theme.tokens()
        cs = theme.build_component_styles(tk)
        fs_sm = theme.scale_px(theme.TYPOGRAPHY["size_sm"])
        fs_md = theme.scale_px(theme.TYPOGRAPHY["size_md"])
        fs_base = theme.scale_px(theme.TYPOGRAPHY["size_base"])
        fs_lg = theme.scale_px(theme.TYPOGRAPHY["size_lg"])

        self.setStyleSheet(cs["dialog"])
        self.header.setStyleSheet(
            f"background: {tk['surface']}; border-bottom: 1px solid {tk['border']};"
        )
        self.title_lbl.setStyleSheet(
            f"font-size: {fs_lg}px; font-weight: 700; color: {tk['text']};"
        )
        self.ver_pill.setStyleSheet(cs["badge_ok"])
        self.meta_lbl.setStyleSheet(f"font-size: {fs_sm}px; color: {tk['muted']};")

        self.notes_heading.setStyleSheet(
            f"font-size: {fs_md}px; font-weight: 600; color: {tk['text_secondary']};"
        )
        self.notes_browser.setStyleSheet(
            f"QTextBrowser {{ background: {tk['bg']}; color: {tk['text']}; border: 1px solid {tk['border']};"
            f" border-radius: 8px; padding: 10px 12px; font-size: {fs_base}px; }}"
        )
        self.source_banner.setStyleSheet(cs["banner_warn"])
        self.progress_frame.setStyleSheet(cs["card"])
        self.download_status_lbl.setStyleSheet(
            f"font-size: {fs_sm}px; color: {tk['text_secondary']}; border: none; background: transparent;"
        )
        self.progress_bar.setStyleSheet(cs["progress"])
        self.footer.setStyleSheet(
            f"background: {tk['surface']}; border-top: 1px solid {tk['border']};"
        )

        self.skip_btn.setStyleSheet(cs["btn_header"])
        self.later_btn.setStyleSheet(cs["btn_ghost"])
        self.cancel_dl_btn.setStyleSheet(cs["btn_danger"])

        if self.can_self_update:
            self.open_page_btn.setStyleSheet(cs["btn_ghost"])
            self.download_btn.setStyleSheet(cs["btn_primary"])
        else:
            self.open_page_btn.setStyleSheet(cs["btn_primary"])

    @staticmethod
    def _is_safe_http_url(url: QUrl) -> bool:
        return bool(
            url.isValid()
            and url.scheme().lower() in ("http", "https")
            and bool(url.host())
        )

    def _on_notes_anchor_clicked(self, url: QUrl):
        if self._is_safe_http_url(url):
            QDesktopServices.openUrl(url)

    def _open_release_page(self):
        candidate = QUrl((self.update_info.html_url or "").strip())
        target = candidate if self._is_safe_http_url(candidate) else QUrl(RELEASES_URL)
        if self._is_safe_http_url(target):
            QDesktopServices.openUrl(target)

    def _on_skip_version(self):
        update_app_state(skipped_version=str(self.update_info.version or "").strip())
        self.skipped = True
        self.accept()

    def _start_download(self):
        if self._download_thread is not None and self._download_thread.isRunning():
            return
        self._download_started_at = time.monotonic()
        self.progress_frame.setVisible(True)
        self.progress_bar.setRange(0, 0)  # indeterminate until first byte
        self.download_status_lbl.setText("正在连接下载服务器...")
        self.download_btn.setEnabled(False)
        self.skip_btn.setEnabled(False)
        self.later_btn.setEnabled(False)

        self._download_thread = UpdateDownloadThread(
            self.update_info,
            mirror_prefix=self.mirror_prefix,
            parent=self,
        )
        self._download_thread.progress.connect(self._on_download_progress)
        self._download_thread.finished_path.connect(self._on_download_finished)
        self._download_thread.failed.connect(self._on_download_failed)
        self._download_thread.cancelled.connect(self._on_download_cancelled)
        self._download_thread.start()

    def _cancel_download(self):
        if self._download_thread is not None and self._download_thread.isRunning():
            self.cancel_dl_btn.setEnabled(False)
            self.download_status_lbl.setText("正在取消下载...")
            self._download_thread.cancel()

    def _on_download_progress(self, downloaded: int, total: int):
        elapsed = max(0.05, time.monotonic() - self._download_started_at)
        speed = downloaded / elapsed
        speed_txt = f"{format_bytes(speed)}/s"
        if total > 0:
            pct = max(0, min(100, int(downloaded * 100 / total)))
            self.progress_bar.setRange(0, 100)
            self.progress_bar.setValue(pct)
            self.download_status_lbl.setText(
                f"正在下载：{format_bytes(downloaded)} / {format_bytes(total)} ({pct}%) · {speed_txt}"
            )
        else:
            self.progress_bar.setRange(0, 0)
            self.download_status_lbl.setText(f"正在下载：{format_bytes(downloaded)} · {speed_txt}")

    def _restore_buttons_after_download(self):
        self.download_btn.setEnabled(True)
        self.skip_btn.setEnabled(True)
        self.later_btn.setEnabled(True)
        self.cancel_dl_btn.setEnabled(True)

    def _on_download_cancelled(self):
        self._restore_buttons_after_download()
        self.progress_frame.setVisible(False)
        self._cleanup_download_thread()

    def _on_download_failed(self, err_msg: str):
        self._restore_buttons_after_download()
        self.progress_frame.setVisible(False)
        self._cleanup_download_thread()
        QMessageBox.warning(
            self,
            "下载或校验失败",
            f"更新下载失败：\n{err_msg}\n\n您可以尝试在设置中配置 GitHub 镜像前缀，或点击「打开下载页」手动下载。",
        )

    def _on_download_finished(self, file_path: str):
        self.downloaded_path = file_path
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(100)
        sha_note = "（SHA-256 校验通过）" if self.update_info.sha256 else ""
        self.download_status_lbl.setText(f"下载完成{sha_note}")
        self._cleanup_download_thread()

        reply = QMessageBox.question(
            self,
            "准备重启更新",
            f"新版本 {self.update_info.tag_name} 已下载完成{sha_note}。\n\n"
            "点击「是」将退出当前程序并自动替换重启；点击「否」可稍后手动安装。",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply != QMessageBox.StandardButton.Yes:
            self._restore_buttons_after_download()
            return

        try:
            launch_windows_self_update(file_path)
        except Exception as exc:
            self._restore_buttons_after_download()
            QMessageBox.warning(self, "启动自更新失败", f"无法启动自动更新脚本：\n{exc}")
            return

        self.accept()
        app = QApplication.instance()
        if app is not None:
            app.quit()

    def _cleanup_download_thread(self):
        if self._download_thread is not None:
            self._download_thread.deleteLater()
            self._download_thread = None

    def reject(self):
        if self._download_thread is not None and self._download_thread.isRunning():
            self._download_thread.cancel()
            self._download_thread.wait(2000)
        super().reject()

    def closeEvent(self, event):
        if self._download_thread is not None and self._download_thread.isRunning():
            self._download_thread.cancel()
            self._download_thread.wait(2000)
        super().closeEvent(event)


def show_update_dialog(
    parent,
    update_info: UpdateInfo,
    *,
    mirror_prefix: str = "",
    force_frozen: bool | None = None,
) -> int:
    """展示发现新版本弹窗。"""
    dlg = UpdateAvailableDialog(
        update_info,
        parent=parent,
        mirror_prefix=mirror_prefix,
        force_frozen=force_frozen,
    )
    return dlg.exec()


__all__ = [
    "UpdateAvailableDialog",
    "UpdateCheckThread",
    "UpdateDownloadThread",
    "format_bytes",
    "show_update_dialog",
]
