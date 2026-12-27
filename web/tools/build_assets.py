#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""构建并校验网页版静态资源（零 PyQt6 依赖，可供 GitHub Actions 与本地执行）。

用法（任意目录下均可执行）：
    python3 web/tools/build_assets.py          # 同步核心模块并生成 theme.css
    python3 web/tools/build_assets.py --check  # 校验 web/pycore 与 web/theme.css 是否与 src/ 一致

产出：
    web/theme.css        主题变量（由 src/ui/theme_tokens.py 的 render_css_variables 生成）
    web/pycore/*.py      src/core 运行时模块副本（parser / question / question_bank / session）
"""

from __future__ import annotations

import argparse
import difflib
import importlib.util
import os
import shutil
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
WEB_DIR = REPO_ROOT / "web"
SRC_CORE_DIR = REPO_ROOT / "src" / "core"
WEB_PYCORE_DIR = WEB_DIR / "pycore"
THEME_TOKENS_PATH = REPO_ROOT / "src" / "ui" / "theme_tokens.py"
THEME_CSS_PATH = WEB_DIR / "theme.css"

CORE_COPY_FILES = (
    "parser.py",
    "question.py",
    "question_bank.py",
    "session.py",
)


def _load_theme_tokens_module():
    """直接按文件路径加载 src/ui/theme_tokens.py，绝不触发 src/ui/__init__.py 或 PyQt6 导入。"""
    if not THEME_TOKENS_PATH.is_file():
        raise FileNotFoundError(f"找不到主题 token 模块：{THEME_TOKENS_PATH}")
    spec = importlib.util.spec_from_file_location("_srh_theme_tokens", str(THEME_TOKENS_PATH))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载模块规范：{THEME_TOKENS_PATH}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def render_expected_theme_css() -> str:
    """调用 theme_tokens.render_css_variables() 生成标准 theme.css 内容。"""
    mod = _load_theme_tokens_module()
    return mod.render_css_variables()


def build_theme_css() -> Path:
    """写入 web/theme.css 并返回路径。"""
    css = render_expected_theme_css()
    WEB_DIR.mkdir(parents=True, exist_ok=True)
    with open(THEME_CSS_PATH, "w", encoding="utf-8", newline="\n") as f:
        f.write(css)
    return THEME_CSS_PATH


def copy_core_modules() -> list[Path]:
    """将 src/core 中供 Pyodide 使用的纯标准库模块复制到 web/pycore/。"""
    WEB_PYCORE_DIR.mkdir(parents=True, exist_ok=True)
    out: list[Path] = []
    for name in CORE_COPY_FILES:
        src = SRC_CORE_DIR / name
        if not src.is_file():
            raise FileNotFoundError(f"缺少核心源文件：{src}")
        dst = WEB_PYCORE_DIR / name
        shutil.copyfile(src, dst)
        out.append(dst)
    return out


def _normalize_newlines(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _summarize_diff(expected: str, actual: str, rel_label: str, max_lines: int = 24) -> str:
    diff_lines = list(
        difflib.unified_diff(
            _normalize_newlines(actual).splitlines(),
            _normalize_newlines(expected).splitlines(),
            fromfile=f"a/{rel_label} (current)",
            tofile=f"b/{rel_label} (expected)",
            lineterm="",
            n=2,
        )
    )
    if len(diff_lines) > max_lines:
        extra = len(diff_lines) - max_lines
        diff_lines = diff_lines[:max_lines] + [f"... ({extra} more diff lines omitted)"]
    return "\n".join(diff_lines)


def check_sync() -> tuple[bool, list[str]]:
    """校验 web/theme.css 与 web/pycore/*.py 是否与 src/ 完全同步。"""
    drifts: list[str] = []

    expected_css = render_expected_theme_css()
    rel_css = os.path.relpath(THEME_CSS_PATH, REPO_ROOT)
    if not THEME_CSS_PATH.is_file():
        drifts.append(f"[MISSING] {rel_css}")
    else:
        actual_css = THEME_CSS_PATH.read_text(encoding="utf-8")
        if _normalize_newlines(actual_css) != _normalize_newlines(expected_css):
            drifts.append(f"[DRIFT]   {rel_css}\n{_summarize_diff(expected_css, actual_css, rel_css)}")

    for name in CORE_COPY_FILES:
        src = SRC_CORE_DIR / name
        dst = WEB_PYCORE_DIR / name
        rel_dst = os.path.relpath(dst, REPO_ROOT)
        if not src.is_file():
            drifts.append(f"[MISSING SRC] {os.path.relpath(src, REPO_ROOT)}")
            continue
        if not dst.is_file():
            drifts.append(f"[MISSING] {rel_dst}")
            continue
        src_text = src.read_text(encoding="utf-8")
        dst_text = dst.read_text(encoding="utf-8")
        if _normalize_newlines(src_text) != _normalize_newlines(dst_text):
            drifts.append(f"[DRIFT]   {rel_dst}\n{_summarize_diff(src_text, dst_text, rel_dst)}")

    return len(drifts) == 0, drifts


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="同步 src/core 到 web/pycore 并从 src/ui/theme_tokens.py 生成 web/theme.css。"
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="仅检查同步状态，不写入文件；若存在漂移则退出码为 1。",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)

    if args.check:
        ok, drifts = check_sync()
        if ok:
            print(
                f"[ok] web/theme.css 与 web/pycore ({len(CORE_COPY_FILES)} 个核心模块) 与 src/ 完全同步。"
            )
            return 0
        print("[fail] 检测到网页版静态资源与 src/ 不同步，请运行 `python3 web/tools/build_assets.py`：")
        for item in drifts:
            print(item)
        return 1

    css_path = build_theme_css()
    print(f"[theme] -> {os.path.relpath(css_path, REPO_ROOT)}")
    for p in copy_core_modules():
        print(f"[core]  -> {os.path.relpath(p, REPO_ROOT)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
