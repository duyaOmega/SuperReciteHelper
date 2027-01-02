#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for theme tokens, theme QSS helpers, version sync, and Windows packaging scripts."""

from __future__ import annotations

import ast
import hashlib
import importlib.util
import json
import re
import subprocess
import sys
import tomllib
from pathlib import Path

import pytest

from src import version as app_version
from src.core.updater import verify_sha256

REPO_ROOT = Path(__file__).resolve().parent.parent
THEME_TOKENS_PATH = REPO_ROOT / "src" / "ui" / "theme_tokens.py"
PYPROJECT_PATH = REPO_ROOT / "pyproject.toml"
BUILD_WINDOWS_SCRIPT = REPO_ROOT / "packaging" / "build_windows.py"
SPEC_PATH = REPO_ROOT / "packaging" / "SuperReciteHelper.spec"
ICON_PATH = REPO_ROOT / "assets" / "icon.ico"

LEGACY_THEME_KEYS = {
    "bg",
    "surface",
    "surface_alt",
    "surface_hover",
    "border",
    "input_border",
    "text",
    "text_secondary",
    "muted",
    "faint",
    "subtle",
    "primary",
    "primary_hover",
    "primary_disabled",
    "accent_bg",
    "accent_text",
    "ok_bg",
    "ok_bg_hover",
    "ok_border",
    "ok_text",
    "err_bg",
    "err_bg_hover",
    "err_border",
    "err_text",
    "warn_text",
    "grid",
    "header_bg",
    "add_border",
}

V6_NEW_THEME_KEYS = {
    "warning",
    "warning_bg",
    "warning_border",
    "card_shadow",
    "badge_bg",
    "badge_text",
    "sidebar_bg",
    "sidebar_active",
    "sidebar_active_text",
    "sidebar_hover",
    "scrollbar_track",
    "scrollbar_thumb",
    "scrollbar_thumb_hover",
    "code_bg",
    "overlay_bg",
}


def _load_theme_tokens_module():
    spec = importlib.util.spec_from_file_location("srh_theme_tokens_direct", THEME_TOKENS_PATH)
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class TestThemeTokens:
    def test_theme_tokens_has_no_qt_imports_in_ast(self):
        tree = ast.parse(THEME_TOKENS_PATH.read_text(encoding="utf-8"))
        imported = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    imported.add(alias.name.split(".")[0])
            elif isinstance(node, ast.ImportFrom) and node.module:
                imported.add(node.module.split(".")[0])
        assert not (imported & {"PyQt6", "PyQt5", "PySide6", "PySide2"})

    def test_theme_tokens_imports_cleanly_with_pyqt6_blocked(self):
        code = f"""
import importlib.abc
import importlib.util
import sys

class BlockQt(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path, target=None):
        if fullname.startswith(("PyQt6", "PyQt5", "PySide6")):
            raise ImportError(f"blocked {{fullname}}")
        return None

sys.meta_path.insert(0, BlockQt())
spec = importlib.util.spec_from_file_location("theme_tokens", {str(THEME_TOKENS_PATH)!r})
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
assert "light" in mod.THEMES and "dark" in mod.THEMES
assert not any(m.startswith("PyQt6") for m in sys.modules)
css = mod.render_css_variables()
assert ':root[data-theme="light"]' in css
assert ':root[data-theme="dark"]' in css
print("THEME_TOKENS_ISOLATED_OK")
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"stderr: {proc.stderr}"
        assert "THEME_TOKENS_ISOLATED_OK" in proc.stdout

    def test_theme_tokens_preserves_legacy_and_v6_keys(self):
        mod = _load_theme_tokens_module()
        assert set(mod.LIGHT.keys()) == set(mod.DARK.keys())
        assert LEGACY_THEME_KEYS.issubset(mod.LIGHT.keys())
        assert V6_NEW_THEME_KEYS.issubset(mod.LIGHT.keys())
        for theme_name, palette in mod.THEMES.items():
            for key, val in palette.items():
                assert isinstance(val, str) and val.strip(), f"{theme_name}.{key} must be non-empty string"

    def test_clamp_font_scale_and_css_variables(self):
        mod = _load_theme_tokens_module()
        assert mod.clamp_font_scale(0.5) == mod.FONT_SCALE_MIN
        assert mod.clamp_font_scale(2.0) == mod.FONT_SCALE_MAX
        assert mod.clamp_font_scale(1.15) == 1.15
        assert mod.clamp_font_scale("invalid") == mod.FONT_SCALE_DEFAULT
        assert mod.clamp_font_scale(float("nan")) == mod.FONT_SCALE_DEFAULT

        css = mod.render_css_variables()
        assert ':root[data-theme="light"] {' in css
        assert ':root[data-theme="dark"] {' in css
        assert css.count("{") == css.count("}") == 2
        for key in mod.LIGHT:
            css_var = f"--{key.replace('_', '-')}:"
            assert css.count(css_var) == 2, f"Missing CSS var {css_var} in both light and dark blocks"

    def test_theme_qss_generation_and_scaling(self):
        from src.ui import theme

        prev_name = theme.active_name()
        prev_scale = theme.get_font_scale()
        try:
            theme.set_active("light")
            theme.set_font_scale(1.0)
            qss_light = theme.build_app_qss()
            assert "$" not in qss_light
            assert theme.LIGHT["bg"] in qss_light

            styles_dark = theme.build_component_styles(theme.DARK, font_scale=1.2)
            assert styles_dark
            for name, qss in styles_dark.items():
                assert "$" not in qss, f"Unresolved template variable in component {name}"

            scaled = theme.scale_qss("QLabel { font-size: 14px; border-radius: 8px; }", 1.25)
            assert "font-size: 18px" in scaled
            assert "border-radius: 8px" in scaled

            theme.apply(None, "dark", font_scale=1.1)
            assert theme.active_name() == "dark"
            assert theme.get_font_scale() == 1.1
            assert theme.initial(None, "light") == "light"
            assert theme.initial(None, None) == "light"
        finally:
            theme.set_active(prev_name)
            theme.set_font_scale(prev_scale)


class TestVersionAndPackaging:
    def test_version_matches_pyproject_toml(self):
        pyproject = tomllib.loads(PYPROJECT_PATH.read_text(encoding="utf-8"))
        assert pyproject["project"]["version"] == "6.0.1"
        assert app_version.APP_VERSION == pyproject["project"]["version"]
        assert app_version.APP_NAME == "SuperReciteHelper"
        assert app_version.GITHUB_REPO_SLUG == f"{app_version.GITHUB_OWNER}/{app_version.GITHUB_REPO}"

    def test_icon_and_spec_exist_and_valid(self):
        assert ICON_PATH.is_file()
        header = ICON_PATH.read_bytes()[:4]
        assert header == b"\x00\x00\x01\x00", "assets/icon.ico must have valid Windows ICO header"
        assert SPEC_PATH.is_file()
        # Spec file must be syntactically valid Python and explicitly list lazy src.ui.* / src.core.* modules
        tree = ast.parse(SPEC_PATH.read_text(encoding="utf-8"))
        hidden_imports = None
        for node in tree.body:
            if isinstance(node, ast.Assign):
                for target in node.targets:
                    if isinstance(target, ast.Name) and target.id == "HIDDEN_IMPORTS":
                        hidden_imports = ast.literal_eval(node.value)
        assert isinstance(hidden_imports, list)
        expected_lazy_modules = {
            "pypdf",
            "src.version",
            "src.core.parser",
            "src.core.llm_parser",
            "src.core.question",
            "src.core.question_bank",
            "src.core.session",
            "src.core.updater",
            "src.ui.theme",
            "src.ui.theme_tokens",
            "src.ui.ui_pyqt",
            "src.ui.ui_pyqt_dialogs",
            "src.ui.ui_import_dialog",
            "src.ui.ui_settings_dialog",
            "src.ui.ui_update_dialog",
        }
        assert expected_lazy_modules.issubset(set(hidden_imports))

    def test_build_windows_skip_pyinstaller_generates_sha256_and_manifest(self, tmp_path: Path):
        dist_dir = tmp_path / "dist"
        work_dir = tmp_path / "work"
        dist_dir.mkdir(parents=True)

        exe_name = f"{app_version.APP_NAME}_v{app_version.APP_VERSION}.exe"
        exe_path = dist_dir / exe_name
        dummy_payload = b"MZ\x90\x00SuperReciteHelper-v6-test-binary-payload" * 64
        exe_path.write_bytes(dummy_payload)
        expected_sha = hashlib.sha256(dummy_payload).hexdigest()

        proc = subprocess.run(
            [
                sys.executable,
                str(BUILD_WINDOWS_SCRIPT),
                "--skip-pyinstaller",
                "--dist-dir",
                str(dist_dir),
                "--work-dir",
                str(work_dir),
                "--tag",
                f"v{app_version.APP_VERSION}",
            ],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"stdout: {proc.stdout}\nstderr: {proc.stderr}"

        sha_file = dist_dir / f"{exe_name}.sha256"
        manifest_file = dist_dir / "update-manifest.json"
        assert sha_file.is_file()
        assert manifest_file.is_file()

        # Both release metadata files must use strict LF-only line endings
        sha_bytes = sha_file.read_bytes()
        manifest_bytes = manifest_file.read_bytes()
        assert b"\r" not in sha_bytes and sha_bytes.endswith(b"\n")
        assert b"\r" not in manifest_bytes and manifest_bytes.endswith(b"\n")

        sha_content = sha_bytes.decode("utf-8")
        assert sha_content == f"{expected_sha}  {exe_name}\n"

        manifest = json.loads(manifest_bytes.decode("utf-8"))
        assert manifest["version"] == app_version.APP_VERSION
        assert manifest["tag"] == f"v{app_version.APP_VERSION}"
        assert manifest["asset_name"] == exe_name
        assert manifest["sha256"] == expected_sha
        assert manifest["size"] == len(dummy_payload)
        assert re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z", manifest["built_at"])

        # Cross-verify generated hash with updater.verify_sha256
        assert verify_sha256(str(exe_path), manifest["sha256"]) is True
