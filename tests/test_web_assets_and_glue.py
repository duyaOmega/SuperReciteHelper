#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for web/tools/build_assets.py, web/py/web_glue.py (mounted on web/pycore), and static JS/HTML security."""

from __future__ import annotations

import base64
import importlib.util
import json
import re
import shutil
import subprocess
import sys
import types
from pathlib import Path

import pytest

from src.core import parser as core_parser
from tests.conftest import EXAMPLE_DIR, REPO_ROOT

WEB_DIR = REPO_ROOT / "web"
WEB_PYCORE_DIR = WEB_DIR / "pycore"
WEB_GLUE_PATH = WEB_DIR / "py" / "web_glue.py"
BUILD_ASSETS_PATH = WEB_DIR / "tools" / "build_assets.py"


def _strip_js_comments(source: str) -> str:
    """Remove /* ... */ block comments and // line comments (outside URLs like https://)."""
    no_block = re.sub(r"/\*[\s\S]*?\*/", "", source)
    return re.sub(r"(?m)(^|[^:])//.*$", r"\1", no_block)


# ─────────────────────────────────────────────────────────────────────────────
# 1. Asset Sync & PyQt6 Isolation (web/tools/build_assets.py)
# ─────────────────────────────────────────────────────────────────────────────

class TestWebAssetsSync:
    def test_build_assets_check_passes_and_no_legacy_bank_json(self):
        proc = subprocess.run(
            [sys.executable, str(BUILD_ASSETS_PATH), "--check"],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"stdout: {proc.stdout}\nstderr: {proc.stderr}"
        assert "[ok]" in proc.stdout

        # Legacy hardcoded bank.json must NOT exist
        assert not (WEB_DIR / "data" / "bank.json").exists()

        # Synced outputs exist and contain expected markers
        theme_css = (WEB_DIR / "theme.css").read_text(encoding="utf-8")
        assert ':root[data-theme="light"]' in theme_css
        assert ':root[data-theme="dark"]' in theme_css
        for fname in ("parser.py", "question.py", "question_bank.py", "session.py"):
            assert (WEB_PYCORE_DIR / fname).is_file()

    def test_build_assets_check_succeeds_with_pyqt6_blocked(self):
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
spec = importlib.util.spec_from_file_location("build_assets", {str(BUILD_ASSETS_PATH)!r})
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
rc = mod.main(["--check"])
assert rc == 0
assert not any(m.startswith("PyQt6") for m in sys.modules)
print("BUILD_ASSETS_NO_PYQT6_OK")
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"stdout: {proc.stdout}\nstderr: {proc.stderr}"
        assert "BUILD_ASSETS_NO_PYQT6_OK" in proc.stdout


# ─────────────────────────────────────────────────────────────────────────────
# 2. Direct CPython Tests of web/py/web_glue.py Mounted on web/pycore/
# ─────────────────────────────────────────────────────────────────────────────

@pytest.fixture
def web_glue():
    """Mount web/pycore/ as srh.core.* and import web/py/web_glue.py in isolation."""
    saved_modules = {
        k: sys.modules[k]
        for k in list(sys.modules)
        if k == "srh" or k.startswith("srh.") or k == "_srh_web_glue_test"
    }
    for k in list(saved_modules):
        sys.modules.pop(k, None)

    srh_pkg = types.ModuleType("srh")
    srh_pkg.__path__ = []
    srh_core_pkg = types.ModuleType("srh.core")
    srh_core_pkg.__path__ = [str(WEB_PYCORE_DIR)]
    sys.modules["srh"] = srh_pkg
    sys.modules["srh.core"] = srh_core_pkg

    try:
        for mod_name in ("parser", "question", "question_bank", "session"):
            full_name = f"srh.core.{mod_name}"
            spec = importlib.util.spec_from_file_location(full_name, WEB_PYCORE_DIR / f"{mod_name}.py")
            assert spec is not None and spec.loader is not None
            mod = importlib.util.module_from_spec(spec)
            sys.modules[full_name] = mod
            spec.loader.exec_module(mod)
            setattr(srh_core_pkg, mod_name, mod)

        glue_spec = importlib.util.spec_from_file_location("_srh_web_glue_test", WEB_GLUE_PATH)
        assert glue_spec is not None and glue_spec.loader is not None
        glue = importlib.util.module_from_spec(glue_spec)
        sys.modules["_srh_web_glue_test"] = glue
        glue_spec.loader.exec_module(glue)

        glue._memory_store.clear()
        glue._state["title"] = ""
        glue._state["session"] = None
        yield glue
    finally:
        for k in list(sys.modules):
            if k == "srh" or k.startswith("srh.") or k == "_srh_web_glue_test":
                sys.modules.pop(k, None)
        sys.modules.update(saved_modules)


def _j(raw: str):
    return json.loads(raw)


class TestWebGlueDirect:
    def test_empty_state_and_double_submit_guards(self, web_glue):
        # Empty state before any bank is loaded
        nxt = _j(web_glue.api_pick_next())
        assert nxt["ok"] is False and nxt["empty"] is True and nxt["error"] == "empty_bank"

        sub = _j(web_glue.api_submit_objective('["A"]'))
        assert sub["ok"] is False and sub["error"] == "no_bank"

        rev = _j(web_glue.api_reveal_answer())
        assert rev["ok"] is False and rev["error"] == "no_bank"

        subj = _j(web_glue.api_record_subjective(True))
        assert subj["ok"] is False and subj["error"] == "no_bank"

        assert _j(web_glue.api_overall())["total"] == 0

        # Load demo bank and verify objective & subjective double-submit guards
        demo = _j(web_glue.api_demo_sample_bank())
        assert demo["ok"] is True and len(demo["questions"]) == 5
        loaded = _j(web_glue.api_load_bank(json.dumps(demo, ensure_ascii=False)))
        assert loaded["ok"] is True and loaded["total"] == 5

        # Objective double-submit guard (Q1: single, answer B)
        q1 = _j(web_glue.api_jump_to(1))
        assert q1["ok"] is True and q1["type"] == "single"
        r1 = _j(web_glue.api_submit_objective('["B"]'))
        assert r1["ok"] is True and r1["correct"] is True and r1["record"]["attempts"] == 1
        r1_dup = _j(web_glue.api_submit_objective('["A"]'))
        assert r1_dup["ok"] is False and r1_dup["error"] == "already_submitted"
        assert _j(web_glue.api_detail(1))["record"]["attempts"] == 1

        # Subjective double-submit guard (Q5: short)
        q5 = _j(web_glue.api_jump_to(5))
        assert q5["ok"] is True and q5["type"] == "short"
        rev5 = _j(web_glue.api_reveal_answer())
        assert rev5["ok"] is True and rev5["answer"]
        s5 = _j(web_glue.api_record_subjective(True))
        assert s5["ok"] is True and s5["correct"] is True and s5["record"]["attempts"] == 1
        s5_dup = _j(web_glue.api_record_subjective(False))
        assert s5_dup["ok"] is False and s5_dup["error"] == "already_submitted"
        assert _j(web_glue.api_detail(5))["record"]["attempts"] == 1

    def test_demo_sample_bank_and_parse_real_example_files(self, web_glue):
        demo = _j(web_glue.api_demo_sample_bank())
        assert demo["ok"] is True
        assert demo["type_counts"] == {"single": 1, "multi": 1, "judge": 1, "blank": 1, "short": 1}
        assert all(q["explanation"] for q in demo["questions"])

        # Real example/15期中选择.docx -> 20 single-choice questions
        b64_15 = base64.b64encode((EXAMPLE_DIR / "15期中选择.docx").read_bytes()).decode("ascii")
        res_15 = _j(web_glue.api_parse_file_bytes(b64_15, "15期中选择.docx", True))
        assert res_15["ok"] is True
        assert res_15["total"] == 20
        assert res_15["type_counts"]["single"] == 20
        assert res_15["diagnostic_summary"]["errors"] == 0

        # Real example/科目一题库.txt -> 18 questions (9 single, 9 judge)
        b64_km1 = base64.b64encode((EXAMPLE_DIR / "科目一题库.txt").read_bytes()).decode("ascii")
        res_km1 = _j(web_glue.api_parse_file_bytes(b64_km1, "科目一题库.txt", True))
        assert res_km1["ok"] is True
        assert res_km1["total"] == 18
        assert res_km1["type_counts"]["single"] == 9
        assert res_km1["type_counts"]["judge"] == 9
        assert res_km1["diagnostic_summary"]["errors"] == 0

        # Error handling on empty filename / empty payload
        assert _j(web_glue.api_parse_file_bytes("", "a.txt"))["ok"] is False
        assert _j(web_glue.api_parse_file_bytes(b64_km1, ""))["ok"] is False

    def test_filters_edit_delete_stats_and_exports(self, web_glue):
        demo = _j(web_glue.api_demo_sample_bank())
        init_res = _j(web_glue.api_init(json.dumps(demo, ensure_ascii=False)))
        assert init_res["ok"] is True and init_res["total"] == 5

        # Submit Q1 wrong, Q3 right
        web_glue.api_jump_to(1)
        assert _j(web_glue.api_submit_objective('["A"]'))["correct"] is False
        web_glue.api_jump_to(3)
        assert _j(web_glue.api_submit_objective('["A"]'))["correct"] is True

        # Filters: wrong / unseen / type / sequential / weighted
        f_wrong = _j(web_glue.api_set_filter("wrong", "", "sequential"))
        assert f_wrong["ok"] is True and f_wrong["matching_count"] == 1
        assert _j(web_glue.api_pick_next())["id"] == 1

        f_unseen = _j(web_glue.api_set_filter("unseen", "", "sequential"))
        assert f_unseen["ok"] is True and f_unseen["matching_count"] == 3
        picked_seq = [_j(web_glue.api_pick_next())["id"] for _ in range(3)]
        assert picked_seq == [2, 4, 5]

        f_blank = _j(web_glue.api_set_filter("all", "blank", "weighted"))
        assert f_blank["ok"] is True and f_blank["matching_count"] == 1
        assert _j(web_glue.api_pick_next())["type"] == "blank"

        assert _j(web_glue.api_set_filter("bad_mode", "", "weighted"))["ok"] is False
        web_glue.api_set_filter("all", "", "weighted")

        # Edit Q1: updates fields, marks edited=True, persists across reload
        edit_payload = json.dumps(
            {
                "type": "single",
                "text": "已在线修订的间隔重复题目？",
                "options_text": "A: 选项甲\nB: 选项乙\nC: 选项丙",
                "answer_text": "C",
                "explanation": "修订后的详细解析",
            },
            ensure_ascii=False,
        )
        edit_res = _j(web_glue.api_edit_question(1, edit_payload))
        assert edit_res["ok"] is True
        assert edit_res["question"]["text"] == "已在线修订的间隔重复题目？"
        assert edit_res["question"]["edited"] is True
        assert edit_res["question"]["explanation"] == "修订后的详细解析"

        # Invalid edit rejected cleanly
        bad_edit = _j(web_glue.api_edit_question(1, json.dumps({"type": "single", "text": ""})))
        assert bad_edit["ok"] is False

        # Stats filtering
        stats_wrong = _j(web_glue.api_stats(search="", type_filter="", status_filter="wrong"))
        assert len(stats_wrong["rows"]) == 1 and stats_wrong["rows"][0]["id"] == 1
        stats_search = _j(web_glue.api_stats(search="HTTP", type_filter="blank", status_filter=""))
        assert len(stats_search["rows"]) == 1 and stats_search["rows"][0]["id"] == 4

        # Export wrong questions in .md, .txt, .json (all round-trip cleanly!)
        for fmt, ext in (("md", "md"), ("txt", "txt"), ("json", "json")):
            exp = _j(web_glue.api_export_questions("wrong", fmt, "示例"))
            assert exp["ok"] is True
            assert exp["count"] == 1
            assert exp["format"] == ext
            assert exp["filename"].endswith(f".{ext}")
            reparsed = core_parser.parse_bytes(exp["content"].encode("utf-8"), exp["filename"])
            assert len(reparsed) == 1
            assert "已在线修订的间隔重复题目" in reparsed[0]["text"]

        # Export all questions
        exp_all = _j(web_glue.api_export_questions("all", "json", "完整"))
        assert exp_all["ok"] is True and exp_all["count"] == 5

        # Delete Q5 -> total becomes 4
        del_res = _j(web_glue.api_delete_question(5))
        assert del_res["ok"] is True and del_res["total"] == 4
        assert _j(web_glue.api_detail(5)) is None

    def test_scoped_reset_preserves_other_bank_records(self, web_glue):
        b64_a = base64.b64encode((EXAMPLE_DIR / "科目一题库.txt").read_bytes()).decode("ascii")
        b64_b = base64.b64encode((EXAMPLE_DIR / "15期中选择.docx").read_bytes()).decode("ascii")
        bank_a = _j(web_glue.api_parse_file_bytes(b64_a, "科目一题库.txt", True))
        bank_b = _j(web_glue.api_parse_file_bytes(b64_b, "15期中选择.docx", True))

        # Record attempt on Bank A
        web_glue.api_load_bank(json.dumps(bank_a, ensure_ascii=False))
        web_glue.api_jump_to(1)
        web_glue.api_submit_objective('["A"]')
        assert _j(web_glue.api_overall())["attempts"] == 1

        # Record attempt on Bank B
        web_glue.api_load_bank(json.dumps(bank_b, ensure_ascii=False))
        web_glue.api_jump_to(1)
        web_glue.api_submit_objective('["A"]')
        assert _j(web_glue.api_overall())["attempts"] == 1

        # Switch back to Bank A and reset ONLY Bank A
        web_glue.api_load_bank(json.dumps(bank_a, ensure_ascii=False))
        reset_res = _j(web_glue.api_reset_current_bank_records())
        assert reset_res["ok"] is True
        assert reset_res["overall"]["attempts"] == 0

        # Bank B record is 100% preserved!
        web_glue.api_load_bank(json.dumps(bank_b, ensure_ascii=False))
        assert _j(web_glue.api_overall())["attempts"] == 1
        assert _j(web_glue.api_detail(1))["record"]["attempts"] == 1

    def test_api_parse_text_markdown_paste_without_md_suffix(self, web_glue):
        demo = _j(web_glue.api_demo_sample_bank())
        web_glue.api_load_bank(json.dumps(demo, ensure_ascii=False))
        exported = _j(web_glue.api_export_questions("all", "md", "导出样本"))
        assert exported["ok"] is True

        # Paste exported Markdown WITHOUT a .md title suffix
        pasted = _j(web_glue.api_parse_text(exported["content"], title="粘贴导入题库", deduplicate=True))
        assert pasted["ok"] is True
        assert pasted["total"] == 5
        assert pasted["type_counts"] == {"single": 1, "multi": 1, "judge": 1, "blank": 1, "short": 1}
        assert pasted["diagnostic_summary"]["errors"] == 0

        for src, got in zip(demo["questions"], pasted["questions"]):
            assert got["type"] == src["type"]
            assert got["text"] == src["text"]
            assert got["options"] == src["options"]
            assert got["answer"] == src["answer"]
            assert got["explanation"] == src["explanation"]
            # Ensure zero raw Markdown syntax leaked into answers or options
            ans_str = "".join(got["answer"]) if isinstance(got["answer"], list) else got["answer"]
            assert "**答案**" not in ans_str
            assert "> " not in ans_str


# ─────────────────────────────────────────────────────────────────────────────
# 3. Static Security, Accessibility & Syntax Hygiene on web/app.js & web/index.html
# ─────────────────────────────────────────────────────────────────────────────

class TestWebStaticSecurityAndHygiene:
    def test_app_js_zero_xss_sinks_zero_confirm_zero_bank_json_and_aria(self):
        raw_js = (WEB_DIR / "app.js").read_text(encoding="utf-8")
        code = _strip_js_comments(raw_js)

        # Strictly zero XSS HTML injection sinks
        for forbidden in ("innerHTML", "outerHTML", "insertAdjacentHTML", "document.write"):
            assert forbidden not in code, f"Forbidden DOM sink found in web/app.js: {forbidden}"

        # Strictly zero native blocking confirm() or legacy bank.json fetches
        assert "window.confirm" not in code
        assert re.search(r"\bconfirm\s*\(", code) is None
        assert "bank.json" not in code

        # Uses dataset.key (data-key attribute) & accessible dialog/ARIA attributes
        assert "dataset.key" in code
        assert "alertdialog" in code
        assert "aria-modal" in code
        assert "aria-labelledby" in code
        assert "aria-pressed" in code

    def test_index_html_fouc_guard_aria_and_no_bank_json(self):
        html = (WEB_DIR / "index.html").read_text(encoding="utf-8")

        assert "innerHTML" not in html
        assert "window.confirm" not in html
        assert "bank.json" not in html

        # Inline <head> FOUC theme guard runs before theme.css and app.js
        head_match = re.search(r"<head>([\s\S]*?)</head>", html)
        assert head_match is not None
        head_html = head_match.group(1)
        assert "dataset.theme" in head_html
        assert head_html.index("dataset.theme") < head_html.index("theme.css")
        assert "data:image/svg+xml" in head_html

        # Accessibility attributes in HTML shell
        for marker in ('aria-live="polite"', 'aria-label=', 'aria-pressed=', 'role="status"', 'role="group"'):
            assert marker in html, f"Missing accessibility marker {marker} in web/index.html"

    def test_app_js_syntax_check_with_node(self):
        node_bin = shutil.which("node")
        if not node_bin:
            pytest.skip("node executable not on PATH")
        proc = subprocess.run(
            [node_bin, "--check", str(WEB_DIR / "app.js")],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"node --check failed:\n{proc.stderr}"
