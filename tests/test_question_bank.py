#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for src/core/question_bank.py and src/core/question.py."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

from src.core import question as qmod
from src.core import question_bank as qb

REPO_ROOT = Path(__file__).resolve().parent.parent


def _sample_single(text: str, answer: str = "A", qid: int = 1) -> dict:
    return {
        "id": qid,
        "source_no": qid,
        "type": "single",
        "text": text,
        "options": {"A": "选项一", "B": "选项二", "C": "选项三", "D": "选项四"},
        "answer": [answer],
        "explanation": "",
    }


class TestImportSideEffects:
    def test_zero_import_time_makedirs(self, tmp_path: Path):
        fake_home = tmp_path / "isolated_home"
        fake_home.mkdir()
        env = dict(os.environ)
        env["HOME"] = str(fake_home)
        env["APPDATA"] = str(fake_home / "AppData")
        env["XDG_DATA_HOME"] = str(fake_home / ".local" / "share")

        code = (
            "import src.core.question_bank, src.utils.common\n"
            "print('IMPORT_OK')\n"
        )
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(REPO_ROOT),
            env=env,
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, proc.stderr
        assert "IMPORT_OK" in proc.stdout
        assert not (fake_home / ".local" / "share" / "SuperReciteHelper").exists()
        assert not (fake_home / "AppData" / "SuperReciteHelper").exists()


class TestV5CompatibilityAndCorruptRecovery:
    def test_load_legacy_v5_records_state_and_edits(self, isolate_storage: Path):
        isolate_storage.mkdir(parents=True, exist_ok=True)
        q1 = _sample_single("历史遗留题目一", "B", qid=1)
        v5_key = qb._build_question_record_key(q1)
        assert v5_key.startswith("q:") and len(v5_key) == 42

        # v5.x error_record.json lacks streak & last_at
        (isolate_storage / "error_record.json").write_text(
            json.dumps({v5_key: {"attempts": 5, "errors": 2}}, ensure_ascii=False),
            encoding="utf-8",
        )
        # v5.x app_state.json
        (isolate_storage / "app_state.json").write_text(
            json.dumps({"theme": "dark", "last_file": "/old/path.docx"}, ensure_ascii=False),
            encoding="utf-8",
        )
        # v5.x question_edits.json
        (isolate_storage / "question_edits.json").write_text(
            json.dumps(
                {
                    v5_key: {
                        "type": "single",
                        "options": q1["options"],
                        "text": "已手动修订的题干",
                        "answer": ["C"],
                        "orig_text": q1["text"],
                        "orig_answer": ["B"],
                        "orig_type": "single",
                        "orig_options": q1["options"],
                    }
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

        records = qb.load_records()
        rec = qb.get_record(records, q1)
        assert rec == {"attempts": 5, "errors": 2, "streak": 0, "last_at": ""}

        state = qb.load_app_state()
        assert state["theme"] == "dark"
        assert state["last_file"] == "/old/path.docx"

        edits = qb.load_manual_question_edits()
        questions = [q1]
        qb.apply_manual_question_edits(questions, edits)
        assert questions[0]["text"] == "已手动修订的题干"
        assert questions[0]["answer"] == ["C"]

        # Deleting edit restores original parsed fields
        assert qb.delete_manual_question_edit(edits, questions[0], questions=questions) is True
        assert questions[0]["text"] == "历史遗留题目一"
        assert questions[0]["answer"] == ["B"]

    def test_corrupt_json_creates_backup_and_returns_empty_dict(self, isolate_storage: Path):
        isolate_storage.mkdir(parents=True, exist_ok=True)
        rec_path = isolate_storage / "error_record.json"
        state_path = isolate_storage / "app_state.json"
        edits_path = isolate_storage / "question_edits.json"

        rec_path.write_text("{broken json!!!", encoding="utf-8")
        state_path.write_text("[1, 2, 3]", encoding="utf-8")  # wrong root type (list != dict)
        edits_path.write_text('{"incomplete": ', encoding="utf-8")

        assert qb.load_records() == {}
        assert (isolate_storage / "error_record.json.corrupt").is_file()

        assert qb.load_app_state() == {}
        assert (isolate_storage / "app_state.json.corrupt").is_file()

        assert qb.load_manual_question_edits() == {}
        assert (isolate_storage / "question_edits.json.corrupt").is_file()


class TestScopedResetAndNumericBleed:
    def test_scoped_reset_only_clears_bank_a_and_preserves_bank_b(self):
        bank_a = [_sample_single("题库A第一题", "A", 1), _sample_single("题库A第二题", "B", 2)]
        bank_b = [_sample_single("题库B第一题", "C", 1), _sample_single("题库B第二题", "D", 2)]

        records: dict = {}
        qb.update_record(records, bank_a[0], False, persist=True)
        qb.update_record(records, bank_a[1], True, persist=True)
        qb.update_record(records, bank_b[0], False, persist=True)
        qb.update_record(records, bank_b[1], True, persist=True)

        qb.reset_records_for_questions(records, bank_a, persist=True)

        # Bank A is wiped
        assert qb.get_record(records, bank_a[0])["attempts"] == 0
        assert qb.get_record(records, bank_a[1])["attempts"] == 0
        # Bank B is 100% intact in memory and on disk
        assert qb.get_record(records, bank_b[0])["attempts"] == 1
        assert qb.get_record(records, bank_b[0])["errors"] == 1
        assert qb.get_record(records, bank_b[1])["attempts"] == 1
        assert qb.get_record(records, bank_b[1])["streak"] == 1

        reloaded = qb.load_records()
        assert qb.get_record(reloaded, bank_a[0])["attempts"] == 0
        assert qb.get_record(reloaded, bank_b[0])["errors"] == 1
        assert qb.get_record(reloaded, bank_b[1])["streak"] == 1

    def test_legacy_numeric_key_does_not_bleed_when_modern_keys_exist(self):
        q_old = _sample_single("旧题库第一题", "A", qid=1)
        q_new = _sample_single("全新题库第一题", "B", qid=1)
        modern_key = qb._build_question_record_key(q_old)

        # Mixed records: has modern "q:" key AND legacy numeric "1"
        mixed_records = {
            "1": {"attempts": 9, "errors": 7},
            modern_key: {"attempts": 2, "errors": 0, "streak": 2, "last_at": "2026-01-01T10:00:00"},
        }
        # Default (allow_legacy_numeric=None): must NOT bleed numeric "1" into q_new!
        assert qb.get_record(mixed_records, q_new)["attempts"] == 0
        # Explicit allow_legacy_numeric=True still allows fallback when desired
        assert qb.get_record(mixed_records, q_new, allow_legacy_numeric=True)["attempts"] == 9
        # Explicit allow_legacy_numeric=False strictly blocks fallback
        legacy_only = {"1": {"attempts": 4, "errors": 1}}
        assert qb.get_record(legacy_only, q_new, allow_legacy_numeric=False)["attempts"] == 0
        # Pure legacy records (no "q:" keys) fall back gracefully by default
        assert qb.get_record(legacy_only, q_new)["attempts"] == 4


class TestMultiBankWorkspaceAndPortableBundle:
    def test_workspace_crud_and_merge_dedup(self):
        q1 = _sample_single("操作系统中进程调度的基本单位是？", "A", 1)
        q2 = _sample_single("TCP 协议属于 OSI 模型的哪一层？", "B", 2)
        q3 = _sample_single("哈希表平均查找时间复杂度为？", "C", 3)

        meta_a = qb.save_bank("计算机基础", [q1, q2], source_files=["os.docx"])
        meta_b = qb.save_bank("数据结构", [q3], source_files=["ds.txt"])

        banks = qb.list_banks()
        assert len(banks) == 2
        assert {b["id"] for b in banks} == {meta_a["id"], meta_b["id"]}

        # Last active bank tracking
        qb.set_last_active_bank_id(meta_a["id"])
        assert qb.get_last_active_bank_id() == meta_a["id"]

        # Load questions
        loaded_meta, loaded_qs = qb.load_bank_questions(meta_a["id"])
        assert loaded_meta["question_count"] == 2
        assert len(loaded_qs) == 2
        assert all("_base_key" in q for q in loaded_qs)

        # Rename bank
        renamed = qb.rename_bank(meta_a["id"], "计科核心题库")
        assert renamed["name"] == "计科核心题库"
        with pytest.raises(ValueError):
            qb.rename_bank(meta_a["id"], "   ")

        # Merge with duplicate (q2) and new (q3)
        merged_meta, added_count = qb.merge_questions_into_bank(
            meta_a["id"],
            [q2, q3],
            new_source_files=["ds.txt", "os.docx"],
            deduplicate=True,
        )
        assert added_count == 1
        assert merged_meta["question_count"] == 3
        assert merged_meta["source_files"] == ["os.docx", "ds.txt"]

        # Record update on meta_a and meta_b, then delete meta_a with delete_records=True
        records: dict = {}
        qb.update_record(records, q1, False, persist=True)
        qb.update_record(records, q3, True, persist=True)

        # Note: q3 is in meta_a (merged) and meta_b; test deleting meta_b without deleting records first
        qb.delete_bank(meta_b["id"], delete_records=False)
        assert len(qb.list_banks()) == 1
        assert qb.get_record(qb.load_records(), q3)["attempts"] == 1

        # Delete meta_a with delete_records=True -> clears records & clears last_active_bank_id
        qb.delete_bank(meta_a["id"], delete_records=True)
        assert qb.list_banks() == []
        assert qb.get_last_active_bank_id() is None
        assert qb.get_record(qb.load_records(), q1)["attempts"] == 0

        # Invalid path traversal bank_id rejected
        with pytest.raises(ValueError):
            qb.load_bank_questions("../escape")
        with pytest.raises(KeyError):
            qb.load_bank_questions("nonexistent_bank_id")

    def test_load_bank_questions_touch_false_preserves_order_and_timestamp(self, isolate_storage: Path):
        meta_a = qb.save_bank("题库A", [_sample_single("A1", "A", 1)])
        meta_b = qb.save_bank("题库B", [_sample_single("B1", "B", 1)])

        # Give deterministic distinct timestamps so Bank B is strictly more recent than Bank A
        ws_path = isolate_storage / "workspaces.json"
        doc = json.loads(ws_path.read_text(encoding="utf-8"))
        doc["banks"][meta_a["id"]]["last_opened_at"] = "2026-01-01T10:00:00"
        doc["banks"][meta_b["id"]]["last_opened_at"] = "2026-01-02T10:00:00"
        ws_path.write_text(json.dumps(doc, ensure_ascii=False, indent=2), encoding="utf-8")
        before_bytes = ws_path.read_bytes()

        assert [b["id"] for b in qb.list_banks()] == [meta_b["id"], meta_a["id"]]

        # Reading inactive Bank A with touch=False must NOT mutate workspaces.json or reorder list_banks()
        loaded_meta, loaded_qs = qb.load_bank_questions(meta_a["id"], touch=False)
        assert len(loaded_qs) == 1
        assert loaded_meta["last_opened_at"] == "2026-01-01T10:00:00"
        assert ws_path.read_bytes() == before_bytes
        assert [b["id"] for b in qb.list_banks()] == [meta_b["id"], meta_a["id"]]

        # Default touch=True updates last_opened_at and moves Bank A to the top
        touched_meta, _ = qb.load_bank_questions(meta_a["id"])
        assert touched_meta["last_opened_at"] > "2026-01-02T10:00:00"
        assert [b["id"] for b in qb.list_banks()] == [meta_a["id"], meta_b["id"]]

    def test_portable_bundle_export_import_round_trip(self, tmp_path: Path):
        q_a = _sample_single("导出题一", "A", 1)
        q_b = _sample_single("无关题二", "B", 2)
        records: dict = {}
        qb.update_record(records, q_a, False, persist=True)
        qb.update_record(records, q_b, True, persist=True)

        edits: dict = {}
        q_a_edited = dict(q_a)
        qb.ensure_question_identity_fields(q_a_edited)
        q_a_edited["explanation"] = "自定义详细解析"
        qb.upsert_manual_question_edit(edits, q_a_edited)

        bundle = qb.export_portable_bundle(
            [q_a],
            name="便携备份测试",
            records=records,
            edits=edits,
            source_files=["a.docx"],
        )
        assert bundle["schema"] == "super-recite-helper-bundle/v1"
        assert len(bundle["questions"]) == 1
        # Unrelated q_b record must NOT be leaked into exported bundle
        assert qb._build_question_record_key(q_b) not in bundle["records"]
        assert qb._build_question_record_key(q_a) in bundle["records"]
        assert qb._build_question_record_key(q_a) in bundle["edits"]

        # Import into a fresh isolated storage dir
        fresh_dir = tmp_path / "fresh_import_storage"
        qb.configure_storage_dir(str(fresh_dir))
        imported = qb.import_portable_bundle(bundle, merge_records=True, merge_edits=True)
        assert imported["name"] == "便携备份测试"
        assert len(imported["questions"]) == 1
        assert imported["questions"][0]["explanation"] == "自定义详细解析"
        assert imported["records_count"] == 1
        assert imported["edits_count"] == 1

        new_records = qb.load_records()
        assert qb.get_record(new_records, imported["questions"][0])["errors"] == 1

    def test_memory_and_callback_storage_backends(self):
        mem = qb.MemoryStorageBackend()
        qb.set_storage_backend(mem)
        qb.update_app_state(theme="dark", font_scale=1.15)
        assert qb.load_app_state() == {"theme": "dark", "font_scale": 1.15}

        store: dict = {}
        cb = qb.CallbackStorageBackend(
            loader=lambda k: store.get(k),
            saver=lambda k, v: store.__setitem__(k, v),
            deleter=lambda k: store.pop(k, None),
        )
        qb.set_storage_backend(cb)
        meta = qb.save_bank("Web 内存题库", [_sample_single("回调存储测试题", "A", 1)])
        assert f"bank:{meta['id']}" in store
        qb.delete_bank(meta["id"])
        assert f"bank:{meta['id']}" not in store


class TestQuestionUtilities:
    def test_parse_manual_options_rejects_plain_word_and_supports_a_to_z(self):
        # "Apple" has no explicit delimiter or whitespace after 'A' -> MUST be rejected!
        opts, err = qmod.parse_manual_options_text("Apple\nBanana")
        assert opts == {}
        assert err is not None

        # Valid delimiters & full-width letters
        opts, err = qmod.parse_manual_options_text("Ａ：第一项\nB. 第二项\nC) 第三项\nZ 第四项")
        assert err is None
        assert opts == {"A": "第一项", "B": "第二项", "C": "第三项", "Z": "第四项"}

        # Single option rejected
        opts_single, err_single = qmod.parse_manual_options_text("A: 仅一项")
        assert opts_single == {}
        assert err_single is not None

    def test_parse_manual_answer_sorted_26_letters_and_no_single_char_substring_hit(self):
        all_26_opts = {ch: f"Option {ch}" for ch in qmod.OPTION_LETTERS}
        q_multi = {"type": "multi", "options": all_26_opts}

        ans, err = qmod.parse_manual_answer_for_question(q_multi, "z, c, a, c")
        assert err is None
        assert ans == ["A", "C", "Z"]

        # Single invalid letter "E" must NOT falsely match option A="Elephant"
        q_single = {"type": "single", "options": {"A": "Elephant", "B": "Bear", "C": "Cat"}}
        ans_e, err_e = qmod.parse_manual_answer_for_question(q_single, "E")
        assert ans_e is None
        assert err_e is not None

        # Judge semantic words
        q_judge = {"type": "judge", "options": {"A": "正确", "B": "错误"}}
        assert qmod.parse_manual_answer_for_question(q_judge, "错误") == (["B"], None)
        assert qmod.parse_manual_answer_for_question(q_judge, "T") == (["A"], None)

        # Subjective empty rejected
        q_short = {"type": "short", "options": {}}
        assert qmod.parse_manual_answer_for_question(q_short, "   ")[0] is None
        assert qmod.parse_manual_answer_for_question(q_short, "参考要点") == ("参考要点", None)

    def test_normalize_question_and_format_helpers(self):
        raw = {
            "question": "以下哪项正确？",
            "type": "多项选择题",
            "options": ["B. 乙", "A. 甲", "C. 丙"],
            "answer": "c, a",
            "explanation": "解析内容",
            "_custom_meta": "keep-me",
        }
        norm = qmod.normalize_question(raw, idx=7)
        assert norm["id"] == 7
        assert norm["type"] == "multi"
        assert norm["text"] == "以下哪项正确？"
        assert norm["options"] == {"A": "甲", "B": "乙", "C": "丙"}
        assert norm["answer"] == ["A", "C"]
        assert norm["explanation"] == "解析内容"
        assert norm["_custom_meta"] == "keep-me"

        assert qmod.format_answer_text(["A", "C"]) == "AC"
        assert qmod.format_options_for_edit({"B": "二", "A": "一"}) == "A: 一\nB: 二"
