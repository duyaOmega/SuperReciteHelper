#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for src/core/session.py (PracticeSession, weights, cooldowns, filters, guards)."""

from __future__ import annotations

import random

import pytest

from src.core import question_bank as qb
from src.core.session import (
    PracticeSession,
    compute_question_weight,
    question_signature,
    weighted_random_pick,
)


def _mk_q(
    qid: int,
    text: str,
    *,
    qtype: str = "single",
    options: dict | None = None,
    answer=None,
    explanation: str = "",
) -> dict:
    if options is None and qtype in ("single", "multi"):
        options = {"A": "甲", "B": "乙", "C": "丙", "D": "丁"}
    elif options is None and qtype == "judge":
        options = {"A": "正确", "B": "错误"}
    elif options is None:
        options = {}

    if answer is None:
        if qtype == "single":
            answer = ["A"]
        elif qtype == "multi":
            answer = ["A", "C"]
        elif qtype == "judge":
            answer = ["A"]
        else:
            answer = "参考答案内容"

    return {
        "id": qid,
        "source_no": qid,
        "type": qtype,
        "text": text,
        "options": options,
        "answer": answer,
        "explanation": explanation,
    }


class TestEmptyBankAndGuards:
    def test_empty_bank_returns_none_without_index_error(self):
        assert weighted_random_pick([], {}) is None

        session = PracticeSession([], {}, persist_records=False)
        assert session.pick_next() is None
        assert session.current is None
        assert session.filtered_questions() == []
        stats = session.overall_stats()
        assert stats["total"] == 0
        assert stats["accuracy"] == 0.0

        # State guards when current is None
        for res in (
            session.submit_objective(["A"]),
            session.reveal_answer(),
            session.record_subjective(True),
        ):
            assert res["ok"] is False
            assert res["error"] == "no_current_question"

    def test_double_submit_and_type_mismatch_guards(self):
        q_obj = _mk_q(1, "客观题一", qtype="single", answer=["B"], explanation="选 B 的理由")
        q_sub = _mk_q(2, "主观题二", qtype="short", answer="要点一、要点二")
        q_no_ans = _mk_q(3, "无答案客观题", qtype="single", answer=[])

        session = PracticeSession([q_obj, q_sub, q_no_ans], {}, persist_records=False)

        # Jump by int and numeric string
        assert session.jump_to("1")["id"] == 1
        assert session.jump_to(999) is None

        # Wrong type guard: calling subjective API on objective question
        bad_sub = session.record_subjective(True)
        assert bad_sub["ok"] is False and bad_sub["error"] == "not_subjective"

        # Empty selection guard
        empty_sel = session.submit_objective([])
        assert empty_sel["ok"] is False and empty_sel["error"] == "empty_selection"

        # Valid submission
        ok_res = session.submit_objective(["B"])
        assert ok_res["ok"] is True
        assert ok_res["correct"] is True
        assert ok_res["explanation"] == "选 B 的理由"
        assert ok_res["record"]["attempts"] == 1
        assert ok_res["record"]["streak"] == 1

        # Double-submit blocked and does NOT increment attempts
        dup_res = session.submit_objective(["A"])
        assert dup_res["ok"] is False
        assert dup_res["error"] == "already_submitted"
        assert session.get_current_record()["attempts"] == 1

        # Subjective flow + type mismatch + double-submit block
        session.jump_to(2)
        bad_obj = session.submit_objective(["A"])
        assert bad_obj["ok"] is False and bad_obj["error"] == "not_objective"

        rev = session.reveal_answer()
        assert rev["ok"] is True
        assert rev["answer"] == "要点一、要点二"
        assert session.answer_revealed is True

        sub_res = session.record_subjective(False)
        assert sub_res["ok"] is True and sub_res["correct"] is False
        assert sub_res["record"]["errors"] == 1

        sub_dup = session.record_subjective(True)
        assert sub_dup["ok"] is False and sub_dup["error"] == "already_submitted"
        assert session.get_current_record()["attempts"] == 1

        # Missing standard answer guard
        session.jump_to(3)
        no_ans_res = session.submit_objective(["A"])
        assert no_ans_res["ok"] is False and no_ans_res["error"] == "no_standard_answer"


class TestWeightStreakDecay:
    def test_streak_mastery_decay_breaks_permanent_high_error_trap(self):
        # Unseen baseline
        assert compute_question_weight({"attempts": 0, "errors": 0, "streak": 0}) == pytest.approx(3.0)

        # Heavily missed previously (errors >= 5, error_rate > 0.5)
        w0 = compute_question_weight({"attempts": 6, "errors": 6, "streak": 0})
        w1 = compute_question_weight({"attempts": 7, "errors": 6, "streak": 1})
        w2 = compute_question_weight({"attempts": 8, "errors": 6, "streak": 2})
        w3 = compute_question_weight({"attempts": 9, "errors": 6, "streak": 3})
        w5 = compute_question_weight({"attempts": 11, "errors": 6, "streak": 5})
        w20 = compute_question_weight({"attempts": 26, "errors": 6, "streak": 20})

        assert w0 == pytest.approx(6.5)
        assert w0 > w1 > w2 > w3 > w5 >= w20
        assert w3 < 1.0  # All historical error penalty cleared once streak >= 3
        assert w20 == pytest.approx(0.5)  # Cool-off floor preserved

    def test_wrong_questions_only_unmastered_excludes_streak_3(self):
        q1 = _mk_q(1, "曾错但已掌握题")
        q2 = _mk_q(2, "仍在错题")
        records = {
            qb._build_question_record_key(q1): {"attempts": 5, "errors": 2, "streak": 3, "last_at": ""},
            qb._build_question_record_key(q2): {"attempts": 3, "errors": 2, "streak": 1, "last_at": ""},
        }
        session = PracticeSession([q1, q2], records, persist_records=False)
        assert [q["id"] for q in session.wrong_questions(only_unmastered=False)] == [1, 2]
        assert [q["id"] for q in session.wrong_questions(only_unmastered=True)] == [2]
        stats = session.overall_stats()
        assert stats["mastered"] == 1
        assert stats["wrong_count"] == 2


class TestAntiRepeatCooldowns:
    def test_single_question_two_item_cooldown(self):
        qs = [_mk_q(1, "题目一"), _mk_q(2, "题目二")]
        session = PracticeSession(qs, {}, persist_records=False, rng=random.Random(42))
        picked_ids = [session.pick_next()["id"] for _ in range(10)]
        for prev, curr in zip(picked_ids, picked_ids[1:]):
            assert prev != curr

    def test_duplicate_group_anti_repeat_cooldown(self):
        # Q1 and Q2 have identical normalized stem & options -> same duplicate group!
        q1 = _mk_q(1, "关于软件工程的说法正确的是？")
        q2 = _mk_q(2, "关于软件工程的说法正确的是？  ")
        q3 = _mk_q(3, "数据库事务 ACID 中 I 代表什么？")
        assert question_signature(q1) == question_signature(q2)
        assert question_signature(q1) != question_signature(q3)

        session = PracticeSession([q1, q2, q3], {}, persist_records=False, rng=random.Random(7))
        assert session.duplicate_groups == [[1, 2]]

        session.jump_to(1)
        nxt = session.pick_next()
        # Because Q1 and Q2 share a signature, next pick MUST avoid both Q1 and Q2 and pick Q3
        assert nxt["id"] == 3

        # And right after Q3, it picks from {1, 2}, never immediately repeating Q3
        nxt2 = session.pick_next()
        assert nxt2["id"] in (1, 2)


class TestFiltersAndOrderModes:
    def test_filter_modes_and_type_filters(self):
        q1 = _mk_q(1, "单选未做", qtype="single")
        q2 = _mk_q(2, "多选错题", qtype="multi", answer=["A", "B"])
        q3 = _mk_q(3, "判断已做对", qtype="judge", answer=["A"])
        q4 = _mk_q(4, "简答未做", qtype="short", answer="要点")
        records = {
            qb._build_question_record_key(q2): {"attempts": 2, "errors": 1, "streak": 0, "last_at": ""},
            qb._build_question_record_key(q3): {"attempts": 1, "errors": 0, "streak": 1, "last_at": ""},
        }
        session = PracticeSession([q1, q2, q3, q4], records, persist_records=False)

        assert [q["id"] for q in session.set_filter(filter_mode="all", type_filter=None)] == [1, 2, 3, 4]
        assert [q["id"] for q in session.set_filter(filter_mode="wrong")] == [2]
        assert [q["id"] for q in session.set_filter(filter_mode="unseen")] == [1, 4]
        assert [q["id"] for q in session.set_filter(filter_mode="unseen", type_filter="short")] == [4]
        assert [q["id"] for q in session.set_filter(filter_mode="all", type_filter="judge")] == [3]

        with pytest.raises(ValueError):
            session.set_filter(filter_mode="invalid_mode")
        with pytest.raises(ValueError):
            session.set_filter(type_filter="invalid_type")
        with pytest.raises(ValueError):
            session.set_filter(order_mode="invalid_order")

    def test_sequential_wrap_around_and_shrinking_unseen_pool(self):
        qs = [_mk_q(1, "顺序一"), _mk_q(2, "顺序二"), _mk_q(3, "顺序三")]
        session = PracticeSession(qs, {}, order_mode="sequential", persist_records=False)

        # Full sequential wrap-around: 1 -> 2 -> 3 -> 1 -> 2
        order = [session.pick_next()["id"] for _ in range(5)]
        assert order == [1, 2, 3, 1, 2]

        # Shrinking unseen pool: pick 1, submit -> leaves unseen pool -> next picks 2 -> submit -> picks 3 -> submit -> None
        unseen_session = PracticeSession(
            qs, {}, filter_mode="unseen", order_mode="sequential", persist_records=False
        )
        first = unseen_session.pick_next()
        assert first["id"] == 1
        unseen_session.submit_objective(["A"])

        second = unseen_session.pick_next()
        assert second["id"] == 2
        unseen_session.submit_objective(["A"])

        third = unseen_session.pick_next()
        assert third["id"] == 3
        unseen_session.submit_objective(["A"])

        assert unseen_session.pick_next() is None

    def test_weighted_mode_favors_unseen_and_wrong_over_mastered(self):
        q_mastered = _mk_q(1, "已彻底掌握题")
        q_wrong = _mk_q(2, "高频错题")
        q_unseen = _mk_q(3, "从未做过题")
        records = {
            qb._build_question_record_key(q_mastered): {"attempts": 10, "errors": 0, "streak": 10, "last_at": ""},
            qb._build_question_record_key(q_wrong): {"attempts": 6, "errors": 6, "streak": 0, "last_at": ""},
        }
        rng = random.Random(12345)
        counts = {1: 0, 2: 0, 3: 0}
        for _ in range(300):
            picked = weighted_random_pick([q_mastered, q_wrong, q_unseen], records, rng=rng)
            counts[picked["id"]] += 1
        assert counts[2] > counts[1] * 4
        assert counts[3] > counts[1] * 4

    def test_question_stats_rows_sorting(self):
        q1 = _mk_q(1, "一")
        q2 = _mk_q(2, "二")
        q3 = _mk_q(3, "三")
        records = {
            qb._build_question_record_key(q1): {"attempts": 4, "errors": 1, "streak": 2, "last_at": "2026-01-01T10:00:00"},
            qb._build_question_record_key(q2): {"attempts": 2, "errors": 2, "streak": 0, "last_at": "2026-01-01T11:00:00"},
        }
        session = PracticeSession([q1, q2, q3], records, persist_records=False)
        assert [r["id"] for r in session.question_stats_rows(only_attempted=True, sort_by="errors")] == [2, 1]
        assert [r["id"] for r in session.question_stats_rows(only_attempted=True, sort_by="attempts")] == [1, 2]
        assert [r["id"] for r in session.question_stats_rows(only_attempted=True, sort_by="error_rate")] == [2, 1]
        assert [r["id"] for r in session.question_stats_rows(only_attempted=True, sort_by="streak")] == [1, 2]


class TestScopedSessionReset:
    def test_reset_current_bank_records_resets_flags_and_preserves_other_bank(self):
        bank_a = [_mk_q(1, "当前题库一"), _mk_q(2, "当前题库二")]
        other_q = _mk_q(1, "另一题库的题目")

        records: dict = {}
        qb.update_record(records, other_q, False, persist=True)

        session = PracticeSession(bank_a, records, persist_records=True)
        session.jump_to(1)
        session.reveal_answer()
        session.submit_objective(["B"])  # wrong
        assert session.submitted is True
        assert session.answer_revealed is True
        assert session.overall_stats()["attempts"] == 1

        stats = session.reset_current_bank_records()
        assert stats["attempts"] == 0
        assert stats["errors"] == 0
        assert session.submitted is False
        assert session.answer_revealed is False

        # Other bank record remains intact!
        assert qb.get_record(records, other_q)["errors"] == 1
        assert qb.get_record(qb.load_records(), other_q)["errors"] == 1
