#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""刷题会话、重复题检测与加权抽题策略模块（纯标准库，桌面端与 Web Pyodide 共用）。"""

import random
import re

from .question_bank import (
    ensure_question_identity_fields,
    get_record,
    reset_records_for_questions,
    update_record,
)

_TYPE_LABELS = {
    "single": "单选题",
    "multi": "多选题",
    "judge": "判断题",
    "blank": "填空题",
    "short": "简答题",
}

_VALID_FILTER_MODES = ("all", "wrong", "unseen")
_VALID_ORDER_MODES = ("weighted", "sequential")
_VALID_TYPE_FILTERS = (None, "single", "multi", "judge", "blank", "short")
_UNSET = object()


def question_signature(q: dict) -> tuple[str, str, str]:
    """题目归一签名，用于重复题分组与近期重复题冷却规避。"""
    item = q or {}
    text = str(item.get("text", "") or "")
    text = re.sub(r"（\s*\d+\s*）\s*[_＿﹍]+", "（）", text)
    text = re.sub(r"[_＿﹍]+", "", text)
    text = re.sub(r"[\s，,。；;：:、（）()\[\]【】]+", "", text)

    options = item.get("options") or {}
    option_sig = []
    for k in sorted(options.keys()):
        v = re.sub(r"\s+", "", str(options.get(k, "") or ""))
        option_sig.append(f"{k}:{v}")

    return (str(item.get("type", "") or ""), text, "|".join(option_sig))


def compute_question_weight(rec: dict) -> float:
    """计算单道题的基础抽题权重（含连对 streak 掌握衰减，消除永久 errors>=5 烙印）。"""
    attempts = max(0, int((rec or {}).get("attempts", 0) or 0))
    errors = max(0, int((rec or {}).get("errors", 0) or 0))
    streak = max(0, int((rec or {}).get("streak", 0) or 0))

    # 基础权重
    weight = 1.0

    if attempts == 0:
        # 未做题目基础加权
        return weight + 2.0

    error_rate = errors / attempts

    # 错误次数加权（原始）
    err_count_bonus = 0.0
    if errors >= 5:
        err_count_bonus = 2.5
    elif errors >= 3:
        err_count_bonus = 1.0

    # 错误率加权（原始）
    err_rate_bonus = 0.0
    if error_rate > 0.5:
        err_rate_bonus = 3.0
    elif error_rate > 0.3:
        err_rate_bonus = 1.5

    # 掌握度衰减：连续答对逐步消除历史错题惩罚（streak>=3 时额外错误惩罚清零）
    if streak <= 0:
        decay = 1.0
    elif streak == 1:
        decay = 0.65
    elif streak == 2:
        decay = 0.30
    else:
        decay = 0.0

    weight += (err_count_bonus + err_rate_bonus) * decay

    # 对已稳定掌握（streak >= 3）的题目适度降温，保留复习保底权重 0.5
    if streak >= 3:
        weight = max(0.5, weight - 0.1 * (streak - 2))

    return weight


def weighted_random_pick(
    questions,
    records,
    *,
    exclude_ids=None,
    exclude_signatures=None,
    rng=None,
):
    """根据错误次数、错误率、连对掌握度与未做比例进行加权随机抽题。

    - 题库为空时安全返回 ``None``（不再抛出 IndexError）。
    - 每题仅查询一次 ``get_record``，消除冗余 3×N 查找。
    """
    if not questions:
        return None

    pool = list(questions)
    if exclude_ids or exclude_signatures:
        ex_ids = set(exclude_ids or ())
        ex_sigs = set(exclude_signatures or ())
        filtered = [
            q for q in pool
            if q.get("id") not in ex_ids
            and (not ex_sigs or question_signature(q) not in ex_sigs)
        ]
        if filtered:
            pool = filtered

    if len(pool) == 1:
        return pool[0]

    # 单次读取记录并计算权重，同时统计未做题索引
    weights = []
    unseen_indices = []
    for i, q in enumerate(pool):
        rec = get_record(records, q)
        if rec["attempts"] == 0:
            unseen_indices.append(i)
        weights.append(compute_question_weight(rec))

    # 动态提升未做题加权，保障全题库覆盖效率
    unseen_count = len(unseen_indices)
    total_count = len(pool)
    if 0 < unseen_count < total_count:
        boost = total_count / unseen_count
        for idx in unseen_indices:
            weights[idx] *= boost

    total_weight = sum(weights)
    if total_weight <= 0:
        return pool[0]

    sampler = rng if rng is not None else random
    r = sampler.uniform(0, total_weight)
    cumulative = 0.0
    for q, w in zip(pool, weights):
        cumulative += w
        if r <= cumulative:
            return q
    return pool[-1]


def _normalize_selected_options(selected) -> set[str]:
    if selected is None:
        return set()
    if isinstance(selected, str):
        raw = selected.strip().upper()
        return {ch for ch in raw if "A" <= ch <= "Z"}
    out = set()
    for item in selected:
        s = str(item or "").strip().upper()
        if len(s) == 1 and "A" <= s <= "Z":
            out.add(s)
        else:
            for ch in s:
                if "A" <= ch <= "Z":
                    out.add(ch)
    return out


def _format_answer_value(ans) -> str:
    if isinstance(ans, (list, tuple)):
        return "".join(str(x) for x in ans)
    if isinstance(ans, set):
        return "".join(sorted(str(x) for x in ans))
    return str(ans or "")


class PracticeSession:
    """桌面端（PyQt6）与 Web 端（Pyodide）共用的核心刷题会话状态机。"""

    def __init__(
        self,
        questions,
        records=None,
        *,
        filter_mode: str = "all",
        type_filter: str | None = None,
        order_mode: str = "weighted",
        recent_limit: int = 6,
        persist_records: bool = True,
        rng=None,
    ):
        self.questions: list[dict] = []
        self.by_id: dict = {}
        self._index_by_id: dict = {}
        self.records: dict = records if records is not None else {}
        self.current_question: dict | None = None
        self.submitted: bool = False
        self.answer_revealed: bool = False

        self.filter_mode: str = "all"
        self.type_filter: str | None = None
        self.order_mode: str = "weighted"
        self.recent_limit: int = max(1, int(recent_limit or 6))
        self.persist_records: bool = bool(persist_records)
        self._rng = rng

        self.recent_ids: list = []
        self.recent_signatures: list[tuple[str, str, str]] = []
        self.duplicate_groups: list[list] = []
        self.duplicate_sig_set: set[tuple[str, str, str]] = set()
        self._last_seq_pos: int = -1

        self.set_filter(
            filter_mode=filter_mode,
            type_filter=type_filter,
            order_mode=order_mode,
        )
        self.reload_questions(questions)

    @property
    def current(self) -> dict | None:
        """当前题目的便捷别名。"""
        return self.current_question

    def reload_questions(self, questions) -> None:
        """加载或替换当前会话题集，补齐稳定键并重建重复题分组。"""
        self.questions = list(questions or [])
        for idx, q in enumerate(self.questions, 1):
            if "id" not in q or q.get("id") is None:
                q["id"] = idx
            ensure_question_identity_fields(q)

        self.by_id = {q.get("id"): q for q in self.questions}
        self._index_by_id = {q.get("id"): i for i, q in enumerate(self.questions)}
        self.current_question = None
        self.submitted = False
        self.answer_revealed = False
        self.recent_ids = []
        self.recent_signatures = []
        self._last_seq_pos = -1
        self.refresh_duplicate_state()

    def refresh_duplicate_state(self) -> None:
        """重新扫描题集中的重复题分组（编辑题目后可调用刷新）。"""
        sig_map: dict[tuple[str, str, str], list] = {}
        for q in self.questions:
            sig_map.setdefault(question_signature(q), []).append(q.get("id"))

        groups = [ids for ids in sig_map.values() if len(ids) >= 2]
        groups.sort(key=lambda g: (-len(g), str(g[0])))
        self.duplicate_groups = groups
        self.duplicate_sig_set = {sig for sig, ids in sig_map.items() if len(ids) >= 2}

    def set_filter(
        self,
        *,
        filter_mode: str | None = None,
        type_filter=_UNSET,
        order_mode: str | None = None,
    ) -> list[dict]:
        """更新练习范围过滤与出题顺序，并返回过滤后的题目列表。"""
        if filter_mode is not None:
            fm = str(filter_mode).strip().lower()
            if fm not in _VALID_FILTER_MODES:
                raise ValueError(f"不支持的 filter_mode：{filter_mode!r}，可选 {_VALID_FILTER_MODES}")
            self.filter_mode = fm

        if type_filter is not _UNSET:
            tf = None if type_filter in (None, "", "all") else str(type_filter).strip().lower()
            if tf not in _VALID_TYPE_FILTERS:
                raise ValueError(f"不支持的 type_filter：{type_filter!r}，可选 {_VALID_TYPE_FILTERS}")
            self.type_filter = tf

        if order_mode is not None:
            om = str(order_mode).strip().lower()
            if om not in _VALID_ORDER_MODES:
                raise ValueError(f"不支持的 order_mode：{order_mode!r}，可选 {_VALID_ORDER_MODES}")
            self.order_mode = om

        self._last_seq_pos = -1
        return self.filtered_questions()

    def filtered_questions(self) -> list[dict]:
        """按当前 filter_mode 与 type_filter 返回候选题目列表。"""
        out = []
        for q in self.questions:
            if self.type_filter is not None and q.get("type") != self.type_filter:
                continue
            if self.filter_mode == "all":
                out.append(q)
                continue
            rec = get_record(self.records, q)
            if self.filter_mode == "unseen" and rec["attempts"] == 0:
                out.append(q)
            elif self.filter_mode == "wrong" and rec["errors"] > 0:
                out.append(q)
        return out

    def wrong_questions(self, *, only_unmastered: bool = False) -> list[dict]:
        """返回历史错题列表（only_unmastered=True 时过滤掉已连对>=3次掌握的题目）。"""
        out = []
        for q in self.questions:
            rec = get_record(self.records, q)
            if rec["errors"] <= 0:
                continue
            if only_unmastered and rec["streak"] >= 3:
                continue
            out.append(q)
        return out

    def get_question(self, qid) -> dict | None:
        """按题号查找题目（兼容 int 与数字字符串）。"""
        if qid in self.by_id:
            return self.by_id[qid]
        try:
            int_id = int(qid)
            if int_id in self.by_id:
                return self.by_id[int_id]
        except (TypeError, ValueError):
            pass
        str_id = str(qid)
        if str_id in self.by_id:
            return self.by_id[str_id]
        return None

    def get_current_record(self) -> dict:
        """获取当前题目的历史统计记录。"""
        if self.current_question is None:
            return {"attempts": 0, "errors": 0, "streak": 0, "last_at": ""}
        return get_record(self.records, self.current_question)

    def _record_visit(self, q: dict) -> None:
        qid = q.get("id")
        sig = question_signature(q)
        self.recent_ids.append(qid)
        if len(self.recent_ids) > self.recent_limit:
            self.recent_ids = self.recent_ids[-self.recent_limit:]
        self.recent_signatures.append(sig)
        if len(self.recent_signatures) > self.recent_limit:
            self.recent_signatures = self.recent_signatures[-self.recent_limit:]
        if qid in self._index_by_id:
            self._last_seq_pos = self._index_by_id[qid]

    def pick_next(self) -> dict | None:
        """抽取下一题（支持加权冷却去重与顺序遍历），无可用题时安全返回 None。"""
        self.submitted = False
        self.answer_revealed = False

        pool = self.filtered_questions()
        if not pool:
            self.current_question = None
            return None

        if len(pool) == 1:
            picked = pool[0]
        elif self.order_mode == "sequential":
            picked = self._pick_next_sequential(pool)
        else:
            picked = self._pick_next_weighted(pool)

        self.current_question = picked
        self._record_visit(picked)
        return picked

    def _pick_next_sequential(self, pool: list[dict]) -> dict:
        if self.current_question is not None:
            cur_id = self.current_question.get("id")
            for idx, q in enumerate(pool):
                if q.get("id") == cur_id:
                    return pool[(idx + 1) % len(pool)]

        # 若上一题已离开当前过滤池（例如 unseen 模式下刚做完），顺延到原序之后的第一题
        if self._last_seq_pos >= 0:
            for q in pool:
                if self._index_by_id.get(q.get("id"), -1) > self._last_seq_pos:
                    return q
        return pool[0]

    def _pick_next_weighted(self, pool: list[dict]) -> dict:
        # 1) 单题 + 重复题组双重冷却窗口（随题池规模自适应）
        window = min(self.recent_limit, max(1, len(pool) - 1))
        recent_id_set = set(self.recent_ids[-window:])
        recent_sig_set = set(self.recent_signatures[-window:])

        eligible = [
            q for q in pool
            if q.get("id") not in recent_id_set
            and question_signature(q) not in recent_sig_set
        ]

        # 2) 若全部落在完整冷却窗内，退一步只规避“紧邻上一题及其重复组”
        if not eligible and self.current_question is not None:
            cur_id = self.current_question.get("id")
            cur_sig = question_signature(self.current_question)
            eligible = [
                q for q in pool
                if q.get("id") != cur_id and question_signature(q) != cur_sig
            ]

        # 3) 若题池全为同签名重复题，退一步至少规避上一道题本身
        if not eligible and self.current_question is not None:
            cur_id = self.current_question.get("id")
            eligible = [q for q in pool if q.get("id") != cur_id]

        return weighted_random_pick(eligible or pool, self.records, rng=self._rng)

    def jump_to(self, qid) -> dict | None:
        """跳转到指定题号并重置当前题作答状态；题号不存在时返回 None。"""
        q = self.get_question(qid)
        if q is None:
            return None
        self.current_question = q
        self.submitted = False
        self.answer_revealed = False
        self._record_visit(q)
        return q

    def submit_objective(self, selected) -> dict:
        """客观题判分并记录，内置空题 / 重复提交 / 题型不匹配 / 无标准答案状态守卫。"""
        if self.current_question is None:
            return {
                "ok": False,
                "error": "no_current_question",
                "message": "当前没有正在作答的题目。",
            }

        q = self.current_question
        if self.submitted:
            return {
                "ok": False,
                "error": "already_submitted",
                "message": "本题已提交，请进入下一题。",
                "record": get_record(self.records, q),
            }

        if q.get("type") not in ("single", "multi", "judge"):
            return {
                "ok": False,
                "error": "not_objective",
                "message": "当前题目为主观题，请先显示答案再进行自评。",
            }

        selected_set = _normalize_selected_options(selected)
        if not selected_set:
            return {
                "ok": False,
                "error": "empty_selection",
                "message": "请先选择答案。",
            }

        raw_ans = q.get("answer")
        correct_set = _normalize_selected_options(raw_ans)
        if not correct_set:
            return {
                "ok": False,
                "error": "no_standard_answer",
                "message": "本题没有标准答案，暂无法自动判分。",
            }

        is_correct = selected_set == correct_set
        rec = update_record(self.records, q, is_correct, persist=self.persist_records)
        self.submitted = True
        return {
            "ok": True,
            "correct": bool(is_correct),
            "selected": sorted(selected_set),
            "answer": sorted(correct_set),
            "answer_text": "".join(sorted(correct_set)),
            "explanation": str(q.get("explanation", "") or ""),
            "record": dict(rec),
        }

    def reveal_answer(self) -> dict:
        """展示当前题目的参考答案与解析（幂等，带空题守卫）。"""
        if self.current_question is None:
            return {
                "ok": False,
                "error": "no_current_question",
                "message": "当前没有正在作答的题目。",
            }

        q = self.current_question
        self.answer_revealed = True
        return {
            "ok": True,
            "answer": _format_answer_value(q.get("answer")),
            "explanation": str(q.get("explanation", "") or ""),
        }

    def record_subjective(self, is_correct: bool) -> dict:
        """主观题记录自评结果，内置空题 / 重复提交 / 题型不匹配状态守卫。"""
        if self.current_question is None:
            return {
                "ok": False,
                "error": "no_current_question",
                "message": "当前没有正在作答的题目。",
            }

        q = self.current_question
        if self.submitted:
            return {
                "ok": False,
                "error": "already_submitted",
                "message": "本题已记录自评，请进入下一题。",
                "record": get_record(self.records, q),
            }

        if q.get("type") not in ("blank", "short"):
            return {
                "ok": False,
                "error": "not_subjective",
                "message": "当前题目为客观题，请使用客观题提交接口。",
            }

        self.answer_revealed = True
        flag = bool(is_correct)
        rec = update_record(self.records, q, flag, persist=self.persist_records)
        self.submitted = True
        return {
            "ok": True,
            "correct": flag,
            "answer": _format_answer_value(q.get("answer")),
            "explanation": str(q.get("explanation", "") or ""),
            "record": dict(rec),
        }

    def overall_stats(self) -> dict:
        """汇总当前题库的整体作答进度与正确率统计。"""
        total = len(self.questions)
        attempted = 0
        wrong_count = 0
        mastered = 0
        total_attempts = 0
        total_errors = 0

        for q in self.questions:
            rec = get_record(self.records, q)
            attempts = rec["attempts"]
            errors = rec["errors"]
            streak = rec["streak"]
            if attempts > 0:
                attempted += 1
                if errors == 0 or streak >= 3:
                    mastered += 1
            if errors > 0:
                wrong_count += 1
            total_attempts += attempts
            total_errors += errors

        accuracy = (1.0 - total_errors / total_attempts) * 100.0 if total_attempts > 0 else 0.0
        error_rate = (total_errors / total_attempts) * 100.0 if total_attempts > 0 else 0.0
        return {
            "total": total,
            "attempted": attempted,
            "unseen": total - attempted,
            "wrong_count": wrong_count,
            "mastered": mastered,
            "attempts": total_attempts,
            "errors": total_errors,
            "accuracy": round(accuracy, 1),
            "error_rate": round(error_rate, 1),
            "duplicate_groups": len(self.duplicate_groups),
            "duplicate_questions": sum(len(g) for g in self.duplicate_groups),
        }

    def question_stats_rows(self, *, only_attempted: bool = False, sort_by: str = "id") -> list[dict]:
        """返回逐题作答统计表数据，支持筛选已作答题与多种排序方式。"""
        rows = []
        for q in self.questions:
            rec = get_record(self.records, q)
            attempts = rec["attempts"]
            errors = rec["errors"]
            streak = rec["streak"]
            if only_attempted and attempts <= 0:
                continue
            q_type = str(q.get("type", "") or "")
            error_rate = (errors / attempts * 100.0) if attempts > 0 else 0.0
            rows.append({
                "id": q.get("id"),
                "source_no": q.get("source_no"),
                "type": q_type,
                "type_label": _TYPE_LABELS.get(q_type, q_type),
                "attempts": attempts,
                "errors": errors,
                "streak": streak,
                "last_at": rec["last_at"],
                "error_rate": round(error_rate, 1),
                "text": str(q.get("text", "") or "").replace("\n", " ").strip(),
            })

        def _id_sort_val(row):
            try:
                return (0, int(row["id"]))
            except (TypeError, ValueError):
                return (1, str(row["id"]))

        if sort_by == "attempts":
            rows.sort(key=lambda r: (-r["attempts"], -r["errors"], _id_sort_val(r)))
        elif sort_by == "errors":
            rows.sort(key=lambda r: (-r["errors"], -r["attempts"], _id_sort_val(r)))
        elif sort_by == "error_rate":
            rows.sort(key=lambda r: (-r["error_rate"], -r["attempts"], _id_sort_val(r)))
        elif sort_by == "streak":
            rows.sort(key=lambda r: (-r["streak"], -r["attempts"], _id_sort_val(r)))
        else:
            rows.sort(key=_id_sort_val)
        return rows

    def reset_current_bank_records(self) -> dict:
        """仅重置当前题库的做题记录（绝不影响其他题库），并同步复位当前题提交状态。"""
        reset_records_for_questions(
            self.records,
            self.questions,
            persist=self.persist_records,
        )
        self.submitted = False
        self.answer_revealed = False
        return self.overall_stats()


__all__ = [
    "PracticeSession",
    "compute_question_weight",
    "question_signature",
    "weighted_random_pick",
]
