#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""题目规范化、手动编辑解析与答案格式化模块（仅使用标准库，Pyodide 安全）。"""

import re

OPTION_LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
_FULLWIDTH_UPPER = "".join(chr(ord("Ａ") + i) for i in range(26))
_FULLWIDTH_LOWER = "".join(chr(ord("ａ") + i) for i in range(26))
_LETTER_TRANSLATION = str.maketrans(
    _FULLWIDTH_UPPER + _FULLWIDTH_LOWER,
    OPTION_LETTERS + OPTION_LETTERS.lower(),
)

VALID_QUESTION_TYPES = ("single", "multi", "judge", "blank", "short")

TYPE_LABELS = {
    "single": "单选题",
    "multi": "多选题",
    "judge": "判断题",
    "blank": "填空题",
    "short": "简答题",
}

_TYPE_ALIASES = {
    "single": "single",
    "单选": "single",
    "单选题": "single",
    "单项选择题": "single",
    "multi": "multi",
    "multiple": "multi",
    "多选": "multi",
    "多选题": "multi",
    "多项选择题": "multi",
    "judge": "judge",
    "boolean": "judge",
    "tf": "judge",
    "判断": "judge",
    "判断题": "judge",
    "是非题": "judge",
    "blank": "blank",
    "fill": "blank",
    "填空": "blank",
    "填空题": "blank",
    "short": "short",
    "essay": "short",
    "qa": "short",
    "简答": "short",
    "简答题": "short",
    "问答": "short",
    "问答题": "short",
    "论述": "short",
    "论述题": "short",
    "主观题": "short",
}

_JUDGE_TRUE_EXACT = {"正确", "对", "是", "√", "T", "TRUE", "Y", "YES"}
_JUDGE_FALSE_EXACT = {"错误", "错", "否", "不正确", "×", "✕", "F", "FALSE", "N", "NO"}
_JUDGE_TRUE_WORDS = ("正确", "对", "是", "√")
_JUDGE_FALSE_WORDS = ("不正确", "错误", "错", "否", "×", "✕")

_OPTION_LINE_RE = re.compile(r"^([A-ZＡ-Ｚ])(?:\s*[.、．:：\)）\-]\s*|\s+)(.*)$")


def _normalize_ascii_letters(text: str) -> str:
    """将全角英文字母转为半角并转大写。"""
    return str(text or "").translate(_LETTER_TRANSLATION).upper()


def _is_judge_options_map(options: dict) -> bool:
    if set(options.keys()) != {"A", "B"}:
        return False
    a = str(options.get("A", "") or "")
    b = str(options.get("B", "") or "")
    has_true_a = any(w in a for w in _JUDGE_TRUE_WORDS) and not any(w in a for w in _JUDGE_FALSE_WORDS)
    has_false_a = any(w in a for w in _JUDGE_FALSE_WORDS)
    has_true_b = any(w in b for w in _JUDGE_TRUE_WORDS) and not any(w in b for w in _JUDGE_FALSE_WORDS)
    has_false_b = any(w in b for w in _JUDGE_FALSE_WORDS)
    return (has_true_a and has_false_b) or (has_false_a and has_true_b)


def _infer_choice_letters(raw_text: str, options: dict) -> list[str]:
    """从手动输入的文本中解析/反推有序去重的选项字母列表（支持 A–Z）。"""
    valid_keys = sorted(
        _normalize_ascii_letters(k).strip()
        for k in (options or {}).keys()
        if _normalize_ascii_letters(k).strip() in OPTION_LETTERS
    )
    if not valid_keys:
        return []
    valid_set = set(valid_keys)

    text = str(raw_text or "").strip()
    if not text:
        return []

    normalized = _normalize_ascii_letters(text)
    stripped_seps = re.sub(r"[\s,，、;；/\\+&\.．]+", "", normalized)

    # 1) 纯选项字母输入（如 "CA"、"a, c"、"A B J"）：所有字符均是有效选项键
    if stripped_seps and all(ch in valid_set for ch in stripped_seps):
        return sorted(set(stripped_seps))

    # 2) 判断题语义匹配（如 "正确" / "错误" / "T" / "F"）
    if len(options) == 2:
        upper_compact = re.sub(r"\s+", "", normalized)
        is_true_input = upper_compact in _JUDGE_TRUE_EXACT or (
            any(w in text for w in _JUDGE_TRUE_WORDS)
            and not any(w in text for w in _JUDGE_FALSE_WORDS)
        )
        is_false_input = upper_compact in _JUDGE_FALSE_EXACT or any(
            w in text for w in _JUDGE_FALSE_WORDS
        )
        if is_true_input or is_false_input:
            for k in valid_keys:
                opt = str(options.get(k, "") or "").strip()
                opt_is_false = any(w in opt for w in _JUDGE_FALSE_WORDS)
                opt_is_true = any(w in opt for w in _JUDGE_TRUE_WORDS) and not opt_is_false
                if is_true_input and opt_is_true:
                    return [k]
                if is_false_input and opt_is_false:
                    return [k]

    # 3) 选项内容文本精确匹配 / 子串反推（避免单个无效字母如 "E" 误命中 "Elephant"）
    lowered = text.lower()
    exact_matches = [
        k for k in valid_keys if str(options.get(k, "") or "").strip().lower() == lowered
    ]
    if exact_matches:
        return sorted(set(exact_matches))

    if not re.fullmatch(r"[a-zA-Z]", text):
        sub_matches = []
        for k in valid_keys:
            opt = str(options.get(k, "") or "").strip()
            if opt and (opt.lower() in lowered or (len(lowered) >= 2 and lowered in opt.lower())):
                sub_matches.append(k)
        if sub_matches:
            return sorted(set(sub_matches))

    # 4) 兜底：从带前缀说明的输入中提取合法选项字母（如 "答案：AC" / "选 B"）
    extracted = sorted({ch for ch in re.findall(r"[A-Z]", normalized) if ch in valid_set})
    return extracted


def format_answer_text(answer_value) -> str:
    """将答案值统一格式化为可展示字符串。"""
    if isinstance(answer_value, (list, tuple)):
        return "".join(str(x) for x in answer_value)
    if isinstance(answer_value, set):
        return "".join(sorted(str(x) for x in answer_value))
    return str(answer_value or "")


def parse_manual_answer_for_question(question, raw_text, target_type=None, options_override=None):
    """按题型校验并解析手动输入答案。

    客观题（single / multi / judge）支持 A–Z 全部选项，并返回排序去重后的字母列表。
    """
    q = question or {}
    q_type = target_type or q.get("type")
    text = str(raw_text or "").strip()

    if q_type in ("blank", "short"):
        if not text:
            return None, "主观题答案不能为空。"
        return text, None

    raw_options = options_override if options_override is not None else (q.get("options") or {})
    options = {
        _normalize_ascii_letters(k).strip(): str(v or "")
        for k, v in raw_options.items()
        if _normalize_ascii_letters(k).strip() in OPTION_LETTERS
    }
    if not options:
        return None, "该题没有可用选项，无法按客观题规则修改。"

    letters = _infer_choice_letters(text, options)

    if q_type in ("single", "judge"):
        if len(letters) != 1:
            label = "判断" if q_type == "judge" else "单选"
            return None, f"该题为{label}题，请输入 1 个有效选项字母（如 A）。"
        return sorted(set(letters)), None

    if q_type == "multi":
        if not letters:
            return None, "多选题请输入至少 1 个有效选项字母（如 AC）。"
        return sorted(set(letters)), None

    return None, "暂不支持该题型的答案编辑。"


def format_options_for_edit(options) -> str:
    """把选项字典转成多行可编辑文本。"""
    opt = options or {}
    lines = []
    for k in sorted(opt.keys()):
        lines.append(f'{k}: {opt.get(k, "")}')
    return "\n".join(lines)


def parse_manual_options_text(raw_text):
    """解析手动输入的选项文本（支持 A–Z，要求选项字母后带有显式分隔符或空白）。

    合法示例：``A: 选项内容``、``A. 选项内容``、``A、选项内容``、``A) 选项内容``、``A 选项内容``。
    无分隔符的普通单词（如 ``Apple``）不会被误判为 ``A: pple``。
    """
    lines = [line.strip() for line in str(raw_text or "").splitlines() if line.strip()]
    if not lines:
        return {}, "请先输入选项，格式如：A: 选项内容"

    out = {}
    for line in lines:
        m = _OPTION_LINE_RE.match(line)
        if not m:
            return {}, f"选项格式错误：{line}（示例：A: 选项内容）"
        letter = _normalize_ascii_letters(m.group(1))
        text = m.group(2).strip()
        if not text:
            return {}, f"选项 {letter} 内容不能为空。"
        out[letter] = text

    if len(out) < 2:
        return {}, "客观题至少需要 2 个选项。"

    return dict(sorted(out.items())), None


def _normalize_options_dict(raw_options) -> dict[str, str]:
    """将 dict 或 list 形式的选项规整为按 A–Z 排序的字典。"""
    out = {}
    if isinstance(raw_options, dict):
        for k, v in raw_options.items():
            key = _normalize_ascii_letters(k).strip()
            if len(key) == 1 and key in OPTION_LETTERS:
                out[key] = str(v or "").strip()
    elif isinstance(raw_options, (list, tuple)):
        for idx, item in enumerate(raw_options):
            s = str(item or "").strip()
            if not s:
                continue
            m = _OPTION_LINE_RE.match(s)
            if m:
                key = _normalize_ascii_letters(m.group(1))
                val = m.group(2).strip()
            elif idx < len(OPTION_LETTERS):
                key = OPTION_LETTERS[idx]
                val = s
            else:
                continue
            if val:
                out[key] = val
    return dict(sorted(out.items()))


def normalize_question(q: dict, idx: int = 1) -> dict:
    """将任意题目字典规范化为统一 Canonical Schema（保留原有扩展元数据键）。

    规范字段：
    ``id`` (int), ``source_no`` (int | None), ``type`` (single/multi/judge/blank/short),
    ``text`` (str), ``options`` (dict[str, str]), ``answer`` (list[str] | str), ``explanation`` (str).
    """
    src = dict(q) if isinstance(q, dict) else {}

    # id
    raw_id = src.get("id")
    try:
        qid = int(raw_id) if raw_id is not None and str(raw_id).strip() != "" else int(idx)
    except (TypeError, ValueError):
        qid = int(idx)
    if qid <= 0:
        qid = int(idx)

    # source_no
    raw_src_no = src.get("source_no")
    source_no = None
    if raw_src_no is not None and str(raw_src_no).strip() != "":
        try:
            source_no = int(raw_src_no)
        except (TypeError, ValueError):
            source_no = None

    # text & explanation
    text = str(src.get("text") if src.get("text") is not None else src.get("question", "") or "").strip()
    explanation = str(src.get("explanation", "") or "").strip()

    # options
    options = _normalize_options_dict(src.get("options"))

    # type
    raw_type = str(src.get("type", "") or "").strip()
    q_type = _TYPE_ALIASES.get(raw_type) or _TYPE_ALIASES.get(raw_type.lower())

    raw_answer = src.get("answer")

    if not q_type:
        if options:
            if _is_judge_options_map(options):
                q_type = "judge"
            else:
                inferred_preview = _infer_choice_letters(
                    format_answer_text(raw_answer), options
                )
                q_type = "multi" if len(inferred_preview) > 1 else "single"
        else:
            q_type = "short"

    if q_type == "judge" and not options:
        options = {"A": "正确", "B": "错误"}

    # answer
    if q_type in ("single", "multi", "judge"):
        if isinstance(raw_answer, (list, tuple, set)):
            tokens = []
            for item in raw_answer:
                s = _normalize_ascii_letters(item).strip()
                if len(s) == 1 and s in OPTION_LETTERS:
                    tokens.append(s)
                else:
                    tokens.extend(_infer_choice_letters(str(item), options))
            if options:
                valid_set = set(options.keys())
                filtered = [ch for ch in tokens if ch in valid_set]
                answer = sorted(set(filtered)) if filtered else sorted(set(tokens))
            else:
                answer = sorted(set(tokens))
        else:
            ans_str = str(raw_answer or "").strip()
            if options:
                answer = _infer_choice_letters(ans_str, options)
            else:
                answer = sorted(set(re.findall(r"[A-Z]", _normalize_ascii_letters(ans_str))))
    else:
        if isinstance(raw_answer, (list, tuple)):
            answer = "\n".join(str(x).strip() for x in raw_answer if str(x).strip()).strip()
        else:
            answer = str(raw_answer or "").strip()
        if not options:
            options = {}

    src["id"] = qid
    src["source_no"] = source_no
    src["type"] = q_type
    src["text"] = text
    src["options"] = options
    src["answer"] = answer
    src["explanation"] = explanation
    return src


__all__ = [
    "OPTION_LETTERS",
    "TYPE_LABELS",
    "VALID_QUESTION_TYPES",
    "format_answer_text",
    "format_options_for_edit",
    "normalize_question",
    "parse_manual_answer_for_question",
    "parse_manual_options_text",
]
