# -*- coding: utf-8 -*-
"""网页版胶合层：以 JSON 字符串为接口，把 srh.core（src/core 副本）统一暴露给前端 JS。

运行于 Pyodide 中（同时也兼容标准 CPython 单元测试环境）。
通过 ``CallbackStorageBackend`` + ``set_storage_backend`` 将做题记录与手动修改
安全桥接到浏览器 ``localStorage``（兼容 v5.x 的 ``srh_web_records`` / ``srh_web_edits``），
在隐私模式或配额耗尽时自动降级到内存存储，绝不抛出未捕获异常。
"""

from __future__ import annotations

import base64
import copy
import json
import os
import re
from typing import Any

try:
    import js  # type: ignore[import-not-found]
except ImportError:
    js = None

from srh.core.parser import (
    deduplicate_questions,
    diagnose_questions,
    export_questions_to_json,
    export_questions_to_markdown,
    export_questions_to_text,
    mask_blank_question_text,
    parse_bytes,
    parse_text,
)
from srh.core.question import (
    TYPE_LABELS,
    VALID_QUESTION_TYPES,
    format_answer_text,
    format_options_for_edit,
    normalize_question,
    parse_manual_answer_for_question,
    parse_manual_options_text,
)
from srh.core.question_bank import (
    CallbackStorageBackend,
    apply_manual_question_edits,
    delete_manual_question_edit,
    ensure_question_identity_fields,
    get_record,
    load_manual_question_edits,
    load_records,
    save_manual_question_edits,
    save_records,
    set_storage_backend,
    upsert_manual_question_edit,
)
from srh.core.session import PracticeSession

_KEY_MAP = {
    "records": "srh_web_records",
    "edits": "srh_web_edits",
    "state": "srh_web_state",
    "workspaces": "srh_web_workspaces",
}

_TYPE_SHORT = {
    "single": "单选",
    "multi": "多选",
    "judge": "判断",
    "blank": "填空",
    "short": "简答",
}

_STORAGE_KEEP_META_KEYS = (
    "_base_key",
    "_record_key",
    "_orig_type",
    "_orig_text",
    "_orig_options",
    "_orig_answer",
    "_orig_explanation",
)

_memory_store: dict[str, Any] = {}
_storage_warning: str = ""


def _resolve_ls_key(name: str) -> str:
    return _KEY_MAP.get(name, f"srh_web_{name}")


def _bridge_load(name: str):
    key = _resolve_ls_key(name)
    if js is not None:
        try:
            ls = getattr(js, "localStorage", None)
            if ls is not None:
                raw = ls.getItem(key)
                if raw is not None and raw != "":
                    parsed = json.loads(str(raw))
                    _memory_store[key] = copy.deepcopy(parsed)
                    return parsed
        except Exception:
            pass
    if key in _memory_store:
        return copy.deepcopy(_memory_store[key])
    return None


def _bridge_save(name: str, data) -> None:
    global _storage_warning
    key = _resolve_ls_key(name)
    _memory_store[key] = copy.deepcopy(data)
    if js is not None:
        try:
            ls = getattr(js, "localStorage", None)
            if ls is not None:
                ls.setItem(key, json.dumps(data, ensure_ascii=False))
                _storage_warning = ""
        except Exception as exc:
            _storage_warning = f"浏览器本地存储受限，当前更改已暂存在内存中（{exc}）"


def _bridge_delete(name: str) -> None:
    key = _resolve_ls_key(name)
    _memory_store.pop(key, None)
    if js is not None:
        try:
            ls = getattr(js, "localStorage", None)
            if ls is not None:
                ls.removeItem(key)
        except Exception:
            pass


set_storage_backend(CallbackStorageBackend(_bridge_load, _bridge_save, _bridge_delete))

_state: dict[str, Any] = {
    "title": "",
    "session": None,
}


def _as_bool(value: Any, default: bool = False) -> bool:
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    s = str(value).strip().lower()
    if s in ("1", "true", "yes", "on"):
        return True
    if s in ("0", "false", "no", "off", ""):
        return False
    return default


def _json_dumps(payload: Any) -> str:
    return json.dumps(payload, ensure_ascii=False)


def _count_types(questions: list[dict]) -> dict[str, int]:
    counts = {t: 0 for t in VALID_QUESTION_TYPES}
    for q in questions:
        t = str(q.get("type", "") or "")
        if t in counts:
            counts[t] += 1
        elif t:
            counts[t] = counts.get(t, 0) + 1
    return counts


def _summarize_diagnostics(diagnostics: list[dict]) -> dict[str, int]:
    errors = 0
    warnings = 0
    ok_count = 0
    for item in diagnostics:
        sev = item.get("severity")
        if sev == "error":
            errors += 1
        elif sev == "warning":
            warnings += 1
        else:
            ok_count += 1
    return {"errors": errors, "warnings": warnings, "ok": ok_count}


def _record_view(rec: dict | None) -> dict[str, Any]:
    r = rec or {}
    return {
        "attempts": int(r.get("attempts", 0) or 0),
        "errors": int(r.get("errors", 0) or 0),
        "streak": int(r.get("streak", 0) or 0),
        "last_at": str(r.get("last_at", "") or ""),
    }


def _serialize_question_for_storage(q: dict) -> dict[str, Any]:
    """保留规范字段与稳定身份元数据，便于写入浏览器 IndexedDB 后无缝衔接历史记录。"""
    ans = q.get("answer")
    out: dict[str, Any] = {
        "id": q.get("id"),
        "source_no": q.get("source_no"),
        "type": str(q.get("type", "short") or "short"),
        "text": str(q.get("text", "") or ""),
        "options": {str(k): str(v) for k, v in (q.get("options") or {}).items()},
        "answer": list(ans) if isinstance(ans, list) else str(ans or ""),
        "explanation": str(q.get("explanation", "") or ""),
    }
    for meta_key in _STORAGE_KEEP_META_KEYS:
        if meta_key in q:
            val = q[meta_key]
            if isinstance(val, dict):
                out[meta_key] = dict(val)
            elif isinstance(val, list):
                out[meta_key] = list(val)
            else:
                out[meta_key] = val
    return out


def _compute_type_breakdown(session: PracticeSession) -> list[dict[str, Any]]:
    stats_map: dict[str, dict[str, Any]] = {}
    for q in session.questions:
        t = str(q.get("type", "short") or "short")
        bucket = stats_map.setdefault(
            t,
            {
                "type": t,
                "label": TYPE_LABELS.get(t, t),
                "short_label": _TYPE_SHORT.get(t, t),
                "total": 0,
                "attempted": 0,
                "mastered": 0,
                "wrong": 0,
            },
        )
        rec = get_record(session.records, q)
        attempts = int(rec.get("attempts", 0) or 0)
        errors = int(rec.get("errors", 0) or 0)
        streak = int(rec.get("streak", 0) or 0)
        bucket["total"] += 1
        if attempts > 0:
            bucket["attempted"] += 1
            if errors == 0 or streak >= 3:
                bucket["mastered"] += 1
        if errors > 0:
            bucket["wrong"] += 1

    ordered: list[dict[str, Any]] = []
    for t in VALID_QUESTION_TYPES:
        if t in stats_map:
            b = stats_map[t]
            total = b["total"]
            b["mastery_pct"] = round(b["mastered"] / total * 100.0, 1) if total > 0 else 0.0
            b["attempted_pct"] = round(b["attempted"] / total * 100.0, 1) if total > 0 else 0.0
            ordered.append(b)
    for t, b in stats_map.items():
        if t not in VALID_QUESTION_TYPES:
            total = b["total"]
            b["mastery_pct"] = round(b["mastered"] / total * 100.0, 1) if total > 0 else 0.0
            b["attempted_pct"] = round(b["attempted"] / total * 100.0, 1) if total > 0 else 0.0
            ordered.append(b)
    return ordered


def _dump_question(q: dict, session: PracticeSession) -> dict[str, Any]:
    q_type = str(q.get("type", "short") or "short")
    raw_text = str(q.get("text", "") or "")
    display_text = raw_text
    if q_type == "blank":
        display_text = mask_blank_question_text(raw_text, format_answer_text(q.get("answer")))

    edits = load_manual_question_edits()
    base_key = q.get("_base_key", "")
    options = q.get("options") or {}
    sorted_options = {k: str(options[k]) for k in sorted(options.keys())}
    rec = get_record(session.records, q)
    filtered = session.filtered_questions()
    seq_pos = 0
    for idx, item in enumerate(filtered, 1):
        if item.get("id") == q.get("id"):
            seq_pos = idx
            break

    return {
        "ok": True,
        "id": q.get("id"),
        "source_no": q.get("source_no"),
        "type": q_type,
        "type_name": _TYPE_SHORT.get(q_type, q_type),
        "type_label": TYPE_LABELS.get(q_type, q_type),
        "text": raw_text,
        "display_text": str(display_text or raw_text),
        "options": sorted_options,
        "has_answer": bool(q.get("answer")),
        "explanation": str(q.get("explanation", "") or ""),
        "record": _record_view(rec),
        "edited": bool(base_key and base_key in edits),
        "matching_count": len(filtered),
        "total": len(session.questions),
        "seq_index": seq_pos,
    }


def _build_demo_questions() -> list[dict[str, Any]]:
    raw_items = [
        {
            "id": 1,
            "source_no": 1,
            "type": "single",
            "text": "关于间隔重复（Spaced Repetition）与遗忘曲线的复习策略，以下哪项说法最符合认知规律？",
            "options": {
                "A": "考试前一天连续通宵重复阅读 10 遍，长期保持率最高",
                "B": "在即将遗忘的时间节点进行多次分散回忆，比集中填鸭更利于长期记忆",
                "C": "只要做错过的题目就应该永久高频重复，即使连续答对多次也不能降低频率",
                "D": "阅读标准答案比闭卷尝试回忆更能强化记忆提取路径",
            },
            "answer": ["B"],
            "explanation": "分散练习（Spacing Effect）与提取练习（Testing Effect）共同作用，在接近遗忘阈值时主动回忆可显著延缓遗忘并提升长期提取效率。",
        },
        {
            "id": 2,
            "source_no": 2,
            "type": "multi",
            "text": "以下哪些方法被学习科学研究证实能够有效提升刷题与背诵效率？（多选）",
            "options": {
                "A": "先闭卷尝试回忆，再核对参考答案与解析",
                "B": "只反复用荧光笔划线，不进行自我检测",
                "C": "针对错题集中复盘，并在连续答对后逐步拉长复习间隔",
                "D": "将不同章节或题型适度穿插练习，避免机械死记选项位置",
            },
            "answer": ["A", "C", "D"],
            "explanation": "主动回忆（A）、错题定向巩固（C）与穿插练习（D）均为高效学习策略；单纯划线重读（B）容易产生“流畅度错觉”。",
        },
        {
            "id": 3,
            "source_no": 3,
            "type": "judge",
            "text": "二分查找（Binary Search）要求待查找序列有序且支持按索引随机访问，其最坏情况下的时间复杂度为 O(log n)。",
            "options": {
                "A": "正确",
                "B": "错误",
            },
            "answer": ["A"],
            "explanation": "每轮比较可将搜索区间减半，对于长度为 n 的有序数组，最多需要 ⌊log₂n⌋ + 1 次比较，时间复杂度为 O(log n)。",
        },
        {
            "id": 4,
            "source_no": 4,
            "type": "blank",
            "text": "在 HTTP 协议常见状态码中，表示“请求的资源未找到”的是 ______，表示“服务器内部错误”的是 ______。",
            "options": {},
            "answer": "（1）404；（2）500",
            "explanation": "4xx 代表客户端错误（404 Not Found），5xx 代表服务端错误（500 Internal Server Error）。",
        },
        {
            "id": 5,
            "source_no": 5,
            "type": "short",
            "text": "简述在本地浏览器中解析并保存题库（离线/纯前端模式）相比于上传到云端服务器的主要优势。",
            "options": {},
            "answer": "（1）隐私安全：个人整理的学习资料、题库文档与错题记录全部保留在本地设备，不经过第三方服务器；\n（2）零账号门槛：无需注册登录即可随时导入练习，响应迅速；\n（3）数据可控：支持随时导出错题本或备份文件，不依赖远端服务可用性。",
            "explanation": "SuperReciteHelper 网页版通过浏览器端 WebAssembly 运行核心解析与刷题引擎，并使用 IndexedDB/localStorage 本地持久化。",
        },
    ]
    out: list[dict[str, Any]] = []
    for idx, item in enumerate(raw_items, 1):
        norm = normalize_question(item, idx=idx)
        ensure_question_identity_fields(norm)
        out.append(norm)
    return out


def api_demo_sample_bank() -> str:
    """按需返回 5 题全题型通用示例题库（仅在用户主动点击体验按钮时使用）。"""
    questions = _build_demo_questions()
    return _json_dumps({
        "ok": True,
        "title": "体验示例题库（5 题全题型）",
        "questions": [_serialize_question_for_storage(q) for q in questions],
        "type_counts": _count_types(questions),
    })


def _prepare_questions_payload(
    raw_questions: list[dict],
    title: str,
    deduplicate: bool = True,
    filename: str = "",
) -> dict[str, Any]:
    normalized: list[dict] = []
    for idx, q in enumerate(raw_questions, 1):
        if not isinstance(q, dict):
            continue
        item = normalize_question(q, idx=idx)
        normalized.append(item)

    removed_duplicates = 0
    if deduplicate and normalized:
        normalized, removed_duplicates = deduplicate_questions(normalized)

    for idx, q in enumerate(normalized, 1):
        q["id"] = idx
        ensure_question_identity_fields(q)

    diagnostics = diagnose_questions(normalized)
    return {
        "ok": True,
        "title": title or "未命名题库",
        "filename": filename,
        "total": len(normalized),
        "questions": [_serialize_question_for_storage(q) for q in normalized],
        "diagnostics": diagnostics,
        "diagnostic_summary": _summarize_diagnostics(diagnostics),
        "removed_duplicates": int(removed_duplicates),
        "type_counts": _count_types(normalized),
    }


def api_parse_file_bytes(b64_data: str, filename: str, deduplicate: bool = True) -> str:
    """在浏览器 Pyodide 内本地解析 .txt / .docx / .md / .json 文件字节流。"""
    fname = str(filename or "").strip()
    if not fname:
        return _json_dumps({"ok": False, "error": "缺少文件名，无法识别题库格式。"})
    if not b64_data:
        return _json_dumps({"ok": False, "error": f"文件「{fname}」内容为空。"})

    try:
        raw_bytes = base64.b64decode(b64_data)
    except Exception as exc:
        return _json_dumps({"ok": False, "error": f"文件编码解码失败：{exc}"})

    try:
        parsed = parse_bytes(raw_bytes, fname)
    except Exception as exc:
        return _json_dumps({"ok": False, "error": f"解析「{fname}」失败：{exc}"})

    if not parsed:
        return _json_dumps({
            "ok": False,
            "error": f"未能从「{fname}」中识别出有效题目，请检查文档格式或题号排版。",
        })

    stem = os.path.splitext(os.path.basename(fname))[0] or "导入题库"
    do_dedup = _as_bool(deduplicate, default=True)
    payload = _prepare_questions_payload(parsed, title=stem, deduplicate=do_dedup, filename=fname)
    return _json_dumps(payload)


_MD_HEADING_RE = re.compile(r"(?m)^\s*#{1,6}\s+\S")
_MD_QUOTE_RE = re.compile(r"(?m)^\s*>\s+\S")
_MD_LIST_ITEM_RE = re.compile(
    r"(?m)^\s*[-*+]\s+(?:[A-ZＡ-Ｚ][.、．,，\)）:：]|\d{1,4}[.、．\)]|"
    r"\*\*?(?:正确|参考|标准)?答案|\*\*?解析|(?:正确|参考|标准)?答案|解析|详解)"
)
_MD_BOLD_LABEL_RE = re.compile(r"\*\*(?:(?:正确|参考|标准)?答案|答案解析|解析|详解)\*\*")
_MD_FENCE_RE = re.compile(r"(?m)^\s*(?:```|~~~)")
_MD_TABLE_RE = re.compile(r"(?m)^\s*\|[^\n]+\|\s*\n\s*\|[\s:|-]+\|\s*$")


def _looks_like_markdown(text: str) -> bool:
    return bool(
        _MD_HEADING_RE.search(text)
        or _MD_QUOTE_RE.search(text)
        or _MD_LIST_ITEM_RE.search(text)
        or _MD_BOLD_LABEL_RE.search(text)
        or _MD_FENCE_RE.search(text)
        or _MD_TABLE_RE.search(text)
    )


def _looks_like_json_payload(text: str) -> bool:
    stripped = text.strip()
    if not (
        (stripped.startswith("{") and stripped.endswith("}"))
        or (stripped.startswith("[") and stripped.endswith("]"))
    ):
        return False
    try:
        obj = json.loads(stripped)
        return isinstance(obj, (dict, list))
    except Exception:
        return False


def api_parse_text(raw_text: str, title: str = "粘贴导入题库", deduplicate: bool = True) -> str:
    """解析直接粘贴的纯文本 / Markdown / JSON 题库（自动识别格式并保持干净题库标题）。"""
    text = str(raw_text or "").strip()
    if not text:
        return _json_dumps({"ok": False, "error": "粘贴内容为空。"})

    raw_title = str(title or "").strip() or "粘贴导入题库"
    stem, ext = os.path.splitext(raw_title)
    ext_lower = ext.lower()
    if ext_lower in (".md", ".markdown", ".txt", ".json") and stem.strip():
        clean_title = stem.strip()
    else:
        clean_title = raw_title

    if ext_lower == ".json" or _looks_like_json_payload(text):
        source_name = f"{clean_title}.json"
    elif ext_lower in (".md", ".markdown") or _looks_like_markdown(text):
        source_name = f"{clean_title}.md"
    else:
        source_name = clean_title

    try:
        parsed = parse_text(text, source_name=source_name)
    except Exception as exc:
        return _json_dumps({"ok": False, "error": f"文本解析失败：{exc}"})
    if not parsed:
        return _json_dumps({"ok": False, "error": "未能从文本中识别出有效题目。"})
    do_dedup = _as_bool(deduplicate, default=True)
    return _json_dumps(_prepare_questions_payload(parsed, title=clean_title, deduplicate=do_dedup))


def api_prepare_import(questions_json: str, title: str = "", deduplicate: bool = True) -> str:
    """对多文件合并后的题目列表执行规范化、可选去重与质量诊断（供导入预览弹窗实时切换去重）。"""
    try:
        raw = json.loads(questions_json or "[]")
    except Exception as exc:
        return _json_dumps({"ok": False, "error": f"题目 JSON 无效：{exc}"})
    if isinstance(raw, dict):
        raw_list = list(raw.get("questions") or [])
        title = title or str(raw.get("title") or "")
    elif isinstance(raw, list):
        raw_list = raw
    else:
        return _json_dumps({"ok": False, "error": "题目数据格式错误。"})

    if not raw_list:
        return _json_dumps({"ok": False, "error": "题目列表为空。"})
    do_dedup = _as_bool(deduplicate, default=True)
    return _json_dumps(_prepare_questions_payload(raw_list, title=title or "导入题库", deduplicate=do_dedup))


def api_load_bank(bank_json: str) -> str:
    """加载指定题库并初始化 PracticeSession（应用手动编辑与本地做题记录）。"""
    try:
        data = json.loads(bank_json or "{}")
    except Exception as exc:
        return _json_dumps({"ok": False, "error": f"题库数据格式无效：{exc}"})

    if isinstance(data, list):
        title = "导入题库"
        raw_questions = data
    elif isinstance(data, dict):
        title = str(data.get("title") or "未命名题库").strip() or "未命名题库"
        raw_questions = list(data.get("questions") or [])
    else:
        return _json_dumps({"ok": False, "error": "题库数据结构不正确。"})

    questions: list[dict] = []
    for idx, raw_q in enumerate(raw_questions, 1):
        if not isinstance(raw_q, dict):
            continue
        norm = normalize_question(raw_q, idx=idx)
        ensure_question_identity_fields(norm)
        questions.append(norm)

    edits = load_manual_question_edits()
    apply_manual_question_edits(questions, edits)

    records = load_records()
    session = PracticeSession(questions, records=records, persist_records=True)
    _state["title"] = title
    _state["session"] = session

    overall = session.overall_stats()
    return _json_dumps({
        "ok": True,
        "title": title,
        "total": len(questions),
        "matching_count": len(session.filtered_questions()),
        "type_counts": _count_types(questions),
        "duplicate_groups": len(session.duplicate_groups),
        "duplicate_questions": sum(len(g) for g in session.duplicate_groups),
        "overall": overall,
        "storage_warning": _storage_warning,
    })


def api_init(bank_json: str) -> str:
    """兼容旧版调用名，直接转发到 api_load_bank。"""
    return api_load_bank(bank_json)


def api_set_filter(
    filter_mode: str = "all",
    type_filter: str = "",
    order_mode: str = "weighted",
) -> str:
    """更新当前会话的范围过滤、题型过滤与出题顺序。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({
            "ok": False,
            "error": "no_bank",
            "message": "请先加载题库。",
            "matching_count": 0,
            "total": 0,
        })

    fm = str(filter_mode or "all").strip().lower()
    tf_raw = "" if type_filter is None else str(type_filter).strip().lower()
    tf = None if tf_raw in ("", "all") else tf_raw
    om = str(order_mode or "weighted").strip().lower()

    try:
        matched = session.set_filter(filter_mode=fm, type_filter=tf, order_mode=om)
    except ValueError as exc:
        return _json_dumps({
            "ok": False,
            "error": "invalid_filter",
            "message": str(exc),
            "matching_count": len(session.filtered_questions()),
            "total": len(session.questions),
        })

    return _json_dumps({
        "ok": True,
        "filter_mode": session.filter_mode,
        "type_filter": session.type_filter or "",
        "order_mode": session.order_mode,
        "matching_count": len(matched),
        "total": len(session.questions),
    })


def api_pick_next() -> str:
    """按当前筛选与排序策略抽取下一题（内置空库与无匹配守卫）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None or not session.questions:
        return _json_dumps({
            "ok": False,
            "empty": True,
            "error": "empty_bank",
            "message": "当前题库暂无题目，请先导入题库。",
            "total": 0,
            "matching_count": 0,
        })

    picked = session.pick_next()
    if picked is None:
        reason_map = {
            "wrong": "当前筛选条件下暂无错题，太棒了！可以切换为「全部题目」继续练习。",
            "unseen": "当前筛选条件下的题目已全部做过啦！可以切换为「全部题目」或「错题复习」。",
        }
        msg = reason_map.get(session.filter_mode, "当前筛选条件下没有匹配的题目，请调整筛选条件。")
        return _json_dumps({
            "ok": False,
            "empty": True,
            "error": "no_matching_questions",
            "message": msg,
            "total": len(session.questions),
            "matching_count": 0,
        })

    return _json_dumps(_dump_question(picked, session))


def api_jump_to(qid) -> str:
    """跳转到指定题号（供统计页与详情页使用）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "no_bank", "message": "请先加载题库。"})
    q = session.jump_to(qid)
    if q is None:
        return _json_dumps({"ok": False, "error": "not_found", "message": f"未找到第 {qid} 题。"})
    return _json_dumps(_dump_question(q, session))


def api_submit_objective(selected_json: str) -> str:
    """客观题判分并持久化记录（委托 PracticeSession 状态守卫）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "no_bank", "message": "请先加载题库。"})

    try:
        selected = json.loads(selected_json or "[]")
    except Exception:
        return _json_dumps({"ok": False, "error": "invalid_input", "message": "提交的选项数据格式无效。"})

    res = session.submit_objective(selected)
    if not res.get("ok"):
        return _json_dumps(res)

    answer_letters = list(res.get("answer") or [])
    answer_text = str(res.get("answer_text") or "".join(answer_letters))
    return _json_dumps({
        "ok": True,
        "correct": bool(res.get("correct")),
        "selected": list(res.get("selected") or []),
        "answer": answer_text,
        "answer_letters": answer_letters,
        "explanation": str(res.get("explanation", "") or ""),
        "record": _record_view(res.get("record")),
        "storage_warning": _storage_warning,
    })


def api_reveal_answer() -> str:
    """展示当前题目的参考答案与解析。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "no_bank", "message": "请先加载题库。"})
    return _json_dumps(session.reveal_answer())


def api_record_subjective(is_correct) -> str:
    """主观题记录自评结果（委托 PracticeSession 状态守卫）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "no_bank", "message": "请先加载题库。"})

    res = session.record_subjective(_as_bool(is_correct, default=False))
    if not res.get("ok"):
        return _json_dumps(res)

    return _json_dumps({
        "ok": True,
        "correct": bool(res.get("correct")),
        "answer": str(res.get("answer", "") or ""),
        "explanation": str(res.get("explanation", "") or ""),
        "record": _record_view(res.get("record")),
        "storage_warning": _storage_warning,
    })


def api_overall() -> str:
    """返回当前题库整体进度、筛选匹配数及分题型掌握度。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({
            "total": 0,
            "attempted": 0,
            "unseen": 0,
            "wrong_count": 0,
            "mastered": 0,
            "attempts": 0,
            "errors": 0,
            "accuracy": 0.0,
            "error_rate": 0.0,
            "duplicate_groups": 0,
            "duplicate_questions": 0,
            "matching_count": 0,
            "filter_mode": "all",
            "type_filter": "",
            "order_mode": "weighted",
            "type_breakdown": [],
        })

    stats = session.overall_stats()
    stats["matching_count"] = len(session.filtered_questions())
    stats["filter_mode"] = session.filter_mode
    stats["type_filter"] = session.type_filter or ""
    stats["order_mode"] = session.order_mode
    stats["type_breakdown"] = _compute_type_breakdown(session)
    return _json_dumps(stats)


def api_stats(search: str = "", type_filter: str = "", status_filter: str = "") -> str:
    """返回考频统计汇总、分题型掌握度及可筛选的逐题统计行。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({
            "summary": {
                "total": 0,
                "attempted": 0,
                "unseen": 0,
                "wrong_count": 0,
                "mastered": 0,
                "attempts": 0,
                "errors": 0,
                "accuracy": 0.0,
                "error_rate": 0.0,
            },
            "type_breakdown": [],
            "duplicate_groups": 0,
            "duplicate_questions": 0,
            "rows": [],
        })

    kw = str(search or "").strip().lower()
    tf = str(type_filter or "").strip().lower()
    if tf == "all":
        tf = ""
    sf = str(status_filter or "").strip().lower()
    if sf == "all":
        sf = ""

    edits = load_manual_question_edits()
    raw_rows = session.question_stats_rows(only_attempted=False, sort_by="id")
    rows: list[dict[str, Any]] = []

    for row in raw_rows:
        q = session.get_question(row["id"])
        q_type = row["type"]
        if tf and q_type != tf:
            continue

        attempts = int(row["attempts"])
        errors = int(row["errors"])
        streak = int(row["streak"])
        is_mastered = attempts > 0 and (errors == 0 or streak >= 3)

        if sf == "attempted" and attempts <= 0:
            continue
        if sf == "unseen" and attempts > 0:
            continue
        if sf == "wrong" and errors <= 0:
            continue
        if sf == "mastered" and not is_mastered:
            continue

        if kw:
            haystack = " ".join([
                str(row["id"]),
                str(row.get("source_no") or ""),
                str(row.get("text") or ""),
                format_answer_text(q.get("answer")) if q else "",
                str(q.get("explanation", "") or "") if q else "",
            ]).lower()
            if kw not in haystack:
                continue

        base_key = q.get("_base_key", "") if q else ""
        rows.append({
            "id": row["id"],
            "source_no": row.get("source_no"),
            "type": q_type,
            "type_label": row["type_label"],
            "type_short": _TYPE_SHORT.get(q_type, q_type),
            "attempts": attempts,
            "errors": errors,
            "streak": streak,
            "error_rate": row["error_rate"],
            "mastered": is_mastered,
            "edited": bool(base_key and base_key in edits),
            "text": row["text"],
        })

    summary = session.overall_stats()
    return _json_dumps({
        "summary": summary,
        "type_breakdown": _compute_type_breakdown(session),
        "duplicate_groups": summary["duplicate_groups"],
        "duplicate_questions": summary["duplicate_questions"],
        "rows": rows,
    })


def api_detail(qid) -> str:
    """获取单题完整详情（供统计详情与题目编辑弹窗使用）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps(None)
    q = session.get_question(qid)
    if q is None:
        return _json_dumps(None)

    options = q.get("options") or {}
    sorted_keys = sorted(options.keys())
    edits = load_manual_question_edits()
    base_key = q.get("_base_key", "")
    q_type = str(q.get("type", "short") or "short")
    return _json_dumps({
        "id": q.get("id"),
        "source_no": q.get("source_no"),
        "type": q_type,
        "type_name": _TYPE_SHORT.get(q_type, q_type),
        "type_label": TYPE_LABELS.get(q_type, q_type),
        "text": str(q.get("text", "") or ""),
        "options": [{"key": k, "text": str(options[k])} for k in sorted_keys],
        "options_dict": {k: str(options[k]) for k in sorted_keys},
        "options_text": format_options_for_edit(options),
        "answer": format_answer_text(q.get("answer")),
        "raw_answer": list(q["answer"]) if isinstance(q.get("answer"), list) else str(q.get("answer", "") or ""),
        "explanation": str(q.get("explanation", "") or ""),
        "record": _record_view(get_record(session.records, q)),
        "edited": bool(base_key and base_key in edits),
    })


def api_edit_question(qid, payload_json: str) -> str:
    """在浏览器内编辑题目（校验题型/选项/答案，写入手动编辑并返回更新后的题库列表）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "请先加载题库。"})

    q = session.get_question(qid)
    if q is None:
        return _json_dumps({"ok": False, "error": f"未找到第 {qid} 题。"})

    try:
        payload = json.loads(payload_json or "{}")
    except Exception as exc:
        return _json_dumps({"ok": False, "error": f"编辑数据格式错误：{exc}"})
    if not isinstance(payload, dict):
        return _json_dumps({"ok": False, "error": "编辑数据必须为 JSON 对象。"})

    new_type = str(payload.get("type") or q.get("type") or "short").strip().lower()
    if new_type not in VALID_QUESTION_TYPES:
        return _json_dumps({"ok": False, "error": f"不支持的题型：{new_type}"})

    new_text = str(payload.get("text", "") or "").strip()
    if not new_text:
        return _json_dumps({"ok": False, "error": "题干内容不能为空。"})

    new_explanation = str(payload.get("explanation", "") or "").strip()

    if new_type in ("single", "multi", "judge"):
        if "options_text" in payload and payload.get("options_text") is not None:
            raw_opt_text = str(payload.get("options_text") or "").strip()
            if not raw_opt_text and new_type == "judge":
                parsed_options = {"A": "正确", "B": "错误"}
            else:
                parsed_options, opt_err = parse_manual_options_text(raw_opt_text)
                if opt_err:
                    return _json_dumps({"ok": False, "error": opt_err})
        elif isinstance(payload.get("options"), dict):
            raw_opts = payload.get("options") or {}
            formatted = "\n".join(f"{k}: {v}" for k, v in sorted(raw_opts.items()))
            parsed_options, opt_err = parse_manual_options_text(formatted)
            if opt_err:
                return _json_dumps({"ok": False, "error": opt_err})
        else:
            parsed_options = dict(q.get("options") or {})
            if len(parsed_options) < 2:
                return _json_dumps({"ok": False, "error": "客观题至少需要 2 个选项。"})
    else:
        parsed_options = {}

    raw_answer = payload.get("answer_text")
    if raw_answer is None:
        raw_answer = format_answer_text(payload.get("answer", ""))
    parsed_answer, ans_err = parse_manual_answer_for_question(
        q,
        str(raw_answer or ""),
        target_type=new_type,
        options_override=parsed_options,
    )
    if ans_err:
        return _json_dumps({"ok": False, "error": ans_err})

    ensure_question_identity_fields(q)
    q["type"] = new_type
    q["text"] = new_text
    q["options"] = parsed_options
    q["answer"] = parsed_answer
    q["explanation"] = new_explanation

    edits = load_manual_question_edits()
    upsert_manual_question_edit(edits, q)
    session.refresh_duplicate_state()

    is_current = session.current_question is not None and session.current_question.get("id") == q.get("id")
    if is_current:
        session.submitted = False
        session.answer_revealed = False

    return _json_dumps({
        "ok": True,
        "is_current": is_current,
        "question": _dump_question(q, session),
        "questions": [_serialize_question_for_storage(item) for item in session.questions],
        "type_counts": _count_types(session.questions),
        "overall": session.overall_stats(),
        "storage_warning": _storage_warning,
    })


def api_delete_question(qid) -> str:
    """从当前题库删除指定题目，同步移除对应手动修改并返回更新后的题库列表。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "请先加载题库。"})

    target = session.get_question(qid)
    if target is None:
        return _json_dumps({"ok": False, "error": f"未找到第 {qid} 题。"})

    edits = load_manual_question_edits()
    delete_manual_question_edit(edits, target)

    was_current = (
        session.current_question is not None
        and session.current_question.get("id") == target.get("id")
    )
    remaining = [item for item in session.questions if item.get("id") != target.get("id")]
    prev_current = session.current_question
    prev_submitted = session.submitted
    prev_revealed = session.answer_revealed

    session.reload_questions(remaining)
    if not was_current and prev_current is not None and prev_current.get("id") in session.by_id:
        session.current_question = session.by_id[prev_current.get("id")]
        session.submitted = prev_submitted
        session.answer_revealed = prev_revealed

    return _json_dumps({
        "ok": True,
        "deleted_id": target.get("id"),
        "was_current": was_current,
        "total": len(session.questions),
        "matching_count": len(session.filtered_questions()),
        "questions": [_serialize_question_for_storage(item) for item in session.questions],
        "type_counts": _count_types(session.questions),
        "overall": session.overall_stats(),
    })


def api_reset_current_bank_records() -> str:
    """仅重置当前题库的做题记录（绝不影响浏览器中的其他题库）。"""
    session: PracticeSession | None = _state.get("session")
    if session is None:
        return _json_dumps({"ok": False, "error": "请先加载题库。"})

    overall = session.reset_current_bank_records()
    overall["matching_count"] = len(session.filtered_questions())
    overall["type_breakdown"] = _compute_type_breakdown(session)
    return _json_dumps({
        "ok": True,
        "overall": overall,
        "storage_warning": _storage_warning,
    })


def api_reset_records() -> str:
    """向后兼容别名：同样仅重置当前题库记录，避免跨题库误清。"""
    return api_reset_current_bank_records()


def _safe_filename_stem(raw: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n]+', "_", str(raw or "").strip()).strip("._ ")
    return cleaned or "SuperReciteHelper"


def api_export_questions(scope: str = "wrong", fmt: str = "md", title: str = "") -> str:
    """导出当前题库的错题或全部题目为 Markdown / 纯文本 / JSON 字符串。"""
    session: PracticeSession | None = _state.get("session")
    if session is None or not session.questions:
        return _json_dumps({"ok": False, "empty": True, "error": "当前没有可导出的题库。"})

    sc = str(scope or "wrong").strip().lower()
    if sc == "wrong":
        target = session.wrong_questions(only_unmastered=False)
        suffix = "错题本"
    elif sc == "wrong_unmastered":
        target = session.wrong_questions(only_unmastered=True)
        suffix = "未掌握错题本"
    elif sc == "all":
        target = list(session.questions)
        suffix = "完整题库"
    else:
        return _json_dumps({"ok": False, "error": f"不支持的导出范围：{scope}"})

    if not target:
        return _json_dumps({
            "ok": False,
            "empty": True,
            "error": "当前题库暂无错题可导出。" if sc.startswith("wrong") else "当前题库为空。",
        })

    base_title = str(title or _state.get("title") or "SuperReciteHelper").strip()
    export_title = f"{base_title} - {suffix}"
    f = str(fmt or "md").strip().lower().lstrip(".")

    if f in ("md", "markdown"):
        content = export_questions_to_markdown(target, title=export_title)
        ext = "md"
        mime = "text/markdown;charset=utf-8"
    elif f in ("txt", "text"):
        content = export_questions_to_text(target, title=export_title)
        ext = "txt"
        mime = "text/plain;charset=utf-8"
    elif f == "json":
        content = export_questions_to_json(target, title=export_title)
        ext = "json"
        mime = "application/json;charset=utf-8"
    else:
        return _json_dumps({"ok": False, "error": f"不支持的导出格式：{fmt}（可选 md / txt / json）"})

    filename = f"{_safe_filename_stem(base_title)}_{suffix}.{ext}"
    return _json_dumps({
        "ok": True,
        "count": len(target),
        "format": ext,
        "filename": filename,
        "mime": mime,
        "content": content,
    })
