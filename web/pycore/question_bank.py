#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""应用状态、题目身份键、手动修改、多题库工作区与做题记录持久化模块（纯标准库，Pyodide 安全）。"""

import copy
from datetime import datetime
import hashlib
import json
import os
import re
import threading
import uuid

try:
    from ..version import APP_NAME
except Exception:
    APP_NAME = "SuperReciteHelper"

_BANK_ID_RE = re.compile(r"^[a-zA-Z0-9_-]{1,64}$")


def _get_app_storage_dir(*, create: bool = False) -> str:
    """获取可执行程序友好的持久化目录（默认不创建目录，避免导入期副作用）。"""
    if os.name == "nt":
        base = os.getenv("APPDATA") or os.path.expanduser("~")
    else:
        base = os.path.join(os.path.expanduser("~"), ".local", "share")

    path = os.path.join(base, APP_NAME)
    if create:
        os.makedirs(path, exist_ok=True)
    return path


# 保持向后兼容的模块级路径常量（导入期不触发文件系统写入）
APP_STORAGE_DIR = _get_app_storage_dir(create=False)
RECORD_FILE = os.path.join(APP_STORAGE_DIR, "error_record.json")
STATE_FILE = os.path.join(APP_STORAGE_DIR, "app_state.json")
QUESTION_EDITS_FILE = os.path.join(APP_STORAGE_DIR, "question_edits.json")
WORKSPACES_FILE = os.path.join(APP_STORAGE_DIR, "workspaces.json")
BANKS_DIR = os.path.join(APP_STORAGE_DIR, "banks")


def _validate_bank_id(bank_id: str) -> str:
    bid = str(bank_id or "").strip()
    if not _BANK_ID_RE.match(bid):
        raise ValueError(f"非法的题库 ID：{bank_id!r}")
    return bid


def _now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _atomic_write_json(path: str, data, *, fsync: bool = False) -> None:
    """原子写入 JSON：先写同目录临时文件再 os.replace，避免中途崩溃损坏原文件。

    默认不在 UI 线程做同步 os.fsync()，消除 Windows NTFS 每次作答时的磁盘刷盘卡顿。
    """
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp_name = f".{os.path.basename(path)}.{os.getpid()}.{threading.get_ident()}.{uuid.uuid4().hex[:8]}.tmp"
    tmp_path = os.path.join(parent, tmp_name)
    try:
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.flush()
            if fsync:
                try:
                    os.fsync(f.fileno())
                except OSError:
                    pass
        os.replace(tmp_path, path)
    except Exception:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass
        raise


def _backup_corrupt_file(path: str) -> str | None:
    """将损坏的 JSON 文件备份为 .corrupt，防止启动崩溃同时保留现场以便恢复。"""
    if not os.path.exists(path):
        return None
    backup = f"{path}.corrupt"
    try:
        os.replace(path, backup)
        return backup
    except OSError:
        return None


def _safe_load_json_file(path: str, default, *, backup_on_corrupt: bool = True):
    """安全读取 JSON 文件；若损坏则自动备份为 .corrupt 并返回默认值。"""
    if not os.path.exists(path):
        return copy.deepcopy(default)
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (json.JSONDecodeError, UnicodeDecodeError, ValueError):
        if backup_on_corrupt:
            _backup_corrupt_file(path)
        return copy.deepcopy(default)
    except OSError:
        return copy.deepcopy(default)

    if default is not None and not isinstance(data, type(default)):
        if backup_on_corrupt:
            _backup_corrupt_file(path)
        return copy.deepcopy(default)
    return data


# --- 存储后端抽象（支持桌面文件系统 / Web Pyodide / 内存测试） -----------------

class StorageBackend:
    """持久化存储后端接口。"""

    def load_json(self, name: str, default=None):
        raise NotImplementedError

    def save_json(self, name: str, data) -> None:
        raise NotImplementedError

    def delete_json(self, name: str) -> None:
        raise NotImplementedError


class FileStorageBackend(StorageBackend):
    """基于本地 JSON 文件的原子持久化后端（懒创建目录，崩溃安全）。"""

    def __init__(self, base_dir: str | None = None):
        self.base_dir = os.path.abspath(base_dir) if base_dir else None

    def resolve_path(self, name: str) -> str:
        if self.base_dir is None:
            if name == "records":
                return RECORD_FILE
            if name == "state":
                return STATE_FILE
            if name == "edits":
                return QUESTION_EDITS_FILE
            if name == "workspaces":
                return WORKSPACES_FILE
            if name.startswith("bank:"):
                bid = _validate_bank_id(name[5:])
                return os.path.join(BANKS_DIR, f"{bid}.json")
            raise ValueError(f"未知的存储键名：{name!r}")

        if name == "records":
            return os.path.join(self.base_dir, "error_record.json")
        if name == "state":
            return os.path.join(self.base_dir, "app_state.json")
        if name == "edits":
            return os.path.join(self.base_dir, "question_edits.json")
        if name == "workspaces":
            return os.path.join(self.base_dir, "workspaces.json")
        if name.startswith("bank:"):
            bid = _validate_bank_id(name[5:])
            return os.path.join(self.base_dir, "banks", f"{bid}.json")
        raise ValueError(f"未知的存储键名：{name!r}")

    def load_json(self, name: str, default=None):
        path = self.resolve_path(name)
        return _safe_load_json_file(path, default, backup_on_corrupt=True)

    def save_json(self, name: str, data) -> None:
        path = self.resolve_path(name)
        _atomic_write_json(path, data)

    def delete_json(self, name: str) -> None:
        path = self.resolve_path(name)
        try:
            if os.path.exists(path):
                os.remove(path)
        except OSError:
            pass


class MemoryStorageBackend(StorageBackend):
    """纯内存存储后端（适用于单元测试与无持久化环境）。"""

    def __init__(self, initial: dict | None = None):
        self._store = copy.deepcopy(initial) if isinstance(initial, dict) else {}

    def load_json(self, name: str, default=None):
        if name not in self._store:
            return copy.deepcopy(default)
        data = copy.deepcopy(self._store[name])
        if default is not None and not isinstance(data, type(default)):
            return copy.deepcopy(default)
        return data

    def save_json(self, name: str, data) -> None:
        self._store[name] = copy.deepcopy(data)

    def delete_json(self, name: str) -> None:
        self._store.pop(name, None)


class CallbackStorageBackend(StorageBackend):
    """回调桥接后端（便于 Web Pyodide 对接 localStorage / IndexedDB）。"""

    def __init__(self, loader, saver, deleter=None):
        self._loader = loader
        self._saver = saver
        self._deleter = deleter

    def load_json(self, name: str, default=None):
        try:
            data = self._loader(name)
        except Exception:
            return copy.deepcopy(default)
        if data is None:
            return copy.deepcopy(default)
        if default is not None and not isinstance(data, type(default)):
            return copy.deepcopy(default)
        return copy.deepcopy(data)

    def save_json(self, name: str, data) -> None:
        self._saver(name, copy.deepcopy(data))

    def delete_json(self, name: str) -> None:
        if self._deleter is not None:
            self._deleter(name)


_storage_backend: StorageBackend = FileStorageBackend()
_using_custom_storage_dir = False


def get_storage_backend() -> StorageBackend:
    """返回当前生效的持久化存储后端。"""
    return _storage_backend


def set_storage_backend(backend: StorageBackend | None) -> StorageBackend:
    """设置全局存储后端；传入 None 可恢复默认文件后端。"""
    global _storage_backend
    _storage_backend = backend if backend is not None else FileStorageBackend()
    return _storage_backend


def configure_storage_dir(path: str) -> str:
    """将默认文件存储目录重定向到指定路径（懒创建目录，不立即写入磁盘）。"""
    global APP_STORAGE_DIR, RECORD_FILE, STATE_FILE, QUESTION_EDITS_FILE
    global WORKSPACES_FILE, BANKS_DIR, _storage_backend, _using_custom_storage_dir

    resolved = os.path.abspath(str(path))
    APP_STORAGE_DIR = resolved
    RECORD_FILE = os.path.join(resolved, "error_record.json")
    STATE_FILE = os.path.join(resolved, "app_state.json")
    QUESTION_EDITS_FILE = os.path.join(resolved, "question_edits.json")
    WORKSPACES_FILE = os.path.join(resolved, "workspaces.json")
    BANKS_DIR = os.path.join(resolved, "banks")
    _storage_backend = FileStorageBackend()
    _using_custom_storage_dir = True
    return resolved


# --- 应用状态持久化（保留 v5.x 兼容字段并支持 v6 新设置） ------------------------

def load_app_state() -> dict:
    """读取应用级状态（主题、字号、最近打开文件、LLM/更新配置等），失败时返回空字典。"""
    data = _storage_backend.load_json("state", {})
    return data if isinstance(data, dict) else {}


def save_app_state(state: dict) -> None:
    """原子保存应用级状态。"""
    _storage_backend.save_json("state", dict(state or {}))


def update_app_state(**kwargs) -> dict:
    """增量更新应用状态并持久化，返回更新后的完整状态字典。"""
    state = load_app_state()
    state.update(kwargs)
    save_app_state(state)
    return state


def get_last_active_bank_id() -> str | None:
    """读取上次打开的多题库工作区 ID。"""
    val = load_app_state().get("last_active_bank_id")
    return str(val) if val else None


def set_last_active_bank_id(bank_id: str | None) -> None:
    """记录当前激活的题库 ID（传 None 清空）。"""
    state = load_app_state()
    if bank_id:
        state["last_active_bank_id"] = _validate_bank_id(bank_id)
    else:
        state.pop("last_active_bank_id", None)
    save_app_state(state)


# --- 手动题目编辑持久化 -------------------------------------------------------

def load_manual_question_edits() -> dict:
    """读取用户手动编辑过的题目覆盖数据。"""
    data = _storage_backend.load_json("edits", {})
    return data if isinstance(data, dict) else {}


def save_manual_question_edits(edits: dict) -> None:
    """原子持久化题目手动修改映射。"""
    _storage_backend.save_json("edits", dict(edits or {}))


def ensure_question_identity_fields(question: dict) -> dict:
    """确保题目具备稳定键与原始内容快照（原地补齐并返回题目对象）。"""
    if "_base_key" not in question or not question.get("_base_key"):
        question["_base_key"] = _build_question_record_key(question)
    if "_record_key" not in question or not question.get("_record_key"):
        question["_record_key"] = question["_base_key"]

    if "_orig_text" not in question:
        question["_orig_text"] = str(question.get("text", "") or "")
    if "_orig_answer" not in question:
        if isinstance(question.get("answer"), list):
            question["_orig_answer"] = list(question.get("answer", []))
        else:
            question["_orig_answer"] = str(question.get("answer", "") or "")
    if "_orig_type" not in question:
        question["_orig_type"] = str(question.get("type", "") or "")
    if "_orig_options" not in question:
        src_options = question.get("options") or {}
        question["_orig_options"] = dict(src_options)
    if "_orig_explanation" not in question:
        question["_orig_explanation"] = str(question.get("explanation", "") or "")
    return question


def apply_manual_question_edits(questions: list[dict], edits: dict) -> list[dict]:
    """将持久化编辑应用到当前题集（严格按 _base_key 匹配）。"""
    edits_map = edits or {}
    for q in questions:
        ensure_question_identity_fields(q)
        base_key = q.get("_base_key")
        if not base_key or base_key not in edits_map:
            continue

        payload = edits_map.get(base_key) or {}
        if "type" in payload and payload.get("type"):
            q["type"] = str(payload.get("type"))
        if "options" in payload and isinstance(payload.get("options"), dict):
            q["options"] = dict(payload.get("options") or {})
        if "text" in payload:
            q["text"] = str(payload.get("text", "") or "")
        if "answer" in payload:
            ans = payload.get("answer")
            q["answer"] = list(ans) if isinstance(ans, list) else ans
        if "explanation" in payload:
            q["explanation"] = str(payload.get("explanation", "") or "")
    return questions


def upsert_manual_question_edit(edits: dict, question: dict) -> str:
    """写入某题的手动修改（以原始 _base_key 为主键）并持久化。"""
    ensure_question_identity_fields(question)
    key = question["_base_key"]

    payload = {
        "type": question.get("type", ""),
        "options": dict(question.get("options") or {}),
        "text": str(question.get("text", "") or ""),
        "answer": list(question["answer"]) if isinstance(question.get("answer"), list) else question.get("answer"),
        "explanation": str(question.get("explanation", "") or ""),
        "orig_type": question.get("_orig_type", ""),
        "orig_options": dict(question.get("_orig_options") or {}),
        "orig_text": str(question.get("_orig_text", "") or ""),
        "orig_answer": (
            list(question["_orig_answer"])
            if isinstance(question.get("_orig_answer"), list)
            else question.get("_orig_answer", "")
        ),
        "orig_explanation": str(question.get("_orig_explanation", "") or ""),
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "preview": str(question.get("text", "") or "").replace("\n", " ").strip()[:80],
    }
    edits[key] = payload
    save_manual_question_edits(edits)
    return key


def delete_manual_question_edit(
    edits: dict,
    key_or_question,
    questions: list[dict] | None = None,
) -> bool:
    """删除某题的手动修改；若提供 questions，则同时恢复对应题目为原始解析内容。"""
    if isinstance(key_or_question, dict):
        ensure_question_identity_fields(key_or_question)
        key = key_or_question.get("_base_key")
    else:
        key = str(key_or_question or "")

    if not key or key not in edits:
        return False

    payload = edits.pop(key) or {}
    save_manual_question_edits(edits)

    if questions:
        for q in questions:
            ensure_question_identity_fields(q)
            if q.get("_base_key") == key:
                q["type"] = str(payload.get("orig_type", q.get("_orig_type", q.get("type", ""))))
                q["options"] = dict(
                    payload.get("orig_options", q.get("_orig_options", q.get("options", {}))) or {}
                )
                q["text"] = str(payload.get("orig_text", q.get("_orig_text", q.get("text", ""))))
                orig_ans = payload.get("orig_answer", q.get("_orig_answer", q.get("answer", "")))
                q["answer"] = list(orig_ans) if isinstance(orig_ans, list) else orig_ans
                if "orig_explanation" in payload or "_orig_explanation" in q:
                    q["explanation"] = str(
                        payload.get("orig_explanation", q.get("_orig_explanation", q.get("explanation", "")))
                        or ""
                    )
    return True


# --- 题目稳定键与做题记录持久化 ------------------------------------------------

def _build_question_record_key(question: dict) -> str:
    """生成稳定题目键（保持与 v5.x 完全一致的 SHA-1 算法，实现无缝升级兼容）。"""
    q = question or {}
    text = re.sub(r"\s+", "", str(q.get("text", "") or ""))
    text = re.sub(r"[_＿﹍]+", "_", text)

    options = q.get("options") or {}
    option_items = []
    for k in sorted(options.keys()):
        v = re.sub(r"\s+", "", str(options.get(k, "") or ""))
        option_items.append(f"{k}:{v}")

    payload = {
        "type": str(q.get("type", "") or ""),
        "text": text,
        "options": option_items,
    }
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    digest = hashlib.sha1(raw.encode("utf-8")).hexdigest()
    return f"q:{digest}"


def _record_key(q_or_id) -> str:
    """统一记录键入口：既支持题目对象，也支持题号/键字符串。"""
    if isinstance(q_or_id, dict):
        key = q_or_id.get("_record_key")
        if key:
            return str(key)
        base_key = q_or_id.get("_base_key")
        if base_key:
            return str(base_key)
        return _build_question_record_key(q_or_id)
    return str(q_or_id)


def question_record_keys(question: dict) -> set[str]:
    """返回一道题目可能关联的全部现代记录键（不含旧版纯数字题号）。"""
    if not isinstance(question, dict):
        return {str(question)}
    keys = set()
    for field in ("_record_key", "_base_key"):
        val = question.get(field)
        if val:
            keys.add(str(val))
    keys.add(_build_question_record_key(question))
    return keys


def _normalize_record_entry(rec) -> dict:
    if not isinstance(rec, dict):
        return {"attempts": 0, "errors": 0, "streak": 0, "last_at": ""}
    return {
        "attempts": max(0, int(rec.get("attempts", 0) or 0)),
        "errors": max(0, int(rec.get("errors", 0) or 0)),
        "streak": max(0, int(rec.get("streak", 0) or 0)),
        "last_at": str(rec.get("last_at", "") or ""),
    }


def load_records() -> dict:
    """安全加载历史做题记录；损坏文件自动备份为 .corrupt 并返回空字典。"""
    if isinstance(_storage_backend, FileStorageBackend) and _storage_backend.base_dir is None:
        if os.path.exists(RECORD_FILE):
            data = _storage_backend.load_json("records", {})
            return data if isinstance(data, dict) else {}

        # 仅在默认目录模式下兼容旧版（v3/v4 脚本同目录 error_record.json 迁移）
        if not _using_custom_storage_dir:
            legacy_file = os.path.join(
                os.path.dirname(os.path.abspath(__file__)),
                "error_record.json",
            )
            if os.path.exists(legacy_file):
                data = _safe_load_json_file(legacy_file, {}, backup_on_corrupt=False)
                if isinstance(data, dict) and data:
                    try:
                        save_records(data)
                    except Exception:
                        pass
                    return data
        return {}

    data = _storage_backend.load_json("records", {})
    return data if isinstance(data, dict) else {}


def save_records(records: dict) -> None:
    """原子保存做题记录。"""
    _storage_backend.save_json("records", dict(records or {}))


def get_record(records: dict, qid, *, allow_legacy_numeric: bool | None = None) -> dict:
    """获取某题的做题记录（兼容 v5.x 旧格式，缺失字段默认 streak=0, last_at=''）。

    为了避免旧版纯数字键（"1"/"2"）污染新导入题库：
    - ``allow_legacy_numeric=None``（默认）：仅当 ``records`` 中完全不存在现代 ``q:`` 键时才启用纯数字回退；
    - ``allow_legacy_numeric=True``：显式允许按 ``qid['id']`` 回退；
    - ``allow_legacy_numeric=False``：严格禁用纯数字回退。
    """
    rec_map = records or {}
    key = _record_key(qid)
    if key in rec_map:
        return _normalize_record_entry(rec_map[key])

    if isinstance(qid, dict):
        base_key = qid.get("_base_key")
        if base_key and base_key != key and base_key in rec_map:
            return _normalize_record_entry(rec_map[base_key])

        legacy_id = qid.get("id")
        if legacy_id is not None:
            legacy_key = str(legacy_id)
            if legacy_key in rec_map:
                use_legacy = False
                if allow_legacy_numeric is True:
                    use_legacy = True
                elif allow_legacy_numeric is None:
                    has_modern = any(str(k).startswith("q:") for k in rec_map)
                    use_legacy = not has_modern
                if use_legacy:
                    return _normalize_record_entry(rec_map[legacy_key])

    return {"attempts": 0, "errors": 0, "streak": 0, "last_at": ""}


def update_record(records: dict, qid, is_correct: bool, *, persist: bool = True) -> dict:
    """更新某题的做题记录（维护 attempts / errors / streak / last_at），并默认原子落盘。"""
    key = _record_key(qid)
    existing = _normalize_record_entry(records.get(key))
    existing["attempts"] += 1
    if is_correct:
        existing["streak"] += 1
    else:
        existing["errors"] += 1
        existing["streak"] = 0
    existing["last_at"] = _now_iso()
    records[key] = existing
    if persist:
        save_records(records)
    return existing


def reset_records_for_questions(
    records: dict,
    questions: list[dict],
    *,
    persist: bool = True,
) -> dict:
    """仅重置指定题集关联的做题记录，绝不误删其他题库的历史记录。"""
    target_keys = set()
    for q in questions or []:
        target_keys.update(question_record_keys(q))

    for k in target_keys:
        records.pop(k, None)

    if persist:
        save_records(records)
    return records


# --- 多题库工作区管理（Multi-Bank Workspace Store） ----------------------------

def _load_workspaces_doc() -> dict:
    doc = _storage_backend.load_json("workspaces", {"version": 1, "banks": {}})
    if not isinstance(doc, dict):
        return {"version": 1, "banks": {}}
    banks = doc.get("banks")
    if not isinstance(banks, dict):
        banks = {}
    return {"version": int(doc.get("version", 1) or 1), "banks": banks}


def _save_workspaces_doc(doc: dict) -> None:
    payload = {
        "version": int(doc.get("version", 1) or 1),
        "banks": dict(doc.get("banks") or {}),
    }
    _storage_backend.save_json("workspaces", payload)


def list_banks() -> list[dict]:
    """列出已管理的全部题库元信息，按最近打开时间倒序排列。"""
    doc = _load_workspaces_doc()
    items = []
    for bid, meta in doc["banks"].items():
        if not isinstance(meta, dict):
            continue
        entry = {
            "id": str(meta.get("id") or bid),
            "name": str(meta.get("name") or "未命名题库"),
            "source_files": list(meta.get("source_files") or []),
            "question_count": int(meta.get("question_count", 0) or 0),
            "created_at": str(meta.get("created_at") or ""),
            "updated_at": str(meta.get("updated_at") or ""),
            "last_opened_at": str(meta.get("last_opened_at") or ""),
        }
        items.append(entry)

    items.sort(
        key=lambda m: (m["last_opened_at"], m["updated_at"], m["created_at"], m["name"]),
        reverse=True,
    )
    return items


def save_bank(
    name: str,
    questions: list[dict],
    source_files: list[str] | None = None,
    bank_id: str | None = None,
) -> dict:
    """保存或覆盖一个托管题库，返回该题库的元信息字典。"""
    clean_name = str(name or "").strip() or "未命名题库"
    doc = _load_workspaces_doc()

    if bank_id is not None:
        bid = _validate_bank_id(bank_id)
    else:
        bid = f"bank_{uuid.uuid4().hex[:12]}"

    existing_meta = doc["banks"].get(bid) or {}
    now = _now_iso()

    prepared = []
    for idx, q in enumerate(questions or [], 1):
        item = copy.deepcopy(q) if isinstance(q, dict) else {}
        if not item.get("id"):
            item["id"] = idx
        ensure_question_identity_fields(item)
        prepared.append(item)

    if source_files is None:
        final_sources = list(existing_meta.get("source_files") or [])
    else:
        final_sources = [str(p) for p in source_files if str(p or "").strip()]

    meta = {
        "id": bid,
        "name": clean_name,
        "source_files": final_sources,
        "question_count": len(prepared),
        "created_at": str(existing_meta.get("created_at") or now),
        "updated_at": now,
        "last_opened_at": str(existing_meta.get("last_opened_at") or now),
    }

    bank_payload = {
        "id": bid,
        "name": clean_name,
        "source_files": final_sources,
        "updated_at": now,
        "questions": prepared,
    }

    # 先写题库内容再更新索引，避免出现悬空索引
    _storage_backend.save_json(f"bank:{bid}", bank_payload)
    doc["banks"][bid] = meta
    _save_workspaces_doc(doc)
    return copy.deepcopy(meta)


def load_bank_questions(bank_id: str, *, touch: bool = True) -> tuple[dict, list[dict]]:
    """加载指定托管题库的元信息与题目列表。

    当 ``touch=True``（默认）时刷新 ``last_opened_at`` 并写回 ``workspaces.json``；
    当 ``touch=False`` 时以只读方式加载，不修改打开时间也不写入索引（适用于侧边栏统计、导出等后台读取）。
    """
    bid = _validate_bank_id(bank_id)
    doc = _load_workspaces_doc()
    meta = doc["banks"].get(bid)
    if not isinstance(meta, dict):
        raise KeyError(f"题库不存在：{bid}")

    payload = _storage_backend.load_json(f"bank:{bid}", None)
    if not isinstance(payload, dict):
        raise FileNotFoundError(f"题库数据文件缺失：{bid}")

    questions = payload.get("questions")
    if not isinstance(questions, list):
        questions = []

    prepared = []
    for idx, q in enumerate(questions, 1):
        if not isinstance(q, dict):
            continue
        item = copy.deepcopy(q)
        if not item.get("id"):
            item["id"] = idx
        ensure_question_identity_fields(item)
        prepared.append(item)

    result_meta = copy.deepcopy(meta)
    result_meta["question_count"] = len(prepared)
    if touch:
        now = _now_iso()
        result_meta["last_opened_at"] = now
        doc["banks"][bid] = copy.deepcopy(result_meta)
        _save_workspaces_doc(doc)
    return result_meta, prepared


def rename_bank(bank_id: str, new_name: str) -> dict:
    """重命名托管题库并返回更新后的元信息。"""
    bid = _validate_bank_id(bank_id)
    clean_name = str(new_name or "").strip()
    if not clean_name:
        raise ValueError("题库名称不能为空。")

    doc = _load_workspaces_doc()
    meta = doc["banks"].get(bid)
    if not isinstance(meta, dict):
        raise KeyError(f"题库不存在：{bid}")

    now = _now_iso()
    meta["name"] = clean_name
    meta["updated_at"] = now
    doc["banks"][bid] = meta
    _save_workspaces_doc(doc)

    payload = _storage_backend.load_json(f"bank:{bid}", None)
    if isinstance(payload, dict):
        payload["name"] = clean_name
        payload["updated_at"] = now
        _storage_backend.save_json(f"bank:{bid}", payload)

    return copy.deepcopy(meta)


def delete_bank(bank_id: str, delete_records: bool = False) -> None:
    """删除托管题库；当 delete_records=True 时仅清理该题库对应的做题记录。"""
    bid = _validate_bank_id(bank_id)
    doc = _load_workspaces_doc()
    if bid not in doc["banks"]:
        return

    if delete_records:
        payload = _storage_backend.load_json(f"bank:{bid}", None)
        if isinstance(payload, dict) and isinstance(payload.get("questions"), list):
            records = load_records()
            reset_records_for_questions(records, payload["questions"], persist=True)

    _storage_backend.delete_json(f"bank:{bid}")
    doc["banks"].pop(bid, None)
    _save_workspaces_doc(doc)

    if get_last_active_bank_id() == bid:
        remaining = list_banks()
        set_last_active_bank_id(remaining[0]["id"] if remaining else None)


def merge_questions_into_bank(
    bank_id: str,
    new_questions: list[dict],
    new_source_files: list[str] | None = None,
    deduplicate: bool = True,
) -> tuple[dict, int]:
    """将新题目合并到已有托管题库中，返回 ``(updated_meta, added_count)``。"""
    bid = _validate_bank_id(bank_id)
    meta, existing = load_bank_questions(bid)

    seen_keys = set()
    if deduplicate:
        for q in existing:
            ensure_question_identity_fields(q)
            seen_keys.add(q["_base_key"])

    added = []
    for raw_q in new_questions or []:
        if not isinstance(raw_q, dict):
            continue
        item = copy.deepcopy(raw_q)
        ensure_question_identity_fields(item)
        if deduplicate and item["_base_key"] in seen_keys:
            continue
        seen_keys.add(item["_base_key"])
        added.append(item)

    merged = existing + added
    for idx, q in enumerate(merged, 1):
        q["id"] = idx

    merged_sources = list(meta.get("source_files") or [])
    for src in new_source_files or []:
        s = str(src or "").strip()
        if s and s not in merged_sources:
            merged_sources.append(s)

    updated_meta = save_bank(
        meta["name"],
        merged,
        source_files=merged_sources,
        bank_id=bid,
    )
    return updated_meta, len(added)


# --- 跨平台便携备份包（桌面端 <-> Web 端迁移） ----------------------------------

def export_portable_bundle(
    questions: list[dict],
    *,
    name: str = "",
    records: dict | None = None,
    edits: dict | None = None,
    source_files: list[str] | None = None,
) -> dict:
    """导出题库与对应记录/手动修改的便携 JSON 数据包。"""
    prepared = []
    scoped_keys = set()
    for idx, q in enumerate(questions or [], 1):
        item = copy.deepcopy(q)
        if not item.get("id"):
            item["id"] = idx
        ensure_question_identity_fields(item)
        scoped_keys.update(question_record_keys(item))
        prepared.append(item)

    scoped_records = {}
    if isinstance(records, dict):
        for k in scoped_keys:
            if k in records:
                scoped_records[k] = _normalize_record_entry(records[k])

    scoped_edits = {}
    if isinstance(edits, dict):
        for k in scoped_keys:
            if k in edits:
                scoped_edits[k] = copy.deepcopy(edits[k])

    return {
        "schema": "super-recite-helper-bundle/v1",
        "exported_at": _now_iso(),
        "name": str(name or "未命名题库"),
        "source_files": list(source_files or []),
        "questions": prepared,
        "records": scoped_records,
        "edits": scoped_edits,
    }


def import_portable_bundle(
    bundle: dict,
    *,
    merge_records: bool = True,
    merge_edits: bool = True,
) -> dict:
    """导入便携数据包，按需合并记录与手动修改，返回解析出的题库信息字典。"""
    if not isinstance(bundle, dict) or not isinstance(bundle.get("questions"), list):
        raise ValueError("无效的便携题库包格式。")

    questions = []
    for idx, q in enumerate(bundle.get("questions") or [], 1):
        if not isinstance(q, dict):
            continue
        item = copy.deepcopy(q)
        if not item.get("id"):
            item["id"] = idx
        ensure_question_identity_fields(item)
        questions.append(item)

    imported_records = bundle.get("records") if isinstance(bundle.get("records"), dict) else {}
    imported_edits = bundle.get("edits") if isinstance(bundle.get("edits"), dict) else {}

    if merge_records and imported_records:
        current_records = load_records()
        for k, v in imported_records.items():
            if not str(k).startswith("q:"):
                continue
            incoming = _normalize_record_entry(v)
            if k not in current_records:
                current_records[k] = incoming
            else:
                cur = _normalize_record_entry(current_records[k])
                if incoming["last_at"] >= cur["last_at"] and incoming["attempts"] >= cur["attempts"]:
                    current_records[k] = incoming
        save_records(current_records)

    if merge_edits and imported_edits:
        current_edits = load_manual_question_edits()
        for k, v in imported_edits.items():
            if isinstance(v, dict):
                current_edits[k] = copy.deepcopy(v)
        save_manual_question_edits(current_edits)
        apply_manual_question_edits(questions, current_edits)

    return {
        "name": str(bundle.get("name") or "导入题库"),
        "source_files": list(bundle.get("source_files") or []),
        "questions": questions,
        "records_count": len(imported_records),
        "edits_count": len(imported_edits),
    }


__all__ = [
    "APP_NAME",
    "APP_STORAGE_DIR",
    "BANKS_DIR",
    "CallbackStorageBackend",
    "FileStorageBackend",
    "MemoryStorageBackend",
    "QUESTION_EDITS_FILE",
    "RECORD_FILE",
    "STATE_FILE",
    "StorageBackend",
    "WORKSPACES_FILE",
    "_build_question_record_key",
    "_record_key",
    "apply_manual_question_edits",
    "configure_storage_dir",
    "delete_bank",
    "delete_manual_question_edit",
    "ensure_question_identity_fields",
    "export_portable_bundle",
    "get_last_active_bank_id",
    "get_record",
    "get_storage_backend",
    "import_portable_bundle",
    "list_banks",
    "load_app_state",
    "load_bank_questions",
    "load_manual_question_edits",
    "load_records",
    "merge_questions_into_bank",
    "question_record_keys",
    "rename_bank",
    "reset_records_for_questions",
    "save_app_state",
    "save_bank",
    "save_manual_question_edits",
    "save_records",
    "set_last_active_bank_id",
    "set_storage_backend",
    "update_app_state",
    "update_record",
    "upsert_manual_question_edit",
]
