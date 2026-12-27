#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for src/core/llm_parser.py using a local mock OpenAI-compatible HTTP server."""

from __future__ import annotations

import json
from http.server import BaseHTTPRequestHandler
from pathlib import Path
from typing import Any, Callable, Dict, List, Tuple

import pytest

from src.core import llm_parser as lp


def _make_mock_llm_handler(
    responder: Callable[[Dict[str, Any], Dict[str, str], int], Tuple[int, Any]],
    recorded_requests: List[Dict[str, Any]],
):
    """Build a BaseHTTPRequestHandler subclass capturing requests and delegating responses."""

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format, *args):
            pass

        def do_POST(self):
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length).decode("utf-8", errors="replace")
            payload = json.loads(raw) if raw else {}
            headers = {k.lower(): v for k, v in self.headers.items()}
            call_index = len(recorded_requests)
            recorded_requests.append({"path": self.path, "headers": headers, "payload": payload})

            status, body = responder(payload, headers, call_index)
            if isinstance(body, (dict, list)):
                out = json.dumps(body, ensure_ascii=False).encode("utf-8")
                ctype = "application/json"
            else:
                out = str(body).encode("utf-8")
                ctype = "text/plain; charset=utf-8"

            self.send_response(status)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(out)))
            self.end_headers()
            self.wfile.write(out)

    return Handler


def _chat_ok(content: str) -> Dict[str, Any]:
    return {"choices": [{"message": {"role": "assistant", "content": content}}]}


class TestLLMConnectionAndConfig:
    def test_connection_success_and_auth_header(self, start_http_server):
        calls: List[Dict[str, Any]] = []
        secret = "sk-test-secret-key-123456789"
        srv = start_http_server(_make_mock_llm_handler(lambda p, h, i: (200, _chat_ok("OK")), calls))

        client = lp.OpenAICompatibleLLMClient(
            api_key=secret,
            base_url=f"{srv.base_url}/v1",
            model="mock-chat-v1",
        )
        ok, msg = client.test_connection()
        assert ok is True
        assert "mock-chat-v1" in msg
        assert len(calls) == 1
        assert calls[0]["path"] == "/v1/chat/completions"
        assert calls[0]["headers"].get("authorization") == f"Bearer {secret}"

    def test_connection_failures_never_leak_api_key(self, start_http_server):
        secret = "sk-super-secret-never-leak-99999"

        for code in (401, 403, 404, 500):
            calls: List[Dict[str, Any]] = []
            srv = start_http_server(
                _make_mock_llm_handler(
                    lambda p, h, i, c=code: (c, {"error": f"simulated failure {c}"}),
                    calls,
                )
            )
            client = lp.OpenAICompatibleLLMClient(
                api_key=secret,
                base_url=f"{srv.base_url}/v1",
                model="mock-model",
            )
            ok, msg = client.test_connection()
            assert ok is False
            assert secret not in msg
            assert str(code) in msg

        # Remote endpoint without API key fails cleanly without HTTP call
        remote_no_key = lp.OpenAICompatibleLLMClient(
            api_key="",
            base_url="https://api.example.invalid/v1",
            model="demo",
        )
        # Ensure DEEPSEEK_API_KEY didn't sneak in
        remote_no_key.config.api_key = ""
        ok, msg = remote_no_key.test_connection()
        assert ok is False
        assert "API Key" in msg

    def test_env_var_fallback_and_deepseek_alias(self, monkeypatch):
        monkeypatch.setenv("DEEPSEEK_API_KEY", "sk-from-env-42")
        cfg = lp.LLMConfig()
        assert cfg.api_key == "sk-from-env-42"
        assert cfg.completions_url == "https://api.deepseek.com/v1/chat/completions"
        assert cfg.is_local_endpoint is False

        alias = lp.DeepSeekParser(base_url="http://127.0.0.1:11434/v1", model="qwen2.5")
        assert isinstance(alias, lp.OpenAICompatibleLLMClient)
        assert alias.config.api_key == "sk-from-env-42"
        assert alias.config.is_local_endpoint is True

    def test_rejects_non_http_and_crlf_base_url_before_urlopen(self, monkeypatch):
        def _forbid_urlopen(*args, **kwargs):
            raise AssertionError("urlopen must NOT be called for invalid base_url")

        monkeypatch.setattr(lp.urllib.request, "urlopen", _forbid_urlopen)

        bad_urls = [
            "file:///etc/passwd",
            "ftp://example.com/v1",
            "javascript:alert(1)",
            "https://api.example.com/v1\r\nX-Inject: 1",
            "http:///missing-host",
        ]
        for bad_url in bad_urls:
            with pytest.raises(ValueError):
                lp.LLMConfig(api_key="sk-test", base_url=bad_url)
            with pytest.raises(ValueError):
                lp.OpenAICompatibleLLMClient(api_key="sk-test", base_url=bad_url)

        # Even if mutated post-init, _send_http_request rejects before urlopen()
        client = lp.OpenAICompatibleLLMClient(api_key="sk-test", base_url="https://api.example.com/v1")
        client.config.base_url = "file:///etc/passwd"
        with pytest.raises(ValueError):
            client._send_http_request({"model": "demo", "messages": []})


class TestLLMRepairQuestions:
    def test_repair_zero_http_calls_when_all_valid(self, start_http_server):
        calls: List[Dict[str, Any]] = []
        srv = start_http_server(_make_mock_llm_handler(lambda p, h, i: (200, _chat_ok("{}")), calls))
        client = lp.OpenAICompatibleLLMClient(base_url=f"{srv.base_url}/v1")

        valid_questions = [
            {
                "id": 10,
                "source_no": 1,
                "type": "single",
                "text": "Python 中字典的底层数据结构是？",
                "options": {"A": "链表", "B": "哈希表"},
                "answer": ["B"],
                "explanation": "CPython dict 基于开放定址哈希表。",
            },
            {
                "id": 20,
                "source_no": 2,
                "type": "short",
                "text": "简述 HTTP 与 HTTPS 的主要区别。",
                "options": {},
                "answer": "HTTPS 在 HTTP 与 TCP 之间增加了 TLS/SSL 加密层。",
                "explanation": "",
            },
        ]

        repaired = client.repair_questions(valid_questions)
        assert len(calls) == 0
        assert [q["id"] for q in repaired] == [10, 20]
        assert repaired[0]["answer"] == ["B"]

    def test_repair_targets_only_flagged_and_preserves_indices_and_ids(self, start_http_server):
        calls: List[Dict[str, Any]] = []

        def responder(payload, headers, call_idx):
            user_msg = payload["messages"][1]["content"]
            # Must ONLY send the flagged question (index 1), not the healthy ones (0 and 2)
            assert "健康题目零" not in user_msg
            assert "健康题目二" not in user_msg
            assert "缺失答案的异常题目" in user_msg
            fixed = {
                "questions": [
                    {
                        "_item_index": 1,
                        "source_no": 12,
                        "type": "single",
                        "text": "缺失答案的异常题目已修复",
                        "options": {"A": "正确项", "B": "干扰项"},
                        "answer": ["A"],
                        "explanation": "AI 补全解析",
                    }
                ]
            }
            return 200, _chat_ok(json.dumps(fixed, ensure_ascii=False))

        srv = start_http_server(_make_mock_llm_handler(responder, calls))
        client = lp.OpenAICompatibleLLMClient(base_url=f"{srv.base_url}/v1")

        questions = [
            {
                "id": 101,
                "source_no": 11,
                "type": "single",
                "text": "健康题目零不需要修复",
                "options": {"A": "一", "B": "二"},
                "answer": ["A"],
                "explanation": "",
            },
            {
                "id": 102,
                "source_no": 12,
                "type": "single",
                "text": "缺失答案的异常题目",
                "options": {"A": "正确项", "B": "干扰项"},
                "answer": [],  # flagged: missing_answer
                "explanation": "",
            },
            {
                "id": 103,
                "source_no": 13,
                "type": "judge",
                "text": "健康题目二不需要修复",
                "options": {"A": "正确", "B": "错误"},
                "answer": ["B"],
                "explanation": "",
            },
        ]

        repaired = client.repair_questions(questions)
        assert len(calls) == 1
        assert [q["id"] for q in repaired] == [101, 102, 103]
        assert repaired[0]["text"] == "健康题目零不需要修复"
        assert repaired[1]["text"] == "缺失答案的异常题目已修复"
        assert repaired[1]["answer"] == ["A"]
        assert repaired[1]["explanation"] == "AI 补全解析"
        assert repaired[2]["text"] == "健康题目二不需要修复"

    def test_repair_batching_force_and_missing_item_index_fallback(self, start_http_server):
        calls: List[Dict[str, Any]] = []

        def responder(payload, headers, call_idx):
            # Extract count of items in batch from prompt JSON and return matching count without _item_index
            user_msg = payload["messages"][1]["content"]
            start = user_msg.index("<<<BEGIN_UNTRUSTED_QUESTIONS>>>") + len("<<<BEGIN_UNTRUSTED_QUESTIONS>>>")
            end = user_msg.index("<<<END_UNTRUSTED_QUESTIONS>>>")
            batch = json.loads(user_msg[start:end].strip())
            fixed = [
                {
                    "source_no": item["source_no"],
                    "type": "single",
                    "text": item["text"],
                    "options": item["options"],
                    "answer": ["A"],
                    "explanation": f"batch-{call_idx}",
                }
                for item in batch
            ]
            return 200, _chat_ok(json.dumps({"questions": fixed}, ensure_ascii=False))

        srv = start_http_server(_make_mock_llm_handler(responder, calls))
        client = lp.OpenAICompatibleLLMClient(base_url=f"{srv.base_url}/v1")

        # 10 flagged questions -> 2 batches (8 + 2)
        flagged = [
            {
                "id": 100 + i,
                "source_no": i,
                "type": "single",
                "text": f"批量修复测试题目第 {i} 题？",
                "options": {"A": "正确项", "B": "错误项"},
                "answer": [],
                "explanation": "",
            }
            for i in range(1, 11)
        ]
        repaired = client.repair_questions(flagged, raw_excerpt="原文参考片段")
        assert len(calls) == 2
        assert [q["id"] for q in repaired] == [100 + i for i in range(1, 11)]
        assert all(q["answer"] == ["A"] for q in repaired)
        assert repaired[0]["explanation"] == "batch-0"
        assert repaired[9]["explanation"] == "batch-1"

        # force=True repairs even healthy questions
        calls.clear()
        forced = client.repair_questions([repaired[0]], force=True)
        assert len(calls) == 1
        assert forced[0]["id"] == 101


class TestLLMParseTextAndFile:
    def test_chunking_think_and_fence_stripping_and_canonical_schema(self, start_http_server):
        calls: List[Dict[str, Any]] = []

        def responder(payload, headers, call_idx):
            user_prompt = payload["messages"][1]["content"]
            assert "<<<BEGIN_DOCUMENT>>>" in user_prompt
            assert "<<<END_DOCUMENT>>>" in user_prompt
            content = (
                "<think>先分析一下这段文本，确保输出合法 JSON。</think>\n"
                "```json\n"
                + json.dumps(
                    {
                        "questions": [
                            {
                                "source_no": call_idx + 1,
                                "type": "单选",
                                "question": f"分段 {call_idx + 1} 解析出的标准题目？",
                                "options": ["A. 选项甲", "B. 选项乙"],
                                "answer": "b",
                                "explanation": f"第 {call_idx + 1} 段解析",
                            }
                        ]
                    },
                    ensure_ascii=False,
                )
                + "\n```"
            )
            return 200, _chat_ok(content)

        srv = start_http_server(_make_mock_llm_handler(responder, calls))
        cfg = lp.LLMConfig(base_url=f"{srv.base_url}/v1", chunk_size=1200)
        client = lp.OpenAICompatibleLLMClient(cfg)

        # Build > 2500-char multi-question input to force >= 2 chunks
        long_text = "\n\n".join(
            f"{i}. 这是第 {i} 道用于测试分块逻辑的较长题干文本，确保超过单块字符限制并按题号边界安全切分。\nA. 选项甲\nB. 选项乙\n答案：B"
            for i in range(1, 35)
        )
        progress_log = []
        qs = client.parse_text(long_text, progress_cb=lambda done, total, msg: progress_log.append((done, total, msg)))

        assert len(calls) >= 2
        assert len(qs) == len(calls)
        assert [q["id"] for q in qs] == list(range(1, len(qs) + 1))
        assert qs[0]["type"] == "single"
        assert qs[0]["options"] == {"A": "选项甲", "B": "选项乙"}
        assert qs[0]["answer"] == ["B"]
        assert qs[0]["explanation"] == "第 1 段解析"
        assert progress_log[-1][0] == progress_log[-1][1]

    def test_http_400_response_format_fallback_and_http_500_retry(self, start_http_server, monkeypatch):
        monkeypatch.setattr(lp.time, "sleep", lambda _sec: None)
        calls: List[Dict[str, Any]] = []

        def responder(payload, headers, call_idx):
            # Call 0: reject response_format with HTTP 400
            if call_idx == 0:
                assert payload.get("response_format") == {"type": "json_object"}
                return 400, {"error": "response_format json_object is unsupported by this backend"}
            # Call 1: transient HTTP 500 (response_format should now be omitted!)
            if call_idx == 1:
                assert "response_format" not in payload
                return 500, {"error": "temporary server overload"}
            # Call 2: succeeds without response_format
            assert "response_format" not in payload
            return 200, _chat_ok(
                json.dumps(
                    {
                        "questions": [
                            {
                                "source_no": 1,
                                "type": "judge",
                                "text": "HTTP 500 重试后应能成功解析。",
                                "options": {"A": "正确", "B": "错误"},
                                "answer": ["A"],
                                "explanation": "",
                            }
                        ]
                    },
                    ensure_ascii=False,
                )
            )

        srv = start_http_server(_make_mock_llm_handler(responder, calls))
        cfg = lp.LLMConfig(base_url=f"{srv.base_url}/v1", max_retries=3)
        client = lp.OpenAICompatibleLLMClient(cfg)

        qs = client.parse_text("1. HTTP 500 重试测试")
        assert len(calls) == 3
        assert len(qs) == 1
        assert qs[0]["type"] == "judge"
        assert qs[0]["answer"] == ["A"]

    def test_malformed_json_resilience_raises_value_error(self, start_http_server):
        calls: List[Dict[str, Any]] = []
        srv = start_http_server(
            _make_mock_llm_handler(lambda p, h, i: (200, _chat_ok("这不是合法的JSON输出")), calls)
        )
        client = lp.OpenAICompatibleLLMClient(base_url=f"{srv.base_url}/v1")

        with pytest.raises(ValueError, match="JSON"):
            client.parse_text("1. 测试异常 JSON 处理")

    def test_parse_file_case_insensitive_suffix_and_no_cache_collision(
        self, start_http_server, tmp_path: Path
    ):
        calls: List[Dict[str, Any]] = []

        def responder(payload, headers, call_idx):
            user_prompt = payload["messages"][1]["content"]
            label = "FILE_ONE" if "文件内容一" in user_prompt else "FILE_TWO"
            return 200, _chat_ok(
                json.dumps(
                    {
                        "questions": [
                            {
                                "source_no": 1,
                                "type": "short",
                                "text": f"来源 {label}",
                                "options": {},
                                "answer": f"答案 {label}",
                                "explanation": "",
                            }
                        ]
                    },
                    ensure_ascii=False,
                )
            )

        srv = start_http_server(_make_mock_llm_handler(responder, calls))
        client = lp.OpenAICompatibleLLMClient(base_url=f"{srv.base_url}/v1")

        dir1 = tmp_path / "dir1"
        dir2 = tmp_path / "dir2"
        dir1.mkdir()
        dir2.mkdir()
        # Same stem in two directories with uppercase .TXT suffix
        f1 = dir1 / "QUIZ.TXT"
        f2 = dir2 / "QUIZ.TXT"
        f1.write_text("1. 文件内容一\n答案：一", encoding="utf-8")
        f2.write_text("1. 文件内容二\n答案：二", encoding="utf-8")

        res1 = client.parse_file(str(f1))
        res2 = client.parse_file(str(f2))

        assert isinstance(res1, list) and isinstance(res2, list)
        assert res1[0]["text"] == "来源 FILE_ONE"
        assert res2[0]["text"] == "来源 FILE_TWO"
        assert not (Path(__file__).resolve().parent.parent / "cache").exists()
