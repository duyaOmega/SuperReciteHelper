#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Comprehensive tests for src/core/parser.py (golden files, bug regressions, DOCX XML, new formats, diagnostics, Pyodide isolation)."""

from __future__ import annotations

import copy
import io
import json
import subprocess
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Sequence

import pytest

from src.core import parser
from tests.conftest import (
    CONTENT_TYPES_XML,
    EXAMPLE_DIR,
    RELS_XML,
    REPO_ROOT,
    W_NS,
    build_docx_bytes,
    build_numbering_xml,
)


def _make_minimal_pdf_bytes(lines: Sequence[str]) -> bytes:
    """Build a minimal valid single-page PDF 1.4 containing ASCII text lines for pypdf."""
    stream_ops = ["BT", "/F1 12 Tf", "50 750 Td", "16 TL"]
    for idx, line in enumerate(lines):
        escaped = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        if idx == 0:
            stream_ops.append(f"({escaped}) Tj")
        else:
            stream_ops.append(f"T* ({escaped}) Tj")
    stream_ops.append("ET")
    stream_bytes = ("\n".join(stream_ops) + "\n").encode("latin-1")

    objects = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        (
            b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n"
        ),
        b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
        (
            f"5 0 obj\n<< /Length {len(stream_bytes)} >>\nstream\n".encode("latin-1")
            + stream_bytes
            + b"endstream\nendobj\n"
        ),
    ]

    buf = io.BytesIO()
    buf.write(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(buf.tell())
        buf.write(obj)
    xref_pos = buf.tell()
    buf.write(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
    buf.write(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        buf.write(f"{off:010d} 00000 n \n".encode("latin-1"))
    buf.write(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode(
            "latin-1"
        )
    )
    return buf.getvalue()


class TestGoldenExampleFiles:
    def test_golden_15_midterm_choice_docx(self):
        path = EXAMPLE_DIR / "15期中选择.docx"
        qs = parser.parse_file(str(path))
        assert len(qs) == 20
        assert all(q["type"] == "single" for q in qs)
        assert all(bool(q["answer"]) for q in qs)
        assert all(d["severity"] == "ok" for d in parser.diagnose_questions(qs))

        # Q5 preserves multiline C++ code & 4-space indentation
        q5 = qs[4]
        assert q5["source_no"] == 5
        assert q5["answer"] == ["C"]
        assert "\n" in q5["text"]
        assert "class A" in q5["text"]
        assert "int main()" in q5["text"]
        assert "    A* a1[3];" in q5["text"]
        assert "    A a2[2];" in q5["text"]
        assert q5["options"] == {"A": "2", "B": "3", "C": "4", "D": "5"}

        # Q18 has source_no=18, full stem + sub-items 1.-4., answer ['C']
        q18 = qs[17]
        assert q18["source_no"] == 18
        assert "下面哪个说法是对的" in q18["text"]
        for marker in ("1.", "2.", "3.", "4."):
            assert marker in q18["text"]
        assert q18["answer"] == ["C"]

        # Q19 has source_no=19, options A-E, answer ['D']
        q19 = qs[18]
        assert q19["source_no"] == 19
        assert "静态成员函数" in q19["text"]
        for marker in ("1.", "2.", "3.", "4."):
            assert marker in q19["text"]
        assert set(q19["options"].keys()) == {"A", "B", "C", "D", "E"}
        assert q19["answer"] == ["D"]

        # Q20 Option D has zero footer leak
        q20 = qs[19]
        assert q20["source_no"] == 20
        assert q20["answer"] == ["A"]
        assert "试题结束" not in q20["options"]["D"]
        assert "程序设计实习" not in q20["options"]["D"]

    def test_golden_xigai_recitation_docx(self):
        path = EXAMPLE_DIR / "习概背诵资料（简化版）（含往年题答案）-尚学.docx"
        qs = parser.parse_file(str(path))
        assert len(qs) == 54
        assert all(q["type"] == "short" for q in qs)
        assert sum(1 for q in qs if q["type"] == "blank") == 0
        assert all(isinstance(q["answer"], str) and q["answer"].strip() for q in qs)
        assert all(d["severity"] == "ok" for d in parser.diagnose_questions(qs))

    def test_golden_bixiu_total_bank_docx(self):
        path = EXAMPLE_DIR / "必修总题库（纯文字）.docx"
        qs = parser.parse_file(str(path))
        assert len(qs) == 192
        counts = Counter(q["type"] for q in qs)
        assert counts == {"single": 101, "multi": 49, "judge": 42}
        assert all(bool(q["answer"]) for q in qs)

        diags = parser.diagnose_questions(qs)
        assert all(d["severity"] != "error" for d in diags)
        dup_pairs = {
            tuple(sorted([d["id"], *d["duplicate_of"]]))
            for d in diags
            if "duplicate_group" in d["issues"]
        }
        assert len(dup_pairs) == 2
        assert dup_pairs == {(155, 167), (158, 179)}

    def test_golden_kemu1_txt(self):
        path = EXAMPLE_DIR / "科目一题库.txt"
        qs = parser.parse_file(str(path))
        assert len(qs) == 18
        counts = Counter(q["type"] for q in qs)
        assert counts == {"single": 9, "judge": 9}
        assert all(bool(q["answer"]) for q in qs)
        assert all(d["severity"] == "ok" for d in parser.diagnose_questions(qs))


class TestTargetedBugRegressions:
    def test_standalone_answer_label_does_not_truncate_subsequent_questions(self):
        text = (
            "1. 简述操作系统的两大主要特征。\n"
            "答案：\n"
            "并发性与共享性是最基本的两大特征。\n\n"
            "2. 简述死锁产生的四个必要条件。\n"
            "答案：\n"
            "互斥、占有并等待、非抢占、循环等待。\n\n"
            "3. TCP 三次握手的作用是什么？\n"
            "答案：\n"
            "确认双方的发送与接收能力并同步初始序列号。"
        )
        qs = parser.parse_text(text)
        assert len(qs) == 3
        assert [q["source_no"] for q in qs] == [1, 2, 3]
        assert "并发性" in qs[0]["answer"]
        assert "循环等待" in qs[1]["answer"]
        assert "初始序列号" in qs[2]["answer"]

    def test_mid_sentence_phrases_and_inline_numbers_do_not_erroneously_split(self):
        text = (
            "1. 关于1、2、3的说法，请回答：其中第二个答案：为何成立？\n"
            "A. 1) 正确且完整\n"
            "B. 2) 仅部分成立\n"
            "答案：A\n"
        )
        qs = parser.parse_text(text)
        assert len(qs) == 1
        assert "关于1、2、3的说法" in qs[0]["text"]
        assert "请回答：" in qs[0]["text"]
        assert "第二个答案：" in qs[0]["text"]
        assert qs[0]["options"] == {"A": "1) 正确且完整", "B": "2) 仅部分成立"}
        assert qs[0]["answer"] == ["A"]

    def test_a_dot_name_inside_stem_does_not_trigger_false_option_split(self):
        text_choice = (
            "1. 经济学家A.史密斯在《国富论》中提出了什么核心概念？\n"
            "A. 看不见的手\n"
            "B. 有效需求不足\n"
            "C. 比较优势理论\n"
            "答案：A\n\n"
            "2. 请评价A.史密斯的古典经济学贡献。\n"
            "答案：奠定了现代市场经济理论基础。\n"
        )
        qs = parser.parse_text(text_choice)
        assert len(qs) == 2
        assert "A.史密斯" in qs[0]["text"]
        assert qs[0]["options"] == {"A": "看不见的手", "B": "有效需求不足", "C": "比较优势理论"}
        assert qs[0]["answer"] == ["A"]

        assert qs[1]["type"] == "short"
        assert "A.史密斯" in qs[1]["text"]
        assert qs[1]["options"] == {}

    def test_explicit_multi_tag_retained_even_with_single_or_empty_answer(self):
        text = (
            "1. 【多选题】以下哪些属于面向对象特性？\n"
            "A. 封装\n"
            "B. 指针算术\n"
            "答案：A\n\n"
            "2. 【多选题】以下哪些属于非关系型数据库？\n"
            "A. Redis\n"
            "B. MongoDB\n"
            "答案：\n"
        )
        qs = parser.parse_text(text)
        assert len(qs) == 2
        assert qs[0]["type"] == "multi"
        assert qs[0]["answer"] == ["A"]
        assert qs[1]["type"] == "multi"
        assert qs[1]["answer"] == []

    def test_explanation_extraction_variants(self):
        text = (
            "1. HTTP 默认端口号是？\nA. 80\nB. 443\n答案：A\n解析：HTTP 默认使用 80 端口。\n\n"
            "2. HTTPS 默认端口号是？\nA. 80\nB. 443\n答案：B\n答案解析：HTTPS 默认使用 443 端口。\n\n"
            "3. SSH 默认端口号是？\nA. 21\nB. 22\n答案：B\n详解：SSH 协议默认监听 22 端口。\n"
        )
        qs = parser.parse_text(text)
        assert len(qs) == 3
        assert qs[0]["answer"] == ["A"] and "80 端口" in qs[0]["explanation"]
        assert qs[1]["answer"] == ["B"] and "443 端口" in qs[1]["explanation"]
        assert qs[2]["answer"] == ["B"] and "22 端口" in qs[2]["explanation"]

    def test_table_answer_key_off_by_zero_regression(self):
        # Stray answer token ("D") before any pending question number must NOT shift Q1/Q2 answers
        lines = ["D", "1", "2", "A", "C"]
        keys = parser._extract_answer_keys_from_lines(lines)
        assert keys["generic"] == {1: "A", 2: "C"}

        # End-to-end with trailing answer section containing a stray leading token
        doc = (
            "1. 第一题题干？\nA. 甲\nB. 乙\n\n"
            "2. 第二题题干？\nA. 丙\nB. 丁\n\n"
            "参考答案：\n"
            "D\n1\n2\nA\nB\n"
        )
        qs = parser.parse_text(doc)
        assert len(qs) == 2
        assert qs[0]["answer"] == ["A"]
        assert qs[1]["answer"] == ["B"]


class TestDocxXmlStylesTablesNumberingAndSecurity:
    def test_style_clues_red_highlight_bold_toggle_and_candidates(self):
        data = build_docx_bytes(
            [
                "1. 红色字体标识正确答案的单选题？",
                {"runs": [{"text": "A. 干扰项一"}]},
                {"runs": [{"text": "B. 标红正确项", "color": "FF0000"}]},
                {"runs": [{"text": "C. 干扰项二"}]},
                "2. 高亮标识正确答案的多选题？",
                {"runs": [{"text": "A. 高亮项一", "highlight": "yellow"}]},
                {"runs": [{"text": "B. 普通项"}]},
                {"runs": [{"text": "C. 高亮项二", "highlight": "yellow"}]},
                "3. 加粗标识正确答案的单选题？",
                {"runs": [{"text": "A. 普通选项"}]},
                {"runs": [{"text": "B. 加粗正确项", "bold": True}]},
                "4. 底纹标识正确答案的单选题？",
                {"runs": [{"text": "A. 底纹正确项", "shading": "FFFF00"}]},
                {"runs": [{"text": "B. 普通干扰项"}]},
                # Also include an underlined knowledge statement so 样式填空模式 candidate appears
                {
                    "runs": [
                        {"text": "计算机网络中，"},
                        {"text": "传输控制协议", "underline": True},
                        {"text": "提供面向连接的可靠字节流服务。"},
                    ]
                },
            ]
        )

        qs_styled = parser.parse_bytes(data, "styled.docx", use_style_clues=True)
        # First 4 are choice questions with style-inferred answers; 5th is styled blank
        choice_qs = [q for q in qs_styled if q["options"]]
        assert len(choice_qs) == 4
        assert choice_qs[0]["answer"] == ["B"] and choice_qs[0]["type"] == "single"
        assert choice_qs[1]["answer"] == ["A", "C"] and choice_qs[1]["type"] == "multi"
        assert choice_qs[2]["answer"] == ["B"] and choice_qs[2]["type"] == "single"
        assert choice_qs[3]["answer"] == ["A"] and choice_qs[3]["type"] == "single"

        # Disabling style clues leaves choice answers empty
        qs_plain = parser.parse_bytes(data, "styled.docx", use_style_clues=False)
        assert len(qs_plain) == 4
        assert all(q["answer"] == [] for q in qs_plain)

        # build_parse_candidates_from_bytes returns multiple distinct strategies
        candidates = parser.build_parse_candidates_from_bytes(data, "styled.docx")
        names = [name for name, _, _ in candidates]
        assert "自动识别（推荐）" in names
        assert "纯文本模式（忽略样式）" in names
        assert "样式填空模式" in names
        assert len(candidates) == 3

    def test_underlined_and_red_blank_span_inference(self):
        data = build_docx_bytes(
            [
                {
                    "runs": [
                        {"text": "1. Python 是一门"},
                        {"text": "动态类型", "underline": True},
                        {"text": "的高级编程语言。"},
                    ]
                },
                {
                    "runs": [
                        {"text": "2. 栈的数据访问遵循"},
                        {"text": "后进先出", "color": "E53935"},
                        {"text": "原则。"},
                    ]
                },
            ]
        )
        qs = parser.parse_bytes(data, "blanks.docx", use_style_clues=True)
        assert len(qs) == 2
        assert qs[0]["type"] == "blank"
        assert "______" in qs[0]["text"] and "动态类型" not in qs[0]["text"]
        assert qs[0]["answer"] == "动态类型"

        assert qs[1]["type"] == "blank"
        assert "______" in qs[1]["text"] and "后进先出" not in qs[1]["text"]
        assert qs[1]["answer"] == "后进先出"

    def test_structured_question_table_parsed_in_document_order(self):
        data = build_docx_bytes(
            [
                "1. 表格前的段落题目？",
                "A. 段落甲",
                "B. 段落乙",
                "答案：A",
                {
                    "type": "table",
                    "rows": [
                        ["题号", "题型", "题干", "A", "B", "C", "答案", "解析"],
                        ["2", "单选题", "表格中的第一道题？", "选项一", "选项二", "选项三", "B", "表格解析一"],
                        ["3", "判断题", "表格中的第二道判断题。", "正确", "错误", "", "正确", "表格解析二"],
                    ],
                },
                "4. 表格后的段落题目？",
                "A. 尾部甲",
                "B. 尾部乙",
                "答案：B",
            ]
        )
        qs = parser.parse_bytes(data, "mixed_table.docx")
        assert len(qs) == 4
        assert [q["source_no"] for q in qs] == [1, 2, 3, 4]
        assert qs[0]["text"] == "表格前的段落题目？" and qs[0]["answer"] == ["A"]
        assert qs[1]["text"] == "表格中的第一道题？" and qs[1]["answer"] == ["B"]
        assert qs[1]["explanation"] == "表格解析一"
        assert qs[2]["type"] == "judge" and qs[2]["answer"] == ["A"]
        assert qs[3]["text"] == "表格后的段落题目？" and qs[3]["answer"] == ["B"]

    def test_numpr_auto_numbering_and_numid_zero_disable(self):
        numbering = build_numbering_xml(
            [
                {
                    "numId": "1",
                    "levels": [{"ilvl": 0, "numFmt": "decimal", "lvlText": "%1.", "start": 1}],
                }
            ]
        )
        data = build_docx_bytes(
            [
                {"numPr": {"numId": "1", "ilvl": 0}, "text": "自动编号第一题？"},
                {"numPr": {"numId": "0", "ilvl": 0}, "text": "A. 选项甲"},
                {"numPr": {"numId": "0", "ilvl": 0}, "text": "B. 选项乙"},
                {"numPr": {"numId": "0", "ilvl": 0}, "text": "答案：A"},
                {"numPr": {"numId": "1", "ilvl": 0}, "text": "自动编号第二题？"},
                {"numPr": {"numId": "0", "ilvl": 0}, "text": "A. 选项丙"},
                {"numPr": {"numId": "0", "ilvl": 0}, "text": "B. 选项丁"},
                {"numPr": {"numId": "0", "ilvl": 0}, "text": "答案：B"},
            ],
            numbering_xml=numbering,
        )
        qs = parser.parse_bytes(data, "autonum.docx")
        assert len(qs) == 2
        assert [q["source_no"] for q in qs] == [1, 2]
        assert qs[0]["text"] == "自动编号第一题？" and qs[0]["answer"] == ["A"]
        assert qs[1]["text"] == "自动编号第二题？" and qs[1]["answer"] == ["B"]

    def test_zip_bomb_oversized_member_and_compressed_size_rejected(self, monkeypatch):
        # 1) Real compressed zip-bomb (> 30 MB uncompressed word/document.xml, ~30 KB compressed!)
        padding = " " * (parser.MAX_DOCX_XML_MEMBER_BYTES + 1024)
        huge_xml = (
            f'<?xml version="1.0" encoding="UTF-8"?>'
            f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:t>{padding}</w:t></w:r></w:p></w:body></w:document>'
        )
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
            zf.writestr("_rels/.rels", RELS_XML)
            zf.writestr("word/document.xml", huge_xml.encode("utf-8"))
        bomb_bytes = buf.getvalue()
        assert len(bomb_bytes) < 512 * 1024  # Highly compressed

        with pytest.raises(ValueError, match="超出安全限制"):
            parser.parse_bytes(bomb_bytes, "bomb.docx")

        # 2) Compressed size cap guard (test via monkeypatch to avoid 50MB RAM allocation)
        monkeypatch.setattr(parser, "MAX_DOCX_COMPRESSED_BYTES", 1024)
        small_docx = build_docx_bytes(["1. 普通题目？\nA. 一\nB. 二\n答案：A"] * 30)
        assert len(small_docx) > 1024
        with pytest.raises(ValueError, match="超出安全限制"):
            parser.parse_bytes(small_docx, "too_big.docx")


class TestFormatsRoundTripsDiagnosticsAndIsolation:
    def _sample_mixed_bank(self):
        return [
            {
                "id": 1,
                "source_no": 1,
                "type": "single",
                "text": "以下哪项是不可变序列？",
                "options": {"A": "list", "B": "tuple", "C": "dict"},
                "answer": ["B"],
                "explanation": "tuple 创建后不可修改。",
            },
            {
                "id": 2,
                "source_no": 2,
                "type": "multi",
                "text": "以下哪些属于关系型数据库？",
                "options": {"A": "PostgreSQL", "B": "MySQL", "C": "Redis"},
                "answer": ["A", "B"],
                "explanation": "PostgreSQL 和 MySQL 是关系型数据库。",
            },
            {
                "id": 3,
                "source_no": 3,
                "type": "judge",
                "text": "Python 中的集合（set）允许重复元素。",
                "options": {"A": "正确", "B": "错误"},
                "answer": ["B"],
                "explanation": "集合元素具有唯一性。",
            },
            {
                "id": 4,
                "source_no": 4,
                "type": "blank",
                "text": "TCP 通过 ______ 次握手建立连接。",
                "options": {},
                "answer": "三",
                "explanation": "经典三次握手。",
            },
            {
                "id": 5,
                "source_no": 5,
                "type": "short",
                "text": "简述进程与线程的区别。",
                "options": {},
                "answer": "进程是资源分配基本单位，线程是调度执行基本单位。",
                "explanation": "线程共享进程地址空间。",
            },
        ]

    def test_markdown_json_text_export_round_trips(self):
        original = self._sample_mixed_bank()

        # Markdown export + parse round-trip
        md_out = parser.export_questions_to_markdown(original, title="综合测试题库")
        md_back = parser.parse_bytes(md_out.encode("utf-8"), "export.md")
        assert len(md_back) == len(original)
        for src, got in zip(original, md_back):
            assert got["type"] == src["type"]
            assert got["text"] == src["text"]
            assert got["options"] == src["options"]
            assert got["answer"] == src["answer"]
            assert got["explanation"] == src["explanation"]

        # Markdown fenced code & pipe table parsing
        md_special = (
            "# 编程测试\n\n"
            "1. 下面代码的输出是什么？\n"
            "```python\n"
            "def f(x):\n"
            "    return x * 2\n"
            "print(f(3))\n"
            "```\n"
            "- A. 3\n"
            "- B. 6\n"
            "> **答案**：B\n\n"
            "| 题号 | 题型 | 题干 | A | B | 答案 |\n"
            "| --- | --- | --- | --- | --- | --- |\n"
            "| 2 | 单选题 | 表格题目？ | 甲 | 乙 | A |\n"
        )
        md_parsed = parser.parse_text(md_special, source_name="code.md")
        assert len(md_parsed) == 2
        assert "    return x * 2" in md_parsed[0]["text"]
        assert md_parsed[0]["answer"] == ["B"]
        assert md_parsed[1]["text"] == "表格题目？" and md_parsed[1]["answer"] == ["A"]

        # JSON export + parse round-trip (and bare list parsing)
        json_out = parser.export_questions_to_json(original, title="JSON 测试")
        json_back = parser.parse_bytes(json_out.encode("utf-8"), "export.json")
        assert len(json_back) == len(original)
        for src, got in zip(original, json_back):
            assert got["type"] == src["type"]
            assert got["text"] == src["text"]
            assert got["options"] == src["options"]
            assert got["answer"] == src["answer"]
            assert got["explanation"] == src["explanation"]

        bare_list_json = json.dumps(original, ensure_ascii=False).encode("utf-8")
        assert len(parser.parse_bytes(bare_list_json, "bare.json")) == len(original)
        with pytest.raises(ValueError, match="JSON"):
            parser.parse_bytes(b"{not valid json", "bad.json")

        # TXT export + parse round-trip
        txt_out = parser.export_questions_to_text(original, title="纯文本题库")
        txt_back = parser.parse_bytes(txt_out.encode("utf-8"), "export.txt")
        assert len(txt_back) == len(original)
        for src, got in zip(original, txt_back):
            assert got["type"] == src["type"]
            assert got["text"] == src["text"]
            assert got["options"] == src["options"]
            assert got["answer"] == src["answer"]
            assert got["explanation"] == src["explanation"]

    def test_pdf_parsing_real_synthetic_and_missing_pypdf_error(self, monkeypatch):
        # 1) Real PDF in repo root extracts cleanly
        real_pdf = REPO_ROOT / "16-作业报告.pdf"
        if real_pdf.is_file():
            extracted = parser.extract_text_by_filetype(str(real_pdf))
            assert "SuperReciteHelper" in extracted
            assert len(extracted) > 500

        # 2) Synthetic PDF parsed into structured question via pypdf
        pdf_bytes = _make_minimal_pdf_bytes(
            [
                "1. Which transport protocol is connection-oriented?",
                "A. UDP",
                "B. TCP",
                "C. ICMP",
                "B",
            ]
        )
        qs = parser.parse_bytes(pdf_bytes, "quiz.pdf")
        assert len(qs) == 1
        assert qs[0]["type"] == "single"
        assert qs[0]["options"] == {"A": "UDP", "B": "TCP", "C": "ICMP"}
        assert qs[0]["answer"] == ["B"]

        # 3) Missing pypdf raises clear Chinese RuntimeError
        monkeypatch.setitem(sys.modules, "pypdf", None)
        with pytest.raises(RuntimeError, match="pypdf"):
            parser.parse_bytes(pdf_bytes, "quiz.pdf")

    def test_doc_non_windows_clear_chinese_error(self, tmp_path: Path):
        if sys.platform == "win32":
            pytest.skip("Non-Windows .doc error guard test")
        fake_doc = tmp_path / "legacy.doc"
        fake_doc.write_bytes(b"\xd0\xcf\x11\xe0dummy")
        with pytest.raises(RuntimeError, match=r"\.docx"):
            parser.parse_file(str(fake_doc))
        with pytest.raises(RuntimeError, match=r"\.docx"):
            parser.parse_bytes(b"dummy", "legacy.doc")

    def test_diagnose_questions_covers_all_7_issue_codes_without_mutation(self):
        qs = [
            # 0: missing_answer + missing_options
            {"id": 1, "source_no": 1, "type": "single", "text": "缺少选项和答案的单选题？", "options": {}, "answer": []},
            # 1: single_option + invalid_answer_option (Z not in options)
            {"id": 2, "source_no": 2, "type": "single", "text": "仅一个选项且答案越界的单选题？", "options": {"A": "唯一项"}, "answer": ["Z"]},
            # 2: invalid_answer_option (multiple answers on single)
            {"id": 3, "source_no": 3, "type": "single", "text": "单选题却填了两个答案？", "options": {"A": "甲", "B": "乙"}, "answer": ["A", "B"]},
            # 3: short_stem
            {"id": 4, "source_no": 4, "type": "short", "text": "太短", "options": {}, "answer": "有答案"},
            # 4 & 5: duplicate_group
            {"id": 5, "source_no": 5, "type": "short", "text": "这是一道完全重复的简答题题干", "options": {}, "answer": "答案一"},
            {"id": 6, "source_no": 6, "type": "short", "text": "这是一道完全重复的简答题题干", "options": {}, "answer": "答案一"},
            # 6: unmasked_blank
            {"id": 7, "source_no": 7, "type": "blank", "text": "这是一道没有下划线或空括号的填空题。", "options": {}, "answer": "空位答案"},
            # 7: healthy ok
            {"id": 8, "source_no": 8, "type": "single", "text": "完全健康的标准单选题？", "options": {"A": "甲", "B": "乙"}, "answer": ["A"]},
        ]
        snapshot = copy.deepcopy(qs)
        diags = parser.diagnose_questions(qs)
        assert qs == snapshot  # Must not mutate input dicts!
        assert len(diags) == len(qs)

        all_codes = {code for d in diags for code in d["issues"]}
        assert all_codes == {
            "missing_answer",
            "missing_options",
            "single_option",
            "invalid_answer_option",
            "short_stem",
            "duplicate_group",
            "unmasked_blank",
        }

        assert diags[0]["severity"] == "error"
        assert set(diags[0]["issues"]) == {"missing_answer", "missing_options"}
        assert set(diags[1]["issues"]) == {"single_option", "invalid_answer_option"}
        assert diags[2]["issues"] == ["invalid_answer_option"]
        assert diags[3]["severity"] == "warning" and diags[3]["issues"] == ["short_stem"]
        assert diags[4]["issues"] == ["duplicate_group"] and diags[4]["duplicate_of"] == [6]
        assert diags[5]["issues"] == ["duplicate_group"] and diags[5]["duplicate_of"] == [5]
        assert diags[6]["severity"] == "warning" and diags[6]["issues"] == ["unmasked_blank"]
        assert diags[7]["severity"] == "ok" and diags[7]["issues"] == []

    def test_deduplicate_questions_preserves_richer_entry(self):
        qs = [
            {
                "id": 1,
                "source_no": 1,
                "type": "single",
                "text": "什么是事务的原子性？",
                "options": {"A": "要么全做要么全不做", "B": "并发隔离"},
                "answer": [],
                "explanation": "",
            },
            {
                "id": 2,
                "source_no": 2,
                "type": "single",
                "text": "什么是事务的原子性？",
                "options": {"A": "要么全做要么全不做", "B": "并发隔离"},
                "answer": ["A"],
                "explanation": "ACID 中的 Atomicity。",
            },
            {
                "id": 3,
                "source_no": 3,
                "type": "short",
                "text": "独立非重复题目。",
                "options": {},
                "answer": "独立答案",
                "explanation": "",
            },
        ]
        unique, removed = parser.deduplicate_questions(qs)
        assert removed == 1
        assert len(unique) == 2
        assert [q["id"] for q in unique] == [1, 2]
        assert unique[0]["answer"] == ["A"]
        assert unique[0]["explanation"] == "ACID 中的 Atomicity。"

    def test_mask_blank_question_text(self):
        masked = parser.mask_blank_question_text(
            "软件生命周期包含需求分析与系统测试两个关键阶段。",
            "（1）需求分析；（2）系统测试",
        )
        assert "（1）______" in masked and "（2）______" in masked
        assert "需求分析" not in masked and "系统测试" not in masked
        # Already masked text is unchanged
        assert parser.mask_blank_question_text("答案是 ______。", "内容") == "答案是 ______。"

    def test_pure_stdlib_pyodide_import_isolation(self):
        code = """
import importlib.abc
import sys

BLOCKED = ("PyQt6", "PyQt5", "PySide6", "docx", "openai", "pypdf", "win32com", "yaml")

class BlockThirdParty(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path, target=None):
        top = fullname.split(".")[0]
        if top in BLOCKED:
            raise ImportError(f"Blocked third-party import: {fullname}")
        return None

sys.meta_path.insert(0, BlockThirdParty())

import src.core
import src.core.parser
import src.core.llm_parser
import src.core.question
import src.core.question_bank
import src.core.session
import src.core.updater
import src.utils
import src.utils.common

for mod_name in sys.modules:
    top = mod_name.split(".")[0]
    assert top not in BLOCKED, f"Unexpected third-party module loaded: {mod_name}"

print("PYODIDE_STDLIB_ISOLATION_OK")
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, f"stderr: {proc.stderr}"
        assert "PYODIDE_STDLIB_ISOLATION_OK" in proc.stdout
