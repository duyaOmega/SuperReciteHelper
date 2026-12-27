#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""题库解析与导出模块（纯标准库实现，兼容桌面端与 Web Pyodide）。

支持格式：
  - .txt  纯文本（多编码自动探测）
  - .docx Word 文档（纯 stdlib zipfile + XML：段落与表格按文档顺序解析、
          w:numPr 自动编号恢复、红字/下划线/高亮/底纹/加粗样式答案线索、Zip-Bomb 防护）
  - .md   Markdown（保留代码块、识别标题/引用答案/表格）
  - .json SuperReciteHelper 规范 JSON（对象 {"questions": [...]} 或裸数组 [...]）
  - .pdf  PDF 纯文本（按需惰性导入 pypdf）
  - .doc  旧版 Word（Windows 下按需调用 Word COM，其余平台给出清晰提示）
"""

from __future__ import annotations

import io
import json
import os
import re
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

# --- 常量与规范 ------------------------------------------------------------

SUPPORTED_EXTENSIONS = ('.txt', '.docx', '.doc', '.md', '.pdf', '.json')
VALID_QUESTION_TYPES = ('single', 'multi', 'judge', 'blank', 'short')

# Zip-Bomb / 异常超大 XML 防护上限
MAX_DOCX_COMPRESSED_BYTES = 50 * 1024 * 1024          # 50 MB
MAX_DOCX_XML_MEMBER_BYTES = 30 * 1024 * 1024          # 30 MB / 单个 XML 成员
MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES = 100 * 1024 * 1024  # 100 MB 总解压 XML 上限

W_NS_URI = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W_NS = {'w': W_NS_URI}
W_PREFIX = f'{{{W_NS_URI}}}'

FULLWIDTH_UPPER_TRANS = str.maketrans(
    'ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ',
    'ABCDEFGHIJKLMNOPQRSTUVWXYZ',
)

TYPE_LABELS_ZH = {
    'single': '单选题',
    'multi': '多选题',
    'judge': '判断题',
    'blank': '填空题',
    'short': '简答题',
}

TYPE_ALIAS_MAP = {
    'single': 'single',
    'single_choice': 'single',
    'choice': 'single',
    'mcq': 'single',
    '单选': 'single',
    '单选题': 'single',
    '单项选择题': 'single',
    '选择题': 'single',
    'multi': 'multi',
    'multiple': 'multi',
    'multi_choice': 'multi',
    'multiple_choice': 'multi',
    '多选': 'multi',
    '多选题': 'multi',
    '多项选择题': 'multi',
    '不定项选择题': 'multi',
    '不定项': 'multi',
    'judge': 'judge',
    'tf': 'judge',
    'true_false': 'judge',
    'boolean': 'judge',
    '判断': 'judge',
    '判断题': 'judge',
    '是非题': 'judge',
    'blank': 'blank',
    'fill': 'blank',
    'fill_in_blank': 'blank',
    '填空': 'blank',
    '填空题': 'blank',
    'short': 'short',
    'essay': 'short',
    'qa': 'short',
    'subjective': 'short',
    '简答': 'short',
    '简答题': 'short',
    '问答': 'short',
    '问答题': 'short',
    '论述': 'short',
    '论述题': 'short',
    '辨析题': 'short',
    '名词解释': 'short',
    '材料分析题': 'short',
    '分析题': 'short',
}

# --- 正则定义 --------------------------------------------------------------

ANSWER_LABEL_RE = re.compile(
    r'^\s*(?:(?:【答案】|\[答案\])\s*[：:]?\s*|'
    r'(?:正确答案|参考答案|标准答案|答案|参考解答|答)(?:\s*[：:]\s*|\s+(?=\S)|(?=\s*$)))(.*)\s*$'
)
EXPLANATION_LABEL_RE = re.compile(
    r'^\s*(?:(?:【解析】|\[解析\]|【详解】|\[详解\])\s*[：:]?\s*|'
    r'(?:答案解析|题目解析|试题解析|参考解析|解答说明|思路解析|解析|详解)(?:\s*[：:]\s*|\s+(?=\S)|(?=\s*$)))(.*)\s*$'
)
QUESTION_START_RE = re.compile(
    r'^\s*(?:\d{1,4}(?:[、．\)]|[.](?!\d))|[一二三四五六七八九十百零]+[.、．\)])\s*'
)
QUESTION_NO_RE = re.compile(r'^\s*(\d{1,4})\s*(?:[、．\)]|[.](?!\d))')

OPTION_PREFIX_RE = re.compile(r'^\s*([A-ZＡ-Ｚ])[.、．,，\)）:：]\s*')
OPTION_TOKEN_RE = re.compile(r'([A-HＡ-Ｈ])[.、．,，\)）:：]\s*')

SECTION_HEADING_PATTERNS = (
    ('single', re.compile(r'^\s*(?:[一二三四五六七八九十\d]+[、.．]\s*)?(?:单项选择题|单选题|选择题)\s*(?:[（(][^）)]*[）)])?\s*$')),
    ('multi',  re.compile(r'^\s*(?:[一二三四五六七八九十\d]+[、.．]\s*)?(?:多项选择题|多选题|不定项选择题)\s*(?:[（(][^）)]*[）)])?\s*$')),
    ('judge',  re.compile(r'^\s*(?:[一二三四五六七八九十\d]+[、.．]\s*)?(?:判断题|是非题)\s*(?:[（(][^）)]*[）)])?\s*$')),
    ('blank',  re.compile(r'^\s*(?:[一二三四五六七八九十\d]+[、.．]\s*)?填空题\s*(?:[（(][^）)]*[）)])?\s*$')),
    ('short',  re.compile(r'^\s*(?:[一二三四五六七八九十\d]+[、.．]\s*)?(?:简答题|问答题|论述题|名词解释|辨析题|材料分析题)\s*(?:[（(][^）)]*[）)])?\s*$')),
)

EXPLICIT_TYPE_TAG_RE = re.compile(
    r'(?:【|\[|（|\()\s*(单项选择|多项选择|不定项选择|单选|多选|判断|是非|填空|简答|问答|论述|辨析|名词解释|材料分析)题?\s*(?:】|\]|）|\))'
)
TRAILING_META_TYPE_RE = re.compile(r'〔[^〕]*?(?:·|\s)(填空|简答|单选|多选|判断)〕\s*$')

ANSWER_SECTION_HEADER_RE = re.compile(
    r'^\s*(?:[一二三四五六七八九十\d]+[、.．]\s*)?'
    r'(?:(?:单选|多选|判断|填空|简答|选择)题\s*)?'
    r'(?:参考答案|标准答案|答案汇总|答案速查|答案表|试题答案|答案)'
    r'(?:\s*[（(][^）)]{0,16}[）)])?\s*[：:]?\s*$'
)

END_OF_EXAM_RE = re.compile(
    r'^\s*[-—_=~*·•\s]{2,}\s*(?:试题结束|试卷结束|考试结束|题目结束|答题结束|本卷结束|以下为答案|以上为题目|完)\s*[-—_=~*·•\s]{2,}\s*$'
    r'|^\s*(?:试题结束|试卷结束|本卷结束)\s*$'
)

PAGE_NOISE_RE = re.compile(
    r'^\s*(?:'
    r'第\s*\d+\s*页(?:\s*/?\s*共\s*\d+\s*页)?'
    r'|-\s*\d+\s*-'
    r'|Page\s+\d+(?:\s*(?:/|of)\s*\d+)?'
    r'|[-—_=~*]{6,}'
    r')\s*$',
    re.IGNORECASE,
)

JUDGE_WORDS = ('正确', '错误', '对', '错', '是', '否')
TRUE_WORDS = ('正确', '对', '是', '√', 'TRUE', 'T')
FALSE_WORDS = ('错误', '错', '否', '不正确', '×', '✗', '✘', 'FALSE', 'F')


# --- 内部数据结构（用于保留 DOCX 样式线索）-----------------------------------

@dataclass
class _StyledRun:
    text: str
    is_red: bool = False
    is_colored: bool = False
    is_underline: bool = False
    is_highlight: bool = False
    is_shaded: bool = False
    is_bold: bool = False

    def has_blank_clue(self, *, allow_bold: bool = False) -> bool:
        if self.is_red or self.is_underline or self.is_highlight or self.is_shaded:
            return True
        if allow_bold and (self.is_bold or self.is_colored):
            return True
        return False


@dataclass
class _DocxLine:
    text: str
    runs: List[_StyledRun] = field(default_factory=list)
    from_numbering: bool = False


# --- 通用规范化与判别工具 --------------------------------------------------

def _clean_option_text(text: Any) -> str:
    t = re.sub(r'[\uf0b7\u2022]+', ' ', str(text or ''))
    return re.sub(r'[ \t]{2,}', ' ', t).strip()


def _normalize_answer_text(answer_text: Any) -> str:
    """标准化答案文本：去空白、转大写、全角字母转半角。"""
    text = re.sub(r'\s+', '', str(answer_text or '')).upper()
    return text.translate(FULLWIDTH_UPPER_TRANS)


def _clean_answer_text(answer_text: Any) -> str:
    t = str(answer_text or '').strip()
    t = re.sub(r'\n\s*\d+\s*$', '', t)
    t = re.sub(r'[；;]\s*\d+\s*$', '', t)
    return t.strip()


def _detect_section_heading(text: str) -> Optional[str]:
    t = (text or '').strip()
    if not t or len(t) > 30:
        return None
    for sec, pat in SECTION_HEADING_PATTERNS:
        if pat.match(t):
            return sec
    return None


def _extract_explicit_type_tag(text: str) -> Optional[str]:
    """从题干开头或尾部元标签中提取显式题型标记。"""
    s = (text or '').strip()
    if not s:
        return None
    # 优先匹配题干靠前位置的【多选题】/[单选题]等标签
    prefix_window = s[:40]
    m = EXPLICIT_TYPE_TAG_RE.search(prefix_window)
    if m:
        raw_tag = m.group(1)
        mapped = TYPE_ALIAS_MAP.get(raw_tag) or TYPE_ALIAS_MAP.get(raw_tag + '题')
        if mapped:
            return mapped
    m_tail = TRAILING_META_TYPE_RE.search(s)
    if m_tail:
        mapped = TYPE_ALIAS_MAP.get(m_tail.group(1))
        if mapped:
            return mapped
    return None


def _strip_explicit_type_tag(text: str) -> str:
    """仅移除题干开头已知的题型标签（如 【单选题】），保留正文中的其他【...】内容。"""
    s = (text or '').lstrip()
    m = re.match(
        r'^(?:【|\[|（|\()\s*(?:单项选择|多项选择|不定项选择|单选|多选|判断|是非|填空|简答|问答|论述|辨析|名词解释|材料分析)题?\s*(?:】|\]|）|\))\s*',
        s,
    )
    if m:
        return s[m.end():].lstrip()
    return text


def _is_code_like_line(line: str) -> bool:
    """启发式判断某行是否像程序代码行（需要保留缩进与换行）。"""
    if not line:
        return False
    stripped = line.strip()
    if not stripped:
        return False
    if line.startswith(('    ', '\t')) and not re.search(r'^[\u4e00-\u9fff]{6,}', stripped):
        return True
    has_cjk = bool(re.search(r'[\u4e00-\u9fff]', stripped))
    if not has_cjk and any(
        tok in stripped for tok in ('{', '}', ';', '#include', '::', '->', 'def ', 'class ', 'return ', 'int ', 'void ', 'printf(', 'cout', 'std::')
    ):
        return True
    return False


def _normalize_extracted_text(text: str) -> str:
    """规范化提取文本：安全拆分粘连答案/解析标签，绝不误拆句中文本或编号。"""
    if not text:
        return ''
    t = str(text).replace('\r\n', '\n').replace('\r', '\n').replace('\u3000', ' ')

    # 1) 拆分同一行中粘连的多字明确答案/解析标签（如 "B. 错误正确答案：A解析：..."）
    #    无方括号的标签必须紧跟冒号，避免误拆“文末附参考答案。”“第二个答案：”“请回答：”等正文。
    t = re.sub(
        r'(?<![\n的个种项条次套份附见含有无])(正确答案|参考答案|标准答案|答案解析|题目解析|试题解析|参考解析)\s*([：:])',
        r'\n\1\2',
        t,
    )
    t = re.sub(
        r'(?<!\n)(【答案】|\[答案\]|【解析】|\[解析\]|【详解】|\[详解\])',
        r'\n\1',
        t,
    )
    #    短标签（答案：/答：/解析：/详解：）仅在空白或句末/闭合标点后才换行拆分
    t = re.sub(
        r'(?<=[\s。！？!?；;\)）】\]])(答案|答|解析|详解)([：:])',
        r'\n\1\2',
        t,
    )

    # 2) 仅当行内明确出现“答案：A 2. 下一题”这类紧跟在简短客观题答案后的新题号时才换行，
    #    不再对普通句子中的 “关于1、2、3的说法” 或 “A. 1) 正确” 做全局破坏性拆分。
    t = re.sub(
        r'((?:正确答案|参考答案|标准答案|答案)\s*[：:]\s*(?:[A-HＡ-Ｈ]{1,8}|正确|错误|对|错))[ \t]+(\d{1,4}(?:[、．\)]|[.](?!\d)))',
        r'\1\n\2',
        t,
    )

    # 清理多余连续空行，但保留代码行前导缩进
    lines = [ln.rstrip() for ln in t.split('\n')]
    t = '\n'.join(lines)
    t = re.sub(r'\n{3,}', '\n\n', t)
    return t.strip('\n')


def _looks_like_option_line(text: str) -> bool:
    if not text:
        return False
    s = text.strip()
    if OPTION_PREFIX_RE.match(s):
        return True
    # 同一行含 A. ... B. ...（按顺序）
    return len(_split_inline_options_in_line(s, start_letter='A')) >= 2


def _has_option_structure(lines: Sequence[str]) -> bool:
    if not lines:
        return False
    # 检查以 A/B 等开头的行
    prefix_letters = []
    for ln in lines:
        m = OPTION_PREFIX_RE.match(ln.strip())
        if m:
            letter = m.group(1).translate(FULLWIDTH_UPPER_TRANS)
            if letter not in prefix_letters:
                prefix_letters.append(letter)
    if 'A' in prefix_letters and 'B' in prefix_letters:
        return True
    # 检查行内选项结构（至少含 A 与 B 按顺序出现）
    for ln in lines:
        opts = _split_inline_options_in_line(ln.strip(), start_letter='A')
        if len(opts) >= 2 and opts[0][0] == 'A' and opts[1][0] == 'B':
            return True
    return False


def _looks_like_question_start_line(text: str) -> bool:
    """判断是否像“新题开始”，避免把代码行或纯数字行误判成题号。"""
    t = (text or '').strip()
    if not QUESTION_START_RE.match(t):
        return False
    body = QUESTION_START_RE.sub('', t, count=1).strip()
    if not body:
        return False
    if _is_code_like_line(body):
        return False
    return True


def _extract_question_no(text: str) -> Optional[int]:
    m = QUESTION_NO_RE.match((text or '').strip())
    return int(m.group(1)) if m else None


def _strip_no_answer_appendix(text: str) -> str:
    """去掉文末“无答案版”等复习附录，避免混入最后一题答案。"""
    lines = str(text or '').split('\n')
    for i, line in enumerate(lines):
        if re.fullmatch(r'\s*(?:无答案版|无答案版题目|无答案题目)\s*', line):
            return '\n'.join(lines[:i]).strip('\n')
    return text


def _strip_exam_end_footer(text: str) -> str:
    """截断“————————试题结束————————”及其后的试卷页脚噪声。"""
    lines = str(text or '').split('\n')
    for i, line in enumerate(lines):
        if END_OF_EXAM_RE.match(line.strip()):
            # 仅在前面已有足够题目内容时截断
            if i >= 3:
                return '\n'.join(lines[:i]).rstrip('\n')
    return text


def _looks_like_answer_token(text: str) -> bool:
    if not text:
        return False
    s = text.strip()
    if OPTION_PREFIX_RE.match(s):
        return False
    if s in JUDGE_WORDS or s in ('√', '×', '对', '错'):
        return True
    cleaned = re.sub(r'[\s,，、;；/\\]+', '', _normalize_answer_text(s))
    if cleaned and re.fullmatch(r'[A-H]{1,8}', cleaned):
        return True
    return False


def _is_judge_options(options: Dict[str, str]) -> bool:
    if set(options.keys()) != {'A', 'B'}:
        return False
    a, b = options.get('A', '').strip(), options.get('B', '').strip()
    return any(w in a for w in JUDGE_WORDS) and any(w in b for w in JUDGE_WORDS)


def _has_blank_placeholder(question_text: str) -> bool:
    """检查题干是否包含真实挖空占位符（下划线或空括号）。"""
    t = str(question_text or '')
    patterns = (
        r'[_＿﹍]{2,}',
        r'（\s*）',
        r'\(\s*\)',
        r'【\s*】',
        r'\[\s*\]',
        r'（\s*[_＿﹍\s]+\s*）',
        r'\(\s*[_＿﹍\s]+\s*\)',
    )
    return any(re.search(p, t) for p in patterns)


def _is_blank_question(question_text: str) -> bool:
    t = str(question_text or '')
    if _has_blank_placeholder(t):
        return True
    return bool(re.search(r'(?:填空题|·填空|【填空】|\[填空\])', t))


def _extract_choice_answer(answer_text: Any, options: Dict[str, str]) -> List[str]:
    """从答案文本中提取选项字母（支持 A-Z、A/B/C、AB、A,C 及判断词/选项文本反推）。"""
    raw = str(answer_text or '').strip()
    if not raw:
        return []

    valid_keys = set(options.keys()) if options else set('ABCDEFGH')
    norm = _normalize_answer_text(raw)

    # 1) 优先处理纯选项字母组合（如 "A"、"ABC"、"A、B、C"、"选A,C"）
    stripped_prefix = re.sub(r'^(?:选|选项|答案为|答案是|答案|正确选项为|正确选项)+', '', norm)
    compact = re.sub(r'[\s,，、;；/\\+和与及.．。()（）【】\[\]]+', '', stripped_prefix)
    if compact and all(ch in valid_keys for ch in compact):
        return sorted(set(compact))

    # 2) 判断题文本匹配（先于散落字母匹配，避免把 "True"/"False" 拆成字母）
    if len(options) == 2:
        raw_upper = raw.upper()
        is_true = any(w in raw for w in ('正确', '对', '是', '√')) or raw_upper in ('T', 'TRUE', 'YES')
        is_false = any(w in raw for w in ('错误', '错', '否', '不正确', '×', '✗', '✘')) or raw_upper in ('F', 'FALSE', 'NO')
        # 注意："不正确" 同时包含 "正确"，故先判 is_false
        if is_false:
            for k, v in sorted(options.items()):
                opt = v.strip()
                if any(w in opt for w in ('错误', '错', '否', '不正确', '×')):
                    return [k]
        elif is_true:
            for k, v in sorted(options.items()):
                opt = v.strip()
                if any(w in opt for w in ('正确', '对', '是', '√')) and '不正确' not in opt:
                    return [k]

    # 3) 匹配选项正文
    if options:
        for k, v in sorted(options.items()):
            opt = v.strip()
            if opt and (opt == raw or (len(opt) >= 2 and opt in raw) or (len(raw) >= 2 and raw in opt)):
                return [k]

    # 4) 从混合文本中提取独立的选项字母（不拆英文单词内部字母）
    standalone = []
    for m in re.finditer(r'(?<![A-Za-z])([A-Z]{1,8})(?![A-Za-z])', norm):
        token = m.group(1)
        if all(ch in valid_keys for ch in token):
            for ch in token:
                if ch not in standalone:
                    standalone.append(ch)
    if standalone:
        return sorted(standalone)

    # 5) 兼容历史行为：无选项字典时兜底提取 A-H
    if not options:
        fallback = re.findall(r'[A-H]', norm)
        if fallback:
            return sorted(set(fallback))
    return []


# --- 编码与文件读取（纯 stdlib + 可选 pypdf / win32com）--------------------

def _decode_text_bytes(data: bytes, source_name: str = '') -> str:
    for enc in ('utf-8-sig', 'utf-8', 'utf-16', 'utf-16-le', 'utf-16-be', 'gb18030', 'gbk'):
        try:
            return data.decode(enc)
        except Exception:
            continue
    raise ValueError(f'无法读取文本编码：{source_name or "<bytes>"}')


def _read_text_file(filepath: str) -> str:
    with open(filepath, 'rb') as f:
        return _decode_text_bytes(f.read(), filepath)


def _safe_read_zip_member(
    zf: zipfile.ZipFile,
    member_name: str,
    *,
    max_bytes: Optional[int] = None,
    budget: Optional[List[int]] = None,
) -> bytes:
    """带解压大小上限检查地读取 Zip 成员，防止 Zip-Bomb 内存耗尽。"""
    limit = MAX_DOCX_XML_MEMBER_BYTES if max_bytes is None else max_bytes
    info = zf.getinfo(member_name)
    if info.file_size > limit:
        raise ValueError(f'DOCX 内部文件 {member_name} 体积超出安全限制（{info.file_size} 字节）。')
    with zf.open(info, 'r') as fp:
        data = fp.read(limit + 1)
    if len(data) > limit:
        raise ValueError(f'DOCX 内部文件 {member_name} 实际解压体积超出安全限制。')
    if budget is not None:
        budget[0] += len(data)
        if budget[0] > MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES:
            raise ValueError('DOCX 文档解压总大小超出安全限制，已中止解析。')
    return data


# --- DOCX XML 解析引擎（w:body 顺序 + 表格 + w:numPr + w:rPr 样式线索）-----

def _is_rgb_red(rgb_hex: str) -> bool:
    h = (rgb_hex or '').strip().lstrip('#').upper()
    if len(h) == 8:
        h = h[-6:]
    if len(h) != 6 or not re.fullmatch(r'[0-9A-F]{6}', h):
        return False
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r >= 150 and (r - max(g, b)) >= 60


def _is_rgb_colored(rgb_hex: str) -> bool:
    h = (rgb_hex or '').strip().lstrip('#').upper()
    if len(h) == 8:
        h = h[-6:]
    if len(h) != 6 or not re.fullmatch(r'[0-9A-F]{6}', h):
        return False
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    # 排除纯黑/深灰与纯白/极浅灰
    if max(r, g, b) <= 70 and (max(r, g, b) - min(r, g, b)) <= 15:
        return False
    if min(r, g, b) >= 240:
        return False
    return True


def _xml_bool_on(el: Optional[ET.Element]) -> bool:
    if el is None:
        return False
    val = (el.get(W_PREFIX + 'val') or '').strip().lower()
    return val not in ('0', 'false', 'off', 'none')


def _has_nondefault_shading(container: Optional[ET.Element]) -> bool:
    if container is None:
        return False
    for shd in container.findall('w:shd', W_NS):
        fill = (shd.get(W_PREFIX + 'fill') or '').strip().upper()
        color = (shd.get(W_PREFIX + 'color') or '').strip().upper()
        val = (shd.get(W_PREFIX + 'val') or '').strip().lower()
        if fill and fill not in ('AUTO', 'FFFFFF', '00000000'):
            return True
        if color and color not in ('AUTO', 'FFFFFF', '000000', '00000000'):
            return True
        if val and val not in ('clear', 'nil', 'none'):
            return True
    return False


def _inspect_run_style(r_el: ET.Element, p_pr_el: Optional[ET.Element]) -> Tuple[bool, bool, bool, bool, bool, bool]:
    """提取 run 的样式线索：(is_red, is_colored, is_underline, is_highlight, is_shaded, is_bold)。"""
    r_pr = r_el.find('w:rPr', W_NS)
    p_rpr = p_pr_el.find('w:rPr', W_NS) if p_pr_el is not None else None

    is_red = False
    is_colored = False
    is_underline = False
    is_highlight = False
    is_shaded = False
    is_bold = False

    # 颜色
    color_el = r_pr.find('w:color', W_NS) if r_pr is not None else None
    if color_el is None and p_rpr is not None:
        color_el = p_rpr.find('w:color', W_NS)
    if color_el is not None:
        val = (color_el.get(W_PREFIX + 'val') or '').strip()
        if val and val.lower() != 'auto':
            is_red = _is_rgb_red(val)
            is_colored = is_red or _is_rgb_colored(val)

    # 下划线
    u_el = r_pr.find('w:u', W_NS) if r_pr is not None else None
    if u_el is not None:
        is_underline = _xml_bool_on(u_el)

    # 高亮
    hl_el = r_pr.find('w:highlight', W_NS) if r_pr is not None else None
    if hl_el is not None:
        hl_val = (hl_el.get(W_PREFIX + 'val') or '').strip().lower()
        if hl_val and hl_val not in ('none', 'white'):
            is_highlight = True

    # 底纹/背景色
    if _has_nondefault_shading(r_pr) or _has_nondefault_shading(p_pr_el):
        is_shaded = True

    # 加粗
    b_el = r_pr.find('w:b', W_NS) if r_pr is not None else None
    bcs_el = r_pr.find('w:bCs', W_NS) if r_pr is not None else None
    if b_el is not None:
        is_bold = _xml_bool_on(b_el)
    elif bcs_el is not None:
        is_bold = _xml_bool_on(bcs_el)

    return is_red, is_colored, is_underline, is_highlight, is_shaded, is_bold


def _int_to_chinese(n: int) -> str:
    digits = '零一二三四五六七八九'
    if n <= 0:
        return str(n)
    if n < 10:
        return digits[n]
    if n < 20:
        return '十' + ('' if n == 10 else digits[n % 10])
    if n < 100:
        tens, ones = divmod(n, 10)
        return digits[tens] + '十' + ('' if ones == 0 else digits[ones])
    return str(n)


def _int_to_roman(n: int) -> str:
    if n <= 0 or n >= 4000:
        return str(n)
    table = (
        (1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'),
        (100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'),
        (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I'),
    )
    out = []
    for val, sym in table:
        while n >= val:
            out.append(sym)
            n -= val
    return ''.join(out)


def _format_num_value(n: int, num_fmt: str) -> str:
    fmt = (num_fmt or 'decimal').strip()
    if fmt in ('bullet', 'none'):
        return ''
    if fmt == 'upperLetter':
        if 1 <= n <= 26:
            return chr(ord('A') + n - 1)
        return str(n)
    if fmt == 'lowerLetter':
        if 1 <= n <= 26:
            return chr(ord('a') + n - 1)
        return str(n)
    if fmt == 'upperRoman':
        return _int_to_roman(n)
    if fmt == 'lowerRoman':
        return _int_to_roman(n).lower()
    if 'chinese' in fmt.lower() or 'ideograph' in fmt.lower() or 'taiwanese' in fmt.lower():
        return _int_to_chinese(n)
    return str(n)


def _parse_docx_numbering(zf: zipfile.ZipFile, budget: List[int]) -> Dict[str, Dict[int, Dict[str, Any]]]:
    """解析 word/numbering.xml，返回 numId -> {ilvl: {numFmt, lvlText, start}}。"""
    if 'word/numbering.xml' not in zf.namelist():
        return {}
    try:
        root = ET.fromstring(_safe_read_zip_member(zf, 'word/numbering.xml', budget=budget))
    except Exception:
        return {}

    abstract_defs: Dict[str, Dict[int, Dict[str, Any]]] = {}
    for ab in root.findall('w:abstractNum', W_NS):
        ab_id = ab.get(W_PREFIX + 'abstractNumId')
        if ab_id is None:
            continue
        lvls: Dict[int, Dict[str, Any]] = {}
        for lvl in ab.findall('w:lvl', W_NS):
            ilvl_s = lvl.get(W_PREFIX + 'ilvl')
            if ilvl_s is None:
                continue
            try:
                ilvl = int(ilvl_s)
            except ValueError:
                continue
            nf_el = lvl.find('w:numFmt', W_NS)
            lt_el = lvl.find('w:lvlText', W_NS)
            st_el = lvl.find('w:start', W_NS)
            try:
                start_val = int(st_el.get(W_PREFIX + 'val')) if st_el is not None else 1
            except (TypeError, ValueError):
                start_val = 1
            lvls[ilvl] = {
                'numFmt': (nf_el.get(W_PREFIX + 'val') if nf_el is not None else 'decimal') or 'decimal',
                'lvlText': (lt_el.get(W_PREFIX + 'val') if lt_el is not None else f'%{ilvl + 1}.') or f'%{ilvl + 1}.',
                'start': start_val,
            }
        abstract_defs[ab_id] = lvls

    num_map: Dict[str, Dict[int, Dict[str, Any]]] = {}
    for num in root.findall('w:num', W_NS):
        num_id = num.get(W_PREFIX + 'numId')
        ref = num.find('w:abstractNumId', W_NS)
        if num_id is None or ref is None:
            continue
        ab_id = ref.get(W_PREFIX + 'val')
        base = {k: dict(v) for k, v in abstract_defs.get(ab_id, {}).items()}
        for ov in num.findall('w:lvlOverride', W_NS):
            ilvl_s = ov.get(W_PREFIX + 'ilvl')
            try:
                ilvl = int(ilvl_s)
            except (TypeError, ValueError):
                continue
            st_ov = ov.find('w:startOverride', W_NS)
            if st_ov is not None:
                try:
                    base.setdefault(ilvl, {'numFmt': 'decimal', 'lvlText': f'%{ilvl + 1}.', 'start': 1})
                    base[ilvl]['start'] = int(st_ov.get(W_PREFIX + 'val'))
                except (TypeError, ValueError):
                    pass
            lvl_ov = ov.find('w:lvl', W_NS)
            if lvl_ov is not None:
                nf_el = lvl_ov.find('w:numFmt', W_NS)
                lt_el = lvl_ov.find('w:lvlText', W_NS)
                st_el = lvl_ov.find('w:start', W_NS)
                entry = base.setdefault(ilvl, {'numFmt': 'decimal', 'lvlText': f'%{ilvl + 1}.', 'start': 1})
                if nf_el is not None and nf_el.get(W_PREFIX + 'val'):
                    entry['numFmt'] = nf_el.get(W_PREFIX + 'val')
                if lt_el is not None and lt_el.get(W_PREFIX + 'val'):
                    entry['lvlText'] = lt_el.get(W_PREFIX + 'val')
                if st_el is not None:
                    try:
                        entry['start'] = int(st_el.get(W_PREFIX + 'val'))
                    except (TypeError, ValueError):
                        pass
        num_map[num_id] = base
    return num_map


def _parse_docx_style_numpr(zf: zipfile.ZipFile, budget: List[int]) -> Dict[str, Tuple[str, int]]:
    """解析 word/styles.xml 中段落样式继承的 (numId, ilvl)。"""
    if 'word/styles.xml' not in zf.namelist():
        return {}
    try:
        root = ET.fromstring(_safe_read_zip_member(zf, 'word/styles.xml', budget=budget))
    except Exception:
        return {}
    style_map: Dict[str, Tuple[str, int]] = {}
    for style in root.findall('w:style', W_NS):
        sid = style.get(W_PREFIX + 'styleId')
        if not sid:
            continue
        ppr = style.find('w:pPr', W_NS)
        if ppr is None:
            continue
        npr = ppr.find('w:numPr', W_NS)
        if npr is None:
            continue
        nid_el = npr.find('w:numId', W_NS)
        ilvl_el = npr.find('w:ilvl', W_NS)
        if nid_el is None:
            continue
        nid = (nid_el.get(W_PREFIX + 'val') or '0').strip()
        try:
            ilvl = int(ilvl_el.get(W_PREFIX + 'val')) if ilvl_el is not None else 0
        except (TypeError, ValueError):
            ilvl = 0
        style_map[sid] = (nid, ilvl)
    return style_map


def _iter_paragraph_runs(node: ET.Element) -> Iterable[ET.Element]:
    """按文档顺序遍历段落内的 w:r 节点，跳过修订删除 w:del。"""
    for child in node:
        local = child.tag.split('}')[-1]
        if local == 'r':
            yield child
        elif local in ('hyperlink', 'ins', 'smartTag', 'fldSimple', 'sdt', 'sdtContent', 'customXml'):
            yield from _iter_paragraph_runs(child)


def _extract_docx_paragraph_lines(
    p_el: ET.Element,
    num_map: Dict[str, Dict[int, Dict[str, Any]]],
    style_numpr: Dict[str, Tuple[str, int]],
    num_counters: Dict[Tuple[str, int], int],
) -> List[_DocxLine]:
    """将单个 w:p 转换为一个或多个 _DocxLine（支持 w:br 软换行、w:tab、w:numPr）。"""
    p_pr = p_el.find('w:pPr', W_NS)
    raw_runs: List[_StyledRun] = []

    for r_el in _iter_paragraph_runs(p_el):
        styles = _inspect_run_style(r_el, p_pr)
        pieces: List[str] = []
        for sub in r_el:
            local = sub.tag.split('}')[-1]
            if local == 't':
                pieces.append(sub.text or '')
            elif local in ('br', 'cr'):
                pieces.append('\n')
            elif local == 'tab':
                pieces.append('    ')
        chunk = ''.join(pieces)
        if chunk:
            raw_runs.append(_StyledRun(chunk, *styles))

    if not raw_runs:
        return []

    # 按软换行 \n 切分为多条视觉行，保留每个 run 的样式
    line_runs_list: List[List[_StyledRun]] = [[]]
    for run in raw_runs:
        parts = run.text.split('\n')
        for idx, part in enumerate(parts):
            if idx > 0:
                line_runs_list.append([])
            if part:
                line_runs_list[-1].append(
                    _StyledRun(
                        text=part,
                        is_red=run.is_red,
                        is_colored=run.is_colored,
                        is_underline=run.is_underline,
                        is_highlight=run.is_highlight,
                        is_shaded=run.is_shaded,
                        is_bold=run.is_bold,
                    )
                )

    # 处理 w:numPr 自动编号（仅作用在段落第一条非空行）
    num_prefix = ''
    if p_pr is not None:
        num_id: Optional[str] = None
        ilvl = 0
        npr = p_pr.find('w:numPr', W_NS)
        if npr is not None:
            nid_el = npr.find('w:numId', W_NS)
            ilvl_el = npr.find('w:ilvl', W_NS)
            if nid_el is not None:
                num_id = (nid_el.get(W_PREFIX + 'val') or '0').strip()
            if ilvl_el is not None:
                try:
                    ilvl = int(ilvl_el.get(W_PREFIX + 'val'))
                except (TypeError, ValueError):
                    ilvl = 0
        else:
            pstyle = p_pr.find('w:pStyle', W_NS)
            if pstyle is not None:
                sid = pstyle.get(W_PREFIX + 'val') or ''
                if sid in style_numpr:
                    num_id, ilvl = style_numpr[sid]

        # OOXML 规范：numId == '0' 表示显式取消编号！
        if num_id and num_id != '0':
            lvl_def = num_map.get(num_id, {}).get(ilvl)
            if lvl_def is None:
                lvl_def = {'numFmt': 'decimal', 'lvlText': f'%{ilvl + 1}.', 'start': 1}
            num_fmt = lvl_def.get('numFmt', 'decimal')
            if num_fmt not in ('bullet', 'none'):
                key = (num_id, ilvl)
                if key not in num_counters:
                    num_counters[key] = int(lvl_def.get('start', 1))
                else:
                    num_counters[key] += 1
                # 重置更深层级的计数器
                for k_existing in [k for k in num_counters if k[0] == num_id and k[1] > ilvl]:
                    del num_counters[k_existing]

                lvl_text = str(lvl_def.get('lvlText') or f'%{ilvl + 1}.')
                # 将 %1/%2... 替换为对应层级的格式化编号
                def _sub_level(m: re.Match) -> str:
                    target_lvl = int(m.group(1)) - 1
                    t_def = num_map.get(num_id, {}).get(target_lvl, {'numFmt': num_fmt})
                    t_val = num_counters.get((num_id, target_lvl), 1)
                    return _format_num_value(t_val, t_def.get('numFmt', 'decimal'))

                formatted = re.sub(r'%(\d+)', _sub_level, lvl_text).strip()
                if formatted:
                    num_prefix = formatted + ' '

    result: List[_DocxLine] = []
    prefix_applied = False
    for runs in line_runs_list:
        full = ''.join(r.text for r in runs)
        if not full.strip():
            continue
        # 保留代码缩进，仅去右侧空白
        clean_full = full.rstrip()
        if num_prefix and not prefix_applied:
            stripped_lead = clean_full.lstrip()
            # 若原文已经带题号或选项字母，则不重复叠加前缀
            if not QUESTION_START_RE.match(stripped_lead) and not OPTION_PREFIX_RE.match(stripped_lead):
                runs = [_StyledRun(text=num_prefix)] + runs
                clean_full = num_prefix + stripped_lead
                result.append(_DocxLine(text=clean_full, runs=runs, from_numbering=True))
                prefix_applied = True
                continue
            prefix_applied = True
        result.append(_DocxLine(text=clean_full, runs=runs, from_numbering=False))
    return result


# --- DOCX 表格分类与解析（题库表 / 答案表 / 排版表）-------------------------

_TABLE_HEADER_ALIASES = {
    'source_no': {'题号', '序号', '编号', 'id', 'no', 'no.'},
    'type': {'题型', '题目类型', '类型', 'type'},
    'text': {'题干', '题目', '问题', '试题', '试题内容', '题目内容', '内容', 'question', 'stem'},
    'options': {'选项', '备选项', '候选选项', 'options'},
    'answer': {'答案', '正确答案', '参考答案', '标准答案', 'answer'},
    'explanation': {'解析', '答案解析', '题目解析', '详解', '说明', '分析', 'explanation'},
}


def _match_table_column_role(header_text: str) -> Optional[str]:
    h = re.sub(r'[\s:：()（）\[\]【】]+', '', (header_text or '').strip()).lower()
    if not h:
        return None
    for role, names in _TABLE_HEADER_ALIASES.items():
        if h in names:
            return role
    # 独立选项列：A / 选项A / A选项
    m_opt = re.fullmatch(r'(?:选项)?([a-z])(?:选项)?', h)
    if m_opt:
        return f'opt_{m_opt.group(1).upper()}'
    return None


def _is_answer_key_table(rows_text: List[List[str]]) -> bool:
    """判断表格是否为纯答案对照表（如 15期中选择.docx 文末的 5 列答案表）。"""
    if len(rows_text) < 2:
        return False
    num_cells = 0
    ans_cells = 0
    other_nonempty = 0
    for row in rows_text:
        for cell in row:
            c = cell.strip()
            if not c:
                continue
            if re.fullmatch(r'\d{1,4}', c):
                num_cells += 1
            elif _looks_like_answer_token(c):
                ans_cells += 1
            elif c in ('题号', '答案', '参考答案', '标准答案', '序号', '正确答案'):
                continue
            else:
                other_nonempty += 1
    return num_cells >= 2 and ans_cells >= 2 and other_nonempty == 0


def _format_answer_key_table_lines(rows_text: List[List[str]]) -> List[_DocxLine]:
    """将答案对照表按行/列精确配对输出为 '1. B  2. C ...'，免疫尾部空单元格错位。"""
    pairs: List[Tuple[int, str]] = []
    # 情形 1：偶数行号为题号行、下一行为答案行（横向网格表）
    r = 0
    while r < len(rows_text):
        row = [c.strip() for c in rows_text[r]]
        # 检查是否是 2 列或偶数列“题号 + 答案”同行配对
        inline_pairs = []
        if len(row) >= 2 and len(row) % 2 == 0:
            ok = True
            for ci in range(0, len(row), 2):
                k, v = row[ci], row[ci + 1]
                if not k and not v:
                    continue
                if re.fullmatch(r'\d{1,4}', k) and _looks_like_answer_token(v):
                    inline_pairs.append((int(k), _normalize_answer_text(v)))
                else:
                    ok = False
                    break
            if ok and inline_pairs:
                pairs.extend(inline_pairs)
                r += 1
                continue

        # 检查两行上下配对（row[r] 全是题号，row[r+1] 全是答案）
        if r + 1 < len(rows_text):
            next_row = [c.strip() for c in rows_text[r + 1]]
            nums_in_r = [c for c in row if c and re.fullmatch(r'\d{1,4}', c)]
            ans_in_next = [c for c in next_row if c and _looks_like_answer_token(c)]
            if nums_in_r and ans_in_next:
                for ci in range(min(len(row), len(next_row))):
                    if re.fullmatch(r'\d{1,4}', row[ci]) and _looks_like_answer_token(next_row[ci]):
                        pairs.append((int(row[ci]), _normalize_answer_text(next_row[ci])))
                r += 2
                continue
        r += 1

    if pairs:
        line_str = '  '.join(f'{qno}.{ans}' for qno, ans in pairs)
        return [_DocxLine(text=line_str)]

    # 兜底：逐单元格输出
    fallback: List[_DocxLine] = []
    for row in rows_text:
        for cell in row:
            if cell.strip():
                fallback.append(_DocxLine(text=cell.strip()))
    return fallback


def _extract_cell_style_flags(cell_lines: Sequence[_DocxLine]) -> Dict[str, bool]:
    flags = {'red': False, 'highlight': False, 'shaded': False, 'underline': False, 'colored': False, 'bold': False}
    for dl in cell_lines:
        for r in dl.runs:
            if not r.text.strip():
                continue
            if r.is_red:
                flags['red'] = True
            if r.is_highlight:
                flags['highlight'] = True
            if r.is_shaded:
                flags['shaded'] = True
            if r.is_underline:
                flags['underline'] = True
            if r.is_colored:
                flags['colored'] = True
            if r.is_bold:
                flags['bold'] = True
    return flags


def _infer_answer_from_option_style_flags(
    options: Dict[str, str],
    opt_flags: Dict[str, Dict[str, bool]],
    *,
    allow_all_for_multi: bool = False,
) -> List[str]:
    """按优先级从各选项的样式标志中推断正确选项。"""
    if len(options) < 2:
        return []
    priority = (
        ('red',),
        ('highlight', 'shaded'),
        ('underline',),
        ('colored',),
        ('bold',),
    )
    keys = sorted(options.keys())
    for group in priority:
        matched = [
            k for k in keys
            if any(opt_flags.get(k, {}).get(flag, False) for flag in group)
        ]
        if 0 < len(matched) < len(keys):
            return matched
        if allow_all_for_multi and group == ('red',) and len(matched) == len(keys):
            return matched
    return []


def _try_parse_docx_question_table(
    rows_lines: List[List[List[_DocxLine]]],
    *,
    use_style_clues: bool = True,
) -> Optional[List[Dict[str, Any]]]:
    """若表格首行为题库表头（含题干 + 选项/答案列），直接逐行解析为规范题目列表。"""
    if len(rows_lines) < 2:
        return None
    header_row = [' '.join(dl.text.strip() for dl in cell).strip() for cell in rows_lines[0]]
    col_map: Dict[str, int] = {}
    opt_cols: Dict[str, int] = {}
    for ci, htext in enumerate(header_row):
        role = _match_table_column_role(htext)
        if not role:
            continue
        if role.startswith('opt_'):
            opt_cols[role[4:]] = ci
        elif role not in col_map:
            col_map[role] = ci

    if 'text' not in col_map:
        return None
    if 'answer' not in col_map and 'options' not in col_map and len(opt_cols) < 2:
        return None

    questions: List[Dict[str, Any]] = []
    for row in rows_lines[1:]:
        def _cell_text(ci: Optional[int]) -> str:
            if ci is None or ci >= len(row):
                return ''
            return '\n'.join(dl.text for dl in row[ci]).strip()

        raw_stem = _cell_text(col_map.get('text'))
        if not raw_stem:
            continue

        # 题号
        source_no: Optional[int] = None
        no_raw = _cell_text(col_map.get('source_no'))
        m_no = re.search(r'\d{1,5}', no_raw)
        if m_no:
            source_no = int(m_no.group(0))
        else:
            source_no = _extract_question_no(raw_stem)

        # 显式题型
        type_raw = _cell_text(col_map.get('type'))
        explicit_type = _normalize_question_type(type_raw) or _extract_explicit_type_tag(raw_stem)

        # 选项
        options: Dict[str, str] = {}
        opt_style_flags: Dict[str, Dict[str, bool]] = {}
        if opt_cols:
            for letter, ci in sorted(opt_cols.items()):
                val = _clean_option_text(_cell_text(ci))
                if val:
                    # 若单元格自身写了 "A. xxx"，去掉重复前缀
                    val = re.sub(rf'^{letter}[.、．,，\)）:：]\s*', '', val).strip()
                    options[letter] = val
                    if ci < len(row):
                        opt_style_flags[letter] = _extract_cell_style_flags(row[ci])
        elif 'options' in col_map:
            opt_ci = col_map['options']
            opt_cell_text = _cell_text(opt_ci)
            if opt_cell_text:
                _, parsed_opts = _extract_options_from_lines(opt_cell_text.split('\n'))
                options = parsed_opts
                if use_style_clues and opt_ci < len(row) and options:
                    opt_style_flags = _collect_option_styles_from_docx_lines(row[opt_ci], options)

        # 若选项藏在题干单元格内，尝试分离
        stem_clean_lines = raw_stem.split('\n')
        if not options:
            stem_part, inline_opts = _extract_options_from_lines(stem_clean_lines)
            if inline_opts:
                stem_clean_lines = stem_part
                options = inline_opts

        stem = _clean_stem_lines(stem_clean_lines)
        ans_raw = _clean_answer_text(_cell_text(col_map.get('answer')))
        expl_raw = _cell_text(col_map.get('explanation')).strip()

        q = _finalize_question_dict(
            stem=stem,
            options=options,
            answer_text=ans_raw,
            explanation=expl_raw,
            source_no=source_no,
            explicit_type=explicit_type,
            section_hint=None,
        )
        if q is None:
            continue

        # 无显式答案时启用表格样式线索
        if use_style_clues and q['options'] and not q['answer'] and opt_style_flags:
            inferred = _infer_answer_from_option_style_flags(
                q['options'], opt_style_flags, allow_all_for_multi=(explicit_type == 'multi')
            )
            if inferred:
                q['answer'] = inferred
                if explicit_type is None:
                    q['type'] = 'judge' if _is_judge_options(q['options']) else ('multi' if len(inferred) > 1 else 'single')

        questions.append(q)

    return questions


def _extract_docx_structure_from_bytes(
    data: bytes,
    *,
    use_style_clues: bool = True,
) -> Tuple[List[Tuple[str, Any]], List[_DocxLine]]:
    """按 w:body 顺序解析 DOCX，返回 (ordered_segments, all_plain_lines)。

    ordered_segments 元素为：
      - ('lines', list[_DocxLine])
      - ('table_questions', list[dict])
    """
    if len(data) > MAX_DOCX_COMPRESSED_BYTES:
        raise ValueError(f'DOCX 文件体积超出安全限制（最大 {MAX_DOCX_COMPRESSED_BYTES // (1024 * 1024)} MB）。')

    budget = [0]
    with zipfile.ZipFile(io.BytesIO(data), 'r') as zf:
        if 'word/document.xml' not in zf.namelist():
            raise ValueError('无效的 .docx 文件：缺少 word/document.xml。')
        doc_xml = _safe_read_zip_member(zf, 'word/document.xml', budget=budget)
        num_map = _parse_docx_numbering(zf, budget)
        style_numpr = _parse_docx_style_numpr(zf, budget)

    root = ET.fromstring(doc_xml)
    body = root.find('w:body', W_NS)
    if body is None:
        return [], []

    num_counters: Dict[Tuple[str, int], int] = {}
    segments: List[Tuple[str, Any]] = []
    all_lines: List[_DocxLine] = []

    def _append_lines(lines: List[_DocxLine]) -> None:
        if not lines:
            return
        all_lines.extend(lines)
        if segments and segments[-1][0] == 'lines':
            segments[-1][1].extend(lines)
        else:
            segments.append(('lines', list(lines)))

    def _walk_container(container: ET.Element) -> None:
        for child in container:
            local = child.tag.split('}')[-1]
            if local == 'p':
                p_lines = _extract_docx_paragraph_lines(child, num_map, style_numpr, num_counters)
                _append_lines(p_lines)
            elif local == 'sdt':
                sdt_content = child.find('w:sdtContent', W_NS)
                if sdt_content is not None:
                    _walk_container(sdt_content)
            elif local == 'tbl':
                rows_lines: List[List[List[_DocxLine]]] = []
                rows_text: List[List[str]] = []
                for tr in child.findall('w:tr', W_NS):
                    row_l: List[List[_DocxLine]] = []
                    row_t: List[str] = []
                    for tc in tr.findall('w:tc', W_NS):
                        cell_lines: List[_DocxLine] = []
                        for p in tc.findall('w:p', W_NS):
                            cell_lines.extend(
                                _extract_docx_paragraph_lines(p, num_map, style_numpr, num_counters)
                            )
                        row_l.append(cell_lines)
                        row_t.append('\n'.join(dl.text.strip() for dl in cell_lines if dl.text.strip()))
                    if any(row_t):
                        rows_lines.append(row_l)
                        rows_text.append(row_t)

                if not rows_lines:
                    continue

                # 1) 题库结构化表格
                table_qs = _try_parse_docx_question_table(rows_lines, use_style_clues=use_style_clues)
                if table_qs:
                    segments.append(('table_questions', table_qs))
                    # 同时给纯文本提取保留可读文本
                    for row_t in rows_text:
                        joined = ' | '.join(c for c in row_t if c)
                        if joined:
                            all_lines.append(_DocxLine(text=joined))
                    continue

                # 2) 文末答案网格表
                if _is_answer_key_table(rows_text):
                    _append_lines(_format_answer_key_table_lines(rows_text))
                    continue

                # 3) 普通排版表格：按单元格顺序展平段落（保留样式）
                for row_l in rows_lines:
                    for cell_lines in row_l:
                        _append_lines(cell_lines)

    _walk_container(body)
    return segments, all_lines


def _extract_docx_text_from_bytes(data: bytes) -> str:
    _, all_lines = _extract_docx_structure_from_bytes(data, use_style_clues=False)
    return '\n'.join(dl.text for dl in all_lines)


def _extract_docx_text(filepath: str) -> str:
    with open(filepath, 'rb') as f:
        return _extract_docx_text_from_bytes(f.read())


# --- Markdown / PDF / DOC / JSON 提取器 ------------------------------------

def _preprocess_markdown(md_text: str) -> str:
    """将 Markdown 题库清洗为标准题库文本，同时完整保留 fenced code blocks 与填空下划线。"""
    text = str(md_text or '').replace('\r\n', '\n').replace('\r', '\n')
    raw_lines = text.split('\n')

    out_lines: List[str] = []
    in_code_fence = False
    table_buffer: List[str] = []

    def _flush_table() -> None:
        nonlocal table_buffer
        if not table_buffer:
            return
        parsed_rows = _parse_markdown_table_rows(table_buffer)
        if parsed_rows:
            # 将 Markdown 表格转为标准文本或题块
            converted = _convert_markdown_table_to_text(parsed_rows)
            out_lines.extend(converted)
        else:
            out_lines.extend(table_buffer)
        table_buffer = []

    for line in raw_lines:
        stripped = line.strip()
        if stripped.startswith('```') or stripped.startswith('~~~'):
            _flush_table()
            in_code_fence = not in_code_fence
            continue

        if in_code_fence:
            # 代码块内部逐字保留（不去除缩进与符号）
            out_lines.append(line.rstrip())
            continue

        # 检测 Markdown 管道表格行
        if stripped.startswith('|') and stripped.endswith('|') and stripped.count('|') >= 2:
            table_buffer.append(stripped)
            continue
        _flush_table()

        # 去掉水平分隔线（仅 --- 或 ***，避免误删填空下划线 ____）
        if re.fullmatch(r'[-*]{3,}', stripped):
            out_lines.append('')
            continue

        # 去掉引用前缀 "> "
        cleaned = re.sub(r'^\s*(?:>\s*)+', '', line)

        # 处理标题行：# 标题 -> 若为分区标题、答案区标题或带编号题干则保留去掉 # 后的文本；
        # 否则保留纯文本（顶层文档标题通常不会匹配题号而被自然略过）
        m_h = re.match(r'^\s*#{1,6}\s+(.*?)\s*#*\s*$', cleaned)
        if m_h:
            cleaned = m_h.group(1).strip()

        # 去掉列表项符号（仅针对 "- A. xxx" / "- 答案：A" / "- 解析：..." / "- 1. xxx"）
        cleaned = re.sub(
            r'^\s*[-*+]\s+(?=(?:[A-ZＡ-Ｚ][.、．,，\)）:：]|\d{1,4}[.、．\)]|\*\*?(?:正确|参考|标准)?答案|\*\*?解析|(?:正确|参考|标准)?答案|解析|详解))',
            '',
            cleaned,
        )

        # 轻度解包加粗 **...** 与行内代码 `...`（不破坏填空下划线 ____）
        cleaned = re.sub(r'\*\*([^*\n]+)\*\*', r'\1', cleaned)
        cleaned = re.sub(r'`([^`\n]+)`', r'\1', cleaned)
        # 清理常见 "**答案**：A" 解包后的多余空格
        cleaned = re.sub(r'^\s*(正确答案|参考答案|标准答案|答案|解析|答案解析|详解)\s*[：:]\s*', r'\1：', cleaned)

        out_lines.append(cleaned.rstrip())

    _flush_table()
    return '\n'.join(out_lines)


def _parse_markdown_table_rows(table_lines: List[str]) -> List[List[str]]:
    rows: List[List[str]] = []
    for ln in table_lines:
        cells = [c.strip() for c in ln.strip().strip('|').split('|')]
        # 跳过分隔行 |---|---|
        if all(re.fullmatch(r':?-{2,}:?', c) or not c for c in cells):
            continue
        rows.append(cells)
    return rows


def _convert_markdown_table_to_text(rows: List[List[str]]) -> List[str]:
    if len(rows) < 2:
        return [' | '.join(r) for r in rows]
    if _is_answer_key_table(rows):
        return [dl.text for dl in _format_answer_key_table_lines(rows)]

    # 检测结构化题库 Markdown 表格
    col_map: Dict[str, int] = {}
    opt_cols: Dict[str, int] = {}
    for ci, htext in enumerate(rows[0]):
        role = _match_table_column_role(htext)
        if not role:
            continue
        if role.startswith('opt_'):
            opt_cols[role[4:]] = ci
        elif role not in col_map:
            col_map[role] = ci

    if 'text' not in col_map or ('answer' not in col_map and 'options' not in col_map and len(opt_cols) < 2):
        return [' | '.join(r) for r in rows]

    out: List[str] = []
    for idx, row in enumerate(rows[1:], 1):
        def _get(ci: Optional[int]) -> str:
            if ci is None or ci >= len(row):
                return ''
            return row[ci].replace('<br>', '\n').replace('<br/>', '\n').strip()

        stem = _get(col_map.get('text'))
        if not stem:
            continue
        no_s = _get(col_map.get('source_no'))
        no_prefix = f'{no_s}. ' if re.fullmatch(r'\d{1,5}', no_s) else f'{idx}. '
        qtype = _normalize_question_type(_get(col_map.get('type')))
        tag = f'【{TYPE_LABELS_ZH[qtype]}】' if qtype else ''
        out.append(f'{no_prefix}{tag}{stem}')
        if opt_cols:
            for letter, ci in sorted(opt_cols.items()):
                val = _get(ci)
                if val:
                    val = re.sub(rf'^{letter}[.、．,，\)）:：]\s*', '', val).strip()
                    out.append(f'{letter}. {val}')
        elif 'options' in col_map:
            opt_val = _get(col_map['options'])
            if opt_val:
                out.append(opt_val)
        ans = _get(col_map.get('answer'))
        if ans:
            out.append(f'答案：{ans}')
        expl = _get(col_map.get('explanation'))
        if expl:
            out.append(f'解析：{expl}')
        out.append('')
    return out


def _extract_pdf_text_from_bytes(data: bytes, source_name: str = '') -> str:
    """惰性导入 pypdf 提取 PDF 纯文本。"""
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            '解析 PDF 文件需要安装 pypdf 库（pip install pypdf），'
            '或先将 PDF 转为 .docx / .txt 后再导入。'
        ) from exc

    try:
        reader = PdfReader(io.BytesIO(data))
    except Exception as exc:
        raise RuntimeError(f'无法读取 PDF 文件（{source_name or "PDF"}）：{exc}') from exc

    pages_text: List[str] = []
    for page in reader.pages:
        try:
            txt = page.extract_text() or ''
        except Exception:
            txt = ''
        if txt.strip():
            # 过滤纯页码行
            cleaned_lines = [
                ln.rstrip() for ln in txt.replace('\r\n', '\n').replace('\r', '\n').split('\n')
                if not PAGE_NOISE_RE.match(ln.strip())
            ]
            pages_text.append('\n'.join(cleaned_lines))

    combined = '\n'.join(pages_text).strip()
    if len(re.sub(r'\s+', '', combined)) < 5:
        raise RuntimeError(
            '未能从该 PDF 中提取到有效文字，可能是扫描版/纯图片 PDF。'
            '请先使用 OCR 工具转为可复制文本或 .docx 后再导入。'
        )
    return combined


def _extract_doc_via_windows_com(filepath: str) -> Tuple[Optional[bytes], Optional[str]]:
    """Windows 下尝试调用 Word COM 将 .doc 转为内存 .docx 字节或纯文本。"""
    if sys.platform != 'win32':
        raise RuntimeError(
            '当前系统不支持直接解析旧版 .doc 文件（仅 Windows + Microsoft Word 支持）。'
            '请在 Word / WPS 中将文件「另存为 .docx」后再导入。'
        )
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            '解析旧版 .doc 文件需要安装 pywin32 及 Microsoft Word。'
            '建议在 Word / WPS 中将文件「另存为 .docx」后再导入。'
        ) from exc

    tmp_dir = tempfile.mkdtemp(prefix='srh_doc_')
    temp_docx = os.path.join(tmp_dir, 'converted.docx')
    temp_txt = os.path.join(tmp_dir, 'converted.txt')
    word = None
    doc = None
    try:
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(filepath), ReadOnly=True)
        try:
            # 16 = wdFormatXMLDocument (.docx) — 保留表格与样式线索！
            doc.SaveAs2(os.path.abspath(temp_docx), FileFormat=16)
            doc.Close(False)
            doc = None
            with open(temp_docx, 'rb') as f:
                return f.read(), None
        except Exception:
            # 回退到 7 = wdFormatUnicodeText
            doc.SaveAs(os.path.abspath(temp_txt), FileFormat=7)
            doc.Close(False)
            doc = None
            return None, _read_text_file(temp_txt)
    except Exception as exc:
        raise RuntimeError(
            f'调用 Microsoft Word 转换 .doc 失败（{exc}）。'
            '请在 Word / WPS 中将文件「另存为 .docx」后再导入。'
        ) from exc
    finally:
        for obj, method in ((doc, 'Close'), (word, 'Quit')):
            if obj is not None:
                try:
                    if method == 'Close':
                        obj.Close(False)
                    else:
                        obj.Quit()
                except Exception:
                    pass
        for path in (temp_docx, temp_txt):
            if os.path.exists(path):
                try:
                    os.remove(path)
                except Exception:
                    pass
        try:
            os.rmdir(tmp_dir)
        except Exception:
            pass


def extract_text_from_bytes(data: bytes, filename: str) -> str:
    """按文件名扩展名从内存字节提取纯文本（供 parser 与 llm_parser 复用）。"""
    ext = os.path.splitext(filename or '')[1].lower()
    if ext == '.txt':
        return _decode_text_bytes(data, filename)
    if ext == '.md':
        return _preprocess_markdown(_decode_text_bytes(data, filename))
    if ext == '.docx':
        return _extract_docx_text_from_bytes(data)
    if ext == '.pdf':
        return _extract_pdf_text_from_bytes(data, filename)
    if ext == '.json':
        return _decode_text_bytes(data, filename)
    if ext == '.doc':
        if sys.platform != 'win32':
            raise RuntimeError(
                '当前环境无法直接解析旧版 .doc 文件。请在 Word / WPS 中将文件「另存为 .docx」后再导入。'
            )
        fd, tmp_doc = tempfile.mkstemp(suffix='.doc')
        try:
            with os.fdopen(fd, 'wb') as f:
                f.write(data)
            docx_bytes, plain_txt = _extract_doc_via_windows_com(tmp_doc)
            if docx_bytes is not None:
                return _extract_docx_text_from_bytes(docx_bytes)
            return plain_txt or ''
        finally:
            if os.path.exists(tmp_doc):
                try:
                    os.remove(tmp_doc)
                except Exception:
                    pass
    raise ValueError(f'暂不支持的文件类型：{ext or "(无扩展名)"}（支持 {", ".join(SUPPORTED_EXTENSIONS)}）')


def extract_text_by_filetype(filepath: str) -> str:
    """按扩展名读取题库文本（支持 .txt / .docx / .doc / .md / .pdf / .json）。"""
    ext = os.path.splitext(filepath)[1].lower()
    if ext == '.doc':
        docx_bytes, plain_txt = _extract_doc_via_windows_com(filepath)
        if docx_bytes is not None:
            return _extract_docx_text_from_bytes(docx_bytes)
        return plain_txt or ''
    with open(filepath, 'rb') as f:
        return extract_text_from_bytes(f.read(), filepath)


# --- JSON 题库规范化与解析 -------------------------------------------------

def _normalize_question_type(raw_type: Any) -> Optional[str]:
    if raw_type is None:
        return None
    key = str(raw_type).strip().lower()
    if not key:
        return None
    return TYPE_ALIAS_MAP.get(key) or TYPE_ALIAS_MAP.get(str(raw_type).strip())


def normalize_question_dict(raw: Dict[str, Any], idx: int = 1) -> Optional[Dict[str, Any]]:
    """将任意外部/JSON/LLM 题目字典清洗并规范化为标准 Schema。"""
    if not isinstance(raw, dict):
        return None

    text = str(raw.get('text') or raw.get('question') or raw.get('stem') or '').strip()
    if not text:
        return None

    # 解析 source_no
    source_no: Optional[int] = None
    raw_src = raw.get('source_no')
    if isinstance(raw_src, int) and not isinstance(raw_src, bool):
        source_no = raw_src
    elif isinstance(raw_src, str) and re.fullmatch(r'\s*\d+\s*', raw_src):
        source_no = int(raw_src.strip())

    # 解析 options（兼容 dict {"A": "..."} 和 list ["A. ...", "B. ..."]）
    options: Dict[str, str] = {}
    raw_opts = raw.get('options')
    if isinstance(raw_opts, dict):
        for k, v in raw_opts.items():
            letter = _normalize_answer_text(k)
            if len(letter) == 1 and 'A' <= letter <= 'Z':
                val = _clean_option_text(v)
                if val:
                    options[letter] = val
    elif isinstance(raw_opts, list):
        for i, item in enumerate(raw_opts):
            s = str(item or '').strip()
            if not s:
                continue
            m = OPTION_PREFIX_RE.match(s)
            if m:
                letter = m.group(1).translate(FULLWIDTH_UPPER_TRANS)
                val = _clean_option_text(s[m.end():])
            elif i < 26:
                letter = chr(ord('A') + i)
                val = _clean_option_text(s)
            else:
                continue
            if val:
                options[letter] = val
    options = dict(sorted(options.items()))

    # 题型推断
    explicit_type = _normalize_question_type(raw.get('type')) or _extract_explicit_type_tag(text)
    raw_answer = raw.get('answer')
    if raw_answer is None:
        raw_answer = raw.get('correct_answer', '')

    explanation = str(raw.get('explanation') or raw.get('analysis') or '').strip()

    # 若显式为判断题但无选项，自动补齐 A=正确, B=错误
    if explicit_type == 'judge' and not options:
        options = {'A': '正确', 'B': '错误'}

    if options:
        if isinstance(raw_answer, list):
            ans_letters = _extract_choice_answer(' '.join(str(x) for x in raw_answer), options)
        else:
            ans_letters = _extract_choice_answer(str(raw_answer or ''), options)
        if explicit_type in ('single', 'multi', 'judge'):
            q_type = explicit_type
            if q_type == 'single' and len(ans_letters) > 1:
                q_type = 'multi'
        elif _is_judge_options(options):
            q_type = 'judge'
        elif len(ans_letters) > 1:
            q_type = 'multi'
        else:
            q_type = 'single'
        answer_value: Any = sorted(set(ans_letters))
    else:
        if isinstance(raw_answer, list):
            answer_str = '；'.join(str(x).strip() for x in raw_answer if str(x).strip())
        else:
            answer_str = str(raw_answer or '').strip()
        if answer_str in ('本题暂未提供答案', '暂无答案', '无答案', '略'):
            answer_str = ''
        if explicit_type in ('blank', 'short'):
            q_type = explicit_type
        else:
            q_type = 'blank' if _is_blank_question(text) else 'short'
        answer_value = answer_str

    return {
        'id': idx,
        'source_no': source_no,
        'type': q_type,
        'text': text,
        'options': options,
        'answer': answer_value,
        'explanation': explanation,
    }


def _parse_json_bytes(data: bytes, source_name: str = '') -> List[Dict[str, Any]]:
    raw_text = _decode_text_bytes(data, source_name)
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise ValueError(f'JSON 解析失败：{exc}') from exc

    if isinstance(payload, list):
        raw_items = payload
    elif isinstance(payload, dict) and isinstance(payload.get('questions'), list):
        raw_items = payload['questions']
    elif isinstance(payload, dict) and isinstance(payload.get('data'), dict) and isinstance(payload['data'].get('questions'), list):
        raw_items = payload['data']['questions']
    else:
        raise ValueError('JSON 格式无效：需要包含题目列表 [...] 或 {"questions": [...]}')

    questions: List[Dict[str, Any]] = []
    for item in raw_items:
        q = normalize_question_dict(item, idx=len(questions) + 1)
        if q is not None:
            questions.append(q)
    return questions


# --- 文末答案区检测与回填（修复 Bug #1 & #10）-----------------------------

_ANSWER_PAIR_RE = re.compile(r'(\d{1,4})\s*[.、．:：]\s*([A-HＡ-Ｈ]{1,8}|正确|错误|对|错|√|×)')
_BARE_NUMBER_RE = re.compile(r'^(\d{1,4})$')
_SEC_KEYWORDS = {'single': '单选', 'multi': '多选', 'judge': '判断', 'blank': '填空', 'short': '简答'}


def _extract_answer_keys_from_lines(lines: Sequence[str]) -> Dict[str, Dict[int, str]]:
    """从已知答案区行列表中抽取 {section: {qno: answer_token}}。"""
    result: Dict[str, Dict[int, str]] = {k: {} for k in ('single', 'multi', 'judge', 'blank', 'short', 'generic')}
    section: Optional[str] = None
    answer_lines: List[Tuple[str, Optional[str]]] = []

    for raw in lines:
        line = raw.strip()
        if not line or PAGE_NOISE_RE.match(line):
            continue
        switched = False
        for sk, kw in _SEC_KEYWORDS.items():
            if kw in line and '答案' in line and len(line) <= 24:
                section = sk
                switched = True
                break
        if switched:
            continue
        sec_heading = _detect_section_heading(line)
        if sec_heading:
            section = sec_heading
            continue
        if ANSWER_SECTION_HEADER_RE.match(line):
            continue
        answer_lines.append((line, section))

    # 1) 同行配对（如 1.B  2.C 或 12:正确）
    for line, sec in answer_lines:
        for m in _ANSWER_PAIR_RE.finditer(line):
            qno = int(m.group(1))
            ans = _normalize_answer_text(m.group(2))
            if sec in result:
                result[sec][qno] = ans
            result['generic'].setdefault(qno, ans)

    # 2) 表格/交替行布局（连续题号行 + 连续答案行按位置配对，修复 pending_nos 为空时的 off-by-zero Bug）
    if not result['generic']:
        pending_nos: List[int] = []
        pending_secs: List[Optional[str]] = []
        collected_answers: List[str] = []
        for line, sec in answer_lines:
            m = _BARE_NUMBER_RE.match(line)
            if m:
                pending_nos.append(int(m.group(1)))
                pending_secs.append(sec)
                continue
            if _looks_like_answer_token(line):
                if not pending_nos:
                    # 尚无待配对题号时忽略游离答案 token（修复 Bug #10）
                    continue
                collected_answers.append(_normalize_answer_text(line))
                if pending_nos and len(collected_answers) >= len(pending_nos):
                    for i, qno in enumerate(pending_nos):
                        tok = collected_answers[i] if i < len(collected_answers) else ''
                        if not tok:
                            continue
                        s = pending_secs[i]
                        if s in result:
                            result[s][qno] = tok
                        result['generic'].setdefault(qno, tok)
                    pending_nos, pending_secs, collected_answers = [], [], []
                continue
        if pending_nos and collected_answers:
            for i, qno in enumerate(pending_nos):
                tok = collected_answers[i] if i < len(collected_answers) else ''
                if not tok:
                    continue
                s = pending_secs[i]
                if s in result:
                    result[s][qno] = tok
                result['generic'].setdefault(qno, tok)

    return result


def _is_line_answer_key_like(line: str) -> bool:
    s = line.strip()
    if not s or PAGE_NOISE_RE.match(s) or END_OF_EXAM_RE.match(s):
        return True
    if ANSWER_SECTION_HEADER_RE.match(s) or _detect_section_heading(s):
        return True
    if _BARE_NUMBER_RE.match(s) or _looks_like_answer_token(s):
        return True
    # 一行内主要是题号-答案对（如 "1.A 2.B 3.C"）
    matches = list(_ANSWER_PAIR_RE.finditer(s))
    if matches:
        covered = sum(m.end() - m.start() for m in matches)
        non_ws = len(re.sub(r'\s+', '', s))
        if non_ws > 0 and covered / non_ws >= 0.65:
            return True
    return False


def _find_trailing_answer_section_start(all_lines: Sequence[str]) -> Optional[int]:
    """精准定位文末集中答案区起始行索引，防止单题多行 '答案：\\n...' 截断全文（修复 Bug #1）。"""
    for i, raw in enumerate(all_lines):
        if i < 2:
            continue
        if not ANSWER_SECTION_HEADER_RE.match(raw.strip()):
            continue
        tail = [ln.strip() for ln in all_lines[i + 1:] if ln.strip()]
        if not tail:
            continue
        # 若后续仍有选项结构（A. ... B. ...），绝不是文末答案区
        if _has_option_structure(tail):
            continue
        # 若后续仍存在其他题目的独立/行内答案标签（排除分区答案小标题如“多选题答案”），绝不是文末答案区
        has_later_q_answer = False
        for tln in tail:
            if ANSWER_LABEL_RE.match(tln) and not ANSWER_SECTION_HEADER_RE.match(tln):
                has_later_q_answer = True
                break
        if has_later_q_answer:
            continue

        extracted = _extract_answer_keys_from_lines(tail)
        key_count = len(extracted['generic'])
        if key_count == 0:
            continue

        key_like_count = sum(1 for tln in tail if _is_line_answer_key_like(tln))
        ratio = key_like_count / max(len(tail), 1)
        if (key_count >= 2 and ratio >= 0.6) or (key_count == 1 and ratio >= 0.95):
            return i
    return None


def _extract_answer_keys_from_text(text: str) -> Dict[str, Dict[int, str]]:
    """从文末集中答案区抽取题号->答案映射（保持旧签名兼容）。"""
    all_lines = str(text or '').split('\n')
    idx = _find_trailing_answer_section_start(all_lines)
    if idx is None:
        return {k: {} for k in ('single', 'multi', 'judge', 'blank', 'short', 'generic')}
    return _extract_answer_keys_from_lines(all_lines[idx + 1:])


def _fill_answers_from_answer_keys(questions: List[Dict[str, Any]], answer_keys: Dict[str, Dict[int, str]]) -> None:
    """把文末集中答案区映射回缺失答案的客观题。"""
    if not answer_keys or not answer_keys.get('generic'):
        return
    section_index = {'single': 0, 'multi': 0, 'judge': 0}
    for q in questions:
        options = q.get('options') or {}
        if not options or q.get('answer'):
            continue
        hint = q.get('_section_hint') or q.get('section_hint')
        ans_token = ''
        if hint in section_index:
            section_index[hint] += 1
            ans_token = answer_keys.get(hint, {}).get(section_index[hint], '')
        if not ans_token:
            src_no = q.get('source_no')
            if src_no is not None:
                ans_token = answer_keys.get('generic', {}).get(src_no, '')
        if not ans_token:
            continue
        letters = _extract_choice_answer(ans_token, options)
        if letters:
            q['answer'] = sorted(set(letters))
            explicit_type = q.get('_explicit_type')
            if explicit_type in ('single', 'multi', 'judge'):
                q['type'] = explicit_type
            elif hint == 'multi' or len(q['answer']) > 1:
                q['type'] = 'multi'
            elif hint == 'judge' or _is_judge_options(options):
                q['type'] = 'judge'
            elif hint == 'single':
                q['type'] = 'single'


# --- 选项拆分与题干清理（修复 Bug #4 & #6）---------------------------------

def _split_inline_options_in_line(line: str, *, start_letter: str = 'A') -> List[Tuple[str, str]]:
    """在单行内按字母顺序（start_letter -> next -> ...）安全拆分粘连选项。

    例如：
      - "A. 2    B. 3    C. 4    D. 5" -> [('A', '2'), ('B', '3'), ('C', '4'), ('D', '5')]
      - "A.正确B.错误" -> [('A', '正确'), ('B', '错误')]
      - "关于A.史密斯的观点" -> []（因为没有紧随其后的 B.！）
    """
    s = (line or '').strip()
    if not s:
        return []

    # 查找所有可能的选项标记，限制前导字符（避免拆分英文词尾如 fooA. 或小数）
    marker_re = re.compile(
        r'(?:(?<=^)|(?<=[\s\u4e00-\u9fff，,。；;：:？?！!\)）】\]\"\'”’]))'
        r'([A-ZＡ-Ｚ])[.、．,，\)）:：]\s*'
    )
    all_matches = []
    for m in marker_re.finditer(s):
        letter = m.group(1).translate(FULLWIDTH_UPPER_TRANS)
        all_matches.append((letter, m.start(), m.end()))

    if not all_matches:
        return []

    # 寻找从 start_letter 开始的最长连续递增序列（如 A -> B -> C -> D）
    # 若存在多个 start_letter（例如 "1. 关于A.史密斯... A. 对 B. 错"），
    # 选择紧邻 B. 之前的那个 start_letter！
    best_chain: List[Tuple[str, int, int]] = []
    next_letter = chr(ord(start_letter) + 1)
    for idx, (letter, start, end) in enumerate(all_matches):
        if letter != start_letter:
            continue
        chain = [(letter, start, end)]
        expected = next_letter
        for cand_letter, c_start, c_end in all_matches[idx + 1:]:
            if cand_letter == expected:
                chain.append((cand_letter, c_start, c_end))
                expected = chr(ord(expected) + 1)
            elif cand_letter == start_letter and len(chain) == 1:
                # 遇到更靠后的另一个 start_letter（如真正选项前的 "A.史密斯"），让外层循环处理它
                break
        if len(chain) > len(best_chain) or (len(chain) == len(best_chain) and len(chain) >= 2 and chain[0][1] > best_chain[0][1]):
            best_chain = chain

    if not best_chain:
        return []

    out: List[Tuple[str, str]] = []
    for i, (letter, _, end) in enumerate(best_chain):
        next_start = best_chain[i + 1][1] if i + 1 < len(best_chain) else len(s)
        val = _clean_option_value(s[end:next_start])
        out.append((letter, val))
    return out


def _clean_option_value(raw: str) -> str:
    val = _clean_option_text(raw)
    # 清理中文句末标点，但保留代码分号/括号与小数
    val = val.rstrip('。，,')
    if val.endswith('.') and len(val) >= 2 and re.search(r'[\u4e00-\u9fff]$', val[:-1]):
        val = val[:-1].rstrip()
    return val.strip()


def _extract_options_from_lines(content_lines: Sequence[str]) -> Tuple[List[str], Dict[str, str]]:
    """将内容行拆分为 (stem_lines, options_dict)，彻底杜绝题干内 'A.史密斯' 误拆（修复 Bug #4）。"""
    lines = [ln for ln in content_lines if ln.strip()]
    if not lines:
        return [], {}

    # 策略 1：行首选项模式（最常见，选项从某一行首的 A. 开始）
    opt_start_idx: Optional[int] = None
    for i, ln in enumerate(lines):
        m = OPTION_PREFIX_RE.match(ln.strip())
        if m and m.group(1).translate(FULLWIDTH_UPPER_TRANS) == 'A':
            # 验证后续能形成至少 A + B（分行或同行内）
            tail = lines[i:]
            has_b_line = any(
                (mm := OPTION_PREFIX_RE.match(tl.strip())) and mm.group(1).translate(FULLWIDTH_UPPER_TRANS) == 'B'
                for tl in tail[1:]
            )
            inline_opts = _split_inline_options_in_line(ln.strip(), start_letter='A')
            if has_b_line or (len(inline_opts) >= 2 and inline_opts[1][0] == 'B'):
                opt_start_idx = i
                break

    if opt_start_idx is not None:
        stem_lines = list(lines[:opt_start_idx])
        opt_lines = list(lines[opt_start_idx:])
        options: Dict[str, str] = {}
        expected = 'A'
        last_letter: Optional[str] = None

        # 预先判断哪些字母有自己的独立行首，避免在同一行内错误提前拆分
        line_start_letters = set()
        for ol in opt_lines:
            mm = OPTION_PREFIX_RE.match(ol.strip())
            if mm:
                line_start_letters.add(mm.group(1).translate(FULLWIDTH_UPPER_TRANS))

        for ol in opt_lines:
            s = ol.strip()
            if END_OF_EXAM_RE.match(s) or PAGE_NOISE_RE.match(s):
                break
            mm = OPTION_PREFIX_RE.match(s)
            if mm:
                lead_letter = mm.group(1).translate(FULLWIDTH_UPPER_TRANS)
                if lead_letter == expected or (lead_letter not in options and ord(lead_letter) >= ord('A')):
                    # 检查该行是否把下一个没有独立行首的字母粘连在同一行（如 A. 2   B. 3   C. 4   D. 5）
                    next_expected = chr(ord(lead_letter) + 1)
                    if next_expected not in line_start_letters:
                        inline = _split_inline_options_in_line(s, start_letter=lead_letter)
                        if len(inline) >= 2:
                            for ltr, val in inline:
                                options[ltr] = val
                                last_letter = ltr
                            expected = chr(ord(inline[-1][0]) + 1)
                            continue
                    options[lead_letter] = _clean_option_value(s[mm.end():])
                    last_letter = lead_letter
                    expected = chr(ord(lead_letter) + 1)
                    continue
            # 选项跨行续行
            if last_letter is not None:
                # 续行中可能也出现粘连的下一个选项（罕见）
                inline_cont = _split_inline_options_in_line(s, start_letter=expected)
                if inline_cont and inline_cont[0][0] == expected:
                    for ltr, val in inline_cont:
                        options[ltr] = val
                        last_letter = ltr
                    expected = chr(ord(inline_cont[-1][0]) + 1)
                else:
                    options[last_letter] = _clean_option_value(options[last_letter] + ' ' + s)

        if len(options) >= 2:
            return stem_lines, dict(sorted(options.items()))

    # 策略 2：题干末尾同行内粘连选项（如 "1. 1+1等于几？ A. 1 B. 2 C. 3 D. 4"）
    for i in range(len(lines) - 1, -1, -1):
        s = lines[i].strip()
        inline = _split_inline_options_in_line(s, start_letter='A')
        if len(inline) >= 2 and inline[0][0] == 'A' and inline[1][0] == 'B':
            # 找到该 A. 在原行中的起点
            marker_re = re.compile(
                r'(?:(?<=^)|(?<=[\s\u4e00-\u9fff，,。；;：:？?！!\)）】\]\"\'”’]))'
                r'([AＡ])[.、．,，\)）:：]\s*'
            )
            a_matches = list(marker_re.finditer(s))
            b_re = re.compile(
                r'(?:(?<=^)|(?<=[\s\u4e00-\u9fff，,。；;：:？?！!\)）】\]\"\'”’]))'
                r'([BＢ])[.、．,，\)）:：]\s*'
            )
            b_match = b_re.search(s)
            cut_pos = None
            if a_matches and b_match:
                # 取紧邻 B. 之前的最后一个 A.
                for am in a_matches:
                    if am.start() < b_match.start():
                        cut_pos = am.start()
            if cut_pos is not None:
                prefix = s[:cut_pos].strip()
                stem_lines = list(lines[:i])
                if prefix:
                    stem_lines.append(prefix)
                return stem_lines, dict(sorted(inline))

    return list(lines), {}


def _clean_stem_lines(stem_lines: Sequence[str]) -> str:
    """清理题干行，同时保留代码段与分点子项的多行格式与代码缩进（修复 Bug #6）。"""
    kept: List[str] = []
    for raw in stem_lines:
        if not raw.strip():
            continue
        if PAGE_NOISE_RE.match(raw.strip()) or END_OF_EXAM_RE.match(raw.strip()):
            continue
        line = re.sub(r'[\uf0b7\u2022]+', ' ', raw.rstrip())
        kept.append(line)

    if not kept:
        return ''

    # 清理首行题号与显式题型标签
    first = kept[0].lstrip()
    first = QUESTION_START_RE.sub('', first, count=1).lstrip()
    first = _strip_explicit_type_tag(first).lstrip()
    kept[0] = first

    # 清理非代码行的单空格误缩进，保留代码行的缩进（如 '    A* a1[3];'）
    normalized_lines: List[str] = []
    for idx, ln in enumerate(kept):
        if idx == 0:
            if ln.strip():
                normalized_lines.append(ln.strip())
            continue
        if _is_code_like_line(ln):
            normalized_lines.append(ln.rstrip())
        else:
            normalized_lines.append(ln.strip())

    return '\n'.join(ln for ln in normalized_lines if ln).strip()


# --- 题块内 题干 / 答案 / 解析 拆分 ----------------------------------------

def _split_answer_and_explanation(lines: Sequence[str]) -> Tuple[str, str]:
    """把答案区域拆分为 (answer_text, explanation_text)。"""
    ans_lines: List[str] = []
    expl_lines: List[str] = []
    in_expl = False

    for raw in lines:
        s = raw.strip()
        if not s:
            continue
        m_e = EXPLANATION_LABEL_RE.match(s)
        if m_e:
            in_expl = True
            head = m_e.group(1).strip()
            if head:
                expl_lines.append(head)
            continue
        if in_expl:
            expl_lines.append(s)
        else:
            ans_lines.append(s)

    return _clean_answer_text('\n'.join(ans_lines)), '\n'.join(expl_lines).strip()


def _split_content_answer_explanation(lines: Sequence[str]) -> Tuple[Optional[List[str]], str, str]:
    """将题块拆分为 (content_lines, answer_text, explanation_text)。"""
    non_empty = [ln for ln in lines if ln.strip()]
    if not non_empty:
        return None, '', ''

    # 若只有 1 行：检查是否自带行内选项或无答案
    if len(non_empty) == 1:
        if _has_option_structure(non_empty):
            return non_empty, '', ''
        return None, '', ''

    # 1) 显式答案标签（答案：/正确答案：/参考答案：/答：）
    for i, line in enumerate(non_empty):
        m = ANSWER_LABEL_RE.match(line.strip())
        if not m:
            continue
        content = list(non_empty[:i])
        if not content:
            continue
        head = m.group(1).strip()
        rest = list(non_empty[i + 1:])
        ans_block = ([head] if head else []) + rest
        ans_text, expl_text = _split_answer_and_explanation(ans_block)
        # 检查 content 中是否在答案标签前混入了独立的解析行（极少数模板把解析写在答案前）
        return content, ans_text, expl_text

    # 2) 无显式答案标签，但存在独立解析标签（例如文末答案区提供答案、题末仅附解析）
    expl_idx = None
    for i, line in enumerate(non_empty):
        if i > 0 and EXPLANATION_LABEL_RE.match(line.strip()):
            expl_idx = i
            break
    expl_text = ''
    work_lines = list(non_empty)
    if expl_idx is not None:
        m_e = EXPLANATION_LABEL_RE.match(non_empty[expl_idx].strip())
        e_head = m_e.group(1).strip() if m_e else ''
        e_tail = [l.strip() for l in non_empty[expl_idx + 1:] if l.strip()]
        expl_text = '\n'.join(([e_head] if e_head else []) + e_tail).strip()
        work_lines = list(non_empty[:expl_idx])

    if len(work_lines) < 2:
        return (work_lines if _has_option_structure(work_lines) else None), '', expl_text

    # 3) 末行像客观题答案 token（且前面有选项结构，或前面无选项且为判断题陈述）
    last = work_lines[-1].strip()
    head_lines = work_lines[:-1]
    if head_lines and _looks_like_answer_token(last):
        return head_lines, last, expl_text

    # 4) 填空题：题干含挖空标记且无选项结构，末行为答案
    if (
        _is_blank_question('\n'.join(head_lines))
        and not _has_option_structure(head_lines)
        and not _has_option_structure([last])
    ):
        return head_lines, last, expl_text

    # 5) 首行问句、其余无选项 -> 简答/问答题
    if ('？' in work_lines[0] or '?' in work_lines[0]) and not _has_option_structure(work_lines[1:]):
        return [work_lines[0]], _clean_answer_text('\n'.join(l.strip() for l in work_lines[1:])), expl_text

    return work_lines, '', expl_text


def _finalize_question_dict(
    *,
    stem: str,
    options: Dict[str, str],
    answer_text: str,
    explanation: str,
    source_no: Optional[int],
    explicit_type: Optional[str],
    section_hint: Optional[str],
    allow_empty_subjective: bool = False,
) -> Optional[Dict[str, Any]]:
    if not stem:
        return None
    if not options and not answer_text.strip() and not allow_empty_subjective:
        return None

    # 显式判断题但没有列 A/B 选项时，自动补齐 A=正确, B=错误
    if not options and (explicit_type == 'judge' or section_hint == 'judge'):
        ans_clean = answer_text.strip()
        if ans_clean in JUDGE_WORDS or ans_clean in ('√', '×', 'T', 'F', 'True', 'False') or explicit_type == 'judge':
            options = {'A': '正确', 'B': '错误'}

    if options:
        correct = _extract_choice_answer(answer_text, options)
        # 尊重显式题型标签（修复 Bug #8：如【多选题】哪怕只有1个或0个答案仍保持 multi）
        if explicit_type in ('single', 'multi', 'judge'):
            q_type = explicit_type
            if q_type == 'single' and len(correct) > 1:
                q_type = 'multi'
        elif section_hint == 'judge' or _is_judge_options(options):
            q_type = 'judge'
        elif section_hint == 'multi' or len(correct) > 1:
            q_type = 'multi'
        else:
            q_type = 'single'
        answer_value: Any = sorted(set(correct))
    else:
        if explicit_type in ('blank', 'short'):
            q_type = explicit_type
        elif section_hint in ('blank', 'short'):
            q_type = section_hint
        else:
            q_type = 'blank' if _is_blank_question(stem) else 'short'
        answer_value = answer_text.strip()

    q: Dict[str, Any] = {
        'id': 0,
        'source_no': source_no,
        'type': q_type,
        'text': stem,
        'options': dict(sorted(options.items())),
        'answer': answer_value,
        'explanation': (explanation or '').strip(),
    }
    if section_hint:
        q['_section_hint'] = section_hint
    if explicit_type:
        q['_explicit_type'] = explicit_type
    return q


def parse_single_block(block: str, *, section_hint: Optional[str] = None) -> Optional[Dict[str, Any]]:
    """解析单个题块，兼容客观题、主观题与解析字段。"""
    q = _parse_single_block_internal(block, section_hint=section_hint)
    if q is None:
        return None
    q.pop('_section_hint', None)
    q.pop('_explicit_type', None)
    return q


def _parse_single_block_internal(block: str, *, section_hint: Optional[str] = None) -> Optional[Dict[str, Any]]:
    raw_lines = [ln.rstrip() for ln in str(block or '').split('\n') if ln.strip()]
    if not raw_lines:
        return None

    source_no = _extract_question_no(raw_lines[0])
    explicit_type = _extract_explicit_type_tag(raw_lines[0])

    content_lines, answer_text, expl_text = _split_content_answer_explanation(raw_lines)
    if not content_lines:
        return None

    if answer_text and _has_option_structure(answer_text.split('\n')) and not _has_option_structure(content_lines):
        content_lines = list(content_lines) + answer_text.split('\n')
        answer_text = ''

    stem_lines, options = _extract_options_from_lines(content_lines)
    stem = _clean_stem_lines(stem_lines)
    if not explicit_type:
        explicit_type = _extract_explicit_type_tag(stem)

    has_answer_label = any(ANSWER_LABEL_RE.match(l.strip()) for l in raw_lines)
    return _finalize_question_dict(
        stem=stem,
        options=options,
        answer_text=answer_text,
        explanation=expl_text,
        source_no=source_no,
        explicit_type=explicit_type,
        section_hint=section_hint,
        allow_empty_subjective=has_answer_label,
    )


# --- 嵌套编号子项合并（修复 Bug #3：题干内 1..4 项与答案内 1..4 项）--------

@dataclass
class _RawSegment:
    qno: Optional[int]
    lines: List[str]
    section_hint: Optional[str]
    after_section_heading: bool = False
    docx_lines: List[_DocxLine] = field(default_factory=list)

    def has_options(self) -> bool:
        return _has_option_structure(self.lines)

    def has_answer_label(self) -> bool:
        return any(ANSWER_LABEL_RE.match(ln.strip()) for ln in self.lines)


def _merge_nested_segments(segments: List[_RawSegment]) -> List[_RawSegment]:
    """合并两类被误拆的嵌套编号子项：
    1) 客观题题干中的陈述子项（如 15期中选择 #18/#19 的 1. ... 2. ... 3. ... 4. ... A. ...）
    2) 主观题答案中的分点子项（如 83. 题目\\n正确答案：\\n1. ...\\n2. ...\\n84. 下一题）
    """
    if len(segments) < 2:
        return segments

    merged: List[_RawSegment] = []
    i = 0
    n = len(segments)

    while i < n:
        seg = segments[i]

        # 场景 A：题干无选项、无答案标签，紧随其后是连续的 1, 2, ..., k 子项（无分区切换），
        # 且前 k-1 个子项均无选项/无答案标签，第 k 个子项带选项（或子项之后题号恢复为 seg.qno + 1）。
        if (
            seg.qno is not None
            and not seg.has_options()
            and not seg.has_answer_label()
            and i + 1 < n
            and segments[i + 1].qno == 1
            and not segments[i + 1].after_section_heading
        ):
            j = i + 1
            expected = 1
            sub_end: Optional[int] = None
            while j < n and segments[j].qno == expected and not segments[j].after_section_heading:
                cand = segments[j]
                if cand.has_answer_label() and not cand.has_options():
                    break
                if cand.has_options():
                    # 找到携带选项的最后一个子项（如 4. ... \n A. ... B. ...）
                    sub_end = j
                    break
                j += 1
                expected += 1

            # 即使末尾子项不含选项（罕见：如主观题题干列 1..3 再接下一题），若后续题号精确续接 seg.qno + 1 且没有答案标签
            if sub_end is None and j > i + 1 and j < n and segments[j].qno == seg.qno + 1:
                if all(len(segments[k].lines) == 1 for k in range(i + 1, j)):
                    sub_end = j - 1

            if sub_end is not None and sub_end >= i + 1:
                combined_lines = list(seg.lines)
                combined_docx = list(seg.docx_lines)
                for k in range(i + 1, sub_end + 1):
                    combined_lines.extend(segments[k].lines)
                    combined_docx.extend(segments[k].docx_lines)
                merged.append(
                    _RawSegment(
                        qno=seg.qno,
                        lines=combined_lines,
                        section_hint=seg.section_hint,
                        after_section_heading=seg.after_section_heading,
                        docx_lines=combined_docx,
                    )
                )
                i = sub_end + 1
                continue

        # 场景 B：主观题带显式答案标签（如 "83. 题目\n正确答案："），紧随其后是无选项、无答案标签、无问号的 1, 2, ..., k 答案分点
        if (
            seg.qno is not None
            and not seg.has_options()
            and seg.has_answer_label()
            and i + 1 < n
            and segments[i + 1].qno == 1
            and not segments[i + 1].after_section_heading
        ):
            j = i + 1
            expected = 1
            while j < n and segments[j].qno == expected and not segments[j].after_section_heading:
                cand = segments[j]
                first_ln = cand.lines[0] if cand.lines else ''
                if cand.has_options() or cand.has_answer_label() or ('？' in first_ln) or ('?' in first_ln):
                    break
                j += 1
                expected += 1
            # 确认至少吸纳了 1 条答案子项，且后续（若存在）题号恢复递增或 > 10 或当前题答案尚未填内容
            last_line_is_empty_ans = ANSWER_LABEL_RE.match(seg.lines[-1].strip()) is not None and not (
                ANSWER_LABEL_RE.match(seg.lines[-1].strip()).group(1).strip()  # type: ignore[union-attr]
            )
            resumes_outer = (j < n and segments[j].qno is not None and segments[j].qno > expected and segments[j].qno >= seg.qno)
            if j > i + 1 and (last_line_is_empty_ans or resumes_outer or (seg.qno > 1 and j == n)):
                combined_lines = list(seg.lines)
                combined_docx = list(seg.docx_lines)
                for k in range(i + 1, j):
                    combined_lines.extend(segments[k].lines)
                    combined_docx.extend(segments[k].docx_lines)
                merged.append(
                    _RawSegment(
                        qno=seg.qno,
                        lines=combined_lines,
                        section_hint=seg.section_hint,
                        after_section_heading=seg.after_section_heading,
                        docx_lines=combined_docx,
                    )
                )
                i = j
                continue

        merged.append(seg)
        i += 1

    return merged


def _merge_answer_sub_items(questions: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """兜底合并编号问答中被拆散的答案子项（吸收自 origin/dev 并增强边界保护）。"""
    if len(questions) < 2:
        return questions
    merged = [questions[0]]
    merging = False
    expected_sub_no = 1

    for q in questions[1:]:
        prev = merged[-1]
        q_no = q.get('source_no')
        prev_no = prev.get('source_no')
        q_text = str(q.get('text', '') or '')
        no_question_mark = '？' not in q_text and '?' not in q_text
        no_options = not q.get('options')
        prev_no_options = not prev.get('options')

        if (
            not merging
            and q_no == 1
            and no_question_mark
            and no_options
            and prev_no_options
            and prev_no is not None
            and prev_no >= 2
        ):
            merging = True
            expected_sub_no = 1

        if merging and (q_no is None or q_no != expected_sub_no or q_no > 15):
            merging = False

        if merging and no_question_mark and no_options and q_no == expected_sub_no:
            sub_answer = str(q.get('answer', '') or '')
            prev_answer = str(prev.get('answer', '') or '')
            piece = f'{q_no}. {q_text}'
            if sub_answer:
                piece += '\n' + sub_answer
            prev['answer'] = (prev_answer.rstrip() + '\n' + piece).strip() if prev_answer else piece.strip()
            expected_sub_no += 1
        else:
            merging = False
            merged.append(q)

    for idx, q in enumerate(merged, 1):
        q['id'] = idx
    return merged


# --- 编号问答解析与填空自动挖空（修复 Bug #5）-------------------------------

def _parse_numbered_qa_blocks(text: str) -> List[Dict[str, Any]]:
    """解析“每题一行问题 + 后续多行答案”的编号简答/填空格式（如 习概背诵资料）。"""
    text = _strip_no_answer_appendix(text)
    text = _strip_exam_end_footer(text)
    lines = [l.rstrip() for l in text.split('\n') if l.strip()]
    if not lines:
        return []

    raw_segments: List[_RawSegment] = []
    current_lines: List[str] = []
    current_qno: Optional[int] = None
    current_section: Optional[str] = None
    pending_after_section = False

    for line in lines:
        s = line.strip()
        if PAGE_NOISE_RE.match(s):
            continue
        sec = _detect_section_heading(s)
        if sec:
            if current_lines:
                raw_segments.append(_RawSegment(current_qno, current_lines, current_section, pending_after_section))
                current_lines = []
                current_qno = None
            current_section = sec
            pending_after_section = True
            continue
        if _looks_like_question_start_line(s):
            if current_lines:
                raw_segments.append(_RawSegment(current_qno, current_lines, current_section, pending_after_section))
                pending_after_section = False
            current_qno = _extract_question_no(s)
            current_lines = [line]
        elif current_lines:
            current_lines.append(line)
    if current_lines:
        raw_segments.append(_RawSegment(current_qno, current_lines, current_section, pending_after_section))

    raw_segments = _merge_nested_segments(raw_segments)

    questions: List[Dict[str, Any]] = []
    for seg in raw_segments:
        block = seg.lines
        if len(block) < 2 or _has_option_structure(block):
            continue
        source_no = seg.qno
        explicit_type = _extract_explicit_type_tag(block[0])
        q_text = _clean_stem_lines([block[0]])
        if not explicit_type:
            explicit_type = _extract_explicit_type_tag(q_text)

        ans_body_lines = [l.strip() for l in block[1:] if l.strip()]
        if ans_body_lines:
            m_label = ANSWER_LABEL_RE.match(ans_body_lines[0])
            if m_label:
                head = m_label.group(1).strip()
                ans_body_lines = ([head] if head else []) + ans_body_lines[1:]
        ans_text, expl_text = _split_answer_and_explanation(ans_body_lines)
        if not q_text or not ans_text:
            continue

        if explicit_type in ('blank', 'short'):
            q_type = explicit_type
        elif seg.section_hint in ('blank', 'short'):
            q_type = seg.section_hint
        else:
            q_type = 'blank' if _is_blank_question(q_text) else 'short'

        questions.append({
            'id': 0,
            'source_no': source_no,
            'type': q_type,
            'text': q_text,
            'options': {},
            'answer': ans_text,
            'explanation': expl_text,
        })

    questions = _merge_answer_sub_items(questions)
    for idx, q in enumerate(questions, 1):
        q['id'] = idx
    return questions


def mask_blank_question_text(question_text: str, answer_text: str) -> str:
    """若填空题题干未挖空，则按答案片段自动替换为空位（公共函数，桌面端与 Web 端调用）。"""
    text = (question_text or '').strip()
    if not text or _has_blank_placeholder(text):
        return text
    ans = (answer_text or '').strip()
    if not ans:
        return text

    # 优先匹配“（1）答案；（2）答案”
    pairs = re.findall(r'（\s*(\d+)\s*）\s*([^；;\n]+)', ans)
    if pairs:
        out, replaced = text, False
        for idx, (_, seg) in enumerate(pairs, 1):
            seg = seg.strip()
            if seg and seg in out:
                out = out.replace(seg, f'（{idx}）______', 1)
                replaced = True
        if replaced:
            return out

    chunks = [c.strip() for c in re.split(r'[；;]+', ans) if c.strip()]
    out, replaced = text, 0
    for i, chunk in enumerate(chunks, 1):
        chunk = re.sub(r'^（\s*\d+\s*）', '', chunk).strip()
        if chunk and chunk in out:
            out = out.replace(chunk, f'（{i}）______', 1)
            replaced += 1
    return out if replaced > 0 else text


def _maybe_upgrade_inline_blanks(questions: List[Dict[str, Any]]) -> None:
    """仅当 mask_blank_question_text 真正把答案片段从题干中挖出（且保留足够题干语境）时，
    才把 short 转为 blank；彻底修复 习概背诵资料 17/54 简答题误判为填空题的 Bug #5！
    """
    for q in questions:
        if q.get('type') != 'short' or q.get('_explicit_type') == 'short':
            continue
        orig_text = str(q.get('text', '') or '')
        ans = str(q.get('answer', '') or '')
        if not orig_text or not ans:
            continue
        if re.search(r'（\s*\d+\s*）\s*[^；;\n]+', ans):
            masked = mask_blank_question_text(orig_text, ans)
            # 关键守卫：必须真正发生了替换（masked != orig_text）且保留至少一半中文字符
            if masked != orig_text:
                orig_cjk = len(re.findall(r'[\u4e00-\u9fff]', orig_text))
                masked_cjk = len(re.findall(r'[\u4e00-\u9fff]', masked))
                if orig_cjk == 0 or masked_cjk >= max(2, orig_cjk // 2):
                    q['type'] = 'blank'
                    q['text'] = masked


# --- DOCX 样式线索回填（选项样式 + 填空样式）--------------------------------

def _build_char_style_masks(docx_line: _DocxLine) -> Tuple[str, Dict[str, List[bool]]]:
    full_text = ''.join(r.text for r in docx_line.runs)
    masks: Dict[str, List[bool]] = {
        'red': [],
        'colored': [],
        'underline': [],
        'highlight': [],
        'shaded': [],
        'bold': [],
    }
    for r in docx_line.runs:
        n = len(r.text)
        if n == 0:
            continue
        masks['red'].extend([r.is_red] * n)
        masks['colored'].extend([r.is_colored] * n)
        masks['underline'].extend([r.is_underline] * n)
        masks['highlight'].extend([r.is_highlight] * n)
        masks['shaded'].extend([r.is_shaded] * n)
        masks['bold'].extend([r.is_bold] * n)
    return full_text, masks


def _collect_option_styles_from_docx_lines(
    docx_lines: Sequence[_DocxLine],
    options: Dict[str, str],
) -> Dict[str, Dict[str, bool]]:
    """从题块对应的 _DocxLine 列表中计算每个选项的样式标志。"""
    opt_flags: Dict[str, Dict[str, bool]] = {}
    if not options or not docx_lines:
        return opt_flags

    marker_re = re.compile(
        r'(?:(?<=^)|(?<=[\s\u4e00-\u9fff，,。；;：:？?！!\)）】\]\"\'”’]))'
        r'([A-ZＡ-Ｚ])[.、．,，\)）:：]\s*'
    )
    valid_keys = set(options.keys())

    for dl in docx_lines:
        full_text, masks = _build_char_style_masks(dl)
        if not full_text.strip():
            continue

        # 先检查是否为单选项行（以有效选项字母开头，且后面无其他有效选项）
        m_lead = OPTION_PREFIX_RE.match(full_text)
        matches = [
            (m.group(1).translate(FULLWIDTH_UPPER_TRANS), m.start(), m.end())
            for m in marker_re.finditer(full_text)
            if m.group(1).translate(FULLWIDTH_UPPER_TRANS) in valid_keys
        ]
        if not matches:
            continue

        # 仅保留按顺序出现的有效选项切片，避免题干中的假标记干扰
        if m_lead:
            lead_ltr = m_lead.group(1).translate(FULLWIDTH_UPPER_TRANS)
            if lead_ltr in valid_keys:
                filtered = [(lead_ltr, m_lead.start(), m_lead.end())]
                expected = chr(ord(lead_ltr) + 1)
                for ltr, st, ed in matches[1:]:
                    if ltr == expected:
                        filtered.append((ltr, st, ed))
                        expected = chr(ord(expected) + 1)
                matches = filtered
        else:
            # 同一行内的选项段：需要至少包含 A 和 B
            chain = []
            expected = 'A'
            for ltr, st, ed in matches:
                if ltr == expected:
                    chain.append((ltr, st, ed))
                    expected = chr(ord(expected) + 1)
            matches = chain if len(chain) >= 2 else []

        for idx, (ltr, st, ed) in enumerate(matches):
            seg_end = matches[idx + 1][1] if idx + 1 < len(matches) else len(full_text)
            # 检测内容区间 [ed, seg_end) 去除尾部空白，避免下一选项前的彩色空格误伤当前选项
            while seg_end > ed and full_text[seg_end - 1].isspace():
                seg_end -= 1
            # 若正文无非空白字符则退回检查整个选项前缀区间
            check_start = ed if seg_end > ed else st
            if seg_end <= check_start:
                continue

            entry = opt_flags.setdefault(
                ltr,
                {'red': False, 'colored': False, 'underline': False, 'highlight': False, 'shaded': False, 'bold': False},
            )
            for key_name in entry:
                # 仅看非空白字符的样式
                if any(
                    masks[key_name][pos]
                    for pos in range(check_start, seg_end)
                    if not full_text[pos].isspace()
                ):
                    entry[key_name] = True

    return opt_flags


def _extract_inline_paren_answer_from_stem(
    q: Dict[str, Any],
    docx_lines: Sequence[_DocxLine],
) -> Optional[List[str]]:
    """当客观题尚无答案时，检查题干括号内是否存在答案字母（如 '正确的是（ C ）'），
    尤其是被标红/加粗/下划线/高亮的括号字母，并将其挖空还原为 '（ ）'。
    """
    options = q.get('options') or {}
    if not options:
        return None
    valid_keys = set(options.keys())
    stem = str(q.get('text', '') or '')
    if not stem:
        return None

    # 匹配全角括号内的选项字母（如 （ C ） 或 （AC））
    m = re.search(r'（\s*([A-HＡ-Ｈ]{1,6})\s*）', stem)
    if m:
        raw_letters = _normalize_answer_text(m.group(1))
        if raw_letters and all(ch in valid_keys for ch in raw_letters):
            q['text'] = stem[:m.start()] + '（ ）' + stem[m.end():]
            return sorted(set(raw_letters))

    # 半角括号仅当字母带明显样式线索时才提取（避免误伤代码如 func(A)）
    for dl in docx_lines:
        full_text, masks = _build_char_style_masks(dl)
        for pm in re.finditer(r'\(\s*([A-H]{1,6})\s*\)', full_text):
            raw_letters = pm.group(1)
            if not all(ch in valid_keys for ch in raw_letters):
                continue
            ls, le = pm.start(1), pm.end(1)
            if any(
                masks[k][pos]
                for k in ('red', 'highlight', 'shaded', 'underline', 'bold')
                for pos in range(ls, le)
            ):
                if pm.group(0) in stem:
                    q['text'] = stem.replace(pm.group(0), '( )', 1)
                return sorted(set(raw_letters))
    return None


def _extract_styled_blank_from_docx_line(
    docx_line: _DocxLine,
    *,
    allow_bold: bool = False,
) -> Optional[Dict[str, Any]]:
    """从带有下划线/红字/高亮/底纹（可选加粗）强调片段的段落中提取填空题。"""
    full_text = ''.join(r.text for r in docx_line.runs).strip()
    if not full_text or len(full_text) < 8 or len(full_text) > 400:
        return None
    if _looks_like_option_line(full_text) or ANSWER_LABEL_RE.match(full_text) or EXPLANATION_LABEL_RE.match(full_text):
        return None
    if _detect_section_heading(full_text) or ANSWER_SECTION_HEADER_RE.match(full_text):
        return None

    # 收集连续强调片段（跳过自动编号前缀）
    segments: List[str] = []
    cur: List[str] = []
    for run in docx_line.runs:
        if run.has_blank_clue(allow_bold=allow_bold):
            cur.append(run.text)
        else:
            if cur:
                seg = ''.join(cur).strip(' ，,。；;：:、()（）[]【】\t')
                if seg:
                    segments.append(seg)
                cur = []
    if cur:
        seg = ''.join(cur).strip(' ，,。；;：:、()（）[]【】\t')
        if seg:
            segments.append(seg)

    cleaned: List[str] = []
    for seg in segments:
        seg_clean = re.sub(r'\s+', ' ', seg).strip()
        if not seg_clean or len(seg_clean) > 60:
            continue
        if not re.search(r'[A-Za-z0-9\u4e00-\u9fff]', seg_clean):
            continue
        cleaned.append(seg_clean)

    if not cleaned or len(cleaned) > 10:
        return None

    source_no = _extract_question_no(full_text)
    body = _clean_stem_lines([full_text])
    if not body:
        return None

    # 过滤整句标红/整句加粗标题（强调占比需在 3% ~ 70% 之间）
    styled_len = sum(len(s) for s in cleaned)
    ratio = styled_len / max(len(body), 1)
    if ratio < 0.03 or ratio > 0.70:
        return None

    masked = body
    ans_parts: List[str] = []
    replaced = 0
    for idx, seg in enumerate(cleaned, 1):
        if seg not in masked:
            continue
        placeholder = '______' if len(cleaned) == 1 else f'（{idx}）______'
        masked = masked.replace(seg, placeholder, 1)
        ans_parts.append(seg if len(cleaned) == 1 else f'（{idx}）{seg}')
        replaced += 1

    if replaced == 0:
        return None

    return {
        'id': 0,
        'source_no': source_no,
        'type': 'blank',
        'text': masked,
        'options': {},
        'answer': '；'.join(ans_parts),
        'explanation': '',
    }


def _parse_docx_styled_blanks(all_lines: Sequence[_DocxLine], *, allow_bold: bool = True) -> List[Dict[str, Any]]:
    questions: List[Dict[str, Any]] = []
    seen = set()
    for dl in all_lines:
        q = _extract_styled_blank_from_docx_line(dl, allow_bold=allow_bold)
        if q is None or q['text'] in seen:
            continue
        seen.add(q['text'])
        questions.append(q)
    for idx, q in enumerate(questions, 1):
        q['id'] = idx
    return questions


def _apply_style_clues_to_question(
    q: Dict[str, Any],
    docx_lines: Sequence[_DocxLine],
) -> None:
    """在缺少显式答案与文末答案时，利用 DOCX 样式线索推断客观题答案。"""
    if not docx_lines or not q.get('options') or q.get('answer'):
        return

    explicit_type = q.get('_explicit_type')
    opt_flags = _collect_option_styles_from_docx_lines(docx_lines, q['options'])
    inferred = _infer_answer_from_option_style_flags(
        q['options'],
        opt_flags,
        allow_all_for_multi=(explicit_type == 'multi'),
    )
    if not inferred:
        inferred = _extract_inline_paren_answer_from_stem(q, docx_lines) or []

    if inferred:
        q['answer'] = sorted(set(inferred))
        if explicit_type in ('single', 'multi', 'judge'):
            q['type'] = explicit_type
        elif _is_judge_options(q['options']):
            q['type'] = 'judge'
        elif len(q['answer']) > 1:
            q['type'] = 'multi'
        else:
            q['type'] = 'single'


# --- 核心文本解析管线 ------------------------------------------------------

def _parse_lines_pipeline(
    raw_text: str,
    *,
    docx_lines: Optional[Sequence[_DocxLine]] = None,
    use_style_clues: bool = False,
) -> List[Dict[str, Any]]:
    """统一文本解析主流程（可选挂载 DOCX 样式行用于无显式答案时的智能回退）。"""
    # 建立原始文本行 -> _DocxLine 映射（保序消费队列，处理重复文本行）
    docx_by_line: Dict[str, List[_DocxLine]] = {}
    if docx_lines:
        for dl in docx_lines:
            key = dl.text.strip()
            if key:
                docx_by_line.setdefault(key, []).append(dl)

    def _lookup_docx_lines(block_lines: Sequence[str]) -> List[_DocxLine]:
        if not docx_by_line:
            return []
        matched: List[_DocxLine] = []
        for ln in block_lines:
            k = ln.strip()
            bucket = docx_by_line.get(k)
            if bucket:
                matched.append(bucket[0])
        return matched

    full_text = _normalize_extracted_text(raw_text)
    full_text = _strip_no_answer_appendix(full_text)

    # 1) 精准定位文末集中答案区（修复 Bug #1）
    all_lines = full_text.split('\n')
    ans_sec_idx = _find_trailing_answer_section_start(all_lines)
    if ans_sec_idx is not None:
        body_text = '\n'.join(all_lines[:ans_sec_idx])
        answer_keys = _extract_answer_keys_from_lines(all_lines[ans_sec_idx + 1:])
    else:
        body_text = full_text
        answer_keys = {k: {} for k in ('single', 'multi', 'judge', 'blank', 'short', 'generic')}

    # 2) 剥离文末“————————试题结束————————”等页脚（修复 Bug #7）
    body_text = _strip_exam_end_footer(body_text)

    # 3) 按题号切分为初始段
    lines = body_text.split('\n')
    raw_segments: List[_RawSegment] = []
    current_lines: List[str] = []
    current_qno: Optional[int] = None
    current_section: Optional[str] = None
    has_boundary = False
    pending_after_section = False

    for line in lines:
        s = line.strip()
        if PAGE_NOISE_RE.match(s):
            continue
        sec = _detect_section_heading(s)
        if sec:
            if current_lines and any(l.strip() for l in current_lines):
                raw_segments.append(
                    _RawSegment(
                        qno=current_qno,
                        lines=current_lines,
                        section_hint=current_section,
                        after_section_heading=pending_after_section,
                        docx_lines=_lookup_docx_lines(current_lines),
                    )
                )
                current_lines = []
                current_qno = None
            current_section = sec
            pending_after_section = True
            continue

        if _looks_like_question_start_line(s):
            has_boundary = True
            if current_lines and any(l.strip() for l in current_lines):
                raw_segments.append(
                    _RawSegment(
                        qno=current_qno,
                        lines=current_lines,
                        section_hint=current_section,
                        after_section_heading=pending_after_section,
                        docx_lines=_lookup_docx_lines(current_lines),
                    )
                )
                current_lines = []
                pending_after_section = False
            current_qno = _extract_question_no(s)
        current_lines.append(line)

    if current_lines and any(l.strip() for l in current_lines):
        raw_segments.append(
            _RawSegment(
                qno=current_qno,
                lines=current_lines,
                section_hint=current_section,
                after_section_heading=pending_after_section,
                docx_lines=_lookup_docx_lines(current_lines),
            )
        )

    # 4) 合并嵌套子项（修复 Bug #3）
    if has_boundary:
        if raw_segments and raw_segments[0].qno is None and not raw_segments[0].has_options():
            raw_segments = raw_segments[1:]
        raw_segments = _merge_nested_segments(raw_segments)
    else:
        # 按题号分块失败时，退化为按“答案+解析”边界分块
        raw_segments = _segment_without_question_numbers(lines, _lookup_docx_lines)

    # 5) 逐块解析
    questions: List[Dict[str, Any]] = []
    q_docx_refs: List[List[_DocxLine]] = []
    unparsed_docx_lines: List[_DocxLine] = []

    for seg in raw_segments:
        block_str = '\n'.join(seg.lines).strip('\n')
        q = _parse_single_block_internal(block_str, section_hint=seg.section_hint)
        if q is not None:
            questions.append(q)
            q_docx_refs.append(seg.docx_lines)
        elif use_style_clues and seg.docx_lines:
            unparsed_docx_lines.extend(seg.docx_lines)

    # 6) 文末集中答案区回填
    _fill_answers_from_answer_keys(questions, answer_keys)

    # 7) DOCX 样式线索回填（仅当显式答案与文末答案区都为空时触发！）
    if use_style_clues and docx_lines:
        for q, refs in zip(questions, q_docx_refs):
            _apply_style_clues_to_question(q, refs)

    # 8) 编号问答回退（如 习概背诵资料：题干不一定带问号，无显式“答案：”标签）
    numbered_questions = _parse_numbered_qa_blocks(body_text)
    if (not questions or len(numbered_questions) > len(questions)) and not any(q.get('options') for q in questions):
        questions = numbered_questions

    # 9) 若启用样式线索且仍有未解析的带下划线/红字/高亮填空段落，补充提取
    if use_style_clues and docx_lines:
        styled_candidates = unparsed_docx_lines if questions else list(docx_lines)
        existing_texts = {q['text'] for q in questions}
        for dl in styled_candidates:
            sq = _extract_styled_blank_from_docx_line(dl, allow_bold=False)
            if sq is not None and sq['text'] not in existing_texts:
                existing_texts.add(sq['text'])
                questions.append(sq)

    # 10) 仅在真正替换出挖空时才把 short 转为 blank（修复 Bug #5）
    _maybe_upgrade_inline_blanks(questions)

    # 11) 兜底合并残留答案子项并规范最终字段
    questions = _merge_answer_sub_items(questions)
    cleaned_questions: List[Dict[str, Any]] = []
    for idx, q in enumerate(questions, 1):
        cleaned_questions.append({
            'id': idx,
            'source_no': q.get('source_no'),
            'type': q.get('type', 'short'),
            'text': str(q.get('text', '') or '').strip(),
            'options': dict(sorted((q.get('options') or {}).items())),
            'answer': sorted(set(q['answer'])) if isinstance(q.get('answer'), list) else str(q.get('answer', '') or '').strip(),
            'explanation': str(q.get('explanation', '') or '').strip(),
        })
    return cleaned_questions


def _segment_without_question_numbers(
    lines: Sequence[str],
    lookup_docx_lines: Any,
) -> List[_RawSegment]:
    """无题号文档的分块策略：按答案行（及紧随的解析行）或空行分块。"""
    segments: List[_RawSegment] = []
    cur: List[str] = []
    current_section: Optional[str] = None
    saw_answer = False

    def _flush() -> None:
        nonlocal cur, saw_answer
        if cur and any(l.strip() for l in cur):
            segments.append(
                _RawSegment(
                    qno=None,
                    lines=list(cur),
                    section_hint=current_section,
                    docx_lines=lookup_docx_lines(cur),
                )
            )
        cur = []
        saw_answer = False

    for line in lines:
        s = line.strip()
        if PAGE_NOISE_RE.match(s):
            continue
        sec = _detect_section_heading(s)
        if sec:
            _flush()
            current_section = sec
            continue
        if not s:
            if saw_answer:
                _flush()
            continue
        if saw_answer:
            # 允许紧跟在答案后的“解析：...”并入同一题
            if EXPLANATION_LABEL_RE.match(s):
                cur.append(line)
                continue
            _flush()
        cur.append(line)
        if ANSWER_LABEL_RE.match(s):
            saw_answer = True

    _flush()
    return segments


# --- 公共解析入口（支持内存字节、纯文本、文件路径）-------------------------

def parse_text(text: str, *, source_name: str = '') -> List[Dict[str, Any]]:
    """直接解析字符串文本（支持按 source_name 自动识别 .md / .json / .txt）。"""
    ext = os.path.splitext(source_name or '')[1].lower()
    if ext == '.json':
        return _parse_json_bytes(str(text or '').encode('utf-8'), source_name)
    raw = _preprocess_markdown(text) if ext == '.md' else str(text or '')
    return _parse_lines_pipeline(raw, docx_lines=None, use_style_clues=False)


def _parse_docx_bytes(data: bytes, *, use_style_clues: bool = True) -> List[Dict[str, Any]]:
    ordered_segments, _ = _extract_docx_structure_from_bytes(data, use_style_clues=use_style_clues)
    if not ordered_segments:
        return []

    questions: List[Dict[str, Any]] = []
    for seg_type, payload in ordered_segments:
        if seg_type == 'table_questions':
            questions.extend(payload)
        elif seg_type == 'lines':
            raw_text = '\n'.join(dl.text for dl in payload)
            parsed = _parse_lines_pipeline(raw_text, docx_lines=payload, use_style_clues=use_style_clues)
            questions.extend(parsed)

    # 统一规范与连续编号
    final_list: List[Dict[str, Any]] = []
    for idx, q in enumerate(questions, 1):
        final_list.append({
            'id': idx,
            'source_no': q.get('source_no'),
            'type': q.get('type', 'short'),
            'text': str(q.get('text', '') or '').strip(),
            'options': dict(sorted((q.get('options') or {}).items())),
            'answer': sorted(set(q['answer'])) if isinstance(q.get('answer'), list) else str(q.get('answer', '') or '').strip(),
            'explanation': str(q.get('explanation', '') or '').strip(),
        })
    return final_list


def parse_bytes(data: bytes, filename: str, *, use_style_clues: bool = True) -> List[Dict[str, Any]]:
    """直接从内存字节解析题库（Pyodide Web 端核心入口，免临时文件）。"""
    ext = os.path.splitext(filename or '')[1].lower()
    if ext == '.json':
        return _parse_json_bytes(data, filename)
    if ext == '.docx':
        return _parse_docx_bytes(data, use_style_clues=use_style_clues)
    if ext == '.txt':
        return parse_text(_decode_text_bytes(data, filename), source_name=filename)
    if ext == '.md':
        return parse_text(_decode_text_bytes(data, filename), source_name=filename)
    if ext == '.pdf':
        pdf_text = _extract_pdf_text_from_bytes(data, filename)
        return _parse_lines_pipeline(pdf_text, docx_lines=None, use_style_clues=False)
    if ext == '.doc':
        if sys.platform != 'win32':
            raise RuntimeError(
                '当前环境无法直接解析旧版 .doc 文件（需要 Windows 系统及 Microsoft Word）。'
                '请在 Word / WPS 中将文件「另存为 .docx」后再导入。'
            )
        fd, tmp_doc = tempfile.mkstemp(suffix='.doc')
        try:
            with os.fdopen(fd, 'wb') as f:
                f.write(data)
            docx_bytes, plain_txt = _extract_doc_via_windows_com(tmp_doc)
            if docx_bytes is not None:
                return _parse_docx_bytes(docx_bytes, use_style_clues=use_style_clues)
            return parse_text(plain_txt or '', source_name=filename)
        finally:
            if os.path.exists(tmp_doc):
                try:
                    os.remove(tmp_doc)
                except Exception:
                    pass
    raise ValueError(f'暂不支持的文件类型：{ext or "(无扩展名)"}（支持 {", ".join(SUPPORTED_EXTENSIONS)}）')


def parse_file(file_path: str, *, use_style_clues: bool = True) -> List[Dict[str, Any]]:
    """按文件路径解析题库（支持 .txt / .docx / .doc / .md / .pdf / .json）。"""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.doc':
        docx_bytes, plain_txt = _extract_doc_via_windows_com(file_path)
        if docx_bytes is not None:
            return _parse_docx_bytes(docx_bytes, use_style_clues=use_style_clues)
        return parse_text(plain_txt or '', source_name=file_path)
    with open(file_path, 'rb') as f:
        return parse_bytes(f.read(), file_path, use_style_clues=use_style_clues)


def parse_questions(filepath: str, *, use_style_clues: bool = True) -> List[Dict[str, Any]]:
    """解析题库文件，提取题目、选项、正确答案与解析（向后兼容入口）。"""
    return parse_file(filepath, use_style_clues=use_style_clues)


def _candidate_signature(questions: Sequence[Dict[str, Any]]) -> Tuple[Any, ...]:
    return (
        len(questions),
        tuple(
            (
                q.get('type', ''),
                q.get('text', '')[:40],
                len(q.get('options') or {}),
                tuple(q['answer']) if isinstance(q.get('answer'), list) else str(q.get('answer', ''))[:24],
            )
            for q in questions[:80]
        ),
    )


def build_parse_candidates_from_bytes(data: bytes, filename: str) -> List[Tuple[str, List[Dict[str, Any]], str]]:
    """从内存字节构建解析候选方案列表（供桌面端与 Web 端导入预览切换）。"""
    ext = os.path.splitext(filename or '')[1].lower()
    primary = parse_bytes(data, filename, use_style_clues=True)
    candidates: List[Tuple[str, List[Dict[str, Any]], str]] = [
        ('自动识别（推荐）', primary, '综合文本、表格与样式线索的智能解析策略')
    ]

    if ext == '.docx':
        plain = parse_bytes(data, filename, use_style_clues=False)
        if plain and _candidate_signature(plain) != _candidate_signature(primary):
            candidates.append(('纯文本模式（忽略样式）', plain, '仅按文本与表格解析，不使用颜色/下划线/高亮线索'))

        _, all_lines = _extract_docx_structure_from_bytes(data, use_style_clues=True)
        styled_blanks = _parse_docx_styled_blanks(all_lines, allow_bold=True)
        if styled_blanks and _candidate_signature(styled_blanks) != _candidate_signature(primary):
            candidates.append(('样式填空模式', styled_blanks, '将下划线/红色/高亮/加粗重点内容挖空为填空题'))

    # 按签名去重，避免展示完全等价的候选方案
    unique: List[Tuple[str, List[Dict[str, Any]], str]] = []
    seen_sigs = set()
    for name, qs, desc in candidates:
        sig = _candidate_signature(qs)
        if sig in seen_sigs:
            continue
        seen_sigs.add(sig)
        unique.append((name, qs, desc))
    return unique


def build_parse_candidates(filepath: str) -> List[Tuple[str, List[Dict[str, Any]], str]]:
    """构建题库解析候选结果，供导入预览时切换比对。"""
    ext = os.path.splitext(filepath)[1].lower()
    if ext == '.doc':
        qs = parse_file(filepath, use_style_clues=True)
        return [('自动识别（推荐）', qs, '通过 Word 转换后综合解析')]
    with open(filepath, 'rb') as f:
        return build_parse_candidates_from_bytes(f.read(), filepath)


# --- 诊断与去重工具（供预导入预览 UI 与轻量 LLM 修复使用）------------------

_ISSUE_MESSAGES = {
    'missing_answer': '缺少参考答案',
    'missing_options': '客观题缺少选项',
    'single_option': '客观题仅有 1 个选项',
    'invalid_answer_option': '答案选项不在有效选项范围内或与题型不匹配',
    'short_stem': '题干过短，可能存在截断或误切分',
    'duplicate_group': '与题库中其他题目高度重复',
    'unmasked_blank': '填空题题干中未检测到挖空占位符',
}

_ERROR_ISSUES = {'missing_answer', 'missing_options', 'single_option', 'invalid_answer_option'}


def _question_dedup_key(q: Dict[str, Any]) -> str:
    stem = re.sub(r'[\s\u3000，,。\.；;：:？?！!（）()\[\]【】]+', '', str(q.get('text', '') or '').lower())
    opts = q.get('options') or {}
    opt_part = '|'.join(
        f"{k}:{re.sub(r'[\s\u3000]+', '', str(v or '').lower())}"
        for k, v in sorted(opts.items())
    )
    return f"{q.get('type', '')}||{stem}||{opt_part}"


def diagnose_questions(questions: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """检查解析后的题目列表，返回逐题结构化诊断信息（不修改原题目字典）。

    每个诊断项包含：
      - index: 0-based 列表下标
      - id: 题目 id
      - source_no: 原题号
      - severity: 'ok' | 'warning' | 'error'
      - issues: list[str]（可能包含 missing_answer, missing_options, single_option,
                invalid_answer_option, short_stem, duplicate_group, unmasked_blank）
      - messages: list[str]（对应中文提示）
      - duplicate_of: list[int]（同重复组其他题目的 id 列表）
    """
    # 预先统计重复组
    groups: Dict[str, List[int]] = {}
    for idx, q in enumerate(questions):
        key = _question_dedup_key(q)
        groups.setdefault(key, []).append(idx)

    diagnostics: List[Dict[str, Any]] = []
    for idx, q in enumerate(questions):
        qid = q.get('id', idx + 1)
        qtype = str(q.get('type', 'short') or 'short')
        text = str(q.get('text', '') or '').strip()
        options = q.get('options') or {}
        answer = q.get('answer')

        issues: List[str] = []

        # 1) 答案缺失
        if qtype in ('single', 'multi', 'judge'):
            if not isinstance(answer, list) or len(answer) == 0:
                issues.append('missing_answer')
        else:
            if not str(answer or '').strip():
                issues.append('missing_answer')

        # 2) 选项缺失 / 单选项 / 答案越界
        if qtype in ('single', 'multi', 'judge'):
            if len(options) == 0:
                issues.append('missing_options')
            elif len(options) == 1:
                issues.append('single_option')

            if isinstance(answer, list) and len(answer) > 0:
                invalid_keys = [a for a in answer if a not in options]
                too_many_for_single = qtype in ('single', 'judge') and len(answer) > 1
                if invalid_keys or too_many_for_single:
                    issues.append('invalid_answer_option')

        # 3) 题干过短
        if len(re.sub(r'\s+', '', text)) < 4:
            issues.append('short_stem')

        # 4) 重复题目组
        dup_key = _question_dedup_key(q)
        same_group = groups.get(dup_key, [])
        dup_ids: List[int] = []
        if len(same_group) > 1 and len(re.sub(r'\s+', '', text)) >= 4:
            issues.append('duplicate_group')
            dup_ids = [questions[other].get('id', other + 1) for other in same_group if other != idx]

        # 5) 未挖空填空题
        if qtype == 'blank' and not _has_blank_placeholder(text):
            issues.append('unmasked_blank')

        if any(code in _ERROR_ISSUES for code in issues):
            severity = 'error'
        elif issues:
            severity = 'warning'
        else:
            severity = 'ok'

        diagnostics.append({
            'index': idx,
            'id': qid,
            'source_no': q.get('source_no'),
            'severity': severity,
            'issues': issues,
            'messages': [_ISSUE_MESSAGES[code] for code in issues],
            'duplicate_of': dup_ids,
        })
    return diagnostics


def deduplicate_questions(questions: Sequence[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], int]:
    """按标准化签名去重（若重复项答案或解析更完整，优先保留更完整者），返回 (去重后列表, 移除数)。"""
    seen_pos: Dict[str, int] = {}
    unique: List[Dict[str, Any]] = []
    removed = 0

    def _richness(q: Dict[str, Any]) -> Tuple[int, int, int]:
        ans = q.get('answer')
        has_ans = 1 if (isinstance(ans, list) and ans) or (isinstance(ans, str) and ans.strip()) else 0
        has_expl = 1 if str(q.get('explanation', '') or '').strip() else 0
        return (has_ans, has_expl, len(str(q.get('text', '') or '')))

    for q in questions:
        key = _question_dedup_key(q)
        copy_q = dict(q)
        copy_q['options'] = dict(q.get('options') or {})
        if isinstance(q.get('answer'), list):
            copy_q['answer'] = list(q['answer'])
        if key not in seen_pos:
            seen_pos[key] = len(unique)
            unique.append(copy_q)
        else:
            removed += 1
            prev_idx = seen_pos[key]
            if _richness(copy_q) > _richness(unique[prev_idx]):
                unique[prev_idx] = copy_q

    for idx, q in enumerate(unique, 1):
        q['id'] = idx
    return unique, removed


# --- 导出工具（JSON / Markdown / 纯文本，均支持无损回读）--------------------

def export_questions_to_json(questions: Sequence[Dict[str, Any]], title: str = '') -> str:
    """导出为 SuperReciteHelper 规范 JSON 字符串。"""
    normalized = []
    for idx, q in enumerate(questions, 1):
        item = normalize_question_dict(q, idx=idx)
        if item is not None:
            normalized.append(item)
    payload = {
        'schema_version': 1,
        'title': str(title or '').strip(),
        'count': len(normalized),
        'questions': normalized,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


def export_questions_to_markdown(questions: Sequence[Dict[str, Any]], title: str = '') -> str:
    """导出为可读且可回读的 Markdown 题库文本。"""
    lines: List[str] = []
    if title and title.strip():
        lines.append(f'# {title.strip()}')
        lines.append('')

    for idx, q in enumerate(questions, 1):
        qtype = str(q.get('type', 'short') or 'short')
        tag = TYPE_LABELS_ZH.get(qtype, '简答题')
        text = str(q.get('text', '') or '').strip()
        options = q.get('options') or {}
        answer = q.get('answer')
        explanation = str(q.get('explanation', '') or '').strip()

        stem_parts = text.split('\n')
        lines.append(f'{idx}. 【{tag}】{stem_parts[0]}')
        for extra in stem_parts[1:]:
            lines.append(extra)

        for k, v in sorted(options.items()):
            lines.append(f'- {k}. {v}')

        if isinstance(answer, list):
            ans_str = ''.join(answer)
        else:
            ans_str = str(answer or '').strip()
        if ans_str:
            ans_lines = ans_str.split('\n')
            lines.append(f'> **答案**：{ans_lines[0]}')
            for extra in ans_lines[1:]:
                lines.append(f'> {extra}')
        if explanation:
            expl_lines = explanation.split('\n')
            lines.append(f'> **解析**：{expl_lines[0]}')
            for extra in expl_lines[1:]:
                lines.append(f'> {extra}')
        lines.append('')

    return '\n'.join(lines).rstrip() + '\n'


def export_questions_to_text(questions: Sequence[Dict[str, Any]], title: str = '') -> str:
    """导出为标准纯文本题库（可被 parse_text 无损重新解析）。"""
    lines: List[str] = []
    if title and title.strip():
        lines.append(title.strip())
        lines.append('')

    for idx, q in enumerate(questions, 1):
        qtype = str(q.get('type', 'short') or 'short')
        tag = TYPE_LABELS_ZH.get(qtype, '简答题')
        text = str(q.get('text', '') or '').strip()
        options = q.get('options') or {}
        answer = q.get('answer')
        explanation = str(q.get('explanation', '') or '').strip()

        stem_parts = text.split('\n')
        lines.append(f'{idx}.【{tag}】{stem_parts[0]}')
        for extra in stem_parts[1:]:
            lines.append(extra)

        for k, v in sorted(options.items()):
            lines.append(f'{k}. {v}')

        if isinstance(answer, list):
            ans_str = ''.join(answer)
        else:
            ans_str = str(answer or '').strip()
        if ans_str:
            lines.append(f'答案：{ans_str}')
        if explanation:
            lines.append(f'解析：{explanation}')
        lines.append('')

    return '\n'.join(lines).rstrip() + '\n'


__all__ = [
    'SUPPORTED_EXTENSIONS',
    'VALID_QUESTION_TYPES',
    'parse_questions',
    'parse_file',
    'parse_bytes',
    'parse_text',
    'parse_single_block',
    'build_parse_candidates',
    'build_parse_candidates_from_bytes',
    'extract_text_by_filetype',
    'extract_text_from_bytes',
    'mask_blank_question_text',
    'normalize_question_dict',
    'diagnose_questions',
    'deduplicate_questions',
    'export_questions_to_json',
    'export_questions_to_markdown',
    'export_questions_to_text',
]
