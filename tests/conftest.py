#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Shared pytest fixtures and synthetic DOCX / local HTTP test helpers."""

from __future__ import annotations

import io
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape

import pytest

from src.core import question_bank as qb

REPO_ROOT = Path(__file__).resolve().parent.parent
EXAMPLE_DIR = REPO_ROOT / "example"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

CONTENT_TYPES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)

RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    "</Relationships>"
)


@pytest.fixture(autouse=True)
def isolate_storage(tmp_path: Path):
    """Redirect question_bank file storage to tmp_path for every test."""
    storage_dir = tmp_path / "srh_storage"
    qb.configure_storage_dir(str(storage_dir))
    yield storage_dir
    qb.set_storage_backend(qb.FileStorageBackend())


@pytest.fixture
def memory_storage() -> qb.MemoryStorageBackend:
    """Switch question_bank to a clean in-memory storage backend."""
    backend = qb.MemoryStorageBackend()
    qb.set_storage_backend(backend)
    return backend


@pytest.fixture
def repo_root() -> Path:
    return REPO_ROOT


@pytest.fixture
def example_dir() -> Path:
    return EXAMPLE_DIR


# --- Synthetic DOCX Builder ---------------------------------------------------

def _render_run_xml(run_spec: Any) -> str:
    """Render a run specification (str or dict) to OOXML <w:r>."""
    if isinstance(run_spec, str):
        run_spec = {"text": run_spec}

    text = str(run_spec.get("text", ""))
    rpr_parts: List[str] = []

    color = run_spec.get("color")
    if color:
        val = str(color).lstrip("#").upper()
        rpr_parts.append(f'<w:color w:val="{escape(val)}"/>')

    underline = run_spec.get("underline")
    if underline is True:
        rpr_parts.append('<w:u w:val="single"/>')
    elif isinstance(underline, str) and underline:
        rpr_parts.append(f'<w:u w:val="{escape(underline)}"/>')

    highlight = run_spec.get("highlight")
    if highlight:
        rpr_parts.append(f'<w:highlight w:val="{escape(str(highlight))}"/>')

    shading = run_spec.get("shading")
    if isinstance(shading, str) and shading:
        rpr_parts.append(f'<w:shd w:val="clear" w:fill="{escape(shading.lstrip("#").upper())}"/>')
    elif isinstance(shading, dict):
        attrs = " ".join(f'w:{k}="{escape(str(v))}"' for k, v in shading.items())
        rpr_parts.append(f"<w:shd {attrs}/>")

    bold = run_spec.get("bold")
    if bold is True:
        rpr_parts.append("<w:b/>")
    elif bold is False:
        rpr_parts.append('<w:b w:val="0"/>')

    rpr_xml = f"<w:rPr>{''.join(rpr_parts)}</w:rPr>" if rpr_parts else ""

    # Support embedded newlines via <w:br/> and tabs via <w:tab/>
    body_parts: List[str] = []
    lines = text.split("\n")
    for li, line in enumerate(lines):
        if li > 0:
            body_parts.append("<w:br/>")
        tab_segs = line.split("\t")
        for ti, seg in enumerate(tab_segs):
            if ti > 0:
                body_parts.append("<w:tab/>")
            if seg:
                body_parts.append(f'<w:t xml:space="preserve">{escape(seg)}</w:t>')

    if not body_parts:
        body_parts.append('<w:t xml:space="preserve"></w:t>')

    return f"<w:r>{rpr_xml}{''.join(body_parts)}</w:r>"


def _render_paragraph_xml(p_spec: Any) -> str:
    """Render a paragraph specification (str or dict) to OOXML <w:p>."""
    if isinstance(p_spec, str):
        p_spec = {"runs": [{"text": p_spec}]}

    ppr_parts: List[str] = []
    p_style = p_spec.get("pStyle")
    if p_style:
        ppr_parts.append(f'<w:pStyle w:val="{escape(str(p_style))}"/>')

    num_pr = p_spec.get("numPr")
    if isinstance(num_pr, dict):
        ilvl = int(num_pr.get("ilvl", 0))
        num_id = str(num_pr.get("numId", "1"))
        ppr_parts.append(f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{escape(num_id)}"/></w:numPr>')

    p_shd = p_spec.get("shading")
    if isinstance(p_shd, str) and p_shd:
        ppr_parts.append(f'<w:shd w:val="clear" w:fill="{escape(p_shd.lstrip("#").upper())}"/>')

    ppr_xml = f"<w:pPr>{''.join(ppr_parts)}</w:pPr>" if ppr_parts else ""

    if "runs" in p_spec:
        runs = p_spec["runs"]
    elif "text" in p_spec:
        runs = [{"text": p_spec["text"]}]
    else:
        runs = []

    runs_xml = "".join(_render_run_xml(r) for r in runs)
    return f"<w:p>{ppr_xml}{runs_xml}</w:p>"


def _render_table_xml(rows: Sequence[Sequence[Any]]) -> str:
    """Render a 2D table specification to OOXML <w:tbl>."""
    tr_xml_list: List[str] = []
    for row in rows:
        tc_xml_list: List[str] = []
        for cell in row:
            if isinstance(cell, str):
                p_list = [cell]
            elif isinstance(cell, dict):
                p_list = [cell]
            elif isinstance(cell, (list, tuple)):
                p_list = list(cell)
            else:
                p_list = [str(cell)]
            cell_body = "".join(_render_paragraph_xml(p) for p in p_list) or "<w:p/>"
            tc_xml_list.append(f"<w:tc>{cell_body}</w:tc>")
        tr_xml_list.append(f"<w:tr>{''.join(tc_xml_list)}</w:tr>")
    return f"<w:tbl>{''.join(tr_xml_list)}</w:tbl>"


def build_numbering_xml(definitions: Sequence[Dict[str, Any]]) -> str:
    """Build word/numbering.xml from structured num definitions.

    Each item in ``definitions`` may specify:
      - numId (str/int, default '1')
      - abstractNumId (str/int, default matches numId)
      - levels: list of {ilvl, numFmt, lvlText, start}
    """
    abstract_xml: List[str] = []
    num_xml: List[str] = []
    for idx, item in enumerate(definitions, 1):
        num_id = str(item.get("numId", idx))
        ab_id = str(item.get("abstractNumId", num_id))
        levels = item.get("levels") or [
            {"ilvl": 0, "numFmt": "decimal", "lvlText": "%1.", "start": 1}
        ]
        lvl_parts: List[str] = []
        for lv in levels:
            ilvl = int(lv.get("ilvl", 0))
            num_fmt = escape(str(lv.get("numFmt", "decimal")))
            lvl_text = escape(str(lv.get("lvlText", f"%{ilvl + 1}.")))
            start = int(lv.get("start", 1))
            lvl_parts.append(
                f'<w:lvl w:ilvl="{ilvl}">'
                f'<w:start w:val="{start}"/>'
                f'<w:numFmt w:val="{num_fmt}"/>'
                f'<w:lvlText w:val="{lvl_text}"/>'
                "</w:lvl>"
            )
        abstract_xml.append(f'<w:abstractNum w:abstractNumId="{escape(ab_id)}">{"".join(lvl_parts)}</w:abstractNum>')
        num_xml.append(
            f'<w:num w:numId="{escape(num_id)}"><w:abstractNumId w:val="{escape(ab_id)}"/></w:num>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:numbering xmlns:w="{W_NS}">'
        f'{"".join(abstract_xml)}{"".join(num_xml)}'
        "</w:numbering>"
    )


def build_docx_bytes(
    body_items: Sequence[Any],
    *,
    numbering_xml: Optional[str] = None,
    styles_xml: Optional[str] = None,
    extra_members: Optional[Dict[str, bytes]] = None,
) -> bytes:
    """Create a valid in-memory .docx archive from paragraphs, tables, and optional XML parts.

    Each element in ``body_items`` can be:
      - ``str``: plain paragraph
      - ``dict`` with ``{"type": "table", "rows": [...]}``: table element
      - ``dict`` without ``type == "table"``: paragraph spec (``runs``, ``numPr``, ``pStyle``, ``shading``)
    """
    body_parts: List[str] = []
    for item in body_items:
        if isinstance(item, dict) and item.get("type") == "table":
            body_parts.append(_render_table_xml(item.get("rows") or []))
        else:
            body_parts.append(_render_paragraph_xml(item))

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}">'
        f"<w:body>{''.join(body_parts)}</w:body>"
        "</w:document>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
        if numbering_xml is not None:
            zf.writestr("word/numbering.xml", numbering_xml.encode("utf-8"))
        if styles_xml is not None:
            zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        for name, raw in (extra_members or {}).items():
            zf.writestr(name, raw)
    return buf.getvalue()


@pytest.fixture
def docx_builder(tmp_path: Path):
    """Return a helper callable that writes synthetic .docx files into tmp_path."""

    def _create(
        filename: str,
        body_items: Sequence[Any],
        *,
        numbering_xml: Optional[str] = None,
        styles_xml: Optional[str] = None,
        extra_members: Optional[Dict[str, bytes]] = None,
    ) -> Path:
        data = build_docx_bytes(
            body_items,
            numbering_xml=numbering_xml,
            styles_xml=styles_xml,
            extra_members=extra_members,
        )
        out = tmp_path / filename
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(data)
        return out

    return _create


# --- Local Mock HTTP Server Helper --------------------------------------------

class LocalMockHTTPServer:
    """Lightweight localhost ThreadingHTTPServer wrapper for zero-internet HTTP tests."""

    def __init__(self, handler_cls: type[BaseHTTPRequestHandler]):
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), handler_cls)
        self.host, self.port = self.server.server_address
        self.base_url = f"http://{self.host}:{self.port}"
        self._thread = threading.Thread(
            target=self.server.serve_forever,
            kwargs={"poll_interval": 0.01},
            daemon=True,
        )
        self._thread.start()

    def close(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        self._thread.join(timeout=2.0)

    def __enter__(self) -> "LocalMockHTTPServer":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()


@pytest.fixture
def start_http_server():
    """Factory fixture that starts a LocalMockHTTPServer and guarantees teardown."""
    servers: List[LocalMockHTTPServer] = []

    def _start(handler_cls: type[BaseHTTPRequestHandler]) -> LocalMockHTTPServer:
        srv = LocalMockHTTPServer(handler_cls)
        servers.append(srv)
        return srv

    yield _start

    for srv in reversed(servers):
        srv.close()
