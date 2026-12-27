#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for src/core/updater.py (semver, mirror, local HTTP checks/downloads, SHA256, .bat script)."""

from __future__ import annotations

import hashlib
import json
import os
import sys
import tempfile
import urllib.request
from http.server import BaseHTTPRequestHandler
from pathlib import Path

import pytest

from src.core import updater


class TestSemverAndMirror:
    def test_parse_version_and_comparison(self):
        assert updater.is_newer_version("6.0.0", "v5.3") is True
        assert updater.is_newer_version("6.0.0", "5.3.0") is True
        assert updater.is_newer_version("6.0.0", "6.0.0-beta.1") is True
        assert updater.is_newer_version("6.0.0-beta.2", "6.0.0-beta.1") is True
        assert updater.is_newer_version("6.0.1-rc.1", "6.0.0") is True
        assert updater.is_newer_version("6.0.0", "6.0.0") is False
        assert updater.is_newer_version("v6.0.0", "6.0.0") is False
        assert updater.is_newer_version("6.0.0+build.42", "6.0.0") is False
        assert updater.is_newer_version("5.9.9", "6.0.0") is False
        assert updater.is_newer_version("not-a-version", "6.0.0") is False

        with pytest.raises(ValueError):
            updater.parse_version("")
        with pytest.raises(ValueError):
            updater.parse_version("abc")

    def test_apply_mirror_safe_prefixing_and_idempotency(self):
        gh_url = "https://github.com/duyaOmega/SuperReciteHelper/releases/download/v6.1.0/app.exe"
        mirror = "https://ghproxy.net"

        mirrored = updater.apply_mirror(gh_url, mirror)
        assert mirrored == f"https://ghproxy.net/{gh_url}"

        # Idempotent: applying again does NOT double-prefix
        assert updater.apply_mirror(mirrored, mirror) == mirrored
        assert updater.apply_mirror(mirrored, "https://ghproxy.net/") == mirrored

        # Does NOT rewrite api.github.com or non-GitHub hosts
        api_url = "https://api.github.com/repos/duyaOmega/SuperReciteHelper/releases/latest"
        assert updater.apply_mirror(api_url, mirror) == api_url
        other_url = "https://example.com/file.exe"
        assert updater.apply_mirror(other_url, mirror) == other_url

        # Empty or invalid mirror prefix is a no-op
        assert updater.apply_mirror(gh_url, "") == gh_url
        assert updater.apply_mirror(gh_url, "ftp://invalid.example") == gh_url


class TestLocalHTTPUpdater:
    def test_check_for_updates_github_api_and_sha256_asset(self, start_http_server, monkeypatch):
        payload = b"SuperReciteHelper v6.1.0 fake exe binary" * 32
        sha_hex = hashlib.sha256(payload).hexdigest()
        asset_name = "SuperReciteHelper_v6.1.0.exe"

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                if self.path == "/repos/duyaOmega/SuperReciteHelper/releases/latest":
                    body = json.dumps(
                        {
                            "tag_name": "v6.1.0",
                            "name": "SuperReciteHelper v6.1.0",
                            "body": "Bug fixes and improvements",
                            "published_at": "2026-12-26T12:00:00Z",
                            "html_url": "https://github.com/duyaOmega/SuperReciteHelper/releases/tag/v6.1.0",
                            "assets": [
                                {
                                    "name": asset_name,
                                    "size": len(payload),
                                    "browser_download_url": f"https://github.com/assets/{asset_name}",
                                },
                                {
                                    "name": f"{asset_name}.sha256",
                                    "size": 100,
                                    "browser_download_url": f"https://github.com/assets/{asset_name}.sha256",
                                },
                            ],
                        }
                    ).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                elif self.path == f"/assets/{asset_name}.sha256":
                    body = f"{sha_hex}  {asset_name}\n".encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "text/plain")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                else:
                    self.send_response(404)
                    self.end_headers()

        srv = start_http_server(Handler)
        real_urlopen = urllib.request.urlopen

        def _redirect_urlopen(req, *args, **kwargs):
            url = req.full_url if isinstance(req, urllib.request.Request) else str(req)
            rewritten = (
                url.replace("https://api.github.com", srv.base_url)
                .replace("https://github.com", srv.base_url)
            )
            new_req = urllib.request.Request(
                rewritten,
                headers=dict(req.header_items()) if isinstance(req, urllib.request.Request) else {},
                method=req.get_method() if isinstance(req, urllib.request.Request) else "GET",
            )
            return real_urlopen(new_req, *args, **kwargs)

        monkeypatch.setattr(updater.urllib.request, "urlopen", _redirect_urlopen)

        info = updater.check_for_updates(current_version="6.0.0")
        assert info is not None
        assert info.version == "6.1.0"
        assert info.tag_name == "v6.1.0"
        assert info.asset_name == asset_name
        assert info.asset_size == len(payload)
        assert info.sha256 == sha_hex

        # When current version is already >= remote version, returns None
        assert updater.check_for_updates(current_version="6.1.0") is None
        assert updater.check_for_updates(current_version="6.2.0") is None

    def test_check_for_updates_falls_back_to_manifest_when_api_fails(self, start_http_server, monkeypatch):
        sha_hex = "a" * 64

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                if self.path.startswith("/repos/"):
                    self.send_response(403)  # rate limited
                    self.end_headers()
                    self.wfile.write(b'{"message": "API rate limit exceeded"}')
                elif self.path == "/duyaOmega/SuperReciteHelper/releases/latest/download/update-manifest.json":
                    body = json.dumps(
                        {
                            "version": "6.2.0",
                            "tag": "v6.2.0",
                            "asset_name": "SuperReciteHelper_v6.2.0.exe",
                            "sha256": sha_hex,
                            "size": 123456,
                            "built_at": "2026-12-26T15:00:00Z",
                        }
                    ).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                else:
                    self.send_response(404)
                    self.end_headers()

        srv = start_http_server(Handler)
        real_urlopen = urllib.request.urlopen

        def _redirect_urlopen(req, *args, **kwargs):
            url = req.full_url if isinstance(req, urllib.request.Request) else str(req)
            rewritten = (
                url.replace("https://api.github.com", srv.base_url)
                .replace("https://github.com", srv.base_url)
            )
            return real_urlopen(urllib.request.Request(rewritten), *args, **kwargs)

        monkeypatch.setattr(updater.urllib.request, "urlopen", _redirect_urlopen)

        info = updater.check_for_updates(current_version="6.0.0")
        assert info is not None
        assert info.version == "6.2.0"
        assert info.tag_name == "v6.2.0"
        assert info.sha256 == sha_hex
        assert info.asset_size == 123456
        assert info.download_url.endswith("/v6.2.0/SuperReciteHelper_v6.2.0.exe")

    def test_download_update_progress_sha256_corrupt_and_cancel(self, start_http_server, tmp_path: Path):
        # 200 KiB payload so multiple 64 KiB read chunks occur for progress & cancel testing
        payload = (b"SRH-UPDATE-CHUNK-0123456789ABCDEF" * 6400)
        good_sha = hashlib.sha256(payload).hexdigest()
        bad_sha = "0" * 64

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                if self.path == "/download/SuperReciteHelper_v6.1.0.exe":
                    self.send_response(200)
                    self.send_header("Content-Type", "application/octet-stream")
                    self.send_header("Content-Length", str(len(payload)))
                    self.end_headers()
                    self.wfile.write(payload)
                else:
                    self.send_response(404)
                    self.end_headers()

        srv = start_http_server(Handler)
        download_url = f"{srv.base_url}/download/SuperReciteHelper_v6.1.0.exe"

        # 1) Valid SHA-256 passes with monotonically increasing progress callbacks
        progress_events = []
        good_info = updater.UpdateInfo(
            version="6.1.0",
            tag_name="v6.1.0",
            release_name="v6.1.0",
            release_notes="",
            published_at="",
            html_url="",
            download_url=download_url,
            asset_name="SuperReciteHelper_v6.1.0.exe",
            asset_size=len(payload),
            sha256=good_sha,
        )
        ok_dir = tmp_path / "dl_ok"
        saved_path = updater.download_update(
            good_info,
            dest_dir=str(ok_dir),
            progress_cb=lambda done, total: progress_events.append((done, total)),
        )
        assert Path(saved_path).is_file()
        assert Path(saved_path).read_bytes() == payload
        assert not Path(f"{saved_path}.part").exists()
        assert len(progress_events) >= 2
        assert progress_events[-1] == (len(payload), len(payload))
        assert all(b[0] >= a[0] for a, b in zip(progress_events, progress_events[1:]))

        # 2) Corrupted SHA-256 fails AND deletes temp .part file
        bad_info = updater.UpdateInfo(
            version="6.1.0",
            tag_name="v6.1.0",
            release_name="v6.1.0",
            release_notes="",
            published_at="",
            html_url="",
            download_url=download_url,
            asset_name="SuperReciteHelper_v6.1.0.exe",
            asset_size=len(payload),
            sha256=bad_sha,
        )
        bad_dir = tmp_path / "dl_bad"
        with pytest.raises(ValueError, match="SHA-256"):
            updater.download_update(bad_info, dest_dir=str(bad_dir))
        assert list(bad_dir.iterdir()) == []

        # 3) Cancellation mid-download raises InterruptedError AND deletes .part file
        cancel_dir = tmp_path / "dl_cancel"
        calls = {"n": 0}

        def _cancel_after_first():
            calls["n"] += 1
            return calls["n"] >= 2

        with pytest.raises(InterruptedError):
            updater.download_update(
                good_info,
                dest_dir=str(cancel_dir),
                cancel_check=_cancel_after_first,
            )
        assert list(cancel_dir.iterdir()) == []

    def test_url_scheme_crlf_traversal_and_manifest_html_url_guards(
        self, start_http_server, tmp_path: Path, monkeypatch
    ):
        # 1) Non-HTTP(S) and CRLF URLs MUST raise ValueError BEFORE touching urlopen()
        bad_urls = [
            "file:///etc/passwd",
            "ftp://example.com/app.exe",
            "javascript:alert(1)",
            "https://example.com/a.exe\r\nX-Inject: 1",
        ]
        real_urlopen = urllib.request.urlopen

        def _forbid_urlopen(*args, **kwargs):
            raise AssertionError("urlopen must NOT be called for invalid URL or filename")

        monkeypatch.setattr(updater.urllib.request, "urlopen", _forbid_urlopen)

        for bad_url in bad_urls:
            with pytest.raises(ValueError):
                updater._http_get_bytes(bad_url)
            bad_info = updater.UpdateInfo(
                version="6.1.0",
                tag_name="v6.1.0",
                release_name="v6.1.0",
                release_notes="",
                published_at="",
                html_url="",
                download_url=bad_url,
                asset_name="SuperReciteHelper_v6.1.0.exe",
            )
            with pytest.raises(ValueError):
                updater.download_update(bad_info, dest_dir=str(tmp_path / "bad_url"))

        # 2) Traversal / unsafe asset_name values rejected BEFORE urlopen()
        for bad_name in ("..", ".", r"..\..\evil.exe", "../evil.exe", "C:evil.exe"):
            bad_name_info = updater.UpdateInfo(
                version="6.1.0",
                tag_name="v6.1.0",
                release_name="v6.1.0",
                release_notes="",
                published_at="",
                html_url="",
                download_url="https://github.com/duyaOmega/SuperReciteHelper/releases/download/v6.1.0/app.exe",
                asset_name=bad_name,
            )
            with pytest.raises(ValueError):
                updater.download_update(bad_name_info, dest_dir=str(tmp_path / "bad_name"))

        # 3) check_for_updates sanitizes non-HTTP html_url & download_url; manifest html_url precedence works
        mode = {"step": "api_bad_urls"}

        class GuardHandler(BaseHTTPRequestHandler):
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                if self.path.startswith("/repos/"):
                    if mode["step"] == "api_bad_urls":
                        body = json.dumps(
                            {
                                "tag_name": "v6.3.0",
                                "name": "v6.3.0",
                                "body": "notes",
                                "html_url": "javascript:alert(1)",
                                "assets": [
                                    {
                                        "name": "SuperReciteHelper_v6.3.0.exe",
                                        "size": 100,
                                        "browser_download_url": "file:///etc/passwd",
                                    }
                                ],
                            }
                        ).encode("utf-8")
                        self.send_response(200)
                        self.send_header("Content-Type", "application/json")
                        self.send_header("Content-Length", str(len(body)))
                        self.end_headers()
                        self.wfile.write(body)
                    else:
                        self.send_response(500)
                        self.end_headers()
                elif self.path.endswith("/update-manifest.json"):
                    body = json.dumps(
                        {
                            "version": "6.4.0",
                            "tag": "v6.4.0",
                            "html_url": "https://example.org/custom-release-page",
                            "asset_name": "SuperReciteHelper_v6.4.0.exe",
                            "sha256": "b" * 64,
                            "size": 2048,
                        }
                    ).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                else:
                    self.send_response(404)
                    self.end_headers()

        srv = start_http_server(GuardHandler)

        def _redirect_urlopen(req, *args, **kwargs):
            url = req.full_url if isinstance(req, urllib.request.Request) else str(req)
            rewritten = (
                url.replace("https://api.github.com", srv.base_url)
                .replace("https://github.com", srv.base_url)
            )
            return real_urlopen(urllib.request.Request(rewritten), *args, **kwargs)

        monkeypatch.setattr(updater.urllib.request, "urlopen", _redirect_urlopen)

        sanitized = updater.check_for_updates(current_version="6.0.0")
        assert sanitized is not None
        assert sanitized.html_url == updater.RELEASES_URL
        assert sanitized.download_url == ""

        mode["step"] = "manifest_custom_html"
        mf_info = updater.check_for_updates(current_version="6.0.0")
        assert mf_info is not None
        assert mf_info.html_url == "https://example.org/custom-release-page"


class TestWindowsSelfUpdateScript:
    def test_prepare_windows_self_update_script_crlf_backup_rollback_restart(
        self, tmp_path: Path, monkeypatch
    ):
        monkeypatch.setattr(tempfile, "gettempdir", lambda: str(tmp_path))
        script_path = updater.prepare_windows_self_update_script(
            new_exe_path=r"C:\Temp\SuperReciteHelper_v6.1.0.exe",
            target_exe_path=r"C:\Apps\SuperReciteHelper_v6.0.0.exe",
            current_pid=4242,
        )
        bat_file = Path(script_path)
        assert bat_file.is_file()
        assert bat_file.suffix == ".bat"

        raw_bytes = bat_file.read_bytes()
        assert b"\r\n" in raw_bytes
        # Verify strictly CRLF (no bare LF)
        assert b"\n" not in raw_bytes.replace(b"\r\n", b"")

        text = raw_bytes.decode("utf-8")
        assert 'set "PID=4242"' in text
        assert 'tasklist /FI "PID eq %PID%"' in text
        assert 'set "BAK=C:\\Apps\\SuperReciteHelper_v6.0.0.exe.bak"' in text
        assert 'move /y "%DST%" "%BAK%"' in text
        assert 'move /y "%SRC%" "%DST%"' in text
        assert 'if exist "%BAK%" move /y "%BAK%" "%DST%"' in text
        assert 'start "" "%DST%"' in text
        assert 'del /f /q "%~f0"' in text

    def test_prepare_windows_self_update_script_rejects_unsafe_inputs(self):
        with pytest.raises(ValueError):
            updater.prepare_windows_self_update_script(r"C:\a.exe", r"C:\b.exe", 0)
        with pytest.raises(ValueError):
            updater.prepare_windows_self_update_script(r"C:\a&calc.exe", r"C:\b.exe", 100)
        with pytest.raises(ValueError):
            updater.prepare_windows_self_update_script(r"C:\a.exe", r"C:\b%PATH%.exe", 100)

    def test_launch_windows_self_update_non_windows_error(self, tmp_path: Path):
        if os.name == "nt":
            pytest.skip("Non-Windows platform guard test")
        dummy = tmp_path / "new.exe"
        dummy.write_bytes(b"exe")
        with pytest.raises(RuntimeError, match="Windows"):
            updater.launch_windows_self_update(str(dummy))
