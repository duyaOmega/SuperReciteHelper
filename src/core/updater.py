#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""桌面端自动更新引擎（纯标准库，支持 GitHub Releases、镜像加速、SHA-256 校验与 Windows 自更新）。"""

from dataclasses import dataclass
import hashlib
import hmac
import json
import os
import re
import subprocess
import sys
import tempfile
import urllib.error
import urllib.parse
import urllib.request

try:
    from ..version import APP_NAME, APP_VERSION, GITHUB_REPO_SLUG, RELEASES_URL
except Exception:
    APP_NAME = "SuperReciteHelper"
    APP_VERSION = "6.0.0"
    GITHUB_REPO_SLUG = "duyaOmega/SuperReciteHelper"
    RELEASES_URL = "https://github.com/duyaOmega/SuperReciteHelper/releases"

_GITHUB_MIRROR_HOSTS = frozenset({
    "github.com",
    "raw.githubusercontent.com",
    "objects.githubusercontent.com",
    "release-assets.githubusercontent.com",
    "codeload.github.com",
})

_SHA256_HEX_RE = re.compile(r"\b([0-9a-fA-F]{64})\b")
_UNSAFE_BAT_PATH_RE = re.compile(r'[\r\n"&|<>^%]')


@dataclass
class UpdateInfo:
    """可用更新的元数据描述。"""

    version: str
    tag_name: str
    release_name: str
    release_notes: str
    published_at: str
    html_url: str
    download_url: str
    asset_name: str
    asset_size: int = 0
    sha256: str = ""
    is_frozen_exe: bool = False


def is_frozen_executable() -> bool:
    """判断当前是否以 PyInstaller 等打包后的独立可执行程序运行。"""
    return bool(getattr(sys, "frozen", False))


def parse_version(v: str) -> tuple:
    """解析 SemVer / 简写版本号为可比较元组。

    示例：``v5.3`` < ``v6.0.0`` < ``6.0.1-beta.1`` < ``6.0.1-beta.2`` < ``6.0.1``。
    """
    raw = str(v or "").strip()
    if raw.lower().startswith("v"):
        raw = raw[1:].strip()
    if not raw:
        raise ValueError(f"无效版本号：{v!r}")

    # 去除 +build 元数据
    raw = raw.split("+", 1)[0].strip()
    if "-" in raw:
        core_str, pre_str = raw.split("-", 1)
    else:
        core_str, pre_str = raw, ""

    core_parts = [p.strip() for p in core_str.split(".") if p.strip() != ""]
    if not core_parts or not all(p.isdigit() for p in core_parts):
        raise ValueError(f"无效版本号：{v!r}")

    nums = [int(p) for p in core_parts]
    while len(nums) < 3:
        nums.append(0)
    core_tuple = tuple(nums)

    if not pre_str.strip():
        return (core_tuple, 1, ())

    pre_tokens = []
    for seg in pre_str.strip().split("."):
        s = seg.strip()
        if not s:
            continue
        if s.isdigit():
            pre_tokens.append((0, int(s)))
        else:
            pre_tokens.append((1, s.lower()))
    return (core_tuple, 0, tuple(pre_tokens))


def is_newer_version(remote: str, current: str = APP_VERSION) -> bool:
    """判断 remote 版本是否严格高于 current 版本。"""
    try:
        return parse_version(remote) > parse_version(current)
    except ValueError:
        return False


def apply_mirror(url: str, mirror_prefix: str = "") -> str:
    """为 GitHub 下载链接安全添加用户配置的镜像前缀（如 ``https://ghproxy.net/``）。

    不会重复拼接已带该前缀的链接，也不会篡改非 GitHub 主机或 API 链接。
    """
    target = str(url or "").strip()
    prefix_raw = str(mirror_prefix or "").strip()
    if not target or not prefix_raw:
        return target

    parsed_prefix = urllib.parse.urlparse(prefix_raw)
    if parsed_prefix.scheme not in ("http", "https") or not parsed_prefix.netloc:
        return target

    prefix = prefix_raw.rstrip("/") + "/"
    if target.startswith(prefix):
        return target

    parsed_url = urllib.parse.urlparse(target)
    if parsed_url.scheme not in ("http", "https"):
        return target
    host = (parsed_url.hostname or "").lower()
    if host not in _GITHUB_MIRROR_HOSTS:
        return target

    return f"{prefix}{target}"


def compute_sha256(file_path: str) -> str:
    """流式计算本地文件的 SHA-256 十六进制摘要（小写）。"""
    hasher = hashlib.sha256()
    with open(file_path, "rb") as f:
        while True:
            chunk = f.read(65536)
            if not chunk:
                break
            hasher.update(chunk)
    return hasher.hexdigest().lower()


def verify_sha256(file_path: str, expected_hex: str) -> bool:
    """校验文件 SHA-256 是否与期望值一致（常量时间比较）。"""
    expected = str(expected_hex or "").strip().lower()
    if not re.fullmatch(r"[0-9a-f]{64}", expected):
        return False
    if not file_path or not os.path.isfile(file_path):
        return False
    actual = compute_sha256(file_path)
    return hmac.compare_digest(actual, expected)


_UNSAFE_FILENAME_CHARS_RE = re.compile(r'[\x00-\x1f<>:"|?*]')


def _is_valid_http_url(url: str) -> bool:
    target = str(url or "").strip()
    if not target or any(ch in target for ch in ("\r", "\n")):
        return False
    parsed = urllib.parse.urlparse(target)
    return parsed.scheme.lower() in ("http", "https") and bool(parsed.netloc)


def _validate_http_url(url: str, label: str = "URL") -> str:
    target = str(url or "").strip()
    if not _is_valid_http_url(target):
        raise ValueError(f"非法的 {label}（仅允许 http/https 链接）：{url!r}")
    return target


def _sanitize_asset_filename(asset_name: str, download_url: str, version: str = "") -> str:
    """严格校验并提取安全的安装包文件名，防止路径穿越与 Windows/POSIX 分隔符注入。"""
    raw = str(asset_name or "").strip()
    if raw:
        parts = [p for p in re.split(r"[/\\]+", raw) if p]
        if (
            "/" in raw
            or "\\" in raw
            or raw in (".", "..")
            or len(parts) != 1
            or parts[0] in (".", "..")
            or _UNSAFE_FILENAME_CHARS_RE.search(raw)
        ):
            raise ValueError(f"非法的安装包文件名：{asset_name!r}")
        return raw

    parsed_path = urllib.parse.unquote(urllib.parse.urlparse(download_url).path or "")
    url_parts = [p for p in re.split(r"[/\\]+", parsed_path) if p]
    candidate = url_parts[-1].strip() if url_parts else ""
    if (
        not candidate
        or candidate in (".", "..")
        or _UNSAFE_FILENAME_CHARS_RE.search(candidate)
    ):
        safe_ver = re.sub(r"[^0-9A-Za-z._-]+", "_", str(version or "latest")).strip("._-") or "latest"
        candidate = f"{APP_NAME}_v{safe_ver}.exe"
    return candidate


def _http_get_bytes(url: str, *, timeout: int = 12, accept: str = "*/*") -> bytes:
    validated_url = _validate_http_url(url, "请求 URL")
    req = urllib.request.Request(
        validated_url,
        headers={
            "User-Agent": f"{APP_NAME}/{APP_VERSION}",
            "Accept": accept,
        },
        method="GET",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _http_get_json(url: str, *, timeout: int = 12) -> dict:
    raw = _http_get_bytes(url, timeout=timeout, accept="application/vnd.github+json, application/json")
    data = json.loads(raw.decode("utf-8"))
    if not isinstance(data, dict):
        raise ValueError("响应不是合法的 JSON 对象。")
    return data


def _extract_sha256_from_text(text: str, asset_name: str = "") -> str:
    """从 .sha256 文件或 Release 说明文本中提取 64 位 SHA-256 摘要。"""
    content = str(text or "")
    if not content:
        return ""
    if asset_name:
        target_name = os.path.basename(asset_name).lower()
        for line in content.splitlines():
            if target_name in line.lower():
                m = _SHA256_HEX_RE.search(line)
                if m:
                    return m.group(1).lower()
    # 优先匹配带 sha256 关键词的行
    for line in content.splitlines():
        if "sha256" in line.lower() or "sha-256" in line.lower():
            m = _SHA256_HEX_RE.search(line)
            if m:
                return m.group(1).lower()
    # 兼容标准 "<hex>  <filename>" 或裸 64 位 hex 文件
    lines = [ln.strip() for ln in content.splitlines() if ln.strip()]
    if len(lines) == 1:
        m = _SHA256_HEX_RE.search(lines[0])
        if m:
            return m.group(1).lower()
    for line in lines:
        if re.match(r"^[0-9a-fA-F]{64}(?:\s+\*?.*)?$", line):
            return line[:64].lower()
    return ""


def _pick_release_assets(assets: list[dict]) -> tuple[dict | None, dict | None, dict | None]:
    """从 GitHub Release assets 中筛选 Windows .exe、对应 .sha256 与 update-manifest.json。"""
    exe_assets = []
    sha_assets = []
    manifest_asset = None

    for asset in assets or []:
        if not isinstance(asset, dict):
            continue
        name = str(asset.get("name") or "")
        low = name.lower()
        if low == "update-manifest.json":
            manifest_asset = asset
        elif low.endswith(".exe"):
            exe_assets.append(asset)
        elif low.endswith(".sha256") or low.endswith(".sha256sum") or "sha256" in low:
            sha_assets.append(asset)

    exe_asset = None
    if exe_assets:
        exe_assets.sort(
            key=lambda a: (
                0 if APP_NAME.lower() in str(a.get("name") or "").lower() else 1,
                str(a.get("name") or "").lower(),
            )
        )
        exe_asset = exe_assets[0]

    sha_asset = None
    if sha_assets:
        exe_name_low = str((exe_asset or {}).get("name") or "").lower()
        for a in sha_assets:
            if exe_name_low and str(a.get("name") or "").lower().startswith(exe_name_low):
                sha_asset = a
                break
        if sha_asset is None:
            sha_asset = sha_assets[0]

    return exe_asset, sha_asset, manifest_asset


def _fetch_manifest_fallback(
    repo: str,
    current_version: str,
    mirror_prefix: str,
    timeout: int,
) -> UpdateInfo | None:
    """当 GitHub API 不可达或限流时，尝试直接读取 latest release 的 update-manifest.json。"""
    raw_url = f"https://github.com/{repo}/releases/latest/download/update-manifest.json"
    manifest_url = apply_mirror(raw_url, mirror_prefix)
    data = _http_get_json(manifest_url, timeout=timeout)

    remote_ver = str(data.get("version") or "").strip()
    tag = str(data.get("tag") or (f"v{remote_ver}" if remote_ver else "")).strip()
    version_candidate = remote_ver or tag.lstrip("vV")
    if not version_candidate or not is_newer_version(version_candidate, current_version):
        return None

    asset_name = str(data.get("asset_name") or "").strip()
    download_url = str(data.get("download_url") or "").strip()
    if not download_url and asset_name and tag:
        download_url = f"https://github.com/{repo}/releases/download/{tag}/{asset_name}"
    if download_url and not _is_valid_http_url(download_url):
        download_url = ""

    default_html_url = f"https://github.com/{repo}/releases/tag/{tag}" if tag else RELEASES_URL
    raw_html_url = str(data.get("html_url") or default_html_url).strip()
    html_url = raw_html_url if _is_valid_http_url(raw_html_url) else RELEASES_URL

    return UpdateInfo(
        version=version_candidate,
        tag_name=tag or f"v{version_candidate}",
        release_name=str(data.get("release_name") or tag or f"v{version_candidate}"),
        release_notes=str(data.get("release_notes") or ""),
        published_at=str(data.get("built_at") or data.get("published_at") or ""),
        html_url=html_url,
        download_url=download_url,
        asset_name=asset_name,
        asset_size=int(data.get("size", 0) or 0),
        sha256=str(data.get("sha256") or "").strip().lower(),
        is_frozen_exe=is_frozen_executable(),
    )


def check_for_updates(
    current_version: str = APP_VERSION,
    repo: str = GITHUB_REPO_SLUG,
    mirror_prefix: str = "",
    timeout: int = 12,
) -> UpdateInfo | None:
    """检查 GitHub Releases 最新版本；有新版本返回 UpdateInfo，已是最新返回 None。"""
    api_url = f"https://api.github.com/repos/{repo}/releases/latest"
    release_data = None
    api_error = None

    try:
        release_data = _http_get_json(api_url, timeout=timeout)
    except Exception as exc:
        api_error = exc

    if release_data is None:
        try:
            return _fetch_manifest_fallback(repo, current_version, mirror_prefix, timeout)
        except Exception as fallback_exc:
            raise RuntimeError(f"检查更新失败：{api_error or fallback_exc}") from (api_error or fallback_exc)

    tag_name = str(release_data.get("tag_name") or "").strip()
    version = tag_name.lstrip("vV") if tag_name else ""
    if not version or not is_newer_version(version, current_version):
        return None

    assets = release_data.get("assets") if isinstance(release_data.get("assets"), list) else []
    exe_asset, sha_asset, manifest_asset = _pick_release_assets(assets)

    asset_name = str((exe_asset or {}).get("name") or "")
    raw_download_url = str((exe_asset or {}).get("browser_download_url") or "").strip()
    download_url = raw_download_url if _is_valid_http_url(raw_download_url) else ""
    asset_size = int((exe_asset or {}).get("size", 0) or 0)
    release_notes = str(release_data.get("body") or "")

    sha256_hex = ""
    if sha_asset and sha_asset.get("browser_download_url"):
        try:
            sha_url = apply_mirror(str(sha_asset["browser_download_url"]), mirror_prefix)
            sha_text = _http_get_bytes(sha_url, timeout=timeout).decode("utf-8", errors="ignore")
            sha256_hex = _extract_sha256_from_text(sha_text, asset_name)
        except Exception:
            pass

    if not sha256_hex and manifest_asset and manifest_asset.get("browser_download_url"):
        try:
            mf_url = apply_mirror(str(manifest_asset["browser_download_url"]), mirror_prefix)
            mf_data = _http_get_json(mf_url, timeout=timeout)
            candidate_sha = str(mf_data.get("sha256") or "").strip().lower()
            if re.fullmatch(r"[0-9a-f]{64}", candidate_sha):
                sha256_hex = candidate_sha
        except Exception:
            pass

    if not sha256_hex:
        sha256_hex = _extract_sha256_from_text(release_notes, asset_name)

    raw_html_url = str(release_data.get("html_url") or RELEASES_URL).strip()
    html_url = raw_html_url if _is_valid_http_url(raw_html_url) else RELEASES_URL

    return UpdateInfo(
        version=version,
        tag_name=tag_name or f"v{version}",
        release_name=str(release_data.get("name") or tag_name or f"v{version}"),
        release_notes=release_notes,
        published_at=str(release_data.get("published_at") or ""),
        html_url=html_url,
        download_url=download_url,
        asset_name=asset_name,
        asset_size=asset_size,
        sha256=sha256_hex,
        is_frozen_exe=is_frozen_executable(),
    )


def download_update(
    update_info: UpdateInfo,
    dest_dir: str | None = None,
    mirror_prefix: str = "",
    progress_cb=None,
    cancel_check=None,
    timeout: int = 30,
) -> str:
    """流式下载更新安装包并校验 SHA-256（支持进度回调与取消检查）。

    若链接协议非法、文件名包含路径穿越或 SHA-256 不匹配，会立即拒绝并清理临时文件后抛出 ``ValueError``。
    """
    if not update_info or not update_info.download_url:
        raise ValueError("更新信息中缺少可用的下载链接。")

    raw_url = _validate_http_url(update_info.download_url, "下载链接")
    download_url = _validate_http_url(apply_mirror(raw_url, mirror_prefix), "下载链接")
    target_dir = os.path.abspath(
        dest_dir or os.path.join(tempfile.gettempdir(), f"{APP_NAME}_update")
    )

    safe_name = _sanitize_asset_filename(
        update_info.asset_name,
        download_url,
        update_info.version,
    )
    final_path = os.path.abspath(os.path.join(target_dir, safe_name))
    if os.path.commonpath([target_dir, final_path]) != target_dir or final_path == target_dir:
        raise ValueError(f"安装包路径超出目标目录范围：{safe_name!r}")

    os.makedirs(target_dir, exist_ok=True)
    part_path = f"{final_path}.part"

    req = urllib.request.Request(
        download_url,
        headers={"User-Agent": f"{APP_NAME}/{APP_VERSION}"},
        method="GET",
    )

    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            header_len = resp.headers.get("Content-Length")
            try:
                total = int(header_len) if header_len else int(update_info.asset_size or 0)
            except (TypeError, ValueError):
                total = int(update_info.asset_size or 0)

            downloaded = 0
            with open(part_path, "wb") as out_f:
                while True:
                    if cancel_check is not None and cancel_check():
                        raise InterruptedError("已取消下载更新。")
                    chunk = resp.read(65536)
                    if not chunk:
                        break
                    out_f.write(chunk)
                    downloaded += len(chunk)
                    if progress_cb is not None:
                        progress_cb(downloaded, total)

        expected_sha = str(update_info.sha256 or "").strip().lower()
        if expected_sha:
            if not verify_sha256(part_path, expected_sha):
                actual_sha = compute_sha256(part_path)
                try:
                    os.remove(part_path)
                except OSError:
                    pass
                raise ValueError(
                    f"安装包 SHA-256 校验失败：期望 {expected_sha}，实际 {actual_sha}"
                )

        os.replace(part_path, final_path)
        return final_path
    except Exception:
        try:
            if os.path.exists(part_path):
                os.remove(part_path)
        except OSError:
            pass
        raise


def _validate_bat_path(path: str, label: str) -> str:
    raw = str(path or "").strip()
    if not raw or _UNSAFE_BAT_PATH_RE.search(raw):
        raise ValueError(f"{label} 包含不安全的批处理字符：{path!r}")
    # 兼容在 Linux 测试环境中直接传入 Windows 盘符或 UNC 路径
    if re.match(r"^[a-zA-Z]:[\\/]", raw) or raw.startswith("\\\\"):
        return raw
    return os.path.abspath(raw)


def prepare_windows_self_update_script(
    new_exe_path: str,
    target_exe_path: str,
    current_pid: int,
) -> str:
    """生成安全的 Windows .bat 自更新脚本，等待旧进程退出、备份并替换 .exe，失败自动回滚。"""
    pid = int(current_pid)
    if pid <= 0:
        raise ValueError(f"无效的进程 PID：{current_pid!r}")

    src_exe = _validate_bat_path(new_exe_path, "new_exe_path")
    dst_exe = _validate_bat_path(target_exe_path, "target_exe_path")
    bak_exe = f"{dst_exe}.bak"

    script_lines = [
        "@echo off",
        "setlocal enableextensions",
        "chcp 65001 >nul",
        f'set "PID={pid}"',
        f'set "SRC={src_exe}"',
        f'set "DST={dst_exe}"',
        f'set "BAK={bak_exe}"',
        "set /a WAIT_COUNT=0",
        ":wait_exit",
        'tasklist /FI "PID eq %PID%" 2>nul | find "%PID%" >nul',
        "if not errorlevel 1 (",
        "  set /a WAIT_COUNT+=1",
        "  if %WAIT_COUNT% GEQ 30 goto do_replace",
        "  ping 127.0.0.1 -n 2 >nul",
        "  goto wait_exit",
        ")",
        ":do_replace",
        'if exist "%BAK%" del /f /q "%BAK%" >nul 2>&1',
        "set /a RETRY=0",
        ":backup_loop",
        'if exist "%DST%" (',
        '  move /y "%DST%" "%BAK%" >nul 2>&1',
        "  if errorlevel 1 (",
        "    set /a RETRY+=1",
        "    if %RETRY% LSS 10 (",
        "      ping 127.0.0.1 -n 2 >nul",
        "      goto backup_loop",
        "    )",
        "    goto cleanup_fail",
        "  )",
        ")",
        'move /y "%SRC%" "%DST%" >nul 2>&1',
        "if errorlevel 1 (",
        '  if exist "%BAK%" move /y "%BAK%" "%DST%" >nul 2>&1',
        "  goto cleanup_fail",
        ")",
        'start "" "%DST%"',
        "ping 127.0.0.1 -n 3 >nul",
        'if exist "%BAK%" del /f /q "%BAK%" >nul 2>&1',
        'del /f /q "%~f0" >nul 2>&1',
        "exit /b 0",
        ":cleanup_fail",
        'del /f /q "%~f0" >nul 2>&1',
        "exit /b 1",
    ]

    script_dir = tempfile.gettempdir()
    script_path = os.path.join(script_dir, f"srh_self_update_{pid}.bat")
    with open(script_path, "w", encoding="utf-8", newline="") as f:
        f.write("\r\n".join(script_lines) + "\r\n")
    return script_path


def launch_windows_self_update(
    new_exe_path: str,
    target_exe_path: str | None = None,
) -> str:
    """在 Windows 打包版本下启动独立批处理进程完成自更新（非 Windows/源码模式抛出明确提示）。"""
    if os.name != "nt":
        raise RuntimeError("自动覆盖更新仅支持 Windows 独立可执行版本，请手动下载安装包。")

    if target_exe_path is None:
        if not is_frozen_executable():
            raise RuntimeError("当前正以 Python 源码模式运行，请使用 git pull 或手动下载最新版本。")
        target_exe_path = os.path.abspath(sys.executable)

    if not new_exe_path or not os.path.isfile(new_exe_path):
        raise FileNotFoundError(f"未找到已下载的新版可执行文件：{new_exe_path}")

    script_path = prepare_windows_self_update_script(
        new_exe_path=new_exe_path,
        target_exe_path=target_exe_path,
        current_pid=os.getpid(),
    )

    creationflags = (
        getattr(subprocess, "DETACHED_PROCESS", 0)
        | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        | getattr(subprocess, "CREATE_NO_WINDOW", 0)
    )
    subprocess.Popen(
        ["cmd.exe", "/c", script_path],
        creationflags=creationflags,
        close_fds=True,
    )
    return script_path


__all__ = [
    "UpdateInfo",
    "apply_mirror",
    "check_for_updates",
    "compute_sha256",
    "download_update",
    "is_frozen_executable",
    "is_newer_version",
    "launch_windows_self_update",
    "parse_version",
    "prepare_windows_self_update_script",
    "verify_sha256",
]
