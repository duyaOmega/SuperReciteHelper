#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build Windows single-file executable and generate release integrity metadata.

Outputs in `dist/` (or `--dist-dir`):
- `SuperReciteHelper_v<APP_VERSION>.exe`
- `SuperReciteHelper_v<APP_VERSION>.exe.sha256`  (`<hex>  <filename>`)
- `update-manifest.json`
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SPEC_PATH = REPO_ROOT / "packaging" / "SuperReciteHelper.spec"
DEFAULT_DIST_DIR = REPO_ROOT / "dist"
DEFAULT_WORK_DIR = REPO_ROOT / "build" / "pyinstaller"


def load_app_metadata(repo_root: Path = REPO_ROOT) -> tuple[str, str]:
    """Load APP_NAME and APP_VERSION from src/version.py without importing Qt."""
    version_file = repo_root / "src" / "version.py"
    if not version_file.is_file():
        raise FileNotFoundError(f"Missing version file: {version_file}")

    namespace: dict = {}
    exec(
        compile(version_file.read_text(encoding="utf-8"), str(version_file), "exec"),
        namespace,
    )
    app_name = str(namespace.get("APP_NAME") or "SuperReciteHelper").strip()
    app_version = str(namespace.get("APP_VERSION") or "").strip()
    if not app_version:
        raise ValueError(f"APP_VERSION not defined in {version_file}")
    return app_name, app_version


def compute_sha256(file_path: Path, chunk_size: int = 1024 * 1024) -> str:
    """Compute lowercase hexadecimal SHA-256 digest of a file."""
    hasher = hashlib.sha256()
    with file_path.open("rb") as fh:
        while True:
            chunk = fh.read(chunk_size)
            if not chunk:
                break
            hasher.update(chunk)
    return hasher.hexdigest()


def run_pyinstaller(
    spec_path: Path,
    dist_dir: Path,
    work_dir: Path,
    *,
    clean: bool = True,
) -> None:
    """Invoke PyInstaller using the active Python interpreter."""
    if not spec_path.is_file():
        raise FileNotFoundError(f"PyInstaller spec not found: {spec_path}")

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--distpath",
        str(dist_dir),
        "--workpath",
        str(work_dir),
    ]
    if clean:
        cmd.append("--clean")
    cmd.append(str(spec_path))

    print(f"[build] Running: {' '.join(cmd)}", flush=True)
    subprocess.run(cmd, cwd=str(REPO_ROOT), check=True)


def write_release_metadata(
    exe_path: Path,
    *,
    version: str,
    tag: str | None = None,
    built_at: str | None = None,
) -> tuple[Path, Path, dict]:
    """Generate `<exe_name>.sha256` and `update-manifest.json` alongside the executable."""
    if not exe_path.is_file():
        raise FileNotFoundError(f"Expected executable not found: {exe_path}")

    size = exe_path.stat().st_size
    if size <= 0:
        raise ValueError(f"Executable is empty: {exe_path}")

    sha256_hex = compute_sha256(exe_path)
    resolved_tag = (tag or "").strip() or f"v{version}"
    resolved_built_at = built_at or datetime.now(timezone.utc).strftime(
        "%Y-%m-%dT%H:%M:%SZ"
    )

    sha256_path = exe_path.parent / f"{exe_path.name}.sha256"
    sha256_path.write_text(
        f"{sha256_hex}  {exe_path.name}\n",
        encoding="utf-8",
        newline="\n",
    )

    manifest = {
        "version": version,
        "tag": resolved_tag,
        "asset_name": exe_path.name,
        "sha256": sha256_hex,
        "size": size,
        "built_at": resolved_built_at,
    }
    manifest_path = exe_path.parent / "update-manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    return sha256_path, manifest_path, manifest


def build_windows_release(
    *,
    dist_dir: Path = DEFAULT_DIST_DIR,
    work_dir: Path = DEFAULT_WORK_DIR,
    tag: str | None = None,
    clean: bool = True,
    skip_pyinstaller: bool = False,
) -> dict:
    """Build the Windows .exe and emit checksum and update manifest files."""
    app_name, app_version = load_app_metadata(REPO_ROOT)
    dist_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)

    if not skip_pyinstaller:
        run_pyinstaller(SPEC_PATH, dist_dir, work_dir, clean=clean)

    exe_name = f"{app_name}_v{app_version}.exe"
    exe_path = dist_dir / exe_name
    sha256_path, manifest_path, manifest = write_release_metadata(
        exe_path,
        version=app_version,
        tag=tag,
    )

    print(f"[build] Executable : {exe_path} ({manifest['size']:,} bytes)")
    print(f"[build] SHA-256    : {sha256_path} ({manifest['sha256']})")
    print(f"[build] Manifest   : {manifest_path}")
    return manifest


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build SuperReciteHelper Windows single-file executable and release metadata."
    )
    parser.add_argument(
        "--dist-dir",
        type=Path,
        default=DEFAULT_DIST_DIR,
        help="Output directory for built .exe, .sha256, and update-manifest.json (default: dist/).",
    )
    parser.add_argument(
        "--work-dir",
        type=Path,
        default=DEFAULT_WORK_DIR,
        help="PyInstaller build work directory (default: build/pyinstaller).",
    )
    parser.add_argument(
        "--tag",
        default=os.environ.get("RELEASE_TAG", ""),
        help="Git release tag recorded in update-manifest.json (default: v<APP_VERSION>).",
    )
    parser.add_argument(
        "--no-clean",
        action="store_true",
        help="Skip passing --clean to PyInstaller.",
    )
    parser.add_argument(
        "--skip-pyinstaller",
        action="store_true",
        help="Skip invoking PyInstaller and only generate .sha256 and update-manifest.json for an existing .exe.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    build_windows_release(
        dist_dir=args.dist_dir,
        work_dir=args.work_dir,
        tag=args.tag or None,
        clean=not args.no_clean,
        skip_pyinstaller=args.skip_pyinstaller,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
