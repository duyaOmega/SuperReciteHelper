# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller single-file Windows spec for SuperReciteHelper."""

import os
import sys
from pathlib import Path


def _load_app_metadata(repo_root: Path) -> tuple[str, str]:
    """Read APP_NAME and APP_VERSION from src/version.py without importing Qt."""
    version_file = repo_root / "src" / "version.py"
    namespace: dict = {}
    if version_file.is_file():
        exec(
            compile(version_file.read_text(encoding="utf-8"), str(version_file), "exec"),
            namespace,
        )
    app_name = str(namespace.get("APP_NAME") or "SuperReciteHelper")
    app_version = str(
        namespace.get("APP_VERSION") or os.environ.get("SRH_VERSION", "6.0.0")
    )
    return app_name, app_version


REPO_ROOT = Path(SPECPATH).resolve().parent
APP_NAME, APP_VERSION = _load_app_metadata(REPO_ROOT)
EXE_NAME = f"{APP_NAME}_v{APP_VERSION}"

ICON_FILE = REPO_ROOT / "assets" / "icon.ico"
ICON_PATH = str(ICON_FILE) if ICON_FILE.is_file() else None

DATAS: list[tuple[str, str]] = []
ASSETS_DIR = REPO_ROOT / "assets"
if ASSETS_DIR.is_dir() and any(ASSETS_DIR.iterdir()):
    DATAS.append((str(ASSETS_DIR), "assets"))

HIDDEN_IMPORTS = [
    "pypdf",
    # Explicitly list PEP 562 lazily exported UI & core modules so PyInstaller
    # never misses dynamically imported submodules.
    "src.version",
    "src.core.parser",
    "src.core.llm_parser",
    "src.core.question",
    "src.core.question_bank",
    "src.core.session",
    "src.core.updater",
    "src.utils.common",
    "src.ui.theme",
    "src.ui.theme_tokens",
    "src.ui.ui_pyqt",
    "src.ui.ui_pyqt_dialogs",
    "src.ui.ui_import_dialog",
    "src.ui.ui_settings_dialog",
    "src.ui.ui_update_dialog",
]
if sys.platform == "win32":
    # Optional legacy .doc Word COM support when pywin32 is installed on Windows.
    for mod_name in ("win32com", "win32com.client", "pythoncom", "pywintypes"):
        try:
            __import__(mod_name)
        except Exception:
            pass
        else:
            HIDDEN_IMPORTS.append(mod_name)

EXCLUDES = [
    "tkinter",
    "_tkinter",
    "pytest",
    # Exclude bloated unused Qt6 modules to keep the single-file .exe lean.
    "PyQt6.QtWebEngine",
    "PyQt6.QtWebEngineCore",
    "PyQt6.QtWebEngineWidgets",
    "PyQt6.QtWebChannel",
    "PyQt6.QtWebSockets",
    "PyQt6.Qt3DCore",
    "PyQt6.Qt3DRender",
    "PyQt6.Qt3DInput",
    "PyQt6.Qt3DLogic",
    "PyQt6.Qt3DExtras",
    "PyQt6.Qt3DAnimation",
    "PyQt6.QtMultimedia",
    "PyQt6.QtMultimediaWidgets",
    "PyQt6.QtSpatialAudio",
    "PyQt6.QtSql",
    "PyQt6.QtQml",
    "PyQt6.QtQuick",
    "PyQt6.QtQuickWidgets",
    "PyQt6.QtQuick3D",
    "PyQt6.QtDesigner",
    "PyQt6.QtHelp",
    "PyQt6.QtBluetooth",
    "PyQt6.QtNfc",
    "PyQt6.QtPositioning",
    "PyQt6.QtSensors",
    "PyQt6.QtSerialPort",
    "PyQt6.QtTest",
    "PyQt6.QtRemoteObjects",
    "PyQt6.QtTextToSpeech",
    "PyQt6.QtPdf",
    "PyQt6.QtPdfWidgets",
]

PRUNED_QT_BINARY_PREFIXES = (
    "qt6webengine",
    "qt6webchannel",
    "qt6websockets",
    "qt63d",
    "qt6multimedia",
    "qt6spatialaudio",
    "qt6sql",
    "qt6qml",
    "qt6quick",
    "qt6designer",
    "qt6help",
    "qt6bluetooth",
    "qt6nfc",
    "qt6positioning",
    "qt6sensors",
    "qt6serialport",
    "qt6test",
    "qt6remoteobjects",
    "qt6texttospeech",
    "qt6pdf",
)


def _keep_binary(entry) -> bool:
    name = entry[0].replace("\\", "/").rsplit("/", 1)[-1].lower()
    return not any(name.startswith(prefix) for prefix in PRUNED_QT_BINARY_PREFIXES)


a = Analysis(
    [str(REPO_ROOT / "main.py")],
    pathex=[str(REPO_ROOT)],
    binaries=[],
    datas=DATAS,
    hiddenimports=HIDDEN_IMPORTS,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=0,
)

a.binaries[:] = [entry for entry in a.binaries if _keep_binary(entry)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=EXE_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=ICON_PATH,
)
