#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""通用路径与缓存目录工具（无导入期文件系统副作用）。"""

import os
from pathlib import Path

APP_NAME = 'SuperReciteHelper'
BASE_DIR = Path(__file__).resolve().parent.parent.parent


def get_app_storage_dir(*, create: bool = False) -> Path:
    """返回跨平台用户应用数据目录。

    - Windows: %APPDATA%/SuperReciteHelper
    - POSIX:   ~/.local/share/SuperReciteHelper
    """
    if os.name == 'nt':
        base = Path(os.getenv('APPDATA') or Path.home())
    else:
        base = Path.home() / '.local' / 'share'
    storage_dir = base / APP_NAME
    if create:
        storage_dir.mkdir(parents=True, exist_ok=True)
    return storage_dir


def get_cache_dir(*, create: bool = True) -> Path:
    """惰性获取缓存目录，避免导入期写入只读安装目录或污染仓库。"""
    cache_dir = get_app_storage_dir(create=False) / 'cache'
    if create:
        cache_dir.mkdir(parents=True, exist_ok=True)
    return cache_dir


# 向后兼容的 Path 常量（仅定义路径，不在导入时创建目录）
CACHE_DIR = get_cache_dir(create=False)