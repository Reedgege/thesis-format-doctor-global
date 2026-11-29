# -*- coding: utf-8 -*-
"""本地用户设置的唯一读写入口（纯标准库，engine 与 ui 共用，不依赖 tkinter）。

落盘位置 ``~/.paperformatpro/settings.json``，可用环境变量 ``TFD_SETTINGS_FILE``
覆盖（测试隔离用）。v2.3.10 的重命名迁移逻辑从 ``ui/i18n.py`` 挪到这里，
两个调用方共用一份实现。

🔴 铁律：**合并写**。以前 ``save_lang()`` 是 ``{"lang": lang}`` 整体覆盖，
加了批注作者名之后，用户切一次语言就会把批注名抹掉。所有写入都必须先读旧值、
只改自己的键，再原子写回。任何异常都吞掉 —— 设置文件永远不能阻塞启动/修正。
"""

from __future__ import annotations

import json
import os
import shutil
from pathlib import Path

SETTINGS_FILE = Path.home() / ".paperformatpro" / "settings.json"
SETTINGS_FILE_LEGACY = Path.home() / ".thesis-format-doctor-global" / "settings.json"


def settings_file() -> Path:
    """实际设置文件路径（每次读 env，便于运行时切换 / 测试隔离）。"""
    env = os.environ.get("TFD_SETTINGS_FILE")
    if env:
        return Path(env)
    if not SETTINGS_FILE.exists() and SETTINGS_FILE_LEGACY.exists():
        try:
            SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(SETTINGS_FILE_LEGACY, SETTINGS_FILE)
        except Exception:
            return SETTINGS_FILE_LEGACY
    return SETTINGS_FILE


def load_settings() -> dict:
    """读全部设置；文件缺失 / 损坏一律返回空 dict（绝不抛异常）。"""
    try:
        f = settings_file()
        if f.is_file():
            raw = json.loads(f.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                return raw
    except Exception:
        pass
    return {}


def get_setting(key: str, default=None):
    """读单个键；任何异常回退 default。"""
    try:
        return load_settings().get(key, default)
    except Exception:
        return default


def update_setting(key: str, value) -> bool:
    """合并写一个键（保留其他键），原子替换；失败返回 False。"""
    try:
        f = settings_file()
        f.parent.mkdir(parents=True, exist_ok=True)
        data = load_settings()
        data[key] = value
        tmp = f.with_name(f.name + ".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        os.replace(str(tmp), str(f))
        return True
    except Exception:
        return False
