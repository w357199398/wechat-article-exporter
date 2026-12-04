# -*- coding: utf-8 -*-
"""统一配置导出目录；默认直接保存到桌面，可在 config.json 中修改。"""

from __future__ import annotations

import json
import os
from pathlib import Path

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
CONFIG_FILE = ROOT / "config.json"


def load_config() -> dict:
    try:
        data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _resolve_dir(raw: str, fallback: Path) -> Path:
    raw = str(raw or "").strip()
    if not raw:
        path = fallback
    else:
        path = Path(os.path.expandvars(os.path.expanduser(raw)))
        if not path.is_absolute():
            path = ROOT / path
        path = path.resolve()
    try:
        path.mkdir(parents=True, exist_ok=True)
    except Exception:
        return fallback
    return path


def load_output_dir(config: dict | None = None) -> Path:
    config = load_config() if config is None else config
    fallback = (Path.home() / "Desktop").resolve()
    return _resolve_dir(config.get("output_dir", ""), fallback)


def load_txt_output_dir(config: dict | None = None) -> Path:
    """TXT 目录可单独配置；留空则与 Word 输出目录相同。"""
    config = load_config() if config is None else config
    return _resolve_dir(config.get("txt_output_dir", ""), OUTPUT_DIR)


OUTPUT_DIR = load_output_dir()
TXT_OUTPUT_DIR = load_txt_output_dir()
