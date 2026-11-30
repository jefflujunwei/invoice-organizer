from __future__ import annotations

import json
import os
from typing import Any, Dict

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOCAL_CONFIG_PATH = os.path.join(BASE_DIR, "config.local.json")

DEFAULT_CONFIG: Dict[str, Any] = {
    "title": "差旅费报销单",
    "department": "",
    "person_name": "",
    "reason": "差旅报销",
    "excel_prefix": "差旅费报销单",
    "home_city": "上海",
    "demo_path": "",
}


def load_local_config() -> Dict[str, Any]:
    cfg = dict(DEFAULT_CONFIG)
    if os.path.isfile(LOCAL_CONFIG_PATH):
        try:
            with open(LOCAL_CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                for k in DEFAULT_CONFIG:
                    if k in data and data[k] is not None:
                        cfg[k] = str(data[k])
        except Exception:
            pass
    return cfg
