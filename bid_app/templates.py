# -*- coding: utf-8 -*-
"""投标模板库：内置模板 + 用户自定义模板的读写。"""

from __future__ import annotations

import json

from bid_app.config import TEMPLATE_CATEGORIES, TEMPLATE_LIBRARY_PATH
from bid_app.constants import BUILTIN_TEMPLATE_CATEGORY, BUILTIN_TEMPLATE_LIBRARY


def load_template_library() -> tuple[dict[str, str], dict[str, str]]:
    """合并内置模板与用户 JSON 中的自定义模板。"""
    lib = dict(BUILTIN_TEMPLATE_LIBRARY)
    cats = dict(BUILTIN_TEMPLATE_CATEGORY)
    if not TEMPLATE_LIBRARY_PATH.exists():
        return lib, cats
    try:
        data = json.loads(TEMPLATE_LIBRARY_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            for k, v in data.items():
                if not isinstance(k, str):
                    continue
                name = k.strip()
                if not name:
                    continue
                if isinstance(v, str) and v.strip():
                    lib[name] = v.strip()
                    cats[name] = "通用"
                elif isinstance(v, dict):
                    content = str(v.get("content", "")).strip()
                    category = str(v.get("category", "通用")).strip() or "通用"
                    if content:
                        lib[name] = content
                        cats[name] = (
                            category if category in TEMPLATE_CATEGORIES else "通用"
                        )
    except Exception:
        pass
    return lib, cats


def save_template_library(data: dict[str, str], categories: dict[str, str]) -> None:
    """保存用户自定义模板（不含内置模板覆盖逻辑，按名称全量写入）。"""
    clean: dict[str, dict[str, str]] = {}
    for k, v in data.items():
        if not (isinstance(k, str) and isinstance(v, str) and k.strip() and v.strip()):
            continue
        name = k.strip()
        category = str(categories.get(name, "通用")).strip() or "通用"
        if category not in TEMPLATE_CATEGORIES:
            category = "通用"
        clean[name] = {"category": category, "content": v.strip()}
    TEMPLATE_LIBRARY_PATH.write_text(
        json.dumps(clean, ensure_ascii=False, indent=2), encoding="utf-8"
    )
