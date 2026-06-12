# -*- coding: utf-8 -*-
"""公司固定信息的加载、保存与旧版数据迁移。"""

from __future__ import annotations

import json
import re
from typing import Any

from bid_app.config import COMPANY_INFO_PATH


def load_company_info() -> dict[str, Any]:
    """从 JSON 读取公司信息；文件不存在时返回空字段默认值。"""
    default_info = {
        "company_name": "",
        "bidder_name": "",
        "address": "",
        "contact_name": "",
        "contact_phone": "",
        "postal_code": "",
        "license_info": "",
        "extra_notes": "",
    }
    if not COMPANY_INFO_PATH.exists():
        return default_info
    try:
        data = json.loads(COMPANY_INFO_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            default_info.update(data)
    except Exception:
        pass
    return default_info


def save_company_info(data: dict[str, Any]) -> None:
    """持久化公司信息到 JSON。"""
    COMPANY_INFO_PATH.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def migrate_legacy_company_info(data: dict[str, Any]) -> dict[str, Any]:
    """把旧版「补充说明」中的结构化信息迁移到独立字段。"""
    out = dict(data)
    extra = str(out.get("extra_notes", "") or "").strip()
    if not extra:
        return out

    def pick(pattern: str) -> str:
        m = re.search(pattern, extra, flags=re.IGNORECASE)
        return m.group(1).strip() if m else ""

    bidder = pick(r"投\s*标\s*人\s*[：:]\s*(.+)")
    address = pick(r"单位地址\s*[：:]\s*(.+)")
    postal = pick(r"邮政编码\s*[：:]\s*([0-9]{6})")
    phone = pick(r"(?:联系电话|电话)\s*[：:]\s*([0-9\-+ ]+)")

    touched = False
    if bidder and not str(out.get("bidder_name", "")).strip():
        out["bidder_name"] = bidder
        touched = True
    if address and not str(out.get("address", "")).strip():
        out["address"] = address
        touched = True
    if postal and not str(out.get("postal_code", "")).strip():
        out["postal_code"] = postal
        touched = True
    if phone and not str(out.get("contact_phone", "")).strip():
        out["contact_phone"] = phone.strip()
        touched = True

    if touched:
        out["extra_notes"] = ""
    return out
