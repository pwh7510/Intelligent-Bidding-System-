# -*- coding: utf-8 -*-
"""一次性脚本：从 qwen_bid_gui.py 提取 App 类到 bid_app/gui/app.py。"""
from __future__ import annotations

from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "qwen_bid_gui.py"
OUT = ROOT / "bid_app" / "gui" / "app.py"

GUI_HEADER = '''# -*- coding: utf-8 -*-
"""
投标助手主窗口（Tkinter GUI）。

包含：本地文件库、公司信息、招标文件导入、章节目录编辑、
大模型两阶段生成、模板库、Word 导出等界面逻辑。
长耗时 API 调用通过后台线程 + after 轮询，避免阻塞主线程。
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sqlite3
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk

from bid_app.company import (
    load_company_info,
    migrate_legacy_company_info,
    save_company_info,
)
from bid_app.config import (
    BACKEND_LLM_CONFIG_PATH,
    DB_PATH,
    FILES_DIR,
    LLM_PROVIDERS,
    TEMPLATE_CATEGORIES,
    ensure_dirs,
)
from bid_app.database import LocalDB
from bid_app.document_export import (
    append_chapter_body_to_doc,
    configure_bid_document,
    add_chapter_title_paragraph,
    strip_leading_chapter_title,
)
from bid_app.document_reader import read_text_from_file
from bid_app.llm_client import (
    generate_bid_content,
    generate_chapter_directory,
    load_llm_backend_config,
    regenerate_single_chapter,
    test_llm_connectivity,
)
from bid_app.templates import load_template_library, save_template_library


'''


def main() -> None:
    lines = SRC.read_text(encoding="utf-8").splitlines()
    app_lines = lines[885:2334]  # class App ... until before def main

    # 替换旧函数名为新模块 API
    replacements = [
        ("load_qwen_backend_config", "load_llm_backend_config"),
        ("BACKEND_QWEN_CONFIG_PATH", "BACKEND_LLM_CONFIG_PATH"),
        ("call_qwen_api", "generate_bid_content"),
        ("call_qwen_single_chapter", "regenerate_single_chapter"),
        ("call_qwen_generate_chapter_directory", "generate_chapter_directory"),
        ("test_qwen_connectivity", "test_llm_connectivity"),
        ("_docx_configure_bid_document", "configure_bid_document"),
        ("_docx_strip_leading_chapter_title", "strip_leading_chapter_title"),
        ("_docx_add_chapter_title_paragraph", "add_chapter_title_paragraph"),
        ("_docx_append_chapter_body", "append_chapter_body_to_doc"),
    ]
    body = "\n".join(app_lines)
    for old, new in replacements:
        body = body.replace(old, new)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(GUI_HEADER + body + "\n", encoding="utf-8")
    print(f"Wrote {OUT} ({len(body.splitlines())} lines)")


if __name__ == "__main__":
    main()
