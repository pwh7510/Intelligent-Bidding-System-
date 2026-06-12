# -*- coding: utf-8 -*-
"""
应用路径、大模型后端定义与运行时目录初始化。

数据目录默认位于项目根目录下的 data/qwen_bid_app/（保留旧路径以兼容已有用户数据）。
"""

from __future__ import annotations

import ctypes
import sys
from pathlib import Path

# 项目根目录（main.py 所在目录）
APP_ROOT = Path(__file__).resolve().parent.parent

# 本地数据目录（SQLite、上传文件、JSON 配置）
DATA_DIR = APP_ROOT / "data" / "qwen_bid_app"
FILES_DIR = DATA_DIR / "files"
DB_PATH = DATA_DIR / "app.db"
COMPANY_INFO_PATH = DATA_DIR / "company_info.json"
TEMPLATE_LIBRARY_PATH = DATA_DIR / "template_library.json"

# 大模型后端配置（新文件名）；旧版 qwen_backend_config.json 仍会自动读取
BACKEND_LLM_CONFIG_PATH = DATA_DIR / "llm_backend_config.json"
LEGACY_BACKEND_CONFIG_PATH = DATA_DIR / "qwen_backend_config.json"

# 支持的大模型后端（OpenAI 兼容 /v1/chat/completions）
LLM_PROVIDERS: dict[str, dict] = {
    "qwen": {
        "label": "通义千问（阿里云 DashScope）",
        "base_url": "https://dashscope.aliyuncs.com/compatible-mode/v1",
        "env_key": "QWEN_API_KEY",
        "default_model": "qwen-plus",
        "models": ["qwen-plus", "qwen-max", "qwen-turbo"],
    },
    "deepseek": {
        "label": "DeepSeek",
        "base_url": "https://api.deepseek.com",
        "env_key": "DEEPSEEK_API_KEY",
        "default_model": "deepseek-chat",
        "models": ["deepseek-chat", "deepseek-reasoner"],
    },
}

TEMPLATE_CATEGORIES = ["全部", "商务", "技术", "资质", "通用"]


def ensure_dirs() -> None:
    """创建数据目录与文件仓库目录（若不存在）。"""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    FILES_DIR.mkdir(parents=True, exist_ok=True)


def enable_windows_dpi_awareness() -> None:
    """Windows 高分屏 DPI 适配，避免界面模糊。"""
    if not sys.platform.startswith("win"):
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
