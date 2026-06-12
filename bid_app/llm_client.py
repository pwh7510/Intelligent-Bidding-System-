# -*- coding: utf-8 -*-
"""
大模型 API 客户端（OpenAI 兼容 Chat Completions）。

支持通义千问、DeepSeek 等多后端；含超时、重试与连通性测试。
"""

from __future__ import annotations

import json
import os
from typing import Any, List

from bid_app.config import (
    BACKEND_LLM_CONFIG_PATH,
    LEGACY_BACKEND_CONFIG_PATH,
    LLM_PROVIDERS,
)


def llm_http_timeout(cfg: dict[str, Any]) -> tuple[int, int]:
    """返回 (连接超时秒, 读取超时秒)。"""
    connect = max(5, int(cfg.get("timeout_connect_seconds", 30)))
    read = max(60, int(cfg.get("timeout_seconds", 600)))
    return (connect, read)


def _resolve_config_path() -> Any:
    """优先新配置文件，否则回退旧版 qwen_backend_config.json。"""
    if BACKEND_LLM_CONFIG_PATH.exists():
        return BACKEND_LLM_CONFIG_PATH
    if LEGACY_BACKEND_CONFIG_PATH.exists():
        return LEGACY_BACKEND_CONFIG_PATH
    return BACKEND_LLM_CONFIG_PATH


def load_llm_backend_config() -> dict[str, Any]:
    """
    加载大模型后端配置。

    字段：provider, api_key, model, timeout_seconds, timeout_connect_seconds, max_retries
    API Key 也可通过环境变量 QWEN_API_KEY / DEEPSEEK_API_KEY 注入。
    """
    provider = "qwen"
    prov = LLM_PROVIDERS[provider]
    default_cfg: dict[str, Any] = {
        "provider": provider,
        "api_key": os.getenv(prov["env_key"], "").strip(),
        "model": os.getenv("QWEN_MODEL", prov["default_model"]).strip()
        or prov["default_model"],
        "timeout_seconds": 600,
        "timeout_connect_seconds": 30,
        "max_retries": 3,
    }

    cfg_path = _resolve_config_path()
    if cfg_path.exists():
        try:
            data = json.loads(cfg_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                if str(data.get("provider", "")).strip() in LLM_PROVIDERS:
                    default_cfg["provider"] = str(data["provider"]).strip()
                    prov = LLM_PROVIDERS[default_cfg["provider"]]

                default_cfg["api_key"] = str(
                    data.get("api_key", default_cfg["api_key"])
                ).strip()
                default_cfg["model"] = (
                    str(data.get("model", default_cfg["model"])).strip()
                    or prov["default_model"]
                )
                for key, default in (
                    ("timeout_seconds", 600),
                    ("timeout_connect_seconds", 30),
                    ("max_retries", 3),
                ):
                    try:
                        default_cfg[key] = int(data.get(key, default))
                    except Exception:
                        pass
        except Exception:
            pass

    # 若 JSON 未填 Key，尝试读取当前 provider 对应的环境变量
    if not default_cfg["api_key"]:
        prov = LLM_PROVIDERS.get(default_cfg["provider"], LLM_PROVIDERS["qwen"])
        default_cfg["api_key"] = os.getenv(prov["env_key"], "").strip()

    if not default_cfg["api_key"]:
        raise RuntimeError(
            "未配置大模型 API Key。请复制 config/llm_backend_config.example.json "
            f"到 {BACKEND_LLM_CONFIG_PATH} 并填写 api_key，或在界面「后端模型设置」中配置。"
        )
    return default_cfg


def _chat_url(cfg: dict[str, Any]) -> str:
    provider = cfg.get("provider", "qwen")
    prov = LLM_PROVIDERS.get(provider, LLM_PROVIDERS["qwen"])
    base = str(prov["base_url"]).rstrip("/")
    return f"{base}/chat/completions"


def _post_chat(
    cfg: dict[str, Any],
    messages: list[dict[str, str]],
    temperature: float,
    *,
    max_retries: int | None = None,
) -> str:
    """底层 Chat Completions 请求，带重试。"""
    try:
        import requests  # type: ignore
    except Exception:
        raise RuntimeError("缺少依赖 requests，请运行：pip install -r requirements.txt")

    url = _chat_url(cfg)
    headers = {
        "Authorization": f"Bearer {cfg['api_key']}",
        "Content-Type": "application/json",
    }
    payload = {
        "model": cfg["model"],
        "messages": messages,
        "temperature": temperature,
    }
    http_timeout = llm_http_timeout(cfg)
    retries = max(1, int(max_retries or cfg.get("max_retries", 3)))
    last_error = ""

    for _ in range(retries):
        try:
            resp = requests.post(
                url, headers=headers, data=json.dumps(payload), timeout=http_timeout
            )
            if resp.status_code >= 400:
                last_error = f"HTTP {resp.status_code}: {resp.text}"
                continue
            data = resp.json()
            content = data.get("choices", [{}])[0].get("message", {}).get("content", "")
            if content:
                return str(content).strip()
            last_error = f"返回格式异常: {data}"
        except Exception as e:
            last_error = str(e)

    hint = (
        f"若提示 Read timed out，请在 {BACKEND_LLM_CONFIG_PATH} "
        "中增大 timeout_seconds（建议 600～900）。"
    )
    raise RuntimeError(f"调用失败（已重试{retries}次）：{last_error}\n\n{hint}")


def generate_bid_content(
    tender_text: str,
    new_requirements: str,
    company_info_text: str,
    chapter_titles: List[str],
    chapter_requirements_text: str,
) -> str:
    """阶段二：按章节目录生成完整投标正文。"""
    cfg = load_llm_backend_config()
    system_prompt = (
        "你是一个专业投标文件撰写助手。请基于招标文件与提供的历史资料，"
        "输出结构化、可直接用于投标的中文草稿，按章节分层，内容准确，不编造资质。"
    )
    user_prompt = (
        f"【公司固定信息】\n{company_info_text or '无'}\n\n"
        f"【新的要求】\n{new_requirements or '无'}\n\n"
        f"【招标文件内容】\n{tender_text}\n\n"
        f"【目标章节顺序】\n{chr(10).join(chapter_titles) or '第一章 商务部分'}\n\n"
        f"【章节目录与编写要求】\n{chapter_requirements_text or '无'}\n\n"
        "请根据招标文件要求，结合公司固定信息，输出完整投标文件内容。"
        "必须逐章输出，章节标题必须与“目标章节顺序”完全一致，顺序也必须一致。"
        "每章标题单独一行，紧接该章正文；不得遗漏章节，不得输出与目录无关章节。"
        "内容要体现合规性、可执行性和可落地性，避免空话。"
    )
    return _post_chat(
        cfg,
        [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
    )


def regenerate_single_chapter(
    tender_text: str,
    new_requirements: str,
    company_info_text: str,
    chapter_titles: List[str],
    chapter_title: str,
    chapter_requirement: str,
) -> str:
    """单章重新生成。"""
    cfg = load_llm_backend_config()
    user_prompt = (
        f"【公司固定信息】\n{company_info_text or '无'}\n\n"
        f"【新的要求】\n{new_requirements or '无'}\n\n"
        f"【招标文件内容】\n{tender_text}\n\n"
        f"【完整章节目录】\n{chr(10).join(chapter_titles) or chapter_title}\n\n"
        f"【目标章节】\n{chapter_title}\n\n"
        f"【本章要求】\n{chapter_requirement or '按招标文件要求撰写'}\n\n"
        "请只输出该章节正文内容，不要输出其他章节标题，不要输出额外解释。"
        "请严格围绕目标章节在完整目录中的定位来写，内容需贴合招标文件并结合公司信息，避免空泛。"
    )
    return _post_chat(
        cfg,
        [
            {"role": "system", "content": "你是专业投标文件撰写助手。"},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
    )


def generate_chapter_directory(tender_text: str) -> List[str]:
    """阶段一：根据招标文件生成章节目录列表。"""
    cfg = load_llm_backend_config()
    prompt = (
        "请根据以下招标文件内容，生成一个完整的投标文件章节目录。\n"
        "要求：\n"
        "1) 仅返回章节目录，不要返回解释；\n"
        "2) 每行一个章节，格式必须是“第X章 标题”；\n"
        "3) X 使用中文序号（如 一、二、三）；\n"
        "4) 至少输出8章，最多输出20章。\n\n"
        f"【招标文件内容】\n{tender_text}"
    )
    text = _post_chat(
        cfg,
        [
            {"role": "system", "content": "你是专业投标文件结构设计助手。"},
            {"role": "user", "content": prompt},
        ],
        temperature=0.2,
        max_retries=1,
    )
    lines: List[str] = []
    for ln in text.splitlines():
        s = ln.strip().lstrip("-").lstrip("•").strip()
        if s and "章" in s:
            lines.append(s)
    if not lines:
        raise RuntimeError("目录生成失败：未解析到章节行")
    return lines


def test_llm_connectivity() -> str:
    """发送短请求验证 API 连通性。"""
    cfg = load_llm_backend_config()
    return _post_chat(
        cfg,
        [{"role": "user", "content": "回复：连接测试成功"}],
        temperature=0.0,
        max_retries=1,
    ) or "连接成功"


# 兼容旧代码中的函数名
load_qwen_backend_config = load_llm_backend_config
call_qwen_api = generate_bid_content
call_qwen_single_chapter = regenerate_single_chapter
call_qwen_generate_chapter_directory = generate_chapter_directory
test_qwen_connectivity = test_llm_connectivity
