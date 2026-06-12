# 架构说明

## 总体架构

```
┌─────────────────────────────────────────────────────────┐
│                    Tkinter GUI (app.py)                  │
│  文件库 Tab │ 公司信息 Tab │ 投标生成 Tab                  │
└─────────────┬───────────────────────┬───────────────────┘
              │                       │
    ┌─────────▼─────────┐   ┌─────────▼─────────┐
    │  database.py      │   │  llm_client.py    │
    │  SQLite 元数据     │   │  Chat Completions│
    └─────────┬─────────┘   └─────────┬─────────┘
              │                       │
    ┌─────────▼─────────┐   ┌─────────▼─────────┐
    │  本地 files/ 目录  │   │  Qwen / DeepSeek  │
    └───────────────────┘   └───────────────────┘
```

## 模块职责

| 模块 | 职责 |
|------|------|
| `config.py` | 路径、LLM 提供商定义、目录初始化 |
| `database.py` | 文件元数据 CRUD |
| `company.py` | 公司固定信息 JSON 读写 |
| `templates.py` | 内置 + 用户模板库 |
| `document_reader.py` | 招标书多格式文本提取 |
| `document_export.py` | 投标 Word 排版导出 |
| `llm_client.py` | Prompt 组装、API 调用、重试 |
| `gui/app.py` | 界面与业务流程编排 |

## 投标生成流程（两阶段）

```mermaid
sequenceDiagram
    participant U as 用户
    participant G as GUI
    participant L as LLM Client

    U->>G: 加载招标文件 + 公司信息
    G->>L: generate_chapter_directory()
    L-->>G: 章节目录列表
    G->>L: generate_bid_content()
    L-->>G: 完整正文
    G->>G: 按标题解析到各章
    U->>G: 编辑 / 单章重生 / 导出 DOCX
```

## 并发模型

长耗时 LLM 请求在 **daemon 线程** 中执行，主线程通过 `after(120ms)` 轮询线程状态，避免 Tkinter 界面卡死。

## 配置与数据

| 路径 | 说明 |
|------|------|
| `data/qwen_bid_app/app.db` | SQLite 数据库 |
| `data/qwen_bid_app/files/` | 上传文件实体 |
| `data/qwen_bid_app/company_info.json` | 公司信息 |
| `data/qwen_bid_app/template_library.json` | 用户自定义模板 |
| `data/qwen_bid_app/llm_backend_config.json` | 大模型配置 |

旧版配置文件 `qwen_backend_config.json` 仍会自动识别。

## 扩展新模型提供商

在 `bid_app/config.py` 的 `LLM_PROVIDERS` 中增加条目即可，需满足 OpenAI 兼容的 `/v1/chat/completions` 接口。

```python
"openai": {
    "label": "OpenAI",
    "base_url": "https://api.openai.com/v1",
    "env_key": "OPENAI_API_KEY",
    "default_model": "gpt-4o-mini",
    "models": ["gpt-4o-mini", "gpt-4o"],
},
```
