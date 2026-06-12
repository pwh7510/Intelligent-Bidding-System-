# AI 投标文书助手

基于 **Python + Tkinter** 的本地桌面应用，集成通义千问 / DeepSeek 等大模型 API，帮助快速完成投标文件的目录生成、正文撰写与 Word 导出。

> 数据全部保存在本机，不上传云端，适合涉密招标材料处理。

## 功能特性

- **本地文件库**：SQLite 管理上传文件元数据，支持情况说明编辑
- **多格式招标书解析**：DOCX、PDF、TXT；Windows 下可选读取 `.doc`
- **公司信息维护**：固定投标人信息，自动注入生成 Prompt
- **两阶段 AI 生成**：先自动生成章节目录，再生成完整投标正文
- **章节编辑**：增删改、排序、单章重生、内置/自定义模板库
- **Word 导出**：按常见标书版式（黑体章题、宋体正文、缩进行距）
- **多模型后端**：通义千问、DeepSeek（OpenAI 兼容接口）

## 项目结构

```
.
├── main.py                 # 程序入口
├── run.bat                 # Windows 一键安装依赖并启动
├── requirements.txt        # Python 依赖
├── config/                 # 配置示例
│   └── llm_backend_config.example.json
├── bid_app/                # 应用源码
│   ├── config.py           # 路径与常量
│   ├── database.py         # SQLite 文件库
│   ├── company.py          # 公司信息
│   ├── templates.py        # 模板库
│   ├── document_reader.py  # 招标文件解析
│   ├── document_export.py  # Word 导出排版
│   ├── llm_client.py       # 大模型 API
│   └── gui/
│       └── app.py          # Tkinter 主界面
├── data/                   # 运行时数据（git 忽略，首次运行自动创建）
│   └── qwen_bid_app/
└── docs/
    └── ARCHITECTURE.md     # 架构说明
```

## 环境要求

- Python 3.8+
- Windows 10/11（推荐；`.doc` 读取需安装 Microsoft Word）
- 通义千问或 DeepSeek 的 API Key

## 快速开始

### 1. 克隆仓库

```bash
git clone https://github.com/pwh7510/Intelligent-Bidding-System-.git
cd Intelligent-Bidding-System-
```

### 2. 安装依赖

```bash
pip install -r requirements.txt
```

或在 Windows 下双击运行：

```text
run.bat
```

### 3. 配置 API Key

**方式 A（推荐）**：启动程序 →「生成投标文件」→「后端模型设置」→ 选择提供商、模型，填写 API Key。

**方式 B**：复制配置示例并编辑：

```bash
mkdir -p data/qwen_bid_app
copy config\llm_backend_config.example.json data\qwen_bid_app\llm_backend_config.json
```

### 4. 启动

```bash
python main.py
```

## 使用流程

1. **公司固定信息**：填写投标人名称、地址、联系方式等
2. **本地数据库**：上传历史参考文件（可选）
3. **生成投标文件**：
   - 加载或粘贴招标文件内容
   - 点击「生成投标文件」（或先「自动生成目录」）
   - 预览、编辑各章内容
   - 「导出 DOCX」

## 技术栈

| 类别 | 技术 |
|------|------|
| 语言 | Python 3 |
| GUI | Tkinter / ttk |
| 数据库 | SQLite |
| 大模型 | REST API（OpenAI 兼容） |
| 文档 | python-docx、pypdf、pywin32 |

## 安全说明

- **请勿将含 API Key 的配置文件提交到 Git**（`data/` 已在 `.gitignore` 中）
- 若 Key 曾泄露，请立即在服务商控制台轮换

## 许可证

MIT License — 见 [LICENSE](LICENSE)

## 常见问题

**Q: 生成超时怎么办？**  
A: 在「后端模型设置」中将「读取超时」调至 600～900 秒。

**Q: 如何切换 DeepSeek？**  
A: 后端模型设置 → 提供商选 DeepSeek → 模型选 `deepseek-chat` → 填入 DeepSeek API Key。

**Q: 旧版 `qwen_bid_gui.py` 还能用吗？**  
A: 可以，该文件已改为兼容入口，内部调用 `main.py` 同款逻辑。
