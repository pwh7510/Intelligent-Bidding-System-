# 请将本文件复制到 data/qwen_bid_app/llm_backend_config.json 并填写 api_key

provider 可选值：
  - qwen      通义千问（阿里云 DashScope）
  - deepseek  DeepSeek

DeepSeek 示例：
{
  "provider": "deepseek",
  "api_key": "sk-xxxxxxxx",
  "model": "deepseek-chat",
  "timeout_connect_seconds": 30,
  "timeout_seconds": 600,
  "max_retries": 3
}

也可在程序界面「后端模型设置」中配置，无需手动编辑 JSON。

环境变量（可选）：
  QWEN_API_KEY / DEEPSEEK_API_KEY
