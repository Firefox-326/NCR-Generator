# deepseek_client.py
"""DeepSeek API 客户端 — 统一的同步调用封装"""

from openai import OpenAI
from config import DEEPSEEK_API_KEY, DEEPSEEK_BASE_URL, DEFAULT_MODEL

# 客户端延迟初始化（避免缺失 API Key 时在导入阶段就崩溃）
_client = None


def _get_client() -> OpenAI:
    """获取全局单例客户端，首次调用时根据环境变量创建。"""
    global _client
    if _client is None:
        if not DEEPSEEK_API_KEY:
            raise ValueError(
                "请设置环境变量 DEEPSEEK_API_KEY 才能使用 AI 文本功能"
                "（翻译 / 润色 / Excel 通用解析）"
            )
        _client = OpenAI(
            api_key=DEEPSEEK_API_KEY,
            base_url=DEEPSEEK_BASE_URL,
            timeout=90.0,       # 单次请求超时 90 秒，避免长时间卡死
            max_retries=1,      # 最多重试 1 次
        )
    # 注意：return 必须在 if 之外，否则第二次调用会隐式返回 None，
    # 导致 None.chat 报错（已修复的经典 bug）。
    return _client


def chat(system_prompt: str, user_prompt: str, model: str = DEFAULT_MODEL) -> str:
    """
    调用 DeepSeek Chat API，返回模型回复文本。

    参数:
        system_prompt: 系统指令
        user_prompt: 用户输入
        model: 模型名称，默认 deepseek-v4-pro

    返回:
        模型回复的纯文本内容
    """
    try:
        response = _get_client().chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt}
            ],
            stream=False
        )
        content = response.choices[0].message.content
        # openai 2.x 部分接口可能返回 content parts 列表或 None，统一归一化
        if isinstance(content, list):
            content = "".join(
                p.get("text", "") if isinstance(p, dict) else str(p)
                for p in content
            )
        return (content or "").strip()
    except Exception as e:
        print(f"[DeepSeek API 调用失败] {e}")
        raise
