# vision_client.py
"""阿里云百炼 Qwen-VL 视觉 API 客户端（OpenAI 兼容接口）

用于「只有图片、没有文件夹名 / 文件名无法识别」的场景：
遍历图片目录下的每张图片，调用视觉大模型识别它对应的缺陷类型，
再匹配到 Excel 中的缺陷项。

接口说明：
- 百炼兼容 OpenAI 的多模态 messages 格式（image_url + base64 data URL）。
- 复用项目已安装的 openai 包，无需额外安装依赖。
- 缺失 DASHSCOPE_API_KEY 时，is_available() 返回 False，调用方应优雅降级。
"""

import base64
import os
from typing import Optional

from openai import OpenAI
from config import DASHSCOPE_API_KEY, VISION_MODEL, VISION_BASE_URL

# 常见图片后缀 → MIME 类型
_MIME_MAP = {
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".png": "image/png",
    ".gif": "image/gif",
    ".bmp": "image/bmp",
    ".webp": "image/webp",
    ".tiff": "image/tiff",
}

# 客户端延迟初始化（全局单例）
_client: Optional[OpenAI] = None


def is_available() -> bool:
    """是否已经配置好视觉 API Key（可用视觉识别）。"""
    return bool(DASHSCOPE_API_KEY)


def _get_client() -> OpenAI:
    global _client
    if _client is None:
        if not DASHSCOPE_API_KEY:
            raise ValueError(
                "请设置环境变量 DASHSCOPE_API_KEY 才能使用图片识别功能"
            )
        _client = OpenAI(
            api_key=DASHSCOPE_API_KEY,
            base_url=VISION_BASE_URL,
            timeout=60.0,       # 单张图识别超时 60 秒
            max_retries=1,      # 最多重试 1 次
        )
    # 注意：return 必须在 if 之外，否则第二次调用会隐式返回 None
    return _client


def image_to_data_url(image_path: str) -> str:
    """
    将本地图片读取并编码为 data URL，供视觉模型直接消费。

    参数:
        image_path: 本地图片路径

    返回:
        "data:<mime>;base64,<内容>" 格式的字符串
    """
    ext = os.path.splitext(image_path)[1].lower()
    mime = _MIME_MAP.get(ext, "image/jpeg")
    with open(image_path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def chat_with_image(
    system_prompt: str,
    user_prompt: str,
    image_path: str,
    model: Optional[str] = None,
    max_tokens: int = 1500,
) -> str:
    """
    向视觉模型发送「一张图片 + 文本指令」，返回模型文本回复。

    参数:
        system_prompt: 系统指令（角色设定）
        user_prompt: 用户文本问题
        image_path: 本地图片路径
        model: 视觉模型名，默认使用 config.VISION_MODEL
        max_tokens: 生成上限

    返回:
        模型回复的纯文本
    """
    client = _get_client()
    data_url = image_to_data_url(image_path)

    response = client.chat.completions.create(
        model=model or VISION_MODEL,
        messages=[
            {"role": "system", "content": system_prompt},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": user_prompt},
                    {"type": "image_url", "image_url": {"url": data_url}},
                ],
            },
        ],
        max_tokens=max_tokens,
        stream=False,
    )
    content = response.choices[0].message.content
    # openai 2.x 部分接口可能返回 content parts 列表或 None，统一归一化
    if isinstance(content, list):
        content = "".join(
            p.get("text", "") if isinstance(p, dict) else str(p)
            for p in content
        )
    return (content or "").strip()
