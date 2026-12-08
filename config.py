# config.py
"""配置管理模块 — 加载环境变量、定义全局常量"""

import os
from dotenv import load_dotenv

load_dotenv()

# ═══════════════════════════════════════════════════════════
# 1. DeepSeek（文本 AI：缺陷翻译 / 报告润色 / Excel 通用解析）
# ═══════════════════════════════════════════════════════════
# 注意：DEEPSEEK_API_KEY 缺失时不再在导入阶段报错，
# 仅在真正调用文本 AI 功能时抛出，便于无 Key 也能跑硬编码兜底流程。
DEEPSEEK_API_KEY = os.environ.get("DEEPSEEK_API_KEY")
DEEPSEEK_BASE_URL = os.environ.get("DEEPSEEK_BASE_URL", "https://api.deepseek.com")
DEFAULT_MODEL = os.environ.get("DEEPSEEK_MODEL", "deepseek-v4-pro")

# ═══════════════════════════════════════════════════════════
# 2. 阿里云百炼 Qwen-VL（视觉 AI：图片识别 / 缺陷图片匹配）
# ═══════════════════════════════════════════════════════════
# 用于「只有图片、无文件夹名」时，自动识别每张图对应哪个缺陷。
# 走 OpenAI 兼容接口，复用已安装的 openai 包，无需额外依赖。
DASHSCOPE_API_KEY = os.environ.get("DASHSCOPE_API_KEY")
VISION_MODEL = os.environ.get("VISION_MODEL", "qwen-vl-plus")
VISION_BASE_URL = os.environ.get(
    "VISION_BASE_URL",
    "https://dashscope.aliyuncs.com/compatible-mode/v1"
)

# --- 占位符规则 ---
# 匹配 Word 模板中的 {{xxx}} 占位符
import re
PLACEHOLDER_PATTERN = re.compile(r'\{\{(.+?)\}\}')

# --- 支持的图片格式 ---
IMAGE_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.webp'}

# --- 默认值 ---
DEFAULT_IMAGE_WIDTH_CM = 3.0   # 插入图片的默认宽度（厘米）
