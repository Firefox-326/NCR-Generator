# terminology.py
"""术语库模块 — 加载术语库、翻译文件夹名（先查库再 AI）"""

import json
from pathlib import Path
from typing import Dict, Optional


class TerminologyDB:
    """
    术语数据库，支持从 Excel 或 JSON 加载。

    Excel 格式：两列（源词 | 目标翻译），第一行为表头。
    JSON 格式：{"源词": "目标翻译"} 映射表。
    """

    def __init__(self):
        self._terms: Dict[str, str] = {}
        self._cache: Dict[str, str] = {}  # AI 翻译缓存

    # ─── 加载 ─────────────────────────────────────────

    def load_excel(self, excel_path: str, src_col: int = 0, dst_col: int = 1) -> int:
        """
        从 Excel 文件加载术语库。

        参数:
            excel_path: Excel 文件路径
            src_col: 源词所在列索引（0-based），默认第1列
            dst_col: 目标翻译所在列索引（0-based），默认第2列

        返回:
            加载的术语数量
        """
        from openpyxl import load_workbook

        wb = load_workbook(excel_path, read_only=True)
        ws = wb.active
        count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):  # 跳过表头
            if row and len(row) > max(src_col, dst_col):
                src = str(row[src_col]).strip() if row[src_col] else ""
                dst = str(row[dst_col]).strip() if row[dst_col] else ""
                if src and dst:
                    self._terms[src] = dst
                    count += 1
        wb.close()
        print(f"📖 术语库加载完成 (Excel): {count} 条术语")
        return count

    def load_json(self, json_path: str) -> int:
        """
        从 JSON 文件加载术语库。

        参数:
            json_path: JSON 文件路径

        返回:
            加载的术语数量
        """
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            self._terms.update({str(k): str(v) for k, v in data.items()})
        print(f"📖 术语库加载完成 (JSON): {len(data)} 条术语")
        return len(data)

    def load_dict(self, terms: dict) -> int:
        """从内存字典合并加载术语库（用于持久化术语库）。返回新增条数。"""
        count = 0
        for k, v in (terms or {}).items():
            k, v = str(k).strip(), str(v).strip()
            if k and v and k not in self._terms:
                self._terms[k] = v
                count += 1
        return count

    def load(self, path: str) -> int:
        """
        自动检测格式并加载术语库。

        参数:
            path: 术语库文件路径 (.xlsx, .json)

        返回:
            加载的术语数量
        """
        ext = Path(path).suffix.lower()
        if ext in (".xlsx", ".xls"):
            return self.load_excel(path)
        elif ext == ".json":
            return self.load_json(path)
        else:
            raise ValueError(f"不支持的术语库格式: {ext}（仅支持 .xlsx / .json）")

    # ─── 查询 ─────────────────────────────────────────

    def lookup(self, name: str) -> Optional[str]:
        """
        在术语库中查找翻译。

        参数:
            name: 原始文件夹名

        返回:
            翻译文本，未命中返回 None
        """
        # 精确匹配
        if name in self._terms:
            return self._terms[name]
        # 模糊匹配：去掉数字和符号后再试
        import re
        cleaned = re.sub(r'[\d\s\-_（）()]+', '', name).strip()
        if cleaned and cleaned in self._terms:
            return self._terms[cleaned]
        return None

    def find(self, name: str) -> Optional[str]:
        """
        缺陷名称的术语库匹配（严格）：
        精确 → 去括号/数量后缀的核心词。
        注意：不做「包含关系」匹配——否则「大气泡（大于15mm）+效期模糊可识别」
        会命中库里的「气泡」，把整个复合缺陷名错译成单个语素的译文。
        名称本质不同（如 大气泡 vs 气泡、复合名 vs 单语素）必须走 AI 严格翻译。
        """
        r = self.lookup(name)
        if r:
            return r
        import re
        core = re.sub(r'[（(][^)）]*[)）]', '', str(name or "")).strip()
        core = re.sub(r'[\d\s件]+$', '', core).strip()
        if core and core != str(name or "").strip():
            r = self.lookup(core)
            if r:
                return r
        return None

    def translate(self, name: str, ai_translate_fn=None) -> str:
        """
        翻译文件夹名：先查术语库，未命中则使用 AI 翻译。

        参数:
            name: 原始文件夹名
            ai_translate_fn: AI 翻译函数，签名为 fn(name) -> str

        返回:
            翻译后的名称
        """
        # 1. 查术语库
        result = self.lookup(name)
        if result:
            return result

        # 2. 查缓存
        if name in self._cache:
            return self._cache[name]

        # 3. AI 翻译
        if ai_translate_fn:
            try:
                result = ai_translate_fn(name)
                self._cache[name] = result
                return result
            except Exception as e:
                print(f"  [警告] AI 翻译失败: {name} - {e}")

        # 4. 兜底：返回原名
        return name

    def translate_all(self, names: list, ai_translate_fn=None) -> Dict[str, str]:
        """
        批量翻译文件夹名。

        参数:
            names: 原始文件夹名列表
            ai_translate_fn: AI 翻译函数

        返回:
            {原名称: 翻译后名称} 映射表
        """
        result = {}
        for name in names:
            translated = self.translate(name, ai_translate_fn)
            result[name] = translated
            source = "术语库" if self.lookup(name) else ("AI" if name != translated else "原样")
            if translated != name:
                print(f"  🌐 {name} → {translated} ({source})")
        return result

    @property
    def term_count(self) -> int:
        return len(self._terms)

    @property
    def cache_count(self) -> int:
        return len(self._cache)
