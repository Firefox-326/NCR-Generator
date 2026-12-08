# product_db.py
"""产品数据库模块 — 通过货号查询英文名、生产商等信息

目前支持从 Excel/CSV 加载对照表，后续可扩展为数据库查询。
"""

from typing import Dict, Optional
from pathlib import Path
from dataclasses import dataclass


@dataclass
class ProductRecord:
    """产品数据库中的一条记录"""
    product_code: str = ""         # 货号
    product_name_cn: str = ""      # 中文名
    product_name_en: str = ""      # 英文名
    manufacturer: str = ""         # 生产商
    manufacturer_en: str = ""      # 生产商英文名
    category: str = ""             # 产品类别
    extra: Dict[str, str] = None   # 额外字段

    def __post_init__(self):
        if self.extra is None:
            self.extra = {}


class ProductDB:
    """
    产品信息数据库。

    数据源：Excel 对照表
    格式：货号 | 中文名 | 英文名 | 生产商 | 生产商英文 | ...

    用法:
        db = ProductDB()
        db.load('产品对照表.xlsx')
        en_name = db.lookup_en_name('10002380')
        manufacturer = db.lookup_manufacturer('10002380')
    """

    def __init__(self):
        self._records: Dict[str, ProductRecord] = {}

    def load_excel(self, path: str,
                   code_col: str = "货号",
                   cn_name_col: str = "中文名",
                   en_name_col: str = "英文名",
                   manufacturer_col: str = "生产商",
                   manufacturer_en_col: str = "生产商英文"):
        """
        从 Excel 加载产品对照表。

        参数:
            path: Excel 文件路径
            code_col: 货号列名
            cn_name_col: 中文名列名
            en_name_col: 英文名列名
            manufacturer_col: 生产商列名
            manufacturer_en_col: 生产商英文列名
        """
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active

        # 读取表头
        headers = []
        for cell in next(ws.iter_rows(min_row=1, max_row=1, values_only=True)):
            headers.append(str(cell).strip() if cell else "")

        # 查找列索引
        col_map = {}
        for target, col_name in [
            ("code", code_col), ("cn_name", cn_name_col),
            ("en_name", en_name_col), ("manufacturer", manufacturer_col),
            ("manufacturer_en", manufacturer_en_col)
        ]:
            for i, h in enumerate(headers):
                if col_name in h:
                    col_map[target] = i
                    break

        if "code" not in col_map:
            wb.close()
            raise ValueError(f"未找到货号列 '{code_col}'，表头: {headers}")

        # 读取数据
        count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            code = str(row[col_map["code"]]).strip() if col_map["code"] < len(row) and row[col_map["code"]] else ""
            if not code:
                continue

            record = ProductRecord(product_code=code)
            for key, idx in col_map.items():
                if idx < len(row) and row[idx]:
                    val = str(row[idx]).strip()
                    if key == "cn_name":
                        record.product_name_cn = val
                    elif key == "en_name":
                        record.product_name_en = val
                    elif key == "manufacturer":
                        record.manufacturer = val
                    elif key == "manufacturer_en":
                        record.manufacturer_en = val

            self._records[code] = record
            count += 1

        wb.close()
        print(f"📦 产品数据库加载完成: {count} 条记录")

    def load(self, path: str) -> int:
        """自动检测格式加载"""
        ext = Path(path).suffix.lower()
        if ext in ('.xlsx', '.xls'):
            self.load_excel(path)
        else:
            raise ValueError(f"不支持的产品数据库格式: {ext}")
        return len(self._records)

    def lookup(self, product_code: str) -> Optional[ProductRecord]:
        """根据货号查询产品完整信息"""
        return self._records.get(str(product_code).strip())

    def lookup_en_name(self, product_code: str) -> str:
        """查询产品英文名，未找到返回空字符串"""
        rec = self.lookup(product_code)
        return rec.product_name_en if rec else ""

    def lookup_manufacturer(self, product_code: str) -> str:
        """查询生产商，优先返回英文名"""
        rec = self.lookup(product_code)
        if not rec:
            return ""
        return rec.manufacturer_en or rec.manufacturer

    def is_loaded(self) -> bool:
        return len(self._records) > 0

    @property
    def count(self) -> int:
        return len(self._records)
