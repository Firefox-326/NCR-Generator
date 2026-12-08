# excel_reader.py
"""Excel 读取模块 — 原始读取 + 理货报告专用解析器"""

import re
from typing import Dict, Any, List, Optional, Tuple
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from dataclasses import dataclass, field


# ═══════════════════════════════════════════════════════════
# 1. 通用原始读取（给 AI 看的）
# ═══════════════════════════════════════════════════════════

def read_excel_raw(excel_path: str) -> Dict[str, Any]:
    """傻瓜式全量读取 Excel，保留行/列坐标"""
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    result = {"file_name": excel_path.split("/")[-1].split("\\")[-1], "sheets": []}
    for ws in wb:
        sheet_data = {"name": ws.title, "rows": []}
        for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            cells = [str(cell) if cell is not None else "" for cell in row]
            while cells and cells[-1] == "":
                cells.pop()
            if cells:
                sheet_data["rows"].append({"row": row_idx, "cells": cells})
        result["sheets"].append(sheet_data)
    wb.close()
    return result


def serialize_for_ai(raw_data: Dict[str, Any]) -> str:
    """将原始 Excel 数据序列化为 AI 友好的文本"""
    lines = [f"文件名: {raw_data['file_name']}", "=" * 50]
    for sheet in raw_data["sheets"]:
        lines.append(f"\n--- Sheet: {sheet['name']} ---")
        for row_data in sheet["rows"]:
            row_num = row_data["row"]
            cells = []
            for i, cell in enumerate(row_data["cells"]):
                display = cell[:80] + "..." if len(cell) > 80 else cell
                col_letter = get_column_letter(i + 1)
                cells.append(f"[{col_letter}{row_num}] {display}")
            lines.append(" | ".join(cells))
    return "\n".join(lines)


# ═══════════════════════════════════════════════════════════
# 2. 理货报告专用解析器
# ═══════════════════════════════════════════════════════════

# 产品级字段关键词（这些列的值为整个产品共享，需要向下填充）
PRODUCT_FIELD_KEYWORDS = [
    '序号', '货号', '货品条码', '货品名称', '申报数量', '实际到货数量',
    '清点数量', '少货', '多货', '良品数量', '箱规',
    '生产日期', '到期日', '商家解读生产日期', '商家解读到期日', '批次号',
]

# 缺陷级字段关键词（每个缺陷行独立的值）
DEFECT_FIELD_KEYWORDS = [
    '残次品原因', '残次品数量', '残次', '微瑕数量', '微瑕品原因', '微瑕',
    '入良', '入残', '理货人填写',
]


def _classify_columns(headers: List[str]) -> Tuple[List[int], List[int]]:
    """
    根据表头关键词，将列索引分为产品级和缺陷级。

    返回: (product_col_indices, defect_col_indices)
    """
    product_cols = []
    defect_cols = []
    for i, h in enumerate(headers):
        h_clean = h.strip().replace('\n', ' ')
        is_product = any(kw in h_clean for kw in PRODUCT_FIELD_KEYWORDS)
        is_defect = any(kw in h_clean for kw in DEFECT_FIELD_KEYWORDS)
        if is_product and not is_defect:
            product_cols.append(i)
        elif is_defect and not is_product:
            defect_cols.append(i)
        elif is_product and is_defect:
            # 同时匹配 → 判给缺陷（更具体）
            defect_cols.append(i)
        # 都没匹配到的忽略
    return product_cols, defect_cols


@dataclass
class ProductInfo:
    """产品级信息"""
    product_code: str = ""         # 货号
    product_name_cn: str = ""      # 货品名称（中文）
    product_name_en: str = ""      # 货品名称（英文）— 从产品DB查
    manufacturer: str = ""         # 生产商 — 从产品DB查
    batch_quantity: str = ""       # 批数量（申报数量）
    batch_no: str = ""             # 批次号
    production_date: str = ""      # 生产日期
    expiry_date: str = ""          # 到期日
    barcode: str = ""              # 货品条码
    actual_quantity: str = ""      # 实际到货数量
    good_quantity: str = ""        # 良品数量
    short_over: str = ""           # 少货/多货
    other_fields: Dict[str, str] = field(default_factory=dict)  # 其他产品级字段


@dataclass
class DefectItem:
    """单个缺陷项"""
    defect_type: str = ""          # 残次品原因（原始中文）
    defect_type_en: str = ""       # 翻译后英文
    defect_count: int = 0          # 残次品数量
    disposition: str = ""          # 入良/入残
    remark: str = ""               # 备注
    minor_defect_type: str = ""    # 微瑕品原因
    minor_defect_count: int = 0    # 微瑕数量
    minor_disposition: str = ""    # 微瑕入良/入残
    image_path: str = ""           # 匹配到的图片路径（后续填充）
    other_fields: Dict[str, str] = field(default_factory=dict)


@dataclass
class TallyReport:
    """理货报告完整数据"""
    report_title: str = ""         # 报告标题（第1行）
    product: ProductInfo = field(default_factory=ProductInfo)
    defects: List[DefectItem] = field(default_factory=list)             # 入残：残次品 + 微瑕
    accepted_defects: List[DefectItem] = field(default_factory=list)    # 入良：残次品 + 微瑕
    total_defect_count: int = 0    # 入残残次品总数（计算得出）
    total_minor_count: int = 0     # 入残微瑕总数
    total_acceptable_count: int = 0       # 入良残次品总数
    total_acceptable_minor_count: int = 0 # 入良微瑕总数
    notes: List[str] = field(default_factory=list)  # 底部备注


class ColumnMapper:
    """
    精确列映射器 —— 根据表头关键词精确匹配列索引。
    避免 "入良" 误匹配 "微瑕数量（入良）" 这类问题。
    """

    def __init__(self, headers: list):
        self._headers = headers
        self._map = {}  # field_name → column_index

        # 定义需要提取的字段及其匹配规则
        # 格式: (field_name, [候选关键词列表], 优先级: "first"=第一个匹配, "exact"=完全匹配)
        field_rules = [
            # 产品级字段
            ("序号", ["序号"], "first"),
            ("货号", ["货号"], "first"),
            ("货品条码", ["货品条码"], "first"),
            ("货品名称", ["货品名称"], "first"),
            ("申报数量", ["申报数量"], "first"),
            ("实际到货数量", ["实际到货数量"], "first"),
            ("清点数量", ["清点数量"], "first"),
            ("少货多货", ["少货", "多货"], "first"),
            ("良品数量", ["良品数量"], "first"),
            ("箱规", ["箱规"], "first"),
            ("生产日期", ["生产日期", "MFG"], "first"),
            ("到期日", ["到期日", "EXP"], "first"),
            ("商家解读生产日期", ["商家解读生产日期"], "first"),
            ("商家解读到期日", ["商家解读到期日"], "first"),
            ("批次号", ["批次号"], "first"),
            # 缺陷级字段 — 残次品
            ("残次品原因", ["残次品原因"], "first"),
            ("残次品数量", ["残次品数量"], "first"),
            ("残次备注", ["备注"], "first"),           # 普通备注（非理货人填写）
            ("残次入良入残", ["商家填写残次入良或入残"], "first"),
            # 缺陷级字段 — 微瑕
            ("微瑕数量", ["微瑕数量"], "first"),       # "微瑕数量（入良）"
            ("微瑕品原因", ["微瑕品原因"], "first"),
            ("微瑕入良入残", ["商家填写微瑕入良或入残"], "first"),
            # 理货人备注
            ("理货人良品备注", ["理货人填写)良品备注", "(理货人填写)良品备注", "良品备注"], "first"),
            ("理货人微瑕备注", ["理货人填写)微瑕品备注", "(理货人填写)微瑕品备注", "微瑕品备注"], "first"),
            ("理货人残次备注", ["理货人填写)残次品备注", "(理货人填写)残次品备注", "残次品备注"], "first"),
        ]

        for field_name, keywords, mode in field_rules:
            for i, h in enumerate(headers):
                h_clean = h.strip().replace('\n', ' ')
                if mode == "first":
                    for kw in keywords:
                        if kw in h_clean:
                            # 精确匹配：关键词必须在表头开头位置（或前面只有括号等非中文字符）
                            idx = h_clean.find(kw)
                            prefix = h_clean[:idx]
                            # 前缀为空，或只包含 (（等标点 → 认为是独立字段名
                            if idx == 0 or all(c in '（()( ' for c in prefix):
                                self._map[field_name] = i
                                break
                    if field_name in self._map:
                        break
                elif mode == "exact":
                    if h_clean == keywords[0]:
                        self._map[field_name] = i
                        break

    def get(self, row: list, field_name: str) -> str:
        """获取行中指定字段的值"""
        idx = self._map.get(field_name)
        if idx is not None and idx < len(row) and row[idx]:
            return row[idx]
        return ""

    def get_int(self, row: list, field_name: str) -> int:
        return _parse_int(self.get(row, field_name))


def parse_tally_excel(excel_path: str) -> TallyReport:
    """
    解析理货报告 Excel（对外统一入口）。

    策略：优先用 DeepSeek 通用解析（兼容任意模板列名）；
    若未配置 Key / AI 解析失败 / 结果不完整，则回退到硬编码列名解析。
    """
    # ── 尝试 AI 通用解析（优先）──
    try:
        from ai_mapper import parse_excel_with_ai
        from config import DEEPSEEK_API_KEY
        if DEEPSEEK_API_KEY:
            raw = read_excel_raw(excel_path)
            serialized = serialize_for_ai(raw)
            ai_report = parse_excel_with_ai(serialized)
            if ai_report is not None and (
                any([ai_report.product.product_code,
                     ai_report.product.product_name_cn,
                     ai_report.product.batch_no,
                     ai_report.product.batch_quantity])
                or ai_report.defects or ai_report.accepted_defects
            ):
                print("  ✅ 使用 AI 通用解析结果（兼容任意模板）")
                _print_summary(ai_report)
                return ai_report
            else:
                print("  ⚠️ AI 解析结果不完整，回退硬编码解析")
        else:
            print("  ℹ️ 未配置 DEEPSEEK_API_KEY，跳过 AI 解析，使用硬编码解析")
    except Exception as e:
        print(f"  ⚠️ AI 解析异常，回退硬编码解析: {e}")

    # ── 回退：硬编码列名解析 ──
    return _parse_tally_excel_hardcoded(excel_path)


def _parse_tally_excel_hardcoded(excel_path: str) -> TallyReport:
    """
    解析理货报告 Excel（硬编码列名版）：处理合并单元格，提取结构化数据。

    专门针对「副本VB.xlsx」这类真实理货报告格式设计，
    作为 AI 解析失败时的兜底方案。
    """
    wb = load_workbook(excel_path, data_only=True)
    ws = wb.active

    report = TallyReport()
    all_rows_raw = []

    # ── 读取所有行 ──
    for row in ws.iter_rows(min_row=1, values_only=True):
        cells = [str(cell).strip() if cell is not None else "" for cell in row]
        while cells and cells[-1] == "":
            cells.pop()
        all_rows_raw.append(cells)

    wb.close()

    if len(all_rows_raw) < 3:
        print("⚠️ Excel 行数不足，无法解析")
        return report

    # ── R1: 报告标题 ──
    if all_rows_raw[0]:
        report.report_title = all_rows_raw[0][0]

    # ── R2: 表头行 ──
    headers = all_rows_raw[1] if len(all_rows_raw) > 1 else []
    col = ColumnMapper(headers)  # 精确列映射

    # ── R3+: 数据行 ──
    data_rows = all_rows_raw[2:]

    # 检测合计行
    data_end = len(data_rows)
    total_row = None
    for i, row in enumerate(data_rows):
        if row and ('合计' in str(row[0]) if row[0] else False):
            data_end = i
            total_row = row  # 保存合计行
            break
    data_rows = data_rows[:data_end]

    if not data_rows:
        print("⚠️ 未找到数据行")
        return report

    # ── 提取产品信息（从第一行数据）──
    first_row = data_rows[0]
    product = ProductInfo()
    product.product_code = col.get(first_row, "货号")
    product.product_name_cn = col.get(first_row, "货品名称")
    product.batch_quantity = col.get(first_row, "申报数量")
    product.batch_no = col.get(first_row, "批次号")
    product.production_date = col.get(first_row, "生产日期")
    product.expiry_date = col.get(first_row, "到期日")
    product.barcode = col.get(first_row, "货品条码")
    product.good_quantity = col.get(first_row, "良品数量")
    product.short_over = col.get(first_row, "少货多货")

    # ── 实际到货数量：逐行加总 + 与合计行交叉校验 ──
    actual_qty_sum = 0
    for row in data_rows:
        actual_qty_sum += col.get_int(row, "实际到货数量")
    actual_qty_total = 0
    if total_row is not None:
        actual_qty_total = col.get_int(total_row, "实际到货数量")

    if actual_qty_total > 0:
        if actual_qty_sum != actual_qty_total:
            print(f"  ⚠️ 实际到货数量校验不通过！逐行加总={actual_qty_sum}, 合计行={actual_qty_total}")
        else:
            print(f"  ✅ 实际到货数量校验通过: 加总=合计={actual_qty_total}")
        product.actual_quantity = str(actual_qty_total)
        product.batch_quantity = str(actual_qty_total)
    elif actual_qty_sum > 0:
        print(f"  📊 实际到货数量(逐行加总, 未找到合计行): {actual_qty_sum}")
        product.actual_quantity = str(actual_qty_sum)
        product.batch_quantity = str(actual_qty_sum)
    report.product = product

    # ── 自动纠错：检测列数据类型是否与表头匹配 ──
    # 有时 Excel 模板中 "微瑕数量" 和 "微瑕品原因" 列的实际数据互换了
    minor_count_val = col.get(first_row, "微瑕数量")
    minor_type_val = col.get(first_row, "微瑕品原因")
    _swapped = False
    if minor_count_val and minor_type_val:
        count_is_num = minor_count_val.replace('.', '').replace('-', '').isdigit()
        type_is_num = minor_type_val.replace('.', '').replace('-', '').isdigit()
        if not count_is_num and type_is_num:
            # 表头和实际数据互换了，交换列索引
            col._map["微瑕数量"], col._map["微瑕品原因"] = \
                col._map.get("微瑕品原因", -1), col._map.get("微瑕数量", -1)
            _swapped = True
            print("  🔄 检测到微瑕列数据互换，已自动纠正")

    # ── 提取缺陷列表：残次品、微瑕均按各自处置列拆分为入残/入良 ──
    filtered_out = 0
    for row in data_rows:
        defect_type = col.get(row, "残次品原因")
        defect_count = col.get_int(row, "残次品数量")
        defect_disposition = col.get(row, "残次入良入残")
        minor_type = col.get(row, "微瑕品原因")
        minor_count = col.get_int(row, "微瑕数量")
        minor_disposition = col.get(row, "微瑕入良入残")

        if not defect_type and not minor_type:
            continue

        rejected = DefectItem()
        accepted = DefectItem()

        # 残次品：明确包含“入残”或“入良”才统计；其他值不猜测
        if defect_type and "入残" in defect_disposition:
            rejected.defect_type = defect_type
            rejected.defect_count = defect_count
            rejected.disposition = defect_disposition
            rejected.remark = col.get(row, "残次备注")
        elif defect_type and "入良" in defect_disposition:
            accepted.defect_type = defect_type
            accepted.defect_count = defect_count
            accepted.disposition = defect_disposition
            accepted.remark = col.get(row, "残次备注")
        elif defect_type:
            filtered_out += 1
            print(f"  ⚠️ 跳过无法识别处置的残次项: {defect_type} x{defect_count} "
                  f"(处置: {defect_disposition or '空'})")

        # 微瑕品：同样按自己的处置列拆分
        if minor_type and "入残" in minor_disposition:
            rejected.minor_defect_type = minor_type
            rejected.minor_defect_count = minor_count
            rejected.minor_disposition = minor_disposition
        elif minor_type and "入良" in minor_disposition:
            accepted.minor_defect_type = minor_type
            accepted.minor_defect_count = minor_count
            accepted.minor_disposition = minor_disposition
        elif minor_type:
            filtered_out += 1
            print(f"  ⚠️ 跳过无法识别处置的微瑕项: {minor_type} x{minor_count} "
                  f"(处置: {minor_disposition or '空'})")

        if rejected.defect_type or rejected.minor_defect_type:
            report.defects.append(rejected)
        if accepted.defect_type or accepted.minor_defect_type:
            report.accepted_defects.append(accepted)

    if filtered_out:
        print(f"  📊 共跳过 {filtered_out} 条处置为空或无法识别的缺陷项")

    # ── 分别计算入残/入良的残次品与微瑕总数 ──
    report.total_defect_count = sum(d.defect_count for d in report.defects)
    report.total_minor_count = sum(d.minor_defect_count for d in report.defects)
    report.total_acceptable_count = sum(d.defect_count for d in report.accepted_defects)
    report.total_acceptable_minor_count = sum(
        d.minor_defect_count for d in report.accepted_defects)

    # ── 提取备注行 ──
    for row in data_rows:
        if row and row[0] and row[0].startswith('*'):
            report.notes.append(row[0])

    # ── 底部备注（data_rows 之后的行）──
    remaining = all_rows_raw[2 + data_end:]
    for row in remaining:
        if row and row[0] and len(row[0]) > 10:
            report.notes.append(row[0])

    _print_summary(report)
    return report


def _parse_int(s: str) -> int:
    """安全解析整数"""
    if not s:
        return 0
    try:
        return int(float(s))
    except ValueError:
        nums = re.findall(r'\d+', s)
        return int(nums[0]) if nums else 0


def _print_summary(report: TallyReport):
    """打印解析结果概要"""
    p = report.product
    print(f"\n📊 理货报告解析结果")
    print(f"  报告: {report.report_title[:60]}...")
    print(f"  产品: [{p.product_code}] {p.product_name_cn}")
    print(f"  批次: {p.batch_no}  |  数量: {p.batch_quantity}")
    rejected_total = report.total_defect_count + report.total_minor_count
    accepted_total = report.total_acceptable_count + report.total_acceptable_minor_count
    print(f"  入残: 残次 {report.total_defect_count} + 微瑕 {report.total_minor_count} = {rejected_total}")
    print(f"  入良: 残次 {report.total_acceptable_count} + 微瑕 {report.total_acceptable_minor_count} = {accepted_total}")
    for label, items in (("入残", report.defects), ("入良", report.accepted_defects)):
        print(f"  {label}明细 ({len(items)} 项):")
        for d in items:
            parts = []
            if d.defect_type:
                parts.append(f"残次: {d.defect_type} x{d.defect_count}({d.disposition})")
            if d.minor_defect_type:
                parts.append(f"微瑕: {d.minor_defect_type} x{d.minor_defect_count}({d.minor_disposition})")
            print(f"    - {' | '.join(parts)}")


def detect_missing_fields(report: TallyReport, template_placeholders: List[str]) -> List[str]:
    """
    对比模板占位符和已解析数据，检测缺失信息。

    返回: 缺失字段的描述列表，如果全部满足则返回空列表
    """
    missing = []
    p = report.product

    # 必需的映射检查
    checks = {
        'Product_Name': (p.product_name_en, '产品英文名称（需产品数据库提供）'),
        'Manufacturer': (p.manufacturer, '生产商（需产品数据库提供）'),
        'Manufacturer_number': (p.batch_no, '批次号'),
        'Batch_Quantity': (p.batch_quantity, '批数量'),
        'production_date': (p.production_date, '生产日期（Excel 中可能缺失，检查 MFG 列）'),
    }

    for placeholder, (value, desc) in checks.items():
        if placeholder in template_placeholders and not value:
            missing.append(f"{{{{{placeholder}}}}}: {desc}")

    # 缺陷相关检查
    has_image_ph = any('image' in ph.lower() for ph in template_placeholders)
    if has_image_ph and not report.defects:
        missing.append("图片占位符: 未解析到缺陷数据，无法匹配图片")

    return missing
