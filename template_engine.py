# template_engine.py
"""Word 模板解析与填充引擎 — 基于 python-docx"""

import re
import os
from typing import List, Dict, Tuple, Set
from pathlib import Path

from docx import Document
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from config import PLACEHOLDER_PATTERN, DEFAULT_IMAGE_WIDTH_CM


# ─── 占位符提取 ───────────────────────────────────────────

def extract_placeholders(docx_path: str) -> List[str]:
    """
    解析 Word 文档中所有段落和表格，提取所有 {{key}} 占位符（去重）。

    参数:
        docx_path: Word 模板文件路径

    返回:
        去重后的占位符 key 列表，如 ['defect_name', 'total_count', 'image_1']
    """
    doc = Document(docx_path)
    keys: Set[str] = set()

    # 1. 正文段落
    for para in doc.paragraphs:
        full_text = para.text
        for m in PLACEHOLDER_PATTERN.finditer(full_text):
            keys.add(m.group(1).strip())

    # 2. 表格中的段落
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    full_text = para.text
                    for m in PLACEHOLDER_PATTERN.finditer(full_text):
                        keys.add(m.group(1).strip())

    # 3. 页眉页脚
    for section in doc.sections:
        for para in section.header.paragraphs:
            for m in PLACEHOLDER_PATTERN.finditer(para.text):
                keys.add(m.group(1).strip())
        for para in section.footer.paragraphs:
            for m in PLACEHOLDER_PATTERN.finditer(para.text):
                keys.add(m.group(1).strip())

    return sorted(keys)


# ─── 文本替换 ─────────────────────────────────────────────

def _replace_in_paragraph(para, placeholder: str, value: str) -> bool:
    """
    在单个段落中替换占位符。处理跨 run 分割的情况。
    返回 True 表示找到了并完成了替换。
    """
    full_text = para.text
    search_key = f"{{{{{placeholder}}}}}"

    if search_key not in full_text:
        return False

    # 拼接所有 run 的文本，构建 run 索引映射
    new_text = full_text.replace(search_key, str(value))

    # 清除所有 run，然后写入新文本
    # 保留第一个 run 的格式，清除其余
    if para.runs:
        # 保留第一个 run 的样式
        first_run = para.runs[0]
        font_name = first_run.font.name
        font_size = first_run.font.size
        bold = first_run.font.bold
        # 清除所有 run
        for run in para.runs:
            run.text = ""
        # 在第一个 run 中写入新文本，恢复样式
        first_run.text = new_text
        if font_name:
            first_run.font.name = font_name
        if font_size:
            first_run.font.size = font_size
        if bold is not None:
            first_run.font.bold = bold
    else:
        # 极端情况：段落没有 run，添加一个
        run = para.add_run(str(value))
        return True

    return True


def replace_text_placeholder(doc: Document, placeholder: str, value: str) -> int:
    """
    在整个文档中替换指定占位符为文本值（包括正文、表格、页眉页脚）。

    参数:
        doc: python-docx Document 对象
        placeholder: 占位符 key（不含 {{}}），如 "defect_name"
        value: 替换文本

    返回:
        替换次数
    """
    count = 0

    # 正文段落
    for para in doc.paragraphs:
        if _replace_in_paragraph(para, placeholder, value):
            count += 1

    # 表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if _replace_in_paragraph(para, placeholder, value):
                        count += 1

    # 页眉页脚
    for section in doc.sections:
        for para in section.header.paragraphs:
            if _replace_in_paragraph(para, placeholder, value):
                count += 1
        for para in section.footer.paragraphs:
            if _replace_in_paragraph(para, placeholder, value):
                count += 1

    return count


# ─── 图片替换 ─────────────────────────────────────────────

def replace_image_placeholder(
    doc: Document,
    placeholder: str,
    image_path: str,
    width_cm: float = DEFAULT_IMAGE_WIDTH_CM
) -> int:
    """
    将文档中的图片占位符替换为实际图片。

    找到包含占位符的段落，清除段落内容，插入图片。

    参数:
        doc: python-docx Document 对象
        placeholder: 占位符 key（不含 {{}}）
        image_path: 图片文件路径
        width_cm: 图片宽度（厘米）

    返回:
        替换次数
    """
    if not Path(image_path).exists():
        print(f"  [警告] 图片不存在: {image_path}")
        return 0

    count = 0
    search_key = f"{{{{{placeholder}}}}}"

    # 正文段落
    for para in doc.paragraphs:
        if search_key in para.text:
            _clear_paragraph_and_insert_image(para, image_path, width_cm)
            count += 1

    # 表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if search_key in para.text:
                        _clear_paragraph_and_insert_image(para, image_path, width_cm)
                        count += 1

    return count


def _clear_paragraph_and_insert_image(para, image_path: str, width_cm: float):
    """清除段落内容并插入图片"""
    # 清除所有 run 的文本
    for run in para.runs:
        run.text = ""

    # 在段落中添加图片
    run = para.add_run()
    run.add_picture(image_path, width=Cm(width_cm))

    # 图片居中
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER


# ─── 批量替换 ─────────────────────────────────────────────

def fill_template(
    docx_path: str,
    output_path: str,
    text_mapping: Dict[str, str],
    image_mapping: Dict[str, str],
    image_width_cm: float = DEFAULT_IMAGE_WIDTH_CM
) -> str:
    """
    一站式模板填充：加载模板 → 替换文本 → 替换图片 → 保存。

    参数:
        docx_path: 模板文件路径
        output_path: 输出文件路径
        text_mapping: 文本占位符映射 {"placeholder_key": "替换值"}
        image_mapping: 图片占位符映射 {"placeholder_key": "图片路径"}
        image_width_cm: 图片宽度

    返回:
        输出文件路径
    """
    doc = Document(docx_path)

    # 替换文本
    for key, value in text_mapping.items():
        n = replace_text_placeholder(doc, key, str(value))
        if n > 0:
            print(f"  [文本] {{{{ {key} }}}} -> {value} ({n}处)")

    # 替换图片
    for key, img_path in image_mapping.items():
        n = replace_image_placeholder(doc, key, img_path, image_width_cm)
        if n > 0:
            print(f"  [图片] {{{{ {key} }}}} -> {img_path} ({n}处)")

    # 保存
    doc.save(output_path)
    print(f"\n✅ 文档已保存: {output_path}")
    return output_path


# ─── 表格单元格操作 ────────────────────────────────────────

def find_cell_by_keyword(doc: Document, keyword: str, table_index: int = 0):
    """
    在指定表格中查找包含关键词的第一个单元格。

    参数:
        doc: Document 对象
        keyword: 要搜索的关键词
        table_index: 表格索引（默认第1个表格）

    返回:
        (cell, row_index, col_index) 或 (None, -1, -1)
    """
    if table_index >= len(doc.tables):
        return None, -1, -1

    table = doc.tables[table_index]
    for ri, row in enumerate(table.rows):
        for ci, cell in enumerate(row.cells):
            if keyword in cell.text:
                return cell, ri, ci
    return None, -1, -1


def replace_cell_content(cell, new_text: str, bold: bool = False, font_size_pt: float = 9):
    """
    完全替换一个单元格的内容。

    参数:
        cell: 要替换的单元格对象
        new_text: 新文本（支持 \\n 换行，会自动创建多个段落）
        bold: 是否加粗
        font_size_pt: 字体大小
    """
    # 清除所有现有段落
    for para in cell.paragraphs:
        for run in para.runs:
            run.text = ""

    paragraphs = new_text.split('\n')
    first = True
    for para_text in paragraphs:
        if not para_text.strip():
            continue
        if first:
            para = cell.paragraphs[0]
            first = False
        else:
            para = cell.add_paragraph()

        run = para.add_run(para_text.strip())
        run.font.size = Pt(font_size_pt)
        run.font.bold = bold


def insert_images_into_cell(
    cell,
    images: list,  # [{"path": "...", "label": "Defect Type", "label_en": "..."}, ...]
    width_cm: float = DEFAULT_IMAGE_WIDTH_CM,
    images_per_row: int = 3
):
    """
    在单元格中插入多张图片，每张图带标签。

    参数:
        cell: 目标单元格
        images: 图片信息列表 [{"path": str, "label": str}, ...]
        width_cm: 每张图片宽度
        images_per_row: 每行放几张图
    """
    # 清除原有内容
    for para in cell.paragraphs:
        for run in para.runs:
            run.text = ""

    if not images:
        para = cell.paragraphs[0]
        para.add_run("(No images available)")
        return

    # 使用第一个段落
    first_para = cell.paragraphs[0]
    first_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    for i, img_info in enumerate(images):
        img_path = img_info.get("path", "")
        label = img_info.get("label", "")

        if not img_path or not Path(img_path).exists():
            continue

        # 添加图片
        try:
            run = first_para.add_run()
            run.add_picture(img_path, width=Cm(width_cm))

            # 图片标签
            if label:
                label_run = first_para.add_run(f"\n{label}\n")
                label_run.font.size = Pt(8)
                label_run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

            # 图片间距
            spacer = first_para.add_run("  ")

        except Exception as e:
            print(f"  [警告] 插入图片失败: {img_path} - {e}")


# ─── 段落操作 ──────────────────────────────────────────────

def remove_paragraph_by_keyword(cell, keyword: str) -> bool:
    """
    删除单元格中包含关键词的段落。

    参数:
        cell: 表格单元格对象
        keyword: 要匹配的关键词

    返回:
        True 表示找到并删除了段落
    """
    for para in cell.paragraphs:
        if keyword in para.text:
            # 获取该段落的 XML 元素并从单元格中移除
            p_element = para._element
            p_element.getparent().remove(p_element)
            return True
    return False


def remove_paragraphs_by_keywords(cell, keywords: list) -> int:
    """
    删除单元格中包含任意关键词的所有段落。

    参数:
        cell: 表格单元格对象
        keywords: 关键词列表

    返回:
        删除的段落数
    """
    count = 0
    for para in list(cell.paragraphs):
        for kw in keywords:
            if kw in para.text:
                p_element = para._element
                p_element.getparent().remove(p_element)
                count += 1
                break
    return count


def replace_plain_text_in_cell(cell, old_text: str, new_text: str) -> int:
    """
    在指定单元格中将普通文本（非占位符）替换为新文本。

    参数:
        cell: 表格单元格对象
        old_text: 要替换的旧文本
        new_text: 新文本

    返回:
        替换次数
    """
    count = 0
    for para in cell.paragraphs:
        if old_text in para.text:
            for run in para.runs:
                if old_text in run.text:
                    run.text = run.text.replace(old_text, str(new_text))
                    count += 1
    return count


def cleanup_empty_placeholders(text: str) -> str:
    """
    清理因占位符为空导致的多余逗号、空格等残留。

    例如: "A, B, , , ." → "A, B."
          "such as ,  and so on" → ""
    """
    import re
    # 清理连续逗号+空格+逗号：", , ," → ","
    text = re.sub(r',\s*(?:,\s*)+', ', ', text)
    # 清理 " , " → " "
    text = re.sub(r'\s+,\s+', ' ', text)
    # 清理 ", ." → "." (句号前的孤逗号)
    text = re.sub(r',\s*\.', '.', text)
    # 清理开头多余的逗号+空格
    text = re.sub(r'^\s*,\s*', '', text)
    # 清理多个连续空格
    text = re.sub(r'\s{2,}', ' ', text)
    # 清理 "cases of ," → "cases of"
    text = re.sub(r'cases of\s*,', 'cases of', text)
    # 清理 "Specifically, there were cases of ." → ""
    text = re.sub(r"Specifically, there were cases of\s*\.", "", text)
    return text.strip()


# ─── 缺陷合并 ─────────────────────────────────────────────

def normalize_defect_type(name: str) -> str:
    """统一缺陷名的空格和全角括号，保留括号内尺寸等有效信息。"""
    key = re.sub(r'\s+', ' ', str(name or "").strip())
    return key.replace('＞', '>').replace('（', '(').replace('）', ')')


def make_defect_key(disposition: str, defect_type: str) -> str:
    """生成配图/裁剪使用的内部唯一键；同名但入残、入良的缺陷互不覆盖。"""
    group = "accepted" if disposition in ("accepted", "入良") else "rejected"
    return f"{group}::{normalize_defect_type(defect_type)}"


def merge_defects(defects_list, translations=None, disposition="rejected"):
    """
    合并同一处置分组内的残次品与微瑕：同名数量累加，按数量降序排列。

    参数:
        defects_list: 已按入残或入良分流后的 DefectItem 列表
        translations: 缺陷类型中→英翻译字典
        disposition: "rejected"（入残）或 "accepted"（入良）

    返回:
        [{"key", "defect_type", "reason_en", "count", "image_path",
          "disposition"}, ...]
    """
    merged = {}

    def add_item(defect_type, count, image_path):
        if not defect_type:
            return
        normalized = normalize_defect_type(defect_type)
        if normalized not in merged:
            merged[normalized] = {
                "key": make_defect_key(disposition, defect_type),
                "defect_type": defect_type.strip(),
                "count": 0,
                "image_path": image_path or "",
                "disposition": disposition,
                "sources": [],  # 合并来源 [{name, count}]，供人工合并复核/拆分
            }
        merged[normalized]["count"] += count or 0
        merged[normalized]["sources"].append(
            {"name": defect_type.strip(), "count": count or 0})
        if not merged[normalized]["image_path"] and image_path:
            merged[normalized]["image_path"] = image_path

    for d in defects_list:
        add_item(d.defect_type, d.defect_count, d.image_path)
        add_item(d.minor_defect_type, d.minor_defect_count, d.image_path)

    result = list(merged.values())
    result.sort(key=lambda x: x["count"], reverse=True)

    for item in result:
        if translations:
            item["reason_en"] = translations.get(item["defect_type"], item["defect_type"])
        else:
            item["reason_en"] = item["defect_type"]

    return result


def build_defect_summary_text(merged_defects, total_count):
    """
    根据合并后的缺陷列表构建 R5 文字描述的缺陷汇总部分。

    参数:
        merged_defects: merge_defects() 的返回结果
        total_count: 缺陷总数

    返回:
        str: 缺陷汇总文本（英文），例如：
              "9880 boxes were found to be defective, including
               Indentation (6932 boxes), Breakage (1178 boxes), ..."
    """
    if not merged_defects:
        return ""

    parts = []
    for d in merged_defects:
        reason = d.get("reason_en", d.get("defect_type", ""))
        count = d.get("count", 0)
        if reason and count > 0:
            parts.append(f"{reason} ({count} boxes)")

    if not parts:
        return ""

    return f"{total_count} boxes were found to be defective, including " + ", ".join(parts) + "."


# ─── 嵌套表格操作（R5 单元格内的 3×6 缺陷明细表）─────────

def plan_nested_table_layout(total: int, max_cols: int = 6) -> List[int]:
    """
    规划嵌套表格的行布局：每行最多 max_cols 个缺陷，超过时拆成多行，
    各行数量尽量平均（前面的行最多比后面的行多 1 个）。

    示例（max_cols=6）：
        6  → [6]（单行）
        8  → [4, 4]
        9  → [5, 4]
        7  → [4, 3]
        13 → [5, 4, 4]
        19 → [5, 5, 5, 4]
    示例（max_cols=5，入良表）：
        6  → [3, 3]
        10 → [5, 5]
        11 → [4, 4, 3]

    返回:
        每行的缺陷数量列表（前面的行数量 >= 后面的行数量）
    """
    if total <= 0:
        return []
    rows = max(1, (total + max_cols - 1) // max_cols)
    base, extra = divmod(total, rows)
    return [base + (1 if i < extra else 0) for i in range(rows)]


def nested_table_max_cols(cell, table_index: int = 0) -> int:
    """
    读取嵌套表格模板自带的列数（tblGrid 列数），作为每行缺陷数上限。

    新模板：入残表 6 列、入良表 5 列——布局按各自模板的列数来，
    避免 6 个入良塞进 5 列表格导致格子变窄。

    注意：表格被填充重建后网格列数会变，所以调用方须在填充前
    获取本值（或保证所查表格仍是模板原状，如「先克隆后填充」）。
    """
    t = get_nested_table(cell, table_index)
    if t is None:
        return 6
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    grid = t.find('{%s}tblGrid' % ns_w)
    if grid is None:
        return 6
    n = len(grid.findall('{%s}gridCol' % ns_w))
    return n if n > 0 else 6

def get_cell_direct_text(cell) -> str:
    """
    获取单元格中直接段落文本，排除嵌套表格中的内容。

    python-docx 的 cell.text 已经只包含直接段落，此函数做明确标记。
    """
    return cell.text


def set_cell_direct_text(cell, new_text: str, font_size_pt: float = 9):
    """
    替换单元格直接段落的文本，保留嵌套表格结构不变。

    参数:
        cell: 表格单元格对象
        new_text: 新文本
        font_size_pt: 字体大小
    """
    # 清除所有直接段落的 run 文本
    for para in cell.paragraphs:
        for run in para.runs:
            run.text = ""

    # 在第一个段落写入新文本
    if cell.paragraphs:
        first_para = cell.paragraphs[0]
        run = first_para.add_run(new_text.strip())
        run.font.size = Pt(font_size_pt)


def get_nested_table(cell, index: int = 0):
    """
    获取单元格内第 index 个嵌套表格的 XML 元素。

    参数:
        cell: 表格单元格对象
        index: 嵌套表格序号（默认第一个）

    返回:
        lxml 元素 或 None
    """
    nested = cell._element.findall('.//' + qn('w:tbl'))
    if index < len(nested):
        return nested[index]
    return None


def fill_nested_table_defects(
    doc: Document,
    r5_cell,
    defects_data: list,
    image_width_cm: float = 4.0,
    table_index: int = 0,
) -> int:
    """
    填充 R5 单元格内第 table_index 个嵌套表格的缺陷图片、原因和数量。

    嵌套表格结构（每组 3 行）：
        Row 0: 缺陷图片
        Row 1: 英文缺陷名
        Row 2: "X boxes"

    列数与行数按 plan_nested_table_layout 自动规划：每行最多 6 个，
    多行时上下两行尽量平均（如 8 个 → 每行 4 个；9 个 → 5 + 4）。

    参数:
        doc: Document 对象
        r5_cell: R5 表格单元格
        defects_data: 缺陷数据列表 [{"image_path": str, "reason_en": str,
                       "count": int, "crop_box": tuple}, ...]
        image_width_cm: 每张图片宽度（厘米）
        table_index: 填充第几个嵌套表格（0=第一个，即入残表；1=第二个，即入良表）

    返回:
        成功插入的图片数量
    """
    nested_tbl = get_nested_table(r5_cell, table_index)
    if nested_tbl is None:
        print(f"  [警告] R5 单元格内未找到第 {table_index} 个嵌套表格")
        return 0
    return _fill_nested_table_element(doc, nested_tbl, defects_data, image_width_cm)


def _fill_nested_table_element(
    doc: Document,
    nested_tbl,
    defects_data: list,
    image_width_cm: float = 4.0,
) -> int:
    """对任意一个 w:tbl 元素执行缺陷图片/原因/数量填充（fill_nested_table_defects 的核心）。

    每次调用都会按 plan_nested_table_layout 重建表格：
    1. tblGrid 重建为等宽 cols 列（cols = 最长行的数量）；
    2. 旧行全部移除，按布局克隆模板行（前 3 行）并重建每行单元格；
       短行的最后一格用 gridSpan 横跨剩余列，保证表格满宽无空洞；
    3. 逐格填充图片/原因/数量；
    4. 图片行行高固定 3.0cm。
    """
    import copy
    import hashlib

    # 命名空间
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    ns_a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ns_wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    ns_pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture'

    rows = nested_tbl.findall('{%s}tr' % ns_w)
    if len(rows) < 3:
        print(f"  [警告] 嵌套表格行数不足（期望≥3，实际{len(rows)}）")
        return 0

    total_defects = len(defects_data)

    # ── 0. 读取模板自带列数，作为每行缺陷数上限 ──
    # 注意：本函数会重建网格，调用前请保证表格仍是模板原状
    # （克隆表须在源表被填充前克隆，否则会继承已重建的网格列数）。
    grid = nested_tbl.find('{%s}tblGrid' % ns_w)
    native_cols = 0
    if grid is not None:
        native_cols = len(grid.findall('{%s}gridCol' % ns_w))
    max_cols = native_cols if native_cols > 0 else 6

    lengths = plan_nested_table_layout(total_defects, max_cols)
    if not lengths:
        # 无缺陷：清空模板所有单元格（保持表结构不变）
        for row in rows:
            for tc in row.findall('{%s}tc' % ns_w):
                _clear_nested_cell_text(tc, ns_w)
        return 0

    cols = lengths[0]

    # ── 1. 重建 tblGrid（cols 列等宽，总宽保持与原表一致）──
    grid = nested_tbl.find('{%s}tblGrid' % ns_w)
    if grid is None:
        grid = nested_tbl.makeelement('{%s}tblGrid' % ns_w, {})
        nested_tbl.insert(0, grid)
    total_w = 0
    for gc in grid.findall('{%s}gridCol' % ns_w):
        try:
            total_w += int(gc.get('{%s}w' % ns_w) or 0)
        except ValueError:
            pass
    if total_w <= 0:
        total_w = 1697 * 6
    for gc in list(grid):
        grid.remove(gc)
    cell_w = total_w // cols
    for _ in range(cols):
        gc = grid.makeelement('{%s}gridCol' % ns_w, {})
        gc.set('{%s}w' % ns_w, str(cell_w))
        grid.append(gc)

    # ── 2. 保存模板行（前 3 行），清空旧行并按新布局重建 ──
    tmpl_rows = [copy.deepcopy(r) for r in rows[:3]]
    for r in list(rows):
        nested_tbl.remove(r)

    new_rows = []
    for k in lengths:
        for j in range(3):
            row_el = copy.deepcopy(tmpl_rows[j])
            _rebuild_row_cells(row_el, ns_w, k, cell_w, cols)
            nested_tbl.append(row_el)
            new_rows.append(row_el)

    # ── 3. 逐格填充 ──
    filled = 0
    idx = 0
    for g, k in enumerate(lengths):
        base_row = g * 3
        img_row = new_rows[base_row + 0]
        reason_row = new_rows[base_row + 1]
        count_row = new_rows[base_row + 2]

        img_cells = img_row.findall('{%s}tc' % ns_w)
        reason_cells = reason_row.findall('{%s}tc' % ns_w)
        count_cells = count_row.findall('{%s}tc' % ns_w)

        for col_idx in range(k):
            d = defects_data[idx]
            idx += 1
            img_path = d.get("image_path", "")
            reason_en = d.get("reason_en", "")
            count = d.get("count", 0)

            # Row 0: 缺陷图片 — 裁剪 + 标准化后插入
            if img_path and Path(img_path).exists():
                try:
                    processed_dir = os.path.join(
                        os.path.dirname(img_path) or ".", "_processed"
                    )
                    crop_box = d.get("crop_box", None)
                    safe_name = _sanitize_filename(reason_en or "defect")
                    if len(safe_name) > 30:
                        # 长名称截断可能冲突：保留前 24 字符 + 5 位哈希
                        safe_name = (
                            safe_name[:24] + "_"
                            + hashlib.md5(safe_name.encode("utf-8")).hexdigest()[:5]
                        )
                    processed_path = crop_and_standardize_image(
                        img_path,
                        os.path.join(processed_dir, f"{safe_name}_crop.jpg"),
                        crop_box=crop_box
                    )
                    _replace_nested_cell_with_image(
                        doc, img_cells[col_idx], processed_path, image_width_cm,
                        ns_w, ns_a, ns_r, ns_wp, ns_pic
                    )
                    filled += 1
                except Exception as e:
                    print(f"  [警告] 图片处理失败 [{reason_en}]: {e}")
                    _clear_nested_cell_text(img_cells[col_idx], ns_w)
                    _set_nested_cell_text(reason_cells[col_idx],
                                          f"{reason_en} (no image)", ns_w)
            else:
                _clear_nested_cell_text(img_cells[col_idx], ns_w)

            # Row 1: 缺陷原因（英文）
            _set_nested_cell_text(reason_cells[col_idx],
                                  str(reason_en) if reason_en else "", ns_w)

            # Row 2: 缺陷数量
            _set_nested_cell_text(count_cells[col_idx],
                                  f"{count} boxes" if count else "", ns_w)

    # ── 4. 图片行高 = 3.0cm ──
    # 注意：w:trHeight 的 val 单位是 twips（1/20 磅，1440/英寸），不是 EMU！
    # 3cm = 3 / 2.54 * 1440 ≈ 1701 twips
    row_height_twips = int(round(3.0 / 2.54 * 1440))
    for g in range(len(lengths)):
        img_row = new_rows[g * 3]
        # 确保有 trPr 元素
        tr_pr = img_row.find('{%s}trPr' % ns_w)
        if tr_pr is None:
            tr_pr = img_row.makeelement('{%s}trPr' % ns_w, {})
            img_row.insert(0, tr_pr)
        # 设置行高
        tr_height = tr_pr.find('{%s}trHeight' % ns_w)
        if tr_height is None:
            tr_height = tr_pr.makeelement('{%s}trHeight' % ns_w, {})
            tr_pr.append(tr_height)
        tr_height.set('{%s}val' % ns_w, str(row_height_twips))
        tr_height.set('{%s}hRule' % ns_w, 'exact')

    if len(lengths) > 1:
        print(f"  [嵌套表] {total_defects} 种缺陷 → {len(lengths)} 行 {lengths}"
              f"（每行 {cols} 列）")

    return filled


def _rebuild_row_cells(row_el, ns_w: str, num_cells: int, cell_w: int, cols: int):
    """
    把一行重建为 num_cells 个等宽单元格。

    单元格格式模板取该行第一个 tc（保留边框/字体等属性）。
    若 num_cells < cols，最后一格用 gridSpan 横跨 (cols - num_cells + 1) 列，
    保证整行铺满表格宽度、不出现空缺格。
    """
    import copy
    tcs = row_el.findall('{%s}tc' % ns_w)
    if not tcs:
        return
    tmpl_tc = copy.deepcopy(tcs[0])
    for tc in tcs:
        row_el.remove(tc)

    span = cols - num_cells + 1 if num_cells < cols else 0
    for i in range(num_cells):
        tc = copy.deepcopy(tmpl_tc)
        tcPr = tc.find('{%s}tcPr' % ns_w)
        if tcPr is None:
            tcPr = tc.makeelement('{%s}tcPr' % ns_w, {})
            tc.insert(0, tcPr)
        tcW = tcPr.find('{%s}tcW' % ns_w)
        if tcW is None:
            tcW = tcPr.makeelement('{%s}tcW' % ns_w, {})
            tcPr.append(tcW)
        is_last = (i == num_cells - 1)
        w = cell_w * span if (span and is_last) else cell_w
        tcW.set('{%s}w' % ns_w, str(w))
        tcW.set('{%s}type' % ns_w, 'dxa')
        if span and is_last:
            gs = tcPr.makeelement('{%s}gridSpan' % ns_w, {})
            gs.set('{%s}val' % ns_w, str(span))
            # OOXML 顺序要求 gridSpan 紧跟 tcW 之后
            tcW.addnext(gs)
        row_el.append(tc)


def clone_nested_table(r5_cell, source_index: int = 0):
    """
    克隆 R5 单元格内第 source_index 个嵌套表格，追加到单元格末尾，返回新表元素。

    用于在入残表格之后追加一个同款（3行6列）的入良表格。

    注意：
    1. 请在源表被填充之前克隆（克隆表会继承源表当时的网格列数，
       若源表已被填充重建，克隆表的每行上限也会随之改变）；
    2. OOXML 要求 w:tc 以段落（w:p）结尾。若单元格最后一个块级元素是
       w:tbl，Word 打开时会报“文件已损坏”并在修复时丢弃/破坏该表格
       （表现为入良表图片丢失）。因此克隆表之后必须补一个空段落。
    """
    import copy
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    src = get_nested_table(r5_cell, source_index)
    if src is None:
        print(f"  [警告] 未找到第 {source_index} 个嵌套表格用于克隆")
        return None

    cloned = copy.deepcopy(src)
    tc_el = r5_cell._element
    tc_el.append(cloned)
    # Word 要求单元格以段落结尾，追加空段落兜底
    p = tc_el.makeelement('{%s}p' % ns_w, {})
    tc_el.append(p)
    return cloned


def insert_paragraph_before_table(cell, text: str, table_el, font_size_pt: float = 9):
    """
    在指定 w:tbl 元素之前插入一个文字段落。

    用于旧模板兼容路径：入良总结段需要放在克隆的入良表上方。
    """
    from docx.shared import Pt
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    p = table_el.makeelement('{%s}p' % ns_w, {})
    r = p.makeelement('{%s}r' % ns_w, {})
    rPr = r.makeelement('{%s}rPr' % ns_w, {})
    sz = rPr.makeelement('{%s}sz' % ns_w, {})
    sz.set('{%s}val' % ns_w, str(int(font_size_pt * 2)))
    rPr.append(sz)
    r.append(rPr)
    t = r.makeelement('{%s}t' % ns_w, {})
    t.text = str(text)
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    p.append(r)
    table_el.addprevious(p)
    return p


def build_accepted_summary_text(accepted_defects, accepted_total):
    """
    用固定模板拼接入良英文说明段（不调用 AI）。

    固定句式（用户指定）：
        There are also some products with flaws, such as [缺陷原因1],
        [缺陷原因2]... These flaws are considered acceptable, but please
        be aware of such situations next time.

    参数:
        accepted_defects: merge_defects(..., disposition="accepted") 的结果
        accepted_total: 入良总数（保留参数以兼容旧调用，本句式中不使用）

    返回:
        str，例如 "There are also some products with flaws, such as
        Label Wrinkle, Cap Leakage. These flaws are considered acceptable,
        but please be aware of such situations next time."
    """
    if not accepted_defects:
        return ""

    parts = []
    for d in accepted_defects:
        reason = d.get("reason_en", d.get("defect_type", ""))
        if reason:
            parts.append(reason)
    if not parts:
        return ""

    listed = ", ".join(parts)
    return (
        f"There are also some products with flaws, such as {listed}. "
        f"These flaws are considered acceptable, but please be aware of "
        f"such situations next time."
    )


def append_paragraph_to_cell(cell, text: str, font_size_pt: float = 9):
    """在单元格末尾追加一个新段落（不清空已有内容）。"""
    from docx.shared import Pt
    para = cell.add_paragraph()
    run = para.add_run(str(text))
    run.font.size = Pt(font_size_pt)
    return para


def _sanitize_filename(name: str) -> str:
    """Remove characters that are invalid in Windows filenames."""
    import re
    # Windows forbidden: < > : " / \ | ? *
    name = re.sub(r'[<>:"/\\|?*]', '_', name)
    # Also strip trailing dots and spaces
    name = name.rstrip('. ')
    # Limit length (Windows MAX_PATH = 260, keep filename short)
    if len(name) > 80:
        name = name[:80]
    return name


def _clear_nested_cell_text(cell_element, ns_w: str):
    """清除嵌套表格单元格内所有文本和图片内容（保留空段落）。

    图片必须一并移除：入良表是克隆入残表得到的（克隆时源表已填好图片），
    未使用/无图的格子若只清文字，会残留克隆来的入残图片。
    """
    for p in cell_element.findall('{%s}p' % ns_w):
        for r in p.findall('{%s}r' % ns_w):
            # 移除图片（w:drawing 为 DrawingML，w:pict 为旧版 VML）
            for drawing in r.findall('{%s}drawing' % ns_w):
                r.remove(drawing)
            for pict in r.findall('{%s}pict' % ns_w):
                r.remove(pict)
            for t in r.findall('{%s}t' % ns_w):
                t.text = ""
                t.set(qn('xml:space'), 'preserve')


def _set_nested_cell_text(cell_element, text: str, ns_w: str):
    """设置嵌套表格单元格的文本内容"""
    # 清除现有段落中的文本
    for p in cell_element.findall('{%s}p' % ns_w):
        for r in p.findall('{%s}r' % ns_w):
            for t in r.findall('{%s}t' % ns_w):
                t.text = ""
                t.set(qn('xml:space'), 'preserve')

    # 在第一个段落的第一个 run 中写入新文本
    first_p = cell_element.find('{%s}p' % ns_w)
    if first_p is not None:
        first_r = first_p.find('{%s}r' % ns_w)
        if first_r is not None:
            first_t = first_r.find('{%s}t' % ns_w)
            if first_t is not None:
                first_t.text = str(text)
                first_t.set(qn('xml:space'), 'preserve')
                return

    # 如果没有 run/t，创建新的
    if first_p is None:
        first_p = cell_element.makeelement('{%s}p' % ns_w, {})
        cell_element.insert(0, first_p)
    new_r = first_p.makeelement('{%s}r' % ns_w, {})
    first_p.append(new_r)
    new_t = new_r.makeelement('{%s}t' % ns_w, {})
    new_t.text = str(text)
    new_t.set(qn('xml:space'), 'preserve')
    new_r.append(new_t)


def _replace_nested_cell_with_image(
    doc: Document,
    cell_element,
    image_path: str,
    width_cm: float,
    ns_w: str,
    ns_a: str,
    _ns_r: str,
    ns_wp: str,
    ns_pic: str
):
    """将嵌套表格单元格中的占位符替换为实际图片（固定 3cm×3cm）"""
    from docx.shared import Emu

    # 清除现有段落
    for p in list(cell_element.findall('{%s}p' % ns_w)):
        cell_element.remove(p)

    # 获取或创建图片 part（返回 rId, Image 元组）
    r_id, _ = doc.part.get_or_add_image(image_path)

    # 固定尺寸：3cm × 3cm 正方形
    width_emu = int(Cm(3.0))
    height_emu = int(Cm(3.0))

    # 生成唯一 ID
    import random
    uid = random.randint(1, 999999)

    # 构建 inline image XML
    from lxml import etree

    drawing_xml = (
        f'<w:drawing xmlns:w="{ns_w}" xmlns:wp="{ns_wp}" '
        f'xmlns:a="{ns_a}" xmlns:r="{_ns_r}" xmlns:pic="{ns_pic}">'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{width_emu}" cy="{height_emu}"/>'
        f'<wp:docPr id="{uid}" name="defect_{uid}.jpg"/>'
        f'<a:graphic>'
        f'<a:graphicData uri="{ns_pic}">'
        f'<pic:pic>'
        f'<pic:nvPicPr>'
        f'<pic:cNvPr id="0" name="defect.jpg"/>'
        f'<pic:cNvPicPr/>'
        f'</pic:nvPicPr>'
        f'<pic:blipFill>'
        f'<a:blip r:embed="{r_id}"/>'
        f'<a:stretch><a:fillRect/></a:stretch>'
        f'</pic:blipFill>'
        f'<pic:spPr>'
        f'<a:xfrm><a:ext cx="{width_emu}" cy="{height_emu}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'</pic:spPr>'
        f'</pic:pic>'
        f'</a:graphicData>'
        f'</a:graphic>'
        f'</wp:inline>'
        f'</w:drawing>'
    )

    drawing_el = etree.fromstring(drawing_xml.encode('utf-8'))

    # 创建新段落，包含图片
    new_p = cell_element.makeelement('{%s}p' % ns_w, {})
    cell_element.append(new_p)
    new_r = new_p.makeelement('{%s}r' % ns_w, {})
    new_p.append(new_r)
    new_r.append(drawing_el)


# ─── 辅助：加载文档 ───────────────────────────────────────

def load_template(docx_path: str) -> Document:
    """加载 Word 模板，返回 Document 对象"""
    if not Path(docx_path).exists():
        raise FileNotFoundError(f"模板文件不存在: {docx_path}")
    return Document(docx_path)


# ═══════════════════════════════════════════════════════════
# 图片处理：尺手动裁剪 + 尺寸标准化
# ═══════════════════════════════════════════════════════════

# 目标图片尺寸（宽×高，厘米）— 正方形，适合嵌套表格单元格
TARGET_IMAGE_W_CM = 3.0
TARGET_IMAGE_H_CM = 3.0


def _is_landscape(img) -> bool:
    """判断图片是否为横向（宽 > 高）"""
    from PIL import Image as PILImage
    if isinstance(img, str):
        img = PILImage.open(img)
    return img.size[0] > img.size[1]


def _auto_rotate_if_landscape(img):
    """如果图片是横向拍摄的，旋转 90° 使其变为竖版"""
    from PIL import Image as PILImage
    if _is_landscape(img):
        if isinstance(img, str):
            img = PILImage.open(img)
        return img.rotate(90, expand=True)
    if isinstance(img, str):
        return PILImage.open(img)
    return img


def standardize_defect_image(image_path: str, output_path: str) -> str:
    """
    标准化缺陷图片尺寸：自动旋转横图 → 居中裁剪 → 缩放。

    目标比例：宽 2.8cm / 高 4.2cm ≈ 0.667（竖版）
    - 如果原图是横向（宽>高），先旋转 90°
    - 居中裁剪到目标比例
    - 缩放到标准像素尺寸（300 DPI）

    参数:
        image_path: 原始图片路径
        output_path: 输出路径

    返回:
        标准化后的图片路径
    """
    from PIL import Image as PILImage

    img = PILImage.open(image_path)

    # Step 1: 横向图自动旋转
    if img.size[0] > img.size[1]:
        img = img.rotate(90, expand=True)

    orig_w, orig_h = img.size

    # Step 2: 居中裁剪到目标比例
    target_ratio = TARGET_IMAGE_W_CM / TARGET_IMAGE_H_CM
    current_ratio = orig_w / orig_h

    if current_ratio > target_ratio:
        new_w = int(orig_h * target_ratio)
        new_h = orig_h
        left = (orig_w - new_w) // 2
        top = 0
    else:
        new_w = orig_w
        new_h = int(orig_w / target_ratio)
        left = 0
        top = (orig_h - new_h) // 2

    img = img.crop((left, top, left + new_w, top + new_h))

    # Step 3: 缩放到标准输出尺寸（300 DPI）
    output_w = int(TARGET_IMAGE_W_CM / 2.54 * 300)
    output_h = int(TARGET_IMAGE_H_CM / 2.54 * 300)
    img = img.resize((output_w, output_h), PILImage.LANCZOS)

    os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else ".", exist_ok=True)
    img.save(output_path, quality=95)
    return output_path


def crop_and_standardize_image(image_path: str, output_path: str,
                               crop_box: tuple = None) -> str:
    """
    按指定裁剪框裁剪图片，然后标准化尺寸。

    流程：
    1. 自动旋转（横图 → 竖版）
    2. 按 crop_box 裁剪（如为 None 则居中裁剪）
    3. 缩放到标准尺寸 2.8×4.2cm @300DPI

    参数:
        image_path: 原始图片路径
        output_path: 输出路径
        crop_box: (left, top, right, bottom) 像素坐标，基于旋转后的图片。
                  None 表示居中裁剪。

    返回:
        处理后的图片路径
    """
    from PIL import Image as PILImage

    img = PILImage.open(image_path)

    # Step 1: 横向图自动旋转
    if img.size[0] > img.size[1]:
        img = img.rotate(90, expand=True)

    orig_w, orig_h = img.size
    target_ratio = TARGET_IMAGE_W_CM / TARGET_IMAGE_H_CM

    # Step 2: 按 crop_box 或居中裁剪
    if crop_box and len(crop_box) == 4:
        left, top, right, bottom = crop_box
        # 确保裁剪框在图片范围内
        left = max(0, min(left, orig_w - 1))
        top = max(0, min(top, orig_h - 1))
        right = max(left + 10, min(right, orig_w))
        bottom = max(top + 10, min(bottom, orig_h))
        img = img.crop((left, top, right, bottom))
    else:
        # 居中裁剪到目标比例
        current_ratio = orig_w / orig_h
        if current_ratio > target_ratio:
            new_w = int(orig_h * target_ratio)
            new_h = orig_h
            left = (orig_w - new_w) // 2
            top = 0
        else:
            new_w = orig_w
            new_h = int(orig_w / target_ratio)
            left = 0
            top = (orig_h - new_h) // 2
        img = img.crop((left, top, left + new_w, top + new_h))

    # Step 3: 缩放到标准输出尺寸（300 DPI）
    output_w = int(TARGET_IMAGE_W_CM / 2.54 * 300)
    output_h = int(TARGET_IMAGE_H_CM / 2.54 * 300)
    img = img.resize((output_w, output_h), PILImage.LANCZOS)

    os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else ".", exist_ok=True)
    img.save(output_path, quality=95)
    return output_path


def get_image_info(image_path: str) -> dict:
    """
    获取图片的基本信息，供交互界面显示。

    返回:
        {"width": int, "height": int, "is_landscape": bool,
         "rotated_width": int, "rotated_height": int}
        rotated_* 是自动旋转后的尺寸
    """
    from PIL import Image as PILImage

    if not image_path or not Path(image_path).exists():
        return {"width": 0, "height": 0, "is_landscape": False,
                "rotated_width": 0, "rotated_height": 0}

    img = PILImage.open(image_path)
    is_landscape = img.size[0] > img.size[1]

    if is_landscape:
        rotated_w, rotated_h = img.size[1], img.size[0]
    else:
        rotated_w, rotated_h = img.size

    return {
        "width": img.size[0],
        "height": img.size[1],
        "is_landscape": is_landscape,
        "rotated_width": rotated_w,
        "rotated_height": rotated_h,
    }


# ═══════════════════════════════════════════════════════════
# 语言检查：R5 文字中文残留检测与翻译
# ═══════════════════════════════════════════════════════════

def check_chinese_residual(text: str) -> tuple:
    """
    检查文本中是否包含中文字符。

    参数:
        text: 待检查的文本

    返回:
        (has_chinese: bool, chinese_fragments: list[str])
    """
    chinese_pattern = re.compile(r'[一-鿿　-〿＀-￯]+')
    fragments = chinese_pattern.findall(text)
    return len(fragments) > 0, fragments


def remove_chinese_from_text(text: str, translations: dict = None) -> str:
    """
    检测并移除文本中的中文，替换为英文翻译。

    策略：将整段文本发给 AI，指示保留所有已有英文不变，仅翻译中文部分。
    这比逐片段翻译更准确，因为 AI 能理解上下文（如"30粒"="30 capsules"而非"30 grain"）。

    参数:
        text: 含可能中文的文本
        translations: 可选的中→英翻译映射 {"中文": "English"}

    返回:
        清理后的纯英文文本
    """
    has_cn, fragments = check_chinese_residual(text)
    if not has_cn:
        return text

    print(f"  [语言检查] 发现 {len(fragments)} 处中文残留: {fragments[:5]}...")

    # 如果有预翻译映射，先直接替换
    if translations:
        for frag in set(fragments):
            if frag in translations:
                text = text.replace(frag, translations[frag])
        has_cn, fragments = check_chinese_residual(text)
        if not has_cn:
            return text

    # 使用 AI 整段翻译：保留已有英文，只翻译中文
    try:
        from deepseek_client import chat
        TRANSLATE_SYSTEM = (
            "You are a professional translator for pharmaceutical/health product quality inspection reports. "
            "Your task: translate ALL Chinese text in the given paragraph into professional English. "
            "CRITICAL RULES:\n"
            "1. Keep ALL existing English text EXACTLY as-is — do not modify, rephrase, or rearrange it.\n"
            "2. Only translate the Chinese parts, inserting the English translation naturally.\n"
            "3. Use proper pharmaceutical/health product terminology (e.g., '胶囊'='capsules', '粒'='capsules', "
            "'片'='tablets', '瓶'='bottles').\n"
            "4. Product names: translate meaningfully, keeping the brand name (e.g., 'BYHEALTH汤臣倍健'='BYHEALTH').\n"
            "5. Return the COMPLETE text with Chinese replaced by English. No explanations."
        )
        result = chat(TRANSLATE_SYSTEM, f"Translate Chinese in:\n\n{text}")
        if result and len(result) > len(text) * 0.3:
            text = result.strip()
            print(f"  [语言检查] 整段上下文翻译完成")

            # 再次检查
            has_cn, fragments = check_chinese_residual(text)
            if has_cn:
                print(f"  [语言检查] ⚠️ 仍有 {len(fragments)} 处未翻译: {fragments}")
    except Exception as e:
        print(f"  [语言检查] AI翻译失败: {e}，尝试逐片段翻译")
        # 回退：逐片段翻译
        try:
            from deepseek_client import chat
            for frag in set(fragments):
                try:
                    en = chat(
                        "Translate this Chinese text to English in the context of "
                        "a pharmaceutical quality inspection report. Return ONLY the translation.",
                        frag
                    )
                    text = text.replace(frag, en.strip())
                except Exception:
                    pass
        except Exception:
            pass

    return text
