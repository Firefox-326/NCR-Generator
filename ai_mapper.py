# ai_mapper.py
"""AI 语义映射模块 — 所有 DeepSeek 调用集中管理"""

import json
import re
from typing import Dict, List, Any, Optional

from deepseek_client import chat


# ═══════════════════════════════════════════════════════════
# 1. Excel 数据提取
# ═══════════════════════════════════════════════════════════

EXCEL_EXTRACT_SYSTEM = """你是一个质检行业的数据提取助手。你的任务是从 Excel 原始内容中提取结构化数据。

## 输入格式
用户会提供 Excel 的序列化文本，每行格式为：
  [A1] 值1 | [B1] 值2 | [C1] 值3 ...
方括号内是单元格坐标（列字母+行号），后面是该单元格的值。

## 你的任务
仔细阅读所有内容，理解其含义，提取出：

1. **字段 (fields)**：属于"字段名→值"对应关系的单元格对。例如"问题原因: 包装破损"、"缺陷总数: 42"。
2. **表格 (tables)**：明显是表格结构的区域（有表头行和多行数据）。

## 输出格式（严格遵守 JSON）
```json
{
  "fields": {
    "字段名1": "值1",
    "字段名2": "值2"
  },
  "tables": [
    {
      "headers": ["列1名", "列2名", ...],
      "rows": [
        ["行1列1值", "行1列2值", ...],
        ["行2列1值", "行2列2值", ...]
      ]
    }
  ]
}
```

## 注意事项
- fields 中的键应该是简短、有意义的字段名
- 如果某个值在 Excel 中是数字，保留数字格式（不要加引号外的额外字符）
- 忽略明显无关的行（如标题行、说明行、空行）
- 如果无法确定某个区域是字段还是表格，优先归类为 fields
- 只返回 JSON，不要有任何解释文字"""


def extract_excel_data(raw_excel_text: str) -> Dict[str, Any]:
    """
    用 AI 从原始 Excel 文本中提取结构化数据。

    参数:
        raw_excel_text: serialize_for_ai() 的输出

    返回:
        {"fields": {...}, "tables": [...]}
    """
    prompt = f"""请分析以下 Excel 内容，提取所有字段和表格数据：

{raw_excel_text}"""

    print("\n🤖 正在用 AI 分析 Excel 内容...")
    response = chat(EXCEL_EXTRACT_SYSTEM, prompt)

    # 尝试从回复中提取 JSON
    try:
        # 尝试直接解析
        result = json.loads(response)
    except json.JSONDecodeError:
        # 尝试提取 ```json ... ``` 块
        json_match = re.search(r'```(?:json)?\s*([\s\S]*?)```', response)
        if json_match:
            try:
                result = json.loads(json_match.group(1))
            except json.JSONDecodeError:
                print("  [错误] AI 返回的内容无法解析为 JSON")
                print(f"  AI 原始回复:\n{response[:500]}")
                return {"fields": {}, "tables": []}
        else:
            print("  [错误] AI 返回的内容无法解析为 JSON")
            print(f"  AI 原始回复:\n{response[:500]}")
            return {"fields": {}, "tables": []}

    # 确保返回结构完整
    result.setdefault("fields", {})
    result.setdefault("tables", [])
    return result


# ═══════════════════════════════════════════════════════════
# 2. 字段 → 占位符 映射
# ═══════════════════════════════════════════════════════════

FIELD_MAP_SYSTEM = """你是一个文档模板匹配助手。你需要将 Excel 中提取的字段值，匹配到 Word 模板的占位符。

## 输入
1. Excel 提取的字段（键值对）
2. Word 模板中的文本占位符列表（不含 {{}} 符号）

## 你的任务
通过语义理解，将 Excel 字段与模板占位符对应起来。例如：
- Excel 字段 "问题原因" 对应模板占位符 "defect_reason"
- Excel 字段 "缺陷总数" 对应模板占位符 "total_count"

## 输出格式（严格遵守 JSON）
```json
{
  "defect_reason": "从Excel中取出的具体值",
  "total_count": "42"
}
```

## 注意事项
- 输出中的键是占位符名，值是 Excel 中对应的值
- 只输出能匹配上的占位符
- 如果某个占位符没有对应的 Excel 字段，不要包含它
- 只返回 JSON"""


def map_fields_to_placeholders(
    excel_fields: Dict[str, Any],
    text_placeholders: List[str]
) -> Dict[str, str]:
    """
    用 AI 将 Excel 字段映射到模板占位符。

    参数:
        excel_fields: AI 提取的字段 {"字段名": "值"}
        text_placeholders: 模板文本占位符列表

    返回:
        {"placeholder_name": "替换值"}
    """
    if not excel_fields or not text_placeholders:
        print("  [跳过] 没有 Excel 字段或模板占位符，无需映射")
        return {}

    prompt = f"""## Excel 提取的字段
{json.dumps(excel_fields, ensure_ascii=False, indent=2)}

## 模板占位符列表
{json.dumps(text_placeholders, ensure_ascii=False)}

请将 Excel 字段值映射到对应的模板占位符。"""

    print("\n🤖 正在用 AI 映射 Excel 字段 → 模板占位符...")
    response = chat(FIELD_MAP_SYSTEM, prompt)

    try:
        result = json.loads(response)
    except json.JSONDecodeError:
        json_match = re.search(r'```(?:json)?\s*([\s\S]*?)```', response)
        if json_match:
            try:
                result = json.loads(json_match.group(1))
            except json.JSONDecodeError:
                print(f"  [错误] AI 字段映射返回无法解析: {response[:300]}")
                return {}
        else:
            print(f"  [错误] AI 字段映射返回无法解析: {response[:300]}")
            return {}

    print(f"  ✅ 映射完成: {len(result)} 个字段")
    for k, v in result.items():
        print(f"     {{{{ {k} }}}} <- {v}")
    return result


# ═══════════════════════════════════════════════════════════
# 3. 文件夹 → 图片占位符 匹配
# ═══════════════════════════════════════════════════════════

FOLDER_MATCH_SYSTEM = """你是一个文档模板匹配助手。你需要将图片文件夹（缺陷类别）与 Word 模板中的图片占位符进行匹配。

## 输入
1. 文件夹信息：包含原始中文名和翻译后的英文名
2. 模板图片占位符列表（不含 {{}} 符号）

## 匹配规则（按优先级）
1. **关键词包含**：如果占位符名中包含文件夹的中文名或英文名（如 placeholder "image_破损" 包含文件夹中文名"破损"），优先匹配
2. **语义匹配**：如果占位符名和文件夹名含义相近（如 placeholder "defect_photo_1" 和文件夹"破损"虽然没有文字重叠，但第一个图片位置可能对应第一个文件夹），根据序号或含义匹配
3. **顺序匹配**：如果以上规则都不适用，按字母顺序将文件夹与占位符一一对应

## 输出格式（严格遵守 JSON）
```json
{
  "image_破损": "破损",
  "image_划痕": "划痕"
}
```

键是占位符名，值是匹配到的文件夹原始名。
只输出能匹配的占位符。
只返回 JSON。"""


def match_folders_to_images(
    folder_items: list,  # List[FolderItem]
    image_placeholders: List[str]
) -> Dict[str, str]:
    """
    用 AI 将文件夹匹配到模板图片占位符。

    参数:
        folder_items: FolderItem 列表（含 folder_name 和 translated_name）
        image_placeholders: 模板中图片相关占位符列表

    返回:
        {"placeholder_name": "文件夹原始名"}
    """
    if not folder_items or not image_placeholders:
        print("  [跳过] 没有文件夹或图片占位符")
        return {}

    # 构建文件夹信息列表
    folder_info = [
        {
            "folder_name": item.folder_name,
            "translated_name": item.translated_name or item.folder_name
        }
        for item in folder_items
    ]

    prompt = f"""## 文件夹列表
{json.dumps(folder_info, ensure_ascii=False, indent=2)}

## 模板图片占位符
{json.dumps(image_placeholders, ensure_ascii=False)}

请匹配每个图片占位符对应的文件夹。"""

    print("\n🤖 正在用 AI 匹配文件夹 → 图片占位符...")
    response = chat(FOLDER_MATCH_SYSTEM, prompt)

    try:
        result = json.loads(response)
    except json.JSONDecodeError:
        json_match = re.search(r'```(?:json)?\s*([\s\S]*?)```', response)
        if json_match:
            try:
                result = json.loads(json_match.group(1))
            except json.JSONDecodeError:
                print(f"  [错误] AI 文件夹匹配返回无法解析: {response[:300]}")
                return _fallback_folder_match(folder_items, image_placeholders)
        else:
            print(f"  [错误] AI 文件夹匹配返回无法解析: {response[:300]}")
            return _fallback_folder_match(folder_items, image_placeholders)

    # 构建 placeholder → folder_name 映射
    mapping = {}
    for placeholder, folder_name in result.items():
        # 验证 folder_name 确实存在
        matched = next(
            (f for f in folder_items if f.folder_name == folder_name),
            None
        )
        if matched:
            mapping[placeholder] = folder_name
            print(f"     {{{{ {placeholder} }}}} <- 📁 {folder_name}")

    return mapping


def _fallback_folder_match(folder_items: list, image_placeholders: List[str]) -> Dict[str, str]:
    """
    兜底方案：按顺序匹配文件夹和图片占位符。
    """
    print("  ⚠️ 使用兜底方案：按顺序匹配")
    mapping = {}
    sorted_folders = sorted(folder_items, key=lambda f: f.folder_name)
    sorted_placeholders = sorted(image_placeholders)
    for i, placeholder in enumerate(sorted_placeholders):
        if i < len(sorted_folders):
            mapping[placeholder] = sorted_folders[i].folder_name
    return mapping


# ═══════════════════════════════════════════════════════════
# 4. 文件夹名 AI 翻译
# ═══════════════════════════════════════════════════════════

TRANSLATE_SYSTEM = """你是一个有关药品、保健品质检行业的翻译助手。
你的任务是将输入的中文文件夹名去除个数、无效的序号、符号等，并翻译成准确、专业的英文。
只返回翻译结果，不要有任何额外解释。"""


def translate_folder_name(chinese_name: str) -> str:
    """
    用 DeepSeek 翻译中文文件夹名。

    参数:
        chinese_name: 原始中文文件夹名

    返回:
        翻译后的英文名
    """
    return chat(TRANSLATE_SYSTEM, f"请将以下中文文件夹名翻译成英文：{chinese_name}")


# ═══════════════════════════════════════════════════════════
# 5. 缺陷类型翻译（中文 → 英文）
# ═══════════════════════════════════════════════════════════

DEFECT_TRANSLATE_SYSTEM = """你是保健品生产制作、品质控制、生产质控质检行业的资深专家。
将中文的缺陷/瑕疵类型名称**逐字严格翻译**为英文质检术语。

严格规则（最重要——禁止简化）：
1. 必须完整翻译名称的每一个部分，禁止省略、概括或只用一个笼统词代替。
2. 括号内的尺寸/数量/条件说明必须原样保留在译文中。
3. 数字必须原样保留（如 15mm、3件、196）。
4. 以 +、&、加、与 连接的复合缺陷，各部分分别翻译后用相同连接符连接。
5. 使用保健品/药品质检行业的规范英文术语。

示例（必须照此严格程度翻译）：
输入: 大气泡（大于 15mm）+效期模糊可识别
输出: Large bubbles (larger than 15mm) + Expired date that can be recognized
输入: 小气泡（小于 10mm）+轻微磨损+效期模糊可识别
输出: Small bubbles (smaller than 10mm) + Minor wear + Expired date that can be recognized
输入: 效期偏移（已压字）
输出: Use by date moved (pressed/overwritten)

只返回翻译结果，一行一个，与输入顺序一一对应；不要任何额外解释。"""


def translate_defect_types(defect_types: list) -> dict:
    """
    批量翻译缺陷类型名称。

    参数:
        defect_types: 中文缺陷类型名列表，如 ["标签错位（上下错位大于3mm)", "标签内异物（头发）"]

    返回:
        {"中文名": "English Translation"} 映射
    """
    if not defect_types:
        return {}

    # 先清理名称（去掉括号中的细节描述，但保留关键信息）
    cleaned = []
    for dt in defect_types:
        # 去掉中文括号内容但保留关键词
        c = re.sub(r'[（(][^)）]*[)）]', '', dt).strip()
        cleaned.append(c)

    names_list = "\n".join(f"- {c}" for c in cleaned)
    print("\n🤖 翻译缺陷类型名称...")

    response = chat(
        DEFECT_TRANSLATE_SYSTEM,
        f"请将以下缺陷类型翻译为英文质检术语：\n{names_list}"
    )

    # 解析返回（每行一个翻译）
    translations = {}
    lines = [l.strip().lstrip('- ') for l in response.split('\n') if l.strip()]
    for original, translated in zip(defect_types, lines):
        translations[original] = translated
        print(f"     {original} → {translated}")

    return translations


def _core_name(name) -> str:
    """提取缺陷类型的核心语素：去掉括号说明与末尾件数，用于术语库匹配/入库键。"""
    s = re.sub(r'[（(][^)）]*[)）]', '', str(name or "")).strip()
    s = re.sub(r'[\d\s件]+$', '', s).strip()
    return s


def translate_defect_types_checked(defect_types: list, term_db=None):
    """
    带术语库的缺陷类型翻译（AI 优先 + 术语库命中优先 + 待确认新术语）。

    流程：
      1. 语素命中术语库 → 直接用库中译文（不花 AI 调用）
      2. 未命中 → DeepSeek 以「保健品生产质控行业」角色翻译，并标记为待人工确认的新术语

    返回:
        (translations, new_terms)
        translations: {原始缺陷名: 英文}
        new_terms: [{"original","core","en"}, ...] —— 需人工确认后入库的语素
    """
    translations = {}
    new_terms = []
    unmatched = []
    for dt in defect_types:
        term_en = term_db.find(dt) if term_db else None
        if term_en:
            translations[dt] = term_en
        else:
            unmatched.append(dt)

    if unmatched:
        # AI 翻译失败不整体抛异常：降级为"人工确认"，未命中的词进待确认列表
        try:
            ai = translate_defect_types(unmatched) or {}
        except Exception as e:
            print(f"  [翻译] DeepSeek 翻译失败，未命中词将转人工确认: {e}")
            ai = {}
        seen_core = set()
        for dt in unmatched:
            en = str(ai.get(dt, "") or "").strip()
            # AI 返回空、或返回值仍含中文 → 视为翻译失败，留给人工确认填写
            if en and not re.search(r'[\u4e00-\u9fff]', en):
                translations[dt] = en
            core = _core_name(dt)
            if core and core not in seen_core:
                seen_core.add(core)
                new_terms.append({"original": dt, "core": core, "en": en})

    return translations, new_terms


# ═══════════════════════════════════════════════════════════
# 6. R5 缺陷汇总文本 AI 生成
# ═══════════════════════════════════════════════════════════

# NCR 26024 的 R5 文本作为 AI 学习范例
R5_EXAMPLE_DATA = {
    "product_name": "BH Timed-release Activated B Complex+",
    "batch_quantity": 8800,
    "batch_no": "2600424",
    "defective_items": [
        {"type": "Label Misalignment (vertical > 3mm)", "count": 27, "disposition": "入良"},
        {"type": "Foreign Matter Inside Label (hair)", "count": 9, "disposition": "入残"},
        {"type": "Damaged Sealing Ring", "count": 1, "disposition": "入残"},
        {"type": "Double Label", "count": 1, "disposition": "入残"},
        {"type": "Severe Paint Wear", "count": 1, "disposition": "入良"},
        {"type": "Dirty Label", "count": 19, "disposition": "入残"},
        {"type": "Damaged Cap", "count": 1, "disposition": "入良"},
        {"type": "No Expiry Date", "count": 1, "disposition": "入残"},
    ],
    "minor_flaw_items": [
        {"type": "Black Line on Label", "count": 7316},
        {"type": "Blurry Expiry Date (digits legible)", "count": 1410},
        {"type": "Foreign Matter Inside Label (≤2 pieces on front or side)", "count": 3},
        {"type": "Worn and Faded", "count": 11},
    ],
    "total_defective": 60,  # sum of 入残 items
}

R5_EXAMPLE_TEXT = """Out of a total of 8800 products in batches 2600424, 60 bottles were found to be defective. Specifically, there are Label contamination, Foreign matter inside label, Damaged sealing ring, Double label, No expiry date. These products are considered irreparable, we will charge for these. Please conduct an investigation immediately to prevent such incidents from happening again.

There are also some products with flaws, such as Black line on label, Blurry expiry date (digits legible), Label misalignment (vertical> 3mm), Foreign matter inside label (≤2 pieces on front or side), worn and badly faded, Damaged cap. These flaws are considered acceptable, but please be aware of such situations next time.

Please investigate the causes of these abnormal situations and send back the manufacturer response."""

R5_SYSTEM_PROMPT = """你是一个药品、保健品质检行业的专业英文报告撰写助手。
你需要根据理货报告的缺陷数据，生成一段专业的英文缺陷汇总描述，用于填写 NCR (Non-Conformance Report) 表格。

## 写作规范
1. 使用专业的质检英文术语
2. 第一段：总结 serious defects（入残的缺陷），列出缺陷类型，说明这些不可接受
3. 第二段：总结 minor flaws（微瑕、入良的缺陷），列出类型，说明可接受但需注意
4. 第三段：要求供应商调查原因并回复
5. 语气专业、简洁、国际化

## 参考范例
学习下面这个范例的风格、结构和用词，但对新数据生成全新的文本。

范例数据：
- 产品: BH Timed-release Activated B Complex+
- 批数量: 8800
- 批号: 2600424
- 严重缺陷(入残): 标签异物(头发) x9, 密封圈破损 x1, 双标签 x1, 标签脏污 x19, 无效期 x1
- 轻微瑕疵(入良/微瑕): 标签错位 x27, 标签黑线 x7316, 标签异物(≤2个) x3, 磨损掉漆 x11, 效期模糊 x1410, 瓶盖破损 x1

范例输出：
""" + R5_EXAMPLE_TEXT + """

## 注意事项
- 只返回英文文本，不要任何解释
- 缺陷类型名用英文（已提供翻译）
- 数字和事实必须与给定的数据完全一致"""


def generate_r5_text(
    product_name_en: str,
    batch_quantity: str,
    batch_no: str,
    defective_items: list,      # [{"type": "英文缺陷名", "count": int}, ...]  入残
    minor_flaw_items: list,     # [{"type": "英文缺陷名", "count": int}, ...]  入良/微瑕
) -> str:
    """
    用 AI 生成 R5 行的英文缺陷汇总文本。

    参数:
        product_name_en: 产品英文名
        batch_quantity: 批数量
        batch_no: 批次号
        defective_items: 入残的缺陷项列表
        minor_flaw_items: 入良/微瑕的缺陷项列表

    返回:
        生成的英文汇总文本
    """
    total_defective = sum(item.get("count", 0) for item in defective_items)

    data_desc = f"""产品: {product_name_en}
批数量: {batch_quantity}
批号: {batch_no}
严重缺陷总数: {total_defective}

严重缺陷（入残）:
{json.dumps(defective_items, ensure_ascii=False, indent=2)}

轻微瑕疵（入良/微瑕）:
{json.dumps(minor_flaw_items, ensure_ascii=False, indent=2)}"""

    print("\n🤖 正在用 AI 生成 R5 缺陷汇总文本...")
    response = chat(R5_SYSTEM_PROMPT, data_desc)

    print(f"  ✅ R5 文本生成完成 ({len(response)} 字符)")
    return response


# ═══════════════════════════════════════════════════════════
# 7. 缺失信息提示生成
# ═══════════════════════════════════════════════════════════

def generate_missing_info_report(
    missing_fields: list,
    report,
    template_placeholders: list
) -> str:
    """
    生成缺失信息的用户提示报告。

    参数:
        missing_fields: detect_missing_fields() 返回的缺失列表
        report: TallyReport 对象
        template_placeholders: 模板占位符列表

    返回:
        格式化的提示文本
    """
    lines = []
    lines.append("=" * 55)
    lines.append("⚠️  信息完整性检查")
    lines.append("=" * 55)

    if not missing_fields:
        lines.append("✅ 所有模板占位符均已匹配到数据源。")
        return "\n".join(lines)

    lines.append(f"以下 {len(missing_fields)} 个模板占位符缺少数据：")
    lines.append("")
    for m in missing_fields:
        lines.append(f"  ❌ {m}")
    lines.append("")
    lines.append("💡 建议：")
    lines.append("  1. 产品英文名和生产商 → 提供产品对照表 Excel（货号-英文名-生产商）")
    lines.append("  2. 生产日期 → 确认 Excel 中 MFG 列是否有值")
    lines.append("  3. 使用 --product-db 参数指定产品对照表路径")
    lines.append("=" * 55)

    return "\n".join(lines)


# ═══════════════════════════════════════════════════════════
# 8. Excel 通用解析（AI 优先，兼容任意模板列名）
# ═══════════════════════════════════════════════════════════

AI_EXCEL_PARSE_SYSTEM = """你是一个质检理货报告的数据结构化助手。用户会给你一份理货 Excel 的序列化文本，
每行格式为 [列字母行号] 值 | [列字母行号] 值 ...。请理解其结构并提取为 JSON。

这是一份「产品不合格 / 缺陷理货报告」，通常包含两类信息：
1) 产品级信息（整批共享，通常出现在第一行；合并单元格导致后续行该列为空，需要向下填充）：
   货号、品名、批号、生产日期(MFG)、到期日(EXP)、申报/到货数量、良品数量、条码等。
2) 缺陷明细（逐行，每项一行）：缺陷/瑕疵类型名称、数量、处置方式（入残 / 入良）、备注。

输出 JSON 结构（严格遵守）：
{
  "report_title": "报告标题或 null",
  "product": {
    "product_code": "货号",
    "product_name_cn": "产品中文名称",
    "batch_quantity": "申报数量或实际到货数量(数字字符串)",
    "batch_no": "批次号",
    "production_date": "生产日期(yyyy-mm-dd 或原文)",
    "expiry_date": "到期日",
    "barcode": "货品条码",
    "actual_quantity": "实际到货数量",
    "good_quantity": "良品数量",
    "short_over": "少货/多货",
    "other_fields": {}
  },
  "defects": [
    {
      "defect_type": "残次品/严重缺陷 的中文类型名（保留原文，含括号内尺寸等细节）",
      "defect_count": 数量整数,
      "disposition": "入残 或 入良",
      "remark": "备注",
      "minor_defect_type": "微瑕/轻微瑕疵 的中文类型名（无则空字符串）",
      "minor_defect_count": 数量整数,
      "minor_disposition": "入残 或 入良"
    }
  ],
  "notes": ["底部备注行1", "底部备注行2"]
}

规则：
- 向下填充：产品级字段若只在首行有值，后续行空着也视为同一个产品的值。
- disposition 必须规范为 "入残" 或 "入良" 之一。如原文写"请更换封口贴后入良""报废""退货"等，请映射：
  不可接受/报废/退回/拒收 → "入残"；可接受/让步/入良/放行 → "入良"。
- 数量请解析为整数。
- 若某行同时有残次与微瑕两类，可拆成两条（一条填 defect_type，一条填 minor_defect_type）。
- 只返回 JSON，不要任何解释文字。"""


def parse_excel_with_ai(serialized_text: str):
    """
    用 DeepSeek 把序列化后的 Excel 直接解析为 TallyReport 结构。
    兼容任意列名布局的理货模板。

    参数:
        serialized_text: excel_reader.serialize_for_ai() 的输出

    返回:
        TallyReport 对象；解析失败或不完整时返回 None（由调用方回退硬编码逻辑）
    """
    from excel_reader import TallyReport, ProductInfo, DefectItem  # 延迟导入避免循环

    prompt = (
        "请解析以下理货 Excel 内容，按系统指令的 JSON 结构输出：\n\n"
        f"{serialized_text}"
    )

    print("\n🤖 正在用 AI 通用解析 Excel 模板...")
    response = chat(AI_EXCEL_PARSE_SYSTEM, prompt)

    data = _parse_ai_json(response)
    if not data:
        print("  [错误] AI 解析未返回合法 JSON")
        return None

    try:
        p_raw = data.get("product", {}) or {}
        product = ProductInfo(
            product_code=str(p_raw.get("product_code", "") or ""),
            product_name_cn=str(p_raw.get("product_name_cn", "") or ""),
            batch_quantity=str(p_raw.get("batch_quantity", "") or ""),
            batch_no=str(p_raw.get("batch_no", "") or ""),
            production_date=str(p_raw.get("production_date", "") or ""),
            expiry_date=str(p_raw.get("expiry_date", "") or ""),
            barcode=str(p_raw.get("barcode", "") or ""),
            actual_quantity=str(p_raw.get("actual_quantity", "") or ""),
            good_quantity=str(p_raw.get("good_quantity", "") or ""),
            short_over=str(p_raw.get("short_over", "") or ""),
            other_fields=p_raw.get("other_fields", {}) or {},
        )

        defects = []           # 入残：残次品 + 微瑕
        accepted_defects = []  # 入良：残次品 + 微瑕
        for d_raw in data.get("defects", []) or []:
            dt = str(d_raw.get("defect_type", "") or "").strip()
            mdt = str(d_raw.get("minor_defect_type", "") or "").strip()
            disp = str(d_raw.get("disposition", "") or "").strip()
            mdisp = str(d_raw.get("minor_disposition", "") or "").strip()
            rejected = DefectItem()
            accepted = DefectItem()

            if dt and "入残" in disp:
                rejected.defect_type = dt
                rejected.defect_count = _to_int(d_raw.get("defect_count"))
                rejected.disposition = disp
                rejected.remark = str(d_raw.get("remark", "") or "")
            elif dt and "入良" in disp:
                accepted.defect_type = dt
                accepted.defect_count = _to_int(d_raw.get("defect_count"))
                accepted.disposition = disp
                accepted.remark = str(d_raw.get("remark", "") or "")
            elif dt:
                print(f"  ⚠️ 跳过无法识别处置的残次项: {dt} (处置: {disp or '空'})")

            if mdt and "入残" in mdisp:
                rejected.minor_defect_type = mdt
                rejected.minor_defect_count = _to_int(d_raw.get("minor_defect_count"))
                rejected.minor_disposition = mdisp
            elif mdt and "入良" in mdisp:
                accepted.minor_defect_type = mdt
                accepted.minor_defect_count = _to_int(d_raw.get("minor_defect_count"))
                accepted.minor_disposition = mdisp
            elif mdt:
                print(f"  ⚠️ 跳过无法识别处置的微瑕项: {mdt} (处置: {mdisp or '空'})")

            if rejected.defect_type or rejected.minor_defect_type:
                defects.append(rejected)
            if accepted.defect_type or accepted.minor_defect_type:
                accepted_defects.append(accepted)

        report = TallyReport(
            report_title=str(data.get("report_title", "") or ""),
            product=product,
            defects=defects,
            accepted_defects=accepted_defects,
            total_defect_count=sum(d.defect_count for d in defects),
            total_minor_count=sum(d.minor_defect_count for d in defects),
            total_acceptable_count=sum(d.defect_count for d in accepted_defects),
            total_acceptable_minor_count=sum(
                d.minor_defect_count for d in accepted_defects),
            notes=list(data.get("notes", []) or []),
        )
    except Exception as e:
        print(f"  [错误] AI 解析结果结构异常: {e}")
        return None

    # 完整性校验：至少要能拿到产品或缺陷
    has_product = any([
        report.product.product_code,
        report.product.product_name_cn,
        report.product.batch_no,
        report.product.batch_quantity,
    ])
    if not has_product and not report.defects and not report.accepted_defects:
        print("  ⚠️ AI 解析结果过空（无产品也无缺陷），视为失败")
        return None

    rejected_total = report.total_defect_count + report.total_minor_count
    accepted_total = report.total_acceptable_count + report.total_acceptable_minor_count
    print(f"  ✅ AI 解析完成: 产品[{product.product_code}] "
          f"入残 {len(defects)} 项/{rejected_total} 件 | "
          f"入良 {len(accepted_defects)} 项/{accepted_total} 件")
    return report


# ═══════════════════════════════════════════════════════════
# 9. 图片视觉匹配（Qwen-VL）
# ═══════════════════════════════════════════════════════════

VISION_MATCH_SYSTEM = """你是质检图片分类助手。你会看到一张产品缺陷照片。
用户会给出一份「缺陷候选列表」（来自理货 Excel），这是唯一合法的答案集合。
你的任务：判断照片最可能对应列表中的哪一项（闭环分类，不是开放识别）。
规则：
1. match 只能填候选列表中某一项的名称（与列表文字一致，可不带编号），
   绝对不允许编造、改写或猜测候选之外的缺陷名称。
2. 若照片与所有候选都不相似（如外包装完好、无关物品、模糊看不清），match 必须填 none。
3. confidence 填 0.0~1.0 的把握程度；拿不准时给低分。
只返回 JSON，不要任何解释文字。格式：
{"match": "候选名称 或 none", "confidence": 0.0~1.0, "reason": "简短中文说明"}"""


def _norm_defect_name(name) -> str:
    """归一化缺陷名：去掉括号内容与空白，用于模糊校验模型返回值。"""
    s = re.sub(r'[（(][^)）]*[)）]', '', str(name or ""))
    return re.sub(r'\s+', '', s).strip()


def _display_name(name) -> str:
    """给模型看的候选名：去掉名称末尾的件数后缀（如「（3件）」「3件」）。
    件数对视觉判断没有帮助，反而可能诱导模型去数照片里的东西。"""
    s = re.sub(r'[（(]\s*\d+\s*件?\s*[)）]\s*$', '', str(name or "")).strip()
    s = re.sub(r'\d+件$', '', s).strip()
    return s or str(name)


def _parse_ai_json(text: str):
    """从 AI 回复中尽量提取 JSON 对象。"""
    if not text:
        return None
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        m = re.search(r'```(?:json)?\s*([\s\S]*?)```', text)
        if m:
            try:
                return json.loads(m.group(1))
            except json.JSONDecodeError:
                pass
        # 退而求其次：截取第一个 { 到最后一个 } 之间的内容
        s, e = text.find('{'), text.rfind('}')
        if s != -1 and e != -1 and e > s:
            try:
                return json.loads(text[s:e + 1])
            except json.JSONDecodeError:
                pass
    return None


def _to_int(value) -> int:
    if value is None:
        return 0
    try:
        return int(float(value))
    except (ValueError, TypeError):
        nums = re.findall(r'\d+', str(value))
        return int(nums[0]) if nums else 0


def _to_float(value) -> float:
    try:
        return float(value)
    except (ValueError, TypeError):
        return 0.0


def match_images_to_defects_ai(
    image_paths: list,
    defect_names: list,
    confidence_threshold: float = 0.25,
) -> list:
    """
    用 Qwen-VL 遍历每张图片，在 Excel 解析出的缺陷候选中做「闭环分类」，
    为每个缺陷类型选出置信度最高的一张图片。

    提示只包含候选缺陷名列表——刻意不带件数、英文翻译、产品信息等，
    这些对视觉判断没有帮助，反而可能诱导幻觉。

    参数:
        image_paths: 所有候选图片的本地路径列表（扁平，不论是否有子文件夹）
        defect_names: 需要匹配的缺陷类型中文名列表（来自 Excel 解析结果）

    返回:
        [(defect_type, image_path, confidence, reason), ...] —— 每个缺陷类型一张最佳图
    """
    from vision_client import chat_with_image, is_available
    from pathlib import Path

    if not is_available():
        print("  [跳过] 未配置 DASHSCOPE_API_KEY，不进行视觉匹配")
        return []
    # 兼容传入 hint dict 的情况，只取名称；同名去重
    names = []
    for d in defect_names or []:
        n = d["type"] if isinstance(d, dict) else d
        if n and n not in names:
            names.append(n)
    if not image_paths or not names:
        return []

    # ── 候选列表文本：编号 + 名称（已去掉件数后缀）──
    display = [_display_name(n) for n in names]
    candidate_text = "\n".join(f"{i}. {dn}" for i, dn in enumerate(display, 1))

    # ── 返回值校验索引：全名精确 / 展示名精确 / 归一化 / 编号 ──
    by_exact = set(names)
    by_display = {dn: n for dn, n in zip(display, names) if dn != n}
    by_norm = {_norm_defect_name(n): n for n in names}
    by_index = {str(i): n for i, n in enumerate(names, 1)}

    def resolve(m) -> str:
        """把模型返回的 match 校验/归位到合法候选；非法返回空串。"""
        m = str(m or "").strip()
        if not m or m.lower() == "none":
            return ""
        if m in by_exact:
            return m
        if m in by_index:  # 模型只回了编号
            return by_index[m]
        m2 = re.sub(r'^\d+[\.、\s]*', '', m).strip()  # "3. 标签褶皱" → "标签褶皱"
        for cand in (m, m2):
            if cand in by_exact:
                return cand
        if m2 in by_display:  # 模型抄的是去掉件数后缀的展示名
            return by_display[m2]
        for cand in (_norm_defect_name(m), _norm_defect_name(m2)):
            if cand in by_norm:
                return by_norm[cand]
        # 最后兜底：候选名与返回值互相包含（太短的排除，避免误配）
        nm = _norm_defect_name(m)
        if len(nm) >= 2:
            for cand_nm, cand in by_norm.items():
                if cand_nm and (cand_nm in nm or nm in cand_nm):
                    return cand
        return ""

    assignments = {}  # defect_type -> [(image_path, confidence, reason), ...]
    print(f"\n🤖 AI 视觉识别 {len(image_paths)} 张图片，"
          f"候选缺陷（来自 Excel 解析结果）{len(names)} 种...")

    prompt = (
        f"缺陷候选列表（唯一合法答案集合）：\n{candidate_text}\n\n"
        f"这张照片最可能对应其中哪一项？match 返回该项名称。"
        f"若与所有候选都不相似，match 填 none。禁止编造候选之外的名称。\n"
        f"只返回 JSON：{{\"match\":\"...\",\"confidence\":0.0~1.0,\"reason\":\"简短说明\"}}"
    )

    for img in image_paths:
        try:
            resp = chat_with_image(VISION_MATCH_SYSTEM, prompt, img)
            data = _parse_ai_json(resp)
            if not data:
                continue
            resolved = resolve(data.get("match", ""))
            conf = _to_float(data.get("confidence", 0))
            reason = str(data.get("reason", ""))[:60]
            if resolved and conf >= confidence_threshold:
                assignments.setdefault(resolved, []).append((img, conf, reason))
            elif not resolved and data.get("match"):
                raw = str(data.get("match")).strip()
                if raw.lower() != "none":  # none 是合法答案，不算非法
                    print(f"  [视觉] 丢弃非法答案 {Path(img).name}: "
                          f"「{raw[:30]}」不在候选列表中")
        except Exception as e:
            print(f"  [视觉] 图片分析失败 {Path(img).name}: {e}")

    # 每个缺陷取置信度最高的那张图
    result = []
    for dt, lst in assignments.items():
        lst.sort(key=lambda x: x[1], reverse=True)
        result.append((dt, lst[0][0], lst[0][1], lst[0][2]))

    print(f"  ✅ 视觉匹配命中 {len(result)}/{len(names)} 个缺陷类型")
    return result
