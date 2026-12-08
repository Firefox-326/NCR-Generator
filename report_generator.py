#!/usr/bin/env python3
# report_generator.py
"""理货报告自动填充脚本 — CLI 主入口

支持两种模式：
  模式A（通用）: 使用 {{placeholder}} 占位符 + AI 字段映射
  模式B（理货）: 解析真实理货Excel，自动生成NCR报告

用法:
    # 模式A: 通用模板填充
    python report_generator.py \\
        --template 模板.docx --images 图片文件夹/ --excel 数据.xlsx \\
        --terminology 术语库.json --output 输出.docx

    # 模式B: 理货报告专用
    python report_generator.py \\
        --mode tally --template 标准模板.docx --excel 副本VB.xlsx \\
        --images 鱼油理货/ --product-db 产品对照表.xlsx --output NCR_报告.docx
"""

import argparse
import re
import sys
from pathlib import Path

from config import DEFAULT_IMAGE_WIDTH_CM
from template_engine import (
    extract_placeholders, fill_template, load_template,
    find_cell_by_keyword, replace_cell_content, insert_images_into_cell,
    replace_text_placeholder, fill_nested_table_defects,
    get_cell_direct_text, set_cell_direct_text,
    merge_defects, build_defect_summary_text,
    remove_chinese_from_text, plan_nested_table_layout,
)
from folder_scanner import scan_image_folders
from terminology import TerminologyDB
from excel_reader import (
    read_excel_raw, serialize_for_ai,
    parse_tally_excel, detect_missing_fields
)
from ai_mapper import (
    extract_excel_data,
    map_fields_to_placeholders,
    match_folders_to_images,
    translate_folder_name,
    translate_defect_types,
    generate_r5_text,
    generate_missing_info_report,
)
from product_db import ProductDB


def _classify_placeholders(all_placeholders: list) -> tuple:
    """区分图片占位符和文本占位符"""
    image_keywords = ['image', 'img', '图片', '照片', 'photo', 'picture', 'pic', '图像', '图示']
    image_ph, text_ph = [], []
    for ph in all_placeholders:
        if any(kw in ph.lower() for kw in image_keywords):
            image_ph.append(ph)
        else:
            text_ph.append(ph)
    return image_ph, text_ph


def run_generic_mode(args):
    """模式A: 通用模板填充（原有逻辑，适用于占位符模板）"""
    print("=" * 60)
    print("  通用模板填充模式")
    print("=" * 60)

    # Step 1: 解析模板
    print(f"\n📄 步骤 1/6: 解析 Word 模板")
    all_ph = extract_placeholders(args.template)
    image_ph, text_ph = _classify_placeholders(all_ph)
    print(f"   占位符: {len(all_ph)} 个 (图片{len(image_ph)}, 文本{len(text_ph)})")

    # Step 2: 扫描图片文件夹
    folder_items = []
    if args.images:
        print(f"\n📁 步骤 2/6: 扫描图片文件夹")
        folder_items = scan_image_folders(args.images)

    # Step 3: 术语库
    term_db = TerminologyDB()
    if args.terminology and Path(args.terminology).exists():
        term_db.load(args.terminology)

    if folder_items:
        for item in folder_items:
            item.translated_name = term_db.translate(item.folder_name, ai_translate_fn=translate_folder_name)

    # Step 4: AI 匹配 (文件夹 → 图片占位符)
    image_mapping = {}
    if folder_items and image_ph:
        print(f"\n🔗 步骤 4/6: AI 匹配文件夹 → 图片占位符")
        folder_to_ph = match_folders_to_images(folder_items, image_ph)
        folder_map = {f.folder_name: f for f in folder_items}
        for ph, folder_name in folder_to_ph.items():
            if folder_name in folder_map and folder_map[folder_name].images:
                image_mapping[ph] = folder_map[folder_name].images[0]

    # Step 5: Excel + AI 字段映射
    text_mapping = {}
    if text_ph and args.excel:
        print(f"\n📊 步骤 5/6: 读取 Excel 并 AI 映射")
        raw = read_excel_raw(args.excel)
        serialized = serialize_for_ai(raw)
        excel_data = extract_excel_data(serialized)
        if excel_data.get("fields"):
            text_mapping = map_fields_to_placeholders(excel_data["fields"], text_ph)

    # Step 6: 填充模板
    print(f"\n✍️  步骤 6/6: 填充模板")
    fill_template(args.template, args.output, text_mapping, image_mapping, args.image_width)

    print(f"\n✅ 完成: {args.output}")


def run_tally_mode(args):
    """模式B: 理货报告专用流程"""
    print("=" * 60)
    print("  理货报告 NCR 自动生成")
    print("=" * 60)

    # ── Step 1: 解析模板 ──
    print(f"\n📄 步骤 1/7: 解析 Word 模板")
    print(f"   模板: {args.template}")
    all_placeholders = extract_placeholders(args.template)
    image_ph, text_ph = _classify_placeholders(all_placeholders)
    print(f"   占位符: {len(all_placeholders)} 个")
    print(f"   文本占位符: {text_ph}")
    print(f"   图片占位符: {image_ph}")

    # ── Step 2: 解析理货 Excel ──
    print(f"\n📊 步骤 2/7: 解析理货 Excel")
    print(f"   Excel: {args.excel}")
    report = parse_tally_excel(args.excel)
    p = report.product
    print(f"   产品: [{p.product_code}] {p.product_name_cn}")
    print(f"   批次: {p.batch_no} | 数量: {p.batch_quantity}")
    print(f"   缺陷项: {len(report.defects)} | 总残次: {report.total_defect_count}")

    # ── Step 3: 产品DB查询 ──
    print(f"\n📦 步骤 3/7: 产品信息查询")
    product_db = ProductDB()
    if args.product_db and Path(args.product_db).exists():
        product_db.load(args.product_db)
    else:
        print(f"   ⚠️ 未提供产品对照表 (--product-db)")

    if product_db.is_loaded() and p.product_code:
        p.product_name_en = product_db.lookup_en_name(p.product_code)
        p.manufacturer = product_db.lookup_manufacturer(p.product_code)
        if p.product_name_en:
            print(f"   英文名: {p.product_name_en}")
        if p.manufacturer:
            print(f"   生产商: {p.manufacturer}")
        if not p.product_name_en and not p.manufacturer:
            print(f"   ⚠️ 货号 {p.product_code} 在对照表中未找到")
    elif not product_db.is_loaded():
        print(f"   产品数据库未加载，英文名/生产商标记为缺失")

    # ── Step 4: 扫描图片文件夹 + 匹配缺陷类型（组件名 + 件数后缀数量兜底）──
    print(f"\n📁 步骤 4/7: 扫描图片 & 匹配缺陷")
    from template_engine import make_defect_key
    from folder_scanner import match_folders_to_defect_entries
    image_match_map = {}  # 内部缺陷 key → image_path
    defect_entries = []   # [{"key","defect_type","disposition","count"}]
    seen_entry_keys = set()
    for disposition, items in (("rejected", report.defects),
                               ("accepted", report.accepted_defects)):
        for item in items:
            for defect_type in (item.defect_type, item.minor_defect_type):
                if not defect_type:
                    continue
                key = make_defect_key(disposition, defect_type)
                if key not in seen_entry_keys:
                    seen_entry_keys.add(key)
                    defect_entries.append({
                        "key": key, "defect_type": defect_type,
                        "disposition": disposition, "count": 0,
                    })
    # 累计每种缺陷数量（件数后缀兜底用）
    for entry in defect_entries:
        items = (report.defects if entry["disposition"] == "rejected"
                 else report.accepted_defects)
        for item in items:
            if item.defect_type == entry["defect_type"]:
                entry["count"] += item.defect_count or 0
            if item.minor_defect_type == entry["defect_type"]:
                entry["count"] += item.minor_defect_count or 0

    if args.images:
        # 智能路径：如果用户给了 残次照片 目录，自动进 残次品 子目录
        scan_dir = Path(args.images)
        if scan_dir.name != "残次品":
            possible = scan_dir / "残次品"
            if possible.is_dir():
                scan_dir = possible
                print(f"   📁 自动定位: {scan_dir}")

        folder_items = scan_image_folders(str(scan_dir))

        # 加载术语库翻译文件夹名
        term_db = TerminologyDB()
        if args.terminology and Path(args.terminology).exists():
            term_db.load(args.terminology)
        for item in folder_items:
            item.translated_name = term_db.translate(item.folder_name, ai_translate_fn=translate_folder_name)

        # 匹配：名称组件 + 件数后缀数量兜底（与 Streamlit 版一致）
        match_map, quantity_keys = match_folders_to_defect_entries(
            folder_items, defect_entries, verbose=True)

        for entry in defect_entries:
            fi = match_map.get(entry["key"])
            if fi is None:
                print(f"   ⚠️ [{entry['disposition']}] {entry['defect_type']} "
                      f"→ 未匹配到图片文件夹")
                continue
            valid = [img for img in fi.images
                     if not img.lower().endswith('thumbs.db')]
            if not valid:
                continue
            image_match_map[entry["key"]] = valid[0]
            tag = "（数量兜底）" if entry["key"] in quantity_keys else ""
            print(f"   📷 [{entry['disposition']}] {entry['defect_type']} "
                  f"→ {fi.folder_name}/{Path(valid[0]).name}{tag}")

        # 4b: AI 视觉兜底（文件夹名没匹配上的缺陷，用 Qwen-VL 看图匹配）
        #     以 Excel 解析出的缺陷名为唯一候选（闭环分类）；
        #     提示只含候选名，不带件数/翻译/产品信息，避免诱导幻觉
        try:
            from vision_client import is_available as vision_available
            if vision_available():
                from folder_scanner import scan_all_images
                from ai_mapper import match_images_to_defects_ai
                all_images = scan_all_images(str(scan_dir))
                remaining_entries = [e for e in defect_entries
                                     if e["key"] not in image_match_map]
                remaining = list(dict.fromkeys(
                    e["defect_type"] for e in remaining_entries))
                if all_images and remaining:
                    assignments = match_images_to_defects_ai(all_images, remaining)
                    for dt, img, conf, reason in assignments:
                        for entry in remaining_entries:
                            if entry["defect_type"] == dt and entry["key"] not in image_match_map:
                                image_match_map[entry["key"]] = img
                                print(f"   🤖 [{entry['disposition']}] {dt} → (AI视觉) "
                                      f"{Path(img).name} (置信度 {conf:.2f}) {reason}")
                                break
        except Exception as ve:
            print(f"   ⚠️ AI 视觉匹配失败: {ve}")
    else:
        print(f"   (未提供图片目录，跳过)")

    # ── Step 5: 翻译缺陷类型 ──
    print(f"\n🤖 步骤 5/7: AI 翻译缺陷类型名称")

    all_defect_types = []
    for items in (report.defects, report.accepted_defects):
        all_defect_types += [d.defect_type for d in items if d.defect_type]
        all_defect_types += [d.minor_defect_type for d in items if d.minor_defect_type]
    translations = translate_defect_types(all_defect_types) if all_defect_types else {}

    # ── Step 5.5: 合并同类缺陷（入残/入良分组合并）──
    merged_defects = merge_defects(report.defects, translations, disposition="rejected")
    merged_acceptable_defects = merge_defects(
        report.accepted_defects, translations, disposition="accepted")
    print(f"  [合并] 入残 {len(report.defects)} 条 → {len(merged_defects)} 种")
    for i, d in enumerate(merged_defects):
        print(f"    入残 {i+1}. {d['reason_en']}: {d['count']} boxes")
    print(f"  [合并] 入良 {len(report.accepted_defects)} 条 → {len(merged_acceptable_defects)} 种")
    for i, d in enumerate(merged_acceptable_defects):
        print(f"    入良 {i+1}. {d['reason_en']}: {d['count']} boxes")

    # ── Step 6: 缺失信息检查 ──
    print(f"\n🔍 步骤 6/7: 信息完整性检查")
    missing = detect_missing_fields(report, all_placeholders)
    print(generate_missing_info_report(missing, report, all_placeholders))

    # ── Step 7: 填充模板 ──
    print(f"\n✍️  步骤 7/7: 填充模板")
    doc = load_template(args.template)

    # 7a: 标准占位符替换
    from datetime import datetime

    # 格式化日期
    prod_date_str = ""
    if p.production_date:
        try:
            dt = datetime.strptime(p.production_date[:10], "%Y-%m-%d")
            prod_date_str = dt.strftime("%Y.%m.%d")
        except ValueError:
            prod_date_str = p.production_date.replace('-', '.')

    # 始终包含所有已知占位符（没值的用空字符串）
    text_mapping = {
        "Product_Name": p.product_name_en or p.product_name_cn or "",
        "Manufacturer": p.manufacturer or "",
        "Manufacturer_number": p.batch_no or "",
        "Batch_Quantity": p.batch_quantity or "",
        "Batch Quantity": p.batch_quantity or "",
        "production_date": prod_date_str,
        "acceptable_defect_reason1": "",
        "acceptable_defect_reason2": "",
    }

    # 入残缺陷名 → defect_reason1~6（只用合并后的前 6 项）
    for i in range(1, 7):
        if i <= len(merged_defects):
            text_mapping[f"defect_reason{i}"] = merged_defects[i - 1]["reason_en"]
        else:
            text_mapping[f"defect_reason{i}"] = ""

    for key, value in text_mapping.items():
        n = replace_text_placeholder(doc, key, str(value))
        if n > 0:
            print(f"  [文本] {{{{ {key} }}}} -> {value} ({n}处)")

    # 7b: 嵌套表格（新模板：入残在 R5 单元格，入良在第 2 页专用单元格）
    from docx.shared import Pt
    from template_engine import (clone_nested_table, build_accepted_summary_text,
                                  insert_paragraph_before_table,
                                  append_paragraph_to_cell, nested_table_max_cols,
                                  get_cell_direct_text, set_cell_direct_text,
                                  cleanup_empty_placeholders)
    r5_cell, r5_row, r5_col = find_cell_by_keyword(doc, "Out of a total", table_index=0)
    if r5_cell:
        def build_nested(merged):
            out = []
            for d in merged:
                img_path = image_match_map.get(d["key"], "")
                out.append({
                    "image_path": img_path,
                    "reason_en": d["reason_en"],
                    "count": d["count"],
                })
            return out

        accepted_total = (report.total_acceptable_count
                          + report.total_acceptable_minor_count)
        acc_cell, _, _ = find_cell_by_keyword(
            doc, "There are also some products with flaws", table_index=0)
        use_new_template = acc_cell is not None

        # 旧模板兼容：先克隆原始入残表（保持 6 列模板）。
        # 必须在填充入残表之前克隆，否则克隆表会继承已重建的网格列数。
        cloned_tbl = None
        if (merged_acceptable_defects and accepted_total > 0
                and not use_new_template):
            cloned_tbl = clone_nested_table(r5_cell, source_index=0)

        # 入残表（R5 单元格内第 0 个嵌套表）
        rej_max_cols = nested_table_max_cols(r5_cell, 0)
        defects_for_nested = build_nested(merged_defects)
        filled_cols = fill_nested_table_defects(
            doc, r5_cell, defects_for_nested,
            image_width_cm=args.image_width, table_index=0
        )
        layout_rej = plan_nested_table_layout(len(merged_defects), rej_max_cols)
        print(f"  [嵌套表] R5 入残填充 {filled_cols} 张图片 "
              f"({len(merged_defects)} 种缺陷类型, "
              f"布局 {'+'.join(map(str, layout_rej)) if layout_rej else '无'})")

        # 入良：新模板第 2 页自带「固定句式 + 5 列嵌套表」，
        # 找不到该单元格时降级为旧克隆逻辑（克隆表已在上面建好）。
        if merged_acceptable_defects and accepted_total > 0:
            accepted_for_nested = build_nested(merged_acceptable_defects)

            if use_new_template:
                # 1) 固定句式槽位: {{flaw_reason1..6}}，超过 6 种并入第 6 槽
                reasons = [d["reason_en"] for d in merged_acceptable_defects
                           if d.get("reason_en")]
                n_reasons = len(reasons)
                for i in range(1, 7):
                    if i <= n_reasons:
                        if i < 6 or n_reasons <= 6:
                            val = reasons[i - 1]
                        else:
                            val = ", ".join(reasons[5:])
                    else:
                        val = ""
                    replace_text_placeholder(doc, f"flaw_reason{i}", val)
                raw_acc = get_cell_direct_text(acc_cell)
                raw_acc = cleanup_empty_placeholders(raw_acc)
                set_cell_direct_text(acc_cell, raw_acc)

                # 2) 入良嵌套表（该单元格内第 0 个嵌套表，模板自带 5 列）
                acc_max_cols = nested_table_max_cols(acc_cell, 0)
                filled_acc = fill_nested_table_defects(
                    doc, acc_cell, accepted_for_nested,
                    image_width_cm=args.image_width, table_index=0
                )
                layout_acc = plan_nested_table_layout(
                    len(merged_acceptable_defects), acc_max_cols)
                print(f"  [嵌套表] 入良(第2页)填充 {filled_acc} 张图片 "
                      f"({len(merged_acceptable_defects)} 种缺陷类型, "
                      f"布局 {'+'.join(map(str, layout_acc)) if layout_acc else '无'})")
            else:
                # 旧模板兼容：总结段插在克隆表上方，再填充入良表
                accepted_summary = build_accepted_summary_text(
                    merged_acceptable_defects, accepted_total)
                if accepted_summary and cloned_tbl is not None:
                    insert_paragraph_before_table(
                        r5_cell, accepted_summary, cloned_tbl, 9)
                filled_acc = fill_nested_table_defects(
                    doc, r5_cell, accepted_for_nested,
                    image_width_cm=args.image_width, table_index=1
                )
                print(f"  [警告] 未找到入良单元格，已用旧模板方式填充: "
                      f"{filled_acc} 张图片")
    else:
        print(f"  [警告] 未找到 R5 单元格")

    # 7c: R4 — 缺陷文字描述（新模板：只写入残）
    r4_cell, r4_row, r4_col = find_cell_by_keyword(doc, "产品品质异常状况", table_index=0)
    if r4_cell:
        if merged_defects:
            rejected_lines = [f"• {d['reason_en']}: {d['count']} boxes"
                              for d in merged_defects if d["count"] > 0]
            if rejected_lines:
                desc_para = r4_cell.add_paragraph()
                desc_run = desc_para.add_run(
                    "Rejected (入残):\n" + "\n".join(rejected_lines))
                desc_run.font.size = Pt(9)
                print(f"  [文本] R4 添加入残描述 {len(rejected_lines)} 项")

    # 7d: R5 文本 — 替换26168 → 构建缺陷汇总 → AI润色
    if r5_cell:
        from template_engine import (replace_plain_text_in_cell,
                                      remove_paragraph_by_keyword,
                                      cleanup_empty_placeholders)

        # 替换硬编码 "26168" → 实际到货数量
        actual_qty = p.actual_quantity or p.batch_quantity
        if actual_qty:
            n = replace_plain_text_in_cell(r5_cell, "26168", actual_qty)
            if n > 0:
                print(f"  [R5] 26168 → {actual_qty} (实际到货数量)")

        # 读取直接段落文本（排除嵌套表格），清理逗号残留
        raw_r5 = get_cell_direct_text(r5_cell)
        raw_r5 = cleanup_empty_placeholders(raw_r5)

        # 入残总数 = 残次品 + 微瑕
        rejected_total = report.total_defect_count + report.total_minor_count
        defect_summary = build_defect_summary_text(merged_defects, rejected_total)

        # 将缺陷汇总文本整合到 R5 文字中
        # 替换 "{{defect_amount}} boxes were found to be defective. Specifically, there were cases of ..."
        # 支持：占位符存在 或 已被替换为数字 两种情况
        pattern = (
            r'\{\{defect_amount\}\}\s*boxes\s*were\s*found\s*to\s*be\s*defective\.?\s*'
            r'(?:Specifically,\s*there\s*were\s*cases\s*of\s*[^.]*\.?\s*)?'
        )
        raw_r5 = re.sub(pattern, defect_summary + ' ', raw_r5, flags=re.IGNORECASE)
        # 兜底：如果上面的复杂 pattern 没匹配到，直接替换占位符
        if '{{defect_amount}}' in raw_r5:
            raw_r5 = raw_r5.replace('{{defect_amount}}', str(rejected_total))
        # 清理可能残留的 "Specifically, there were cases of..." 含占位符的句子
        raw_r5 = re.sub(
            r'Specifically,\s*there\s*were\s*cases\s*of\s*\{\{[^}]*\}\}[^.]*\.?\s*',
            '', raw_r5, flags=re.IGNORECASE
        )

        # AI 润色
        from deepseek_client import chat
        POLISH_PROMPT = """你是一个药品、保健品质检行业的专业英文报告撰写助手。
对以下 NCR 报告段落进行润色，使其专业、流畅。修正语法错误，修复逗号/连接词问题。
确保数字和缺陷名称与原文完全一致。只返回润色后的英文文本，不要任何解释。"""
        try:
            r5_final = chat(POLISH_PROMPT, f"请润色以下 NCR 报告段落：\n\n{raw_r5}")

            # 最终语言检查：确保无中文残留
            r5_final = remove_chinese_from_text(r5_final)

            set_cell_direct_text(r5_cell, r5_final)
            print(f"  [文本] R5 → AI润色完成 ({len(r5_final)} 字符)")
        except Exception as e:
            print(f"  [警告] R5 AI润色失败，使用未润色文本（占位符已替换）: {e}")
            r5_final = raw_r5
            # 润色失败也要写回，避免 {{defect_amount}} 等占位符残留在文档中
            set_cell_direct_text(r5_cell, r5_final)

    # 保存
    doc.save(args.output)
    print(f"\n✅ 文档已保存: {args.output}")

    # 汇总
    print("\n" + "=" * 60)
    print("  生成报告汇总")
    print("=" * 60)
    print(f"  文本占位符: {len(text_mapping)} 处")
    print(f"  缺陷图片: {len(image_match_map)} 张")
    print(f"  缺陷类型: {len(merged_defects)} 种 (合并前 {len(report.defects)} 条)")
    print(f"  嵌套表分组: {(len(merged_defects) + 5) // 6} 组")
    print(f"  R5 AI文本: {len(r5_final)} 字符")
    if missing:
        print(f"  ⚠️ 缺失信息: {len(missing)} 项（详见上方报告）")
    print(f"  输出文件: {args.output}")
    print("=" * 60)


# ═══════════════════════════════════════════════════════════
# 主入口
# ═══════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="理货报告自动填充 — 根据模板、图片和Excel生成Word报告"
    )
    parser.add_argument("--mode", "-M", default="tally", choices=["generic", "tally"],
                        help="运行模式: generic(通用占位符) | tally(理货报告专用)，默认 tally")
    parser.add_argument("--template", "-t", required=True, help="Word 模板文件路径 (.docx)")
    parser.add_argument("--images", "-i", default=None, help="产品缺陷图片根目录（可选）")
    parser.add_argument("--excel", "-e", default=None, help="缺陷信息 Excel 文件 (.xlsx)")
    parser.add_argument("--terminology", "-m", default=None, help="术语库文件 (.xlsx/.json)，可选")
    parser.add_argument("--product-db", "-p", default=None, help="产品对照表 (.xlsx)，tally 模式专用")
    parser.add_argument("--output", "-o", default="report_output.docx", help="输出文件路径")
    parser.add_argument("--image-width", type=float, default=DEFAULT_IMAGE_WIDTH_CM,
                        help=f"插入图片宽度（厘米），默认 {DEFAULT_IMAGE_WIDTH_CM}")

    args = parser.parse_args()

    if args.mode == "tally":
        if not args.excel:
            print("❌ tally 模式需要指定 --excel")
            sys.exit(1)
        run_tally_mode(args)
    else:
        run_generic_mode(args)


if __name__ == "__main__":
    main()
