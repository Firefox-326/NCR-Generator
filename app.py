#!/usr/bin/env python3
"""理货报告 NCR 自动生成 — Streamlit 交互界面"""

import re
import io
import os
import json
import shutil
import base64
from pathlib import Path
from datetime import datetime

import streamlit as st
import streamlit.components.v1 as components

# ── 页面配置 ───────────────────────────────────────────
st.set_page_config(
    page_title="NCR 理货报告生成器",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── 导入业务模块 ────────────────────────────────────────
from config import DEFAULT_IMAGE_WIDTH_CM
from template_engine import (
    extract_placeholders, load_template,
    find_cell_by_keyword, replace_cell_content,
    insert_images_into_cell, replace_text_placeholder,
    remove_paragraph_by_keyword, replace_plain_text_in_cell,
    cleanup_empty_placeholders, fill_nested_table_defects,
    get_cell_direct_text, set_cell_direct_text,
    merge_defects, build_defect_summary_text, make_defect_key,
    clone_nested_table, build_accepted_summary_text, append_paragraph_to_cell,
    insert_paragraph_before_table,
    remove_chinese_from_text,
    crop_and_standardize_image, get_image_info,
    TARGET_IMAGE_W_CM, TARGET_IMAGE_H_CM,
    plan_nested_table_layout, nested_table_max_cols,
)
from folder_scanner import (
    scan_image_folders, scan_all_images, match_folders_to_defect_entries,
)
from terminology import TerminologyDB
from excel_reader import parse_tally_excel, detect_missing_fields
from ai_mapper import (
    translate_defect_types,
    translate_defect_types_checked,
    translate_folder_name,
    match_images_to_defects_ai,
    _core_name,
)
from vision_client import is_available as vision_available
from product_db import ProductDB
from docx.shared import Pt

# ── 工作目录 ──────────────────────────────────────────
WORK_DIR = Path(__file__).parent / "work"
WORK_DIR.mkdir(exist_ok=True)

# ── 固定模板配置 ──────────────────────────────────────
PIN_CONFIG = WORK_DIR / "pinned.json"

def get_pinned_template():
    """返回固定模板的路径，如果不存在则返回 None"""
    if PIN_CONFIG.exists():
        try:
            data = json.loads(PIN_CONFIG.read_text(encoding="utf-8"))
            path = Path(data.get("path", ""))
            if path.exists():
                return path
        except Exception:
            PIN_CONFIG.unlink(missing_ok=True)
    return None

def set_pinned_template(template_path):
    """固定模板：将模板复制到 work 目录并记录路径"""
    src = Path(template_path)
    dest = WORK_DIR / src.name
    if src.resolve() != dest.resolve():
        shutil.copy2(src, dest)  # 源已在 work 目录时跳过复制（同文件会报错）
    PIN_CONFIG.write_text(
        json.dumps({"path": str(dest), "name": src.name},
                   ensure_ascii=False),
        encoding="utf-8"
    )

def clear_pinned_template():
    """取消固定模板"""
    if PIN_CONFIG.exists():
        data = json.loads(PIN_CONFIG.read_text(encoding="utf-8"))
        pinned_file = Path(data.get("path", ""))
        if pinned_file.exists():
            pinned_file.unlink()
    PIN_CONFIG.unlink(missing_ok=True)


# ── 持久化术语库 ──────────────────────────────────────
TERM_STORE = WORK_DIR / "terminology.json"

def load_term_store() -> dict:
    """读取持久化术语库（{源词: 译文}），不存在返回空 dict。"""
    if TERM_STORE.exists():
        try:
            data = json.loads(TERM_STORE.read_text(encoding="utf-8"))
            return {str(k): str(v) for k, v in data.items()}
        except Exception:
            return {}
    return {}

def save_terms_to_store(new_terms: dict) -> int:
    """把新术语合并进持久化术语库（同名保留原值）。返回新增条数。"""
    store = load_term_store()
    added = 0
    for k, v in (new_terms or {}).items():
        k, v = str(k).strip(), str(v).strip()
        if k and v and k not in store:
            store[k] = v
            added += 1
    TERM_STORE.write_text(
        json.dumps(store, ensure_ascii=False, indent=2), encoding="utf-8")
    return added


# ── 固定术语库 ──────────────────────────────────────
PIN_TERM_CONFIG = WORK_DIR / "pinned_term.json"

def get_pinned_term():
    """返回固定术语库的路径，不存在返回 None。"""
    if PIN_TERM_CONFIG.exists():
        try:
            data = json.loads(PIN_TERM_CONFIG.read_text(encoding="utf-8"))
            path = Path(data.get("path", ""))
            if path.exists():
                return path
        except Exception:
            PIN_TERM_CONFIG.unlink(missing_ok=True)
    return None

def set_pinned_term(term_path):
    """固定术语库：复制到 work 目录并记录路径。"""
    src = Path(term_path)
    dest = WORK_DIR / src.name
    if src.resolve() != dest.resolve():
        shutil.copy2(src, dest)  # 源已在 work 目录时跳过复制（同文件会报错）
    PIN_TERM_CONFIG.write_text(
        json.dumps({"path": str(dest), "name": src.name},
                   ensure_ascii=False),
        encoding="utf-8")

def clear_pinned_term():
    """取消固定术语库。"""
    if PIN_TERM_CONFIG.exists():
        try:
            data = json.loads(PIN_TERM_CONFIG.read_text(encoding="utf-8"))
            pf = Path(data.get("path", ""))
            if pf.exists():
                pf.unlink()
        except Exception:
            pass
    PIN_TERM_CONFIG.unlink(missing_ok=True)


def clear_work_cache():
    """清除 work 目录下的所有缓存文件（保留 pinned 配置与持久化术语库）"""
    pinned_path = None
    if PIN_CONFIG.exists():
        try:
            data = json.loads(PIN_CONFIG.read_text(encoding="utf-8"))
            pinned_path = data.get("path", "")
        except Exception:
            pass
    pinned_term_path = None
    if PIN_TERM_CONFIG.exists():
        try:
            data = json.loads(PIN_TERM_CONFIG.read_text(encoding="utf-8"))
            pinned_term_path = data.get("path", "")
        except Exception:
            pass

    keep_names = {"pinned.json", "pinned_term.json", "terminology.json"}
    for item in WORK_DIR.iterdir():
        if item.name in keep_names:
            continue
        if pinned_path and item.name == Path(pinned_path).name:
            continue  # 保留固定的模板文件
        if pinned_term_path and item.name == Path(pinned_term_path).name:
            continue  # 保留固定的术语库文件
        try:
            if item.is_dir():
                shutil.rmtree(item)
            else:
                item.unlink()
        except Exception:
            pass

# ── Session State 初始化 ───────────────────────────────
INIT = {
    "phase": "idle",           # idle | crop | done
    "step_logs": [],
    "generated": False,
    "output_bytes": None,
    "report_data": None,
    "r5_text": "",
    "r5_polished": "",
    "translations": {},
    "missing": [],
    "pending_terms": [],
    "crop_index": 0,
    "defect_crops": {},
    "prep_data": {},
    "crop_list": [],
}
for k, v in INIT.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ═════════════════════════════════════════════════════════
# 辅助函数
# ═════════════════════════════════════════════════════════

def add_log(step, status, detail=""):
    st.session_state.step_logs.append((step, status, detail))


R5_POLISH_SYSTEM = """你是一个药品、保健品质检行业的专业英文报告撰写助手。
你的任务是对一段 NCR 报告中的缺陷汇总段落进行润色，使其专业、流畅、国际化。

## 要求
1. 修正语法错误和不自然的表达
2. 修复逗号、连接词问题
3. 确保数字和缺陷名称与原文完全一致，不要改动
4. 保持原文的段落结构和信息
5. 语气专业、简洁
6. 只返回润色后的英文文本，不要任何解释"""


def polish_r5_text(raw_text: str) -> str:
    from deepseek_client import chat
    return chat(R5_POLISH_SYSTEM, f"请润色以下 NCR 报告段落：\n\n{raw_text}")


# ═════════════════════════════════════════════════════════
# Canvas 裁剪组件
# ═════════════════════════════════════════════════════════

def generate_crop_viewer_html(image_path: str, selection_box: dict = None) -> str:
    """
    生成交互式 Canvas 图片查看器 HTML。
    - 显示图片 + 框选矩形叠层
    - 支持鼠标拖拽框选（类似截图工具）
    - 拖拽后通过 query params 传回坐标
    selection_box: 归一化坐标 {left, top, right, bottom}
    """
    import json

    with open(image_path, 'rb') as f:
        img_b64 = base64.b64encode(f.read()).decode('utf-8')

    box_js = "null"
    if selection_box and all(k in selection_box for k in ['left', 'top', 'right', 'bottom']):
        box_js = json.dumps(selection_box)

    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style>
  body {{ margin:0; padding:0; display:flex; justify-content:center; background:#f5f5f5; }}
  canvas {{ cursor:crosshair; border:1px solid #ddd; border-radius:4px; }}
  .hint {{ color:#888; font-size:12px; text-align:center; margin-top:4px; }}
</style></head><body>
<div style="text-align:center">
<canvas id="c"></canvas>
<div class="hint">🖱️ 拖拽框选缺陷区域（也可用下方滑块微调）</div>
</div>
<script>
var TARGET_RATIO = {TARGET_IMAGE_W_CM / TARGET_IMAGE_H_CM};
var box = {box_js};
var img = new Image();
var dragging = false, startX, startY;
img.onload = function() {{
    var c = document.getElementById('c');
    var maxW = 560;
    var s = Math.min(1, maxW / img.width);
    c.width = Math.round(img.width * s);
    c.height = Math.round(img.height * s);
    var ctx = c.getContext('2d');

    function redraw() {{
        ctx.drawImage(img, 0, 0, c.width, c.height);
        if (box) {{
            var l = box.left * c.width, t = box.top * c.height;
            var w = (box.right - box.left) * c.width, h = (box.bottom - box.top) * c.height;
            ctx.fillStyle = 'rgba(0,0,0,0.35)';
            ctx.fillRect(0, 0, c.width, t);
            ctx.fillRect(0, t, l, h);
            ctx.fillRect(l + w, t, c.width - l - w, h);
            ctx.fillRect(0, t + h, c.width, c.height - t - h);
            ctx.strokeStyle = '#FF3333'; ctx.lineWidth = 2.5;
            ctx.setLineDash([6, 3]);
            ctx.strokeRect(l, t, w, h);
            ctx.setLineDash([]);
        }}
    }}
    redraw();

    c.addEventListener('mousedown', function(e) {{
        dragging = true;
        var r = c.getBoundingClientRect();
        startX = (e.clientX - r.left) * (c.width / r.width);
        startY = (e.clientY - r.top) * (c.height / r.height);
    }});

    c.addEventListener('mousemove', function(e) {{
        if (!dragging) return;
        var r = c.getBoundingClientRect();
        var mx = (e.clientX - r.left) * (c.width / r.width);
        var my = (e.clientY - r.top) * (c.height / r.height);
        var w = Math.abs(mx - startX);
        var h = w / TARGET_RATIO;
        if (h > Math.abs(my - startY)) {{ h = Math.abs(my - startY); w = h * TARGET_RATIO; }}
        var left = Math.max(0, Math.min(startX, mx < startX ? startX - w : startX));
        var top = Math.max(0, Math.min(startY, my < startY ? startY - h : startY));
        var right = Math.min(c.width, left + w);
        var bottom = Math.min(c.height, top + h);
        box = {{ left: left/c.width, top: top/c.height, right: right/c.width, bottom: bottom/c.height }};
        redraw();
    }});

    c.addEventListener('mouseup', function() {{
        dragging = false;
        if (box && (box.right - box.left) * c.width > 15) {{
            var q = 'crop_l=' + box.left.toFixed(4) + '&crop_t=' + box.top.toFixed(4) +
                    '&crop_r=' + box.right.toFixed(4) + '&crop_b=' + box.bottom.toFixed(4);
            try {{ window.parent.location.search = '?' + q; }} catch(e) {{}}
        }}
    }});

    c.addEventListener('mouseleave', function() {{ if (dragging) {{ dragging = false; }} }});
}};
img.src = 'data:image/jpeg;base64,{img_b64}';
</script></body></html>"""


# ═════════════════════════════════════════════════════════
# 流水线：数据准备（原 Steps 1-6）
# ═════════════════════════════════════════════════════════

def run_data_prep(template_path, excel_path, product_db_path,
                  images_dir, terminology_path, image_match_mode="folder"):
    """执行 Steps 1-6，结果写入 st.session_state.prep_data"""
    st.session_state.step_logs = []

    # ── Step 1: 解析模板 ──
    add_log("📄 步骤 1/7", "info", "解析 Word 模板...")
    try:
        all_placeholders = extract_placeholders(template_path)
        doc = load_template(template_path)
        image_kw = ['image', 'img', '图片', '照片', 'photo', 'picture', 'pic']
        image_ph = [p for p in all_placeholders if any(k in p.lower() for k in image_kw)]
        text_ph = [p for p in all_placeholders if p not in image_ph]
        add_log("📄 步骤 1/7", "ok",
                f"模板: {len(all_placeholders)} 占位符 (文本{len(text_ph)}, 图片{len(image_ph)})")
    except Exception as e:
        add_log("📄 步骤 1/7", "error", str(e))
        return False

    # ── Step 2: 解析 Excel ──
    add_log("📊 步骤 2/7", "info", "解析理货 Excel（残次品/微瑕均拆分入残、入良）...")
    try:
        report = parse_tally_excel(excel_path)
        p = report.product
        rejected_total = report.total_defect_count + report.total_minor_count
        accepted_total = (report.total_acceptable_count
                          + report.total_acceptable_minor_count)
        add_log("📊 步骤 2/7", "ok",
                f"产品 [{p.product_code}] {p.product_name_cn} | "
                f"入残: {len(report.defects)}项/{rejected_total}件 | "
                f"入良: {len(report.accepted_defects)}项/{accepted_total}件")
    except Exception as e:
        add_log("📊 步骤 2/7", "error", str(e))
        return False

    # ── Step 3: 产品 DB ──
    add_log("📦 步骤 3/7", "info", "查询产品数据库...")
    product_db = ProductDB()
    if product_db_path and Path(product_db_path).exists():
        try:
            product_db.load(product_db_path)
            if product_db.is_loaded() and p.product_code:
                p.product_name_en = product_db.lookup_en_name(p.product_code)
                p.manufacturer = product_db.lookup_manufacturer(p.product_code)
                parts = []
                if p.product_name_en: parts.append(f"英文: {p.product_name_en}")
                if p.manufacturer: parts.append(f"生产商: {p.manufacturer}")
                if parts:
                    add_log("📦 步骤 3/7", "ok", " | ".join(parts))
                else:
                    add_log("📦 步骤 3/7", "warn", f"货号 {p.product_code} 未在对照表中找到")
        except Exception as e:
            add_log("📦 步骤 3/7", "warn", f"产品DB加载失败: {e}")
    else:
        add_log("📦 步骤 3/7", "warn", "未提供产品对照表")

    # ── 术语库加载（持久化 + 固定术语库 + 本次上传合并）──
    term_db = TerminologyDB()
    store_terms = load_term_store()
    if store_terms:
        term_db.load_dict(store_terms)
        add_log("📚 术语库", "info", f"已加载持久化术语库 {len(store_terms)} 条")

    # 固定术语库文件（优先于本次上传，自动加载）
    pinned_term = get_pinned_term()
    if pinned_term and pinned_term.exists():
        try:
            before = set(term_db._terms.keys())
            n = term_db.load(str(pinned_term))
            new = {k: term_db._terms[k] for k in term_db._terms if k not in before}
            if new:
                save_terms_to_store(new)
            add_log("📚 术语库", "info",
                    f"已加载固定术语库 {pinned_term.name}（{n} 条）")
        except Exception as e:
            add_log("📚 术语库", "warn", f"固定术语库加载失败: {e}")

    if terminology_path and Path(terminology_path).exists():
        try:
            before = set(term_db._terms.keys())
            n = term_db.load(terminology_path)
            new = {k: term_db._terms[k] for k in term_db._terms if k not in before}
            added = save_terms_to_store(new)
            add_log("📚 术语库", "ok",
                    f"上传术语库 {n} 条，新增 {added} 条已并入持久化（下次无需再上传）")
        except Exception as e:
            add_log("📚 术语库", "warn", f"上传术语库加载失败: {e}")

    # ── Step 4: 扫描图片（入残/入良均支持文件夹名 / AI 视觉 / 混合）──
    # 内部 key 包含处置分组，避免同名缺陷的入残、入良图片互相覆盖。
    defect_entries = []
    seen_entry_keys = set()
    for disposition, items in (("rejected", report.defects),
                               ("accepted", report.accepted_defects)):
        for item in items:
            for defect_type in (item.defect_type, item.minor_defect_type):
                if not defect_type:
                    continue
                entry_key = make_defect_key(disposition, defect_type)
                if entry_key not in seen_entry_keys:
                    seen_entry_keys.add(entry_key)
                    defect_entries.append({
                        "key": entry_key, "defect_type": defect_type,
                        "disposition": disposition,
                        "count": 0,
                    })

    # 累计每种缺陷的数量（残次 + 微瑕），供「数量兜底」图片匹配使用：
    # 缺陷照片张数 == Excel 数量时，即使文件夹名对不上也能配对。
    for entry in defect_entries:
        disposition = entry["disposition"]
        items = (report.defects if disposition == "rejected"
                 else report.accepted_defects)
        for item in items:
            if item.defect_type == entry["defect_type"]:
                entry["count"] += item.defect_count or 0
            if item.minor_defect_type == entry["defect_type"]:
                entry["count"] += item.minor_defect_count or 0

    image_match_map = {}     # 内部缺陷 key → selected image path
    image_folder_map = {}    # 内部缺陷 key → 图片来源与候选列表
    scanned_images = []      # AI 模式下扫描到的全部图片（供人工指定）
    folder_items = []        # 扫描到的全部分类文件夹（供确认界面人工选图）
    if images_dir and Path(images_dir).exists():
        if image_match_mode in ("vision", "hybrid") and not vision_available():
            add_log("📁 步骤 4/7", "warn",
                    "未配置 DASHSCOPE_API_KEY，AI 识图不可用，自动改用文件夹名匹配")
            image_match_mode = "folder"
        mode_label = {"folder": "文件夹名匹配", "vision": "AI 视觉识别",
                      "hybrid": "智能混合"}[image_match_mode]
        add_log("📁 步骤 4/7", "info", f"扫描图片（模式: {mode_label}）...")
        try:
            scan_dir = Path(images_dir)
            if scan_dir.name != "残次品":
                possible = scan_dir / "残次品"
                if possible.is_dir():
                    scan_dir = possible

            folder_items = scan_image_folders(str(scan_dir))

            # 4a: 文件夹名匹配（名称相似度 + 数量兜底）
            # 数量兜底：名称对不上时，若某缺陷的数量与某文件夹的照片张数
            # 唯一一一对应，则按数量配对（修复「大气泡（大于15mm）+过期日期」
            # 这类组合名匹配不到文件夹的问题）。
            if image_match_mode in ("folder", "hybrid"):
                match_map, quantity_keys = match_folders_to_defect_entries(
                    folder_items, defect_entries, verbose=False)

                for entry in defect_entries:
                    fi = match_map.get(entry["key"])
                    if fi is None:
                        continue
                    valid = [img for img in fi.images
                             if not img.lower().endswith('thumbs.db')]
                    if not valid:
                        continue
                    image_match_map[entry["key"]] = valid[0]
                    image_folder_map[entry["key"]] = {
                        "all": valid, "folder": fi.folder_name,
                        "method": "quantity" if entry["key"] in quantity_keys
                                  else "folder",
                    }
                add_log("📁 步骤 4/7", "info",
                        f"文件夹匹配 {len(match_map)} 项"
                        f"（其中数量兜底 {len(quantity_keys)} 项）")

            # 4b: AI 闭环识图；候选仅使用 Excel 中的缺陷名称
            if image_match_mode in ("vision", "hybrid"):
                try:
                    all_images = scan_all_images(str(scan_dir))
                    scanned_images = all_images
                    remaining_entries = [e for e in defect_entries
                                         if e["key"] not in image_match_map]
                    remaining_names = list(dict.fromkeys(
                        e["defect_type"] for e in remaining_entries))
                    if all_images and remaining_names:
                        add_log("📁 步骤 4/7", "info",
                                f"🤖 Qwen-VL 闭环识图: {len(all_images)} 张图片 × "
                                f"{len(remaining_names)} 种候选缺陷（入残+入良）...")
                        assignments = match_images_to_defects_ai(
                            all_images, remaining_names)
                        for dt, img, conf, reason in assignments:
                            if not img:
                                continue
                            # 同名缺陷若分属入残/入良，分别保留各自配图键，
                            # 后续可在确认界面逐组更换或跳过。
                            for entry in remaining_entries:
                                if entry["defect_type"] != dt:
                                    continue
                                key = entry["key"]
                                if key not in image_match_map:
                                    image_match_map[key] = img
                                    image_folder_map[key] = {
                                        "all": all_images,
                                        "folder": "(AI 视觉识别)",
                                        "method": "vision",
                                        "confidence": round(float(conf), 2),
                                        "reason": reason,
                                    }
                    v_n = len([k for k, v in image_folder_map.items()
                               if v.get("method") == "vision"])
                    f_n = len([k for k, v in image_folder_map.items()
                               if v.get("method") in ("folder", "quantity")])
                    add_log("📁 步骤 4/7", "ok",
                            f"文件夹匹配 {f_n} 项 | AI 视觉匹配 {v_n} 项")
                except Exception as ve:
                    add_log("📁 步骤 4/7", "warn", f"AI 视觉匹配失败: {ve}")

            matched = len(image_match_map)
            total = len(defect_entries)
            add_log("📁 步骤 4/7", "ok", f"图片匹配 {matched}/{total} 个缺陷类型")
            if matched < total and image_match_mode == "folder":
                add_log("📁 步骤 4/7", "warn",
                        f"有 {total - matched} 个缺陷未匹配到图片；"
                        "可改用「AI 识图」或「智能混合」模式重试")

            # ── 统计未匹配的文件夹（供确认界面人工指定）──
            matched_folder_names = {v.get("folder") for v in image_folder_map.values()}
            unmatched_folders = [
                fi for fi in folder_items
                if fi.folder_name not in matched_folder_names
            ]
            st.session_state.unmatched_folders = unmatched_folders
            if unmatched_folders and image_match_mode in ("folder", "hybrid"):
                names = "、".join(
                    f"{fi.folder_name}({len([i for i in fi.images if not i.lower().endswith('thumbs.db')])}张)"
                    for fi in unmatched_folders)
                add_log("📁 步骤 4/7", "warn",
                        f"{len(unmatched_folders)} 个文件夹未匹配到缺陷: {names}；"
                        "可在裁剪确认界面手动指定")
        except Exception as e:
            add_log("📁 步骤 4/7", "warn", f"图片扫描异常: {e}")
    else:
        add_log("📁 步骤 4/7", "warn", "未提供图片目录，跳过")
        st.session_state.unmatched_folders = []

    # ── Step 5: AI 翻译 + 分组合并（残次品与微瑕均纳入）──
    add_log("🤖 步骤 5/7", "info", "AI 翻译缺陷类型并分别合并入残、入良...")
    try:
        all_dt = []
        for items in (report.defects, report.accepted_defects):
            all_dt += [d.defect_type for d in items if d.defect_type]
            all_dt += [d.minor_defect_type for d in items if d.minor_defect_type]
        if all_dt:
            translations, new_terms = translate_defect_types_checked(all_dt, term_db)
        else:
            translations, new_terms = {}, []
        st.session_state.translations = translations
        st.session_state.pending_terms = new_terms

        merged_defects = merge_defects(
            report.defects, translations, disposition="rejected")
        merged_acceptable_defects = merge_defects(
            report.accepted_defects, translations, disposition="accepted")
        add_log("🤖 步骤 5/7", "ok",
                f"翻译 {len(translations)} 种 | 待确认新术语 {len(new_terms)} 种 | "
                f"入残合并: {len(report.defects)}条 → {len(merged_defects)}种 | "
                f"入良合并: {len(report.accepted_defects)}条 → "
                f"{len(merged_acceptable_defects)}种")
    except Exception as e:
        # 翻译失败不阻断生成：术语库命中的保留，未命中的转人工确认
        add_log("🤖 步骤 5/7", "warn", f"AI 翻译失败，未命中词将转人工确认: {e}")
        translations, new_terms = {}, []
        seen_dt = set()
        for items in (report.defects, report.accepted_defects):
            for d in items:
                for dt in (d.defect_type, d.minor_defect_type):
                    if not dt or dt in seen_dt:
                        continue
                    seen_dt.add(dt)
                    term_en = term_db.find(dt) if term_db else None
                    if term_en:
                        translations[dt] = term_en
                    else:
                        new_terms.append({"original": dt, "core": _core_name(dt),
                                          "en": ""})
        st.session_state.translations = translations
        st.session_state.pending_terms = new_terms
        merged_defects = merge_defects(
            report.defects, translations, disposition="rejected")
        merged_acceptable_defects = merge_defects(
            report.accepted_defects, translations, disposition="accepted")

    # ── Step 6: 完整性检查 ──
    add_log("🔍 步骤 6/7", "info", "检查信息完整性...")
    missing = detect_missing_fields(report, all_placeholders)
    st.session_state.missing = missing
    if missing:
        add_log("🔍 步骤 6/7", "warn", f"{len(missing)} 项信息缺失")
    else:
        add_log("🔍 步骤 6/7", "ok", "所有必填项已就绪")

    # ── 保存到 session state ──
    st.session_state.prep_data = {
        "doc_path": template_path,
        "all_placeholders": all_placeholders,
        "image_ph": image_ph,
        "text_ph": text_ph,
        "report": report,
        "merged_defects": merged_defects,
        "merged_acceptable_defects": merged_acceptable_defects,
        "image_match_map": image_match_map,
        "image_folder_map": image_folder_map,
        "all_scanned_images": scanned_images,
        "translations": translations,
        "image_width": 3.0,
        # 全部扫描文件夹（供确认界面从「未匹配文件夹」中人工选图）
        "folder_items": folder_items,
        "unmatched_folders": st.session_state.get("unmatched_folders", []),
    }

    # ── 构建裁剪列表（入残 + 入良，全部缺陷都进入确认流程；
    #     未匹配到图片的缺陷可在确认界面手动指定图片来源或跳过）──
    crop_list = list(merged_defects) + list(merged_acceptable_defects)
    st.session_state.crop_list = crop_list
    st.session_state.crop_index = 0
    st.session_state.defect_crops = {}

    return True


# ═════════════════════════════════════════════════════════
# 流水线：模板填充（原 Step 7）
# ═════════════════════════════════════════════════════════

def run_template_fill():
    """从 session state 读取数据，执行 Step 7 模板填充"""
    data = st.session_state.prep_data
    doc = load_template(data["doc_path"])
    report = data["report"]
    merged_defects = data["merged_defects"]
    merged_acceptable_defects = data.get("merged_acceptable_defects", [])
    image_match_map = data["image_match_map"]
    translations = data["translations"]
    p = report.product

    add_log("✍️ 步骤 7/7", "info", "填充模板...")
    _saved = False

    try:
        # ── 7a: 文本占位符 ──
        product_name_en = p.product_name_en or p.product_name_cn

        prod_date_str = ""
        if p.production_date:
            try:
                dt = datetime.strptime(p.production_date[:10], "%Y-%m-%d")
                prod_date_str = dt.strftime("%Y.%m.%d")
            except ValueError:
                prod_date_str = p.production_date.replace('-', '.')

        text_mapping = {
            "Product_Name": product_name_en or "",
            "Manufacturer": p.manufacturer or "",
            "Manufacturer_number": p.batch_no or "",
            "Batch_Quantity": p.batch_quantity or "",
            "Batch Quantity": p.batch_quantity or "",
            "production_date": prod_date_str,
            "acceptable_defect_reason1": "",
            "acceptable_defect_reason2": "",
        }

        for i in range(1, 7):
            text_mapping[f"defect_reason{i}"] = (
                merged_defects[i - 1]["reason_en"] if i <= len(merged_defects) else ""
            )

        for key, value in text_mapping.items():
            replace_text_placeholder(doc, key, str(value))

        filled_count = len(text_mapping)
        add_log("✍️ 步骤 7/7", "info", f"占位符填充: {filled_count} 个")

        # ── 7b: 嵌套表格（新模板：入残在 R5 单元格，入良在第 2 页专用单元格）──
        r5_cell, _, _ = find_cell_by_keyword(doc, "Out of a total", table_index=0)
        if r5_cell:
            def build_nested(merged, group_label):
                out = []
                for d in merged:
                    img_path = image_match_map.get(d["key"], "")
                    crop_box = st.session_state.defect_crops.get(d["key"])
                    out.append({
                        "image_path": img_path,
                        "reason_en": d["reason_en"],
                        "count": d["count"],
                        "crop_box": crop_box,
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

            # 入残表（R5 单元格内第 0 个嵌套表，模板自带 6 列）
            rej_max_cols = nested_table_max_cols(r5_cell, 0)
            defects_for_nested = build_nested(merged_defects, "入残")
            filled_cols = fill_nested_table_defects(
                doc, r5_cell, defects_for_nested, image_width_cm=3.0, table_index=0
            )
            layout_rej = plan_nested_table_layout(len(merged_defects), rej_max_cols)
            add_log("✍️ 步骤 7/7", "info",
                    f"R5 入残嵌套表: {filled_cols} 张图片, {len(merged_defects)} 种缺陷, "
                    f"布局 {'+'.join(map(str, layout_rej)) if layout_rej else '无'}")

            # 入良：新模板第 2 页自带「固定句式 + 5 列嵌套表」；
            # 找不到该单元格时降级为旧克隆逻辑（克隆表已在上面建好）。
            if merged_acceptable_defects and accepted_total > 0:
                accepted_for_nested = build_nested(merged_acceptable_defects, "入良")

                if use_new_template:
                    # 1) 固定句式槽位: {{flaw_reason1..6}}
                    reasons = [d["reason_en"] for d in merged_acceptable_defects
                               if d.get("reason_en")]
                    n_reasons = len(reasons)
                    for i in range(1, 7):
                        if i <= n_reasons:
                            if i < 6 or n_reasons <= 6:
                                val = reasons[i - 1]
                            else:
                                # 超过 6 种：多余的并入第 6 个槽位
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
                        image_width_cm=3.0, table_index=0
                    )
                    layout_acc = plan_nested_table_layout(
                        len(merged_acceptable_defects), acc_max_cols)
                    add_log("✍️ 步骤 7/7", "info",
                            f"入良(第2页): 句式+嵌套表 {filled_acc} 张图片, "
                            f"{len(merged_acceptable_defects)} 种缺陷, "
                            f"布局 {'+'.join(map(str, layout_acc)) if layout_acc else '无'}")
                else:
                    # 旧模板兼容：总结段插在克隆表上方，再填充入良表
                    accepted_summary = build_accepted_summary_text(
                        merged_acceptable_defects, accepted_total)
                    if accepted_summary and cloned_tbl is not None:
                        insert_paragraph_before_table(
                            r5_cell, accepted_summary, cloned_tbl, 9)
                    filled_acc = fill_nested_table_defects(
                        doc, r5_cell, accepted_for_nested,
                        image_width_cm=3.0, table_index=1
                    )
                    add_log("✍️ 步骤 7/7", "warn",
                            f"未找到入良单元格，已用旧模板方式填充: {filled_acc} 张图片")
        else:
            add_log("✍️ 步骤 7/7", "warn", "未找到 R5 单元格")

        # ── 7c: R4 文字描述（新模板：只写入残，入良在第 2 页专用单元格）──
        r4_cell, _, _ = find_cell_by_keyword(doc, "产品品质异常状况", table_index=0)
        if r4_cell:
            if merged_defects:
                rejected_lines = [f"• {d['reason_en']}: {d['count']} boxes"
                                  for d in merged_defects if d["count"] > 0]
                if rejected_lines:
                    desc_para = r4_cell.add_paragraph()
                    desc_run = desc_para.add_run(
                        "Rejected (入残):\n" + "\n".join(rejected_lines))
                    desc_run.font.size = Pt(9)
                    add_log("✍️ 步骤 7/7", "info",
                            f"R4 添加入残描述 {len(rejected_lines)} 项")

        # ── 7d: R5 文本 ──
        if r5_cell:
            actual_qty = p.actual_quantity or p.batch_quantity
            if actual_qty:
                n = replace_plain_text_in_cell(r5_cell, "26168", actual_qty)
                if n > 0:
                    add_log("✍️ 步骤 7/7", "info", f"R5: 26168 → {actual_qty}")

            raw_r5 = get_cell_direct_text(r5_cell)
            raw_r5 = cleanup_empty_placeholders(raw_r5)

            # 入残总数 = 残次品 + 微瑕（merge_defects 已把两者合并进 merged_defects）
            rejected_total = report.total_defect_count + report.total_minor_count
            defect_summary = build_defect_summary_text(merged_defects, rejected_total)
            pattern = (
                r'\{\{defect_amount\}\}\s*boxes\s*were\s*found\s*to\s*be\s*defective\.?\s*'
                r'(?:Specifically,\s*there\s*were\s*cases\s*of\s*[^.]*\.?\s*)?'
            )
            raw_r5 = re.sub(pattern, defect_summary + ' ', raw_r5, flags=re.IGNORECASE)
            if '{{defect_amount}}' in raw_r5:
                raw_r5 = raw_r5.replace('{{defect_amount}}', str(rejected_total))
            raw_r5 = re.sub(
                r'Specifically,\s*there\s*were\s*cases\s*of\s*\{\{[^}]*\}\}[^.]*\.?\s*',
                '', raw_r5, flags=re.IGNORECASE
            )

            st.session_state.r5_text = raw_r5

            try:
                r5_final = polish_r5_text(raw_r5)
                r5_final = remove_chinese_from_text(r5_final)
                st.session_state.r5_polished = r5_final
                set_cell_direct_text(r5_cell, r5_final)
                add_log("✍️ 步骤 7/7", "ok", f"R5 AI润色完成 ({len(r5_final)} 字符)")
            except Exception as e:
                # 润色失败也要把替换好占位符的文本写回，避免 {{defect_amount}} 残留
                add_log("✍️ 步骤 7/7", "warn",
                        f"R5 AI润色失败，使用未润色文本（占位符已替换）: {e}")
                set_cell_direct_text(r5_cell, raw_r5)
                st.session_state.r5_polished = raw_r5

        # ── 保存 ──
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        st.session_state.output_bytes = buf.getvalue()
        st.session_state.report_data = report
        st.session_state.generated = True
        _saved = True

        add_log("🎉", "ok",
                f"报告生成 | 文本:{filled_count}处 | 图片:{len(image_match_map)}张 | "
                f"入残:{len(merged_defects)}种 | 入良:{len(merged_acceptable_defects)}种")

        # ── 报告生成后自动清除处理缓存 ──
        clear_work_cache()
        add_log("🗑️", "info", "处理缓存已自动清除")

    except Exception as e:
        add_log("✍️ 步骤 7/7", "error", f"填充过程出错: {e}")
        import traceback
        add_log("✍️ 步骤 7/7", "warn", traceback.format_exc()[-300:])

    # ── 兜底保存：如果上面没存成功，至少保存已有内容 ──
    if not _saved:
        try:
            buf = io.BytesIO()
            doc.save(buf)
            buf.seek(0)
            st.session_state.output_bytes = buf.getvalue()
            st.session_state.report_data = report
            st.session_state.generated = True
            _saved = True
            add_log("💾", "warn", "已保存不完整报告（请手动检查）")
        except Exception as save_err:
            add_log("💾", "error", f"保存失败: {save_err}")
            return False

    return True


# ═════════════════════════════════════════════════════════
# Phase 渲染器
# ═════════════════════════════════════════════════════════

def render_idle_phase():
    """Phase 'idle': 侧边栏文件上传 + 生成按钮"""
    pinned = get_pinned_template()

    with st.sidebar:
        st.subheader("📂 文件配置")

        # ── 模板区域（支持固定）──
        st.markdown("**必填文件**")

        if pinned:
            col_pin, col_unpin = st.columns([4, 1])
            with col_pin:
                st.success(f"📌 已固定: {pinned.name}")
            with col_unpin:
                if st.button("📌", help="取消固定模板", key="unpin_tpl"):
                    clear_pinned_template()
                    st.rerun()
            # 仍可手动上传新模板覆盖
            template_file = st.file_uploader(
                "上传新模板以替换固定模板 (.docx)", type=["docx"], key="tpl",
                help="上传新文件将覆盖固定模板")
            if template_file is None:
                st.caption("未上传新模板时将使用固定模板")
        else:
            template_file = st.file_uploader(
                "Word 模板 (.docx)", type=["docx"], key="tpl")

        excel_file = st.file_uploader(
            "理货 Excel (.xlsx)", type=["xlsx"], key="xls")

        st.markdown("**可选文件**")
        product_db_file = st.file_uploader(
            "产品对照表 (.xlsx)", type=["xlsx"], key="pdb")

        # ── 术语库（支持固定）──
        pinned_term = get_pinned_term()
        if pinned_term:
            col_pt, col_up = st.columns([4, 1])
            with col_pt:
                st.success(f"📌 已固定术语库: {pinned_term.name}")
            with col_up:
                if st.button("📌", help="取消固定术语库", key="unpin_term"):
                    clear_pinned_term()
                    st.rerun()
            terminology_file = st.file_uploader(
                "上传新术语库替换固定 (.xlsx/.json)",
                type=["xlsx", "json"], key="term",
                help="上传新文件将覆盖固定术语库")
            if terminology_file is None:
                st.caption("未上传新术语库时将使用固定术语库")
        else:
            terminology_file = st.file_uploader(
                "术语库 (.xlsx / .json)", type=["xlsx", "json"], key="term")
            if terminology_file is not None:
                if st.button("📌 固定此术语库（下次无需再传）", key="pin_term",
                             use_container_width=True):
                    dest = WORK_DIR / terminology_file.name
                    dest.write_bytes(terminology_file.getvalue())
                    set_pinned_term(str(dest))
                    st.rerun()

        _store_n = len(load_term_store())
        if _store_n:
            st.caption(f"📚 已保留术语库 {_store_n} 条（上传后自动累积，无需重复上传）")

        st.markdown("**图片目录**")
        st.caption("可直接填「残次品」文件夹的上级目录；"
                   "若图片散落无分类文件夹，可填任意上级目录并选择下方「AI 识图」模式")
        images_dir = st.text_input(
            "文件夹路径", key="img_dir",
            placeholder="例: .../FP-BSH20260415/残次照片")

        st.markdown("**图片匹配方式**")
        image_match_mode = st.radio(
            "选择如何为缺陷类型配图",
            options=["folder", "vision", "hybrid"],
            format_func=lambda m: {
                "folder": "📁 按文件夹名匹配（默认，最快）",
                "vision": "🤖 AI 识图（散图、无分类文件夹时用）",
                "hybrid": "🔀 智能混合（文件夹优先，缺失再 AI 识图）",
            }[m],
            index=0, key="img_match_mode",
            help=("按文件夹名匹配 = 原版逻辑，零成本、速度最快，要求文件夹名与缺陷类型对应；"
                  "AI 识图 = 逐张调用通义千问视觉模型识别图片内容（需 DASHSCOPE_API_KEY）；"
                  "智能混合 = 先文件夹名匹配，没匹配上的缺陷再交给 AI 识图。"))
        if image_match_mode != "folder" and not vision_available():
            st.caption("⚠️ 未检测到 DASHSCOPE_API_KEY，AI 识图不可用，将自动按文件夹名匹配")

        st.divider()

        # ── 生成按钮 ──
        can_generate = (template_file is not None or pinned is not None) and excel_file is not None

        if st.button("🚀 生成报告", type="primary", use_container_width=True,
                     disabled=not can_generate, key="btn_generate"):
            # 处理模板
            if template_file is not None:
                dest = WORK_DIR / template_file.name
                dest.write_bytes(template_file.getvalue())
                st.session_state["tpl_path"] = str(dest)
            elif pinned is not None:
                st.session_state["tpl_path"] = str(pinned)

            for key, f_obj in [("xls", excel_file),
                               ("pdb", product_db_file), ("term", terminology_file)]:
                if f_obj:
                    dest = WORK_DIR / f_obj.name
                    dest.write_bytes(f_obj.getvalue())
                    st.session_state[f"{key}_path"] = str(dest)
                else:
                    st.session_state[f"{key}_path"] = ""

            with st.spinner("⏳ 正在解析数据（AI 调用中，约需 10~90 秒，请稍候）..."):
                ok = run_data_prep(
                    template_path=st.session_state.get("tpl_path", ""),
                    excel_path=st.session_state.get("xls_path", ""),
                    product_db_path=st.session_state.get("pdb_path", ""),
                    images_dir=images_dir,
                    terminology_path=st.session_state.get("term_path", ""),
                    image_match_mode=image_match_mode,
                )
                if ok:
                    if template_file is not None and pinned is None:
                        st.session_state["_just_uploaded_tpl"] = True

                    _route_forward()
                else:
                    st.error("❌ 数据解析失败，请查看下方日志了解详情")
            st.rerun()

        if not can_generate:
            st.caption("⚠️ 请先上传 Word 模板和 Excel 文件")

        # ── 模板固定按钮（上传新模板后出现）──
        if template_file is not None:
            tpl_dest = WORK_DIR / template_file.name
            if not tpl_dest.exists() or (pinned is None or template_file.name != pinned.name):
                if st.button("📌 固定此模板（下次无需重新上传）",
                             use_container_width=True, key="pin_tpl"):
                    tpl_dest.write_bytes(template_file.getvalue())
                    set_pinned_template(str(tpl_dest))
                    st.success(f"已固定: {template_file.name}")
                    st.rerun()

        st.divider()

        # ── 缓存管理 ──
        if st.button("🗑️ 清除所有缓存", use_container_width=True, key="clear_cache"):
            clear_work_cache()
            st.success("缓存已清除")
            st.rerun()

        # 显示缓存大小
        cache_size = sum(
            f.stat().st_size for f in WORK_DIR.rglob("*") if f.is_file()
        )
        if cache_size > 0:
            st.caption(f"缓存: {cache_size / 1024 / 1024:.1f} MB")

    # 主区域 — idle
    st.markdown(
        '<div class="main-header">📋 理货报告 NCR 自动生成器</div>',
        unsafe_allow_html=True)
    st.caption("汤臣倍健 · 质检理货报告自动填充工具")

    col1, col2 = st.columns([2, 1])
    with col1:
        st.subheader("📝 生成日志")
        if not st.session_state.step_logs:
            st.info("上传 Word 模板和 Excel 文件后，点击左侧「🚀 生成报告」开始")
        else:
            for step, status, detail in st.session_state.step_logs:
                emoji = {"ok": "✅", "warn": "⚠️", "error": "❌"}.get(status, "⏳")
                if status == "error":
                    st.error(f"{emoji} **{step}** — {detail}")
                elif status == "warn":
                    st.warning(f"{emoji} **{step}** — {detail}")
                else:
                    st.markdown(f"{emoji} **{step}** — {detail}")
    with col2:
        _render_data_preview()


def render_crop_phase():
    """Phase 'crop': 全屏 Canvas 裁剪界面（支持拖拽框选 + 撤销 + 替换图片）"""
    crop_list = st.session_state.crop_list
    idx = st.session_state.crop_index
    total = len(crop_list)

    # ── 读取 canvas 拖拽传回的 query params ──
    qp = st.query_params
    canvas_drag = None
    try:
        if all(k in qp for k in ['crop_l', 'crop_t', 'crop_r', 'crop_b']):
            canvas_drag = {
                "left": float(qp["crop_l"]),
                "top": float(qp["crop_t"]),
                "right": float(qp["crop_r"]),
                "bottom": float(qp["crop_b"]),
            }
            st.query_params.clear()
    except Exception:
        pass

    # ── 侧边栏：进度 + 未匹配文件夹 + 操作 ──
    with st.sidebar:
        st.subheader("🔍 裁剪进度")
        confirmed_count = len([1 for d in crop_list
                               if d["key"] in st.session_state.defect_crops])
        st.progress(confirmed_count / max(total, 1),
                     text=f"{confirmed_count}/{total} 已确认")
        unmatched = st.session_state.prep_data.get("unmatched_folders", [])
        if unmatched:
            st.warning(
                "📁 未匹配到缺陷的文件夹:\n\n"
                + "\n".join(
                    f"• {fi.folder_name}（"
                    f"{len([i for i in fi.images if not i.lower().endswith('thumbs.db')])} 张）"
                    for fi in unmatched)
                + "\n\n可在确认界面为对应缺陷手动选图"
            )
        st.divider()
        if st.button("⏭️ 全部跳过（居中裁剪）", use_container_width=True,
                     key="skip_all_btn"):
            for d in crop_list:
                st.session_state.defect_crops[d["key"]] = None
            st.session_state.crop_index = total
            st.session_state.phase = "done"
            run_template_fill()
            st.rerun()

    # ── 主区域：裁剪界面 ──
    if idx >= total:
        st.session_state.phase = "done"
        run_template_fill()
        st.rerun()
        return

    d = crop_list[idx]
    data = st.session_state.prep_data
    # 支持替换图片：使用 session state 中保存的图片路径
    selected_img_key = f"selected_img_{d['key']}"
    if selected_img_key not in st.session_state:
        st.session_state[selected_img_key] = data["image_match_map"].get(
            d["key"], "")
    img_path = st.session_state[selected_img_key]

    st.markdown(
        f"<h2>🔍 图片裁剪确认 — 第 {idx + 1}/{total} 张</h2>",
        unsafe_allow_html=True
    )
    disposition_label = "入残" if d.get("disposition") == "rejected" else "入良"
    st.markdown(f"**处置分组**: {disposition_label} &nbsp;&nbsp;|&nbsp;&nbsp; "
                f"**缺陷 (CN)**: {d['defect_type']}")
    st.markdown(f"**Defect (EN)**: {d['reason_en']} &nbsp;&nbsp;|&nbsp;&nbsp; "
                f"**数量**: {d['count']} boxes")

    # ── 图片来源下拉框（本文件夹 + 未匹配文件夹，可手动指定）──
    folder_info = data.get("image_folder_map", {}).get(d["key"], {})
    all_images = folder_info.get("all", [])
    used_folders = {v.get("folder")
                    for v in data.get("image_folder_map", {}).values()}
    unmatched_candidates = []
    for fi in data.get("folder_items", []):
        if fi.folder_name in used_folders:
            continue
        for p in fi.images:
            if p.lower().endswith("thumbs.db"):
                continue
            unmatched_candidates.append(
                (f"❗未匹配 {fi.folder_name} / {Path(p).name}", p))

    select_options = []
    if img_path:
        select_options = [(f"📂 {folder_info.get('folder', '当前')} / "
                           f"{Path(p).name}", p) for p in all_images]
        select_options += unmatched_candidates
    else:
        select_options = unmatched_candidates + [("🚫 暂不配图（跳过）", "")]

    if select_options:
        labels = [o[0] for o in select_options]
        paths = [o[1] for o in select_options]
        if img_path and img_path in paths:
            current_idx = paths.index(img_path)
        else:
            current_idx = 0
        selected_label = st.selectbox(
            "📂 选择图片来源（含未匹配文件夹，可手动指定）",
            labels, index=current_idx, key=f"img_select_{idx}"
        )
        new_path = paths[labels.index(selected_label)]
        if new_path != img_path:
            st.session_state[selected_img_key] = new_path
            if new_path:
                data["image_match_map"][d["key"]] = new_path
                src_folder = next(
                    (fi.folder_name for fi in data.get("folder_items", [])
                     if new_path in fi.images), "手动指定")
                data["image_folder_map"][d["key"]] = {
                    "all": [new_path], "folder": src_folder,
                    "method": "manual",
                }
            else:
                data["image_match_map"].pop(d["key"], None)
            st.rerun()
    elif img_path:
        st.caption(f"📂 来源: {folder_info.get('folder', '?')} "
                   f"({len(all_images)} 张)")

    if not img_path:
        st.warning("该缺陷未匹配到图片。可在上方下拉框中从「未匹配文件夹」手动指定，"
                   "或直接「跳过」不配图。")

    crop_px = None  # 无图时的默认裁剪参数（居中裁剪占位）
    info = get_image_info(img_path)
    if info["is_landscape"]:
        st.caption(f"📷 横图 ({info['width']}×{info['height']}) → 已自动旋转")

    col_left, col_right = st.columns([3, 2])

    with col_left:
        if not img_path:
            st.info("🖼️ 暂无图片可裁剪（选择图片后此区域会显示裁剪工具）")
        else:
            st.markdown("**📷 调整裁剪区域**（拖拽框选 + 滑块微调）")

        if img_path:
            # ── 计算裁剪参数 ──
            rw, rh = info["rotated_width"], info["rotated_height"]
            target_ratio = TARGET_IMAGE_W_CM / TARGET_IMAGE_H_CM

            if rw / rh > target_ratio:
                max_crop_w = int(rh * target_ratio)
                max_crop_h = rh
            else:
                max_crop_w = rw
                max_crop_h = int(rw / target_ratio)

            # 如果 canvas 拖拽传回了坐标，用它们更新滑块默认值
            if canvas_drag:
                drag_zoom = int((canvas_drag["right"] - canvas_drag["left"]) *
                                rw / max_crop_w * 100) if max_crop_w > 0 else 85
                drag_zoom = max(50, min(100, drag_zoom))
                drag_off_x = int(canvas_drag["left"] * rw) if rw > 0 else 0
                drag_off_y = int(canvas_drag["top"] * rh) if rh > 0 else 0
                st.session_state[f"zoom_{idx}"] = drag_zoom
                st.session_state[f"offx_{idx}"] = min(drag_off_x, max(0, rw - int(max_crop_w * drag_zoom / 100)))
                st.session_state[f"offy_{idx}"] = min(drag_off_y, max(0, rh - int(max_crop_h * drag_zoom / 100)))

            zoom = st.slider(
                "🔍 缩放", 50, 100, 85, 5,
                key=f"zoom_{idx}",
                help="裁剪窗口占图片的比例：100%=完整图片，50%=放大聚焦"
            )
            crop_w = int(max_crop_w * zoom / 100)
            crop_h = int(crop_w / target_ratio)
            if crop_h > rh:
                crop_h = int(rh * zoom / 100)
                crop_w = int(crop_h * target_ratio)

            max_off_x = max(0, rw - crop_w)
            max_off_y = max(0, rh - crop_h)

            col_s1, col_s2 = st.columns(2)
            with col_s1:
                offset_x = st.slider(
                    "↔️ 水平位置", 0, max_off_x if max_off_x > 0 else 1,
                    max_off_x // 2 if max_off_x > 0 else 0,
                    key=f"offx_{idx}",
                    help="左右移动裁剪窗口"
                )
            with col_s2:
                offset_y = st.slider(
                    "↕️ 垂直位置", 0, max_off_y if max_off_y > 0 else 1,
                    max_off_y // 2 if max_off_y > 0 else 0,
                    key=f"offy_{idx}",
                    help="上下移动裁剪窗口"
                )

            current_box = {
                "left": offset_x / rw if rw > 0 else 0,
                "top": offset_y / rh if rh > 0 else 0,
                "right": (offset_x + crop_w) / rw if rw > 0 else 1,
                "bottom": (offset_y + crop_h) / rh if rh > 0 else 1,
            }
            st.session_state[f"canvas_box_{idx}"] = current_box
            crop_px = (offset_x, offset_y, offset_x + crop_w, offset_y + crop_h)

            # ── Canvas 可视化 ──
            viewer_html = generate_crop_viewer_html(img_path, selection_box=current_box)
            components.html(viewer_html, height=520)

    with col_right:
        if img_path:
            st.markdown("**✨ 裁剪预览**")
            preview_dir = WORK_DIR / "_previews"
            preview_dir.mkdir(exist_ok=True)
            preview_path = preview_dir / f"preview_{idx}.jpg"
            crop_and_standardize_image(img_path, str(preview_path), crop_box=crop_px)
            st.image(str(preview_path), caption="3.0 × 3.0 cm", width=220)

    # ── 操作按钮 ──
    st.markdown("---")
    btn_cols = st.columns([1, 1, 1, 1, 1])
    with btn_cols[0]:
        # 撤销：始终可回退（第一张除外）
        if idx > 0:
            if st.button("↩️ 上一张", use_container_width=True, key="prev_btn"):
                st.session_state.crop_index = idx - 1
                st.rerun()
    with btn_cols[1]:
        if st.button("✅ 确认裁剪", type="primary", use_container_width=True,
                     key=f"confirm_{idx}"):
            st.session_state.defect_crops[d["key"]] = crop_px
            # 保存当前选中的图片路径（无图时清除，避免写入空路径）
            if img_path:
                st.session_state.prep_data["image_match_map"][d["key"]] = img_path
            else:
                st.session_state.prep_data["image_match_map"].pop(d["key"], None)
            st.session_state.crop_index = idx + 1
            st.session_state.pop(f"canvas_box_{idx}", None)
            if st.session_state.crop_index >= total:
                st.session_state.phase = "done"
                run_template_fill()
            st.rerun()
    with btn_cols[2]:
        if st.button("🔄 居中裁剪", use_container_width=True, key=f"center_{idx}"):
            st.session_state.defect_crops[d["key"]] = None
            if img_path:
                st.session_state.prep_data["image_match_map"][d["key"]] = img_path
            else:
                st.session_state.prep_data["image_match_map"].pop(d["key"], None)
            st.session_state.crop_index = idx + 1
            st.session_state.pop(f"canvas_box_{idx}", None)
            if st.session_state.crop_index >= total:
                st.session_state.phase = "done"
                run_template_fill()
            st.rerun()
    with btn_cols[3]:
        if st.button("⏭️ 跳过", use_container_width=True, key=f"skip_{idx}"):
            st.session_state.defect_crops[d["key"]] = None
            st.session_state.crop_index = idx + 1
            st.session_state.pop(f"canvas_box_{idx}", None)
            if st.session_state.crop_index >= total:
                st.session_state.phase = "done"
                run_template_fill()
            st.rerun()
    with btn_cols[4]:
        if idx < total - 1:
            if st.button("下一张 →", use_container_width=True, key="next_btn"):
                st.session_state.crop_index = idx + 1
                st.rerun()

    # 下方日志摘要
    with st.expander("📝 数据准备日志", expanded=False):
        for step, status, detail in st.session_state.step_logs:
            emoji = {"ok": "✅", "warn": "⚠️", "error": "❌"}.get(status, "⏳")
            st.markdown(f"{emoji} **{step}** — {detail}")


def render_done_phase():
    """Phase 'done': 结果展示 + 下载"""
    with st.sidebar:
        st.subheader("📦 报告")

        if st.session_state.generated and st.session_state.output_bytes:
            st.success("报告已就绪")
            st.download_button(
                label="📥 下载报告 (.docx)",
                data=st.session_state.output_bytes,
                file_name=f"NCR_报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True, type="primary",
            )
        else:
            st.error("报告生成失败")
            st.caption("请查看右侧日志了解错误详情")
            if st.button("🔧 重试生成", use_container_width=True):
                run_template_fill()
                st.rerun()

        st.divider()
        if st.button("🔄 重新开始", use_container_width=True):
            clear_work_cache()
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            for k, v in INIT.items():
                st.session_state[k] = v
            st.rerun()

    # 主区域
    st.markdown(
        '<div class="main-header">📋 理货报告 NCR 自动生成器</div>',
        unsafe_allow_html=True)
    st.caption("汤臣倍健 · 质检理货报告自动填充工具")

    col1, col2 = st.columns([2, 1])
    with col1:
        st.subheader("📝 生成日志")
        for step, status, detail in st.session_state.step_logs:
            emoji = {"ok": "✅", "warn": "⚠️", "error": "❌"}.get(status, "⏳")
            if status == "error":
                st.error(f"{emoji} **{step}** — {detail}")
            elif status == "warn":
                st.warning(f"{emoji} **{step}** — {detail}")
            else:
                st.markdown(f"{emoji} **{step}** — {detail}")
    with col2:
        _render_data_preview()

    if st.session_state.r5_polished:
        with st.expander("✨ R5 最终文本"):
            st.text(st.session_state.r5_polished)

    if st.session_state.missing:
        with st.expander("⚠️ 缺失信息"):
            for m in st.session_state.missing:
                st.markdown(f"- ❌ {m}")


def _render_data_preview():
    """数据预览卡片"""
    if not (st.session_state.generated and st.session_state.report_data):
        return
    report = st.session_state.report_data
    p = report.product
    st.subheader("📊 数据预览")
    st.markdown(f"""
    <div style="background:#f8f9fa;border-radius:10px;padding:0.8rem 1rem;
                border-left:4px solid #4a6cf7;margin:0.4rem 0;font-size:0.9rem;">
        <strong>产品信息</strong><br>
        货号: <code>{p.product_code}</code><br>
        品名: {p.product_name_cn}<br>
        英文名: {p.product_name_en or '<span style="color:#999">(缺失)</span>'}<br>
        生产商: {p.manufacturer or '<span style="color:#999">(缺失)</span>'}<br>
        批次: {p.batch_no or '-'} | 批数量: {p.batch_quantity or '-'}<br>
        实际到货: {p.actual_quantity or '-'}
    </div>
    <div style="background:#f8f9fa;border-radius:10px;padding:0.8rem 1rem;
                border-left:4px solid #4a6cf7;margin:0.4rem 0;font-size:0.9rem;">
        <strong>入残统计</strong><br>
        缺陷项: <b>{len(report.defects)}</b> |
        入残总数: <b>{report.total_defect_count + report.total_minor_count}</b>
        （残次 {report.total_defect_count} + 微瑕 {report.total_minor_count}）<br>
        <strong>入良统计</strong><br>
        缺陷项: <b>{len(report.accepted_defects)}</b> |
        入良总数: <b>{report.total_acceptable_count + report.total_acceptable_minor_count}</b>
        （残次 {report.total_acceptable_count} + 微瑕 {report.total_acceptable_minor_count}）
    </div>
    """, unsafe_allow_html=True)

    prep = st.session_state.get("prep_data", {})
    for title, merged in (("入残", prep.get("merged_defects", [])),
                          ("入良", prep.get("merged_acceptable_defects", []))):
        if merged:
            with st.expander(f"🔍 合并后{title}缺陷类型"):
                for i, d in enumerate(merged, 1):
                    st.markdown(f"**{i}.** {d['reason_en']}: {d['count']} boxes")


def _rebuild_crop_list():
    """从入残、入良两组重建裁剪列表（全部缺陷都进入确认流程）。

    未匹配到图片的缺陷也会列出，可在确认界面手动指定图片来源或跳过。
    """
    data = st.session_state.prep_data
    all_defects = (data.get("merged_defects", [])
                   + data.get("merged_acceptable_defects", []))
    st.session_state.crop_list = list(all_defects)


# 缺失占位符 → (product 字段名, 中文标签)
_MISSING_FIELD_MAP = {
    "Product_Name": ("product_name_en", "产品英文名称"),
    "Manufacturer": ("manufacturer", "生产商"),
    "Manufacturer_number": ("batch_no", "批次号"),
    "Batch_Quantity": ("batch_quantity", "批数量"),
    "production_date": ("production_date", "生产日期"),
}


def _parse_fillable_missing(missing):
    """把缺失列表解析成可手动补全的字段。
    返回: [{"key","field","label","current"}, ...]（仅含能映射到 product 字段的项）"""
    p = st.session_state.prep_data.get("report").product
    out = []
    for m in missing or []:
        mm = re.search(r'\{\{(\w+)\}\}', m)
        if not mm:
            continue
        key = mm.group(1)
        if key in _MISSING_FIELD_MAP:
            field, label = _MISSING_FIELD_MAP[key]
            out.append({
                "key": key, "field": field, "label": label,
                "current": getattr(p, field, "") or "",
            })
    return out


def _route_after_prep():
    """根据裁剪列表与配图模式决定下一步 phase（crop / image_match / done）。"""
    if st.session_state.crop_list:
        mode = st.session_state.get("img_match_mode", "folder")
        degraded = mode in ("vision", "hybrid") and not vision_available()
        if mode == "folder" or degraded:
            st.session_state.phase = "crop"
        else:
            st.session_state.phase = "image_match"
    else:
        st.session_state.phase = "done"
        run_template_fill()


def _route_forward(after="prep"):
    """prep 之后按顺序路由：补全缺失 → 术语确认 → 合并复核 → 图片/裁剪/完成。

    after: 当前已完成到哪一步（"prep" / "review" / "terms"），
           跳过已走过的确认环节，避免绕回。
    """
    if after == "prep" and _parse_fillable_missing(st.session_state.missing):
        st.session_state.phase = "review"
        return
    if after in ("prep", "review") and st.session_state.get("pending_terms"):
        st.session_state.phase = "term_review"
        return
    if after in ("prep", "review", "terms"):
        st.session_state.phase = "merge_review"
        return
    _route_after_prep()


def _split_merged_entries(entries, split_keys):
    """把用户勾选拆分的合并条目按 Excel 来源行拆成独立条目。

    第一条保留原 key（保留已匹配的图片和裁剪），其余加 ::splitN 后缀
    （无配图，可在图片确认界面人工指定）。
    """
    out = []
    for e in entries:
        srcs = e.get("sources") or []
        if e["key"] in split_keys and len(srcs) > 1:
            for i, s in enumerate(srcs):
                k = e["key"] if i == 0 else f"{e['key']}::split{i}"
                out.append({
                    "key": k,
                    "defect_type": e["defect_type"],
                    "reason_en": e["reason_en"],
                    "count": s["count"],
                    "image_path": e["image_path"] if i == 0 else "",
                    "disposition": e.get("disposition", "rejected"),
                    "sources": [s],
                })
        else:
            out.append(e)
    return out


def render_merge_review_phase():
    """Phase 'merge_review'：人工复核合并结果与英文翻译严格性。

    - 展示每个最终条目：Excel 原名、数量、合并来源、可编辑的英文翻译
    - 同名合并组可勾选「拆分为独立条目」保持不合并
    - 修改英文会同步写入术语库（以核心语素为键）
    """
    data = st.session_state.prep_data
    merged_rej = data.get("merged_defects", [])
    merged_acc = data.get("merged_acceptable_defects", [])
    translations = data.get("translations", {})

    st.markdown('<div class="main-header">🔀 缺陷合并复核</div>',
                unsafe_allow_html=True)
    st.caption("同名缺陷已自动合并数量。请逐条复核：① 英文翻译是否严格对应 "
               "Excel 原文（含括号内的尺寸/条件说明，复合名用 + 连接各部分）；"
               "② 同名合并是否符合预期——不符合可勾选「拆分为独立条目」。"
               "修改英文会自动保存进术语库，下次直接复用。")

    edits, splits = {}, set()

    for group_label, entries in (("入残 (Rejected)", merged_rej),
                                 ("入良 (Acceptable)", merged_acc)):
        if not entries:
            continue
        st.subheader(group_label)
        for e in entries:
            srcs = e.get("sources", [])
            merged_note = ""
            if len(srcs) > 1:
                src_txt = "；".join(f"{s['name']} ×{s['count']}" for s in srcs)
                merged_note = f"🔗 由 {len(srcs)} 条 Excel 记录合并：{src_txt}"

            col1, col2, col3 = st.columns([2, 3, 1])
            with col1:
                st.markdown(f"**{e['defect_type']}**")
                if merged_note:
                    st.caption(merged_note)
            with col2:
                edits[e["key"]] = st.text_input(
                    "英文翻译", value=e["reason_en"], key=f"mren_{e['key']}")
            with col3:
                st.metric("数量", e["count"])
            if len(srcs) > 1:
                if st.checkbox("✂️ 拆分为独立条目（不合并）",
                               key=f"msplit_{e['key']}"):
                    splits.add(e["key"])
            st.divider()

    if st.button("✅ 确认合并结果并继续", type="primary",
                 use_container_width=True):
        # 1) 应用英文修改：写回条目 + translations + 术语库（核心语素为键）
        all_entries = merged_rej + merged_acc
        changed = 0
        for e in all_entries:
            new_en = (edits.get(e["key"]) or "").strip()
            if new_en and new_en != e["reason_en"]:
                e["reason_en"] = new_en
                translations[e["defect_type"]] = new_en
                core = _core_name(e["defect_type"])
                if core:
                    save_terms_to_store({core: new_en})
                changed += 1
        if changed:
            add_log("🔀 合并复核", "ok", f"更新 {changed} 条英文翻译（已入术语库）")

        # 2) 应用拆分
        if splits:
            data["merged_defects"] = _split_merged_entries(merged_rej, splits)
            data["merged_acceptable_defects"] = _split_merged_entries(
                merged_acc, splits)
            add_log("🔀 合并复核", "ok", f"拆分 {len(splits)} 组为独立条目")

        # 3) 重建裁剪列表（按新 key）
        match_map = data["image_match_map"]
        st.session_state.crop_list = [
            d for d in data["merged_defects"] + data["merged_acceptable_defects"]
            if match_map.get(d["key"], "")
            and Path(match_map.get(d["key"], "")).exists()
        ]
        _route_after_prep()
        st.rerun()

    if st.button("⏭️ 全部按当前结果继续（不修改）", use_container_width=True):
        _route_after_prep()
        st.rerun()


def render_term_review_phase():
    """Phase 'term_review'：AI 复核的新术语人工确认后加入术语库。"""
    data = st.session_state.prep_data
    pending = st.session_state.get("pending_terms", [])

    st.markdown('<div class="main-header">🧾 术语库扩充确认</div>',
                unsafe_allow_html=True)
    st.caption("以下缺陷类型在术语库中未命中，AI 已按「保健品生产制作、品质控制、"
               "生产质控质检行业」角色复核给出英文建议。请核对/修改后确认加入"
               "术语库（下次生成将直接复用，无需再翻译）。"
               "若建议为空（如 AI 翻译失败），请手动填写英文。")

    edits = {}
    with st.form("term_review_form"):
        for i, t in enumerate(pending):
            st.markdown(f"**{t['original']}**")
            edits[t["original"]] = st.text_input(
                "英文翻译", value=t["en"], key=f"term_review_{i}")
        submitted = st.form_submit_button(
            "✅ 确认并加入术语库", type="primary", use_container_width=True)

    if submitted:
        confirmed = {}
        for original, en in edits.items():
            en = en.strip()
            if en:
                confirmed[original] = en
        if confirmed:
            # 以核心语素为键入库；同步更新报告译文
            core_map = {t["original"]: t["core"] for t in pending}
            store_updates = {core_map[o]: en for o, en in confirmed.items()
                             if core_map.get(o)}
            added = save_terms_to_store(store_updates)
            for o, en in confirmed.items():
                data["translations"][o] = en
            # 用更新后的译文重建合并列表与裁剪列表（否则报告仍用旧中文名）
            data["merged_defects"] = merge_defects(
                data["report"].defects, data["translations"], disposition="rejected")
            data["merged_acceptable_defects"] = merge_defects(
                data["report"].accepted_defects, data["translations"],
                disposition="accepted")
            match_map = data["image_match_map"]
            st.session_state.crop_list = [
                d for d in data["merged_defects"] + data["merged_acceptable_defects"]
                if match_map.get(d["key"], "")
                and Path(match_map.get(d["key"], "")).exists()
            ]
            add_log("🧾 术语库", "ok",
                    f"新增 {added} 条术语入库，报告译文已同步更新")
        st.session_state.pending_terms = []
        _route_forward("terms")
        st.rerun()

    if st.button("⏭️ 跳过（本次不加入术语库）", use_container_width=True):
        st.session_state.pending_terms = []
        _route_forward("terms")
        st.rerun()


def render_review_phase():
    """Phase 'review'：缺失信息人工补全；也可跳过直接保底生成。"""
    data = st.session_state.prep_data
    report = data["report"]
    p = report.product
    fillable = _parse_fillable_missing(st.session_state.missing)

    st.markdown('<div class="main-header">✏️ 补全缺失信息</div>',
                unsafe_allow_html=True)
    st.caption("以下信息未能从 Excel / 产品数据库解析到，可手动补充后再生成；"
               "也可跳过，缺失项在报告中留空（保底生成）。")

    st.warning(f"检测到 {len(st.session_state.missing)} 项信息缺失：")
    for m in st.session_state.missing:
        st.markdown(f"- ❌ {m}")

    st.divider()

    with st.form("review_form"):
        st.subheader("手动补充")
        edits = {}
        for item in fillable:
            edits[item["field"]] = st.text_input(
                item["label"], value=item["current"],
                key=f"rv_{item['key']}",
                placeholder=f"请填写{item['label']}")
        submitted = st.form_submit_button(
            "✅ 保存补充信息并继续", type="primary", use_container_width=True)

    if submitted:
        for field, val in edits.items():
            if val.strip():
                setattr(p, field, val.strip())
        # 重新检测缺失，补充后可能已全部补齐
        st.session_state.missing = detect_missing_fields(
            report, data["all_placeholders"])
        if st.session_state.missing:
            add_log("🔍 步骤 6/7", "warn",
                    f"仍缺 {len(st.session_state.missing)} 项（将在报告中留空）")
        else:
            add_log("🔍 步骤 6/7", "ok", "缺失信息已补齐")
        _route_forward()
        st.rerun()

    if st.button("⏭️ 跳过补全，直接生成（保底）", use_container_width=True):
        add_log("🔍 步骤 6/7", "warn",
                f"跳过补全，{len(st.session_state.missing)} 项缺失将在报告中留空")
        _route_forward()
        st.rerun()


def render_image_match_phase():
    """Phase 'image_match'：展示 AI 的图文匹配结果，供用户核对 / 换图 / 跳过；
    并对识别失败或低置信度被丢弃的图片提供人工指定（含自定义缺陷名）。"""
    crop_list = st.session_state.crop_list
    total = len(crop_list)
    data = st.session_state.prep_data
    match_map = data.setdefault("image_match_map", {})
    folder_map = data.setdefault("image_folder_map", {})
    merged_defects = (data.get("merged_defects", [])
                      + data.get("merged_acceptable_defects", []))

    # 未匹配图片 = 扫描全集 - 当前被选中的图（含识别失败 / 低置信度被丢弃的）
    assigned = {p for p in match_map.values() if p}
    unmatched = [p for p in data.get("all_scanned_images", [])
                 if p not in assigned and Path(p).exists()]

    # ── 侧边栏：确认 / 跳过 ──
    with st.sidebar:
        st.subheader("🖼️ 图片匹配确认")
        st.caption(f"已匹配 {total} 项"
                   + (f" | 未匹配图片 {len(unmatched)} 张" if unmatched else ""))
        if st.button("✅ 确认全部并继续裁剪", type="primary",
                     use_container_width=True, key="img_confirm_all"):
            # 重建 crop_list：仅保留仍有图片的缺陷（跳过已设为空的项）
            _rebuild_crop_list()
            st.session_state.phase = "crop"
            st.rerun()
        if st.button("⏭️ 跳过全部（不插图）", use_container_width=True,
                     key="img_skip_all"):
            for d in merged_defects:
                match_map[d["defect_type"]] = ""
            st.session_state.crop_list = []
            st.session_state.phase = "done"
            run_template_fill()
            st.rerun()

    # ── 主区域：匹配清单 ──
    st.markdown(
        '<div class="main-header">🖼️ 图片匹配确认 — AI 已自动对应缺陷</div>',
        unsafe_allow_html=True)
    st.caption("请核对每张图片是否对应正确的缺陷类型；可下拉更换图片，"
               "或点击「跳过」不插图。确认后进入裁剪步骤。")

    for i, d in enumerate(crop_list):
        dt = d["defect_type"]
        cur = match_map.get(dt, "")
        meta = folder_map.get(dt, {})
        method = meta.get("method", "folder")
        conf = meta.get("confidence")
        candidates = meta.get("all", []) or ([cur] if cur else [])
        if cur and cur not in candidates:
            candidates = [cur] + candidates

        col1, col2 = st.columns([1, 2])
        with col1:
            if cur and Path(cur).exists():
                st.image(cur, width=200,
                         caption=(f"置信度 {conf}" if conf else ""))
            else:
                st.warning("⚠️ 无图片")
        with col2:
            st.markdown(f"**缺陷 (CN)**: {dt}")
            st.markdown(f"**Defect (EN)**: {d['reason_en']}  "
                        f"|  **数量**: {d['count']} boxes")
            badge = {"vision": "🤖 AI 视觉识别", "folder": "📁 文件夹名匹配",
                     "manual": "✍️ 人工指定"}.get(method, "📁 文件夹名匹配")
            st.caption(f"匹配方式: {badge}" + (f"  ·  置信度 {conf}" if conf else ""))
            reason = meta.get("reason", "")
            if method == "vision" and reason:
                st.caption(f"💬 AI 判断理由: {reason}")
            if len(candidates) > 1:
                names = [Path(p).name for p in candidates]
                idx = candidates.index(cur) if cur in candidates else 0
                sel = st.selectbox("更换图片", names, index=idx,
                                   key=f"imgsel_{i}")
                newp = candidates[names.index(sel)]
                if newp != cur:
                    match_map[dt] = newp
                    st.rerun()
            if st.button("⏭️ 跳过（不插图）", key=f"imgskip_{i}"):
                match_map[dt] = ""
                st.rerun()
        st.divider()

    # ── 主区域：未匹配图片人工指定 ──
    if unmatched:
        st.markdown(
            '<div class="main-header">🧩 未匹配图片 — 请人工指定缺陷</div>',
            unsafe_allow_html=True)
        st.caption("以下图片未被 AI 匹配到任何缺陷（识别失败或置信度低）。"
                   "可为每张图选择已识别出的缺陷类型，或自定义缺陷名称"
                   "（用于补充 Excel 中未被解析出的缺陷）。"
                   "不需要的图片保持「（不使用此图）」即可。")

        defect_types = [d["defect_type"] for d in merged_defects]
        OPT_SKIP, OPT_CUSTOM = "（不使用此图）", "✏️ 自定义缺陷名称…"

        # ── 二次确认：人工补充到「已有配图」的缺陷上时，选择用哪张 ──
        pa = st.session_state.get("pending_assign")
        if pa:
            pa_target, pa_img = pa["target"], pa["img"]
            cur = match_map.get(pa_target, "")
            st.warning(f"⚠️ 缺陷「{pa_target}」当前已有配图，请确认使用哪一张：")
            ca, cb = st.columns(2)
            with ca:
                if cur and Path(cur).exists():
                    st.image(cur, width=200, caption="当前已选（AI / 文件夹）")
                else:
                    st.info("（当前无有效配图）")
                if st.button("✅ 保留当前图片", key="pa_keep",
                             use_container_width=True):
                    st.session_state.pop("pending_assign", None)
                    st.rerun()
            with cb:
                st.image(pa_img, width=200, caption="人工补充的图片")
                if st.button("🔄 改用人补图片", key="pa_use",
                             use_container_width=True):
                    match_map[pa_target] = pa_img
                    folder_map[pa_target] = {
                        "all": [pa_img], "folder": "(人工指定)",
                        "method": "manual"}
                    st.session_state.pop("pending_assign", None)
                    add_log("🧩 图片匹配确认", "ok",
                            f"缺陷「{pa_target}」改用人补图片 "
                            f"{Path(pa_img).name}")
                    _rebuild_crop_list()
                    st.rerun()
            st.divider()

        for j, img in enumerate(unmatched):
            col1, col2 = st.columns([1, 2])
            with col1:
                st.image(img, width=200, caption=Path(img).name)
            with col2:
                options = [OPT_SKIP] + defect_types + [OPT_CUSTOM]
                sel = st.selectbox("指定缺陷类型", options, key=f"unm_sel_{j}")

                target, custom_count = "", 1
                if sel == OPT_CUSTOM:
                    custom_name = st.text_input(
                        "自定义缺陷名称（中文）", key=f"unm_name_{j}",
                        placeholder="例: 瓶身裂纹")
                    custom_count = st.number_input(
                        "数量（件）", min_value=1, step=1, value=1,
                        key=f"unm_cnt_{j}")
                    target = custom_name.strip()
                elif sel != OPT_SKIP:
                    target = sel

                if target and st.button("✅ 指定此图", key=f"unm_ok_{j}"):
                    if sel == OPT_CUSTOM:
                        # 自定义缺陷：追加进 merged_defects + 翻译英文名 + 累加总数
                        try:
                            tr = translate_defect_types([target])
                            reason_en = tr.get(target, target)
                        except Exception:
                            reason_en = target
                        data["merged_defects"].append({
                            "defect_type": target,
                            "reason_en": reason_en,
                            "count": int(custom_count),
                            "image_path": "",
                        })
                        data["report"].total_defect_count = (
                            getattr(data["report"], "total_defect_count", 0)
                            + int(custom_count))
                        add_log("🧩 图片匹配确认", "ok",
                                f"自定义缺陷「{target}」({custom_count}件) "
                                f"已加入报告 · EN: {reason_en}")
                        match_map[target] = img
                        folder_map[target] = {
                            "all": [img], "folder": "(人工指定)", "method": "manual"}
                        _rebuild_crop_list()
                        st.rerun()
                    elif match_map.get(target) and \
                            Path(match_map.get(target)).exists():
                        # 该缺陷已有配图 → 二次确认，不直接覆盖
                        st.session_state.pending_assign = {
                            "target": target, "img": img}
                        st.rerun()
                    else:
                        # 该缺陷尚无配图 → 直接指定（保证每缺陷仅一张图）
                        match_map[target] = img
                        folder_map[target] = {
                            "all": [img], "folder": "(人工指定)", "method": "manual"}
                        add_log("🧩 图片匹配确认", "ok",
                                f"缺陷「{target}」指定图片 {Path(img).name}")
                        _rebuild_crop_list()
                        st.rerun()
                elif not target:
                    st.caption("↑ 选择缺陷类型或填入自定义名称后即可指定")
            st.divider()


# ═════════════════════════════════════════════════════════
# 主路由
# ═════════════════════════════════════════════════════════

if st.session_state.phase == "idle":
    render_idle_phase()
elif st.session_state.phase == "review":
    render_review_phase()
elif st.session_state.phase == "term_review":
    render_term_review_phase()
elif st.session_state.phase == "merge_review":
    render_merge_review_phase()
elif st.session_state.phase == "image_match":
    render_image_match_phase()
elif st.session_state.phase == "crop":
    render_crop_phase()
elif st.session_state.phase == "done":
    render_done_phase()
