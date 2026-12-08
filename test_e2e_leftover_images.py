"""
E2E 验证：克隆入良表不得残留入残图片。

复现场景（与 app.py run_template_fill R5 逻辑一致）：
  - 入残表填充 5 种缺陷（带图）
  - clone 入残表生成入良表（此时克隆表带着 5 张入残图）
  - 入良表只填充 2 种缺陷（带图）
  => 修复前：入良表会残留 5-2=3 张克隆来的入残图
  => 修复后：入良表仅 2 张入良图，入残表仍 5 张

不依赖任何外部 API（DeepSeek/Qwen），只用真实模板 + 本地小图。
"""
import os
import sys
import tempfile

from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from template_engine import (
    load_template,
    find_cell_by_keyword,
    fill_nested_table_defects,
    clone_nested_table,
    get_nested_table,
)
from docx.oxml.ns import qn

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "work", "NCR标准模板.docx")


def make_img(path, color):
    Image.new("RGB", (80, 80), color).save(path, "JPEG")


def count_drawings(tbl):
    return len(tbl.findall(".//" + qn("w:drawing")))


def main():
    tmp = tempfile.mkdtemp(prefix="ncr_e2e_")
    rejected_imgs = {}
    accepted_imgs = {}
    rcolors = ["red", "green", "blue", "orange", "gray"]
    acolors = ["yellow", "purple"]
    for i, c in enumerate(rcolors):
        p = os.path.join(tmp, f"rej{i}.jpg")
        make_img(p, c)
        rejected_imgs[i] = p
    for i, c in enumerate(acolors):
        p = os.path.join(tmp, f"acc{i}.jpg")
        make_img(p, c)
        accepted_imgs[i] = p

    NUM_REJ = len(rejected_imgs)   # 5
    NUM_ACC = len(accepted_imgs)   # 2

    doc = load_template(TEMPLATE)
    r5_cell, ri, ci = find_cell_by_keyword(doc, "Out of a total", table_index=0)
    assert r5_cell is not None, "R5 单元格未找到（关键词 'Out of a total'）。请确认模板。"

    # 入残表（table_index=0）
    rejected = [
        {
            "image_path": rejected_imgs[i],
            "reason_en": f"Rejected defect {i}",
            "count": i + 1,
            "crop_box": None,
        }
        for i in range(NUM_REJ)
    ]
    filled_rej = fill_nested_table_defects(doc, r5_cell, rejected, image_width_cm=3.0, table_index=0)
    print(f"[入残] filled={filled_rej} (期望 {NUM_REJ})")

    # 克隆 -> 入良表（table_index=1）
    clone_nested_table(r5_cell, source_index=0)
    accepted = [
        {
            "image_path": accepted_imgs[i],
            "reason_en": f"Acceptable defect {i}",
            "count": i + 1,
            "crop_box": None,
        }
        for i in range(NUM_ACC)
    ]
    filled_acc = fill_nested_table_defects(doc, r5_cell, accepted, image_width_cm=3.0, table_index=1)
    print(f"[入良] filled={filled_acc} (期望 {NUM_ACC})")

    # 计数每张嵌套表里的图片
    rej_tbl = get_nested_table(r5_cell, 0)
    acc_tbl = get_nested_table(r5_cell, 1)
    rej_draw = count_drawings(rej_tbl)
    acc_draw = count_drawings(acc_tbl)
    print(f"[入残表] w:drawing 数量 = {rej_draw} (期望 {NUM_REJ})")
    print(f"[入良表] w:drawing 数量 = {acc_draw} (期望 {NUM_ACC})")

    # 关键断言：入良表不得残留克隆来的入残图
    assert rej_draw == NUM_REJ, f"入残表图片数异常: {rej_draw} != {NUM_REJ}"
    assert acc_draw == NUM_ACC, (
        f"入良表残留图片！实际 {acc_draw} 张，期望 {NUM_ACC} 张。"
        f"多出 {acc_draw - NUM_ACC} 张是克隆来的入残图（未修复）。"
    )

    # 保存并重新加载，确认 docx 仍然有效
    out_path = os.path.join(tmp, "e2e_output.docx")
    doc.save(out_path)
    doc2 = load_template(out_path)
    r5b, _, _ = find_cell_by_keyword(doc2, "Out of a total", table_index=0)
    acc_tbl2 = get_nested_table(r5b, 1)
    acc_draw2 = count_drawings(acc_tbl2)
    print(f"[重加载] 入良表 w:drawing 数量 = {acc_draw2}")
    assert acc_draw2 == NUM_ACC, f"保存后再次检查失败: {acc_draw2} != {NUM_ACC}"

    print("\n✅ E2E 通过：克隆入良表无残留图片，入残/入良图片数均正确。")


if __name__ == "__main__":
    main()
