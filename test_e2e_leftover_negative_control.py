"""
负向对照：把 _clear_nested_cell_text 还原成「修复前」的纯文本版本，
并把 _rebuild_row_cells 替换为空操作（旧实现不清除多余格子），
确认同一场景下入良表会残留克隆来的入残图（从而证明 e2e 测试确实在检验该 bug）。
"""
import os
import sys
import tempfile

from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import template_engine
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


# ── 修复前的旧实现：只清文本，不删 w:drawing ──
def old_clear_nested_cell_text(cell_element, ns_w):
    for p in cell_element.findall("{%s}p" % ns_w):
        for r in p.findall("{%s}r" % ns_w):
            for t in r.findall("{%s}t" % ns_w):
                t.text = ""
                t.set(qn("xml:space"), "preserve")


# ── 旧实现的行重建 = 不做任何事（保留克隆来的 6 格）──
def old_rebuild_row_cells(row_el, ns_w, num_cells, cell_w, cols):
    pass


def make_img(path, color):
    Image.new("RGB", (80, 80), color).save(path, "JPEG")


def count_drawings(tbl):
    return len(tbl.findall(".//" + qn("w:drawing")))


def main():
    tmp = tempfile.mkdtemp(prefix="ncr_neg_")
    rejected_imgs, accepted_imgs = {}, {}
    for i, c in enumerate(["red", "green", "blue", "orange", "gray"]):
        p = os.path.join(tmp, f"rej{i}.jpg"); make_img(p, c); rejected_imgs[i] = p
    for i, c in enumerate(["yellow", "purple"]):
        p = os.path.join(tmp, f"acc{i}.jpg"); make_img(p, c); accepted_imgs[i] = p

    NUM_REJ, NUM_ACC = len(rejected_imgs), len(accepted_imgs)

    # 注入旧实现
    template_engine._clear_nested_cell_text = old_clear_nested_cell_text
    template_engine._rebuild_row_cells = old_rebuild_row_cells

    doc = load_template(TEMPLATE)
    r5_cell, _, _ = find_cell_by_keyword(doc, "Out of a total", table_index=0)
    rejected = [{"image_path": rejected_imgs[i], "reason_en": f"Rejected {i}", "count": i + 1, "crop_box": None} for i in range(NUM_REJ)]
    fill_nested_table_defects(doc, r5_cell, rejected, image_width_cm=3.0, table_index=0)
    clone_nested_table(r5_cell, source_index=0)
    accepted = [{"image_path": accepted_imgs[i], "reason_en": f"Acceptable {i}", "count": i + 1, "crop_box": None} for i in range(NUM_ACC)]
    fill_nested_table_defects(doc, r5_cell, accepted, image_width_cm=3.0, table_index=1)

    rej_tbl = get_nested_table(r5_cell, 0)
    acc_tbl = get_nested_table(r5_cell, 1)
    rej_draw = count_drawings(rej_tbl)
    acc_draw = count_drawings(acc_tbl)
    print(f"[旧实现] 入残表 w:drawing = {rej_draw}, 入良表 w:drawing = {acc_draw} (期望残留 {rej_draw} 张但应为 {NUM_ACC})")

    if acc_draw == NUM_REJ and acc_draw > NUM_ACC:
        print(f"\n✅ 负向对照符合预期：修复前入良表残留 {acc_draw - NUM_ACC} 张克隆图（bug 确实存在）。")
    else:
        print(f"\n⚠️ 负向对照未复现 bug（入良表 {acc_draw} 张），可能模板/逻辑已变化。")


if __name__ == "__main__":
    main()
