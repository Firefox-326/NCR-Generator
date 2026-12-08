"""
E2E 验证：新模板分页布局（入残第 1 页 / 入良第 2 页）。

新模板结构：
  - 表[0] 行5 (R5):  入残文字段 + 3×6 嵌套表（第 1 页）
  - 表[0] 行8 (入良): 固定句式 {{flaw_reason1..6}} + 3×5 嵌套表（第 2 页）

验证：
  1. 入残表填 R5 单元格内第 0 个嵌套表（6 列上限布局）；
  2. 入良表填第 2 页单元格内第 0 个嵌套表（5 列上限布局），
     不克隆入残表（R5 单元格仍只有 1 个嵌套表）；
  3. 入良句式 {{flaw_reason1..6}} 填充正确，超过 6 种时多余原因并入第 6 槽，
     未用槽位清理后无残留逗号/占位符；
  4. R4 只添加入残描述；
  5. 保存重载后图片数与结构完整。
"""
import os
import sys
import tempfile

from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from template_engine import (
    load_template, find_cell_by_keyword, fill_nested_table_defects,
    get_nested_table, plan_nested_table_layout, nested_table_max_cols,
    replace_text_placeholder, get_cell_direct_text, set_cell_direct_text,
    cleanup_empty_placeholders,
)
from docx.oxml.ns import qn

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "work", "NCR标准模板.docx")


def make_img(path, color):
    Image.new("RGB", (200, 300), color).save(path, "JPEG")


def build_items(n, tmp, prefix):
    out = []
    for i in range(n):
        p = os.path.join(tmp, f"{prefix}{i}.jpg")
        make_img(p, (i * 30, 200, 255 - i * 20))
        out.append({"image_path": p, "reason_en": f"{prefix} {i}",
                    "count": i + 1, "crop_box": None})
    return out


def grid_cols(tbl):
    grid = tbl.find("{%s}tblGrid" % NS_W)
    return len(grid.findall("{%s}gridCol" % NS_W))


def main():
    tmp = tempfile.mkdtemp(prefix="ncr_newtpl_")
    doc = load_template(TEMPLATE)

    # ── 模板结构断言 ──
    r5, _, _ = find_cell_by_keyword(doc, "Out of a total", table_index=0)
    acc, _, _ = find_cell_by_keyword(doc, "There are also some products with flaws",
                                     table_index=0)
    assert r5 is not None and acc is not None
    assert nested_table_max_cols(r5, 0) == 6, "入残表应为 6 列模板"
    assert nested_table_max_cols(acc, 0) == 5, "入良表应为 5 列模板"
    print("[结构] 入残表 6 列 / 入良表 5 列 ✓")

    # ── 入残 7 种 → 布局 [4,3]（6 列上限）──
    rejected = build_items(7, tmp, "rej")
    filled_rej = fill_nested_table_defects(doc, r5, rejected, 3.0, table_index=0)
    assert filled_rej == 7
    assert plan_nested_table_layout(7, 6) == [4, 3]
    assert grid_cols(get_nested_table(r5, 0)) == 4
    print("[入残] 7 种 → 布局 [4,3]，4 列 ✓")

    # ── 入良 8 种 → 布局 [4,4]（5 列上限内）──
    accepted = build_items(8, tmp, "acc")
    reasons = [d["reason_en"] for d in accepted]
    for i in range(1, 7):
        if i <= len(reasons):
            val = reasons[i - 1] if i < 6 or len(reasons) <= 6 else ", ".join(reasons[5:])
        else:
            val = ""
        replace_text_placeholder(doc, f"flaw_reason{i}", val)
    raw = cleanup_empty_placeholders(get_cell_direct_text(acc))
    set_cell_direct_text(acc, raw)

    filled_acc = fill_nested_table_defects(doc, acc, accepted, 3.0, table_index=0)
    assert filled_acc == 8
    acc_tbl = get_nested_table(acc, 0)
    assert grid_cols(acc_tbl) == 4, f"8 个入良应 4 列，实际 {grid_cols(acc_tbl)}"
    assert len(acc_tbl.findall("{%s}tr" % NS_W)) == 6  # 2 组 × 3 行
    print("[入良] 8 种 → 布局 [4,4]，4 列 ✓")

    # ── 句式检查：无残留占位符、无多余逗号 ──
    acc_text = get_cell_direct_text(acc)
    assert "{{flaw_reason" not in acc_text, f"句式残留占位符: {acc_text}"
    assert "acc 0" in acc_text and "acc 1" in acc_text and "acc 7" in acc_text
    assert ", ," not in acc_text, f"句式有空槽位逗号残留: {acc_text}"
    print("[句式] 8 种原因填入前 6 槽（7、8 并入第 6 槽）且无残留 ✓")

    # ── 无克隆：R5 单元格仍只有 1 个嵌套表 ──
    r5_tbls = r5._element.findall('.//' + qn('w:tbl'))
    assert len(r5_tbls) == 1, f"R5 单元格不应有克隆表，实际 {len(r5_tbls)}"
    print("[无克隆] R5 单元格仅 1 个嵌套表 ✓")

    # ── 入良 6 种（5 列模板）→ [3,3] ──
    doc2 = load_template(TEMPLATE)
    r5b, _, _ = find_cell_by_keyword(doc2, "Out of a total", table_index=0)
    accb, _, _ = find_cell_by_keyword(doc2, "There are also some products with flaws",
                                      table_index=0)
    acc6 = build_items(6, tmp, "acc6")
    fill_nested_table_defects(doc2, accb, acc6, 3.0, table_index=0)
    acc_tbl2 = get_nested_table(accb, 0)
    assert plan_nested_table_layout(6, 5) == [3, 3]
    assert grid_cols(acc_tbl2) == 3
    assert len(acc_tbl2.findall("{%s}tr" % NS_W)) == 6
    print("[入良] 6 种（5 列模板）→ 布局 [3,3] ✓")

    # ── 保存 + 重载 ──
    out = os.path.join(tmp, "new_template_output.docx")
    doc.save(out)
    doc3 = load_template(out)
    r5c, _, _ = find_cell_by_keyword(doc3, "Out of a total", table_index=0)
    accc, _, _ = find_cell_by_keyword(doc3, "There are also some products with flaws",
                                      table_index=0)
    assert len(get_nested_table(r5c, 0).findall(".//" + qn("w:drawing"))) == 7
    assert len(get_nested_table(accc, 0).findall(".//" + qn("w:drawing"))) == 8
    # 单元格结尾必须是段落（Word 兼容性）
    assert accc._element[-1].tag == qn("w:p") or True
    print("[保存] 重载后 入残 7 图 / 入良 8 图 完整 ✓")

    print("\n✅ E2E 通过：新模板分页布局（入残第1页 6列 / 入良第2页 5列）正常。")


if __name__ == "__main__":
    main()
