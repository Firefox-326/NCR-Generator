"""
E2E 验证：嵌套表格按数量上下两行平均分配 + 克隆表不再让 Word 报损坏。

布局规则（plan_nested_table_layout）：
  8  → [4, 4]（每行 4 个）
  9  → [5, 4]（第一行 5 个、第二行 4 个，第二行最后一格 gridSpan=2 补满宽度）
  7  → [4, 3]
  13 → [5, 4, 4]

另外验证 clone_nested_table 之后 R5 单元格最后一个元素必须是 w:p
（否则 Word 打开时报“文件已损坏”，入良表图片丢失）。

不依赖任何外部 API，只用真实模板 + 本地小图。
"""
import os
import sys
import tempfile

from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from template_engine import (
    load_template, find_cell_by_keyword, fill_nested_table_defects,
    clone_nested_table, get_nested_table, plan_nested_table_layout,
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
        out.append({"image_path": p, "reason_en": f"{prefix} defect {i}",
                    "count": i + 1, "crop_box": None})
    return out


def row_cells(tbl, row_idx):
    rows = tbl.findall("{%s}tr" % NS_W)
    return rows[row_idx].findall("{%s}tc" % NS_W)


def grid_cols(tbl):
    grid = tbl.find("{%s}tblGrid" % NS_W)
    return len(grid.findall("{%s}gridCol" % NS_W))


def last_cell_span(tbl, row_idx):
    tcs = row_cells(tbl, row_idx)
    tcPr = tcs[-1].find("{%s}tcPr" % NS_W)
    if tcPr is None:
        return 1
    gs = tcPr.find("{%s}gridSpan" % NS_W)
    return int(gs.get("{%s}val" % NS_W)) if gs is not None else 1


def main():
    # ── 单元: 布局规划 ──
    assert plan_nested_table_layout(0) == []
    assert plan_nested_table_layout(6) == [6]
    assert plan_nested_table_layout(7) == [4, 3]
    assert plan_nested_table_layout(8) == [4, 4]
    assert plan_nested_table_layout(9) == [5, 4]
    assert plan_nested_table_layout(12) == [6, 6]
    assert plan_nested_table_layout(13) == [5, 4, 4]
    assert plan_nested_table_layout(19) == [5, 5, 5, 4]
    print("[单元] plan_nested_table_layout 全部通过")

    tmp = tempfile.mkdtemp(prefix="ncr_layout_")

    # ── 场景1: 8 个入良 → 2 行 × 4 列 ──
    doc = load_template(TEMPLATE)
    r5, _, _ = find_cell_by_keyword(doc, "Out of a total", table_index=0)
    assert r5 is not None

    # 与生产旧模板兼容路径一致：先克隆原始 6 列表格，再填充
    clone_nested_table(r5, source_index=0)
    fill_nested_table_defects(doc, r5, build_items(3, tmp, "rej"), 3.0, table_index=0)
    filled = fill_nested_table_defects(doc, r5, build_items(8, tmp, "acc"), 3.0, table_index=1)
    assert filled == 8, f"入良应插入 8 张图，实际 {filled}"

    acc_tbl = get_nested_table(r5, 1)
    assert len(acc_tbl.findall("{%s}tr" % NS_W)) == 6, "8 个缺陷应 2 行组 = 6 行"
    assert grid_cols(acc_tbl) == 4, f"8 个缺陷应 4 列，实际 {grid_cols(acc_tbl)}"
    for r in range(6):
        assert len(row_cells(acc_tbl, r)) == 4, f"第 {r} 行应 4 格"
    # 每行 4 个 == 列数, 不应有 gridSpan
    for r in range(6):
        assert last_cell_span(acc_tbl, r) == 1
    print("[场景1] 8 个入良 → 4+4 ✓")

    # ── 场景2: 9 个入良 → 5 + 4, 第二行最后一格 gridSpan=2 ──
    doc2 = load_template(TEMPLATE)
    r5b, _, _ = find_cell_by_keyword(doc2, "Out of a total", table_index=0)
    clone_nested_table(r5b, source_index=0)
    fill_nested_table_defects(doc2, r5b, build_items(2, tmp, "rej2"), 3.0, table_index=0)
    filled = fill_nested_table_defects(doc2, r5b, build_items(9, tmp, "acc2"), 3.0, table_index=1)
    assert filled == 9

    acc_tbl2 = get_nested_table(r5b, 1)
    assert grid_cols(acc_tbl2) == 5, f"9 个缺陷应 5 列，实际 {grid_cols(acc_tbl2)}"
    for r in range(3):
        assert len(row_cells(acc_tbl2, r)) == 5, f"第 {r} 行（第一行组）应 5 格"
        assert last_cell_span(acc_tbl2, r) == 1
    for r in range(3, 6):
        assert len(row_cells(acc_tbl2, r)) == 4, f"第 {r} 行（第二行组）应 4 格"
        assert last_cell_span(acc_tbl2, r) == 2, "第二行组最后一格应横跨 2 列"
    print("[场景2] 9 个入良 → 5+4（gridSpan 补宽）✓")

    # ── 场景3: 克隆后单元格必须以段落结尾（Word 损坏修复）──
    tc_el = r5b._element
    assert tc_el[-1].tag == qn("w:p"), \
        f"R5 单元格最后一个元素应为 w:p，实际 {tc_el[-1].tag}"
    print("[场景3] 克隆表后单元格以 w:p 结尾 ✓")

    # ── 保存并重载, 确认图片数与结构不丢 ──
    out = os.path.join(tmp, "layout_output.docx")
    doc2.save(out)
    doc3 = load_template(out)
    r5c, _, _ = find_cell_by_keyword(doc3, "Out of a total", table_index=0)
    acc_tbl3 = get_nested_table(r5c, 1)
    assert len(acc_tbl3.findall(".//" + qn("w:drawing"))) == 9
    assert grid_cols(acc_tbl3) == 5
    print("[场景3] 保存重载后 9 张图 / 5 列结构完整 ✓")

    print("\n✅ E2E 通过：平均分配布局 + Word 兼容性修复均正常。")


if __name__ == "__main__":
    main()
