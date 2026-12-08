"""
匹配逻辑回归测试：批次号前缀 + 件数后缀 + 组合名组件匹配 + 数量兜底。

覆盖真实场景（某客户 10072 批次，客户名已匿名化）：
  - 文件夹「10072大气泡+效期模糊可识别13199件」必须匹配
    「大气泡（大于15mm）+效期模糊可识别」，而不是被「效期模糊」抢走；
  - 文件夹「10072大气泡+轻微磨损562件」（组件是缺陷名的子集）
    匹配「大气泡（大于15mm）+轻微磨损+效期模糊可识别」；
  - 文件夹「10072脏污168件」匹配「脏污+效期模糊可识别」；
  - 名称对不上时，件数后缀数量兜底：「标签破损 x2」→「10072瓶签破损2件」。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from folder_scanner import (
    FolderItem, match_folders_to_defect_entries,
    _folder_qty, _clean_folder_name,
)


def F(name, n_imgs=1):
    return FolderItem(folder_name=name, folder_path=name,
                      images=[f"{name}/img{i}.jpg" for i in range(n_imgs)])


def E(key, dt, count):
    return {"key": key, "defect_type": dt, "count": count}


def main():
    # ── 清洗辅助函数 ──
    assert _folder_qty("10072脏污168件") == 168
    assert _folder_qty("破损") == 0
    assert _clean_folder_name("10072破损3件") == "10072破损"

    folders = [
        F("10072严重磨损115件", 13),
        F("10072双效期11件", 11),
        F("10072大气泡+效期模糊可识别13199件", 25),
        F("10072大气泡+轻微磨损562件", 13),
        F("10072小气泡+异物（小于3个）8件", 8),
        F("10072小气泡+效期模糊可识别1732件", 14),
        F("10072效期偏移（已上字）1件", 1),
        F("10072效期模糊169件", 14),
        F("10072无效期7件", 7),
        F("10072标签褶皱1件", 1),
        F("10072标签错位1件", 1),
        F("10072瓶盖翘起2件", 2),
        F("10072瓶签破损2件", 2),
        F("10072瓶身破损4件", 4),
        F("10072脏污168件", 11),
    ]
    entries = [
        E("rej::瓶身破损", "瓶身破损", 4),
        E("rej::无效期", "无效期", 7),
        E("rej::瓶盖翘起", "瓶盖翘起", 2),
        E("rej::效期偏移（已压字）", "效期偏移（已压字）", 1),
        E("rej::双效期", "双效期", 11),
        E("rej::效期模糊", "效期模糊", 196),
        E("acc::大气泡（大于15mm）+效期模糊可识别", "大气泡（大于15mm）+效期模糊可识别", 13199),
        E("acc::大气泡（大于15mm）+轻微磨损+效期模糊可识别",
          "大气泡（大于15mm）+轻微磨损+效期模糊可识别", 562),
        E("acc::脏污+效期模糊可识别", "脏污+效期模糊可识别", 168),
        E("acc::严重磨损", "严重磨损", 115),
        E("acc::标签褶皱", "标签褶皱", 1),
        E("acc::标签破损", "标签破损", 2),
        E("acc::小气泡(小于10mm)+效期模糊可识别", "小气泡(小于10mm)+效期模糊可识别", 1723),
        E("acc::小气泡（小于10mm）+异物（小于3个）", "小气泡（小于10mm）+异物（小于3个）", 8),
        E("acc::标签错位（小于3mm）", "标签错位（小于3mm）", 1),
    ]

    mm, qk = match_folders_to_defect_entries(folders, entries, verbose=False)

    expect = {
        "rej::瓶身破损": "10072瓶身破损4件",
        "rej::无效期": "10072无效期7件",
        "rej::瓶盖翘起": "10072瓶盖翘起2件",
        "rej::效期偏移（已压字）": "10072效期偏移（已上字）1件",
        "rej::双效期": "10072双效期11件",
        # 关键：效期模糊 必须匹配 效期模糊169件，而不是大气泡+效期模糊可识别
        "rej::效期模糊": "10072效期模糊169件",
        "acc::大气泡（大于15mm）+效期模糊可识别": "10072大气泡+效期模糊可识别13199件",
        "acc::大气泡（大于15mm）+轻微磨损+效期模糊可识别": "10072大气泡+轻微磨损562件",
        "acc::脏污+效期模糊可识别": "10072脏污168件",
        "acc::严重磨损": "10072严重磨损115件",
        "acc::标签褶皱": "10072标签褶皱1件",
        "acc::标签破损": "10072瓶签破损2件",  # 数量兜底
        "acc::小气泡(小于10mm)+效期模糊可识别": "10072小气泡+效期模糊可识别1732件",
        "acc::小气泡（小于10mm）+异物（小于3个）": "10072小气泡+异物（小于3个）8件",
        "acc::标签错位（小于3mm）": "10072标签错位1件",
    }

    n_ok = 0
    for e in entries:
        fi = mm.get(e["key"])
        want = expect.get(e["key"])
        if fi and fi.folder_name == want:
            n_ok += 1
        else:
            print(f"  ✗ {e['defect_type']}: 期望 {want}, 实际 {fi.folder_name if fi else '未匹配'}")

    assert n_ok == len(entries), f"只匹配对 {n_ok}/{len(entries)}"
    assert "acc::标签破损" in qk, "标签破损应通过数量兜底匹配"
    # 每个文件夹恰好用一次
    used = [fi.folder_name for fi in mm.values()]
    assert len(set(used)) == len(folders), f"有文件夹被重复使用: {used}"

    print(f"✅ 匹配回归测试通过: {n_ok}/{len(entries)} 全部正确（含组合名、批次前缀、件数兜底）")


if __name__ == "__main__":
    main()
