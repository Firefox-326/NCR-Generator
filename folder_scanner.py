# folder_scanner.py
"""文件夹扫描模块 — 扫描子文件夹并收集图片"""

import os
import re
from pathlib import Path
from typing import List, Dict, Optional
from dataclasses import dataclass, field

from config import IMAGE_EXTENSIONS


@dataclass
class FolderItem:
    """单个缺陷文件夹的信息"""
    folder_name: str              # 原始文件夹名
    folder_path: str              # 文件夹完整路径
    images: List[str] = field(default_factory=list)  # 该文件夹下所有图片路径列表
    translated_name: str = ""     # 翻译后的名称（后续填充）


def find_images_in_folder(folder_path: str) -> List[str]:
    """
    获取文件夹内所有图片文件的路径（按文件名排序）。

    参数:
        folder_path: 文件夹路径

    返回:
        图片文件路径列表（使用正斜杠）
    """
    images = []
    try:
        for file in sorted(os.listdir(folder_path)):
            file_path = os.path.join(folder_path, file)
            if os.path.isfile(file_path):
                ext = Path(file).suffix.lower()
                if ext in IMAGE_EXTENSIONS:
                    images.append(file_path.replace("\\", "/"))
    except Exception as e:
        print(f"  [警告] 读取文件夹失败: {folder_path} - {e}")
    return images


def find_first_image(folder_path: str) -> Optional[str]:
    """
    获取文件夹内第一张图片的路径。

    参数:
        folder_path: 文件夹路径

    返回:
        第一张图片路径，没有则返回 None
    """
    images = find_images_in_folder(folder_path)
    return images[0] if images else None


def scan_image_folders(root_path: str) -> List[FolderItem]:
    """
    扫描根目录下所有一级子文件夹，收集每个文件夹中的图片。

    参数:
        root_path: 图片根目录路径

    返回:
        FolderItem 列表
    """
    root = Path(root_path)
    if not root.exists() or not root.is_dir():
        raise ValueError(f"提供的路径无效或不是文件夹: {root_path}")

    result = []
    for item in sorted(root.iterdir()):
        if item.is_dir():
            images = find_images_in_folder(str(item))
            folder_item = FolderItem(
                folder_name=item.name,
                folder_path=str(item).replace("\\", "/"),
                images=images
            )
            result.append(folder_item)

    print(f"📁 扫描完成: 共 {len(result)} 个分类文件夹")
    for item in result:
        print(f"  - {item.folder_name}: {len(item.images)} 张图片")

    return result


def scan_all_images(root_path: str, recursive: bool = True) -> List[str]:
    """
    扁平扫描目录下所有图片文件（不论是否有子文件夹结构）。

    用于「只有图片、没有分类文件夹名」的场景：把所有图片收集到一个扁平列表，
    交给视觉模型逐一识别其对应的缺陷类型。

    参数:
        root_path: 图片根目录
        recursive: 是否递归子目录（默认 True）

    返回:
        所有图片文件的绝对/相对路径列表（使用正斜杠），按路径排序
    """
    root = Path(root_path)
    if not root.exists() or not root.is_dir():
        print(f"  [警告] 图片目录无效或不存在: {root_path}")
        return []

    iterator = root.rglob("*") if recursive else root.glob("*")
    images = []
    for p in iterator:
        if p.is_file() and p.suffix.lower() in IMAGE_EXTENSIONS:
            images.append(str(p).replace("\\", "/"))

    images.sort()
    print(f"🖼️ 扁平扫描完成: 共 {len(images)} 张图片")
    return images


# ═══════════════════════════════════════════════════════════
# 缺陷类型 ↔ 文件夹 匹配（名称相似度 + 图片数量强化）
# ═══════════════════════════════════════════════════════════

def _valid_images(folder_item) -> List[str]:
    """返回文件夹内可用于报告的有效图片（排除 Thumbs.db 等干扰文件）。"""
    return [img for img in folder_item.images
            if not img.lower().endswith('thumbs.db')]


def _clean_defect_type(name: str) -> str:
    """去掉缺陷名中的括号说明（如「标签错位（上下错位大于3mm)」→「标签错位」）。"""
    return re.sub(r'[（(][^)）]*[)）]', '', str(name or '')).strip()


def _clean_folder_name(name: str) -> str:
    """去掉文件夹名末尾的件数后缀（如「破损3件」→「破损」）。"""
    return re.sub(r'\d+件?$', '', str(name or '')).strip()


def _folder_qty(name: str) -> int:
    """解析文件夹名末尾的数量后缀（如「10072脏污168件」→ 168），无则返回 0。"""
    m = re.search(r'(\d+)件?$', str(name or ''))
    return int(m.group(1)) if m else 0


def _split_components(s: str) -> List[str]:
    """把缺陷名/文件夹名拆成组件（+、/、空格等分隔），用于逐一比对。"""
    return [p for p in re.split(r'[+＋、,，/／\s]+', str(s or '')) if p]


def _folder_name_candidates(fn: str) -> set:
    """生成文件夹名的候选清洗版本。

    真实文件夹名形如「10072大气泡+效期模糊可识别13199件」：
      - 去件数后缀 → 「10072大气泡+效期模糊可识别」
      - 再去开头批次号前缀 → 「大气泡+效期模糊可识别」
      - 两者再去括号（应对文件夹名带括号说明的情况）
    与缺陷名比对时取所有候选中的最高分，避免误伤以数字开头的正常名称。
    """
    f = _clean_folder_name(fn)
    f_nodigits = re.sub(r'^\d+', '', f)
    return {c for c in (f, f_nodigits, _clean_defect_type(f),
                        _clean_defect_type(f_nodigits)) if c}


def match_folders_to_defect_entries(folder_items, defect_entries, verbose=True):
    """
    将缺陷类型匹配到图片文件夹，使用「名称组件 + 数量」双重信号。

    匹配策略：
      1. 第一轮：名称匹配（完全相等 > 组件全包含 > 反向包含 > 部分组件重叠），
         文件夹名会先去掉批次号前缀（如 10072）和件数后缀（如 13199件）；
         分数并列时优先「件数后缀 == Excel 数量」的文件夹，其次
         「照片张数 == Excel 数量」；
      2. 第二轮：数量兜底 —— 名称未匹配上的缺陷，若其数量与某个文件夹的
         件数后缀（或照片张数）唯一一一对应，则按数量配对。

    参数:
        folder_items: List[FolderItem]
        defect_entries: [{"key","defect_type","count", ...}]
            count 为该缺陷类型在 Excel 中的数量合计（残次 + 微瑕累加）

    返回:
        (match_map, quantity_keys)
        match_map: {entry_key: FolderItem} —— 每个缺陷最多分配一个文件夹
        quantity_keys: 通过「数量兜底」匹配到的 entry_key 集合
    """

    def name_score(ctype: str, fn: str) -> float:
        """缺陷名（已去括号）与文件夹名候选的组件级相似度，最高 3 分。"""
        ct_parts = _split_components(ctype)
        best = 0.0
        for cand in _folder_name_candidates(fn):
            if cand == ctype:
                return 3.0
            cd_parts = _split_components(cand)
            common = [p for p in ct_parts if p in cd_parts]
            if ct_parts and cd_parts and len(common) == len(ct_parts):
                # 缺陷的全部组件都在文件夹名里（文件夹是超集）
                best = max(best, 2.5)
            elif ct_parts and cd_parts and len(common) == len(cd_parts):
                # 文件夹的全部组件都在缺陷名里（文件夹是子集，
                # 如缺陷「脏污+效期模糊可识别」 vs 文件夹「脏污」）
                best = max(best, 2.2)
            elif common:
                best = max(best, 1.0 + 0.4 * len(common)
                           / max(len(ct_parts), len(cd_parts)))
            if ctype and cand.startswith(ctype):
                best = max(best, 2.0)
            elif ctype and ctype in cand:
                best = max(best, 1.5)
            elif ctype and cand in ctype:
                best = max(best, 2.1)
        return best

    used = set()
    match_map = {}

    # 第一轮：名称优先匹配
    for entry in defect_entries:
        ctype = _clean_defect_type(entry.get("defect_type"))
        ecnt = int(entry.get("count") or 0)
        best, best_key = None, (-1.0, -1)
        for fi in folder_items:
            if fi.folder_name in used:
                continue
            ns = name_score(ctype, fi.folder_name)
            if ns <= 0:
                continue
            # 并列时优先件数后缀一致，其次照片张数一致
            q = 0
            if ecnt > 0 and _folder_qty(fi.folder_name) == ecnt:
                q = 2
            elif ecnt > 0 and len(_valid_images(fi)) == ecnt:
                q = 1
            key = (ns, q)
            if key > best_key:
                best_key, best = key, fi
        if best:
            match_map[entry["key"]] = best
            used.add(best.folder_name)

    # 第二轮：数量兜底（名称未匹配，数量唯一对应才配对）
    quantity_keys = set()
    remaining_entries = [e for e in defect_entries if e["key"] not in match_map]
    remaining_folders = [fi for fi in folder_items if fi.folder_name not in used]

    def pair_by_quantity(get_count):
        """按 get_count(fi)/get_count(e) 的唯一 1:1 数量关系配对。"""
        nonlocal remaining_entries, remaining_folders
        cnt_entries: Dict[int, list] = {}
        cnt_folders: Dict[int, list] = {}
        for e in remaining_entries:
            c = int(e.get("count") or 0)
            if c > 0:
                cnt_entries.setdefault(c, []).append(e)
        for fi in remaining_folders:
            c = get_count(fi)
            if c > 0:
                cnt_folders.setdefault(c, []).append(fi)
        for c, ents in cnt_entries.items():
            folders = cnt_folders.get(c, [])
            if len(ents) == 1 and len(folders) == 1:
                match_map[ents[0]["key"]] = folders[0]
                quantity_keys.add(ents[0]["key"])
                used.add(folders[0].folder_name)
                if verbose:
                    print(f"   🔢 数量兜底匹配: {ents[0]['defect_type']} "
                          f"(x{c}) → {folders[0].folder_name}")
        remaining_entries = [e for e in remaining_entries
                             if e["key"] not in match_map]
        remaining_folders = [fi for fi in remaining_folders
                             if fi.folder_name not in used]

    # 2a: 件数后缀（如「…13199件」）与 Excel 数量一致
    pair_by_quantity(lambda fi: _folder_qty(fi.folder_name))
    # 2b: 照片张数与 Excel 数量一致
    pair_by_quantity(lambda fi: len(_valid_images(fi)))

    return match_map, quantity_keys
