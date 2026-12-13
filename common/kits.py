"""套件（phantom BoM）折算与本地套件对照表（流水线共用）。

- `explode` / `roll_sales`：原在 odoo_api/restock.py，safety_dynamic 借用。
- 本地对照表 `套件对照表.csv` 的查找与读取：原在 vo_orders/safety_dynamic.py，return_intake 借用。
（ISSUES [整理] B 一期抽出；原模块保留同名转发。）
"""
import csv
import os
import re
import sys
from collections import defaultdict
from datetime import date


def explode(pid, kit_map):
    """产品 → [(基础品 id, 系数)]。非套件返回 [(pid, 1.0)]。"""
    return kit_map.get(pid) or [(pid, 1.0)]


def roll_sales(rows, kit_map):
    """sale.report 按 (product, week) 的行 [(pid, 周标签, 件数)] → {基础品: {周标签: 件数}}。"""
    out = defaultdict(lambda: defaultdict(float))
    for pid, wk, q in rows:
        for base, k in explode(pid, kit_map):
            out[base][wk] += (q or 0) * k
    return out



# ---------- 本地套件对照表（ISSUES [拣货面单] S）----------
# 同事机器不连 Odoo 也能把套件归到基础品：开发机用 vo_orders/export_kits.py 导出，同事把文件放到程序旁。
# 用户定（2026-11-24）：**有本地对照表就只用它、不连 Odoo**；固定文件名、自动找，不加界面栏位。
KITS_FILE = "套件对照表.csv"
KITS_COLS = ("套件SKU", "基础品SKU", "系数", "导出日期")
KITS_STALE_DAYS = 90   # 2026-12-07 由 30 放宽（ISSUES [拣货面单] T：半年只新建 16 个套件，30 天多为空报）
_KIT_LIKE = re.compile(r"(x\d+|_(VO|GW))$", re.I)   # 名字像套件：…x2 / …_VO / …_GW


def kits_file_dirs():
    """找对照表的目录，按顺序：打包 exe 所在目录；仓库根（源码版）。"""
    dirs = []
    if getattr(sys, "frozen", False):
        dirs.append(os.path.dirname(sys.executable))
    dirs.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return dirs


def find_kits_file(dirs=None):
    """→ 第一个存在的对照表路径；都没有返回 None。"""
    for d in dirs if dirs is not None else kits_file_dirs():
        p = os.path.join(d, KITS_FILE)
        if os.path.isfile(p):
            return p
    return None


def load_kits(path, skus=None, today=None):
    """读本地对照表 → (kits={套件 SKU: (基础品 SKU, 系数)}, 说明, 导出日期 date 或 None, known=表里全部套件+基础品 SKU)。

    skus 给了就只留这批出现的套件；文件格式不对抛 ValueError（调用方降级）。
    说明里带导出日期，超过 KITS_STALE_DAYS 天加 ⚠ 提醒更新。
    """
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if rows and not set(KITS_COLS[:3]) <= set(rows[0]):
        raise ValueError(f"{KITS_FILE} 缺列，应有：{' / '.join(KITS_COLS)}")
    want = None if skus is None else {str(s).strip() for s in skus}
    kits, dates, known = {}, set(), set()
    for i, r in enumerate(rows, start=2):
        kit, base = (r.get("套件SKU") or "").strip(), (r.get("基础品SKU") or "").strip()
        if not kit or not base:
            continue
        try:
            k = float(r.get("系数") or "")
        except ValueError:
            raise ValueError(f"{KITS_FILE} 第 {i} 行系数不是数字：{r.get('系数')!r}") from None
        if k <= 0:
            raise ValueError(f"{KITS_FILE} 第 {i} 行系数必须大于 0：{k}")
        known.update((kit, base))
        if (r.get("导出日期") or "").strip():
            dates.add(r["导出日期"].strip())
        if want is None or kit in want:
            kits[kit] = (base, int(k) if k == int(k) else k)
    exported = None
    if dates:
        try:
            exported = max(date.fromisoformat(d) for d in dates)
        except ValueError:
            exported = None
    info = f"本地 {KITS_FILE}（{len(rows)} 条，本批用到 {len(kits)} 个套件"
    info += f"，导出于 {exported.isoformat()}）" if exported else "，导出日期不明）"
    age = ((today or date.today()) - exported).days if exported else None
    if age is None:
        info += "；⚠ 对照表没有导出日期，请找 Anna 要新的"
    elif age > KITS_STALE_DAYS:
        info += f"；⚠ 对照表已导出 {age} 天（超过 {KITS_STALE_DAYS} 天），请找 Anna 要新的"
    return kits, info, exported, known


def kit_like_missing(skus, known):
    """本批 SKU 里名字像套件、对照表里（套件和基础品两列）都没有的（对照表可能过期）→ 排序列表。
    11-24 全量 568 个套件里 514 个名字命中；也有 12 个基础品命中，所以基础品列也要算「已知」。"""
    return sorted({str(s).strip() for s in skus
                   if _KIT_LIKE.search(str(s).strip()) and str(s).strip() not in known})
