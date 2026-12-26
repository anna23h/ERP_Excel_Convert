"""直邮「拣货表+面单」：版式照天猫（vo_orders/build_excel.py），给 order_pool plan / scanlist 用（erp-private#9）。

拣货表 = 产品名 / PZN / 数量；面单 = 订单号 / 运单号 / 下单时间 / 产品名 / PZN / 数量 / 备注（空，打包员手写）。
不写状态和收件人。数量 >1 只标「数量」那一格。
"""
import os
from collections import OrderedDict, defaultdict

from openpyxl import Workbook

from common import xlsx as X
from direct_ship import direct_ship as D

PICK_HEADS = ["产品名", "PZN", "数量"]
FACE_HEADS = ["订单号", "运单号", "下单时间", "产品名", "PZN", "数量", "备注"]


def product_names(codes):
    """→ ({PZN: Odoo 产品名}, 提示)。只读；连不上 Odoo 就返回空，由调用方退回客户表里的名字。"""
    try:
        found = D.find_products(D.connect(), codes)
    except (Exception, SystemExit) as e:
        return {}, [f"连不上 Odoo（{type(e).__name__}），拣货表+面单的产品名用客户表里的"]
    return {c: " ".join(D.public_name(p["name"]).split()) for c, p in found.items()}, []


def pack_order(lines):
    """lines（都有运单号）→ [[同一包裹的行]]，按打包先后：单品包裹按产品成组，总件数多的产品先打，
    同产品里下单早的先打；一包多品的最后打，下单早的在前。"""
    parcels = OrderedDict()
    for l in lines:
        parcels.setdefault(l["track"], []).append(l)
    code = (lambda l: l.get("use") or l["code"])
    single, total = {}, defaultdict(int)
    for t, ls in parcels.items():
        cs = {code(l) for l in ls}
        if len(cs) == 1:
            single[t] = cs.pop()
            total[single[t]] += sum(l["qty"] for l in ls)

    def key(item):
        t, ls = item
        when = min(l["time"] or "9999" for l in ls)
        return (0, -total[single[t]], single[t], when, t) if t in single else (1, 0, "", when, t)
    return [ls for _, ls in sorted(parcels.items(), key=key)]


def _merge(ws, first, n, cols):
    for c in cols:
        ws.merge_cells(start_row=first, start_column=c, end_row=first + n - 1, end_column=c)
        ws.cell(first, c).alignment = X.LEFT_CENTER if FACE_HEADS[c - 1] in ("订单号", "运单号") else X.CENTER


def write_pick_face(folder, customer, lines, names, day):
    """没有运单号的行不写（扫码清单也不收，由调用方提示）。没有可写的返回 None，否则返回路径。"""
    lines = [l for l in lines if l["track"]]
    if not lines:
        return None
    code = (lambda l: l.get("use") or l["code"])
    name = {}
    for l in lines:
        name.setdefault(code(l), names.get(code(l)) or l["name"] or code(l))
    total = defaultdict(int)
    for l in lines:
        total[code(l)] += l["qty"]
    wb = Workbook()
    ws = wb.active
    ws.title = "拣货表"
    ws.append(PICK_HEADS)
    for c in sorted(total, key=lambda c: (name[c].lower(), c)):
        ws.append([name[c], c, total[c]])
    X.style_sheet(ws, len(PICK_HEADS), left_cols={"产品名", "PZN"}, small_cols={"产品名"},
                  widths={"产品名": 58, "PZN": 24, "数量": 10})
    X.apply_print(ws, fit_width=True)

    fs = wb.create_sheet("面单")
    fs.append(FACE_HEADS)
    spans = []
    for ls in reversed(pack_order(lines)):               # 从表底往上打包：最先打的在最后一行
        spans.append((fs.max_row + 1, ls))
        for l in ls:
            fs.append([l["order"], l["track"], (l["time"] or "")[:16], name[code(l)], code(l), l["qty"], None])
    X.style_sheet(fs, len(FACE_HEADS), left_cols={"订单号", "运单号", "产品名", "PZN"}, small_cols={"产品名"},
                  widths={"订单号": 30, "运单号": 24, "下单时间": 23, "产品名": 44, "PZN": 20, "数量": 8, "备注": 20})
    for (r,) in fs.iter_rows(min_row=2, min_col=FACE_HEADS.index("数量") + 1, max_col=FACE_HEADS.index("数量") + 1):
        if r.value > 1:
            r.fill = X.PRINT_HL
    for first, ls in spans:
        if len(ls) > 1:                                  # 同一包裹：运单号 / 备注合并；同一订单的再合并订单号 / 下单时间
            _merge(fs, first, len(ls), (2, 7) + ((1, 3) if len({l["order"] for l in ls}) == 1 else ()))
    X.apply_print(fs, landscape=True, fit_width=True, narrow=True)
    n = len({l["order"] for l in lines})
    path = X.unique_path(os.path.join(folder, f"{day:%Y}年{day:%m}月{day:%d}日{customer}{n}单 拣货表+面单.xlsx"))
    wb.save(path)
    return path
