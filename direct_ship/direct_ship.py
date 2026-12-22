#!/usr/bin/env python3
"""直邮代发：每日发货表 → 当日发货 SO 导入表（含包裹费）；月度包裹费差额 SO；只读核对与结余台账。（ISSUES: [直邮代发] B / K）

结构（用户 2026-12-11 / 12-12 定）：
  - 主单（如 S04209）是一张**永不确认**的报价单，只记客户的订货、单价；仓库 = 客户专属仓库。
  - 每天一张发货 SO：只有产品行，单价按主单**先进先出**（主单产品行的顺序 = 下单先后；
    已发量 = 以往每日 SO 之和，从 Odoo 现算），跨批拆行、单价写死在导入表里。
  - 包裹费**每日收**（ISSUES [直邮代发] K，2026-12-14 用户定）：每日 SO 末尾一行 Packing Fee × 当天包裹数，
    按**基础价**；月初 `month`：上月包裹超过阈值（整月应按低价）→ 出一张差额 SO（Packing Fee × 当月包裹数 ×
    (低价 − 基础价)，负数），没超就不出、无阶梯价的客户也不出。阈值与单价是商业条款，写在 config.py（已 gitignore）的
    DIRECT_SHIP_CUSTOMERS，按主单分客户（ISSUES [直邮代发] AA，2026-12-21 起有第二个客户）。
  - 替代发货（erp-private#2）：发货表沿用客户下单的 PZN、实际寄的是 config.py 的 DIRECT_SHIP_PZN_SUBST 里的替代品时，
    `so` 一律先换成替代品再定价（替代品要在这张主单上），并另存一份「<发货表名>_替换后」供核对；替代品主单余量不够照样停。
  - 实物常常先寄走、系统后补收货（ISSUES [直邮代发] D）。每日顺序：补收货进 WH（录真实批次）→ 导入调拨
    WH/Stock → 客户仓库 → `ready` 确认够了 → 确认 SO → 验证出库 → 开票 → `check`。
  - 主单只追加、不改已有行（ISSUES [直邮代发] L）：下单 = 注释行「N月N日下单」+ 正数行；确定不供 = 注释行
    「N月N日 取消」+ 负数行（单价 = 被取消批的单价），按同产品同单价从最近一批往前冲减下单量。
  - 主单加了新单 / 取消后跑 `stock`（ISSUES [直邮代发] E / L）：按产品看全部待补——客户仓库应有 = 主单未发 +
    未出库每日 SO，待补 = 应有 − 在手 − 在途；WH 可用（在手 − 他单待出库）够的部分出调拨导入表，余下进固定一张
    补货清单（近一个月最低净价供应商，无则回落历史最近一次），用户在上面填 ERP 外已订，重跑按 PZN 保留。
  - 给客户的每日库存表（ISSUES [直邮代发] G）：剩余 = 主单下单 − 每日发货 SO 件数，**不读 Odoo 库存**，
    内部没及时收货 / 调拨 / 出库都不体现；`so` 每次顺带出一份（含当天、哪怕还没导入 Odoo）。
    `report --arrived`（ISSUES [直邮代发] N）：只算已到货 = max(剩余 − stock 口径的缺口, 0)，WH 已收货未调过去的算，
    已订 / 未收货 PO 不算；只出 PZN / 中文品名 / 品名 / 已到货库存。
    `so` / `ready` 按「所有未出库每日 SO 件数 − 客户仓库在手 − 在途调入」算缺口：WH 可用够的部分出调拨导入表，
    不够的列「先补收货」并带出该产品未完成的收货单。本工具对 Odoo **只读**。
  - 收到客户当日发货表就跑 `presort`（ISSUES [直邮代发] AB）：货要清点完才能入库、入库晚于打包发货，所以调拨单在入库前
    就开好，仓库收货时直接分货。要移 = 当日订单 − max(客户仓库在手 + 在途 − 未出库每日 SO − `--shipped`, 0)，按货源分
    现货 / 等到货（近 7 天的未完成收货单）/ 没有货源，前两类各出一张调拨导入表，另出一张给仓库的移货清单。
  - 随时要盘客户仓库就跑 `count`（erp-private#1）：库存快盘，一个产品一行给仓库填实数，另出按批次的账面快照内部对差异。

公开库：代码里不写客户名。客户 / 仓库 / 价格表 / 财政位置 / 税都从主单读，主单号由参数给。

用法：
    python3 -m direct_ship.direct_ship presort <客户当日发货表> --master S04209 [--shipped <已寄出、还没进 Odoo 的实际发货表> …]
    python3 -m direct_ship.direct_ship so <发货表.xlsx> --master S04209 [--date 2026-12-11]
    python3 -m direct_ship.direct_ship month 2026-12 --master S04209
    python3 -m direct_ship.direct_ship stock --master S04209   # 主单加了新单 / 取消后手动跑
    python3 -m direct_ship.direct_ship report --master S04209 [--sheet 发货表.xlsx …] [--arrived]   # 给客户的库存表
    python3 -m direct_ship.direct_ship ready <SO号>
    python3 -m direct_ship.direct_ship check <SO号>
    python3 -m direct_ship.direct_ship ledger --master S04209
    python3 -m direct_ship.direct_ship count --master S04209   # 客户仓库库存快盘

单号（Order Reference，导入表 `name` 列写死，不走 S 序列；ISSUES [直邮代发] C）：
    每日：LX20261211-47（前缀 + 发货日 + 当天包裹数）   月度包裹费：LX202612-PACK
    前缀按客户（config.py 的 DIRECT_SHIP_CUSTOMERS[主单]['prefix']，两位大写字母），缺配置 so / month 就停。
认单靠 Customer Reference（工具写进导入表，别手改）：
    每日：「S04209 2026-12-11-47」      月度：「S04209 2026-12-PACK-1034」（不含中文，ISSUES [直邮代发] J；
    旧写法「… 发货47单」「… 包裹费1034单」照样认）

退出码：0 成功（check / ledger 有问题也是 0，问题以 ⚠ 打印并在表里标黄）；
1 输入 / 用法错误；2 护栏停下（不出表，原因打印在终端）。
"""
import argparse
import csv
import html
import os
import re
import sys
from collections import OrderedDict, defaultdict
from datetime import date, datetime, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8")

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

from common.errors import StopError  # noqa: E402
from common.odoo_dates import berlin_date  # noqa: E402
from common.xlsx import unique_path  # noqa: E402

PACKING_CODE = "Service_Packing"
SOURCE_WH_CODE = "WH"
PO_WINDOW_DAYS = 30        # 补货清单看「近一个月」采购（用户 2026-12-12 定）
PO_CODE_RE = re.compile(r"^\s*(P\d+)")      # 调拨来源仓库（主仓）；客户仓库取主单的仓库
PICK_COLS = ["picking_type_id/.id", "location_id/.id", "location_dest_id/.id", "immediate_transfer", "origin",
             "move_ids_without_package/product_id/.id", "move_ids_without_package/name",
             "move_ids_without_package/product_uom_qty", "move_ids_without_package/product_uom/.id",
             "move_ids_without_package/location_id/.id", "move_ids_without_package/location_dest_id/.id"]
#: 每个直邮客户一套：单号前缀 + 包裹费（ISSUES [直邮代发] AA，2026-12-21 起按主单分客户），写在 config.py：
#:   DIRECT_SHIP_CUSTOMERS = {
#:       "<主单号>": {"prefix": "<两位大写字母>", "packing": {"base": <基础单价>, "tier": <单数阈值>, "high_volume": <超过阈值时整月单价>}},
#:       "<另一主单号>": {"prefix": "...", "packing": {"base": <单价>}},     # 没有 tier / high_volume = 无阶梯价
#:   }
#: 公开库不写价格、不写客户名。so / month 缺这一项就停（不回落到别的客户的前缀）；check / ledger 缺了只是不核包裹费单价。
CUSTOMERS_CONF = "DIRECT_SHIP_CUSTOMERS"
PREFIX_RE = re.compile(r"^[A-Z]{2}$")

SO_COLS = ["name", "partner_id/.id", "partner_invoice_id/.id", "partner_shipping_id/.id", "pricelist_id/.id",
           "warehouse_id/.id", "fiscal_position_id/.id", "payment_term_id/.id", "client_order_ref",
           "order_line/product_id/.id", "order_line/name", "order_line/product_uom_qty",
           "order_line/product_uom/.id", "order_line/price_unit", "order_line/tax_id/.id"]
HEAD_FIELDS = ["partner_id", "partner_invoice_id", "partner_shipping_id", "pricelist_id",
               "warehouse_id", "fiscal_position_id", "payment_term_id"]

#: 每日：「S04209 2026-12-11-47」（ISSUES [直邮代发] J：Customer Reference 不含中文）；也认旧写法「S04209 2026-12-11 发货47单」
#: 月度：「S04209 2026-12-PACK-1034」；也认旧写法「S04209 2026-12 包裹费1034单」
DAILY_RE = re.compile(r"^\s*(S\d+)\s+(\d{4}-\d{2}-\d{2})\s*(?:发货\s*|-)(\d+)\s*单?\s*$")
MONTH_RE = re.compile(r"^\s*(S\d+)\s+(\d{4}-\d{2})\s*(?:-PACK-|包裹费\s*)(\d+)\s*单?\s*$")

PZN_HEADS = ("商品PNZ码", "商品PZN码", "PZN码", "PZN", "PNZ")
QTY_HEADS = ("销售数量", "数量", "件数")
PARCEL_HEADS = ("快递单号", "运单号", "物流单号")
ORDER_HEADS = ("订单号",)
CN_NAME_HEADS = ("商品名称匹配", "商品名称", "品名")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
EPS = 1e-6


class InputError(Exception):
    pass


def say(s=""):
    print(s, flush=True)


def daily_ref(master, d, parcels):
    return f"{master} {d.isoformat()}-{parcels}"


def month_ref(master, ym, parcels):
    return f"{master} {ym}-PACK-{parcels}"


def daily_name(prefix, d, parcels):
    return f"{prefix}{d.strftime('%Y%m%d')}-{parcels}"


def month_name(prefix, ym):
    return f"{prefix}{ym.replace('-', '')}-PACK"


def check_name_free(od, name):
    """同名 SO 已存在（未取消）就停；只有已取消的同名单则返回提示（Odoo 不强制 SO 名唯一）。"""
    hits = od.execute("sale.order", "search_read", [[["name", "=", name]]], {"fields": ["name", "state"]})
    live = [h for h in hits if h["state"] != "cancel"]
    if live:
        raise StopError(f"单号 {name} 在 Odoo 里已经有了（状态 {live[0]['state']}），不能重复导入")
    return f"Odoo 里有 {len(hits)} 张已取消的同名单 {name}，导入后会重名，建议先把旧单改名" if hits else ""


CONF_HINT = (f"在 config.py 里加（或补上这张主单）：\n"
             f'  {CUSTOMERS_CONF} = {{"<主单号>": {{"prefix": "<两位大写字母，如 LX>", '
             '"packing": {"base": <基础单价>, "tier": <单数阈值，无阶梯就不写>, "high_volume": <超过阈值的整月单价>}}}}')


def customer_conf(master):
    """config.py 里这张主单的客户配置 → dict(prefix, packing=dict(base, tier, high_volume))；无阶梯价时 tier / high_volume 为 None。
    缺了或格式不对 → InputError（不回落到别的客户的前缀，[直邮代发] AA）。"""
    from common import localconf
    allc = localconf.get(CUSTOMERS_CONF) or {}
    c = allc.get(master) if isinstance(allc, dict) else None
    if not isinstance(c, dict):
        raise InputError(f"config.py 的 {CUSTOMERS_CONF} 里没有主单 {master}（单号前缀 / 包裹费按主单分客户）。" + CONF_HINT)
    prefix = str(c.get("prefix") or "")
    if not PREFIX_RE.match(prefix):
        raise InputError(f"{CUSTOMERS_CONF}[{master}] 的 prefix「{prefix}」要写两位大写字母（如 LX）。" + CONF_HINT)
    pk = c.get("packing") or {}
    try:
        base = float(pk["base"])
        has_tier = pk.get("tier") is not None or pk.get("high_volume") is not None
        tier = int(pk["tier"]) if has_tier else None
        high = float(pk["high_volume"]) if has_tier else None
    except (KeyError, TypeError, ValueError):
        raise InputError(f"{CUSTOMERS_CONF}[{master}] 的 packing 不对（base 必填；有阶梯价时 tier 和 high_volume 都要写）。"
                         + CONF_HINT)
    return dict(prefix=prefix, packing=dict(base=base, tier=tier, high_volume=high))


def packing_conf(master):
    return customer_conf(master)["packing"]


def packing_price(parcels, conf):
    return conf["high_volume"] if conf["tier"] is not None and parcels > conf["tier"] else conf["base"]


def month_adjust(parcels, conf):
    """月度差额单价（每包裹）：超过阈值 = 低价 − 基础价（负数），否则 0；无阶梯价恒为 0。"""
    if conf["tier"] is None or parcels <= conf["tier"]:
        return 0.0
    return round(conf["high_volume"] - conf["base"], 4)


def daily_packing_probs(svc, parcels, pk_id, base=None):
    """纯计算。svc: 每日 SO 的服务行 [dict(product_id, product_uom_qty, price_unit)]。
    → 问题列表：Packing 数量 ≠ 包裹数、单价 ≠ 基础价（base 给了才查）、别的服务行。"""
    probs = []
    pk = [l for l in svc if _id(l["product_id"]) == pk_id]
    other = [l for l in svc if _id(l["product_id"]) != pk_id]
    q = sum(l["product_uom_qty"] for l in pk)
    if abs(q - parcels) > EPS:
        probs.append(f"Packing Fee 共 {fmt_q(q)} ≠ 包裹数 {parcels}")
    if base is not None:
        bad = sorted({round(l["price_unit"], 4) for l in pk if abs(l["price_unit"] - base) > 0.0001})
        if bad:
            probs.append(f"Packing Fee 单价 {', '.join(f'{x:.2f}' for x in bad)} ≠ 基础价 {base:.2f}")
    for l in other:
        probs.append(f"多了服务行 {l['product_id'][1].strip()} × {fmt_q(l['product_uom_qty'])}")
    return probs


def packing_rule(conf):
    if conf["tier"] is None:
        return f"无阶梯价，每包 × {conf['base']:.2f}"
    return f"> {conf['tier']} 单整月 × {conf['high_volume']:.2f}，否则 × {conf['base']:.2f}"


def fmt_q(q):
    return int(q) if abs(q - round(q)) < EPS else q


# --------------------------------------------------------------------------
# 发货表
# --------------------------------------------------------------------------
def pzn8(v):
    s = re.sub(r"\D", "", str(v).strip().split(".")[0]) if v is not None else ""
    return s.zfill(8) if s else ""


def norm_code(v):
    """PZN → 8 位；更长的条码（如 16 位 GS1）原样留数字；没有数字的留原文。"""
    s = str(v).strip() if v is not None else ""
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    digits = re.sub(r"\D", "", s)
    if not digits:
        return s.upper()
    return digits.zfill(8) if len(digits) <= 8 else digits


def candidates(code, subst):
    """这个商品码可以拿哪些 PZN 发，靠前的优先；自己总在里面。"""
    alt = [norm_code(c) for c in subst.get(code, [])]
    return alt if code in alt else alt + [code]


def subst_conf():
    """config.py 的 DIRECT_SHIP_PZN_SUBST：发货表上的 PZN → 实际可发的 PZN（靠前优先）。"""
    from common import localconf
    return {norm_code(k): list(v) for k, v in (localconf.get("DIRECT_SHIP_PZN_SUBST") or {}).items()}


def swap_map(codes, subst, master_pzns):
    """纯计算。{发货表 PZN: 实际记账 PZN}，只含要换的（erp-private#2）。

    配了替代就一律换（用户 2026-12-22 定），哪怕原 PZN 主单还有余量；但替代品要在这张主单上，
    主单没有替代品的客户不换。"""
    out = OrderedDict()
    for code in codes:
        new = next((c for c in candidates(code, subst) if c in master_pzns), code)
        if new != code:
            out[code] = new
    return out


def swap_qty(qty, swaps):
    out = OrderedDict()
    for code, q in qty.items():
        c = swaps.get(code, code)
        out[c] = out.get(c, 0) + q
    return out


def _find_col(header, names):
    norm = [str(h).strip() if h is not None else "" for h in header]
    for n in names:
        if n in norm:
            return norm.index(n)
    return None


def read_sheet_rows(path):
    """第一张表的全部行（tuple）。.csv 按 utf-8-sig 读（扫码页导出的「直邮实际发货_….csv」，ISSUES-扫码回流 [扫码] D），其余按 xlsx。"""
    if str(path).lower().endswith(".csv"):
        with open(path, encoding="utf-8-sig", newline="") as f:
            return [tuple(c.strip() for c in r) for r in csv.reader(f)]
    wb = load_workbook(path, read_only=True, data_only=True)
    return list(wb.worksheets[0].iter_rows(values_only=True))


def shipment_header(rows):
    """表头行的下标（前 10 行里同时有 PZN 列和数量列的那行），找不到 → None。"""
    return next((i for i, r in enumerate(rows[:10])
                 if _find_col(r, PZN_HEADS) is not None and _find_col(r, QTY_HEADS) is not None), None)


def write_swapped(path, swaps, dest):
    """发货表另存一份，只把第一张表 PZN 列里要换的码换掉（「PZN-」之类的前缀保留），原表不动。→ {原 PZN: 换了几行}。

    按值另存（公式变成算好的数）：openpyxl 存回公式会丢缓存值，这份表再喂给别的命令就读不到数。"""
    n = defaultdict(int)

    def new_value(v):
        new = swaps.get(pzn8(v))
        if new is None:
            return v
        n[pzn8(v)] += 1
        s = str(v).strip()
        return re.sub(r"\d+", new, s, count=1) if isinstance(v, str) and len(re.findall(r"\d+", s)) == 1 else new

    if str(path).lower().endswith(".csv"):
        rows = [list(r) for r in read_sheet_rows(path)]
        h = shipment_header(rows)
        c = _find_col(rows[h], PZN_HEADS)
        for r in rows[h + 1:]:
            if c < len(r):
                r[c] = new_value(r[c])
        with open(dest, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(rows)
        return dict(n)
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    h = shipment_header(rows)
    c = _find_col(rows[h], PZN_HEADS)
    for i in range(h + 1, len(rows)):
        if rows[i][c] is not None:
            v = new_value(rows[i][c])
            if v != rows[i][c]:
                ws.cell(i + 1, c + 1).value = v
    wb.save(dest)
    return dict(n)


def read_shipments(path, any_code=False):
    """→ (OrderedDict pzn → 件数, 包裹数, 行数)。表头在前 10 行里找「商品PNZ码 / PZN」那一行。

    包裹 = 不同的快递单号（没有这一列就按订单号，再没有就按行）。一包多品时一个包裹占多行。
    any_code=True（presort 读客户的表）：非 8 位的商品码、没有快递单号的行也收，不因为它们整张停下。
    """
    try:
        rows = read_sheet_rows(path)
    except Exception as e:
        raise InputError(f"打不开发货表 {path}：{e}")
    hdr_i = shipment_header(rows)
    if hdr_i is None:
        raise InputError(f"发货表前 10 行里找不到 PZN 列（{' / '.join(PZN_HEADS)}）和数量列"
                         f"（{' / '.join(QTY_HEADS)}）")
    header = rows[hdr_i]
    c_pzn, c_qty = _find_col(header, PZN_HEADS), _find_col(header, QTY_HEADS)
    c_par = _find_col(header, PARCEL_HEADS)
    if c_par is None:
        c_par = _find_col(header, ORDER_HEADS)
    qty, parcels, n, bad = OrderedDict(), set(), 0, []
    for k, r in enumerate(rows[hdr_i + 1:], start=hdr_i + 2):
        get = (lambda c: r[c] if c is not None and c < len(r) else None)
        p_raw, q_raw = get(c_pzn), get(c_qty)
        if (p_raw in (None, "")) and (q_raw in (None, "")):
            continue
        p = norm_code(p_raw) if any_code else pzn8(p_raw)
        try:
            q = float(q_raw)
        except (TypeError, ValueError):
            q = None
        if not p or (len(p) != 8 and not any_code) or q is None or q <= 0 or abs(q - round(q)) > EPS:
            bad.append(f"第 {k} 行：PZN「{p_raw}」数量「{q_raw}」")
            continue
        n += 1
        qty[p] = qty.get(p, 0) + int(round(q))
        key = get(c_par) if c_par is not None else None
        if c_par is not None and key in (None, "") and any_code:
            key = None
        elif c_par is not None and key in (None, ""):
            bad.append(f"第 {k} 行：没有{header[c_par]}，数不了包裹")
            continue
        parcels.add(str(key).strip() if key is not None else f"row{k}")
    if bad:
        raise StopError("发货表有看不懂的行，未出表：\n  " + "\n  ".join(bad))
    if not qty:
        raise InputError("发货表里没有任何发货行")
    return qty, len(parcels), n


def read_cn_names(path):
    """发货表里的中文品名 → {pzn: 出现最多的那个名}。没有品名列就返回空。"""
    rows = read_sheet_rows(path)
    for i, r in enumerate(rows[:10]):
        c_pzn, c_nm = _find_col(r, PZN_HEADS), _find_col(r, CN_NAME_HEADS)
        if c_pzn is not None and c_nm is not None:
            cnt = defaultdict(lambda: defaultdict(int))
            for x in rows[i + 1:]:
                if c_pzn < len(x) and c_nm < len(x) and x[c_pzn] not in (None, "") and x[c_nm]:
                    cnt[pzn8(x[c_pzn])][html.unescape(str(x[c_nm])).strip()] += 1
            return {p: max(d, key=d.get) for p, d in cnt.items()}
    return {}


def names_path(master):
    return os.path.join(ROOT, "output", "direct_ship", f"中文名_{master}.json")


def update_names(master, sheets):
    """把发货表里的中文品名并进本机对照（output/ 下，不进 git；客户的叫法属业务数据）。→ 合并后的对照。"""
    import json
    p = names_path(master)
    cur = json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}
    for sh in sheets:
        cur.update(read_cn_names(sh))
    if sheets:
        os.makedirs(os.path.dirname(p), exist_ok=True)
        json.dump(cur, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1, sort_keys=True)
    for old, news in subst_conf().items():       # 替代品没有自己的中文名就用原 PZN 的（只在内存里补，不写进对照）
        for n in map(norm_code, news):
            if cur.get(old) and not cur.get(n):
                cur[n] = cur[old]
    return cur


# --------------------------------------------------------------------------
# 先进先出
# --------------------------------------------------------------------------
def fifo_remaining(batches, consumed):
    """batches: [dict(line_id, product_id, qty, price, …)]（已按下单先后排）；consumed: {product_id: 已发量}。

    → (每批剩余 {line_id: qty}, 超出主单的量 {product_id: qty})。已发量按批先进先出扣。
    """
    left = dict(consumed)
    rem, over = {}, {}
    for b in batches:
        take = min(b["qty"], max(left.get(b["product_id"], 0), 0))
        rem[b["line_id"]] = b["qty"] - take
        left[b["product_id"]] = left.get(b["product_id"], 0) - take
    for pid, q in left.items():
        if q > EPS:
            over[pid] = q
    return rem, over


def fifo_take(batches, rem, product_id, qty):
    """从剩余里按批取 qty → ([(batch, 取量)], 不够的量)。"""
    out, need = [], qty
    for b in batches:
        if need <= EPS:
            break
        if b["product_id"] != product_id or rem[b["line_id"]] <= EPS:
            continue
        t = min(need, rem[b["line_id"]])
        out.append((b, t))
        need -= t
    return out, max(need, 0)


def expected_by_price(batches, consumed_total, product_id):
    """已发总量按 FIFO 应落在各单价上的量 → {price: qty}（台账核对每日 SO 单价用）。"""
    exp, left = defaultdict(float), consumed_total
    for b in batches:
        if b["product_id"] != product_id or left <= EPS:
            continue
        t = min(b["qty"], left)
        exp[round(b["price"], 4)] += t
        left -= t
    return dict(exp)


# --------------------------------------------------------------------------
# Odoo 只读
# --------------------------------------------------------------------------
def connect():
    from odoo_api.odoo_client import Odoo
    return Odoo.connect(verbose=False)


def _id(v):
    return v[0] if isinstance(v, (list, tuple)) and v else None


BATCH_RE = re.compile(r"(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*下单")
CANCEL_RE = re.compile(r"(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*取消")


def split_master(lines):
    """纯计算（ISSUES [直邮代发] L）。lines: 主单全部行按 sequence 排，dict(id, display_type, name, qty, service)。

    注释行「N月N日下单」开一个下单批；「N月N日 取消」开一段取消。产品行：正数 = 下单（带所在批的标签 'MM-DD'，
    第一个注释行之前的为 None），负数 = 取消（必须写在取消注释行下面），取消注释行下面不许有正数行。服务行跳过。
    → ({line_id: 批标签}, {line_id: 取消标签}, 问题列表)。
    """
    order_tag, cancel_tag, probs = {}, {}, []
    mode, tag = "order", None
    for l in lines:
        if l.get("display_type"):
            m = BATCH_RE.search(l["name"] or "")
            c = CANCEL_RE.search(l["name"] or "")
            if m:
                mode, tag = "order", f"{int(m[1]):02d}-{int(m[2]):02d}"
            elif c:
                mode, tag = "cancel", f"{int(c[1]):02d}-{int(c[2]):02d}"
            continue
        if l.get("service"):
            continue
        first = (l["name"] or "").strip().split("\n")[0]
        if l["qty"] < -EPS:
            if mode != "cancel":
                probs.append(f"负数行「{first}」不在「N月N日 取消」注释行下面")
            cancel_tag[l["id"]] = tag
        elif l["qty"] > EPS:
            if mode == "cancel":
                probs.append(f"正数行「{first}」写在「{tag} 取消」注释行下面——新下单先加「N月N日下单」注释行")
            order_tag[l["id"]] = tag
    return order_tag, cancel_tag, probs


def apply_cancels(batches, cancels):
    """纯计算（ISSUES [直邮代发] L）。cancels: [dict(product_id, price, qty>0, name)]，按主单先后。

    每条取消按「同产品 + 同单价」从最近一批往前冲减下单量（b['qty'] 减、b['cancelled'] 加），冲不完就记问题。
    → 问题列表。
    """
    probs = []
    for c in cancels:
        left = c["qty"]
        cands = [b for b in batches if b["product_id"] == c["product_id"] and abs(b["price"] - c["price"]) < 0.0001]
        for b in reversed(cands):
            t = min(left, b["qty"])
            if t > EPS:
                b["qty"] -= t
                b["cancelled"] = b.get("cancelled", 0) + t
                left -= t
        if left > EPS:
            prices = sorted({round(b["price"], 4) for b in batches if b["product_id"] == c["product_id"]})
            probs.append(f"取消行「{c['name']}」{fmt_q(c['qty'])} × {c['price']:.2f}：" +
                         (f"同单价的下单只剩 {fmt_q(c['qty'] - left)} 件可冲" if cands else
                          "主单没有同产品同单价的下单行" + (f"（有：{', '.join(f'{x:.2f}' for x in prices)}）" if prices else "")))
    return probs


def stock_loc_of(od, so):
    """主单仓库的库存库位 → (id, 名称如「XXX/Stock」)。"""
    wh = od.execute("stock.warehouse", "read", [[_id(so["warehouse_id"])], ["lot_stock_id", "code"]])[0]
    return _id(wh["lot_stock_id"]), wh["lot_stock_id"][1]


def load_master(od, master):
    so = od.execute("sale.order", "search_read", [[["name", "=", master]]],
                    {"fields": ["id", "name", "state", "company_id"] + HEAD_FIELDS})
    if len(so) != 1:
        raise InputError(f"Odoo 里找不到主单 {master}（找到 {len(so)} 张）")
    so = so[0]
    if so["state"] not in ("draft", "sent"):
        raise StopError(f"主单 {master} 状态是 {so['state']}——主单应是永不确认的报价单（[直邮代发] B ②）。"
                        "确认过的主单会占预留、挂待开票，先处理主单再跑。")
    if not so["warehouse_id"]:
        raise StopError(f"主单 {master} 没有仓库")
    lines = od.search_read_all("sale.order.line", [["order_id", "=", so["id"]]],
                               ["id", "sequence", "display_type", "product_id", "name", "product_uom_qty",
                                "product_uom", "price_unit", "discount", "tax_id"], order="sequence,id")
    if any(l["discount"] for l in lines if not l["display_type"]):
        raise StopError(f"主单 {master} 有带折扣的行，工具不处理折扣（单价请直接写净价）")
    pids = sorted({_id(l["product_id"]) for l in lines if l["product_id"]})
    prods = {p["id"]: p for p in od.execute("product.product", "read", [pids, ["pzn", "default_code", "type"]])}
    for l in lines:
        l["qty"] = l["product_uom_qty"]
        l["service"] = not l["display_type"] and (not l["product_id"] or prods[_id(l["product_id"])]["type"] == "service")
    order_tag, cancel_tag, probs = split_master(lines)
    batches, cancels = [], []
    for l in lines:
        pid = _id(l["product_id"])
        if l["id"] in cancel_tag:
            cancels.append(dict(product_id=pid, price=l["price_unit"], qty=-l["qty"],
                                name=l["name"].strip().split("\n")[0]))
            continue
        if l["id"] not in order_tag:
            continue
        p = prods[pid]
        batches.append(dict(line_id=l["id"], product_id=pid, pzn=pzn8(p.get("pzn") or ""),
                            code=p.get("default_code") or "", name=l["name"], qty=l["qty"], ordered=l["qty"],
                            cancelled=0.0, tag=order_tag[l["id"]],
                            uom=_id(l["product_uom"]), price=l["price_unit"], tax=list(l["tax_id"])))
    if not batches:
        raise StopError(f"主单 {master} 没有产品行")
    probs += apply_cancels(batches, cancels)
    if probs:
        raise StopError(f"主单 {master} 的取消行有问题（[直邮代发] L）：\n  " + "\n  ".join(probs))
    so["stock_loc"], so["stock_loc_name"] = stock_loc_of(od, so)
    return so, batches


def load_children(od, master):
    """主单名下的每日 / 月度 SO（Customer Reference 以主单号开头，排除已取消）。"""
    sos = od.search_read_all("sale.order", [["client_order_ref", "=like", master + " %"], ["state", "!=", "cancel"]],
                             ["id", "name", "state", "client_order_ref", "amount_untaxed", "invoice_status",
                              "picking_ids", "invoice_ids", "date_order"], order="id")
    daily, monthly, odd = [], [], []
    for s in sos:
        ref = s["client_order_ref"] or ""
        m = DAILY_RE.match(ref)
        if m and m[1] == master:
            s["ship_date"], s["parcels"] = m[2], int(m[3])
            daily.append(s)
            continue
        m = MONTH_RE.match(ref)
        if m and m[1] == master:
            s["month"], s["parcels"] = m[2], int(m[3])
            monthly.append(s)
            continue
        odd.append(s)
    lines = od.search_read_all("sale.order.line", [["order_id", "in", [s["id"] for s in daily]],
                                                   ["display_type", "=", False]],
                               ["order_id", "product_id", "product_uom_qty", "price_unit", "qty_delivered",
                                "qty_invoiced"]) if daily else []
    # 服务行（Packing Fee）不是货：不算已发、不算待出库（ISSUES [直邮代发] I / K），单独放 s["svc"]
    pids = sorted({_id(l["product_id"]) for l in lines if l["product_id"]})
    service = {p["id"] for p in od.execute("product.product", "read", [pids, ["type"]]) if p["type"] == "service"} \
        if pids else set()
    by_so, svc_by_so = defaultdict(list), defaultdict(list)
    for l in lines:
        if not l["product_id"]:
            continue
        (svc_by_so if _id(l["product_id"]) in service else by_so)[_id(l["order_id"])].append(l)
    for s in daily:
        s["lines"] = by_so[s["id"]]
        s["svc"] = svc_by_so[s["id"]]       # 服务行（Packing Fee，[直邮代发] K）
    return daily, monthly, odd


def consumed_by_product(daily):
    c = defaultdict(float)
    for s in daily:
        for l in s["lines"]:
            c[_id(l["product_id"])] += l["product_uom_qty"]
    return dict(c)


def stock_available(od, loc_id):
    q = od.search_read_all("stock.quant", [["location_id", "child_of", loc_id]],
                           ["product_id", "quantity", "reserved_quantity"])
    onhand, avail = defaultdict(float), defaultdict(float)
    for r in q:
        onhand[_id(r["product_id"])] += r["quantity"]
        avail[_id(r["product_id"])] += r["quantity"] - r["reserved_quantity"]
    return dict(onhand), dict(avail)


def packing_product(od, fp_id):
    p = od.execute("product.product", "search_read", [[["default_code", "=", PACKING_CODE]]],
                   {"fields": ["id", "display_name", "uom_id", "taxes_id"]})
    if len(p) != 1:
        raise StopError(f"Odoo 里按内部编码 {PACKING_CODE} 找到 {len(p)} 个产品")
    p = p[0]
    taxes = list(p["taxes_id"])
    if fp_id:
        maps = od.execute("account.fiscal.position.tax", "search_read", [[["position_id", "=", fp_id]]],
                          {"fields": ["tax_src_id", "tax_dest_id"]})
        mp = {_id(m["tax_src_id"]): _id(m["tax_dest_id"]) for m in maps}
        taxes = [mp.get(t, t) for t in taxes if mp.get(t, t)]
    p["taxes"] = sorted(set(taxes))
    return p


# --------------------------------------------------------------------------
# 缺口 / 调拨（ISSUES [直邮代发] D）
# --------------------------------------------------------------------------
def undelivered(daily):
    """每日 SO（未取消）还没交付的量 → [(排序键, so 名, {product_id: qty})]，按发货日先后。"""
    out = []
    for s in daily:
        need = defaultdict(float)
        for l in s["lines"]:
            left = l["product_uom_qty"] - l["qty_delivered"]
            if left > EPS:
                need[_id(l["product_id"])] += left
        if need:
            out.append(((s["ship_date"], s["id"]), s["name"], dict(need)))
    return sorted(out)


def gap_rows(need, onhand, incoming, wh_free):
    """纯计算。need: 总需求 {pid: qty}；→ 每个有缺口的产品 dict(pid, need, onhand, incoming, gap, move, short)。

    缺口 = 需求 − 客户仓库在手 − 在途调入；调拨量 = min(缺口, WH 可用)；剩下的要先补收货。
    """
    out = []
    for pid in need:
        gap = need[pid] - onhand.get(pid, 0) - incoming.get(pid, 0)
        if gap <= EPS:
            continue
        mv = min(gap, max(wh_free.get(pid, 0), 0))
        out.append(dict(pid=pid, need=need[pid], onhand=onhand.get(pid, 0), incoming=incoming.get(pid, 0),
                        gap=gap, move=mv, short=gap - mv))
    return out


def source_wh(od):
    w = od.execute("stock.warehouse", "search_read", [[["code", "=", SOURCE_WH_CODE]]],
                   {"fields": ["lot_stock_id", "int_type_id"]})
    if len(w) != 1:
        raise StopError(f"Odoo 里按代码 {SOURCE_WH_CODE} 找到 {len(w)} 个仓库")
    return _id(w[0]["lot_stock_id"]), _id(w[0]["int_type_id"])


def incoming_to(od, loc_id):
    """未完成（非 done / cancel）的、目的地在客户仓库里的移动（含刚导入的草稿调拨，防重复调拨）。

    → ({pid: 未完成量}, {pid: {调拨单号}}, {pid: 其中还没分到货的量})。没验证的移动货还没动，填了完成数也按整单量算。
    """
    mv = od.search_read_all("stock.move", [["location_dest_id", "child_of", loc_id],
                                           ["state", "not in", ["done", "cancel"]]],
                            ["product_id", "product_uom_qty", "reserved_availability", "picking_id", "picking_code"])
    inc, picks, waiting = defaultdict(float), defaultdict(set), defaultdict(float)
    for m in mv:
        pid = _id(m["product_id"])
        inc[pid] += m["product_uom_qty"]
        # 供应商直接收进客户仓库的收货单总是「已预留」，但货同样还没到
        left = m["product_uom_qty"] - (0 if m["picking_code"] == "incoming" else m["reserved_availability"])
        if left > EPS:
            waiting[pid] += left
        if m["picking_id"]:
            picks[pid].add(m["picking_id"][1])
    return dict(inc), picks, dict(waiting)


def wh_demand(od, wh_loc, pids, own_loc=None):
    """要从 WH 拿货的未完成移动 → [dict(pid, qty, reserved, kind, own, picking, origin)]。

    kind = out（发往客户 / 在途，不含草稿）/ transfer（调往别的内部仓库，**含草稿**：本工具出的调拨导入后就是草稿）；
    own = 调往 own_loc（这个客户自己的仓库）。
    """
    mv = od.search_read_all("stock.move", [["product_id", "in", sorted(pids)], ["state", "not in", ["done", "cancel"]],
                                           ["location_id", "child_of", wh_loc],
                                           ["location_dest_id.usage", "in", ["customer", "transit", "internal"]]],
                            ["product_id", "product_uom_qty", "reserved_availability", "state", "picking_id", "origin",
                             "location_dest_id"], order="id")
    dests = sorted({_id(m["location_dest_id"]) for m in mv})
    internal = {l["id"] for l in od.execute("stock.location", "read", [dests, ["usage"]]) if l["usage"] == "internal"} \
        if dests else set()
    inside = set(od.execute("stock.location", "search", [[["id", "child_of", wh_loc]]])) if internal else set()
    own = set(od.execute("stock.location", "search", [[["id", "child_of", own_loc]]])) if internal and own_loc else set()
    out = []
    for m in mv:
        dest = _id(m["location_dest_id"])
        if dest in inside or (dest not in internal and m["state"] == "draft"):
            continue
        out.append(dict(pid=_id(m["product_id"]), qty=m["product_uom_qty"], reserved=m["reserved_availability"],
                        kind="transfer" if dest in internal else "out", own=dest in own,
                        picking=(m["picking_id"] or [0, "-"])[1], origin=m["origin"] or ""))
    return out


def unreserved(demand, kind):
    """纯计算。wh_demand 里某一类还没预留到的量 → {pid: qty}。"""
    out = defaultdict(float)
    for m in demand:
        if m["kind"] == kind:
            out[m["pid"]] += max(m["qty"] - m["reserved"], 0)
    return dict(out)


def open_receipts(od, pids):
    """这些产品未完成的收货单 → {pid: ["WH/IN/… (P…)"]}（提示先补收货）。"""
    if not pids:
        return {}
    mv = od.search_read_all("stock.move", [["product_id", "in", sorted(pids)], ["picking_code", "=", "incoming"],
                                           ["state", "not in", ["done", "cancel"]]],
                            ["product_id", "picking_id", "origin", "product_uom_qty"])
    out = defaultdict(list)
    for m in mv:
        out[_id(m["product_id"])].append(f"{(m['picking_id'] or [0, '-'])[1]}（{m['origin'] or '-'}，{fmt_q(m['product_uom_qty'])}）")
    return dict(out)


def waiting_note(q):
    return f"；其中 {fmt_q(q)} 件还没分到货（没入库或没检查可用量），先验证收货单再验证调拨，不算已到货" if q > EPS else ""


def gap_plan(od, mso, batches, daily, extra=None):
    """→ (缺口行, 调拨行, 提示)。extra = 今天还没导入的件数 {pid: qty}。"""
    need = defaultdict(float)
    for _, _, d in undelivered(daily):
        for pid, q in d.items():
            need[pid] += q
    for pid, q in (extra or {}).items():
        need[pid] += q
    onhand, _ = stock_available(od, mso["stock_loc"])
    incoming, inc_picks, waiting = incoming_to(od, mso["stock_loc"])
    wh_loc, int_type = source_wh(od)
    _, wh_free = stock_available(od, wh_loc)
    # 还没预留的调拨（多半是等到货那张）已算进在途，它要用的 WH 现货不能再给一次（[直邮代发] AB）
    promised = unreserved(wh_demand(od, wh_loc, set(need)), "transfer") if need else {}
    wh_free = {p: q - promised.get(p, 0) for p, q in wh_free.items()}
    rows = gap_rows(dict(need), onhand, incoming, wh_free)
    info = {b["product_id"]: b for b in batches}
    rec = open_receipts(od, {r["pid"] for r in rows})
    warns, moves = [], []
    for r in rows:
        b = info.get(r["pid"], {})
        r["pzn"], r["code"], r["name"] = b.get("pzn", ""), b.get("code", ""), b.get("name", "").strip()
        r["receipts"] = rec.get(r["pid"], [])
        if r["move"] > EPS:
            moves.append(r)
        if r["short"] > EPS:
            warns.append(f"先补收货：{r['pzn']} {r['code']} 还差 {fmt_q(r['short'])} 件，WH 可用也不够"
                         + (f"；未完成收货单 {', '.join(r['receipts'])}" if r["receipts"] else "；没有未完成的收货单（PO 建了吗？）"))
        elif r["move"] > EPS and r["receipts"]:
            warns.append(f"{r['pzn']} {r['code']}：调拨 {fmt_q(r['move'])} 件会从 WH 现有账面库存出；该产品还有未完成收货单 "
                         f"{', '.join(r['receipts'])}——若实际寄出的是这批到货，先收货再验证调拨（批次 / 效期才对）")
    for pid, ps in inc_picks.items():
        if pid in need:
            warns.append(f"{info.get(pid, {}).get('code', pid)}：已有未完成的调入 {', '.join(sorted(ps))}，已算进在途，别重复导入"
                         + waiting_note(waiting.get(pid, 0)))
    return rows, moves, warns, (wh_loc, int_type)


def write_transfer(path, moves, src, dest_loc, int_type, origin, rows, chk_heads=None, chk_row=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "stock.picking"
    ws.append(PICK_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for k, m in enumerate(moves):
        head = [int_type, src, dest_loc, False, origin] if k == 0 else [None] * 5
        ws.append(head + [m["pid"], m["name"], fmt_q(m["move"]), m["uom"], src, dest_loc])
    for i, w in enumerate((12, 10, 12, 12, 34, 14, 44, 10, 10, 10, 10)):
        ws.column_dimensions[chr(65 + i)].width = w
    chk = wb.create_sheet("缺口")
    heads = chk_heads or ["PZN", "品名", "未出库需求", "客户仓库在手", "在途调入", "缺口", "本表调拨", "先补收货", "未完成收货单"]
    chk.append(heads)
    for c in chk[1]:
        c.font = Font(bold=True)
    for r in rows:
        chk.append(chk_row(r) if chk_row else
                   [r["pzn"], r["name"], fmt_q(r["need"]), fmt_q(r["onhand"]), fmt_q(r["incoming"]), fmt_q(r["gap"]),
                    fmt_q(r["move"]), fmt_q(r["short"]) or None, "; ".join(r["receipts"])])
        if r["short"] > EPS or r.get("receipts"):
            for c in chk[chk.max_row]:
                c.fill = WARN_FILL
    for i, w in enumerate((11, 44, 11, 12, 10, 8, 10, 10, 50)):
        chk.column_dimensions[chr(65 + i)].width = w
    wb.save(path)


def gap_output(od, mso, batches, daily, extra, out, label, origin):
    """算缺口；有可调的就出调拨导入表。→ (文件列表, 消息行)。"""
    rows, moves, warns, (wh_loc, int_type) = gap_plan(od, mso, batches, daily, extra)
    files, msg = [], []
    if moves:
        uoms = {b["product_id"]: b["uom"] for b in batches}
        for m in moves:
            m["uom"] = uoms.get(m["pid"])
        dest = unique_path(os.path.join(outdir_for(out), f"直邮调拨_{label}.xlsx"))
        write_transfer(dest, moves, wh_loc, mso["stock_loc"], int_type, origin, rows)
        files.append(dest)
        msg.append(f"调拨导入表 {len(moves)} 行 / {fmt_q(sum(m['move'] for m in moves))} 件（WH/Stock → "
                   f"{mso['stock_loc_name']}，在 Internal Transfers 导入 → 检查可用量 → 验证）")
    elif rows:
        msg.append("有缺口但 WH 也没有可调的货，没出调拨表")
    else:
        msg.append(f"{mso['stock_loc_name']} 在手 + 在途已够所有未出库的每日 SO，不用再开调拨")
    return files, msg + [f"⚠ {w}" for w in warns]


# --------------------------------------------------------------------------
# report：给客户的库存表（ISSUES [直邮代发] G）
# --------------------------------------------------------------------------
def customer_rows(batches, shipped, cn):
    """纯计算。剩余 = 主单下单 − 已寄出（按产品）；只返回剩余 > 0 的，按 PZN 排。→ (行, 寄超了的产品)。"""
    ordered, info = OrderedDict(), {}
    for b in batches:
        ordered[b["product_id"]] = ordered.get(b["product_id"], 0) + b["qty"]
        info.setdefault(b["product_id"], b)
    rows, over = [], []
    for pid, q in ordered.items():
        left = q - shipped.get(pid, 0)
        b = info[pid]
        if left < -EPS:
            over.append(f"{b['pzn']} {b['code']}：寄出 {fmt_q(shipped[pid])} > 下单 {fmt_q(q)}")
        if left > EPS:
            pub = re.sub(r"^\s*\[[^\]]*\]\s*", "", b["name"]).strip()      # 去掉内部编码前缀「[xxx_PZN] 」
            rows.append([b["pzn"], cn.get(b["pzn"], ""), pub, fmt_q(q), fmt_q(shipped.get(pid, 0)), fmt_q(left)])
    return sorted(rows, key=lambda r: r[0]), over


def write_customer_report(master, batches, daily, extra, as_of, out, cn):
    shipped = consumed_by_product(daily)
    for pid, q in (extra or {}).items():
        shipped[pid] = shipped.get(pid, 0) + q
    rows, over = customer_rows(batches, shipped, cn)
    wb = Workbook()
    ws = wb.active
    ws.title = "库存"
    ws.append([f"库存（截至 {as_of} 发货后）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["PZN", "中文品名", "品名", "累计下单", "累计寄出", "剩余库存"])
    for c in ws[2]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
    ws.append(["合计", None, f"{len(rows)} 个产品", sum(r[3] for r in rows), sum(r[4] for r in rows),
               sum(r[5] for r in rows)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEF", (11, 40, 46, 10, 10, 10)):
        ws.column_dimensions[col].width = w
    dest = unique_path(os.path.join(outdir_for(out), f"库存表_{as_of.replace('-', '')}.xlsx"))
    wb.save(dest)
    msg = [f"客户库存表：{len(rows)} 个产品有剩余，共 {fmt_q(sum(r[5] for r in rows))} 件（截至 {as_of}；只按下单 − 寄出，"
           "不含任何内部库存状态）"]
    miss = [r[0] for r in rows if not r[1]]
    if miss:
        msg.append(f"  {len(miss)} 个产品还没有中文名（没寄出过，发货表里没出现过）：{', '.join(miss)}")
    msg += [f"⚠ （内部，别外发）{o}" for o in over]
    return dest, msg


def arrived_rows(rows, short_by_pid, pids):
    """纯计算（ISSUES [直邮代发] N）：customer_rows 的行 → 只算已到货。
    已到货 = max(剩余 − 缺口, 0)；缺口 = 应有 − 客户仓库在手 − WH 可调（stock_plan 的 arrived=True：在途调入不算，
    等到货的调拨草稿不是货，[直邮代发] AB；已收进 WH、还没调过去的算在 WH 可调里），已订 / 未收货 PO 不算。pids 与 rows 一一对应。→ [PZN, 中文品名, 品名, 已到货]（> 0 的）。"""
    out = []
    for r, pid in zip(rows, pids):
        a = r[5] - short_by_pid.get(pid, 0)
        if a > EPS:
            out.append([r[0], r[1], r[2], fmt_q(a)])
    return out


def write_arrived_report(master, batches, daily, short_by_pid, as_of, out, cn):
    shipped = consumed_by_product(daily)
    rows, over = customer_rows(batches, shipped, cn)
    by_pzn = {}
    for b in batches:
        by_pzn.setdefault(b["pzn"], b["product_id"])
    full = arrived_rows(rows, short_by_pid, [by_pzn[r[0]] for r in rows])
    wb = Workbook()
    ws = wb.active
    ws.title = "库存"
    ws.append([f"库存（截至 {as_of}，仅含已到货）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["PZN", "中文品名", "品名", "已到货库存"])
    for c in ws[2]:
        c.font = Font(bold=True)
    for r in full:
        ws.append(r)
    ws.append(["合计", None, f"{len(full)} 个产品", sum(r[3] for r in full)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for col, w in zip("ABCD", (11, 40, 46, 12)):
        ws.column_dimensions[col].width = w
    dest = unique_path(os.path.join(outdir_for(out), f"库存表_已到货_{as_of.replace('-', '')}.xlsx"))
    wb.save(dest)
    arr = {x[0]: x[3] for x in full}
    held = [r for r in rows if arr.get(r[0], 0) < r[5] - EPS]
    msg = [f"客户库存表（仅已到货）：{len(full)} 个产品，共 {fmt_q(sum(r[3] for r in full))} 件（截至 {as_of}；"
           f"下单 − 寄出 共 {fmt_q(sum(r[5] for r in rows))} 件，没到货的不算）"]
    if held:
        msg.append(f"  （内部，别外发）{len(held)} 个产品有没到货的部分：" +
                   "、".join(f"{r[0]} {fmt_q(arr.get(r[0], 0))}/{fmt_q(r[5])}" for r in held))
    miss = [r[0] for r in full if not r[1]]
    if miss:
        msg.append(f"  {len(miss)} 个产品还没有中文名（没寄出过，发货表里没出现过）：{', '.join(miss)}")
    msg += [f"⚠ （内部，别外发）{o}" for o in over]
    return dest, msg


def cmd_report(master, sheets, out, arrived=False):
    od = connect()
    mso, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    cn = update_names(master, sheets or [])
    if arrived:
        rows = stock_plan(od, mso, batches, daily, arrived=True)[0]
        short = {r["pid"]: r["short"] for r in rows}
        dest, msg = write_arrived_report(master, batches, daily, short, date.today().isoformat(), out, cn)
        return [dest], msg
    as_of = max((s["ship_date"] for s in daily), default=date.today().isoformat())
    dest, msg = write_customer_report(master, batches, daily, None, as_of, out, cn)
    return [dest], msg


# --------------------------------------------------------------------------
# stock：主单新单备货（ISSUES [直邮代发] E）
# --------------------------------------------------------------------------
def wh_usable(od, wh_loc, pids, own_loc=None):
    """WH 可用（保守）= WH 库存库位在手 − 从 WH 发往客户 / 在途 / 别的内部仓库的未完成移动（含未预留的）。

    own_loc：给了就不扣调往这个客户仓库的调拨——调用方没把在途算成已有时用（货还在 WH、就是给他的）。
    """
    onhand, _ = stock_available(od, wh_loc)
    out = defaultdict(float)
    for m in wh_demand(od, wh_loc, pids, own_loc):
        if not m["own"]:
            out[m["pid"]] += m["qty"]
    return {p: max(onhand.get(p, 0) - out.get(p, 0), 0) for p in pids}, onhand, dict(out)


def _po_code(name):
    m = PO_CODE_RE.match(name or "")
    return m.group(1) if m else (name or "")


def cheapest(lines, cut):
    """纯计算。lines: [dict(vendor, price, qty, date, po)]（已排除 0 价 / 噪声供应商）。

    → (最低价那笔, 口径「近一月」/「历史」, 近一月其他供应商 [vendor 最低价 日期])。
    近一月内取净单价最低（同价取最近）；近一月一笔都没有 → 历史最近一次。
    """
    if not lines:
        return None, "", []
    win = [l for l in lines if l["date"] >= cut]
    if win:
        low = min(l["price"] for l in win)
        best = max((l for l in win if l["price"] == low), key=lambda l: l["date"])   # 同价取最近
        per = {}
        for l in sorted(win, key=lambda l: (l["price"], l["date"])):
            per.setdefault(l["vendor"], l)
        others = [f"{v} {l['price']:.2f}（{l['date']}）" for v, l in per.items() if v != best["vendor"]]
        return best, "近一月", others
    return max(lines, key=lambda l: l["date"]), "历史", []


def po_history(od, pids):
    """→ ({pid: [采购行]}, {pid: [未到货 dict(po, left, date, vendor)]})。只读 purchase.order.line。"""
    from common.vendor import is_noise_vendor
    rows = od.search_read_all("purchase.order.line", [["product_id", "in", sorted(pids)],
                                                      ["state", "in", ["purchase", "done"]]],
                              ["product_id", "partner_id", "product_qty", "qty_received", "price_unit",
                               "date_order", "order_id"])
    hist, open_ = defaultdict(list), defaultdict(list)
    for r in rows:
        vendor = r["partner_id"][1] if r["partner_id"] else ""
        if is_noise_vendor(vendor):
            continue
        pid, po = _id(r["product_id"]), _po_code(r["order_id"][1] if r["order_id"] else "")
        left = r["product_qty"] - r["qty_received"]
        if left > EPS:
            open_[pid].append(dict(po=po, left=left, date=r["date_order"][:10], vendor=vendor))
        if (r["price_unit"] or 0) > 0:
            hist[pid].append(dict(vendor=vendor, price=r["price_unit"], qty=r["product_qty"],
                                  date=r["date_order"][:10], po=po))
    return dict(hist), dict(open_)


def tag_date(tag, today):
    """'MM-DD' → 不晚于 today 的那个日期（主单注释行不写年份）；None → None。"""
    if not tag:
        return None
    m, d = (int(x) for x in tag.split("-"))
    try:
        x = date(today.year, m, d)
        return x if x <= today else date(today.year - 1, m, d)
    except ValueError:
        return None


def stock_rows(rem_by_pid, undeliv, onhand, incoming, wh_free):
    """纯计算（ISSUES [直邮代发] L）：按产品看全部待补。

    客户仓库应有 = 主单未发（下单 − 取消 − 每日 SO 已开）+ 未出库每日 SO（已开 SO 但货还在客户仓库）；
    待补 = 应有 − 在手 − 在途调入；本次调拨 = min(待补, WH 可用)；缺口 = 待补 − 本次调拨。
    → (待补 > 0 的行 dict(pid, rem, undeliv, onhand, incoming, gap, wh, move, short), 客户仓库多出 {pid: qty})。
    """
    rows, surplus = [], {}
    for pid in sorted(set(rem_by_pid) | set(undeliv) | set(onhand) | set(incoming)):
        owe = rem_by_pid.get(pid, 0) + undeliv.get(pid, 0)
        have = onhand.get(pid, 0) + incoming.get(pid, 0)
        gap = owe - have
        if gap < -EPS:
            surplus[pid] = -gap
        if gap <= EPS:
            continue
        wh = max(wh_free.get(pid, 0), 0)
        mv = min(gap, wh)
        rows.append(dict(pid=pid, rem=rem_by_pid.get(pid, 0), undeliv=undeliv.get(pid, 0), onhand=onhand.get(pid, 0),
                         incoming=incoming.get(pid, 0), gap=gap, wh=wh, move=mv, short=gap - mv))
    return rows, surplus


def gap_tags(batches, rem, pid, gap):
    """纯计算：待补量从最近一批往前摊到各批的未发量上 → 涉及的批标签（早 → 晚；None = 第一个注释行之前的早期行）。"""
    tags, left = [], gap
    for b in reversed([b for b in batches if b["product_id"] == pid]):
        if left <= EPS:
            break
        t = min(left, rem.get(b["line_id"], 0))
        if t > EPS:
            tags.append(b.get("tag"))
            left -= t
    out = []
    for t in reversed(tags):
        if t not in out:
            out.append(t)
    return out


REG_USER = ["已订数量（填）", "供应商（填）", "下单日期（填）", "备注（填）"]
#: 补货清单主表（ISSUES [直邮代发] M）：只留做采购决定要看的；计算过程与采购参考在「明细」页
REG_HEADS = ["PZN", "品名", "批次", "已等天数", "缺口"] + REG_USER + ["还须下单", "参考价"]
DETAIL_HEADS = ["PZN", "品名", "主单未发", "未出库每日 SO", "客户仓库在手", "在途调入", "待补", "WH 可用", "本次调拨", "缺口",
                "最低价供应商", "净单价", "当时数量", "采购日期", "PO", "口径", "近一月其他供应商", "近 7 天未到货 PO（不扣）"]
OPEN_PO_DAYS = 7           # 未到货 PO 只列近 7 天下的（用户 2026-12-14 定，更早的多是陈账）
USER_FILL = PatternFill("solid", fgColor="DDEBF7")


def register_path(master, out):
    """固定一张（不带日期）：用户在上面记 ERP 外的已订，下次重跑要读回来。"""
    return os.path.join(out or os.path.join(ROOT, "output", "direct_ship"), f"直邮补货清单_{master}.xlsx")


def read_register(path):
    """读回用户在补货清单里填的列 → {pzn: {列名: 值}}；没有文件 → {}。已订数量必须是数字。"""
    if not os.path.exists(path):
        return {}
    try:
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        raise StopError(f"补货清单 {path} 打不开：{e}")
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
    if not rows:
        return {}
    head = [str(h).strip() if h is not None else "" for h in rows[0]]
    if "PZN" not in head:
        raise StopError(f"补货清单 {path} 第一行找不到 PZN 列，别改表头")
    ip = head.index("PZN")
    cols = {c: head.index(c) for c in REG_USER if c in head}
    out, bad = {}, []
    for k, r in enumerate(rows[1:], start=2):
        if ip >= len(r) or r[ip] in (None, ""):
            continue
        vals = {c: (r[i] if i < len(r) else None) for c, i in cols.items()}
        q = vals.get(REG_USER[0])
        if q in (None, ""):
            vals[REG_USER[0]] = None
        else:
            try:
                vals[REG_USER[0]] = float(q)
            except (TypeError, ValueError):
                bad.append(f"第 {k} 行 已订数量「{q}」不是数字")
                continue
        if any(v not in (None, "") for v in vals.values()):
            out[pzn8(r[ip])] = vals
    if bad:
        raise StopError(f"补货清单 {path} 有看不懂的已订数量：\n  " + "\n  ".join(bad))
    return out


def public_name(name):
    """去掉内部编码前缀「[xxx_PZN] 」，只留第一行。"""
    return re.sub(r"^\s*\[[^\]]*\]\s*", "", (name or "").strip().split("\n")[0]).strip()


def ref_price(best, basis, today):
    """纯计算：参考价一格——「<供应商简称> <净价>（MM-DD）」；历史价带年份并标「旧」；无记录 →「无采购记录」。"""
    if not best:
        return "无采购记录"
    from common.vendor import short_vendor
    d = best["date"]
    when = d[5:] if d[:4] == str(today.year) and basis == "近一月" else d
    return f"{short_vendor(best['vendor'], alias=False)} {best['price']:.2f}（{when}" + ("，旧）" if basis != "近一月" else "）")


def buy_rows_with_orders(buy, reg):
    """纯计算：把用户填的已订并进缺口行 → 每行加 user（四个填写列的值）、ordered、need_order、tip。"""
    for r in buy:
        u = reg.get(r["pzn"], {})
        r["user"] = [u.get(c) for c in REG_USER]
        ordered = u.get(REG_USER[0]) or 0
        r["ordered"] = ordered
        r["need_order"] = max(r["short"] - ordered, 0)
        tips = []
        if ordered and r["move"] > EPS:
            tips.append(f"本次从 WH 调 {fmt_q(r['move'])} 件——若是已订的到货，把已订数量改小")
        if ordered - r["short"] > EPS:
            tips.append(f"已订比缺口多 {fmt_q(ordered - r['short'])}")
        r["tip"] = "；".join(tips)
    return sorted(p for p in reg if p not in {r["pzn"] for r in buy} and reg[p].get(REG_USER[0]))


def stock_plan(od, mso, batches, daily, arrived=False):
    """stock 与 report --arrived 共用：按产品算待补 / 本次调拨 / 缺口。
    arrived=True：在途调入一律不算已有（等到货的调拨不是货），改看货实际在不在 WH（[直邮代发] AB）。
    → (rows, surplus, rem, over, inc_picks, wh_loc, int_type)；rows / surplus 见 stock_rows。"""
    rem, over = fifo_remaining(batches, consumed_by_product(daily))
    rem_by_pid = defaultdict(float)
    for b in batches:
        rem_by_pid[b["product_id"]] += rem[b["line_id"]]
    undeliv = defaultdict(float)
    for _, _, d in undelivered(daily):
        for pid, q in d.items():
            undeliv[pid] += q
    master_pids = set(rem_by_pid)
    onhand, _ = stock_available(od, mso["stock_loc"])
    incoming, inc_picks, _ = incoming_to(od, mso["stock_loc"])
    if arrived:
        incoming = {}
    onhand = {p: q for p, q in onhand.items() if p in master_pids}
    incoming = {p: q for p, q in incoming.items() if p in master_pids}
    wh_loc, int_type = source_wh(od)
    usable, _, _ = wh_usable(od, wh_loc, master_pids, mso["stock_loc"] if arrived else None)
    rows, surplus = stock_rows(dict(rem_by_pid), dict(undeliv), onhand, incoming, usable)
    return rows, surplus, rem, over, inc_picks, wh_loc, int_type


def cmd_stock(master, out):
    """看全部待补（ISSUES [直邮代发] L）：WH 够的出调拨表；余下进固定的补货清单，保留用户填的「已订」列。"""
    today = date.today()
    od = connect()
    mso, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    rows, surplus, rem, over, inc_picks, wh_loc, int_type = stock_plan(od, mso, batches, daily)
    info = {}
    for b in batches:
        info.setdefault(b["product_id"], b)
    for r in rows:
        b = info[r["pid"]]
        r.update(pzn=b["pzn"], code=b["code"], name=b["name"].strip().split("\n")[0], uom=b["uom"])
        tags = gap_tags(batches, rem, r["pid"], r["gap"])
        r["tags"] = ", ".join(t or "早期" for t in tags)
        dates = [x for x in (tag_date(t, today) for t in tags) if x]
        r["days"] = (today - min(dates)).days if dates else None
    rows.sort(key=lambda r: (-(r["days"] if r["days"] is not None else 10 ** 6), r["pzn"]))
    buy = [r for r in rows if r["short"] > EPS]
    moves = [r for r in rows if r["move"] > EPS]
    reg_path = register_path(master, out)
    gone = buy_rows_with_orders(buy, read_register(reg_path))
    msg = [f"主单 {master}：{len(rows)} 个产品待补，{len(moves)} 个可从 WH 调拨，{len(buy)} 个 WH 不够"]
    files = []
    # 补货清单先写：正被 Excel 打开就停，免得调拨表出了、清单没更新
    hist, open_po = po_history(od, {r["pid"] for r in buy}) if buy else ({}, {})
    cut = (today - timedelta(days=PO_WINDOW_DAYS)).isoformat()
    po_cut = (today - timedelta(days=OPEN_PO_DAYS)).isoformat()
    buy.sort(key=lambda r: (r["need_order"] <= EPS, -(r["days"] if r["days"] is not None else 10 ** 6), r["pzn"]))
    tipped = any(r["tip"] for r in buy)
    heads = REG_HEADS + (["提示"] if tipped else [])
    wb = Workbook()
    ws = wb.active
    ws.title = "补货"
    ws.append(heads)
    dt = wb.create_sheet("明细")
    dt.append(DETAIL_HEADS)
    for sh in (ws, dt):
        for c in sh[1]:
            c.font = Font(bold=True)
    u0 = REG_HEADS.index(REG_USER[0])
    for c in ws[1][u0:u0 + len(REG_USER)]:
        c.fill = USER_FILL
    todo = []
    for r in buy:
        best, basis, others = cheapest(hist.get(r["pid"], []), cut)
        ref = ref_price(best, basis, today)
        nm = public_name(r["name"])
        ws.append([r["pzn"], nm, r["tags"], r["days"], fmt_q(r["short"])] + r["user"] +
                  [fmt_q(r["need_order"]), ref] + ([r["tip"] or None] if tipped else []))
        row = ws[ws.max_row]
        if r["need_order"] > EPS:
            for c in row:
                c.fill = WARN_FILL
        for c in row[u0:u0 + len(REG_USER)]:
            c.fill = USER_FILL
        recent = [o for o in open_po.get(r["pid"], []) if o["date"] >= po_cut]
        dt.append([r["pzn"], nm, fmt_q(r["rem"]), fmt_q(r["undeliv"]) or None, fmt_q(r["onhand"]),
                   fmt_q(r["incoming"]) or None, fmt_q(r["gap"]), fmt_q(r["wh"]), fmt_q(r["move"]) or None,
                   fmt_q(r["short"]), best["vendor"] if best else "无采购记录", best["price"] if best else None,
                   fmt_q(best["qty"]) if best else None, best["date"] if best else None, best["po"] if best else None,
                   basis or None, "; ".join(others) or None,
                   "; ".join(f"{o['po']} 余 {fmt_q(o['left'])}（{o['date']}，{o['vendor']}）" for o in recent) or None])
        if r["need_order"] > EPS:
            todo.append(f"  {r['code']} {fmt_q(r['need_order'])} 件（{ref}）"
                        + (f"，近 7 天有未到货 PO {len(recent)} 笔" if recent else ""))
        if r["tip"]:
            msg.append(f"⚠ {r['code']}：{r['tip']}")
    for sh, widths in ((ws, (11, 42, 12, 8, 7, 12, 16, 12, 24, 9, 26, 50)),
                       (dt, (11, 42, 9, 9, 10, 9, 7, 8, 9, 7, 30, 9, 9, 11, 9, 7, 40, 50))):
        for i, w in enumerate(widths[:sh.max_column]):
            sh.column_dimensions[sh.cell(1, i + 1).column_letter].width = w
        sh.freeze_panes = "C2"
    if todo:
        msg.append(f"⚠ 还须下单 {len(todo)} 个（补货清单黄色行）：")
        msg += todo
    waiting = sum(1 for r in buy if r["need_order"] <= EPS)
    if waiting:
        msg.append(f"· 已订等到货 {waiting} 个")
    os.makedirs(os.path.dirname(reg_path), exist_ok=True)
    try:
        wb.save(reg_path)
    except PermissionError:
        raise StopError(f"补货清单 {reg_path} 正被 Excel 打开，存不进去——关掉再跑（已填的已订列都在文件里，不会丢）")
    files.append(reg_path)
    if gone:
        msg.append("✓ 这些已订产品的缺口已补齐，从补货清单里移走了：" + "、".join(gone))
    if moves:
        dest = unique_path(os.path.join(outdir_for(out), f"直邮备货调拨_{master}_{today.strftime('%Y%m%d')}.xlsx"))
        write_transfer(dest, moves, wh_loc, mso["stock_loc"], int_type,
                       f"{master} 备货 调入 {mso['stock_loc_name'].split('/')[0]}", rows,
                       ["PZN", "品名", "下单批次", "主单未发", "未出库每日 SO", "客户仓库在手", "在途调入", "待补",
                        "WH 可用", "本表调拨", "缺口"],
                       lambda r: [r["pzn"], r["name"], r["tags"], fmt_q(r["rem"]), fmt_q(r["undeliv"]),
                                  fmt_q(r["onhand"]), fmt_q(r["incoming"]), fmt_q(r["gap"]), fmt_q(r["wh"]),
                                  fmt_q(r["move"]), fmt_q(r["short"]) or None])
        files.insert(0, dest)
        msg.insert(1, f"调拨导入表 {len(moves)} 行 / {fmt_q(sum(r['move'] for r in moves))} 件"
                      "（Internal Transfers 导入 → 检查可用量 → 验证）："
                      + "、".join(f"{r['code']} {fmt_q(r['move'])}" for r in moves))
    if not rows:
        msg.append(f"✓ {mso['stock_loc_name']} 在手 + 在途已够主单全部未发量，不用调拨也不用补货")
    for pid, q in sorted(surplus.items(), key=lambda x: info[x[0]]["pzn"]):
        msg.append(f"ℹ 客户仓库比应有多 {fmt_q(q)}：{info[pid]['pzn']} {info[pid]['code']}（多调了？可退回 WH）")
    for pid, q in over.items():
        msg.append(f"⚠ {info[pid]['pzn']} {info[pid]['code']}：每日 SO 已发超过主单（下单 − 取消）{fmt_q(q)} 件")
    for pid, ps in inc_picks.items():
        if pid in {r["pid"] for r in rows}:
            msg.append(f"⚠ {info[pid]['code']}：已有未完成的调入 {', '.join(sorted(ps))}，已算进在途，别重复导入")
    return files, msg


# --------------------------------------------------------------------------
# presort：收到客户当日订单就开调拨，仓库收货时直接分货（ISSUES [直邮代发] AB）
# --------------------------------------------------------------------------
RECEIPT_DAYS = 7           # 等到货只认近 7 天建的未完成收货单（更早的是陈账；用户 2026-12-22 定）
SRC_STOCK, SRC_RECEIPT, SRC_NONE = "现货", "等到货", "没有货源"
NONE_FILL = PatternFill("solid", fgColor="D9D9D9")


def map_products(qty, pid_of, subst, master_pids):
    """纯计算。{商品码: 件数} → ({pid: 件数}, {pid: [表上的商品码]}, {找不到产品的商品码: 件数})。

    按替代关系换算：候选里靠前的优先，主单上有的优先于主单上没有的。
    """
    out, codes, unknown = OrderedDict(), defaultdict(list), OrderedDict()
    for code, q in qty.items():
        pids = [pid_of[c] for c in candidates(code, subst) if c in pid_of]
        pid = next((p for p in pids if p in master_pids), pids[0] if pids else None)
        if pid is None:
            unknown[code] = q
            continue
        out[pid] = out.get(pid, 0) + q
        codes[pid].append(code)
    return out, dict(codes), unknown


def wh_split(pids, avail, demand):
    """纯计算。avail = WH 在手 − 预留；demand 见 wh_demand。

    → (可调现货 {pid: qty}, 到货里已答应出去的 {pid: qty})。现货 = 在手 − 预留 − 别的单和已开调拨还没预留到的量；
    已开的调拨现货不够用的部分，等的就是到货，不能再答应一次。
    """
    outs, trans = unreserved(demand, "out"), unreserved(demand, "transfer")
    free, pledged = {}, {}
    for p in pids:
        spare = max(avail.get(p, 0) - outs.get(p, 0), 0)
        free[p] = max(spare - trans.get(p, 0), 0)
        pledged[p] = max(trans.get(p, 0) - spare, 0)
    return free, pledged


def split_receipts(receipts, cut):
    """纯计算。receipts: [dict(pid, qty, picking, origin, day)]；day ≥ cut 才算。→ (近期 {pid: [行]}, 陈账 {pid: [行]})。"""
    recent, old = defaultdict(list), defaultdict(list)
    for r in receipts:
        (recent if r["day"] >= cut else old)[r["pid"]].append(r)
    return dict(recent), dict(old)


def presort_rows(need, shipped, undeliv, onhand, incoming, free, arriving, pledged):
    """纯计算。当日订单按货源拆 → [dict(pid, need, have, move, owed, stock, receipt, none)]。

    客户仓库剩 = 在手 + 在途调入 − 未出库每日 SO − shipped；要移 = need − max(剩, 0)。
    剩是负的 = 已寄出、账上还没补的量（owed）：先占 WH 现货，现货不够再占到货，都不分给当日订单。
    """
    rows = []
    for pid, q in need.items():
        left = onhand.get(pid, 0) + incoming.get(pid, 0) - undeliv.get(pid, 0) - shipped.get(pid, 0)
        owed = max(-left, 0)
        move = max(q - max(left, 0), 0)
        wh = max(free.get(pid, 0), 0)
        stock = min(move, max(wh - owed, 0))
        arr = max(arriving.get(pid, 0) - pledged.get(pid, 0) - max(owed - wh, 0), 0)
        rec = min(move - stock, arr)
        rows.append(dict(pid=pid, need=q, have=q - move, move=move, owed=owed, stock=stock, receipt=rec,
                         none=move - stock - rec))
    return rows


def blocker_text(ms, limit=4):
    """占着 / 等着 WH 货的单 → 「WH/OUT/…（来源 S…，要 100，已预留 23）」，预留多的在前。"""
    ms = sorted(ms, key=lambda m: (-m["reserved"], -m["qty"]))
    txt = "、".join(f"{m['picking']}（{'来源 ' + m['origin'] + '，' if m['origin'] else ''}要 {fmt_q(m['qty'])}，"
                   f"已预留 {fmt_q(m['reserved'])}）" for m in ms[:limit])
    return txt + (f" 等 {len(ms)} 张" if len(ms) > limit else "")


def receipt_text(rs):
    return "; ".join(f"{r['picking']}（{r['origin'] or '-'}，{fmt_q(r['qty'])}）" for r in rs)


def presort_hints(r, onhand, blockers, recent, old, master_left):
    """纯计算。一个产品的提示。master_left = 主单余量（扣掉 shipped 后；None = 主单没有）。"""
    tips = []
    if r["receipt"] + r["none"] > EPS and onhand > EPS and blockers:
        tips.append(f"主仓在手 {fmt_q(onhand)} 件，但被别的单占着或等着：{blocker_text(blockers)}——"
                    "要先给直邮用，在那张单上取消预留（Unreserve），再"
                    + ("手工开一张调拨（本命令不抢别的单要的货，重跑也不会放进调拨表）" if r["none"] > EPS
                       else "给等到货那张调拨检查可用量"))
    waiting = [m for m in blockers if m["qty"] - m["reserved"] > EPS]
    if r["receipt"] > EPS and waiting:
        tips.append(f"到货也有别的单在等：{blocker_text(waiting)}——入库后先验证这张调拨，再给那张单分配")
    if r["none"] > EPS:
        tips.append(f"{fmt_q(r['none'])} 件没有货源（没进调拨表）"
                    + (f"；近 {RECEIPT_DAYS} 天的收货单也不够：{receipt_text(recent)}" if recent else ""))
    if r["none"] > EPS and old:
        tips.append(f"更早的收货单当陈账没算：{receipt_text(old)}")
    if r["owed"] > EPS:
        tips.append(f"以前寄出的还差 {fmt_q(r['owed'])} 件没补账，已先留出来，不分给今天")
    if master_left is None:
        tips.append("主单没有这个产品，出 SO 前要先补下单行")
    elif master_left < r["need"] - EPS:
        tips.append(f"主单余量 {fmt_q(max(master_left, 0))} 件，不够今天的 {fmt_q(r['need'])} 件，出 SO 前要先补下单行")
    return tips


def recent_receipts(od, wh_loc, pids):
    """进 WH 的未完成收货行 → [dict(pid, qty, picking, origin, day)]，早的在前。day = 收货单建立日。"""
    mv = od.search_read_all("stock.move", [["product_id", "in", sorted(pids)], ["picking_code", "=", "incoming"],
                                           ["state", "not in", ["done", "cancel"]],
                                           ["location_dest_id", "child_of", wh_loc]],
                            ["product_id", "picking_id", "origin", "product_uom_qty", "create_date"], order="id")
    return [dict(pid=_id(m["product_id"]), qty=m["product_uom_qty"], picking=(m["picking_id"] or [0, "-"])[1],
                 origin=m["origin"], day=m["create_date"][:10]) for m in mv]


def find_products(od, codes):
    """主单上没有的商品码 → {code: dict(id, pzn, code, name, uom)}，按内部编码「…_<码>」认；不是恰好一个就不认。"""
    out = {}
    for code in sorted(codes):
        ps = od.execute("product.product", "search_read", [[["default_code", "=like", f"%\\_{code}"]]],
                        {"fields": ["id", "default_code", "display_name", "uom_id"]})
        if len(ps) == 1:
            p = ps[0]
            out[code] = dict(id=p["id"], pzn=code, code=p["default_code"], name=p["display_name"], uom=_id(p["uom_id"]))
    return out


PRESORT_CHECK = ["PZN", "品名", "表上 PZN", "当日订单", "客户仓库够", "要移", "现货", "等到货", "没有货源", "留给补账",
                 "主仓在手", "主单余量", "提示"]


def presort_check_row(r):
    return [r["pzn"], r["name"], "、".join(r["codes"]), fmt_q(r["need"]), fmt_q(r["have"]), fmt_q(r["move"]),
            fmt_q(r["stock"]) or None, fmt_q(r["receipt"]) or None, fmt_q(r["none"]) or None, fmt_q(r["owed"]) or None,
            fmt_q(r["wh_onhand"]), "没有" if r["master_left"] is None else fmt_q(r["master_left"]), "；".join(r["tips"]) or None]


def write_movelist(path, rows, title):
    """给仓库的移货清单（可打印）：现货在前、等到货在后，没有货源的列在最后（灰色，不用移）。"""
    from openpyxl.styles import Alignment, Border, Side
    line = Border(*[Side(style="thin", color="BFBFBF")] * 4)
    wb = Workbook()
    ws = wb.active
    ws.title = "移货清单"
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append(["PZN", "品名", "件数", "现货 / 等到货", "收货单号", "实移数（填）"])
    for key, src in (("stock", SRC_STOCK), ("receipt", SRC_RECEIPT), ("none", SRC_NONE)):
        for r in rows:
            if r[key] > EPS:
                ws.append([r["pzn"], r["name"], fmt_q(r[key]), src + ("（不用移）" if key == "none" else ""),
                           "\n".join(f"{x['picking']}（{x['origin'] or '-'}，{fmt_q(x['qty'])}）" for x in r["receipts"])
                           if key == "receipt" else None, None])
                for c in ws[ws.max_row]:
                    c.alignment = Alignment(wrap_text=True, vertical="center")
                    if key == "none":
                        c.fill = NONE_FILL
                    elif key == "receipt":
                        c.fill = WARN_FILL
                if key != "none":
                    ws.cell(ws.max_row, 6).fill = USER_FILL
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = line
    for c in ws[2]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEF", (11, 48, 7, 16, 28, 13)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"
    ws.print_title_rows = "2:2"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(path)


def cmd_presort(sheet, master, shipped_sheets, out):
    """客户当日发货表 → 现货 / 等到货两张调拨导入表 + 给仓库的移货清单（ISSUES [直邮代发] AB）。只读 Odoo。"""
    today = date.today()
    orders, parcels, _ = read_shipments(sheet, any_code=True)
    sent_sheets = [(os.path.basename(p), *read_shipments(p, any_code=True)[:2]) for p in shipped_sheets]
    subst = subst_conf()
    od = connect()
    mso, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    info, pid_of = {}, {}
    for b in batches:
        info.setdefault(b["product_id"], dict(id=b["product_id"], pzn=b["pzn"] or norm_code(b["code"].rsplit("_", 1)[-1]),
                                              code=b["code"], name=b["name"], uom=b["uom"]))
        pid_of.setdefault(info[b["product_id"]]["pzn"], b["product_id"])
    master_pids = set(info)
    codes = {c for q in [orders] + [s[1] for s in sent_sheets] for k in q for c in candidates(k, subst)}
    for code, p in find_products(od, codes - set(pid_of)).items():
        pid_of[code] = p["id"]
        info.setdefault(p["id"], p)
    need, on_sheet, unknown = map_products(orders, pid_of, subst, master_pids)
    warns, shipped = [], defaultdict(float)
    day_qty = {s["name"]: consumed_by_product([s]) for s in daily}
    for fn, q, _ in sent_sheets:
        got, _, unk = map_products(q, pid_of, subst, master_pids)
        for pid, n in got.items():
            shipped[pid] += n
        if unk:
            warns.append(f"--shipped {fn} 里 Odoo 找不到的商品码，没扣：" + "、".join(f"{c} × {n}" for c, n in unk.items()))
        same = [n for n, d in day_qty.items() if d == dict(got)]
        if same:
            warns.append(f"--shipped {fn} 的件数和 Odoo 里的每日 SO {'、'.join(same)} 一模一样——若就是那天的，会重复扣，去掉这张重跑")
    dup = [s["name"] for s in daily if s["ship_date"] >= today.isoformat()]
    if dup:
        warns.append(f"今天的每日 SO {'、'.join(dup)} 已经在 Odoo 里：发货表里已寄出的单会算两遍，要移的数会偏多")

    undeliv = defaultdict(float)
    for _, _, d in undelivered(daily):
        for pid, q in d.items():
            undeliv[pid] += q
    onhand, _ = stock_available(od, mso["stock_loc"])
    incoming, inc_picks, waiting = incoming_to(od, mso["stock_loc"])
    wh_loc, int_type = source_wh(od)
    wh_onhand, wh_avail = stock_available(od, wh_loc)
    demand = wh_demand(od, wh_loc, set(need), mso["stock_loc"]) if need else []
    free, pledged = wh_split(need, wh_avail, demand)
    cut = (today - timedelta(days=RECEIPT_DAYS)).isoformat()
    recent, old = split_receipts(recent_receipts(od, wh_loc, set(need)) if need else [], cut)
    arriving = {p: sum(x["qty"] for x in rs) for p, rs in recent.items()}
    rows = presort_rows(need, shipped, undeliv, onhand, incoming, free, arriving, pledged)

    sold = consumed_by_product(daily)
    ordered = defaultdict(float)
    for b in batches:
        ordered[b["product_id"]] += b["qty"]
    for r in rows:
        pid = r["pid"]
        r.update(pzn=info[pid]["pzn"], code=info[pid]["code"], name=public_name(info[pid]["name"]), uom=info[pid]["uom"],
                 codes=on_sheet[pid], receipts=recent.get(pid, []), wh_onhand=wh_onhand.get(pid, 0), short=r["none"],
                 master_left=ordered[pid] - sold.get(pid, 0) - shipped.get(pid, 0) if pid in master_pids else None)
        r["tips"] = presort_hints(r, r["wh_onhand"], [m for m in demand if m["pid"] == pid and not m["own"]],
                                  r["receipts"], old.get(pid, []), r["master_left"])
        if pid in inc_picks:
            r["tips"].append(f"已有未完成的调入 {', '.join(sorted(inc_picks[pid]))}，已算进在途，别重复导入"
                             + waiting_note(waiting.get(pid, 0)))
    for code, q in unknown.items():
        rows.append(dict(pid=None, pzn=code, code=code, name="（Odoo 里找不到这个商品码）", uom=None, codes=[code], need=q,
                         have=0, move=q, owed=0, stock=0, receipt=0, none=q, short=q, receipts=[], wh_onhand=0,
                         master_left=None, tips=["Odoo 里按商品码找不到唯一的产品，问客户或先建产品"]))
    rows.sort(key=lambda r: r["pzn"])

    total = {k: sum(r[k] for r in rows) for k in ("need", "have", "stock", "receipt", "none")}
    cust = mso["stock_loc_name"].split("/")[0]
    msg = [f"当日订单 {parcels} 单 {len(rows)} 个产品 {fmt_q(total['need'])} 件：{cust} 已够 {fmt_q(total['have'])} 件，"
           f"现货可调 {fmt_q(total['stock'])} 件，等到货 {fmt_q(total['receipt'])} 件，没有货源 {fmt_q(total['none'])} 件"]
    if sent_sheets:
        msg.append(f"已先扣掉 --shipped {len(sent_sheets)} 张表 {fmt_q(sum(shipped.values()))} 件")
    stamp, folder, files = today.strftime("%Y%m%d"), outdir_for(out), []
    for key, src, how in (("stock", SRC_STOCK, "导入后检查可用量，现在就能验证"),
                          ("receipt", SRC_RECEIPT, "现在导入，等收货单验证后再验证这张")):
        moves = [dict(r, move=r[key]) for r in rows if r[key] > EPS]
        if not moves:
            continue
        dest = unique_path(os.path.join(folder, f"直邮调拨_{src}_{master}_{stamp}.xlsx"))
        write_transfer(dest, moves, wh_loc, mso["stock_loc"], int_type, f"{master} {today.isoformat()} {src} 调入 {cust}",
                       rows, PRESORT_CHECK, presort_check_row)
        files.append(dest)
        msg.append(f"{src}调拨 {len(moves)} 行 {fmt_q(total[key])} 件（{how}）："
                   + "、".join(f"{r['code']} {fmt_q(r['move'])}" for r in moves))
    none = [r for r in rows if r["none"] > EPS]
    if none:
        msg.append(f"没有货源 {fmt_q(total['none'])} 件（没进调拨表）：" + "、".join(f"{r['code']} {fmt_q(r['none'])}" for r in none))
    if files or none:
        dest = unique_path(os.path.join(folder, f"直邮移货清单_{master}_{stamp}.xlsx"))
        write_movelist(dest, rows, f"移货清单 WH → {cust}（{today.isoformat()}）")
        files.append(dest)
    else:
        msg.append(f"✓ {mso['stock_loc_name']} 已够今天全部订单，不用移货")
    msg += [f"⚠ {w}" for w in warns]
    msg += [f"⚠ {r['code']}：{t}" for r in rows for t in r["tips"]]
    subs = [f"{c} → {r['pzn']}" for r in rows for c in r["codes"] if c != r["pzn"]]
    if subs:
        msg.append("· 按替代 PZN 换算：" + "、".join(subs))
    return files, msg


# --------------------------------------------------------------------------
# 导入表
# --------------------------------------------------------------------------
def head_values(master_so, ref, name):
    v = {f"{f}/.id": _id(master_so[f]) for f in HEAD_FIELDS}
    v["name"] = name
    v["client_order_ref"] = ref
    return v


def write_import(path, head, lines, check_heads, check_rows, warn_col=None):
    """lines: [dict(product, name, qty, uom, price, tax)]；核对页 check_rows 第 warn_col 列非空则标黄。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "sale.order"
    ws.append(SO_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for k, l in enumerate(lines):
        vals = dict(head) if k == 0 else {}
        vals.update({"order_line/product_id/.id": l["product"], "order_line/name": l["name"],
                     "order_line/product_uom_qty": fmt_q(l["qty"]), "order_line/product_uom/.id": l["uom"],
                     "order_line/price_unit": l["price"],
                     "order_line/tax_id/.id": ",".join(str(t) for t in l["tax"]) or None})
        ws.append([vals.get(c) for c in SO_COLS])
    for i, w in enumerate((16, 10, 10, 10, 10, 10, 10, 10, 30, 12, 50, 10, 10, 10, 10)):
        ws.column_dimensions[chr(65 + i)].width = w
    chk = wb.create_sheet("核对")
    chk.append(check_heads)
    for c in chk[1]:
        c.font = Font(bold=True)
    for r in check_rows:
        chk.append(r)
        if warn_col is not None and r[warn_col]:
            for c in chk[chk.max_row]:
                c.fill = WARN_FILL
    for i in range(len(check_heads)):
        chk.column_dimensions[chr(65 + i)].width = 44 if i == 1 or i == len(check_heads) - 1 else 13
    wb.save(path)


def outdir_for(out):
    d = out or os.path.join(ROOT, "output", date.today().strftime("%Y%m%d"))
    os.makedirs(d, exist_ok=True)
    return d


# --------------------------------------------------------------------------
# so
# --------------------------------------------------------------------------
def plan_daily(ship_qty, batches, consumed, avail):
    """纯计算：→ (导入行, 核对行, 停下原因, 提示)。"""
    by_pzn = defaultdict(set)
    for b in batches:
        by_pzn[b["pzn"]].add(b["product_id"])
    stops, warns = [], []
    rem, over = fifo_remaining(batches, consumed)
    for pid, q in over.items():
        warns.append(f"产品 {pid}：以往每日 SO 已发 {fmt_q(consumed[pid])}，超过主单订货 {fmt_q(q)} 件")
    import_lines, check_rows = [], []
    for pzn, q in ship_qty.items():
        pids = by_pzn.get(pzn, set())
        if len(pids) != 1:
            stops.append(f"PZN {pzn}（{q} 件）在主单里{'没有' if not pids else f'对应 {len(pids)} 个产品'}")
            continue
        pid = next(iter(pids))
        taken, short = fifo_take(batches, rem, pid, q)
        if short > EPS:
            left = sum(rem[b["line_id"]] for b in batches if b["product_id"] == pid)
            stops.append(f"PZN {pzn}：今天发 {q} 件，主单只剩 {fmt_q(left)} 件（超出部分没有单价）——"
                         "先在主单补下单行再跑")
            continue
        a = avail.get(pid, 0)
        flag = ""          # 库存够不够看缺口计划（gap_plan），它把未出库的前几天也算进去
        if len(taken) > 1:
            warns.append(f"PZN {pzn} {taken[0][0]['code']}：跨批拆成 {len(taken)} 行 "
                         + " + ".join(f"{fmt_q(t)}×{b['price']:.2f}" for b, t in taken))
        for b, t in taken:
            rem[b["line_id"]] -= t
            import_lines.append(dict(product=pid, name=b["name"], qty=t, uom=b["uom"], price=b["price"], tax=b["tax"]))
            after = sum(rem[x["line_id"]] for x in batches if x["product_id"] == pid)
            check_rows.append([pzn, b["name"].strip(), fmt_q(t), b["price"], round(t * b["price"], 2),
                               fmt_q(a), fmt_q(after), flag])
    return import_lines, check_rows, stops, warns


def cmd_so(path, master, ship_date, out):
    ship_qty, parcels, nrows = read_shipments(path)
    cust = customer_conf(master)
    conf = cust["packing"]
    od = connect()
    mso, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    dup = [s["name"] for s in daily if s["ship_date"] == ship_date.isoformat()]
    if dup:
        raise StopError(f"{ship_date} 的发货 SO 已经有了：{', '.join(dup)}（未取消）。重复导入会重复出库开票；"
                        "确要重出，先在 Odoo 取消旧单")
    consumed = consumed_by_product(daily)
    _, avail = stock_available(od, mso["stock_loc"])
    raw_qty = ship_qty
    swaps = swap_map(raw_qty, subst_conf(), {b["pzn"] for b in batches})
    ship_qty = swap_qty(raw_qty, swaps)
    lines, rows, stops, warns = plan_daily(ship_qty, batches, consumed, avail)
    if stops:
        stops += [f"（发货表写的 {o}（{raw_qty[o]} 件）已按 config.py 的替代关系换成 {n} 计算）" for o, n in swaps.items()]
        raise StopError("\n  " + "\n  ".join(stops))
    ref = daily_ref(master, ship_date, parcels)
    name = daily_name(cust["prefix"], ship_date, parcels)
    note = check_name_free(od, name)
    if note:
        warns.append(note)
    pk = packing_product(od, _id(mso["fiscal_position_id"]))
    goods = round(sum(l["qty"] * l["price"] for l in lines), 2)
    lines.append(dict(product=pk["id"], name=pk["display_name"], qty=parcels, uom=_id(pk["uom_id"]),
                      price=conf["base"], tax=pk["taxes"]))
    total = round(goods + parcels * conf["base"], 2)
    pieces = sum(ship_qty.values())
    rows.append(["", pk["display_name"], parcels, conf["base"], round(parcels * conf["base"], 2), None, None, ""])
    rows.append(["合计", f"{parcels} 个包裹（{nrows} 行）", pieces, None, total, None, None, ""])
    fn = f"直邮发货SO_{master}_{ship_date.isoformat()}_{parcels}单.xlsx"
    dest = unique_path(os.path.join(outdir_for(out), fn))
    write_import(dest, head_values(mso, ref, name), lines,
                 ["PZN", "品名（主单行）", "件数", "单价", "金额", f"{mso['stock_loc_name']} 可用",
                  "主单剩余（本单后）", "提示"], rows, warn_col=7)
    sfiles, smsg = [], []
    if swaps:
        base, ext = os.path.splitext(os.path.basename(path))
        sfiles = [unique_path(os.path.join(outdir_for(out), f"{base}_替换后{ext}"))]
        nrow = write_swapped(path, swaps, sfiles[0])
        smsg = [f"⚠ 替代发货：发货表的 {o} 按 {n} 记，{nrow.get(o, 0)} 行 {raw_qty[o]} 件——请确认实际寄的都是 {n}"
                for o, n in swaps.items()]
    msg = [f"单号：{name}    Customer Reference：{ref}",
           f"{len(ship_qty)} 个产品 {pieces} 件、{parcels} 个包裹；导入表 {len(lines)} 行，未税合计 {total:.2f}"
           f"（货 {goods:.2f} + 包裹费 {parcels} × {conf['base']:.2f}）",
           ("包裹费按基础价；月初跑 month：上月超过阈值就出差额 SO。" if conf["tier"] is not None
            else "该客户包裹费无阶梯价，月初不用出差额 SO。")]
    msg += smsg + [f"⚠ {w}" for w in warns]
    today = defaultdict(float)
    for l in lines:
        if l["product"] != pk["id"]:
            today[l["product"]] += l["qty"]
    gfiles, gmsg = gap_output(od, mso, batches, daily, dict(today), out, f"{name}",
                              f"{name} 调入 {mso['stock_loc_name'].split('/')[0]}")
    cn = update_names(master, [path])
    rdest, rmsg = write_customer_report(master, batches, daily, dict(today), ship_date.isoformat(), out, cn)
    return [dest] + sfiles + gfiles + [rdest], msg + ["—— 库存 ——"] + gmsg + ["—— 给客户 ——"] + rmsg


# --------------------------------------------------------------------------
# month
# --------------------------------------------------------------------------
def cmd_month(ym, master, out):
    """上月包裹费差额（ISSUES [直邮代发] K）：每日 SO 已按基础价收；超过阈值 → 差额 SO（负数），否则不出。"""
    if not re.fullmatch(r"\d{4}-\d{2}", ym):
        raise InputError(f"月份写成 YYYY-MM（如 2026-12），收到「{ym}」")
    cust = customer_conf(master)
    conf = cust["packing"]
    od = connect()
    mso, _ = load_master(od, master)
    daily, monthly, _ = load_children(od, master)
    dup = [s["name"] for s in monthly if s["month"] == ym]
    if dup:
        raise StopError(f"{ym} 的包裹费差额 SO 已经有了：{', '.join(dup)}（未取消）")
    days = sorted((s for s in daily if s["ship_date"].startswith(ym)), key=lambda s: (s["ship_date"], s["id"]))
    if not days:
        raise StopError(f"{ym} 没有任何每日发货 SO（Customer Reference「{master} {ym}-DD-N」）")
    pk = packing_product(od, _id(mso["fiscal_position_id"]))
    parcels = sum(s["parcels"] for s in days)
    adj = month_adjust(parcels, conf)
    rows, warns = [], []
    for s in days:
        probs = daily_packing_probs(s["svc"], s["parcels"], pk["id"], conf["base"])
        if s["state"] not in ("sale", "done"):
            probs.insert(0, f"SO 状态 {s['state']}，还没确认")
        flag = "；".join(probs)
        if flag:
            warns.append(f"{s['ship_date']} {s['name']}：{flag}")
        billed = sum(l["product_uom_qty"] for l in s["svc"] if _id(l["product_id"]) == pk["id"])
        rows.append([s["ship_date"], s["name"], s["parcels"], fmt_q(billed), s["state"], flag])
    rule = packing_rule(conf)
    rows.append(["合计", f"{len(days)} 天", parcels, None, None, ""])
    msg = [f"{ym}：{len(days)} 天 {parcels} 个包裹（{rule}）"]
    if conf["tier"] is None:
        msg.append(f"✓ 该客户包裹费无阶梯价，每日已按 {conf['base']:.2f} 收齐，不出差额 SO")
        return [], msg + [f"⚠ {w}" for w in warns]
    if not adj:
        msg.append(f"✓ 没超过 {conf['tier']} 单，每日已按基础价 {conf['base']:.2f} 收齐，不用出差额 SO")
        return [], msg + [f"⚠ {w}" for w in warns]
    ref = month_ref(master, ym, parcels)
    name = month_name(cust["prefix"], ym)
    note = check_name_free(od, name)
    if note:
        warns.append(note)
    rows.append(["差额单价", f"{conf['high_volume']:.2f} − {conf['base']:.2f}", adj, None, None, ""])
    rows.append(["金额", None, round(parcels * adj, 2), None, None, ""])
    fn = f"直邮包裹费差额SO_{master}_{ym}_{parcels}单.xlsx"
    dest = unique_path(os.path.join(outdir_for(out), fn))
    write_import(dest, head_values(mso, ref, name),
                 [dict(product=pk["id"], name=pk["display_name"], qty=parcels, uom=_id(pk["uom_id"]),
                       price=adj, tax=pk["taxes"])],
                 ["发货日", "每日 SO", "包裹数", "已收 Packing", "状态", "提示"], rows, warn_col=5)
    msg = [f"单号：{name}    Customer Reference：{ref}"] + msg + [
        f"超过 {conf['tier']} 单 → 整月应按 {conf['high_volume']:.2f}：差额 {parcels} × {adj:.2f} = {parcels * adj:.2f}"
        "（负数 SO，确认后开出来是 Credit Note）"]
    return [dest], msg + [f"⚠ {w}" for w in warns]


# --------------------------------------------------------------------------
# ready
# --------------------------------------------------------------------------
def ready_status(pending, name, onhand):
    """纯计算。pending: undelivered() 的结果；按发货日先后分配客户仓库在手，看 name 这张单够不够。

    → (还差 {pid: qty}, 该单是否在 pending 里)。
    """
    left = dict(onhand)
    for _, so_name, need in pending:
        short = {}
        for pid, q in need.items():
            have = left.get(pid, 0)
            if so_name == name and have + EPS < q:
                short[pid] = q - max(have, 0)
            left[pid] = have - q
        if so_name == name:
            return short, True
    return {}, False


def cmd_ready(name, out):
    od = connect()
    so = od.execute("sale.order", "search_read", [[["name", "=", name]]], {"fields": ["client_order_ref", "state"]})
    if len(so) != 1:
        raise InputError(f"Odoo 里找不到 SO {name}")
    m = DAILY_RE.match(so[0]["client_order_ref"] or "")
    if not m:
        raise StopError(f"{name} 不是每日发货 SO（Customer Reference「{so[0]['client_order_ref'] or ''}」）")
    master = m[1]
    mso, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    pending = undelivered(daily)
    onhand, _ = stock_available(od, mso["stock_loc"])
    short, found = ready_status(pending, name, onhand)
    code_of = {b["product_id"]: f"{b['pzn']} {b['code']}" for b in batches}
    if not found:
        msg = [f"{name}（{so[0]['state']}）没有未交付的量，不需要 ready"]
        return [], msg
    earlier = [n for k, n, _ in pending if n != name and (k < next(k2 for k2, n2, _ in pending if n2 == name))]
    msg = [f"{name}（{so[0]['state']}）" + (f"；排在它前面还没出库的每日 SO：{', '.join(earlier)}" if earlier else "")]
    if short:
        msg += [f"⚠ 还差：{code_of.get(pid, pid)} {fmt_q(q)} 件" for pid, q in short.items()]
    else:
        msg.append(f"✓ {mso['stock_loc_name']} 在手够这张单（已先扣掉排在前面的单），可以确认 → 验证出库")
    gfiles, gmsg = gap_output(od, mso, batches, daily, None, out, f"{name}_补",
                              f"{name} 补调入 {mso['stock_loc_name'].split('/')[0]}")
    return gfiles, msg + ["—— 全部未出库每日 SO 的库存 ——"] + gmsg


# --------------------------------------------------------------------------
# check
# --------------------------------------------------------------------------
def check_so(od, so, stock_loc):
    """→ 问题列表（空 = 全对）。每日 SO 查出库 + 发票；没有库存产品的（月度包裹费）只查发票。"""
    probs = []
    if so["state"] not in ("sale", "done"):
        probs.append(f"SO 状态 {so['state']}，还没确认")
    lines = od.search_read_all("sale.order.line", [["order_id", "=", so["id"]], ["display_type", "=", False]],
                               ["product_id", "product_uom_qty", "qty_delivered", "qty_invoiced", "product_type"])
    stockable = [l for l in lines if l.get("product_type") != "service"]
    if stockable:
        picks = od.execute("stock.picking", "read", [so["picking_ids"], ["name", "state", "location_id"]]) \
            if so["picking_ids"] else []
        if not picks:
            probs.append("没有出库单")
        for p in picks:
            if p["state"] == "cancel":
                continue
            if p["state"] != "done":
                probs.append(f"出库单 {p['name']} 状态 {p['state']}，还没验证")
        moves = od.search_read_all("stock.move.line", [["picking_id", "in", so["picking_ids"]], ["state", "=", "done"]],
                                   ["product_id", "qty_done", "location_id"]) if so["picking_ids"] else []
        if moves and stock_loc:
            inside = set(od.execute("stock.location", "search", [[["id", "child_of", stock_loc]]]))
            wrong = sorted({m["location_id"][1] for m in moves if _id(m["location_id"]) not in inside})
            if wrong:
                probs.append(f"有货不是从主单仓库库存库位发出的：{', '.join(wrong)}")
        for l in stockable:
            if abs(l["qty_delivered"] - l["product_uom_qty"]) > EPS:
                probs.append(f"{l['product_id'][1].strip()}：订 {fmt_q(l['product_uom_qty'])}、"
                             f"已交付 {fmt_q(l['qty_delivered'])}")
    for l in lines:
        if abs(l["qty_invoiced"] - l["product_uom_qty"]) > EPS:
            probs.append(f"{l['product_id'][1].strip()}：订 {fmt_q(l['product_uom_qty'])}、"
                         f"已开票 {fmt_q(l['qty_invoiced'])}")
    invs = od.execute("account.move", "read", [so["invoice_ids"], ["name", "state", "move_type", "amount_untaxed_signed"]]) \
        if so["invoice_ids"] else []
    if not invs:
        probs.append("没有发票")
    net = 0.0
    for i in invs:
        if i["state"] == "cancel":
            continue
        if i["state"] != "posted":
            probs.append(f"发票 {i['name'] or '(草稿)'} 状态 {i['state']}，还没过账")
        net += i["amount_untaxed_signed"]
    if invs and abs(net - so["amount_untaxed"]) > 0.005:
        probs.append(f"发票未税合计 {net:.2f} ≠ SO 未税 {so['amount_untaxed']:.2f}")
    return probs, invs


def cmd_check(name):
    od = connect()
    so = od.execute("sale.order", "search_read", [[["name", "=", name]]],
                    {"fields": ["id", "name", "state", "client_order_ref", "amount_untaxed", "picking_ids",
                                "invoice_ids", "warehouse_id"]})
    if len(so) != 1:
        raise InputError(f"Odoo 里找不到 SO {name}")
    so = so[0]
    ref = so["client_order_ref"] or ""
    m = DAILY_RE.match(ref) or MONTH_RE.match(ref)
    if not m:
        raise StopError(f"{name} 的 Customer Reference「{ref}」不是直邮代发的格式，不是本工具出的单")
    stock_loc = None
    if so["warehouse_id"]:
        stock_loc = _id(od.execute("stock.warehouse", "read", [[_id(so["warehouse_id"])], ["lot_stock_id"]])[0]["lot_stock_id"])
    probs, invs = check_so(od, so, stock_loc)
    if DAILY_RE.match(ref):
        svc = [l for l in od.search_read_all("sale.order.line", [["order_id", "=", so["id"]], ["display_type", "=", False]],
                                             ["product_id", "product_uom_qty", "price_unit", "product_type"])
               if l["product_id"] and l.get("product_type") == "service"]
        try:
            base = packing_conf(m[1])["base"]
        except InputError:
            base = None
        probs += daily_packing_probs(svc, int(m[3]), packing_product(od, None)["id"], base)
    msg = [f"{name}  {ref}  未税 {so['amount_untaxed']:.2f}  发票 "
           + (", ".join(i["name"] or "(草稿)" for i in invs) or "无")]
    if probs:
        msg += [f"⚠ {p}" for p in probs]
        return [], msg, 0
    msg.append("✓ 已确认、出库已验证且从主单仓库发出、数量对、Packing 行对、发票已过账且金额对")
    return [], msg, 0


# --------------------------------------------------------------------------
# ledger
# --------------------------------------------------------------------------
def balance_rows(batches, consumed, actual_by_price, onhand):
    """每产品一组：各批（单价 / 订 / 取消 / FIFO 已发 / 剩）+ 小计（应剩 = 订 − 取消 − 已发 vs 在手、单价核对）。→ (行, 提示)。"""
    rem, over = fifo_remaining(batches, consumed)
    rows, warns, seen = [], [], []
    for b in batches:
        if b["product_id"] not in seen:
            seen.append(b["product_id"])
    for pid in seen:
        bs = [b for b in batches if b["product_id"] == pid]
        for b in bs:
            rows.append([bs[0]["pzn"], b["name"].strip(), b["price"], fmt_q(b.get("ordered", b["qty"])),
                         fmt_q(b.get("cancelled", 0)) or None,
                         fmt_q(b["qty"] - rem[b["line_id"]]), fmt_q(rem[b["line_id"]]), None, ""])
        ordered = sum(b.get("ordered", b["qty"]) for b in bs)
        cancelled = sum(b.get("cancelled", 0) for b in bs)
        sent = consumed.get(pid, 0)
        left = ordered - cancelled - sent
        flags = []
        oh = onhand.get(pid, 0)
        if abs(oh - left) > EPS:
            flags.append(f"仓库在手 {fmt_q(oh)} ≠ 应剩 {fmt_q(left)}")
        if pid in over:
            flags.append(f"已发超出主单 {fmt_q(over[pid])}")
        exp = expected_by_price(batches, sent, pid)
        act = {k: v for k, v in actual_by_price.get(pid, {}).items() if v > EPS}
        if {k: round(v, 4) for k, v in exp.items()} != {k: round(v, 4) for k, v in act.items()}:
            flags.append("每日 SO 单价与先进先出不符：应 " + ", ".join(f"{fmt_q(v)}×{k:.2f}" for k, v in sorted(exp.items()))
                         + "；实 " + ", ".join(f"{fmt_q(v)}×{k:.2f}" for k, v in sorted(act.items())))
        flag = "；".join(flags)
        if flag:
            warns.append(f"{bs[0]['pzn']} {bs[0]['code']}：{flag}")
        rows.append([bs[0]["pzn"], "小计", None, fmt_q(ordered), fmt_q(cancelled) or None, fmt_q(sent), fmt_q(left),
                     fmt_q(oh), flag])
    return rows, warns


def cmd_ledger(master, out):
    od = connect()
    mso, batches = load_master(od, master)
    daily, monthly, odd = load_children(od, master)
    consumed = consumed_by_product(daily)
    onhand, _ = stock_available(od, mso["stock_loc"])
    actual = defaultdict(lambda: defaultdict(float))
    for s in daily:
        for l in s["lines"]:
            actual[_id(l["product_id"])][round(l["price_unit"], 4)] += l["product_uom_qty"]
    warns = []
    day_rows = []
    try:
        conf = packing_conf(master)
    except InputError as e:
        conf = None
        warns.append(str(e).splitlines()[0] + "，包裹费单价不核")
    pk_id = packing_product(od, None)["id"]
    for s in sorted(daily, key=lambda s: (s["ship_date"], s["id"])):
        probs, invs = check_so(od, s, mso["stock_loc"])
        probs += daily_packing_probs(s["svc"], s["parcels"], pk_id, conf["base"] if conf else None)
        picks = od.execute("stock.picking", "read", [s["picking_ids"], ["name"]]) if s["picking_ids"] else []
        flag = "；".join(probs)
        if flag:
            warns.append(f"{s['ship_date']} {s['name']}：{flag}")
        day_rows.append([s["ship_date"], s["name"], s["state"], ", ".join(p["name"] for p in picks),
                         ", ".join(i["name"] or "(草稿)" for i in invs), s["parcels"],
                         fmt_q(sum(l["product_uom_qty"] for l in s["lines"])), s["amount_untaxed"], flag])
    month_rows = []
    by_month = defaultdict(int)
    for s in daily:
        by_month[s["ship_date"][:7]] += s["parcels"]
    billed = {s["month"]: s for s in monthly}
    for ym in sorted(set(by_month) | set(billed)):
        p = by_month.get(ym, 0)
        s = billed.get(ym)
        flag = ""
        adj = month_adjust(p, conf) if conf else None
        if s and s["parcels"] != p:
            flag = f"差额 SO 记 {s['parcels']} 单 ≠ 每日合计 {p}"
        elif s:
            probs, _ = check_so(od, s, None)
            flag = "；".join(probs)
        elif adj and ym < date.today().strftime("%Y-%m"):
            flag = "上月超过阈值，还没出包裹费差额 SO（跑 month）"
        if flag:
            warns.append(f"{ym} 包裹费：{flag}")
        month_rows.append([ym, p, adj, round(p * adj, 2) if adj is not None else None,
                           s["name"] if s else "", s["state"] if s else "", flag])
    bal_rows, bw = balance_rows(batches, consumed, actual, onhand)
    warns += bw
    for s in odd:
        warns.append(f"{s['name']} 的 Customer Reference「{s['client_order_ref']}」以主单号开头但格式不认，没算进台账")
    dest = unique_path(os.path.join(outdir_for(out), f"直邮台账_{master}_{date.today().isoformat()}.xlsx"))
    wb = Workbook()
    sheets = [("结余", ["PZN", "品名 / 主单批", "单价", "订货", "取消", "已发", "剩余", f"{mso['stock_loc_name']} 在手",
                        "提示"], bal_rows, 8),
              ("每日", ["发货日", "SO", "状态", "出库单", "发票", "包裹", "件数", "未税", "提示"], day_rows, 8),
              ("包裹费", ["月份", "包裹", "差额单价", "差额金额", "差额 SO", "状态", "提示"], month_rows, 6)]
    for k, (title, heads, rows, wc) in enumerate(sheets):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = title
        ws.append(heads)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append(r)
            if r[wc]:
                for c in ws[ws.max_row]:
                    c.fill = WARN_FILL
            if r[1] == "小计":
                for c in ws[ws.max_row]:
                    c.font = Font(bold=True)
        for i in range(len(heads)):
            ws.column_dimensions[chr(65 + i)].width = 44 if i in (1, len(heads) - 1) else 13
    wb.save(dest)
    ordered = sum(b["ordered"] for b in batches)
    cancelled = sum(b["cancelled"] for b in batches)
    sent = sum(consumed.values())
    msg = [f"主单 {master}：订货 {fmt_q(ordered)} 件" + (f"、取消 {fmt_q(cancelled)} 件" if cancelled > EPS else "")
           + f"，每日 SO {len(daily)} 张已发 {fmt_q(sent)} 件，"
           f"应剩 {fmt_q(ordered - cancelled - sent)} 件；包裹费差额 SO {len(monthly)} 张"]
    msg += [f"⚠ {w}" for w in warns] or ["✓ 结余、单价、每日 SO 与包裹费都对得上"]
    return [dest], msg, 0


# --------------------------------------------------------------------------
# count：客户仓库库存快盘（erp-private#1）
# --------------------------------------------------------------------------
COUNT_HEADS = ["PZN", "品名", "账面数", "实数（填）", "差异", "备注（填）"]
SNAP_HEADS = ["PZN", "品名", "批次", "MHD", "账面数", "已预留", "提示"]
NEAR_MONTHS = 3            # MHD 在几个月内到期算临期（2026-12-18 按提案默认）


def add_months(d, n):
    y, m = divmod(d.year * 12 + d.month - 1 + n, 12)
    last = (date(y + (m == 11), (m + 1) % 12 + 1, 1) - timedelta(days=1)).day
    return date(y, m + 1, min(d.day, last))


def count_rows(quants, prods, lots, today):
    """在手 quant → (盘点行：一个产品一行, 快照行：产品 × 批次)，都按 PZN 排。

    prods = {id: product.product}，lots = {id: (批次名, MHD 日期 | None)}。同批次分在几个子库位的合成一行；
    负库存按单条 quant 判，免得被别的库位的正数盖住。"""
    snap = OrderedDict()
    for q in quants:
        if abs(q["quantity"]) <= EPS:
            continue
        key = (_id(q["product_id"]), _id(q["lot_id"]))
        r = snap.setdefault(key, dict(pid=key[0], qty=0.0, reserved=0.0, negative=False))
        r["qty"] += q["quantity"]
        r["reserved"] += q["reserved_quantity"]
        r["negative"] |= q["quantity"] < -EPS
    limit = add_months(today, NEAR_MONTHS)
    for (pid, lot), r in snap.items():
        p = prods[pid]
        r["pzn"] = pzn8(p.get("pzn") or "") or p.get("default_code") or f"(id {pid})"
        r["name"] = public_name(p["name"])
        r["lot"], r["mhd"] = lots[lot] if lot else ("", None)
        r["expired"] = bool(r["mhd"]) and r["mhd"] < today
        r["near"] = bool(r["mhd"]) and today <= r["mhd"] <= limit
        r["note"] = "；".join(t for on, t in ((r["negative"], "负库存"), (r["expired"], "已过期"),
                                             (r["near"], f"{NEAR_MONTHS} 个月内到期"), (r["reserved"] > EPS, "有预留")) if on)
    rows = sorted(snap.values(), key=lambda r: (r["pzn"], r["pid"], r["mhd"] or date.max, r["lot"]))
    products = OrderedDict()
    for r in rows:
        t = products.setdefault(r["pid"], dict(pzn=r["pzn"], name=r["name"], qty=0.0))
        t["qty"] += r["qty"]
    return list(products.values()), rows


def _count_sheet(title, heads, widths, header):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(heads)
    for c, w in zip("ABCDEFG", widths):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    ws.oddHeader.center.text = header
    ws.oddFooter.center.text = "&P / &N"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return wb, ws


def _count_style(ws):
    from openpyxl.styles import Alignment, Border, Side
    line = Border(*[Side(style="thin", color="BFBFBF")] * 4)
    for row in ws.iter_rows():
        for c in row:
            c.border = line
            c.alignment = Alignment(wrap_text=True, vertical="center")
            if c.row == 1:
                c.font = Font(bold=True)


def write_count(path, products, header):
    """给仓库的盘点表：不标提示（过期 / 预留是内部的事，在快照和终端里）。"""
    wb, ws = _count_sheet("盘点", COUNT_HEADS, (12, 52, 10, 12, 10, 30), header)
    for i, p in enumerate(products, 2):
        ws.append([p["pzn"], p["name"], fmt_q(p["qty"]), None, f'=IF(D{i}="","",D{i}-C{i})', None])
    _count_style(ws)
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 4).fill = ws.cell(r, 6).fill = USER_FILL
    wb.save(path)


def write_snapshot(path, rows, header):
    wb, ws = _count_sheet("账面", SNAP_HEADS, (12, 52, 18, 10, 10, 10, 26), header)
    for r in rows:
        ws.append([r["pzn"], r["name"], r["lot"] or None, f"{r['mhd']:%m/%Y}" if r["mhd"] else None,
                   fmt_q(r["qty"]), fmt_q(r["reserved"]), r["note"] or None])
        if r["note"]:
            for c in ws[ws.max_row]:
                c.fill = WARN_FILL
    _count_style(ws)
    wb.save(path)


def cmd_count(master, out):
    """只要主单的仓库，不读主单的行：主单取消行有问题时也能盘。"""
    od = connect()
    so = od.execute("sale.order", "search_read", [[["name", "=", master]]], {"fields": ["name", "warehouse_id"]})
    if len(so) != 1:
        raise InputError(f"Odoo 里找不到主单 {master}（找到 {len(so)} 张）")
    if not so[0]["warehouse_id"]:
        raise StopError(f"主单 {master} 没有仓库")
    loc, loc_name = stock_loc_of(od, so[0])
    if loc == source_wh(od)[0]:
        raise StopError(f"主单 {master} 的仓库是主仓 {loc_name}，不是客户专属仓库——先在 Odoo 把主单改成客户仓库")
    now = datetime.now()
    quants = od.search_read_all("stock.quant", [["location_id", "child_of", loc], ["quantity", "!=", 0]],
                                ["product_id", "lot_id", "quantity", "reserved_quantity"])
    pids = sorted({_id(q["product_id"]) for q in quants})
    lot_ids = sorted({_id(q["lot_id"]) for q in quants if q["lot_id"]})
    prods = {p["id"]: p for p in od.execute("product.product", "read", [pids, ["pzn", "default_code", "name"]])} \
        if pids else {}
    lots = {l["id"]: (l["name"], berlin_date(l["expiration_date"]))
            for l in od.execute("stock.production.lot", "read", [lot_ids, ["name", "expiration_date"]])} if lot_ids else {}
    products, rows = count_rows(quants, prods, lots, now.date())
    if not rows:
        return [], [f"{loc_name} 没有在手库存，不出表"]
    wh, d = loc_name.split("/")[0], outdir_for(out)
    files = [unique_path(os.path.join(d, f"{wh}{kind}_{now:%Y%m%d}.xlsx")) for kind in ("盘点表", "账面快照")]
    write_count(files[0], products, f"{wh} 盘点表  账面 {now:%Y-%m-%d %H:%M}")
    write_snapshot(files[1], rows, f"{wh} 账面快照（内部）  {now:%Y-%m-%d %H:%M}")
    msg = [f"{loc_name}（{now:%Y-%m-%d %H:%M} 账面）：{len(products)} 个产品 / {len(rows)} 个批次行 / "
           f"{fmt_q(sum(r['qty'] for r in rows))} 件"]
    for key, label in (("negative", "负库存"), ("expired", "已过期"), ("near", f"{NEAR_MONTHS} 个月内到期")):
        msg += [f"⚠ {label}：{r['pzn']} {r['name']}  批次 {r['lot'] or '（无）'}"
                + (f"  MHD {r['mhd']:%m/%Y}" if r["mhd"] else "") + f"  {fmt_q(r['qty'])} 件" for r in rows if r[key]]
    held = sum(r["reserved"] for r in rows)
    if held > EPS:
        msg.append(f"⚠ 有预留 {fmt_q(held)} 件（{len({r['pid'] for r in rows if r['reserved'] > EPS})} 个产品）："
                   "还有没验证的出库 / 调拨；实物已经寄走的，实数会比账面少")
    return files, msg


# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description="直邮代发：每日发货 SO / 月度包裹费差额 SO 导入表 + 只读核对与台账（只读 Odoo）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("so", help="每日发货表 → 当日发货 SO 导入表（单价按主单先进先出）")
    a.add_argument("shipments", help="仓库的每日发货表 .xlsx（一行一包裹 / 一包多品占多行）")
    a.add_argument("--date", help="发货日 YYYY-MM-DD（默认今天）")
    ps = sub.add_parser("presort", help="收到客户当日发货表就跑：调拨导入表（现货 / 等到货各一张）+ 给仓库的移货清单")
    ps.add_argument("sheet", help="客户当日发货表 .xlsx / .csv（客户要发的单，不是仓库的实际发货表）")
    ps.add_argument("--shipped", nargs="+", default=[],
                    help="已寄出、还没有每日 SO 的实际发货表（可多份）；先从客户仓库扣掉，不够的留主仓现货补账")
    b = sub.add_parser("month", help="上月包裹超过阈值 → 包裹费差额 SO 导入表（负数）；没超不出")
    b.add_argument("month", help="YYYY-MM")
    rp = sub.add_parser("report", help="给客户的库存表：剩余 = 主单下单 − 每日发货 SO 件数（不含内部库存状态）")
    rp.add_argument("--sheet", nargs="*", default=[], help="发货表（可多份），只用来补中文品名对照")
    rp.add_argument("--arrived", action="store_true",
                    help="只算已到货：剩余 − stock 口径的缺口（WH 已收货的算，已订 / 未收货 PO 不算），出 库存表_已到货_<今天>")
    st = sub.add_parser("stock", help="主单加了新单 / 取消后：全部待补 → 调拨导入表（WH 够）+ 固定的补货清单（可填 ERP 外已订）")
    r = sub.add_parser("ready", help="确认前只读查：客户仓库够不够这张每日 SO；有缺口顺带出调拨导入表")
    r.add_argument("so", help="每日 SO 号，如 LX20261211-47（前缀按客户，见 config.py 的 DIRECT_SHIP_CUSTOMERS）")
    r.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
    c = sub.add_parser("check", help="只读核对一张每日 / 月度 SO：已确认、出库、开票都对")
    c.add_argument("so", help="SO 号，如 S04215")
    d = sub.add_parser("ledger", help="结余台账：主单 − 每日 SO = 应剩，对仓库在手；每日 SO 与包裹费状态")
    ct = sub.add_parser("count", help="客户仓库库存快盘：盘点表（一个产品一行，仓库填实数）+ 按批次的账面快照（内部）")
    for p in (a, b, d, st, rp, ps, ct):
        p.add_argument("--master", required=True, help="主单号，如 S04209")
        p.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
    args = ap.parse_args(argv)
    code = 0
    try:
        if args.cmd == "so":
            try:
                d_ = date.fromisoformat(args.date) if args.date else date.today()
            except ValueError:
                raise InputError(f"--date 写成 YYYY-MM-DD，收到「{args.date}」")
            files, lines = cmd_so(args.shipments, args.master, d_, args.out)
        elif args.cmd == "presort":
            files, lines = cmd_presort(args.sheet, args.master, args.shipped, args.out)
        elif args.cmd == "month":
            files, lines = cmd_month(args.month, args.master, args.out)
        elif args.cmd == "report":
            files, lines = cmd_report(args.master, args.sheet, args.out, args.arrived)
        elif args.cmd == "stock":
            files, lines = cmd_stock(args.master, args.out)
        elif args.cmd == "ready":
            files, lines = cmd_ready(args.so, args.out)
        elif args.cmd == "check":
            files, lines, code = cmd_check(args.so)
        elif args.cmd == "count":
            files, lines = cmd_count(args.master, args.out)
        else:
            files, lines, code = cmd_ledger(args.master, args.out)
    except InputError as e:
        say(f"✗ {e}")
        return 1
    except StopError as e:
        say(f"✗ 停下，不出表：{e}")
        return 2
    for l in lines:
        say(l)
    for f in files:
        say(f"→ {f}")
    return code


if __name__ == "__main__":
    sys.exit(main())
