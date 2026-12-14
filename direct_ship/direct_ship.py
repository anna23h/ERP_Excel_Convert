#!/usr/bin/env python3
"""直邮代发：每日发货表 → 当日发货 SO 导入表（含包裹费）；月度包裹费差额 SO；只读核对与结余台账。（ISSUES: [直邮代发] B / K）

结构（用户 2026-12-11 / 12-12 定）：
  - 主单（如 S04209）是一张**永不确认**的报价单，只记客户的订货、单价；仓库 = 客户专属仓库。
  - 每天一张发货 SO：只有产品行，单价按主单**先进先出**（主单产品行的顺序 = 下单先后；
    已发量 = 以往每日 SO 之和，从 Odoo 现算），跨批拆行、单价写死在导入表里。
  - 包裹费**每日收**（ISSUES [直邮代发] K，2026-12-14 用户定）：每日 SO 末尾一行 Packing Fee × 当天包裹数，
    按**基础价**；月初 `month`：上月包裹超过阈值（整月应按低价）→ 出一张差额 SO（Packing Fee × 当月包裹数 ×
    (低价 − 基础价)，负数），没超就不出。阈值与两档单价是商业条款，写在 config.py（已 gitignore）的 DIRECT_SHIP_PACKING。
  - 实物常常先寄走、系统后补收货（ISSUES [直邮代发] D）。每日顺序：补收货进 WH（录真实批次）→ 导入调拨
    WH/Stock → 客户仓库 → `ready` 确认够了 → 确认 SO → 验证出库 → 开票 → `check`。
  - 主单新加客户订单后跑 `stock`（ISSUES [直邮代发] E / H）：主单上下单的货都应调进客户仓库，**只算一批**
    （主单上「N月N日下单」注释行以下，`--batch MM-DD`，默认最后一批）；客户仓库现有的货属于其他行、不抵本批，
    只抵「已为本批调过」（在手 + 在途 − 其他行未发，重复跑不重复调）。待调 = 本批未发 − 已为本批调过；
    WH 可用（在手 − 他单待出库）够的部分出调拨导入表，余下出补货清单（近一个月最低净价供应商，无则回落历史最近一次）。
  - 给客户的每日库存表（ISSUES [直邮代发] G）：剩余 = 主单下单 − 每日发货 SO 件数，**不读 Odoo 库存**，
    内部没及时收货 / 调拨 / 出库都不体现；`so` 每次顺带出一份（含当天、哪怕还没导入 Odoo）。
    `so` / `ready` 按「所有未出库每日 SO 件数 − 客户仓库在手 − 在途调入」算缺口：WH 可用够的部分出调拨导入表，
    不够的列「先补收货」并带出该产品未完成的收货单。本工具对 Odoo **只读**。

公开库：代码里不写客户名。客户 / 仓库 / 价格表 / 财政位置 / 税都从主单读，主单号由参数给。

用法：
    python3 -m direct_ship.direct_ship so <发货表.xlsx> --master S04209 [--date 2026-12-11]
    python3 -m direct_ship.direct_ship month 2026-12 --master S04209
    python3 -m direct_ship.direct_ship stock --master S04209 [--batch 12-14]   # 主单加了客户新订单后手动跑
    python3 -m direct_ship.direct_ship report --master S04209 [--sheet 发货表.xlsx …]   # 给客户的库存表
    python3 -m direct_ship.direct_ship ready <SO号>
    python3 -m direct_ship.direct_ship check <SO号>
    python3 -m direct_ship.direct_ship ledger --master S04209

单号（Order Reference，导入表 `name` 列写死，不走 S 序列；ISSUES [直邮代发] C）：
    每日：LX20261211-47（发货日 + 当天包裹数）   月度包裹费：LX202612-PACK
认单靠 Customer Reference（工具写进导入表，别手改）：
    每日：「S04209 2026-12-11-47」      月度：「S04209 2026-12-PACK-1034」（不含中文，ISSUES [直邮代发] J；
    旧写法「… 发货47单」「… 包裹费1034单」照样认）

退出码：0 成功（check / ledger 有问题也是 0，问题以 ⚠ 打印并在表里标黄）；
1 输入 / 用法错误；2 护栏停下（不出表，原因打印在终端）。
"""
import argparse
import html
import os
import re
import sys
from collections import OrderedDict, defaultdict
from datetime import date, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8")

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

from common.errors import StopError  # noqa: E402
from common.xlsx import unique_path  # noqa: E402

PACKING_CODE = "Service_Packing"
SOURCE_WH_CODE = "WH"
PO_WINDOW_DAYS = 30        # 补货清单看「近一个月」采购（用户 2026-12-12 定）
PO_CODE_RE = re.compile(r"^\s*(P\d+)")      # 调拨来源仓库（主仓）；客户仓库取主单的仓库
PICK_COLS = ["picking_type_id/.id", "location_id/.id", "location_dest_id/.id", "immediate_transfer", "origin",
             "move_ids_without_package/product_id/.id", "move_ids_without_package/name",
             "move_ids_without_package/product_uom_qty", "move_ids_without_package/product_uom/.id",
             "move_ids_without_package/location_id/.id", "move_ids_without_package/location_dest_id/.id"]
#: 包裹费阶梯（2026-12-12 用户定）在 config.py：
#:   DIRECT_SHIP_PACKING = {"tier": <单数阈值>, "high_volume": <超过阈值时整月单价>, "base": <基础单价>}
#: 公开库不写价格；只有 month 子命令要用，缺了就停下。
PACKING_CONF = "DIRECT_SHIP_PACKING"

NAME_PREFIX = "LX"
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


def daily_name(d, parcels):
    return f"{NAME_PREFIX}{d.strftime('%Y%m%d')}-{parcels}"


def month_name(ym):
    return f"{NAME_PREFIX}{ym.replace('-', '')}-PACK"


def check_name_free(od, name):
    """同名 SO 已存在（未取消）就停；只有已取消的同名单则返回提示（Odoo 不强制 SO 名唯一）。"""
    hits = od.execute("sale.order", "search_read", [[["name", "=", name]]], {"fields": ["name", "state"]})
    live = [h for h in hits if h["state"] != "cancel"]
    if live:
        raise StopError(f"单号 {name} 在 Odoo 里已经有了（状态 {live[0]['state']}），不能重复导入")
    return f"Odoo 里有 {len(hits)} 张已取消的同名单 {name}，导入后会重名，建议先把旧单改名" if hits else ""


def packing_conf():
    from common import localconf
    c = localconf.get(PACKING_CONF) or {}
    try:
        return dict(tier=int(c["tier"]), high_volume=float(c["high_volume"]), base=float(c["base"]))
    except (KeyError, TypeError, ValueError):
        raise InputError(f"config.py 里缺 {PACKING_CONF}（包裹费阶梯）。加一段：\n"
                         f'  {PACKING_CONF} = {{"tier": <单数阈值>, "high_volume": <超过阈值的整月单价>, '
                         '"base": <基础单价>}')


def packing_price(parcels, conf):
    return conf["high_volume"] if parcels > conf["tier"] else conf["base"]


def month_adjust(parcels, conf):
    """月度差额单价（每包裹）：超过阈值 = 低价 − 基础价（负数），否则 0。"""
    return round(conf["high_volume"] - conf["base"], 4) if parcels > conf["tier"] else 0.0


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
    return f"> {conf['tier']} 单整月 × {conf['high_volume']:.2f}，否则 × {conf['base']:.2f}"


def fmt_q(q):
    return int(q) if abs(q - round(q)) < EPS else q


# --------------------------------------------------------------------------
# 发货表
# --------------------------------------------------------------------------
def pzn8(v):
    s = re.sub(r"\D", "", str(v).strip().split(".")[0]) if v is not None else ""
    return s.zfill(8) if s else ""


def _find_col(header, names):
    norm = [str(h).strip() if h is not None else "" for h in header]
    for n in names:
        if n in norm:
            return norm.index(n)
    return None


def read_shipments(path):
    """→ (OrderedDict pzn → 件数, 包裹数, 行数)。表头在前 10 行里找「商品PNZ码 / PZN」那一行。

    包裹 = 不同的快递单号（没有这一列就按订单号，再没有就按行）。一包多品时一个包裹占多行。
    """
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        raise InputError(f"打不开发货表 {path}：{e}")
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = None
    for i, r in enumerate(rows[:10]):
        if _find_col(r, PZN_HEADS) is not None and _find_col(r, QTY_HEADS) is not None:
            hdr_i = i
            break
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
        p = pzn8(p_raw)
        try:
            q = float(q_raw)
        except (TypeError, ValueError):
            q = None
        if not p or len(p) != 8 or q is None or q <= 0 or abs(q - round(q)) > EPS:
            bad.append(f"第 {k} 行：PZN「{p_raw}」数量「{q_raw}」")
            continue
        n += 1
        qty[p] = qty.get(p, 0) + int(round(q))
        key = get(c_par) if c_par is not None else None
        if c_par is not None and key in (None, ""):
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
    wb = load_workbook(path, read_only=True, data_only=True)
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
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
    lines = od.search_read_all("sale.order.line", [["order_id", "=", so["id"]], ["display_type", "=", False]],
                               ["id", "sequence", "product_id", "name", "product_uom_qty", "product_uom",
                                "price_unit", "discount", "tax_id"], order="sequence,id")
    if any(l["discount"] for l in lines):
        raise StopError(f"主单 {master} 有带折扣的行，工具不处理折扣（单价请直接写净价）")
    pids = sorted({_id(l["product_id"]) for l in lines if l["product_id"]})
    prods = {p["id"]: p for p in od.execute("product.product", "read", [pids, ["pzn", "default_code", "type"]])}
    batches = []
    for l in lines:
        pid = _id(l["product_id"])
        if pid is None or prods[pid]["type"] == "service":
            continue
        p = prods[pid]
        batches.append(dict(line_id=l["id"], product_id=pid, pzn=pzn8(p.get("pzn") or ""),
                            code=p.get("default_code") or "", name=l["name"], qty=l["product_uom_qty"],
                            uom=_id(l["product_uom"]), price=l["price_unit"], tax=list(l["tax_id"])))
    if not batches:
        raise StopError(f"主单 {master} 没有产品行")
    wh = od.execute("stock.warehouse", "read", [[_id(so["warehouse_id"])], ["lot_stock_id", "code"]])[0]
    so["stock_loc"] = _id(wh["lot_stock_id"])
    so["stock_loc_name"] = wh["lot_stock_id"][1]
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
    """未完成（非 done / cancel）的、目的地在客户仓库里的移动 → {pid: 未完成量}（防重复调拨）。"""
    mv = od.search_read_all("stock.move", [["location_dest_id", "child_of", loc_id],
                                           ["state", "not in", ["done", "cancel"]]],   # 含刚导入的草稿调拨
                            ["product_id", "product_uom_qty", "quantity_done", "picking_id", "location_id"])
    inc, picks = defaultdict(float), defaultdict(set)
    for m in mv:
        inc[_id(m["product_id"])] += m["product_uom_qty"] - m["quantity_done"]
        if m["picking_id"]:
            picks[_id(m["product_id"])].add(m["picking_id"][1])
    return dict(inc), picks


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


def gap_plan(od, mso, batches, daily, extra=None):
    """→ (缺口行, 调拨行, 提示)。extra = 今天还没导入的件数 {pid: qty}。"""
    need = defaultdict(float)
    for _, _, d in undelivered(daily):
        for pid, q in d.items():
            need[pid] += q
    for pid, q in (extra or {}).items():
        need[pid] += q
    onhand, _ = stock_available(od, mso["stock_loc"])
    incoming, inc_picks = incoming_to(od, mso["stock_loc"])
    wh_loc, int_type = source_wh(od)
    _, wh_free = stock_available(od, wh_loc)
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
            warns.append(f"{info.get(pid, {}).get('code', pid)}：已有未完成的调入 {', '.join(sorted(ps))}，已算进在途，别重复导入")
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
        msg.append(f"{mso['stock_loc_name']} 在手 + 在途已够所有未出库的每日 SO，不用调拨")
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


def cmd_report(master, sheets, out):
    od = connect()
    _, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    cn = update_names(master, sheets or [])
    as_of = max((s["ship_date"] for s in daily), default=date.today().isoformat())
    dest, msg = write_customer_report(master, batches, daily, None, as_of, out, cn)
    return [dest], msg


# --------------------------------------------------------------------------
# stock：主单新单备货（ISSUES [直邮代发] E）
# --------------------------------------------------------------------------
def wh_usable(od, wh_loc, pids):
    """WH 可用（保守）= WH 库存库位在手 − 从 WH 发往客户 / 在途的未完成出库（含未预留的）。"""
    onhand, _ = stock_available(od, wh_loc)
    mv = od.search_read_all("stock.move", [["product_id", "in", sorted(pids)],
                                           ["state", "not in", ["done", "cancel", "draft"]],
                                           ["location_id", "child_of", wh_loc],
                                           ["location_dest_id.usage", "in", ["customer", "transit"]]],
                            ["product_id", "product_uom_qty", "quantity_done"])
    out = defaultdict(float)
    for m in mv:
        out[_id(m["product_id"])] += m["product_uom_qty"] - m["quantity_done"]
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
    """→ ({pid: [采购行]}, {pid: [未到货 PO 描述]})。只读 purchase.order.line。"""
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
            open_[pid].append(f"{po} 余 {fmt_q(left)}（{r['date_order'][:10]}，{vendor}）")
        if (r["price_unit"] or 0) > 0:
            hist[pid].append(dict(vendor=vendor, price=r["price_unit"], qty=r["product_qty"],
                                  date=r["date_order"][:10], po=po))
    return dict(hist), dict(open_)


BATCH_RE = re.compile(r"(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*下单")


def pick_batch(lines, want=None):
    """纯计算。lines: 主单全部行（含注释行，按 sequence 排）dict(id, display_type, name)；
    want: 'MM-DD' / 'M月D日' / None（= 最后一个「N月N日下单」注释行）。
    → (批次标签 'MM-DD', 该注释行到下一个注释 / 段落行之间的行 id 集合)。找不到 → InputError。
    """
    marks = []
    for i, l in enumerate(lines):
        m = BATCH_RE.search(l["name"] or "") if l.get("display_type") else None
        if m:
            marks.append((i, f"{int(m.group(1)):02d}-{int(m.group(2)):02d}"))
    if not marks:
        raise InputError("主单上没有「N月N日下单」注释行，分不出批次")
    if want:
        w = re.findall(r"\d+", want)
        if len(w) != 2:
            raise InputError(f"--batch 写成 MM-DD（如 12-14），收到「{want}」")
        tag = f"{int(w[0]):02d}-{int(w[1]):02d}"
        hit = [x for x in marks if x[1] == tag]
        if not hit:
            raise InputError(f"主单上没有「{int(w[0])}月{int(w[1])}日下单」注释行；有：{'、'.join(t for _, t in marks)}")
        start, tag = hit[-1]
    else:
        start, tag = marks[-1]
    ids = set()
    for l in lines[start + 1:]:
        if l.get("display_type"):
            break
        ids.add(l["id"])
    return tag, ids


def batch_buy_rows(batch_need, earlier_rem, onhand, incoming, wh_free):
    """纯计算（ISSUES [直邮代发] H）。batch_need: 本批未发 {pid: qty}；earlier_rem: 主单其他行未发 {pid: qty}。

    本批下单的货都应调进客户仓库；客户仓库现有的货属于主单其他行，不抵本批。只有在手 + 在途扣完其他行
    剩余后还多出来的部分（已为本批调过 / 正在调）才抵，所以重复跑不会重复调拨。
    待调 = 本批 − 多出；本次调拨 = min(待调, WH 可用)；建议补货 = 待调 − 本次调拨。
    → 每个产品 dict(pid, need, earlier, onhand, incoming, extra, gap, wh, move, short)。
    """
    out = []
    for pid, q in batch_need.items():
        extra = min(max(onhand.get(pid, 0) + incoming.get(pid, 0) - earlier_rem.get(pid, 0), 0), q)
        gap = q - extra
        wh = max(wh_free.get(pid, 0), 0)
        mv = min(gap, wh)
        out.append(dict(pid=pid, need=q, earlier=earlier_rem.get(pid, 0), onhand=onhand.get(pid, 0),
                        incoming=incoming.get(pid, 0), extra=extra, gap=gap, wh=wh, move=mv, short=gap - mv))
    return out


def cmd_stock(master, out, batch=None):
    od = connect()
    mso, batches = load_master(od, master)
    all_lines = od.search_read_all("sale.order.line", [["order_id", "=", mso["id"]]],
                                   ["id", "display_type", "name"], order="sequence,id")
    tag, ids = pick_batch(all_lines, batch)
    daily, _, _ = load_children(od, master)
    rem, _ = fifo_remaining(batches, consumed_by_product(daily))
    batch_need, earlier = defaultdict(float), defaultdict(float)
    for b in batches:
        (batch_need if b["line_id"] in ids else earlier)[b["product_id"]] += rem[b["line_id"]]
    batch_need = {p: q for p, q in batch_need.items() if q > EPS}
    if not batch_need:
        return [], [f"主单 {master} {tag} 这批没有未发的产品行"]
    onhand, _ = stock_available(od, mso["stock_loc"])
    incoming, inc_picks = incoming_to(od, mso["stock_loc"])
    wh_loc, int_type = source_wh(od)
    usable, _, _ = wh_usable(od, wh_loc, set(batch_need))
    rows = batch_buy_rows(batch_need, earlier, onhand, incoming, usable)
    info = {b["product_id"]: b for b in batches if b["line_id"] in ids}
    for r in rows:
        b = info[r["pid"]]
        r.update(pzn=b["pzn"], code=b["code"], name=b["name"].strip().split("\n")[0], uom=b["uom"])
    buy = [r for r in rows if r["short"] > EPS]
    moves = [r for r in rows if r["move"] > EPS]
    done = [r for r in rows if r["gap"] <= EPS]
    msg = [f"主单 {master} {tag} 下单：{len(rows)} 个产品，{len(moves)} 个从 WH 调拨，{len(buy)} 个 WH 不够要补货"]
    if done:
        msg.append("✓ 已在客户仓库 / 在途（为本批调过）：" + "、".join(f"{r['code']} {fmt_q(r['extra'])}" for r in done))
    files = []
    if moves:
        dest = unique_path(os.path.join(outdir_for(out),
                                        f"直邮备货调拨_{master}_{tag.replace('-', '')}批_{date.today().strftime('%Y%m%d')}.xlsx"))
        write_transfer(dest, moves, wh_loc, mso["stock_loc"], int_type,
                       f"{master} {tag} 下单 调入 {mso['stock_loc_name'].split('/')[0]}", rows,
                       ["PZN", "品名", "本批未发", "其他行未发", "客户仓库在手", "在途调入", "已为本批调过",
                        "待调", "WH 可用", "本表调拨", "建议补货"],
                       lambda r: [r["pzn"], r["name"], fmt_q(r["need"]), fmt_q(r["earlier"]), fmt_q(r["onhand"]),
                                  fmt_q(r["incoming"]), fmt_q(r["extra"]), fmt_q(r["gap"]), fmt_q(r["wh"]),
                                  fmt_q(r["move"]), fmt_q(r["short"]) or None])
        files.append(dest)
        msg.append(f"调拨导入表 {len(moves)} 行 / {fmt_q(sum(r['move'] for r in moves))} 件"
                   "（Internal Transfers 导入 → 检查可用量 → 验证）："
                   + "、".join(f"{r['code']} {fmt_q(r['move'])}" for r in moves))
    if buy:
        hist, open_po = po_history(od, {r["pid"] for r in buy})
        cut = (date.today() - timedelta(days=PO_WINDOW_DAYS)).isoformat()
        wb = Workbook()
        ws = wb.active
        ws.title = "补货"
        heads = ["PZN", "品名", "本批未发", "其他行未发", "客户仓库在手", "在途调入", "已为本批调过", "WH 可用", "本次调拨", "建议补货",
                 "最低价供应商", "净单价", "当时数量", "采购日期", "PO", "口径", "近一月其他供应商", "未到货 PO（不扣）"]
        ws.append(heads)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in buy:
            best, basis, others = cheapest(hist.get(r["pid"], []), cut)
            ws.append([r["pzn"], r["name"], fmt_q(r["need"]), fmt_q(r["earlier"]), fmt_q(r["onhand"]),
                       fmt_q(r["incoming"]), fmt_q(r["extra"]), fmt_q(r["wh"]), fmt_q(r["move"]), fmt_q(r["short"]),
                       best["vendor"] if best else "无采购记录", best["price"] if best else None,
                       fmt_q(best["qty"]) if best else None, best["date"] if best else None,
                       best["po"] if best else None, basis, "; ".join(others), "; ".join(open_po.get(r["pid"], []))])
            if basis != "近一月":
                for c in ws[ws.max_row]:
                    c.fill = WARN_FILL
            line = f"⚠ 补货 {r['pzn']} {r['code']}：{fmt_q(r['short'])} 件；"
            line += (f"{'近一月' if basis == '近一月' else '历史最近一次'}最低 {best['vendor']} {best['price']:.2f}"
                     f"（{fmt_q(best['qty'])} 件，{best['date']}，{best['po']}）") if best else "没有任何采购记录"
            if open_po.get(r["pid"]):
                line += f"；未到货 PO {len(open_po[r['pid']])} 笔（只列不扣，见表）"
            msg.append(line)
        for i, w in enumerate((11, 40, 9, 9, 11, 9, 11, 9, 9, 9, 26, 9, 9, 11, 9, 7, 40, 50)):
            ws.column_dimensions[chr(65 + i)].width = w
        dest = unique_path(os.path.join(outdir_for(out), f"直邮补货清单_{master}_{tag.replace('-', '')}批_{date.today().strftime('%Y%m%d')}.xlsx"))
        wb.save(dest)
        files.append(dest)
    for pid, ps in inc_picks.items():
        if pid in batch_need:
            msg.append(f"⚠ {info[pid]['code']}：已有未完成的调入 {', '.join(sorted(ps))}，已算进在途，别重复导入")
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
    conf = packing_conf()
    od = connect()
    mso, batches = load_master(od, master)
    daily, _, _ = load_children(od, master)
    dup = [s["name"] for s in daily if s["ship_date"] == ship_date.isoformat()]
    if dup:
        raise StopError(f"{ship_date} 的发货 SO 已经有了：{', '.join(dup)}（未取消）。重复导入会重复出库开票；"
                        "确要重出，先在 Odoo 取消旧单")
    consumed = consumed_by_product(daily)
    _, avail = stock_available(od, mso["stock_loc"])
    lines, rows, stops, warns = plan_daily(ship_qty, batches, consumed, avail)
    if stops:
        raise StopError("\n  " + "\n  ".join(stops))
    ref = daily_ref(master, ship_date, parcels)
    name = daily_name(ship_date, parcels)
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
    msg = [f"单号：{name}    Customer Reference：{ref}",
           f"{len(ship_qty)} 个产品 {pieces} 件、{parcels} 个包裹；导入表 {len(lines)} 行，未税合计 {total:.2f}"
           f"（货 {goods:.2f} + 包裹费 {parcels} × {conf['base']:.2f}）",
           "包裹费按基础价；月初跑 month：上月超过阈值就出差额 SO。"]
    msg += [f"⚠ {w}" for w in warns]
    today = defaultdict(float)
    for l in lines:
        if l["product"] != pk["id"]:
            today[l["product"]] += l["qty"]
    gfiles, gmsg = gap_output(od, mso, batches, daily, dict(today), out, f"{name}",
                              f"{name} 调入 {mso['stock_loc_name'].split('/')[0]}")
    cn = update_names(master, [path])
    rdest, rmsg = write_customer_report(master, batches, daily, dict(today), ship_date.isoformat(), out, cn)
    return [dest] + gfiles + [rdest], msg + ["—— 库存 ——"] + gmsg + ["—— 给客户 ——"] + rmsg


# --------------------------------------------------------------------------
# month
# --------------------------------------------------------------------------
def cmd_month(ym, master, out):
    """上月包裹费差额（ISSUES [直邮代发] K）：每日 SO 已按基础价收；超过阈值 → 差额 SO（负数），否则不出。"""
    if not re.fullmatch(r"\d{4}-\d{2}", ym):
        raise InputError(f"月份写成 YYYY-MM（如 2026-12），收到「{ym}」")
    conf = packing_conf()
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
    if not adj:
        msg.append(f"✓ 没超过 {conf['tier']} 单，每日已按基础价 {conf['base']:.2f} 收齐，不用出差额 SO")
        return [], msg + [f"⚠ {w}" for w in warns]
    ref = month_ref(master, ym, parcels)
    name = month_name(ym)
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
            base = packing_conf()["base"]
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
    """每产品一组：各批（单价 / 订 / FIFO 已发 / 剩）+ 小计（应剩 vs 在手、单价核对）。→ (行, 提示)。"""
    rem, over = fifo_remaining(batches, consumed)
    rows, warns, seen = [], [], []
    for b in batches:
        if b["product_id"] not in seen:
            seen.append(b["product_id"])
    for pid in seen:
        bs = [b for b in batches if b["product_id"] == pid]
        for b in bs:
            rows.append([bs[0]["pzn"], b["name"].strip(), b["price"], fmt_q(b["qty"]),
                         fmt_q(b["qty"] - rem[b["line_id"]]), fmt_q(rem[b["line_id"]]), None, ""])
        ordered = sum(b["qty"] for b in bs)
        sent = consumed.get(pid, 0)
        left = ordered - sent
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
        rows.append([bs[0]["pzn"], "小计", None, fmt_q(ordered), fmt_q(sent), fmt_q(left), fmt_q(oh), flag])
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
        conf = packing_conf()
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
    sheets = [("结余", ["PZN", "品名 / 主单批", "单价", "订货", "已发", "剩余", f"{mso['stock_loc_name']} 在手", "提示"],
               bal_rows, 7),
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
    ordered = sum(b["qty"] for b in batches)
    sent = sum(consumed.values())
    msg = [f"主单 {master}：订货 {fmt_q(ordered)} 件，每日 SO {len(daily)} 张已发 {fmt_q(sent)} 件，"
           f"应剩 {fmt_q(ordered - sent)} 件；包裹费差额 SO {len(monthly)} 张"]
    msg += [f"⚠ {w}" for w in warns] or ["✓ 结余、单价、每日 SO 与包裹费都对得上"]
    return [dest], msg, 0


# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description="直邮代发：每日发货 SO / 月度包裹费差额 SO 导入表 + 只读核对与台账（只读 Odoo）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("so", help="每日发货表 → 当日发货 SO 导入表（单价按主单先进先出）")
    a.add_argument("shipments", help="仓库的每日发货表 .xlsx（一行一包裹 / 一包多品占多行）")
    a.add_argument("--date", help="发货日 YYYY-MM-DD（默认今天）")
    b = sub.add_parser("month", help="上月包裹超过阈值 → 包裹费差额 SO 导入表（负数）；没超不出")
    b.add_argument("month", help="YYYY-MM")
    rp = sub.add_parser("report", help="给客户的库存表：剩余 = 主单下单 − 每日发货 SO 件数（不含内部库存状态）")
    rp.add_argument("--sheet", nargs="*", default=[], help="发货表（可多份），只用来补中文品名对照")
    st = sub.add_parser("stock", help="主单加了客户新订单后：只算这一批 → 调拨导入表（WH 够）+ 补货清单（近一月最低价供应商）")
    st.add_argument("--batch", help="批次 MM-DD，对应主单上「N月N日下单」注释行（默认最后一个）")
    r = sub.add_parser("ready", help="确认前只读查：客户仓库够不够这张每日 SO；有缺口顺带出调拨导入表")
    r.add_argument("so", help="每日 SO 号，如 LX20261211-47")
    r.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
    c = sub.add_parser("check", help="只读核对一张每日 / 月度 SO：已确认、出库、开票都对")
    c.add_argument("so", help="SO 号，如 S04215")
    d = sub.add_parser("ledger", help="结余台账：主单 − 每日 SO = 应剩，对仓库在手；每日 SO 与包裹费状态")
    for p in (a, b, d, st, rp):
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
        elif args.cmd == "month":
            files, lines = cmd_month(args.month, args.master, args.out)
        elif args.cmd == "report":
            files, lines = cmd_report(args.master, args.sheet, args.out)
        elif args.cmd == "stock":
            files, lines = cmd_stock(args.master, args.out, args.batch)
        elif args.cmd == "ready":
            files, lines = cmd_ready(args.so, args.out)
        elif args.cmd == "check":
            files, lines, code = cmd_check(args.so)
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
