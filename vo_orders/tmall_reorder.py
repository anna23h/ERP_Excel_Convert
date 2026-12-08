#!/usr/bin/env python3
"""仅补货预判：完整天猫导出 + 采购单导出 + Odoo 只读 → VO/GW 补货预判清单（ISSUES: [补货预判] E）。

不跑分流 / 拣货表+面单，也不要 ERP 订单导出：ERP 里的天猫订单本来就是从天猫拉的，
直接读天猫导出更新（天猫端已取消的单自然不在）。Anna 个人用，只有 CLI：

    python build_excel.py --reorder-only <完整天猫导出> --po <采购单导出>

口径（2026-12-08 用户定）：
  - 今日需求 = 履约单状态 ∈ {新订单, 商家已接单} 的订单行，数量 = 商品数量 − 已取消 − 已发货；
    店按 `履约仓库`（W43 = VO、W830 = GW；`平台店铺` 与 VO/GW 对不上，不能用）。
  - Odoo 里出库单已全部 done 的单剔除——On Hand 已扣过，再算会重复扣（天猫导出若在
    发货状态回传前下载，会有这种单）；部分 done 的单保留并 ⚠ 点名。Odoo 还没有 SO 的单照算。
  - ERP 导出的产品列（On Hand / Barcode / Name / Picking Name / FS / Supply Remark）
    从 Odoo product.product 按 Internal Reference 只读拉，拼成同列名的表，后面直接走
    build_excel.write_reorder（套件并入、待出库/在途、动态安全库存、采购画像同一套）。
  - 必须连 Odoo：连不上就报错停，不出一张不准的表。
"""
import os
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import step4_merge as s4  # noqa: E402

WAREHOUSE_CH = {"W43": "VO", "W830": "GW"}
TM_WAREHOUSE = "履约仓库"
TM_QTY, TM_CANCELLED, TM_SHIPPED = "商品数量", "已取消数量", "已发货数量"
SO_INFIX = "_TOF_"       # Odoo 里天猫单的 SO 名：VO_TOF_<系统履约单号>

# Odoo product.product 字段 → ERP 订单导出列名（build_reorder 认的名字）
PRODUCT_FIELDS = {
    "qty_available": s4.ERP_ONHAND,
    "barcode":       s4.ERP_BARCODE,
    "name":          "Order Lines/Product/Name",
    "description9":  s4.ERP_PICKING,             # 界面标签 Picking Name
    "ihtct_fs":      "Order Lines/Product/FS",
    "supply_remark": "Order Lines/Product/Supply Remark",
}


def live_lines(df):
    """天猫导出 → 活单订单行 DataFrame(Order Reference / Internal Reference / Quantity / _key)，
    外加 {未知履约仓库: 单数}。纯计算，便于单测。"""
    need = {s4.TM_KEY, s4.TM_STATUS, s4.TM_SKU, TM_QTY, TM_WAREHOUSE}
    miss = need - set(df.columns)
    if miss:
        raise ValueError(f"完整天猫导出缺少列: {sorted(miss)}")
    d = df[df[s4.TM_STATUS].isin(s4.LIVE_STATUSES)].copy()
    d["_ch"] = d[TM_WAREHOUSE].astype(str).str.strip().map(WAREHOUSE_CH)
    unknown = d[d["_ch"].isna()].drop_duplicates(s4.TM_KEY)[TM_WAREHOUSE].value_counts().to_dict()
    d = d[d["_ch"].notna()]
    key = d[s4.TM_KEY].astype(str).str.strip()
    qty = pd.to_numeric(d[TM_QTY], errors="coerce").fillna(0)
    for c in (TM_CANCELLED, TM_SHIPPED):
        if c in d:
            qty = qty - pd.to_numeric(d[c], errors="coerce").fillna(0)
    out = pd.DataFrame({
        s4.ERP_ORDER_REF: d["_ch"] + SO_INFIX + key,
        s4.ERP_INTERNAL:  d[s4.TM_SKU].astype(str).str.strip(),
        s4.ERP_QTY:       qty.clip(lower=0),
        "_key":           s4.last15(key),
    })
    out = out[(out[s4.ERP_QTY] > 0) & (out[s4.ERP_INTERNAL] != "")]
    return out.reset_index(drop=True), unknown


def shipped_split(states):
    """{SO 名: [出库单 state…]} → (全部 done 的 SO 名集合, 部分 done 的 SO 名集合)。
    cancel 的出库单不算；没有出库单的不算出过。纯计算，便于单测。"""
    full, part = set(), set()
    for ref, sts in states.items():
        sts = [s for s in sts if s != "cancel"]
        n = sum(s == "done" for s in sts)
        if n and n == len(sts):
            full.add(ref)
        elif n:
            part.add(ref)
    return full, part


def attach_products(lines, prods):
    """订单行 + {SKU: {Odoo 字段: 值}} → ERP 订单导出同列名的表。Odoo 的 False 写成空。"""
    df = lines.copy()
    for f, col in PRODUCT_FIELDS.items():
        vals = [(prods.get(k) or {}).get(f) for k in df[s4.ERP_INTERNAL]]
        if f == "qty_available":
            df[col] = pd.to_numeric(pd.Series(vals, index=df.index, dtype=object), errors="coerce")
        else:
            df[col] = ["" if v is None or v is False else str(v).strip() for v in vals]
    return df


def pull_odoo(lines, timeout=60):
    """Odoo 只读：SO 出库单状态 + 产品字段 → ({SO 名: [state…]}, {SKU: {字段: 值}}, 重码数)。"""
    from odoo_api.odoo_client import Odoo

    od = Odoo.connect(timeout=timeout, verbose=False)
    refs = sorted(lines[s4.ERP_ORDER_REF].unique())
    sos = od.search_read_all("sale.order", [("name", "in", refs)], ["name", "picking_ids"])
    pids = [p for so in sos for p in so["picking_ids"]]
    picks = {p["id"]: p for p in od.search_read_all(
        "stock.picking", [("id", "in", pids)], ["state", "picking_type_code"])} if pids else {}
    states = {so["name"]: [picks[i]["state"] for i in so["picking_ids"]
                           if i in picks and picks[i]["picking_type_code"] == "outgoing"]
              for so in sos}

    skus = sorted(lines[s4.ERP_INTERNAL].unique())
    prods, dup = {}, 0
    for p in od.search_read_all("product.product", [("default_code", "in", skus)],
                                ["default_code"] + list(PRODUCT_FIELDS)):
        if p["default_code"] in prods:          # 按 id 升序，同码取最早建档的(同 pending_moves)
            dup += 1
            continue
        prods[p["default_code"]] = p
    return states, prods, dup


def build_reorder_only(full_path, po_path, outdir="output", pull=None):
    """→ log 行列表。pull 供单测注入，缺省 = pull_odoo。连不上 Odoo 直接抛异常。"""
    import build_excel as B

    if not po_path:
        raise ValueError("仅补货模式需要采购单导出(--po)")
    os.makedirs(outdir, exist_ok=True)
    log = []
    lines, unknown = live_lines(s4._read_tmall_sheet(full_path))
    per_ch = (lines.drop_duplicates(s4.ERP_ORDER_REF)[s4.ERP_ORDER_REF]
              .str.split("_", n=1).str[0].value_counts().sort_index())
    log.append(f"天猫活单(新订单 + 商家已接单): {lines[s4.ERP_ORDER_REF].nunique()} 单"
               f"（{' / '.join(f'{c} {n}' for c, n in per_ch.items())}）/ {len(lines)} 行")
    if unknown:
        log.append("⚠ 履约仓库认不出、未计入: "
                   + ", ".join(f"{w} {n} 单" for w, n in unknown.items())
                   + f"（只认 {', '.join(f'{k}={v}' for k, v in WAREHOUSE_CH.items())}）")
    if lines.empty:
        log.append("补货预判清单: 0 SKU (天猫导出里没有活单)")
        return log

    states, prods, dup = (pull or pull_odoo)(lines)
    full, part = shipped_split(states)
    if full:
        lines = lines[~lines[s4.ERP_ORDER_REF].isin(full)]
        log.append(f"剔除 Odoo 出库单已 done 的 {len(full)} 单(在手已扣过；天猫导出可能早于发货回传)")
    if part:
        log.append(f"⚠ {len(part)} 单 Odoo 出库单部分 done，仍整单计入今日需求: "
                   + ", ".join(sorted(part)[:10]) + (" …" if len(part) > 10 else ""))
    no_so = set(lines[s4.ERP_ORDER_REF]) - set(states)
    log.append(f"今日需求: {lines[s4.ERP_ORDER_REF].nunique()} 单"
               + (f"（其中 {len(no_so)} 单 Odoo 还没有 SO，照算）" if no_so else ""))

    miss = sorted(set(lines[s4.ERP_INTERNAL]) - set(prods))
    if miss:
        log.append(f"⚠ {len(miss)} 个 SKU 在 Odoo 找不到(无在手/FS)，仍列入: "
                   + ", ".join(miss[:8]) + (" …" if len(miss) > 8 else ""))
    if dup:
        log.append(f"⚠ {dup} 个 Internal Reference 在 Odoo 有重码，取最早建档的")
    B.write_reorder(attach_products(lines, prods), po_path, outdir, log)
    return log
