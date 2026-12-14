# -*- coding: utf-8 -*-
"""直营+健康 待发货明细表 → 内部决策表（期望价 / 库存缺口 / 供应商是否满足 / 待寻源）。

用法：
    python -m procure.direct_health <待发货明细表.xlsx> [--months 3] [-o 输出目录]
    python -m procure.direct_health <表.xlsx> --no-odoo        # 只算期望价与核对，不连 Odoo
    python -m procure.direct_health <表.xlsx> --pick 01234567=XXX_01234567     # PZN 多命中时指定

做什么（ISSUES [直营+健康] A，2026-12-14 用户定口径）：
  - **不改客户原表**，另出一份内部表 `直营健康决策-<原表名>.xlsx`。
  - 每张客户单行算期望价（客户能接受的最高采购价，公式与用户在原表手加的 S 列一致）：
        平台裸价 J = 订单价 H × net_rate[渠道]
        期望价   S = ROUNDDOWN(exp_k × (J × (1 − fee_rate) − 头程运费 N − H × min_margin), 2)
    产品级取同品各单里最严（最低）的一个。
  - 利润率按原表公式重算：(J − 成本 ÷ cost_div − N − J × fee_rate) ÷ H，≥ min_margin 才算达标。
  - 这些参数是客户商业条款（2026-12-14 用户确认固定），**只写在本机 config.py 的
    `DIRECT_HEALTH_TERMS`，不进 git**（公开库）；缺了就停。格式见 config.example.py。
    **缺成本不当达标**（原表 M = 0 时会显示 80%+ 判达标）。
  - Odoo 只读：在手 qty_available + 未入库 PO（排除 config 里的技术性供应商）→ 缺口；
    近 --months 个月各供应商去税净价（套件按 BoM 折到基础品），逐家比期望价，
    推荐「最近一次净价 ≤ 期望价」里最便宜的一家；有缺口且一家都不满足的进「待寻源」。
    不扣他单占用（用户定）。寻源只看 ERP 历史供应商。

原表里会骗人的地方，这里都显式处理（见 ISSUES 同条「原表里会骗人的地方」与 2026-12-14 记录）：
  1. 「利润率是否达标」列 1 = 不达标，语义反了 → 本表写「达标 / 不达标 / 缺成本」文字。
  2. 成本空 → 原表当 0 → 假达标 → 本表标「缺成本」。
  3. 汇总表「实际采购价」被下拉填充带下来（12-11 版连续 6 行同一个价）→
     连续 ≥ 3 行同值时，除第一行外都当「疑似下拉误填」，按缺成本处理并 ⚠。
  4. 汇总的 SUMIF 需求数与分表逐行合计不一致 → 「核对」sheet 列出。
"""
import argparse
import math
import os
import re
import sys
from collections import defaultdict
from datetime import date, timedelta

import openpyxl
import pandas as pd
from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from common import localconf  # noqa: E402
from common.errors import StopError  # noqa: E402
from common.log import say  # noqa: E402
from common.po import _po_base_sku  # noqa: E402
from common.pzn import norm_pzn  # noqa: E402
from common.vendor import short_vendor  # noqa: E402
from common.xlsx import style_sheet, unique_path, write_df  # noqa: E402

# ---- 客户商业条款：只在本机 config.py（DIRECT_HEALTH_TERMS），不进 git ----
TERMS_CONF = "DIRECT_HEALTH_TERMS"
TERMS_KEYS = ("net_rate", "cost_div", "fee_rate", "min_margin", "exp_k")
CHANNELS = ("健康", "直营", "保税")
TERMS = None


def set_terms(t):
    """校验并装载条款。net_rate = {渠道: 订单价 → 平台裸价系数}；其余见模块 docstring。"""
    global TERMS
    try:
        nr = {ch: float(t["net_rate"][ch]) for ch in t["net_rate"]}
        TERMS = dict(net_rate=nr, **{k: float(t[k]) for k in TERMS_KEYS[1:]})
    except (KeyError, TypeError, ValueError):
        raise StopError(f"config.py 里缺 {TERMS_CONF}（直营+健康 利润条款）或格式不对。加一段：\n"
                        f'  {TERMS_CONF} = {{"net_rate": {{"健康": <系数>, "直营": <系数>, "保税": <系数>}}, '
                        '"cost_div": <成本除数>, "fee_rate": <平台费率>, "min_margin": <利润率门槛>, '
                        '"exp_k": <期望价系数>}')
    return TERMS


def load_terms():
    from common import localconf
    return set_terms(localconf.get(TERMS_CONF) or {})


def _rate(channel):
    if channel not in TERMS["net_rate"]:
        raise StopError(f"{TERMS_CONF}.net_rate 里没有渠道「{channel}」的系数。")
    return TERMS["net_rate"][channel]

SUMMARY_SHEET = "需求汇总-HK"
ORDER_PREFIX = "采购订单-"
DRAG_RUN = 3             # 连续几行同一成本算疑似下拉

# 分表列名（兼容「头成运费」笔误与「头程运费」）
COL_ALIASES = {
    "pzn": ["条形码"], "name": ["商品名称"], "qty": ["订购数量"], "price": ["订单价格"],
    "freight": ["头成运费", "头程运费"], "po": ["采购单号"], "date": ["建单日期"],
    "remark": ["备注"], "expiry": ["效期"], "flag": ["利润率是否达标"],
}


# --------------------------------------------------------------------------
# 读表（纯函数，可单测）
# --------------------------------------------------------------------------
def channel_of(sheet_name):
    for ch in ("保税", "健康", "直营"):          # 「健康-保税」类先认保税（CHANNELS 顺序不同，别合并）
        if ch in sheet_name:
            return ch
    return None


def _header_map(header):
    out = {}
    for key, names in COL_ALIASES.items():
        for i, h in enumerate(header):
            if isinstance(h, str) and h.strip() in names:
                out[key] = i
                break
    return out


def _num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def read_orders(wb_raw, wb_val):
    """各 `采购订单-*` 分表 → 订单行列表。H/G/N 取原值，「利润率是否达标」取缓存值（原表判定，仅核对用）。"""
    rows, skipped = [], []
    for name in wb_raw.sheetnames:
        if not name.startswith(ORDER_PREFIX):
            continue
        ch = channel_of(name)
        if ch is None:
            raise StopError(f"分表「{name}」认不出是健康 / 直营 / 保税，不知道裸价系数用哪个。")
        ws, wv = wb_raw[name], wb_val[name]
        header = [c.value for c in ws[1]]
        cm = _header_map(header)
        miss = [k for k in ("pzn", "qty", "price") if k not in cm]
        if miss:
            raise StopError(f"分表「{name}」缺列：{[COL_ALIASES[k][0] for k in miss]}")
        for r in range(2, ws.max_row + 1):
            get = lambda k, src=ws: src.cell(r, cm[k] + 1).value if k in cm else None  # noqa: E731
            raw_pzn = get("pzn")
            if raw_pzn in (None, ""):
                continue
            pzn = norm_pzn(raw_pzn)
            qty, price = _num(get("qty")), _num(get("price"))
            if pzn is None or qty is None or price is None:
                skipped.append(f"{name} 第 {r} 行（{raw_pzn}）")
                continue
            rows.append({
                "sheet": name, "row": r, "channel": ch, "pzn": pzn, "raw_pzn": str(raw_pzn).strip(),
                "name": str(get("name") or "").strip(), "qty": qty, "price": price,
                "freight": _num(get("freight")) or 0.0, "po": str(get("po") or "").strip(),
                "date": str(get("date") or "")[:10], "remark": str(get("remark") or "").strip(),
                "expiry": str(get("expiry") or "").strip(),
                "orig_flag": get("flag", wv),
            })
    if not rows:
        raise StopError(f"表里没有 `{ORDER_PREFIX}*` 分表的订单行。")
    return rows, skipped


def read_summary(wb_raw, wb_val):
    """需求汇总 → {pzn: {name, cost, cost_raw, drag, status, advice, sum_by_ch}}。

    表头两行：第 1 行大类（条形码 / 商品名称 / 订单需求数量 / … / Anna填写），
    第 2 行细分（健康 / 直营 / 实际采购价 / 处理意见）。成本列认第 2 行的「实际采购价」。
    """
    if SUMMARY_SHEET not in wb_raw.sheetnames:
        return {}, []
    ws, wv = wb_raw[SUMMARY_SHEET], wb_val[SUMMARY_SHEET]
    h1 = [c.value for c in ws[1]]
    h2 = [c.value for c in ws[2]]

    def find(row, label):
        for i, h in enumerate(row):
            if isinstance(h, str) and h.strip() == label:
                return i
        return None

    c_pzn, c_name = find(h1, "条形码"), find(h1, "商品名称")
    c_cost, c_adv = find(h2, "实际采购价"), find(h2, "处理意见")
    c_dem = find(h1, "订单需求数量")
    if c_pzn is None or c_cost is None:
        raise StopError(f"「{SUMMARY_SHEET}」找不到「条形码」或「实际采购价」列（表头两行）。")
    # 状态列：总需求右边、Anna填写左边那一列（原表 F，表头空）；保守起见只在它表头为空时用
    c_total = find(h1, "总需求")
    c_status = c_total + 1 if c_total is not None and c_total + 1 < c_cost and not h1[c_total + 1] else None
    dem_cols = {}
    if c_dem is not None:
        for i in range(c_dem, (c_total if c_total is not None else c_dem + 2)):
            ch = channel_of(str(h2[i] or ""))
            if ch:
                dem_cols[ch] = i

    out, order = {}, []
    for r in range(3, ws.max_row + 1):
        raw = ws.cell(r, c_pzn + 1).value
        pzn = norm_pzn(raw) if raw not in (None, "") else None
        if not pzn:
            continue
        cv = lambda c: ws.cell(r, c + 1).value if c is not None else None  # noqa: E731
        out[pzn] = {
            "name": str(cv(c_name) or "").strip(), "cost_raw": _num(cv(c_cost)), "row": r,
            "status": str(cv(c_status) or "").strip(), "advice": str(cv(c_adv) or "").strip(),
            "sum_by_ch": {ch: _num(wv.cell(r, i + 1).value) for ch, i in dem_cols.items()},
        }
        order.append(pzn)
    mark_drag(out, order)
    return out, order


def mark_drag(summary, order, run=DRAG_RUN):
    """连续 ≥ run 行成本相同 → 除第一行外标 drag=True，cost 置空（当缺成本）。其余 cost = cost_raw。"""
    i = 0
    while i < len(order):
        j = i
        v = summary[order[i]]["cost_raw"]
        while j + 1 < len(order) and v is not None and summary[order[j + 1]]["cost_raw"] == v:
            j += 1
        for k in range(i, j + 1):
            s = summary[order[k]]
            s["drag"] = (j - i + 1 >= run) and k > i
            s["cost"] = None if s["drag"] else s["cost_raw"]
        i = j + 1


# --------------------------------------------------------------------------
# 计算（纯函数）
# --------------------------------------------------------------------------
def rounddown2(x):
    """Excel ROUNDDOWN(x, 2)：向零截断。先 round 到 1e-9 防 0.1+0.2 类浮点把 5.40 截成 5.39。"""
    v = round(x * 100, 6)
    return (math.floor(v) if v >= 0 else math.ceil(v)) / 100


def expected_price(price, freight, channel):
    t = TERMS
    j = price * _rate(channel)
    return rounddown2(t["exp_k"] * (j * (1 - t["fee_rate"]) - freight - price * t["min_margin"]))


def margin(price, freight, channel, cost):
    """利润率；cost 为 None 返回 None（缺成本，不判达标）。"""
    if cost is None:
        return None
    t = TERMS
    j = price * _rate(channel)
    return (j - cost / t["cost_div"] - freight - j * t["fee_rate"]) / price


def verdict(m):
    if m is None:
        return "缺成本"
    return "达标" if m >= TERMS["min_margin"] - 1e-12 else "不达标"


def enrich_lines(lines, summary):
    for l in lines:
        s = summary.get(l["pzn"], {})
        l["cost"] = s.get("cost")
        l["net"] = l["price"] * _rate(l["channel"])
        l["expected"] = expected_price(l["price"], l["freight"], l["channel"])
        l["margin"] = margin(l["price"], l["freight"], l["channel"], l["cost"])
        l["verdict"] = verdict(l["margin"])
        # 原表 Q：1 = 不达标、0 = 达标（语义反）。与本表判定不一致时标出来
        of = l.get("orig_flag")
        l["orig_verdict"] = {1: "不达标", 0: "达标"}.get(of if of in (0, 1) else None, "")
    return lines


def aggregate(lines, summary):
    """订单行 → 一行一品。期望价取最严那单；需求按渠道分列。"""
    prods = {}
    for l in lines:
        p = prods.setdefault(l["pzn"], {"pzn": l["pzn"], "names": [], "dem": defaultdict(float),
                                        "lines": []})
        p["names"].append(l["name"])
        p["dem"][l["channel"]] += l["qty"]
        p["lines"].append(l)
    for pzn, p in prods.items():
        s = summary.get(pzn, {})
        p["name"] = s.get("name") or p["names"][0]
        strict = min(p["lines"], key=lambda l: l["expected"])
        p["expected"], p["expected_from"] = strict["expected"], f"{strict['channel']} {strict['po']}"
        p["cost"], p["drag"] = s.get("cost"), s.get("drag", False)
        p["cost_raw"] = s.get("cost_raw")
        ms = [l["margin"] for l in p["lines"] if l["margin"] is not None]
        p["min_margin"] = min(ms) if ms else None
        p["verdict"] = verdict(p["min_margin"])
        p["status"], p["advice"] = s.get("status", ""), s.get("advice", "")
        p["total"] = sum(p["dem"].values())
    return prods


def reconcile(prods, summary):
    """汇总表 SUMIF 结果 vs 分表逐行合计；汇总有、分表没有的品也列出。"""
    out = []
    for pzn, s in summary.items():
        p = prods.get(pzn)
        for ch, v in s.get("sum_by_ch", {}).items():
            mine = p["dem"].get(ch, 0.0) if p else 0.0
            if v is not None and abs(v - mine) > 1e-9:
                out.append({"PZN": pzn, "品名": s["name"], "项目": f"{ch}需求",
                            "汇总表": v, "分表合计": mine, "说明": "汇总 SUMIF 与分表逐行合计不一致"})
        if s.get("drag"):
            out.append({"PZN": pzn, "品名": s["name"], "项目": "实际采购价", "汇总表": s["cost_raw"],
                        "分表合计": None, "说明": f"与上一行连续同值（≥{DRAG_RUN} 行），疑似下拉误填，按缺成本处理"})
        elif s.get("cost_raw") is None and p:
            out.append({"PZN": pzn, "品名": s["name"], "项目": "实际采购价", "汇总表": None,
                        "分表合计": None, "说明": "未填，原表按 0 算会显示假达标"})
    for pzn, p in prods.items():
        if pzn not in summary:
            out.append({"PZN": pzn, "品名": p["name"], "项目": "汇总行", "汇总表": None,
                        "分表合计": p["total"], "说明": "分表有、汇总表没有这个品"})
    for p in prods.values():
        for l in p["lines"]:
            if l["orig_verdict"] and l["orig_verdict"] != l["verdict"]:
                out.append({"PZN": p["pzn"], "品名": p["name"], "项目": f"{l['sheet']} 第 {l['row']} 行",
                            "汇总表": f"原表：{l['orig_verdict']}", "分表合计": f"本表：{l['verdict']}",
                            "说明": "原表判定与本表不同（多半是成本空 / 疑似下拉）"})
    return out


def vendor_offers(purchases, expected):
    """某品的采购行 [{date, vendor, net, qty, po}] → 每家一行，按最近净价升序。"""
    per = defaultdict(list)
    for r in purchases:
        per[r["vendor"]].append(r)
    out = []
    for v, rs in per.items():
        rs.sort(key=lambda r: r["date"])
        last = rs[-1]
        out.append({"vendor": v, "short": short_vendor(v), "n": len(rs), "date": last["date"][:10],
                    "last_net": last["net"], "min_net": min(r["net"] for r in rs), "po": last["po"],
                    "ok": last["net"] <= expected + 1e-9})
    out.sort(key=lambda o: o["last_net"])
    return out


# --------------------------------------------------------------------------
# Odoo（只读）
# --------------------------------------------------------------------------
def resolve_products(od, pzns, pick=None):
    """PZN → 基础品 id。多命中先排除渠道 / 组合装副本（同 PO 导入口径），仍多个或 0 个则记 problem，
    不猜（PZN 是唯一键，不按品名兜底）；`pick` = {PZN: Internal Reference} 由用户指定。"""
    pick = pick or {}
    prods = od.search_read_all("product.product", [("pzn", "in", sorted(pzns))],
                               ["id", "pzn", "default_code", "name", "active"])
    hits = defaultdict(list)
    for p in prods:
        k = norm_pzn(p["pzn"]) or str(p["pzn"]).zfill(8)
        hits[k].append(p)
    out, problems = {}, {}
    for z in pzns:
        hs = hits.get(z, [])
        base = [h for h in hs if _po_base_sku((h["default_code"] or "").strip()) == (h["default_code"] or "").strip()]
        act = [h for h in base if h["active"]] or base
        if z in pick:
            act = [h for h in hs if (h["default_code"] or "").strip() == pick[z]]
            if len(act) != 1:
                raise StopError(f"--pick {z}={pick[z]}：该 PZN 的命中里没有这个 Internal Reference "
                                f"{[h['default_code'] for h in hs]}")
        if len(act) == 1:
            out[z] = act[0]
        else:
            problems[z] = "Odoo 找不到该 PZN" if not hs else \
                f"基础品 {len(act)} 个：" + "、".join(h["default_code"] or str(h["id"]) for h in act) + \
                f"，用 --pick {z}=<Internal Reference> 指定"
    return out, problems


def pull_odoo(pzns, months, pick=None):
    from common.odoo_query import (connect, pull_in_transit, pull_kit_map, pull_purchases,
                                   pull_qty_available, resolve_excluded_vendors)
    od = connect()
    say("· 按 PZN 找产品")
    pmap, problems = resolve_products(od, pzns, pick)
    say(f"  {len(pmap)}/{len(pzns)} 个 PZN 唯一对上基础品" + (f"，{len(problems)} 个没对上" if problems else ""))
    pids = {p["id"] for p in pmap.values()}
    say("· 在手 / 在途")
    onhand = pull_qty_available(od, pids) if pids else {}
    excl = resolve_excluded_vendors(od, localconf.get("ODOO_EXCLUDE_VENDORS", []) or [])
    inc, _ = pull_in_transit(od, excl)
    say(f"· 近 {months} 个月采购（去税净价，套件折基础品）")
    kit_map = pull_kit_map(od)
    today = date.today()
    since = (today - timedelta(days=30 * months)).isoformat()
    po_lines = pull_purchases(od, since, today.isoformat(), excl, kit_map)
    res = {}
    for z, p in pmap.items():
        res[z] = {"pid": p["id"], "code": p["default_code"] or "", "onhand": onhand.get(p["id"], 0.0),
                  "incoming": inc.get(p["id"], 0.0), "purchases": po_lines.get(p["id"], [])}
    return res, problems


# --------------------------------------------------------------------------
# 出表
# --------------------------------------------------------------------------
def _r2(x):
    return None if x is None else round(x, 2)


def _pct(x):
    return None if x is None else round(x * 100, 1)


def build_frames(prods, lines, recon, odoo, problems, months):
    main, quotes, source = [], [], []
    for pzn, p in sorted(prods.items(), key=lambda kv: (kv[1]["verdict"] == "达标", kv[0])):
        o = (odoo or {}).get(pzn)
        offers = vendor_offers(o["purchases"], p["expected"]) if o else []
        ok = [x for x in offers if x["ok"]]
        best = ok[0] if ok else None
        low = offers[0] if offers else None
        gap = None
        if o:
            gap = max(0.0, p["total"] - o["onhand"] - o["incoming"])
        warn = []
        if p["drag"]:
            warn.append(f"汇总采购价 {p['cost_raw']} 疑似下拉误填")
        if odoo is not None and pzn in problems:
            warn.append(problems[pzn])
        if o and not offers:
            warn.append(f"近 {months} 个月无采购记录")
        main.append({
            "PZN": pzn, "品名": p["name"], "健康需求": p["dem"].get("健康", 0) or None,
            "直营需求": (p["dem"].get("直营", 0) + p["dem"].get("保税", 0)) or None, "总需求": p["total"],
            "在手": o and o["onhand"], "在途": o and o["incoming"], "缺口": gap,
            "期望价(最严)": p["expected"], "最严单": p["expected_from"],
            "实际采购价": p["cost"], "采购价−期望价": _r2(p["cost"] - p["expected"]) if p["cost"] is not None else None,
            "最低利润率%": _pct(p["min_margin"]), "判定": p["verdict"],
            f"近{months}月最低净价": _r2(low["last_net"]) if low else None,
            "最低价供应商": low["short"] if low else None,
            "满足期望价供应商": best["short"] if best else ("无" if o else None),
            "该家净价": _r2(best["last_net"]) if best else None,
            "客户状态": p["status"] or None, "处理意见": p["advice"] or None,
            "⚠": "；".join(warn) or None,
        })
        for x in offers:
            quotes.append({"PZN": pzn, "品名": p["name"], "期望价": p["expected"], "供应商": x["short"],
                           "次数": x["n"], "最近日期": x["date"], "最近净价": _r2(x["last_net"]),
                           "窗口最低净价": _r2(x["min_net"]), "最近 PO": x["po"],
                           "满足": "✓" if x["ok"] else "", "超出期望": _r2(max(0, x["last_net"] - p["expected"]))})
        if o is not None and not best and gap:          # 库存够就不用再找货
            source.append({"PZN": pzn, "品名": p["name"], "总需求": p["total"], "缺口": gap,
                           "期望价": p["expected"], "当前最低净价": _r2(low["last_net"]) if low else None,
                           "最低价供应商": low["short"] if low else None,
                           "差额": _r2(low["last_net"] - p["expected"]) if low else None,
                           "客户状态": p["status"] or None, "处理意见": p["advice"] or None})
    detail = [{
        "渠道": l["channel"], "采购单号": l["po"], "建单日期": l["date"], "PZN": l["pzn"], "品名": l["name"],
        "订购数量": l["qty"], "订单价": l["price"], "平台裸价": _r2(l["net"]), "头程运费": l["freight"],
        "期望价": l["expected"], "实际采购价": l["cost"], "利润率%": _pct(l["margin"]), "判定": l["verdict"],
        "原表判定": l["orig_verdict"] or None, "效期": l["expiry"] or None, "备注": l["remark"] or None,
    } for l in lines]
    sheets = [("决策表", pd.DataFrame(main)), ("订单明细", pd.DataFrame(detail))]
    if odoo is not None:
        sheets += [("供应商报价", pd.DataFrame(quotes)), ("待寻源", pd.DataFrame(source))]
    sheets.append(("核对", pd.DataFrame(recon or [{"说明": "无差异"}])))
    return sheets


def write_book(path, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for name, df in sheets:
        ws = wb.create_sheet(name)
        if df.empty:
            ws.append(["（无）"])
            continue
        write_df(ws, df)
        style_sheet(ws, len(df.columns), left_cols=("品名", "处理意见", "备注", "说明", "⚠", "客户状态"))
        ws.freeze_panes = "C2"
    wb.save(path)


def run(path, months=3, outdir=None, use_odoo=True, pick=None):
    if TERMS is None:
        load_terms()
    say(f"· 读 {os.path.basename(path)}")
    wb_raw = openpyxl.load_workbook(path)
    wb_val = openpyxl.load_workbook(path, data_only=True)
    lines, skipped = read_orders(wb_raw, wb_val)
    summary, _ = read_summary(wb_raw, wb_val)
    enrich_lines(lines, summary)
    prods = aggregate(lines, summary)
    recon = reconcile(prods, summary)
    say(f"  订单行 {len(lines)} 条 / 产品 {len(prods)} 个"
        + (f"；跳过 {len(skipped)} 行（PZN / 数量 / 价格读不出）：{'、'.join(skipped[:5])}" if skipped else ""))
    odoo, problems = (pull_odoo(set(prods), months, pick) if use_odoo else (None, {}))
    sheets = build_frames(prods, lines, recon, odoo, problems, months)
    outdir = outdir or os.path.join("output", f"{date.today():%Y%m%d}")
    os.makedirs(outdir, exist_ok=True)
    stem = re.sub(r"\.xlsx$", "", os.path.basename(path), flags=re.I)
    out = unique_path(os.path.join(outdir, f"直营健康决策-{stem}.xlsx"))
    write_book(out, sheets)
    n = defaultdict(int)
    for p in prods.values():
        n[p["verdict"]] += 1
    say(f"\n✓ 已写出 {out}")
    say(f"  判定：达标 {n['达标']} / 不达标 {n['不达标']} / 缺成本 {n['缺成本']}；核对差异 {len(recon)} 条")
    if odoo is not None:
        src = dict(sheets)["待寻源"]
        say(f"  待寻源 {len(src)} 个（有缺口、且近 {months} 个月没有一家最近净价 ≤ 期望价）")
        for z, why in problems.items():
            say(f"  ⚠ {z}：{why}")
    return out, prods


def main(argv=None):
    ap = argparse.ArgumentParser(description="直营+健康 待发货明细表 → 期望价 / 库存缺口 / 待寻源 决策表")
    ap.add_argument("xlsx", help="客户的 直营+健康-待发货明细 表")
    ap.add_argument("--months", type=int, default=3, help="采购历史回溯月数（默认 3）")
    ap.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    ap.add_argument("--no-odoo", action="store_true", help="不连 Odoo，只算期望价 / 利润率 / 核对")
    ap.add_argument("--pick", action="append", default=[], metavar="PZN=编码",
                    help="PZN 命中多个基础品时指定用哪个 Internal Reference，可重复")
    a = ap.parse_args(argv)
    try:
        pick = {}
        for kv in a.pick:
            if "=" not in kv:
                raise StopError(f"--pick 要写成 PZN=Internal Reference：{kv}")
            k, v = kv.split("=", 1)
            pick[norm_pzn(k) or k.strip().zfill(8)] = v.strip()
        run(a.xlsx, a.months, a.outdir, not a.no_odoo, pick)
    except StopError as e:
        print(f"✗ {e}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
