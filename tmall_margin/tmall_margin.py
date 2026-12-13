"""天猫真实销售业绩 vs Odoo 采购成本（ISSUES: [天猫业绩] A / B）。

用法：
    python3 -m tmall_margin.tmall_margin <天猫履约单导出.xlsx> [更多导出 …] \\
        --start 2026-01-01 --end 2026-12-10 [-o 输出目录]

输入：天猫后台「履约单」导出（70 列，一行一个履约单 × SKU；可多份，跨份重复自动去重）。
Odoo 只读：credit note（退货）、VO_/GW_ 销售单（价格对比）、2026 采购单（成本）、产品与 phantom BoM。

固定口径（2026-12-12 用户定）：
  1. 天猫 `商品单价` = 天猫结给我们的供货价，EUR、不含税 = 真实售价；销售额 = `订单金额`。
     按 `店铺订单时间` 落在 [start, end] 取行。
  2. 退货 = 给天猫开的 credit note（out_refund，客户同 `return_intake.VENDOR_ID`，已过账，
     invoice_date 落在窗口内），单独成表。**只扣订单在天猫导出里的部分**（2026-12-12 抽查：导出只含
     「履约完成(已收货)」，ECMS 拦截退回的单本就不在里面，全扣会重复）：从 credit 的 ref / 说明里读 SCP，
     与导出对上的 (SCP, SKU) 按导出订单金额扣、该件数的采购成本冲回；真实销售额 = 销售额 − 扣减额。
  3. 采购成本 = 窗口内**全年采购加权均价**（Σ 小计 ÷ Σ 数量），每产品一个价；
     只认 purchase / done，剔除噪声供应商与 0 价行。窗口内没有采购 → 回落窗口前最近一次，标「历史」。
     套件按 phantom BoM 折到组件：单件成本 = Σ 组件均价 × 系数。
  4. 只算采购成本，不扣佣金 / 物流 / 包裹费。
  5. 另比天猫实际价 vs Odoo 销售单净价（`price_subtotal`，按 SCP + SKU 对行）。

产出：output/YYYYMMDD/天猫业绩_<start>_<end>_YYYYMMDD.xlsx
      output/YYYYMMDD/Odoo待调价_<start>_<end>_YYYYMMDD.xlsx（[天猫业绩] B：每 SKU 的 Odoo 现用价 vs 天猫最新价，
      只列有差额的；只放价格、不带成本 / 毛利，可直接转给维护导入价的人）
"""
import argparse
import datetime as dt
import os
import pickle
import re
import sys
from collections import defaultdict

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8")

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from common.vendor import is_noise_vendor  # noqa: E402
from common.xlsx import style_sheet, write_df, unique_path  # noqa: E402

TMALL_PARTNER_ID = 2092          # 同 return_intake.VENDOR_ID：天猫退货 credit 的客户
SO_PREFIXES = ("VO_TOF_", "GW_TOF_")
NEED_COLS = ["系统履约单号", "履约单状态", "平台店铺", "店铺订单号", "店铺订单时间", "SKU", "标题",
             "商品数量", "已取消数量", "商品单价", "订单金额"]
YELLOW = PatternFill("solid", fgColor="FFF2CC")


# ---------------------------------------------------------------- 1. 天猫导出
def load_tmall(paths, start, end):
    """→ (行 DataFrame, 说明列表)。跨份 (履约单号, SKU) 重复去重；按店铺订单时间截窗口。"""
    frames = []
    for p in paths:
        x = pd.read_excel(p, dtype=str)
        miss = [c for c in NEED_COLS if c not in x.columns]
        if miss:
            sys.exit(f"✗ {os.path.basename(p)} 缺列：{', '.join(miss)}（不是天猫履约单导出？）")
        x["_src"] = os.path.basename(p)
        frames.append(x[NEED_COLS + ["_src"]])
    a = pd.concat(frames, ignore_index=True)
    notes = [f"导出 {len(paths)} 份，共 {len(a)} 行"]
    for c in ("商品数量", "已取消数量", "商品单价", "订单金额"):
        a[c] = pd.to_numeric(a[c], errors="coerce").fillna(0.0)
    n0 = len(a)
    a = a.drop_duplicates(["系统履约单号", "SKU", "商品数量", "订单金额"])
    if n0 - len(a):
        notes.append(f"跨份重复 {n0 - len(a)} 行已去重")
    dup = a.duplicated(["系统履约单号", "SKU"], keep=False)
    if dup.any():
        notes.append(f"⚠ 同一履约单同一 SKU 有 {int(dup.sum())} 行数量 / 金额不同，均保留")
    a["下单时间"] = pd.to_datetime(a["店铺订单时间"], errors="coerce")
    inwin = (a["下单时间"] >= pd.Timestamp(start)) & (a["下单时间"] < pd.Timestamp(end) + pd.Timedelta(days=1))
    if (~inwin).sum():
        notes.append(f"窗口外 {int((~inwin).sum())} 行不计（{start} ~ {end}）")
    a = a[inwin].copy()
    bad = a["履约单状态"] != "履约完成(已收货)"
    if bad.any():
        notes.append(f"⚠ {int(bad.sum())} 行状态不是「履约完成(已收货)」，仍按导出计入：{a.loc[bad, '履约单状态'].unique().tolist()}")
    if (a["已取消数量"] > 0).any():
        notes.append(f"⚠ {int((a['已取消数量'] > 0).sum())} 行有已取消数量，件数按 商品数量 − 已取消数量")
    a["件数"] = a["商品数量"] - a["已取消数量"]
    mism = (a["订单金额"] - a["商品单价"] * a["商品数量"]).abs() > 0.011
    if mism.any():
        notes.append(f"⚠ {int(mism.sum())} 行 订单金额 ≠ 商品单价 × 数量，销售额按订单金额")
    a["月份"] = a["下单时间"].dt.strftime("%Y-%m")
    a["品牌"] = a["SKU"].str.split("_").str[0]
    return a, notes


# ---------------------------------------------------------------- 2. Odoo 只读
def pull_odoo(skus, scps, start, end):
    from odoo_api.odoo_client import Odoo, m2o_id
    from common.odoo_query import pull_kit_map

    od = Odoo.connect(verbose=False)
    D = {}
    # 产品：SKU = Internal Reference，重码取最早建档
    prods = od.search_read_all("product.product", [("default_code", "in", sorted(skus))],
                               ["default_code", "name"])
    pid_of = {}
    for p in prods:
        pid_of.setdefault(p["default_code"], p["id"])
    D["pid_of"] = pid_of
    D["kit_map"] = pull_kit_map(od)

    # 退货 credit（含行）
    mv = od.search_read_all("account.move", [("move_type", "=", "out_refund"), ("partner_id", "=", TMALL_PARTNER_ID),
                                             ("state", "=", "posted"), ("invoice_date", ">=", start),
                                             ("invoice_date", "<=", end)],
                            ["name", "invoice_date", "amount_untaxed", "ref", "payment_reference", "invoice_origin", "narration"])
    D["credits"] = mv
    D["credit_lines"] = od.search_read_all(
        "account.move.line", [("move_id", "in", [m["id"] for m in mv]), ("exclude_from_invoice_tab", "=", False),
                              ("display_type", "=", False)],
        ["move_id", "product_id", "quantity", "price_subtotal"]) if mv else []

    # 采购行：窗口内 + 窗口前（回落「历史」用）
    pol = od.search_read_all(
        "purchase.order.line", [("order_id.state", "in", ["purchase", "done"]), ("display_type", "=", False),
                                ("date_order", "<", (dt.date.fromisoformat(end) + dt.timedelta(days=1)).isoformat())],
        ["order_id", "product_id", "product_qty", "price_unit", "price_subtotal", "partner_id", "date_order"])
    D["po_lines"] = [dict(pid=m2o_id(l["product_id"]), po=l["order_id"][1].split(" ")[0], qty=l["product_qty"] or 0,
                          price=l["price_unit"] or 0, sub=l["price_subtotal"] or 0, date=l["date_order"][:10],
                          vendor=l["partner_id"][1] if l["partner_id"] else "")
                     for l in pol if l["product_id"]]

    # Odoo 销售单（VO_ / GW_ + SCP）
    dom = [("order_id.date_order", ">=", (dt.date.fromisoformat(start) - dt.timedelta(days=10)).isoformat()),
           ("display_type", "=", False), "|"] + [("order_id.name", "=like", p + "SCP%") for p in SO_PREFIXES]
    sol = od.search_read_all("sale.order.line", dom,
                             ["order_id", "product_id", "product_uom_qty", "price_subtotal", "state"])
    D["so_lines"] = [dict(so=l["order_id"][1], scp=l["order_id"][1].split("_", 2)[-1], pid=m2o_id(l["product_id"]),
                          qty=l["product_uom_qty"] or 0, sub=l["price_subtotal"] or 0, state=l["state"])
                     for l in sol if l["product_id"]]
    # 产品代码 / 名称（credit、SO、组件里出现的）
    need = {l["pid"] for l in D["so_lines"]} | {m2o_id(l["product_id"]) for l in D["credit_lines"] if l["product_id"]}
    need |= {c for comps in D["kit_map"].values() for c, _ in comps} | set(pid_of.values())
    code = {}
    ids = sorted(need)
    for i in range(0, len(ids), 1000):
        for r in od.execute("product.product", "read", [ids[i:i + 1000], ["default_code", "name"]]):
            code[r["id"]] = ((r.get("default_code") or "").strip(), (r.get("name") or "").strip())
    D["code"] = code
    return D


# ---------------------------------------------------------------- 3. 成本
def unit_costs(po_lines, start):
    """→ {基础品 pid: dict(均价, 来源, 笔数, 采购量, 最低, 最高)}。窗口内加权均价；没有则窗口前最近一次（历史）。"""
    win, hist = defaultdict(list), {}
    for l in po_lines:
        if is_noise_vendor(l["vendor"]) or l["price"] <= 0 or l["qty"] <= 0:
            continue
        if l["date"] >= start:
            win[l["pid"]].append(l)
        elif l["pid"] not in hist or l["date"] > hist[l["pid"]]["date"]:
            hist[l["pid"]] = l
    out = {}
    for pid, ls in win.items():
        q = sum(l["qty"] for l in ls)
        out[pid] = dict(均价=sum(l["sub"] for l in ls) / q, 来源="窗口内均价", 笔数=len(ls), 采购量=q,
                       最低=min(l["price"] for l in ls), 最高=max(l["price"] for l in ls))
    for pid, l in hist.items():
        if pid not in out:
            out[pid] = dict(均价=l["sub"] / l["qty"], 来源=f"历史 {l['date']} {l['po']}", 笔数=1, 采购量=l["qty"],
                           最低=l["price"], 最高=l["price"])
    return out


def sku_cost(pid, kit_map, costs):
    """SKU 产品 → (单件成本 或 None, 来源说明, 缺价组件代码列表)。套件按 BoM 折。"""
    comps = kit_map.get(pid) or [(pid, 1.0)]
    total, srcs, miss = 0.0, set(), []
    for c, k in comps:
        cc = costs.get(c)
        if cc is None:
            miss.append(c)
            continue
        total += cc["均价"] * k
        srcs.add("历史" if cc["来源"].startswith("历史") else "窗口内")
    if miss:
        return None, "无采购记录", miss
    src = "历史" if srcs == {"历史"} else ("部分组件历史" if "历史" in srcs else "窗口内均价")
    return total, src, []


# ---------------------------------------------------------------- 4. 汇总
B2B_ORIGIN = re.compile(r"^\s*S\d")


def split_credits(credits):
    """→ (计入的 credit, 剔除的 credit)。同一客户也有 B2B 销售单（S 开头），冲销那些发票的 credit
    不是天猫店铺退货，剔除（2026-12-12 实查有两张，单号见私有 ISSUES [天猫业绩] A）。"""
    keep, drop = [], []
    for m in credits:
        (drop if B2B_ORIGIN.match(m.get("invoice_origin") or "") else keep).append(m)
    return keep, drop


def ratio(a, b):
    return round(a / b, 4) if b else None


def day_mode(df, col):
    """df 已限定为某 SKU 某一天的行：取 col 出现行数最多的值，同数取当天较晚出现的。"""
    g = df.groupby(col)["下单时间"].agg(["size", "max"]).sort_values(["size", "max"], ascending=False)
    return g.index[0]


def reprice_list(a, sk, end, days=30):
    """[天猫业绩] B：每 SKU 的 Odoo 现用价 vs 天猫最新价，只留有差额的。

    天猫最新价 = 该 SKU 最后一个有销售的日子里 `商品单价` 的众数；
    Odoo 现用价 = 该 SKU 最后一个对上 Odoo 行的日子里 Odoo 单价（行净额 ÷ 件数）的众数。
    近 N 天 = 窗口末往前 N 天（含末日）。
    """
    x = a.copy()
    x["日"] = x["下单时间"].dt.normalize()
    ok = x["Odoo金额"].notna() & (x["Odoo件数"] > 0)
    x.loc[ok, "Odoo单价"] = (x.loc[ok, "Odoo金额"] / x.loc[ok, "Odoo件数"]).round(2)
    x["差额"] = (x["Odoo金额"] - x["订单金额"]).where(ok)
    since = pd.Timestamp(end) - pd.Timedelta(days=days - 1)
    title = sk.set_index("SKU")["标题"]
    pcode = sk.set_index("SKU")["产品代码"]
    rows = []
    for s, g in x.groupby("SKU"):
        go = g[g["Odoo单价"].notna()]
        if not len(go):
            continue
        td = g["日"].max()
        od = go["日"].max()
        tp = round(float(day_mode(g[g["日"] == td], "商品单价")), 2)
        op = float(day_mode(go[go["日"] == od], "Odoo单价"))
        diff = round(op - tp, 2)
        if abs(diff) < 0.005:
            continue
        rec = g[g["日"] >= since]
        w = []
        if td < since:
            w.append(f"近 {days} 天没卖，天猫最新价可能已过时")
        if od < td:
            w.append(f"最后销售日 Odoo 没对上，Odoo 价取 {od:%Y-%m-%d}")
        rows.append({"SKU": s, "产品代码": pcode.get(s, ""), "标题": title.get(s, ""), "品牌": g["品牌"].iloc[0],
                     "Odoo现用价": op, "Odoo价日期": f"{od:%Y-%m-%d}", "天猫最新价": tp, "天猫价日期": f"{td:%Y-%m-%d}",
                     "差额(Odoo−天猫)": diff, "差额%": round(diff / tp, 4) if tp else None,
                     "方向": "Odoo 偏高" if diff > 0 else "Odoo 偏低",
                     f"近{days}天件数": rec["件数"].sum(), f"近{days}天差额影响": round(rec["差额"].sum(), 2),
                     "窗口内件数": g["件数"].sum(), "窗口内差额": round(g["差额"].sum(), 2), "⚠": "；".join(w)})
    df = pd.DataFrame(rows)
    if len(df):
        k = f"近{days}天差额影响"
        df = df.assign(_a=df[k].abs(), _b=df["窗口内差额"].abs()).sort_values(["_a", "_b"], ascending=False)
        df = df.drop(columns=["_a", "_b"]).reset_index(drop=True)
    return df


def build(a, D, start, end):
    pid_of, kit_map, code = D["pid_of"], D["kit_map"], D["code"]
    costs = unit_costs(D["po_lines"], start)

    # SKU 级成本
    sku_info = {}
    for sku in a["SKU"].unique():
        pid = pid_of.get(sku)
        if pid is None:
            sku_info[sku] = dict(pid=None, 单件成本=None, 成本来源="Odoo 无此 SKU", 套件="")
            continue
        c, src, miss = sku_cost(pid, kit_map, costs)
        comps = kit_map.get(pid)
        kit = " + ".join(f"{code.get(b, ('?',))[0]}×{k:g}" for b, k in comps) if comps else ""
        if miss:
            src = "无采购记录：" + ", ".join(code.get(m, (str(m),))[0] for m in miss)
        sku_info[sku] = dict(pid=pid, 单件成本=c, 成本来源=src, 套件=kit)

    a = a.copy()
    a["单件成本"] = a["SKU"].map(lambda s: sku_info[s]["单件成本"])
    a["采购成本"] = a["单件成本"] * a["件数"]

    # 退货行（credit）→ SKU
    sku_of_pid = {pid: s for s, pid in pid_of.items()}
    credits, excluded = split_credits(D["credits"])
    cm = {m["id"]: m for m in credits}
    rl = []
    for l in D["credit_lines"]:
        if l["move_id"][0] not in cm:
            continue
        pid = l["product_id"][0] if l["product_id"] else None
        m = cm[l["move_id"][0]]
        sku = sku_of_pid.get(pid) or code.get(pid, ("",))[0]
        c = None
        if pid is not None:
            c, _, _ = sku_cost(pid, kit_map, costs)
        rl.append(dict(credit=m["name"], 日期=m["invoice_date"], SKU=sku, 品名=code.get(pid, ("", ""))[1],
                       件数=l["quantity"], 退货额=l["price_subtotal"], 单件成本=c,
                       冲回成本=None if c is None else c * l["quantity"]))
    r = pd.DataFrame(rl, columns=["credit", "日期", "SKU", "品名", "件数", "退货额", "单件成本", "冲回成本"])
    if len(r):
        r["月份"] = r["日期"].astype(str).str[:7]

    # credit 头
    def pkg_date(s):
        s = s or ""
        m = re.search(r"(20\d\d)年(\d{1,2})月(\d{1,2})日", s)
        if m:
            return f"{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}"
        m = re.search(r"(\d{2})\.(\d{2})\.(\d{2,4})", s)
        if m:
            y = m[3] if len(m[3]) == 4 else "20" + m[3]
            return f"{y}-{m[2]}-{m[1]}"
        return ""

    heads = []
    for m in sorted(credits, key=lambda m: (m["invoice_date"], m["name"])):
        txt = m.get("payment_reference") or m.get("ref") or ""
        sub = r[r["credit"] == m["name"]] if len(r) else r
        kind = "ECMS 退货包裹" if ("退货" in txt or "ECMS" in txt) else (
            "天猫订单发票冲销" if (m.get("ref") or "").lower().startswith(("reversal", "逆转")) else "天猫订单冲销（无说明）")
        pd_ = pkg_date(txt)
        heads.append({"credit": m["name"], "开票日期": m["invoice_date"], "类型": kind,
                      "退货包裹日期": pd_, "说明": (txt or m.get("ref") or "")[:60],
                      "来源单据": (m.get("invoice_origin") or "")[:40], "件数": sub["件数"].sum() if len(sub) else 0,
                      "退货额": m["amount_untaxed"], "冲回成本": sub["冲回成本"].sum(min_count=1) if len(sub) else None,
                      "⚠": "包裹在窗口前（上年退货本年开 credit）" if pd_ and pd_ < start else ""})
    h = pd.DataFrame(heads)

    # 扣减：credit 里读出的 SCP 与导出对上的 (SCP, SKU)，且该 SKU 在这张 credit 的行里
    by_scp = {k: g for k, g in a.groupby("系统履约单号")}
    skus_in = r.groupby("credit")["SKU"].agg(set).to_dict() if len(r) else {}
    dl, per = [], {}
    for m in credits:
        txt = " ".join(str(m.get(k) or "") for k in ("ref", "payment_reference", "narration", "invoice_origin"))
        scps = sorted(set(re.findall(r"SCP\d{12}", txt)))
        hit = [x for x in scps if x in by_scp]
        per[m["name"]] = (len(scps), len(hit))
        for x in hit:
            for _, row in by_scp[x].iterrows():
                if row["SKU"] not in skus_in.get(m["name"], set()):
                    continue
                c = row["单件成本"]
                dl.append(dict(credit=m["name"], 日期=m["invoice_date"], SCP=x, 店铺订单时间=row["店铺订单时间"],
                               SKU=row["SKU"], 标题=row["标题"], 件数=row["件数"], 退货额=row["订单金额"],
                               单件成本=None if pd.isna(c) else c,
                               冲回成本=None if pd.isna(c) else c * row["件数"]))
    dd = pd.DataFrame(dl, columns=["credit", "日期", "SCP", "店铺订单时间", "SKU", "标题", "件数", "退货额", "单件成本",
                                   "冲回成本"])
    dd["月份"] = dd["日期"].astype(str).str[:7]
    if len(h):
        ds = dd.groupby("credit").agg(扣减件数=("件数", "sum"), 扣减额=("退货额", "sum"), 扣减冲回成本=("冲回成本", "sum"))
        h["读出订单数"] = h["credit"].map(lambda n: per[n][0])
        h["在导出内订单数"] = h["credit"].map(lambda n: per[n][1])
        h = h.join(ds, on="credit").fillna({"扣减件数": 0, "扣减额": 0, "扣减冲回成本": 0})
        h["⚠"] = [";".join(x for x in (w, "读不出订单号，无法核对，未扣" if n == 0 else "") if x)
                  for w, n in zip(h["⚠"], h["读出订单数"])]
        h = h[["credit", "开票日期", "类型", "退货包裹日期", "说明", "来源单据", "件数", "退货额", "冲回成本",
               "读出订单数", "在导出内订单数", "扣减件数", "扣减额", "扣减冲回成本", "⚠"]].rename(
            columns={"件数": "credit件数", "退货额": "credit金额", "冲回成本": "credit成本"})
    r_all, r = r, dd

    # Odoo 销售单对比：按 (SCP, SKU)
    so = pd.DataFrame(D["so_lines"])
    if len(so):
        so["SKU"] = so["pid"].map(lambda p: code.get(p, ("",))[0])
        so_ok = so[so["state"] != "cancel"].groupby(["scp", "SKU"], as_index=False).agg(Odoo件数=("qty", "sum"),
                                                                                    Odoo金额=("sub", "sum"))
        so_state = so.groupby("scp")["state"].agg(lambda s: "/".join(sorted(set(s))))
    else:
        so_ok = pd.DataFrame(columns=["scp", "SKU", "Odoo件数", "Odoo金额"])
        so_state = pd.Series(dtype=str)
    a = a.merge(so_ok.rename(columns={"scp": "系统履约单号"}), on=["系统履约单号", "SKU"], how="left")
    a["Odoo单状态"] = a["系统履约单号"].map(so_state).fillna("Odoo 无此单")

    # ---- 总览
    sales, qty = a["订单金额"].sum(), a["件数"].sum()
    ret_total = h["credit金额"].sum() if len(h) else 0.0
    ret = r["退货额"].sum() if len(r) else 0.0
    cov = a["采购成本"].notna()
    cost = a["采购成本"].sum()
    ret_cost = r["冲回成本"].sum() if len(r) else 0.0
    ret_qty = r["件数"].sum() if len(r) else 0.0
    net = sales - ret
    net_cost = cost - ret_cost
    # 毛利只在有成本的部分上算：分母 = 有成本行销售额 − 有成本的退货额
    sales_cov = a.loc[cov, "订单金额"].sum()
    ret_cov = r.loc[r["冲回成本"].notna(), "退货额"].sum() if len(r) else 0.0
    gp = (sales_cov - ret_cov) - net_cost
    matched = a["Odoo金额"].notna()
    ov = [
        ("统计窗口", f"{start} ~ {end}（按天猫店铺订单时间；退货按 credit 开票日期）"),
        ("天猫订单数", a["店铺订单号"].nunique()),
        ("天猫件数", qty),
        ("天猫销售额 €（供货价，不含税）", round(sales, 2)),
        ("退货 credit 张数", len(h)),
        ("退货 credit 总额 €（全部，仅统计）", round(ret_total, 2)),
        ("　其中：上年包裹本年开 credit €", round(h.loc[h["⚠"].str.contains("窗口前"), "credit金额"].sum(), 2) if len(h) else 0),
        ("　其中：订单不在天猫导出（本就不含在销售额，不扣）€", round(ret_total - ret, 2)),
        ("扣减：订单在天猫导出内的退货件数", ret_qty),
        ("扣减：订单在天猫导出内的退货额 €", round(ret, 2)),
        ("真实销售额 €（销售额 − 扣减额）", round(net, 2)),
        ("扣减率（金额）", ratio(ret, sales)),
        ("", ""),
        ("有采购成本的销售额 €", round(sales_cov, 2)),
        ("成本覆盖率（按销售额）", ratio(sales_cov, sales)),
        ("采购成本 €（销售件数）", round(cost, 2)),
        ("退货冲回成本 €", round(ret_cost, 2)),
        ("净采购成本 €", round(net_cost, 2)),
        ("毛利 €（只算有成本部分：净销售额 − 净采购成本）", round(gp, 2)),
        ("毛利率", ratio(gp, sales_cov - ret_cov)),
        ("", ""),
        ("Odoo 销售单能对上的行（按 SCP + SKU）", f"{int(matched.sum())} / {len(a)}"),
        ("对上部分：天猫销售额 €", round(a.loc[matched, "订单金额"].sum(), 2)),
        ("对上部分：Odoo 净额 €", round(a.loc[matched, "Odoo金额"].sum(), 2)),
        ("Odoo − 天猫 €", round(a.loc[matched, "Odoo金额"].sum() - a.loc[matched, "订单金额"].sum(), 2)),
        ("Odoo 偏差率", ratio(a.loc[matched, "Odoo金额"].sum() - a.loc[matched, "订单金额"].sum(),
                           a.loc[matched, "订单金额"].sum())),
    ]
    overview = pd.DataFrame(ov, columns=["指标", "数值"])

    # ---- 分组通用
    def group(df, key):
        g = df.groupby(key).agg(订单数=("店铺订单号", "nunique"), 件数=("件数", "sum"), 销售额=("订单金额", "sum"),
                                有成本销售额=("订单金额", lambda s: s[df.loc[s.index, "采购成本"].notna()].sum()),
                                采购成本=("采购成本", "sum"))
        g["毛利"] = g["有成本销售额"] - g["采购成本"]
        g["毛利率"] = (g["毛利"] / g["有成本销售额"]).round(4)
        g["成本覆盖率"] = (g["有成本销售额"] / g["销售额"]).round(4)
        return g

    month = group(a, "月份")
    if len(r):
        rm = r.groupby("月份").agg(退货件数=("件数", "sum"), 退货额=("退货额", "sum"), 冲回成本=("冲回成本", "sum"))
        month = month.join(rm, how="outer").fillna({"退货件数": 0, "退货额": 0, "冲回成本": 0})
    else:
        month["退货件数"] = month["退货额"] = month["冲回成本"] = 0.0
    month["真实销售额"] = month["销售额"].fillna(0) - month["退货额"]
    month["净毛利"] = month["毛利"].fillna(0) - (month["退货额"] - month["冲回成本"])
    mo = a.groupby("月份").agg(对上天猫额=("订单金额", lambda s: s[a.loc[s.index, "Odoo金额"].notna()].sum()),
                              Odoo净额=("Odoo金额", "sum"))
    month = month.join(mo)
    month["Odoo−天猫"] = month["Odoo净额"] - month["对上天猫额"]
    month = month.reset_index().rename(columns={"index": "月份"})
    month = month[["月份", "订单数", "件数", "销售额", "退货件数", "退货额", "真实销售额", "有成本销售额", "采购成本",
                   "冲回成本", "毛利", "毛利率", "净毛利", "成本覆盖率", "对上天猫额", "Odoo净额", "Odoo−天猫"]]
    tot = month.drop(columns=["月份", "毛利率", "成本覆盖率"]).sum(numeric_only=True)
    tot["月份"] = "合计"
    tot["订单数"] = a["店铺订单号"].nunique()
    tot["毛利率"] = round(tot["毛利"] / tot["有成本销售额"], 4) if tot["有成本销售额"] else None
    tot["成本覆盖率"] = round(tot["有成本销售额"] / tot["销售额"], 4) if tot["销售额"] else None
    month = pd.concat([month, pd.DataFrame([tot])], ignore_index=True)

    store = group(a, "平台店铺").sort_values("销售额", ascending=False).reset_index()
    brand = group(a, "品牌").sort_values("销售额", ascending=False).reset_index()
    brand.insert(1, "销售额占比", (brand["销售额"] / sales).round(4))

    # ---- SKU 明细
    sk = a.groupby("SKU").agg(标题=("标题", "first"), 订单数=("店铺订单号", "nunique"), 件数=("件数", "sum"),
                              销售额=("订单金额", "sum"), 天猫最低价=("商品单价", "min"), 天猫最高价=("商品单价", "max"),
                              Odoo件数=("Odoo件数", "sum"), Odoo金额=("Odoo金额", "sum"),
                              对上天猫额=("订单金额", lambda s: s[a.loc[s.index, "Odoo金额"].notna()].sum()))
    sk["天猫均价"] = (sk["销售额"] / sk["件数"]).round(4)
    if len(r):
        rs = r.groupby("SKU").agg(退货件数=("件数", "sum"), 退货额=("退货额", "sum"))
        sk = sk.join(rs)
    else:
        sk["退货件数"] = sk["退货额"] = None
    sk = sk.fillna({"退货件数": 0, "退货额": 0})
    sk["产品代码"] = [code.get(sku_info[s]["pid"], ("",))[0] if sku_info[s]["pid"] else "" for s in sk.index]
    sk["套件构成"] = [sku_info[s]["套件"] for s in sk.index]
    sk["单件采购成本"] = [sku_info[s]["单件成本"] for s in sk.index]
    sk["成本来源"] = [sku_info[s]["成本来源"] for s in sk.index]
    sk["净件数"] = sk["件数"] - sk["退货件数"]
    sk["真实销售额"] = sk["销售额"] - sk["退货额"]
    sk["净采购成本"] = sk["单件采购成本"] * sk["净件数"]
    sk["毛利"] = sk["真实销售额"] - sk["净采购成本"]
    sk["毛利率"] = (sk["毛利"] / sk["真实销售额"]).round(4)
    sk["Odoo均价"] = (sk["Odoo金额"] / sk["Odoo件数"]).where(sk["Odoo件数"] > 0).round(4)
    sk["Odoo−天猫"] = (sk["Odoo金额"] - sk["对上天猫额"]).round(2)
    sk["Odoo偏差率"] = (sk["Odoo−天猫"] / sk["对上天猫额"]).where(sk["对上天猫额"] > 0).round(4)

    def warn(row):
        w = []
        if row["单件采购成本"] is None or pd.isna(row["单件采购成本"]):
            w.append("无成本")
        elif row["成本来源"] != "窗口内均价":
            w.append("成本取历史")
        if row["退货件数"] > row["件数"]:
            w.append("退货多于本期销售（上年订单本年退）")
        elif pd.notna(row["毛利"]) and row["毛利"] < 0:
            w.append("毛利为负")
        if pd.notna(row["Odoo偏差率"]) and abs(row["Odoo偏差率"]) > 0.01:
            w.append("Odoo 价偏差 >1%")
        return "；".join(w)

    sk["⚠"] = sk.apply(warn, axis=1)
    sk = sk.reset_index().sort_values("销售额", ascending=False)
    sk = sk[["SKU", "产品代码", "标题", "套件构成", "订单数", "件数", "销售额", "天猫均价", "天猫最低价", "天猫最高价",
             "退货件数", "退货额", "净件数", "真实销售额", "单件采购成本", "成本来源", "净采购成本", "毛利", "毛利率",
             "Odoo均价", "Odoo−天猫", "Odoo偏差率", "⚠"]]

    # ---- Odoo 价格对比（只列有差异的 SKU）+ 对不上的单
    cmp_ = sk[sk["Odoo均价"].notna()][["SKU", "产品代码", "标题", "件数", "天猫均价", "天猫最低价", "天猫最高价",
                                     "Odoo均价", "Odoo−天猫", "Odoo偏差率"]].copy()
    cmp_ = cmp_.reindex(cmp_["Odoo−天猫"].abs().sort_values(ascending=False).index)
    unmatched = a[~matched][["系统履约单号", "店铺订单号", "平台店铺", "店铺订单时间", "SKU", "标题", "件数", "订单金额",
                             "Odoo单状态"]].sort_values("店铺订单时间")

    # ---- 成本明细（每个出现过的基础品）
    base_rows = []
    seen = set()
    for s, info in sku_info.items():
        if info["pid"] is None:
            continue
        for b, k in (kit_map.get(info["pid"]) or [(info["pid"], 1.0)]):
            if b in seen:
                continue
            seen.add(b)
            c = costs.get(b)
            base_rows.append({"产品代码": code.get(b, ("", ""))[0], "品名": code.get(b, ("", ""))[1],
                              "加权均价": None if c is None else round(c["均价"], 4),
                              "来源": "无采购记录" if c is None else c["来源"],
                              "采购笔数": None if c is None else c["笔数"], "采购量": None if c is None else c["采购量"],
                              "最低价": None if c is None else c["最低"], "最高价": None if c is None else c["最高"]})
    basedf = pd.DataFrame(base_rows).sort_values(["来源", "产品代码"])

    return dict(excluded=excluded, overview=overview, month=month, store=store, brand=brand, sku=sk, credits=h,
                credit_lines=r_all.drop(columns=["月份"], errors="ignore"), deduct=r.drop(columns=["月份"]), compare=cmp_, unmatched=unmatched,
                costs=basedf, a=a, reprice=reprice_list(a, sk, end))


# ---------------------------------------------------------------- 5. 写表
MONEY = {"销售额", "退货额", "credit金额", "credit成本", "扣减额", "扣减冲回成本", "真实销售额", "有成本销售额", "采购成本", "冲回成本", "毛利", "净毛利", "对上天猫额",
         "Odoo净额", "Odoo−天猫", "净采购成本", "订单金额", "Odoo金额"}
PCT = {"毛利率", "成本覆盖率", "Odoo偏差率", "销售额占比", "扣减率（金额）"}
PRICE = {"天猫均价", "天猫最低价", "天猫最高价", "单件采购成本", "Odoo均价", "加权均价", "最低价", "最高价", "单件成本"}


def write_xlsx(res, path, notes):
    wb = Workbook()
    wb.remove(wb.active)
    sheets = [("总览", res["overview"]), ("按月", res["month"]), ("按店铺", res["store"]), ("按品牌", res["brand"]),
              ("按SKU", res["sku"]), ("退货credit", res["credits"]), ("退货明细", res["credit_lines"]), ("退货扣减明细", res["deduct"]),
              ("Odoo价格对比", res["compare"]), ("Odoo对不上的行", res["unmatched"]), ("采购成本明细", res["costs"])]
    for name, df in sheets:
        ws = wb.create_sheet(name)
        write_df(ws, df.round(2) if name != "总览" else df)
        hdr = list(df.columns)
        style_sheet(ws, len(hdr), left_cols={"标题", "品名", "说明", "成本来源", "来源", "套件构成", "⚠", "指标", "数值",
                                             "来源单据"})
        for j, hname in enumerate(hdr, start=1):
            fmt = "0.00%" if hname in PCT else ("#,##0.00" if hname in MONEY else ("0.00" if hname in PRICE else None))
            if fmt:
                for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    row[0].number_format = fmt
        if "⚠" in hdr:
            k = hdr.index("⚠") + 1
            for row in ws.iter_rows(min_row=2):
                if row[k - 1].value:
                    for c in row:
                        c.fill = YELLOW
        if name == "总览":
            for row in ws.iter_rows(min_row=2):
                if row[0].value in PCT or row[0].value in ("毛利率", "成本覆盖率（按销售额）", "Odoo 偏差率", "Odoo 偏差率"):
                    row[1].number_format = "0.00%"
                elif isinstance(row[1].value, float):
                    row[1].number_format = "#,##0.00"
            ws.column_dimensions["A"].width = 52
            ws.column_dimensions["B"].width = 60
            ws.append([])
            ws.append(["说明"])
            for n in notes:
                ws.append([n])
        ws.freeze_panes = "B2" if name != "总览" else None
    wb.save(path)



def write_reprice(df, path, start, end, days=30):
    wb = Workbook()
    ws = wb.active
    ws.title = "Odoo待调价"
    write_df(ws, df)
    hdr = list(df.columns)
    style_sheet(ws, len(hdr), left_cols={"标题", "⚠", "方向"})
    for j, h in enumerate(hdr, start=1):
        fmt = "0.00%" if h == "差额%" else ("#,##0.00" if "差额" in h or "价" in h and "日期" not in h else None)
        if fmt:
            for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                row[0].number_format = fmt
    if "⚠" in hdr:
        k = hdr.index("⚠")
        for row in ws.iter_rows(min_row=2):
            if row[k].value:
                for c in row:
                    c.fill = YELLOW
    ws.freeze_panes = "B2"
    n = wb.create_sheet("说明")
    for line in [
        f"窗口 {start} ~ {end}；天猫价 = 天猫结给我们的供货价（EUR，不含税）；Odoo 价 = 天猫单（VO_/GW_）销售单行净额 ÷ 件数。",
        "天猫最新价 = 该 SKU 最后一个有销售的日子里出现次数最多的单价；Odoo 现用价 = 该 SKU 最后一个对上 Odoo 的日子里出现次数最多的单价。",
        "只列两者不一致的 SKU。Odoo 偏高 = 天猫降价后导入价没跟；Odoo 偏低 = 天猫涨价后导入价还没跟上。",
        f"按「近{days}天差额影响」（= 近 {days} 天各行 Odoo 净额 − 天猫金额之和）绝对值从大到小排。",
        "⚠（标黄）：近期没卖、天猫最新价可能已过时；或最后销售日在 Odoo 里没对上单。",
    ]:
        n.append([line])
    n.column_dimensions["A"].width = 120
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description="天猫真实销售业绩 vs Odoo 采购成本（Odoo 只读）")
    ap.add_argument("exports", nargs="+", help="天猫后台履约单导出 xlsx（可多份）")
    ap.add_argument("--start", required=True, help="起始日 YYYY-MM-DD（含）")
    ap.add_argument("--end", required=True, help="截止日 YYYY-MM-DD（含）")
    ap.add_argument("-o", "--outdir", default=None, help="输出目录，默认 output/YYYYMMDD")
    ap.add_argument("--cache", default=None, help="调试用：Odoo 拉取结果缓存到此 pickle，存在就直接读")
    a = ap.parse_args()
    for d in (a.start, a.end):
        dt.date.fromisoformat(d)

    rows, notes = load_tmall(a.exports, a.start, a.end)
    if a.cache and os.path.exists(a.cache):
        with open(a.cache, "rb") as f:
            D = pickle.load(f)
    else:
        D = pull_odoo(set(rows["SKU"]), set(rows["系统履约单号"]), a.start, a.end)
        if a.cache:
            with open(a.cache, "wb") as f:
                pickle.dump(D, f)
    res = build(rows, D, a.start, a.end)
    for m in res["excluded"]:
        notes.append(f"credit {m['name']}（{m['invoice_date']}，€{m['amount_untaxed']:.2f}）冲销 B2B 单 "
                     f"{m.get('invoice_origin')}，不是天猫店铺退货，不计")
    nos = res["credits"][res["credits"]["读出订单数"] == 0] if len(res["credits"]) else res["credits"]
    if len(nos):
        notes.append(f"{len(nos)} 张 credit（€{nos['credit金额'].sum():.2f}）读不出订单号，无法核对是否在导出内，未扣："
                     + ", ".join(nos["credit"]))
    notes += [
        "口径：销售额 = 天猫订单金额（供货价，EUR，不含税）；退货 = 天猫 credit note（已过账，开票日期在窗口内），"
        "只扣订单在天猫导出内的部分（导出只含履约完成，ECMS 拦截退回的单本就不在销售额里）。",
        "采购成本 = 窗口内采购加权均价（purchase/done，剔除 Alibaba / VO Test Order 与 0 价行）；窗口内无采购回落最近一次历史采购。",
        "套件按 phantom BoM 折到组件计成本；扣减的退货件数，其采购成本冲回。只算采购成本，不扣佣金 / 物流 / 包裹费。",
        "毛利 / 毛利率只在有成本的部分上算（见成本覆盖率）；Odoo 对比用销售单行净额 price_subtotal，按 SCP + SKU 对行，已取消的单不算。",
    ]
    outdir = a.outdir or os.path.join("output", dt.date.today().strftime("%Y%m%d"))
    os.makedirs(outdir, exist_ok=True)
    path = unique_path(os.path.join(outdir, f"天猫业绩_{a.start}_{a.end}_{dt.date.today():%Y%m%d}.xlsx"))
    write_xlsx(res, path, notes)
    rp = res["reprice"]
    rpath = unique_path(os.path.join(outdir, f"Odoo待调价_{a.start}_{a.end}_{dt.date.today():%Y%m%d}.xlsx"))
    write_reprice(rp, rpath, a.start, a.end)
    for n in notes[:-4]:
        print(n)
    print()
    for _, r in res["overview"].iterrows():
        if r["指标"]:
            print(f"{r['指标']}: {r['数值']}")
    if len(rp):
        hi = rp["方向"] == "Odoo 偏高"
        print(f"\nOdoo 待调价：{len(rp)} 个 SKU（Odoo 偏高 {int(hi.sum())}、偏低 {int((~hi).sum())}），"
              f"近 30 天差额影响合计 €{rp['近30天差额影响'].sum():.2f}")
    print(f"\n→ {path}\n→ {rpath}")


if __name__ == "__main__":
    main()
