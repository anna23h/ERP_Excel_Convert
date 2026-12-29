"""Odoo 只读查询原语（流水线共用）。

`pull_purchases`（近 N 个月采购去税净价，套件折基础品）原在 restock/restock.py，
[直营+健康] A 第二条流水线用到后收进来。
原散在 odoo_api/stock_report.py（在手 / 在途 / 排除供应商——周报本身 2026-11-08 已搁置，
函数却被 restock、b2b_stock、vo_orders 借用）、odoo_api/restock.py（套件映射 / 编码 /
订单号前缀）与 po_import/po_from_pdf.py（连接）。ISSUES [整理] B 一期收到这里，原模块保留同名转发。
"""
from collections import defaultdict

from common.kits import explode
from common.log import say
from common.tax import ensure_taxes, unit_net
from common.vendor import is_noise_vendor
from odoo_api.odoo_client import m2o_id, m2o_name

SOLD_STATES = ["sale", "done"]
PO_STATES = ["purchase", "done"]
RETAIL_PREFIXES = ("VO", "GW")


def connect(verbose=False):
    """连 Odoo（含已归档记录：`active_test=False`）。原 po_import/po_from_pdf._odoo。"""
    from odoo_api.odoo_client import Odoo
    return Odoo.connect(context={"active_test": False}, verbose=verbose)


def pull_qty_available(od, pids, label="在手(qty_available)"):
    """按 id 批量读 `qty_available`。

    这是与手工导出 `Quantity On Hand` **同源**的口径，也是唯一对套件正确的口径。
    是计算字段，比 quant 的 read_group 贵，但实测 400 个 0.9s、全量约 25s，可接受。
    """
    out, ids = {}, sorted(pids)
    for i in range(0, len(ids), 1000):
        for r in od.execute("product.product", "read", [ids[i:i + 1000], ["qty_available"]]):
            out[r["id"]] = r["qty_available"] or 0.0
        if od.verbose:
            print(f"  {label}: {len(out)} 个…", end="\r", flush=True)
    if od.verbose:
        print(f"  {label}: {len(out)} 个  ")
    return out


def resolve_excluded_vendors(od, names):
    """供应商名子串 → partner id 列表。找不到就告警，不静默当成"没有要排除的"。"""
    if not names:
        return []
    dom = ["|"] * (len(names) - 1) + [("name", "ilike", n) for n in names]
    rows = od.search_read_all("res.partner", dom, ["name"])
    if not rows:
        say(f"  ⚠ 按名字找不到要排除的供应商 {names}，未做任何排除。")
        return []
    say("  排除供应商: " + "、".join(f"{r['name']}(id={r['id']})" for r in rows))
    return [r["id"] for r in rows]


def pull_in_transit(od, exclude_ids, since=None, exclude_origins=(), out_prefixes=()):
    """未完成的进/出库 move → ({pid: 在途入库}, {pid: 待出库})。

    since（'YYYY-MM-DD'，选填）：只认该日起创建的 move——老的残单/死单不算（补货预判用，
    2026-10-27 实测未完成入库 88 张里 54 张超过 8 天、未完成出库最老到 2022 年）。
    exclude_origins（选填）：待出库剔除这些 origin（= SO 名）——补货预判的今日批次
    已算在「今日需求」里，不剔会重复计算。周报两者都不传，行为不变。
    out_prefixes（选填）：待出库只认 origin 以这些前缀开头的单——补货预判传 RETAIL_PREFIXES，
    把 B2B 单（S0…）排除在外（2026-12-29）。只管待出库，在途不受影响。

    ⚠ 必须能排除**不会真的收货的技术性采购单**（某些系统集成会用确认状态的 PO 建映射），
    否则这两列是垃圾：2026-08-23 实测全局 7460 条未完成入库里 **7350 条（98.5%）**
    来自单一供应商的这类单，真实在途只剩 105 条。不排除的话 6482 个产品都显示有在途，
    实际只有 88 个有。哪些供应商属于此类是**业务知识**，配在 config.py，不写死在代码里。

    用 `purchase_line_id.order_id.partner_id` 精确切分，**不要用 `origin` 字符串匹配**
    （PO 号可能撞）。排除条件必须带 `purchase_line_id = False` 这一支，
    否则调拨/退货等非采购来源的 move 会被一并滤掉。
    """
    pending = [("state", "not in", ["done", "cancel", "draft"])]
    if since:
        pending.append(("create_date", ">=", since))
    inc = pending + [("location_id.usage", "in", ["supplier", "transit"]),
                     ("location_dest_id.usage", "=", "internal")]
    out = pending + [("location_id.usage", "=", "internal"),
                     ("location_dest_id.usage", "in", ["customer", "transit"])]
    if exclude_origins:
        out.append(("origin", "not in", list(exclude_origins)))
    if out_prefixes:
        out += prefix_domain(out_prefixes, field="origin")
    skip = []
    if exclude_ids:
        n_all = od.count("stock.move", inc)
        # 光靠 purchase_line_id 会漏：实测有 move 的 purchase_line_id 是空的、
        # 只有 origin 还写着被排除 PO 的单号（2026-08-23 实测 5 条 / 5 个产品 / 2100 件，
        # 都是几年前的旧单，链大概是历史迁移中断的）。所以两条路都要堵：
        #   链得到 PO 行 → 看它的供应商；链不到 → 拿 origin 对测试 PO 的单号表。
        # 还有第三条路：有人往测试入库单上**手工加行**，新行既没 PO 行、自己的 origin 也是空的，
        # 只有所在 picking 还挂着测试供应商（2026-10-27 实测 WH/IN/10779 上 3 行 310 件）。
        # 所以再按 picking 整单排除：picking 的供应商或 origin 命中测试单的，单上所有行都不算。
        po_names = [o["name"] for o in od.search_read_all(
            "purchase.order", [("partner_id", "in", exclude_ids)], ["name"])]
        bad_picks = od.execute("stock.picking", "search", [[
            "|", ("partner_id", "in", exclude_ids), ("origin", "in", po_names or [""])]])
        skip = [("picking_id", "not in", bad_picks),
                "|",
                "&", ("purchase_line_id", "!=", False),
                ("purchase_line_id.order_id.partner_id", "not in", exclude_ids),
                "&", ("purchase_line_id", "=", False),
                "|", ("origin", "=", False), ("origin", "not in", po_names)]
        n_keep = od.count("stock.move", inc + skip)
        say(f"  在途: 未完成入库 {n_all} 条，排除测试供应商（{len(po_names)} 张 PO / "
            f"{len(bad_picks)} 张入库单）后剩 "
            f"{n_keep} 条（滤掉 {n_all - n_keep} 条）")
        n_done = od.count("stock.move", [("state", "=", "done"),
                                         ("location_dest_id.usage", "=", "internal"),
                                         ("purchase_line_id.order_id.partner_id", "in", exclude_ids)])
        if n_done:
            say(f"  ⚠ 被排除的供应商还有 {n_done} 条**已完成**入库——那部分已经真的进了在手库存，"
                "本层不做修正（要改得动 quant，属 ERP 数据订正）。")

    def agg(domain):
        return {m2o_id(r["product_id"]): r["product_uom_qty"] or 0
                for r in od.read_group_all("stock.move", domain,
                                           ["product_uom_qty:sum"], ["product_id"])
                if m2o_id(r.get("product_id")) is not None}
    return agg(inc + skip), agg(out)



def prefix_domain(prefixes=RETAIL_PREFIXES, field="name"):
    """订单号前缀（OR）。`=like` 才是前缀匹配；`like` 会自动包成 %…% 变子串。"""
    terms = [(field, "=like", f"{p}%") for p in prefixes]
    return ["|"] * (len(terms) - 1) + terms



def pull_kit_map(od):
    """phantom BoM → {套件 product id: [(组件 product id, 系数)]}，系数 = 组件数量 ÷ BoM 产出数量。

    BoM 挂在模板上（product_id 为空）时，模板下所有变体都按它折；挂在具体变体上则只管那个变体。
    """
    boms = od.search_read_all("mrp.bom", [("type", "=", "phantom")],
                              ["product_tmpl_id", "product_id", "product_qty"])
    if not boms:
        return {}
    lines = od.search_read_all("mrp.bom.line", [("bom_id", "in", [b["id"] for b in boms])],
                               ["bom_id", "product_id", "product_qty"])
    comps = defaultdict(list)
    for l in lines:
        comps[m2o_id(l["bom_id"])].append((m2o_id(l["product_id"]), l["product_qty"] or 0))
    tmpls = sorted({m2o_id(b["product_tmpl_id"]) for b in boms if not b.get("product_id")})
    by_tmpl = defaultdict(list)
    for p in (od.search_read_all("product.product", [("product_tmpl_id", "in", tmpls)],
                                 ["product_tmpl_id"]) if tmpls else []):
        by_tmpl[m2o_id(p["product_tmpl_id"])].append(p["id"])
    out = {}
    for b in sorted(boms, key=lambda b: b["id"]):        # 同一产品多条 BoM：取 id 最小那条（Odoo 默认顺序）
        targets = [m2o_id(b["product_id"])] if b.get("product_id") else by_tmpl[m2o_id(b["product_tmpl_id"])]
        per = b["product_qty"] or 1
        for t in targets:
            if t not in out and comps[b["id"]]:
                out[t] = [(c, q / per) for c, q in comps[b["id"]]]
    say(f"  组合装: {len(boms)} 条 phantom BoM → {len(out)} 个套件产品按 BoM 折回基础品")
    return out



def pull_codes(od, pids):
    out = {}
    ids = sorted(pids)
    for i in range(0, len(ids), 1000):
        for r in od.execute("product.product", "read", [ids[i:i + 1000], ["default_code", "name"]]):
            out[r["id"]] = {"code": (r.get("default_code") or "").strip(), "name": (r.get("name") or "").strip()}
    return out


def pull_purchases(od, since, until, exclude_ids, kit_map):
    """近 N 个月已确认采购行 → ({基础品: [dict(date, vendor, qty, net, po)]}, 剔除行数)。

    数量按产品计量单位（product_uom_qty，没有则 product_qty）；净价按 price_check 口径去税，
    再折到产品计量单位（× product_qty ÷ product_uom_qty），套件采购再 ÷ BoM 系数折到基础品单件。
    """
    have = od.fields_of("purchase.order.line")
    uq = "product_uom_qty" if "product_uom_qty" in have else "product_qty"
    fields = ["product_id", "partner_id", "product_qty", uq, "price_unit", "taxes_id", "date_order", "order_id"]
    if "discount" in have:
        fields.append("discount")
    dom = [("state", "in", PO_STATES), ("date_order", ">=", since), ("date_order", "<=", f"{until} 23:59:59")]
    if exclude_ids:
        dom.append(("partner_id", "not in", exclude_ids))
    rows = od.search_read_all("purchase.order.line", dom, fields, label="采购行")
    taxes = {}
    ensure_taxes(od, taxes, {t for r in rows for t in r["taxes_id"]})
    out, n_noise = defaultdict(list), 0
    for r in rows:
        pid, vendor = m2o_id(r.get("product_id")), m2o_name(r.get("partner_id"))
        if pid is None or not vendor:
            continue
        if is_noise_vendor(vendor):
            n_noise += 1
            continue
        qty_line, qty_u = r.get("product_qty") or 0, r.get(uq) or 0
        net = unit_net(r["price_unit"], r.get("discount", 0), r["taxes_id"], taxes)
        if qty_u and qty_line and qty_u != qty_line:
            net = net * qty_line / qty_u
        for base, k in explode(pid, kit_map):
            out[base].append({"date": r["date_order"], "vendor": vendor.strip(), "qty": qty_u * k,
                              "net": net / k if k else net, "po": m2o_name(r.get("order_id")) or ""})
    say(f"  采购行: {len(rows)} 行（剔除噪声供应商 {n_noise} 行）→ {len(out)} 个基础品有采购记录")
    return out
