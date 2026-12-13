"""供应商发票价 → 产品 Purchase 页供应商价格（product.supplierinfo）回写导入表。见 ISSUES [PO 导入] I。

由 `po_from_pdf` 出完 PO 导入表后调用（版式 A/B/C；dm 小票版式 D 不回写）。Odoo 只读：拉这张 PO 的供应商在
这些产品模板上的 supplierinfo，按下面的规则出 `{PO号}_采购价更新_{PDF名}.xlsx`，人审后在 Odoo 导入。

规则（2026-11-28 用户定）：
    · 比的是发票 AEP 净价 vs 发票日期当天生效的 supplierinfo 价；差 ≥ 0.02 欧算变动，涨降都写；
      涨跌幅 > 20% 标 ⚠（防 PDF 解析错位写入错价）。
    · 0 条生效行 → 新加一行（开始日期 = 发票日期）。
    · 1 条生效行且变价 → 旧行结束日期 = 发票日期前一天，新加一行从发票日期开始（留历史）；
      旧行开始日期恰是发票日期 → 原地改价（不能封成「结束早于开始」）。
    · ≥2 条生效行 → 旧行全部打删除标记（备注写 `DEL-YYYYMMDD`，导入后人在 Odoo 按备注筛出删除），
      新加一行从发票日期开始；价没变也这样做（顺带清理）。
    · 生效行的 价格条件 / 备注 写了折扣约定 → 不覆盖，跳过并单独列出。
    · 同一张发票里同一产品出现两个不同单价 → 停，不回写这个产品，交人定。
    · 已有开始日期晚于发票日期的行（录的是旧发票）→ 不回写，标出。
    · 0 元行（附件 / 赠品）不回写。
导入表首列是外部 ID（`id`）：已有行写它的外部 ID（多为 `__export__.product_supplierinfo_…`）= 更新该行；新行写
`__import__.supplierinfo_v<供应商>_t<模板>_<YYYYMMDD>`，Odoo 新建并登记这个外部 ID（同一张发票重导只会更新同一行）。
**不用 `.id`**：Odoo 导入界面顶层不提供 Database ID 映射（2026-11-28 实测认不出，不映射就会把「更新」做成新建）。
要动的旧行没有外部 ID → 这个产品停下，请人在 Vendor Pricelists 把这几行导出一次（勾「I want to update data」）生成后重跑。
供应商 / 模板仍用 `name/.id` / `product_tmpl_id/.id`（子字段的 Database ID Odoo 认）。
每行都写全字段，避免空格子把已有值清掉。`…(勿导入)` 列 Odoo 认不出、不会写入，只给人核对。
"""
import datetime as dt
import os
import re
from decimal import Decimal

from openpyxl import Workbook

from common.xlsx import style_sheet, unique_path

THRESH = Decimal("0.02")
WARN_RATIO = Decimal("0.20")
#: 价格条件 / 备注里表示折扣约定的字样（实测：`10% discount`、`20% off from AEP`、`39%off.UVP.`、`Listenpreis minus 14%`）
DISCOUNT_RE = re.compile(r"%|discount|rabatt|\boff|minus|abzug|nachlass|skonto", re.I)
SI_FIELDS = ["name", "product_tmpl_id", "product_id", "min_qty", "price", "date_start", "date_end",
             "remark", "price_condition", "write_date"]
IMPORT_COLS = ["id", "name/.id", "product_tmpl_id/.id", "min_qty", "price", "date_start", "date_end", "remark",
               "动作(勿导入)", "供应商(勿导入)", "品名(勿导入)"]


def del_mark(day):
    return f"DEL-{day:%Y%m%d}"


def _d(s):
    return dt.date.fromisoformat(s) if s else None


def _price(p):
    """Odoo float → Decimal，至少 2 位小数（10.0 → 10.00，9.995 → 9.995）。"""
    if p is None:
        return None
    d, c = Decimal(str(round(p, 4))), Decimal("0.01")
    return d.quantize(c) if d == d.quantize(c) else d


def is_open(r, day):
    ds, de = _d(r["date_start"]), _d(r["date_end"])
    return (ds is None or ds <= day) and (de is None or de >= day)


def discount_note(rows):
    """生效行里写了折扣约定的 价格条件 / 备注 文本；没有返回空串。"""
    notes = [t for r in rows for t in (r.get("price_condition"), r.get("remark")) if t and DISCOUNT_RE.search(t)]
    return " / ".join(dict.fromkeys(notes))


def row_vals(r, **over):
    """已有 supplierinfo 行 → 导入行（全字段，覆盖 over 里给的）。"""
    v = {"id": r.get("xmlid"), "name/.id": r["name"][0], "product_tmpl_id/.id": r["product_tmpl_id"][0],
         "min_qty": r["min_qty"], "price": r["price"], "date_start": _d(r["date_start"]),
         "date_end": _d(r["date_end"]), "remark": r.get("remark") or None}
    v.update(over)
    return v


def new_xmlid(vendor_id, tmpl_id, start):
    return f"__import__.supplierinfo_v{vendor_id}_t{tmpl_id}_{start:%Y%m%d}"


def no_xmlid(rows):
    """要改的旧行里没有外部 ID 的 → 说明文字；都有返回空串。"""
    miss = [r for r in rows if not r.get("xmlid")]
    return ("旧行没有外部 ID（数据库 ID " + ", ".join(str(r["id"]) for r in miss) + "）：在 Vendor Pricelists 把这个产品的行"
            "导出一次（勾 I want to update data）生成外部 ID 后重跑") if miss else ""


def new_vals(vendor_id, tmpl_id, price, start):
    return {"id": new_xmlid(vendor_id, tmpl_id, start), "name/.id": vendor_id, "product_tmpl_id/.id": tmpl_id, "min_qty": 0,
            "price": float(price), "date_start": start, "date_end": None, "remark": None}


def plan(items, sinfos, vendor_id, inv_date, today=None):
    """items: [{tmpl, name, pzn, prices:set(Decimal)}]（按产品模板聚合好的发票行）；
    sinfos: 本供应商在这些模板上的 supplierinfo 行（Odoo search_read 原样）；vendor_id: 新行写的供应商。
    → (导入行列表, 核对行列表)。纯函数。"""
    today = today or dt.date.today()
    by_tmpl = {}
    for r in sinfos:
        by_tmpl.setdefault(r["product_tmpl_id"][0], []).append(r)
    imp, chk = [], []
    for it in items:
        rows = sorted(by_tmpl.get(it["tmpl"], []), key=lambda r: (r["date_start"] or "", r["write_date"] or "", r["id"]))
        opened = [r for r in rows if is_open(r, inv_date)]
        later = [r for r in rows if _d(r["date_start"]) and _d(r["date_start"]) > inv_date]
        ref = opened[-1] if opened else None
        old = _price(ref["price"]) if ref else None
        c = dict(PZN=it["pzn"], 品名=it["name"], 发票价=None, 现价=old,
                 生效行数=len(opened), 差额=None, 涨跌幅=None, 动作="", 说明="")
        chk.append(c)
        if len(it["prices"]) > 1:
            c.update(动作="停", 说明=f"同一发票里单价不同：{sorted(it['prices'])}，未回写，请人定")
            continue
        new = next(iter(it["prices"]))
        c["发票价"] = new
        if new == 0:
            c.update(动作="跳过", 说明="0 元行（附件 / 赠品）不回写")
            continue
        if later:
            c.update(动作="跳过", 说明=f"已有开始日期晚于发票日期的行（{later[-1]['date_start']}，价 "
                                    f"{_price(later[-1]['price'])}），像是补录旧发票，未回写")
            continue
        note = discount_note(opened)
        if note:
            c.update(动作="跳过", 说明=f"有折扣约定，不覆盖：{note}")
            continue
        if old is not None:
            c["差额"] = new - old
            c["涨跌幅"] = (new - old) / old if old > 0 else None
        warn = old is not None and (old <= 0 or abs(new - old) > WARN_RATIO * old)
        tag = "⚠ " if warn else ""
        who = dict(供应商=None, 品名=it["name"])
        touch = opened if len(opened) > 1 else [ref] if ref and abs(new - old) >= THRESH else []
        if it.get("archived") and (touch or not opened):
            # Odoo 导入按 `.id` 找关联记录时不认已归档的（2026-11-28 清理表实测报 No matching record）
            c.update(动作="停", 说明="产品模板已归档，Odoo 导入找不到它：要更新就先取消归档再重跑，否则手改")
            continue
        if no_xmlid(touch):
            c.update(动作="停", 说明=no_xmlid(touch))
            continue
        if not opened:
            imp.append(dict(new_vals(vendor_id, it["tmpl"], new, inv_date), 动作="新增", **who))
            c.update(动作="新增", 说明="产品上还没有这个供应商的生效价")
        elif len(opened) > 1:
            mark = del_mark(today)
            imp += [dict(row_vals(r, remark=mark), 动作="删除标记", **who) for r in opened]
            imp.append(dict(new_vals(vendor_id, it["tmpl"], new, inv_date), 动作="新增", **who))
            c.update(动作=tag + "删旧留新", 说明=f"{len(opened)} 条生效行（价 "
                     f"{', '.join(str(_price(r['price'])) for r in opened)}）打 {mark}，新加一行")
        elif abs(new - old) < THRESH:
            c.update(动作="不变")
        elif _d(ref["date_start"]) == inv_date:
            imp.append(dict(row_vals(ref, price=float(new)), 动作="原地改价", **who))
            c.update(动作=tag + "原地改价", 说明="旧行开始日期就是发票日期")
        else:
            imp.append(dict(row_vals(ref, date_end=inv_date - dt.timedelta(days=1)), 动作="封口", **who))
            imp.append(dict(new_vals(vendor_id, it["tmpl"], new, inv_date), 动作="新增", **who))
            c.update(动作=tag + "变价", 说明=f"旧行结束于 {inv_date - dt.timedelta(days=1)}，新行从 {inv_date} 起")
    return imp, chk


def group_items(lines, tmpl_of, archived=()):
    """po_from_pdf 匹配好的行 → 按产品模板聚合的 items。archived：已归档的模板 id。"""
    items = {}
    for l in lines:
        t = tmpl_of[l["dbid"]]
        it = items.setdefault(t, dict(tmpl=t, name=l["erp_name"], pzn=l["pzn"], prices=set(), archived=t in archived))
        it["prices"].add(l["aep"])
    return list(items.values())


def odoo_fetch(po_xmlid, product_ids):
    """Odoo 只读 → (供应商 ids 元组(PO 供应商 + 其所属公司), 新行写的供应商 id, 供应商名, {产品 id: 模板 id},
    supplierinfo 行, 已归档模板 id 集合)。"""
    from common.odoo_query import connect as _odoo
    od = _odoo()
    mod, name = po_xmlid.split(".", 1)
    x = od.execute("ir.model.data", "search_read", [[["model", "=", "purchase.order"], ["module", "=", mod],
                                                    ["name", "=", name]]], {"fields": ["res_id"]})
    if not x:
        raise LookupError(f"Odoo 里找不到 PO {po_xmlid}")
    po = od.execute("purchase.order", "read", [[x[0]["res_id"]]], {"fields": ["partner_id"]})[0]
    p = od.execute("res.partner", "read", [[po["partner_id"][0]]], {"fields": ["commercial_partner_id"]})[0]
    vendor, vname = p["commercial_partner_id"]
    vids = tuple(sorted({po["partner_id"][0], vendor}))
    prods = od.execute("product.product", "read", [sorted(set(product_ids))], {"fields": ["product_tmpl_id"]})
    tmpl_of = {q["id"]: q["product_tmpl_id"][0] for q in prods}
    si = od.execute("product.supplierinfo", "search_read",
                    [[["name", "in", list(vids)], ["product_tmpl_id", "in", sorted(set(tmpl_of.values()))]]],
                    {"fields": SI_FIELDS})
    attach_xmlids(od, si)
    tids = sorted(set(tmpl_of.values()))
    # _odoo() 带 active_test=False，不显式加 active 条件就会连归档的一起查回来
    active = {t["id"] for t in od.execute("product.template", "search_read", [[["id", "in", tids], ["active", "=", True]]],
                                          {"fields": ["id"]})}
    return vids, vendor, vname, tmpl_of, si, set(tids) - active


def attach_xmlids(od, rows):
    """给 supplierinfo 行挂上外部 ID（r["xmlid"]，没有就 None；多个时优先 __export__）。"""
    got = {}
    ids = [r["id"] for r in rows]
    for k in range(0, len(ids), 5000):
        for x in od.execute("ir.model.data", "search_read", [[["model", "=", "product.supplierinfo"],
                                                              ["res_id", "in", ids[k:k + 5000]]]],
                            {"fields": ["module", "name", "res_id"]}):
            if x["res_id"] not in got or x["module"] == "__export__":
                got[x["res_id"]] = f"{x['module']}.{x['name']}"
    for r in rows:
        r["xmlid"] = got.get(r["id"])


def write_xlsx(path, imp, chk, extra_sheets=(), cols=IMPORT_COLS):
    """导入表（第一张，Odoo 导入时选它；列 = cols）+ 核对表 + 额外 (名称, 行列表) 表。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "导入"
    ws.append(cols)
    for r in imp:
        ws.append([r.get(c, r.get(c.replace("(勿导入)", ""))) for c in cols])
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, dt.date):
                cell.number_format = "yyyy-mm-dd"
    style_sheet(ws, len(cols))
    for title, rows in (("核对", chk),) + tuple(extra_sheets):
        if not rows:
            continue
        w = wb.create_sheet(title)
        cols = list(rows[0])
        w.append(cols)
        for r in rows:
            w.append([float(v) if isinstance(v, Decimal) else v for v in (r[c] for c in cols)])
        style_sheet(w, len(cols))
    wb.save(path)


def report(chk, vname, inv_date):
    print(f"\n采购价核对（供应商 {vname}，发票日期 {inv_date}；PZN / 品名 / 发票价 / 现价 / 生效行数 / 动作 / 说明）")
    for c in chk:
        if c["动作"] == "不变":
            continue
        print(f"    {c['PZN']} | {c['品名']} | {c['发票价']} | {c['现价']} | {c['生效行数']} | {c['动作']} | {c['说明']}")
    n = {}
    for c in chk:
        n[c["动作"].replace("⚠ ", "")] = n.get(c["动作"].replace("⚠ ", ""), 0) + 1
    print("    汇总：" + "，".join(f"{k} {v}" for k, v in n.items()))
    if any(c["动作"].startswith("⚠") for c in chk):
        print("    ⚠ 行涨跌幅超过 20%（或旧价 ≤ 0）：先核对 PDF 原件这几行再导入")
    if any(c["动作"] == "停" for c in chk):
        print("    「停」的产品没有回写：同品两价请定用哪个价后手改；缺外部 ID 的按说明导出一次后重跑；已归档的取消归档后重跑或手改")


def step(lines, po_xmlid, inv_date, out_path, fetch=odoo_fetch, today=None):
    """po_from_pdf 调用入口。返回写出的路径；无需导入时返回 None。"""
    today = today or dt.date.today()
    _, vendor, vname, tmpl_of, si, archived = fetch(po_xmlid, [l["dbid"] for l in lines])
    imp, chk = plan(group_items(lines, tmpl_of, archived), si, vendor, inv_date, today)
    for r in imp:
        r["供应商"] = vname
    report(chk, vname, inv_date)
    if not imp:
        print("    没有要导入的采购价变动，不出采购价更新表。")
        return None
    out = unique_path(out_path)
    write_xlsx(out, imp, chk)
    marks = sum(1 for r in imp if r["动作"] == "删除标记")
    print(f"写出 {out}（导入 {len(imp)} 行）：在 Odoo 的 Purchase → Configuration → Vendor Pricelists 列表（product.supplierinfo；不是产品 / 产品变体列表）导入「导入」表；"
          "导入时首列 id 应自动认成 External ID / 外部 ID；先点「测试」，导入后核对行数。"
          + (f"\n    导入后按 备注 = {del_mark(today)} 筛出 {marks} 行，核对后全选删除。" if marks else ""))
    return out
