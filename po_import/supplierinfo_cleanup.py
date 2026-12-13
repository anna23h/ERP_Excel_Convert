"""一次性清理：同一供应商 × 产品模板同时挂着多条生效价的 product.supplierinfo，只留一条。见 ISSUES [PO 导入] I。

用法：
    python3 -m po_import.supplierinfo_cleanup               # 默认近 12 个月下过 PO 的供应商
    python3 -m po_import.supplierinfo_cleanup --months 24 -o /tmp/x

Odoo 只读。出 `supplierinfo清理_YYYYMMDD.xlsx`：
    导入   要删的行：只有外部 ID（`id`）+ 备注（`remark`）两列会被导入，备注改成 `DEL-YYYYMMDD`（Odoo 导入不能删行）。导入后在 Odoo Purchase → Configuration → Vendor Pricelists
           列表按 备注 = DEL-YYYYMMDD 筛出、核对、全选删除。
    核对   每对一行：留下的那条（开始日期最新，同日取最后修改）、删掉的几条、该供应商最近一次 PO 单价；
           留下的价与最近 PO 单价差 ≥ 0.02 标 ⚠。
    跳过   生效行写了折扣约定（价格条件 / 备注）的对：不动，只列出。
    缺外部ID  要删的行没有外部 ID 的对：不进导入表（Odoo 导入顶层认不出 `.id`，只能按外部 ID 更新）。在 Vendor Pricelists
           按表里的供应商筛选、全选、导出（勾 I want to update data，只导 ID 即可）生成外部 ID 后重跑。
已封口（结束日期早于今天）的历史行不动。规则 2026-11-28 用户定。
已归档的产品模板不清理（2026-11-28 用户定：下架品再动容易造成数据污染）。
「不是真实进货的对手方」（`common/vendor.is_noise_vendor`，全仓唯一名单：测试用虚拟供应商、伪装成供应商的客户）不在清理范围
（2026-11-28 用户定）。
"""
import argparse
import datetime as dt
import os
import sys

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8")

from common.vendor import is_noise_vendor
from common.xlsx import unique_path
from po_import.vendor_price import (SI_FIELDS, THRESH, _price, attach_xmlids, del_mark, discount_note, is_open,
                                    write_xlsx)

#: 只改备注，所以只导 `id` + `remark`：不带供应商 / 产品列，Odoo 就不会去查关联记录
#: （2026-11-28 全量表实测：带 `product_tmpl_id/.id` 时，已归档模板报 No matching record，整表回滚）。
CLEAN_COLS = ["id", "remark", "动作(勿导入)", "供应商(勿导入)", "品名(勿导入)", "价(勿导入)", "开始(勿导入)"]


def plan(sinfos, vendor_ids, last_po, today, archived=frozenset()):
    """sinfos: supplierinfo 行；vendor_ids: 纳入范围的供应商 id 集合；last_po: (供应商 id, 模板 id) → (日期, 单价, PO 号)。
    archived：已归档的产品模板 id，整对不碰。
    → (导入行, 核对行, 跳过行, 缺外部 ID 行)。纯函数；行上要有 xmlid 键（attach_xmlids）。"""
    pairs = {}
    for r in sinfos:
        if (r["name"] and r["product_tmpl_id"] and r["name"][0] in vendor_ids and not is_noise_vendor(r["name"][1])
                and r["product_tmpl_id"][0] not in archived and is_open(r, today)):
            pairs.setdefault((r["name"][0], r["product_tmpl_id"][0]), []).append(r)
    imp, chk, skip, miss = [], [], [], []
    mark = del_mark(today)
    for (vid, tid), rows in sorted(pairs.items(), key=lambda kv: (kv[1][0]["name"][1], kv[1][0]["product_tmpl_id"][1])):
        if len(rows) < 2:
            continue
        rows.sort(key=lambda r: (r["date_start"] or "", r["write_date"] or "", r["id"]))
        keep, drop = rows[-1], rows[:-1]
        base = dict(供应商=keep["name"][1], 产品=keep["product_tmpl_id"][1])
        note = discount_note(rows)
        if note:
            skip.append(dict(base, 生效行数=len(rows), 价=", ".join(str(_price(r["price"])) for r in rows), 折扣约定=note))
            continue
        lack = [r for r in drop if not r.get("xmlid")]
        if lack:
            miss.append(dict(base, 缺外部ID的数据库ID=", ".join(str(r["id"]) for r in lack), 要删行数=len(drop)))
            continue
        po = last_po.get((vid, tid))
        kp = _price(keep["price"])
        warn = po is not None and abs(_price(po[1]) - kp) >= THRESH
        chk.append(dict(base, 留下价=kp, 留下开始=keep["date_start"] or "",
                        删除=" / ".join(f"{_price(r['price'])}（{r['date_start'] or '无开始日期'}）" for r in drop),
                        删除行原备注=" / ".join(r["remark"] for r in drop if r.get("remark")),
                        最近PO单价=_price(po[1]) if po else None, 最近PO日期=po[0] if po else "",
                        最近PO=po[2] if po else "", 标记="⚠ 留下价 ≠ 最近 PO 单价" if warn else ""))
        imp += [dict(id=r["xmlid"], remark=mark, 动作="删除标记", 供应商=base["供应商"], 品名=base["产品"],
                     价=_price(r["price"]), 开始=r["date_start"] or "") for r in drop]
    return imp, chk, skip, miss


def odoo_fetch(months, today):
    """Odoo 只读 → (supplierinfo 行, 纳入的供应商 id 集合, 最近 PO 单价表)。"""
    from common.odoo_query import connect as _odoo
    od = _odoo()
    since = (today - dt.timedelta(days=round(months * 30.44))).isoformat()
    lines = od.execute("purchase.order.line", "search_read",
                       [[["order_id.state", "in", ["purchase", "done"]], ["order_id.date_order", ">=", since],
                         ["display_type", "=", False], ["product_id", "!=", False]]],
                       {"fields": ["partner_id", "product_id", "price_unit", "date_order", "order_id"]})
    pids = sorted({l["partner_id"][0] for l in lines})
    partners = od.execute("res.partner", "read", [pids], {"fields": ["commercial_partner_id"]}) if pids else []
    com = {p["id"]: p["commercial_partner_id"][0] for p in partners}
    vendor_ids = set(pids) | set(com.values())
    prods = od.execute("product.product", "read", [sorted({l["product_id"][0] for l in lines})],
                       {"fields": ["product_tmpl_id"]}) if lines else []
    tmpl_of = {p["id"]: p["product_tmpl_id"][0] for p in prods}
    last_po = {}
    for l in sorted(lines, key=lambda l: l["date_order"]):
        t = tmpl_of[l["product_id"][0]]
        for v in {l["partner_id"][0], com[l["partner_id"][0]]}:
            last_po[(v, t)] = (l["date_order"][:10], l["price_unit"], l["order_id"][1])
    si = od.execute("product.supplierinfo", "search_read", [[["name", "in", sorted(vendor_ids)]]],
                    {"fields": SI_FIELDS})
    attach_xmlids(od, si)
    archived = {t["id"] for t in od.execute("product.template", "search_read", [[["active", "=", False]]], {"fields": ["id"]})}
    return si, vendor_ids, last_po, archived


def main():
    ap = argparse.ArgumentParser(description="清理同一供应商 × 产品多条生效的 supplierinfo（只出导入表，Odoo 只读）")
    ap.add_argument("--months", type=int, default=12, help="纳入近 N 个月下过 PO 的供应商（默认 12）")
    ap.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    a = ap.parse_args()
    today = dt.date.today()
    si, vids, last_po, archived = odoo_fetch(a.months, today)
    imp, chk, skip, miss = plan(si, vids, last_po, today, archived)
    outdir = a.outdir or os.path.join("output", f"{today:%Y%m%d}")
    os.makedirs(outdir, exist_ok=True)
    print(f"近 {a.months} 个月下过 PO 的供应商 {len(vids)} 个（含所属公司）；多条生效的对：清理 {len(chk)}、"
          f"带折扣约定跳过 {len(skip)}、缺外部 ID 暂缓 {len(miss)}；要删 {len(imp)} 行；留下价 ≠ 最近 PO 单价 {sum(1 for c in chk if c['标记'])} 对")
    if miss:
        vs = sorted({m["供应商"] for m in miss})
        print(f"缺外部 ID 的 {len(miss)} 对涉及供应商 {len(vs)} 个：{'、'.join(vs[:15])}{' …' if len(vs) > 15 else ''}\n"
              "  在 Vendor Pricelists 按这些供应商筛选、全选、导出（勾 I want to update data，只导 ID）后重跑本脚本。")
    if not imp and not miss:
        print("没有要清理的。")
        return
    out = unique_path(os.path.join(outdir, f"supplierinfo清理_{today:%Y%m%d}.xlsx"))
    write_xlsx(out, imp, chk, (("跳过", skip), ("缺外部ID", miss)), cols=CLEAN_COLS)
    print(f"写出 {out}\n  1. 在 Odoo Purchase → Configuration → Vendor Pricelists 列表（不是产品 / 产品变体列表）导入「导入」表（只有 id / remark 两列要导入，id 认成外部 ID；先点「测试」）；\n"
          f"  2. 列表按 备注 = {del_mark(today)} 筛选，数量应为 {len(imp)}，抽查后全选删除。")


if __name__ == "__main__":
    main()
