"""给现有没填号的 SO 回填 Bestellung 号（Customer Reference），一次性工具（2026-11-28 `[SO 导入] H`）。

用法：
    python3 -m so_import.backfill_ref <Bestellung PDF 文件夹> [--since 2026-09-01]
    python3 -m so_import.backfill_ref <文件夹> --assign S04094=10194763,10195753 S04153=10194763
    python3 -m so_import.backfill_ref <文件夹> -o /tmp/x      # 输出目录（默认 output/YYYYMMDD）

[SO 导入] G 起新建的 SO 会带号；这个工具补之前建的。文件夹里放客户的 Bestellung PDF（子文件夹也读），
脚本只读拉 `--since` 起所有未取消的 `S…` 销售单行，逐张 PDF 对逐张 SO 按行比：
**PZN 相同、数量相同、去税净价差 ≤ 1 分**算一行命中（SO 去税净价 = price_unit × (1 − 折扣) ÷ (1 + 含税税率)）。
只有命中 ≥ 一半 PDF 行的 SO 才算候选——同一客户常按同量同价复购，零星几行撞上是巧合。

出一个 xlsx，三张 sheet：
    回填导入：只收「PDF 与 SO 逐行完全一致，且这张 PDF 只命中这张 SO、这张 SO 也只被这张 PDF 命中」的对子，
              外加 `--assign` 指定的（用户裁决后的合并单 / 拆单）。列 = ID / Order Reference / Customer Reference，
              在 Odoo 里导入即可（只改 client_order_ref；ID 是 SO 的外部 ID）。
    核对：每张 PDF 一行——状态、最佳候选与命中数、其他候选，以及要人看的说明。
    无 PDF 的 SO：涉及到的客户里，范围内没被任何 PDF 命中、也还没有号的 SO。

要人看的一律**不进导入表**（重复建单、合并单、部分重合、SO 已有别的号、SO 没有外部 ID……），
用户确认后用 `--assign SO号=号[,号]` 重跑才写进去（合并单写逗号分隔，拆单每张 SO 写同一个号，用户 11-28 定）。

只读 Odoo，只出文件。PDF 解析、收件公司护栏、认号复用 `so_from_pdf`（同一家版式）。
"""
import argparse
import datetime as dt
import os
import sys
from decimal import Decimal

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8")

from openpyxl import Workbook

from common.xlsx import style_sheet, unique_path
from so_import.so_from_pdf import (StopError, check_recipient, parse_order_no, parse_text, pzn8, read_pdf,
                                   ref_numbers)

TOL = Decimal("0.01")
IMPORT_COLS = ["ID", "Order Reference", "Customer Reference"]


def load_pdfs(folder, reader=read_pdf):
    """→ [dict(file, no, lines | error)]；单张 PDF 出问题只记下来，不停整批。"""
    out = []
    for root, _, files in os.walk(folder):
        for f in sorted(files):
            if not f.lower().endswith(".pdf"):
                continue
            path = os.path.join(root, f)
            rec = dict(file=os.path.relpath(path, folder))
            try:
                texts = reader(path)
                check_recipient(texts)
                rec["lines"], _ = parse_text(texts)
                rec["no"] = parse_order_no(texts)
            except StopError as e:
                rec["error"] = str(e)
            out.append(rec)
    return sorted(out, key=lambda r: (r.get("no") or "~", r["file"]))


def line_hit(pl, so_lines):
    return any(sl["pzn"] == pl["pzn"] and sl["qty"] == pl["qty"] and abs(sl["net"] - pl["netto"]) <= TOL
               for sl in so_lines)


def score(pdf, so):
    """→ PDF 行里命中的行数。"""
    return sum(1 for pl in pdf["lines"] if line_hit(pl, so["lines"]))


def is_exact(pdf, so, hits):
    return hits == len(pdf["lines"]) == len(so["lines"])


def classify(pdfs, sos, assign=None):
    """pdfs：load_pdfs 的结果；sos：[dict(name, xmlid, ref, partner, state, lines=[dict(pzn, qty, net)])]。

    → (导入行 [(xmlid, SO号, 号)], 核对行 [dict], 无 PDF 的 SO [dict])。
    """
    assign = assign or {}
    by_name = {s["name"]: s for s in sos}
    good, dup_files, seen = [], [], set()
    for p in pdfs:                              # 同一个号存了几份 PDF：只用第一份，其余记一行
        if "error" in p:
            continue
        if p["no"] in seen:
            dup_files.append(p)
            continue
        seen.add(p["no"])
        good.append(p)
    hits = {}                                   # (PDF 下标, SO 号) → 命中行数
    for i, p in enumerate(good):
        for s in sos:
            h = score(p, s)
            if h:
                hits[i, s["name"]] = h
    # 只算「强命中」（≥ 一半 PDF 行）：同一客户常按同量同价复购，零星几行撞上是巧合，不当候选
    strong = {k: h for k, h in hits.items() if 2 * h >= len(good[k[0]]["lines"])}
    pdf_cands = {i: sorted(((n, h) for (j, n), h in strong.items() if j == i), key=lambda x: -x[1])
                 for i in range(len(good))}
    so_cands = {}
    for (i, n) in strong:
        so_cands.setdefault(n, set()).add(i)

    imports, checks, used = [], [], set()
    for i, p in enumerate(good):
        cands = pdf_cands[i]
        row = dict(file=p["file"], no=p["no"], n=len(p["lines"]),
                   best=cands[0][0] if cands else "", best_hits=cands[0][1] if cands else 0,
                   best_so_lines=len(by_name[cands[0][0]]["lines"]) if cands else 0,
                   others="；".join(f"{n} {h}/{len(p['lines'])}" for n, h in cands[1:]),
                   state="", note="")
        holders = [s["name"] for s in sos if p["no"] in ref_numbers(s["ref"])]
        if not cands:
            weak = sorted(((n, h) for (j, n), h in hits.items() if j == i), key=lambda x: -x[1])
            row["state"] = "无对应 SO"
            row["note"] = (f"已挂在 {', '.join(holders)}" if holders else
                           f"没有 SO 对上一半以上的行" + (f"（最多 {weak[0][0]} {weak[0][1]} 行）" if weak else ""))
        else:
            best = by_name[cands[0][0]]
            exact = [n for n, h in cands if is_exact(p, by_name[n], h)]
            if len(cands) == 1 and exact and so_cands[best["name"]] == {i}:
                if p["no"] in ref_numbers(best["ref"]):
                    row["state"], row["note"] = "已有同号", "无需回填"
                elif ref_numbers(best["ref"]):
                    row["state"], row["note"] = "SO 已有别的号", f"{best['name']} 的 ref 是「{best['ref']}」，要人定"
                elif not best["xmlid"]:
                    row["state"], row["note"] = "SO 无外部 ID", f"先在 Odoo 里导出一次 {best['name']} 再重跑"
                elif [h for h in holders if h != best["name"]]:
                    row["state"], row["note"] = "号已挂在别的 SO", f"{', '.join(holders)}，要人看"
                else:
                    row["state"] = "自动回填"
                    imports.append((best["xmlid"], best["name"], p["no"]))
                    used.add(best["name"])
            elif len(exact) >= 1 and len(cands) > 1:
                row["state"] = "疑似重复建单"
                row["note"] = (f"逐行一致的 SO：{', '.join(exact)}；另有 "
                               + ", ".join(n for n, _ in cands if n not in exact) + " 部分重合——同一张单是否建了两张 SO？")
            elif exact:
                row["state"] = "SO 混有别的单"
                others = sorted({good[j]["no"] for j in so_cands[best["name"]] if j != i})
                row["note"] = f"{best['name']} 与本 PDF 逐行一致，但也命中 {', '.join(others)}"
            else:
                row["state"] = "部分重合"
                row["note"] = (f"最佳 {best['name']} 命中 {cands[0][1]}/{len(p['lines'])} 行（该 SO 共 "
                               f"{len(best['lines'])} 行）——合并单 / 拆单 / 改过数量？")
        checks.append(row)

    for p in dup_files:
        checks.append(dict(file=p["file"], no=p["no"], n=len(p["lines"]), best="", best_hits="", best_so_lines="",
                           others="", state="PDF 重复", note="同一个号已有一份 PDF，这份不再比对"))
    for p in pdfs:
        if "error" in p:
            checks.append(dict(file=p["file"], no=p.get("no", ""), n="", best="", best_hits="", best_so_lines="",
                               others="", state="PDF 读不了", note=p["error"]))

    for name, nos in assign.items():
        s = by_name.get(name)
        if not s:
            raise StopError(f"--assign {name}：不在 --since 范围内的未取消 SO 里")
        own = ref_numbers(s["ref"])
        if own and not own <= set(nos):
            raise StopError(f"--assign {name}：这张 SO 已有号「{s['ref']}」，和指定的 {nos} 不符")
        if not s["xmlid"]:
            raise StopError(f"--assign {name}：没有外部 ID，先在 Odoo 里导出一次这张 SO")
        imports = [r for r in imports if r[1] != name] + [(s["xmlid"], name, ", ".join(nos))]
        used.add(name)

    partners = {by_name[n]["partner"] for (_, n) in strong}
    matched = {n for (_, n) in strong}
    orphans = [dict(name=s["name"], state=s["state"], ref=s["ref"], n=len(s["lines"]))
               for s in sos if s["partner"] in partners and s["name"] not in matched and s["name"] not in used
               and not ref_numbers(s["ref"])]
    return sorted(imports, key=lambda r: r[1]), checks, orphans


def odoo_sos(since):
    """Odoo 只读：--since 起未取消的 `S…` 销售单及其产品行（PZN / 数量 / 去税净价）。"""
    from odoo_api.odoo_client import Odoo, m2o_name
    od = Odoo.connect(context={"active_test": False}, verbose=False)
    sos = od.search_read_all("sale.order", [["date_order", ">=", since], ["state", "!=", "cancel"],
                                            ["name", "=like", "S%"]],
                             ["name", "client_order_ref", "partner_id", "state"])
    ids = [s["id"] for s in sos]
    lines = od.search_read_all("sale.order.line", [["order_id", "in", ids], ["display_type", "=", False],
                                                   ["product_id", "!=", False]],
                               ["order_id", "product_id", "product_uom_qty", "price_unit", "discount", "tax_id"])
    pids = sorted({l["product_id"][0] for l in lines})
    pzn = {p["id"]: p["pzn"] for p in od.execute("product.product", "read", [pids, ["pzn"]])} if pids else {}
    tids = sorted({t for l in lines for t in l["tax_id"]})
    taxes = {t["id"]: t for t in od.execute("account.tax", "read", [tids, ["amount", "price_include"]])} if tids else {}
    xd = od.search_read_all("ir.model.data", [["model", "=", "sale.order"], ["res_id", "in", ids]],
                            ["res_id", "module", "name"])
    xmlid = {}
    for x in xd:
        xmlid.setdefault(x["res_id"], f"{x['module']}.{x['name']}")
    by_so = {}
    for l in lines:
        p = pzn.get(l["product_id"][0])
        if not p:
            continue
        inc = sum((Decimal(str(taxes[t]["amount"])) for t in l["tax_id"] if taxes[t]["price_include"]), Decimal(0))
        net = Decimal(str(l["price_unit"])) * (1 - Decimal(str(l["discount"] or 0)) / 100) / (1 + inc / 100)
        by_so.setdefault(l["order_id"][0], []).append(dict(pzn=pzn8(p), qty=int(round(l["product_uom_qty"])), net=net))
    return [dict(name=s["name"], xmlid=xmlid.get(s["id"], ""), ref=s["client_order_ref"] or "",
                 partner=m2o_name(s["partner_id"]), state=s["state"], lines=by_so.get(s["id"], []))
            for s in sos]


def write(out, imports, checks, orphans):
    wb = Workbook()
    ws = wb.active
    ws.title = "回填导入"
    ws.append(IMPORT_COLS)
    for r in imports:
        ws.append(list(r))
    style_sheet(ws, len(IMPORT_COLS))
    head = ["PDF", "Bestellung 号", "PDF 行数", "最佳候选 SO", "命中行", "该 SO 行数", "其他候选", "状态", "说明"]
    ws = wb.create_sheet("核对")
    ws.append(head)
    for c in checks:
        ws.append([c["file"], c["no"], c["n"], c["best"], c["best_hits"], c["best_so_lines"], c["others"],
                   c["state"], c["note"]])
    style_sheet(ws, len(head), left_cols={"PDF", "其他候选", "说明"})
    ws = wb.create_sheet("无 PDF 的 SO")
    ws.append(["SO", "状态", "现有 ref", "产品行数"])
    for o in orphans:
        ws.append([o["name"], o["state"], o["ref"], o["n"]])
    style_sheet(ws, 4)
    wb.save(out)


def run(folder, since, outdir=None, assign=None, sos_fn=odoo_sos, reader=read_pdf):
    pdfs = load_pdfs(folder, reader)
    if not pdfs:
        raise StopError(f"{folder} 里没有 PDF")
    imports, checks, orphans = classify(pdfs, sos_fn(since), assign)
    outdir = outdir or os.path.join("output", f"{dt.date.today():%Y%m%d}")
    os.makedirs(outdir, exist_ok=True)
    out = unique_path(os.path.join(outdir, f"回填CustomerRef_{dt.date.today():%Y%m%d}.xlsx"))
    write(out, imports, checks, orphans)
    print(f"PDF {len(pdfs)} 份；回填导入 {len(imports)} 张 SO；无 PDF 的 SO {len(orphans)} 张")
    print("\n| PDF | Bestellung 号 | 最佳候选 | 命中 | 状态 | 说明 |\n|---|---|---|---|---|---|")
    for c in checks:
        hit = f"{c['best_hits']}/{c['n']}（SO {c['best_so_lines']} 行）" if c["best"] else ""
        print(f"| {c['file']} | {c['no']} | {c['best']} | {hit} | {c['state']} | {c['note']} |")
    if imports:
        print("\n回填导入：" + "；".join(f"{n} ← {no}" for _, n, no in imports))
    if orphans:
        print("\n无 PDF 的 SO：" + ", ".join(o["name"] for o in orphans))
    print(f"\n✓ {out}")
    return out


def main():
    ap = argparse.ArgumentParser(description="给现有 SO 回填 Bestellung 号（Customer Reference）")
    ap.add_argument("folder", help="Bestellung PDF 文件夹（子文件夹也读）")
    ap.add_argument("--since", default="2026-09-01", help="只看这天起的 SO（默认 2026-09-01，用户 11-28 定）")
    ap.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    ap.add_argument("--assign", nargs="+", default=[], metavar="SO=号[,号]",
                    help="用户裁决后指定：合并单写多个号，拆单每张 SO 写同一个号")
    a = ap.parse_args()
    assign = {}
    for kv in a.assign:
        if "=" not in kv:
            ap.error(f"--assign 要写成 SO号=号[,号]：{kv}")
        k, v = kv.split("=", 1)
        nos = [n.strip() for n in v.split(",") if n.strip()]
        if not nos or not all(n.isdigit() for n in nos):
            ap.error(f"--assign 的号只能是数字：{kv}")
        assign[k.strip()] = nos
    try:
        run(a.folder, a.since, a.outdir, assign)
    except StopError as e:
        print(f"\n✗ {e}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
