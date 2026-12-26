#!/usr/bin/env python3
"""入库表带客户分货（erp-private#10）：Odoo 入库单导出 → `Lot_Entry_*.xlsx` + 「分货」列 + 「客户到货」页。

    python3 -m direct_ship.receipt_split <入库单导出.xlsx> [--list 预定.xlsx] [--redo WH/IN/…] [-o 目录]

客户还要多少：config.py `DIRECT_SHIP_CUSTOMERS` 里每张主单 = 主单未发 − 客户仓库在手 − 在途（同 direct_ship stock 的「待补」）；
没有主单的客户用 --list（列 客户 / PZN / 数量）。客户代号 = 单号前缀的第一个字母，或预定表里写的。

分配：主仓现货先用 → 再分这批到货；都不够时先给已下单待发的（订单池，下单时间早的先），再给囤货。
只给这次导出里的入库单分。分过的记在 output/direct_ship/分货记录.json：同一张单再出现沿用原分法，新单先扣掉已分的。
货没进主仓账面前按记录扣；验证入库后，有主单的客户改由主仓现货覆盖（原来分给谁的谁先用），
没有主单的客户在同一份预定表用着的时候一直按记录扣。

填好以后由 lot_entry 第二步（VOTool「入库批次」）顺带出 `客户到货_*.xlsx`。只读 Odoo。
退出码：0 成功；1 输入错误；2 护栏停下。
"""
import argparse
import hashlib
import importlib.util
import json
import os
import sys
from collections import Counter, OrderedDict, defaultdict
from datetime import date, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from openpyxl import load_workbook  # noqa: E402

from direct_ship import direct_ship as D  # noqa: E402
from direct_ship import order_pool as P  # noqa: E402


def _load_lot_entry():
    """按文件路径载入 lot_entry/lot_entry.py（登记过的例外：录入表格式归它管，这里只借用；载入方式同 return_intake）。"""
    name = "_receipt_split_lot_entry"
    if name not in sys.modules:
        spec = importlib.util.spec_from_file_location(name, os.path.join(ROOT, "lot_entry", "lot_entry.py"))
        sys.modules[name] = m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
    return sys.modules[name]


L = _load_lot_entry()
EPS = D.EPS
LIST_HEADS = (("客户",), ("PZN", "商品PNZ码", "商品PZN码", "商品码"), ("数量", "下单数量", "预定数量"))


def record_path():
    return os.path.join(ROOT, "output", "direct_ship", "分货记录.json")


def load_record():
    try:
        with open(record_path(), encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return {}


def save_record(rec):
    p = record_path()
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p + ".tmp", "w", encoding="utf-8") as f:
        json.dump(rec, f, ensure_ascii=False, indent=1)
    os.replace(p + ".tmp", p)


# --------------------------------------------------------------------------
# 预定表
# --------------------------------------------------------------------------
def read_list(path):
    """→ ({(客户, 码): 件数}, 内容指纹)。任何一行读不懂就停。"""
    rows = D.read_sheet_rows(path)
    for i, r in enumerate(rows[:10]):
        head = [str(v or "").strip() for v in r]
        pos = [next((head.index(n) for n in names if n in head), None) for names in LIST_HEADS]
        if None not in pos:
            break
    else:
        raise D.InputError(f"{os.path.basename(path)}：找不到表头，要有三列：客户、PZN、数量")
    want, bad = Counter(), []
    for k, r in enumerate(rows[i + 1:], start=i + 2):
        cust, code, q = (r[p] if p < len(r) else None for p in pos)
        if all(v in (None, "") for v in (cust, code, q)):
            continue
        cust, code, q = str(cust or "").strip().upper(), norm(code), L.num(q)
        if not cust or not code or not q or q <= 0 or q != int(q):
            bad.append(str(k))
            continue
        want[(cust, code)] += int(q)
    if bad:
        raise D.StopError(f"{os.path.basename(path)} 第 {'、'.join(bad)} 行读不懂（客户 / PZN / 数量要都有，数量是正整数）")
    if not want:
        raise D.InputError(f"{os.path.basename(path)}：没有数据行")
    mark = hashlib.sha256(json.dumps(sorted([*k, v] for k, v in want.items())).encode()).hexdigest()[:12]
    return dict(want), mark


def norm(v):
    return D.norm_code(v) if v not in (None, "") else ""


class Codes:
    """同一产品的几个码（编码里的旧 PZN、品名里的 New PZN）归到一个：实物上印的那个。"""

    def __init__(self):
        self.to = {}

    def add(self, code, name, pzn=""):
        old = norm((code or "").removesuffix("_GW").rsplit("_", 1)[-1]) or norm(pzn)
        key = norm(L.new_pzn(name)) if L.new_pzn(name) else old
        for c in (old, norm(pzn)):
            if c:
                self.to.setdefault(c, key)
        self.to[key] = key
        return key

    def __call__(self, c):
        return self.to.get(c, c)


# --------------------------------------------------------------------------
# 分配（纯计算）
# --------------------------------------------------------------------------
def demands(cust, code, gap, have, orders, claim=0):
    """一个客户一个产品还要的 gap 件拆成有先后的几笔 → [(顺序键, cust, code, qty)]。

    claim = 以前分给这个客户、已进主仓账面的件数（最先）；orders = [(下单时间, 件数)] 待发订单，
    客户仓库里已有的 have 件先抵最早的；剩下的是囤货（最后）。
    """
    out = []
    first = min(claim, gap)
    if first > EPS:
        out.append(((0, ""), cust, code, first))
        gap -= first
        have += first
    for t, q in sorted(orders, key=lambda o: o[0] or "9999"):
        used = min(have, q)
        have -= used
        q = min(q - used, gap)
        if q > EPS:
            out.append(((1, t or "9999"), cust, code, q))
            gap -= q
    if gap > EPS:
        out.append(((2, ""), cust, code, gap))
    return out


def allot(wants, wh_free, moves):
    """wants: demands 的结果合起来；wh_free: {code: 件数}；moves: [(move_id, code, 可分件数)]。

    → (用主仓现货 {(cust, code): q}, 分法 {move_id: OrderedDict(cust → q)})。
    """
    free, left = dict(wh_free), {m: q for m, _, q in moves}
    by_code = defaultdict(list)
    for m, code, _ in moves:
        by_code[code].append(m)
    from_wh, split = defaultdict(float), defaultdict(OrderedDict)
    for _, cust, code, q in sorted(wants, key=lambda w: w[0]):
        t = min(q, max(free.get(code, 0), 0))
        if t > EPS:
            free[code] -= t
            from_wh[(cust, code)] += t
            q -= t
        for m in by_code[code]:
            t = min(q, left[m])
            if t > EPS:
                left[m] -= t
                split[m][cust] = split[m].get(cust, 0) + t
                q -= t
    return dict(from_wh), dict(split)


def keep_old(rec, pickings, redo=()):
    """以前分过、这次又导出的行 → (沿用的分法 {move_id: {cust: q}}, 提示)。数量改过的按新数量截，并提醒重打。"""
    kept, warns = {}, []
    for pk in pickings.values():
        ref = str(pk["ref"])
        old = rec.get(ref)
        if not old or ref in redo:
            continue
        changed = [m for m, mv in pk["moves"].items() if m not in old["moves"] or old["moves"][m]["soll"] != mv["demand"]]
        gone = [m for m in old["moves"] if m not in pk["moves"]]
        if changed or gone:
            warns.append(f"{ref} 在 {old['date']} 出过表，之后改过（{len(changed) + len(gone)} 个产品的数量或行变了）——原来打印的那份作废，用这份")
        for m, mv in pk["moves"].items():
            if m in old["moves"]:
                left, kept[m] = mv["demand"], OrderedDict()
                for c, q in old["moves"][m]["split"].items():
                    t = min(q, left)
                    left -= t
                    if t > EPS:
                        kept[m][c] = t
    return kept, warns


# --------------------------------------------------------------------------
# Odoo 只读
# --------------------------------------------------------------------------
def master_state(od, master, codes):
    """→ dict(cust, gap {code: q}, have {code: q}, names, pids {pid: code})。"""
    letter = D.customer_conf(master)["prefix"][0]
    mso, batches = D.load_master(od, master)
    daily, _, _ = D.load_children(od, master)
    pids, names = {}, {}
    for b in batches:
        name = b["name"].strip().split("\n")[0]
        pids[b["product_id"]] = codes.add(b["code"], name, b["pzn"])
        names.setdefault(pids[b["product_id"]], L.split_product(name)[1])
    gap, have = defaultdict(float), defaultdict(float)
    for r in D.stock_plan(od, mso, batches, daily)[0]:
        c = pids[r["pid"]]
        gap[c] += r["gap"]
        have[c] += max(r["onhand"] + r["incoming"] - r["undeliv"], 0)
    return dict(cust=letter, gap=dict(gap), have=dict(have), names=names, pids=pids, loc=mso["stock_loc"])


def pending_orders(master, codes):
    """订单池里待发的 → {code: [(下单时间, 件数)]}；没配订单池 → None。"""
    from common import localconf
    pool = ((localconf.get(D.CUSTOMERS_CONF) or {}).get(master) or {}).get("pool")
    if not pool:
        return None
    out, subst = defaultdict(list), D.subst_conf()
    for l in P.open_lines(P.replay(P.load_events(P.pool_dir(pool)), subst)[0]):
        code = next((c for c in D.candidates(l["code"], subst) if codes(c) in codes.to), l["code"])
        out[codes(code)].append((l["time"], l["qty"]))
    return dict(out)


def past_moves(od, rec, current, codes):
    """以前分过、这次没导出的单 → (还没入库的 {(cust, code): q}, 已入库的 {(cust, code, 预定表指纹): q})。"""
    refs = sorted(set(rec) - current)
    if not refs:
        return {}, {}
    ps = od.search_read_all("stock.picking", [["name", "in", refs]], ["id", "name", "state"])
    state = {p["name"]: p["state"] for p in ps}
    done = [p["id"] for p in ps if p["state"] == "done"]
    real = defaultdict(float)                    # 实收可能比分的少
    if done:
        mv = od.search_read_all("stock.move", [["picking_id", "in", done], ["state", "=", "done"]],
                                ["product_id", "picking_id", "quantity_done"])
        name_of = {p["id"]: p["name"] for p in ps}
        for m in mv:
            code, name = L.split_product(m["product_id"][1])
            real[(name_of[D._id(m["picking_id"])], codes.add(code, name))] += m["quantity_done"]
    open_, stocked = defaultdict(float), defaultdict(float)
    for ref in refs:
        for m in rec[ref]["moves"].values():
            code = codes(m["pzn"])
            for c, q in m["split"].items():
                if state.get(ref) == "done":
                    t = min(q, max(real[(ref, code)], 0))
                    real[(ref, code)] -= t
                    stocked[(c, code, rec[ref].get("lists", {}).get(c, ""))] += t
                elif state.get(ref) not in (None, "cancel"):
                    open_[(c, code)] += q
    return dict(open_), dict(stocked)


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def cmd(export, list_path=None, redo=(), out=None):
    from common import localconf
    pickings = L.read_export(load_workbook(export).active)
    if any(not pk["ref"] for pk in pickings.values()):
        raise D.InputError("导出里没有 Reference（WH/IN 单号）列，没法记住哪张单分过——把 Reference 加进导出模板")
    codes, rec, warns = Codes(), load_record(), []
    refs = {str(pk["ref"]) for pk in pickings.values()}
    miss = sorted(set(redo) - refs)
    if miss:
        raise D.InputError(f"--redo 的单不在这份导出里：{'、'.join(miss)}")

    prods, soll, moves = {}, Counter(), []
    for pid, pk in sorted(pickings.items(), key=lambda kv: L._ref_key(kv[1], kv[0])):
        for mid, mv in pk["moves"].items():
            code, name = L.split_product(mv["product"])
            key = codes.add(code, name)
            prods.setdefault(key, name)
            soll[key] += mv["demand"]
            moves.append((mid, key, mv["demand"]))

    od = D.connect()
    masters = [master_state(od, m, codes) | {"no": m} for m in (localconf.get(D.CUSTOMERS_CONF) or {})]
    own = {m["cust"] for m in masters}
    if len(own) != len(masters):
        raise D.InputError(f"{D.CUSTOMERS_CONF} 里两张主单的前缀首字母相同，客户代号分不开")
    listed, mark = read_list(list_path) if list_path else ({}, "")
    clash = sorted({c for c, _ in listed} & own)
    if clash:
        warns.append(f"预定表里的 {'、'.join(clash)} 有主单，以主单为准，没用预定表的数")
    listed = {k: q for k, q in listed.items() if k[0] not in own}

    pid_code = {p: c for m in masters for p, c in m["pids"].items()}
    names = {c: n for m in masters for c, n in m["names"].items()}
    lack = {c for _, c in listed if codes(c) not in pid_code.values()}
    found = D.find_products(od, lack) if lack else {}
    for c, p in found.items():
        code, name = L.split_product(p["name"])
        pid_code[p["id"]] = codes.add(code or p["code"], name)
        names.setdefault(codes(c), name)
    names.update(prods)
    unknown = sorted(c for c in lack if c not in found and codes(c) not in prods)
    if unknown:
        warns.append("预定表里这些 PZN 在 Odoo 找不到（或不止一个产品），主仓现货查不了：" + "、".join(unknown))

    gap = {(m["cust"], c): q for m in masters for c, q in m["gap"].items()}
    for (cust, c), q in listed.items():
        gap[(cust, codes(c))] = gap.get((cust, codes(c)), 0) + q
    wh_loc, _ = D.source_wh(od)
    wh = defaultdict(float)
    for pid, q in D.wh_usable(od, wh_loc, set(pid_code))[0].items():
        wh[pid_code[pid]] += q

    kept, w = keep_old(rec, pickings, redo)
    warns += w
    open_, stocked = past_moves(od, rec, refs, codes)
    claim = defaultdict(float)
    for k, q in open_.items():
        gap[k] = gap.get(k, 0) - q
    for (cust, c, lst), q in stocked.items():
        if cust in own:
            claim[(cust, c)] += q
        elif lst == mark and mark:               # 同一份预定表还在用：这些货在主仓账面上，但已经是客户的
            gap[(cust, c)] = gap.get((cust, c), 0) - q
            wh[c] -= q
    show = {k: q for k, q in gap.items() if q > EPS}               # 客户预定 = 还要的，含这次沿用的
    code_of = {m: c for m, c, _ in moves}
    for m, sp in kept.items():
        for cust, q in sp.items():
            k = (cust, code_of[m])
            gap[k] = gap.get(k, 0) - q
            show.setdefault(k, q)

    wants = []
    for m in masters:
        orders = pending_orders(m["no"], codes)
        if orders is None:
            warns.append(f"{m['no']}（{m['cust']}）没配订单池，不知道哪些已下单，全按囤货排在后面")
        for (cust, c), q in gap.items():
            if cust == m["cust"] and q > EPS:
                wants += demands(cust, c, q, m["have"].get(c, 0), (orders or {}).get(c, []), claim.get((cust, c), 0))
    wants += [((2, ""), cust, c, q) for (cust, c), q in gap.items() if cust not in own and q > EPS]
    from_wh, split = allot(wants, wh, [(m, c, q - sum(kept.get(m, {}).values())) for m, c, q in moves])
    for m, sp in kept.items():
        cur = split.setdefault(m, OrderedDict())
        for cust, q in sp.items():
            cur[cust] = cur.get(cust, 0) + q
    split = {m: OrderedDict((c, L.clean_num(q)) for c, q in sp.items()) for m, sp in split.items() if sp}

    got = defaultdict(float)
    for m, sp in split.items():
        for cust, q in sp.items():
            got[(cust, code_of[m])] += q
    rows = [dict(cust=cust, pzn=c, name=names.get(c, ""), want=L.clean_num(q), wh=L.clean_num(from_wh.get((cust, c), 0)),
                 moves=[m for m, code, _ in moves if code == c]) for (cust, c), q in show.items()]
    rows.sort(key=lambda r: (r["cust"], r["name"].casefold(), r["pzn"]))

    need = defaultdict(list)
    for (cust, c), q in show.items():
        need[c].append((cust, q))
    over = [(c, soll[c], sum(q for _, q in ls)) for c, ls in need.items()
            if soll[c] > sum(q for _, q in ls) + EPS]
    if over:
        warns.append(f"{len(over)} 个产品应收比客户还要的多（给主仓的，或重复下单）：" + "、".join(
            f"{c} 应收 {D.fmt_q(a)} / 客户要 {D.fmt_q(b)}" for c, a, b in sorted(over)))
    tight = [c for c, ls in need.items() if len(ls) > 1
             and any(q - from_wh.get((cu, c), 0) - got.get((cu, c), 0) > EPS for cu, q in ls)]
    if tight:
        warns.append("几个客户都要、这批不够分：" + "、".join(
            f"{c}（{'，'.join(f'{cu} 要 {D.fmt_q(q)} 分到 {D.fmt_q(got.get((cu, c), 0) + from_wh.get((cu, c), 0))}' for cu, q in need[c])}）"
            for c in sorted(tight)))

    path = os.path.join(D.outdir_for(out), f"Lot_Entry_{datetime.now():%Y%m%d-%H%M%S}.xlsx")
    n = L.build_entry(pickings, path, dict(moves=split, rows=rows))
    today = date.today().isoformat()
    for pk in pickings.values():
        ref = str(pk["ref"])
        lists = {} if ref in redo else dict(rec.get(ref, {}).get("lists", {}))
        used = {c for m in pk["moves"] for c in split.get(m, {}) if c not in own}
        lists.update({c: mark for c in used if mark and not lists.get(c)})
        rec[ref] = dict(date=today, lists=lists, moves={m: dict(pzn=code_of[m], soll=mv["demand"], split=split.get(m, {}))
                                                        for m, mv in pk["moves"].items()})
    save_record(rec)
    per = Counter()
    for sp in split.values():
        per.update(sp)
    old = sorted({str(pk["ref"]) for pk in pickings.values() if any(m in kept for m in pk["moves"])})
    msg = [f"入库单 {len(pickings)} 张，产品 {n} 行；分给客户：" + ("、".join(f"{c} {D.fmt_q(q)} 件" for c, q in sorted(per.items())) or "无")]
    if old:
        msg.append(f"· {len(old)} 张以前出过，沿用原来的分法：{'、'.join(old)}（要重分加 --redo 单号）")
    late = Counter(r["cust"] for r in rows if not r["moves"] and r["wh"] < r["want"] - EPS)
    if late:
        msg.append("· 客户要、这批没有的产品：" + "、".join(f"{c} {k} 个" for c, k in sorted(late.items())) + "（见「客户到货」页的 未到）")
    return path, msg + [f"⚠ {w}" for w in warns]


def main(argv=None):
    ap = argparse.ArgumentParser(description="入库表带客户分货（erp-private#10）")
    ap.add_argument("export", help="Odoo 入库单导出（和 lot_entry 同一个导出模板，要有 Reference 列）")
    ap.add_argument("--list", dest="list_path", help="没有主单的客户的预定表：客户 / PZN / 数量")
    ap.add_argument("--redo", nargs="+", default=[], metavar="WH/IN/…", help="这些单不沿用原来的分法，重新分")
    ap.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
    a = ap.parse_args(argv)
    try:
        path, msg = cmd(a.export, a.list_path, a.redo, a.out)
    except D.StopError as e:
        print(f"✗ 停下：{e}")
        return 2
    except (D.InputError, L.InputError, FileNotFoundError) as e:
        print(f"✗ {e}")
        return 1
    print("\n".join(msg))
    print("→ " + path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
