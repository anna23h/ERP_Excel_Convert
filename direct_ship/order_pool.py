#!/usr/bin/env python3
"""直邮代发 · 待发订单池：按订单号核销、缺货自动顺延、拣货前分单。（ISSUES: [直邮代发] O）

每张单从「客户发来」到「寄出 / 取消」都留在池里；没寄出的自动进下一次分单，不用人记。

    import  客户的发货表（周末的也要导）→ 进池。键 = 订单号 + 商品码，重复导入不重复算。
    ship    仓库的实际发货表（带订单号；xlsx，或扫码页导出的「直邮实际发货_….csv」）→ 核销。
    cancel  客户回填的补订确认表（「还要发吗」写了「取消」的行），或 --orders 直接给订单号。
    plan    未发订单按下单时间排队，分四份 + 还要补订多少；另出一张给客户填的确认表，和一份扫码清单（可直接发 + 待调拨）。只读 Odoo。
    scanlist 不连 Odoo、不进池：把客户的发货表直接转成扫码清单（没有主单 / 订单池的客户用，比如 SF 运单那家）。
    status  不连 Odoo，看每张发货表还剩几单没发。

口径：
  - 主单余量 = 主单下单 − 取消 − 已发；库存 = 客户仓库 + WH 可用。当天已寄、每日 SO 还没导进 Odoo 的也先扣掉
    （按发货日认每日 SO，所以 ship 的 --date 要和每日 SO 的发货日一致）。
  - 四种状态：可直接发（客户仓库够）/ 待调拨（加上 WH 够）/ 已订等货（主单够、没货）/ 需补订（主单不够或没有）。
  - 一单多品：齐了才发，没齐之前不占库存。
  - 替代 PZN（config.py 的 DIRECT_SHIP_PZN_SUBST）只用来判断有没有货；实际发哪个以仓库为准。

存储：output/direct_ship/订单池/<客户>/ 下每次导入一个 json，只增不改，状态每次从头重放。导错了删掉那个文件即可。
不存收件人姓名。output/ 不进 git。

退出码：0 成功（要留意的以 ⚠ 打印）；1 输入 / 用法错误；2 护栏停下（不写入、不出表）。
"""
import argparse
import csv
import hashlib
import html
import json
import os
import re
import sys
from collections import Counter, OrderedDict, defaultdict
from datetime import date, datetime, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402

from common import localconf  # noqa: E402
from common.xlsx import unique_path  # noqa: E402
from direct_ship import direct_ship as D  # noqa: E402

EPS = D.EPS
DATE_HEADS = ("订单日期", "下单时间", "发送面单时间")
CANCEL_HEAD = "还要发吗"
READY, MOVE, WAIT, ORDER = "可直接发", "待调拨", "已订等货", "需补订"
STATES = (READY, MOVE, WAIT, ORDER)
#: 给客户看的状态：调拨是内部动作，不体现
CLIENT_STATE = {READY: "备货够，待发", MOVE: "备货够，待发", WAIT: "已订，等货", ORDER: "需补订"}
FILLS = {READY: "E2EFDA", MOVE: "FFF2CC", WAIT: "FCE4D6", ORDER: "F8CBAD"}


# --------------------------------------------------------------------------
# 读表
# --------------------------------------------------------------------------
def norm_code(v):
    """PZN → 8 位；更长的条码（如 16 位 GS1）原样留数字；没有数字的留原文。"""
    s = str(v).strip() if v is not None else ""
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    digits = re.sub(r"\D", "", s)
    if not digits:
        return s.upper()
    return digits.zfill(8) if len(digits) <= 8 else digits


def norm_time(v):
    """→ 'YYYY-MM-DD HH:MM:SS'（能比大小）；认不出返回空。Excel 序列日期也认。"""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d 00:00:00")
    if isinstance(v, (int, float)) and 40000 < v < 80000:
        return (datetime(1899, 12, 30) + timedelta(days=v)).strftime("%Y-%m-%d %H:%M:%S")
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?", str(v or "").strip())
    if not m:
        return ""
    y, mo, d, h, mi, s = (int(x or 0) for x in m.groups())
    return f"{y:04d}-{mo:02d}-{d:02d} {h:02d}:{mi:02d}:{s:02d}"


def _text(v):
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip() if v is not None else ""


def read_orders(path):
    """发货表 / 实际发货表 → [dict(order, code, qty, track, time, name)]。任何一行缺订单号 / 商品码 / 件数就整张停。"""
    try:
        rows = D.read_sheet_rows(path)
    except Exception as e:
        raise D.InputError(f"打不开 {path}：{e}")
    need = (D.ORDER_HEADS, D.PZN_HEADS, D.QTY_HEADS)
    hdr = next((i for i, r in enumerate(rows[:10]) if all(D._find_col(r, h) is not None for h in need)), None)
    if hdr is None:
        raise D.InputError(f"{os.path.basename(path)} 前 10 行里找不到 订单号 / PZN / 数量 这三列")
    c_ord, c_pzn, c_qty = (D._find_col(rows[hdr], h) for h in need)
    c_trk, c_time, c_name = (D._find_col(rows[hdr], h) for h in (D.PARCEL_HEADS, DATE_HEADS, D.CN_NAME_HEADS))
    out, bad = [], []
    for k, r in enumerate(rows[hdr + 1:], start=hdr + 2):
        get = (lambda c: r[c] if c is not None and c < len(r) else None)
        if all(get(c) in (None, "") for c in (c_ord, c_pzn, c_qty)):
            continue
        if isinstance(get(c_ord), float) and get(c_ord) >= 1e15:
            bad.append(f"第 {k} 行：订单号被 Excel 存成了数字，末几位已丢，请要原表")
            continue
        order, code = _text(get(c_ord)), norm_code(get(c_pzn))
        try:
            q = float(get(c_qty))
        except (TypeError, ValueError):
            q = 0
        if not order or not code or q <= 0 or abs(q - round(q)) > EPS:
            bad.append(f"第 {k} 行：订单号「{order}」商品码「{_text(get(c_pzn))}」数量「{_text(get(c_qty))}」")
            continue
        out.append(dict(order=order, code=code, qty=int(round(q)), track=_text(get(c_trk)),
                        time=norm_time(get(c_time)), name=html.unescape(_text(get(c_name)))))
    if bad:
        raise D.StopError(f"{os.path.basename(path)} 有看不懂的行，没有写入：\n  " + "\n  ".join(bad))
    if not out:
        raise D.InputError(f"{os.path.basename(path)} 里没有订单行")
    return out


def read_cancels(path):
    """客户回填的确认表 → 「还要发吗」列写了「取消」的订单号。填了别的字的行单独返回，交人看。"""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        raise D.InputError(f"打不开 {path}：{e}")
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        c_ord = D._find_col(rows[0], D.ORDER_HEADS)
        c_ans = next((i for i, h in enumerate(rows[0]) if h and str(h).strip().startswith(CANCEL_HEAD)), None)
        if c_ord is None or c_ans is None:
            continue
        yes, odd = [], []
        for r in rows[1:]:
            ans = _text(r[c_ans]) if c_ans < len(r) else ""
            if ans == "取消":
                yes.append(_text(r[c_ord]))
            elif ans:
                odd.append(f"{_text(r[c_ord])}：{ans}")
        return yes, odd
    raise D.InputError(f"{os.path.basename(path)} 里找不到「订单号」+「{CANCEL_HEAD}」两列")


# --------------------------------------------------------------------------
# 存取：每次导入一个 json，只增不改
# --------------------------------------------------------------------------
def pool_dir(customer):
    if not re.fullmatch(r"[\w\-]+", customer):
        raise D.InputError(f"--customer 只用文字、数字、- 和 _，收到「{customer}」")
    return os.path.join(ROOT, "output", "direct_ship", "订单池", customer)


def load_events(folder):
    if not os.path.isdir(folder):
        return []
    evs = []
    for n in sorted(os.listdir(folder)):
        if n.endswith(".json") and not n.startswith("."):      # 「._x.json」是 Mac 拷到 U 盘时带出的附属文件
            try:
                with open(os.path.join(folder, n), encoding="utf-8") as f:
                    evs.append(json.load(f))
            except (OSError, ValueError) as e:
                raise D.StopError(f"订单池文件 {n} 读不了（{e}）——可能没同步完，别删，先查清")
    return evs


def add_event(folder, events, kind, rows, source, day=None):
    """写一个事件；内容和以前某次完全一样就不写，返回 False。"""
    digest = hashlib.sha256(json.dumps([kind, day, rows], ensure_ascii=False, sort_keys=True).encode()).hexdigest()[:12]
    if any(e["id"] == digest for e in events):
        return False
    at = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    ev = dict(id=digest, kind=kind, date=day, source=source, at=at, rows=rows)
    os.makedirs(folder, exist_ok=True)
    tmp = os.path.join(folder, f"{at}_{kind}_{digest}.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(ev, f, ensure_ascii=False, indent=1)
    os.replace(tmp, tmp[:-4] + ".json")
    events.append(ev)
    return True


# --------------------------------------------------------------------------
# 重放（纯计算）
# --------------------------------------------------------------------------
def candidates(code, subst):
    """这个商品码可以拿哪些 PZN 发，靠前的优先；自己总在里面。"""
    alt = [norm_code(c) for c in subst.get(code, [])]
    return alt if code in alt else alt + [code]


def shipped_rows(events):
    """实际寄出的 → [row + date]。同一张表里同单同品占多行合并；同一天的表改过又导一次，同单同品只算第一次。"""
    out = OrderedDict()
    for e in (e for e in events if e["kind"] == "ship"):
        rows = OrderedDict()
        for r in e["rows"]:
            k = (e["date"], r["order"], r["code"])
            rows.setdefault(k, dict(r, qty=0, date=e["date"]))["qty"] += r["qty"]
        for k, r in rows.items():
            out.setdefault(k, r)
    return list(out.values())


def track_gaps(tracks):
    """运单号是等距连续发的：中间跳号可能是漏导了一张表，也可能是客户作废或别处用掉 → [(前缀, 断号前一个, 断号后一个, 缺几个)]。"""
    groups = defaultdict(set)
    for t in tracks:
        m = re.fullmatch(r"(\D+)(\d+)", t or "")
        if m:
            groups[(m[1], len(m[2]))].add(int(m[2]))
    out = []
    for (prefix, width), nums in sorted(groups.items()):
        nums = sorted(nums)
        diffs = [b - a for a, b in zip(nums, nums[1:])]
        if len(diffs) < 10:
            continue
        step, n = Counter(diffs).most_common(1)[0]
        if n < len(diffs) * 0.8:                 # 看不出规律就不猜
            continue
        out += [(prefix, f"{prefix}{a:0{width}d}", f"{prefix}{b:0{width}d}", (b - a) // step - 1)
                for a, b in zip(nums, nums[1:]) if b - a >= 2 * step]
    return out


def replay(events, subst=None):
    """→ (lines {(order, code): dict}, 池外寄出 [row], 提示 [str])。

    先收全部发货表、再核销、最后取消，所以漏导的表以后补导也能对上，和导入先后无关。
    """
    subst = subst or {}
    lines, warns, outside = OrderedDict(), [], []
    for e in (e for e in events if e["kind"] == "import"):
        inside = defaultdict(int)
        rows = OrderedDict()
        for r in e["rows"]:                      # 同一张表里同单同品占多行 → 合并
            inside[(r["order"], r["code"])] += r["qty"]
            rows.setdefault((r["order"], r["code"]), r)
        for key, r in rows.items():
            old = lines.get(key)
            if old is None:
                lines[key] = dict(r, qty=inside[key], sheet=e["source"], sent=0, cancelled=False, ships=[], again=[])
                continue
            old["again"].append(e["source"])
            if old["qty"] != inside[key]:
                warns.append(f"订单 {key[0]} {key[1]}：{old['sheet']} 是 {old['qty']} 件，{e['source']} 是 {inside[key]} 件，按先来的算")
            if r["track"] and r["track"] != old["track"]:
                old["track"] = r["track"]        # 客户换了运单号：用新的
    by_order = defaultdict(list)
    for key, l in lines.items():
        by_order[key[0]].append(l)
    for r in shipped_rows(events):
        l = lines.get((r["order"], r["code"])) or next(
            (x for x in by_order.get(r["order"], [])
             if r["code"] in candidates(x["code"], subst) or x["code"] in candidates(r["code"], subst)), None)
        if l is None:
            outside.append(r)
            if r["order"] in by_order:
                warns.append(f"订单 {r['order']}：{r['date']} 寄的 {r['code']} 不是订单里的产品，没有核销，请核对")
            continue
        l["sent"] += r["qty"]
        l["ships"].append(r["date"])
    for e in (e for e in events if e["kind"] == "cancel"):
        for r in e["rows"]:
            if r["order"] not in by_order:
                warns.append(f"取消的订单 {r['order']} 不在池里")
            for l in by_order.get(r["order"], []):
                l["cancelled"] = True
    for (order, code), l in lines.items():
        if l["sent"] > l["qty"]:
            warns.append(f"订单 {order} {code}：订 {l['qty']} 件，寄了 {l['sent']} 件（{', '.join(l['ships'])}），可能重复寄")
        elif l["cancelled"] and l["sent"]:
            warns.append(f"订单 {order} {code}：客户已取消，但 {', '.join(l['ships'])} 寄出了")
    return lines, outside, warns


def open_lines(lines):
    """还没寄完也没取消的 → [dict]，qty 是剩余件数，按下单时间排；没有时间的排最后。"""
    out = [dict(l, qty=l["qty"] - l["sent"]) for l in lines.values() if not l["cancelled"] and l["qty"] > l["sent"]]
    return sorted(out, key=lambda l: (l["time"] or "9999", l["order"], l["code"]))


def allocate(opened, master, cust, wh, subst=None):
    """给未发订单定状态（就地写 state / use）。master / cust / wh: {pzn: 件数}，会被改成分配后的余数。

    主单余量按下单时间逐行占；库存要整单都够才占。
    """
    subst = subst or {}
    orders = OrderedDict()
    for l in opened:
        orders.setdefault(l["order"], []).append(l)
    for ls in orders.values():
        for l in ls:
            q, cs = l["qty"], [c for c in candidates(l["code"], subst) if master.get(c, 0) >= l["qty"] - EPS]
            l["use"] = next((c for c in cs if cust.get(c, 0) >= q - EPS), None) \
                or next((c for c in cs if cust.get(c, 0) + wh.get(c, 0) >= q - EPS), None) \
                or (cs[0] if cs else None)
            if l["use"]:
                master[l["use"]] -= q
        t_cust, t_wh = dict(cust), dict(wh)
        for l in ls:
            c, q = l["use"], l["qty"]
            if c is None:
                l["state"] = ORDER
            elif t_cust.get(c, 0) >= q - EPS:
                l["state"] = READY
                t_cust[c] -= q
            elif t_cust.get(c, 0) + t_wh.get(c, 0) >= q - EPS:
                l["state"] = MOVE
                have = max(t_cust.get(c, 0), 0)
                t_cust[c], t_wh[c] = 0, t_wh.get(c, 0) - (q - have)
            else:
                l["state"] = WAIT
        worst = max((l["state"] for l in ls), key=STATES.index)
        if worst in (READY, MOVE):
            for d, t in ((cust, t_cust), (wh, t_wh)):
                d.clear()
                d.update(t)
        for l in ls:
            l["line_state"], l["state"] = l["state"], worst
    return opened


def restock_rows(opened, master, subst=None):
    """还要补订 = 没有主单余量的件数 − 分配后的余数（超发时余数是负的，会加进来）。按件数，不按单数。"""
    subst = subst or {}
    need, n, total, names = Counter(), Counter(), Counter(), {}
    for l in opened:
        total[l["code"]] += l["qty"]
        n[l["code"]] += 1
        names.setdefault(l["code"], l["name"])
        if l["use"] is None:
            need[l["code"]] += l["qty"]
    out = []
    for code in need:
        left = sum(master.get(c, 0) for c in candidates(code, subst))
        more = need[code] - left
        if more > EPS:
            out.append(dict(code=code, name=names[code], orders=n[code], qty=total[code],
                            left=total[code] - more, more=more))
    return sorted(out, key=lambda r: (-r["more"], r["code"]))


def take_sent(sent, master, cust, wh, subst=None):
    """已寄、Odoo 里还没有每日 SO 的件数 {code: qty}：先从主单和库存里扣掉（先扣客户仓库，再扣 WH，允许扣成负数）。"""
    for code, q in sent.items():
        cs = candidates(code, subst or {})
        c = next((c for c in cs if master.get(c, 0) >= q - EPS), None) or next((c for c in cs if c in master), cs[0])
        master[c] = master.get(c, 0) - q
        from_cust = min(max(cust.get(c, 0), 0), q)
        cust[c] = cust.get(c, 0) - from_cust
        wh[c] = wh.get(c, 0) - (q - from_cust)


# --------------------------------------------------------------------------
# Odoo 只读
# --------------------------------------------------------------------------
def odoo_state(master_no, codes):
    """→ (master, cust, wh: {pzn: 件数}, 每日 SO 的发货日集合, 提示)。codes = 池里出现的商品码（含替代）。"""
    od = D.connect()
    mso, batches = D.load_master(od, master_no)
    daily, _, _ = D.load_children(od, master_no)
    code_of = {}
    for b in batches:
        code_of[b["product_id"]] = b["pzn"] or norm_code(b["code"].rsplit("_", 1)[-1])
    warns = []
    for code in sorted(set(codes) - set(code_of.values())):     # 主单上没有的：只为知道 WH 有没有货
        ps = od.execute("product.product", "search_read", [[["default_code", "=like", f"%\\_{code}"]]],
                        {"fields": ["id"]})
        if len(ps) == 1:
            code_of.setdefault(ps[0]["id"], code)
        else:
            warns.append(f"商品码 {code}：主单上没有，Odoo 里找到 {len(ps)} 个产品")
    master, cust, wh = defaultdict(float), defaultdict(float), defaultdict(float)
    for b in batches:
        master[code_of[b["product_id"]]] += b["qty"]
    for pid, q in D.consumed_by_product(daily).items():
        if pid in code_of:
            master[code_of[pid]] -= q
    onhand, _ = D.stock_available(od, mso["stock_loc"])
    wh_loc, _ = D.source_wh(od)
    usable = D.wh_usable(od, wh_loc, set(code_of))[0]
    for pid, code in code_of.items():
        cust[code] += onhand.get(pid, 0)
        wh[code] += max(usable.get(pid, 0), 0)
    late = defaultdict(float)                                    # 有每日 SO、还没验证出库：货其实已经寄走
    for _, _, d in D.undelivered(daily):
        for pid, q in d.items():
            if pid in code_of:
                late[code_of[pid]] += q
    for code, q in late.items():
        t = min(max(cust[code], 0), q)
        cust[code] -= t
        wh[code] -= q - t
    return dict(master), dict(cust), dict(wh), {s["ship_date"] for s in daily}, warns


# --------------------------------------------------------------------------
# 出表
# --------------------------------------------------------------------------
_LINE = Border(*[Side(style="thin", color="BFBFBF")] * 4)
_HEAD = PatternFill("solid", fgColor="D9E1F2")
_FILL_IN = PatternFill("solid", fgColor="FFF2CC")


def _sheet(wb, title, heads, rows, widths, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append(heads)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.border = _LINE
            if c.row == 1:
                c.font, c.fill = Font(bold=True), _HEAD
                c.alignment = Alignment(wrap_text=True, vertical="center")
            elif isinstance(c.value, str):
                c.number_format = "@"            # 订单号 / PZN 不许变数字
    for i, w in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def _days(l, today):
    return (today - date.fromisoformat(l["time"][:10])).days if l["time"] else None


def write_plan(path, opened, restock, today):
    wb = Workbook()
    by = {s: [l for l in opened if l["state"] == s] for s in STATES}
    _sheet(wb, "汇总", ["状态", "订单", "件数", "最久已等（天）"],
           [[s, len({l["order"] for l in ls}), sum(l["qty"] for l in ls),
             max((_days(l, today) or 0 for l in ls), default=None)] for s, ls in by.items()]
           + [["合计", len({l["order"] for l in opened}), sum(l["qty"] for l in opened), None]], (14, 9, 9, 14), first=True)
    heads = ["序号", "运单号", "订单号", "商品码（表上）", "按哪个 PZN 发", "品名", "件数", "下单时间", "已等（天）", "来自哪张表"]
    for s in STATES:
        rows = [[i, l["track"], l["order"], l["code"], l["use"] or "", l["name"], l["qty"], l["time"], _days(l, today), l["sheet"]]
                for i, l in enumerate(by[s], 1)]
        _sheet(wb, s, heads, rows, (6, 20, 22, 18, 14, 64, 7, 20, 10, 34))
    _sheet(wb, "还要补订", ["商品码", "品名", "未发订单", "未发件数", "主单余量", "还要补订（件）"],
           [[r["code"], r["name"], r["orders"], r["qty"], D.fmt_q(r["left"]), D.fmt_q(r["more"])] for r in restock],
           (19, 46, 10, 10, 10, 14))
    wb.save(path)


def write_confirm(path, opened, restock):
    """给客户填的：不体现调拨、库存数和替代 PZN。"""
    wb = Workbook()
    ws = _sheet(wb, "补订确认", ["商品码", "品名", "未发订单", "未发件数", "已登记备货余量", "还要补订（件）", "确认补订件数", "备注（客户填）"],
                [[r["code"], r["name"], r["orders"], r["qty"], D.fmt_q(r["left"]), D.fmt_q(r["more"]), None, None]
                 for r in restock], (19, 46, 10, 10, 12, 12, 12, 28), first=True)
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=8):
        for c in row:
            c.fill = _FILL_IN
    order = {CLIENT_STATE[s]: i for i, s in enumerate((ORDER, WAIT, READY))}
    ls = sorted(opened, key=lambda l: (order[CLIENT_STATE[l["state"]]], l["code"], l["time"] or "9999"))
    ws = _sheet(wb, "全部未发订单", ["状态", "商品码", "品名", "下单时间", "订单号", "运单号", "件数", f"{CANCEL_HEAD}（不发请写：取消）"],
                [[CLIENT_STATE[l["state"]], l["code"], l["name"], l["time"], l["order"], l["track"], l["qty"], None] for l in ls],
                (15, 19, 64, 20, 22, 20, 7, 28))
    for row, l in zip(ws.iter_rows(min_row=2), ls):
        row[0].fill = PatternFill("solid", fgColor=FILLS[l["state"] if l["state"] != MOVE else READY])
        row[-1].fill = _FILL_IN
    wb.save(path)


# --------------------------------------------------------------------------
# 子命令
# --------------------------------------------------------------------------
def subst_conf():
    return {norm_code(k): list(v) for k, v in (localconf.get("DIRECT_SHIP_PZN_SUBST") or {}).items()}


def cmd_import(customer, paths):
    folder = pool_dir(customer)
    parsed = [(p, read_orders(p)) for p in paths]                # 全部读得懂才写
    events, msg = load_events(folder), []
    if not events:
        msg.append(f"⚠ 没找到 {customer} 以前的订单，新建订单池 {folder}——不是第一次用就先停下，查客户名和文件夹位置")
    for p, rows in parsed:
        src = os.path.basename(p)
        before = replay(events, subst_conf())[0]
        if not add_event(folder, events, "import", rows, src):
            msg.append(f"· {src}：以前导过同样的内容，跳过")
            continue
        dup = {r["order"] for r in rows if (r["order"], r["code"]) in before}
        msg.append(f"✓ {src}：{len({r['order'] for r in rows})} 单 {sum(r['qty'] for r in rows)} 件"
                   + (f"，其中 {len(dup)} 单池里已有" if dup else ""))
        done = sorted({r["order"] for r in rows if (r["order"], r["code"]) in before
                       and before[(r["order"], r["code"])]["sent"] >= before[(r["order"], r["code"])]["qty"]})
        if done:
            msg.append(f"⚠ 这 {len(done)} 单已经寄过，不会再进清单：{'、'.join(done)}")
        odd = Counter(r["code"] for r in rows if not re.fullmatch(r"\d{8}", r["code"]))
        msg += [f"⚠ {c} 不是 PZN（{n} 行），会一直排在需补订里，请问客户" for c, n in odd.items()]
        if any(not r["time"] for r in rows):
            msg.append("⚠ 有订单没有下单时间，排队时排在最后")
    gaps = track_gaps([r["track"] for e in events if e["kind"] == "import" for r in e["rows"]])
    if gaps:                                     # 跳号可能是漏表，也可能是客户作废 / 别处用掉，只提示
        _, a, b, n = gaps[-1]
        msg.append(f"· 运单号有 {len(gaps)} 处跳号，最近一处 {a} → {b}（中间 {n} 个）；不确定有没有漏表就问客户")
    return msg + status_lines(events)


def cmd_ship(customer, paths, day):
    folder = pool_dir(customer)
    parsed = [(p, read_orders(p)) for p in paths]
    events, msg = load_events(folder), []
    if not any(e["kind"] == "import" for e in events):
        raise D.StopError(f"{customer} 的订单池还是空的，先 import 客户的发货表")
    old_warns = set(replay(events, subst_conf())[2])
    for p, rows in parsed:
        src = os.path.basename(p)
        if not add_event(folder, events, "ship", rows, src, day):
            msg.append(f"· {src}：以前导过同样的内容，跳过")
            continue
        out = {r["order"] for r in replay([e for e in events if e["kind"] != "ship"] + [events[-1]], subst_conf())[1]}
        n = len({r["order"] for r in rows})
        msg.append(f"✓ {src}：{day} 寄出 {n} 单 {sum(r['qty'] for r in rows)} 件，核销 {n - len(out)} 单")
        if out:
            msg.append(f"⚠ {len(out)} 单没能核销——多半是有发货表没导进来，补导后会自动对上：" + "、".join(sorted(out)[:8])
                       + ("…" if len(out) > 8 else ""))
    msg += [f"⚠ {w}" for w in replay(events, subst_conf())[2] if w not in old_warns]
    return msg + status_lines(events)


def cmd_cancel(customer, paths, orders):
    folder, msg = pool_dir(customer), []
    todo = [("命令行", list(orders), [])] if orders else []
    todo += [(os.path.basename(p), *read_cancels(p)) for p in paths]
    if not todo:
        raise D.InputError("给一张客户回填的确认表，或用 --orders 给订单号")
    events = load_events(folder)
    known = {k[0] for k in replay(events)[0]}
    for src, yes, odd in todo:
        miss = [o for o in yes if o not in known]
        if miss:
            raise D.StopError(f"{src} 里这些订单不在池里，没有写入：{'、'.join(miss)}")
        if not yes:
            msg.append(f"· {src}：没有写「取消」的订单")
        elif add_event(folder, events, "cancel", [dict(order=o) for o in sorted(set(yes))], src):
            msg.append(f"✓ {src}：取消 {len(set(yes))} 单")
        else:
            msg.append(f"· {src}：以前导过同样的内容，跳过")
        msg += [f"⚠ 填的不是「取消」，没有处理：{o}" for o in odd]
    return msg + status_lines(events)


def status_lines(events):
    lines, outside, _ = replay(events, subst_conf())
    tot, left = defaultdict(set), defaultdict(set)
    for l in lines.values():
        tot[l["sheet"]].add(l["order"])
    opened = open_lines(lines)
    for l in opened:
        left[l["sheet"]].add(l["order"])
    msg = [f"订单池：{len({k[0] for k in lines})} 单，还没发 {len({l['order'] for l in opened})} 单 {sum(l['qty'] for l in opened)} 件"
           + (f"；另有 {len({r['order'] for r in outside})} 单寄出了但池里没有" if outside else "")]
    return msg + [f"  {s}：{len(o)} 单，剩 {len(left[s])}" for s, o in tot.items()]


SCAN_HEADS = ["序号", "运单号", "订单号", "商品PNZ码", "件数", "店", "状态"]


def write_scanlist(path, customer, lines):
    """扫码页（扫码/扫码回流.html）的直邮白名单（ISSUES-扫码回流 [扫码] D）。一包多品占多行，同一运单号的行连着放、序号相同。
    「店」= 客户简称：扫码页按它分开计数、导出「直邮实际发货_{店}_{日期}.csv」。不写品名和收件人。→ (单数, 没有运单号的订单)。"""
    by_track, no_track = OrderedDict(), []
    for l in lines:
        if l["track"]:
            by_track.setdefault(l["track"], []).append(l)
        else:
            no_track.append(l["order"])
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(SCAN_HEADS)
        for i, (track, ls) in enumerate(by_track.items(), 1):
            for l in ls:
                w.writerow([i, track, l["order"], l.get("use") or l["code"], l["qty"], customer, l.get("state", "")])
    return len(by_track), sorted(set(no_track))


def scanlist_name(folder, customer, day):
    return unique_path(os.path.join(folder, f"直邮扫码清单_{customer}_{day.strftime('%Y%m%d')}.csv"))


def cmd_scanlist(customer, paths, out):
    parsed = [(p, read_orders(p)) for p in paths]                # 全部读得懂才写
    lines, seen = [], set()
    for _, rows in parsed:
        for r in rows:
            k = (r["order"], r["code"], r["track"])
            if k not in seen:                                     # 同一张表导两次 / 两张表有重复行：只算一次
                seen.add(k)
                lines.append(r)
    path = scanlist_name(D.outdir_for(out), customer, date.today())
    n, miss = write_scanlist(path, customer, lines)
    msg = [f"✓ 扫码清单 {n} 单 {sum(l['qty'] for l in lines if l['track'])} 件（{len(parsed)} 张表）"]
    if miss:
        msg.append(f"⚠ {len(miss)} 单没有运单号，没进清单：" + "、".join(miss[:8]) + ("…" if len(miss) > 8 else ""))
    return [path], msg


def cmd_plan(customer, master_no, out):
    events = load_events(pool_dir(customer))
    if not events:
        raise D.StopError(f"{customer} 的订单池还是空的，先 import 客户的发货表")
    subst, today = subst_conf(), date.today()
    lines, _, warns = replay(events, subst)
    opened = open_lines(lines)
    if not opened:
        return [], ["✓ 没有未发订单"] + [f"⚠ {w}" for w in warns]
    ship = shipped_rows(events)
    codes = {c for r in opened + ship for c in candidates(r["code"], subst)}
    master, cust, wh, so_days, w2 = odoo_state(master_no, codes)
    sent = Counter()
    for r in ship:
        if r["date"] not in so_days:
            sent[r["code"]] += r["qty"]
    late = sorted({r["date"] for r in ship} - so_days)
    if late:
        warns.append(f"{'、'.join(late)} 的每日 SO 还没导入 Odoo，已先按实际发货表扣掉 {sum(sent.values())} 件")
    take_sent(sent, master, cust, wh, subst)
    over = {c: -q for c, q in master.items() if q < -EPS}
    warns += [f"{c} 已寄出的比主单登记的多 {D.fmt_q(q)} 件" for c, q in sorted(over.items())]
    allocate(opened, master, cust, wh, subst)
    restock = restock_rows(opened, master, subst)
    stamp, folder = today.strftime("%Y%m%d"), D.outdir_for(out)
    files = [unique_path(os.path.join(folder, f"直邮分单_{customer}_{stamp}.xlsx")),
             unique_path(os.path.join(folder, f"直邮补订确认_{customer}_{stamp}.xlsx"))]
    write_plan(files[0], opened, restock, today)
    write_confirm(files[1], opened, restock)
    files.append(scanlist_name(folder, customer, today))
    n_scan, miss = write_scanlist(files[2], customer, [l for l in opened if l["state"] in (READY, MOVE)])
    if miss:
        warns.append(f"{len(miss)} 单可发但没有运单号，没进扫码清单：" + "、".join(miss[:8]) + ("…" if len(miss) > 8 else ""))
    n = Counter(s for _, s in {(l["order"], l["state"]) for l in opened})
    msg = [f"{customer} 未发 {len({l['order'] for l in opened})} 单 {sum(l['qty'] for l in opened)} 件："
           + "，".join(f"{s} {n[s]}" for s in STATES)]
    if restock:
        msg.append(f"还要补订 {len(restock)} 个产品 {D.fmt_q(sum(r['more'] for r in restock))} 件："
                   + "、".join(f"{r['code']} × {D.fmt_q(r['more'])}" for r in restock))
    return files, msg + [f"⚠ {w}" for w in warns + w2]


def main(argv=None):
    ap = argparse.ArgumentParser(description="直邮代发订单池：导入发货表 → 按实际发货核销 → 拣货前分单（只读 Odoo）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("import", help="客户发来的发货表进池（可多张）")
    a.add_argument("sheets", nargs="+")
    b = sub.add_parser("ship", help="仓库的实际发货表，按订单号核销")
    b.add_argument("sheets", nargs="+")
    b.add_argument("--date", required=True, help="发货日 YYYY-MM-DD，要和每日 SO 的发货日一致")
    c = sub.add_parser("cancel", help="客户取消的订单")
    c.add_argument("sheets", nargs="*", help="客户回填的补订确认表")
    c.add_argument("--orders", nargs="+", default=[], help="直接给订单号")
    p = sub.add_parser("plan", help="分单：可直接发 / 待调拨 / 已订等货 / 需补订，另出给客户的补订确认表和扫码清单")
    p.add_argument("--master", required=True, help="主单号，如 S04209")
    p.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
    s = sub.add_parser("status", help="每张发货表还剩几单没发（不连 Odoo）")
    k = sub.add_parser("scanlist", help="不连 Odoo、不进池：客户发货表 → 扫码页的直邮扫码清单")
    k.add_argument("sheets", nargs="+")
    k.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
    for x in (a, b, c, p, s, k):
        x.add_argument("--customer", required=True, help="客户简称，决定用哪个池（各次要写一样）")
    args = ap.parse_args(argv)
    files = []
    try:
        if args.cmd == "import":
            msg = cmd_import(args.customer, args.sheets)
        elif args.cmd == "ship":
            try:
                day = date.fromisoformat(args.date).isoformat()
            except ValueError:
                raise D.InputError(f"--date 写成 YYYY-MM-DD，收到「{args.date}」")
            msg = cmd_ship(args.customer, args.sheets, day)
        elif args.cmd == "cancel":
            msg = cmd_cancel(args.customer, args.sheets, args.orders)
        elif args.cmd == "plan":
            files, msg = cmd_plan(args.customer, args.master, args.out)
        elif args.cmd == "scanlist":
            files, msg = cmd_scanlist(args.customer, args.sheets, args.out)
        else:
            msg = status_lines(load_events(pool_dir(args.customer)))
    except D.InputError as e:
        D.say(f"✗ {e}")
        return 1
    except D.StopError as e:
        D.say(f"✗ 停下：{e}")
        return 2
    for l in msg:
        D.say(l)
    for f in files:
        D.say(f"→ {f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
