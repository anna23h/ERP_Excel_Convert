"""direct_ship 纯计算部分的单测（不连 Odoo）。"""
import os
import sys
from datetime import date

import pytest
from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from direct_ship import direct_ship as D  # noqa: E402


def B(line_id, pid, qty, price, pzn="00000001"):
    return dict(line_id=line_id, product_id=pid, pzn=pzn, code=f"P_{pzn}", name=f"[P_{pzn}] x",
                qty=qty, uom=1, price=price, tax=[7])


def ship_file(tmp_path, rows, heads=("店铺", "订单号", "快递单号", "商品PNZ码", "销售数量"), pre=()):
    wb = Workbook()
    ws = wb.active
    for r in pre:
        ws.append(r)
    ws.append(list(heads))
    for r in rows:
        ws.append(list(r))
    p = tmp_path / "ship.xlsx"
    wb.save(p)
    return str(p)


def test_read_shipments_counts_parcels_by_tracking(tmp_path):
    p = ship_file(tmp_path, [("s", "O1", "T1", "1111111", 1.0), ("s", "O1", "T1", "22222222", 2),
                             ("s", "O2", "T2", "01111111", 1), (None, None, None, None, None)],
                  pre=[("每日发货表",)])
    qty, parcels, n = D.read_shipments(p)
    assert qty == {"01111111": 2, "22222222": 2}   # 7 位补零到 8 位
    assert (parcels, n) == (2, 3)


def test_read_shipments_stops_on_bad_rows(tmp_path):
    p = ship_file(tmp_path, [("s", "O1", "T1", "11111111", 1.5), ("s", "O2", None, "11111111", 1)])
    with pytest.raises(D.StopError) as e:
        D.read_shipments(p)
    assert "第 2 行" in str(e.value) and "第 3 行" in str(e.value)


def test_fifo_consumes_batches_in_order():
    bs = [B(1, 10, 6, 10.0), B(2, 10, 37, 12.0), B(3, 11, 5, 5.0)]
    rem, over = D.fifo_remaining(bs, {10: 10})
    assert rem == {1: 0, 2: 33, 3: 5} and over == {}
    taken, short = D.fifo_take(bs, rem, 10, 40)
    assert [(b["line_id"], t) for b, t in taken] == [(2, 33)] and short == 7
    rem, over = D.fifo_remaining(bs, {10: 50})
    assert over == {10: 7}


def test_plan_daily_splits_across_batches_and_warns():
    bs = [B(1, 10, 6, 10.0, "11111111"), B(2, 10, 37, 12.0, "11111111"), B(3, 11, 2, 7.0, "33333333")]
    lines, rows, stops, warns = D.plan_daily({"11111111": 37, "33333333": 1}, bs, {}, {10: 43, 11: 0})
    assert stops == []
    assert [(l["qty"], l["price"]) for l in lines] == [(6, 10.0), (31, 12.0), (1, 7.0)]
    assert any("跨批" in w for w in warns)
    assert not any("可用" in w for w in warns)   # 库存够不够改由 gap_plan 判断（[直邮代发] D）


def test_plan_daily_stops_on_unknown_or_exceeding():
    bs = [B(1, 10, 6, 10.0, "11111111")]
    _, _, stops, _ = D.plan_daily({"11111111": 7, "44444444": 1}, bs, {10: 0}, {10: 99})
    assert len(stops) == 2
    assert any("44444444" in s and "没有" in s for s in stops)
    assert any("只剩 6" in s for s in stops)


def test_plan_daily_continues_after_previous_days():
    bs = [B(1, 10, 6, 10.0, "11111111"), B(2, 10, 37, 12.0, "11111111")]
    lines, _, stops, _ = D.plan_daily({"11111111": 2}, bs, {10: 6}, {10: 99})
    assert stops == [] and [(l["qty"], l["price"]) for l in lines] == [(2, 12.0)]


def test_packing_tier_whole_month():
    conf = dict(tier=100, high_volume=2.0, base=3.0)      # 示例数，真实价在 config.py
    assert D.packing_price(100, conf) == 3.0
    assert D.packing_price(101, conf) == 2.0


def test_packing_conf_missing_stops(monkeypatch):
    from common import localconf
    monkeypatch.setattr(localconf, "get", lambda name, default=None: default)
    with pytest.raises(D.InputError):
        D.packing_conf("S1")


def _conf(monkeypatch, val):
    from common import localconf
    monkeypatch.setattr(localconf, "get", lambda name, default=None: val if name == D.CUSTOMERS_CONF else default)


def test_customer_conf_per_master(monkeypatch):
    """[直邮代发] AA：前缀 / 包裹费按主单分客户；没阶梯价的客户 tier 为 None，差额恒 0。"""
    _conf(monkeypatch, {"S1": {"prefix": "LX", "packing": {"base": 3.0, "tier": 100, "high_volume": 2.0}},
                        "S2": {"prefix": "BR", "packing": {"base": 3.0}}})
    a, b = D.customer_conf("S1"), D.customer_conf("S2")
    assert a["prefix"] == "LX" and a["packing"] == dict(base=3.0, tier=100, high_volume=2.0)
    assert b["prefix"] == "BR" and b["packing"] == dict(base=3.0, tier=None, high_volume=None)
    assert D.packing_price(5000, b["packing"]) == 3.0
    assert D.month_adjust(5000, b["packing"]) == 0
    assert "无阶梯" in D.packing_rule(b["packing"])
    assert D.daily_name(b["prefix"], date(2026, 12, 22), 5) == "BR20261222-5"
    assert D.month_name(b["prefix"], "2026-12") == "BR202612-PACK"


def test_customer_conf_no_fallback(monkeypatch):
    """不在表里的主单不回落到别的客户的前缀；前缀 / 阶梯写错也停。"""
    _conf(monkeypatch, {"S1": {"prefix": "LX", "packing": {"base": 3.0}}})
    with pytest.raises(D.InputError, match="没有主单 S9"):
        D.customer_conf("S9")
    for bad in ({"prefix": "lx", "packing": {"base": 3}}, {"prefix": "LX", "packing": {}},
                {"prefix": "LX", "packing": {"base": 3, "tier": 100}}):
        _conf(monkeypatch, {"S1": bad})
        with pytest.raises(D.InputError):
            D.customer_conf("S1")


def test_refs_round_trip():
    r = D.daily_ref("S04209", date(2026, 12, 11), 47)
    m = D.DAILY_RE.match(r)
    assert (m[1], m[2], m[3]) == ("S04209", "2026-12-11", "47")
    m = D.MONTH_RE.match(D.month_ref("S04209", "2026-12", 1034))
    assert (m[2], m[3]) == ("2026-12", "1034")
    assert not D.DAILY_RE.match(D.month_ref("S04209", "2026-12", 1))


def test_balance_rows_flags_stock_and_price_mismatch():
    bs = [B(1, 10, 6, 10.0), B(2, 10, 37, 12.0)]
    # 已发 10：FIFO 应为 6×10.00 + 4×12.00；实际全按 12 开
    rows, warns = D.balance_rows(bs, {10: 10}, {10: {12.0: 10}}, {10: 30})
    sub = rows[-1]
    assert sub[1] == "小计" and sub[3:8] == [43, None, 10, 33, 30]
    assert "在手 30 ≠ 应剩 33" in sub[-1] and "先进先出不符" in sub[-1]
    assert len(warns) == 1
    rows, warns = D.balance_rows(bs, {10: 10}, {10: {10.0: 6, 12.0: 4}}, {10: 33})
    assert warns == [] and rows[0][5:7] == [6, 0]
    bs = [dict(B(1, 10, 6, 10.0), ordered=10, cancelled=4)]     # 取消 4：应剩 = 10 − 4 − 6 = 0
    rows, warns = D.balance_rows(bs, {10: 6}, {10: {10.0: 6}}, {10: 0})
    assert rows[-1][3:8] == [10, 4, 6, 0, 0] and warns == []


def test_custom_so_names():
    assert D.daily_name("LX", date(2026, 12, 11), 47) == "LX20261211-47"
    assert D.month_name("LX", "2026-12") == "LX202612-PACK"
    from invoice import price_check as PC
    for n in ("S04209", "LX20261211-47", "LX202612-PACK", "BR20261222-5", "BR202612-PACK"):
        assert PC.SO_RE.match(n)
    assert not PC.SO_RE.match("INV/2026/11/0069")


def test_gap_rows_moves_what_wh_has_and_lists_rest():
    rows = D.gap_rows({10: 74, 11: 5, 12: 3}, onhand={10: 43, 11: 5, 12: 0}, incoming={12: 1}, wh_free={10: 20})
    by = {r["pid"]: r for r in rows}
    assert set(by) == {10, 12}                       # 11 在手够
    assert (by[10]["gap"], by[10]["move"], by[10]["short"]) == (31, 20, 11)
    assert (by[12]["gap"], by[12]["move"], by[12]["short"]) == (2, 0, 2)   # 在途 1 已抵扣


def test_undelivered_and_ready_status_respect_ship_date_order():
    daily = [
        dict(id=2, name="LX20261212-5", ship_date="2026-12-12",
             lines=[dict(product_id=[10, "x"], product_uom_qty=5, qty_delivered=0)]),
        dict(id=1, name="LX20261211-47", ship_date="2026-12-11",
             lines=[dict(product_id=[10, "x"], product_uom_qty=37, qty_delivered=0),
                    dict(product_id=[11, "y"], product_uom_qty=2, qty_delivered=2)]),
    ]
    pend = D.undelivered(daily)
    assert [n for _, n, _ in pend] == ["LX20261211-47", "LX20261212-5"]
    assert pend[0][2] == {10: 37}                    # 已交付完的行不算
    assert D.ready_status(pend, "LX20261211-47", {10: 40}) == ({}, True)
    assert D.ready_status(pend, "LX20261212-5", {10: 40}) == ({10: 2}, True)   # 前一天先占 37
    assert D.ready_status(pend, "LX99999999-1", {10: 40}) == ({}, False)


def test_cheapest_in_window_and_fallback():
    L = lambda v, p, d, q=1: dict(vendor=v, price=p, qty=q, date=d, po="P1")
    lines = [L("A", 5.10, "2026-12-01"), L("B", 4.80, "2026-11-20"), L("B", 4.80, "2026-12-05", 100),
             L("C", 2.00, "2026-09-01")]                        # C 更便宜但不在窗口内
    best, basis, others = D.cheapest(lines, "2026-11-12")
    assert (best["vendor"], best["date"], basis) == ("B", "2026-12-05", "近一月")
    assert others == ["A 5.10（2026-12-01）"]
    best, basis, _ = D.cheapest([L("C", 2.00, "2026-09-01"), L("A", 3.0, "2026-10-01")], "2026-11-12")
    assert (best["vendor"], basis) == ("A", "历史")              # 窗口内没有 → 历史最近一次
    assert D.cheapest([], "2026-11-12") == (None, "", [])


def test_customer_rows_only_ordered_minus_shipped():
    bs = [B(1, 10, 6, 10.0, "11111111"), B(2, 10, 37, 12.0, "11111111"), B(3, 11, 3, 7.0, "33333333"),
          B(4, 12, 5, 1.0, "44444444")]
    rows, over = D.customer_rows(bs, {10: 40, 11: 3, 12: 6}, {"11111111": "中文名"})
    assert [r[0] for r in rows] == ["11111111"]           # 11 剩 0 不显示；12 寄超不显示
    assert rows[0][1:] == ["中文名", "x", 43, 40, 3]       # 内部编码前缀已去掉
    assert over and "44444444" in over[0]


def test_arrived_rows_subtract_gap_and_drop_zero():
    rows = [["11111111", "中文", "a", 100, 26, 74], ["22222222", "", "b", 20, 0, 20],
            ["33333333", "", "c", 30, 0, 30], ["44444444", "", "d", 6, 0, 6]]
    short = {1: 71, 2: 20, 4: 5, 9: 50}                    # 2 全没到；3 无缺口；9 不在表里
    out = D.arrived_rows(rows, short, [1, 2, 3, 4])
    assert out == [["11111111", "中文", "a", 3], ["33333333", "", "c", 30], ["44444444", "", "d", 1]]


def test_read_cn_names_picks_most_common_and_unescapes(tmp_path):
    p = ship_file(tmp_path, [("s", "O1", "T1", "PZN-11111111", 1, "鱼油 &omega;-3"),
                             ("s", "O2", "T2", "11111111", 1, "鱼油 &omega;-3"),
                             ("s", "O3", "T3", "11111111", 1, "别名")],
                  heads=("店铺", "订单号", "快递单号", "商品PNZ码", "销售数量", "商品名称匹配"))
    assert D.read_cn_names(p) == {"11111111": "鱼油 ω-3"}


def L_(id_, name, qty=0, note=False, service=False):
    return dict(id=id_, display_type="line_note" if note else False, name=name, qty=qty, service=service)


def test_split_master_tags_orders_and_cancels():
    lines = [L_(1, "A", 6),
             L_(2, "12月11日下单", note=True), L_(3, "B", 37), L_(4, "Packing", 47, service=True),
             L_(5, "12月 14日下单", note=True), L_(6, "C", 20),
             L_(7, "12月20日 取消", note=True), L_(8, "C", -5)]
    order, cancel, probs = D.split_master(lines)
    assert order == {1: None, 3: "12-11", 6: "12-14"} and cancel == {8: "12-20"} and probs == []
    # 负数行不在取消注释下 / 取消注释下出现正数行 → 报问题
    _, _, probs = D.split_master([L_(1, "12月11日下单", note=True), L_(2, "B", -1),
                                  L_(3, "12月12日取消", note=True), L_(4, "C", 2)])
    assert len(probs) == 2 and "不在" in probs[0] and "正数行" in probs[1]


def test_apply_cancels_latest_batch_first_same_price():
    bs = [B(1, 10, 6, 10.0), B(2, 10, 20, 12.0), B(3, 10, 10, 12.0)]
    probs = D.apply_cancels(bs, [dict(product_id=10, price=12.0, qty=13, name="x")])
    assert probs == []
    assert [b["qty"] for b in bs] == [6, 17, 0] and [b.get("cancelled", 0) for b in bs] == [0, 3, 10]
    rem, _ = D.fifo_remaining(bs, {10: 8})               # 取消后 FIFO 按净数扣
    assert rem == {1: 0, 2: 15, 3: 0}
    probs = D.apply_cancels(bs, [dict(product_id=10, price=11.0, qty=1, name="x"),
                                 dict(product_id=10, price=10.0, qty=7, name="y")])
    assert "没有同产品同单价" in probs[0] and "10.00, 12.00" in probs[0]
    assert "只剩 6" in probs[1]


def test_stock_rows_all_pending_counts_undelivered_daily():
    # pid 1：未发 20、客户仓库 0、WH 8 → 调 8 缺 12
    # pid 2：未发 5 + 未出库每日 SO 3，在手 8 → 不缺（在手里有 3 件是那张每日 SO 的）
    # pid 3：未发 4，在途 4 → 不缺（重复跑不重复调）；pid 4：未发 0、在手 2 → 多出 2
    rows, surplus = D.stock_rows({1: 20, 2: 5, 3: 4, 4: 0}, {2: 3}, onhand={2: 8, 4: 2}, incoming={3: 4},
                                 wh_free={1: 8, 2: 99})
    assert [(r["pid"], r["gap"], r["move"], r["short"]) for r in rows] == [(1, 20, 8, 12)]
    assert surplus == {4: 2}
    rows, _ = D.stock_rows({2: 5}, {2: 3}, onhand={2: 5}, incoming={}, wh_free={})
    assert [(r["gap"], r["short"]) for r in rows] == [(3, 3)]   # 旧口径会把这 3 件当成「已为本批调过」


def test_gap_tags_and_days():
    bs = [dict(B(1, 10, 10, 1.0), tag=None), dict(B(2, 10, 5, 1.0), tag="12-11"), dict(B(3, 10, 6, 1.0), tag="12-14")]
    rem = {1: 4, 2: 5, 3: 6}
    assert D.gap_tags(bs, rem, 10, 6) == ["12-14"]
    assert D.gap_tags(bs, rem, 10, 8) == ["12-11", "12-14"]
    assert D.gap_tags(bs, rem, 10, 15) == [None, "12-11", "12-14"]
    assert D.tag_date("12-14", date(2026, 12, 20)) == date(2026, 12, 14)
    assert D.tag_date("12-30", date(2027, 1, 3)) == date(2026, 12, 30)      # 跨年
    assert D.tag_date(None, date(2026, 12, 20)) is None


def test_register_keeps_user_orders(tmp_path):
    p = str(tmp_path / "reg.xlsx")
    assert D.read_register(p) == {}
    wb = Workbook()
    ws = wb.active
    ws.append(D.REG_HEADS)
    u0 = D.REG_HEADS.index(D.REG_USER[0])
    row = [None] * len(D.REG_HEADS)
    row[0], row[u0], row[u0 + 1] = "01111111", 10, "WhatsApp 供应商"
    ws.append(row)
    row = [None] * len(D.REG_HEADS)
    row[0], row[u0] = "02222222", 5
    ws.append(row)
    row = [None] * len(D.REG_HEADS)
    row[0] = "03333333"                                    # 没填 → 不记
    ws.append(row)
    wb.save(p)
    reg = D.read_register(p)
    assert set(reg) == {"01111111", "02222222"} and reg["01111111"][D.REG_USER[0]] == 10
    buy = [dict(pzn="01111111", short=12, move=0), dict(pzn="03333333", short=4, move=2)]
    gone = D.buy_rows_with_orders(buy, reg)
    assert (buy[0]["ordered"], buy[0]["need_order"]) == (10, 2)
    assert buy[0]["user"][1] == "WhatsApp 供应商"
    assert (buy[1]["ordered"], buy[1]["need_order"], buy[1]["tip"]) == (0, 4, "")
    assert gone == ["02222222"]                             # 缺口已补齐 → 从清单移走
    buy = [dict(pzn="01111111", short=6, move=4)]
    D.buy_rows_with_orders(buy, reg)
    assert buy[0]["need_order"] == 0 and "改小" in buy[0]["tip"] and "多 4" in buy[0]["tip"]
    row = [None] * len(D.REG_HEADS)
    row[0], row[u0] = "04444444", "十"
    ws.append(row)
    wb.save(p)
    with pytest.raises(D.StopError):
        D.read_register(p)


def test_refs_have_no_chinese_and_old_refs_still_match():
    import re as _re
    for r in (D.daily_ref("S04209", date(2026, 12, 11), 47), D.month_ref("S04209", "2026-12", 1034)):
        assert not _re.search(r"[\u4e00-\u9fff]", r)
    assert D.daily_ref("S04209", date(2026, 12, 11), 47) == "S04209 2026-12-11-47"
    assert D.month_ref("S04209", "2026-12", 1034) == "S04209 2026-12-PACK-1034"
    m = D.DAILY_RE.match("S04209 2026-12-11 发货47单")
    assert (m[1], m[2], m[3]) == ("S04209", "2026-12-11", "47")
    m = D.MONTH_RE.match("S04209 2026-12 包裹费1034单")
    assert (m[1], m[2], m[3]) == ("S04209", "2026-12", "1034")
    assert not D.DAILY_RE.match("S04209 2026-12-PACK-47")
    assert not D.MONTH_RE.match("S04209 2026-12-11-47")


def test_month_adjust_only_over_tier():
    conf = dict(tier=10, high_volume=1.0, base=2.0)       # 占位数，非真实条款
    assert D.month_adjust(10, conf) == 0
    assert D.month_adjust(11, conf) == -1.0


def test_daily_packing_probs():
    pk = [9, "[Service_Packing] Packing Fee"]
    ok = [dict(product_id=pk, product_uom_qty=12, price_unit=2.0)]
    assert D.daily_packing_probs(ok, 12, 9, 2.0) == []
    assert D.daily_packing_probs([], 5, 9, 2.0) == ["Packing Fee 共 0 ≠ 包裹数 5"]
    bad = [dict(product_id=pk, product_uom_qty=12, price_unit=1.5),
           dict(product_id=[8, "Other Service"], product_uom_qty=1, price_unit=1.0)]
    p = D.daily_packing_probs(bad, 12, 9, 2.0)
    assert len(p) == 2 and "1.50" in p[0] and "Other Service" in p[1]
    assert D.daily_packing_probs(bad[:1], 12, 9, None) == []        # 没有 config 不核单价


def test_ref_price_and_public_name():
    t = date(2026, 12, 14)
    best = dict(vendor="ACME Handel GmbH", price=1.5, qty=3, date="2026-12-14", po="P1")      # 占位数据
    assert D.ref_price(best, "近一月", t) == "ACME 1.50（12-14）"
    old = dict(best, vendor="Beispiel Pharma GmbH & Co KG", price=2.0, date="2025-11-06")
    assert D.ref_price(old, "历史", t) == "Beispiel Pharma 2.00（2025-11-06，旧）"
    assert D.ref_price(None, "", t) == "无采购记录"
    assert D.public_name("[Foo_00000001] Foo 10 St\nmore") == "Foo 10 St"


# --------------------------------------------------------------------------
# presort（ISSUES [直邮代发] AB）
# --------------------------------------------------------------------------
def total(rows, key):
    return sum(r[key] for r in rows)


def test_presort_splits_the_2026_12_22_day():
    """issue 实测那天的件数（产品用 1–14 代号）：124 件 = 客户仓库够 65 + 现货 35 + 等到货 15 + 没有货源 9。"""
    need = {1: 6, 2: 47, 3: 17, 4: 2, 5: 1, 6: 5, 7: 16, 8: 3, 9: 6, 10: 8, 11: 9, 12: 1, 13: 2, 14: 1}
    onhand = {2: 77, 3: 29, 5: 1, 6: 1, 7: 16, 8: 3, 11: 9}
    shipped = {2: 50, 3: 20, 6: 5}                    # 已寄、没有每日 SO；产品 6 寄得比客户仓库在手多 4 件
    free = {2: 150, 6: 4, 9: 10, 10: 8, 12: 5}       # 产品 6 主仓账面 4 件正好要留给补账
    arriving = {3: 65, 6: 20, 13: 6}
    rows = D.presort_rows(need, shipped, {}, onhand, {}, free, arriving, {})
    assert [total(rows, k) for k in ("need", "have", "stock", "receipt", "none")] == [124, 65, 35, 15, 9]
    by = {r["pid"]: r for r in rows}
    assert {p: r["stock"] for p, r in by.items() if r["stock"]} == {2: 20, 10: 8, 9: 6, 12: 1}
    assert {p: r["receipt"] for p, r in by.items() if r["receipt"]} == {3: 8, 6: 5, 13: 2}
    assert {p: r["none"] for p, r in by.items() if r["none"]} == {1: 6, 4: 2, 14: 1}
    assert by[6]["owed"] == 4
    # 不扣 --shipped 会误判成不用调
    wrong = {r["pid"]: r for r in D.presort_rows(need, {}, {}, onhand, {}, free, arriving, {})}
    assert wrong[2]["move"] == wrong[3]["move"] == 0


def test_presort_owed_takes_wh_stock_then_receipts():
    # 寄了 10，客户仓库只有 2 → 欠 8：主仓 5 全留、再占到货 3，今天的 4 件只能分到到货剩下的 1
    r, = D.presort_rows({1: 4}, {1: 10}, {}, {1: 2}, {}, {1: 5}, {1: 4}, {})
    assert (r["owed"], r["move"], r["stock"], r["receipt"], r["none"]) == (8, 4, 0, 1, 3)
    # 未出库的每日 SO 和 --shipped 一样算
    assert D.presort_rows({1: 4}, {}, {1: 10}, {1: 2}, {}, {1: 5}, {1: 4}, {})[0] == r


def test_presort_counts_incoming_and_does_not_transfer_twice():
    first, = D.presort_rows({1: 5}, {}, {}, {}, {}, {}, {1: 8}, {})
    assert first["receipt"] == 5
    # 草稿调拨导入后重跑：在途 5，已够，不再调
    again, = D.presort_rows({1: 5}, {}, {}, {}, {1: 5}, {}, {1: 8}, {1: 5})
    assert (again["have"], again["move"]) == (5, 0)
    # 又来 6 件：到货 8 里 5 件已答应给那张草稿，只剩 3
    more, = D.presort_rows({1: 6}, {}, {1: 5}, {}, {1: 5}, {}, {1: 8}, {1: 5})
    assert (more["receipt"], more["none"]) == (3, 3)


def dem(pid, qty, reserved=0, kind="out", own=False, picking="WH/OUT/1", origin="S00001"):
    return dict(pid=pid, qty=qty, reserved=reserved, kind=kind, own=own, picking=picking, origin=origin)


def test_wh_split_leaves_other_orders_alone():
    # 在手 23 全被预留 → 可用 0；在手 10、没预留但有别的单在等 7 → 只剩 3
    free, pledged = D.wh_split([1, 2], {1: 0, 2: 10}, [dem(1, 100, 23), dem(2, 7)])
    assert free == {1: 0, 2: 3} and pledged == {1: 0, 2: 0}
    # 已开的调拨 8 件、现货只有 3 → 现货不能再给，另 5 件等的是到货
    free, pledged = D.wh_split([1], {1: 3}, [dem(1, 8, kind="transfer", own=True)])
    assert free == {1: 0} and pledged == {1: 5}


def test_split_receipts_ignores_stale_ones():
    rs = [dict(pid=1, qty=200, picking="WH/IN/1", origin="P1", day="2025-06-18"),
          dict(pid=1, qty=6, picking="WH/IN/2", origin="P2", day="2026-12-15"),
          dict(pid=2, qty=17, picking="WH/IN/3", origin="P3", day="2026-12-14")]
    recent, old = D.split_receipts(rs, "2026-12-15")
    assert {p: [r["qty"] for r in x] for p, x in recent.items()} == {1: [6]}
    assert {p: [r["qty"] for r in x] for p, x in old.items()} == {1: [200], 2: [17]}


def test_map_products_uses_substitute_and_prefers_master():
    subst = {"00000001": ["00000002"], "00000003": ["00000004"]}
    pid_of = {"00000001": 1, "00000002": 2, "00000003": 3, "00000004": 4}
    qty = {"00000001": 47, "00000002": 3, "00000003": 5, "99": 1}
    got, codes, unknown = D.map_products(qty, pid_of, subst, {1, 2, 3})
    assert got == {2: 50, 3: 5}                        # 替代品 4 不在主单上 → 仍用 3
    assert codes == {2: ["00000001", "00000002"], 3: ["00000003"]} and unknown == {"99": 1}


def test_presort_hints_name_the_blocking_picking():
    r = dict(need=6, owed=0, receipt=0, none=6)
    tips = D.presort_hints(r, 23, [dem(1, 100, 23, picking="WH/OUT/9", origin="S00009")], [], [], 10)
    assert any("WH/OUT/9" in t and "S00009" in t and "已预留 23" in t and "取消预留" in t for t in tips)
    r = dict(need=6, owed=0, receipt=6, none=0)
    tips = D.presort_hints(r, 0, [dem(1, 150, 0, picking="WH/OUT/9")], [], [], None)
    assert any("先验证这张调拨" in t and "WH/OUT/9" in t for t in tips) and any("主单没有" in t for t in tips)
    assert D.presort_hints(dict(need=6, owed=0, receipt=0, none=0), 50, [dem(1, 5)], [], [], 6) == []


def test_read_shipments_any_code_keeps_customer_rows(tmp_path):
    p = ship_file(tmp_path, [("s", "O1", None, "1111111", 1), ("s", "O2", "T2", "1234567890123456", 2)])
    with pytest.raises(D.StopError):
        D.read_shipments(p)
    assert dict(D.read_shipments(p, any_code=True)[0]) == {"01111111": 1, "1234567890123456": 2}


class FakeOdoo:
    """库位 8 = WH/Stock、158 = 客户仓库、166 = 另一个客户的仓库、5 = 客户。"""
    usage = {8: "internal", 158: "internal", 166: "internal", 5: "customer"}

    def __init__(self, moves=(), quants=()):
        self.moves, self.quants = moves, quants

    def search_read_all(self, model, domain, fields, order=None):
        if model == "stock.quant":
            loc = domain[0][2]
            return [dict(product_id=[p, ""], quantity=q, reserved_quantity=res) for at, p, q, res in self.quants if at == loc]
        side = {d[0]: d[2] for d in domain if d[1] == "child_of"}
        return [dict(m, location_dest_id=[m["dest"], ""]) for m in self.moves
                if side.get("location_dest_id", m["dest"]) == m["dest"] and side.get("location_id", m["src"]) == m["src"]]

    def execute(self, model, method, args, kw=None):
        if method == "read":
            return [dict(id=i, usage=self.usage[i]) for i in args[0]]
        return [args[0][0][2]]                         # 库位 child_of 只有自己


def mv(pid, qty, dest, reserved=0, state="confirmed", src=8, code="internal", name="WH/INT/1"):
    return dict(product_id=[pid, ""], product_uom_qty=qty, quantity_done=qty, reserved_availability=reserved, state=state,
                src=src, dest=dest, picking_id=[1, name], picking_code=code, origin="")


def test_waiting_transfer_is_in_transit_but_not_arrived():
    od = FakeOdoo([mv(1, 8, 158, state="draft"), mv(1, 3, 158, reserved=3, state="assigned"),
                   mv(1, 4, 158, reserved=4, state="assigned", src=4, code="incoming", name="X/IN/1")])
    inc, picks, waiting = D.incoming_to(od, 158)
    assert inc == {1: 15} and waiting == {1: 12} and picks[1] == {"WH/INT/1", "X/IN/1"}   # 填了完成数、没验证也还是在途


def test_wh_usable_counts_transfers_and_skips_draft_deliveries():
    od = FakeOdoo([mv(1, 8, 158, state="draft"), mv(1, 2, 166, state="draft"), mv(1, 5, 5, code="outgoing"),
                   mv(1, 50, 5, state="draft", code="outgoing")], [(8, 1, 20, 0)])
    assert D.wh_usable(od, 8, {1})[0] == {1: 5}           # 20 − 8 − 2 − 5
    assert D.wh_usable(od, 8, {1}, 158)[0] == {1: 13}     # 调往自己仓库的不扣


def plan_env(monkeypatch, od):
    monkeypatch.setattr(D, "source_wh", lambda od: (8, 99))
    return dict(stock_loc=158, stock_loc_name="K/Stock"), [B(1, 1, 10, 5.0)]


def test_arrived_ignores_waiting_transfer_but_stock_deducts_it(monkeypatch):
    # 主单 10 件，客户仓库、主仓都空，等到货的调拨草稿 8 件
    od = FakeOdoo([mv(1, 8, 158, state="draft")])
    mso, batches = plan_env(monkeypatch, od)
    row, = D.stock_plan(od, mso, batches, [])[0]
    assert (row["gap"], row["short"]) == (2, 2)            # stock：在途算，只缺 2，不重复买 / 调
    row, = D.stock_plan(od, mso, batches, [], arrived=True)[0]
    assert row["short"] == 10                              # report --arrived：一件都没到
    # 入库后（主仓 8 件，调拨还没验证）：算已到货；stock 也不把这 8 件再调一次
    od.quants = [(8, 1, 8, 0)]
    assert D.stock_plan(od, mso, batches, [], arrived=True)[0][0]["short"] == 2
    row, = D.stock_plan(od, mso, batches, [])[0]
    assert (row["move"], row["short"]) == (0, 2)


def test_gap_plan_does_not_reuse_stock_promised_to_a_transfer(monkeypatch):
    od = FakeOdoo([mv(1, 8, 158, state="draft")], [(8, 1, 8, 0)])
    mso, batches = plan_env(monkeypatch, od)
    monkeypatch.setattr(D, "open_receipts", lambda od, pids: {})
    rows, moves, warns, _ = D.gap_plan(od, mso, batches, [], {1: 10})
    assert (rows[0]["gap"], rows[0]["short"], moves) == (2, 2, [])
    assert any("8 件还没分到货" in w for w in warns)


def test_cmd_presort_writes_two_transfers_and_a_move_list(tmp_path, monkeypatch):
    batches = [B(1, 1, 10, 5.0, "00000001"), B(2, 2, 10, 5.0, "00000002"), B(3, 3, 1, 5.0, "00000003")]
    od = FakeOdoo(quants=[(8, 1, 4, 0)])
    monkeypatch.setattr(D, "connect", lambda: od)
    monkeypatch.setattr(D, "source_wh", lambda od: (8, 99))
    monkeypatch.setattr(D, "subst_conf", lambda: {"00000009": ["00000001"]})
    monkeypatch.setattr(D, "load_master", lambda od, m: (dict(stock_loc=158, stock_loc_name="K/Stock"), batches))
    monkeypatch.setattr(D, "load_children", lambda od, m: ([], [], []))
    monkeypatch.setattr(D, "find_products", lambda od, codes: {})
    today = date.today().isoformat()
    monkeypatch.setattr(D, "recent_receipts", lambda od, wh, pids: [
        dict(pid=1, qty=3, picking="WH/IN/5", origin="P5", day=today),
        dict(pid=2, qty=99, picking="WH/IN/1", origin="P1", day="2020-01-01")])
    p = ship_file(tmp_path, [("s", "O1", "T1", "9", 6), ("s", "O2", "T2", "2", 2), ("s", "O3", "T3", "88", 1)])
    files, msg = D.cmd_presort(p, "S1", [], str(tmp_path / "out"))
    assert [os.path.basename(f).split("_")[1] for f in files[:2]] == ["现货", "等到货"] and len(files) == 3
    def imported(f):
        rows = list(D.load_workbook(f).worksheets[0].iter_rows(values_only=True))
        assert list(rows[0]) == D.PICK_COLS and rows[1][:4] == (99, 8, 158, False)
        return [(r[5], r[7]) for r in rows[1:]]
    assert imported(files[0]) == [(1, 4)] and imported(files[1]) == [(1, 2)]        # 没有货源的 2 不进导入表
    ws = D.load_workbook(files[2]).worksheets[0]
    got = [tuple(c.value for c in r) for r in ws.iter_rows(min_row=3)]
    assert [(r[0], r[2], r[3], r[4], r[5]) for r in got] == [
        ("00000001", 4, "现货", None, None), ("00000001", 2, "等到货", "WH/IN/5（P5，3）", None),
        ("00000002", 2, "没有货源（不用移）", None, None), ("00000088", 1, "没有货源（不用移）", None, None)]
    text = "\n".join(msg)
    assert "现货可调 4 件，等到货 2 件，没有货源 3 件" in text and "WH/IN/1（P1，99）" in text
    assert "00000009 → 00000001" in text


# ---- count：客户仓库库存快盘（erp-private#1）----
def quant(pid, lot, qty, res=0):
    return dict(product_id=[pid, ""], lot_id=[lot, ""] if lot else False, quantity=qty, reserved_quantity=res)


C_PRODS = {1: dict(id=1, pzn="1111111", default_code="A_01111111", name="[A_01111111] Alpha"),
           2: dict(id=2, pzn=False, default_code="B_x", name="Beta")}
C_LOTS = {5: ("L5", date(2026, 11, 30)), 6: ("L6", date(2027, 3, 22)), 7: ("L7", date(2027, 3, 23))}


def test_add_months_clamps_to_month_end():
    assert D.add_months(date(2026, 11, 30), 3) == date(2027, 2, 28)
    assert D.add_months(date(2026, 9, 30), 3) == date(2026, 12, 30)
    assert D.add_months(date(2026, 12, 22), 3) == date(2027, 3, 22)


def test_count_rows_one_line_per_product_and_flags_lots():
    products, rows = D.count_rows(
        [quant(2, None, 4), quant(1, 7, 3), quant(1, 6, 2, res=1), quant(1, 5, 1), quant(1, 7, 2), quant(1, 5, 0)],
        C_PRODS, C_LOTS, date(2026, 12, 22))
    assert [(p["pzn"], p["name"], p["qty"]) for p in products] == [("01111111", "Alpha", 8), ("B_x", "Beta", 4)]
    assert [(r["lot"], r["qty"], r["note"]) for r in rows] == [
        ("L5", 1, "已过期"), ("L6", 2, "3 个月内到期；有预留"), ("L7", 5, ""), ("", 4, "")]


def test_count_rows_negative_is_not_hidden_by_other_location():
    _, rows = D.count_rows([quant(1, 7, 5), quant(1, 7, -2)], C_PRODS, C_LOTS, date(2026, 12, 22))
    assert [(r["qty"], r["note"]) for r in rows] == [(3, "负库存")]


class CountOdoo:
    def __init__(self, quants, loc=158):
        self.quants, self.loc = quants, loc

    def search_read_all(self, model, domain, fields, order=None):
        assert model == "stock.quant" and ["location_id", "child_of", 158] in domain
        return self.quants

    def execute(self, model, method, args, kw=None):
        return {"sale.order": [dict(id=9, name="S1", warehouse_id=[3, "K"])],
                "stock.warehouse": [dict(id=3, lot_stock_id=[self.loc, "K/Stock"], code="K")],
                "product.product": list(C_PRODS.values()),
                "stock.production.lot": [dict(id=5, name="L5", expiration_date="2020-11-29 23:00:00")]}[model]


def test_cmd_count_writes_both_sheets_and_never_overwrites(tmp_path, monkeypatch):
    monkeypatch.setattr(D, "connect", lambda: CountOdoo([quant(1, 5, 3, res=2), quant(2, None, 4)]))
    monkeypatch.setattr(D, "source_wh", lambda od: (8, 99))
    files, msg = D.cmd_count("S1", str(tmp_path))
    day = date.today().strftime("%Y%m%d")
    assert [os.path.basename(f) for f in files] == [f"K盘点表_{day}.xlsx", f"K账面快照_{day}.xlsx"]
    ws = D.load_workbook(files[0])["盘点"]
    assert [tuple(r) for r in ws.iter_rows(values_only=True)] == [
        tuple(D.COUNT_HEADS), ("01111111", "Alpha", 3, None, '=IF(D2="","",D2-C2)', None),
        ("B_x", "Beta", 4, None, '=IF(D3="","",D3-C3)', None)]
    snap = [tuple(r) for r in D.load_workbook(files[1])["账面"].iter_rows(values_only=True)]
    assert snap[1] == ("01111111", "Alpha", "L5", "11/2020", 3, 2, "已过期；有预留") and snap[2][2:4] == (None, None)
    text = "\n".join(msg)
    assert "2 个产品 / 2 个批次行 / 7 件" in text and "⚠ 已过期：01111111" in text and "⚠ 有预留 2 件（1 个产品）" in text
    again, _ = D.cmd_count("S1", str(tmp_path))
    assert not set(again) & set(files)


def test_cmd_count_empty_and_main_warehouse(tmp_path, monkeypatch):
    monkeypatch.setattr(D, "source_wh", lambda od: (8, 99))
    monkeypatch.setattr(D, "connect", lambda: CountOdoo([]))
    assert D.cmd_count("S1", str(tmp_path))[0] == [] and not list(tmp_path.iterdir())
    monkeypatch.setattr(D, "connect", lambda: CountOdoo([], loc=8))
    with pytest.raises(D.StopError):
        D.cmd_count("S1", str(tmp_path))


# ---- so：替代发货的 PZN（erp-private#2）----
SUB = {"02244798": ["02144536"]}


def test_swap_map_always_uses_substitute_but_only_if_on_master():
    assert D.swap_map(["02244798", "11111111"], SUB, {"02244798", "02144536", "11111111"}) == {"02244798": "02144536"}
    assert D.swap_map(["02244798"], SUB, {"02244798"}) == {}            # 这个客户主单上没有替代品：不换
    assert D.swap_map(["02144536"], SUB, {"02144536"}) == {}            # 已经是替换后的表
    assert D.swap_map(["00000001"], {"00000001": ["2", "3"]}, {"00000003"}) == {"00000001": "00000003"}    # 靠前的不在主单上就看下一个
    assert D.swap_qty({"02244798": 3, "02144536": 2, "9": 1}, {"02244798": "02144536"}) == {"02144536": 5, "9": 1}


def test_write_swapped_keeps_everything_else(tmp_path):
    p = ship_file(tmp_path, [("s", "O1", "T1", "PZN-02244798", 2), ("s", "O2", "T2", 2244798, 1),
                             ("s", "O3", "T3", "11111111", 1)], pre=[("每日发货表 02244798",)])
    dest = str(tmp_path / "x.xlsx")
    assert D.write_swapped(p, {"02244798": "02144536"}, dest) == {"02244798": 2}
    rows = D.read_sheet_rows(dest)
    assert rows[0][0] == "每日发货表 02244798"
    assert [r[3] for r in rows[2:]] == ["PZN-02144536", "02144536", "11111111"]
    assert D.read_shipments(dest) == ({"02144536": 3, "11111111": 1}, 3, 3)
    assert D.read_shipments(p)[0] == {"02244798": 3, "11111111": 1}     # 原表没动
    c = tmp_path / "a.csv"
    c.write_text("店铺,订单号,快递单号,商品PNZ码,销售数量\ns,O1,0012,02244798,2\n", encoding="utf-8-sig")
    assert D.write_swapped(str(c), {"02244798": "02144536"}, str(tmp_path / "b.csv")) == {"02244798": 1}
    assert D.read_sheet_rows(str(tmp_path / "b.csv"))[1] == ("s", "O1", "0012", "02144536", "2")


def so_env(monkeypatch, tmp_path, batches):
    monkeypatch.setattr(D, "connect", lambda: None)
    monkeypatch.setattr(D, "ROOT", str(tmp_path))
    monkeypatch.setattr(D, "customer_conf", lambda m: dict(prefix="ZZ", packing=dict(base=1.0, tier=None, high_volume=None)))
    monkeypatch.setattr(D, "load_master", lambda od, m: (
        dict({k: [1, "x"] for k in D.HEAD_FIELDS}, stock_loc=158, stock_loc_name="K/Stock"), batches))
    monkeypatch.setattr(D, "load_children", lambda od, m: ([], [], []))
    monkeypatch.setattr(D, "stock_available", lambda od, loc: ({}, {}))
    monkeypatch.setattr(D, "check_name_free", lambda od, n: "")
    monkeypatch.setattr(D, "packing_product", lambda od, fp: dict(id=99, display_name="Packing", uom_id=[1, ""], taxes=[]))
    monkeypatch.setattr(D, "gap_output", lambda *a, **k: ([], []))
    monkeypatch.setattr(D, "subst_conf", lambda: SUB)


def test_cmd_so_books_substitute_and_writes_replaced_sheet(tmp_path, monkeypatch):
    so_env(monkeypatch, tmp_path, [B(1, 1, 50, 9.0, "02244798"), B(2, 2, 3, 5.0, "02144536"), B(3, 2, 9, 6.0, "02144536")])
    p = ship_file(tmp_path, [("s", "O1", "T1", "02244798", 4), ("s", "O2", "T2", "02144536", 1)],)
    files, msg = D.cmd_so(p, "S1", date(2026, 12, 22), str(tmp_path / "o"))
    rows = list(D.load_workbook(files[0]).worksheets[0].iter_rows(values_only=True))
    i = {h: k for k, h in enumerate(rows[0])}
    got = [(r[i["order_line/product_id/.id"]], r[i["order_line/product_uom_qty"]], r[i["order_line/price_unit"]]) for r in rows[1:]]
    assert got == [(2, 3, 5.0), (2, 2, 6.0), (99, 2, 1.0)]              # 原 PZN 还有 50 也不用；替代品自己先进先出
    assert os.path.basename(files[1]) == "ship_替换后.xlsx"
    assert D.read_shipments(files[1])[0] == {"02144536": 5}
    assert any("02244798 按 02144536 记，1 行 4 件" in m for m in msg)


def test_cmd_so_stops_when_substitute_is_short(tmp_path, monkeypatch):
    so_env(monkeypatch, tmp_path, [B(1, 1, 50, 9.0, "02244798"), B(2, 2, 3, 5.0, "02144536")])
    p = ship_file(tmp_path, [("s", "O1", "T1", "02244798", 4)])
    with pytest.raises(D.StopError) as e:
        D.cmd_so(p, "S1", date(2026, 12, 22), str(tmp_path / "o"))
    assert "只剩 3" in str(e.value) and "02244798（4 件）已按" in str(e.value)
    assert not (tmp_path / "o").exists()                                # 停下就什么都不出


def test_cmd_so_without_substitute_writes_no_extra_sheet(tmp_path, monkeypatch):
    so_env(monkeypatch, tmp_path, [B(1, 1, 50, 9.0, "02244798")])       # 主单上没有替代品的客户
    p = ship_file(tmp_path, [("s", "O1", "T1", "02244798", 4)])
    files, msg = D.cmd_so(p, "S1", date(2026, 12, 22), str(tmp_path / "o"))
    assert not any("替换后" in f for f in files) and not any("替代" in m for m in msg)


def test_substitute_borrows_chinese_name(tmp_path, monkeypatch):
    monkeypatch.setattr(D, "names_path", lambda m: str(tmp_path / "n.json"))
    monkeypatch.setattr(D, "subst_conf", lambda: SUB)
    (tmp_path / "n.json").write_text('{"02244798": "优思弗"}', encoding="utf-8")
    assert D.update_names("S1", [])["02144536"] == "优思弗"
    assert "02144536" not in (tmp_path / "n.json").read_text(encoding="utf-8")
