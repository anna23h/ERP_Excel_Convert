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
