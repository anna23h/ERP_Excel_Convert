"""order_pool 的单测（不连 Odoo；数据都是编的）。"""
import os
import sys

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from direct_ship import direct_ship as D  # noqa: E402
from direct_ship import order_pool as P  # noqa: E402

A, B_, C = "11111111", "22222222", "33333333"


def R(order, code=A, qty=1, track="", time="2026-01-01 10:00:00"):
    return dict(order=order, code=code, qty=qty, track=track, time=time, name="x")


def ev(kind, *rows, day=None, src="s"):
    return dict(id=str(id(rows)), kind=kind, date=day, source=src, rows=list(rows))


def sheet(path, rows, heads=("订单日期", "订单号", "快递单号", "商品PNZ码", "商品名称匹配", "销售数量", "收件人")):
    wb = Workbook()
    wb.active.append(list(heads))
    for r in rows:
        wb.active.append(list(r))
    wb.save(path)
    return str(path)


@pytest.fixture
def pool(tmp_path, monkeypatch):
    monkeypatch.setattr(P, "ROOT", str(tmp_path))
    monkeypatch.setattr(P, "subst_conf", lambda: {})
    return tmp_path


def opened(events, subst=None):
    return {(l["order"], l["code"]): l["qty"] for l in P.open_lines(P.replay(events, subst)[0])}


def test_read_orders_keeps_long_codes_and_drops_names(tmp_path):
    p = sheet(tmp_path / "a.xlsx", [("2026-01-01 08:00:00", "O1", "T10", 1111111, "a&amp;b", 2.0, "某某"),
                                    ("2026/1/2 9:05", "O2", "T20", "0104900000000000", "y", 1, "某某")])
    rows = P.read_orders(p)
    assert [(r["order"], r["code"], r["qty"]) for r in rows] == [("O1", "01111111", 2), ("O2", "0104900000000000", 1)]
    assert rows[0]["name"] == "a&b" and rows[1]["time"] == "2026-01-02 09:05:00"
    assert "某某" not in str(rows)


def test_read_orders_stops_on_bad_rows_and_lossy_numbers(tmp_path):
    p = sheet(tmp_path / "a.xlsx", [("", None, "T", A, "x", 1, ""), ("", 3.316623206174e18, "T", A, "x", 1, ""),
                                    ("", "O3", "T", A, "x", 1.5, "")])
    with pytest.raises(D.StopError) as e:
        P.read_orders(p)
    assert all(f"第 {k} 行" in str(e.value) for k in (2, 3, 4))


def test_unshipped_orders_stay_open_until_sent_or_cancelled():
    imp = ev("import", R("O1"), R("O2", qty=3), R("O3"))
    assert opened([imp]) == {("O1", A): 1, ("O2", A): 3, ("O3", A): 1}
    evs = [imp, ev("ship", R("O1"), R("O2", qty=1), day="2026-01-02"), ev("cancel", dict(order="O3"))]
    assert opened(evs) == {("O2", A): 2}                      # 部分寄出，剩的还在


def test_ship_before_import_still_matches_and_order_of_import_does_not_matter():
    s, i = ev("ship", R("O1"), day="2026-01-02"), ev("import", R("O1"))
    assert P.replay([s])[1][0]["order"] == "O1"
    assert opened([s, i]) == opened([i, s]) == {} and P.replay([s, i])[1] == []


def test_same_day_sheet_imported_twice_counts_once_other_day_warns():
    i = ev("import", R("O1"))
    evs = [i, ev("ship", R("O1"), day="2026-01-02"), ev("ship", R("O1"), R("O9"), day="2026-01-02")]
    lines, outside, warns = P.replay(evs)
    assert lines[("O1", A)]["sent"] == 1 and warns == [] and [r["order"] for r in outside] == ["O9"]
    warns = P.replay(evs + [ev("ship", R("O1"), day="2026-01-03")])[2]
    assert any("重复寄" in w for w in warns)


def test_shipped_rows_merges_split_rows_in_one_sheet():
    rows = P.shipped_rows([ev("ship", R("O1"), R("O1", qty=2), day="2026-01-02")])
    assert [(r["order"], r["qty"]) for r in rows] == [("O1", 3)]


def test_substitute_matches_but_wrong_product_is_flagged():
    i = ev("import", R("O1"), R("O2"))
    evs = [i, ev("ship", R("O1", B_), R("O2", C), day="2026-01-02")]
    lines, _, warns = P.replay(evs, {A: [B_]})
    assert lines[("O1", A)]["sent"] == 1 and lines[("O2", A)]["sent"] == 0
    assert any("O2" in w and C in w for w in warns)


def test_reappearing_order_keeps_one_entry_and_newest_waybill():
    lines, _, warns = P.replay([ev("import", R("O1", track="T10")), ev("import", R("O1", qty=2, track="T90"))])
    assert len(lines) == 1 and lines[("O1", A)]["qty"] == 1 and lines[("O1", A)]["track"] == "T90"
    assert any("按先来的算" in w for w in warns)


def states(rows, master, cust, wh, subst=None):
    o = P.open_lines(P.replay([ev("import", *rows)])[0])
    P.allocate(o, master, cust, wh, subst)
    return {l["order"]: l["state"] for l in o}, o


def test_allocate_oldest_first_through_four_states():
    rows = [R(f"O{i}", time=f"2026-01-0{i} 00:00:00") for i in (4, 2, 3, 1)]
    st, _ = states(rows, {A: 3}, {A: 1}, {A: 1})
    assert st == {"O1": P.READY, "O2": P.MOVE, "O3": P.WAIT, "O4": P.ORDER}


def test_incomplete_multi_item_order_waits_and_frees_its_stock():
    rows = [R("O1", A, time="2026-01-01"), R("O1", B_, time="2026-01-01"), R("O2", A, time="2026-01-02")]
    st, _ = states(rows, {A: 2, B_: 1}, {A: 1}, {})
    assert st == {"O1": P.WAIT, "O2": P.READY}


def test_allocate_uses_substitute_stock():
    st, o = states([R("O1")], {B_: 1}, {B_: 1}, {}, {A: [B_]})
    assert st == {"O1": P.READY} and o[0]["use"] == B_


def test_restock_counts_units_and_adds_oversent():
    master = {A: 1, B_: 1}
    P.take_sent({A: 2}, master, {}, {})
    assert master[A] == -1
    o = P.open_lines(P.replay([ev("import", R("O1", qty=3), R("O2"), R("O3", B_))])[0])
    P.allocate(o, master, {}, {})
    assert [(r["code"], r["qty"], r["left"], r["more"]) for r in P.restock_rows(o, master)] == [(A, 4, -1, 5)]


def test_restock_uses_leftover_too_small_for_a_big_order():
    master = {A: 2}
    o = P.open_lines(P.replay([ev("import", R("O1", qty=3))])[0])
    P.allocate(o, master, {}, {})
    assert [(r["left"], r["more"]) for r in P.restock_rows(o, master)] == [(2, 1)]


def test_take_sent_drains_customer_stock_then_wh():
    m, c, w = {A: 5}, {A: 1}, {A: 3}
    P.take_sent({A: 3}, m, c, w)
    assert (m[A], c[A], w[A]) == (2, 0, 1)


def test_track_gaps():
    t = [f"PT{n:05d}" for n in range(100, 300, 10)]
    assert P.track_gaps(t) == []
    assert P.track_gaps([x for x in t if x not in ("PT00200", "PT00210")]) == [("PT", "PT00190", "PT00220", 2)]
    assert P.track_gaps(["SF1", "SF7", "SF90"]) == []


def test_cli_import_is_idempotent_and_bad_file_writes_nothing(pool, capsys):
    good = sheet(pool / "a.xlsx", [("2026-01-01 08:00:00", "O1", "T1", A, "x", 1, "某某")])
    bad = sheet(pool / "b.xlsx", [("2026-01-01 08:00:00", "O2", "T2", A, "x", 0, "某某")])
    assert P.main(["import", good, bad, "--customer", "X"]) == 2
    assert P.load_events(P.pool_dir("X")) == []
    for _ in range(2):
        assert P.main(["import", good, "--customer", "X"]) == 0
    assert "跳过" in capsys.readouterr().out
    folder = P.pool_dir("X")
    assert len(os.listdir(folder)) == 1
    assert "某某" not in open(os.path.join(folder, os.listdir(folder)[0]), encoding="utf-8").read()


def test_pool_moved_from_mac_ignores_sidecar_files_and_new_pool_is_announced(pool, capsys):
    p = sheet(pool / "a.xlsx", [("2026-01-01 08:00:00", "O1", "T1", A, "x", 1, "")])
    P.main(["import", p, "--customer", "X"])
    assert "新建订单池" in capsys.readouterr().out
    with open(os.path.join(P.pool_dir("X"), "._1_import_x.json"), "wb") as f:
        f.write(b"\x00\x05\x16\x07\xff")
    assert P.main(["import", p, "--customer", "X"]) == 0
    assert "新建订单池" not in capsys.readouterr().out


def test_cli_ship_into_empty_pool_stops(pool):
    p = sheet(pool / "a.xlsx", [("", "O1", "T1", A, "x", 1, "")])
    assert P.main(["ship", p, "--date", "2026-01-02", "--customer", "X"]) == 2


def test_confirm_sheet_round_trips_through_cancel(pool):
    src = sheet(pool / "a.xlsx", [("2026-01-01 08:00:00", "O1", "T1", A, "x", 1, ""),
                                  ("2026-01-02 08:00:00", "O2", "T2", A, "x", 1, "")])
    P.main(["import", src, "--customer", "X"])
    o = P.open_lines(P.replay(P.load_events(P.pool_dir("X")))[0])
    m = {A: 1}
    P.allocate(o, m, {}, {A: 1})
    f = str(pool / "c.xlsx")
    P.write_confirm(f, o, P.restock_rows(o, m))
    P.write_plan(str(pool / "p.xlsx"), o, P.restock_rows(o, m), P.date(2026, 1, 3))
    wb = load_workbook(f)
    assert P.MOVE not in str([[c.value for c in r] for ws in wb for r in ws])   # 内部状态不给客户看
    ws = wb["全部未发订单"]
    for r in ws.iter_rows(min_row=2):
        r[-1].value = "取消" if r[4].value == "O2" else "要发"
    wb.save(f)
    assert P.read_cancels(f) == (["O2"], ["O1：要发"])
    assert P.main(["cancel", f, "--customer", "X"]) == 0
    assert opened(P.load_events(P.pool_dir("X"))) == {("O1", A): 1}
    assert P.main(["cancel", "--orders", "O99", "--customer", "X"]) == 2
