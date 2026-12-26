"""receipt_split 的单测（不连 Odoo；数据都是编的）。"""
import os
import sys
from collections import OrderedDict

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from direct_ship import direct_ship as D  # noqa: E402
from direct_ship import receipt_split as R  # noqa: E402
from common import localconf  # noqa: E402

L = R.L
A, B_, C = "01111111", "02222222", "03333333"


def test_allot_wh_first_then_oldest_order_then_stock():
    wants = R.demands("L", A, 6, 1, [("2026-01-03", 2), ("2026-01-01", 2)]) + R.demands("B", A, 3, 0, [("2026-01-02", 1)])
    assert [(k[0], c, q) for k, c, _, q in sorted(wants)] == [(1, "L", 1), (1, "B", 1), (1, "L", 2), (2, "B", 2), (2, "L", 3)]
    wh, split = R.allot(wants, {A: 1}, [("m1", A, 2), ("m2", A, 1)])
    assert wh == {("L", A): 1} and split == {"m1": {"B": 1, "L": 1}, "m2": {"L": 1}}


def test_demands_never_exceed_gap_and_claim_goes_first():
    assert sum(q for *_, q in R.demands("L", A, 2, 0, [("2026-01-01", 5)])) == 2
    assert R.demands("L", A, 5, 0, [("2026-01-01", 3)], claim=2) == [((0, ""), "L", A, 2), ((1, "2026-01-01"), "L", A, 1), ((2, ""), "L", A, 2)]


def test_codes_map_old_and_new_pzn_to_one():
    c = R.Codes()
    assert c.add("X_01111111", "Foo (New PZN 02222222)") == B_
    assert c("01111111") == B_ == c(B_) and c.add("X_03333333_GW", "Bar") == C


def pickings(*moves, ref="WH/IN/1"):
    return OrderedDict([(ref, dict(ref=ref, partner="P", origin=None, moves=OrderedDict(
        (mid, dict(product=f"[X_{code}] Prod {code}", demand=q, uom="U", loc_from="V", loc_to="S", lines=[f"{mid}l"]))
        for mid, code, q in moves)))])


def test_keep_old_split_and_warn_when_quantity_changed():
    rec = {"WH/IN/1": dict(date="2026-01-01", moves={"m1": dict(pzn=A, soll=5, split={"L": 3, "B": 2})})}
    assert R.keep_old(rec, pickings(("m1", A, 5))) == ({"m1": {"L": 3, "B": 2}}, [])
    kept, warns = R.keep_old(rec, pickings(("m1", A, 4), ("m2", B_, 1)))
    assert kept == {"m1": {"L": 3, "B": 1}} and "作废" in warns[0]
    assert R.keep_old(rec, pickings(("m1", A, 5)), ["WH/IN/1"]) == ({}, [])


def test_read_list(tmp_path):
    def mk(*rows):
        wb = Workbook()
        for r in rows:
            wb.active.append(r)
        wb.save(tmp_path / "l.xlsx")
        return str(tmp_path / "l.xlsx")
    got, mark = R.read_list(mk(["客户", "商品PNZ码", "下单数量"], ["r", "PZN-1111111", 3], ["R", 1111111, 2]))
    assert got == {("R", A): 5} and mark
    with pytest.raises(D.StopError, match="第 3 行"):
        R.read_list(mk(["客户", "PZN", "数量"], ["R", A, 1], ["R", B_, None]))
    with pytest.raises(D.InputError):
        R.read_list(mk(["客户", "数量"], ["R", 1]))


class FakeOd:
    picks, moves = [], []

    def search_read_all(self, model, *a, **k):
        return self.picks if model == "stock.picking" else self.moves


@pytest.fixture
def world(tmp_path, monkeypatch):
    od = FakeOd()
    od.picks, od.moves = [], []
    st = dict(gap={A: 4, B_: 2}, wh={}, od=od, exp=None)
    monkeypatch.setattr(R, "ROOT", str(tmp_path))
    monkeypatch.setattr(D, "connect", lambda: od)
    monkeypatch.setattr(D, "source_wh", lambda od: (1, 1))
    monkeypatch.setattr(D, "find_products", lambda od, codes: {})
    monkeypatch.setattr(localconf, "get", lambda k, *a: {"S1": {"prefix": "LX"}} if k == D.CUSTOMERS_CONF else {})
    monkeypatch.setattr(R, "master_state", lambda od, m, codes: dict(cust="L", gap=dict(st["gap"]), have={}, names={},
                                                                     pids={1: A, 2: B_, 3: C}, loc=9))
    monkeypatch.setattr(D, "wh_usable", lambda od, wl, pids, own=None: ({p: st["wh"].get(p, 0) for p in pids}, {}, {}))
    monkeypatch.setattr(L, "read_export", lambda ws: st["exp"])
    Workbook().save(tmp_path / "e.xlsx")
    st["path"], st["out"] = str(tmp_path / "e.xlsx"), str(tmp_path / "out")
    return st


def split_of(path):
    return {b["move_id"]: b["split"] for b in L.read_entry(load_workbook(path)["Erfassung"])}


def test_second_export_keeps_first_split_and_deducts_it(world):
    world["exp"] = pickings(("m1", A, 3))
    p, _ = R.cmd(world["path"], out=world["out"])
    assert split_of(p) == {"m1": "L 3"}
    world["exp"] = OrderedDict([*pickings(("m1", A, 3)).items(), *pickings(("m2", A, 5), ref="WH/IN/2").items()])
    p, msg = R.cmd(world["path"], out=world["out"])
    assert split_of(p) == {"m1": "L 3", "m2": "L 1"} and "沿用" in "".join(msg)
    world["exp"] = pickings(("m3", A, 5), ref="WH/IN/3")                         # 前两张没导出、也没入库
    world["od"].picks = [dict(id=1, name="WH/IN/1", state="assigned"), dict(id=2, name="WH/IN/2", state="assigned")]
    p, _ = R.cmd(world["path"], out=world["out"])
    assert split_of(p) == {"m3": None}
    world["od"].picks = [dict(id=1, name="WH/IN/1", state="done"), dict(id=2, name="WH/IN/2", state="cancel")]
    world["od"].moves = [dict(product_id=[1, f"[X_{A}] Prod"], picking_id=[1, "WH/IN/1"], quantity_done=3)]
    world["wh"] = {1: 3}                                                        # 入库了还没调拨 → 主仓现货覆盖
    p, _ = R.cmd(world["path"], out=world["out"], redo=["WH/IN/3"])
    assert split_of(p) == {"m3": "L 1"}


def test_listed_customer_goods_stay_reserved_while_same_list_is_used(world, tmp_path):
    wb = Workbook()
    for r in (["客户", "PZN", "数量"], ["R", C, 5], ["L", A, 99]):
        wb.active.append(r)
    lst = str(tmp_path / "r.xlsx")
    wb.save(lst)
    world["exp"] = pickings(("m1", C, 3))
    p, msg = R.cmd(world["path"], lst, out=world["out"])
    assert split_of(p) == {"m1": "R 3"} and any("以主单为准" in m for m in msg)
    world["exp"] = pickings(("m2", C, 9), ref="WH/IN/2")
    world["od"].picks = [dict(id=1, name="WH/IN/1", state="done")]
    world["od"].moves = [dict(product_id=[3, f"[X_{C}] Prod"], picking_id=[1, "WH/IN/1"], quantity_done=3)]
    world["wh"] = {3: 3}
    p, _ = R.cmd(world["path"], lst, out=world["out"])
    assert split_of(p) == {"m2": "R 2"}


def test_filled_sheet_gives_customer_arrivals(world):
    world["exp"] = pickings(("m1", A, 6))
    p, _ = R.cmd(world["path"], out=world["out"])
    page = list(load_workbook(p)["客户到货"].values)
    assert page[0] == tuple(L.CUST_HEADS)
    assert [r[:9] for r in page[1:]] == [("L", None, B_, 2, None, None, 0, 2, "未到"), ("L", f"Prod {A}", A, 4, 6, None, 4, 0, None)]
    wb = load_workbook(p, rich_text=True)
    ws = wb["Erfassung"]
    assert ws.cell(1, L.C_SPLIT).value == "分货" and "$R$" in ws.print_area
    r = next(r for r in range(2, 9) if ws.cell(r, L.C_TECH0).value == "P")
    for k, (lot, mhd, q) in enumerate([("LOT1", "05.2030", 3), ("LOT2", "01.2030", 2)]):
        for c, v in zip((L.C_LOT, L.C_MHD, L.C_QTY), (lot, mhd, q)):
            ws.cell(r + k, c, v)
    wb.save(p)
    kind, files, text = L.run(p, world["out"])
    assert kind == "import" and [os.path.basename(f).split("_2")[0] for f in files] == ["Lot_Import", "Lot_Check", "客户到货"]
    row = list(load_workbook(files[2]).active.values)[2]
    assert row[4:10] == (6, 5, 4, 0, "到齐", "2030-01（1 件）、2030-05（3 件）") and row[11] == "WH/IN/1"
    assert "NOTE" not in text


def test_unfilled_and_hand_edited_split():
    rows = [dict(cust="L", pzn=A, name="x", want=4, wh=0, moves=["m1"]), dict(cust="B", pzn=A, name="x", want=2, wh=0, moves=["m1"]),
            dict(cust="R", pzn=A, name="x", want=1, wh=0, moves=["m1"])]
    b = dict(move_id="m1", soll=5, ref="W", split="l4/B 1", entries=[])
    assert [r[8] for r in L.customer_rows(rows, [b])] == ["待核对", "待核对", "没分到"]
    b["entries"] = [(1, "L1", "05.2030", 4)]
    assert [(r[6], r[7], r[8]) for r in L.customer_rows(rows, [b])] == [(4, 0, "到齐"), (0, 2, "未到"), (0, 1, "没分到")]
    assert L.parse_split("abc") is None and L.parse_split(None) == []
