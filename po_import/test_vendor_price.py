"""ISSUES [PO 导入] I：采购价回写规则 + 发票日期 + 一次性清理。"""
import datetime as dt
from decimal import Decimal

from openpyxl import load_workbook

from po_import import po_from_pdf as P
from po_import import supplierinfo_cleanup as C
from po_import import vendor_price as V

INV = dt.date(2026, 11, 20)
TODAY = dt.date(2026, 11, 28)
VEND = 7


def si(id, tmpl, price, ds=None, de=None, remark=None, cond=None, vend=VEND, wd="2026-01-01 00:00:00", x=True):
    return dict(id=id, xmlid=f"__export__.product_supplierinfo_{id}_ab" if x else None, name=[vend, "Lieferant"], product_tmpl_id=[tmpl, f"Produkt {tmpl}"], product_id=False,
                min_qty=0.0, price=price, date_start=ds, date_end=de, remark=remark, price_condition=cond, write_date=wd)


def item(tmpl, *prices):
    return dict(tmpl=tmpl, name=f"Produkt {tmpl}", pzn=f"{tmpl:08d}", prices={Decimal(p) for p in prices})


def act(chk, tmpl):
    return next(c for c in chk if c["PZN"] == f"{tmpl:08d}")


def test_no_row_creates_new():
    imp, chk = V.plan([item(1, "9.99")], [], VEND, INV, TODAY)
    assert act(chk, 1)["动作"] == "新增"
    assert imp == [dict(V.new_vals(VEND, 1, Decimal("9.99"), INV), 动作="新增", 供应商=None, 品名="Produkt 1")]


def test_single_row_within_threshold_unchanged():
    imp, chk = V.plan([item(1, "10.01")], [si(11, 1, 10.00, "2026-01-01")], VEND, INV, TODAY)
    assert imp == [] and act(chk, 1)["动作"] == "不变"


def test_single_row_changed_closes_and_adds():
    imp, chk = V.plan([item(1, "10.02")], [si(11, 1, 10.00, "2026-01-01")], VEND, INV, TODAY)
    assert act(chk, 1)["动作"] == "变价"
    close, new = imp
    assert close["id"] == "__export__.product_supplierinfo_11_ab" and close["date_end"] == dt.date(2026, 11, 19) and close["price"] == 10.00
    assert close["date_start"] == dt.date(2026, 1, 1) and close["name/.id"] == VEND
    assert new["id"] == "__import__.supplierinfo_v7_t1_20261120" and new["price"] == 10.02 and new["date_start"] == INV and new["date_end"] is None


def test_price_drop_over_20_percent_warns():
    _, chk = V.plan([item(1, "7.00")], [si(11, 1, 10.00)], VEND, INV, TODAY)
    assert act(chk, 1)["动作"] == "⚠ 变价"


def test_same_day_row_updated_in_place():
    imp, chk = V.plan([item(1, "11.00")], [si(11, 1, 10.00, INV.isoformat())], VEND, INV, TODAY)
    assert act(chk, 1)["动作"] == "原地改价"
    assert len(imp) == 1 and imp[0]["id"].endswith("_11_ab") and imp[0]["price"] == 11.0 and imp[0]["date_end"] is None


def test_multiple_open_rows_marked_and_new_added_even_if_same_price():
    rows = [si(11, 1, 10.00, "2025-06-01"), si(12, 1, 10.50, "2026-03-31"), si(13, 1, 9.00, "2024-01-01", "2024-12-31")]
    imp, chk = V.plan([item(1, "10.50")], rows, VEND, INV, TODAY)
    assert act(chk, 1)["动作"] == "删旧留新"
    marks = [r for r in imp if r["动作"] == "删除标记"]
    assert sorted(r["id"] for r in marks) == ["__export__.product_supplierinfo_11_ab", "__export__.product_supplierinfo_12_ab"]                      # 已封口的 13 不动
    assert all(r["remark"] == "DEL-20261128" and r["price"] in (10.0, 10.5) for r in marks)
    assert [r["price"] for r in imp if r["动作"] == "新增"] == [10.5]


def test_discount_note_skipped():
    imp, chk = V.plan([item(1, "12.00")], [si(11, 1, 10.00, cond="20% off from AEP")], VEND, INV, TODAY)
    assert imp == [] and act(chk, 1)["动作"] == "跳过" and "20% off" in act(chk, 1)["说明"]
    imp, _ = V.plan([item(1, "12.00")], [si(11, 1, 10.00, remark="Netto Stück Bei Pal")], VEND, INV, TODAY)
    assert len(imp) == 2                                                    # 非折扣备注照常回写


def test_two_prices_same_product_stops():
    imp, chk = V.plan([item(1, "10.00", "11.00")], [si(11, 1, 9.00)], VEND, INV, TODAY)
    assert imp == [] and act(chk, 1)["动作"] == "停"


def test_later_row_or_zero_price_skipped():
    imp, chk = V.plan([item(1, "12.00"), item(2, "0")],
                      [si(11, 1, 10.00, "2026-01-01", "2026-11-24"), si(12, 1, 10.50, "2026-11-25")], VEND, INV, TODAY)
    assert imp == [] and act(chk, 1)["动作"] == act(chk, 2)["动作"] == "跳过"


def test_step_writes_import_sheet(tmp_path):
    lines = [dict(dbid=101, erp_name="Produkt 1", pzn="00000001", aep=Decimal("10.50")),
             dict(dbid=102, erp_name="Produkt 2", pzn="00000002", aep=Decimal("3.00"))]
    fetch = lambda xmlid, pids: ((5, VEND), VEND, "Lieferant GmbH", {101: 1, 102: 2}, [si(11, 1, 10.00, "2026-01-01")], set())
    out = V.step(lines, "__export__.purchase_order_1", INV, str(tmp_path / "P1_采购价更新_x.xlsx"), fetch, TODAY)
    wb = load_workbook(out)
    assert wb.sheetnames == ["导入", "核对"]
    rows = list(wb["导入"].values)
    assert rows[0][:8] == ("id", "name/.id", "product_tmpl_id/.id", "min_qty", "price", "date_start", "date_end", "remark")
    assert [(r[0], r[4], r[8]) for r in rows[1:]] == [("__export__.product_supplierinfo_11_ab", 10.0, "封口"),
                                                      ("__import__.supplierinfo_v7_t1_20261120", 10.5, "新增"),
                                                      ("__import__.supplierinfo_v7_t2_20261120", 3.0, "新增")]
    assert rows[1][6].date() == dt.date(2026, 11, 19) and rows[1][9] == "Lieferant GmbH"


def test_step_nothing_to_import(tmp_path):
    lines = [dict(dbid=101, erp_name="Produkt 1", pzn="00000001", aep=Decimal("10.00"))]
    fetch = lambda *_: ((VEND,), VEND, "L", {101: 1}, [si(11, 1, 10.00)], set())
    assert V.step(lines, "x.y", INV, str(tmp_path / "a.xlsx"), fetch, TODAY) is None


def test_invoice_date_per_layout(tmp_path, monkeypatch):
    from po_import import test_po_from_pdf as T
    monkeypatch.setattr(P, "read_pdf", lambda _: [T.PAGE])
    assert P.invoice_date("a.pdf") == dt.date(2026, 10, 20)
    monkeypatch.setattr(P, "read_pdf", lambda _: [T.B_PAGE, T.B_CHARGEN])
    assert P.invoice_date("b.pdf") == dt.date(2026, 10, 21)
    h = tmp_path / "c.html"
    h.write_text(T.C_PAGE, encoding="utf-8")
    assert P.invoice_date(str(h)) == dt.date(2026, 10, 26)
    monkeypatch.setattr(P, "read_pdf", lambda _: [T.PAGE + "\n21.10.2026"])
    assert P.invoice_date("a.pdf") is None                                   # 两个日期 → 认不出


def test_run_calls_price_step_with_date(tmp_path, monkeypatch):
    from po_import import test_po_from_pdf as T
    got = []
    monkeypatch.setattr(P, "read_pdf", lambda _: [T.PAGE])
    T._run(tmp_path, monkeypatch, T._template(tmp_path), price_fn=lambda *a: got.append(a))
    lines, xmlid, day, path = got[0]
    assert day == dt.date(2026, 10, 20) and path.endswith("_采购价更新_L 1.xlsx") and len(lines) == 3
    got.clear()
    T._run(tmp_path, monkeypatch, T._template(tmp_path), price_fn=lambda *a: got.append(a),
           date_fn=lambda _: None)
    assert got == []                                                          # 认不出日期就不做


def test_cleanup_keeps_latest_and_skips_discount():
    rows = [si(1, 1, 10.0, "2025-06-01"), si(2, 1, 10.5, "2026-03-31"), si(3, 1, 9.0, "2023-01-01", "2023-12-31"),
            si(4, 2, 5.0, "2026-01-01"), si(5, 2, 5.5, "2026-02-01", cond="10% discount"),
            si(6, 3, 1.0, "2026-01-01"), si(7, 3, 1.1, "2026-01-01", wd="2026-05-01 00:00:00"),
            si(8, 4, 2.0), si(9, 4, 2.1, vend=99)]
    imp, chk, skip, miss = C.plan(rows, {VEND}, {(VEND, 1): ("2026-11-01", 11.0, "P1")}, TODAY)
    assert sorted(r["id"] for r in imp) == ["__export__.product_supplierinfo_1_ab", "__export__.product_supplierinfo_6_ab"]                          # 1 留 2；3 留 7（同日取后改）；4 无多条
    assert all(r["remark"] == "DEL-20261128" for r in imp)
    assert [c["产品"] for c in chk] == ["Produkt 1", "Produkt 3"] and chk[0]["标记"].startswith("⚠")
    assert [s["产品"] for s in skip] == ["Produkt 2"]


def test_missing_xmlid_stops_product_but_not_new_rows():
    imp, chk = V.plan([item(1, "12.00"), item(2, "5.00"), item(3, "1.00")],
                      [si(11, 1, 10.00, "2026-01-01", x=False), si(21, 2, 5.00, x=False)], VEND, INV, TODAY)
    assert act(chk, 1)["动作"] == "停" and "11" in act(chk, 1)["说明"]          # 要封口的旧行没外部 ID
    assert act(chk, 2)["动作"] == "不变"                                        # 不动的行不需要外部 ID
    assert [r["id"] for r in imp] == ["__import__.supplierinfo_v7_t3_20261120"]


def test_cleanup_missing_xmlid_listed_not_imported():
    rows = [si(1, 1, 10.0, "2025-06-01", x=False), si(2, 1, 10.5, "2026-03-31")]
    imp, chk, skip, miss = C.plan(rows, {VEND}, {}, TODAY)
    assert imp == [] and chk == [] and miss[0]["缺外部ID的数据库ID"] == "1"


def test_cleanup_skips_noise_vendor():
    noise = [dict(si(1, 1, 0.0), name=[VEND, "VO Test Order"]), dict(si(2, 1, 0.0, "2026-01-01"), name=[VEND, "VO Test Order"])]
    assert C.plan(noise, {VEND}, {}, TODAY) == ([], [], [], [])


def test_archived_template_stops_only_when_touched():
    a = lambda t, *p: dict(item(t, *p), archived=True)
    imp, chk = V.plan([a(1, "12.00"), a(2, "10.00"), a(3, "5.00")], [si(11, 1, 10.0), si(21, 2, 10.0)], VEND, INV, TODAY)
    assert imp == [] and act(chk, 1)["动作"] == "停" and act(chk, 3)["动作"] == "停" and act(chk, 2)["动作"] == "不变"


def test_cleanup_import_has_only_id_and_remark(tmp_path):
    rows = [si(1, 1, 10.0, "2025-06-01"), si(2, 1, 10.5, "2026-03-31")]
    imp, chk, skip, miss = C.plan(rows, {VEND}, {}, TODAY)
    out = tmp_path / "c.xlsx"
    V.write_xlsx(out, imp, chk, cols=C.CLEAN_COLS)
    got = list(load_workbook(out)["导入"].values)
    assert got[0][:2] == ("id", "remark") and all(h.endswith("(勿导入)") for h in got[0][2:])
    assert got[1][:2] == ("__export__.product_supplierinfo_1_ab", "DEL-20261128") and got[1][5] == 10.0


def test_cleanup_skips_archived_template():
    rows = [si(1, 1, 10.0, "2025-06-01"), si(2, 1, 10.5, "2026-03-31"), si(3, 2, 1.0), si(4, 2, 1.1, "2026-01-01")]
    imp, chk, skip, miss = C.plan(rows, {VEND}, {}, TODAY, archived={1})
    assert [c["产品"] for c in chk] == ["Produkt 2"] and [r["id"] for r in imp] == ["__export__.product_supplierinfo_3_ab"]
