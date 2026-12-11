"""phoenix_lookup 测试：代码造的原表 / 页面结果 JSON → pzns / xlsx 两个子命令。

不连门户、不连 Odoo。数据全是虚构的 PZN 与价格；真实查询结果（含进价）不进仓库。
"""
import json
import os
import sys
import datetime as dt

from openpyxl import Workbook, load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from phoenix_lookup import phoenix_lookup as P  # noqa: E402


def _xlsx(path, rows):
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return str(path)


def _res(pzn, **kw):
    base = {"pzn": pzn, "shop": "ok", "promo": False, "shop_name": "Produkt " + pzn, "hersteller": "Firma",
            "aep": "10,00 €", "preis": "9,00 €", "status": "verfügbar", "tiers": [], "verkaufsstatus": "OTC",
            "chat_name": "PRODUKT", "preis_netto": "9.00", "mwst": "19", "verfall": "2028-05-31",
            "typ": "Normal", "grund": "KeineAngabe", "wareneingang": "2026-12-01"}
    base.update(kw)
    return base


# ---------------------------------------------------------------- pzns

def test_collect_from_sku_column_keeps_all_rows(tmp_path):
    src = _xlsx(tmp_path / "a.xlsx", [
        ["商品SKU", "在手"],
        ["Brand_00000011", 3],
        ["Brand_00000011x2", 1],          # 套装：同 PZN，原表行保留
        ["T&D_ 00000022", 0],             # SKU 里有空格（旧正则 _(\d{8}) 漏过）
        ["Kein-PZN-123", 5],
        [None, None],
    ])
    s, no_pzn, dup = P.collect([src])
    assert [r["pzn"] for r in s["rows"]] == ["00000011", "00000011", "00000022"]
    assert P.query_list(s) == ["00000011", "00000022"]
    assert (no_pzn, dup) == (1, 1)
    assert s["header"] == ["商品SKU", "在手"] and s["rows"][1]["cols"] == ["Brand_00000011x2", 1]


def test_pzn_header_column_pads_numbers(tmp_path):
    src = _xlsx(tmp_path / "b.xlsx", [["Name", "PZN"], ["x", 1234567], ["y", "00000033"]])
    s, _, _ = P.collect([src])
    assert P.query_list(s) == ["01234567", "00000033"]


def test_collect_literal_pzns():
    s, _, dup = P.collect(["00000044", "00000044", "00000055"])
    assert P.query_list(s) == ["00000044", "00000055"] and dup == 1


def test_longer_numbers_are_not_pzn(tmp_path):
    src = _xlsx(tmp_path / "c.xlsx", [["SKU"], ["EAN_4012345678901"], ["X_00000066"]])
    s, no_pzn, _ = P.collect([src])
    assert P.query_list(s) == ["00000066"] and no_pzn == 1


# ---------------------------------------------------------------- row_values

def _vals(r):
    v, notes = P.row_values(r)
    return dict(zip(P.HEAD[1:-1], v)), notes


def test_normal_row():
    v, notes = _vals(_res("00000011"))
    assert v["AEP"] == 10.0 and v["进价(1 件)"] == 9.0 and v["折扣"] == 0.1
    assert v["库存状态"] == "有货" and v["效期"] == dt.date(2028, 5, 31) and v["税率"] == 0.19
    assert v["阶梯价"] is None and v["缺货原因"] is None and notes == []


def test_tiers_and_price_conflict():
    tiers = [{"ab": 1, "preis": "9,10", "vorteil": "9 %"}, {"ab": 10, "preis": "8,50", "vorteil": "15 %"}]
    v, notes = _vals(_res("00000011", tiers=tiers))
    assert v["阶梯价"] == "1 件起 9,10 €；10 件起 8,50 €"
    assert v["进价(1 件)"] == 9.0                       # 助手的 1 件净价优先
    assert any("1 件进价不一致" in n for n in notes)


def test_promo_without_chat_price_leaves_unit_price_empty():
    tiers = [{"ab": 4, "preis": "4,19", "vorteil": ""}]
    v, notes = _vals(_res("00000011", promo=True, tiers=tiers, preis="4,19 €", preis_netto=None))
    assert v["进价(1 件)"] is None and v["阶梯价"] == "4 件起 4,19 €"
    assert "促销品：商品页最低价需达到起订量" in notes


def test_out_of_stock_falls_back():
    v, notes = _vals(_res("00000011", status="nicht verfügbar", preis_netto=None, verfall=None,
                          typ="NichtLieferbar", grund="FehltZurzeit", wareneingang="2027-01-15"))
    assert v["库存状态"] == "无货" and v["缺货原因"] == "目前缺货"
    assert v["进价(1 件)"] == 9.0                       # 无阶梯价时退回搜索结果价
    assert v["入库日期(含预计)"] == dt.date(2027, 1, 15) and notes == []


def test_not_found_cases():
    _, n1 = _vals({"pzn": "1", "shop": "nicht gefunden"})
    assert n1 == ["商品搜索和助手都不认识这个 PZN（可能有误或已停售）"]
    v, n2 = _vals({"pzn": "1", "shop": "nicht gefunden", "chat_name": "X", "typ": "Normal",
                   "preis_netto": "3.00", "verfall": "2029-01-31"})
    assert v["库存状态"] == "有货" and v["进价(1 件)"] == 3.0 and v["品名"] == "X"
    assert n2 == ["商品搜索查不到，但助手显示可供货（无 AEP / 阶梯价）"]


def test_errors_and_missing_expiry():
    _, notes = _vals(_res("1", verfall=None, bot="Bitte erneut"))
    assert notes == ["有货但助手没给效期: Bitte erneut"]
    _, notes = _vals(_res("1", chat_err="Error: timeout", verfall=None))
    assert notes == ["聊天助手出错: Error: timeout"]


def test_html_entities_in_name():
    v, _ = _vals(_res("1", shop_name="A &amp; B"))
    assert v["品名"] == "A & B"


# ---------------------------------------------------------------- end to end

def test_cli_end_to_end(tmp_path, capsys):
    src = _xlsx(tmp_path / "Liste.xlsx", [["商品SKU", "备注"], ["A_00000011", "x"], ["A_00000011x2", None],
                                          ["B_00000022", None], ["C_00000033", None]])
    out = tmp_path / "out"
    assert P.main(["pzns", src, "-o", str(out)]) == 0
    printed = capsys.readouterr().out
    assert json.loads(printed.strip().splitlines()[-1]) == ["00000011", "00000022", "00000033"]
    sj = out / "phoenix_src_Liste.json"

    r1 = tmp_path / "r1.json"     # 第一批中途下载
    r1.write_text(json.dumps({"tool": "phoenix_lookup", "complete": False, "rows": [_res("00000011")]}),
                  encoding="utf-8")
    r2 = tmp_path / "r2.json"     # 第二批：旧格式纯列表
    r2.write_text(json.dumps([_res("00000022", status="nicht verfügbar", typ="NichtLieferbar",
                                   preis_netto=None, verfall=None)]), encoding="utf-8")
    assert P.main(["xlsx", str(sj), str(r1), str(r2), "-o", str(out)]) == 0
    printed = capsys.readouterr().out
    assert "共 4 行（3 个 PZN）：有货 2，无货 1" in printed and "未查询 1" in printed and "r1.json" in printed

    path = next(out.glob("Phoenix查询_Liste_*.xlsx"))
    ws = load_workbook(path).active
    rows = list(ws.iter_rows(values_only=True))
    assert list(rows[0][:2]) == ["PZN", "品名"] and rows[0][len(P.HEAD):] == ("商品SKU", "备注")
    assert [r[0] for r in rows[1:]] == ["00000011", "00000011", "00000022", "00000033"]
    assert rows[2][len(P.HEAD)] == "A_00000011x2"
    assert rows[4][len(P.HEAD) - 1] == "未查询（结果文件里没有这个 PZN）"
    assert ws.cell(5, 1).fill.fgColor.rgb.endswith("FFF2CC") and ws.cell(2, 1).fill.fgColor.rgb == "00000000"


def test_rejects_foreign_json(tmp_path):
    bad = tmp_path / "x.json"
    bad.write_text(json.dumps({"foo": 1}), encoding="utf-8")
    try:
        P.load_results([str(bad)])
    except SystemExit as e:
        assert "不是 phoenix_lookup" in str(e)
    else:
        raise AssertionError("should reject")


# ---------------------------------------------------------------- GEHE + 比价表

def _g(pzn, **kw):
    base = {"pzn": pzn, "found": True, "ersatz_pzn": None, "name": "Produkt " + pzn, "hersteller": "Firma",
            "einheit": "50 ML", "aep": "10,00", "avp": "15,00", "tiers": [{"ab": 1, "preis": "8,80"}],
            "verfall": "08.2028", "status": "lieferbar", "menge": 112, "verbund": False, "liefertermin": "14.12.2026"}
    base.update(kw)
    return base


def test_gehe_values_cases():
    v, n = P.gehe_values(_g("1"))
    assert v["进价"] == 8.8 and v["效期"] == "2028-08" and v["可订数量"] == 112 and v["库存"] == "有货"
    assert v["送达"] == dt.date(2026, 12, 14) and v["阶梯价"] is None and n == []
    v, _ = P.gehe_values(_g("1", tiers=[], menge=">=999", verbund=True))
    assert v["进价"] == 10.0 and v["可订数量"] == "≥999" and v["库存"] == "有货（调货仓）"   # 无 Sonderpreis 按 AEP
    v, _ = P.gehe_values(_g("1", tiers=[{"ab": 1, "preis": "9,00"}, {"ab": 6, "preis": "8,50"}], verfall=None,
                            status="ausser Handel", menge=0))
    assert v["阶梯价"] == "1 件起 9,00 €；6 件起 8,50 €" and v["效期"] is None and v["库存"] == "已退市"
    v, n = P.gehe_values(_g("1", ersatz_pzn="18259098"))
    assert v["替代"] == "18259098" and n == ["GEHE: 已被 PZN 18259098 取代，GEHE 列是替代品的"]
    assert P.gehe_values({"pzn": "1", "found": False}) == ({"库存": "查不到"}, ["GEHE 查不到这个 PZN"])
    assert P.gehe_values({"pzn": "1", "err": "Error: not logged in"})[1] == ["GEHE 出错: Error: not logged in"]
    assert P.gehe_values(None)[1] == ["GEHE 未查询"]


def test_compare_row_cheaper_and_aep_mismatch():
    row, notes = P.compare_row("00000011", _res("00000011"), _g("00000011"), True)
    assert row["Phoenix 进价(1 件)"] == 9.0 and row["GEHE 进价(1 件)"] == 8.8
    assert row["1 件价较低"] == "GEHE" and row["价差(€)"] == 0.2 and row["Phoenix 效期"] == "2028-05"
    assert notes == []
    row, notes = P.compare_row("00000011", _res("00000011"), _g("00000011", aep="11,00",
                               tiers=[{"ab": 1, "preis": "9,00"}]), True)
    assert row["1 件价较低"] == "相同" and notes == ["两家 AEP 不同: Phoenix 10.00 / GEHE 11.00"]
    row, notes = P.compare_row("2", {"pzn": "2", "shop": "nicht gefunden"}, _g("2", ersatz_pzn="3"), True)
    assert row["品名"] == "Produkt 2" and row["AEP"] == 10.0 and len(notes) == 2   # Phoenix 不认识时取 GEHE 的品名 / AEP


def test_cli_compare(tmp_path, capsys):
    src = _xlsx(tmp_path / "L.xlsx", [["SKU"], ["A_00000011"], ["B_00000022"]])
    out = tmp_path / "o"
    P.main(["pzns", src, "-o", str(out)])
    ph = tmp_path / "ph.json"
    ph.write_text(json.dumps({"tool": "phoenix_lookup", "rows": [_res("00000011"), _res("00000022")]}), encoding="utf-8")
    ge = tmp_path / "ge.json"
    ge.write_text(json.dumps({"tool": "gehe_lookup", "rows": [_g("00000011"), _g("00000022", status="nachlieferbar",
                                                                                  menge=0, tiers=[{"ab": 1, "preis": "9,50"}])]}),
                  encoding="utf-8")
    assert P.main(["xlsx", str(out / "phoenix_src_L.json"), str(ph), str(ge), "-o", str(out)]) == 0
    printed = capsys.readouterr().out
    assert "Phoenix 有货 2，GEHE 有货 1" in printed and "Phoenix 较低 1、GEHE 较低 1" in printed
    ws = load_workbook(next(out.glob("比价_L_*.xlsx"))).active
    rows = list(ws.iter_rows(values_only=True))
    assert list(rows[0]) == P.compare_columns(True) + ["SKU"]
    assert rows[2][rows[0].index("GEHE 库存")] == "暂缺可补发"
    # 只给 GEHE：不出 Phoenix 列
    assert P.main(["xlsx", str(out / "phoenix_src_L.json"), str(ge), "-o", str(out)]) == 0
    ws = load_workbook(next(out.glob("GEHE查询_L_*.xlsx"))).active
    assert "Phoenix 进价(1 件)" not in [c.value for c in ws[1]] and "1 件价较低" not in [c.value for c in ws[1]]
