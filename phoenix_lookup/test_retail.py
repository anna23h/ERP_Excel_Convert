"""dm / Rossmann 复查（ISSUES: [Phoenix 查价] C）。不连 Odoo、不连网站。"""
import json

from openpyxl import load_workbook

from phoenix_lookup import phoenix_lookup as pl
from phoenix_lookup import retail as rt

NOT_FOUND = {"pzn": "11111111", "shop": "nicht gefunden"}
NO_STOCK = {"pzn": "22222222", "shop": "ok", "status": "nicht verfügbar", "typ": "NichtLieferbar", "chat_name": "X"}


def src_with(rows, rest=()):
    return {"tool": "phoenix_lookup_src", "name": "t", "header": ["货号", "备注"], "key_col": 0,
            "rows": [{"pzn": p, "cols": [sku, None]} for p, sku in rows],
            "rest": [{"pzn": None, "cols": [sku, None]} for sku in rest]}


def test_targets_only_not_found_and_no_pzn():
    src = src_with([("11111111", "Mivolis_11111111"), ("22222222", "Abtei_22222222"), ("33333333", "X_33333333")],
                   rest=["Altapharma_614403_GW"])
    phx = {"11111111": NOT_FOUND, "22222222": NO_STOCK}          # 33333333 没查过 → 不复查
    assert rt.targets(src, phx) == [("Mivolis_11111111", "Phoenix 查不到"), ("Altapharma_614403_GW", "原表没有 PZN")]


def test_chat_knows_it_is_not_a_target():
    assert not rt.needs_recheck({"shop": "nicht gefunden", "chat_name": "Foo", "typ": "Normal"})
    assert rt.needs_recheck(NOT_FOUND)


def test_collect_keeps_rows_without_pzn(tmp_path):
    p = tmp_path / "t.csv"
    p.write_text("货号,备注\nAbtei_03550712,a\nAltapharma_614403_GW,b\n", encoding="utf-8")
    src, no_pzn, _ = pl.collect([str(p)])
    assert no_pzn == 1 and src["key_col"] == 0
    assert src["rest"] == [{"pzn": None, "cols": ["Altapharma_614403_GW", "b"]}]


class FakeOdoo:
    def execute(self, model, method, args, kwargs=None):
        if model == "product.product":
            assert ("default_code", "in", ["A_1", "B_2", "B_2x2", "C_3"]) == args[0][0]
            return [{"default_code": "A_1", "barcode": "4000000000017", "name": "Foo Bar 30 ml", "taxes_id": [7]},
                    {"default_code": "B_2", "barcode": False, "name": "Baz", "taxes_id": [8]}]
        return [{"id": 7, "amount": 19.0, "amount_type": "percent"}, {"id": 8, "amount": 7.0, "amount_type": "percent"}]


def test_odoo_items_kit_suffix_and_missing():
    items, missing = rt.odoo_items(FakeOdoo(), ["A_1", "B_2x2", "C_3"])
    assert items == [{"sku": "A_1", "ean": "4000000000017", "name": "Foo Bar 30 ml", "rate": 0.19},
                     {"sku": "B_2x2", "ean": None, "name": "Baz", "rate": 0.07}]
    assert missing == ["C_3"]


def dm_row(**kw):
    r = {"sku": "Mivolis_695872", "ean": "4058172695872", "name": "Mivolis Kuehlgel 30 Ml", "rate": 0.19, "site": "dm"}
    r.update(kw)
    return r


def test_ean_hit_net_price_and_stock():
    c = {"ean": "4058172695872", "brand": "Mivolis", "title": "Mivolis Kühlgel, 30 ml", "price": "1,95 €",
         "url": "https://www.dm.de/p/d/1/x", "online": True}
    v, notes = rt.retail_values("dm", dm_row(by_ean={"cands": [c]}, ean_hit=True))
    assert v == {"品名": "Mivolis Kühlgel, 30 ml", "税前价": 1.64, "库存": "有货（线上）", "链接": "https://www.dm.de/p/d/1/x"}
    assert notes == []


def test_outdated_ean_falls_back_to_name_and_flags():
    cands = [{"ean": None, "brand": "Mivolis", "title": "Venengel, 100 ml", "price": "1,85 €", "online": False},
             {"ean": None, "brand": "Mivolis", "title": "Kühlgel, 30 ml", "price": "1,95 €", "online": False}]
    v, notes = rt.retail_values("dm", dm_row(by_ean={"cands": []}, by_name={"cands": cands}))
    assert v["品名"] == "Mivolis Kühlgel, 30 ml"
    assert v["库存"] == "有货（门店，线上缺货）"
    assert any("按品名配上" in n for n in notes)


def test_rossmann_fuzzy_ean_result_is_not_a_hit():
    """Rossmann 按 EAN 搜不到时会给不相干的结果：EAN 不同就不能算。"""
    junk = {"ean": "3600531702816", "title": "Maybelline Nagellack", "price": "6,99 €", "online": True}
    v, notes = rt.retail_values("rossmann", dm_row(site="rossmann", by_ean={"cands": [junk]},
                                                   by_name={"cands": [{"title": "VoltaCool Kühl Gel"}]}))
    assert v == {"库存": "没找到"}
    assert "最接近" in notes[0]


def test_rossmann_store_only_has_no_price():
    c = {"ean": "4068134262141", "title": "altapharma Bonbons", "price": None, "store_only": True,
         "url": "https://www.rossmann.de/de/x/p/4068134262141?rm_tt=abc"}
    v, notes = rt.retail_values("rossmann", dm_row(ean="4068134262141", by_ean={"cands": [c]}))
    assert v["库存"] == "有货（仅门店）" and v["税前价"] is None
    assert v["链接"] == "https://www.rossmann.de/de/x/p/4068134262141"
    assert any("不显示价格" in n for n in notes)


def test_score_tolerates_plural_and_umlaut():
    assert rt.score("Altapharma Brausetabletten Vitamin C 20 Brausetabletten",
                    {"title": "altapharma Brausetablette Vitamin C"}) >= rt.MIN_SCORE
    assert rt.score("hübner® Kräuter Honig Tonikum  250 ml", {"title": "manuka health Manuka Honig MGO 250+"}) < rt.MIN_SCORE


def test_xlsx_adds_retail_columns_and_rows_without_pzn(tmp_path):
    src = src_with([("11111111", "Mivolis_695872")], rest=["Altapharma_614403_GW"])
    sp = tmp_path / "src.json"
    sp.write_text(json.dumps(src), encoding="utf-8")
    (tmp_path / "phx.json").write_text(json.dumps({"tool": "phoenix_lookup", "complete": True, "rows": [NOT_FOUND]}))
    c = {"ean": "4058172695872", "brand": "Mivolis", "title": "Kühlgel, 30 ml", "price": "1,95 €", "online": True}
    (tmp_path / "dm.json").write_text(json.dumps({"tool": "retail_lookup", "site": "dm", "complete": True,
                                                  "rows": [dm_row(by_ean={"cands": [c]}, ean_hit=True)]}))
    pl.main(["xlsx", str(sp), str(tmp_path / "phx.json"), str(tmp_path / "dm.json"), "-o", str(tmp_path)])
    out = next(tmp_path.glob("Phoenix查询_*.xlsx"))
    ws = load_workbook(out).active
    head = [c.value for c in ws[1]]
    assert head[13:21] == rt.retail_head() and head[21] == "查询提示"
    r2 = [c.value for c in ws[2]]
    assert r2[head.index("dm 税前价")] == 1.64 and r2[head.index("dm 库存")] == "有货（线上）"
    r3 = [c.value for c in ws[3]]
    assert r3[0] is None and r3[head.index("货号")] == "Altapharma_614403_GW"
    assert "没有 PZN" in r3[head.index("查询提示")]


def test_xlsx_without_retail_unchanged(tmp_path):
    src = src_with([("11111111", "Mivolis_695872")], rest=["Altapharma_614403_GW"])
    sp = tmp_path / "src.json"
    sp.write_text(json.dumps(src), encoding="utf-8")
    (tmp_path / "phx.json").write_text(json.dumps({"tool": "phoenix_lookup", "complete": True, "rows": [NOT_FOUND]}))
    pl.main(["xlsx", str(sp), str(tmp_path / "phx.json"), "-o", str(tmp_path)])
    ws = load_workbook(next(tmp_path.glob("Phoenix查询_*.xlsx"))).active
    assert [c.value for c in ws[1]][:14] == pl.HEAD and ws.max_row == 2


def test_clean_name():
    assert rt.clean_name("Doppelherz aktiv Magnesium + D3 40ST (PZN01922316)") == "Doppelherz aktiv Magnesium + D3 40ST"
    assert rt.clean_name("hübner® Kräuter Honig Tonikum  250 ml") == "hübner Kräuter Honig Tonikum 250 ml"


def test_multi_ean_and_done_col():
    c = {"ean": "3337872413018", "title": "Cicaplast Baume B5", "price": "11,90 €", "online": True}
    v, _ = rt.retail_values("rossmann", dm_row(ean="3337875816847/3337872413018", by_ean={"cands": [c]}))
    assert v["库存"] == "有货（线上）"
    src = src_with([("11111111", "A_11111111")], rest=["B_1", "C_2", "D_3"])
    src["header"] = ["货号", "Phoenix 库存"]
    for s, val in zip(src["rows"] + src["rest"], ["Phoenix 查不到此 PZN", None, "无货", "有货，效期 2027-01-01"]):
        s["cols"][1] = val
    assert rt.targets_by_col(src, 1) == [("A_11111111", "Phoenix 查不到"), ("B_1", "Phoenix 无结果")]
    assert rt.brief({"dm": {"库存": "有货（线上）", "税前价": 2.65}, "rossmann": {"库存": "没找到"}}) == "dm 有货 2.65 €"
    assert rt.brief({"dm": {"库存": "没找到"}}) == "dm / Rossmann 都没有"


def test_brief_table_keeps_original_and_adds_two_columns(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["货号", "备注"])
    ws.append(["Abtei_11111111", "a"])
    ws.append(["Mivolis_695872", "b"])
    table = tmp_path / "t.xlsx"
    wb.save(table)
    src, _, _ = pl.collect([str(table)])
    sp = tmp_path / "src.json"
    sp.write_text(json.dumps(src), encoding="utf-8")
    phx = {"pzn": "11111111", "shop": "ok", "status": "verfügbar", "typ": "Normal", "verfall": "2027-07-01"}
    (tmp_path / "phx.json").write_text(json.dumps({"tool": "phoenix_lookup", "complete": True, "rows": [phx]}))
    c = {"ean": "4058172695872", "brand": "Mivolis", "title": "Kühlgel, 30 ml", "price": "1,95 €", "online": True}
    (tmp_path / "dm.json").write_text(json.dumps({"tool": "retail_lookup", "site": "dm", "complete": True,
                                                  "rows": [dm_row(by_ean={"cands": [c]})]}))
    pl.main(["brief", str(table), str(sp), str(tmp_path / "phx.json"), str(tmp_path / "dm.json"), "-o", str(tmp_path)])
    out = next(tmp_path.glob("t_Phoenix库存效期_dm_Rossmann复查_*.xlsx"))
    rows = [[c.value for c in r] for r in load_workbook(out).active.iter_rows()]
    assert rows[0][:2] == ["货号", "备注"] and rows[0][2].startswith("Phoenix 库存 / 效期（")
    assert rows[1][2:] == ["有货，效期 2027-07-01", None]
    assert rows[2][2:] == [None, "dm 有货 1.64 €"]
