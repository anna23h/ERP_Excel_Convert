"""return_intake 测试：代码造的异常拦截订单导出 / 套件对照表 / 入库单导出，走「sheet → 填表 → po → lot」全程。

全程离线（ISSUES: [退货入库] B），不连 Odoo。*.xlsx 一律 gitignore，真实导出（含订单号）不进仓库。
"""
import os
import sys
from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from return_intake import return_intake as R  # noqa: E402

HEAD = ["履约单号", "店铺订单号", "平台店铺", "物流LP单号", "大包号", "异常拦截状态", "退货申请批次号", "店铺订单时间",
        "异常拦截时间", "SKU ID", "外部ID", "标题", "尺码", "商品数量", "商品单价", "订单金额", "记录创建时间"]


def _row(scp, lp, bag, status, batch, sku, title, qty, unit, amount, created):
    return [scp, "o" + scp, "店", lp, bag, status, batch, "2026/11/1 上午9:00", "2026/11/3 下午6:50",
            sku, "D62-" + sku, title, "", qty, f"EUR {unit:.2f}", f"EUR {amount:.2f}", created]


def _export(path, rows, head=HEAD):
    wb = Workbook()
    ws = wb.active
    ws.append(head)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return str(path)


def _std_exports(tmp_path):
    a = _export(tmp_path / "a.xlsx", [
        _row("SCP002", "LP0002", "BAG1", "已出库", "AN1", "Hueb_04460710x3", "Huebner Silicea 3盒", 2, 30, 60,
             "2026-11-03 18:54:07"),                                       # 套件 ×2 → 基础品 6 件
        _row("SCP001", "LP0003", "BAG1", "已出库", "AN1", "Euc_18222103", "Eucerin Augenpflege", 1, 17.39, 17.39,
             "2026-11-03 18:54:07"),
        _row("SCP004", "LP0009", "BAG2", "已打包", "AN9", "Euc_18222103", "Eucerin Augenpflege", 2, 17, 34,
             "2026-11-09 10:00:00"),
    ])
    b = _export(tmp_path / "b.xlsx", [   # 同一大包另一份导出 → 并进 BAG1；一单两行：基础品 1 + 套件 1（×2）
        _row("SCP003", "LP0001", "BAG1", "已出库", "AN2", "Doph_15994609", "Doppelherz", 1, 10, 10,
             "2026-11-03 22:29:00"),
        _row("SCP003", "LP0001", "BAG1", "已出库", "AN2", "Doph_15994609x2", "[2 Packs] Doppelherz", 1, 19.99, 19.99,
             "2026-11-03 22:29:00"),
    ])
    return [a, b]


@pytest.fixture
def kits(tmp_path):
    p = tmp_path / "套件对照表.csv"
    p.write_text("套件SKU,基础品SKU,系数,导出日期\n"
                 "Hueb_04460710x3,Hueb_04460710,3,2026-12-01\n"
                 "Doph_15994609x2,Doph_15994609,2,2026-12-01\n"
                 "Extra_12345678_GW,Extra_12345678,1,2026-12-01\n", encoding="utf-8-sig")
    return str(p)


# ---------------------------------------------------------------- 小件
@pytest.mark.parametrize("sku,want", [
    ("LaRochePosay_02205479", "02205479"),
    ("Rotbackchen_01346054x2", "01346054"),
    ("Femibion_15199987_VO", "15199987"),
    ("Bioturm_693051", ""),                       # 6 位是 EAN 尾号，不是 PZN
    ("Abc_1234567", "01234567"),                  # 7 位补 0
    ("A_11111111_22222222", ""),                  # 两段不同 → 认不出
])
def test_pzn_of(sku, want):
    assert R.pzn_of(sku) == want


@pytest.mark.parametrize("v,want", [
    ("2026-11-18 00:10:01", datetime(2026, 11, 18, 0, 10, 1)),
    ("2026/11/18 上午12:07", datetime(2026, 11, 18, 0, 7)),
    ("2026/11/6 下午12:01", datetime(2026, 11, 6, 12, 1)),
    ("2026/11/3 下午10:23", datetime(2026, 11, 3, 22, 23)),
    (datetime(2026, 1, 2), datetime(2026, 1, 2)),
])
def test_to_dt(v, want):
    assert R._to_dt(v) == want


@pytest.mark.parametrize("v,want", [("EUR 17.39", 17.39), ("EUR 1,234.50", 1234.5), (7.09, 7.09), ("€3", 3.0)])
def test_money(v, want):
    assert R._money(v, "x") == want


def test_money_not_eur():
    with pytest.raises(R.InputError):
        R._money("CNY 10.00", "订单金额")


def test_read_exports_merges_by_bag_and_sorts(tmp_path):
    bs = R.read_exports(_std_exports(tmp_path))
    assert [b["bag"] for b in bs] == ["BAG1", "BAG2"]
    assert [o["scp"] for o in bs[0]["orders"]] == ["SCP002", "SCP001", "SCP003"]
    assert bs[0]["batch_nos"] == ["AN1", "AN2"]
    assert len(bs[0]["orders"][2]["lines"]) == 2                     # 一单两行并成一个订单
    assert R.vendor_ref(139, bs[0]) == "汇总139   3单ECMS退货包裹2026年11月03日"
    assert R.credit_ref(139, bs[0]) == "汇总139 ECMS退货包裹 03.11.2026 3单"


def test_read_exports_falls_back_to_intercept_time(tmp_path):
    head = [h for h in HEAD if h != "记录创建时间"]
    p = _export(tmp_path / "a.xlsx", [_row("SCP1", "LP1", "B", "已出库", "AN1", "A_12345678", "t", 1, 1, 1, "x")[:-1]],
                head)
    assert R.read_exports([p])[0]["time"] == datetime(2026, 11, 3, 18, 50)


def test_read_exports_duplicate_line_stops(tmp_path):
    a = _std_exports(tmp_path)[0]
    with pytest.raises(R.StopError, match="出现两次"):
        R.read_exports([a, a])


@pytest.mark.parametrize("mut,msg", [
    (lambda r: r.__setitem__(6, None), "没有大包号"),
    (lambda r: r.__setitem__(13, 0), "商品数量"),
    (lambda r: r.__setitem__(0, "X1"), "不是 SCP"),
])
def test_read_exports_bad_rows(tmp_path, mut, msg):
    r = _row("SCP1", "LP1", "B", "已出库", "AN1", "A_12345678", "t", 1, 1, 1, "2026-11-03 18:54:07")
    mut(r)
    with pytest.raises(R.InputError, match=msg):
        R.read_exports([_export(tmp_path / "a.xlsx", [r])])


def test_read_exports_old_batch_export_rejected(tmp_path):
    p = _export(tmp_path / "x.xlsx", [], ["退货申请批次号", "系统履约单号", "大包号", "商品数量"])
    with pytest.raises(R.InputError, match="VoAbnormalOrderExport"):
        R.read_exports([p])


def test_read_exports_wrong_file(tmp_path):
    with pytest.raises(R.InputError, match="缺列"):
        R.read_exports([_export(tmp_path / "x.xlsx", [], ["foo", "bar"])])


def test_assemble_kits_and_order(tmp_path, kits):
    b = R.read_exports(_std_exports(tmp_path))[0]
    k, _, _ = R.load_kits(kits)
    parcels = R.assemble(b, k)
    assert [p["lp"] for p in parcels] == ["LP0001", "LP0002", "LP0003"]          # 按 LP 号
    assert [(i["sku"], i["soll"]) for i in parcels[0]["items"]] == [("Doph_15994609", 3.0)]   # 1 + 1×2 合并
    it = parcels[1]["items"][0]
    assert (it["sku"], it["pzn"], it["soll"]) == ("Hueb_04460710", "04460710", 6)
    assert it["notes"] == ["订单为套件 Hueb_04460710x3 ×2"]


def test_load_kits_missing(tmp_path, monkeypatch):
    with pytest.raises(R.InputError, match="不存在"):
        R.load_kits(str(tmp_path / "nope.csv"))
    monkeypatch.setattr(R.KF, "find_kits_file", lambda dirs=None: None)
    with pytest.raises(R.InputError, match="找不到"):
        R.load_kits()
    assert R.load_kits(required=False)[0] == {}


# ---------------------------------------------------------------- sheet
def test_sheet_outputs(tmp_path, kits):
    files, lines = R.cmd_sheet(_std_exports(tmp_path), 139, str(tmp_path), kits, with_sheet=True)
    names = [os.path.basename(f) for f in files]
    assert names == ["汇总139.xlsx", "点货表_汇总139.xlsx", "汇总139_Credit导入.xlsx",
                     "汇总140.xlsx", "点货表_汇总140.xlsx", "汇总140_Credit导入.xlsx"]
    # 默认（[退货入库] C）不出点货表：应收清单藏在汇总表里给扫码点货读
    files2, _ = R.cmd_sheet(_std_exports(tmp_path), 139, str(tmp_path / "d"), kits)
    assert [os.path.basename(f) for f in files2] == ["汇总139.xlsx", "汇总139_Credit导入.xlsx",
                                                     "汇总140.xlsx", "汇总140_Credit导入.xlsx"]
    meta, parcels = R.read_summary(files2[0])
    assert meta["n"] == 139 and meta["vendor_ref"].startswith("汇总139")
    assert [pc["lp"] for pc in parcels] == sorted(pc["lp"] for pc in parcels)
    assert sum(it["soll"] for pc in parcels for it in pc["items"]) > 0
    assert any("已打包" in l for l in lines)
    s = list(load_workbook(files[0]).active.iter_rows(values_only=True))
    assert s[0] == ("SCP单号", "LP单号", "SKU", "产品名称", "数量")
    assert s[-1] == ("合计", "3 单", None, None, 5)


def test_sheet_bad_start(tmp_path, kits):
    with pytest.raises(R.InputError, match="正整数"):
        R.cmd_sheet(_std_exports(tmp_path), 0, str(tmp_path), kits)


def test_sheet_warns_kit_like_sku_missing_from_table(tmp_path, kits):
    p = _export(tmp_path / "a.xlsx", [_row("SCP1", "LP1", "B", "已出库", "AN1", "New_12345678x2", "t", 1, 1, 1,
                                           "2026-11-03 18:54:07")])
    _, lines = R.cmd_sheet([p], 139, str(tmp_path), kits, with_sheet=True)
    assert any("New_12345678x2" in l and "名字像套件" in l for l in lines)


def test_credit_file(tmp_path, kits):
    files, _ = R.cmd_sheet(_std_exports(tmp_path), 139, str(tmp_path), kits, with_sheet=True)
    wb = load_workbook(files[2])
    rows = list(wb["account.move"].iter_rows(values_only=True))
    assert rows[0] == tuple(R.CREDIT_COLS)
    assert rows[1][:5] == ("out_refund", R.VENDOR_ID, R.JOURNAL_ID, R.FISCAL_POS_ID,
                           "汇总139 ECMS退货包裹 03.11.2026 3单")
    assert rows[1][5] == "SCP002\nSCP001\nSCP003\n"
    lines = [r[6:] for r in rows[1:]]
    assert lines == [("Hueb_04460710x3", 2, 30, "7", 1138),          # 订单原 SKU，套件不拆
                     ("Euc_18222103", 1, 17.39, "7", 1138),
                     ("Doph_15994609", 1, 10, "7", 1138),
                     ("Doph_15994609x2", 1, 19.99, "7", 1138)]
    assert all(r[:6] == (None,) * 6 for r in rows[2:])
    chk = list(wb["核对"].iter_rows(values_only=True))
    assert chk[-1][6] == chk[-1][8] == 107.38 and chk[-1][9] is None


def test_credit_rounding_and_unit_warnings(tmp_path, kits):
    p = _export(tmp_path / "a.xlsx", [
        _row("SCP1", "LP1", "B", "已出库", "AN1", "A_12345678", "t", 3, 3.33, 10, "2026-11-03 18:54:07"),
        _row("SCP2", "LP2", "B", "已出库", "AN1", "B_12345679", "t", 1, 5, 6, "2026-11-03 18:54:07"),
    ])
    files, lines = R.cmd_sheet([p], 139, str(tmp_path), kits, with_sheet=True)
    assert any("SCP1" in l and "除不尽" in l for l in lines)
    assert any("SCP2" in l and "商品单价 5.00 ≠" in l for l in lines)
    chk = list(load_workbook(files[2])["核对"].iter_rows(values_only=True))
    assert chk[-1][9] == "credit 合计 ≠ 订单金额合计"


def _rows(ws):
    """→ {(LP, SKU): 产品行号}。一个产品一行，LP 在每行的 A 列。"""
    return {(ws.cell(r, R.C_LP).value, ws.cell(r, R.C_SKU).value): r for r in range(2, ws.max_row + 1)
            if ws.cell(r, R.C_TECH0).value == "P"}


def _make_sheet(tmp_path, kits):
    files, _ = R.cmd_sheet(_std_exports(tmp_path), 139, str(tmp_path), kits, with_sheet=True)
    return files[1]


def _fill(path, out, edit):
    wb = load_workbook(path)
    ws = wb[R.SHEET]
    edit(ws, _rows(ws))
    wb.save(out)
    return str(out)


def _all_got(ws, items):
    """每行勾「到」、不填实收（全部到齐）。"""
    for r in items.values():
        ws.cell(r, R.C_YES, 1)


def _fill_ok(ws, items, extra_pzn="12345678"):
    """LP0001：Doppelherz 3 件，两个批次 2 + 1，其中 1 件不可售；LP0002 未到（实收 0）；
    LP0003：Eucerin 1 件，批次 + MHD；多出一件 PZN 12345678（套件对照表里的基础品）。"""
    _all_got(ws, items)
    ws.cell(items[("LP0002", "Hueb_04460710")], R.C_YES).value = None
    ws.cell(items[("LP0002", "Hueb_04460710")], R.C_NO, True)        # Excel 复选框存 TRUE
    r = items[("LP0001", "Doph_15994609")]
    ws.cell(r, R.C_GOT, 2)
    ws.cell(r, R.C_LOT, "AB123")
    ws.cell(r, R.C_MHD, "05.29")
    ws.insert_rows(r + 1)
    ws.cell(r + 1, R.C_GOT, 1)
    ws.cell(r + 1, R.C_BAD, 1)
    ws.cell(r + 1, R.C_LOT, "CD456")
    ws.cell(r + 1, R.C_MHD, "06.2029")
    items = _rows(ws)
    r = items[("LP0003", "Euc_18222103")]
    ws.cell(r, R.C_LOT, "E1001")
    ws.cell(r, R.C_MHD, "31.12.2028")
    ws.insert_rows(r + 1)
    ws.cell(r + 1, R.C_PZN, extra_pzn)
    ws.cell(r + 1, R.C_GOT, 1)
    ws.cell(r + 1, R.C_NOTE, "客户多寄")


def test_sheet_layout_one_row_per_product(tmp_path, kits):
    ws = load_workbook(_make_sheet(tmp_path, kits))[R.SHEET]
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[R.C_TECH0 - 1] == "P"]
    assert [(r[0], r[2], r[3], r[5]) for r in rows] == [("LP0001", "Doph_15994609", "15994609", 3),
                                                        ("LP0002", "Hueb_04460710", "04460710", 6),
                                                        ("LP0003", "Euc_18222103", "18222103", 1)]
    assert rows[1][4] == "Huebner Silicea 3盒（订单为套件 Hueb_04460710x3 ×2）"
    assert all(ws.cell(r, c).fill.fill_type is None for r in range(2, 5) for c in range(1, len(R.HEADS) + 1))
    assert all(ws.row_dimensions[r].height == 20 for r in range(1, 5))


def test_po_full_flow(tmp_path, kits):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "filled.xlsx", _fill_ok)
    files, lines = R.cmd_po([sheet], str(tmp_path / "po"), kits)
    diff, po = files
    assert os.path.basename(po) == "汇总139_PO导入.xlsx"
    rows = list(load_workbook(po)["purchase.order"].iter_rows(values_only=True))
    assert rows[0] == tuple(R.PO_COLS)
    assert rows[1][:3] == (R.VENDOR_ID, "汇总139   3单ECMS退货包裹2026年11月03日", R.FISCAL_POS_ID)
    assert all(r[:3] == (None,) * 3 for r in rows[2:])
    got = {r[3]: (r[4], r[5]) for r in rows[1:]}
    assert got == {"Euc_18222103": (1, 0), "Doph_15994609": (2, 0), "Extra_12345678": (1, 0)}   # 未到 / 不可售不进
    d = list(load_workbook(diff).active.iter_rows(values_only=True))
    kinds = {(r[0], r[2]): r[9] for r in d[1:] if r[0] and r[0].startswith("LP")}
    assert kinds[("LP0002", "Hueb_04460710")] == "包裹未到"
    assert kinds[("LP0001", "Doph_15994609")] == "不可售"
    assert kinds[("LP0003", "Extra_12345678")] == "多出产品"
    assert any("包裹 2 / 3 到" in l and "入库（进 PO） 4" in l for l in lines)


def test_po_extra_by_sku_and_by_sheet_pzn(tmp_path, kits, monkeypatch):
    monkeypatch.setattr(R.KF, "find_kits_file", lambda dirs=None: None)
    def edit(ws, i):
        _fill_ok(ws, i, extra_pzn="1599 4609")             # 同一点货表里的产品 → 认得出（只比数字）
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "f.xlsx", edit)
    files, _ = R.cmd_po([sheet], str(tmp_path / "po"))     # 不给对照表也认得出点货表里的 SKU
    rows = list(load_workbook(files[1])["purchase.order"].iter_rows(values_only=True))
    assert {r[3]: r[4] for r in rows[1:]} == {"Euc_18222103": 1, "Doph_15994609": 3}

    def edit2(ws, i):
        _fill_ok(ws, i, extra_pzn="")
        r = _rows(ws)[("LP0003", "Euc_18222103")] + 1
        ws.cell(r, R.C_SKU, "Whatever_1")                  # 填了 SKU 就照用
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "f2.xlsx", edit2)
    files, _ = R.cmd_po([sheet], str(tmp_path / "po2"), kits)
    rows = list(load_workbook(files[1])["purchase.order"].iter_rows(values_only=True))
    assert "Whatever_1" in {r[3] for r in rows[1:]}


@pytest.mark.parametrize("v,want", [(1, True), ("x", True), ("✓", True), (True, True), ("TRUE", True),
                                    (None, False), (0, False), (False, False), ("FALSE", False), ("", False)])
def test_checked(v, want):
    assert R._checked(v) is want


def test_explicit_qty_without_tick(tmp_path, kits):
    def edit(ws, i):
        for r in i.values():
            ws.cell(r, R.C_GOT, ws.cell(r, R.C_SOLL).value)    # 不勾、直接填实收也算点过
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "f.xlsx", edit)
    files, lines = R.cmd_po([sheet], str(tmp_path / "po"), kits)
    assert any("差异 0 行" in l for l in lines)


def test_po_all_received_no_diff(tmp_path, kits):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "f.xlsx", _all_got)
    files, lines = R.cmd_po([sheet], str(tmp_path / "po"), kits)
    assert any("差异 0 行" in l for l in lines)


def _with_all(edit):
    def f(ws, i):
        _all_got(ws, i)
        edit(ws, i)
    return f


@pytest.mark.parametrize("edit,msg", [
    (lambda ws, i: None, "没勾「到」「未到」也没填实收"),
    (_with_all(lambda ws, i: ws.cell(i[("LP0001", "Doph_15994609")], R.C_NO, "x")), "都勾了"),
    (lambda ws, i: ws.cell(i[("LP0001", "Doph_15994609")], R.C_NO, 1)
     and ws.cell(i[("LP0001", "Doph_15994609")], R.C_GOT, 2), "勾了「未到」"),
    (_with_all(lambda ws, i: ws.cell(i[("LP0003", "Euc_18222103")], R.C_BAD, 3)), "不可售 3 比实收 1"),
    (_with_all(lambda ws, i: ws.cell(i[("LP0003", "Euc_18222103")], R.C_MHD, "01.2020")), "已过期"),
    (_with_all(lambda ws, i: ws.cell(i[("LP0003", "Euc_18222103")], R.C_MHD, "05.29")), "没写批次"),
    (_with_all(lambda ws, i: ws.cell(i[("LP0003", "Euc_18222103")], R.C_GOT, "x")), "不是 ≥ 0 的数字"),
])
def test_po_sheet_errors_stop(tmp_path, kits, edit, msg):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "bad.xlsx", edit)
    with pytest.raises(R.StopError, match=msg):
        R.cmd_po([sheet], str(tmp_path / "po"), kits)
    assert not os.path.exists(tmp_path / "po" / "汇总139_PO导入.xlsx")


@pytest.mark.parametrize("pzn,msg", [("99999999", "没有这个 PZN"), ("12ab", "不是 7–8 位数字")])
def test_po_unknown_extra_pzn_stops(tmp_path, kits, pzn, msg):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "f.xlsx", lambda ws, i: _fill_ok(ws, i, extra_pzn=pzn))
    with pytest.raises(R.StopError, match=msg + ".*SKU"):
        R.cmd_po([sheet], str(tmp_path / "po"), kits)


def test_po_same_sheet_twice_stops(tmp_path, kits):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "filled.xlsx", _fill_ok)
    with pytest.raises(R.StopError, match="同一批 汇总139"):
        R.cmd_po([sheet, sheet], str(tmp_path / "po"), kits)


def test_old_v1_sheet_rejected(tmp_path, kits):
    wb = load_workbook(_make_sheet(tmp_path, kits))
    wb[R.META_SHEET]["B1"] = "return_intake_v1"
    wb.save(tmp_path / "old.xlsx")
    with pytest.raises(R.InputError, match="旧表"):
        R.read_sheet(str(tmp_path / "old.xlsx"))


# ---------------------------------------------------------------- lot
WH_HEAD = ["External ID", "Reference", "Contact", "Source Document", "Operations/ID", "Operations/Stock Move/ID",
           "Operations/Product", "Operations/Stock Move/Demand", "Operations/Unit of Measure", "Operations/From",
           "Operations/To"]


def _wh_export(path, moves):
    wb = Workbook()
    ws = wb.active
    ws.append(WH_HEAD)
    for k, (prod, dem) in enumerate(moves):
        head = ["__export__.pk_1", "WH/IN/9", "Vendor", "P12700"] if k == 0 else [None] * 4
        ws.append(head + [f"__export__.ml_{k}", f"__export__.mv_{k}", prod, dem, "Units",
                          "Partner Locations/Vendors", "WH/Stock"])
    wb.save(path)
    return str(path)


def test_lot_full_flow(tmp_path, kits):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "filled.xlsx", _fill_ok)
    exp = _wh_export(tmp_path / "wh.xlsx", [("[Doph_15994609] Doppelherz", 2), ("[Euc_18222103] Eucerin", 1),
                                            ("[Extra_12345678] Extra Produkt", 1)])
    files, lines = R.cmd_lot(exp, [sheet], str(tmp_path / "lot"), kits)
    imp = [f for f in files if "Lot_Import" in f][0]
    rows = list(load_workbook(imp).active.iter_rows(values_only=True))
    lots = {(r[3], r[4]): (r[5], r[9]) for r in rows[1:]}
    assert lots[("[Doph_15994609] Doppelherz", "AB123")] == (2, datetime(2029, 5, 31))
    assert ("[Doph_15994609] Doppelherz", "CD456") not in lots     # 这批唯一 1 件不可售 → 不入库
    assert lots[("[Euc_18222103] Eucerin", "E1001")] == (1, datetime(2028, 12, 31))
    assert any("无批次 1" in l for l in lines)          # 多出的那件没写批次 → NO LOT


def test_lot_mismatch_stops(tmp_path, kits):
    sheet = _fill(_make_sheet(tmp_path, kits), tmp_path / "filled.xlsx", _fill_ok)
    exp = _wh_export(tmp_path / "wh.xlsx", [("[Doph_15994609] Doppelherz", 3), ("[Euc_18222103] Eucerin", 1)])
    with pytest.raises(R.StopError, match="对不上"):
        R.cmd_lot(exp, [sheet], str(tmp_path / "lot"), kits)


def test_main_exit_codes(tmp_path, kits, capsys):
    exps = _std_exports(tmp_path)
    assert R.main(["sheet", *exps, "--start", "139", "-o", str(tmp_path / "m"), "--kits", kits]) == 0
    assert R.main(["sheet", *exps, "--start", "139", "-o", str(tmp_path / "m"), "--kits", "nope.csv"]) == 1
    assert R.main(["sheet", exps[0], exps[0], "--start", "139", "-o", str(tmp_path / "m"), "--kits", kits]) == 2
