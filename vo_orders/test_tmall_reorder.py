"""仅补货预判(天猫导出 + Odoo)测试（ISSUES: [补货预判] E）：活单筛选 / 店按履约仓库 /
已出库剔除 / 产品列拼成 ERP 同名列 / 端到端(Odoo 注入、补货段的 Odoo 拉取降级)。"""
import os
import sys

import pandas as pd
import pytest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_excel as B  # noqa: E402
import step4_merge as s4  # noqa: E402
import tmall_reorder as T  # noqa: E402


def _tm(rows):
    cols = [s4.TM_KEY, s4.TM_STATUS, T.TM_WAREHOUSE, s4.TM_SKU, T.TM_QTY,
            T.TM_CANCELLED, T.TM_SHIPPED]
    return pd.DataFrame(rows, columns=cols)


TM = _tm([
    ["SCP000000000001", "新订单",   "W43",  "A_1", 2, 0, 0],
    ["SCP000000000001", "新订单",   "W43",  "B_2", 1, 0, 0],    # 多品单
    ["SCP000000000002", "商家已接单", "W830", "A_1", 3, 1, 0],   # 部分取消 → 2
    ["SCP000000000003", "履约取消",  "W43",  "A_1", 5, 5, 0],   # 非活单
    ["SCP000000000004", "已发货",   "W43",  "B_2", 1, 0, 1],
    ["SCP000000000005", "商家已接单", "W999", "B_2", 1, 0, 0],   # 未知仓库
    ["SCP000000000006", "商家已接单", "W43",  "B_2", 4, 0, 0],
])


def test_live_lines_filters_and_maps_store():
    lines, unknown = T.live_lines(TM)
    assert unknown == {"W999": 1}
    assert lines[s4.ERP_ORDER_REF].tolist() == [
        "VO_TOF_SCP000000000001", "VO_TOF_SCP000000000001",
        "GW_TOF_SCP000000000002", "VO_TOF_SCP000000000006"]
    assert lines[s4.ERP_QTY].tolist() == [2, 1, 2, 4]
    assert lines["_key"].iloc[0] == "SCP000000000001"


def test_live_lines_missing_column():
    with pytest.raises(ValueError, match="履约仓库"):
        T.live_lines(TM.drop(columns=T.TM_WAREHOUSE))


def test_shipped_split():
    full, part = T.shipped_split({
        "a": ["done"], "b": ["done", "confirmed"], "c": ["assigned"],
        "d": [], "e": ["done", "cancel"], "f": ["cancel"]})
    assert full == {"a", "e"} and part == {"b"}


def test_attach_products_erp_columns():
    lines, _ = T.live_lines(TM)
    prods = {"A_1": {"qty_available": 7.0, "barcode": False, "name": "Alpha",
                     "description9": "阿", "ihtct_fs": "DM", "supply_remark": False}}
    df = T.attach_products(lines, prods)
    a = df[df[s4.ERP_INTERNAL] == "A_1"].iloc[0]
    assert a[s4.ERP_ONHAND] == 7 and a[s4.ERP_BARCODE] == "" and a[s4.ERP_PICKING] == "阿"
    assert a[B.ERP_FS] == "DM" and a[B.ERP_REMARK] == ""
    b = df[df[s4.ERP_INTERNAL] == "B_2"].iloc[0]
    assert pd.isna(b[s4.ERP_ONHAND]) and b[B.ERP_FS] == ""
    # 拼出来的表直接能喂 build_reorder
    r = B.build_reorder(df).set_index("Internal Reference")
    assert r.loc["A_1", "今日需求"] == 4 and r.loc["A_1", "缺口"] == -3
    assert r.loc["B_2", "今日需求"] == 5


def test_build_reorder_only_end_to_end(tmp_path, monkeypatch):
    path = tmp_path / "tm.xlsx"
    TM.to_excel(path, index=False)
    seen = {}

    def fake_pull(lines):
        seen["refs"] = set(lines[s4.ERP_ORDER_REF])
        return ({"VO_TOF_SCP000000000006": ["done"], "GW_TOF_SCP000000000002": ["assigned"]},
                {"A_1": {"qty_available": 1, "barcode": "", "name": "Alpha", "description9": "",
                         "ihtct_fs": "DM", "supply_remark": ""},
                 "B_2": {"qty_available": 0, "barcode": "", "name": "Beta", "description9": "",
                         "ihtct_fs": "", "supply_remark": ""}}, 0)

    got = {}

    def fake_write(erp, po_path, outdir, log):
        got["erp"] = erp
        log.append("WRITE")
    monkeypatch.setattr(B, "write_reorder", fake_write)
    log = T.build_reorder_only(str(path), "po.xlsx", str(tmp_path), pull=fake_pull)
    assert "VO_TOF_SCP000000000006" in seen["refs"]
    erp = got["erp"]
    assert "VO_TOF_SCP000000000006" not in set(erp[s4.ERP_ORDER_REF])   # 已出库剔除
    assert erp.groupby(s4.ERP_INTERNAL)[s4.ERP_QTY].sum().to_dict() == {"A_1": 4, "B_2": 1}
    text = "\n".join(log)
    assert "剔除 Odoo 出库单已 done 的 1 单" in text
    assert "1 单 Odoo 还没有 SO" in text and "W999" in text and log[-1] == "WRITE"


def test_build_reorder_only_requires_po(tmp_path):
    with pytest.raises(ValueError, match="采购单导出"):
        T.build_reorder_only("x.xlsx", None, str(tmp_path))


def test_reorder_outdir_default_is_dated_under_vo_orders():
    from datetime import date
    d = B.reorder_outdir(date(2026, 12, 10))
    assert d == os.path.join(os.path.dirname(os.path.abspath(B.__file__)), "output", "20261210")
