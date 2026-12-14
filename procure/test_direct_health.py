# -*- coding: utf-8 -*-
"""procure/direct_health 单测。数值全是合成的（公开库，不放真实单价 / 进价）。"""
import os
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from common.errors import StopError  # noqa: E402
from procure import direct_health as dh  # noqa: E402

# 合成条款（真实条款只在本机 config.py）
TERMS = {"net_rate": {"健康": 0.9, "直营": 0.95, "保税": 0.95},
         "cost_div": 0.9, "fee_rate": 0.03, "min_margin": 0.05, "exp_k": 0.9}


@pytest.fixture(autouse=True)
def _terms():
    dh.set_terms(TERMS)
    yield
    dh.TERMS = None


def test_rounddown2_truncates_like_excel():
    assert dh.rounddown2(5.4099) == 5.40
    assert dh.rounddown2(5.40) == 5.40          # 浮点 5.3999999 不能被截成 5.39
    assert dh.rounddown2(-0.015) == -0.01       # 向零截断


def test_expected_price_matches_formula_and_breaks_even_at_4pct():
    # 健康：J = 10 × 0.9 = 9；S = ROUNDDOWN(0.9 × (9 × 0.97 − 0.2 − 0.5), 2)
    s = dh.expected_price(10, 0.2, "健康")
    assert s == dh.rounddown2(0.9 * (9 * 0.97 - 0.2 - 0.5))
    # 按期望价进货，利润率应恰好落在门槛上方一点点（截断只会让成本更低）
    m = dh.margin(10, 0.2, "健康", s)
    assert TERMS["min_margin"] <= m < TERMS["min_margin"] + 0.002
    assert dh.verdict(m) == "达标"
    # 直营系数更高 → 期望价更高
    assert dh.expected_price(10, 0.2, "直营") > s


def test_missing_cost_is_not_pass():
    assert dh.margin(10, 0.2, "健康", None) is None
    assert dh.verdict(None) == "缺成本"
    assert dh.verdict(0.049) == "不达标"


def test_missing_terms_stops():
    with pytest.raises(StopError):
        dh.set_terms({"net_rate": {"健康": 0.9}})


def test_mark_drag_flags_run_except_first():
    order = list("abcdefg")
    costs = [1.0, 2.0, 9.9, 9.9, 9.9, 9.9, 3.0]
    summ = {k: {"cost_raw": c} for k, c in zip(order, costs)}
    dh.mark_drag(summ, order)
    assert [summ[k]["drag"] for k in order] == [False, False, False, True, True, True, False]
    assert summ["c"]["cost"] == 9.9 and summ["d"]["cost"] is None
    # 只有两行同值不算下拉
    summ2 = {"x": {"cost_raw": 5.0}, "y": {"cost_raw": 5.0}}
    dh.mark_drag(summ2, ["x", "y"])
    assert summ2["y"]["cost"] == 5.0 and not summ2["y"]["drag"]


def _book(tmp_path):
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = dh.SUMMARY_SHEET
    s.append(["条形码", "商品名称", "订单需求数量", None, "总需求", None, "Anna填写", "利润率是否达标", None, None, None])
    s.append([None, None, "健康", "直营", None, None, "实际采购价", "直营", "健康", None, "处理意见"])
    s.append(["PZN-1234567", "测试品A", 300, 0, 300, "无好效期", 7.0, None, None, None, "继续找"])
    s.append(["PZN-02222222", "测试品B", 50, 20, 70, None, None, None, None, None, None])
    h = wb.create_sheet("采购订单-健康（正常）")
    hdr = ["建单日期", "失效日期", "采购单号", "后端商品id", "条形码", "商品名称", "订购数量", "订单价格",
           "订单金额", "平台裸价", "备注", "效期", "成本单价", "头成运费", "单品净利", "利润率", "利润率是否达标"]
    h.append(hdr)
    h.append(["2026-01-01", None, "PO-1", "1", "PZN-1234567", "A", 100, 10, None, None, None, None, None, 0.2])
    h.append(["2026-01-02", None, "PO-2", "1", "PZN-1234567", "A", 100, 9.5, None, None, "备注x", None, None, 0.2])
    h.append(["2026-01-02", None, "PO-2", "2", "PZN-02222222", "B", 50, 5, None, None, None, None, None, 0.1])
    d = wb.create_sheet("采购订单-直营（正常）")
    d.append(hdr)
    d.append(["2026-01-03", None, "PO-3", "2", "PZN-02222222", "B", 20, 5, None, None, None, None, None, 0.1])
    p = tmp_path / "t.xlsx"
    wb.save(p)
    return str(p)


def test_read_aggregate_reconcile(tmp_path):
    p = _book(tmp_path)
    raw, val = openpyxl.load_workbook(p), openpyxl.load_workbook(p, data_only=True)
    lines, skipped = dh.read_orders(raw, val)
    assert not skipped and len(lines) == 4
    assert lines[0]["pzn"] == "01234567"          # 7 位补零
    summ, _ = dh.read_summary(raw, val)
    assert summ["01234567"]["cost"] == 7.0 and summ["01234567"]["advice"] == "继续找"
    assert summ["01234567"]["status"] == "无好效期"
    dh.enrich_lines(lines, summ)
    prods = dh.aggregate(lines, summ)
    a = prods["01234567"]
    assert a["dem"]["健康"] == 200 and a["total"] == 200
    assert a["expected"] == dh.expected_price(9.5, 0.2, "健康")   # 取最严那单
    assert a["expected_from"] == "健康 PO-2"
    b = prods["02222222"]
    assert b["dem"] == {"健康": 50, "直营": 20} and b["verdict"] == "缺成本"
    rec = dh.reconcile(prods, summ)
    items = {(r["PZN"], r["项目"]) for r in rec}
    assert ("01234567", "健康需求") in items       # 汇总写 300，分表合计 200
    assert ("02222222", "实际采购价") in items     # 未填


def test_unknown_channel_sheet_stops(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "采购订单-别的"
    p = tmp_path / "x.xlsx"
    wb.save(p)
    with pytest.raises(StopError):
        dh.read_orders(openpyxl.load_workbook(p), openpyxl.load_workbook(p, data_only=True))


def test_vendor_offers_uses_latest_net():
    rows = [{"vendor": "V1", "date": "2026-01-01", "net": 4.0, "po": "P1", "qty": 1},
            {"vendor": "V1", "date": "2026-02-01", "net": 6.0, "po": "P2", "qty": 1},
            {"vendor": "V2", "date": "2026-01-15", "net": 5.0, "po": "P3", "qty": 1}]
    out = dh.vendor_offers(rows, expected=5.5)
    assert [o["vendor"] for o in out] == ["V2", "V1"]
    assert out[0]["ok"] and not out[1]["ok"]       # V1 最近一次 6.0 超出，虽然窗口最低 4.0
    assert out[1]["min_net"] == 4.0 and out[1]["n"] == 2


class _FakeOd:
    def __init__(self, prods):
        self.prods = prods

    def search_read_all(self, model, dom, fields):
        return self.prods


def test_resolve_products_excludes_variants_and_pick():
    prods = [{"id": 1, "pzn": "01234567", "default_code": "X_01234567", "name": "a", "active": True},
             {"id": 2, "pzn": "01234567", "default_code": "X_01234567_VO", "name": "a", "active": True},
             {"id": 3, "pzn": "02222222", "default_code": "Y_02222222", "name": "b", "active": True},
             {"id": 4, "pzn": "02222222", "default_code": "Y_9999", "name": "b", "active": True}]
    out, prob = dh.resolve_products(_FakeOd(prods), {"01234567", "02222222", "03333333"})
    assert out["01234567"]["id"] == 1               # _VO 副本被排除
    assert "02222222" in prob and "--pick" in prob["02222222"]
    assert prob["03333333"] == "Odoo 找不到该 PZN"
    out, prob = dh.resolve_products(_FakeOd(prods), {"02222222"}, pick={"02222222": "Y_9999"})
    assert out["02222222"]["id"] == 4 and not prob
    with pytest.raises(StopError):
        dh.resolve_products(_FakeOd(prods), {"02222222"}, pick={"02222222": "nope"})


def test_run_offline_writes_book(tmp_path):
    p = _book(tmp_path)
    out, prods = dh.run(p, outdir=str(tmp_path / "o"), use_odoo=False)
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["决策表", "订单明细", "核对"]
    assert wb["决策表"]["A2"].value in ("01234567", "02222222")   # PZN 以文本写出，不丢前导 0
