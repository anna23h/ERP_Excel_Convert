"""退货扫码点货测试（ISSUES: [退货入库] C）：汇总表里的应收清单 → 扫面单 / 扫产品 / 不可售 / 无批次 / 多出产品
→ 差异清单 + PO 导入表 → 批次导入表，口径与走点货表一致；存盘续录、误扫撤回。全部用代码造的假导出，不连 Odoo。"""
import os
import sys
from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from return_intake import return_intake as R  # noqa: E402
from return_intake import return_scan as RS  # noqa: E402
import test_return_intake as T  # noqa: E402

LP1, LP2, LP3 = "LP007123450001", "LP007123450002", "LP007123450003"


@pytest.fixture
def kits(tmp_path):
    p = tmp_path / "套件对照表.csv"
    p.write_text("套件SKU,基础品SKU,系数,导出日期\n"
                 "Hueb_04460710x3,Hueb_04460710,3,2026-12-01\n"
                 "Doph_15994609x2,Doph_15994609,2,2026-12-01\n"
                 "Extra_12345678_GW,Extra_12345678,1,2026-12-01\n", encoding="utf-8-sig")
    return str(p)


@pytest.fixture
def summary(tmp_path, kits, monkeypatch):
    real = T._row
    monkeypatch.setattr(T, "_row", lambda scp, lp, *a: real(scp, "LP00712345" + lp[2:], *a))   # 真面单 LP 很长
    files, _ = R.cmd_sheet(T._std_exports(tmp_path), 139, str(tmp_path / "o"), kits)
    return files[0]                                                    # 汇总139：LP1 Doph ×3 / LP2 Hueb ×6 / LP3 Euc ×1


@pytest.fixture
def sess(summary, tmp_path, kits):
    return RS.ReturnScanSession(summary, str(tmp_path / "state"), kits)


def _wb_rows(path):
    return list(load_workbook(path).active.iter_rows(values_only=True))


def test_is_lp():
    assert RS.is_lp(" lp007123450001\r\n") == LP1
    assert RS.is_lp("-15994609") is None and RS.is_lp("LP") is None


def test_summary_without_due_rejected(tmp_path):
    wb = Workbook()
    wb.active.append(["SCP单号", "LP单号"])
    wb.save(tmp_path / "old.xlsx")
    with pytest.raises(R.InputError, match="新生成的汇总表"):
        RS.ReturnScanSession(str(tmp_path / "old.xlsx"), str(tmp_path / "st"))


def test_parcel_and_find(sess):
    assert sess.find("15994609") == ("no_parcel", [])
    assert sess.open_parcel("LP999") == ("none", "LP999 不在汇总139 里")
    assert sess.open_parcel(LP1)[0] == "new"
    st, ms = sess.find("15994609")
    assert st == "ok" and ms == [LP1 + "|Doph_15994609"] and sess.products[ms[0]]["soll"] == 3
    assert sess.find("18222103") == ("other", [LP3 + "|Euc_18222103"])          # 本批别的包裹
    assert sess.find("99999997")[0] == "none"
    assert sess.open_parcel(LP2)[0] == "new" and sess.open_parcel(LP1)[0] == "again"
    assert sess.scanned == [LP1, LP2] and sess.unscanned() == [LP3]


def test_full_flow_po_and_lot(sess, tmp_path):
    sess.open_parcel(LP1)
    d = LP1 + "|Doph_15994609"
    assert not sess.add(d, "AB123", "05.29", "2")[1]
    assert sess.set_bad(d, "1") == ("不可售 1 件", None)
    assert sess.total(d) == 3 and sess.good(d) == 2 and sess.status(d) == "done"
    sess.open_parcel(LP3)                                              # LP2 从没扫 → 整包未到
    assert sess.sku_candidates("12345678") == ["Extra_12345678"]        # 套件对照表里的非套件 SKU
    e = sess.add_extra("12345678", "Extra_12345678")
    assert sess.add_extra("12345678", "Extra_12345678") == e           # 同包同 SKU 只建一个
    sess.set_nolot(e, True, 1)
    sess.set_note(e, "客户多寄")
    # Euc 没录 → 少收
    files, lines = sess.export_po(str(tmp_path / "po"))
    assert "包裹 2 / 3 到" in lines[0] and "入库（进 PO） 3" in lines[0]
    diff = {(r[0], r[2]): r for r in _wb_rows([f for f in files if "差异" in f][0])[1:] if r[0]}
    assert diff[(LP1, "Doph_15994609")][6:10] == (3, 1, 2, "不可售")
    assert diff[(LP2, "Hueb_04460710")][9] == "包裹未到"
    assert diff[(LP3, "Euc_18222103")][9] == "少收"
    assert diff[(LP3, "Extra_12345678")][9:] == ("多出产品", "客户多寄")
    po = _wb_rows([f for f in files if "PO导入" in f][0])
    assert {(r[3], r[4]) for r in po[1:]} == {("Doph_15994609", 2), ("Extra_12345678", 1)}
    assert po[1][1].startswith("汇总139")
    # PO 确认后的入库单 → 批次导入表
    exp = T._wh_export(tmp_path / "wh.xlsx", [("[Doph_15994609] Doppelherz", 2), ("[Extra_12345678] Extra", 1)])
    files, lines = sess.export_lot(exp, str(tmp_path / "lot"))
    imp = _wb_rows([f for f in files if "Lot_Import" in f][0])
    assert {(r[3], r[4], r[5], r[9]) for r in imp[1:] if r[4]} == {
        ("[Doph_15994609] Doppelherz", "AB123", 2, datetime(2029, 5, 31))}
    assert any("无批次 1" in ln for ln in lines)
    chk = _wb_rows([f for f in files if "Lot_Check" in f][0])
    assert any(LP3 in (c[6] or "") for c in chk[1:])                  # 位置写 LP，不写行号


def test_lot_mismatch_stops(sess, tmp_path):
    sess.open_parcel(LP1)
    sess.add(LP1 + "|Doph_15994609", "AB123", "05.29", "3")
    exp = T._wh_export(tmp_path / "wh.xlsx", [("[Doph_15994609] Doppelherz", 2)])
    with pytest.raises(R.StopError, match="扫码点货可售 3"):
        sess.export_lot(exp, str(tmp_path / "lot"))


def test_unscan_and_undo(sess):
    sess.open_parcel(LP1)
    d = LP1 + "|Doph_15994609"
    sess.add(d, "AB123", "05.29", "1")
    assert "已经录了货" in sess.unscan(LP1)
    sess.set_bad(d, "2")
    sess.undo()
    assert sess.record(d)["bad"] == 0 and sess.total(d) == 1
    sess.undo()
    assert sess.unscan(LP1) is None and sess.scanned == [] and sess.parcel is None


def test_resume_with_extras(sess, summary, tmp_path, kits):
    sess.open_parcel(LP3)
    e = sess.add_extra("12345678", "Extra_12345678")
    sess.add(e, "X123", "", "2", serial="12345678/S1")
    s2 = RS.ReturnScanSession(summary, str(tmp_path / "state"), kits)
    info = s2.saved_state()
    assert info["scanned"] == [LP3]
    s2.resume()
    assert s2.parcel == LP3 and s2.total(e) == 2 and s2.products[e]["extra"]
    assert s2.find_serial("12345678/S1") == (e, "X123")
    assert s2.add(e, "X123", "", "1", serial="12345678/S1")[1]       # 同一盒扫两次拦下
    s2.restart()
    assert e not in s2.products and s2.scanned == [] and s2.saved_state() is None


def test_state_files_separate_from_lot_scan(sess):
    sess.open_parcel(LP1)
    assert os.path.basename(sess.state_path).startswith("return_scan_")
