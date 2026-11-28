"""backfill_ref 测试：PDF ↔ SO 对应分类、--assign、读文件夹。不连 Odoo、不读真 PDF。"""
import os
import sys
from decimal import Decimal

import pytest
from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from so_import import backfill_ref as B  # noqa: E402
from so_import.so_from_pdf import StopError  # noqa: E402


def L(pzn, qty, net):
    return dict(pzn=pzn, qty=qty, netto=Decimal(net))


def SL(pzn, qty, net):
    return dict(pzn=pzn, qty=qty, net=Decimal(net))


def pdf(no, *lines, file=None):
    return dict(file=file or f"BE{no}.pdf", no=no, lines=list(lines))


def so(name, *lines, ref="", xmlid=None, partner="Kunde", state="sale"):
    return dict(name=name, xmlid=f"__export__.sale_order_{name}" if xmlid is None else xmlid, ref=ref,
                partner=partner, state=state, lines=list(lines))


A = [L("00000001", 10, "1.000"), L("00000002", 20, "2.000"), L("00000003", 30, "3.000")]
A_SO = [SL("00000001", 10, "1.0004"), SL("00000002", 20, "2.0049"), SL("00000003", 30, "3")]


def _state(checks, no):
    return next(c for c in checks if c["no"] == no)["state"]


def test_exact_unique_pair_is_imported():
    imp, checks, orph = B.classify([pdf("10000001", *A)], [so("S1", *A_SO), so("S2", SL("00000009", 1, "1"))])
    assert imp == [("__export__.sale_order_S1", "S1", "10000001")]
    assert _state(checks, "10000001") == "自动回填"
    assert [o["name"] for o in orph] == ["S2"]


def test_price_beyond_one_cent_or_other_qty_is_no_hit():
    so_lines = [SL("00000001", 10, "1.02"), SL("00000002", 21, "2"), SL("00000003", 30, "3")]
    imp, checks, _ = B.classify([pdf("10000001", *A)], [so("S1", *so_lines)])
    assert imp == [] and _state(checks, "10000001") == "无对应 SO"   # 只命中 1/3 行 < 一半


def test_duplicate_order_flagged_not_imported():
    """S04153 / S04094 形态：一张 SO 逐行一致，另一张对上一半以上。"""
    sos = [so("S1", *A_SO), so("S2", *A_SO[:2], SL("00000008", 5, "8"))]
    imp, checks, _ = B.classify([pdf("10000001", *A)], sos)
    assert imp == [] and _state(checks, "10000001") == "疑似重复建单"


def test_coincidental_small_overlap_does_not_block():
    """同量同价复购：别的 SO 只撞上 1/3 行，不算候选。"""
    sos = [so("S1", *A_SO), so("S2", A_SO[0], SL("00000008", 5, "8"), SL("00000009", 5, "9"))]
    imp, checks, _ = B.classify([pdf("10000001", *A)], sos)
    assert [r[1] for r in imp] == ["S1"]


def test_merged_so_partial_needs_assign():
    """一张 SO 混了两张 BE：每张 PDF 只部分重合 → 都不进表；--assign 后写逗号分隔。"""
    b = [L("00000004", 4, "4.000"), L("00000005", 5, "5.000")]
    merged = so("S1", *A_SO, SL("00000004", 4, "4"), SL("00000005", 5, "5"))
    pdfs = [pdf("10000001", *A), pdf("10000002", *b)]
    imp, checks, _ = B.classify(pdfs, [merged])
    assert imp == [] and {c["state"] for c in checks} == {"部分重合"}
    imp, _, _ = B.classify(pdfs, [merged], {"S1": ["10000001", "10000002"]})
    assert imp == [("__export__.sale_order_S1", "S1", "10000001, 10000002")]


@pytest.mark.parametrize("ref,xmlid,state", [
    ("10000001", None, "已有同号"),
    ("BE 10000001", None, "已有同号"),
    ("10000009", None, "SO 已有别的号"),
    ("", "", "SO 无外部 ID"),
])
def test_ref_and_xmlid_guards(ref, xmlid, state):
    imp, checks, _ = B.classify([pdf("10000001", *A)], [so("S1", *A_SO, ref=ref, xmlid=xmlid)])
    assert imp == [] and _state(checks, "10000001") == state


def test_number_already_on_other_so():
    sos = [so("S1", *A_SO), so("S9", SL("00000009", 1, "1"), ref="10000001")]
    imp, checks, _ = B.classify([pdf("10000001", *A)], sos)
    assert imp == [] and _state(checks, "10000001") == "号已挂在别的 SO"


def test_duplicate_pdf_compared_once():
    pdfs = [pdf("10000001", *A, file="a.pdf"), pdf("10000001", *A, file="b.pdf")]
    imp, checks, _ = B.classify(pdfs, [so("S1", *A_SO)])
    assert [r[1] for r in imp] == ["S1"]
    assert sorted(c["state"] for c in checks) == ["PDF 重复", "自动回填"]


@pytest.mark.parametrize("assign,msg", [
    ({"S7": ["1"]}, "不在"),
    ({"S1": ["10000002"]}, "已有号"),
])
def test_assign_guards(assign, msg):
    with pytest.raises(StopError, match=msg):
        B.classify([pdf("10000001", *A)], [so("S1", *A_SO, ref="10000001")], assign)


def test_split_order_same_number_on_two_sos_via_assign():
    sos = [so("S1", *A_SO[:2]), so("S2", A_SO[2])]
    imp, _, _ = B.classify([pdf("10000001", *A)], sos, {"S1": ["10000001"], "S2": ["10000001"]})
    assert [(r[1], r[2]) for r in imp] == [("S1", "10000001"), ("S2", "10000001")]


PAGE = """Gesundheitswesen
IHTCT GmbH
Nummer: {no}
00000001 PRODUKT 10ST 1,000 € 10 10,00 €
Summe 10,00 €"""


def test_run_reads_folder_and_writes_workbook(tmp_path):
    folder = tmp_path / "pdfs"
    (folder / "sub").mkdir(parents=True)
    texts = {"ok.pdf": [PAGE.format(no="10000001")],
             "other.pdf": [PAGE.format(no="10000002").replace("IHTCT GmbH", "ANDERE GmbH")]}
    for name in texts:
        (folder / "sub" / name).write_bytes(b"%PDF")
    (folder / "notes.txt").write_text("x")
    out = B.run(str(folder), "2026-09-01", str(tmp_path / "out"),
                sos_fn=lambda since: [so("S1", SL("00000001", 10, "1"))],
                reader=lambda p: texts[os.path.basename(p)])
    wb = load_workbook(out)
    assert wb.sheetnames == ["回填导入", "核对", "无 PDF 的 SO"]
    assert list(wb["回填导入"].iter_rows(values_only=True))[1] == ("__export__.sale_order_S1", "S1", "10000001")
    states = {r[0]: r[7] for r in list(wb["核对"].iter_rows(values_only=True))[1:]}
    assert states[os.path.join("sub", "ok.pdf")] == "自动回填"
    assert states[os.path.join("sub", "other.pdf")] == "PDF 读不了"
