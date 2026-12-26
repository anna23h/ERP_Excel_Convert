"""拣货表+面单 与 运单标签重排 的单测（不连 Odoo；数据都是编的）。"""
import os
import sys
from datetime import date

import numpy as np
import pytest
from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from direct_ship import code128 as K  # noqa: E402
from common.label_pdf import MismatchError  # noqa: E402
from direct_ship import label_sort as LS  # noqa: E402
from direct_ship import pick_sheet as S  # noqa: E402

A, B, C = "11111111", "22222222", "33333333"


def L(order, track, code=A, qty=1, time="2026-01-01 10:00:00", **kw):
    return dict(order=order, track=track, code=code, qty=qty, time=time, name="客户名" + code[0], **kw)


def pt(n):
    return f"PTYY{n:011d}"


def write(tmp_path, lines, names=None):
    p = S.write_pick_face(str(tmp_path), "K", lines, names or {}, date(2026, 1, 2))
    return p, load_workbook(p)


def test_headers_totals_names_and_filename(tmp_path):
    p, wb = write(tmp_path, [L("O1", pt(1), qty=2), L("O2", pt(2), code=B, use=C), L("O3", "")], {A: "Alpha"})
    assert os.path.basename(p) == "2026年01月02日K2单 拣货表+面单.xlsx"        # 没有运单号的不算
    assert list(wb["拣货表"].values) == [("产品名", "PZN", "数量"), ("Alpha", A, 2), ("客户名2", C, 1)]   # 替代品按实际发的 PZN
    assert [c.value for c in wb["面单"][1]] == ["订单号", "运单号", "下单时间", "产品名", "PZN", "数量", "备注"]
    assert {r[4] for r in wb["面单"].iter_rows(min_row=2, values_only=True)} == {A, C}


def test_same_product_together_packed_from_bottom_old_first(tmp_path):
    ls = [L("O1", pt(1), B, time="2026-01-01 01:00:00"), L("O2", pt(2), A, time="2026-01-03 01:00:00"),
          L("O3", pt(3), A, time="2026-01-02 01:00:00"), L("O4", pt(4), A), L("O4", pt(4), B)]
    _, wb = write(tmp_path, ls)
    got = [r[1] for r in wb["面单"].iter_rows(min_row=2, values_only=True) if r[1]]
    assert got[::-1] == [pt(3), pt(2), pt(1), pt(4)]         # A 件数多先打、旧单在前；一包多品最后
    assert {str(r) for r in wb["面单"].merged_cells.ranges} == {"A2:A3", "B2:B3", "C2:C3", "G2:G3"}


def test_only_quantity_cell_is_marked(tmp_path):
    _, wb = write(tmp_path, [L("O1", pt(1), qty=2), L("O2", pt(2))])
    marked = [c.coordinate for row in wb["面单"].iter_rows() for c in row if c.fill.fill_type]
    assert len(marked) == 1 and wb["面单"][marked[0]].value == 2 and marked[0][0] == "F"


def test_product_names_falls_back_when_odoo_unreachable(monkeypatch):
    monkeypatch.setattr(S.D, "connect", lambda: (_ for _ in ()).throw(OSError("x")))
    names, warns = S.product_names([A])
    assert names == {} and "客户表" in warns[0]


# —— 一维码 ——
def bars(text, module=3, bad=False):
    """Code128 B/C 编码成一行像素。"""
    vals = [104] + [ord(c) - 32 for c in text[:4]] + [99] + [int(text[i:i + 2]) for i in range(4, len(text) - 1, 2)]
    if len(text) % 2:
        vals += [100, ord(text[-1]) - 32]
    vals.append((vals[0] + sum(i * v for i, v in enumerate(vals[1:], 1)) + bad) % 103)
    widths = [int(w) for v in vals for w in K.PATTERNS[v]] + [int(w) for w in K.STOP]
    px = [False] * 30
    for i, w in enumerate(widths):
        px += [i % 2 == 0] * (w * module)
    return np.array(px + [False] * 30)


@pytest.mark.parametrize("module", [2, 3, 5])
def test_code128_roundtrip(module):
    assert K.decode_row(bars(pt(12345678901), module)) == [pt(12345678901)]


def test_code128_wrong_checksum_is_not_returned():
    assert K.decode_row(bars(pt(1), bad=True)) == []


# —— 重排 ——
def pdf(path, tracks, image=False):
    """image=True：整页是图片、没有文字层（像 SF 那家的标签）。"""
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(path), pagesize=(288, 432))
    for t in tracks:
        if image and t:
            from PIL import Image
            row = np.where(bars(t), 0, 255).astype(np.uint8)
            c.drawImage(ImageReader(Image.fromarray(np.tile(row, (80, 1)))), 10, 300, 268, 40)
        else:
            c.drawString(20, 100, t or "blank")
        c.showPage()
    c.save()
    return str(path)


@pytest.mark.parametrize("image", [False, True])
def test_labels_follow_face_order_and_drop_shipped(tmp_path, image):
    pytest.importorskip("reportlab"), pytest.importorskip("pypdfium2")
    x, _ = write(tmp_path, [L("O1", pt(1)), L("O2", pt(2), B, 5), L("O3", pt(3), time="2025-12-31 00:00:00")])
    a, b = pdf(tmp_path / "a.pdf", [pt(1), pt(2)], image), pdf(tmp_path / "b.pdf", [pt(9), pt(3)], image)
    out, lines = LS.run(x, [a, b])
    assert os.path.basename(out) == "2026年01月02日K3单 面单（按拣货表排序）.pdf"
    face = [r[1] for r in load_workbook(x)["面单"].iter_rows(min_row=2, values_only=True)]
    assert LS.scan_pdf(out) == [[t] for t in face] == [[pt(1)], [pt(3)], [pt(2)]]
    assert any(pt(9) in l for l in lines)                      # 已寄出的不排进去，但要列出来


def test_plan_stops_on_missing_duplicate_and_wrong_file():
    ok = [("a.pdf", [[pt(1)], []])]
    with pytest.raises(MismatchError) as e:
        LS.plan([pt(1), pt(2)], ok)
    assert pt(2) in str(e.value) and "a.pdf 第 2 页" in str(e.value)
    picks, warns = LS.plan([pt(1), pt(2)], ok, allow_missing=True)
    assert picks == [("a.pdf", 0)] and pt(2) in warns[0]
    with pytest.raises(MismatchError, match="重复"):
        LS.plan([pt(1)], [("a.pdf", [[pt(1)], [pt(1)]])])
    with pytest.raises(MismatchError, match="选错"):
        LS.plan([pt(1)], [("a.pdf", [[pt(5)]])], allow_missing=True)


def test_cli_exit_codes(tmp_path, capsys):
    x, _ = write(tmp_path, [L("O1", pt(1)), L("O2", pt(2))])
    a = pdf(tmp_path / "a.pdf", [pt(1)])
    assert LS.main([x, a]) == 2 and not list(tmp_path.glob("*排序*.pdf"))
    assert LS.main([x, a, "--allow-missing"]) == 0
    assert LS.main([x, str(tmp_path / "none.pdf")]) == 1


def test_labels_from_zip_and_folder(tmp_path):
    """客户的 zip 是一单一份 PDF；文件夹同样能用，同一份给两次要停下。"""
    import zipfile
    x, _ = write(tmp_path, [L("O1", pt(1)), L("O2", pt(2), B, 5)])
    d = tmp_path / "in"
    d.mkdir()
    fs = [pdf(d / f"{pt(n)}.pdf", [pt(n)]) for n in (1, 2)]
    z = tmp_path / "a.zip"
    with zipfile.ZipFile(z, "w") as h:
        for f in fs:
            h.write(f, "面单/" + os.path.basename(f))
        h.writestr("__MACOSX/面单/._a.pdf", b"x")
    for src in (z, d):
        out, _ = LS.run(x, [str(src)], str(tmp_path / src.name.replace(".", "_")))
        assert LS.scan_pdf(out) == [[pt(1)], [pt(2)]]
    with pytest.raises(MismatchError, match="两次"):
        LS.run(x, [str(d), fs[0]])
    with zipfile.ZipFile(tmp_path / "e.zip", "w") as h:
        h.writestr("a.txt", "x")
    assert LS.main([x, str(tmp_path / "e.zip")]) == 1
