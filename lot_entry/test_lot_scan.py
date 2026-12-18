"""lot_scan 测试（ISSUES: [入库批次] R11）：条码规范化、按供应商匹配、累加 / 多批次 / 改 / 删 / 撤销、
存盘与恢复，以及「扫码出的导入表 = 走录入表出的导入表」逐格一致。全部用代码造的假导出。"""
import json
import os
import sys
from datetime import date, datetime

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lot_entry as L  # noqa: E402
import lot_scan as S  # noqa: E402

HEADER = ["Operations/ID", "Operations/Stock Move/ID", "Operations/Product", "Operations/Unit of Measure",
          "Operations/From", "Operations/To", "External ID", "Contact", "Operations/Stock Move/Demand",
          "Source Document", "Reference"]

# 合法 PZN（校验位对）：29141773 15000804 63608375 78353372 40681240 15868342 01234562
ROWS = [
    # PHOENIX 两张单
    ("ml1", "mv1", "[DOPH_29141773] Alpha Tabletten", 10, "pk1", "PHOENIX Pharmahandel", "P1", "WH/IN/1"),
    ("ml2", "mv2", "[DOPH_15000804] Beta Salbe (New PZN 63608375)", 6, None, None, None, None),
    ("ml3", "mv3", "[DOPH_78353372] Gamma", 4, "pk2", "PHOENIX Pharmahandel", "P2", "WH/IN/2"),
    ("ml3b", "mv3", "[DOPH_78353372] Gamma", 4, None, None, None, None),   # 一个 move 两行
    # GEHE：和 PHOENIX 有同一个 PZN 29141773
    ("ml4", "mv4", "[DOPH_29141773] Alpha Tabletten", 5, "pk3", "GEHE Pharma", "P3", "WH/IN/3"),
    ("ml5", "mv5", "[DOPH_1234562] Delta alt", 2, None, None, None, None),  # 编码里是 PZN7
]


def X(s):
    return "__export__." + s


def _export(path, rows=ROWS):
    wb = Workbook()
    ws = wb.active
    ws.append(HEADER)
    for ml, mv, prod, dem, pk, partner, origin, ref in rows:
        ws.append([X(ml), X(mv), prod, "Units", "Partner Locations/Vendors", "WH/Stock",
                   pk and X(pk), partner, dem, origin, ref])
    wb.save(path)
    return str(path)


@pytest.fixture
def sess(tmp_path):
    s = S.ScanSession(_export(tmp_path / "export.xlsx"), str(tmp_path / "state"))
    return s


def _mid(s, pzn, vendor=None):
    if vendor is not None:
        s.set_vendor(vendor)
    st, ms = s.find(pzn)
    assert st == "ok" and len(ms) == 1, (st, ms)
    return ms[0]


# ---------------------------------------------------------------- 条码
@pytest.mark.parametrize("raw,want", [
    ("-29141773", ("pzn", "29141773")),
    ("29141773", ("pzn", "29141773")),            # 手敲
    ("  -29141773\r\n", ("pzn", "29141773")),
    ("*-29141773*", ("pzn", "29141773")),          # 带 Code 39 起止符
    ("-1234562", ("pzn", "01234562")),             # PZN7 补 0
    ("-29141774", ("bad_pzn", "29141774")),        # 校验位不对
    ("4006075000000", ("ean", "4006075000000")),
    ("", ("empty", "")),
    ("hello", ("unknown", "hello")),
])
def test_parse_code(raw, want):
    assert S.parse_code(raw)[:2] == want


def test_parse_code_datamatrix_not_yet():
    assert S.parse_code("9N111234562\x1d1TAB12\x1dD281231")[0] == "datamatrix"


def test_looks_like_scan():
    assert S.looks_like_scan("-29141773") == ("", "-29141773")
    assert S.looks_like_scan("12-29141773") is None                  # 批次格：只认整格
    assert S.looks_like_scan("12-29141773", whole=False) == ("12", "-29141773")  # 数量格里原有 12
    assert S.looks_like_scan("AB-123") is None


def test_product_pzns():
    assert S.product_pzns("DOPH_15000804", "Beta (New PZN 63608375)") == {"15000804", "63608375"}
    assert S.product_pzns("DOPH_1234562", "x") == {"01234562"}


# ---------------------------------------------------------------- 匹配
def test_vendors_and_find(sess):
    assert [v["label"] for v in sess.vendors] == ["PHOENIX Pharmahandel", "GEHE Pharma"]
    assert sess.find("29141773") == ("no_vendor", [])
    sess.set_vendor(1)
    assert sess.find("29141773") == ("ok", [X("mv4")])               # 只在 GEHE 里找
    assert sess.find("01234562") == ("ok", [X("mv5")])
    st, ms = sess.find("78353372")
    assert st == "other" and ms == [X("mv3")]                         # 别家的 → 不自动切
    assert sess.find("40681240") == ("none", [])
    sess.set_vendor(0)
    assert sess.find("63608375") == ("ok", [X("mv2")])               # New PZN 也认
    assert sess.find("15000804") == ("ok", [X("mv2")])
    assert sess.duplicate_pzns(0) == {}
    assert [sess.products[m]["code"] for m in sess.search("gamma")] == ["DOPH_78353372"]


# ---------------------------------------------------------------- 录入
def test_add_accumulate_multilot_edit_delete_undo(sess):
    m = _mid(sess, "29141773", vendor=0)
    assert sess.status(m) == "todo" and sess.remaining(m) == 10
    msg, err = sess.add(m, "AB123", "05.28", "4")
    assert not err and sess.status(m) == "partial" and sess.remaining(m) == 6
    # 扫了别的，回头又遇到它，同批次 → 累加；MHD 不用再填
    msg, err = sess.add(m, "ab123", "", "3")
    assert not err and "4 + 3 = 7" in msg
    assert sess.record(m)["lots"] == [{"lot": "AB123", "mhd": "2028-05-31", "qty": 7.0}]
    # 同批次填了不同 MHD → 拒
    _, err = sess.add(m, "AB123", "06.28", "1")
    assert err and "效期" in err
    # 第二个批次
    _, err = sess.add(m, "CD456", "31.10.29", "3")
    assert not err and sess.status(m) == "done" and len(sess.record(m)["lots"]) == 2
    # 校验
    assert sess.add(m, "", "05.28", "1")[1]
    assert sess.add(m, "X Y", "05.28", "1")[1]
    assert sess.add(m, "EF789", "28.05", "1")[1]                       # YY.MM
    assert sess.add(m, "EF789", "01.2020", "1")[1]                     # 过期
    assert sess.add(m, "EF789", "05.28", "0")[1]
    # 改 / 删 / 撤销
    _, err = sess.edit(m, 1, "CD457", "10.29", "2")
    assert not err and sess.record(m)["lots"][1] == {"lot": "CD457", "mhd": "2029-10-31", "qty": 2.0}
    assert sess.edit(m, 1, "AB123", "10.29", "2")[1]                   # 改成已有批次 → 拒
    sess.delete(m, 0)
    assert [l["lot"] for l in sess.record(m)["lots"]] == ["CD457"]
    sess.undo()
    assert [l["lot"] for l in sess.record(m)["lots"]] == ["AB123", "CD457"]
    sess.undo()                                                        # 撤销修改
    assert sess.record(m)["lots"][1]["lot"] == "CD456"
    for _ in range(3):
        sess.undo()
    assert sess.record(m) == {"lots": [], "nolot": False} and sess.undo() == (None, None)


def test_over_and_nolot(sess):
    m = _mid(sess, "78353372", vendor=0)
    sess.add(m, "GG111", "05.28", "5")
    assert sess.status(m) == "over"
    sess.set_nolot(m)
    assert sess.status(m) == "nolot" and sess.record(m)["lots"] == []
    assert sess.progress(0) == (1, 3)


# ---------------------------------------------------------------- 存盘 / 恢复
def test_save_and_resume(tmp_path):
    exp = _export(tmp_path / "export.xlsx")
    s1 = S.ScanSession(exp, str(tmp_path / "state"))
    assert s1.saved_state() is None
    m = _mid(s1, "29141773", vendor=1)
    s1.add(m, "AB123", "05.28", "5")
    assert not os.path.exists(s1.state_path + ".tmp")
    # 「死机」后重开同一份导出（换了文件名也认：按行 ID）
    os.rename(exp, tmp_path / "renamed.xlsx")
    s2 = S.ScanSession(str(tmp_path / "renamed.xlsx"), str(tmp_path / "state"))
    info = s2.saved_state()
    assert info["n_products"] == 1 and info["n_lots"] == 1 and info["vendor"] == 1
    s2.resume()
    assert s2.vendor == 1 and s2.record(m)["lots"][0]["qty"] == 5
    # 操作记录只追加
    log = [json.loads(x) for x in open(s2.log_path, encoding="utf-8")]
    assert [x["op"] for x in log] == ["新批次", "resume"]
    # 重新开始：旧进度备份不删
    s2.restart()
    assert s2.records == {} and s2.saved_state() is None
    assert any("备份" in f for f in os.listdir(tmp_path / "state"))


def test_other_export_does_not_resume(tmp_path):
    s1 = S.ScanSession(_export(tmp_path / "a.xlsx"), str(tmp_path / "state"))
    s1.add(_mid(s1, "29141773", vendor=0), "AB123", "05.28", "5")
    s2 = S.ScanSession(_export(tmp_path / "b.xlsx", ROWS[:3]), str(tmp_path / "state"))
    assert s2.saved_state() is None


# ---------------------------------------------------------------- 出表 = 走录入表
def _fill_entry(path, data):
    """data: {code: [(lot, mhd, qty)]}，按录入表约定填（第 1 批在产品行，第 2 批起下一行）。"""
    wb = load_workbook(path)
    ws = wb["Erfassung"]
    code_col = L.C_TECH0 + L.TECH.index("code")
    rows = {}
    for r in range(2, ws.max_row + 1):        # 同编码出现在两家时取第一家（PHOENIX 在前）
        if ws.cell(r, L.C_TECH0).value == "P":
            rows.setdefault(ws.cell(r, code_col).value, r)
    for code, lots in data.items():
        for k, (lot, mhd, qty) in enumerate(lots):
            for col, v in ((L.C_LOT, lot), (L.C_MHD, mhd), (L.C_QTY, qty)):
                ws.cell(rows[code] + k, col, v)
    wb.save(path)


def test_export_matches_entry_sheet_route(tmp_path):
    exp = _export(tmp_path / "export.xlsx")
    s = S.ScanSession(exp, str(tmp_path / "state"))
    a = _mid(s, "29141773", vendor=0)
    s.add(a, "AB123", "05.28", "6")
    s.add(_mid(s, "63608375"), "BB1", "06.2028", "6")
    s.add(a, "CD456", "07.28", "4")
    g = _mid(s, "78353372")
    s.add(g, "GG1", "01.29", "2")                                    # 4 只到 2 → WARN 照写
    s.add(_mid(s, "01234562", vendor=1), "DD1", "15.03.2029", "2")
    out = tmp_path / "scan"
    n, files, summary = s.export(str(out))
    assert n == 4 and len(files) == 2 and "Errors: 0" in summary

    entry_dir = tmp_path / "entry"
    os.makedirs(entry_dir)
    _, (entry,), _ = L.run(exp, str(entry_dir))
    _fill_entry(entry, {"DOPH_29141773": [("AB123", "05.28", 6), ("CD456", "07.28", 4)],
                        "DOPH_15000804": [("BB1", "06.2028", 6)],
                        "DOPH_78353372": [("GG1", "01.29", 2)]})
    # GEHE 的 Alpha 与 PHOENIX 同编码：录入表定位按编码会撞，单独按行填
    wb = load_workbook(entry)
    ws = wb["Erfassung"]
    pr = [r for r in range(2, ws.max_row + 1) if ws.cell(r, L.C_TECH0).value == "P"
          and ws.cell(r, L.C_TECH0 + L.TECH.index("code")).value == "DOPH_1234562"][0]
    ws.cell(pr, L.C_LOT, "DD1"); ws.cell(pr, L.C_MHD, "15.03.2029"); ws.cell(pr, L.C_QTY, 2)
    wb.save(entry)
    _, files2, _ = L.run(entry, str(entry_dir))

    rows = lambda f: list(load_workbook(f).active.iter_rows(values_only=True))
    assert rows(files[0]) == rows(files2[0])
    body = rows(files[0])[1:]
    by_lot = {r[4]: r for r in body if r[4]}
    assert by_lot["AB123"][1] == X("ml1") and by_lot["CD456"][1] is None and by_lot["CD456"][2] == X("mv1")
    assert by_lot["AB123"][9] == datetime(2028, 5, 31)
    assert X("ml3b") in [r[1] for r in body]                         # 没用上的已有行原值写回
    assert X("ml4") in [r[1] for r in body]                          # GEHE Alpha 没录，但同单 Delta 录了

    check = rows(files[1])[1:]
    assert ("WARN", "DOPH_78353372") in {(c[0], c[2]) for c in check}
    assert all("row" not in (c[6] or "") for c in check)             # 扫码出的核对清单不写行号


# ---------------------------------------------------------------- 旧进度自动清理（R12）
def test_cleanup_old_state_files(tmp_path):
    st = tmp_path / "state"
    st.mkdir()
    old_t = datetime.now().timestamp() - 61 * 86400
    names = {
        "lot_scan_aaaaaaaaaaaaaaaa.json": True,                     # 旧 → 删
        "lot_scan_aaaaaaaaaaaaaaaa.log": True,
        "lot_scan_aaaaaaaaaaaaaaaa_备份20261001-120000.json": True,
        "lot_scan_bbbbbbbbbbbbbbbb.json": False,                    # 新 → 留
        "别的文件.txt": False,                                       # 不是本程序的 → 不碰
    }
    for n, old in names.items():
        (st / n).write_text("x")
        os.utime(st / n, (old_t, old_t) if old or n.endswith(".txt") else None)
    exp = _export(tmp_path / "export.xlsx")
    s = S.ScanSession(exp, str(st))
    s.add(_mid(s, "29141773", vendor=0), "AB123", "05.28", "1")     # 当前导出：再旧也不删
    for f in os.listdir(st):
        if f.startswith("lot_scan_%s" % s.sig):
            os.utime(st / f, (old_t, old_t))
    S.ScanSession(exp, str(st))
    left = set(os.listdir(st))
    assert {"lot_scan_bbbbbbbbbbbbbbbb.json", "别的文件.txt"} <= left
    assert not {n for n, old in names.items() if old} & left
    assert any(f.startswith("lot_scan_%s" % s.sig) for f in left)
    assert sorted(S.ScanSession(exp, str(st)).cleaned) == []


# ---------------------------------------------------------------- 键盘布局不一致（R14）
@pytest.mark.parametrize("raw,sep", [("ß29141773", "ß"), ("/29141773", "/"), ("ß1234562", "ß")])
def test_parse_code_layout_mismatch(raw, sep):
    kind, val, why = S.parse_code(raw)
    assert kind == "pzn" and val.endswith(raw[-7:]) and "键盘布局" in why and sep in why


def test_parse_code_normal_has_no_layout_note():
    assert S.parse_code("-29141773")[2] == ""
    assert S.parse_code("ß29141774")[0] == "bad_pzn"


def test_looks_like_scan_layout_mismatch():
    assert S.looks_like_scan("ß29141773") == ("", "ß29141773")
    assert S.looks_like_scan("6ß29141773", whole=False) == ("6", "ß29141773")
    assert S.looks_like_scan("05/2028", whole=False) is None          # MHD 写法不是扫码


# ---------------------------------------------------------------- DataMatrix（R13）
GTIN = "04150291417738"   # 0 + NTIN(4150 + PZN 29141773 + 校验)


def test_parse_datamatrix_gs1():
    d = S.parse_datamatrix("01" + GTIN + "17281200" + "10AB12345" + S.GS + "21SER123456")
    assert (d["format"], d["pzn"], d["lot"], d["serial"]) == ("GS1", "29141773", "AB12345", "SER123456")
    assert d["mhd"] == date(2028, 12, 31) and d["has_gs"] and d["problems"] == []
    # 21 在 10 前、带 AIM 前缀、末尾回车
    d = S.parse_datamatrix("]d2" + "01" + GTIN + "21XYZ987" + S.GS + "10LOT1" + S.GS + "17290615\r\n")
    assert (d["lot"], d["serial"], d["mhd"]) == ("LOT1", "XYZ987", date(2029, 6, 15))


def test_parse_datamatrix_gs1_without_separator():
    # R19：没 GS 但只有一种拆法 → 拆开，warnings 提醒核对批次
    d = S.parse_datamatrix("01" + GTIN + "1728120010AB1234521SER123456")
    assert (d["lot"], d["serial"], d["problems"]) == ("AB12345", "SER123456", [])
    assert any("核对" in w for w in d["warnings"])
    # 拆法不止一种 → 不猜，列出候选（R21）
    d = S.parse_datamatrix("01" + GTIN + "1728120010AB2121X")
    assert (d["lot"], d["serial"], d["problems"]) == (None, None, [])
    assert d["candidates"] == [("AB", "21X"), ("AB21", "X")] and any("2 种拆法" in w for w in d["warnings"])
    # 21 在前吞了 10、且拆法不止一种：候选同样是 (批次, 序列号)
    d = S.parse_datamatrix("01" + GTIN + "17281200" + "21S1" + "10L1" + "10L2")
    assert d["candidates"] == [("L110L2", "S1"), ("L2", "S110L1")]
    # 批次段里没有 21 = 码里本来没序列号（实测 PZN 08865461）→ 整段是批次，提醒拦不住重复
    d = S.parse_datamatrix("01" + GTIN + "1728020010417495  \r")
    assert (d["lot"], d["serial"], d["mhd"], d["problems"]) == ("417495", None, date(2028, 2, 29), [])
    assert any("没有序列号" in w for w in d["warnings"])
    # 21 在前、序列号段里没有 10 → 缺批次，照旧拒绝
    d = S.parse_datamatrix("01" + GTIN + "17281200" + "21SER987")
    assert d["lot"] is None and any("分隔符" in p for p in d["problems"])
    # 21 在前吞了 10 → 同样只有一种拆法才拆
    d = S.parse_datamatrix("01" + GTIN + "17281200" + "21SER987" + "10LOT5")
    assert (d["lot"], d["serial"], d["problems"]) == ("LOT5", "SER987", [])


def test_parse_datamatrix_gs1_misplaced_gs():
    """实测 Concor（2026-12-18）：GS 紧跟在 10 后面，批次和序列号之间反而没有。"""
    d = S.parse_datamatrix("01" + GTIN + "17271231" + "10" + S.GS + "G01T792190000000001")
    assert (d["pzn"], d["lot"], d["serial"], d["mhd"]) == ("29141773", "G01T79", "90000000001", date(2027, 12, 31))
    assert d["problems"] == [] and any("位置不对" in w for w in d["warnings"])
    # GS 位置正常的码不出提醒；GS 正常而本来就没序列号的码不去拆
    d = S.parse_datamatrix("01" + GTIN + "17271231" + "10G01T79" + S.GS + "2190000000001")
    assert (d["lot"], d["serial"], d["warnings"]) == ("G01T79", "90000000001", [])
    d = S.parse_datamatrix("01" + GTIN + "17271231" + S.GS + "10AB21XY")
    assert (d["lot"], d["serial"]) == ("AB21XY", None)


def test_parse_datamatrix_gs1_bad_gtin_and_not_german():
    assert any("校验位" in p for p in S.parse_datamatrix("01" + GTIN[:-1] + "0" + "17281200")["problems"])
    g = "0401234500000"
    g += str((10 - sum(int(c) * (3 if i % 2 == 0 else 1) for i, c in enumerate(g)) % 10) % 10)
    d = S.parse_datamatrix("01" + g + "17281200" + "10A1" + S.GS + "21B")
    assert d["pzn"] is None and any("04150" in p for p in d["problems"])


def test_parse_datamatrix_ifa():
    raw = "[)>" + S.RS + "06" + S.GS + "9N112914177300" + S.GS + "1TAB12" + S.GS + "D281231" + S.GS + "SXYZ" + S.RS + S.EOT
    d = S.parse_datamatrix(raw)
    assert (d["format"], d["pzn"], d["lot"], d["mhd"], d["serial"]) == ("IFA", "29141773", "AB12", date(2028, 12, 31), "XYZ")
    assert d["problems"] == []
    assert S.parse_code(raw)[0] == "datamatrix"                     # 扫码录入（R15）再用 dm_for_entry 拆


def test_parse_code_keeps_control_chars_for_datamatrix():
    assert S.parse_code("01" + GTIN + "17281200" + "10AB1" + S.GS + "21X")[0] == "datamatrix"


def test_visible():
    assert S.visible("a" + S.GS + "b" + S.RS + S.EOT + "\x07") == "a⟨GS⟩b⟨RS⟩⟨EOT⟩⟨0x07⟩"


def test_analyze_scan_texts():
    import lot_scan_gui as G
    out = G.analyze_scan("01" + GTIN + "17281200" + "10AB12345" + S.GS + "21SER123456", True)
    shown = "\n".join(t for t, _, _ in out)
    copied = "\n".join(c for _, _, c in out)
    assert "PZN：29141773" in shown and "SER123456" in shown and "✓ 能读二维码" in shown
    assert "SER123456" not in copied and "*****3456" in copied        # 复制时序列号只留后 4 位
    out = G.analyze_scan("ß29141773", False)
    shown = "\n".join(t for t, _, _ in out)
    assert "键盘布局" in shown and "没有回车" in shown


# ---------------------------------------------------------------- 扫码录入二期：DataMatrix（R15）
DM = "01" + GTIN + "17281200" + "10AB12345" + S.GS + "21SER123456"


def test_looks_like_dm():
    assert S.looks_like_dm(DM) == ("", DM)
    assert S.looks_like_dm("5" + DM) == ("5", DM)                      # 数量格里原有 5，后面扫进二维码
    assert S.looks_like_dm("]d2" + DM + "\r\n") == ("", "]d2" + DM)
    assert S.looks_like_dm("21XYZ" + S.GS + "10L1") == ("", "21XYZ" + S.GS + "10L1")  # 21 在前也认
    ifa = "[)>" + S.RS + "06" + S.GS + "9N112914177300"
    assert S.looks_like_dm("3" + ifa) == ("3", ifa)
    # 手敲的批次 / 数量 / MHD 不误认：批次最长 20 位，01 + 14 位数字的批次不超过 16 位
    for t in ("", "12", "AB12345", "0112345678901234", "05.2028", "-29141773"):
        assert S.looks_like_dm(t) is None, t


def test_dm_for_entry():
    dm, err = S.dm_for_entry(DM)
    assert not err and (dm["pzn"], dm["lot"], dm["serial"]) == ("29141773", "AB12345", "SER123456")
    dm, err = S.dm_for_entry("01" + GTIN + "1728120010AB2121X")   # 没 GS 且拆法不唯一 → 交界面认 / 选（R21）
    assert not err and dm["lot"] is None and len(dm["candidates"]) == 2
    # 实测 Concor 第 3 盒（2026-12-18，序列号已换）：GS 错位 + 序列号里碰巧有 21
    dm, err = S.dm_for_entry("01" + GTIN + "17271231" + "10" + S.GS + "G01T792140003217348")
    assert not err and dm["candidates"] == [("G01T79", "40003217348"), ("G01T792140003", "7348")]
    dm, err = S.dm_for_entry("01" + GTIN + "17281200" + "21SER987")   # 缺批次照旧拒绝
    assert dm is None and "一维" in err
    dm, err = S.dm_for_entry("01" + GTIN + "1728120010AB1234521SER123456")   # 没 GS 但唯一拆法（R19）
    assert not err and (dm["lot"], dm["serial"]) == ("AB12345", "SER123456") and dm["warnings"]
    assert S.serial_key("29141773", "SER1") == "29141773/SER1" and S.serial_key("29141773", None) is None


def test_serial_blocks_same_box(sess, tmp_path):
    m = _mid(sess, "29141773", vendor=0)
    k1, k2 = S.serial_key("29141773", "S1"), S.serial_key("29141773", "S2")
    assert not sess.add(m, "AB123", "05.28", "3", serial=k1)[1]
    assert sess.find_serial(k1) == (m, "AB123") and sess.find_serial(k2) is None
    _, err = sess.add(m, "AB123", "05.28", "1", serial=k1)                 # 同一盒再扫 → 拒，不累加
    assert err and "扫过" in err and sess.total(m) == 3
    assert not sess.add(m, "AB123", "", "2", serial=k2)[1]                 # 同批次另一盒 → 累加
    assert sess.record(m)["lots"][0]["serials"] == [k1, k2] and sess.total(m) == 5
    assert not sess.add(m, "CD456", "05.28", "1")[1]                       # 手敲的没有序列号
    assert "serials" not in sess.record(m)["lots"][1]
    assert not sess.edit(m, 0, "AB124", "05.28", "5")[1]                   # 改批次不丢序列号
    assert sess.find_serial(k1) == (m, "AB124")
    sess.undo(); sess.undo(); sess.undo()                                  # 撤销到只录了第一盒
    assert sess.find_serial(k2) is None and sess.find_serial(k1) == (m, "AB123")
    sess.delete(m, 0)                                                      # 删批次 → 这一盒可以重录
    assert sess.find_serial(k1) is None
    # 存盘后续录：序列号还在；出表不带序列号
    sess.add(m, "AB123", "05.28", "1", serial=k1)
    s2 = S.ScanSession(sess.export_path, sess.state_dir)
    s2.resume()
    assert s2.find_serial(k1) == (m, "AB123")
    blk = next(b for b in s2.blocks() if b["move_id"] == m)
    assert blk["entries"] == [(1, "AB123", date(2028, 5, 31), 1.0)]
