"""扫码挑包裹 的单测（数据都是编的）。网页里的扫码行为要在浏览器里测，见 扫码/README.md 九。"""
import json
import os
import re
import sys
from datetime import date

import pytest
from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pick_out as P  # noqa: E402

DAY = date(2026, 1, 2)
HEAD = ["订单号", "客户姓名", "快递单号", "商品PNZ码", "商品名称匹配", "销售数量"]


def c(n, prefix="ABYY", width=11):
    return f"{prefix}{n:0{width}d}"


def book(path, rows, head=HEAD, title=None):
    wb = Workbook()
    ws = wb.active
    if title:
        ws.append([title])
        ws.append([])
    ws.append(head)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return str(path)


def line(n, pzn="11111111", name="品A", qty=1, **kw):
    return [f"ORD{n}", "张三", c(n, **kw), pzn, name, qty]


@pytest.fixture
def files(tmp_path):
    whole = book(tmp_path / "发货.xlsx", [line(i) for i in range(1, 6)])
    pull = book(tmp_path / "待拣出.xlsx", [["1", " " + c(1) + " ", "PZN-1111111", "品A", 1]],
                head=["序号", "运单号", "PZN", "产品名", "数量"], title="说明一行")
    return pull, whole


def embedded(path):
    html = open(path, encoding="utf-8").read()
    return html, json.loads(re.search(r"^const DATA = (\{.*\});$", html, re.M)[1])


def go(files, tmp_path, **kw):
    kw.setdefault("label", "客户K")
    return P.run([files[0]], [files[1]], outdir=str(tmp_path / "o"), today=DAY, **kw)


def test_split_filename_and_no_personal_data(files, tmp_path):
    path, _, warn = go(files, tmp_path, word="问题包裹")
    assert os.path.basename(path) == "扫码挑包裹_客户K_20260102.html"
    html, d = embedded(path)
    assert d["cancel"] == [[c(1), "01111111", "品A", 1]]          # 空格去掉、PZN 去前缀补到 8 位
    assert [r[0] for r in d["normal"]] == [c(i) for i in range(2, 6)]
    assert d["word"] == "问题包裹" and d["formats"] == [["ABYY", 11]]
    assert "张三" not in html and "ORD" not in html
    assert not re.search(r"""(?:src|href)\s*=\s*["']|https?://""", html)       # 单文件、离线
    assert len(warn) == 1 and "不一样" in warn[0]                  # PZN 和整批表不同 → 提醒


def test_whole_without_pulled_is_fine(tmp_path):
    whole = book(tmp_path / "w.xlsx", [line(2), line(3)])
    pull = book(tmp_path / "p.xlsx", [line(1)])
    _, d, warn = go((pull, whole), tmp_path)
    assert len(d["normal"]) == 2 and not warn


def test_partly_outside_whole_is_warned(files, tmp_path):
    _, d, warn = go(files, tmp_path, add=[c(99)])
    assert [r[0] for r in d["cancel"]] == [c(1), c(99)]
    assert any("不在整批" in w and c(99) in w for w in warn) and any("查不到产品" in w for w in warn)


def test_add_takes_product_from_whole_and_maybe_not_counted(files, tmp_path):
    _, d, _ = go(files, tmp_path, add=[c(2).lower()], maybe=[c(3)])
    assert d["cancel"][1] == [c(2), "11111111", "品A", 1] and d["maybe"] == [[c(3), "11111111", "品A", 1]]
    assert [r[0] for r in d["normal"]] == [c(4), c(5)]
    with pytest.raises(P.StopError, match="maybe"):
        go(files, tmp_path, maybe=[c(1)])


def test_multi_product_parcel_is_one_row(tmp_path):
    pull = book(tmp_path / "p.xlsx", [line(1), line(1, "22222222", "品B", 2)])
    whole = book(tmp_path / "w.xlsx", [line(1, "22222222", "品B", 2), line(1), line(2)])
    _, d, warn = go((pull, whole), tmp_path)
    assert d["cancel"] == [[c(1), "11111111 / 22222222", "品A × 1；品B × 2", 3]] and not warn


def test_file_name_count_mismatch_is_warned(tmp_path):
    whole = book(tmp_path / "合计发货5单.xlsx", [line(1), line(2), line(3)])
    pull = book(tmp_path / "p.xlsx", [line(1)])
    assert any("写 5 单" in w and "3 单" in w for w in go((pull, whole), tmp_path)[2])


def test_odd_length_code_is_warned(tmp_path):
    whole = book(tmp_path / "w.xlsx", [line(1), line(2), line(3, width=10)])
    pull = book(tmp_path / "p.xlsx", [line(1)])
    assert any("位数" in w and c(3, width=10) in w for w in go((pull, whole), tmp_path)[2])


@pytest.mark.parametrize("bad, msg", [
    ([["O", "x", None, "11111111", "品A", 1]], "没有运单号"),
    ([["O", "x", "看备注", "11111111", "品A", 1]], "格式认不出"),
    ([line(1, qty="两盒")], "不是数字"),
    ([line(1, qty=0)], "正整数"),
    ([], "没有一行"),
])
def test_bad_rows_stop(tmp_path, bad, msg):
    whole = book(tmp_path / "w.xlsx", [line(2)])
    with pytest.raises(P.StopError, match=msg):
        go((book(tmp_path / "p.xlsx", bad), whole), tmp_path)


def test_no_code_column_and_nothing_normal_stop(files, tmp_path):
    bad = book(tmp_path / "x.xlsx", [["1", "2"]], head=["订单号", "姓名"])
    with pytest.raises(P.StopError, match="找不到运单号列"):
        go((bad, files[1]), tmp_path)
    with pytest.raises(P.StopError, match="一单不剩"):
        go((files[0], files[0]), tmp_path)


def test_same_name_other_batch_not_overwritten(files, tmp_path):
    path, *_ = go(files, tmp_path)
    go(files, tmp_path, add=[c(2)])                               # 补单：旧的都还在，可以覆盖
    other = book(tmp_path / "p2.xlsx", [line(4)])
    with pytest.raises(P.StopError, match="--label"):
        go((other, files[1]), tmp_path)
    assert len(embedded(path)[1]["cancel"]) == 2
    go((other, files[1]), tmp_path, replace=True)
    assert [r[0] for r in embedded(path)[1]["cancel"]] == [c(4)]


def test_data_cannot_break_out_of_script(tmp_path):
    pull = book(tmp_path / "p.xlsx", [line(1, name="</script><b>")])
    whole = book(tmp_path / "w.xlsx", [line(2)])
    path, *_ = go((pull, whole), tmp_path)
    html, d = embedded(path)
    assert html.count("</script>") == 1 and d["cancel"][0][2] == "</script><b>"


def test_exit_codes(files, tmp_path, capsys):
    args = [files[0], "--all", files[1], "--label", "K", "-o", str(tmp_path / "o")]
    assert P.main(args) == 0 and "要拿出 1 单；正常 4 单" in capsys.readouterr().out
    assert P.main([files[0], "--all", files[0], "--label", "K"]) == 2
    assert P.main([str(tmp_path / "没有.xlsx"), "--all", files[1], "--label", "K"]) == 1
