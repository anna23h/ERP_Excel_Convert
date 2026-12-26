"""订单池（order_pool.py）的 Excel 产出，纯写表（erp-private#11）。

内部：分单（待发明细 + 需补订）、问题清单（有问题才出）。
给客户，一件事一份：补订确认、未发订单、重复订单确认、寄出反馈。给客户的不体现调拨、库存数和替代 PZN。
"""
import os
import re
from collections import OrderedDict
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from common import xlsx as X
from direct_ship import direct_ship as D

CANCEL_HEAD = "还要发吗"
READY, MOVE, WAIT, ORDER = "可直接发", "待调拨", "已订等货", "需补订"
STATES = (READY, MOVE, WAIT, ORDER)
#: 给客户看的状态：调拨是内部动作，不体现
CLIENT_STATE = {READY: "备货够，待发", MOVE: "备货够，待发", WAIT: "已订，等货", ORDER: "需补订"}
FILLS = {READY: "E2EFDA", MOVE: "FFF2CC", WAIT: "FCE4D6", ORDER: "F8CBAD"}

_LINE = Border(*[Side(style="thin", color="BFBFBF")] * 4)
_HEAD = PatternFill("solid", fgColor="D9E1F2")
_FILL_IN = PatternFill("solid", fgColor="FFF2CC")


def _sheet(wb, title, heads, rows, widths, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append(heads)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.border = _LINE
            if c.row == 1:
                c.font, c.fill = Font(bold=True), _HEAD
                c.alignment = Alignment(wrap_text=True, vertical="center")
            elif isinstance(c.value, str):
                c.number_format = "@"            # 订单号 / PZN 不许变数字
    for i, w in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def _color(cell, state):
    cell.fill = PatternFill("solid", fgColor=FILLS[state])


def _fill_col(ws, *cols):
    for row in ws.iter_rows(min_row=2):
        for c in cols:
            row[c].fill = _FILL_IN


def _days(l, today):
    return (today - date.fromisoformat(l["time"][:10])).days if l["time"] else None


def sheet_label(source):
    """发货表文件名 → 客户认得的叫法：「12.26德国IH发货表.xlsx」→「12.26」；认不出就用文件名。"""
    m = re.match(r"\s*(\d{1,2}\.\d{1,2})(?!\d)", source or "")
    return m[1] if m else os.path.splitext(source or "")[0]


# --------------------------------------------------------------------------
# 内部
# --------------------------------------------------------------------------
def write_plan(path, opened, restock, today):
    wb = Workbook()
    ls = sorted(opened, key=lambda l: STATES.index(l["state"]))              # 稳定排序：同状态仍按下单时间
    ws = _sheet(wb, "待发明细", ["状态", "运单号", "订单号", "商品码（表上）", "按哪个 PZN 发", "品名", "件数", "下单时间",
                              "已等（天）", "来自哪张表"],
                [[l["state"], l["track"], l["order"], l["code"], l["use"] or "", l["name"], l["qty"], l["time"],
                  _days(l, today), l["sheet"]] for l in ls], (12, 20, 22, 18, 14, 64, 7, 20, 10, 34), first=True)
    for row, l in zip(ws.iter_rows(min_row=2), ls):
        _color(row[0], l["state"])
    _sheet(wb, "需补订", ["商品码", "品名", "未发订单", "未发件数", "主单余量", "还要补订（件）"],
           [[r["code"], r["name"], r["orders"], r["qty"], D.fmt_q(r["left"]), D.fmt_q(r["more"])] for r in restock],
           (19, 64, 10, 10, 10, 14))
    wb.save(path)


def write_issues(path, held, restock, opened, others):
    """内部问题清单，只写有内容的页。held: order_pool.held_rows；others: [str]。都没有就不写，返回 False。"""
    pages = []
    if held:
        rows = []
        for h in held:
            for s in h["ships"]:
                rows.append(["以前已寄出", s.get("source") or "", s.get("row"), h["order"], s["track"], s["code"], h["name"],
                             s["qty"], s["date"]])
            rows.append(["客户又发来，没进待发", h["sheet"], h.get("row"), h["order"], h["track"], h["code"], h["name"],
                         h["qty"], h["time"]])
        pages.append(("重复订单", ["情况", "来源表", "表中行号", "订单号", "运单号", "PZN", "品名", "件数", "寄出日 / 下单时间"],
                      rows, (24, 40, 10, 22, 20, 18, 60, 7, 20)))
    if restock:
        pages.append(("需补订产品", ["商品码", "品名", "未发订单", "未发件数", "主单余量", "需补订件数"],
                      [[r["code"], r["name"], r["orders"], r["qty"], D.fmt_q(r["left"]), D.fmt_q(r["more"])] for r in restock],
                      (19, 64, 10, 10, 10, 12)))
        pages.append(("需补订订单", ["订单号", "运单号", "商品码", "品名", "件数", "下单时间", "来源表", "表中行号"],
                      [[l["order"], l["track"], l["code"], l["name"], l["qty"], l["time"], l["sheet"], l.get("row")]
                       for l in opened if l["state"] == ORDER], (22, 20, 18, 64, 7, 20, 40, 10)))
    if others:
        pages.append(("其他", ["问题"], [[o] for o in others], (120,)))
    if not pages:
        return False
    wb = Workbook()
    for i, (title, heads, rows, widths) in enumerate(pages):
        _sheet(wb, title, heads, rows, widths, first=i == 0)
    wb.save(path)
    return True


# --------------------------------------------------------------------------
# 给客户
# --------------------------------------------------------------------------
def write_confirm(path, restock):
    wb = Workbook()
    ws = _sheet(wb, "补订确认", ["商品码", "品名", "未发订单", "未发件数", "已登记备货余量", "还要补订（件）", "确认补订件数", "备注（客户填）"],
                [[r["code"], r["name"], r["orders"], r["qty"], D.fmt_q(r["left"]), D.fmt_q(r["more"]), None, None]
                 for r in restock], (19, 46, 10, 10, 12, 12, 12, 28), first=True)
    _fill_col(ws, 6, 7)
    wb.save(path)


def write_open_orders(path, opened):
    order = {CLIENT_STATE[s]: i for i, s in enumerate((ORDER, WAIT, READY))}
    ls = sorted(opened, key=lambda l: (order[CLIENT_STATE[l["state"]]], l["code"], l["time"] or "9999"))
    wb = Workbook()
    ws = _sheet(wb, "全部未发订单", ["状态", "商品码", "品名", "下单时间", "订单号", "运单号", "件数", f"{CANCEL_HEAD}（不发请写：取消）"],
                [[CLIENT_STATE[l["state"]], l["code"], l["name"], l["time"], l["order"], l["track"], l["qty"], None] for l in ls],
                (15, 19, 64, 20, 22, 20, 7, 28), first=True)
    for row, l in zip(ws.iter_rows(min_row=2), ls):
        _color(row[0], l["state"] if l["state"] != MOVE else READY)
    _fill_col(ws, 7)
    wb.save(path)


def _client_book(path, title, heads, rows, widths, left, fill=None):
    """给客户的单页表，版式同拣货表+面单（15 号字、A4 横向一页宽）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(heads)
    for r in rows:
        ws.append(r)
    X.style_sheet(ws, len(heads), left_cols=left, small_cols={"产品名"}, widths=dict(zip(heads, widths)))
    if fill:
        for row in ws.iter_rows(min_row=2):
            row[heads.index(fill)].fill = X.PRINT_HL
    ws.freeze_panes = "A2"
    X.apply_print(ws, landscape=True, fit_width=True, narrow=True)
    wb.save(path)


REPEAT_FILL = "是否需要再寄（请填写）"


def write_repeats(path, held):
    """重复订单确认：一次重复一行。第一次 = 已寄出的那次。"""
    rows = []
    for h in held:
        s = h["ships"][0]
        rows.append([h["order"], h["name"], h["qty"], sheet_label(h["first_sheet"]), s["track"] or h["first_track"],
                     h["first_code"], "已寄出", sheet_label(h["sheet"]), h["track"], h["code"], None])
    _client_book(path, "重复订单", ["订单号", "产品名", "数量", "第一次发货表", "第一次运单号", "第一次 PZN", "寄出情况", "第二次发货表",
                                 "第二次运单号", "第二次 PZN", REPEAT_FILL],
                 rows, (28, 44, 8, 18, 24, 18, 14, 18, 24, 18, 30), {"订单号", "产品名"}, REPEAT_FILL)


def write_feedback(path, rows):
    """当天寄出反馈。rows: [dict(order, track, name, code, qty)]，code = 客户表上的 PZN。"""
    by = OrderedDict()
    for r in sorted(rows, key=lambda r: (r["track"], r["order"], r["code"])):
        by.setdefault((r["track"], r["order"]), []).append(r)
    _client_book(path, "寄出", ["订单号", "运单号", "产品名", "PZN", "数量"],
                 [[r["order"], r["track"], r["name"], r["code"], r["qty"]] for ls in by.values() for r in ls],
                 (30, 26, 60, 22, 8), {"订单号", "运单号", "产品名", "PZN"})
