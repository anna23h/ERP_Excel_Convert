#!/usr/bin/env python3
"""天猫 ECMS 退货入库：一次点货完成核对 + 批次 / 效期，外加退款 credit。（ISSUES: [退货入库] A / B）

三步，一个入口三个子命令，**全程不连 Odoo**（2026-12-07 用户定：同事离线用）：

  sheet  天猫「异常拦截」按退货批次导出 VoAbnormalOrderExport*.xlsx（可多份，一行一个订单产品）--start N
         → 同一「大包号」并为一批，批间按记录创建时间升序编号 汇总N、N+1 …
         → 每批：汇总N.xlsx（SCP / LP / SKU / 品名 / 数量；隐藏页 `_应收` 给扫码点货读）
                 + 汇总N_Credit导入.xlsx（out_refund 草稿：订单原 SKU × 订单数量，单价 = 订单金额 ÷ 数量）
                 [--with-sheet] + 点货表_汇总N.xlsx（一个产品一行，按 LP 排；后备，扫码枪坏了时手填）
  ——默认（[退货入库] C，2026-12-19）点货走 return_scan.py 扫码窗口，窗口里直接出下面 po / lot 两步的同样产出；
    下面两个子命令是 Excel 点货表的后备路线。
  po     填好的 点货表_汇总N.xlsx（可多份）
         → 差异清单_汇总N.xlsx（包裹没到 / 少收 / 多收 / 多出产品 / 不可售）
         → 汇总N_PO导入.xlsx（按实收可售件数新建退货 PO；产品按 SKU 文本认，税由 Odoo 自动带出）
  lot    Odoo 入库单导出（lot_entry 同一导出模板）+ 填好的 点货表（可多份）
         → Lot_Import_*.xlsx + Lot_Check_*.xlsx（复用 lot_entry 的校验与导入格式）

套件 → 基础品用程序旁的 `套件对照表.csv`（vo_orders/export_kits.py 导出，VOTool 同一份）；`--kits` 可指定。

用户定（2026-11-27）：PO 按实收建；不可售不入库（不进 PO，进差异清单）；点货表在仓库电脑上直接填；
包裹按 LP 号排；汇总表照旧单独出。（2026-12-07）credit 按订单全额、与点货无关；只认 Order 导出；离线
（不再查「汇总号已被占用」、产品是否归档 / 进项税——起始号由使用者负责，产品问题在 Odoo 导入时会报）。

退出码：0 成功；1 输入 / 用法错误；2 护栏停下（不出表，原因打印在终端）。
"""
import argparse
import os
import re
import sys
from collections import OrderedDict, defaultdict
from datetime import date, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8")

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.worksheet.datavalidation import DataValidation  # noqa: E402

from common.xlsx import unique_path  # noqa: E402

from common import kits as KF  # noqa: E402
from common.errors import StopError  # noqa: E402


def _load_lot_entry():
    """按文件路径载入 lot_entry/lot_entry.py。

    `lot_entry/` 不是包，它自己的测试把该目录塞进 sys.path 后 `import lot_entry` 拿到的是模块本身，
    同一 pytest 进程里 `from lot_entry import lot_entry` 就会失败，所以不走包导入。
    """
    import importlib.util
    name = "_return_intake_lot_entry"
    if name in sys.modules:
        return sys.modules[name]
    path = os.path.join(ROOT, "lot_entry", "lot_entry.py")
    if not os.path.isfile(path):                 # 打包 exe 里没有源文件，走普通导入
        from lot_entry import lot_entry
        return lot_entry
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


L = _load_lot_entry()

# ---------------------------------------------------------------- 常量
EXPORT_COLS = ("退货申请批次号", "履约单号", "店铺订单号", "物流LP单号", "大包号", "异常拦截状态",
               "SKU ID", "标题", "商品数量", "商品单价", "订单金额")
TIME_COLS = ("记录创建时间", "异常拦截时间")   # 批次时间：前者与旧 Batch 导出的「退货申请时间」同一天，没有再用后者
STATUS_OK = "已出库"

#: 以下 Odoo id 来自以往退货 PO / credit（P12693、RINV/2026/12/0002 等，2026-12-07 只读查实），离线写死。
VENDOR_ID = 2092            # 退货 PO 供应商 = credit 客户（res.partner）
FISCAL_POS_ID = 3           # Geschäftspartner Ausland (Nicht-EU)
JOURNAL_ID = 1              # Customer Invoices
CREDIT_ACCOUNT_ID = 1138    # 8120 Steuerfreie Umsätze § 4 Nr. 1a UStG
CREDIT_TAX_ID = 7           # Steuerfreie Ausfuhr (§4 Nr. 1a UStG)
#: PO：产品按 SKU 文本匹配，不写税——Odoo 按财政位置自动带出 19% / 7% EUSt（2026-12-06 用户实测 P12792）。
PO_COLS = ["partner_id/.id", "partner_ref", "fiscal_position_id/.id", "order_line/product_id",
           "order_line/product_qty", "order_line/price_unit"]
#: credit：行描述不写，Odoo 按产品生成「[SKU] 品名」；科目、税显式给（导入不跑产品 onchange）。
CREDIT_COLS = ["move_type", "partner_id/.id", "journal_id/.id", "fiscal_position_id/.id", "payment_reference",
               "narration", "invoice_line_ids/product_id", "invoice_line_ids/quantity",
               "invoice_line_ids/price_unit", "invoice_line_ids/tax_ids/.id", "invoice_line_ids/account_id/.id"]

META_SHEET = "_meta"
META_KIND = "return_intake_v2"      # v2：隐藏列存 SKU（v1 存 Odoo 产品 id，离线版读不了）
#: 汇总N.xlsx 里给扫码点货读的隐藏页（[退货入库] C）：一个产品一行，点货口径（套件已折成基础品）
SUMMARY_KIND = "return_intake_summary_v1"
DUE_SHEET = "_应收"
DUE_COLS = ["LP", "SCP", "SKU", "PZN", "品名", "应收"]
SHEET = "点货"
ARRIVED, MISSING = "到", "未到"      # 由实收推出：包裹所有行实收 0 = 未到

# 点货表列（1 起）
(C_LP, C_SCP, C_SKU, C_PZN, C_NAME, C_SOLL, C_YES, C_NO, C_GOT, C_BAD, C_LOT, C_MHD, C_NOTE) = range(1, 14)
HEADS = ["LP单号", "SCP单号", "SKU", "PZN", "品名", "应收", "到", "未到", "实收", "不可售", "批次", "MHD", "备注"]
WIDTHS = [20, 18, 26, 11, 52, 6, 5, 5, 7, 7, 16, 11, 24]
#: 「到」「未到」两列是勾选列（用户 2026-11-27：下拉步骤多）：填 1 显示 ✓；Excel 365 也可把这两列
#: 「插入 → 复选框」变成可点的框（存 TRUE/FALSE），两种都认。
ROW_H = 20                        # 点货表行高（用户 2026-11-27）
CHECK_FMT = '"✓";"✓";""'

TECH = ["_type", "sku", "lp", "scp"]   # 隐藏列：P = 应收产品行，END = 表尾；操作员插的行为空
C_TECH0 = 15                      # O 起（N 留空作隔）

F_HEAD = PatternFill("solid", fgColor="1F3864")
F_BAD = PatternFill("solid", fgColor="F8CBAD")
F_WARN = PatternFill("solid", fgColor="FFE699")
THIN = Side(style="thin", color="A6A6A6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


class InputError(Exception):
    """输入文件 / 参数不对 → 退出码 1。"""


def say(*a):
    print(*a, flush=True)


def out_dir(dest=None):
    d = dest or os.path.join(ROOT, "output", date.today().strftime("%Y%m%d"))
    os.makedirs(d, exist_ok=True)
    return d


def digits(s):
    return re.sub(r"\D", "", str(s or ""))


def norm_pzn(s):
    """PZN 比较口径：只留数字、补足 8 位（Excel 会把 01234567 存成 1234567）。不是 7–8 位返回 ""。"""
    d = digits(s)
    return d.zfill(8) if 7 <= len(d) <= 8 else ""


def pzn_of(sku):
    """SKU 里嵌的 PZN（如 LaRochePosay_02205479x2 → 02205479）；只认 7–8 位数字段，认不出返回 ""。"""
    found = [norm_pzn(m) for m in re.findall(r"(?<!\d)\d{7,8}(?!\d)", sku or "")]
    return found[0] if len(set(found)) == 1 else ""


def fmt_q(q):
    return int(q) if isinstance(q, float) and q.is_integer() else q


# ---------------------------------------------------------------- 1. 读退货导出
_CN_TIME = re.compile(r"(\d{4})/(\d{1,2})/(\d{1,2})\s*(上午|下午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?")


def _to_dt(v):
    """导出里的时间：datetime / `2026-11-18 00:10:01` / `2026/11/18 上午12:07`（12 小时制）。"""
    if isinstance(v, datetime):
        return v
    t = str(v or "").strip()
    try:
        return datetime.strptime(t[:19], "%Y-%m-%d %H:%M:%S")
    except ValueError:
        pass
    m = _CN_TIME.fullmatch(t)
    if not m:
        raise InputError(f"时间 {t!r} 认不出")
    y, mo, d, ap, h, mi, sec = m.groups()
    h = int(h)
    if ap == "上午" and h == 12:
        h = 0
    elif ap == "下午" and h < 12:
        h += 12
    return datetime(int(y), int(mo), int(d), h, int(mi), int(sec or 0))


def _money(v, what):
    """`EUR 17.39` / 17.39 → 17.39；不是欧元停下。"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    t = str(v or "").strip()
    m = re.fullmatch(r"(?:EUR|€)?\s*(-?[\d,]*\.?\d+)", t)
    if not m:
        raise InputError(f"{what} {t!r} 不是欧元金额")
    return float(m.group(1).replace(",", ""))


def read_exports(paths):
    """→ [batch]，batch = {bag, time, batch_nos, orders:[order]}，按批次时间升序。

    order = {scp, lp, shop_order, status, batch_no, time, lines:[line]}；
    line = {sku, title, qty, unit, amount}（导出一行一个订单产品）。同一大包号的多份导出并为一批。
    """
    bags = OrderedDict()
    orders = {}
    seen = {}
    for p in paths:
        fn = os.path.basename(p)
        wb = load_workbook(p)
        ws = wb.worksheets[0]
        rows = [r for r in ws.iter_rows(values_only=True) if any(c not in (None, "") for c in r)]
        if not rows:
            raise InputError(f"{fn} 是空表")
        head = [str(h).strip() if h is not None else "" for h in rows[0]]
        if "系统履约单号" in head and "SKU ID" not in head:
            raise InputError(f"{fn} 是旧的退货批次导出（VoAbnormalBatchExport），没有 SKU 和单价——"
                             f"请在天猫后台按退货申请批次导出订单明细（VoAbnormalOrderExport）")
        miss = [c for c in EXPORT_COLS if c not in head]
        tcol = next((c for c in TIME_COLS if c in head), None)
        if miss or not tcol:
            miss += [] if tcol else ["/".join(TIME_COLS)]
            raise InputError(f"{fn} 不像异常拦截订单导出（VoAbnormalOrderExport），缺列：{', '.join(miss)}")
        ix = {c: head.index(c) for c in EXPORT_COLS + (tcol,)}
        for k, r in enumerate(rows[1:], start=2):
            g = lambda c: r[ix[c]]
            where = f"{fn} 第 {k} 行"
            scp = str(g("履约单号") or "").strip()
            if not re.fullmatch(r"SCP\d+", scp):
                raise InputError(f"{where}：履约单号 {scp!r} 不是 SCP 单号")
            bag, bno = str(g("大包号") or "").strip(), str(g("退货申请批次号") or "").strip()
            if not bag or not bno:
                raise InputError(f"{where}：{scp} 没有大包号 / 退货申请批次号——还没申请退货的单不能入库")
            sku = str(g("SKU ID") or "").strip()
            if not sku:
                raise InputError(f"{where}：{scp} 没有 SKU ID")
            qty = L.num(g("商品数量"))
            if not qty or qty <= 0:
                raise InputError(f"{where}：{scp} 商品数量 {g('商品数量')!r} 不对")
            key = (scp, sku)
            if key in seen:
                raise StopError(f"{scp} / {sku} 在导出里出现两次（{seen[key]} / {where}）——同一份导出给了两遍？")
            seen[key] = where
            line = {"sku": sku, "title": re.sub(r"\s+", " ", str(g("标题") or "")).strip(), "qty": qty,
                    "unit": _money(g("商品单价"), f"{where} 商品单价"),
                    "amount": _money(g("订单金额"), f"{where} 订单金额")}
            o = orders.get(scp)
            if o is None:
                o = orders[scp] = {"scp": scp, "lp": str(g("物流LP单号") or "").strip(),
                                   "shop_order": str(g("店铺订单号") or "").strip(),
                                   "status": str(g("异常拦截状态") or "").strip(), "batch_no": bno,
                                   "time": _to_dt(g(tcol)), "bag": bag, "lines": []}
                bags.setdefault(bag, []).append(o)
            elif o["bag"] != bag:
                raise StopError(f"{scp} 一部分产品在大包 {o['bag']}、一部分在 {bag}，请人工处理")
            o["lines"].append(line)
    batches = []
    for bag, os_ in bags.items():
        batches.append({"bag": bag, "orders": sorted(os_, key=lambda o: o["time"]),
                        "time": min(o["time"] for o in os_),
                        "batch_nos": sorted({o["batch_no"] for o in os_})})
    batches.sort(key=lambda b: b["time"])
    return batches


# ---------------------------------------------------------------- 2. 套件对照表（离线）
def find_kits(path=None):
    """→ 对照表路径或 None。给了 path 就用它；否则程序旁 / 仓库根（同 VOTool），再看 output/。"""
    if path:
        if not os.path.isfile(path):
            raise InputError(f"套件对照表 {path} 不存在")
        return path
    return KF.find_kits_file(KF.kits_file_dirs() + [os.path.join(ROOT, "output")])


def load_kits(path=None, required=True, skus=None):
    """→ (kits={套件 SKU: (基础品 SKU, 系数)}, known=表里全部 SKU, 说明行)。给了 skus 则 kits 只留其中的套件。"""
    p = find_kits(path)
    if not p:
        if required:
            raise InputError(f"找不到 {KF.KITS_FILE}（放在程序旁，或用 --kits 指定）——套件要靠它折回基础品，"
                             f"请找 Anna 要一份")
        return {}, set(), f"没有 {KF.KITS_FILE}，多出产品只按点货表里的 SKU 认 PZN"
    try:
        kits, info, _, known = KF.load_kits(p, skus)
    except ValueError as e:
        raise InputError(str(e))
    return kits, known, "套件映射用" + info


def base_of(kits, sku, qty):
    """订单行 → (基础品 SKU, 实物件数, 套件说明)。"""
    if sku not in kits:
        return sku, qty, ""
    b, f = kits[sku]
    return b, qty * f, f"订单为套件 {sku} ×{fmt_q(qty)}"


def assemble(batch, kits):
    """一批 → parcels：[{lp, scp, shop_order, status, items:[item]}]，按 LP 排。

    items 是点货口径（基础品，同包同品合并）：{sku, pzn, name, soll, notes}。
    """
    parcels = []
    for o in batch["orders"]:
        items = OrderedDict()
        for ln in o["lines"]:
            b, n, note = base_of(kits, ln["sku"], ln["qty"])
            it = items.setdefault(b, {"sku": b, "pzn": pzn_of(b), "name": ln["title"], "soll": 0, "notes": []})
            it["soll"] += n
            if note:
                it["notes"].append(note)
        parcels.append(dict(o, items=list(items.values())))
    parcels.sort(key=lambda p: p["lp"])
    return parcels


def vendor_ref(n, batch):
    t = batch["time"]
    return f"汇总{n}   {len(batch['orders'])}单ECMS退货包裹{t.year}年{t.month:02d}月{t.day:02d}日"


def credit_ref(n, batch):
    return f"汇总{n} ECMS退货包裹 {batch['time']:%d.%m.%Y} {len(batch['orders'])}单"


# ---------------------------------------------------------------- 3. 写汇总表 / 点货表 / credit
def _write_meta(wb, kind, n, batch):
    meta = wb.create_sheet(META_SHEET)
    for k, v in (("kind", kind), ("n", n), ("vendor_ref", vendor_ref(n, batch)), ("bag", batch["bag"]),
                 ("batch_nos", ",".join(batch["batch_nos"])), ("orders", len(batch["orders"])),
                 ("made", date.today().isoformat())):
        meta.append([k, v])
    meta.sheet_state = "hidden"


def write_summary(path, n, batch, parcels=None):
    """汇总表（给人看）；给了 parcels 就另写隐藏页 `_应收` + `_meta`，扫码点货读它（[退货入库] C）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = f"汇总{n}"
    ws.append(["SCP单号", "LP单号", "SKU", "产品名称", "数量"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(horizontal="center")
    tot = 0
    for o in batch["orders"]:
        for ln in o["lines"]:
            ws.append([o["scp"], o["lp"], ln["sku"], ln["title"], fmt_q(ln["qty"])])
            tot += ln["qty"]
    ws.append(["合计", f"{len(batch['orders'])} 单", None, None, fmt_q(tot)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDE", (18, 20, 28, 60, 7)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    if parcels is not None:
        due = wb.create_sheet(DUE_SHEET)
        due.append(DUE_COLS)
        for pc in parcels:
            for it in pc["items"]:
                name = it["name"] + (f"（{'；'.join(it['notes'])}）" if it["notes"] else "")
                due.append([pc["lp"], pc["scp"], it["sku"], it["pzn"], name, it["soll"]])
        due.sheet_state = "hidden"
        _write_meta(wb, SUMMARY_KIND, n, batch)
    wb.save(path)
    return tot


def read_summary(path):
    """汇总N.xlsx → (meta, parcels)，parcels = [{lp, scp, items:[{sku, pzn, name, soll}]}]，按 LP 排（同点货表）。"""
    fn = os.path.basename(path)
    try:
        wb = load_workbook(path, read_only=True)
    except Exception as e:  # noqa: BLE001  不是 xlsx / 被占用
        raise InputError(f"{fn} 打不开：{e}")
    try:
        if META_SHEET not in wb.sheetnames or DUE_SHEET not in wb.sheetnames:
            raise InputError(f"{fn} 不是本工具新生成的汇总表（没有给扫码用的应收清单）——"
                             f"请用新版重新跑第 ① 步，或改用 Excel 点货表")
        meta = {r[0]: r[1] for r in wb[META_SHEET].iter_rows(values_only=True) if r and r[0]}
        if meta.get("kind") != SUMMARY_KIND:
            raise InputError(f"{fn} 不是本工具生成的汇总表")
        parcels = OrderedDict()
        rows = list(wb[DUE_SHEET].iter_rows(values_only=True))
    finally:
        wb.close()
    for r in rows[1:]:
        if not r or not r[0]:
            continue
        lp, scp, sku, pzn, name, soll = (list(r) + [None] * 6)[:6]
        pc = parcels.setdefault(str(lp).strip(), {"lp": str(lp).strip(), "scp": _txt(scp), "items": []})
        pc["items"].append({"sku": _txt(sku), "pzn": _txt(pzn), "name": _txt(name), "soll": L.num(soll) or 0})
    return meta, list(parcels.values())


def credit_lines(batch):
    """→ [(scp, lp, sku, title, qty, 商品单价, 订单金额, credit 单价, 警告)]，一行一个订单产品。

    单价 = 订单金额 ÷ 数量（历史 credit 口径，不是 SO 单价）；除不尽到分、或与导出「商品单价」不同就警告。
    """
    out = []
    for o in batch["orders"]:
        for ln in o["lines"]:
            unit = round(ln["amount"] / ln["qty"], 2)
            warn = []
            if abs(unit * ln["qty"] - ln["amount"]) > 0.005:
                warn.append(f"订单金额 {ln['amount']:.2f} ÷ {fmt_q(ln['qty'])} 除不尽，行合计差 "
                            f"{unit * ln['qty'] - ln['amount']:+.2f}，在 Odoo 里手改")
            if abs(unit - ln["unit"]) > 0.005:
                warn.append(f"导出商品单价 {ln['unit']:.2f} ≠ 订单金额 ÷ 数量 {unit:.2f}（按后者）")
            out.append((o["scp"], o["lp"], ln["sku"], ln["title"], fmt_q(ln["qty"]), ln["unit"], ln["amount"],
                        unit, "；".join(warn)))
    return out


def write_credit(path, n, batch):
    """汇总N_Credit导入.xlsx：account.move 导入（技术名表头、无 id 列 = 新建草稿 out_refund）+「核对」页。"""
    rows = credit_lines(batch)
    wb = Workbook()
    ws = wb.active
    ws.title = "account.move"
    ws.append(CREDIT_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    narration = "\n".join(o["scp"] for o in batch["orders"]) + "\n"
    for k, (scp, lp, sku, title, qty, _u, _a, unit, _w) in enumerate(rows):
        head = (["out_refund", VENDOR_ID, JOURNAL_ID, FISCAL_POS_ID, credit_ref(n, batch), narration] if k == 0
                else [None] * 6)
        ws.append(head + [sku, qty, unit, str(CREDIT_TAX_ID), CREDIT_ACCOUNT_ID])
    for col, w in zip("ABCDEFGHIJK", (11, 14, 14, 20, 36, 20, 28, 12, 12, 12, 14)):
        ws.column_dimensions[col].width = w

    chk = wb.create_sheet("核对")
    chk.append(["SCP单号", "LP单号", "SKU", "标题", "数量", "商品单价", "订单金额", "credit 单价", "行合计", "⚠"])
    for c in chk[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for scp, lp, sku, title, qty, u, a, unit, w in rows:
        chk.append([scp, lp, sku, title, qty, u, a, unit, round(unit * qty, 2), w])
        if w:
            chk.cell(chk.max_row, 10).fill = F_WARN
    amount = round(sum(r[6] for r in rows), 2)
    total = round(sum(r[7] * r[4] for r in rows), 2)
    chk.append(["合计", f"{len(batch['orders'])} 单", f"{len(rows)} 行", None, None, None, amount, None, total,
                None if abs(amount - total) < 0.005 else "credit 合计 ≠ 订单金额合计"])
    for c in chk[chk.max_row]:
        c.font = Font(bold=True)
    for r in chk.iter_rows(min_row=2, min_col=6, max_col=9):
        for c in r:
            c.number_format = "0.00"
    for col, w in zip("ABCDEFGHIJ", (18, 20, 28, 50, 6, 9, 9, 10, 9, 50)):
        chk.column_dimensions[col].width = w
    chk.freeze_panes = "A2"
    wb.save(path)
    return total, [r for r in rows if r[8]]


def write_sheet(path, n, batch, parcels):
    """一个产品一行（LP / SCP 每行都写），不加包裹头行、不涂底色（用户 2026-11-27：少噪音）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    for i, (h, w) in enumerate(zip(HEADS, WIDTHS), start=1):
        c = ws.cell(1, i, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = F_HEAD
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    for j, h in enumerate(TECH):
        c = ws.cell(1, C_TECH0 + j, h)
        ws.column_dimensions[c.column_letter].hidden = True
    ws.freeze_panes = "A2"
    dv_num = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                            error="数量要填 ≥ 0 的数字", showErrorMessage=True)
    ws.add_data_validation(dv_num)
    r = 2
    for p in parcels:
        for it in p["items"]:
            name = it["name"] + (f"（{'；'.join(it['notes'])}）" if it["notes"] else "")
            row = {C_LP: p["lp"], C_SCP: p["scp"], C_SKU: it["sku"], C_PZN: it["pzn"], C_NAME: name,
                   C_SOLL: fmt_q(it["soll"])}
            for col in range(1, len(HEADS) + 1):
                ws.cell(r, col, row.get(col)).border = BOX
            for k, v in enumerate(("P", it["sku"], p["lp"], p["scp"])):
                ws.cell(r, C_TECH0 + k, v)
            r += 1
    end = r
    ws.cell(end, C_TECH0, "END")
    dv_num.add(f"{ws.cell(2, C_GOT).coordinate}:{ws.cell(end + 200, C_BAD).coordinate}")
    for rr in range(1, end + 200):
        ws.row_dimensions[rr].height = ROW_H
    for rr in range(2, end + 200):
        for col in (C_YES, C_NO):
            c = ws.cell(rr, col)
            c.number_format = CHECK_FMT
            c.alignment = Alignment(horizontal="center")
    # 操作员插的行（第二个批次 / 多出的产品）也要是文本格式：整列预设到表尾后 200 行
    for rr in range(2, end + 200):
        for col in (C_SKU, C_PZN, C_LOT, C_MHD):
            ws.cell(rr, col).number_format = "@"

    _write_meta(wb, META_KIND, n, batch)

    help_ = wb.create_sheet("说明", 1)
    for line in SHEET_HELP:
        help_.append([line])
    help_.column_dimensions["A"].width = 110
    wb.active = 0
    wb.save(path)


SHEET_HELP = [
    "点货表怎么填（在电脑上直接填）",
    "",
    "1. 一个产品一行，按 LP 号排序；拿起包裹，Ctrl+F 搜面单上的 LP 号，找到它的产品行（一个包裹有几个产品就有几行）。",
    "2. 每一行勾「到」或「未到」（填 1 就显示 ✓；Excel 365 可选中这两列 → 插入 → 复选框，变成点一下就勾）：",
    "   - 勾「到」、件数和「应收」一样：「实收」不用填；件数不一样才填「实收」。",
    "   - 勾「未到」：这个产品没收到（整包没到就把这包每一行都勾「未到」），「实收」空着。",
    "   - 两个都没勾、也没填「实收」会报错（= 还没点）；两个都勾也会报错。",
    "3. 「不可售」填破损、拆封、过期等不能再卖的件数，这部分不入库。",
    "4. 「批次」「MHD」照包装抄。MHD 写法同入库批次录入：05.28 / 05.2028 / 31.05.2028。包装上没有批次就空着。",
    "5. 同一产品有两个批次：在它下面插一行，只填「实收」「不可售」「批次」「MHD」。",
    "6. 包裹里多出订单上没有的产品：在这个包裹的最后一行下面插一行，填「PZN」（知道 Odoo 内部参考就填「SKU」）和「实收」，"
    "有批次也填上；品名可以不填。",
    "7. 其他情况写在「备注」，会抄到差异清单。",
    "",
    "填完交回，跑 po 生成差异清单和 PO 导入表；PO 在 Odoo 确认后导出入库单，再跑 lot 生成批次导入表。",
]


def cmd_sheet(paths, start, dest=None, kits_path=None, with_sheet=False):
    """with_sheet：另出 Excel 点货表（后备，扫码枪坏了时手填；[退货入库] C 起默认不出）。"""
    if start is None or start <= 0:
        raise InputError("起始汇总号要填正整数（如 139）")
    batches = read_exports(paths)
    skus = {ln["sku"] for b in batches for o in b["orders"] for ln in o["lines"]}
    kits, known, info = load_kits(kits_path, skus=skus)
    lines = [info]
    miss = KF.kit_like_missing(skus, known)
    if miss:
        lines.append(f"⚠ {len(miss)} 个 SKU 名字像套件、对照表里没有（对照表过期？按原 SKU 点货、建 PO）："
                     + ", ".join(miss))
    dest = out_dir(dest)
    files = []
    for k, b in enumerate(batches):
        n = start + k
        parcels = assemble(b, kits)
        s = unique_path(os.path.join(dest, f"汇总{n}.xlsx"))
        tot = write_summary(s, n, b, parcels)
        files.append(s)
        if with_sheet:
            c = unique_path(os.path.join(dest, f"点货表_汇总{n}.xlsx"))
            write_sheet(c, n, b, parcels)
            files.append(c)
        cr = unique_path(os.path.join(dest, f"汇总{n}_Credit导入.xlsx"))
        amount, warns = write_credit(cr, n, b)
        files.append(cr)
        n_items = sum(len(p["items"]) for p in parcels)
        soll = sum(it["soll"] for p in parcels for it in p["items"])
        lines.append(f"汇总{n}: 大包 {b['bag']}（{', '.join(b['batch_nos'])}）{len(b['orders'])} 单 / "
                     f"{fmt_q(tot)} 件；{len(parcels)} 包 {n_items} 个产品，实物应收 {fmt_q(soll)} 件")
        lines.append(f"  credit：{credit_ref(n, b)}，{sum(len(o['lines']) for o in b['orders'])} 行，"
                     f"合计 {amount:.2f} EUR")
        for w in warns:
            lines.append(f"  ⚠ credit {w[0]} {w[2]}：{w[8]}")
        bad = sorted({o["status"] for o in b["orders"] if o["status"] != STATUS_OK})
        if bad:
            lines.append(f"  ⚠ 异常拦截状态是 {'/'.join(bad)}（不是{STATUS_OK}）：包裹可能还没到仓，点货等实物到了再做")
    lines.append("（离线：没查 Odoo 里这些汇总号是否已被占用，起始号请自己确认）")
    return files, lines


# ---------------------------------------------------------------- 4. 读回点货表
def _txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


def _qty(v, row, what, errs):
    if v in (None, ""):
        return None
    q = L.num(v)
    if q is None or q < 0:
        errs.append((row, f"{what} {v!r} 不是 ≥ 0 的数字"))
        return None
    return q


def read_sheet(path):
    """→ (meta, parcels, errs)。parcels = [{lp, scp, row, arrived, note, items:[item]}]，按表里出现顺序；

    item = {row, sku（多出且只填了 PZN 时为 ""）, pzn, soll(多出为 0), extra, lots:[{row, got, bad, lot, mhd}]}。
    行归属：P 行（隐藏列，带 SKU / LP / SCP）是应收产品；操作员插的行填了 PZN 或 SKU = 多出的产品，
    否则 = 上一个产品的续批次；都归上一 P 行的包裹。包裹「未到」= 它所有行实收都是 0、不可售也没填。
    errs = [(row, 说明)]：只做「表填得对不对」的检查，不连 Odoo。
    """
    wb = load_workbook(path)
    if META_SHEET not in wb.sheetnames or SHEET not in wb.sheetnames:
        raise InputError(f"{os.path.basename(path)} 不是本工具生成的点货表")
    meta = {r[0]: r[1] for r in wb[META_SHEET].iter_rows(values_only=True) if r[0]}
    if meta.get("kind") != META_KIND:
        raise InputError(f"{os.path.basename(path)} 不是本工具生成的点货表"
                         + ("（是离线版之前生成的旧表，请用旧版本跑完这一批）" if meta.get("kind") == "return_intake_v1"
                            else ""))
    ws = wb[SHEET]
    parcels, errs = OrderedDict(), []
    cur_p = cur_i = None
    for r in range(2, ws.max_row + 1):
        t = ws.cell(r, C_TECH0).value
        g = lambda c: ws.cell(r, c).value
        if t == "END":
            break
        filled = any(g(c) not in (None, "") for c in (C_SKU, C_PZN, C_GOT, C_BAD, C_LOT, C_MHD, C_NOTE)) or \
            _checked(g(C_YES)) or _checked(g(C_NO))
        if t != "P" and not filled:
            continue
        lot = {"row": r, "got": _qty(g(C_GOT), r, "实收", errs), "bad": _qty(g(C_BAD), r, "不可售", errs),
               "lot": _txt(g(C_LOT)), "mhd": g(C_MHD), "note": _txt(g(C_NOTE)),
               "yes": _checked(g(C_YES)), "no": _checked(g(C_NO))}
        if t == "P":
            lp, scp = (_txt(ws.cell(r, C_TECH0 + k).value) for k in (2, 3))
            cur_p = parcels.setdefault(lp, {"lp": lp, "scp": scp, "row": r, "arrived": ARRIVED, "note": "",
                                            "items": []})
            cur_i = {"row": r, "sku": _txt(ws.cell(r, C_TECH0 + 1).value),
                     "pzn": _txt(g(C_PZN)), "name": _txt(g(C_NAME)), "soll": L.num(g(C_SOLL)) or 0,
                     "extra": False, "lots": [lot]}
            cur_p["items"].append(cur_i)
        elif cur_p is None:
            errs.append((r, "这一行在第一个产品行上面，不知道属于哪个包裹"))
        elif _txt(g(C_PZN)) or _txt(g(C_SKU)):     # 操作员插的行填了 PZN / SKU = 多出的产品
            cur_i = {"row": r, "sku": _txt(g(C_SKU)), "pzn": _txt(g(C_PZN)), "name": _txt(g(C_NAME)),
                     "soll": 0, "extra": True, "lots": [lot]}
            cur_p["items"].append(cur_i)
        else:                                      # 续行 = 上面那个产品的第 2、3 … 个批次
            cur_i["lots"].append(lot)
    parcels = list(parcels.values())
    for p in parcels:
        for it in p["items"]:
            _check_item(p, it, errs)
        lots = [l for it in p["items"] for l in it["lots"]]
        if all(l["got"] == 0 and not l["bad"] for l in lots):
            p["arrived"] = MISSING
    return meta, parcels, errs


def _checked(v):
    """勾选格：TRUE（Excel 复选框）/ 1 / x / ✓ … 都算勾；空、0、FALSE 算没勾。"""
    if v is None or v is False:
        return False
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v != 0
    return str(v).strip().upper() not in ("", "0", "FALSE")


def _check_item(p, it, errs):
    lots = it["lots"]
    label = it["sku"] or f"PZN {it['pzn']}"
    first = lots[0]
    if first["yes"] and first["no"]:
        errs.append((first["row"], f"{label}（LP {p['lp']}）「到」「未到」都勾了"))
        first["got"] = 0 if first["got"] is None else first["got"]      # 只报这一条
    elif first["no"]:
        if first["got"] or first["bad"] or len(lots) > 1:
            errs.append((first["row"], f"{label}（LP {p['lp']}）勾了「未到」，却填了实收 / 不可售 / 批次行"))
        first["got"] = 0
    elif first["yes"] and first["got"] is None and len(lots) == 1 and not it["extra"]:
        first["got"] = it["soll"]                  # 勾「到」不填实收 = 和应收一样
    for l in lots:
        if l["got"] is None:
            errs.append((l["row"], f"{label}（LP {p['lp']}）没勾「到」「未到」也没填实收——没点？"
                         + ("（同一产品有多个批次时每行都要填实收）" if len(lots) > 1 else "")))
    if len(lots) > 1 and not all(l["lot"] for l in lots):
        errs.append((it["row"], f"{label} 有 {len(lots)} 行：每行都要填批次"))
    seen = set()
    for l in lots:
        if l["got"] is not None and l["bad"] is not None and l["bad"] > l["got"]:
            errs.append((l["row"], f"不可售 {fmt_q(l['bad'])} 比实收 {fmt_q(l['got'])} 还多"))
        if l["lot"]:
            if not L.LOT_RE.match(l["lot"]):
                errs.append((l["row"], f"批次 {l['lot']!r}：只能有字母、数字和 - / .，3–20 位"))
            if l["lot"].upper() in seen:
                errs.append((l["row"], f"批次 {l['lot']!r} 在同一产品下写了两次"))
            seen.add(l["lot"].upper())
        d, err = L.parse_mhd(l["mhd"])
        if err:
            errs.append((l["row"], err))
        elif d is not None:
            if d <= date.today():
                errs.append((l["row"], f"MHD {d:%d.%m.%Y} 已过期——过期货算不可售"))
            elif d > L.MHD_MAX(date.today()):
                errs.append((l["row"], f"MHD {d:%d.%m.%Y} 超过 {L.MHD_MAX_YEARS} 年，笔误？"))
            if not l["lot"]:
                errs.append((l["row"], "写了 MHD 没写批次：Odoo 的 MHD 挂在批次上，没有批次存不进去"))
        l["mhd_date"] = d


# ---------------------------------------------------------------- 5. 差异清单 + PO
def sku_index(sheets, known=()):
    """离线认 PZN 用的 {PZN: {SKU}}：点货表里应收产品的 SKU + known（套件对照表里的非套件 SKU）。"""
    idx = defaultdict(set)
    skus = {it["sku"] for parcels in sheets for p in parcels for it in p["items"] if not it["extra"]}
    for sku in skus | set(known):
        z = pzn_of(sku)
        if z:
            idx[z].add(sku)
    return idx


def resolve_extras(parcels, idx, errs):
    """多出的产品：填了 SKU 就用它（不验证，Odoo 导入时认不出会报）；只填 PZN 就在 idx 里找唯一的 SKU。"""
    for p in parcels:
        for it in p["items"]:
            if not it["extra"] or it["sku"]:
                continue
            z = norm_pzn(it["pzn"])
            cands = sorted(idx.get(z, ())) if z else []
            if len(cands) != 1:
                why = ("不是 7–8 位数字" if not z else "本地（点货表 + 套件对照表）没有这个 PZN" if not cands
                       else f"对应多个 SKU：{', '.join(cands)}")
                errs.append((it["row"], f"多出产品 PZN {it['pzn']} {why}——请在这一行的「SKU」列填 Odoo 内部参考"))
                continue
            it["sku"] = cands[0]


def diff_rows(parcels):
    """→ [(LP, SCP, SKU, PZN, 品名, 应收, 实收, 不可售, 入库, 类型, 备注)]，只列有差异的。"""
    out = []
    for p in parcels:
        if p["arrived"] == MISSING:
            for it in p["items"]:
                out.append((p["lp"], p["scp"], it["sku"], it["pzn"], it["name"], fmt_q(it["soll"]), 0, 0, 0,
                            "包裹未到", p["note"]))
            continue
        for it in p["items"]:
            got = sum(l["got"] or 0 for l in it["lots"])
            bad = sum(l["bad"] or 0 for l in it["lots"])
            kinds = []
            if it["extra"]:
                kinds.append("多出产品")
            elif got < it["soll"]:
                kinds.append("少收")
            elif got > it["soll"]:
                kinds.append("多收")
            if bad:
                kinds.append("不可售")
            notes = "；".join(l["note"] for l in it["lots"] if l["note"])
            if kinds or notes:
                out.append((p["lp"], p["scp"], it["sku"], it["pzn"], it["name"],
                            None if it["extra"] else fmt_q(it["soll"]), fmt_q(got), fmt_q(bad),
                            fmt_q(got - bad), "、".join(kinds) or "备注", notes))
    return out


def po_qty(parcels):
    """→ OrderedDict SKU → 可售件数（实收 − 不可售），跨包合并，0 件的不进。"""
    q = defaultdict(float)
    for p in parcels:
        if p["arrived"] != ARRIVED:
            continue
        for it in p["items"]:
            for l in it["lots"]:
                q[it["sku"]] += (l["got"] or 0) - (l["bad"] or 0)
    return OrderedDict((k, v) for k, v in q.items() if v > 0)


def write_diff(path, n, rows, totals):
    wb = Workbook()
    ws = wb.active
    ws.title = f"差异_汇总{n}"
    ws.append(["LP单号", "SCP单号", "SKU", "PZN", "品名", "应收", "实收", "不可售", "入库", "类型", "备注"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for r in rows:
        ws.append(list(r))
        if any(k in (r[9] or "") for k in ("未到", "少收", "不可售")):
            ws.cell(ws.max_row, 10).fill = F_WARN
    if not rows:
        ws.append(["（没有差异：全部包裹都到了，件数与订单一致，没有不可售）"])
    ws.append([])
    for k, v in totals:
        ws.append([k, v])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJK", (20, 18, 26, 11, 50, 6, 6, 7, 6, 14, 40)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def write_po(path, ref, qty, info):
    """qty: {SKU: 件数}；info: {SKU: (PZN, 品名)}（核对页用）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "purchase.order"
    ws.append(PO_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    chk = wb.create_sheet("核对")
    chk.append(["SKU", "PZN", "产品名称", "数量"])
    for c in chk[1]:
        c.font = Font(bold=True)
    items = sorted(qty.items())
    for k, (sku, q) in enumerate(items):
        head = [VENDOR_ID, ref, FISCAL_POS_ID] if k == 0 else [None] * 3
        ws.append(head + [sku, fmt_q(q), 0])
        pzn, name = info.get(sku, ("", ""))
        chk.append([sku, pzn, name, fmt_q(q)])
    chk.append(["合计", None, f"{len(items)} 个产品", fmt_q(sum(qty.values()))])
    for col, w in zip("ABCDEF", (16, 36, 22, 28, 14, 14)):
        ws.column_dimensions[col].width = w
    for col, w in zip("ABCD", (28, 12, 60, 8)):
        chk.column_dimensions[col].width = w
    wb.save(path)


def _read_sheets(paths, kits_path=None):
    """读多份点货表并认出多出产品的 SKU → ([(path, meta, parcels)], problems)。"""
    sheets = [(p,) + read_sheet(p) for p in paths]
    idx = {}
    if any(it["extra"] and not it["sku"] for _, _, parcels, _ in sheets for pc in parcels for it in pc["items"]):
        kits, known, _ = load_kits(kits_path, required=False)
        idx = sku_index([parcels for _, _, parcels, _ in sheets], set(known) - set(kits))
    problems, ns = [], {}
    for p, meta, parcels, errs in sheets:
        resolve_extras(parcels, idx, errs)
        if meta["n"] in ns:
            errs.append((1, f"和 {ns[meta['n']]} 是同一批 汇总{meta['n']}（同一张表给了两份？）"))
        ns[meta["n"]] = os.path.basename(p)
        problems += [f"{os.path.basename(p)} 第 {r} 行：{m}" for r, m in sorted(errs)]
    return [(p, meta, parcels) for p, meta, parcels, _ in sheets], problems


def cmd_po(paths, dest=None, kits_path=None):
    sheets, problems = _read_sheets(paths, kits_path)
    dest = out_dir(dest)
    if problems:
        raise StopError("点货表有下面这些问题，改好再跑（没有出任何文件）：\n  " + "\n  ".join(problems))
    files, lines = [], []
    for p, meta, parcels in sheets:
        f, ln = po_files(meta["n"], meta["vendor_ref"], parcels, dest)
        files += f
        lines += ln
    return files, lines


def po_files(n, vref, parcels, dest):
    """一批（点货表读回或扫码点货）→ 差异清单 + PO 导入表。→ (files, lines)。"""
    files, lines = [], []
    qty = po_qty(parcels)
    rows = diff_rows(parcels)
    arrived = [pc for pc in parcels if pc["arrived"] == ARRIVED]
    got = sum(l["got"] or 0 for pc in arrived for it in pc["items"] for l in it["lots"])
    bad = sum(l["bad"] or 0 for pc in arrived for it in pc["items"] for l in it["lots"])
    soll = sum(it["soll"] for pc in parcels for it in pc["items"])
    totals = [("包裹", f"{len(arrived)} / {len(parcels)} 到"), ("应收", fmt_q(soll)), ("实收", fmt_q(got)),
              ("不可售", fmt_q(bad)), ("入库（进 PO）", fmt_q(sum(qty.values())))]
    d = unique_path(os.path.join(dest, f"差异清单_汇总{n}.xlsx"))
    write_diff(d, n, rows, totals)
    files.append(d)
    lines.append(f"汇总{n}: " + "，".join(f"{k} {v}" for k, v in totals) + f"；差异 {len(rows)} 行")
    if qty:
        po = unique_path(os.path.join(dest, f"汇总{n}_PO导入.xlsx"))
        info = {it["sku"]: (it["pzn"] or pzn_of(it["sku"]), it["name"])
                for pc in parcels for it in pc["items"]}
        write_po(po, vref, qty, info)
        files.append(po)
        lines.append(f"  PO：{vref}，{len(qty)} 行 {fmt_q(sum(qty.values()))} 件")
    else:
        lines.append("  没有可入库的货，不出 PO 导入表")
    return files, lines


# ---------------------------------------------------------------- 6. 入库单导出 + 点货表 → Lot_Import
def lots_by_code(sheets):
    """多份点货表 → {SKU: [(row 标签, lot, mhd 原值, 可售件数)]}，同 SKU 同批次跨包合并。"""
    acc = OrderedDict()
    for path, meta, parcels in sheets:
        for p in parcels:
            if p["arrived"] != ARRIVED:
                continue
            for it in p["items"]:
                for l in it["lots"]:
                    q = (l["got"] or 0) - (l["bad"] or 0)
                    if q <= 0:
                        continue
                    by_lot = acc.setdefault(it["sku"], OrderedDict())
                    key = l["lot"].upper()
                    if key in by_lot:
                        e = by_lot[key]
                        if e["mhd_date"] != l["mhd_date"]:
                            raise StopError(f"{it['sku']} 批次 {l['lot']} 两处 MHD 不一样（第 {e['row']} 行 / "
                                            f"第 {l['row']} 行）")
                        e["qty"] += q
                    else:
                        by_lot[key] = {"row": l["row"], "lot": l["lot"], "mhd": l["mhd"],
                                       "mhd_date": l["mhd_date"], "qty": q}
    return {sku: [(e["row"], e["lot"], e["mhd"], e["qty"]) for e in v.values()] for sku, v in acc.items()}


def cmd_lot(export_path, sheet_paths, dest=None, kits_path=None):
    sheets, problems = _read_sheets(sheet_paths, kits_path)   # 多出产品认 SKU 与 po 那步同一口径
    if problems:
        raise StopError("点货表有问题，先改好：\n  " + "\n  ".join(problems))
    return lot_files(export_path, lots_by_code(sheets), dest, what="点货表")


def lot_files(export_path, want, dest=None, what="点货表", where=None):
    """入库单导出 + {SKU: [(row, lot, mhd, 件数)]} → Lot_Import + Lot_Check。where(row) → 核对清单里的位置说明。"""
    wb = load_workbook(export_path)
    if L.is_entry_sheet(wb):
        raise InputError("这是 Lot_Entry 录入表，要的是 Odoo 入库单导出（Inventory → Transfers → Export）")
    try:
        pickings = L.read_export(wb.active)
    except L.InputError as e:
        raise InputError(f"入库单导出读不了：{e}")

    codes_in_export = {}
    for pid_, pk in pickings.items():
        for mid, mv in pk["moves"].items():
            code, name = L.split_product(mv["product"])
            if code in codes_in_export:
                raise StopError(f"{code} 在入库单导出里出现在两个 move 上，请分开导出")
            codes_in_export[code] = (pid_, mid, mv, name)

    miss = sorted(set(want) - set(codes_in_export))
    extra = sorted(set(codes_in_export) - set(want))
    diff = []
    for code, lots in want.items():
        if code in codes_in_export:
            dem = codes_in_export[code][2]["demand"]
            tot = sum(q for *_, q in lots)
            if abs(dem - tot) > 1e-9:
                diff.append(f"{code}：入库单应收 {fmt_q(dem)}，{what}可售 {fmt_q(tot)}")
    if miss or extra or diff:
        msg = []
        if miss:
            msg.append(f"{what}有、入库单没有：" + ", ".join(miss))
        if extra:
            msg.append(f"入库单有、{what}没有：" + ", ".join(extra))
        msg += diff
        raise StopError(f"入库单和{what}对不上（导出的是这批 PO 的入库单吗？）：\n  " + "\n  ".join(msg))

    blocks = []
    for code, (pid_, mid, mv, name) in codes_in_export.items():
        lots = want[code]
        blocks.append({"picking_id": pid_, "move_id": mid, "line_ids": "|".join(mv["lines"]),
                       "product": mv["product"], "uom": mv["uom"], "loc_from": mv["loc_from"],
                       "loc_to": mv["loc_to"], "code": code, "name": name, "soll": mv["demand"],
                       "row": lots[0][0],
                       "entries": [(row, lot, mhd, q) for row, lot, mhd, q in lots]})
        if where:
            blocks[-1]["where"] = where
    dest = out_dir(dest)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    imp = os.path.join(dest, f"Lot_Import_{stamp}.xlsx")
    chk = os.path.join(dest, f"Lot_Check_{stamp}.xlsx")
    n, check = L.build_import(blocks, imp, chk)
    cnt = {k: sum(1 for c in check if c[0] == k) for k in ("ERROR", "WARN", "NO LOT")}
    lines = [f"入库单 {len(pickings)} 张，产品 {len(blocks)} 个；写进导入表 {n} 个",
             f"ERROR {cnt['ERROR']}  WARN {cnt['WARN']}  无批次 {cnt['NO LOT']}"]
    lines += [f"  {c[0]:<6} {c[2]}  {c[6]}" for c in check if c[0] in ("ERROR", "WARN")]
    no_lot = [c[2] for c in check if c[0] == "NO LOT"]
    if no_lot:
        lines.append("  没有批次（包装上没有？这些只按数量收货，不进导入表）：" + ", ".join(no_lot))
    return ([imp] if n else []) + [chk], lines


# ---------------------------------------------------------------- 入口
def main(argv=None):
    ap = argparse.ArgumentParser(description="天猫 ECMS 退货入库（离线）：点货表 + credit → 差异清单 + PO 导入表 → 批次导入表")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("sheet", help="异常拦截订单导出 → 汇总表 + 点货表 + Credit 导入表")
    a.add_argument("exports", nargs="+", help="VoAbnormalOrderExport*.xlsx，可多份")
    a.add_argument("--start", type=int, required=True, help="第一批的汇总号（如 139）")
    a.add_argument("--with-sheet", action="store_true",
                   help="另出 Excel 点货表（后备：扫码枪坏了时手填；默认只出汇总表 + Credit，点货用扫码窗口）")
    b = sub.add_parser("po", help="填好的点货表 → 差异清单 + PO 导入表")
    b.add_argument("sheets", nargs="+", help="点货表_汇总N.xlsx，可多份")
    c = sub.add_parser("lot", help="Odoo 入库单导出 + 点货表 → Lot_Import + Lot_Check")
    c.add_argument("export", help="Odoo 入库单导出（lot_entry 同一导出模板）")
    c.add_argument("sheets", nargs="+", help="点货表_汇总N.xlsx，可多份")
    for p in (a, b, c):
        p.add_argument("-o", "--out", help="产出目录（默认 output/YYYYMMDD/）")
        p.add_argument("--kits", help="套件对照表.csv 路径（默认找程序旁 / 仓库根 / output/）")
    args = ap.parse_args(argv)
    try:
        if args.cmd == "sheet":
            files, lines = cmd_sheet(args.exports, args.start, args.out, args.kits, args.with_sheet)
        elif args.cmd == "po":
            files, lines = cmd_po(args.sheets, args.out, args.kits)
        else:
            files, lines = cmd_lot(args.export, args.sheets, args.out, args.kits)
    except InputError as e:
        say(f"✗ {e}")
        return 1
    except StopError as e:
        say(f"✗ 停下，不出表：{e}")
        return 2
    for l in lines:
        say(l)
    for f in files:
        say(f"→ {f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
