#!/usr/bin/env python3
"""扫码录入批次 / 效期（ISSUES: [入库批次] R11）——核心逻辑，不含界面。

Odoo 入库单导出（与录入表 ① 同一导出模板）→ 选供应商 → 扫 PZN 条码定位产品 → 录批次 / MHD / 数量
→ 直接出 `Lot_Import_*.xlsx` + `Lot_Check_*.xlsx`。不经录入表、不经 ②；校验与导入格式全部调 lot_entry 现成函数，
所以和走录入表出来的导入表同一格式、同一套规则。

要点（用户 2026-12-18 定）：
  - 先选供应商，只在该供应商的入库单里匹配（供应商内 PZN 唯一；重复的载入时提醒、扫到时让人选）。
  - 一维 PZN 条码扫出来是 `-` + PZN（Code 39 的 PZN 写法）：去 `-`，PZN7 前补 0，校验位不对就让重扫。
  - 同一产品可以分几次录：批次已存在 → 数量累加；新批次 → 新增一行。多批次与「回头又扫到」是同一个操作。
  - 每一步立即存盘（临时文件替换）+ 只追加的操作记录；按导出里的行 ID 认进度，死机后重开同一份导出可继续。
  - DataMatrix（码里自带批次 / 效期）见 R15。

条码解析、录入 / 改 / 撤销 / 存盘的通用部分在 `common/scancode.py`、`common/scan_session.py`（[退货入库] C 搬出，原名转发）。
界面在 `lot_scan_gui.py`；VOTool「入库批次」标签页的「扫码录入」按钮打开它。
"""
import hashlib
import os
import re
import sys
from collections import OrderedDict
from datetime import date, datetime

from openpyxl import load_workbook

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:          # 直接跑本文件 / lot_entry 自己的测试时，仓库根不在 sys.path 上
    sys.path.append(_ROOT)

# 条码 / 二维码解析与录入骨架在 common/（ISSUES [退货入库] C 搬过去，退货扫码点货共用）；这里原名转发
from common.scancode import (  # noqa: E402,F401
    CTRL_NAMES, DM_START_RE, EOT, GS, GS1_FIXED, GS1_VAR, LAYOUT_MSG, RS, SCAN_RE, _gtin_ok, _split_swallowed,
    _yymmdd, dm_for_entry, fmt_qty, looks_like_dm, looks_like_scan, parse_code, parse_datamatrix, pzn_ok,
    serial_key, visible)
from common import scancode as _C  # noqa: E402
from common.scan_session import BaseScanSession, fmt_d as _fmt_d  # noqa: E402,F401


def _load_lot_entry():
    """同目录的 lot_entry.py。VOTool / exe 里走包导入；lot_entry 自己的测试把本目录放进 sys.path，走模块导入。"""
    m = sys.modules.get("lot_entry")
    if m is not None and hasattr(m, "build_import"):
        return m
    try:
        from lot_entry import lot_entry as m
    except ImportError:
        import lot_entry as m
    return m


L = _load_lot_entry()
InputError = L.InputError

STATE_KIND = "lot_scan_v1"
KEEP_DAYS = 60   # 进度文件多少天没改过就自动删（用户 2026-12-18 定，ISSUES R12）
STATE_FILE_RE = _C.state_file_re("lot_scan")



def product_pzns(code, name):
    """产品的 PZN 集合：编码里的 PZN（去 `DOPH_` 等前缀）+ 品名里的 New PZN（实物上印的是它，R3）。"""
    out = set()
    for d in re.findall(r"(?<!\d)(\d{7,8})(?!\d)", code or ""):
        out.add(d.zfill(8))
    n = L.new_pzn(name)
    if n:
        out.add(n.zfill(8))
    return out


def default_state_dir():
    """进度文件位置：exe 旁的 `lot_scan进度/`；源码运行时 `output/lot_scan/`。不随 VOTool 输出目录变，换目录也找得回。"""
    return _C.state_dir_for("lot_scan进度", "lot_scan")


def cleanup_state_dir(state_dir, keep_sig=None, days=KEEP_DAYS, now=None):
    """删掉超过 days 天没改过的 lot_scan 进度 / 记录 / 备份（R12）；实现在 common.scancode。"""
    return _C.cleanup_state_dir(state_dir, "lot_scan", keep_sig=keep_sig, days=days, now=now)


# --------------------------------------------------------------------------
# 会话
# --------------------------------------------------------------------------
class ScanSession(BaseScanSession):
    """一份入库单导出的扫码录入状态。所有改动走 add / edit / delete / set_nolot / undo（common.scan_session），每步自动存盘。"""
    PREFIX = "lot_scan"
    STATE_KIND = STATE_KIND
    KEEP_DAYS = KEEP_DAYS
    L = L

    def __init__(self, export_path, state_dir=None):
        self.export_path = export_path
        wb = load_workbook(export_path, read_only=True)
        try:
            if L.is_entry_sheet(wb):
                raise InputError("这是填写用的录入表 Lot_Entry——扫码录入要选 Odoo 入库单导出")
            self.pickings = L.read_export(wb.active)
        finally:
            wb.close()   # 只读模式不关会一直占着文件（Windows 上 Excel 就打不开它了）
        self.state_dir = state_dir or default_state_dir()
        self.vendors = []      # [{label, pids, moves:[move_id]}]
        self.products = OrderedDict()  # move_id → 产品
        for g in L.group_by_vendor(self.pickings):
            partner = next((str(pk["partner"]).strip() for _, pk in g if pk["partner"]), "")
            v = {"label": partner or "（没有供应商）", "pids": [pid for pid, _ in g], "moves": []}
            for pid, pk in g:
                items = []
                for mid, mv in pk["moves"].items():
                    code, name = L.split_product(mv["product"])
                    items.append({
                        "move_id": mid, "picking_id": pid, "ref": pk["ref"] or pk["origin"] or pid,
                        "partner": pk["partner"], "product": mv["product"], "code": code, "name": name,
                        "soll": mv["demand"], "uom": mv["uom"], "loc_from": mv["loc_from"],
                        "loc_to": mv["loc_to"], "line_ids": mv["lines"], "vendor": len(self.vendors),
                        "pzns": product_pzns(code, name),
                    })
                for it in sorted(items, key=lambda it: (it["name"] or "").casefold()):  # 同录入表：单内按品名
                    self.products[it["move_id"]] = it
                    v["moves"].append(it["move_id"])
            self.vendors.append(v)
        self.sig = hashlib.sha1("|".join(sorted(
            ln for p in self.products.values() for ln in p["line_ids"])).encode()).hexdigest()[:16]
        self.vendor = None
        self._init_state(self.state_dir)   # records / undo_stack；打开时顺手清旧文件（R12）

    # ---------------------------------------------------------------- 进度里的额外状态
    def _source_name(self):
        return os.path.basename(self.export_path)

    def _state_extra(self):
        return {"export": os.path.basename(self.export_path), "vendor": self.vendor}

    def _load_extra(self, st):
        v = st.get("vendor")
        self.vendor = v if isinstance(v, int) and 0 <= v < len(self.vendors) else None

    # ---------------------------------------------------------------- 查找
    def set_vendor(self, idx):
        self.vendor = idx
        self.save()

    def find(self, pzn):
        """→ (状态, [move_id])：ok（当前供应商里找到，可能多个）/ other（只在别家）/ none / no_vendor。"""
        if self.vendor is None:
            return "no_vendor", []
        hits = [m for m, p in self.products.items() if pzn in p["pzns"]]
        mine = [m for m in hits if self.products[m]["vendor"] == self.vendor]
        if mine:
            return "ok", mine
        return ("other", hits) if hits else ("none", [])

    def duplicate_pzns(self, vendor):
        """同一供应商里出现在两个以上产品上的 PZN → {pzn: [move_id]}（载入时提醒用）。"""
        seen = {}
        for m in self.vendors[vendor]["moves"]:
            for z in self.products[m]["pzns"]:
                seen.setdefault(z, []).append(m)
        return {z: ms for z, ms in seen.items() if len(ms) > 1}

    def search(self, text):
        """手工找（条码坏了时）：PZN / 编码 / 品名包含，只在当前供应商里。"""
        t = (text or "").strip().casefold()
        if not t or self.vendor is None:
            return []
        return [m for m in self.vendors[self.vendor]["moves"]
                if t in (self.products[m]["code"] or "").casefold()
                or t in (self.products[m]["name"] or "").casefold()
                or any(t in z for z in self.products[m]["pzns"])]

    # ---------------------------------------------------------------- 状态
    def progress(self, vendor=None):
        """→ (已处理产品数, 产品总数)：done / over / nolot 算已处理。"""
        moves = self.vendors[vendor]["moves"] if vendor is not None else list(self.products)
        n = sum(1 for m in moves if self.status(m) in ("done", "over", "nolot"))
        return n, len(moves)

    # ---------------------------------------------------------------- 出表
    def blocks(self):
        """→ lot_entry.build_import 要的产品块（同 read_entry 的结构）。顺序同录入表：按供应商组、单内按品名。"""
        out = []
        for v in self.vendors:
            for mid in v["moves"]:
                p, r = self.products[mid], self.record(mid)
                entries = [] if r["nolot"] else [
                    (k + 1, l["lot"], date.fromisoformat(l["mhd"]) if l["mhd"] else None, l["qty"])
                    for k, l in enumerate(r["lots"])]
                out.append({
                    "picking_id": p["picking_id"], "move_id": mid, "line_ids": "|".join(p["line_ids"]),
                    "product": p["product"], "uom": p["uom"], "loc_from": p["loc_from"],
                    "loc_to": p["loc_to"], "code": p["code"], "name": p["name"], "soll": p["soll"],
                    "row": 0, "entries": entries,
                    "where": lambda row: "lot %d" % row if row else "",
                })
        return out

    def export(self, dest):
        """→ (写进导入表的产品数, [产出路径], 摘要文字)。随时可出、可多次（文件名带时间戳）。"""
        os.makedirs(dest, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        imp = os.path.join(dest, "Lot_Import_%s.xlsx" % stamp)
        chk = os.path.join(dest, "Lot_Check_%s.xlsx" % stamp)
        blocks = self.blocks()
        n, check = L.build_import(blocks, imp, chk)
        self._log("export", None, {"written": n, "files": [os.path.basename(imp), os.path.basename(chk)]})
        return n, ([imp] if n else []) + [chk], L.import_summary(n, len(blocks), check)


def main(argv):
    """独立运行（Mac 上试用 / 调试）：`python3 lot_entry/lot_scan.py <Odoo 入库单导出.xlsx>`，打开扫码窗口。
    `--test`：打开扫码测试窗口（R13；R16 起 VOTool 里不再有按钮，换扫码枪时用这个）。"""
    try:
        from lot_entry import lot_scan_gui as G
    except ImportError:
        import lot_scan_gui as G
    if "--test" in argv[1:]:
        G.test_standalone()
        return 0
    path = argv[1] if len(argv) > 1 else None
    G.standalone(path)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
