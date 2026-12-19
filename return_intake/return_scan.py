#!/usr/bin/env python3
"""退货扫码点货：不填点货表，扫完直接出差异清单 + PO 导入表，PO 确认后再出批次导入表（ISSUES: [退货入库] C）。

  ① return_intake sheet 出的 汇总N.xlsx（隐藏页 `_应收` = 每个包裹应有的产品，套件已折成基础品）
  → 扫码窗口：扫面单 LP 码 → 列出这一包应有的产品；扫 PZN 一维码 / 处方药二维码 → 录批次 / MHD / 数量；
    另记不可售件数、备注；包里没有的 PZN 记为「多出产品」（本地认唯一 SKU，认不出让人填 SKU）
  → 「出 PO + 差异清单」：没扫过的 LP = 整包未到（出表前列出来确认）；扫过的包里没录的产品 = 实收 0（少收）
  → 用户在 Odoo 导入、确认 PO，导出入库单 → 回同一窗口「出批次导入表」→ Lot_Import + Lot_Check

用户定（2026-12-19）：不要点货表；扫码、出 PO、出批次都在仓库同一台 Windows 上（批次只在本机进度文件里）；
扫下一个 LP 自动结束上一包；Excel 点货表手填留作后备（`sheet --with-sheet`）。
口径与护栏全部复用 return_intake（diff_rows / po_qty / po_files / lots_by_code / lot_files），和走点货表的产出同一格式。
录入规则（批次格式、MHD、累加、同盒防重扫、撤销、每步存盘）复用 common.scan_session。

全程不连 Odoo。界面在 return_scan_gui.py；VOTool「退货入库」标签页的「扫码点货」打开它。
"""
import hashlib
import os
import re
import sys
from collections import OrderedDict
from datetime import date

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from common import scancode as C  # noqa: E402
from common.errors import StopError  # noqa: E402
from common.scan_session import BaseScanSession  # noqa: E402

try:
    from return_intake import return_intake as R  # noqa: E402
except ImportError:                                  # 直接跑本文件
    import return_intake as R  # noqa: E402

L = R.L
InputError = R.InputError

PREFIX = "return_scan"
STATE_KIND = "return_scan_v1"
LP_RE = re.compile(r"^LP\d+$")


def is_lp(text):
    """面单 LP 码（同扫码回流：LP + 数字）→ 规范化的 LP 或 None。"""
    t = re.sub(r"\s+", "", str(text or "")).upper()
    return t if LP_RE.match(t) else None


def default_state_dir():
    """进度文件位置：exe 旁 `退货扫码进度/`；源码运行时 `output/return_scan/`。"""
    return C.state_dir_for("退货扫码进度", "return_scan")


class ReturnScanSession(BaseScanSession):
    """一批（汇总N）的扫码点货状态。产品 id = `LP|SKU`；多出产品 id = `LP|+k`。

    records[id] = {"lots": [...], "nolot": bool, "nolot_qty": 件数, "bad": 不可售件数, "note": 备注}：
    lots 是可售的批次；包装上没批次的用 nolot + nolot_qty；不可售不录批次（不入库）。
    """
    PREFIX = PREFIX
    STATE_KIND = STATE_KIND
    L = L

    def __init__(self, summary_path, state_dir=None, kits_path=None):
        self.summary_path = summary_path
        self.kits_path = kits_path
        self.meta, parcels = R.read_summary(summary_path)
        self.n = self.meta["n"]
        self.parcels = OrderedDict()    # lp → {lp, scp, items:[id]}
        self.products = OrderedDict()
        for pc in parcels:
            p = self.parcels[pc["lp"]] = {"lp": pc["lp"], "scp": pc["scp"], "items": []}
            for it in pc["items"]:
                iid = "%s|%s" % (pc["lp"], it["sku"])
                self.products[iid] = self._item(pc, it["sku"], it["pzn"], it["name"], it["soll"], False)
                p["items"].append(iid)
        self.sig = hashlib.sha1(("%s|%s|%s" % (self.n, self.meta.get("bag"), "|".join(self.products))).encode()
                                ).hexdigest()[:16]
        self.parcel = None              # 当前包裹 LP
        self.scanned = []               # 扫过的 LP（按扫的顺序）
        self.extras = []                # [{id, lp, sku, pzn, name}]：多出产品，随进度存
        self._sku_idx = None
        self._init_state(state_dir or default_state_dir())

    @staticmethod
    def _item(pc, sku, pzn, name, soll, extra):
        z = R.norm_pzn(pzn) or R.pzn_of(sku)
        return {"lp": pc["lp"], "scp": pc["scp"], "sku": sku, "pzn": z, "name": name or sku, "soll": soll,
                "code": sku, "pzns": {z} if z else set(), "extra": extra,
                "ref": ("%s · 多出产品" if extra else "%s") % pc["lp"]}

    # ---------------------------------------------------------------- 进度里的额外状态
    def _source_name(self):
        return os.path.basename(self.summary_path)

    def _state_extra(self):
        return {"summary": os.path.basename(self.summary_path), "n": self.n, "parcel": self.parcel,
                "scanned": self.scanned, "extras": self.extras}

    def _has_extra_progress(self, st):
        return bool(st.get("scanned"))

    def _load_extra(self, st):
        self.scanned = [lp for lp in st.get("scanned") or [] if lp in self.parcels]
        self.parcel = st.get("parcel") if st.get("parcel") in self.parcels else None

    def _reset_extra(self):
        for e in self.extras:
            self.products.pop(e["id"], None)
            self.parcels[e["lp"]]["items"].remove(e["id"])
        self.extras, self.scanned, self.parcel = [], [], None

    def _add_extra_product(self, e):
        self.extras.append(e)
        pc = self.parcels[e["lp"]]
        self.products[e["id"]] = self._item(pc, e["sku"], e["pzn"], e["name"], 0, True)
        pc["items"].append(e["id"])

    def resume(self):
        st = self._read_state() or {}
        for e in st.get("extras") or []:          # 多出产品先建回来，records 才认得它们
            if e.get("lp") in self.parcels and e.get("id") not in self.products:
                self._add_extra_product(e)
        super().resume()

    # ---------------------------------------------------------------- 状态
    def record(self, mid):
        r = self.records.get(mid) or {}
        return {"lots": r.get("lots", []), "nolot": r.get("nolot", False), "nolot_qty": r.get("nolot_qty", 0),
                "bad": r.get("bad", 0), "note": r.get("note", "")}

    def good(self, mid):
        """可售件数：各批次 + 包装无批次的件数。"""
        r = self.record(mid)
        return sum(l["qty"] for l in r["lots"]) + (r["nolot_qty"] if r["nolot"] else 0)

    def total(self, mid):
        """实收 = 可售 + 不可售。"""
        return self.good(mid) + self.record(mid)["bad"]

    def status(self, mid):
        r = self.record(mid)
        if r["nolot"]:
            return "nolot"
        t, soll = self.total(mid), self.products[mid]["soll"]
        if not t:
            return "todo"
        if abs(t - soll) < 1e-9:
            return "done"
        return "over" if t > soll else "partial"

    def parcel_items(self, lp=None):
        lp = lp or self.parcel
        return list(self.parcels[lp]["items"]) if lp in self.parcels else []

    def progress(self):
        """→ (扫过的包裹, 包裹总数, 当前包裹已点产品, 当前包裹产品数)。"""
        items = self.parcel_items()
        done = sum(1 for m in items if self.status(m) in ("done", "over", "nolot"))
        return len(self.scanned), len(self.parcels), done, len(items)

    def unscanned(self):
        return [lp for lp in self.parcels if lp not in self.scanned]

    # ---------------------------------------------------------------- 包裹
    def open_parcel(self, lp):
        """扫到面单 LP → (状态, 说明)：new 新开一包 / again 回到扫过的包 / none 不在本批。扫下一包即算上一包点完。"""
        lp = is_lp(lp) or lp
        if lp not in self.parcels:
            return "none", "%s 不在汇总%s 里" % (lp, self.n)
        prev = self.parcel
        self.parcel = lp
        st = "again" if lp in self.scanned else "new"
        if st == "new":
            self.scanned.append(lp)
        self.save()
        self._log("开包裹", None, {"lp": lp, "prev": prev})
        return st, ""

    def unscan(self, lp):
        """误扫了面单：这一包还没录任何东西时，撤回「已扫」（出表时又算整包未到）。→ 错误或 None。"""
        if any(self.records.get(m) and self.total(m) for m in self.parcel_items(lp)):
            return "这一包已经录了货，不能撤回——要改请先删掉已录的批次"
        if lp in self.scanned:
            self.scanned.remove(lp)
        if self.parcel == lp:
            self.parcel = None
        self.save()
        self._log("撤回包裹", None, {"lp": lp})
        return None

    # ---------------------------------------------------------------- 查找
    def find(self, pzn):
        """→ (状态, [id])：ok 当前包裹里有 / other 只在本批别的包裹 / none 本批没有 / no_parcel 还没扫面单。"""
        if self.parcel is None:
            return "no_parcel", []
        hits = [m for m, p in self.products.items() if pzn in p["pzns"]]
        mine = [m for m in hits if self.products[m]["lp"] == self.parcel]
        if mine:
            return "ok", mine
        return ("other", hits) if hits else ("none", [])

    def search(self, text):
        """手工找（条码坏了时）：当前包裹里按 PZN / SKU / 品名包含。"""
        t = (text or "").strip().casefold()
        if not t or self.parcel is None:
            return []
        return [m for m in self.parcel_items()
                if t in (self.products[m]["sku"] or "").casefold() or t in (self.products[m]["name"] or "").casefold()
                or any(t in z for z in self.products[m]["pzns"])]

    def sku_candidates(self, pzn):
        """多出产品按 PZN 在本地（本批应收 SKU + 套件对照表的非套件 SKU）认 SKU → 候选列表。"""
        if self._sku_idx is None:
            known = set()
            try:
                kits, k, _ = R.load_kits(self.kits_path, required=False)
                known = set(k) - set(kits)
            except InputError:
                pass
            pcs = [[{"items": [p for p in self.products.values() if not p["extra"]]}]]
            self._sku_idx = R.sku_index(pcs, known)
        return sorted(self._sku_idx.get(R.norm_pzn(pzn), ()))

    def add_extra(self, pzn, sku):
        """当前包裹里多出一个产品（PZN 不在这包的应收里）→ 新产品 id。同包同 SKU 的多出产品只建一个。"""
        lp = self.parcel
        for m in self.parcel_items():
            if self.products[m]["sku"] == sku:
                return m
        names = {p["sku"]: p["name"] for p in self.products.values()}
        e = {"id": "%s|+%d" % (lp, len(self.extras) + 1), "lp": lp, "sku": sku, "pzn": R.norm_pzn(pzn),
             "name": names.get(sku) or "多出：%s" % sku}
        self._add_extra_product(e)
        self.save()
        self._log("多出产品", e["id"], e)
        return e["id"]

    # ---------------------------------------------------------------- 退货特有的改动
    def set_nolot(self, mid, flag=True, qty=None):
        """包装上没有批次：记可售件数 qty（默认还差的件数），已录的批次清掉。"""
        if flag:
            q, err = self.check_qty(qty if qty is not None else self.remaining(mid))
            if err:
                return err

        def fn(rec):
            rec["nolot"] = flag
            if flag:
                rec["lots"], rec["nolot_qty"] = [], q
                return "包装无批次：%s 件" % C.fmt_qty(q)
            rec["nolot_qty"] = 0
            return "已取消「包装无批次」"
        return self._change("无批次" if flag else "取消无批次", mid, fn)

    def set_bad(self, mid, qty):
        """不可售件数（破损 / 拆封 / 过期，不入库）：整数覆盖，0 = 没有。→ (提示, 错误)。"""
        q = L.num(str(qty).strip()) if qty not in (None, "") else 0
        if q is None or q < 0:
            return None, "不可售要填 ≥ 0 的数"

        def fn(rec):
            rec["bad"] = float(q)
            return "不可售 %s 件" % C.fmt_qty(q) if q else "已清掉不可售"
        return self._change("不可售", mid, fn), None

    def set_note(self, mid, text):
        def fn(rec):
            rec["note"] = re.sub(r"\s+", " ", str(text or "")).strip()
            return "备注已记" if rec["note"] else "备注已清"
        return self._change("备注", mid, fn)

    def _change(self, label, mid, fn):
        # 记录里补齐退货字段，base 的 add / edit 拿到的 rec 也带着 bad / note
        if mid in self.records:
            self.records[mid] = dict(self.record(mid), **self.records[mid])
        return super()._change(label, mid, fn)

    # ---------------------------------------------------------------- 出表
    def parcels_for_export(self):
        """→ (parcels, labels)：read_sheet 同结构的包裹列表（给 diff_rows / po_qty / lots_by_code），
        labels[row] = 核对清单里的位置说明。没扫过的 LP = 整包未到。"""
        labels = [""]
        out = []

        def lot(got, bad, lotno, mhd_iso, note, where):
            labels.append(where)
            d = date.fromisoformat(mhd_iso) if mhd_iso else None
            return {"row": len(labels) - 1, "got": got, "bad": bad, "lot": lotno, "mhd": d, "mhd_date": d,
                    "note": note, "yes": False, "no": False}

        for lp, pc in self.parcels.items():
            arrived = lp in self.scanned
            items = []
            for m in pc["items"]:
                p, r = self.products[m], self.record(m)
                if p["extra"] and not self.total(m) and not r["note"]:
                    continue                      # 建了多出产品又撤销 / 删光了
                where = lp
                lots = [lot(l["qty"], 0, l["lot"], l["mhd"], "", where) for l in r["lots"]]
                if r["nolot"] and r["nolot_qty"]:
                    lots.append(lot(r["nolot_qty"], 0, "", "", "", where))
                if r["bad"]:
                    lots.append(lot(r["bad"], r["bad"], "", "", "", where))
                if not lots:
                    lots.append(lot(0, 0, "", "", "", where))
                if r["note"]:
                    lots[0]["note"] = r["note"]
                items.append({"row": lots[0]["row"], "sku": p["sku"], "pzn": p["pzn"], "name": p["name"],
                              "soll": p["soll"], "extra": p["extra"], "lots": lots})
            note = "；".join(self.record(m)["note"] for m in pc["items"] if self.record(m)["note"])
            out.append({"lp": lp, "scp": pc["scp"], "row": 0, "note": note if not arrived else "",
                        "arrived": R.ARRIVED if arrived else R.MISSING, "items": items})
        return out, labels

    def export_po(self, dest):
        """→ (files, lines)。差异清单 + PO 导入表（口径同 return_intake po）。"""
        parcels, _ = self.parcels_for_export()
        files, lines = R.po_files(self.n, self.meta["vendor_ref"], parcels, R.out_dir(dest))
        self._log("出PO", None, {"files": [os.path.basename(f) for f in files]})
        return files, lines

    def export_lot(self, export_path, dest):
        """入库单导出 → Lot_Import + Lot_Check（口径同 return_intake lot）。"""
        parcels, labels = self.parcels_for_export()
        want = R.lots_by_code([(self.summary_path, self.meta, parcels)])
        files, lines = R.lot_files(export_path, want, dest, what="扫码点货", where=lambda r: labels[r])
        self._log("出批次", None, {"files": [os.path.basename(f) for f in files]})
        return files, lines


def main(argv=None):
    """独立运行（Mac 上试用 / 调试）：`python3 -m return_intake.return_scan [汇总N.xlsx]`，打开扫码点货窗口。"""
    argv = sys.argv[1:] if argv is None else argv
    try:
        from return_intake import return_scan_gui as G
    except ImportError:
        import return_scan_gui as G
    G.standalone(argv[0] if argv else None)
    return 0


__all__ = ["ReturnScanSession", "is_lp", "default_state_dir", "StopError"]

if __name__ == "__main__":
    sys.exit(main())
