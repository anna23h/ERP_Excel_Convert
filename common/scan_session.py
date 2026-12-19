"""扫码录入的会话骨架：批次 / MHD / 数量的录入、改、删、撤销，每步原子存盘 + 只追加的操作记录（ISSUES [退货入库] C）。

原是 `lot_entry/lot_scan.ScanSession` 的通用部分（[入库批次] R11 / R12 / R15）；退货扫码点货也要同一套录入规则，
按「流水线之间不互相 import」搬到这里。子类负责：载入 products、算签名 sig、存 / 读自己的额外状态、出表。

products：{id: {name, code, pzns, soll, ref, …}}；records：{id: {"lots": [{"lot", "mhd"(ISO 或 ""), "qty", "serials"?}],
"nolot": bool, …}}。MHD 解析 / 批次格式用 lot_entry 的规则——由子类把 lot_entry 模块挂在类属性 L 上传进来
（common 自己不 import 流水线）。
"""
import copy
import json
import os
import re
from datetime import date, datetime

from common import scancode as C


def fmt_d(d):
    return d.strftime("%d.%m.%Y") if d else ""


class BaseScanSession:
    PREFIX = "scan"          # 进度文件名前缀：<PREFIX>_<sig>.json / .log
    STATE_KIND = "scan_v1"
    KEEP_DAYS = 60
    L = None                 # lot_entry 模块（parse_mhd / MHD_MAX / MHD_MAX_YEARS / LOT_RE / num）

    def _init_state(self, state_dir):
        """子类在 products / sig 准备好之后调用。"""
        self.state_dir = state_dir
        self.records = {}
        self.undo_stack = []   # [(说明, id, 改动前的记录或 None)]
        self.cleaned = C.cleanup_state_dir(self.state_dir, self.PREFIX, keep_sig=self.sig, days=self.KEEP_DAYS)

    # ---------------------------------------------------------------- 子类可覆盖
    def _state_extra(self):
        """存盘时另存的状态（供应商、当前包裹……）。"""
        return {}

    def _load_extra(self, st):
        pass

    def _source_name(self):
        return ""

    # ---------------------------------------------------------------- 文件
    @property
    def state_path(self):
        return os.path.join(self.state_dir, "%s_%s.json" % (self.PREFIX, self.sig))

    @property
    def log_path(self):
        return os.path.join(self.state_dir, "%s_%s.log" % (self.PREFIX, self.sig))

    def _read_state(self):
        try:
            with open(self.state_path, encoding="utf-8") as f:
                st = json.load(f)
        except (OSError, ValueError):
            return None
        return st if st.get("kind") == self.STATE_KIND else None

    def saved_state(self):
        """有未完成的进度 → {n_products, n_lots, saved_at, …}；没有 → None。"""
        st = self._read_state()
        if not st:
            return None
        recs = {k: v for k, v in st.get("records", {}).items() if k in self.products}
        if not recs and not self._has_extra_progress(st):
            return None
        info = {"n_products": len(recs), "n_lots": sum(len(r.get("lots", ())) for r in recs.values()),
                "saved_at": st.get("saved_at", "")}
        info.update({k: v for k, v in st.items() if k not in ("records", "kind")})
        return info

    def _has_extra_progress(self, st):
        return False

    def resume(self):
        with open(self.state_path, encoding="utf-8") as f:
            st = json.load(f)
        self.records = {k: v for k, v in st["records"].items() if k in self.products}
        self._load_extra(st)
        self._log("resume", None, None)

    def restart(self):
        """重新开始：旧进度改名备份，不删。"""
        if os.path.exists(self.state_path):
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
            os.replace(self.state_path, self.state_path[:-5] + "_备份%s.json" % stamp)
        self.records, self.undo_stack = {}, []
        self._reset_extra()
        self._log("restart", None, None)

    def _reset_extra(self):
        pass

    def save(self):
        os.makedirs(self.state_dir, exist_ok=True)
        st = {"kind": self.STATE_KIND, "source": self._source_name(),
              "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "records": self.records}
        st.update(self._state_extra())
        tmp = self.state_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=1)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, self.state_path)   # 原子替换：断电也不会留下写了一半的进度

    def _log(self, op, mid, rec):
        os.makedirs(self.state_dir, exist_ok=True)
        p = self.products.get(mid) if mid else None
        line = {"t": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "op": op,
                "code": p["code"] if p else None, "ref": p["ref"] if p else None, "record": rec}
        with open(self.log_path, "a", encoding="utf-8") as f:
            f.write(json.dumps(line, ensure_ascii=False) + "\n")

    # ---------------------------------------------------------------- 状态
    def record(self, mid):
        return self.records.get(mid) or {"lots": [], "nolot": False}

    def total(self, mid):
        return sum(l["qty"] for l in self.record(mid)["lots"])

    def remaining(self, mid):
        return max(self.products[mid]["soll"] - self.total(mid), 0)

    def status(self, mid):
        """todo 未录 / partial 部分 / done 齐 / over 超 / nolot 包装无批次。"""
        r = self.record(mid)
        if r.get("nolot"):
            return "nolot"
        t, soll = self.total(mid), self.products[mid]["soll"]
        if not r["lots"] and not t:
            return "todo"
        if abs(t - soll) < 1e-9:
            return "done"
        return "over" if t > soll else "partial"

    # ---------------------------------------------------------------- 校验
    def check_lot(self, lot):
        lot = re.sub(r"\s+", " ", str(lot or "")).strip()
        if not lot:
            return None, "请填批次"
        if not self.L.LOT_RE.match(lot):
            return None, "批次 %r 不对：只能是字母、数字和 - / .，3–20 位，不能有空格" % lot
        return lot, None

    def check_mhd(self, text):
        """→ (date 或 None, 错误)。空 = (None, None)：允许（与录入表一致，出表时只警告）。"""
        L = self.L
        d, err = L.parse_mhd(text)
        if err:
            return None, "MHD 认不出：%s（写法如 05.28、05.2028、31.05.2028）" % text
        if d is None:
            return None, None
        if d <= date.today():
            return None, "MHD %s 已过期或就是今天" % fmt_d(d)
        if d > L.MHD_MAX(date.today()):
            return None, "MHD %s 超过 %d 年，是不是写错了？" % (fmt_d(d), L.MHD_MAX_YEARS)
        return d, None

    def check_qty(self, text):
        q = self.L.num(str(text).strip()) if text not in (None, "") else None
        if q is None or q <= 0:
            return None, "数量要填大于 0 的数"
        return float(q), None

    def find_serial(self, key):
        """这一盒（serial_key）录过没有 → (id, 批次) 或 None（R15）。"""
        if not key:
            return None
        for mid, r in self.records.items():
            for l in r["lots"]:
                if key in l.get("serials", ()):
                    return mid, l["lot"]
        return None

    def find_lot(self, mid, lot):
        for i, l in enumerate(self.record(mid)["lots"]):
            if l["lot"].upper() == (lot or "").strip().upper():
                return i
        return None

    # ---------------------------------------------------------------- 改动
    def _change(self, label, mid, fn):
        before = copy.deepcopy(self.records.get(mid))
        rec = copy.deepcopy(self.record(mid))
        msg = fn(rec)
        self.records[mid] = rec
        self.undo_stack.append((label, mid, before))
        self.save()
        self._log(label, mid, rec)
        return msg

    def add(self, mid, lot, mhd, qty, serial=None):
        """录一次：批次已有 → 数量累加（MHD 沿用已有的，填了不同的就报错）；新批次 → 新增一行。→ (提示, 错误)。

        serial：扫二维码时这一盒的 serial_key，记在该批次行的 serials 里，用来拦同一盒重复扫（R15）；
        只存本机进度文件，出表不带。撤销 / 删除时随记录一起退掉。
        """
        if serial and self.find_serial(serial):
            return None, "这一盒已经扫过录过了，别重复录"
        lot, err = self.check_lot(lot)
        if err:
            return None, err
        q, err = self.check_qty(qty)
        if err:
            return None, err
        d, err = self.check_mhd(mhd)
        if err:
            return None, err
        i = self.find_lot(mid, lot)
        if i is not None:
            old = self.record(mid)["lots"][i]
            if d and old["mhd"] and d.isoformat() != old["mhd"]:
                return None, "批次 %s 已录过，MHD 是 %s，这次填的是 %s——同一批次效期应相同，请核对" % (
                    old["lot"], fmt_d(date.fromisoformat(old["mhd"])), fmt_d(d))

            def fn(rec):
                l = rec["lots"][i]
                before = l["qty"]
                l["qty"] = before + q
                if d and not l["mhd"]:
                    l["mhd"] = d.isoformat()
                if serial:
                    l.setdefault("serials", []).append(serial)
                rec["nolot"] = False
                return "批次 %s：%s + %s = %s" % (l["lot"], C.fmt_qty(before), C.fmt_qty(q), C.fmt_qty(l["qty"]))
            return self._change("加数量", mid, fn), None

        def fn(rec):
            rec["lots"].append({"lot": lot, "mhd": d.isoformat() if d else "", "qty": q})
            if serial:
                rec["lots"][-1]["serials"] = [serial]
            rec["nolot"] = False
            return "新批次 %s：%s 件%s" % (lot, C.fmt_qty(q), "" if d else "（没填 MHD）")
        return self._change("新批次", mid, fn), None

    def edit(self, mid, idx, lot, mhd, qty):
        """改第 idx 个批次（整行覆盖）。→ (提示, 错误)。"""
        lot, err = self.check_lot(lot)
        if err:
            return None, err
        q, err = self.check_qty(qty)
        if err:
            return None, err
        d, err = self.check_mhd(mhd)
        if err:
            return None, err
        j = self.find_lot(mid, lot)
        if j is not None and j != idx:
            return None, "批次 %s 已经有一行了，请改那一行或先删掉一行" % lot

        def fn(rec):
            old = rec["lots"][idx]
            rec["lots"][idx] = {"lot": lot, "mhd": d.isoformat() if d else "", "qty": q}
            if old.get("serials"):
                rec["lots"][idx]["serials"] = old["serials"]
            return "已改：批次 %s / MHD %s / %s 件" % (lot, fmt_d(d) or "—", C.fmt_qty(q))
        return self._change("修改", mid, fn), None

    def delete(self, mid, idx):
        def fn(rec):
            l = rec["lots"].pop(idx)
            return "已删除批次 %s（%s 件）" % (l["lot"], C.fmt_qty(l["qty"]))
        return self._change("删除", mid, fn)

    def set_nolot(self, mid, flag=True):
        """包装上没有批次：标记为已处理（出表时按 NO LOT，原行写回）。已录的批次会清掉。"""
        def fn(rec):
            rec["nolot"] = flag
            if flag:
                rec["lots"] = []
            return "已标为「包装无批次」" if flag else "已取消「包装无批次」"
        return self._change("无批次" if flag else "取消无批次", mid, fn)

    def undo(self):
        """撤销上一步 → (提示, id)；没得撤 → (None, None)。"""
        if not self.undo_stack:
            return None, None
        label, mid, before = self.undo_stack.pop()
        if before is None:
            self.records.pop(mid, None)
        else:
            self.records[mid] = before
        self._after_undo(label, mid)
        self.save()
        self._log("撤销:" + label, mid, before)
        return "已撤销：%s（%s）" % (label, self.products[mid]["name"] if mid in self.products else mid), mid

    def _after_undo(self, label, mid):
        pass
