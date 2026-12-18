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
  - DataMatrix（码里自带批次 / 效期）第二期再做。

界面在 `lot_scan_gui.py`；VOTool「入库批次」标签页的「扫码录入」按钮打开它。
"""
import copy
import hashlib
import json
import os
import re
import sys
from collections import OrderedDict
from datetime import date, datetime

from openpyxl import load_workbook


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
STATE_FILE_RE = re.compile(r"^lot_scan_[0-9a-f]{16}(_备份\d{8}-\d{6})?\.(json|log)$")


# --------------------------------------------------------------------------
# 条码
# --------------------------------------------------------------------------
def pzn_ok(p8):
    """PZN8 校验位：前 7 位 × 权重 1..7 之和 mod 11 = 第 8 位（余 10 的号不发放）。"""
    if not re.fullmatch(r"\d{8}", p8 or ""):
        return False
    s = sum(int(p8[i]) * (i + 1) for i in range(7)) % 11
    return s != 10 and s == int(p8[7])


GS, RS, EOT = "\x1d", "\x1e", "\x04"
LAYOUT_MSG = ("扫码枪和电脑的键盘布局不一致（PZN 前的 - 变成了 %s）：PZN 照常认，"
              "但批次里的 Y / Z 可能会对调——请把扫码枪的键盘国家设成德国（说明书里有设置条码）")


def parse_code(raw):
    """扫码枪 / 手敲的内容 → (kind, value, 说明)。

    kind：pzn（value 为 8 位 PZN）/ bad_pzn（像 PZN 但校验位不对）/ ean / datamatrix / empty / unknown。
    Code 39 PZN 条码扫出来是 `-` + 8 位（旧 PZN7 是 `-` + 7 位，补 0 即 PZN8，校验位算法兼容）；
    有的枪把起止符 `*` 也发出来，一并去掉。手敲不带 `-` 的 7 / 8 位数字也认。
    扫码枪与电脑键盘布局不一致时 `-` 会变成 `ß`（枪美式、电脑德式）或 `/`（反过来）：照认，说明里带提醒（R14）。
    只去空格 / 换行：GS / RS 这类控制字符在 Python 里也算空白，不能用 \\s 去（DataMatrix 靠它们分字段）。
    """
    s = re.sub(r"[ \t\r\n]+", "", str(raw or "")).strip("*")
    if not s:
        return "empty", "", ""
    if GS in s or s.startswith("[)>") or re.match(r"^(\]d2|9N|01\d{14})", s):
        return "datamatrix", s, ""          # 拆字段用 parse_datamatrix / dm_for_entry
    m = re.fullmatch(r"([-ß/]?)(\d{7,8})", s)
    if m:
        p = m.group(2).zfill(8)
        if pzn_ok(p):
            return "pzn", p, (LAYOUT_MSG % m.group(1)) if m.group(1) in ("ß", "/") else ""
        return "bad_pzn", p, "条码没读对（PZN %s 校验位不对），请重扫" % p
    if re.fullmatch(r"\d{12,14}", s):
        return "ean", s, "这是 EAN 条码（%s），这一期只认 PZN 条码，请找包装上的 PZN 条码" % s
    return "unknown", s, "认不出的条码：%s" % s


SCAN_RE = re.compile(r"[-ß/]\d{7,8}$")


def looks_like_scan(text, whole=True):
    """输入格里出现 `-` + 7/8 位数字 = 扫码枪打进来的 PZN（数量不会是负数、批次不能以 - 开头）。
    键盘布局不一致时的 `ß` / `/` 同样认（R14）。

    whole=False 时只看结尾（数量 / MHD 格里原有内容后面又扫了一下）。→ (前面原有的内容, 扫到的码) 或 None。
    """
    t = (text or "").strip()
    m = SCAN_RE.search(t)
    if not m or (whole and m.start() != 0):
        return None
    return t[:m.start()].strip(), m.group(0)


DM_START_RE = re.compile(r"\]d2|\[\)>|01\d{14}")


def looks_like_dm(text):
    """输入格里扫进了 DataMatrix（R15）？→ (前面原有的内容, 码) 或 None。

    DS2208 扫二维码不带回车，扫码录入靠停顿结束：停顿后、或按回车时，用这个判断格里是不是二维码。
    认法：含 GS / `]d2` / `[)>`，或 `01` + 14 位数字且总长超过 20（批次最长 20 位，手敲的批次不会误认）。
    """
    t = re.sub(r"[\r\n]+", "", str(text or ""))
    m = DM_START_RE.search(t)
    if m is None:
        return ("", t.strip(" ")) if GS in t else None   # 例如 21 在前：分不出前缀，整格当码
    code = t[m.start():].strip(" ")
    if GS not in code and not code.startswith(("]d2", "[)>")) and len(code) <= 20:
        return None
    return t[:m.start()].strip(), code


def dm_for_entry(raw):
    """扫码录入用：DataMatrix → (结果 dict, None) 或 (None, 中文错误)。拆不全就不用，不去猜（R15）。

    批次有几种拆法（R21）时 lot / serial 为 None、candidates 列出 (批次, 序列号)，由界面按已录批次认或让人选。
    """
    dm = parse_datamatrix(raw)
    if dm is None:
        return None, "认不出的二维码"
    if dm["problems"] or not dm["pzn"] or not (dm["lot"] or dm["candidates"]):
        probs = "；".join(dm["problems"][:2]) or "没读到 PZN 或批次"
        return None, "二维码拆不全（%s）。请改扫一维 PZN 条码，批次 / MHD 手敲。" % probs
    return dm, None


def serial_key(pzn, serial):
    """同一盒 = 同一 PZN + 序列号（序列号只在同一产品内唯一）。"""
    return "%s/%s" % (pzn, serial) if pzn and serial else None


# --------------------------------------------------------------------------
# DataMatrix（Securpharm）——R13 扫码测试；R15 扫码录入
# --------------------------------------------------------------------------
CTRL_NAMES = {GS: "GS", RS: "RS", EOT: "EOT", "\r": "CR", "\n": "LF", "\t": "TAB"}


def visible(raw):
    """控制字符写成 ⟨GS⟩ / ⟨RS⟩ / ⟨EOT⟩ / ⟨0x..⟩，其余原样。"""
    out = []
    for c in str(raw or ""):
        if c in CTRL_NAMES:
            out.append("⟨%s⟩" % CTRL_NAMES[c])
        elif ord(c) < 32 or ord(c) == 127:
            out.append("⟨0x%02X⟩" % ord(c))
        else:
            out.append(c)
    return "".join(out)


def _yymmdd(v):
    """码里的效期 YYMMDD → (date, None) / (None, 错误)。日为 00 = 当月最后一天（GS1 / IFA 同规则）。"""
    if not re.fullmatch(r"\d{6}", v or ""):
        return None, "效期 %r 不是 6 位数字（YYMMDD）" % v
    y, m, d = 2000 + int(v[:2]), int(v[2:4]), int(v[4:])
    try:
        return (L.month_end(y, m) if d == 0 else date(y, m, d)), None
    except ValueError:
        return None, "效期 %r 不是真日期" % v


def _gtin_ok(g):
    """GTIN-14 模 10 校验位。"""
    if not re.fullmatch(r"\d{14}", g):
        return False
    s = sum(int(c) * (3 if i % 2 == 0 else 1) for i, c in enumerate(g[:13]))
    return (10 - s % 10) % 10 == int(g[13])


GS1_FIXED = {"01": 14, "17": 6, "11": 6, "15": 6}
GS1_VAR = ("710", "711", "712", "713", "714", "240", "10", "21")


def _split_swallowed(res, tail_ai, P, W):
    """GS1 没有 GS（或 GS 错位）时批次和序列号连成一段（R19，2026-12-18 用户定）：
    只有一种拆法才拆，写进 warnings 让人对照包装；不止一种 → 不猜，候选写进 candidates（R21）。
    批次段里一个 21 都没有 → 码里本来就没序列号，整段是批次（唯一读法）；序列号段里没有 10 → 缺批次，照旧拒绝。

    tail_ai 是读到结尾的那个字段（10 吞了 21，或 21 吞了 10）；拆点 = 段里另一个 AI 出现的位置，
    两边都不能为空、都不超过 20 位（GS1 批次 / 序列号上限）。
    """
    key, other, other_ai = ("lot", "serial", "21") if tail_ai == "10" else ("serial", "lot", "10")
    v = res[key]
    cuts = [k for k in range(1, len(v) - 2)
            if v.startswith(other_ai, k) and k <= 20 and 1 <= len(v) - k - 2 <= 20]
    if len(cuts) == 1:
        k = cuts[0]
        res[key], res[other] = v[:k], v[k + 2:]
        W("码里批次和序列号之间没有分隔符，程序按唯一拆法拆成批次 %s——请对照包装上的 Ch.-B. 核对" % res["lot"])
    elif cuts:
        # R21：不止一种拆法 → 不猜，列出候选（批次, 序列号），扫码录入里已录过的自动认、否则让人选
        res[key] = None
        res["candidates"] = [(v[:k], v[k + 2:]) if tail_ai == "10" else (v[k + 2:], v[:k]) for k in cuts]
        W("码里批次和序列号连在一起（没有分隔符），有 %d 种拆法：批次是 %s 之一，请对照包装上的 Ch.-B." % (
            len(cuts), " / ".join(c[0] for c in res["candidates"])))
    elif tail_ai == "10":
        # 段里根本没有 21 = 码里本来就没序列号，整段就是批次，只有这一种读法（R19 实测：Rx 以外的盒子）
        W("码里没有序列号：同一盒重复扫拦不住，数量请照实点")
    else:
        P("码里没有分隔符（GS）：批次和序列号连在一起，程序分不清")


def parse_datamatrix(raw):
    """Securpharm DataMatrix → {format, pzn, lot, mhd, serial, has_gs, problems, warnings, candidates}；不像 DataMatrix → None。

    GS1：`01` + GTIN-14（德国 = 0 + NTIN，NTIN = 4150 + PZN + 校验）/ `17` 效期 / `10` 批次 / `21` 序列号，
         变长字段以 GS 结束。IFA（ISO 15434）：`[)>⟨RS⟩06⟨GS⟩` 开头，`9N`（PPN = 11 + PZN + 2 位校验）/ `1T` 批次 /
         `D` 效期 / `S` 序列号，以 GS 分隔，`⟨RS⟩⟨EOT⟩` 结尾。
    GS1 码印得不规范（R19）：GS 紧跟在 10 / 21 后面 → 跳过；批次和序列号连在一起 → 只有一种拆法才拆
    （见 `_split_swallowed`），拆了就写进 warnings 让人核对；几种拆法都行的列进 candidates（R21），不去猜。
    """
    s = re.sub(r"[\r\n]+$", "", str(raw or "")).strip(" ")
    if s.startswith("]d2"):                       # AIM 符号标识（有的枪会带）
        s = s[3:]
    res = {"format": None, "pzn": None, "lot": None, "mhd": None, "serial": None,
           "has_gs": GS in s, "problems": [], "warnings": [], "candidates": None}
    P, W = res["problems"].append, res["warnings"].append
    if s.startswith("[)>"):
        res["format"] = "IFA"
        body = s[3:].lstrip(RS)
        if body.startswith("06"):
            body = body[2:]
        body = body.rstrip(EOT).rstrip(RS).strip(GS)
        fields = [f for f in body.split(GS) if f]
        for f in fields:
            for di, key in (("9N", "ppn"), ("1T", "lot"), ("8P", "gtin"), ("D", "mhd"), ("S", "serial")):
                if f.startswith(di):
                    v = f[len(di):]
                    if key == "ppn":
                        if v.startswith("11") and len(v) == 12 and pzn_ok(v[2:10]):
                            res["pzn"] = v[2:10]
                        else:
                            P("PPN %r 读不出 PZN" % v)
                    elif key == "mhd":
                        res["mhd"], err = _yymmdd(v)
                        err and P(err)
                    elif key in ("lot", "serial"):
                        res[key] = v
                    break
            else:
                P("认不出的字段：%s" % visible(f))
        if not res["has_gs"] and len(fields) <= 1:
            P("码里没有分隔符（GS），各字段连在一起，程序分不清")
    elif s.startswith("01") or GS in s:
        res["format"] = "GS1"
        i, tail_ai, misplaced = 0, None, False
        while i < len(s):
            if s[i] == GS:
                i += 1
                continue
            ai = next((a for a in GS1_VAR if s.startswith(a, i) and len(a) == 3), None) or s[i:i + 2]
            if ai in GS1_FIXED:
                v = s[i + 2:i + 2 + GS1_FIXED[ai]]
                i += 2 + GS1_FIXED[ai]
                if ai == "01":
                    if not _gtin_ok(v):
                        P("01 后的 GTIN %s 校验位不对" % v)
                    elif v.startswith("04150") and pzn_ok(v[5:13]):
                        res["pzn"] = v[5:13]
                    else:
                        P("GTIN %s 不是德国 PZN 编码（应以 04150 开头）" % v)
                elif ai == "17":
                    res["mhd"], err = _yymmdd(v)
                    err and P(err)
            elif ai in GS1_VAR:
                k = i + len(ai)
                if s.startswith(GS, k) and ai in ("10", "21"):   # GS 错位：紧跟在 AI 后面（R19，实测 Concor）
                    k += 1
                    misplaced = True
                    W("码里的分隔符（GS）位置不对（紧跟在 %s 后面），已跳过" % ai)
                j = s.find(GS, k)
                j = len(s) if j < 0 else j
                v = s[k:j]
                if j == len(s) and ai in ("10", "21"):
                    tail_ai = ai                         # 这个变长字段一直读到了结尾
                i = j
                if ai == "10":
                    res["lot"] = v
                elif ai == "21":
                    res["serial"] = v
            else:
                P("第 %d 位起认不出：%s" % (i + 1, visible(s[i:])))
                break
        # 有一个变长字段把另一个吞了（码里没 GS 或 GS 错位；GS 位置正常而缺序列号的码不动）
        if (res["lot"] is None) != (res["serial"] is None) and tail_ai and (misplaced or not res["has_gs"]):
            _split_swallowed(res, tail_ai, P, W)
    else:
        return None
    if res["lot"] and len(res["lot"]) > 20:
        P("批次 %s 超过 20 位——多半是序列号连进来了（没有分隔符）" % res["lot"])
    for k, name in (("pzn", "PZN"), ("lot", "批次"), ("mhd", "效期")):
        if res[k] is None and not (k == "lot" and res["candidates"]):
            P("没读到%s" % name)
    return res


def product_pzns(code, name):
    """产品的 PZN 集合：编码里的 PZN（去 `DOPH_` 等前缀）+ 品名里的 New PZN（实物上印的是它，R3）。"""
    out = set()
    for d in re.findall(r"(?<!\d)(\d{7,8})(?!\d)", code or ""):
        out.add(d.zfill(8))
    n = L.new_pzn(name)
    if n:
        out.add(n.zfill(8))
    return out


# --------------------------------------------------------------------------
# 会话
# --------------------------------------------------------------------------
def default_state_dir():
    """进度文件位置：exe 旁的 `lot_scan进度/`；源码运行时 `output/lot_scan/`。不随 VOTool 输出目录变，换目录也找得回。"""
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.dirname(sys.executable), "lot_scan进度")
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(root, "output", "lot_scan")


def cleanup_state_dir(state_dir, keep_sig=None, days=KEEP_DAYS, now=None):
    """删掉进度文件夹里超过 days 天没改过的进度 / 操作记录 / 备份（ISSUES R12）。→ 删掉的文件名列表。

    只认本程序自己起的文件名（`lot_scan_<16 位签名>[_备份时间].json|log`），别的文件不碰；
    keep_sig（当前打开的这份导出）的文件再旧也不删。删不掉的（被占用等）跳过，下次再试。
    """
    try:
        names = os.listdir(state_dir)
    except OSError:
        return []
    cutoff = (now if now is not None else datetime.now().timestamp()) - days * 86400
    removed = []
    for n in names:
        if not STATE_FILE_RE.match(n) or (keep_sig and n.startswith("lot_scan_%s" % keep_sig)):
            continue
        p = os.path.join(state_dir, n)
        try:
            if os.path.isfile(p) and os.path.getmtime(p) < cutoff:
                os.remove(p)
                removed.append(n)
        except OSError:
            pass
    return removed


def _fmt_d(d):
    return d.strftime("%d.%m.%Y") if d else ""


def fmt_qty(q):
    return str(L.clean_num(float(q))) if q is not None else ""


class ScanSession:
    """一份入库单导出的扫码录入状态。所有改动走 add / edit / delete / set_nolot / undo，每步自动存盘。"""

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
        self.records = {}      # move_id → {"lots": [{"lot", "mhd"(ISO 或 ""), "qty"}], "nolot": bool}
        self.undo_stack = []   # [(说明, move_id, 改动前的记录或 None)]
        self.vendor = None
        self.cleaned = cleanup_state_dir(self.state_dir, keep_sig=self.sig)  # 打开时顺手清旧文件

    # ---------------------------------------------------------------- 文件
    @property
    def state_path(self):
        return os.path.join(self.state_dir, "lot_scan_%s.json" % self.sig)

    @property
    def log_path(self):
        return os.path.join(self.state_dir, "lot_scan_%s.log" % self.sig)

    def saved_state(self):
        """有未完成的进度 → {n_products, n_lots, saved_at}；没有 → None。"""
        try:
            with open(self.state_path, encoding="utf-8") as f:
                st = json.load(f)
        except (OSError, ValueError):
            return None
        recs = {k: v for k, v in st.get("records", {}).items() if k in self.products}
        if st.get("kind") != STATE_KIND or not recs:
            return None
        return {"n_products": len(recs), "n_lots": sum(len(r["lots"]) for r in recs.values()),
                "saved_at": st.get("saved_at", ""), "vendor": st.get("vendor")}

    def resume(self):
        with open(self.state_path, encoding="utf-8") as f:
            st = json.load(f)
        self.records = {k: v for k, v in st["records"].items() if k in self.products}
        v = st.get("vendor")
        self.vendor = v if isinstance(v, int) and 0 <= v < len(self.vendors) else None
        self._log("resume", None, None)

    def restart(self):
        """重新开始：旧进度改名备份，不删。"""
        if os.path.exists(self.state_path):
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
            os.replace(self.state_path, self.state_path[:-5] + "_备份%s.json" % stamp)
        self.records, self.undo_stack = {}, []
        self._log("restart", None, None)

    def save(self):
        os.makedirs(self.state_dir, exist_ok=True)
        st = {"kind": STATE_KIND, "export": os.path.basename(self.export_path),
              "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
              "vendor": self.vendor, "records": self.records}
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
    def record(self, mid):
        return self.records.get(mid) or {"lots": [], "nolot": False}

    def total(self, mid):
        return sum(l["qty"] for l in self.record(mid)["lots"])

    def remaining(self, mid):
        return max(self.products[mid]["soll"] - self.total(mid), 0)

    def status(self, mid):
        """todo 未录 / partial 部分 / done 齐 / over 超 / nolot 包装无批次。"""
        r = self.record(mid)
        if r["nolot"]:
            return "nolot"
        t, soll = self.total(mid), self.products[mid]["soll"]
        if not r["lots"]:
            return "todo"
        if abs(t - soll) < 1e-9:
            return "done"
        return "over" if t > soll else "partial"

    def progress(self, vendor=None):
        """→ (已处理产品数, 产品总数)：done / over / nolot 算已处理。"""
        moves = self.vendors[vendor]["moves"] if vendor is not None else list(self.products)
        n = sum(1 for m in moves if self.status(m) in ("done", "over", "nolot"))
        return n, len(moves)

    # ---------------------------------------------------------------- 校验
    @staticmethod
    def check_lot(lot):
        lot = re.sub(r"\s+", " ", str(lot or "")).strip()
        if not lot:
            return None, "请填批次"
        if not L.LOT_RE.match(lot):
            return None, "批次 %r 不对：只能是字母、数字和 - / .，3–20 位，不能有空格" % lot
        return lot, None

    @staticmethod
    def check_mhd(text):
        """→ (date 或 None, 错误)。空 = (None, None)：允许（与录入表一致，出表时只警告）。"""
        d, err = L.parse_mhd(text)
        if err:
            return None, "MHD 认不出：%s（写法如 05.28、05.2028、31.05.2028）" % text
        if d is None:
            return None, None
        if d <= date.today():
            return None, "MHD %s 已过期或就是今天" % _fmt_d(d)
        if d > L.MHD_MAX(date.today()):
            return None, "MHD %s 超过 %d 年，是不是写错了？" % (_fmt_d(d), L.MHD_MAX_YEARS)
        return d, None

    @staticmethod
    def check_qty(text):
        q = L.num(str(text).strip()) if text not in (None, "") else None
        if q is None or q <= 0:
            return None, "数量要填大于 0 的数"
        return float(q), None

    def find_serial(self, key):
        """这一盒（serial_key）录过没有 → (move_id, 批次) 或 None。只查本份导出的进度（R15）。"""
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
                    old["lot"], _fmt_d(date.fromisoformat(old["mhd"])), _fmt_d(d))

            def fn(rec):
                l = rec["lots"][i]
                before = l["qty"]
                l["qty"] = before + q
                if d and not l["mhd"]:
                    l["mhd"] = d.isoformat()
                if serial:
                    l.setdefault("serials", []).append(serial)
                rec["nolot"] = False
                return "批次 %s：%s + %s = %s" % (l["lot"], fmt_qty(before), fmt_qty(q), fmt_qty(l["qty"]))
            return self._change("加数量", mid, fn), None

        def fn(rec):
            rec["lots"].append({"lot": lot, "mhd": d.isoformat() if d else "", "qty": q})
            if serial:
                rec["lots"][-1]["serials"] = [serial]
            rec["nolot"] = False
            return "新批次 %s：%s 件%s" % (lot, fmt_qty(q), "" if d else "（没填 MHD）")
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
            return "已改：批次 %s / MHD %s / %s 件" % (lot, _fmt_d(d) or "—", fmt_qty(q))
        return self._change("修改", mid, fn), None

    def delete(self, mid, idx):
        def fn(rec):
            l = rec["lots"].pop(idx)
            return "已删除批次 %s（%s 件）" % (l["lot"], fmt_qty(l["qty"]))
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
        """撤销上一步 → (提示, move_id)；没得撤 → (None, None)。"""
        if not self.undo_stack:
            return None, None
        label, mid, before = self.undo_stack.pop()
        if before is None:
            self.records.pop(mid, None)
        else:
            self.records[mid] = before
        self.save()
        self._log("撤销:" + label, mid, before)
        return "已撤销：%s（%s）" % (label, self.products[mid]["name"]), mid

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
