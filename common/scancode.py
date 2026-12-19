"""扫码共用：PZN 一维码、Securpharm 二维码（DataMatrix）解析，进度文件夹清理（ISSUES [退货入库] C）。

原在 `lot_entry/lot_scan.py`（[入库批次] R11 / R13–R21）；退货扫码点货也要用，按「流水线之间不互相 import」
搬到这里，`lot_scan` 原位留同名转发，行为不变。只依赖标准库。
"""
import calendar
import os
import re
import sys
from datetime import date, datetime


def _month_end(y, m):
    return date(y, m, calendar.monthrange(y, m)[1])


def fmt_qty(q):
    """件数显示：整数不带 .0。"""
    if q is None:
        return ""
    q = float(q)
    return str(int(q)) if q.is_integer() else str(q)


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
        return (_month_end(y, m) if d == 0 else date(y, m, d)), None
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


# --------------------------------------------------------------------------
# 进度文件夹
# --------------------------------------------------------------------------
def state_dir_for(frozen_name, src_name):
    """进度文件位置：exe 旁的 `<frozen_name>/`；源码运行时 `output/<src_name>/`。不随输出目录变，换目录也找得回。"""
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.dirname(sys.executable), frozen_name)
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(root, "output", src_name)


def state_file_re(prefix):
    """本程序自己起的进度文件名：`<prefix>_<16 位签名>[_备份时间].json|log`。"""
    return re.compile(r"^%s_[0-9a-f]{16}(_备份\d{8}-\d{6})?\.(json|log)$" % re.escape(prefix))


def cleanup_state_dir(state_dir, prefix, keep_sig=None, days=60, now=None):
    """删掉进度文件夹里超过 days 天没改过的进度 / 操作记录 / 备份（ISSUES [入库批次] R12）。→ 删掉的文件名列表。

    只认本程序自己起的文件名（见 state_file_re），别的文件不碰；keep_sig（当前打开的这份）再旧也不删。
    删不掉的（被占用等）跳过，下次再试。
    """
    try:
        names = os.listdir(state_dir)
    except OSError:
        return []
    pat = state_file_re(prefix)
    cutoff = (now if now is not None else datetime.now().timestamp()) - days * 86400
    removed = []
    for n in names:
        if not pat.match(n) or (keep_sig and n.startswith("%s_%s" % (prefix, keep_sig))):
            continue
        p = os.path.join(state_dir, n)
        try:
            if os.path.isfile(p) and os.path.getmtime(p) < cutoff:
                os.remove(p)
                removed.append(n)
        except OSError:
            pass
    return removed
