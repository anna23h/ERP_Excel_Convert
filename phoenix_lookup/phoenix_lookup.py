"""Phoenix 查价：按 PZN 批量查 Phoenix Apothekenportal / GEHE POINT 的进价 / 阶梯价 / 库存 / 效期，出表或比价表。

ISSUES: [Phoenix 查价] A（Phoenix）/ B（GEHE + 比价表）。流程写在 .claude/skills/Phoenix查价/SKILL.md。
GEHE 的查询脚本是 phoenix_lookup/gehe_runner.js（结果 JSON 的 tool = gehe_lookup）；xlsx 子命令里只要有 GEHE 结果，
就出比价表 output/YYYYMMDD/比价_<原表名>_YYYYMMDD.xlsx（只有 GEHE 时叫 GEHE查询_…）：
PZN / 品名 / 厂家 / AEP / Phoenix 进价(1 件)·阶梯价·库存·效期 / GEHE 进价(1 件)·阶梯价·可订数量·库存·效期·预计送达·替代 PZN /
1 件价较低 / 价差(€) / 查询提示 + 原表各列。效期两边都写成 YYYY-MM（两家都只给到月）。
GEHE 进价(1 件) = Sonderpreis「ab 1」档，没有 Sonderpreis 按 AEP；可订数量按 999 件问库存，够就写 ≥999。

门户上的查询由 phoenix_lookup/runner.js 在已登录的浏览器页面里完成（用户本人登录，脚本只读、
拦截一切下单指令），结果下载成 JSON。本脚本只做两头的文件活，**不连门户**；只有 retail 子命令只读连 Odoo：

  pzns   <Excel/CSV 或 PZN…>          从表里抽 8 位 PZN + 原表行 → phoenix_src_<名>.json（没有 PZN 的行另存 rest），
                                        并打印去重后的 PZN 列表（贴给页面里的 PHX.start）
  retail <phoenix_src_….json> <Phoenix 结果…>  选出 Phoenix 查不到 + 没有 PZN 的行，按货号从 Odoo 取 EAN / 品名 / 税率
                                        → retail_list_<名>.json，打印给 retail_runner.js 的 RTL.start 清单（[Phoenix 查价] C，见 retail.py）
  xlsx   <phoenix_src_….json> <结果.json…>  页面下载的结果（可多份，分批跑的合起来；Phoenix / GEHE / dm / Rossmann 可混给）+ 原表行 → 出表
                                        有 dm / Rossmann 结果时在「查询提示」前加两站的 品名 / 税前价 / 库存 / 链接，并接上没有 PZN 的行

产出：output/YYYYMMDD/Phoenix查询_<原表名>_YYYYMMDD.xlsx（同名加序号）。原表每个有 PZN 的行出一行
（同一 PZN 的单品 / 套装行都留，Phoenix 列相同），没有 8 位 PZN 的行不出。
列：PZN / 品名 / 厂家 / AEP / 进价(1 件) / 折扣 / 阶梯价 / 库存状态 / 缺货原因 / 效期 / 入库日期(含预计) /
税率 / 销售状态 / 查询提示，之后原样接原表各列。有提示的行标黄。

口径（2026-12-10 / 11 与用户逐项看过）：
- 进价(1 件) 取聊天助手的 PreisLieferschein（助手固定按 1 件查）；助手没给（缺货）时取详情页「ab 1」那档，
  再没有才用搜索结果的价——但有阶梯价且最低档不是 1 件起（促销品）时留空，免得把起订价当单价。
- 折扣 = 1 − 进价(1 件) ÷ AEP。阶梯价只在多于一档或唯一一档不是 1 件起时才写。
- 入库日期可能是未来日期，是 Phoenix 预计到货日。
"""
import argparse
import copy
import csv
import datetime as dt
import html
import json
import os
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
from common.xlsx import unique_path  # noqa: E402
from phoenix_lookup import retail  # noqa: E402

PZN_RE = re.compile(r"(?<!\d)(\d{8})(?!\d)")
STATUS = {"verfügbar": "有货", "nicht verfügbar": "无货", "nachlieferfähig": "可补发"}
TYP = {"Normal": "有货", "NichtLieferbar": "无货"}
GRUND = {"KeineAngabe": "", "FehltZurzeit": "目前缺货"}
HEAD = ["PZN", "品名", "厂家", "AEP", "进价(1 件)", "折扣", "阶梯价", "库存状态", "缺货原因", "效期",
        "入库日期(含预计)", "税率", "销售状态", "查询提示"]
WARN = PatternFill("solid", fgColor="FFF2CC")


# ---------------------------------------------------------------- pzns

def _read_table(path):
    """读首个 sheet（或 CSV）→ (表头, 数据行)。表头 = 第一个非空行。"""
    if path.lower().endswith(".csv"):
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = [r for r in csv.reader(f)]
    else:
        wb = load_workbook(path, read_only=True, data_only=True)
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    if not rows:
        return [], []
    head = ["" if h is None else str(h).strip() for h in rows[0]]
    return head, rows[1:]


def _cell_pzn(v, pzn_col=False):
    """单元格里的 PZN。PZN 列里的数字（Excel 吃掉了前导 0）补足 8 位；其他列只认字符串里独立的 8 位数。"""
    if v is None:
        return None
    if pzn_col and isinstance(v, (int, float)) and float(v).is_integer() and 0 < v < 10 ** 8:
        return f"{int(v):08d}"
    m = PZN_RE.search(str(v))
    return m.group(1) if m else None


def pick_pzn_col(head, rows):
    """表头含 PZN 的列优先；否则取「能抽出 8 位数的行最多」的那列。返回 (列号, 是否 PZN 表头列)。"""
    for i, h in enumerate(head):
        if "pzn" in h.lower():
            return i, True
    best, best_n = None, 0
    for i in range(len(head)):
        n = sum(1 for r in rows if i < len(r) and _cell_pzn(r[i]))
        if n > best_n:
            best, best_n = i, n
    return best, False


def collect(sources):
    """sources：文件路径或 PZN 字面量。返回 (src dict, 没抽到 PZN 的行数, 与前面行 PZN 重复的行数)。
    src["rows"] 是原表里每个有 PZN 的行（同一 PZN 多行都留）；要查的清单见 query_list()。"""
    head, out, seen = [], [], set()
    no_pzn = dup = 0
    names, rest, key = [], [], None
    for s in sources:
        if os.path.isfile(s):
            h, rows = _read_table(s)
            col, is_pzn = pick_pzn_col(h, rows)
            if col is None:
                raise SystemExit(f"✗ {s}: 找不到含 8 位 PZN 的列")
            if head and h != head:
                raise SystemExit(f"✗ {s}: 表头和前一个文件不同，请分开跑")
            head, key = h, col
            names.append(os.path.splitext(os.path.basename(s))[0])
            for r in rows:
                p = _cell_pzn(r[col] if col < len(r) else None, is_pzn)
                if not p:
                    no_pzn += 1
                    # 没有 PZN 的行不查 Phoenix，但留着给 dm / Rossmann 复查（[Phoenix 查价] C）
                    rest.append({"pzn": None, "cols": [_jsonable(c) for c in r] + [None] * (len(h) - len(r))})
                    continue
                # 同一 PZN 的多行（单品 / 套装）都保留，只在查询清单里去重
                dup += p in seen
                seen.add(p)
                out.append({"pzn": p, "cols": [_jsonable(c) for c in r] + [None] * (len(h) - len(r))})
        else:
            p = _cell_pzn(s, pzn_col=True) or (s if re.fullmatch(r"\d{8}", s) else None)
            if not p:
                raise SystemExit(f"✗ 既不是文件也不是 8 位 PZN: {s}")
            names.append("PZN")
            if p in seen:
                dup += 1
                continue
            seen.add(p)
            out.append({"pzn": p, "cols": []})
    return {"tool": "phoenix_lookup_src", "name": "+".join(dict.fromkeys(names)), "header": head,
            "key_col": key, "rows": out, "rest": rest}, no_pzn, dup


def query_list(src):
    """要在页面里查的 PZN：去重保序。"""
    return list(dict.fromkeys(r["pzn"] for r in src["rows"]))


def _jsonable(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return v


# ---------------------------------------------------------------- xlsx

def num(s):
    """'1.234,56 €' / '9,65 €' / '7.99' / '13,12 %' → float；空 → None。"""
    if s in (None, ""):
        return None
    s = str(s).replace("€", "").replace("%", "").replace("\u00a0", "").replace(" ", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _date(s):
    return dt.date.fromisoformat(s[:10]) if s else None


def load_all(paths):
    """页面下载的结果 JSON（可多份、Phoenix 与 GEHE 可混给）→ ({"phoenix": {pzn: row}, "gehe": {…}}, 不完整的文件名)。
    同一来源后面的文件覆盖前面的。"""
    res, partial = {"phoenix": {}, "gehe": {}, "retail": {}}, []
    for p in paths:
        with open(p, encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, list):          # 兼容 2026-12-10 / 11 会话里手工落盘的 Phoenix 纯列表
            src, rows = "phoenix", d
        elif d.get("tool") in ("phoenix_lookup", "gehe_lookup"):
            src, rows = d["tool"].split("_")[0], d["rows"]
            if not d.get("complete", True):
                partial.append(os.path.basename(p))
        elif d.get("tool") == "retail_lookup" and d.get("site") in retail.SITES:
            # dm / Rossmann 复查结果按 货号 存：res["retail"][site][sku]
            if not d.get("complete", True):
                partial.append(os.path.basename(p))
            site = res["retail"].setdefault(d["site"], {})
            for r in d["rows"]:
                site[str(r["sku"])] = r
            continue
        else:
            raise SystemExit(f"✗ {p}: 不是 phoenix_lookup / gehe_lookup / retail_lookup 的结果文件")
        for r in rows:
            res[src][str(r["pzn"])] = r
    return res, partial


def load_results(paths):
    """只取 Phoenix 结果（旧接口）。返回 (dict, 不完整的文件名列表)。"""
    res, partial = load_all(paths)
    return res["phoenix"], partial


def row_values(r):
    """一条查询结果 → (Phoenix 各列, 提示列表)。r 为 None 表示没查。"""
    if r is None:
        return [None] * (len(HEAD) - 2), ["未查询（结果文件里没有这个 PZN）"]
    tiers = r.get("tiers") or []
    multi = len(tiers) > 1 or (len(tiers) == 1 and tiers[0]["ab"] > 1)
    pn = num(r.get("preis_netto"))
    t1 = next((num(t["preis"]) for t in tiers if t["ab"] == 1), None)
    p1 = pn if pn is not None else t1 if t1 is not None else None if multi else num(r.get("preis"))
    aep = num(r.get("aep"))

    notes = []
    if r.get("shop") == "nicht gefunden" and not r.get("chat_name"):
        notes.append("商品搜索和助手都不认识这个 PZN（可能有误或已停售）")
    elif r.get("shop") == "nicht gefunden":
        notes.append("商品搜索查不到" + ("，但助手显示可供货（无 AEP / 阶梯价）" if r.get("typ") == "Normal" else ""))
    if r.get("promo"):
        notes.append("促销品：商品页最低价需达到起订量")
    if r.get("shop_err"):
        notes.append("商品搜索出错: " + r["shop_err"])
    if r.get("chat_err"):
        notes.append("聊天助手出错: " + r["chat_err"])
    if r.get("typ") == "Normal" and not r.get("verfall") and not r.get("chat_err"):
        notes.append("有货但助手没给效期: " + (r.get("bot") or ""))
    if pn is not None and t1 is not None and abs(t1 - pn) > 0.005:
        notes.append(f"1 件进价不一致: 商品页 {t1:.2f} / 助手 {pn:.2f}")

    status = STATUS.get(r.get("status")) or TYP.get(r.get("typ")) or r.get("status")
    grund = r.get("grund")
    vals = [
        html.unescape(r.get("shop_name") or r.get("chat_name") or "") or None,
        r.get("hersteller"),
        aep,
        p1,
        round(1 - p1 / aep, 4) if p1 and aep else None,
        "；".join(f"{t['ab']} 件起 {t['preis']} €" for t in tiers) if multi else None,
        status,
        (GRUND.get(grund, grund) or None) if grund else None,
        _date(r.get("verfall")),
        _date(r.get("wareneingang")),
        num(r.get("mwst")) / 100 if r.get("mwst") else None,
        r.get("verkaufsstatus"),
    ]
    return vals, notes


def _retail_cells(src, s, rt, st):
    """原表一行 → (dm / Rossmann 各列值, 提示)。rt = load_all 的 res["retail"]；没复查过的行全空。"""
    if not rt:
        return [], []
    sku = retail.sku_of(src, s)
    vals, notes, hit, any_row = [], [], False, False
    for site in retail.SITES:
        row = rt.get(site, {}).get(sku) if sku else None
        v, n = retail.retail_values(site, row)
        any_row |= row is not None
        hit |= retail.has_stock(v)
        st["复查按品名"] += any("按品名配上" in x for x in n)
        vals += [v.get(c) for c in retail.COLS]
        notes += n
    if any_row:
        st["复查"] += 1
        st["复查有货"] += hit
    return vals, notes


def _all_rows(src, rt):
    """出表的行：有 PZN 的行；给了 dm / Rossmann 复查结果时，再接上原表没有 PZN 的行（PZN 列空）。"""
    return src["rows"] + (src.get("rest", []) if rt else [])


def _style_retail(ws, head):
    for i, h in enumerate(head, 1):
        if h.endswith(" 税前价"):
            for (cell,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                cell.number_format = '#,##0.00 "€"'
            ws.column_dimensions[get_column_letter(i)].width = 10
        elif h.endswith(" 品名") and h != "品名":
            ws.column_dimensions[get_column_letter(i)].width = 34
        elif h.endswith(" 库存") and h.split()[0] in ("dm", "Rossmann"):
            ws.column_dimensions[get_column_letter(i)].width = 16
        elif h.endswith(" 链接"):
            ws.column_dimensions[get_column_letter(i)].width = 30


def build(src, results, out_path, rt=None):
    rh = retail.retail_head() if rt else []
    cols = HEAD[:-1] + rh + HEAD[-1:]
    head = cols + [h if h not in cols else f"{h}(原表)" for h in src["header"]]
    wb = Workbook()
    ws = wb.active
    ws.title = "Phoenix 查询"
    ws.append(head)
    stats = {"rows": 0, "pzn": len(query_list(src)), "有货": 0, "无货": 0, "有效期": 0, "阶梯价": 0, "提示": 0, "未查询": 0,
             "无 PZN": 0, "复查": 0, "复查有货": 0, "复查按品名": 0}
    for s in _all_rows(src, rt):
        if s["pzn"]:
            r = results.get(s["pzn"])
            vals, notes = row_values(r)
            stats["未查询"] += r is None
        else:
            vals, notes = [None] * (len(HEAD) - 2), ["原表没有 PZN，未查 Phoenix"]
            stats["无 PZN"] += 1
        rv, rnotes = _retail_cells(src, s, rt, stats)
        notes += rnotes
        ws.append([s["pzn"]] + vals + rv + ["；".join(notes) or None] + list(s["cols"]))
        stats["rows"] += 1
        stats["有货"] += vals[6] == "有货"
        stats["无货"] += vals[6] == "无货"
        stats["有效期"] += vals[8] is not None
        stats["阶梯价"] += vals[5] is not None
        if notes:
            stats["提示"] += 1
            for c in ws[ws.max_row][:len(cols)]:
                c.fill = WARN
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    widths = [11, 42, 24, 10, 11, 8, 34, 9, 10, 11, 12, 7, 9]
    for i in range(1, len(head) + 1):
        ws.column_dimensions[get_column_letter(i)].width = (
            widths[i - 1] if i <= len(widths) else 44 if i == len(cols) else 16)
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "@"
        row[3].number_format = row[4].number_format = '#,##0.00 "€"'
        row[5].number_format = "0.00%"
        row[9].number_format = row[10].number_format = "yyyy-mm-dd"
        row[11].number_format = "0%"
    _style_retail(ws, head)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb.save(out_path)
    return stats


# ---------------------------------------------------------------- 比价表（Phoenix × GEHE）

GEHE_STATUS = {"lieferbar": "有货", "nachlieferbar": "暂缺可补发", "nicht lieferbar": "不可供货", "ausser Handel": "已退市"}


def _ym(v):
    """效期统一成「YYYY-MM」文本：Phoenix 给 date / 'YYYY-MM-DD'，GEHE 给 'MM.YYYY'。"""
    if not v:
        return None
    if isinstance(v, (dt.date, dt.datetime)):
        return f"{v:%Y-%m}"
    m = re.fullmatch(r"(\d{2})\.(\d{4})", v)
    return f"{m.group(2)}-{m.group(1)}" if m else str(v)[:7]


def _tier_text(tiers):
    multi = len(tiers) > 1 or (len(tiers) == 1 and tiers[0]["ab"] > 1)
    return "；".join(f"{t['ab']} 件起 {t['preis']} €" for t in tiers) if multi else None


def gehe_values(g):
    """一条 GEHE 结果 → (dict 各列, 提示列表)。g 为 None 表示没查。"""
    if g is None:
        return {}, ["GEHE 未查询"]
    if g.get("err"):
        return {}, ["GEHE 出错: " + g["err"]]
    if not g.get("found"):
        return {"库存": "查不到"}, ["GEHE 查不到这个 PZN"]
    tiers = g.get("tiers") or []
    t1 = next((num(t["preis"]) for t in tiers if t["ab"] == 1), None)
    aep = num(g.get("aep"))
    p1 = t1 if t1 is not None else (aep if not tiers else None)   # 没有 Sonderpreis 就按 AEP 进
    menge = g.get("menge")
    if isinstance(menge, str) and menge.startswith(">="):
        menge = "≥" + menge[2:]
    notes = []
    if g.get("ersatz_pzn"):
        notes.append(f"GEHE: 已被 PZN {g['ersatz_pzn']} 取代，GEHE 列是替代品的")
    if g.get("raw"):
        notes.append("GEHE 库存状态认不出: " + g["raw"][:80])
    return {
        "品名": g.get("name"), "厂家": g.get("hersteller"), "AEP": aep, "进价": p1,
        "阶梯价": _tier_text(tiers), "可订数量": menge,
        "库存": GEHE_STATUS.get(g.get("status"), g.get("status"))
        + ("（调货仓）" if g.get("verbund") and g.get("status") == "lieferbar" else ""),
        "效期": _ym(g.get("verfall")),
        "送达": dt.datetime.strptime(g["liefertermin"], "%d.%m.%Y").date() if g.get("liefertermin") else None,
        "替代": g.get("ersatz_pzn"),
    }, notes


def compare_columns(has_phx):
    cols = ["PZN", "品名", "厂家", "AEP"]
    if has_phx:
        cols += ["Phoenix 进价(1 件)", "Phoenix 阶梯价", "Phoenix 库存", "Phoenix 效期"]
    cols += ["GEHE 进价(1 件)", "GEHE 阶梯价", "GEHE 可订数量", "GEHE 库存", "GEHE 效期", "GEHE 预计送达", "GEHE 替代 PZN"]
    if has_phx:
        cols += ["1 件价较低", "价差(€)"]
    return cols + ["查询提示"]


def compare_row(pzn, r, g, has_phx):
    """一个 PZN 的比价行 → (dict, 提示列表)。"""
    gv, gnotes = gehe_values(g)
    row = {"PZN": pzn}
    notes = []
    if has_phx:
        pv, pnotes = row_values(r)
        pd = dict(zip(HEAD[1:-1], pv))
        notes += ["Phoenix: " + n for n in pnotes]
        row.update({"Phoenix 进价(1 件)": pd["进价(1 件)"], "Phoenix 阶梯价": pd["阶梯价"],
                    "Phoenix 库存": pd["库存状态"], "Phoenix 效期": _ym(pd["效期"])})
        row["品名"], row["厂家"], row["AEP"] = pd["品名"], pd["厂家"], pd["AEP"]
    for k in ("品名", "厂家", "AEP"):
        if not row.get(k):
            row[k] = gv.get(k)
    row.update({"GEHE 进价(1 件)": gv.get("进价"), "GEHE 阶梯价": gv.get("阶梯价"), "GEHE 可订数量": gv.get("可订数量"),
                "GEHE 库存": gv.get("库存"), "GEHE 效期": gv.get("效期"), "GEHE 预计送达": gv.get("送达"),
                "GEHE 替代 PZN": gv.get("替代")})
    notes += gnotes
    if has_phx:
        a, b = row["Phoenix 进价(1 件)"], row["GEHE 进价(1 件)"]
        if a is not None and b is not None:
            d = round(abs(a - b), 2)
            row["1 件价较低"] = "相同" if d < 0.005 else ("Phoenix" if a < b else "GEHE")
            row["价差(€)"] = d
        ga = gv.get("AEP")
        if row["AEP"] and ga and abs(row["AEP"] - ga) > 0.005 and not gv.get("替代"):
            notes.append(f"两家 AEP 不同: Phoenix {row['AEP']:.2f} / GEHE {ga:.2f}")
    return row, notes


def build_compare(src, phx, gehe, out_path, rt=None):
    has_phx = bool(phx)
    cols = compare_columns(has_phx)
    if rt:
        cols = cols[:-1] + retail.retail_head() + cols[-1:]
    head = cols + [h if h not in cols else f"{h}(原表)" for h in src["header"]]
    wb = Workbook()
    ws = wb.active
    ws.title = "比价" if has_phx else "GEHE 查询"
    ws.append(head)
    st = {"rows": 0, "pzn": len(query_list(src)), "Phoenix 有货": 0, "GEHE 有货": 0, "GEHE 有效期": 0,
          "Phoenix 较低": 0, "GEHE 较低": 0, "相同": 0, "提示": 0, "无 PZN": 0, "复查": 0, "复查有货": 0, "复查按品名": 0}
    for s in _all_rows(src, rt):
        if s["pzn"]:
            row, notes = compare_row(s["pzn"], phx.get(s["pzn"]), gehe.get(s["pzn"]), has_phx)
        else:
            row, notes = {"PZN": None}, ["原表没有 PZN，未查 Phoenix / GEHE"]
            st["无 PZN"] += 1
        rv, rnotes = _retail_cells(src, s, rt, st)
        row.update(zip(retail.retail_head() if rt else [], rv))
        notes += rnotes
        row["查询提示"] = "；".join(notes) or None
        ws.append([row.get(c) for c in cols] + list(s["cols"]))
        st["rows"] += 1
        st["Phoenix 有货"] += row.get("Phoenix 库存") == "有货"
        st["GEHE 有货"] += (row.get("GEHE 库存") or "").startswith("有货")
        st["GEHE 有效期"] += row.get("GEHE 效期") is not None
        lo = row.get("1 件价较低")
        if lo:
            st[{"Phoenix": "Phoenix 较低", "GEHE": "GEHE 较低", "相同": "相同"}[lo]] += 1
        if notes:
            st["提示"] += 1
            for c in ws[ws.max_row][:len(cols)]:
                c.fill = WARN
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    width = {"PZN": 11, "品名": 40, "厂家": 22, "查询提示": 44}
    money = {"AEP", "Phoenix 进价(1 件)", "GEHE 进价(1 件)", "价差(€)"}
    for i, h in enumerate(head, 1):
        ws.column_dimensions[get_column_letter(i)].width = width.get(h, 30 if "阶梯价" in h else 12 if i <= len(cols) else 16)
        for (cell,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
            if h in money:
                cell.number_format = '#,##0.00 "€"'
            elif h == "GEHE 预计送达":
                cell.number_format = "yyyy-mm-dd"
            elif h == "PZN":
                cell.number_format = "@"
    _style_retail(ws, head)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb.save(out_path)
    return st


# ---------------------------------------------------------------- 简版表（1 店表格样式，[Phoenix 查价] D）

def phx_brief(r):
    """一条 Phoenix 结果 → 「有货，效期 2027-07-01」/「无货」/「无货，效期 …」/「Phoenix 查不到此 PZN」。"""
    if r is None:
        return None
    vals, _ = row_values(r)
    st, eff = vals[6], vals[8]
    if not st:
        return "Phoenix 查不到此 PZN"
    return f"{st}，效期 {eff:%Y-%m-%d}" if eff else st


def build_brief(table, src, phx, rt, out_path, day):
    """复制原表（保留原格式），在最后加结果列：有 Phoenix 结果加「Phoenix 库存 / 效期（日期 查）」，
    有 dm / Rossmann 结果加「dm / Rossmann（税前价，日期 查）」。不标色、不加提示。原表行按货号对上。"""
    wb = load_workbook(table)
    ws = wb.worksheets[0]
    hrow = next(r for r in range(1, ws.max_row + 1) if any(c.value not in (None, "") for c in ws[r]))
    key = src.get("key_col") or 0
    by_sku = {}
    for s in src["rows"] + src.get("rest", []):
        sku = retail.sku_of(src, s)
        if sku:
            by_sku.setdefault(sku, s)
    cols = []
    if phx:
        cols.append(("phx", f"Phoenix 库存 / 效期（{day:%Y-%m-%d} 查）"))
    if rt:
        cols.append(("rt", f"dm / Rossmann（税前价，{day:%Y-%m-%d} 查）"))
    start = ws.max_column + 1
    head_cell = ws.cell(hrow, 1)
    st = {"rows": 0, "Phoenix 有结果": 0, "复查": 0, "复查有货": 0}
    for i, (_, title) in enumerate(cols):
        c = ws.cell(hrow, start + i, title)
        c.font = copy.copy(head_cell.font)
        c.fill = copy.copy(head_cell.fill)
        c.alignment = copy.copy(head_cell.alignment)
        c.border = copy.copy(head_cell.border)
        ws.column_dimensions[get_column_letter(start + i)].width = 30 if _ == "phx" else 40
    for r in range(hrow + 1, ws.max_row + 1):
        v = ws.cell(r, key + 1).value
        if v in (None, ""):
            continue
        s = by_sku.get(str(v).strip())
        st["rows"] += 1
        for i, (kind, _) in enumerate(cols):
            if s is None:
                continue
            if kind == "phx":
                val = phx_brief(phx.get(s["pzn"])) if s["pzn"] else None
                st["Phoenix 有结果"] += val is not None
            else:
                sku = retail.sku_of(src, s)
                sv = {site: retail.retail_values(site, rt.get(site, {}).get(sku))[0]
                      for site in retail.SITES if sku in rt.get(site, {})}
                val = retail.brief(sv) if sv else None
                if sv:
                    st["复查"] += 1
                    st["复查有货"] += any(retail.has_stock(x) for x in sv.values())
            ws.cell(r, start + i, val)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb.save(out_path)
    return st


# ---------------------------------------------------------------- CLI

def _safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")[:60] or "PZN"


def main(argv=None):
    ap = argparse.ArgumentParser(description="Phoenix 查价：抽 PZN / 查询结果出表（门户查询在浏览器里跑 runner.js）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a1 = sub.add_parser("pzns", help="从 Excel/CSV（或直接给 PZN）抽 PZN，写 phoenix_src_<名>.json 并打印 PZN 列表")
    a1.add_argument("sources", nargs="+", help="Excel/CSV 文件，或 8 位 PZN")
    a1.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    a2 = sub.add_parser("xlsx", help="原表 JSON + 页面下载的结果 JSON（可多份；有 GEHE 结果就出比价表）→ 出表")
    a2.add_argument("src", help="pzns 子命令写出的 phoenix_src_<名>.json")
    a2.add_argument("results", nargs="+", help="runner.js / gehe_runner.js 下载的结果 JSON（分批跑的都给上，同一来源后面的覆盖前面的）")
    a2.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    a3 = sub.add_parser("retail", help="选出 Phoenix 查不到 + 没有 PZN 的行，从 Odoo（只读）取 EAN / 德语品名 / 税率，"
                                        "写 retail_list_<名>.json 并打印给页面里 RTL.start 的清单")
    a3.add_argument("src", help="pzns 子命令写出的 phoenix_src_<名>.json")
    a3.add_argument("results", nargs="*", help="Phoenix 的结果 JSON（runner.js 下载的）；给了 --done-col 就不用")
    a3.add_argument("--done-col", help="不用 Phoenix 结果 JSON，按原表里已有的结果列（列名或其开头）选行：空或写「查不到」的复查")
    a3.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    a4 = sub.add_parser("brief", help="按 1 店表格样式出简版表：复制原表，加 Phoenix 库存 / 效期列和 / 或 dm / Rossmann 列，不标色不加提示")
    a4.add_argument("table", help="原表 xlsx（pzns 用的那张）")
    a4.add_argument("src", help="pzns 子命令写出的 phoenix_src_<名>.json")
    a4.add_argument("results", nargs="+", help="Phoenix / dm / Rossmann 结果 JSON")
    a4.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    a = ap.parse_args(argv)
    outdir = a.outdir or os.path.join(ROOT, "output", f"{dt.date.today():%Y%m%d}")

    if a.cmd == "pzns":
        src, no_pzn, dup = collect(a.sources)
        if not src["rows"]:
            raise SystemExit("✗ 一个 PZN 都没抽到")
        os.makedirs(outdir, exist_ok=True)
        path = os.path.join(outdir, f"phoenix_src_{_safe(src['name'])}.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(src, f, ensure_ascii=False)
        q = query_list(src)
        print(f"要查的 PZN {len(q)} 个（原表有 PZN 的行 {len(src['rows'])}，其中 PZN 重复 {dup} 行）；没有 8 位 PZN 的行 {no_pzn}")
        print(f"原表行 → {path}")
        print(json.dumps(q))
        return 0

    with open(a.src, encoding="utf-8") as f:
        src = json.load(f)
    if src.get("tool") != "phoenix_lookup_src":
        raise SystemExit(f"✗ {a.src}: 不是 pzns 子命令写出的文件")
    res, partial = load_all(a.results)
    day = f"{dt.date.today():%Y%m%d}"

    if a.cmd == "brief":
        stem = os.path.splitext(os.path.basename(a.table))[0]
        kinds = (["Phoenix库存效期"] if res["phoenix"] else []) + (["dm_Rossmann复查"] if res["retail"] else [])
        path = unique_path(os.path.join(outdir, f"{_safe(stem)}_{'_'.join(kinds)}_{day}.xlsx"))
        st = build_brief(a.table, src, res["phoenix"], res["retail"], path, dt.date.today())
        print(f"→ {path}")
        print(f"共 {st['rows']} 行：Phoenix 有结果 {st['Phoenix 有结果']}；dm / Rossmann 复查 {st['复查']}，其中有货 {st['复查有货']}")
        return 0

    if a.cmd == "retail":
        if "rest" not in src:
            print("⚠ 这个 src 文件是旧版 pzns 写的，没记没有 PZN 的行；要一起复查就重跑 pzns")
        if a.done_col:
            idx = next((i for i, h in enumerate(src["header"]) if h.startswith(a.done_col)), None)
            if idx is None:
                raise SystemExit(f"✗ 原表没有以「{a.done_col}」开头的列：{src['header']}")
            tg = retail.targets_by_col(src, idx)
        elif not res["phoenix"]:
            raise SystemExit("✗ 没给 Phoenix 结果文件（或用 --done-col 按原表结果列选行）")
        else:
            tg = retail.targets(src, res["phoenix"])
        if not tg:
            print("没有要复查的行（Phoenix 都查出了结果、原表也都有 PZN）")
            return 0
        from common.odoo_query import connect
        items, missing = retail.odoo_items(connect(verbose=False), [k for k, _ in tg])
        why = dict(tg)
        for it in items:
            it["why"] = why[it["sku"]]
        path = os.path.join(outdir, f"retail_list_{_safe(src['name'])}.json")
        os.makedirs(outdir, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"tool": "retail_list", "items": items, "missing": missing}, f, ensure_ascii=False, indent=1)
        n_pzn = sum(v != "原表没有 PZN" for v in why.values())
        print(f"要复查 {len(tg)} 个货号（Phoenix 查不到 / 无结果 {n_pzn}，原表没有 PZN {len(tg) - n_pzn}）；"
              f"Odoo 找到 {len(items)}，其中没有 EAN {sum(not i['ean'] for i in items)}（只能按品名搜）")
        if missing:
            print(f"⚠ Odoo 里按内部参考找不到、不复查: {', '.join(missing)}")
        print(f"清单 → {path}")
        print(json.dumps([{k: it[k] for k in ("sku", "ean", "name", "rate")} for it in items], ensure_ascii=False))
        return 0

    if res["gehe"]:
        kind = "比价" if res["phoenix"] else "GEHE查询"
        path = unique_path(os.path.join(outdir, f"{kind}_{_safe(src['name'])}_{day}.xlsx"))
        st = build_compare(src, res["phoenix"], res["gehe"], path, res["retail"])
        print(f"→ {path}")
        msg = f"共 {st['rows']} 行（{st['pzn']} 个 PZN）："
        if res["phoenix"]:
            msg += (f"Phoenix 有货 {st['Phoenix 有货']}，GEHE 有货 {st['GEHE 有货']}；1 件价 Phoenix 较低 {st['Phoenix 较低']}、"
                    f"GEHE 较低 {st['GEHE 较低']}、相同 {st['相同']}；")
        else:
            msg += f"GEHE 有货 {st['GEHE 有货']}；"
        print(msg + f"GEHE 有效期 {st['GEHE 有效期']}，带提示（黄色）{st['提示']}")
    else:
        path = unique_path(os.path.join(outdir, f"Phoenix查询_{_safe(src['name'])}_{day}.xlsx"))
        st = build(src, res["phoenix"], path, res["retail"])
        print(f"→ {path}")
        print(f"共 {st['rows']} 行（{st['pzn']} 个 PZN）：有货 {st['有货']}，无货 {st['无货']}，有效期 {st['有效期']}，"
              f"有阶梯价 {st['阶梯价']}，带提示（黄色）{st['提示']}，未查询 {st['未查询']}")
    if res["retail"]:
        print(f"dm / Rossmann 复查 {st['复查']} 行：有货 {st['复查有货']}，其中按品名配上（黄色，请核对）{st['复查按品名']}；"
              f"原表没有 PZN 的行 {st['无 PZN']}")
    if partial:
        print(f"⚠ 这些结果文件是中途下载的（批次没跑完）: {', '.join(partial)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
