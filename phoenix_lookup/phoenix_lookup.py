"""Phoenix 查价：按 PZN 批量查 Phoenix Apothekenportal 的进价 / 阶梯价 / 库存 / 效期，出表。

ISSUES: [Phoenix 查价] A。流程写在 .claude/skills/Phoenix查价/SKILL.md。

门户上的查询由 phoenix_lookup/runner.js 在已登录的浏览器页面里完成（用户本人登录，脚本只读、
拦截一切下单指令），结果下载成 JSON。本脚本只做两头的文件活，**不连门户、不连 Odoo**：

  pzns  <Excel/CSV 或 PZN…>          从表里抽 8 位 PZN + 原表行 → phoenix_src_<名>.json，
                                       并打印去重后的 PZN 列表（贴给页面里的 PHX.start）
  xlsx  <phoenix_src_….json> <结果.json…>  页面下载的结果（可多份，分批跑的合起来）+ 原表行 → 出表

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
    names = []
    for s in sources:
        if os.path.isfile(s):
            h, rows = _read_table(s)
            col, is_pzn = pick_pzn_col(h, rows)
            if col is None:
                raise SystemExit(f"✗ {s}: 找不到含 8 位 PZN 的列")
            if head and h != head:
                raise SystemExit(f"✗ {s}: 表头和前一个文件不同，请分开跑")
            head = h
            names.append(os.path.splitext(os.path.basename(s))[0])
            for r in rows:
                p = _cell_pzn(r[col] if col < len(r) else None, is_pzn)
                if not p:
                    no_pzn += 1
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
            "rows": out}, no_pzn, dup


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


def load_results(paths):
    """页面下载的结果 JSON（可多份）→ {pzn: row}，后面的文件覆盖前面的。返回 (dict, 不完整的文件名列表)。"""
    res, partial = {}, []
    for p in paths:
        with open(p, encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, list):          # 兼容 2026-12-10 / 11 会话里手工落盘的纯列表
            rows = d
        elif d.get("tool") == "phoenix_lookup":
            rows = d["rows"]
            if not d.get("complete", True):
                partial.append(os.path.basename(p))
        else:
            raise SystemExit(f"✗ {p}: 不是 phoenix_lookup 的结果文件")
        for r in rows:
            res[str(r["pzn"])] = r
    return res, partial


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


def build(src, results, out_path):
    head = list(HEAD) + [h if h not in HEAD else f"{h}(原表)" for h in src["header"]]
    wb = Workbook()
    ws = wb.active
    ws.title = "Phoenix 查询"
    ws.append(head)
    stats = {"rows": 0, "pzn": len(query_list(src)), "有货": 0, "无货": 0, "有效期": 0, "阶梯价": 0, "提示": 0, "未查询": 0}
    for s in src["rows"]:
        r = results.get(s["pzn"])
        vals, notes = row_values(r)
        ws.append([s["pzn"]] + vals + ["；".join(notes) or None] + list(s["cols"]))
        stats["rows"] += 1
        stats["未查询"] += r is None
        stats["有货"] += vals[6] == "有货"
        stats["无货"] += vals[6] == "无货"
        stats["有效期"] += vals[8] is not None
        stats["阶梯价"] += vals[5] is not None
        if notes:
            stats["提示"] += 1
            for c in ws[ws.max_row][:len(HEAD)]:
                c.fill = WARN
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    widths = [11, 42, 24, 10, 11, 8, 34, 9, 10, 11, 12, 7, 9, 44]
    for i in range(1, len(head) + 1):
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1] if i <= len(widths) else 16
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "@"
        row[3].number_format = row[4].number_format = '#,##0.00 "€"'
        row[5].number_format = "0.00%"
        row[9].number_format = row[10].number_format = "yyyy-mm-dd"
        row[11].number_format = "0%"
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb.save(out_path)
    return stats


# ---------------------------------------------------------------- CLI

def _safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")[:60] or "PZN"


def main(argv=None):
    ap = argparse.ArgumentParser(description="Phoenix 查价：抽 PZN / 查询结果出表（门户查询在浏览器里跑 runner.js）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a1 = sub.add_parser("pzns", help="从 Excel/CSV（或直接给 PZN）抽 PZN，写 phoenix_src_<名>.json 并打印 PZN 列表")
    a1.add_argument("sources", nargs="+", help="Excel/CSV 文件，或 8 位 PZN")
    a1.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    a2 = sub.add_parser("xlsx", help="原表 JSON + 页面下载的结果 JSON（可多份）→ 出表")
    a2.add_argument("src", help="pzns 子命令写出的 phoenix_src_<名>.json")
    a2.add_argument("results", nargs="+", help="runner.js 下载的结果 JSON（分批跑的都给上，后面的覆盖前面的）")
    a2.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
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
    results, partial = load_results(a.results)
    path = unique_path(os.path.join(outdir, f"Phoenix查询_{_safe(src['name'])}_{dt.date.today():%Y%m%d}.xlsx"))
    st = build(src, results, path)
    print(f"→ {path}")
    print(f"共 {st['rows']} 行（{st['pzn']} 个 PZN）：有货 {st['有货']}，无货 {st['无货']}，有效期 {st['有效期']}，"
          f"有阶梯价 {st['阶梯价']}，带提示（黄色）{st['提示']}，未查询 {st['未查询']}")
    if partial:
        print(f"⚠ 这些结果文件是中途下载的（批次没跑完）: {', '.join(partial)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
