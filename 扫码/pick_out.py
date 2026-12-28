#!/usr/bin/env python3
"""扫码挑包裹：从已打包的托盘里挑出取消 / 有问题的包裹，生成给仓库双击就能用的单文件网页。

    python 扫码/pick_out.py <待拣出.xlsx> [更多…] --all <整批发货表.xlsx> [更多…] --label <客户>
                            [--word 取消|问题包裹] [--add 单号 …] [--maybe 单号 …] [-o 目录] [--replace]

- 待拣出：扫到整屏红 + 报警，要确认「已拿出」。--add 直接补单号（算进总数）；--maybe 不一定在托盘里的
  （照样红屏，但不算进总数，免得永远凑不齐）。
- 整批发货表：同一批全部包裹，减去待拣出的就是「正常」（绿）；已经去掉待拣出的表也行。
  待拣出的单没有产品时，用整批表里的补。
- 其余单号一律黄屏「不在这批里」，记下单号。
- 网页里只放运单号 / PZN / 产品名 / 数量，**不放姓名和订单号**。输入表只读，不连 Odoo。

退出码：0 成功（要留意的以 ⚠ 打印）；1 输入 / 用法错误；2 数据对不上，不出网页。
产出：output/YYYYMMDD/扫码挑包裹_<客户>_YYYYMMDD.html
"""
import argparse
import datetime as dt
import json
import os
import re
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from common.errors import StopError  # noqa: E402

TEMPLATE = os.path.join(HERE, "pick_out.html")
TOKEN = "/*__DATA__*/null"
CODE_HEADS = ("快递单号", "运单号", "物流单号", "箱号")
PZN_HEADS = ("商品PNZ码", "商品PZN码", "PZN", "商品SKU")
NAME_HEADS = ("商品名称匹配", "商品名称", "产品名", "产品名称")
QTY_HEADS = ("销售数量", "数量", "件数")
CODE_RE = re.compile(r"([A-Z]{0,6})(\d{6,30})")


def norm(v):
    """单号：去掉所有空白（表里常带前后空格），转大写。"""
    return re.sub(r"\s", "", "" if v is None else str(v)).upper()


def text(v):
    return "" if v is None else str(v).strip()


def pzn(v):
    s = re.sub(r"^PZN[-_ ]*", "", text(v), flags=re.I)
    return s.zfill(8) if re.fullmatch(r"\d{6,7}", s) else s


def qty(v, where):
    if v is None or text(v) == "":
        return ""
    try:
        f = float(v)
    except (TypeError, ValueError):
        raise StopError(f"{where}：数量不是数字：{v!r}")
    if f <= 0 or not f.is_integer():
        raise StopError(f"{where}：数量不是正整数：{v!r}")
    return int(f)


def check_code(code, where):
    if not CODE_RE.fullmatch(code):
        raise StopError(f"{where}：运单号格式认不出：{code!r}（要「字母 + 数字」或纯数字）")
    return code


def read_table(path):
    """发货表 → {运单号: [(PZN, 产品名, 数量), …]}，一包多品占多行。表头在前 15 行里找。"""
    base = os.path.basename(path)
    wb = load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        rows = list(ws.iter_rows(values_only=True))
        for i, row in enumerate(rows[:15]):
            heads = [norm(c) for c in row]
            col = {k: next((heads.index(h) for h in hs if h in heads), None)
                   for k, hs in (("code", CODE_HEADS), ("pzn", PZN_HEADS), ("name", NAME_HEADS), ("qty", QTY_HEADS))}
            if col["code"] is not None:
                break
        else:
            continue

        def cell(r, k):
            return r[col[k]] if col[k] is not None else None
        out = {}
        for n, r in enumerate(rows[i + 1:], i + 2):
            where = f"{base}「{ws.title}」第 {n} 行"
            code, item = norm(cell(r, "code")), (pzn(cell(r, "pzn")), text(cell(r, "name")))
            if not code:
                if item[0]:
                    raise StopError(f"{where}：有产品但没有运单号")
                continue
            out.setdefault(check_code(code, where), []).append((*item, qty(cell(r, "qty"), where)))
        if not out:
            raise StopError(f"{base}「{ws.title}」：没有一行有运单号")
        return out
    raise StopError(f"{base}：找不到运单号列（认：{' / '.join(CODE_HEADS)}）")


def merge(paths):
    """多份表合成一份；同一单出现在两份表里，内容必须一样。"""
    out = {}
    for p in paths:
        for code, items in read_table(p).items():
            if code in out and sorted(map(str, out[code])) != sorted(map(str, items)):
                raise StopError(f"{code} 在两份表里的产品 / 数量不一样")
            out[code] = items
    return out


def row_of(code, items):
    """一包裹一行 [运单号, PZN, 产品名, 数量]；多品时产品名里带各自数量。"""
    if not items:
        return [code, "", "", ""]
    if len(items) == 1:
        return [code, *items[0]]
    qs = [q for *_, q in items]
    return [code, " / ".join(dict.fromkeys(p for p, *_ in items if p)),
            "；".join(f"{n or p} × {q}" if q != "" else (n or p) for p, n, q in items),
            "" if "" in qs else sum(qs)]


def build_data(pull, whole, add=(), maybe=(), word="取消", label="", key=""):
    """→ (网页数据, ⚠ 列表)。"""
    warn = []
    add = list(dict.fromkeys(check_code(norm(c), "--add") for c in add))
    maybe = list(dict.fromkeys(check_code(norm(c), "--maybe") for c in maybe))
    codes = list(dict.fromkeys([*pull, *add]))
    both = [c for c in maybe if c in codes]
    if both:
        raise StopError("既在待拣出里又写了 --maybe：" + "、".join(both))
    inside = [c for c in codes if c in whole]
    outside = [c for c in codes if c not in whole]
    if inside and outside:
        warn.append(f"待拣出有 {len(outside)} 单不在整批发货表里，确认单号没抄错：" + "、".join(outside))
    for c in pull:
        if c in whole and sorted(map(str, pull[c])) != sorted(map(str, whole[c])):
            warn.append(f"{c} 的产品 / 数量和整批发货表不一样，网页按待拣出的显示")

    def row(c):
        items = pull.get(c) or []
        return row_of(c, items if any(p or n for p, n, _ in items) else whole.get(c, items))
    rows, mrows = [row(c) for c in codes], [row(c) for c in maybe]
    blank = [r[0] for r in rows + mrows if not (r[1] or r[2])]
    if blank:
        warn.append(f"{len(blank)} 单查不到产品，红屏会显示「产品不明」：" + "、".join(blank))
    normal = [row_of(c, items) for c, items in whole.items() if c not in codes and c not in maybe]
    for r in normal:                                # 正常单只显示品名，PZN 用不上
        r[1], r[2] = "", r[2] or r[1]
    if not normal:
        raise StopError("整批发货表减去待拣出后一单不剩：是不是把待拣出的表当成整批表了")
    fmts = {}
    for c in [*codes, *maybe, *whole]:
        p, d = CODE_RE.fullmatch(c).groups()
        fmts.setdefault((p, len(d)), []).append(c)
    for (p, n), cs in fmts.items():
        if len(cs) == 1 and len(fmts) > 1 and any(q == p for q, m in fmts if m != n):
            warn.append(f"{cs[0]} 的位数和其他 {p} 单号不一样，确认没抄错")
    return dict(label=label, word=word, key=key, formats=[list(f) for f in fmts],
                cancel=rows, maybe=mrows, normal=normal), warn


def count_warnings(paths):
    """文件名写了「n 单」就和表里的包裹数对一下。"""
    out = []
    for p in paths:
        m = re.findall(r"(\d+)\s*单", os.path.basename(p))
        have = len(read_table(p))
        if m and have not in map(int, m):
            out.append(f"{os.path.basename(p)}：文件名写 {m[0]} 单，表里是 {have} 单；差的那几单扫到会是黄屏")
    return out


def render(data):
    with open(TEMPLATE, encoding="utf-8") as f:
        html = f.read()
    if html.count(TOKEN) != 1:
        raise RuntimeError("模板 pick_out.html 里的数据占位符不见了")
    return html.replace(TOKEN, json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c"))


def old_pull(path):
    """已有网页里的待拣出单号（防止同名覆盖掉另一批）。"""
    with open(path, encoding="utf-8") as f:
        m = re.search(r"^const DATA = (\{.*\});$", f.read(), re.M)
    return {r[0] for r in json.loads(m[1])["cancel"]} if m else set()


def run(pull, whole, label, word="取消", add=(), maybe=(), outdir=None, replace=False, today=None):
    day = f"{today or dt.date.today():%Y%m%d}"
    label = re.sub(r'[\\/:*?"<>|\s]+', "_", label).strip("_")
    if not label:
        raise StopError("--label 不能是空的")
    data, warn = build_data(merge(pull), merge(whole), add, maybe, word, label, f"pick-out-{label}-{day}")
    warn += count_warnings([*pull, *whole])
    path = os.path.join(outdir or os.path.join(ROOT, "output", day), f"扫码挑包裹_{label}_{day}.html")
    if os.path.exists(path) and not replace:
        lost = old_pull(path) - {r[0] for r in data["cancel"]}
        if lost:
            raise StopError(f"{os.path.basename(path)} 已经有了，而且里面有 {len(lost)} 单不在这次的待拣出里。"
                            "另一批就换个 --label（如 客户_第2批）；确实要改掉旧的加 --replace")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    html = render(data)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(html)
    return path, data, warn


def main(argv=None):
    ap = argparse.ArgumentParser(description="扫码挑包裹：生成给仓库用的单文件网页")
    ap.add_argument("pull", nargs="+", help="待拣出的表（xlsx，可多份）")
    ap.add_argument("--all", nargs="+", required=True, dest="whole", help="同一批的整批发货表（xlsx，可多份）")
    ap.add_argument("--label", required=True, help="客户名，进文件名和网页标题")
    ap.add_argument("--word", default="取消", help="红屏上的字：<word>，拿出来（默认 取消）")
    ap.add_argument("--add", nargs="+", default=[], help="表里没有、另外补的待拣出单号")
    ap.add_argument("--maybe", nargs="+", default=[], help="不一定在托盘里的单号：照样红屏，不算进总数")
    ap.add_argument("-o", "--outdir", help="输出目录（默认 output/YYYYMMDD）")
    ap.add_argument("--replace", action="store_true", help="同名网页里有别的待拣出单也覆盖")
    a = ap.parse_args(argv)
    try:
        path, d, warn = run(a.pull, a.whole, a.label, a.word, a.add, a.maybe, a.outdir, a.replace)
    except StopError as e:
        print(f"✗ {e}")
        return 2
    except OSError as e:
        print(f"✗ 打不开文件：{e}")
        return 1
    print("| 运单号 | PZN | 产品 | 数量 |\n|---|---|---|---|")
    for r in d["cancel"]:
        print("| " + " | ".join(str(x) for x in (r[0], r[1], r[2] or "产品不明", r[3])) + " |")
    print(f"\n要拿出 {len(d['cancel'])} 单；正常 {len(d['normal'])} 单；不一定在托盘里 {len(d['maybe'])} 单")
    print("单号格式：" + "、".join(f"{p or '纯数字'} + {n} 位" if p else f"纯数字 {n} 位" for p, n in d["formats"]))
    for w in warn:
        print("⚠ " + w)
    print(f"✓ {path}")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
