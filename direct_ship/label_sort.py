#!/usr/bin/env python3
"""直邮运单标签 PDF 按「拣货表+面单」的面单顺序重排、合并成一份（erp-private#9）。

    python3 -m direct_ship.label_sort <…拣货表+面单.xlsx> <标签> [<标签> ...] [-o 目录] [--allow-missing]

<标签> = PDF、客户发来的 zip（不用解压），或放 PDF 的文件夹；一份多页或一单一份都行。
拣货表+面单 由 `order_pool plan` / `scanlist` 产出。每页认一个运单号（PTYY + 11 位 / SF + 13 位）：
先读文字层，没有就读页面上的一维码（有的客户的 PDF 整页是图片）。原 PDF / xlsx 只读。

和天猫（vo_orders/sort_labels.py）不同：待发订单跨好几天，PDF 里会有已经寄出的单，所以
**PDF 多出来的页不排进去，只列出来**；面单上有、PDF 里没有的仍然停下（退出码 2），
确认就是没有时加 --allow-missing，把有的先排出来。同一运单两页、一页多个运单号也停下。

退出码：0 成功（要留意的以 ⚠ 打印）；1 输入 / 用法错误；2 对不上，不出 PDF。
"""
import argparse
import os
import re
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from common import label_pdf as L  # noqa: E402
from common.log import say  # noqa: E402

TRACK_COL = "运单号"
TRACK = r"PTYY\d{11}|SF\d{13}"               # 和扫码页 CHANNELS 的直邮两种一致
TEXT_RE = re.compile(rf"(?<![A-Za-z0-9])(?:{TRACK})(?!\d)")
SCALES = (4, 3, 6)                           # 读一维码的渲染倍数，前一个读不出再试下一个


def page_tracks(page):
    """一页 → 运单号列表（去重）。"""
    tp = page.get_textpage()
    nos = list(dict.fromkeys(TEXT_RE.findall(tp.get_text_bounded())))
    if nos:
        return nos
    from direct_ship.code128 import decode_image
    for s in SCALES:
        img = page.render(scale=s, grayscale=True).to_numpy()
        img = img[:, :, 0] if img.ndim == 3 else img
        nos = [t for t in decode_image(img) if re.fullmatch(TRACK, t)]
        if nos:
            return nos
    return []


def load_pdfs(paths):
    """PDF / zip / 文件夹 → {名字: 内容 bytes}。zip 只在内存里读，不解压到磁盘。"""
    out = {}

    def add(name, data):
        if name in out:
            raise L.MismatchError(f"同一份 PDF 选了两次，没有生成 PDF：{name}")
        out[name] = data
    ok = (lambda n: n.lower().endswith(".pdf") and not os.path.basename(n).startswith("."))
    for p in map(os.path.abspath, paths):
        if os.path.isdir(p):
            files = [os.path.join(d, n) for d, _, ns in os.walk(p) for n in ns if ok(n)]
        elif p.lower().endswith(".zip") and os.path.isfile(p):
            try:
                with zipfile.ZipFile(p) as z:
                    files = [n for n in z.namelist() if ok(n)]
                    for n in files:
                        add(os.path.join(p, n), z.read(n))
            except (zipfile.BadZipFile, RuntimeError) as e:
                raise ValueError(f"zip 打不开：{p}（{e}）") from None
            if not files:
                raise ValueError(f"{p} 里没有 PDF")
            continue
        elif os.path.isfile(p):
            files = [p]
        else:
            raise ValueError(f"找不到 {p}")
        if not files:
            raise ValueError(f"{p} 里没有 PDF")
        for f in sorted(files):
            with open(f, "rb") as h:
                add(os.path.normcase(f), h.read())
    return out


def scan_pdf(src):
    """src: 路径或 bytes → 每页的运单号列表。"""
    doc = L.pdfium().PdfDocument(src)
    try:
        return [page_tracks(p) for p in doc]
    finally:
        doc.close()


def _some(xs, n=10):
    return "、".join(xs[:n]) + (f"… 共 {len(xs)} 个" if len(xs) > n else "")


def plan(order, scans, allow_missing=False):
    """→ ([(pdf 路径, 页下标)] 按 order 排, 提示)。对不上抛 MismatchError，列全所有问题。"""
    loc, odd, dup = L.index_pages(scans)
    want = set(order)
    missing = [t for t in order if t not in loc]
    extra = [t for t in loc if t not in want]
    blank = [w for w, nos in odd if not nos]
    probs = [f"{w}：有多个运单号 {'、'.join(nos)}" for w, nos in odd if want & set(nos)]
    probs += [f"{t} 重复：{a} 与 {b}" for t, a, b in dup if t in want]
    if missing and not allow_missing:
        probs.append(f"面单上有、PDF 里没有 {len(missing)} 单：" + "、".join(missing))
        if blank:
            probs.append("下面这些页读不出运单号，缺的单可能就在里面：" + _some(blank))
    if len(missing) == len(order):
        probs.append("PDF 里一单都没对上，是不是选错了文件")
    if probs:
        raise L.MismatchError("标签 PDF 与面单对不上，没有生成 PDF：\n  " + "\n  ".join(probs))
    warns = []
    if missing:
        warns.append(f"缺 {len(missing)} 单的标签，没排进去：" + "、".join(missing))
    if blank:
        warns.append(f"{len(blank)} 页读不出运单号，没排进去：" + _some(blank))
    if extra:
        warns.append(f"PDF 里有 {len(extra)} 单不在面单上，没排进去（已寄出 / 已取消，或客户的发货表还没导入）：" + _some(extra))
    return [loc[t] for t in order if t in loc], warns


def run(xlsx, pdfs, outdir=None, allow_missing=False):
    """→ (输出路径, 日志行)。"""
    out, data = L.out_path(xlsx, outdir), load_pdfs(pdfs)
    if os.path.normcase(os.path.abspath(out)) in data:
        raise ValueError(f"输出文件就是输入之一，请别把上次合并出的 PDF 再选进来：{out}")
    order = L.read_order(xlsx, TRACK_COL)
    pdfium = L.pdfium()
    scans = []
    for p, b in data.items():
        try:
            scans.append((p, scan_pdf(b)))
        except pdfium.PdfiumError as e:
            raise ValueError(f"PDF 打不开：{os.path.basename(p)}（{e}）") from None
    picks, warns = plan(order, scans, allow_missing)
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    docs, new = {p: pdfium.PdfDocument(data[p]) for p in {p for p, _ in picks}}, pdfium.PdfDocument.new()
    try:
        for p, i in picks:
            new.import_pages(docs[p], [i])
        new.save(out)
    finally:
        new.close()
        for d in docs.values():
            d.close()
    return out, [f"✓ 标签 PDF {len(data)} 份 {sum(len(x) for _, x in scans)} 页，面单 {len(order)} 单，排好 {len(picks)} 页"] \
        + [f"⚠ {w}" for w in warns]


def main(argv=None):
    ap = argparse.ArgumentParser(description="直邮运单标签 PDF 按拣货表+面单的顺序重排、合并成一份")
    ap.add_argument("xlsx", help="order_pool plan / scanlist 产出的 …拣货表+面单.xlsx")
    ap.add_argument("pdfs", nargs="+", help="客户发来的运单标签：PDF / zip / 文件夹（可多份）")
    ap.add_argument("-o", "--out", help="产出目录（默认 xlsx 同目录）")
    ap.add_argument("--allow-missing", action="store_true", help="有的单没有标签也先出 PDF")
    a = ap.parse_args(argv)
    try:
        out, lines = run(a.xlsx, a.pdfs, a.out, a.allow_missing)
    except L.MismatchError as e:
        say(f"✗ 停下：{e}")
        return 2
    except (ValueError, OSError) as e:
        say(f"✗ {e}")
        return 1
    for l in lines + [f"→ {out}"]:
        say(l)
    return 0


if __name__ == "__main__":
    sys.exit(main())
