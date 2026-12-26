"""运单标签 PDF 按「拣货表+面单」的面单顺序重排的共用部分（erp-private#9）。

vo_orders/sort_labels.py（天猫 LP）和 direct_ship/label_sort.py（直邮 PTYY / SF）都用。
"""
import os

from openpyxl import load_workbook

FACE_SHEET = "面单"
OUT_SUFFIX = "面单（按拣货表排序）"


class MismatchError(ValueError):
    """面单 PDF 与拣货表对不上（CLI 退出码 2）。"""


def pdfium():
    try:
        import pypdfium2
    except ImportError:
        raise ValueError("缺 pypdfium2：pip install -r requirements.txt") from None
    return pypdfium2


def read_order(xlsx, tracking_col, sheet=FACE_SHEET):
    """面单 sheet 的运单号顺序（去重，取首次出现）。按列名取，不依赖列位置。"""
    wb = load_workbook(xlsx, read_only=True, data_only=True)
    if sheet not in wb.sheetnames:
        raise ValueError(f"{os.path.basename(xlsx)} 里没有「{sheet}」sheet，不是拣货表+面单？")
    rows = wb[sheet].iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(rows, [])]
    if tracking_col not in header:
        raise ValueError(f"「{sheet}」sheet 缺「{tracking_col}」列")
    col = header.index(tracking_col)
    order = []
    for r in rows:
        t = str(r[col]).strip() if col < len(r) and r[col] is not None else ""
        if t:
            order.append(t)
    wb.close()
    if not order:
        raise ValueError(f"「{sheet}」sheet 没有运单号")
    return list(dict.fromkeys(order))


def index_pages(scans):
    """scans: [(pdf 路径, [每页运单号列表])]（列表而非 dict：同一文件选两次也要报出来）。
    → ({运单号: (路径, 页下标)}, [(位置, 该页运单号列表)] 没有或多于一个的页, [(运单号, 先出现处, 又出现处)] 重复)。"""
    loc, odd, dup = {}, [], []
    where = (lambda p, i: f"{os.path.basename(p)} 第 {i + 1} 页")
    for path, pages in scans:
        for i, nos in enumerate(pages):
            if len(nos) != 1:
                odd.append((where(path, i), nos))
            elif nos[0] in loc:
                dup.append((nos[0], where(*loc[nos[0]]), where(path, i)))
            else:
                loc[nos[0]] = (path, i)
    return loc, odd, dup


def out_path(xlsx, outdir=None):
    stem = os.path.splitext(os.path.basename(xlsx))[0]
    stem = stem.replace("拣货表+面单", OUT_SUFFIX) if "拣货表+面单" in stem else f"{stem} {OUT_SUFFIX}"
    return os.path.join(outdir or os.path.dirname(os.path.abspath(xlsx)), stem + ".pdf")
