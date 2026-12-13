"""德文订单 / 账单 PDF 的通用读取（原在 so_import/so_from_pdf.py，po_import 整套借用）。"""
import sys
from decimal import Decimal

from common.errors import StopError
from common.pzn import pzn8


def de_num(s):
    """德式数字 `2.262,53` → Decimal('2262.53')。"""
    return Decimal(s.replace(".", "").replace(",", "."))


def read_pdf(path):
    try:
        import pdfplumber
    except ImportError:
        sys.exit("缺 pdfplumber：pip install -r requirements-pdf.txt")
    with pdfplumber.open(path) as pdf:
        return [pg.extract_text() for pg in pdf.pages]


def apply_exclude(lines, exclude):
    """剔除用户指定的 PZN；指定了 PDF 里没有的 PZN 视为笔误，停下。"""
    exclude = {pzn8(p) for p in exclude}
    unknown = exclude - {l["pzn"] for l in lines}
    if unknown:
        raise StopError(f"--exclude 里的 PZN 不在 PDF 上：{sorted(unknown)}")
    return ([l for l in lines if l["pzn"] not in exclude],
            [l for l in lines if l["pzn"] in exclude])
