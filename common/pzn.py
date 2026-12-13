"""PZN 归一（流水线共用）。

ISSUES [整理] B 一期盘点：仓库里叫 pzn8 / norm_pzn / pzn_of 的函数有 7 处，但**语义不同**
（输入有的是 PDF 单元格、有的是 SKU、有的是产品记录，认不出时返回原值 / None / "" 也各不相同），
不能硬并成一个。这里只收**被别的流水线借用**的两个；其余留在各自模块，作为该模块的本地口径。
"""
import re


def pzn8(v):
    """纯数字补零到 8 位，非纯数字原样返回（PDF 单元格 / 用户 --exclude 参数用）。
    原 so_import/so_from_pdf.pzn8，po_import、backfill_ref 借用。"""
    s = str(v).strip()
    return s.zfill(8) if s.isdigit() else s


def norm_pzn(x):
    """从条形码 / Internal Reference / 产品引用里提取 PZN，归一为补零 8 位的可比较键。
    原 reorder/reorder_helper.norm_pzn，dashboard 借用。
    按模式抓（非抓尾数），抓不到返回 None：
      1) `前缀_PZN(x件装)`：`Mucosolvan_02807988` / 销售分析 `[DOPH_12351236x2]`；
      2) 显式 `PZN-02807988`；
      3) 整格就是 7~8 位数字（纯 PZN 清单 / 条形码）。
    金额（`30623.25` 带小数、无下划线）与 12 位后端 id / 13 位 EAN（长度不符）自然抓不到→None。"""
    s = str(x).strip()
    m = re.search(r"_(\d{7,8})(?!\d)", s)           # 前缀_PZN，可带 x件装后缀
    if not m:
        m = re.search(r"PZN[-\s]*(\d{7,8})(?!\d)", s, flags=re.I)  # 显式 PZN 码
    if m:
        return m.group(1).zfill(8)
    s2 = re.sub(r"^PZN[-\s]*", "", s, flags=re.I).strip()
    if re.fullmatch(r"\d{7,8}", s2):                # 整格 7~8 位数字（条形码/PZN 清单）
        return s2.zfill(8)
    return None
