#!/usr/bin/env python3
"""在 step4_merge 分流基础上生成「拣货表+面单」workbook (输出表 A)。

用法:
    python3 build_excel.py <erp[,erp2]> <完整天猫导出> [out.xlsx] [--po 采购单导出] [--limit-vo N] [--limit-gw N]
    python3 build_excel.py --reorder-only <完整天猫导出> --po <采购单导出> [--outdir DIR]   # 只出补货预判清单，缺省输出到 vo_orders/output/YYYYMMDD
默认输出: output/拣货表+面单.xlsx
"""
import sys, os, re
from datetime import date
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # 让 common/ 可导入
from common.xlsx import (PRINT_HL, BORDER, CENTER, LEFT_BOTTOM, LEFT_CENTER,  # noqa: E402
                         FONT, SMALL_FONT, HEAD_FONT, ROW_H,
                         style_sheet, write_df, unique_path, write_simple, apply_print)
from common.vendor import short_vendor, vendor_map  # noqa: E402
# 采购画像 2026-08-01 搬去 common/po——FS 回写也要用，不该长在 VOTool 私有模块里
from common.po import (PO_COLS, PO_NOISE_PATS,  # noqa: E402,F401
                       _po_base_sku, load_po_stats)
import step4_merge as s4  # noqa: E402
import safety_dynamic as SD  # noqa: E402

# 面单列（顺序即 A..F），末尾加空白「仓库备注」
FACE_COLS = [
    (s4.ERP_ORDER_REF, "Order Reference"),
    (s4.ERP_TRACKING,  "VO Tracking No"),
    (s4.ERP_INTERNAL,  "Internal Reference"),
    (s4.ERP_PICKING,   "Picking Name"),
    (s4.ERP_QTY,       "Quantity"),
    (s4.ERP_DELIVERY,  "VO Delivery Type"),
]
WAREHOUSE_NOTE = "仓库备注"

# 操作员打印前手工调好的列宽（取自样表 2026年07月03日VO162单 拣货表+面单.xlsx），
# 按表头名固定，让程序直接输出成品宽度，打印前无需再拖列。未列出的列仍按内容自动算宽。
PICK_WIDTHS = {
    "Internal Reference": 31.0,
    "Picking Name": 22.88671875,
    "Barcode": 22.77734375,
    "Quantity": 8.21875,
    "Quantity On Hand": 7.88671875,
}
FACE_WIDTHS = {
    "序号": 12.0,
    "Order Reference": 35.0,
    "VO Tracking No": 26.0,
    "Internal Reference": 29.6640625,
    "Picking Name": 18.88671875,
    "Quantity": 8.109375,
    "VO Delivery Type": 8.43,  # 样表为 Excel 默认宽（未拖动）
    "仓库备注": 12.0,
}


def build_picking(facesheet):
    """扁平单层：一行一个 SKU。"""
    g = facesheet.groupby(s4.ERP_INTERNAL, sort=False)
    out = g.agg(**{
        "Picking Name":     (s4.ERP_PICKING,  "first"),
        "Barcode":          (s4.ERP_BARCODE,  "first"),
        "Quantity":         (s4.ERP_QTY,      "sum"),
        "Quantity On Hand": (s4.ERP_ONHAND,   "max"),
    }).reset_index().rename(columns={s4.ERP_INTERNAL: "Internal Reference"})
    # 数量统一整数，消除 csv(1.0) 与 xlsx(1) 的显示差异
    for c in ("Quantity", "Quantity On Hand"):
        out[c] = pd.to_numeric(out[c], errors="coerce").round().astype("Int64")
    # 按 Internal Reference 升序，便于捡货员按货号顺序拣货(扁平表行间独立，排序不影响数据)
    out = out.sort_values("Internal Reference", key=lambda s: s.astype(str).str.lower(),
                          kind="stable").reset_index(drop=True)
    return out


ERP_NAME = "Order Lines/Product/Name"
# 订货预判用字段(员工在 ERP 订单导出时勾上这 3 个产品级列；缺则跳过订货清单)
ERP_FS     = "Order Lines/Product/FS"            # 供应商(去谁家订)
ERP_SAFETY = "Order Lines/Product/Safety Stock"  # 静态安全库存，2026-11-08 起不再读(ISSUES 安全库存 A)
ERP_REMARK = "Order Lines/Product/Supply Remark" # 备注(可能过期，仅背景)


def build_nogoods_helper(facesheet):
    """无货勾选表：与面单**完全同版式**(同列、同顺序，套用时同合并/同标色)，仅在最前面加一列
    『无货(1=缺货)』0/1 标注(默认 0=有货，缺货填 1)。
    动机：仓库返回的纸质文档就是面单版式；屏幕表与纸面单一致，操作员对着纸面单逐行填 0/1，
    不会因两表版式不同而错位/输错。
    stage2.classify_return 按标注列(表头『无货』前缀)+ 行内 SCP 键(Order Reference 含 SCP)读取，
    与本表的具体结构解耦，故改版式不影响其判定。
    注：休眠的 build_shortage()/read_marked() 仍按旧列名(SKU/商品名/数量)取数，未来复活缺货记录
    阶段时需改读面单版列名(Internal Reference/Quantity 等)。"""
    out = build_facesheet(facesheet)  # 与面单完全同列(含序号/仓库备注)
    out.insert(0, "无货(1=缺货)", 0)  # 数字 0/1，全 Excel 版本通用；标无货填 1
    return out


def _first_nonempty(s):
    """组内第一个非空值(跳过 NaN/空串)，全空返回空串。"""
    for x in s:
        if pd.notna(x) and str(x).strip():
            return x
    return ""


PENDING_COLS = ["待出库", "在途", "预计可用", "预测缺口"]

# PZN 变更后新 PZN 永远更新在 Name 里(最准)，写法杂：`(new PZN 19231788)` / `(PZN18487422)` /
# `（NEW PZN 17867499)`。Picking Name 不可靠(`PZN：87422` 只写后 5 位)，不作提取源(ISSUES 补货预判 C)。
NAME_PZN_RE = re.compile(r"PZN\s*[:：]?\s*(\d{7,8})(?!\d)", re.I)


def _name_pzn(name):
    m = NAME_PZN_RE.search(str(name or ""))
    return m.group(1).zfill(8) if m else ""


def _barcode_vendor(fs):
    """Barcode 只在 DM / Rossmann 才用(去官网搜产品图发采购群)。FS 多家以 / 分隔，按段精确匹配，
    Rossmann 实测有 ROSSMANN/Rossmann/ROSSMAN 三种拼法；DMS 之类不会误中。"""
    for t in str(fs or "").split("/"):
        t = t.strip().upper()
        if t == "DM" or t.startswith("ROSSMAN"):
            return True
    return False


# 这几列按内容收窄(用户每次都手动拖窄)：宽度 = 内容最长者，但不窄于表头最长的单词——
# 表头会换行，单词本身断不开(ISSUES 补货预判 C)。Name 挪到末尾、长文案，固定宽度换行。
# 值 = 该列宽度上限：按最长值算会被一两条长文案撑开(整串供应商全名、长备注)，
# 超过上限的换行显示，行高由 write_simple(wrap_rows=True) 按折行数放大(ISSUES 补货预判 D)。
REORDER_FIT_COLS = {"PZN": 45, "Quantity On Hand": 45, SD.COL_AVG: 45, SD.COL_SAFETY: 45, SD.COL_KITS: 22,
                    "FS": 18, "Supply Remark": 36, "供应商(次数)": 20, "最低价供应商": 16,
                    "最近一次采购": 22, "Picking Name": 22}
REORDER_FIXED_W = {"Name": 30}
REORDER_HEADER_H = 60   # 收窄后表头最多折三行


def _text_w(s, ascii_w):
    """15 号字下的 Excel 列宽单位(1 单位 ≈ 默认字体一个数字宽)：ASCII 约 1.4、中文约 2.8。"""
    return sum(2.8 if ord(ch) > 0x2E80 else ascii_w for ch in str(s))


def _fit_width(series, header, cap=45):
    """内容要一行放下(单元格开着换行，窄了会把 8 位 PZN 拆成两行——2026-10-27 用户实测报出)；
    表头只给**英文单词**保底(英文按词换行、断不开)，中文表头可逐字折行、不撑宽
    (「最低价供应商」六个字曾把只装一两个字母的列撑到 12)。"""
    vals = [str(v) for v in series if str(v) not in ("", "<NA>", "nan")]
    w = max([_text_w(v, 1.45) for v in vals] or [0])
    words = re.findall(r"[A-Za-z]+", str(header))
    w = max(w, max([_text_w(t, 1.35) for t in words] or [0]), 2.8 * 2)   # 至少容两个汉字
    return min(cap, round(w + 1.5, 1))


def reorder_widths(df):
    out = dict(REORDER_FIXED_W)
    out.update({c: _fit_width(df[c], c, cap) for c, cap in REORDER_FIT_COLS.items() if c in df})
    return out


# safety_dynamic.BASE_TEXT_FIELDS(Odoo 字段) → ERP 订单导出列名
KIT_BASE_COLS = {"barcode": s4.ERP_BARCODE, "name": ERP_NAME, "description9": s4.ERP_PICKING,
                 "ihtct_fs": ERP_FS, "supply_remark": ERP_REMARK}


def merge_kits(erp, kits, onhand, base_text=None):
    """套件行并进基础品(ISSUES 安全库存 A)：Internal Reference 换成基础品、Quantity × BoM 系数、
    On Hand 换成基础品在手(Odoo 现拉；拉不到留空，由同组基础品行的导出值顶上)。
    base_text(可选，{基础品 SKU: {Odoo 字段: 值}})：套件行的 Barcode/Name/Picking Name/FS/Supply Remark
    换成基础品自己的(基础品该字段空才留套件的)——当天只有套件订单、没有基础品行时也不会空(ISSUES 补货预判 F)。
    基础品行排在前面，文本列取 _first_nonempty 时优先用基础品自己的。
    新增 `_kit` 列记来源(如 `A_GW×1`)，聚合成「含套件」。"""
    e = erp.copy()
    ref = e[s4.ERP_INTERNAL].astype(str).str.strip()
    hit = ref.map(kits)
    is_kit = hit.notna()
    e["_kit"] = ""
    if is_kit.any():
        base = hit[is_kit].map(lambda t: t[0])
        k = hit[is_kit].map(lambda t: t[1])
        e.loc[is_kit, "_kit"] = [f"{r}×{v:g}" for r, v in zip(ref[is_kit], k)]
        e.loc[is_kit, s4.ERP_QTY] = pd.to_numeric(e.loc[is_kit, s4.ERP_QTY], errors="coerce") * k
        e.loc[is_kit, s4.ERP_ONHAND] = base.map(onhand).astype(float)
        e.loc[is_kit, s4.ERP_INTERNAL] = base
        for f, col in KIT_BASE_COLS.items():
            if col not in e:
                continue
            bv = base.map(lambda b, f=f: ((base_text or {}).get(b) or {}).get(f) or "")
            e.loc[is_kit, col] = bv.where(bv != "", e.loc[is_kit, col])
    e["_is_kit"] = is_kit
    return e.sort_values("_is_kit", kind="stable").drop(columns="_is_kit")


def _join_kits(s):
    return "、".join(dict.fromkeys(v for v in s if v))


def build_reorder(erp, po_stats=None, pending=None, safety=None):
    """补货预判清单(Solo 作战清单·模式一 step 0 盘前预判)：
    把整份 ERP 订单导出按 Internal Reference 聚合，Quantity 求和=今日需求，与 On Hand 比。
    列名与 ERP 原始字段保持一致(短名，同拣货表)，仅算出来的列(今日需求/缺口)用中文。
    按 Internal Reference 升序(与拣货表同序)。第 2 列 PZN 只取 Name 里写着的新 PZN(没变更留空)；
    Barcode 只留 FS 含 DM/Rossmann 的行；Picking Name / Name 挪到末尾待实测定去留(ISSUES 补货预判 C)。需 ERP 导出含 FS/Supply Remark 两列，缺则返回 None。
    po_stats(可选，load_po_stats 产出)：按基础 SKU 尾部追加采购画像列；无记录的 SKU
    标"无采购记录"(信号：新品/长尾需人工找供应商)。缺口只能参考，补货数量始终人为定。
    pending(可选，pending_moves.pull_pending 产出 {SKU: (待出库, 在途)})：On Hand 滞后于实物
    (寄出未做出库、到货未做入库)，故在 缺口 后并列 待出库/在途/预计可用/预测缺口；
    原 缺口 保留，两种口径对照看(ISSUES 补货预判 A)。
    safety(可选，safety_dynamic.pull_safety 产出)：套件并进基础品一行，并按 12 周 VO/GW 零售周均
    出 周均 / 安全库存(2周均，周均<10 不设) 两列，取代 ERP 的静态 Safety Stock(ISSUES 安全库存 A)；
    不传则套件不并、两列不出。ERP 的 Safety Stock 列不再读。"""
    if not all(c in erp.columns for c in (ERP_FS, ERP_REMARK)):
        return None
    if safety is not None:
        erp = merge_kits(erp, safety["kits"], safety["onhand"], safety.get("base_text"))
    aggs = {
        "Picking Name":     (s4.ERP_PICKING, _first_nonempty),
        "Barcode":          (s4.ERP_BARCODE, _first_nonempty),
        "Name":             (ERP_NAME,       _first_nonempty),
        "今日需求":          (s4.ERP_QTY,     "sum"),
        "Quantity On Hand": (s4.ERP_ONHAND,  "max"),
        "FS":               (ERP_FS,         _first_nonempty),
        "Supply Remark":    (ERP_REMARK,     _first_nonempty),
    }
    if safety is not None:
        aggs[SD.COL_KITS] = ("_kit", _join_kits)
    g = (erp.groupby(s4.ERP_INTERNAL, sort=False).agg(**aggs)
         .reset_index().rename(columns={s4.ERP_INTERNAL: "Internal Reference"}))
    for c in ("今日需求", "Quantity On Hand"):
        g[c] = pd.to_numeric(g[c], errors="coerce").round().astype("Int64")
    g["缺口"] = g["今日需求"] - g["Quantity On Hand"]
    # 按 Internal Reference 升序(大小写不敏感、stable)，与拣货表同序，便于逐行对照
    g = g.sort_values("Internal Reference", key=lambda s: s.astype(str).str.lower(),
                      kind="stable").reset_index(drop=True)
    g["PZN"] = g["Name"].map(_name_pzn)
    g["Barcode"] = g["Barcode"].where(g["FS"].map(_barcode_vendor), "")
    cols = ["Internal Reference", "PZN", "Barcode", "今日需求", "Quantity On Hand", "缺口"]
    if pending is not None:
        pm = g["Internal Reference"].astype(str).map(pending)
        for i, c in enumerate(PENDING_COLS[:2]):
            g[c] = pd.to_numeric(pm.map(lambda t, i=i: t[i] if isinstance(t, tuple) else 0),
                                 errors="coerce").fillna(0).round().astype("Int64")
        g["预计可用"] = g["Quantity On Hand"] - g["待出库"] + g["在途"]
        g["预测缺口"] = g["今日需求"] - g["预计可用"]
        cols += PENDING_COLS
    if safety is not None:
        av = g["Internal Reference"].astype(str).map(safety["avg"])
        g[SD.COL_AVG] = av.map(lambda v: round(v, 1) if pd.notna(v) else "")
        g[SD.COL_SAFETY] = av.map(lambda v: SD.safety_of(v) if pd.notna(v) else None)
        g[SD.COL_SAFETY] = g[SD.COL_SAFETY].map(lambda v: "" if v is None or pd.isna(v) else int(v))
        cols += [SD.COL_AVG, SD.COL_SAFETY]
    cols += ["FS", "Supply Remark"]
    if po_stats is not None:
        m = (po_stats.set_index("_sku")
             .reindex(g["Internal Reference"].map(_po_base_sku)))
        for c in PO_COLS:
            g[c] = pd.Series(m[c].values, dtype=object)
        # 无记录 SKU：数字列的 NA/NaN 写不进 openpyxl，置空串
        g[PO_COLS] = g[PO_COLS].where(g[PO_COLS].notna(), "")
        g.loc[g["供应商(次数)"] == "", "供应商(次数)"] = "无采购记录"
        cols += PO_COLS
    if safety is not None:
        cols.append(SD.COL_KITS)
    cols += ["Picking Name", "Name"]
    return g[cols]


def build_facesheet(facesheet):
    df = facesheet[[c for c, _ in FACE_COLS]].copy()
    df.columns = [h for _, h in FACE_COLS]
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce").round().astype("Int64")
    df.insert(0, "序号", facesheet["序号"].values)  # 与无货勾选同一编号
    df[WAREHOUSE_NOTE] = ""
    return df


def build_scanlist(facesheet, ch):
    """扫码回流白名单（订单级）：每单一行，列 序号 / Order Reference / VO Tracking No / 店。
    facesheet 为 SKU 明细行、已含 `序号`；按 Order Reference 去重（Tracking↔Order Reference 严格
    1:1），保留首次出现顺序。拣货面单已剔除无运单+取消，故清单内每单必有 Tracking。
    供仓库扫码 HTML 作封闭白名单：扫 LP(=Tracking) 命中→记 Order Reference。"""
    df = facesheet[["序号", s4.ERP_ORDER_REF, s4.ERP_TRACKING]].copy()
    df.columns = ["序号", "Order Reference", "VO Tracking No"]
    df = df.drop_duplicates("Order Reference").reset_index(drop=True)
    df["店"] = ch
    return df


LP_CHUNK = 100   # 天猫批量下载面单一次最多 100 单


def build_lp_text(facesheet, chunk=LP_CHUNK):
    """LP 号清单（ISSUES: [拣货面单] M）：每行一个 VO Tracking No，顺序与面单 sheet 一致、每单一次
    （取自 build_scanlist，与扫码清单同源同批）；每 chunk 个一段，段间空一行，供操作员整段复制去天猫下载。"""
    lps = [str(t).strip() for t in build_scanlist(facesheet, "")["VO Tracking No"]
           if pd.notna(t) and str(t).strip()]
    parts = ["\n".join(lps[i:i + chunk]) for i in range(0, len(lps), chunk)]
    return ("\n\n".join(parts) + "\n" if parts else ""), len(lps)


# x 后跟数字 = 多件装（x2/x3/x4/x10…）；尾部可再挂店铺后缀（`x2_GW` / `x2_VO`）。
# 2026-09-22：原规则写死 `x\d+$`，把 `Dolormin_02434139x2_GW` 这类漏成单件（实测历史产出里
# 共 4 个 SKU / 25 行受影响），打包员看不到标色。
MULTIPACK_RE = re.compile(r"x\d+(?:_(?:GW|VO))?$", re.I)


def is_multipack(v):
    """多件装 SKU → 标色提醒打包员。"""
    return bool(MULTIPACK_RE.search(str(v)))


def highlight_facesheet(ws, df):
    """三条规则，标记触发的单元格（让仓库知道原因）。
    Delivery Type 目标值按店区分：VO 的包裹标记是 CC，GW 的是 SYB。"""
    col = {name: i + 1 for i, name in enumerate(df.columns)}
    for ridx, (_, row) in enumerate(df.iterrows(), start=2):
        if is_multipack(row["Internal Reference"]):
            ws.cell(ridx, col["Internal Reference"]).fill = PRINT_HL
        if pd.notna(row["Quantity"]) and float(row["Quantity"]) > 1:
            ws.cell(ridx, col["Quantity"]).fill = PRINT_HL
        ch = str(row["Order Reference"]).split("_", 1)[0]
        if str(row["VO Delivery Type"]) == ("SYB" if ch == "GW" else "CC"):
            ws.cell(ridx, col["VO Delivery Type"]).fill = PRINT_HL


def merge_multiproduct(ws, df, extra_cols=()):
    """多品订单：订单级列(序号 / Order Reference / VO Tracking No / VO Delivery Type / 仓库备注)纵向合并。
    extra_cols: 额外一并按订单合并的列名(如无货勾选的 无货标注)，缺列则跳过。
    按列名定位，避免加序号列后错位。"""
    cols = list(df.columns)
    merge_cols = {n: cols.index(n) + 1
                  for n in ("序号", "Order Reference", "VO Tracking No", "VO Delivery Type",
                            WAREHOUSE_NOTE, *extra_cols) if n in cols}
    start = 2
    refs = df["Order Reference"].tolist()
    i = 0
    while i < len(refs):
        j = i
        while j + 1 < len(refs) and refs[j + 1] == refs[i]:
            j += 1
        if j > i:  # 多行同单
            for c in merge_cols.values():
                ws.merge_cells(start_row=start + i, start_column=c,
                               end_row=start + j, end_column=c)
        i = j + 1


def fix_merged_alignment(ws, left_cols):
    """合并后调用：左对齐列若为合并单元格，首格改为 左对齐+垂直居中（非下沉）。"""
    headers = [c.value for c in ws[1]]
    left_idx = {i + 1 for i, h in enumerate(headers) if h in left_cols}
    for rng in ws.merged_cells.ranges:
        if rng.min_col in left_idx:
            ws.cell(rng.min_row, rng.min_col).alignment = LEFT_CENTER


def make_output_name(facesheet, outdir):
    """步骤9 命名：YYYY年MM月DD日{渠道}{n}单 拣货表+面单.xlsx"""
    n = facesheet[s4.ERP_ORDER_REF].nunique()
    chans = sorted({str(r).split("_", 1)[0] for r in facesheet[s4.ERP_ORDER_REF].dropna()})
    ch = "+".join(chans)
    d = date.today()
    fname = f"{d.year}年{d.month:02d}月{d.day:02d}日{ch}{n}单 拣货表+面单.xlsx"
    return os.path.join(outdir, fname)


def _load_erps(erp_paths):
    """接受单个路径或路径列表(VO/GW 各一份)，concat 成一张 ERP 行级表。"""
    if isinstance(erp_paths, str):
        erp_paths = [erp_paths]
    return pd.concat([s4.load_erp(p) for p in erp_paths], ignore_index=True)


def _order_level(df, idcol):
    """ERP 行级 → 订单级(多品合一行，取订单头行)。"""
    return df.groupby(s4.ERP_ORDER_REF, sort=False).agg(**{
        "Order Date":           ("Order Date", "first"),
        idcol:                  (idcol, "first"),
        "Terms and conditions": ("Terms and conditions", "first"),
    }).reset_index()


def _wu_add(series):
    """无运单：Terms 前缀『无运单』(已带则不重复加)。"""
    raw = series.astype(str)
    return raw.where(raw.str.contains(s4.WU_TAG), s4.WU_TAG + raw).values


def _wu_strip(series):
    """已补运单：剥掉『无运单』恢复原值。"""
    return series.astype(str).str.replace(s4.WU_TAG, "", regex=False).str.strip().values


def _write_scanlist(facesheet, ch, outdir):
    """产出扫码清单 `YYYY年MM月DD日{店}{n}单 扫码清单.csv`（订单级白名单，见 build_scanlist）。
    命名与 make_output_name/stage2_name 同惯例：每天各一份、同批产出并排可辨。
    UTF-8-BOM(utf-8-sig)：Excel 直接打开中文列头不乱码，浏览器端读时自行剥 BOM。
    返回 (路径, 单数)。"""
    df = build_scanlist(facesheet, ch)
    d = date.today()
    fname = f"{d.year}年{d.month:02d}月{d.day:02d}日{ch}{len(df)}单 扫码清单.csv"
    path = unique_path(os.path.join(outdir, fname))
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return path, len(df)


def _write_lplist(facesheet, ch, outdir):
    """产出 LP 号清单 `YYYY年MM月DD日{店}{n}单 LP清单.txt`（见 build_lp_text）。
    UTF-8 无 BOM、LF 换行：BOM 会粘在第一个 LP 前面一起被复制进天猫。返回 (路径, 单数)。"""
    text, n = build_lp_text(facesheet)
    d = date.today()
    fname = f"{d.year}年{d.month:02d}月{d.day:02d}日{ch}{n}单 LP清单.txt"
    path = unique_path(os.path.join(outdir, fname))
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    return path, n


def _upload_terms(cat_df, idcol, terms):
    """某一类(取消/无运单/已补运单)的 ERP 上传行：订单级 4 列，Terms 取传入值/series。"""
    orders = _order_level(cat_df, idcol)
    out = pd.DataFrame({
        "Order Date":           orders["Order Date"].values,
        idcol:                  orders[idcol].values,
        "Order Reference":      orders[s4.ERP_ORDER_REF].values,
        "Terms and conditions": terms(orders) if callable(terms) else terms,
    })
    return out


def _write_pickface(facesheet, outdir, out_arg=None, separators=None):
    """把一个店铺的发货集合写成一个「拣货表+面单+无货勾选」workbook。
    facesheet 需已含 `序号`。separators 非空时多写隐藏 sheet「分隔页」。返回 (路径, SKU数, 订单数)。"""
    pick_df = build_picking(facesheet)
    face_df = build_facesheet(facesheet)
    wb = Workbook()
    ws_pick = wb.active; ws_pick.title = "拣货表"
    write_df(ws_pick, pick_df)
    style_sheet(ws_pick, len(pick_df.columns),
                left_cols={"Internal Reference", "Picking Name", "Barcode"},
                small_cols={"Picking Name"}, widths=PICK_WIDTHS)
    apply_print(ws_pick, fit_width=True)
    ws_face = wb.create_sheet("面单")
    write_df(ws_face, face_df)
    face_left = {"Order Reference", "VO Tracking No", "Internal Reference", "Picking Name"}
    style_sheet(ws_face, len(face_df.columns),
                left_cols=face_left,
                small_cols={"Internal Reference", "Picking Name"}, widths=FACE_WIDTHS)
    highlight_facesheet(ws_face, face_df)
    merge_multiproduct(ws_face, face_df)
    fix_merged_alignment(ws_face, face_left)
    # 面单 8 列合计 150.09 字符宽 = 11.36 英寸，A4 横向纸宽 11.69：默认 0.8 英寸边距
    # 只剩 10.09 可打印，**VO Delivery Type 与仓库备注两列会被甩到第 2 页**，一直靠
    # 操作员打印前手动调缩放兜着（`FACE_WIDTHS` 那份样表的边距就是手工改成 0.25 的）。
    # 窄边距把可打印宽推到 11.19，再交给 fit_width 缩最后 2%——肉眼看不出，也不用再手调。
    apply_print(ws_face, landscape=True, fit_width=True, narrow=True)
    chk_df = build_nogoods_helper(facesheet)
    ws_chk = wb.create_sheet("无货勾选")
    write_df(ws_chk, chk_df)
    style_sheet(ws_chk, len(chk_df.columns),
                left_cols=face_left,
                small_cols={"Internal Reference", "Picking Name"})
    highlight_facesheet(ws_chk, chk_df)
    # 无货勾选：无货标注也按订单合并(每单一格，操作员按单勾一次；序号已是固定订单级列)
    merge_multiproduct(ws_chk, chk_df, extra_cols=("无货(1=缺货)",))
    fix_merged_alignment(ws_chk, face_left)
    if separators is not None and len(separators):
        _write_separators(wb, separators)
    path = unique_path(out_arg or make_output_name(facesheet, outdir))
    wb.save(path)
    return path, len(pick_df), int(face_df["Order Reference"].nunique())


def _ch_suffix(ch_series):
    """文件名的店铺后缀：单店返回店名(如 "VO")，跨店返回空串(文件名不带店)。

    新订单获单清单 / 回传ERP销售上传表这两张表的去处与店无关（前者复制单号去天猫批量
    获单，后者整张按 External ID 丢给 ERP），两店同批时拆成两份等于同一动作做两遍
    → 合并一份。单店批次仍带店名，免得两种批次的产出在同一目录里分不出来。
    （拣货表+面单、扫码清单不走这条：仓库是分店打印/打包的，必须按店分。）"""
    chans = sorted(set(ch_series))
    return chans[0] if len(chans) == 1 else ""


def order_by_label_time(sub, label_time, limit=None):
    """按天猫「面单生成时间」排序 + 按订单数截单（ISSUES: [拣货面单] N）。

    sub: 一个店铺的发货行(SKU 明细，含 `_key`)；label_time: Series，索引 15 位单号 → datetime。
    - 排列：面单生成时间**从晚到早**（最新在上、最老在底）。操作员习惯从表底往上打包，
      实际打包即从早到晚。同一时间按原出现顺序；多品订单的行保持连续。
      取不到时间的单视作最新：排最上、最后才被选中。
    - 截单：limit 为正整数时只留**最早**的 limit 单（即表底的 limit 单），整单进出、不拆多品订单。
      limit 为 None 或 ≥ 订单数时全留。
    返回 (排好并截好的行, 总单数, 留下单数, 无时间单号列表)。"""
    t = sub["_key"].map(label_time)
    pos = pd.factorize(sub[s4.ERP_ORDER_REF])[0]
    out = (sub.assign(_t=t.values, _pos=pos)
           .sort_values(["_t", "_pos"], ascending=[False, True],
                        na_position="first", kind="stable"))
    orders = pd.unique(out[s4.ERP_ORDER_REF])
    no_time = list(pd.unique(out.loc[out["_t"].isna(), s4.ERP_ORDER_REF]))
    total = len(orders)
    if limit is not None and 0 <= limit < total:
        keep = set(orders[total - limit:]) if limit else set()
        out = out[out[s4.ERP_ORDER_REF].isin(keep)]
    out = out.drop(columns=["_t", "_pos"]).reset_index(drop=True)
    return out, total, int(out[s4.ERP_ORDER_REF].nunique()), no_time


FACE_ORDERS = ("time", "sku")
SEP_SHEET = "分隔页"     # face_order="sku"(默认)时写进 xlsx 的隐藏 sheet，sort_labels 据此插分隔页
SEP_COLS = ["打包顺序", "类型", "Internal Reference", "拣货名", "德文品名", "中文品名", "张数", "件数", "插在运单后"]
SEP_SKU = "SKU"
SEP_MIN_LABELS = 3      # 运单 ≥3 张的 SKU 组才插分隔页（ISSUES: [拣货面单] P）


def _clean_text(df, col):
    """分隔页用的文字列：缺列给空串，折行/多余空白压成一个空格（Picking Name 里常带换行）。"""
    if col not in df:
        return pd.Series("", index=df.index)
    return df[col].fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip()


def order_by_sku(sub, label_time, kits=None):
    """面单按货聚合排序（ISSUES: [拣货面单] O / Q；face_order="sku"(默认)时用，选单已由
    order_by_label_time 做完，这里只重排）。

    kits: {套件 SKU: (基础品 SKU, BoM 系数)}（safety_dynamic.pull_kits，Odoo 只读）。套件和它的
    基础品是同一种实物，按基础品归成一组、件数按实物件数（套件数量 × 系数）算；不传 = 按原始 SKU。
    打包顺序（操作员从表底往上打包）：
      1. 单品订单（只含一种基础品）按基础品分组，组按这批单品订单里该货的实物总件数从多到少；
         件数相同按基础品 Internal Reference 升序（不分大小写，即拣货表顺序）；
      2. 组内先打多件单（实物 ≥2 件），再打单件单；各自按面单生成时间从早到晚（老单先拿货，
         取不到时间的排最后）。缺货时跳过哪单由人判断，程序不管（用户 2026-11-22 定）；
      3. 多品订单全部放在最后，按面单生成时间从早到晚。
    文件里的排列是打包顺序的倒序（最先打包的在表底），多品订单的行保持连续、行内原序。
    面单表的 Internal Reference 照旧是订单上的原始 SKU（运单对应它）。
    返回 (排好的行, 全部组 DataFrame[SEP_COLS 去掉 中文品名] + `_skus`)，打包顺序 = 组序号；
    `_skus` = 查中文标题的候选 SKU（基础品在前、再按组内出现顺序的套件），build 用完即丢。
    真正插哪几页由 `separators_to_insert` 过滤（≥3 张，多品订单不插）。拣货名 = ERP 的 Picking Name
    （仓库自己的识货提示，如「蓝白方盒」），德文品名 = ERP 的 Product/Name（导出没勾这列就空），
    组里有基础品自己的行就取它的，否则取第一个套件行的。分隔页按打包顺序，
    `插在运单后` = 该组最先打包那单的运单号：PDF 里分隔页紧跟在它下面，倒着翻时先看到分隔页。"""
    REF = s4.ERP_ORDER_REF
    kits = kits or {}
    ir = sub[s4.ERP_INTERNAL].astype(str).str.strip()
    q = pd.to_numeric(sub[s4.ERP_QTY], errors="coerce").fillna(0)
    d = sub.assign(
        _t=sub["_key"].map(label_time).values, _ir=ir,
        _b=ir.map(lambda r: kits[r][0] if r in kits else r),
        _pq=q * ir.map(lambda r: kits[r][1] if r in kits else 1),
        _pn=_clean_text(sub, s4.ERP_PICKING), _nm=_clean_text(sub, ERP_NAME))
    o = d.groupby(REF, sort=False).agg(
        _t=("_t", "first"), _nb=("_b", "nunique"), _b=("_b", "first"),
        _q=("_pq", "sum"), _lp=(s4.ERP_TRACKING, "first"))
    single = o[o["_nb"] == 1].copy()
    multi = o[o["_nb"] > 1].sort_values("_t", na_position="last", kind="stable")
    single["_tot"] = single["_b"].map(single.groupby("_b")["_q"].sum())
    single["_bl"] = single["_b"].str.lower()
    single["_many"] = single["_q"] >= 2
    single = single.sort_values(["_tot", "_bl", "_b", "_many", "_t"],
                                ascending=[False, True, True, False, True],
                                na_position="last", kind="stable")
    pack = list(single.index) + list(multi.index)
    rank = {r: i for i, r in enumerate(reversed(pack))}
    out = (sub.assign(_r=sub[REF].map(rank)).sort_values("_r", kind="stable")
           .drop(columns="_r").reset_index(drop=True))

    lines = d[d[REF].isin(single.index)]
    seps = []
    for base, g in single.groupby("_b", sort=False):
        gl = lines[lines["_b"] == base]
        own = gl[gl["_ir"] == base]
        name_row = (own if len(own) else gl).iloc[0]
        seps.append({"类型": SEP_SKU, "Internal Reference": base, "拣货名": name_row["_pn"],
                     "德文品名": name_row["_nm"],
                     "张数": len(g), "件数": int(round(g["_q"].sum())), "插在运单后": g["_lp"].iloc[0],
                     "_skus": tuple(dict.fromkeys([base] + gl["_ir"].tolist()))})
    seps = pd.DataFrame(seps, columns=[c for c in SEP_COLS if c not in ("打包顺序", "中文品名")]
                        + ["_skus"])
    seps.insert(0, "打包顺序", range(1, len(seps) + 1))
    return out, seps


def _first_title(skus, titles):
    return next((titles[k] for k in skus if titles.get(k)), "")


def separators_to_insert(seps):
    """只给运单 ≥ SEP_MIN_LABELS 张的 SKU 组插分隔页（ISSUES: [拣货面单] P）：1~2 张的组下一张运单
    本身就是新产品，分隔页提醒作用弱、还耗运单纸；多品订单已排在最后、面单表上能看出同单，也不插。"""
    return seps[seps["张数"] >= SEP_MIN_LABELS].reset_index(drop=True)


def _write_separators(wb, seps):
    """分隔页信息写进隐藏 sheet：打印整本工作簿时不出纸，sort_labels 读它插页。"""
    ws = wb.create_sheet(SEP_SHEET)
    write_df(ws, seps[SEP_COLS])
    ws.sheet_state = "hidden"


def load_kit_map(skus, kits_file=None, pull=None):
    """面单按货聚合用的套件映射 → (kits, 日志行列表)。不抛异常，取不到就返回空映射(按原始 SKU 聚合)。

    顺序(ISSUES: [拣货面单] S，用户 2026-11-24 定)：程序旁有 `套件对照表.csv` 就**只用它、不连 Odoo**；
    文件坏了才退回 Odoo；没有文件就连 Odoo 只读拉(ISSUES: [拣货面单] Q)；都不行按原始 SKU。
    kits_file / pull 供单测注入，缺省 = `SD.find_kits_file()` / `SD.pull_kits`。
    """
    log = []
    path = kits_file if kits_file is not None else SD.find_kits_file()
    if path:
        try:
            kits, info, _, known = SD.load_kits(path, skus)
            log.append(f"面单按货聚合，套件映射用{info}")
            miss = SD.kit_like_missing(skus, known)
            if miss:
                log.append(f"⚠ {len(miss)} 个 SKU 名字像套件但对照表里没有(对照表可能过期，按原始 SKU 成组): "
                           + ", ".join(miss[:8]) + (" …" if len(miss) > 8 else ""))
            return kits, log
        except Exception as e:
            log.append(f"⚠ {SD.KITS_FILE} 读不了，改连 Odoo: " + str(e).splitlines()[0][:120])
    try:
        kits, info = (pull or SD.pull_kits)(skus)
        log.append(f"面单按货聚合，套件映射已从 Odoo 拉取: {info}")
        return kits, log
    except Exception as e:
        log.append("⚠ 套件映射拉取失败，面单按原始 SKU 聚合(套件和基础品会各成一组；"
                   f"可把 {SD.KITS_FILE} 放到程序旁离线使用): " + str(e).splitlines()[0][:120])
        return {}, log


def write_reorder(erp, po_path, outdir, log):
    """补货预判清单：采购参考 + Odoo 只读(动态安全库存 / 待出库在途) → 按店各写一份。
    erp 只需 ERP 订单导出的这些列：Order Reference / Internal Reference / Quantity /
    Quantity On Hand / Barcode / Name / Picking Name / FS / Supply Remark。
    阶段一全流程(ERP 导出)与仅补货模式(tmall_reorder，天猫导出 + Odoo 拼出同列名的表)共用。
    待出库剔除的「今日批次」= erp 里的 Order Reference。日志追加到 log。"""
    po_stats = None
    try:
        po_stats, po_info = load_po_stats(po_path)
        log.append(f"采购参考已加载: {po_info}")
    except Exception as e:
        log.append(f"⚠ 采购单导出读取失败，补货预判清单不带采购参考: {e}")
    # 待出库/在途：On Hand 滞后于实物，开工时用 Odoo 只读补上(ISSUES 补货预判 A)。
    # 没配凭据/连不上就降级成只按在手算，不挡清单。
    # 动态安全库存 + 套件并入基础品(ISSUES 安全库存 A)：Odoo 只读；拉不到就不并、不出两列。
    safety = None
    try:
        safety = SD.pull_safety(erp[s4.ERP_INTERNAL].dropna().unique())
        log.append(f"动态安全库存已拉取: {safety['info']}")
    except Exception as e:
        log.append("⚠ 动态安全库存拉取失败，补货预判清单套件不并入基础品、无 周均/安全库存 列: "
                   + str(e).splitlines()[0][:120])
    kits = safety["kits"] if safety else {}
    refs = erp[s4.ERP_INTERNAL].dropna().astype(str).str.strip()
    refs = refs.map(lambda r: kits[r][0] if r in kits else r)   # 并入后待出库/在途按基础品拉
    pending = None
    try:
        from pending_moves import pull_pending
        pending, pinfo = pull_pending(refs.unique(),
                                      erp[s4.ERP_ORDER_REF].dropna().astype(str).unique())
        log.append(f"待出库/在途已拉取: {pinfo}")
    except Exception as e:
        log.append("⚠ 待出库/在途拉取失败，补货预判清单只按在手算(无 待出库/在途/预计可用/预测缺口 列): "
                   + str(e).splitlines()[0][:120])
    reorder = build_reorder(erp, po_stats, pending, safety)
    if reorder is None:
        log.append("补货预判清单: 跳过 (ERP 订单导出未含 FS/Supply Remark 列；"
                   "在 Odoo 订单导出模板勾上这 2 列即可生成)")
    elif reorder.empty:
        log.append("补货预判清单: 0 SKU")
    else:
        # 店 = 该 SKU 首次出现的订单号前缀；套件并入后按基础品归(首个贡献行的店)
        chs = (pd.DataFrame({"r": refs, "o": erp.loc[refs.index, s4.ERP_ORDER_REF]})
               .drop_duplicates("r").set_index("r")["o"])
        reorder["_ch"] = (chs.reindex(reorder["Internal Reference"].astype(str)).astype(str)
                          .str.split("_", n=1).str[0].values)
        for ch in sorted(reorder["_ch"].dropna().unique()):
            sub = reorder[reorder["_ch"] == ch].drop(columns="_ch")
            short = int((sub["缺口"] > 0).sum())
            if "预测缺口" in sub:
                short = f"{short} 个，预测缺口>0 {int((sub['预测缺口'] > 0).sum())}"
            # 非数字列左对齐+下沉；数字列(今日需求/On Hand/缺口/周均/安全库存/最低价/采购总量)保持居中
            # 列宽见 reorder_widths：几列按内容收窄，长文案固定宽度换行
            p, n = write_simple(sub, outdir, f"{ch}补货预判清单.xlsx",
                                 left_cols={"Internal Reference", "PZN", "Picking Name",
                                            "Barcode", "Name", "FS", "Supply Remark",
                                            "供应商(次数)", "最低价供应商", "最近一次采购",
                                            SD.COL_KITS},
                                 widths=reorder_widths(sub),
                                 header_height=REORDER_HEADER_H, wrap_rows=True)
            log.append(f"{ch}补货预判清单 已生成: {p}  ({n} SKU，其中缺口>0 {short} 个)")


def build(erp_paths, full_tmall_path, out_arg=None, outdir="output", po_path=None,
          limits=None, face_order="sku"):
    """阶段一核心(步骤4+7/8/9)：分流 + 生成交付。返回 (log行列表, stats)。

    输入 ERP 导出（天猫两店混合，经 ∩ERP 收敛）+ 一份完整天猫导出：
    - 新订单获单清单：履约单状态=新订单 ∩ ERP 的系统履约单号(去天猫批量获单)。
    - 拣货表+面单：只含「发货」订单(已剔除无运单/取消)，**恒按店各一份**(仓库分店打印)。
    - 回传ERP销售上传表：取消/无运单/已补运单三类 Terms 写回**合并一张**(External ID 匹配键)。
    获单清单与上传表的去处与店无关 → **两店同批时合并成一份、文件名不带店**；
    单店批次仍带店名(见 `_ch_suffix`)。
    limits: {"VO": 200, "GW": 100} 按店限定当日处理单数(ISSUES: [拣货面单] N)，缺省/None = 全部；
    只约束 拣货表+面单 / 扫码清单 / LP清单，按面单生成时间取最早的 N 单，其余产出照旧全量。
    face_order: 拣货表+面单的面单排列。"sku"(默认，ISSUES: [拣货面单] O/Q，R 起 VOTool 也用)选单照旧，
    再按货聚合重排(见 `order_by_sku`)，并在 xlsx 写隐藏 sheet「分隔页」供 sort_labels 插页；
    "time"(老排列，只留作 CLI 退路)按面单生成时间从晚到早(见 `order_by_label_time`)。拣货表本身两种模式一样。
    完整天猫导出是唯一天猫输入：发货范围由二段式(履约∈{新订单,商家已接单}∧面单已完成)推出，
    负集再按履约状态拆 取消/无运单。供 CLI(main) 与 GUI 共用。"""
    if face_order not in FACE_ORDERS:
        raise ValueError(f"face_order 只能是 {FACE_ORDERS}：{face_order!r}")
    os.makedirs(outdir, exist_ok=True)
    log = []
    erp = _load_erps(erp_paths)
    full = s4.load_full_tmall(full_tmall_path)         # 唯一天猫输入
    done = s4.done_keys_from_full(full)                # 发货范围(二段式)
    status_map = full[s4.TM_STATUS] if not full.empty else pd.Series(dtype=object)
    cancel_keys = s4.cancel_keys_from_full(full)
    ann = s4.classify4(erp, done, cancel_keys)
    idcol = s4.find_id_col(ann)

    o = ann.drop_duplicates("_key")
    log.append("分流(订单级): " + " / ".join(
        f"{k} {v}" for k, v in o["_cat"].value_counts().items()))

    # ---- 拣货表 + 面单 (发货集合，按店铺 VO/GW 各出一份) ----
    facesheet = ann[ann["_ship"]].copy()
    main_paths = []
    if facesheet.empty:
        log.append("⚠ 无发货订单(全部无运单/取消)，未生成拣货表+面单")
    else:
        facesheet["_ch"] = (facesheet[s4.ERP_ORDER_REF].astype(str)
                            .str.split("_", n=1).str[0])
        chans = sorted(facesheet["_ch"].unique())
        label_time = full[s4.TM_LABEL_TIME] if s4.TM_LABEL_TIME in full else pd.Series(dtype="datetime64[ns]")
        titles = s4.load_tmall_titles(full_tmall_path) if face_order == "sku" else {}
        kits = {}
        if face_order == "sku":
            kits, kinfo = load_kit_map(facesheet[s4.ERP_INTERNAL].dropna().unique())
            log.extend(kinfo)
        for ch in chans:
            sub = facesheet[facesheet["_ch"] == ch].drop(columns="_ch")
            lim = (limits or {}).get(ch)
            sub, total, kept, no_time = order_by_label_time(sub, label_time, lim)
            if lim is not None and kept < total:
                log.append(f"[{ch}] 发货 {total} 单，按上限取面单生成时间最早的 {kept} 单，"
                           f"余 {total - kept} 单未排入(次日仍会进发货范围)")
            elif lim is not None:
                log.append(f"[{ch}] 发货 {total} 单，未超上限 {lim}，全部排入")
            if no_time:
                log.append(f"⚠ [{ch}] {len(no_time)} 单取不到面单生成时间，排在最上、最后才被选中: "
                           + ", ".join(map(str, no_time[:10])) + (" …" if len(no_time) > 10 else ""))
            if sub.empty:
                log.append(f"[{ch}] 上限为 0，未生成拣货表+面单")
                continue
            seps = None
            if face_order == "sku":
                sub, seps = order_by_sku(sub, label_time, kits)
                seps.insert(SEP_COLS.index("中文品名"), "中文品名",
                            [_first_title(k, titles) for k in seps.pop("_skus")])
                nsk = len(seps)
                nmul = sub[s4.ERP_ORDER_REF].nunique() - int(seps["张数"].sum())
                seps = separators_to_insert(seps)
                miss = int((seps["中文品名"] == "").sum())
                log.append(f"[{ch}] 面单按货聚合排序: {nsk} 个货组 + 多品 {nmul} 单；"
                           f"运单 ≥{SEP_MIN_LABELS} 张的 {len(seps)} 组插分隔页"
                           + (f"（其中 {miss} 组在天猫导出里找不到中文标题）" if miss else ""))
            # 序号按订单计数(店内独立编号)：同一 Order Reference 的多行共享一个序号，
            # 按订单出现顺序 1,2,3… 密集连续。行已按订单连续(merge_multiproduct 依赖此前提)，
            # factorize 给同单相同码、按首次出现顺序递增，+1 转 1-based。
            codes = pd.factorize(sub[s4.ERP_ORDER_REF])[0]
            sub.insert(0, "序号", codes + 1)
            p, nsku, nord = _write_pickface(
                sub, outdir, out_arg if len(chans) == 1 else None, separators=seps)
            main_paths.append(p)
            log.append(f"拣货表+面单[{ch}] 已生成: {p}  ({nsku} SKU / {nord} 单)")
            sp, nscan = _write_scanlist(sub, ch, outdir)
            log.append(f"扫码清单[{ch}] 已生成: {sp}  ({nscan} 单)")
            lp, nlp = _write_lplist(sub, ch, outdir)
            log.append(f"LP清单[{ch}] 已生成: {lp}  ({nlp} 单，每 {LP_CHUNK} 个一段)")

    # ---- 新订单获单清单 (履约单状态=新订单 ∩ ERP；复制履约单号去天猫批量获单) ----
    d = date.today()
    if len(status_map):
        new_keys = set(status_map[status_map == s4.NEW_ORDER_STATUS].index)
        no = ann.drop_duplicates("_key")
        no = no[no["_key"].isin(new_keys)].copy()
        if not no.empty:
            no["_ch"] = no[s4.ERP_ORDER_REF].astype(str).str.split("_", n=1).str[0]
            no = no.sort_values("_ch", kind="stable")   # 合并时按店分段，店内保持原顺序
            suffix = _ch_suffix(no["_ch"])
            keys = no["_key"].tolist()
            p, n = write_simple(pd.DataFrame({"系统履约单号": keys}),
                                 outdir, f"新订单获单清单{suffix}.xlsx", n_cols=1)
            log.append(f"新订单获单清单{suffix} 已生成: {p}  ({n} 单)")
        else:
            log.append("新订单获单清单: 0 单")
    else:
        log.append("新订单获单清单: 跳过 (未传完整天猫导出，无法识别新订单)")

    # ---- 回传ERP销售上传表 (取消/无运单/已补运单 三类 Terms 写回一张) ----
    tag = f"{d.year}年{d.month:02d}月{d.day:02d}日平台订单取消"
    cats = {
        "取消":     (ann[ann["_cat"] == "取消"],     tag),
        "无运单":    (ann[ann["_cat"] == "无运单"],    lambda o: _wu_add(o["Terms and conditions"])),
        "已补运单":  (ann[ann["_cat"] == "已补运单"],  lambda o: _wu_strip(o["Terms and conditions"])),
    }
    present = {k: df for k, (df, _) in cats.items() if not df.empty}
    if present and idcol:
        parts = [_upload_terms(df, idcol, terms)
                 for k, (df, terms) in cats.items() if not df.empty]
        allup = pd.concat(parts, ignore_index=True)
        allup["_ch"] = allup["Order Reference"].astype(str).str.split("_", n=1).str[0]
        suffix = _ch_suffix(allup["_ch"])
        allup = allup.sort_values("_ch", kind="stable")  # 合并时按店分段，店内保持原顺序
        p, n = write_simple(allup.drop(columns="_ch"), outdir,
                            f"回传ERP销售上传表{suffix}.xlsx")
        log.append(f"回传ERP销售上传表{suffix} 已生成: {p}  ({n} 单)")
        log.append("  └ 含 " + " / ".join(
            f"{k} {df['_key'].nunique()}" for k, df in present.items()))
    elif present:
        log.append("⚠ 有需回传订单(取消/无运单/已补运单)但 ERP 无 External ID 列，"
                   "无法生成上传表(请在订单导出勾上 External ID)")
    else:
        log.append("回传ERP销售上传表: 0 单 (无取消/无运单/已补运单)"
                   + ("" if full_tmall_path else " (未传完整天猫导出，取消无法识别)"))

    # ---- 取消订单清单 (种子表：供阶段二生成『取消出库单』批量清理 dangling picking) ----
    # 取消是滚动产生的(回传天猫后仍会冒出 1~5 单)，此表只是阶段一时的初始集；
    # 用户在回传天猫后把后到的取消单(填系统履约号 SCP)手工 append 进去，再喂给阶段二。
    cxl = ann[ann["_cat"] == "取消"].drop_duplicates("_key")
    if not cxl.empty:
        seed = pd.DataFrame({"系统履约单号": cxl["_key"].tolist(),
                             "Order Reference": cxl[s4.ERP_ORDER_REF].tolist()})
        p, n = write_simple(seed, outdir, "取消订单清单.xlsx",
                             left_cols={"系统履约单号", "Order Reference"})
        log.append(f"取消订单清单 已生成: {p}  ({n} 单；后到的取消单请手工补录后喂阶段二)")

    # ---- 补货预判清单 (Solo 作战清单·模式一 step 0；需 ERP 含 FS/Remark) ----
    # 只在传了采购单导出时才产出：不带真实采购参考的补货预判清单信息滞后、无参考意义，
    # 未传采购单导出则整张跳过，仅出其余 3 份(拣货表+面单/新订单获单/回传ERP上传表)。
    if not po_path:
        log.append("补货预判清单: 跳过 (未传采购单导出)")
    else:
        write_reorder(erp, po_path, outdir, log)

    # ---- 异常上报(不静默) ----
    dup = erp.drop_duplicates(s4.ERP_ORDER_REF)["_key"].duplicated().sum()
    if dup:
        log.append(f"⚠ 连接键冲突: {dup} 个订单的 Order Reference 后15位与他单相同(可能误判状态)")
    # 注：发货范围由二段式从活单状态(新订单/商家已接单)推出，已结构性排除已发货/已收货/
    # 取消的历史单，故无需再做「名单过期」反查护栏。
    if not facesheet.empty:
        empty_dt = facesheet.drop_duplicates("_key")[s4.ERP_DELIVERY].isna().sum()
        if empty_dt:
            log.append(f"⚠ 发货订单中 VO Delivery Type 为空: {empty_dt} 单")

    stats = {
        "ship": int(o["_ship"].sum()),
        "cancel": int((o["_cat"] == "取消").sum()),
        "nowaybill": int((o["_cat"] == "无运单").sum()),
        "refill": int((o["_cat"] == "已补运单").sum()),
        "main_paths": main_paths,
    }
    return log, stats


def reorder_outdir(today=None):
    """--reorder-only 缺省输出目录：vo_orders/output/YYYYMMDD（按脚本位置算，与从哪个目录运行无关；
    ISSUES 补货预判 G）。"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "output",
                        (today or date.today()).strftime("%Y%m%d"))


def main():
    import argparse
    ap = argparse.ArgumentParser(description="阶段一：ERP + 完整天猫导出 → 拣货表+面单 等；"
                                             "或 --reorder-only 只出补货预判清单")
    ap.add_argument("erp", nargs="?", help="ERP 导出，多份用英文逗号分隔(VO/GW 各一份)；--reorder-only 时不传")
    ap.add_argument("full", nargs="?", help="完整天猫导出")
    ap.add_argument("out", nargs="?", default=None, help="拣货表+面单输出路径(选填)")
    ap.add_argument("--po", default=None, help="采购单导出(补货预判清单的采购参考；不传则不出补货预判清单)")
    ap.add_argument("--reorder-only", metavar="完整天猫导出", default=None,
                    help="只出补货预判清单：完整天猫导出 + --po 采购单导出 + Odoo 只读，"
                         "不要 ERP 导出、不跑拣货表+面单(ISSUES 补货预判 E)")
    ap.add_argument("--outdir", default=None, help="输出目录(缺省 output；全流程给了 out 则取其所在目录；"
                         "--reorder-only 缺省 vo_orders/output/当天日期)")
    ap.add_argument("--limit-vo", type=int, default=None,
                    help="VO 当日处理单数上限(按面单生成时间取最早的 N 单)，缺省=全部")
    ap.add_argument("--limit-gw", type=int, default=None, help="GW 当日处理单数上限，同上")
    ap.add_argument("--face-order", choices=FACE_ORDERS, default="sku",
                    help="面单排列：sku=按货聚合(默认；套件归基础品、总件数多的货先打包、"
                         "组内多件单在前且按面单生成时间、多品订单最后，并供面单排序插分隔页)；"
                         "time=老排列，按面单生成时间(出问题时的退路)")
    a = ap.parse_args()
    if a.reorder_only:
        if a.erp or a.full:
            ap.error("--reorder-only 不要再传 ERP 导出 / 完整天猫导出位置参数")
        if not a.po:
            ap.error("--reorder-only 需要 --po 采购单导出")
        from tmall_reorder import build_reorder_only
        for ln in build_reorder_only(a.reorder_only, a.po, a.outdir or reorder_outdir()):
            print(ln)
        return
    if not (a.erp and a.full):
        ap.error("全流程需要 ERP 导出和完整天猫导出两个位置参数(只出补货清单用 --reorder-only)")
    for v in (a.limit_vo, a.limit_gw):
        if v is not None and v < 0:
            ap.error("处理单数上限不能为负")
    limits = {k: v for k, v in (("VO", a.limit_vo), ("GW", a.limit_gw)) if v is not None}
    outdir = a.outdir or (os.path.dirname(a.out) if a.out else "output")
    log, st = build(a.erp.split(","), a.full, a.out, outdir, po_path=a.po, limits=limits,
                    face_order=a.face_order)
    for ln in log:
        print(ln)


if __name__ == "__main__":
    main()
