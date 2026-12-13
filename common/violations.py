"""天猫「供应商违规数据」导出的读取（原在 odoo_api/stock_report.py，restock 借用；ISSUES [整理] B 三期抽出）。"""
import pandas as pd

from common.log import say

# 天猫处罚数据里**能确定由缺货导致**的违规类型。别往里加「晚于应发货时间」——
# 它占 75% 的单数、59% 落在也有缺货违规的 SKU 上，但没有历史库存快照就分不清
# 是缺货还是仓库作业慢。硬归因等于把仓库效率问题伪装成库存问题（2026-08-23 拍板）。
# 窄口径：天猫标签上**明确写着缺货**的四类。
STOCK_VIOLATION_NARROW = [
    "商家毁单-商家考核",
    "商家毁单-体验赔付",
    "晚于考核商家缺货时间-商家考核",
    "晚于平台判定缺货时间-体验赔付",
]
# 宽口径：再加上发货超时两类。**默认不用它**（2026-08-23 用户最终拍板：
# 把「晚于应发货时间」从缺货类刨除）。曾短暂默认为宽，实测后否决——
# 归因面会从 15% 的单数扩到 95.5%，「是不是库存问题」这个筛子几乎不再筛任何东西，
# 分类退化成"我们被罚了很多"的同义反复。保留此常量仅供 `--stock-violation-mode wide` 对比用。
# `晚于应到仓时间` 两档都不归入——那是发货之后的运输段，不是库存问题。
STOCK_VIOLATION_WIDE = STOCK_VIOLATION_NARROW + [
    "晚于应发货时间-商家考核",
    "晚于最晚发货时间-体验赔付",
]
STOCK_VIOLATION_TYPES = STOCK_VIOLATION_NARROW   # 默认口径
V_SHEET = "供应商违规数据"
V_SKU, V_TYPE, V_FEE, V_TIME = "vo_sku", "违规类型", "处罚金额(结算币)", "处罚时间"


def read_violations(path, since=None, mode="narrow"):
    """天猫「供应商违规数据」导出 → 每 SKU 的处罚统计。

    这是**非 Odoo 数据**（天猫后台导出），性质同 sales_insight 的运营安全库存表：
    选填、由人提供、决定优先级。

    `vo_sku` 形如 `D62-Eucerin_02398780` / `F38-Vagisan_00003435`，前缀是店铺代号，
    剥掉才是 ERP 的 `default_code`（2026-08-23 实测 8647/8647 全部可剥）。
    金额取**结算币**（EUR，与公司本位币一致），不取人民币列。
    """
    d = pd.read_excel(path, sheet_name=V_SHEET)
    miss = [c for c in (V_SKU, V_TYPE, V_FEE, V_TIME) if c not in d.columns]
    if miss:
        raise ValueError(f"违规数据缺列 {miss}；期望的是天猫后台导出的 `{V_SHEET}` sheet。")
    d[V_TIME] = pd.to_datetime(d[V_TIME], errors="coerce")
    n_all = len(d)
    if since:
        d = d[d[V_TIME] >= pd.Timestamp(since)]
    d["_sku"] = (d[V_SKU].astype(str).str.replace(r"^[A-Z]\d+-", "", regex=True).str.strip())
    bad = d["_sku"].isin(["", "nan", "None"])
    if bad.any():
        say(f"  ⚠ 违规数据里 {int(bad.sum())} 条没有 vo_sku，无法归到 SKU，已跳过")
    d = d[~bad]
    rng = f"{d[V_TIME].min():%Y-%m-%d} ~ {d[V_TIME].max():%Y-%m-%d}" if len(d) else "空"
    types = STOCK_VIOLATION_NARROW if mode == "narrow" else STOCK_VIOLATION_WIDE
    stock = d[d[V_TYPE].isin(types)]
    narrow = d[d[V_TYPE].isin(STOCK_VIOLATION_NARROW)]
    say(f"  违规数据: {len(d)}/{n_all} 条（{rng}），涉及 {d['_sku'].nunique()} 个 SKU")
    say(f"    归因口径 {mode}: 缺货类 {len(stock)} 条 / {stock[V_FEE].sum():,.0f} EUR"
        f"（{len(stock)/len(d)*100:.1f}% 单数、{stock[V_FEE].sum()/max(d[V_FEE].sum(),1e-9)*100:.1f}% 罚款）"
        + (f"；其中标签明确写缺货的 {len(narrow)} 条 / {narrow[V_FEE].sum():,.0f} EUR"
           if mode != "narrow" else ""))
    g = stock.groupby("_sku").agg(缺货违规单数=(V_TYPE, "count"),
                                  缺货罚款EUR=(V_FEE, "sum"))
    g["缺货罚款EUR"] = g["缺货罚款EUR"].round(2)
    ng = narrow.groupby("_sku")[V_FEE].sum().round(2).rename("明确缺货罚款EUR")
    allg = d.groupby("_sku").size().rename("违规单数_全部")
    return (g.join(ng, how="outer").join(allg, how="outer")
             .fillna({"缺货违规单数": 0, "缺货罚款EUR": 0.0,
                      "明确缺货罚款EUR": 0.0, "违规单数_全部": 0}))
