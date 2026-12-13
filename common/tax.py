"""税与去税净价（流水线共用；原在 procure/price_check.py，restock、direct_ship 借用）。"""


def unit_net(price_unit, discount, tax_ids, taxes, subtotal=None, qty=None):
    """单行 → 去税净单价。

    按单价算（price_unit × (1 − 折扣) ÷ (1 + 含税税率之和)），**不用 price_subtotal ÷ 数量**：
    后者在行级先四舍五入到分，同一个单价在 192 件和 40 件上除出来会差 0.01，
    SO 与发票数量不同就满表假 ⚠（2026-11-06 第一版实测）。
    税里有非百分比类型（固定金额等）时公式不成立，退回 subtotal ÷ qty。
    """
    base = (price_unit or 0.0) * (1 - (discount or 0.0) / 100)
    rate = 0.0
    for t in tax_ids:
        tx = taxes.get(t)
        if tx is None or tx.get("amount_type", "percent") != "percent":
            return subtotal / qty if qty else base
        if tx["price_include"]:
            rate += tx["amount"] / 100
    return base / (1 + rate)


def ensure_taxes(od, taxes, ids):
    """把 ids 里还没读过的税读进 taxes（就地）。税率与含不含税一律现查，不硬编码。"""
    need = sorted({t for t in ids if t not in taxes})
    if not need:
        return
    for t in od.execute("account.tax", "read", [need, ["name", "amount", "amount_type", "price_include"]]):
        taxes[t["id"]] = {"label": f"{t['amount']:g}%", **t}
