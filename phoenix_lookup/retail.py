"""dm / Rossmann 二次复查（ISSUES: [Phoenix 查价] C）。

Phoenix 查不出结果的产品（多为 dm / Rossmann 自有品牌）和原表没有 PZN 的行，转到 dm.de / rossmann.de 复查：
只取零售价（换算成税前价）和有没有货。页面里的查询由 phoenix_lookup/retail_runner.js 完成，本模块做两头：

  · build_list：选出要复查的行，按原表货号（= Odoo 内部参考 default_code）从 Odoo **只读**取 EAN、德语品名、
    销项税率 → 给 RTL.start 的清单；
  · retail_values：页面下载的结果 → 表里 dm / Rossmann 各列 + 提示。

用户定（2026-12-20）：
  · 已标「无货」的（Phoenix 认识、只是缺货）不复查；只复查 Phoenix 查不出结果的 + 没有 PZN 的。
  · 只取价格，自动换算税前价 = 含税零售价 ÷ (1 + Odoo 产品销项税率)，2 位小数。
  · 线上或门店有售都算有货。
  · 先按 Odoo 的 EAN 定位；EAN 过时（换包装 / 新 GTIN）搜不到时，按 Odoo 的德语品名定位——按品名配上的一律标黄请人核对。
    品名配：词重合 ≥ 0.75 且最高分唯一才认（宁可「没找到」也不配错，简版表里没有提示可看）。
  · 结果直接加进 Phoenix 结果表（dm / Rossmann 列）。
"""
import difflib
import re
import unicodedata

SITES = ("dm", "rossmann")
SITE_LABEL = {"dm": "dm", "rossmann": "Rossmann"}
COLS = ["品名", "税前价", "库存", "链接"]
MIN_SCORE = 0.75         # 按品名配：Odoo 品名的词有四分之三以上出现在候选里才认
# 2026-12-20 1 店实跑：0.6 时配错了「Waldhonig-Ingwer → Mandarine-Rosmarin」「ImmunPRO Kids → Multivital Kids」
# 「Eisen-Femin 20 → 60 St」「Augen Vital 30 → 90 St」等；同分多候选（「Sebamed Lotion → Akut Lotion Urea」）也不认。
KIT_RE = re.compile(r"x\d+$", re.I)


def retail_head():
    return [f"{SITE_LABEL[s]} {c}" for s in SITES for c in COLS]


# ---------------------------------------------------------------- 选行 + Odoo

def needs_recheck(phx_row):
    """Phoenix 结果 → 要不要复查。只复查「查不出结果」的：商品搜索和助手都不认识（没有任何库存状态）。
    Phoenix 认识、标了无货 / 可补发的不复查（用户 2026-12-20）。没查过（None）也不复查，交给出表时的「未查询」提示。"""
    if phx_row is None:
        return False
    return phx_row.get("shop") == "nicht gefunden" and not phx_row.get("chat_name") and not phx_row.get("typ")


def sku_of(src, s):
    k = src.get("key_col")
    if k is None:     # 老的 src 文件没记货号列：取第一列
        k = 0
    v = s["cols"][k] if k < len(s["cols"]) else None
    return str(v).strip() if v not in (None, "") else None


def targets(src, phx):
    """→ [(sku, 原因)]，按原表顺序去重。"""
    out = {}
    for s in src["rows"]:
        if needs_recheck(phx.get(s["pzn"])):
            sku = sku_of(src, s)
            if sku:
                out.setdefault(sku, "Phoenix 查不到")
    for s in src.get("rest", []):
        sku = sku_of(src, s)
        if sku:
            out.setdefault(sku, "原表没有 PZN")
    return list(out.items())


def targets_by_col(src, col):
    """不用 Phoenix 结果 JSON、按原表里已有的结果列选行（[Phoenix 查价] D）：该列空或写「查不到」的行。
    「无货」等已有结果的不复查。→ [(sku, 原因)]。"""
    out = {}
    for s in src["rows"] + src.get("rest", []):
        v = s["cols"][col] if col < len(s["cols"]) else None
        v = "" if v is None else str(v).strip()
        if v and "查不到" not in v:
            continue
        sku = sku_of(src, s)
        if sku:
            out.setdefault(sku, "Phoenix 查不到" if v else "Phoenix 无结果")
    return list(out.items())


def brief(site_vals):
    """简版表的一格：{site: retail_values 的 dict} → 「dm 有货 2.65 € / Rossmann 有货 3.77 €」。都没找到 →「dm / Rossmann 都没有」。"""
    parts = []
    for site in SITES:
        v = site_vals.get(site) or {}
        if not v or v.get("库存") in ("没找到", "出错", None):
            continue
        txt = f"{SITE_LABEL[site]} {'有货' if has_stock(v) else '无货'}"
        if v.get("税前价") is not None:
            txt += f" {v['税前价']:.2f} €"
        parts.append(txt)
    if not parts:
        return "dm / Rossmann 都没有" if site_vals else None
    return " / ".join(parts)


def odoo_items(od, skus):
    """货号 → Odoo 产品的 EAN / 品名 / 销项税率。精确按 default_code 找；找不到再去掉套装后缀 xN 找单品。
    返回 (items, 找不到的货号)。只读。"""
    codes = sorted(set(skus) | {KIT_RE.sub("", s) for s in skus})
    rows = od.execute("product.product", "search_read", [[("default_code", "in", codes)]],
                      {"fields": ["default_code", "barcode", "name", "taxes_id"], "context": {"active_test": False}})
    by = {r["default_code"]: r for r in rows}
    tax_ids = sorted({t for r in rows for t in r["taxes_id"]})
    rate = {}
    if tax_ids:
        for t in od.execute("account.tax", "read", [tax_ids, ["amount", "amount_type"]]):
            rate[t["id"]] = t["amount"] / 100 if t["amount_type"] == "percent" else None
    items, missing = [], []
    for s in skus:
        r = by.get(s) or by.get(KIT_RE.sub("", s))
        if not r:
            missing.append(s)
            continue
        rs = [rate.get(t) for t in r["taxes_id"]]
        eans = re.findall(r"\d{8,14}", r["barcode"] or "")      # 有的条码字段里写了几个 EAN（「a/b」）
        items.append({"sku": s, "ean": "/".join(eans) or None, "name": clean_name(r["name"]),
                      "rate": round(sum(rs), 4) if rs and None not in rs else None})
    return items, missing


def clean_name(name):
    """拿去网站搜的品名：去掉括号里的备注（如「(PZN01922316)」「[2 Packs]」）和 ®™，压空格。"""
    s = re.sub(r"\([^)]*\)|\[[^\]]*\]", " ", name or "")
    s = re.sub(r"[®™©]", "", s)
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------- 结果 → 列

def norm(s):
    """比品名用：小写、ä→ae、ß→ss、去符号、拆词。"""
    s = (s or "").lower().replace("ß", "ss")
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue")):
        s = s.replace(a, b)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    s = re.sub(r"(\d)[,.](\d)", r"\1\2", s)
    s = re.sub(r"(\d)([a-z])", r"\1 \2", s)
    return [w for w in re.split(r"[^a-z0-9]+", s) if w and w not in {"st", "stk", "stueck", "ml", "g", "mit", "und", "fuer", "der", "die", "das"}]


def _tok_hit(w, b):
    """词 w 在候选词集 b 里：完全相同，或较长的词近似（Brausetabletten ≈ Brausetablette）。数字必须完全相同。"""
    if w in b:
        return True
    if w.isdigit() or len(w) < 5:
        return False
    return any(len(x) >= 5 and difflib.SequenceMatcher(None, w, x).ratio() >= 0.85 for x in b)


def score(name, cand):
    """Odoo 品名的词（去重）有多少出现在候选的「品牌 + 标题」里。"""
    a = list(dict.fromkeys(norm(name)))
    if not a:
        return 0.0
    b = set(norm(f"{cand.get('brand') or ''} {cand.get('title') or ''}"))
    return sum(_tok_hit(w, b) for w in a) / len(a)


def _num(v):
    if v in (None, ""):
        return None
    v = str(v).replace("€", "").replace("\u00a0", "").replace(" ", "")
    if "," in v:
        v = v.replace(".", "").replace(",", ".")
    try:
        return float(v)
    except ValueError:
        return None


def pick(row):
    """一条页面结果 → (候选, 匹配方式, 最接近的候选)。匹配方式：EAN / 品名 / None。"""
    eans = {e.lstrip("0") for e in re.findall(r"\d{8,14}", str(row.get("ean") or ""))}
    for c in (row.get("by_ean") or {}).get("cands", []):
        if str(c.get("ean") or "").lstrip("0") in eans:
            return c, "EAN", c
    cands = (row.get("by_name") or {}).get("cands", [])
    if not cands:
        return None, None, None
    sc = [score(row.get("name"), c) for c in cands]
    i = max(range(len(cands)), key=lambda k: sc[k])     # 同分取网站排序靠前的
    tie = sum(abs(x - sc[i]) < 1e-9 for x in sc) > 1
    if sc[i] >= MIN_SCORE and not tie:
        return cands[i], "品名", cands[i]
    return None, None, cands[i]


def stock(site, c):
    """→ (库存文字, 是否算有货)。线上或门店有售都算有货（用户 2026-12-20）。"""
    if site == "dm":
        if c.get("online"):
            return "有货（线上）", True
        # dm 上架、线上不发货：卡片 / 商品页都给「dm-Markt」入口 = 门店卖
        return "有货（门店，线上缺货）", True
    if c.get("store_only"):
        return "有货（仅门店）", True
    if c.get("online"):
        return "有货（线上）", True
    return "线上缺货（门店未知）", False


def retail_values(site, row):
    """一条 dm / Rossmann 结果 → ({品名, 税前价, 库存, 链接}, 提示列表)。row 为 None = 没复查这个站。"""
    lab = SITE_LABEL[site]
    if row is None:
        return {}, []
    if row.get("err"):
        return {"库存": "出错"}, [f"{lab} 复查出错: {row['err']}"]
    c, how, near = pick(row)
    if c is None:
        near_name = " ".join(x for x in (near.get("brand"), near.get("title")) if x) if near else ""
        hint = f"（最接近：{near_name}）" if near_name else ""
        return {"库存": "没找到"}, [f"{lab} 按 EAN / 品名都没找到{hint}"]
    notes = []
    gross = _num(c.get("price"))
    rate = row.get("rate")
    if rate is None:
        rate = 0.19
        if gross is not None:
            notes.append(f"{lab}: Odoo 没有销项税率，按 19% 算税前价")
    net = round(gross / (1 + rate), 2) if gross is not None else None
    st, _ = stock(site, c)
    if how == "品名":
        notes.append(f"{lab} 按品名配上（EAN {row.get('ean') or '无'} 搜不到），请核对")
    if gross is None:
        notes.append(f"{lab}: 网站不显示价格" + ("（仅门店销售）" if c.get("store_only") else ""))
    name = " ".join(x for x in (c.get("brand"), c.get("title")) if x)
    if c.get("brand") and c.get("title", "").lower().startswith(c["brand"].lower()):
        name = c["title"]
    link = (c.get("url") or "").split("?")[0] or None      # 去掉广告追踪参数
    return {"品名": name or None, "税前价": net, "库存": st, "链接": link}, notes


def has_stock(vals):
    return (vals.get("库存") or "").startswith("有货")
