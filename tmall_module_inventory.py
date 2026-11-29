"""盘点天猫（及其他非官方）自定义模块往 Odoo 写了哪些数据 —— 只读。

用法:
  python3 tmall_module_inventory.py plan                       # 只打印将要执行的调用模板，不连 Odoo
  python3 tmall_module_inventory.py find                       # 步骤 1：列候选模块
  python3 tmall_module_inventory.py inventory -m <技术名> [-m <技术名> …] [-o tmall_module_inventory.md]
                                                               # 步骤 2–5：出报告

只读保证（两层）:
  1. 本脚本自己的白名单 RO_METHODS 比 odoo_client 更窄：只有
     search / search_read / read / search_count / fields_get / read_group。
  2. odoo_client.Odoo.execute 本身也拦写调用。
每次调用执行前先打印一行 "CALL model.method …"。

产出里不写配置参数的值、不写 cron / 服务器动作的代码原文（可能含密钥），
只写键名、长度和代码里调用的方法名。
"""
import argparse
import datetime as dt
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from odoo_api.odoo_client import Odoo, OdooError, m2o_id, m2o_name  # noqa: E402

RO_METHODS = {"search", "search_read", "read", "search_count", "fields_get", "read_group"}
KEYWORDS = ["tmall", "taobao", "voyage", "alibaba", "天猫"]
OFFICIAL_TARGETS = ["sale.order", "stock.picking", "account.move", "res.partner", "product.product"]
# 同步账号在官方表里再按哪个字段拆一层（看清写的是哪类单据）
TARGET_SPLIT = {"sale.order": "state", "stock.picking": "picking_type_id",
                "account.move": "move_type", "res.partner": "type", "product.product": None}
NO_ACTIVE = {"active_test": False}
# 每个继承模型的模块都会给这些自动字段登记 xmlid，不是本模块加的字段
MAGIC_FIELDS = {"id", "display_name", "__last_update", "create_uid", "create_date", "write_uid", "write_date"}
# 第 5 部分补充：接口没有专用账号时，改按模块关键字段统计官方表里「挂着模块数据」的记录
# (标签, 模型, 域, [分组字段…])；字段不存在 / 无权读时记入第 6 部分
LINKED = [
    ("VO 销售单（sale.order.shop_id 有值）", "sale.order", [("shop_id", "!=", False)],
     ["create_uid", "shop_id", "state", "create_date:year"]),
    ("Azoya 销售单（sale.order.stock_id 有值）", "sale.order", [("stock_id", "!=", False)],
     ["create_uid", "state", "create_date:year"]),
    ("VO 销售单的调拨单（stock.picking.sale_id.shop_id 有值）", "stock.picking",
     [("sale_id.shop_id", "!=", False)], ["create_uid", "picking_type_id", "create_date:year"]),
    ("Azoya 销售单的调拨单", "stock.picking", [("sale_id.stock_id", "!=", False)],
     ["create_uid", "picking_type_id", "create_date:year"]),
    ("VO 销售单开出的发票 / 退款（account.move 行关联 VO 销售行）", "account.move",
     [("invoice_line_ids.sale_line_ids.order_id.shop_id", "!=", False)],
     ["create_uid", "move_type", "create_date:year"]),
    ("VO 销售单的客户（res.partner，按 sale.order.partner_id 去重）", "sale.order",
     [("shop_id", "!=", False)], ["partner_id"]),
    ("挂了 VO 商品的产品（product.product.product_voyageone_id 有值）", "product.product",
     [("product_voyageone_id", "!=", False)], ["create_uid", "create_date:year"]),
]

PROBLEMS = []   # (项目, 原因) → 报告第 6 部分


# --------------------------------------------------------------------------
# 只读调用封装：先打印再执行
# --------------------------------------------------------------------------
class RO:
    def __init__(self, odoo, quiet=False):
        self.o, self.quiet = odoo, quiet

    def call(self, model, method, args=None, kwargs=None):
        if method not in RO_METHODS:
            raise SystemExit(f"拒绝：{model}.{method} 不在只读白名单 {sorted(RO_METHODS)}")
        if not self.quiet:
            a = repr(args or [])
            print(f"CALL {model}.{method} {a[:160]}{'…' if len(a) > 160 else ''} "
                  f"{({k: v for k, v in (kwargs or {}).items() if k != 'context'}) or ''}")
        return self.o.execute(model, method, args, kwargs)

    def search_read(self, model, domain, fields, order="id", limit=None, ctx=None):
        out, offset, batch = [], 0, 2000
        while True:
            kw = {"order": order, "offset": offset, "limit": batch if limit is None else limit}
            if ctx:
                kw["context"] = ctx
            chunk = self.call(model, "search_read", [domain, fields], kw)
            out.extend(chunk)
            if limit is not None or len(chunk) < batch:
                return out
            offset += batch

    def read(self, model, ids, fields, ctx=None):
        if not ids:
            return []
        return self.call(model, "read", [list(ids), fields], {"context": ctx or {}})

    def count(self, model, domain, ctx=None):
        return self.call(model, "search_count", [domain], {"context": ctx or NO_ACTIVE})

    def group(self, model, domain, fields, groupby, ctx=None):
        return self.call(model, "read_group", [domain, fields, groupby],
                         {"lazy": False, "context": ctx or NO_ACTIVE})

    def fields(self, model):
        return self.call(model, "fields_get", [], {"attributes": ["string", "type", "store", "relation"]})


# --------------------------------------------------------------------------
# plan：静态打印调用模板
# --------------------------------------------------------------------------
PLAN = """\
步骤 1 find
  ir.module.module.search_read [('state','=','installed'),('author','not ilike','Odoo S.A.')]
  ir.module.module.search_read ['|',('name','ilike',kw),('shortdesc','ilike',kw)]   对 kw in {kw}
步骤 2 依赖
  ir.module.module.search_read [('name','in',模块)]                         版本 / 作者
  ir.module.module.dependency.search_read [('module_id','in',模块 id)]     它依赖谁
  ir.module.module.dependency.search_read [('name','in',模块)]             谁依赖它
步骤 3 模块建的记录
  ir.model.data.read_group [('module','in',模块)] groupby model
  ir.model.data.search_read 同上（拿 res_id）
  ir.model.read / ir.model.fields.read / ir.cron.read / ir.actions.server.read /
  ir.config_parameter.read / res.users.read      按 res_id
  ir.config_parameter.search_read [('key','ilike',kw)]                     运行时 set_param 写的键
  ir.cron.search_read  按 model_id ∈ 新表 或 名称含关键词                   不靠 xmlid 的 cron
步骤 4 使用情况
  <新表>.search_count []  + search_read order create_date asc/desc limit 1
  <官方表>.search_count [] / [(f,'!=',False)]  + search_read order write_date desc limit 1
步骤 5 同步账号
  <新表>.read_group [] groupby create_uid
  <官方表>.read_group [('create_uid','in',账号)] groupby create_uid / 拆分字段
  <官方表>.search_read [('create_uid','=',账号)] order create_date desc limit 1
全部带 context active_test=False（含归档记录）；不调用任何写方法。
""".format(kw=KEYWORDS)


# --------------------------------------------------------------------------
# 步骤 1
# --------------------------------------------------------------------------
MOD_FIELDS = ["name", "shortdesc", "author", "state", "installed_version", "latest_version",
              "summary", "website"]


def find(ro):
    try:
        return _find_modules(ro)
    except OdooError as e:
        print(f"\n! 读不了 ir.module.module（{str(e)[:80]}）→ 改用 ir.model.data 的模块名", file=sys.stderr)
        return None, _find_from_imd(ro)


def _find_from_imd(ro):
    """API 用户没有「管理/设置」权限时的兜底：ir.model.data 里出现过的模块名 + 条数。"""
    g = ro.group("ir.model.data", [], ["module"], ["module"])
    allm = {x["module"]: x["__count"] for x in g if x["module"]}
    hits = {m: ({"name": m, "state": "（有 xmlid，应为已安装）", "author": "?", "shortdesc": f"{n} 条 xmlid"},
                [k for k in KEYWORDS if k in m.lower()]) for m, n in allm.items()
            if any(k in m.lower() for k in KEYWORDS)}
    print(f"\n== ir.model.data 里的全部 {len(allm)} 个模块（无法区分作者，需人工辨认非官方的）==")
    print("  " + " ".join(f"{m}({n})" for m, n in sorted(allm.items())))
    return hits


def _find_modules(ro):
    nonoff = ro.search_read("ir.module.module",
                            [("state", "=", "installed"), ("author", "not ilike", "Odoo S.A.")],
                            MOD_FIELDS, order="name")
    hits = {}
    for kw in KEYWORDS:
        for r in ro.search_read("ir.module.module",
                                ["|", ("name", "ilike", kw), ("shortdesc", "ilike", kw)],
                                MOD_FIELDS, order="name"):
            hits.setdefault(r["name"], (r, []))[1].append(kw)
    return nonoff, hits


def print_find(nonoff, hits):
    nonoff = nonoff or []
    print(f"\n== 已安装、作者不含 Odoo S.A. 的模块：{len(nonoff)} 个 ==")
    for r in nonoff:
        mark = "  ★关键词" if r["name"] in hits else ""
        print(f"  {r['name']:<40} {r['installed_version'] or '':<14} {(r['author'] or '')[:30]:<30} "
              f"{(r['shortdesc'] or '')[:50]}{mark}")
    print(f"\n== 名称/描述命中关键词 {KEYWORDS} 的模块（任意状态）：{len(hits)} 个 ==")
    for name, (r, kws) in sorted(hits.items()):
        print(f"  {name:<40} state={r['state']:<14} author={(r['author'] or '')[:30]:<30} "
              f"{(r['shortdesc'] or '')[:50]}  ← {','.join(kws)}")


# --------------------------------------------------------------------------
# 步骤 2–5
# --------------------------------------------------------------------------
def d(x):
    """日期时间串 → 'YYYY-MM-DD'。"""
    return (x or "")[:10] or "—"


def safe(label, fn, default=None):
    try:
        return fn()
    except (OdooError, Exception) as e:  # noqa: BLE001 — 报告里如实记下，不中断整份盘点
        PROBLEMS.append((label, str(e).splitlines()[0][:200]))
        print(f"  ! {label}: {e}", file=sys.stderr)
        return default


def code_calls(code):
    """从代码里只提取方法调用名（model.xxx( / env['...']），不输出代码原文。"""
    if not code:
        return ""
    calls = re.findall(r"(?:model|records?|env\[['\"][\w.]+['\"]\])\.(\w+)\(", code)
    envs = re.findall(r"env\[['\"]([\w.]+)['\"]\]", code)
    parts = []
    if calls:
        parts.append(", ".join(dict.fromkeys(calls)))
    if envs:
        parts.append("env: " + ", ".join(dict.fromkeys(envs)))
    return "; ".join(parts) or f"(代码 {len(code)} 字符，未识别出方法名)"


def inventory(ro, modules):
    R = {"modules": modules, "generated": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}

    # ---- 2. 模块信息与依赖
    mods = safe("模块信息 ir.module.module", lambda: ro.search_read(
        "ir.module.module", [("name", "in", modules)], MOD_FIELDS + ["id"]), None)
    R["mod"] = mods or [{"name": m, "shortdesc": "?", "installed_version": "?", "author": "?"}
                        for m in modules]
    R["mod_denied"] = mods is None
    mod_ids = [m["id"] for m in mods or []]
    R["depends_on"] = safe("依赖 ir.module.module.dependency（它依赖谁）", lambda: ro.search_read(
        "ir.module.module.dependency", [("module_id", "in", mod_ids)],
        ["module_id", "name", "state"], order="name"), None) if mods else None
    R["depended_by"] = safe("依赖 ir.module.module.dependency（谁依赖它）", lambda: ro.search_read(
        "ir.module.module.dependency", [("name", "in", modules)],
        ["module_id", "name", "state"], order="name"), None) if mods else None
    by_ids = list({m2o_id(r["module_id"]) for r in R["depended_by"] or []})
    R["depended_by_mod"] = {m["id"]: m for m in safe("依赖方模块信息", lambda: ro.read(
        "ir.module.module", by_ids, ["name", "state", "author", "shortdesc"]), []) or []}

    # ---- 3. ir.model.data
    R["imd_groups"] = ro.group("ir.model.data", [("module", "in", modules)], ["model"], ["model"])
    imd = ro.search_read("ir.model.data", [("module", "in", modules)],
                         ["module", "model", "name", "res_id"])
    ids_by, owner = {}, {}
    for r in imd:
        ids_by.setdefault(r["model"], []).append(r["res_id"])
        owner.setdefault((r["model"], r["res_id"]), set()).add(r["module"])
    R["owner"] = {k: "+".join(sorted(v)) for k, v in owner.items()}
    ids_by = {k: sorted(set(v)) for k, v in ids_by.items()}   # 两个模块都登记的同一记录只算一次

    def other_modules(model_name, res_ids):
        """同一条 ir.model / ir.model.fields 记录还被哪些别的模块登记过 xmlid。
        （ir.model 的 modules 字段要读 ir.module.module，非管理员读不了，所以直接查 ir.model.data。）"""
        out = {}
        ids = list(res_ids)
        for i in range(0, len(ids), 1000):
            for r in ro.search_read("ir.model.data", [("model", "=", model_name),
                                                     ("res_id", "in", ids[i:i + 1000]),
                                                     ("module", "not in", modules)],
                                    ["module", "res_id"]):
                out.setdefault(r["res_id"], set()).add(r["module"])
        return out

    all_models = ro.read("ir.model", ids_by.get("ir.model", []),
                         ["model", "name", "transient", "state"], ctx=NO_ACTIVE)
    mo = other_modules("ir.model", ids_by.get("ir.model", []))
    for m in all_models:
        m["others"] = sorted(mo.get(m["id"], []))
    models = [m for m in all_models if not m["others"]]          # 本模块新建的表
    R["models"] = models
    R["models_extended"] = [m for m in all_models if m["others"]]  # 本模块只是扩展的官方表
    new_model_names = {m["model"] for m in models}

    fld = ro.read("ir.model.fields", ids_by.get("ir.model.fields", []),
                  ["name", "model", "ttype", "field_description", "store", "relation",
                   "state", "required"], ctx=NO_ACTIVE)
    fo = other_modules("ir.model.fields", ids_by.get("ir.model.fields", []))
    for f in fld:
        f["others"] = sorted(fo.get(f["id"], []))
    R["fields_new"] = [f for f in fld if f["model"] in new_model_names]
    R["fields_off"] = [f for f in fld if f["model"] not in new_model_names
                       and not (f["name"] in MAGIC_FIELDS and f["others"])]
    R["magic_skipped"] = sorted({f["model"] for f in fld if f["model"] not in new_model_names
                                 and f["name"] in MAGIC_FIELDS and f["others"]})

    # xmlid 名本身不用读目标表也拿得到（ir.model.data 可读）——目标表读不了时至少列出名字
    R["xmlid_names"] = {m: sorted(r["name"] for r in imd if r["model"] == m)
                        for m in ("ir.cron", "ir.actions.server", "ir.config_parameter", "res.users")}

    def read_crons():
        cron_fields_all = ro.fields("ir.cron")
        cron_f = [f for f in ["name", "active", "interval_number", "interval_type", "nextcall",
                              "lastcall", "numbercall", "model_id", "user_id", "code", "state"]
                  if f in cron_fields_all]
        crons = ro.read("ir.cron", ids_by.get("ir.cron", []), cron_f, ctx=NO_ACTIVE)
        seen = {c["id"] for c in crons}   # 不靠 xmlid 建的 cron：挂在新表上的，或名称含关键词的
        dom = ["|"] * (len(KEYWORDS) - 1) + [("name", "ilike", k) for k in KEYWORDS]
        if new_model_names:
            dom = ["|", ("model_id.model", "in", sorted(new_model_names))] + dom
        for c in ro.search_read("ir.cron", dom, cron_f, ctx=NO_ACTIVE):
            if c["id"] not in seen:
                c["_no_xmlid"] = True
                crons.append(c)
        return crons
    R["crons"] = safe("定时任务 ir.cron", read_crons, None)

    def read_actions():
        ids = ids_by.get("ir.actions.server", [])
        try:
            return ro.read("ir.actions.server", ids, ["name", "model_id", "state", "code", "usage"],
                           ctx=NO_ACTIVE)
        except OdooError:   # code 字段只给「管理/设置」组；去掉它再读
            PROBLEMS.append(("服务器动作的代码（ir.actions.server.code）", "API 用户无权读 code 字段，只列名称与模型"))
            return ro.read("ir.actions.server", ids, ["name", "model_id", "state", "usage"], ctx=NO_ACTIVE)
    R["actions"] = safe("服务器动作 ir.actions.server", read_actions, None)

    def read_params():
        params = ro.read("ir.config_parameter", ids_by.get("ir.config_parameter", []), ["key", "value"])
        seenp = {p["id"] for p in params}
        keys = KEYWORDS + modules
        pdom = ["|"] * (len(keys) - 1) + [("key", "ilike", k) for k in keys]
        for p in ro.search_read("ir.config_parameter", pdom, ["key", "value"]):
            if p["id"] not in seenp:
                p["_no_xmlid"] = True
                params.append(p)
        return params
    R["params"] = safe("系统参数 ir.config_parameter", read_params, None)

    R["users"] = ro.read("res.users", ids_by.get("res.users", []),
                         ["login", "name", "active", "login_date", "share"], ctx=NO_ACTIVE)

    # ---- 4a. 新表使用情况
    R["model_usage"] = {}
    for m in models:
        name = m["model"]
        if m.get("transient"):
            R["model_usage"][name] = {"note": "TransientModel（向导，临时数据，定期自动清空）"}
            continue
        f = safe(f"{name}.fields_get", lambda: ro.fields(name), {})
        if not f:
            R["model_usage"][name] = {"note": "无法读取（可能是 AbstractModel，没有数据库表）"}
            continue
        u = {}
        u["count"] = safe(f"{name}.search_count", lambda: ro.count(name, []))
        if "create_date" in f:
            first = safe(f"{name} 最早记录", lambda: ro.search_read(
                name, [], ["create_date"], order="create_date asc, id asc", limit=1, ctx=NO_ACTIVE), [])
            last = safe(f"{name} 最晚记录", lambda: ro.search_read(
                name, [], ["create_date"], order="create_date desc, id desc", limit=1, ctx=NO_ACTIVE), [])
            u["first"] = first[0]["create_date"] if first else None
            u["last"] = last[0]["create_date"] if last else None
        if "write_date" in f and u.get("count"):
            lw = safe(f"{name} 最近修改", lambda: ro.search_read(
                name, [], ["write_date"], order="write_date desc, id desc", limit=1, ctx=NO_ACTIVE), [])
            u["last_write"] = lw[0]["write_date"] if lw else None
        if "create_uid" in f and u.get("count"):
            u["by_uid"] = safe(f"{name} 按 create_uid 分组", lambda: ro.group(
                name, [], ["create_uid"], ["create_uid"]), [])
        R["model_usage"][name] = u

    # ---- 4b. 官方表上的字段使用情况
    totals = {}
    R["field_usage"] = {}
    for fd in R["fields_off"]:
        model, fname = fd["model"], fd["name"]
        key = (model, fname)
        if not fd.get("store"):
            R["field_usage"][key] = {"note": "非存储字段（计算/关联），不能按值统计"}
            continue
        if model not in totals:
            totals[model] = safe(f"{model}.search_count", lambda: ro.count(model, []))
        dom = [(fname, "!=", False)]
        u = {"total": totals[model]}
        u["filled"] = safe(f"{model}.{fname} 有值计数", lambda: ro.count(model, dom))
        if u["filled"]:
            mf = ro.o.fields_of(model)
            order = "write_date desc, id desc" if "write_date" in mf else "id desc"
            last = safe(f"{model}.{fname} 最近有值", lambda: ro.search_read(
                model, dom, ["write_date", "create_date"], order=order, limit=1, ctx=NO_ACTIVE), [])
            if last:
                u["last_write"] = last[0].get("write_date")
                u["last_create_of_latest"] = last[0].get("create_date")
            if "create_date" in mf:
                lc = safe(f"{model}.{fname} 最近新建且有值", lambda: ro.search_read(
                    model, dom, ["create_date"], order="create_date desc, id desc", limit=1,
                    ctx=NO_ACTIVE), [])
                u["last_create"] = lc[0]["create_date"] if lc else None
        R["field_usage"][key] = u

    # ---- 5. 同步账号
    cand = {}   # uid → 来源说明
    for name, u in R["model_usage"].items():
        for g in u.get("by_uid") or []:
            uid = m2o_id(g["create_uid"])
            if uid:
                cand.setdefault(uid, {"name": m2o_name(g["create_uid"]), "src": []})["src"].append(
                    f"{name} 建 {g['__count']} 条")
    for c in R["crons"] or []:
        uid = m2o_id(c.get("user_id"))
        if uid:
            cand.setdefault(uid, {"name": m2o_name(c["user_id"]), "src": []})["src"].append(
                f"cron「{c['name']}」的执行用户")
    for usr in R["users"]:
        cand.setdefault(usr["id"], {"name": usr["name"], "src": []})["src"].append("模块 xmlid 建的用户")
    R["sync_candidates"] = cand

    R["sync_usage"] = {}
    uids = sorted(cand)
    for model in OFFICIAL_TARGETS:
        if not uids:
            break
        mu = {"total": safe(f"{model}.search_count", lambda: ro.count(model, []))}
        groups = safe(f"{model} 按 create_uid", lambda: ro.group(
            model, [("create_uid", "in", uids)], ["create_uid"], ["create_uid"]), []) or []
        mu["by_uid"] = {m2o_id(g["create_uid"]): g["__count"] for g in groups}
        mu["last"], mu["split"] = {}, {}
        split = TARGET_SPLIT.get(model)
        for uid, n in mu["by_uid"].items():
            if not n:
                continue
            last = safe(f"{model} uid={uid} 最近", lambda: ro.search_read(
                model, [("create_uid", "=", uid)], ["create_date"],
                order="create_date desc, id desc", limit=1, ctx=NO_ACTIVE), [])
            first = safe(f"{model} uid={uid} 最早", lambda: ro.search_read(
                model, [("create_uid", "=", uid)], ["create_date"],
                order="create_date asc, id asc", limit=1, ctx=NO_ACTIVE), [])
            mu["last"][uid] = (first[0]["create_date"] if first else None,
                               last[0]["create_date"] if last else None)
            if split:
                sg = safe(f"{model} uid={uid} 按 {split}", lambda: ro.group(
                    model, [("create_uid", "=", uid)], [split], [split]), []) or []
                mu["split"][uid] = [(g[split][1] if isinstance(g[split], list) else g[split],
                                     g["__count"]) for g in sg]
        R["sync_usage"][model] = mu

    R["linked"] = []
    for label, model, dom, groups in LINKED:
        item = {"label": label, "model": model, "domain": dom}
        if groups == ["partner_id"]:
            g = safe(label, lambda: ro.group(model, dom, ["partner_id"], ["partner_id"]), None)
            item["count"] = None if g is None else len(g)
            item["note"] = "不同客户数"
            R["linked"].append(item)
            continue
        item["count"] = safe(label, lambda: ro.count(model, dom))
        if item["count"] is None:
            R["linked"].append(item)
            continue
        if item["count"]:
            last = safe(f"{label} 最近", lambda: ro.search_read(
                model, dom, ["create_date"], order="create_date desc, id desc", limit=1, ctx=NO_ACTIVE), [])
            item["last"] = last[0]["create_date"] if last else None
            item["groups"] = {}
            for gb in groups:
                base = gb.split(":")[0]
                rows = safe(f"{label} 按 {gb}", lambda: ro.group(model, dom, [base], [gb]), []) or []
                item["groups"][gb] = [((r[gb][1] if isinstance(r[gb], list) else r[gb]) or "（空）",
                                       r["__count"]) for r in rows]
        R["linked"].append(item)
    return R


# --------------------------------------------------------------------------
# 报告
# --------------------------------------------------------------------------
def md_table(head, rows):
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    for r in rows:
        out.append("| " + " | ".join(str(c).replace("|", "\\|").replace("\n", " ") for c in r) + " |")
    return "\n".join(out)


def render(R):
    L = [f"# 天猫自定义模块数据盘点", "",
         f"- 生成时间：{R['generated']}（脚本 `tmall_module_inventory.py`，全程只读）",
         f"- 盘点模块：{', '.join('`%s`' % m for m in R['modules'])}",
         "- 计数含已归档记录（`active_test=False`）；只陈述事实，不含取舍结论。", ""]

    # 1
    L += ["## 1. 模块信息", ""]
    L.append(md_table(["技术名", "名称", "已装版本", "作者", "网站", "摘要"],
                      [[m["name"], m["shortdesc"], m["installed_version"], m["author"],
                        m.get("website") or "", m.get("summary") or ""] for m in R["mod"]]))
    L += ["", "**它依赖的模块**", ""]
    if R["depends_on"] is None:
        L.append("（查不到：API 用户无权读 ir.module.module.dependency，见第 6 部分）")
    else:
        L.append(md_table(["本模块", "依赖", "依赖方状态"],
                          [[m2o_name(r["module_id"]), r["name"], r.get("state") or ""]
                           for r in R["depends_on"]]) if R["depends_on"] else "（无）")
    L += ["", "**依赖它的模块**（卸载 / 不升级它时会一起受影响）", ""]
    rows = []
    if R["depended_by"] is None:
        L.append("（查不到：同上）")
    for r in R["depended_by"] or []:
        m = R["depended_by_mod"].get(m2o_id(r["module_id"]), {})
        rows.append([m.get("name", m2o_name(r["module_id"])), r["name"], m.get("state", ""),
                     m.get("author", ""), m.get("shortdesc", "")])
    if R["depended_by"] is not None:
        L.append(md_table(["模块", "依赖于", "状态", "作者", "名称"], rows) if rows else "（无）")
    L += ["", "**模块在 `ir.model.data` 里登记的记录（按 model 分组）**", ""]
    L.append(md_table(["model", "条数"], [[g["model"], g["__count"]] for g in
                                         sorted(R["imd_groups"], key=lambda g: -g["__count"])]))

    # 2
    L += ["", "## 2. 新建的表", ""]
    rows = []
    for m in sorted(R["models"], key=lambda m: (R["owner"].get(("ir.model", m["id"]), ""), m["model"])):
        u = R["model_usage"].get(m["model"], {})
        rows.append([R["owner"].get(("ir.model", m["id"]), ""), f"`{m['model']}`", m["name"],
                     u.get("note") or ("无权读取" if u.get("count") is None else u["count"]), d(u.get("first")), d(u.get("last")),
                     d(u.get("last_write")),
                     ", ".join(f"{m2o_name(g['create_uid']) or '（空）'}×{g['__count']}"
                               for g in sorted(u.get("by_uid") or [], key=lambda g: -g["__count"])[:4])])
    L.append(md_table(["模块", "技术名", "说明", "记录数", "最早 create", "最晚 create", "最近修改",
                       "创建人（前 4）"], rows) if rows else "（模块没有新建表）")
    if R["models_extended"]:
        L += ["", "本模块还扩展了这些已有的表（加字段 / 改写方法，不是新表）："
              + "、".join(f"`{m['model']}`" for m in R["models_extended"])]
    if R["fields_new"]:
        L += ["", f"新表上共 {len(R['fields_new'])} 个字段（明细略，可重跑脚本看 ir.model.fields）。"]

    # 3
    L += ["", "## 3. 加在官方表上的字段", "",
          "「也被这些模块定义」非空 = 该字段官方模块里本来就有，本模块只是改写（如 selection_add / 改属性），"
          "不是新字段。boolean 字段：有值条数 = 值为 True 的条数，False 与「没填」无法区分。", ""]
    rows = []
    for fd in sorted(R["fields_off"], key=lambda f: (R["owner"].get(("ir.model.fields", f["id"]), ""), f["model"], f["name"])):
        u = R["field_usage"].get((fd["model"], fd["name"]), {})
        others = fd["others"]
        typ = fd["ttype"] + (f"→{fd['relation']}" if fd.get("relation") else "")
        if u.get("note"):
            filled = u["note"]
        else:
            filled = f"{u.get('filled', '?')} / {u.get('total', '?')}"
            if fd["ttype"] == "boolean":
                filled += "（True 数，见上）"
        rows.append([R["owner"].get(("ir.model.fields", fd["id"]), ""), f"`{fd['model']}`", f"`{fd['name']}`", typ, fd["field_description"], filled,
                     d(u.get("last_create")), d(u.get("last_write")), ", ".join(others)])
    L.append(md_table(["模块", "所属表", "字段名", "类型", "标签", "有值 / 总数", "最近新建且有值",
                       "有值记录最近修改", "也被这些模块定义"], rows) if rows else "（无）")
    if R.get("magic_skipped"):
        L += ["", "已略去 Odoo 自动字段（id / display_name / __last_update 等，每个继承该表的模块都会登记）："
              + "、".join(f"`{m}`" for m in R["magic_skipped"])
              + "。若某表在上表里没有出现，说明本模块在那张表上只有这些自动字段、没有加真实字段。"]

    # 4
    L += ["", "## 4. 定时任务和配置", "", "**定时任务 `ir.cron`**", ""]
    rows = []
    if R["crons"] is None:
        L.append("（读不到 ir.cron：API 用户无权限。模块登记的 cron xmlid："
                 + ("、".join(f"`{n}`" for n in R["xmlid_names"]["ir.cron"]) or "无") + "）")
    for c in sorted(R["crons"] or [], key=lambda c: c["name"]):
        rows.append([c["name"] + ("（无 xmlid，按表 / 名称找到）" if c.get("_no_xmlid") else ""),
                     "是" if c.get("active") else "否",
                     f"每 {c.get('interval_number')} {c.get('interval_type')}",
                     c.get("nextcall") or "—", c.get("lastcall") or "—",
                     c.get("numbercall", ""), m2o_name(c.get("model_id")), m2o_name(c.get("user_id")),
                     code_calls(c.get("code"))])
    L.append(md_table(["名称", "启用", "间隔", "nextcall", "lastcall", "剩余次数", "模型", "执行用户",
                       "代码调用"], rows) if rows else ("" if R["crons"] is None else "（无）"))
    L += ["", "**服务器动作 `ir.actions.server`**", ""]
    if R["actions"] is None:
        L.append("（读不到 ir.actions.server：API 用户无权限。xmlid："
                 + ("、".join(f"`{n}`" for n in R["xmlid_names"]["ir.actions.server"]) or "无") + "）")
    else:
        rows = [[a["name"], m2o_name(a.get("model_id")), a.get("state"), a.get("usage"),
                 code_calls(a.get("code"))] for a in R["actions"]]
        L.append(md_table(["名称", "模型", "类型", "用途", "代码调用"], rows) if rows else "（无）")
    L += ["", "**系统参数 `ir.config_parameter`**（值不写出，只写是否有值与长度）", ""]
    if R["params"] is None:
        L.append("（读不到 ir.config_parameter：API 用户无权限。模块登记的参数 xmlid："
                 + ("、".join(f"`{n}`" for n in R["xmlid_names"]["ir.config_parameter"]) or "无") + "）")
    else:
        rows = [[f"`{p['key']}`", f"已设置（{len(p['value'])} 字符）" if p.get("value") else "空",
                 "按键名找到（无 xmlid）" if p.get("_no_xmlid") else "模块 xmlid"] for p in R["params"]]
        L.append(md_table(["键", "值", "来源"], rows) if rows else "（无）")
    L += ["", "**模块建的用户 `res.users`**", ""]
    rows = [[u["login"], u["name"], "是" if u["active"] else "否", d(u.get("login_date")),
             "门户/共享" if u.get("share") else "内部"] for u in R["users"]]
    L.append(md_table(["登录名", "名称", "启用", "最近登录", "类型"], rows) if rows else "（无）")

    # 5
    L += ["", "## 5. 同步账号在各官方表里创建的记录", "", "**候选账号**（从新表的 create_uid、cron 执行用户、模块建的用户汇总）", ""]
    cand = R["sync_candidates"]
    L.append(md_table(["uid", "名称", "依据"], [[uid, c["name"], "；".join(c["src"])]
                                                for uid, c in sorted(cand.items())]) if cand else "（找不到）")
    L += ["", "注意：若候选里有人工账号（如管理员），它在官方表里的创建数包含人手操作，不全是接口写的。", ""]
    rows = []
    for model, mu in R["sync_usage"].items():
        for uid in sorted(cand):
            n = mu["by_uid"].get(uid, 0)
            first, last = mu["last"].get(uid, (None, None))
            split = "；".join(f"{k}: {v}" for k, v in sorted(mu["split"].get(uid, []), key=lambda x: -x[1])[:6])
            rows.append([f"`{model}`", f"{uid} {cand[uid]['name']}", n, mu.get("total", "?"),
                         d(first), d(last), split])
    L.append(md_table(["官方表", "账号", "该账号创建", "表总数", "最早", "最近", "拆分（前 6）"], rows)
             if rows else "（无候选账号，未统计）")

    L += ["", "### 5b. 官方表里挂着模块数据的记录（按模块关键字段统计，不依赖同步账号）", ""]
    for it in R.get("linked", []):
        cnt = "无法查询（见第 6 部分）" if it["count"] is None else it["count"]
        L.append(f"- **{it['label']}**：{cnt}{'（' + it['note'] + '）' if it.get('note') else ''}"
                 + (f"，最近新建 {d(it.get('last'))}" if it.get("last") else ""))
        for gb, rows in (it.get("groups") or {}).items():
            rows = sorted(rows, key=lambda x: str(x[0])) if gb.endswith(":year") else \
                sorted(rows, key=lambda x: -x[1])
            shown = "；".join(f"{k}: {v}" for k, v in rows[:12]) + ("；…" if len(rows) > 12 else "")
            L.append(f"  - 按 `{gb}`：{shown}")

    # 6
    L += ["", "## 6. 查不到或无法确定的项目", ""]
    for item, why in PROBLEMS:
        L.append(f"- 查询失败 · {item}：{why}")
    if R.get("mod_denied"):
        L += ["- 模块作者、版本、依赖关系（第 1 部分的 ?）：本 API 用户不在「管理/设置」组，读不了 "
              "`ir.module.module` / `ir.module.module.dependency`。补法：用管理员的 key 重跑本脚本，"
              "或直接看服务器上模块目录里的 `__manifest__.py`（author / version / depends）。"]
    if R.get("crons") is None or R.get("params") is None:
        L += ["- 定时任务的间隔 / 启用 / nextcall、系统参数的值：同上需管理员权限；"
              "也可在 Odoo 界面「设置 → 技术 → 计划的动作 / 系统参数」按第 4 部分列出的名字查看。"
              "cron 的执行用户也因此未知，第 5 部分的候选账号里没有它。"]
    L += [
        "- （推断）`stock.picking` 的创建人多为 OdooBot：Odoo 14 确认销售单时，库存规则以超级用户身份建调拨单，"
        "这是官方流程，不能据此判定是接口直接写的。",
        "- 通过 XML-RPC 只能看到数据库里的登记（ir.model.data / ir.model.fields 等）。模块里纯 Python 的逻辑"
        "——重写官方方法（如 `sale.order.action_confirm`、`stock.picking` 出库回传）、不加字段只改写官方字段值、"
        "调外部 API 的代码——在数据库里没有痕迹，需要读模块源码才能确定。",
        "- 不建 xmlid 的数据（运行时 `set_param`、代码里 `create` 的 cron 等）只能按关键词和挂靠表兜底搜索，可能有漏。",
        "- 同步账号是推断：接口若用 sudo / 管理员 / OdooBot 写数据，与人工操作混在一起，无法从 create_uid 单独分离。",
        "- 计数受本 API 用户的记录规则约束（多公司 / 权限组）；看不到的公司或记录不在计数里。",
        "- 「最近有值日期」用的是有值记录的 write_date / create_date，不等于该字段本身被写入的时间（Odoo 不记字段级时间，"
        "除非开了 tracking，那要查 mail.tracking.value）。",
    ]
    return "\n".join(L) + "\n"


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("plan", help="只打印调用模板，不连 Odoo")
    sub.add_parser("find", help="步骤 1：列候选模块")
    p = sub.add_parser("inventory", help="步骤 2–5：出报告")
    p.add_argument("-m", "--module", action="append", required=True, help="模块技术名，可多次")
    p.add_argument("-o", "--out", default="tmall_module_inventory.md")
    p.add_argument("-q", "--quiet", action="store_true", help="不逐条打印 CALL")
    a = ap.parse_args()

    if a.cmd == "plan":
        print(PLAN)
        return
    odoo = Odoo.connect()
    ro = RO(odoo, quiet=getattr(a, "quiet", False))
    if a.cmd == "find":
        print_find(*find(ro))
        return
    R = inventory(ro, a.module)
    with open(a.out, "w", encoding="utf-8") as fh:
        fh.write(render(R))
    print(f"\n写出 {a.out}；共 {odoo.call_count} 次只读调用，失败 {len(PROBLEMS)} 项（见第 6 部分）。")


if __name__ == "__main__":
    main()
