# 新机器上:cp config.example.py config.py,再按本机实际路径填写。
# config.py 已 gitignore,不会被提交。
INPUT_DIR = "/path/to/excel/inputs"
OUTPUT_DIR = "/path/to/excel/outputs"

# 供应商简称覆盖: short_vendor() 的产出 → 最终写进 ERP `FS` 字段的代号。
# 放这里而不是 common/vendor.py: 公开库不能出现真实供应商名,
# 而用代号本来就是为了不点名。未列出的供应商保持 short_vendor() 原产出不变。
# 键 = short_vendor() 算出来的简称(不是采购单里的全名),值 = 你要的代号。
VENDOR_ALIAS = {
    # "某大批发商": "P",
    # "某连锁药房": "B",
}

# --- Odoo XML-RPC 只读拉数（odoo_api/）---------------------------------
# 也可以改用环境变量 ODOO_URL / ODOO_DB / ODOO_USER / ODOO_API_KEY，环境变量优先。
# api_key 用 Odoo 的 **API Key**（用户头像 → 我的资料 → 账号安全 → 开发者 API 密钥），
# 不要用登录密码：密钥能单独吊销、不受双因素影响、泄露了不等于账号被接管。
# config.py 已 gitignore；**凭据不要贴进对话、不要写进任何 .py 以外的地方**。
ODOO = {
    "url": "http://erp.example.local:8888",
    "db": "your_db_name",
    "user": "script_bot@example.com",
    "api_key": "",
}

# 算在途/预测库存时要排除的供应商（名字子串，ilike 匹配）。填本机实际值，不进 git。
# 用途：并非所有确认状态的采购单都会真的收货——某些系统集成会用 PO 建技术性映射，
# 这类单永远不到货，却会生成未完成入库 move，把 virtual_available 彻底毁掉。
# 2026-08-23 实测：全局 7460 条未完成入库里 7350 条（98.5%）来自单一供应商的这类单，
# 真实在途只有 105 条 / 88 个产品。不排除的话「在途/预测」两列没有任何参考价值。
# 先跑 odoo_api/discover.py 或按供应商聚合一次 stock.move，确认本机该填谁。
ODOO_EXCLUDE_VENDORS = []

# B2B 可用库存（b2b_stock/b2b_stock.py，每天定时）的输出目录：填销售/仓库都能打开的共享目录。
# 不填则写仓库内 output/YYYYMMDD/。
# B2B_STOCK_OUTDIR = "/path/to/shared/folder"

# 直邮代发：每个客户（按主单号）一套单号前缀 + 包裹费（direct_ship so / month 必填，check / ledger 用来核包裹费单价；
# 商业条款，只写在本机 config.py，不进 git；ISSUES [直邮代发] AA）。
# 每日 SO 按 base 收；有阶梯的客户当月包裹数 > tier → 整月应 × high_volume，月初 month 出差额 SO 补回；
# 不写 tier / high_volume = 无阶梯价。主单不在表里 so / month 就停（不会套用别的客户的前缀）。
# pool（选填）= 这个客户的订单池文件夹名，入库表分货时用来判断哪些已下单待发（direct_ship/receipt_split.py）。
# DIRECT_SHIP_CUSTOMERS = {
#     "S00000": {"prefix": "AA", "pool": "CustomerA", "packing": {"base": 0.00, "tier": 0, "high_volume": 0.00}},
#     "S00001": {"prefix": "BB", "packing": {"base": 0.00}},
# }

# 直邮订单池（direct_ship/order_pool.py）：发货表上的 PZN → 实际可发的 PZN，靠前优先。
# 订单池 / presort 用来判断有没有货；direct_ship so 会一律按替代品记账（替代品要在那张主单上）：
# DIRECT_SHIP_PZN_SUBST = {"00000000": ["11111111"]}

# 直营+健康 利润条款（procure/direct_health 用；客户商业条款，只写在本机 config.py，不进 git）：
# 平台裸价 J = 订单价 × net_rate[渠道]；利润率 = (J − 成本 ÷ cost_div − 头程 − J × fee_rate) ÷ 订单价；
# 期望价 = ROUNDDOWN(exp_k × (J × (1 − fee_rate) − 头程 − 订单价 × min_margin), 2)。
# DIRECT_HEALTH_TERMS = {"net_rate": {"健康": 0.0, "直营": 0.0, "保税": 0.0},
#                        "cost_div": 0.0, "fee_rate": 0.0, "min_margin": 0.0, "exp_k": 0.0}

# 打包台录像（packing_video/，ISSUES-扫码回流 [打包录像] A）：每个打包台一台 Windows 录制笔记本。
# 键与默认值见 packing_video/settings.py，只写要改的。摄像头名先跑 `python -m packing_video.pv probe` 看。
# 窗口程序（[打包录像] D）「设置」页存的摄像头 / 分辨率帧率 / 台号 / 保存位置 / 预览 / 取景框
# 在 %LOCALAPPDATA%\PackingVideo\settings.json，优先于这里。
# PACKING_VIDEO = {
#     "desk_id": "DESK1",
#     "video_root": r"D:\video",
#     "camera": "Logitech MX Brio",
#     "video_size": "3840x2160", "framerate": 15,
#     "encoder": "auto",          # 或 hevc_amf / hevc_qsv / hevc_nvenc / libx265
# }
