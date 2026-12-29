# erp_excel_convert

围绕同一套 ERP 导出的本地 Excel 自动化脚本。**多条互不相干的流水线共处一个仓库**——
业务上各管一摊，技术上共用 `common/`（Excel 排版）、双击运行分发、多机同步与 journal/ISSUES 工作流。

## 仓库结构

按业务域分组（2026-12-13 ISSUES [整理] B）。目录仍是一条流水线一个顶层目录；**流水线之间不互相 import**，被第二条流水线用到的函数放 `common/`（GUI 外壳 `vo_orders/gui.py`、`sales_insight/erp_writeback_gui.py` 组合多条流水线除外；`restock/quote_fill.py` 复用 `po_import` 的 PO 导入模板读写，同属采购，暂列例外）。

| 目录 | 流水线 | 入口 | 详细文档 | 状态 |
|---|---|---|---|---|
| **一、天猫 B2C 履约** | | | | |
| `vo_orders/` | **VO 拉单**（天猫 B2C 履约，本文档主体） | `Mac双击运行.command` / `Windows双击运行.bat` → `vo_orders/gui.py` | 本文档 + [SPEC.md](SPEC.md) | 在用 |
| `扫码/` | **运单扫码回流**——**非独立流水线**：VO 拉单阶段一↔阶段二之间的可选替换段（单文件 HTML，零依赖，跑在仓库机）；同台也混扫直邮的 `PTYY` / `SF` 运单，按渠道分开计数、分批清点，导出 `直邮实际发货_<店>_YYYYMMDD.csv` 给直邮代发（ISSUES-扫码回流 [扫码] D） | 浏览器打开 `扫码/扫码回流.html` | [扫码/README.md](扫码/README.md) + [下方章节](#运单扫码回流替代纸质勾选--手工转录) | 在用 |
| `packing_video/` | **打包台录像 + 按运单号调取**（天猫调包投诉举证：每台 Windows 笔记本 ffmpeg 连续录像 5 分钟一段 + 台号时间水印；`扫码回流.html` 由本服务托管时，每次 LP / 直邮 PTYY / 清单内 SF / `PAUSE` 扫码旁路写 SQLite；下一次扫码后自动 `-c copy` 截出上一单片段 `clips/YYYYMMDD/<运单号>.mp4`；本机查询页按运单号播放 / 下载、写访问日志；打完再扫同号 = 结束闭环，截后自动校验，分段留 14 天 / 片段留 180 天自动清理并盯磁盘，画面冻结自动重启，查询页可下载 1080p H.264 给天猫、看每日统计；录像、片段、库只在录制机本地；仓库电脑上是独立窗口程序（扫码 / 查视频 / 每日统计 / 设置、小预览 + 取景框、关窗确认），安装包安装） | 仓库电脑：装 `PackingVideo_Setup_日期.exe` 后双击桌面「打包录像」（`build_packing_video_exe.bat` 打包，自带 Python 运行时 + ffmpeg + pywebview）；源码：`python -m packing_video.pv app`（窗口）或 `probe` → `serve`（浏览器开 `http://localhost:8765/scan` 扫码、`/` 查询） | [packing_video/README.md](packing_video/README.md) + [启动说明/运行指令.md](启动说明/运行指令.md) 二十七 | 建设中（2026-12-14 起 MVP，待 MX Brio 现场验证） |
| `扫码/pick_out.py` | **扫码挑包裹**（已打包的托盘里挑出取消 / 有问题的包裹：待拣出表 + 整批发货表 → 仓库双击就能用的单文件网页，待拣出的整屏红 + 报警并要确认；**纯文件进出，不连 Odoo**，和扫码回流互不相干） | `python 扫码/pick_out.py <待拣出.xlsx> --all <整批发货表.xlsx> --label <客户>`；有 skill | [扫码/README.md](扫码/README.md) 九 | 在用（2026-12-28 起） |
| `vo_orders/export_kits.py` | **套件对照表导出**（Odoo 只读 BoM → `套件对照表.csv`，同事不连 Odoo 也能让面单按货聚合把套件归到基础品，ISSUES [拣货面单] S） | `python3 vo_orders/export_kits.py [-o 路径]`（开发机跑，文件发给同事放程序旁） | [产出文件](#产出文件) 段的「套件对照表（离线）」 + 脚本 docstring | 在用 |
| `return_intake/` | **天猫退货入库**（ECMS 异常拦截订单导出 → 汇总表 + 退款 Credit 导入表；仓库拆包时**扫码点货**（扫面单 LP → 扫产品 PZN / 二维码 → 批次 / MHD / 数量，另记不可售、多出产品）→ 窗口里直接出差异清单 + 按实收建退货 PO 的导入表 → PO 确认后入库单导出 → 窗口里出 Lot_Import；Excel 点货表手填留作后备；**全程不连 Odoo**（套件靠 `套件对照表.csv`），**数据对不上整表不出**） | VOTool「退货入库」标签页：① 汇总表 + Credit → ② 扫码点货；`python -m return_intake.return_intake sheet <导出…> --start N` + `python -m return_intake.return_scan <汇总N.xlsx>`；后备 `sheet --with-sheet` → `po <点货表…>` → `lot <入库单导出> <点货表…>`；有 skill | [下方章节](#天猫退货入库ecms-退货包裹--一次点货) + 脚本 docstring | 建设中（2026-11-27 起，点货 / lot 待仓库实测） |
| **二、B2B 销售与出口** | | | | |
| `so_import/` | **SO 导入表**（客户 Bestellung PDF → 填进 Odoo 导出的空 sale.order 模板 → 可直接导入的 SO 表；PZN 经 Odoo API 精确匹配，**匹配异常整表不出**） | `python3 -m so_import.so_from_pdf <PDF> <sale.order.xlsx>`（无 GUI，需 Odoo 凭据 + `requirements-pdf.txt`）；有 skill。一次性：`python3 -m so_import.backfill_ref <PDF 文件夹>` 给旧 SO 回填 Bestellung 号 | [下方章节](#so-导入表客户-bestellung-pdf--odoo-销售单) + 脚本 docstring | 在用（2026-10-13 起） |
| `packing_list/` | **出口箱单**（B2B，SO 或出库单导出 → Packing List 半成品；出库单带批次/效期；`--so` 直连 Odoo 并按箱规主数据预估箱号/托盘/毛重/体积） | VO 拉单 GUI 的「箱单」标签页；或 `python3 packing_list/packing_list.py <sale.order.xlsx 或 stock.picking.xlsx>`；或 `python3 packing_list/packing_list.py --so S04162 [S…]`（只 CLI） | [下方章节](#出口箱单b2b) | 在用 |
| `direct_ship/` | **直邮代发**（**订单池** `order_pool.py`：客户发货表进池 → 实际发货表按订单号核销 → `plan` 分成可直接发 / 待调拨 / 已订等货 / 需补订，出内部的 `直邮分单_<客户>_YYYYMMDD.xlsx`（待发明细 + 需补订）、有问题才出的 `直邮问题清单_…xlsx`；给客户的一件事一份：`直邮未发订单_…xlsx`、`直邮补订确认_…xlsx`（要补订才出）、`直邮重复订单确认_…xlsx`（有重复才出，erp-private#11）；`ship` 核销时出 `直邮寄出反馈_<客户>_<发货日>.xlsx`；以及扫码页用的 `直邮扫码清单_<客户>_YYYYMMDD.csv` + 打印给仓库的 `YYYY年MM月DD日{客户}{n}单 拣货表+面单.xlsx`（两份都含全部待发订单，erp-private#9），没发的自动留到下次；没有主单的客户用 `scanlist` 直接把发货表转成扫码清单 + 拣货表+面单（只查 Odoo 产品名）；**入库表分货** `receipt_split.py`：Odoo 入库单导出 → `Lot_Entry_<时间>.xlsx`，多一列「分货」+ 一页「客户到货」（客户要的先用主仓现货，再分这批到货；分法按入库单记住，erp-private#10）；**标签重排** `label_sort.py`：客户发来的运单标签 PDF（文字或整页图片都行）按面单顺序合并成 `…面单（按拣货表排序）.pdf`；`ship` / `so` 也吃扫码页导出的 `直邮实际发货_….csv`。**每日 SO** `direct_ship.py`：To B 客户直邮小包：主单 = 永不确认的报价单（客户订货 + 单价，仓库 = 客户专属仓库）；每日发货表 → 当日发货 SO 导入表（单号 `<前缀>YYYYMMDD-N`，前缀按客户，如 `LX`），**单价按主单产品行先进先出**、跨批拆行写死单价；发货表的 PZN 在 config.py `DIRECT_SHIP_PZN_SUBST` 里有替代品的一律换成替代品记账，并另存 `<发货表名>_替换后.xlsx` 供核对；包裹费每日收：每日 SO 末尾一行 Packing Fee × 当天包裹数（基础价），月初上月超过阈值 → 负数的包裹费差额 SO `<前缀>YYYYMM-PACK`（无阶梯价的客户不出；前缀与阶梯价按主单写在 config.py 的 `DIRECT_SHIP_CUSTOMERS`，[直邮代发] AA 起支持多个客户）；同时按「所有未出库每日 SO − 客户仓库在手 − 在途」出 WH → 客户仓库的调拨导入表，WH 也不够的列「先补收货」+ 未完成收货单；主单只追加不改：下单 = 「N月N日下单」注释 + 正数行，确定不供 = 「N月N日 取消」注释 + 负数行（同产品同单价冲最近一批）；`stock` 按产品看全部待补（主单未发 + 未出库每日 SO − 客户仓库在手 − 在途），出备货调拨表（WH 够的部分）+ 固定一张补货清单（近一月最低净价供应商；用户在上面填 ERP 外已订，重跑保留，还须下单 = 缺口 − 已订）；`presort` 收到客户当日发货表就先开调拨（货要清点完才能入库，入库晚于打包发货）：现货 / 等到货（近 7 天未完成收货单）各一张调拨导入表 + 给仓库的移货清单，没有货源的只列不调；`ready` 确认前查够不够；只读核对单张 SO 的确认 / 出库 / 开票 / Packing 行；结余台账：主单 − 每日 SO = 应剩，对仓库在手、对单价；`count` 随时出客户仓库的库存快盘：`<仓库>盘点表_YYYYMMDD.xlsx`（一个产品一行，仓库填实数）+ `<仓库>账面快照_YYYYMMDD.xlsx`（按批次，内部对差异）。**只读 Odoo**，公开库不写客户名，主单号由参数给） | `python3 -m direct_ship.direct_ship presort <客户当日发货表> --master <主单> [--shipped <实际发货表> …]` / `so <发货表.xlsx> --master <主单> [--date YYYY-MM-DD]` / `month YYYY-MM --master <主单>` / `report --master <主单> [--arrived]`（给客户的库存表：下单 − 寄出，不含内部库存状态，`so` 顺带出；`--arrived` 只算已到货 → `库存表_已到货_YYYYMMDD.xlsx`）/ `stock --master <主单>`（每天 check 后、主单加新单 / 取消后：全部待补的调拨 + 补货清单）/ `ready <SO>` / `check <SO>` / `ledger --master <主单>` / `count --master <主单>`（库存快盘）；有 skill | [启动说明/运行指令.md](启动说明/运行指令.md) 二十四 + 脚本 docstring | 在用（2026-12-12 起） |
| `b2b_stock/b2b_stock.py` | **B2B 可用库存（每天）**（Odoo **只读**：WH/Stock 在手 × 出库预留按 天猫 / 已付款（SO 标签 `可以打包`）/ 未付款 分类 → 两列可用、占用明细带客户别称（SO 标签）；按 SO 一单一筛（整单缺货 + 标签付款 / 发票付款）；仓库待打包清单；已付款单缺货时的冲突提示） | Windows：双击 `B2B-Stock-Windows.bat`（`install` 注册工作日 09:00 定时）；或 `python3 b2b_stock/b2b_stock.py` | [下方章节](#b2b-可用库存每天odoo_apib2b_stockpy) + [odoo_api/README.md](odoo_api/README.md) | 在用（2026-11-15 起，Windows 定时待装） |
| `invoice/price_check.py` | **发票比价核对**（客户发票 / 销售单 → 逐行 SO 净价 × 开票净价 × 发票日前最近一张 PO 价 → 单件毛利与毛利率；**两边一律比去税净价**，首列 PZN；开票价 ≠ SO 价、税码不一致、毛利 ≤ 0 标 ⚠） | `python3 -m invoice.price_check INV/2026/11/0069 S04094 [--since 2026-10-01]`（无 GUI，需 Odoo 凭据）；有 skill | [下方章节](#发票比价核对售价-vs-采购价) + 脚本 docstring | 在用（2026-11-06 起） |
| `invoice/invoice_reprice.py` | **草稿发票批量改价**（Odoo 导出的单张草稿客户发票 + 一张价格表 → 可直接导入的改价表（3 列）+ 核对表 + 改前快照；按完整产品编码匹配、取发票日有效价；导入后 `verify` 比对改前 / 改后导出，只允许单价与由它重算的金额变化；**纯文件进出，不连 Odoo**） | `python3 -m invoice.invoice_reprice build <发票导出> <价格表导出>` → Odoo 导入 → `verify <改前> <改后> --expect <导入表>`；有 skill | [下方章节](#草稿发票批量改价按价格表) + 脚本 docstring | 在用（2026-11-17 起） |
| `sad_export/` | **JD 问题包裹 SAD 归类**（荷兰出口申报单批次 → 挑出没有出境确认的问题包裹 + 每单一份 Exit Confirmed 正常件 + 填好的 POE 用 Export statement；源文件夹只读，**任一异常整批不出**） | `python3 -m sad_export.sad_batch verify …` → `run <源文件夹> <输出目录>`（无 GUI，需系统 `pdftotext`）；有 skill | [下方章节](#jd-问题包裹-sad-归类荷兰出口申报单--poe-声明) + 脚本 docstring | 在用（2026-10-16 起） |
| **三、采购与入库** | | | | |
| `po_import/` | **PO 导入表**（批发商 Rechnung/Lieferschein PDF → 填进 Odoo 导出的空 purchase.order 模板 → 可直接导入的 PO 表；认三家批发商版式 + dm 小票扫描件（OCR + 品名对照表）；单价 AEP 净价、税按税码分 7%/19%，PZN 经 Odoo API 精确匹配，**匹配异常 / 合计对不上 / 单号已录过 整表不出**；出表后顺带出**采购价更新表**（发票价 vs 产品 Purchase 页供应商价，product.supplierinfo 导入表）；`supplierinfo_cleanup` 一次性清理多条生效价） | `python3 -m po_import.po_from_pdf <PDF> <purchase.order.xlsx>`（无 GUI，需 Odoo 凭据 + `requirements-pdf.txt`）；有 skill | [下方章节](#po-导入表批发商-rechnunglieferschein-pdf--odoo-采购单) + 脚本 docstring | 建设中（2026-10-20 起，待首张真模板导入验证） |
| `restock/restock.py` | **备货汇总（每周三）**（Odoo **只读**：VO/GW 零售销量按 BoM 折回基础品 → 常销品的建议数量 / 最近一次与最低价供应商 / 询价单供应商，launchd 周三自动跑） | `python3 restock/restock.py` | [下方章节](#备货汇总每周三odoo_apirestockpy--quote_fillpy) + [odoo_api/README.md](odoo_api/README.md) | 在用（2026-11-08 起） |
| `restock/quote_fill.py` | **询价单回填**（Anna 导出的空询价单 + 本周备货汇总 → 可导入的询价单表：该家的独家需补品 + 近 3 个月最低价是该家的需补品） | `python3 restock/quote_fill.py <空询价单.xlsx>` | 同上 | 在用（2026-11-08 起，待首张真实询价单） |
| `reorder/` | **订货辅助**（需求清单 × purchase order → 订货决策表） | `Reorder-Mac.command` / `Reorder-Windows.bat` → `reorder/reorder_gui.py` | [订货辅助输入说明](启动说明/订货辅助输入说明.md) | 在用 |
| `procure/` | **采购缺口 + 报价比较**（销售单 → 每产品缺多少 × 曾在哪几家买过 → 产品 × 供应商的报价比较；询价/分配/已下单量手填，重跑不冲掉） | `python3 -m procure.gap_report S04018 S04029`（无 GUI，需 Odoo 凭据） | [下方章节](#采购缺口--报价比较销售单驱动) + 脚本 docstring | 建设中 |
| `procure/direct_health.py` | **直营+健康 期望价决策表**（客户待发货明细表 → 每单行期望价 / 利润率重算 + 在手 / 在途 / 缺口 + 各供应商去税净价是否 ≤ 期望价 + 待寻源；不改客户原表） | `python3 -m procure.direct_health <待发货明细.xlsx>`（无 GUI，需 Odoo 凭据；`--no-odoo` 离线） | [下方章节](#直营健康-期望价决策表) + 脚本 docstring | 建设中 |
| `procure/po_price.py` | **采购价格收集表**（销售单 → 一品一行摊开它 SO 创建日前 N 个月的每一笔采购；**纯收集，成本列留空由人填**） | `python3 -m procure.po_price S04041 S04042`（无 GUI，需 Odoo 凭据） | [下方章节](#采购价格收集表成本核算用) + 脚本 docstring | 在用 |
| `phoenix_lookup/` | **Phoenix / GEHE 查价 + 比价**（GEHE POINT 用 `gehe_runner.js`：每个 PZN 一个只读详情页，取 AEP / Sonderpreis / 可订数量 / 效期 / 送达日 / 替代 PZN；两家结果一起给就出比价表。Phoenix：一组 PZN / 带 PZN 的表 → 在已登录的 Phoenix Apothekenportal 页面里后台查：商品搜索 + 详情页取 AEP / 阶梯价 / 库存状态 / 销售状态，数字助手取效期 / 1 件净进价 / 缺货原因 / 入库日期 → 结果 JSON 下载 → 与原表合成一张表；**只读，脚本拦截一切下单指令**，用户本人登录。**dm / Rossmann 复查**（`retail_runner.js`）：Phoenix 查不到的 + 原表没有 PZN 的行，按 Odoo（只读）的 EAN、EAN 过时再按德语品名，到 dm.de / rossmann.de 搜索页取零售价（按 Odoo 销项税率换算税前价）和有没有货，结果加进同一张表） | `python -m phoenix_lookup.phoenix_lookup pzns <xlsx 或 PZN…>` → 浏览器里跑 `phoenix_lookup/runner.js` / `gehe_runner.js` → `xlsx <phoenix_src_….json> <结果.json…>`；复查：`retail <src> <Phoenix 结果…>` → `retail_runner.js` → `xlsx` 时把 dm / Rossmann 结果一起给；交同事的简版表用 `brief`；有 skill | [启动说明/运行指令.md](启动说明/运行指令.md) 二十三 + 脚本 docstring | 在用（2026-12-11 起） |
| `lot_entry/` | **入库批次录入**（录入表带「分货」的——由 `direct_ship/receipt_split.py` 出——填好后另出一份 `客户到货_<时间>.xlsx`，erp-private#10；Odoo 入库单导出 → 操作员录入表 → 批次/效期/数量导回 Odoo 的导入表 + 核对清单；一个入口按文件内容自动分流。**或扫码录入**：同一份导出 → 选供应商、扫 PZN 条码、在电脑上录 → 直接出导入表 + 核对清单，每步自动存盘可续录；另有「扫码测试」检验扫码枪） | VO 拉单 GUI 的「入库批次」标签页（「开始生成」/「扫码录入」/「扫码测试」）；`python3 lot_entry/lot_scan.py <导出>`；拖 xlsx 到 `Lot-Entry-Windows.bat` / 双击 `Lot-Entry-Mac.command`；或 `python3 lot_entry/lot_entry.py <xlsx>` | [lot_entry/README.md](lot_entry/README.md) | 建设中（2026-10-11 起；扫码录入 2026-12-18 起，待 Windows 实测） |
| `dashboard/` | **采购订单跟踪表**（销售 ↔ 采购，询价与在途阶段不进 ERP）：一个工作簿两张脸——`录入` 照搬 Jürgen 的转置模板、`总览` 行式只读且公式实时联动；另有从 Odoo **只读**离线导出的产品查找表。看板版 `make_board_xlsx.py` 与 artifact 版 `board.html` **均已挂起，代码保留** | `python3 dashboard/make_order_sheet.py`；字典 `python3 dashboard/export_product_dict.py` | [下方章节](#采购订单跟踪表销售--采购) + 脚本 docstring | 建设中 |
| `po_reconcile/` | **采购对账**（采购 PO ↔ 财务 PO，算未到货量） | `python3 po_reconcile/po_reconcile.py <purchase.order.xlsx> --buyer P… --finance P…` | [po_reconcile/README.md](po_reconcile/README.md) | 算法就绪，待真实干净数据验证 |
| `po_frequency/` | **采购数量与频次**（指定供应商采购导出 → 每产品次数/数量 + 逐笔明细，纯整理不下结论） | `python3 po_frequency/po_frequency.py <purchase.order.xlsx> [--vendor …]` | [po_frequency/README.md](po_frequency/README.md) | 在用 |
| **四、主数据回写与标签** | | | | |
| `sales_insight/` | **销售分析 + 安全库存提醒 + Safety Stock 回写 ERP** | `ERP回写-Mac.command` → `sales_insight/erp_writeback_gui.py`「销售分析」页；或 `python3 sales_insight/sales_insight.py <销售数据.xlsx> --products <product.product.xlsx>` | [sales_insight/README.md](sales_insight/README.md) | 在用 |
| `sales_insight/safety_writeback.py` | **安全库存直写**（运营的表 + 产品主数据 → `Safety Stock` 回写表，**不要销售数据**） | `ERP回写-Mac.command` →「安全库存直写」页；或 `python3 sales_insight/safety_writeback.py <安全库存表.xlsx> --products <product.product.xlsx>` | [sales_insight/README.md](sales_insight/README.md) | 在用 |
| `vo_orders/fs_writeback.py` | **FS 回写**（采购单 → 供应商代号写回产品主数据 `FS`） | `ERP回写-Mac.command` →「FS 回写」页；或 `python3 vo_orders/fs_writeback.py <purchase.order.xlsx> <product.product.xlsx>` | [下方章节](#erp-回写三条销售分析--安全库存直写--fs-回写) + 脚本 docstring | 在用 |
| `labels/make_labels.py` | **储位标签生成**（储位编码 → 每码一页 QR + 人眼可读文字标签 PDF；尺寸驱动、热敏点阵对齐）；`--code128` 出 **Code128 条码贴纸**（条码在上、数字在下） | `python3 labels/make_labels.py <储位.xlsx / codes.txt>`；`python3 labels/make_labels.py --code128 <号码…>` | 脚本 docstring | 在用 |
| **五、分析** | | | | |
| `tmall_margin/tmall_margin.py` | **天猫真实业绩 vs 采购成本**（天猫后台履约单导出 → 按天猫结算供货价算销售额，扣退货 credit，按窗口内采购加权均价算成本 → 毛利；另比 Odoo VO_/GW_ 销售单净价偏差；另出 Odoo 待调价清单） | `python3 -m tmall_margin.tmall_margin <导出…> --start 2026-01-01 --end 2026-12-10`（无 GUI，需 Odoo 凭据） | [下方章节](#天猫真实业绩-vs-采购成本) + 脚本 docstring | 在用（2026-12-12 起） |
| `odoo_api/stock_report.py` | **库存周报**（销量 × 在手 × 安全库存 三合一）——**已搁置**，2026-11-08 起周频定时改跑 `restock.py`；拉数函数仍被它复用 | `python3 odoo_api/discover.py`（环境探针）→ `python3 odoo_api/stock_report.py` | [odoo_api/README.md](odoo_api/README.md) | 搁置 |
| **六、底座（不单独运行）** | | | | |
| `common/` | 跨流水线共享层（Excel 排版 / 供应商简称 / 采购画像 / Supply Remark 分段 / 本地 config；2026-12-13 起另有 Odoo 只读查询原语 `odoo_query`、套件折算与对照表 `kits`、PZN 归一 `pzn`、去税净价 `tax`、PDF 读取 `pdfdoc`、`StopError`、进度输出 `log`、Odoo UTC 日期换算 `odoo_dates`；2026-12-19 起扫码录入共用层：条码 / 二维码解析 `scancode`、录入会话骨架 `scan_session`、Tk 扫码窗口骨架 `scan_tk`，入库批次与退货扫码点货共用）。**流水线之间不互相 import，被第二条流水线用到的函数搬进这里** | 不单独运行 | — | — |
| `odoo_api/` | **Odoo 只读客户端**（`odoo_client.py`：XML-RPC、只读白名单在客户端挡写；`discover.py` 字段探查）。2026-12-13 起只放客户端，业务流水线已迁出 | 不单独运行 | [odoo_api/README.md](odoo_api/README.md) | 在用 |
| `shared_skills/` | **共享版 skill 打包**（给同事的英文 skill：仓库源 SKILL.md + 原样复制的脚本 → 仓库外的 skill 文件夹 + zip + 中英使用说明 + 合成样例；校验 frontmatter、拒绝连 Odoo / 绝对路径，冒烟跑通才出 zip）。目前只有 `invoice-reprice` | `python3 shared_skills/build.py [-o <仓库外目录>]` | [启动说明/运行指令.md](启动说明/运行指令.md) 二十一 + 脚本 docstring | 在用（2026-11-18 起） |

双击运行脚本一律留在**仓库根目录**（同事的使用习惯），内部指向各流水线入口。

**依赖按受众分三份**（2026-08-15）：`requirements.txt` = `pandas`+`openpyxl`+`pypdfium2`+`reportlab`，**启动器给同事装的最小集**（上表各条流水线的三方依赖完全相同，即前两项；`pypdfium2` 是 2026-10-26 VOTool「面单排序」页加的，同事要用，惰性 import，装不上只挡这一页；`reportlab` 是 2026-11-24 面单按货聚合转正时加的，面单排序插分隔页要用，ISSUES [拣货面单] R）；`requirements-dev.txt` = 最小集 + `pyinstaller`（打 exe，`build_exe.bat`/`build_reorder_exe.bat` 用）；`requirements-labels.txt` = `segno`/`reportlab`/`Pillow`（储位标签专用，按需单独装；`reportlab` 两边都有）。**别往 `requirements.txt` 加只有开发/个别工具才用的包**——启动器会替同事装，装不上就直接挡住他跑拉单。启动器另有两条兜底：`.venv` 每次**探活**（目录在但已坏则自动重建）、装依赖失败**只警告不阻断**（真缺包时 Python 报清楚的 ImportError，好过打不开）。
`odoo_api/` **渠道口径必须显式给，这是最容易错且错了不报错的地方**。销量默认是全渠道；2026-08-23 实测
B 端（`S0` 开头的订单）只占 378 行订单却占 **90% 的件数**（整箱走货），而安全库存是给天猫
C 端维护的。同一窗口下「销量前 50 名里配了安全库存的」，全渠道口径算出来 3 个、
C 端口径（`--ref-contains VO,GW`）算出来 **45 个**——口径混用会把人引向完全相反的结论。
筛选时并列多出 `销量_其它渠道` / `销量_全渠道` 两列；`可撑周数` 一律按全渠道算
（库存被所有渠道一起消耗）。launchd plist 默认带 `--ref-contains VO,GW`。

**与手工导出对拍已通过**（2026-08-23，同窗口同渠道 vs `sales_insight` 2026-08-01 产出）：
安全库存 62 个运营人工值 **59 个与 ERP 现值完全相等**（另 3 个手工为 0、ERP 为空，等价）；
销量 567 个共有 SKU 中 324 个完全一致、差异中位数 0；排名 Spearman **0.913**，
前 20 名重叠 19/20。**注意 `sale.report` 是实时视图不是快照**——同一历史窗口过些天再拉数字会变
（窗口内 4.9% 的已确认单在导出后被改动过），**周报不可事后复现，要留证据就留产出文件**。

**在手库存用 `qty_available` 不用 `stock.quant`**：组合装（`x2`/`_GW`）是 phantom BoM 套件，
没有自己的实物库存、quant 上恒为 0，只有 `qty_available` 会从组件推算。实测 560 个套件里
557 个 quant 为 0，改口径后「低于安全库存」从 97 个降到 **59 个——38 个是套件造成的假警报**，
且假警报恰好落在运营配了安全库存的重点 SKU 上。非套件两种口径完全等价。
报表另出 `实物库存`（quant 原值）与 `套件` 两列；**在手列不可跨行求和**，
套件与其基础款是同一批实物。

**在途/预测必须先剔掉不会真收货的技术性采购单**：并非所有确认状态的采购单都会真的收货——某些系统集成会用 PO 建技术性映射，这类单永远不到货，却在 Odoo 里是确认状态、会生成未完成入库 move。2026-08-23 实测
**全局 7460 条未完成入库里 7350 条（98.5%）来自单一供应商的这类单**，真实在途只有 105 条 / 88 个产品。
哪些供应商属于此类是**业务知识**，配在 `config.py` 的 `ODOO_EXCLUDE_VENDORS`（不进公开库），
也可 `--exclude-vendor` 覆盖。识别要两条路都堵——链得到 PO 行的看
`purchase_line_id.order_id.partner_id`，链不到的拿 `origin` 对测试 PO 单号表（实测有 5 条只剩 origin）。
排除后 `在途入库` / `待出库` / `预测库存` / `预测缺口` 四列才有意义：
**按在手算 59 个 SKU 低于安全库存，按预测算是 75 个**——两个口径都保留，
「现在缺不缺」和「按当前进出算下来会不会缺」是两个问题。

多产一张 `安全库存待配清单.csv`（有销量但两路都没配安全库存，按销量降序）：
单看销量排名不知道哪些没设防线，单看安全库存清单不知道漏掉的是不是要紧货，
这是三路数据合并后才看得见的东西。

**不引入新依赖**：`xmlrpc.client` 是标准库，pandas/openpyxl 已在最小集里。

**非日常脚本速查**（什么时候用 / 干什么 / 产出什么 / 怎么启动，一屏一条）：
[启动说明/速查.md](启动说明/速查.md)。不含 VO 拉单日常流水线——那条每天在跑。

**所有入口与 CLI 参数的一站式清单**（详版，51 KB）：[启动说明/运行指令.md](启动说明/运行指令.md)。

**入库批次录入是「同事不碰 ERP 回写」的有意例外**（2026-10-11 用户定）：它产 Odoo 导入表，但导入仍由人在 Odoo 里手工点——脚本不直写 ERP。原定独立启动器、不进 VOTool；2026-10-19 用户改为**也进 VOTool**（「入库批次」标签页，ISSUES R8），独立启动器保留给仓库操作员拖拽用。

**两个 GUI 是刻意分开的，不是忘了合并**：`vo_orders/gui.py`（VOTool）给办公室同事用，
里面**没有任何 ERP 回写入口**；`sales_insight/erp_writeback_gui.py` 是个人月频维护工具，产 ERP 导入文件。
同事没有入口就不会误触回写（2026-07-08 决定，2026-08-01 加 GUI 时复核维持）。
后者只在 Mac 上跑源码，不打包 exe。

## 目标（VO 拉单）

把 [[VO拉单流程逻辑梳理]] 里**第一档**（本地确定性数据处理）的人工 Excel 操作替换为脚本：

- 步骤4：提取15位履约单号、VLOOKUP 合并 ERP 导出 + 天猫导出、筛选「履约取消/平台申请取消」、状态字段改写、无运单处理、已补运单回填
- ~~步骤6：与昨天发货表 VO Tracking No 去重比对~~ → **方案已否决**，改用「发货集合反查完整天猫真实状态」的护栏（覆盖面更大，见进度节）
- 步骤7：捡货单数据透视 + 格式美化
- 步骤8：面单筛选高亮（x2 两件装 / 剔除单件 / VO Delivery=CC）
- 步骤9：命名 + 打印格式

第二档（VO API / Odoo / 回传ERP取消）、第三档（天猫后台、运单下载）暂不自动化。

## 数据与合规

- `raw_data/` 存真实订单数据，**含个人信息（收件人姓名/电话/地址），已在 .gitignore 中排除，绝不提交、绝不放进 Obsidian vault（iCloud 同步）**。
- 测试/参考数据放 `test-data/`、产出放 `output/`，均已 gitignore，不走 git；机器之间没有自动同步，要用时手工搬。
- **任何位置的表格文件（`*.xlsx` / `*.ods` / `*.csv`）一律不提交**，这是 .gitignore 里的 PII 兜底规则，没有例外目录。

## 输入文件类型（来自 raw_data）

| 来源 | 文件举例 | 对应流程 |
|---|---|---|
| ERP 导出 | `测试0611erp导出.xlsx` / `sale.order.csv` | 步骤2/4 主输入 |
| 天猫后台导出 | `0609天猫履约单48单.xlsx` / `06102026天猫系统履约单号.xlsx` | 步骤3，做 VLOOKUP 比对 |
| VO 账单/出库 | `0610VO开发票.xlsx` / `VO出库198单.xlsx` | 步骤2 导出 |
| 昨日发货表 | `1006发货表.xlsx` | 步骤6 去重 |
| 成品参考 | `…面单+拣货单.xlsx` | 步骤7/8 目标格式 |

## 采购订单跟踪表（销售 ↔ 采购）

询价与在途阶段的东西不构成真实订单、不进 ERP，单独用这张表承载。
**载体是 Excel Online 共享表**——零开发、零部署、零运维，国内同事可访问。
（为什么不是自建服务、不是飞书、不是 Google Sheets，见 `ISSUES.md` 的 J 条。）

### 当前主线：转置录入 + 行式总览（2026-09-22 起）

```bash
python3 dashboard/make_order_sheet.py                       # → results/采购订单跟踪表.xlsx
python3 dashboard/make_order_sheet.py --no-sample           # 不带样例数据，出一张空表
python3 dashboard/make_order_sheet.py --products 80 --suppliers 5
python3 dashboard/make_order_sheet.py --out /path/to/x.xlsx --dict …/product_dict.json
```

四个 sheet：**录入**（转置，人只填这里）/ **总览**（行式，只读，全公式）/
**产品字典**（5681 条，供 VLOOKUP）/ **供应商**（下拉名单，可自行增删）。

- **为什么放弃「转 90 度」**：J 条那版要求 Jürgen 改用行式布局录入，**这一步没谈成，
  于是整件东西没落地**。转 90 度是为了换 Excel 的筛选/排序/透视——那是**看**的需求，
  代价却压在**写**的人身上。本版把代价挪回看的一侧：录入布局一格不动，
  另生成一张只读的行式视图给销售，两张表靠公式实时联动。
- **录入 = Jürgen 的 `260825 Order template.xlsx`**，字段名与顺序原样（`Product` / `PZN` /
  `AEP / HAP` / `Order date` / `order quantity` + `Supplier N` / `Quantity` / `price` /
  `ETA` / `received quant.`），每个产品一整列，供应商纵向堆三块。在此之上补两组行：
  **手填的**要货日 / 提出人 / 备注（他原表没有，但销售要知道「谁提的、什么时候要」），
  **自动的**品名（中）/ 已配 / 缺口 / 已到（灰底标明「别手填」）。
  `Product`（德语名）也由 PZN 自动查出，但**这格可以手打覆盖**——非药房品没有 PZN，
  覆盖掉公式正是预期用法，只影响那一列。
- **⚠ 判「这一列在不在用」必须比值，不能用 `COUNTA`**：`COUNTA` 把「有公式但结果是空
  字符串」的格子也算作非空，而 Product / 品名（中）行本身就是公式 —— 守卫会因此恒为真，
  空列的已配与已到一律显示成 `SUM(空格子)=0`。用 `AND(B2="",B3="")`。
  （2026-09-23 用户实测报出：他给 Product 行补了德语名公式，11、13 两行立刻冒 0，
  而 12 行不冒——因为缺口那道守卫多一层 `B7=""`。见 `ISSUES.md` 的 L 条。）
- **⚠ 想自己在表里加字段，不用改脚本也不用重新生成**：在 Excel 里插入行/列时，
  它会**自动重写所有引用，跨表的也一样**（2026-09-22 在真 Excel 里验过：录入插 3 行后，
  已配的 `SUM(B12,B17,B22)` 自己变成 `SUM(B15,B20,B25)`，总览拉供应商的 `B$11` 自己变成
  `B$14`，筛选范围自己从 `A2:X42` 扩到 `A2:AA42`）。唯一要手写的是总览那几列的公式，
  而且**不能照抄直引**——总览每行对应录入的**不同列**，直引下拉只会增行号、不会移列。
  要用可下拉的形式：`=IF(INDEX(录入!$B$8:$AO$8,ROW()-2)="","",INDEX(录入!$B$8:$AO$8,ROW()-2))`。
- **自动算的只有三样**（2026-09-22 用户圈定）：已配 = 各家 `Quantity` 之和；
  缺口 = `order quantity` − 已配（>0 标红）；已到 = 各家 `received quant.` 之和；
  外加 PZN → 中文品名。**不做**阶段推导、泳道看板、超时报警——那是看板形态自带的包袱。
- **总览是只读的**：每行自动取自录入的一列。空行是预留产品位，用筛选去掉。
  **排序已被工作表保护挡住**——直接排会把公式排乱，要排序先复制 → 选择性粘贴为「值」。
- **锁与输入约束**（2026-09-23 加）：
  · 锁死的只有四行——品名（中）/ 已配 / 缺口 / 已到，外加整张 `总览` 与 `产品字典`。
    `Product` 行**故意不锁**：它虽是公式，但设计上允许手打覆盖。`供应商` 表不锁（要加名单）。
  · **保护无密码**，目的是防手滑不是防人。要插行插列加字段，「撤消工作表保护」点一下，
    改完再保护（`审阅` → `保护工作表`，同样不设密码）。
  · PZN 只能填 1~99999999 的整数；需求量 / 各家 `Quantity` / `received quant.` 只能填非负整数；
    `AEP / HAP` 与各家 `price` 只能填非负数字。**`ETA` 与两个日期行不设验证**——
    真实数据里 `requested` / `??` 比日期还多，卡死只会逼人去关验证。
  · **一个格子只能挂一条数据验证**，所以「PZN 不在字典里」从验证改成了**条件格式变橙**：
    垃圾输入直接挡，陌生新品只提示不拦（字典是药房产品快照，新品不该被挡住）。
  · ⚠ 以上只在**桌面版 Excel** 实测过；Excel Online 是否同样拦得住**未验证**。
- **⚠ openpyxl 写条件格式的填充要用 `PatternFill(bgColor=…)`**：条件格式走差异格式（dxf），
  写成平时的 `PatternFill("solid", fgColor=…)` 规则会照样命中、但画出来是「无填充」，
  看上去就是规则没生效。因此验证脚本查的是 `DisplayFormat.Interior.Color`（真实显示色），
  **不是**「规则在不在」——后者查不出这个 bug。
- **`ETA` 列不设日期格式**：真实数据里 `requested` / `??` 这类非日期值比日期还多。
- **品名 VLOOKUP 尾部必须接 `&""`**：字典里 `nameZh` 为空时 VLOOKUP 返回空单元格，
  Excel 会显示成 `0`（2026-08-26 实跑发现，本版同构继承；`16233255` 就是这样一条，
  已作为固定用例验过）。
- **PZN 按 `00000000` 补零显示**：字典里是 8 位，手打常是 7 位，不补零两边看着对不上。
  查找本身走 `TEXT(…,"00000000")`，不受影响。**PZN 校验只警告不阻断**——新品不该被挡住。
- **字典默认读 `product_dict.min.json`**（457KB，5681 条）；全量版 `product_dict.json` 也认，
  自动辨认格式。两份都是 gitignore 的产出。
- **⚠ 真实供应商名与进货价不进公开库**：脚本内只有占位符（`供应商 A~E` + 取整假价）。
  要出一张能直接给采购看的表，放一份 `dashboard/data/board_seed.json`（该目录已 gitignore）：
  `{"suppliers": [...], "sample": [[pzn, 需求量, 参考价, 下单日, 要货日, 提出人, 备注, [[供应商, 数量, 单价, ETA, 实收], ...]], ...]}`。
  种子沿用 J 条的形态，本表没有「要货日 / 提出人 / 备注」三列，读进来直接忽略。
  没有它照样能生成，只是名单和样例是假的。
- 产出落 `results/`（已 gitignore）。**重跑不会覆盖线上那份共享表**——
  线上表里的业务数据是另一份记录，重新生成前想清楚。

### 已挂起：看板版（`dashboard/make_board_xlsx.py`）

代码保留，不再是主线。行式录入 + 五档阶段公式推导 + 五列泳道 + 产品字典，
2026-08-26 在 Excel 里逐档验过、能跑；挂起的原因不是它不工作，而是**它要求 Jürgen
换一套录入布局，而这一步没谈成**（复盘见 `ISSUES.md` 的 K 条）。
什么时候回头用它：等「一行一条记录」的录入方式本身被接受，或者需要泳道/阶段视图时。

```bash
python3 dashboard/make_board_xlsx.py                        # → results/询价看板.xlsx
python3 dashboard/make_board_xlsx.py --no-sample --out /path/to/x.xlsx
```

- **⚠ 它默认读全量字典 `dashboard/data/product_dict.json`**，那份没生成过就直接报错退出；
  要么先跑 `export_product_dict.py`，要么 `--dict dashboard/data/product_dict.min.json`。
- 泳道用经典 `INDEX`+`MATCH`+`COUNTIF` 辅助键，**不用 `FILTER`**：`FILTER` 经 openpyxl
  写出要带 `_xlfn._xlws.` 前缀，且桌面版 Excel 2019 及更早不支持。兼容性优先于写法优雅。

### 已挂起：artifact 版（`dashboard/board.html`）

代码保留，不再是主线。下述「两个记录分开」的注意事项**只在回头动 artifact 时才适用**。

#### ⚠ 两个「记录」分开，改动前必读

- `dashboard/board.html` 是**代码之记录**。
- 线上 artifact 是**数据之记录**。

看板会**自我发布**——有人在页面里改一条分配，它就把自己整份重新发布一遍，state 内嵌在
发布出去的 HTML 里。所以两者必然会漂。**改代码前必须先把线上版本拉下来、把 state 抠出来、
注入新代码再发布**，不能拿本地文件直接覆盖，否则抹掉的是真实业务数据。

### 数据模型（schema 2，两层）

> 两层模型本身不随载体变化，三版 Excel 都沿用同一套，只是摊法不同：
> 看板版把分配条目**横向**摊成 5 组供应商列；跟踪表的 `录入` 把它**纵向**堆成 3 块
> （Jürgen 的原布局），`总览` 再横过来摊成 3 组。

```
采购任务 task   一个产品一轮采购（主键 = PZN + 这一轮）
  └ 分配条目 allocation   同一产品可拆给多家，同一家也可以给多批
产品字典 products         旁挂引用：pzn / nameDe / nameZh / aliases[]
```

**只做药房产品，且只做单件**——多品装与带店铺后缀的产品只存在于天猫 C 端。

### 产品字典导出

**与「页面接入 ERP API」无关**：artifact 的 CSP 封死一切外部主机，`network` 能力也不可用，
页面永远不能自己调 ERP。本脚本跑在本机、产出一个 JSON，供粘贴导入时在本地查名。
（因此查找表**不塞进看板**——1.5MB，而看板每次保存都要把自己整份重发一遍。）

```bash
python3 dashboard/export_product_dict.py                    # → dashboard/data/product_dict.json
python3 dashboard/export_product_dict.py --include-unsellable
```

- **范围只做药房产品**（`pzn` 非空）**且只做单件**。日化品没有 PZN，看板不覆盖；
  多品装与带店铺后缀的产品（`_VO`=VoyageOne 天猫 / `_GW` / `x2` / `[N Packs]`）
  **只存在于天猫 C 端，绝不进询价看板**，故默认排除（`--keep-variants` 可保留）。
  实测可售药房品 6163 → 排除变体后 **5692** 个。
- **中文名不在 `product.product` 上**——实测 10298 个可售产品里 `zh_CN` 的 name 只有 6 条真含中文。
  真正来源是 voyageone 模块的 **`product.voyageone`**（7484 条，`product_id → product.product`
  关联率 100%）。导出后**有中文名 2915 个（51%）**。
- **中文名要剥状态前缀**：`不可售` / `不采货` / `(Delisted)` / `(Außer Handel)`。
  不剥的话 4799 条「含中文」里有 **535 条其实只是被前缀污染的德语名**。
- **别名来自 `sale.order.line.vo.title`**（销售写在订单上的实际叫法，91% 含中文，
  如 `双心儿童鱼油60粒` / `Remifemin 莉芙敏片 经典版 60粒`），按 `sku ↔ vo.code` 关联，
  命中药房产品 59 个。**`sku` 里实测有零宽空格**，必须先归一再匹配。
- **⚠ 排除变体是 PZN 可用的前提**：不排除的话实测 **352 个 PZN 撞号**——
  `[2 Packs]ANTIHYDRAL Salbe 70g` 与 `ANTIHYDRAL Salbe 70g` 同为 PZN `00052729`，
  量价不同，混进来会把采购量算错。**排除后 352 → 11**。
  剩余 11 个是**同一单件产品的重复建档**（一条旧内部码、一条 PZN 码，如
  `Betaisodona_00721478` vs `Betaisodona_01931491`），挑哪条都是同一件实物，
  风险只是挑到已停用的那条 → 写进产出 `pznCollisions`，导入时告警交人选，**不静默取一条**。
  PZN 归一直接复用 `reorder/reorder_helper.norm_pzn`（那边的「ID 优先，PZN 回退」
  是另一场景的结论，本表因已排除变体而可用 PZN），不另写一套。
- **两份产出，都已 gitignore**（可随时重跑）：
  - `dashboard/data/product_dict.json`（1.5 MB）—— 全量，本机查名与核对用。
  - `dashboard/data/product_dict.min.json`（457 KB）—— 瘦身版，形态 `{"v":1,"at":…,"d":{PZN:[德语名,中文名]}}`。
    **粘进看板「字典」设置里的就是这份**：它存进各人浏览器的 `localStorage`，**不进看板的发布文档**
    ——看板每保存一次都要把整份文档重发，把字典塞进去等于每点一下多传 457 KB。
    只有**录入的人**需要导；产品一旦被用过，品名已写进看板自身的字典，销售与仓库无需导入。
  每条：`pzn` / `nameDe` / `nameZh` / `aliases[]` / `odooId` / `defaultCode` / `voCode` /
  `saleOk` / `source`；顶层另有 `stats` 与 `pznCollisions`。


## 产出文件

工具按店各跑一次（ERP 单店输入；天猫两店混合经连接键 ∩ERP 收敛），产出全部带 `VO`/`GW` 后缀。

**阶段一（分流后，给员工分头手工跟进）：**

> **当日处理单数**（ISSUES [拣货面单] N，2026-11-08）：VOTool 阶段一可分别填 VO / GW 当日处理单数（CLI `--limit-vo` / `--limit-gw`），留空 = 全部。
> 填了只把**面单生成时间最早**的 N 单排进 拣货表+面单 / 扫码清单 / LP清单（按订单数算，多品订单整单进出）；
> 新订单获单清单、回传ERP销售上传表、取消订单清单、补货预判清单**仍按全部订单出**。未排入的单次日仍在发货范围里。
> （`--face-order time` 老排列；默认的按货聚合见下一段）拣货表+面单的面单 / 无货勾选 sheet 一律按天猫 `面单生成时间` **从晚到早**排（最新在上、最老在底）——操作员从表底往上打包，即从早到晚；
> 天猫判罚从面单完成起计时。此前是 ERP 导出顺序（Odoo Order Date 降序，而 Order Date 是订单批量同步进 Odoo 的时间，不反映判罚计时）。
>
> **面单按 SKU 聚合**（ISSUES [拣货面单] O，2026-11-21；**2026-11-24 起是默认排列，VOTool 阶段一也用**，ISSUES [拣货面单] R；老的按时间排列只留 CLI 退路 `--face-order time`）：选单不变，排列改成同一个 SKU 的面单连在一起，当天总件数多的货先打包，组内多件单在前、单件单在后、各自按面单生成时间，多品订单最后（仍从表底往上打包）；套件和基础品归同一组、件数按实物算（ISSUES [拣货面单] Q，2026-11-22）；xlsx 多一张隐藏 sheet `分隔页`，面单排序时据此在运单 ≥3 张的 SKU 组下面插一页分隔页（SKU / 拣货名 / 中文标题 / 德文名 / 张数 / 件数；1~2 张的组和多品订单不插，ISSUES [拣货面单] P）。目的是打包时每个 SKU 只回笼架找一次货。
>
> **套件对照表（离线）**（ISSUES [拣货面单] S，2026-11-24）：按货聚合要把套件归到基础品。程序旁有 `套件对照表.csv`（源码版放仓库根，VOTool.exe 放 exe 同目录）就**只读它、不连 Odoo**；没有这个文件才连 Odoo 只读拉；文件读不了退回 Odoo；都不行按原始 SKU 成组并在日志 ⚠。日志写明用的哪个来源和对照表导出日期，超过 90 天 ⚠ 提醒更新；本批里名字像套件（`…x2` / `…_VO` / `…_GW`）但对照表两列都没有的 SKU 也会点名。对照表由开发机导出：`python3 vo_orders/export_kits.py [-o 路径]`（Odoo 只读，默认写 `output/套件对照表.csv`，列 套件SKU / 基础品SKU / 系数 / 导出日期，只收单组件 phantom BoM，多组件套件终端点名），再发给同事。CSV 被 .gitignore 兜底，不进公开仓库。

| 产出 | 内容 | 下一步手工动作 |
|---|---|---|
| `新订单获单清单[店].xlsx` | 系统履约单号（履约单状态=新订单 ∩ ERP）| 复制 → 天猫后台批量获单。**两店同批合并一份**（文件名不带店），单店批次带店名 |
| `YYYY年MM月DD日{店}{n}单 拣货表+面单.xlsx` | 发货+已补运单（含无货勾选页）| 打印交仓库 |
| `YYYY年MM月DD日{店}{n}单 LP清单.txt` | 只有 LP 号（每行一个，顺序同面单 sheet、每单一次），每 100 个一段、段间空一行；UTF-8 无 BOM | 逐段复制去天猫下载面单 PDF |
| `YYYY年MM月DD日{店}{n}单 面单（按拣货表排序）.pdf` | 天猫下载的面单 PDF 按「面单」sheet 顺序重排合并（VOTool「面单排序」页 / `vo_orders/sort_labels.py`；两边对不上整份不出）；拣货表+面单是 `--face-order sku` 出的时候，运单 ≥3 张的 SKU 组下面多一页分隔页 | 打印，与拣货表+面单同序 |
| `YYYY年MM月DD日{店}{n}单 扫码清单.csv` | 订单级白名单（序号 / Order Reference / VO Tracking No / 店），与拣货表+面单同源同批 | 载入扫码 HTML，走[运单扫码回流](#运单扫码回流替代纸质勾选--手工转录)（选用） |
| `回传ERP销售上传表[店].xlsx` | 取消/无运单/已补运单三类 Terms 写回**一张** | 上传 ERP，按关键词分别 Cancel/标记/恢复。**两店同批合并一份**（文件名不带店），单店批次带店名 |
| `取消订单清单.xlsx` | 取消订单的 系统履约单号 + Order Reference（种子表，仅有取消单时产出）| 回传天猫后把后到的取消单手工补录 → 阶段二生成取消出库单 |
| `{店}补货预判清单.xlsx` | PZN（Name 里写的新 PZN，没变更留空）/ 今日需求 / 在手 / 缺口 + 待出库 / 在途 / 预计可用 / 预测缺口（Odoo 只读实时拉，近 7 天，待出库只算 VO/GW 单、不含 B2B；本机没配 Odoo 凭据则这四列不出）+ `周均(12周)` / `安全库存(2周)`（Odoo 只读现拉：12 周 VO/GW 零售周均 × 2，周均 < 10 留空；**不再读 ERP 的静态 `Safety Stock`**）+ `FS` + 采购画像 + `含套件`（组合装并进基础品一行，今日需求按 BoM 折算）（需传采购单导出：GUI 阶段一选填栏或 CLI `--po`；ERP 导出还须勾上 `FS`/`Supply Remark` 两列。**只要这张表**时用 CLI `build_excel.py --reorder-only <完整天猫导出> --po <采购单导出>`：不要 ERP 导出、不跑拣货，需求取天猫活单、产品信息 Odoo 只读现拉，缺省输出到 `vo_orders/output/YYYYMMDD/`，ISSUES 补货预判 E / G）| 补货决策 |

**阶段二（仓库反馈缺货后）：**

| 产出 | 内容 |
|---|---|
| `系统履约单号.xlsx` (B) | 实际发货履约单号 → 上传天猫 |
| `发货表.xlsx` (C) | Order Reference + Tracking（GW/VO 分 sheet）|
| `账单上传.xlsx` (D) | External ID + 账单标签 → ERP 开账单 |
| `出库单.xlsx` (E) | stock picking 过滤+统一发货日期，**合并一张不分店** → ERP 标记出库 |
| `取消出库单.xlsx` | stock picking 过滤取消订单，Tracking Reference 统一写 `订单取消`、不写 Carrier/ID、**合并一张不分店** → ERP 按标记筛出批量取消 |

> ⚠ **`缺货记录.xlsx` 已从阶段二移除**，现在不产出。未来单独成一个阶段（无货清单 × 库存 ERP 筛查），
> `build_shortage()` / `read_marked()` 作休眠代码保留（`stage2.py:356` 起）。

**当天收尾（跨店）：**

| 产出 | 内容 |
|---|---|
| `IHTCTGMBH+IH{YYYYMMDD}+{单数}.xlsx` | N 份发货表合并去重 → 上传货代核对（唯一跨店产出）|
| `YYYY年MM月DD日{n}单 天猫回执.xlsx` | 同一次货代合并的第二份产出：所有发货 Order Reference 后15位、各渠道合并去重 → 上传天猫做回执 |

阶段二无货入口采用**「直接取有货(0)」**：仓库返回表按 0/1 标记，多品订单全 0 才整单发货，任一无货整单不发、任一留空报警——漏返回不会默认全发。

### 取消出库单用法（清理取消订单遗留的 dangling picking）

订单在天猫取消后需人工进 ERP 取消订单，但取消**不连带取消其 picking（出库单）**，ERP 出库端因此堆积大量未处理 picking。此功能产出一张可导入 Odoo 的 picking 回写文件，把取消订单对应 picking 的 `Tracking Reference` 统一写成 `订单取消`，同事导入后在 ERP 按此标记一次性筛出、全选、批量取消。

因取消是**滚动产生**的（打包寄出后、回传天猫前买家仍可取消，回传后还会冒 1~5 单），取消集在阶段一时非最终态，故采用「播种 + 补录 + 生成」两步：

1. **阶段一** 自动产出 `取消订单清单.xlsx` 种子表（当批取消单）。
2. 回传天猫后，把后到的取消单（填**系统履约号 SCP**）手工 append 进该表。
3. **阶段二** 传「取消订单清单」+「出库原始数据」→ 生成 `取消出库单.xlsx`。

CLI：

```
python3 vo_orders/stage2.py --erp <ERP导出> --cancel-list <取消订单清单> --picking <出库原始数据>
```

- 只带 `--cancel-list` + `--picking`（不给有货/无货清单）也能单独跑出取消出库单，便于收尾时补跑；`--erp` 仍需带（作「别漏 ERP」护栏，与其余产出共用入口）。
- GUI：阶段二「取消订单清单」为选填；只填它 + 出库原始数据即进入「仅取消模式」，可不填有货/无货清单。
- 与实际发货/打包/寄出互不影响；未传取消清单则该产出跳过，其余四张不变。

## 运单扫码回流（替代纸质勾选 + 手工转录）

> 📖 **完整文档（含给仓库/新同事的使用说明）**：[扫码/README.md](扫码/README.md)。
> 那里讲清了它的层级位置（**不是独立流水线**，是 VO 拉单阶段一↔阶段二之间的可选替换段）、
> 与其它流水线的关系（无）、四态反馈、导出文件去向、存储降级与恢复三前提。本节是概览。

**选用**功能，替代仓库在打印件上「纸笔勾选完成打包的订单 → 员工手工把勾选结果录进 Excel」这两步。核心心智：**扫到 = 有货，清单内未扫到 = 无货**。扫码集合直接对齐阶段二「有货订单清单」入口，无信息量损失（SKU 级缺货仍由拣货员标在拣货单上，无货勾选本就是逐订单 0/1）。

```
阶段一 vo_orders/build_excel.py  →  …{店}{n}单 扫码清单.csv （与拣货表+面单同源同批）
                            │ 仓库机浏览器载入
扫码端 扫码/扫码回流.html  →  有货清单{店}{n}单.csv   （扫一单记一单；按店各一份）
                            │ 投阶段二「有货订单清单」入口
                            └→  未知来源运单{n}单.csv   （有名单外扫描时才产出，交人工核对）
              同台混扫直邮 →  直邮实际发货_{店}_YYYYMMDD.csv（直邮 PTYY / SF，给 direct_ship so / order_pool ship）
                            └→  直邮未知来源_{PT|SF}_{n}单.csv（直邮清单外的 PTYY，交人工核对）
阶段二 stage2 load_shipped_map  →  实际发货集合      （吃 .csv，见下）
```

**扫码端 `扫码/扫码回流.html`**：单个 HTML 文件、零安装、仓库机浏览器直接打开（USB / 蓝牙 HID 扫码枪对浏览器行为一致，换硬件零改动）。载入当日 `…{店}{n}单 扫码清单.csv`（文件名带当天日期）作白名单（**可多选/多次追加，两店可一起载入**，追加不清空已扫），扫面单顶部 LP 一维码（= VO Tracking No）校验四态：

| 扫码结果 | 反馈 |
|---|---|
| 清单内 + 首次 | 绿底满屏大字 + 确认音 + 记入有货 |
| 清单内 + 重复 | 红底 + 报警音 + 拒绝（勿重复装箱）|
| LP 结构但不在任何已载入清单 | **黄底 + 上行双音 + 记入「未知来源」**（隔日残留/串批本就会一起寄走，硬拒与流程冲突）；单独导出交人工 |
| 非 LP 格式（SF 号/订单号/二维码）| 红底 + 报警音 + 拒绝 |

扫码本身无需点击，**声音为主异常通道**（400 单节奏下操作员手在贴单放箱、不盯屏）；红色状态挂到下一次成功扫描。**唯一的例外是分批清点**：每扫满 N 件（默认 10，底栏可改可关）弹全屏浮层，要操作员当场数一遍刚才那一摞、点「对上了/对不上」再继续——把「收工清点」拆进扫描过程，将误差定位范围从全天 400 件缩到 N（详见 [扫码/README.md](扫码/README.md) 第二节）。界面常驻 已扫/总 + 未知来源计数 + **本批 x/N** + 时钟 + 最近记录。持久化按日期存档、误刷不丢，写失败自动降级 IndexedDB（顶栏常驻黄「⚠备用存储」）、两者皆挂则仅内存（红「⚠仅内存·勿刷新」）——**任何降级都不阻断扫码与导出**（数据源是内存）；白名单也随存档持久化，**误刷新自动恢复**（"已恢复今日"，无需重载清单）；启动自动清理 30 天前旧存档。收工点「导出有货清单」得**单个 zip**（内含各店有货清单 + 未知来源；一次下载规避 Chrome 多文件拦截，解压后投阶段二）。

**阶段二入口**：`stage2.load_shipped_map` 已兼容 `.csv`（`_read_tables`：`.csv` 走 `pd.read_csv`，否则 `pd.read_excel`），把导出文件填进 GUI 阶段二「有货订单清单」即可（连接键由每行 `SCP\d+` 提取，不认列名/sheet）。走**有货清单（单号集合）**而非无货勾选 0/1 网格，天然绕开多品订单多行触发留空报警的隐患。

> ⚠ **护栏方向反转（上线必读）**：现行阶段二「任一留空报警」防的是漏返回导致误发；扫码后未扫即默认无货、**不会留空、该护栏自然失效**。已寄出但漏扫的包裹会被判缺货（天猫不回传、客户查不到物流、向缺货记录注入假数据）。**必须以收工计数对账替代**：扫码计数 vs 货代实际箱数 / 取件回单件数，对不上当场查。上线前几日与纸质勾选**并行**双向对账，数据稳定后再撤纸质。**分批清点**（每 N 件停一次核对）是把收工对账拆进过程、当场缩小误差范围的执行机制，与收工计数对账**两者都要、互不替代**。
>
> 硬件：扫码枪须配「回车(Enter)后缀」+ **实时传输**模式（禁批处理/存储转发，否则错误要等扫完回底座才暴露）；面单有多个条码（LP / SF / 二维码），建议硬纸板开窗物理只露顶部 LP 条码，从源头消灭误扫；操作员离屏较远建议外接音箱。

### 与打包录像联动（2026-12-14 起，选用）

`packing_video/` 的服务托管本页（`http://localhost:8765/scan`）时，LP 扫码和 `PAUSE` 码顺带发给录像服务，用来按运单号截取打包片段；
直接双击 html 打开时没有任何变化。详见 [packing_video/README.md](packing_video/README.md)。

### 三渠道混扫：天猫 LP + 直邮 PTYY / SF（2026-12-19 起，ISSUES-扫码回流 [扫码] D）

同一打包台随机混扫三种运单，按前缀认渠道：`LP…` 天猫（规则和产出完全不变）、`PTYY`+11 位 一家直邮客户、`SF`+13 位 另一家直邮客户。
直邮白名单是 `order_pool plan`（或没有主单的客户用 `order_pool scanlist`）顺带出的 `直邮扫码清单_<客户>_YYYYMMDD.csv`（含全部待发订单），和天猫清单一起载入。
PTYY 清单可选，名单外黄屏照记；**SF 必须在清单内**，名单外红屏「可能扫到了天猫面单上的 SF 号」（天猫面单上本来就有 SF 码），也不通知录像。
三家承运商各一摞，**分批清点按渠道分开数**；导出仍是一个 zip，直邮每个客户一份 `直邮实际发货_<客户>_YYYYMMDD.csv`（实际发货表的列，直接给 `direct_ship so` / `order_pool ship`）。

## 订货辅助工具（`reorder_helper`，独立脚本 + 全英文 GUI）

给**订货同事**（含不会中文的）用的独立工具，与上面拉单主流程互不相关：把「要订的货品」逐个去 ERP 采购记录里查最近采购价/供应商/数量/库存，产出一张**一行一品的订货决策表**。产出列名全英文。

> 📖 **单页速查**：[启动说明/订货辅助输入说明.md](启动说明/订货辅助输入说明.md)——输入顺序、每个入口必需/选填的字段名清单（含 ERP 导出勾选建议）、匹配逻辑与用法，末附英文 Quick Reference。

**输入**（前两个必填，第三个选填）：

| 输入 | 说明 |
|---|---|
| 商品/需求清单 | 待发货明细表、ERP 导出（sale.order / 销售分析，`[前缀_PZN] 名称` 嵌入式）、或纯 PZN 清单皆可。PZN 从引用/名称里按 `前缀_PZN` / `PZN-####` / 整格 7~8 位数字 抽取（金额/12位id/13位EAN 不会误判）；若带 `…Product/ID` / `…Product/External ID` 列则自动识别产品 ID |
| purchase order 导出 | Odoo `purchase.order` 行式导出，提供最近采购 vendor/价/量/日期 + 库存。带 `Order Lines/Product/ID` 列时建 ID 索引 |
| product.product 主数据（选填） | Odoo 产品主数据。传了就用**干净**的官方 PZN / Name / Barcode(EAN) / Internal Reference / 库存；不传则从名称/引用回退（身份信息较稀） |

**连接键（逐行决定）**：Product ID 优先——两侧都有产品 ID 时直连（数字 `200392` 与 External ID `__export__.product_product_200392_…` 两形态自动归一互通），绕开官方 PZN 字段空白（实测 ERP 导出约 1/4 行空白）、脏值（`17444652_`/`17173992x3`）与 IntRef 嵌旧 PZN 三坑；外部 PZN 输入配 master 时走 **PZN → master → ID → PO** 三段桥。无 ID 可用的行回退 PZN 匹配（待发货明细表 = 旧行为，零变化）。

**产出**（15 列）：`Product ID` · `PZN` · `Name` · `Barcode` · `Internal Reference` · `总需求` · `Quantity On Hand` · `Reorder Qty`(需求−库存) · `平台裸价` · `Last Unit Price` · `Price Diff`(裸价−采购价) · `Last Vendor` · `Last Qty` · `Last Order Date` · `Recent Purchases`（最近 5 笔）。整批无值的列自动省略（如仅 PZN 清单没 Product ID/总需求/裸价）。

> 主数据里 PZN 会更新、但名称/Internal Reference 仍嵌旧 PZN——`load_master` 按「IntRef 嵌入 PZN」和「官方 PZN 字段」双键索引桥接该错位；带 ID 的输入则直接绕开此坑。

**运行**：
- GUI（推荐，全英文）：双击 `Reorder-Windows.bat` / `Reorder-Mac.command`（首次自动建环境），或 `python3 reorder/reorder_gui.py`。打包成 Windows exe：`build_reorder_exe.bat`（产出 `dist/ReorderHelper.exe`）。
- CLI：
  ```
  python3 reorder/reorder_helper.py <需求清单.xlsx> <purchase order.xlsx> [out.xlsx] [--master product.product.xlsx]
  ```

## 出口箱单（B2B）

与拉单主流程无关的独立流水线：ERP 导出的 `sale.order` **行明细** → 可直接交仓库填的 Packing List 半成品。
入口在 VO 拉单 GUI 的「箱单」标签页（同事日常用），CLI 见 [运行指令](启动说明/运行指令.md#二箱单b2b-出口)。

**分工原则：机器知道的填好，现场才知道的留空。** 品名 / SKU / 条码 / HS 编码 / 原产国由脚本填；
托盘号 / 箱号 / 箱规 / 箱数 / 毛重 / 尺寸 / 体积重留空给仓库手填；批次号 / 保质期看输入：
**出库单 `stock.picking` 导出**（按表头自动认，2026-10-16 起）由 ERP 预留的批次带出、一个批次一行、保质期显示 `MM.YYYY`，
`sale.order` 导出则留空。出库单用「箱单」导出模板（从 `Stock Moves` 往下导，12 个字段）：数量取 `Demand` = SO 行数量，没预留的 SO 行也在，
预留 ≠ 订购的产品 L 列标黄；旧的「详细操作」导出也还认，但会漏掉没预留的行。模板字段与几个选错就恒空的字段，见[运行指令](启动说明/运行指令.md#二箱单b2b-出口)。
`Quantity total`（L 列）预填 SO 订购量（旧详细操作格式为预留数之和）；P 列 `核对 箱规×箱数` 是 `=SUMPRODUCT` 公式，仓库填完箱规/箱数后与 L 列对拍，实发≠订购一眼可见（P 列在成品箱单的 15 列之外，是辅助列）。表头**左上角 `A4:C5` 一个大格**（3 列宽 × 2 行高、16 号加粗）写 SO 单号——打印给仓库，要一眼看见，且多张 SO 拼接后单格装不下。每个 SKU 底下预留空行（默认 2）供拆批次。
要几张 SO 合并成一张箱单，就在 ERP 里一次性导到同一份文件里，脚本按 `Order Reference` 自动分单。
输出同名自动加序号，不覆盖。

**`--so` 直连 Odoo + 预估**（2026-11-18，ISSUES [箱单] E，只 CLI、不进 VOTool）：`python3 packing_list/packing_list.py --so S04162 [S04163 …]`，不用导出，走 `odoo_api/odoo_client.py` 只读读出库单（订购量 / 预留批次 / 效期，效期 UTC→柏林再取日期；没有出库单就按 SO 行，批次留空），再按产品主数据 `carton_pieces` / `carton_dimensions` / `carton_weight` 预估：箱数按**订购量**，120×80 托、托高含托盘 ≤160cm，同一 SO 内逐层拼托（不同 SO 不拼），填箱号（`托N: a-b`，尾数单列尾箱）/ 箱规 / 箱数 / 毛重公式（含 25kg 空托）/ 托尺寸 / 体积重（÷6000），浅蓝斜体；只有箱规、没有整箱尺寸或重量的产品单独成托、毛重按单件 weight 粗估标红、托高留 `?`；没有箱规的不估。表末合计行 + 口径说明，文件名带 `(预估)`。主数据是自由文本，解析规则（kg/g/纯数字、mm/cm、`1,000`、`200盒/箱`…）在 `packing_list/estimate.py`，单测 `packing_list/test_estimate.py`。

## ~~京东装箱复核瘦身表~~（已删除）

（2026-12-13 删除，ISSUES [整理] B：京东相关两个脚本 `vo_orders/jd_packing_review.py`、`vo_orders/jd_export.py` 已从仓库删除，需要时从 git 历史恢复。）

## ERP 回写三条（销售分析 / 安全库存直写 / FS 回写）

这三条共用入口 `ERP回写-Mac.command` → `sales_insight/erp_writeback_gui.py`，是**个人月频维护工具**，
产出的是给 Odoo 导入界面用的文件——**上传一律保持人工**，脚本不碰 ERP。

| | 销售分析 · 安全库存 | 安全库存直写 | FS 回写 |
|---|---|---|---|
| 写回哪个字段 | `Safety Stock`（+ `Supply Remark` 的自己那一段） | `Safety Stock`（**不碰 `Supply Remark`**） | `FS`（**不碰 `Supply Remark`**） |
| 输入 | 销售数据（按周分组导出）+ `product.product` + 运营的安全库存表（选填但优先） | 运营的安全库存表 + `product.product`，**不要销售数据** | `purchase.order` + `product.product` |
| SKU 全集由谁定 | 销售导出 | **安全库存表** | 采购单 |
| 首次导入试水 | `--test-sku <SKU>`：出单条表核对，**同时照常出全量**，验完直接导全量 | 同左 | `--sample N`：按覆盖面挑 N 行（每行 FS 值互不相同） |
| 详细文档 | [sales_insight/README.md](sales_insight/README.md) | 同左（`safety_writeback.py` 一节） | `vo_orders/fs_writeback.py` 顶部 docstring |

**「安全库存直写」是 2026-09-22 新增的**：运营发来一张「这些货配多少安全库存」的表、
根本不关心销量时，第一条流水线不合用——它以销售导出为主表，安全库存表里有、销售导出里
没有的 SKU 会被整行丢掉，为跑通它还得伪造一份零销量的销售导出。新脚本反过来以安全库存表
为主表，只吃两份输入。**判断用哪条的标准：你关心销量吗？**

**三条吃同一份产品主数据导出，筛选条件写死：只勾 `can be sold`。**
加别的条件会实打实漏货——2026-08-02 实测 `VO active=true` 只有 4575 行（无筛选 10331 行），
漏掉 9 个运营在管的 SKU（多为 `x2`/`x3` 组合装与渠道变体，但也有普通 SKU）。

两道保护（2026-08-02 首次真正导入 ERP 后已在真实数据上验证）：
- **FS 现值看着像人写的采购判断时整行跳过**（如「首选AEP 不在Phoenix订」「MHD原因暂时停止订货」）——
  那是画像给不了的业务经验，机器不该拿聚合结果盖掉。
- **`Supply Remark` 重跑不堆叠**：按签名认出自己写的旧段**替换**，别人的段与人工原文原样保留。

供应商代号来自 `config.py` 的 `VENDOR_ALIAS`（不进公开库）：写进 ERP 的是代号不是供应商真名。

## 采购缺口 + 报价比较（销售单驱动）

`procure/gap_report.py`。给定若干销售单 → 一张 6 sheet 的 xlsx：汇总对账（真相源）、
每张单一张备货进度、询价录入（长表，唯一录入口）、报价比较（只读派生）、缺口明细。
走 `odoo_api` 只读拉数。跑法与产出清单见
[运行指令 · 十一](启动说明/运行指令.md)。

**录入与比价按各自的形状拆开**（2026-08-30 定案）：`询价录入` 是**长表**——一行一个
「产品 × 供应商」，唯一录入口，按供应商看走 Excel 自带筛选；`报价比较` 瘦成 3 + N 列的
**只读派生视图**，值用 `SUMIFS/COUNTIFS` 从长表实时取，**填完报价当场就变、不必重跑**。
为什么不继续用宽矩阵：矩阵宽度由**供应商家数**决定，信息量却由**实际发生过的组合数**决定，
实测两者差 3 倍（59 列 vs 33 个组合），且 17 个产品里 8 个只有唯一一家、根本无从「横着比」。
长表还顺手补上一个窟窿——旧版供应商列是从有采购历史的家推出来的，
**想问一家没买过的新供应商压根没地方填**；现在自己加一行即可，重跑保留、标『新』。
（一家一张的「询价-x」底稿已于同日删除；旧版产出里的手填内容仍会被读回，改版不丢。）

表上方**没有标题/口径/时间戳行**，第 1 行即表头（2026-08-30 用户裁定去掉；生成日期在文件名里，
口径打在终端上）。

`汇总对账` 上**每张 SO 一列售价**（`sale.order.line.price_unit`，**未税、未扣行折扣**）
+ `毛利额` / `毛利率`（= 最低售价 − 最低报价，几张单卖价不一时按最低算，口径保守）。
没有售价就没法判断「这家报的价能不能接」——实测两单都有的产品 4 个里就有 1 个两单不同价，
所以按单分列而不是合成一列。**若将来出现行折扣或多币种，这一列会静默失真**
（实测当前 discount 全 0、均为 EUR）。

`已报价家数` / `最低报价` **从长表实时取**（`COUNTIFS` / `MINIFS`），
询价进度直接摆在真相源上，不必翻长表。**`选定数量` 与 `已下单量` 刻意分成两列**：
前者是「打算给这家多少」、后者是「实际下出去多少」，`剩余` 只认后者——防重复下单这条线
必须踩在实际发生的量上；中间那段看 `未下单`。`MINIFS` 需 Excel 2019/365（Excel Online 有）。

三条容易踩的口径：**报价比较是候选展开不是分配**（同一缺口同时挂在几家名下，都写总缺口，
靠汇总对账的「已下单量/剩余」防重复下单）；**「总可用」是几张单共用的池子**，分配手填；
**已下单量不从 Odoo 采购单取**——本库 PO 是到货后才建的，当下单进度用会滞后一个采购周期。

重跑时自动回收上一版的手填内容（报价/可供/保质期/交期、分给本单、已下单量），
所以「随订货阶段推进」就是重复跑同一条命令。**同时出一份英文只读快照**
`Procurement-Gap-…xlsx` 供分发给同事（手填只认中文版，`--no-en` 可关）。

**没有 GUI 入口、不打包给同事**（2026-08-27 用户定）：它要 Odoo API 密钥，进同事的 exe
等于把凭据链路铺到办公室机器。要在公司 Windows 上跑，见
[运行指令 · 十一 · 在 Windows 上跑](启动说明/运行指令.md)。

## 直营+健康 期望价决策表

`procure/direct_health.py`（ISSUES [直营+健康] A，2026-12-14）。输入只要客户每周发来的「直营+健康-待发货明细表」，
**不改原表**，另出 `output/YYYYMMDD/直营健康决策-<原表名>.xlsx`：决策表（一行一品）/ 订单明细（一行一张客户单行）/
供应商报价（产品 × 供应商）/ 待寻源 / 核对。跑法见 [运行指令 · 二十六](启动说明/运行指令.md)。

口径（2026-12-14 用户定）：

- 期望价 = 按客户利润公式倒推、利润率恰好达到门槛的最高采购价；同品多单取**最严**一单。利润率按原表公式重算，成本取汇总表「实际采购价」。
- 公式系数（各渠道裸价系数、平台费率、利润率门槛等）是客户商业条款，**只写在本机 `config.py` 的 `DIRECT_HEALTH_TERMS`，不进 git**；缺了就停。公式与格式见 `config.example.py`。
- **缺成本不当达标**（原表成本空按 0 算，会显示假达标）；汇总表成本**连续 ≥ 3 行同值**时除第一行外当疑似下拉误填、按缺成本处理（12-11 版新增品即此）。
- 库存：在手 `qty_available` + 未入库 PO（排除 config 的技术性供应商），**不扣他单占用**；缺口 = max(0, 总需求 − 在手 − 在途)。
- 寻源只看 ERP 历史：近 `--months`（默认 3）个月各家**最近一次去税净价**（套件按 BoM 折基础品），≤ 期望价即满足，推荐满足里最便宜的一家；有缺口且无一家满足的进「待寻源」。
- PZN → 产品走 `product.product.pzn`，渠道 / 组合装副本排除；仍多个基础品就 ⚠ 不猜，用 `--pick PZN=Internal Reference` 指定。
- 「核对」列出：汇总 SUMIF 与分表逐行合计不一致、成本未填 / 疑似下拉、原表「利润率是否达标」（1 = 不达标）与本表判定不同的行。

## 采购价格收集表（成本核算用）

`procure/po_price.py`。给定若干销售单 → 一张单 sheet 的 xlsx，**一个产品一行**，把它 SO 创建日前 N 个月
（默认 3）在 ERP 里的**每一笔**采购摊在这一行上，供人工核算成本。跑法见
[运行指令 · 十二](启动说明/运行指令.md)。

**窗口以 SO 创建日（`create_date`）为终点往前推 N 个月，当天的采购算在内**（2026-11-02 用户定）：
之后才下的采购不可能是这张单的成本来源，同一组单什么时候跑也不该变。一组单创建日不同时，整组共用最晚的那天。

**这条流水线只收集整理，不做任何计算判断**（2026-09-02 用户用改过的样表定的口径）。
表上「成本」列**脚本一个字都不写**，留空由人填。为什么不能算：同一产品在窗口内往往有好几个价，
销售数量常常要**跨价分摊**——实测 Gehwol 那行人是这么填的：`70*4.63` 换行 `74*4.68`
（144 件按两个实际进价拆开）。这既不是一个数、也不是任何一种平均，脚本猜哪种都是错的。
**同理不出加权均价**：均价是算出来的结论，不是收集到的事实，摆在证据表上只会诱导人照抄
（初版有这一列，被用户删掉）。

17 列分四段，列序即阅读顺序：

| 段 | 列 | 来源 |
|---|---|---|
| 销售侧 | 销售单 / 产品代码 / 产品名称 / `销售数量` | `sale.order.line`，同产品跨分节**合计** |
| **人工** | `成本` | **脚本留空**，自由文本，可多行写分摊式 |
| 采购汇总 | 采购笔数 / 采购总量 / 最低价 / 最高价 / 最近采购日期 / 最近采购价 | 由逐笔聚合，**只有极值与计数** |
| 逐笔 | 采购日期 / 供应商 / 采购单号 / 采购数量 / 采购单价 | `purchase.order.line`，多行单元格 |

**逐笔五列是多行单元格，同一格内一笔一行、五列行行对齐**，横着读就是一笔完整记录。
列宽都调到不换行——**一旦某格换行，这五列的对齐当场就散**，这是本表唯一的排版要害。
所以采购单号只留 P 编号：`order_id` 的显示名后面还挂着供应商发票号
（`P11836 (Proforma Rechnung Nr. 2007825273 (P11836) Rechnung Nr. 45107763)`，70+ 字符）。

**销售数量按产品合计，拆分写进备注**：本库 SO 用 `line_section` 按**客户的每张采购订单**分节，
同一产品在几张客户订单里各占一行（实测 S04042 的 Ferrum 是 5000 + 3200）。不写拆分的话，
那个 8200 从哪来的没法复核。

**每次都是空白新表**（2026-09-02 用户定）：不像 `gap_report` 那样回收上一版手填内容——
一张销售单只核算一次，回收机制在这里是多余的复杂度。旧产出不会被覆盖（同名自动加序号），
填过的表放在那儿就是账。

**与 `gap_report` 的分工，两者不合并**：那张管「还缺多少、找谁买、什么价位」（决策前），
这张管「已经买过哪些、什么价」（核算时）。受众和时点都不同。

口径与 `gap_report` 共用的两条：只认 `state ∈ {purchase, done}` 的采购行（草稿/询价没成交，
价格不作数）；剔除 `common/vendor.NOISE_VENDOR_PATS`（Alibaba 名下是我方客户的退货包裹单、
VO Test Order 是虚拟库存映射测试单，单价恒为 0，不剔会把最低价一路拉到 0）。
这份名单**全仓只此一份**——2026-09-22 之前是四处各写各的，结果同一客户的新加坡法人实体
（`Alibaba.com Singapore …`）漏了三处，实测把 39 个 SKU 的最低价拉成 0，
故只按 `Alibaba` 子串匹配、不写全名。
**一张采购单里同一产品拆成的几行逐行保留**（实测 P11255 的 20 件 + 120 件）——
这是收集表，合并就等于替人做了判断。

## 发票比价核对（售价 vs 采购价）

`invoice/price_check.py`。给定若干客户发票号（或 SO 号，取其下已过账的客户发票）→ 每张发票一张表，
逐行对上 SO 价和最近一张采购价，确认售价、毛利是不是都对。聊天里打印 Markdown 表，同时落
`output/YYYYMMDD/比价-<参数>-YYYYMMDD.xlsx`（每张发票一个 sheet，冻结 PZN + 品名）。跑法见
[运行指令 · 十七](启动说明/运行指令.md)。

**固定格式（2026-11-06 用户定）：**

- **两边一律比去税后的净价。**本库销售税（19% / 7% Umsatzsteuer）是 `price_include=True`，
  SO 与发票的 `price_unit` 是**含税价**；采购税（Vorsteuer）不含税。直接拿两个 `price_unit`
  比会把毛利高估一截（当天第一版就这么错的：6% 算成 21%）。净单价按
  `price_unit × (1 − 折扣) ÷ (1 + 含税税率)` 算，税率现查 `account.tax`；**不用
  `price_subtotal ÷ 数量`**——行级先舍入到分，同一单价在不同数量上会差 1 分，SO 和发票数量不同就满表假 ⚠。
- **第一列 PZN，第二列品名**，方便按 PZN 查。PZN 取产品的 `pzn` 字段，空了才取 default_code 末段数字。
- 列：PZN / 产品 / 税率 / 数量 / SO 净价 / 开票净价 / 采购价（PO）/ 单件毛利 / 毛利率 / 采购单号 / 采购日期 / 备注，末行合计。

**采购价取发票日当天或之前最近一张已确认的 PO**（`state ∈ {purchase, done}`，剔除
`common/vendor.NOISE_VENDOR_PATS`）。不像采购价格收集表那样截到 SO 创建日：这类单常常先接单、后采购
（当天两张实测单的货全是 SO 创建之后才进的）；也不「不限日期」，否则过几天重跑会取到之后的 PO。
`--since YYYY-MM-DD` 再加下限（2026-11-30 用户定）：只认这天起到发票日的 PO，仍取最近一张；窗口内没有就标
「YYYY-MM-DD 至发票日无采购记录」、成本不计入合计。不传则不设下限，一年前的旧 PO 也会被拿来比。

**⚠ 只标不判**：开票净价 ≠ SO 净价（容差 1 分）、SO 行与发票行税码不同、毛利 ≤ 0、发票日前无采购记录。
税码单列一条是因为实测 S04094 有 6 行 SO 挂 19%、发票挂 7%——含税单价差约 10%，**净价一分不差**，
只看含税价会误判成改了价。

**护栏**：每张发票 Σ 产品行净额必须等于 `amount_untaxed`，对不上就停——有不带产品的金额行（运费、手工行）没进表。

与采购价格收集表的分工：那张给人**手填成本**（逐笔摊开、不算）；这张是对已开发票**做核对**（取最近一张、算毛利）。

## 天猫真实业绩 vs 采购成本

`tmall_margin/tmall_margin.py`（ISSUES [天猫业绩] A，2026-12-12）。Odoo 里天猫 VO_ / GW_ 销售单的单价不准，
以天猫后台「履约单」导出的真实结算价算业绩，与 Odoo 采购价比毛利。跑法见 [运行指令 · 二十五](启动说明/运行指令.md)。

口径（2026-12-12 用户定）：
- **销售额** = 导出的 `订单金额`（= `商品单价` × 数量；商品单价是天猫结给我们的供货价，EUR、不含税），按 `店铺订单时间` 截窗口；多份导出跨份重复自动去重。
- **退货** = 给天猫开的 credit note（out_refund、已过账、开票日期在窗口内），单独成表。**只扣订单在天猫导出里的部分**
  （2026-12-12 抽查：1,102 个退货 SCP 只有 55 个在导出——导出只含「履约完成(已收货)」，ECMS 拦截退回的单本就不在销售额里，全扣会重复）：
  从 credit 的 ref / 说明里读 SCP，与导出对上的 (SCP, SKU) 按导出订单金额扣、成本冲回；真实销售额 = 销售额 − 扣减额。
  读不出订单号的 credit 只统计不扣（⚠）；冲销 B2B 销售单（来源单据 S 开头）的 credit 剔除；包裹日期在窗口前的标 ⚠。
- **采购成本** = 窗口内采购**加权均价**（Σ 小计 ÷ Σ 数量，purchase / done，剔除 `common/vendor` 噪声供应商与 0 价行），每产品一个价；
  窗口内没有采购回落窗口前最近一次，标「历史」。套件按 phantom BoM 折到组件。只算采购成本，不扣佣金 / 物流 / 包裹费。
- **Odoo 对比**：按 SCP + SKU 对 Odoo 销售单行，取 `price_subtotal`（净额），已取消的单不算。

产出 `output/YYYYMMDD/天猫业绩_<start>_<end>_YYYYMMDD.xlsx`，11 张 sheet：总览 / 按月 / 按店铺 / 按品牌 / 按SKU（⚠ 标黄：无成本、成本取历史、毛利为负、
退货多于本期销售、Odoo 价偏差 >1%）/ 退货credit（全部 credit + 读出订单数 / 在导出内订单数 / 扣减额）/ 退货明细 / 退货扣减明细 / Odoo价格对比 / Odoo对不上的行 / 采购成本明细。

另出 `output/YYYYMMDD/Odoo待调价_<start>_<end>_YYYYMMDD.xlsx`（ISSUES [天猫业绩] B）：每个 SKU 的 Odoo 现用价 vs 天猫最新价，只列有差额的，按近 30 天差额影响排；只放价格、不带成本 / 毛利，可直接转给维护天猫单导入价的人。天猫最新价 = 该 SKU 最后销售日的单价众数，Odoo 现用价 = 最后对上 Odoo 那天的单价众数；近 30 天没卖的标 ⚠。

## 草稿发票批量改价（按价格表）

`invoice/invoice_reprice.py`（ISSUES [发票改价] A）。把一张**草稿**客户发票的产品单价批量改成某张 Odoo 价格表上的价。
**纯文件进出、不连 Odoo、不读 `config.py`**——账号 key 有写权限，数据一律由人从 Odoo 界面导出（2026-11-17 用户定）。
跑法见 [运行指令 · 二十](启动说明/运行指令.md)。

**输入（Odoo「普通导出」，不勾导入兼容，两个模板各存一次）**：

- 发票（客户发票列表勾一张 → 导出）：Status / ID（外部 ID）/ Invoice/Bill Date / Date / Partner / Untaxed Amount / Total /
  Invoice lines/ID（外部 ID）/ Display Type / Quantity / Unit Price / Discount (%) / Product/Internal Reference /
  Subtotal / Total / Label（Taxes、Account、Sequence 等可一并导出，`verify` 会一起比）。
- 价格表（从价格表导出，条目作为子行）：Pricelist Name / Pricelist Items/ Product/Internal Reference / Product/Name /
  Fixed Price / Min. Quantity / Start Date / End Date / Compute Price。
- 这个模板把外部 ID 也显示成 `ID`，`Partner/ID` 等会出现两列——脚本按列内容（`__export__.…`）认列，缺必需列就停。

**口径（用户定）**：按**完整产品编码**精确匹配（`_GW` 与非 GW 分开）；取价日 = 发票日期，草稿没填就用记账日期 `Date`；
有效 = Start ≤ 取价日 ≤ End（空则不限），多条有效取 Start 最新并标 ⚠ 列候选；配不上 / 无有效价保持原价并标出；
Min. Quantity 只显示不参与取价。含税口径不写死：逐行用 Subtotal / Total 与 单价×数量×(1−折扣) 反推，价格表价直接填 `price_unit`，
税率 ≠ 0 的行标 ⚠ 请人确认。SO 单价不动。非草稿、一个文件里多张发票或多张价格表 → 停。价格表名称里没有发票客户名 → 只提示。

**产出**（`output/YYYYMMDD/`）：`发票改价_导入表_<id>.xlsx`（`id` / `invoice_line_ids/id` / `invoice_line_ids/price_unit`，只含要改的行，
发票 ID 只写第一行——2026-11-17 在 47306 上实测导入成功；在发票列表里导入，Odoo 自动重算小计、应收行与合计）、
`发票改价_核对表_<id>.xlsx`（首列 PZN）、`发票改价_改前快照_<id>.xlsx`（输入的原样拷贝）。

**verify**：同一模板导入后再导出一次，与改前快照逐字段比对。只允许 单价 / 行 Subtotal / 行 Total / 发票 Untaxed Amount / Total 变化，
且改价行的小计须等于新单价算出的值、发票合计须等于各行之和；带 `--expect` 时单价须逐行等于导入表。其他任何变化都报出来，退出码 2。

**否决过的做法**（2026-11-17 实测）：改原始导出再导回（重复 `id` 列 + 计算列）；改 `line_ids` 的 debit/credit（关掉发票自动补全，要手工凑借贷）。

## SO 导入表（客户 Bestellung PDF → Odoo 销售单）

`so_import/so_from_pdf.py`。客户发来 Bestellung PDF，在 Odoo 建好空 SO 后导出一张模板（表头即导入列名，
第 2 行带该 SO 的 `ID` / `Order Reference` / `Customer`），脚本把 PDF 明细填进去，产出
`output/YYYYMMDD/{SO号}_import_{PDF名}.xlsx`，可直接导入。跑法见 [运行指令 · 十四](启动说明/运行指令.md)；
Claude 侧流程见 `.claude/skills/SO导入表/SKILL.md`。

- **PZN 是唯一连接键，绝不按品名兜底**。PDF 的 PZN 补足 8 位，与 Odoo `product.product.pzn` 精确比对
  （含已归档品），取 `__export__` 外部 ID 写进 `Order Lines/Product/ID`；`Internal Reference` 留空。
- **SO 只用基础品**（2026-11-10 用户定）：命中里先自动排除非基础品——挂**有组件的 phantom BoM**（套件，如
  `[2 Packs]`、同名 `_GW` 套件），或内部编码带 `_VO`/`_GW`/`xN`/`*N` 后缀（同 PO 导入口径）。空 BoM / normal BoM
  不算套件（有基础品挂空 normal BoM，按「有 BoM」会误排）。被排除的列在核对表下方；`--pick` 不能选它们。
- **收件公司必须是 IHTCT**（2026-11-19 `[SO 导入] F`）：同一客户也给同地址的另一家公司下单，版式、PZN、价格都一样，
  只有收件公司名不同。PDF 第 1 页没有 `IHTCT` 就**整表不出**（退出码 2），报出识别到的收件公司（地址块
  「Gesundheitswesen」下一行）；在解析明细、连 Odoo 之前检查，没有跳过开关。
- **Bestellung 号写进 SO 的 `Customer Reference`**（`client_order_ref`，2026-11-28 `[SO 导入] G`）：读 PDF 抬头
  `Nummer: 10194763`（各页须一致，读不到就停），只写数字，放在导入表第一行；模板没有这一列就由脚本追加在表头末尾。
  Odoo 由 SO 开票时会把它带进发票 `ref`（发票显示为 `INV/… (10194763)`），内部按号查 SO、客户按号归档。
  导入前只读查 Odoo 两道护栏（退出码 2）：本 SO 已有 ref 且不含这个号（一张 SO 合并多张单，号怎么写由人定）；
  别的 SO（不算已取消）已挂着这个号——防同一张 Bestellung 建两张 SO（2026-11 的 S04094 / S04153），
  确认是拆单才加 `--allow-dup-ref` 重跑。此前建的 SO 多半没有 ref，这道护栏只对填过号的 SO 起作用——旧 SO 用下面的回填工具补。
- **旧 SO 回填号**（一次性工具，`so_import/backfill_ref.py`，2026-11-28 `[SO 导入] H`，不建 skill）：
  `python3 -m so_import.backfill_ref <Bestellung PDF 文件夹> [--since 2026-09-01]`。读文件夹（含子文件夹）里全部 Bestellung，
  只读拉 `--since` 起未取消的 `S…` SO 行，按 **PZN + 数量 + 去税净价（差 ≤ 1 分）** 逐行比；命中 ≥ 一半 PDF 行的 SO 才算候选
  （同一客户常同量同价复购，零星撞上不算）。产出 `output/YYYYMMDD/回填CustomerRef_YYYYMMDD.xlsx`：
  `回填导入`（ID / Order Reference / Customer Reference，只收 PDF 与 SO 逐行一致且互为唯一候选的对子，在 Odoo 导入即可）、
  `核对`（每张 PDF 的状态：自动回填 / 已有同号 / 疑似重复建单 / SO 混有别的单 / 部分重合 / 无对应 SO / SO 已有别的号 /
  号已挂在别的 SO / SO 无外部 ID / PDF 重复 / PDF 读不了）、`无 PDF 的 SO`（涉及客户里范围内没被任何 PDF 对上、也没号的 SO）。
  要人看的一律不进导入表；用户确认后 `--assign S04094=10194763,10195753 S04153=10194763` 重跑写进去
  （合并单逗号分隔、拆单每张 SO 写同一个号）。只补 SO，已过账发票的 ref 另议。
- **匹配异常整表不出**（退出码 2）：查不到 / 排除后没有基础品（只有套件、副本）/ 排除后仍有多个基础品
  （多为重复建档，如品牌档 vs `Temp_` 档）都列出来，由人决定后用 `--exclude PZN` 剔除、`--pick PZN=外部ID` 指定，再重跑。
- **只用 Odoo API，不吃产品主数据 xlsx**：2026-10-13 实测 0730 快照 13 个 PZN 查不到 10 个，API 找回 8 个
  （新建的 `Temp_` 临时品）。这类临时品常 `sale_ok=False`，**不影响按外部 ID 导入**（2026-10-13 实测 8 个照常导入成功），脚本只作提示。
- `Unit Price` = PDF `Netto` × (1 + 产品销项税率)，**全精度不四舍五入**。税率按 Odoo 现查（2026-11-10 起，
  此前写死 × 1.19）：按模板 `Order Reference` 找 SO 的公司与财政位置，取产品在该公司下的销项税；恰好 1 个、
  百分比、含税口径、不被财政位置替换才算，否则**整表不出**（退出码 2）列出原因；非 19%（如 7%）照算、核对表打 ⚠。
  **PDF 单价印 3 位、客户真实价是 4 位**时（2026-11-10 S04152：印 38,865 × 900 = 34.978,05，34978.05 ÷ 900 = 38.8645），
  `Nettosumme ÷ Anz.` 恰好 ≤ 4 位且舍入回去等于印的价 → 改用这个商，核对表标「↺按Nettosumme反推」；
  除不尽时（2026-11-13 S04159，`[SO 导入] E`）：印的价 × Anz. 舍到 2 位 = Nettosumme 就照旧用印的价，否则在印的价附近
  找 4 位价（舍到 3 位 = 印的价、× Anz. 舍到 2 位 = Nettosumme），**恰好 1 个**才用（标「唯一4位候选」），0 个或多个照旧用印的价；
  整除却对不上印的价 → 停。出表后打印核对表与合计核对：对方系统按行先
  四舍五入到 2 位再求和，与全精度合计差几厘属正常，脚本逐行列出舍入差。
- **只支持目前这一家的 Bestellung 版式**。护栏：抽出的行 Nettosumme 合计必须等于印的 `Summe`，
  否则判为版式不认识、拒绝出表（不会静默漏行）。
- 依赖 `pdfplumber` 不进主 requirements（同事不用这条），按需 `pip install -r requirements-pdf.txt`。

## PO 导入表（批发商 Rechnung/Lieferschein PDF → Odoo 采购单）

`po_import/po_from_pdf.py`，与上节 SO 导入表同构。批发商随货的 Rechnung/Lieferschein PDF，在 Odoo 建好空 PO
（选好供应商）后导出一张模板（第 2 行带 `ID` / `Order Reference` / `Vendor`，**须勾上 `Order Lines/Taxes`**，
数量**勾 `Quantity` 不是 `Total Quantity`**——后者是只读计算字段，导进去无效；建议也勾 `Vendor Reference`），产出 `output/YYYYMMDD/{PO号}_import_{PDF名}.xlsx`。跑法见
[运行指令 · 十六](启动说明/运行指令.md)；Claude 侧流程见 `.claude/skills/PO导入表/SKILL.md`。

- 填值（2026-10-20 用户定，与该供应商历史 PO 的手工口径一致）：`Product/ID` ← PZN 匹配的外部 ID；
  `Quantity` ← `Menge`；`Unit Price` ← `AEP`（**净价，不乘税**）；`Taxes` ← Code 含 `M` → `7% Vorsteuer`，否则 `19% Vorsteuer`
  （模板是 `…/Taxes/ID` 列就写 SKR03 外部 ID，是 `…/Taxes` 列就写名称）；`Vendor Reference` ← PDF 单号。
- PZN 匹配、`--exclude` / `--pick` 规矩照搬 SO 导入表，另加一条：**采购只用基础品**（2026-10-20 用户定）。
  Internal Reference 带渠道 / 组合装尾缀（`_VO` / `_GW` / `xN` / `*N` 及组合，判定复用 `common/po._po_base_sku`）的候选
  自动排除，核对表后列出排除了哪些。排除后恰好 1 个基础品就直接用；**只剩副本**（没有基础品）就停、不退回去用副本；
  仍有 ≥2 个基础品才交人 `--pick`（只能选基础品）。2026-10-20 全库扫：429 个多命中 PZN 里 332 个因此变唯一。
- **四道解析护栏**，任一不符整表不出：逐行 AEP × Menge = Gesamt；Σ Gesamt = 印的 Warenwert gesamt = Endsumme；
  行数 / 件数 = 印的 `Anz. Pos.`（0 元附件行如 `BEIPACK` 也解析、计入，Odoo 无档时按查不到处理、可 `--exclude`）；
  **贷项（页面含 `Gutschrift` 或 `Aus RG/LF … vom …` 引用行）直接停**，退货不走 PO 导入；`M` 行合计 = 印的 ermäß. MwSt 税基、其余 = volle MwSt 税基（税率归类有独立校验）。
- **防重**：Odoo 里已有 `Vendor Reference` = 本单号的 PO 就停。
- 模板表头**界面名与技术名都认**（`Order Lines/Quantity` ≡ `order_line/product_qty` 等）；产品列若导出成
  `order_line/product_id/.id` 就写产品数据库 ID。模板**必须有 PO 的 `ID`/`id` 列**——没有它 Odoo 导入会新建一张 PO，
  而不是填进建好的草稿（导出时勾「兼容导入的导出」即自带）。
- 产品在 Odoo 的默认进项税与 PDF 税码不一致时**只提示不拦**（表里按 PDF 写），提醒去核产品主数据。
  2026-10-20 查：该供应商历史 136 行 PO 的税与产品默认税全部一致，样本 9 行也一致。
- **两种版式**（按表头自动识别）：A 家 `PZN Menge Packung DarForm 名称 Code AEP AVP Gesamt`（上述口径）；
  B 家 Lieferschein（2026-10-22 起，表头 `Menge Einheit Artikelbezeichnung PZN Symbol Lief./Pos. AVP AEP Wert`）：
  税按 Symbol 含 `*` 分 7%/19%（**此版式 `M` 是 phonetischer Artikel，不是减税**），AVP 可缺；护栏同构——逐行 AEP × Menge = Wert、
  `n Positionen m Stück` = 行数 / 件数、`Gesamtsumme EUR <7%> <19%> <总>` 两档税基与总额全对上；页眉单据类型不是
  LIEFERSCHEIN / RECHNUNG 就停。第 2 页 `NACHWEIS CHARGEN`（批号证明）不入明细。
  C 家门户 Lieferschein（2026-10-27 起，**不是 PDF**：网页上 Ctrl+S 存成 `.html` 当第一个参数传，按后缀分流）：表头
  `Menge Artikelbezeichnung PZN Ek.Preis Zeilenwert MwSt Kz`，单价 = Ek.Preis，税**直接看 MwSt 列** 7% / 19%（`Kz` 的 A / R 是药房 / 处方标记，与税无关）；
  页面只印 `Gesamt (Netto)`，护栏只有逐行 Menge × Ek.Preis = Zeilenwert 与总额（无两档税基可核）；同 PZN 多行照原样分行。
  D：**dm 门店收银小票扫描件**（2026-11-13 起，ISSUES [PO 导入] H，`po_import/dm_bon.py`）：PDF 一个字都抽不出就走本地 OCR
  （`pypdfium2` 渲染 + `rapidocr_onnxruntime`，渲染倍数 4 → 3 → 5 取第一个护栏全过的）。小票**没有 PZN**，品名按用户维护的
  **对照表** `dm_bon_map.csv`（私有库根目录，列 `小票品名,外部ID,备注`；外部ID 写 `SKIP` = 这次不进 PO；`--dm-map` 可另指）
  匹配：OCR 品名每次识别都不一样（实测 Zirkulin → Tirkulin / lirkulin），所以**只在对照表内容错**——归一化后相似度唯一最高、
  ≥ 0.8、领先次高 ≥ 0.1 才认，不碰 Odoo 品名；对照表外部 ID 是副本 / 查不到就停。**税率取产品默认进项税**（OCR 的税码 1/2 常漏读，只做参考、矛盾才停），
  按档求和须等于小票印的两档 Brutto；单价 = 含税单价 ÷ 1.19 / 1.07，**2 位**，每档净额与印的 Netto 差 ≤ 0.005 × 件数放行（核对表写出差额）；
  护栏另有逐行 数量 × 单价 = 小计、Σ = SUMME、档内 Brutto ÷ (1+税率) = Netto、负数行 / 负 SUMME 就停、头部日期 = TSE Start 日期。
  `Vendor Reference` = `dm-YYYYMMDD-<TSE TA-Nummer>`；模板 Vendor 不是 dm 就停；不用 `--exclude` / `--pick`（改对照表）。
  其他版式不认，PDF 依赖 `pdfplumber`、dm 小票另要 `rapidocr_onnxruntime`（都在 `requirements-pdf.txt`）。
- 模板里有**多张 PO**（Odoo 一次导出多张空 PO）时：不给 `--po` 就**自动写进空白 PO**（2026-10-22 用户定：空白 PO 之间没有区别）。
  空白 = Odoo 里 draft/sent、无订单行、Vendor Reference 为空（只读查）；按模板行序取第一张。分次跑同一模板的几张 PDF 时，
  输出目录里已为别的 PDF 出过表的 PO 视为已占用、跳过；同一 PDF 重跑沿用原 PO。没有可用的空白 PO 就停并列出原因。
  `--po <Order Reference>` 仍可显式指定。
- **采购价更新**（2026-11-28 起，ISSUES [PO 导入] I，`po_import/vendor_price.py`；dm 小票不做）：出完 PO 表后只读拉这张 PO 的供应商
  （及其所属公司）在这些产品模板上的 `product.supplierinfo`，按**发票日期**（A 页上单独一行日期、B 页眉 Datum、C `Lieferdatum`；
  认不出用 `--inv-date TT.MM.JJJJ`）当天生效的行比价，出 `{PO号}_采购价更新_{PDF名}.xlsx`（「导入」+「核对」两张表），无变动不出；`--no-price` 跳过。
  规则（2026-11-28 用户定）：差 ≥ 0.02 欧算变动、涨降都写、涨跌幅 > 20% 标 ⚠；0 条生效行 → 新增；1 条且变价 → 旧行结束日期 = 发票日前一天
  + 新行从发票日起（旧行开始日就是发票日则原地改）；≥2 条生效行 → 旧行备注改 `DEL-YYYYMMDD`（导入不能删行，导入后在 Odoo 按备注筛出删除）+ 新行；
  生效行的价格条件 / 备注写了折扣约定 → 跳过只列出；同一发票同一产品两个单价 → 停；已有更晚开始的行（补录旧发票）、0 元行 → 跳过。
  导入表首列是外部 ID `id`：旧行写它的外部 ID（更新），新行写 `__import__.supplierinfo_v<供应商>_t<模板>_<YYYYMMDD>`（Odoo 新建并登记，重导同一张发票只更新同一行）；
  **不用 `.id`**——Odoo 导入界面顶层认不出 Database ID（2026-11-28 实测），不映射就会把更新做成新建。要改的旧行没有外部 ID（全库约六成没有）→ 该产品「停」，
  在 Vendor Pricelists 把这些行导出一次（勾 I want to update data）生成后重跑。供应商 / 模板用 `name/.id`（本库供应商字段名是 `name`）/ `product_tmpl_id/.id`，
  每行写全字段；`…(勿导入)` 列只给人看。
- **一次性清理** `python3 -m po_import.supplierinfo_cleanup [--months 12] [-o 目录]`：近 N 个月下过 PO 的供应商里，同一供应商 × 产品模板
  有 ≥2 条生效行的（`common/vendor.is_noise_vendor` 名单里的测试 / 非真实进货供应商、已归档产品除外），留开始日期最新的一条（同日取最后修改），其余出删除标记；带折扣约定的对跳过；已封口历史行不动。
  出 `output/YYYYMMDD/supplierinfo清理_YYYYMMDD.xlsx`（导入 / 核对（并列最近 PO 单价，不一致标 ⚠）/ 跳过）。
  导入入口：Odoo **Purchase → Configuration → Vendor Pricelists** 列表（product.supplierinfo），不是产品 / 产品变体列表。
  清理导入表**只导 `id` + `remark` 两列**（其余为 `(勿导入)` 核对列）：带 `product_tmpl_id/.id` 时 Odoo 找不到已归档模板，整表报错回滚（2026-11-28 实测）。
  每日采购价更新里，产品模板已归档且需要改价 / 新增 → 该产品「停」。
  要删的行缺外部 ID 的对进「缺外部ID」表、不进导入表（按表里供应商在 Vendor Pricelists 筛选导出一次后重跑）。
  2026-11-28 实跑：1,479 对里折扣约定跳过 576；剩下 903 对中 579 对可清理（删除标记 1,035 行），324 对缺外部 ID 暂缓（涉及 16 家供应商）。

## JD 问题包裹 SAD 归类（荷兰出口申报单 → POE 声明）

`sad_export/sad_batch.py`。京东直邮小包裹每月一批荷兰出口申报单（SAD）：`declaration.xlsx`
（`TrackingId | DeclarationUcr | FileName`）+ 每行一份 `SAD-<TrackingId>-<时间戳>.pdf`，正常单 3 份。
没有出境确认的包裹要出具 POE 声明。跑法见 [运行指令 · 十五](启动说明/运行指令.md)；
Claude 侧流程见 `.claude/skills/SAD水印归类/SKILL.md`。

- **源文件夹只读，产出一律复制**到输出目录：`待处理/`（问题包裹）、`正常/`（每个 TrackingId 一份带
  `Exit Confirmed` 水印的 PDF，多份取时间戳最新）、`Export statement - <输出目录名>.xlsx`（复制模板，
  只填「无水印需要POE声明-VP」，Sheet2 不动）。输出目录已存在则拒绝，不覆盖。
- **问题包裹 = declaration 里 TrackingId 只出现 1 次**；脚本同时解每份 PDF 内容流查水印，要求两者完全一致。
  识别水印不靠文件名：2026-10 批水印件恒为按时间戳第 3 份、同单最大，但这只是规律，「最大」只作交叉核对。
- **任一异常整批不出**（退出码 2）：缺 declaration / 列名不同 / 与磁盘对不上、两套判定不一致、
  问题包裹 > 3%（往批 1.0%、0.38%）、问题包裹 SAD 多于 1 个 Artikelen、字段缺失或格式异常。
- 字段以 `pdftotext -layout` 为主、PDF 内容流坐标为独立交叉核对，两者必须相同；金额 / 重量照抄德式逗号、以文本写入。
  `verify` 子命令用上一批成品逐格回归，PDF 版式可能变了时先跑。
- 依赖只有 `openpyxl` + 系统 `pdftotext`（Mac `brew install poppler`；Windows Git 自带）。不进 requirements。

## 天猫退货入库（ECMS 退货包裹 → 一次点货）

`return_intake/return_intake.py`（ISSUES [退货入库] A，2026-11-27；B 离线 + credit + GUI，2026-12-07）+ `return_intake/return_scan*.py`
（[退货入库] C 扫码点货，2026-12-19）。天猫 ECMS 退回来的包裹要核对（LP 单号对不对、产品和订单一致吗）再重新入库，
入库时还要录批次 / MHD，并给天猫开一张退款 credit。目标是**货只点一次**。跑法见
[运行指令 · 二十二](启动说明/运行指令.md)；同事用 VOTool「退货入库」标签页；Claude 侧流程见 `.claude/skills/退货入库/SKILL.md`。

**全程不连 Odoo**（同事电脑没有 key）：产品、数量、单价都取自天猫导出（与 Odoo 销售单逐行一致，12-06 实查）；
套件 → 基础品用 `套件对照表.csv`（`vo_orders/export_kits.py` 导出，VOTool 面单同一份；找仓库根 / `output/` / 程序旁，`--kits` 可指定）；
退货 PO / credit 的供应商、财政位置、日记账、科目、税的 Odoo id 来自以往退货单，写死在脚本里。

```
VoAbnormalOrderExport ─①─> 汇总N.xlsx（含隐藏应收清单）+ 汇总N_Credit导入.xlsx
汇总N.xlsx ─②扫码点货─> 差异清单_汇总N.xlsx + 汇总N_PO导入.xlsx ─Odoo 导入确认─> 入库单导出 ─同一窗口─> Lot_Import + Lot_Check
```

1. **`sheet`**：`VoAbnormalOrderExport*.xlsx`（天猫「异常拦截」按退货申请批次导出的订单明细，一行一个订单产品；可多份，同一 `大包号` 并为一批，批间按 `记录创建时间` 升序编号，起始号 `--start` 由用户给；旧的 `VoAbnormalBatchExport` 不再支持）
   → `汇总N.xlsx`（SCP / LP / SKU / 品名 / 数量；另有隐藏页 `_应收` + `_meta`：每个包裹应有的产品，点货口径——单组件套件写成基础品 × 系数，PZN 取 SKU 里的 7–8 位数字，品名是天猫标题。扫码点货读它）
   + `汇总N_Credit导入.xlsx`（account.move 导入，新建草稿 `out_refund`：客户同退货 PO、Customer Invoices、财政位置 Nicht-EU、
   Payment Reference `汇总N ECMS退货包裹 DD.MM.YYYY M单`、Terms 列本批 SCP；行 = **订单原 SKU × 订单数量**（套件不拆），
   单价 = 订单金额 ÷ 数量，税 Steuerfreie Ausfuhr、科目 8120，行描述由 Odoo 按产品生成；与点货结果无关。另有「核对」页逐行比订单金额，除不尽 / 与商品单价不同标 ⚠）。
   `--with-sheet`（VOTool 后备区勾「① 时同时出 Excel 点货表」）另出 `点货表_汇总N.xlsx`，见下面「后备」。
2. **扫码点货**（`return_scan.py` + `return_scan_gui.py`；VOTool「② 扫码点货」，选 `汇总N.xlsx`，跑完 ① 自动填好）：
   - **扫面单 LP 码 → 左边列出这一包应有的产品**（不在本批 → 红字放一边）；扫下一个 LP 即算上一包点完，上一包没录的产品按**少收**（实收 0）。扫过的包可以再扫回来接着点；误扫且还没录货的包可「误扫这包，撤回」。
   - 扫产品 PZN 一维码 / 处方药二维码 → 录批次 / MHD / 数量（= 可售件数）。录入规则、二维码自动填批次 / MHD、同一盒防重扫、键盘布局提醒、触屏软键盘 + 居中录入画面、改 / 删 / 撤销，**全部和入库批次扫码录入同一套**（代码在 `common/scancode.py`、`common/scan_session.py`、`common/scan_tk.py`）。
   - 「不可售…」记破损 / 拆封 / 过期件数（不录批次、不入库，进差异清单）；「包装无批次」记件数；「备注…」抄到差异清单。
   - 包里没有的 PZN → 问「记为多出产品？」：本批别的包有它就用那个 SKU，否则在本地（本批应收 + 套件对照表）认唯一 SKU，认不出让人填 SKU。
   - 每一步原子存盘 + 只追加的操作记录（exe 旁 `退货扫码进度/`；源码 `output/return_scan/`，按汇总号 + 大包号 + 应收清单认），重开同一张汇总表问接着点还是重新开始；60 天没动的进度自动删。**扫码、出 PO、出批次都在仓库同一台 Windows 上做**（批次只在这台的进度文件里，用户 12-19 定）。
3. **「出 PO + 差异清单」**（窗口顶栏）：**没扫过的 LP = 整包未到**，出表前列出来要人确认一次。
   → `差异清单_汇总N.xlsx`（包裹未到 / 少收 / 多收 / 多出产品 / 不可售 / 备注）
   + `汇总N_PO导入.xlsx`：**按实收可售件数**（实收 − 不可售）新建退货 PO——供应商同以往退货 PO、
   财政位置 Nicht-EU、Vendor Reference `汇总N   M单ECMS退货包裹YYYY年MM月DD日`、单价 0、产品按 SKU 文本认、**不写税**（Odoo 按财政位置自动带出 19%/7% Einfuhrumsatzsteuer，2026-12-06 实测）、同产品合并一行、技术名表头无 `id` 列（导入即新建）。可多次出（文件名不覆盖）。
4. 用户在 Odoo 导入、确认 PO，用入库批次录入那张导出模板导出入库单。
5. **「出批次导入表…」**（同一窗口，选入库单导出）→ `Lot_Import_*.xlsx` + `Lot_Check_*.xlsx`（复用 `lot_entry` 的校验和导入格式；同产品同批次跨包合并；核对清单位置写 LP）。

**后备：Excel 点货表手填**（扫码枪坏了时；VOTool 勾「扫码枪坏了？显示 Excel 点货表手填」）：`sheet --with-sheet` 出 `点货表_汇总N.xlsx`（一个产品一行、按 LP 排）
→ 仓库在电脑上填：每行勾「到」或「未到」（填 1 显示 ✓，Excel 365 可把两列转成复选框）；勾「到」件数和应收一样就不填实收，不一样才填；整包没到就该包每行勾「未到」；另填不可售、批次、MHD；第二个批次插行续写；多出的产品插行填 PZN（或 SKU）
→ **`po`** 读回点货表出同样的差异清单 + PO 导入表（多出产品只填了 PZN 的，在本地找唯一 SKU，找不到让仓库填 SKU）
→ **`lot`**：入库单导出 + 点货表 → Lot_Import + Lot_Check。两条路的产出同一格式、同一口径（`po_files` / `lot_files` 共用）。

**护栏（退出码 2 / 窗口里报错，不出任何文件）**：导出里同一 SCP + SKU 出现两次、一单拆在两个大包；入库单与扫码点货 / 点货表的产品或件数对不上。
扫码时当场拦：批次格式不对、MHD 认不出 / 已过期 / 超 10 年、同一盒二维码扫两次、同批次 MHD 不一致。
Excel 后备另有：同一张点货表给了两份；点货表有行没勾「到 / 未到」也没填实收、两个都勾、勾了未到又填实收、不可售 > 实收、多批次缺实收或批次、批次格式不对、MHD 认不出 / 已过期 / 超 10 年 / 有 MHD 没批次、多出产品的 PZN 在本地认不出唯一 SKU。
退出码 1：找不到套件对照表、导出缺列 / 是旧 Batch 导出 / 没有大包号或批次号、起始号不是正整数、离线版之前的旧点货表、扫码点货选的不是新版汇总表。
只 ⚠ 提醒：`异常拦截状态` 不是 `已出库`（包裹可能还没到仓）；SKU 名字像套件但对照表里没有（对照表过期）；credit 除不尽 / 单价不一致。
**离线后不再检查**（Odoo 导入时才会报）：汇总号已被占用、产品已归档 / 非库存品、SKU 在 Odoo 不存在、多组件套件（对照表里没有）。

## 采购对账（算法就绪，待验证）

采购在一张 PO 里记订购需求，财务按每批实收另建 PO，于是采购单永远显示原始订购量、看不出还缺什么。
`po_reconcile` 比对两边算出未到货量，并可回写采购 PO。详见 [po_reconcile/README.md](po_reconcile/README.md)。

它依赖两条前提（财务单每件都是对这张采购单的交付；采购单是订购的完整记录）。
一旦出现「财务单已收 > 订购量」说明前提被破，脚本**拒绝生成回写导入表并以退出码 2 中止**——
负的未到量在满足前提的数据上不可能发生，此时回写只会把错误写进 ERP。

## B2B 可用库存（每天，`b2b_stock/b2b_stock.py`）

ISSUES `[B2B可用] A`（2026-11-15）。Odoo 的 Available Quantity = Quantity − Reserved，而预留是**先到先得、全自动**的
（确认 SO 时、入库确认的同一事务里、每天 OdooBot 定时任务），没付款的批发单也照样占着货；SO 上的客户是开票主体，
销售看不出是哪位客户。这张表把占用按付款状态拆开，并带上销售维护的客户别称。Odoo 对脚本**只读**，不改任何配置。

```bash
python3 b2b_stock/b2b_stock.py              # → output/YYYYMMDD/B2B可用库存-YYYYMMDD.xlsx（config.py 配了 B2B_STOCK_OUTDIR 就写那里）
```

**定时跑在 Windows 上**（销售和仓库在那边看）：根目录 `B2B-Stock-Windows.bat`——双击 = 立即跑一次；`B2B-Stock-Windows.bat install` = 注册任务计划程序（周一至周五 09:00，排在天猫 08:00 批量确认之后；机器当时没开会在开机后补跑一次）；`uninstall` 删除。前提：Windows 上装好 Python、`config.py` 配好 `ODOO`（只读 key）和 `ODOO_EXCLUDE_VENDORS`、能连上 Odoo。日志追加到 `output\odoo_api.log`。

业务约定（销售维护）：确认到账后在 SO 上打标签 **`可以打包`**；客户别称也打成标签（SO 上除 `可以打包` 以外的标签都当别称）。
不用 Customer Reference 记别称：它会复制到发票 `ref`，并打印在报价单、发票 PDF 上。

口径：
- 在手与预留取 `WH/Stock`（含子库位）的 quant，与 Odoo 界面上的 Quantity / Available 同源。
- **硬占用** = 天猫单（SO 号 VO/GW 开头）预留 + 已付款 B2B 单预留 + 非 SO 来源的出库预留；**软占用** = 未付款 B2B 单预留；
  **报价意向** = 近 90 天（`--quote-days`）创建、未确认的报价单需求，组合装按 phantom BoM 折回基础品，只显示、不扣。
- 两列可用：`Odoo可用` = 在手 − 全部预留；`可用(按已付款)` = 在手 − 硬占用。
- Odoo 预留账不一致（出库单上的预留 ≠ quant 上的预留）、在手为负，逐品写进 `备注`，不替它抹平。

| Sheet | 内容 |
|---|---|
| `产品可用` | 一品一行，有 B2B 占用或报价意向的排前：SKU / 产品 / 在手 / Odoo可用 / 可用(按已付款) / 天猫预留 / 已付款预留 / 未付款预留 / 其他出库预留 / 报价意向 / 在途 / B2B占用明细（`SO · 已付款/未付款 · 数量 · 销售员 · 别称`，没别称就不写）/ 报价明细（同格式，状态为「报价中」） / 备注 |
| `按SO` | 每张 B2B 单 × 产品一行（已确认单的未完成出库 + 近期报价单；天猫与非 SO 出库不进），**按 SO 列一筛看整单**：SO / 别称 / 销售员 / 付款（标签 `可以打包`：已付款/未付款）/ 发票付款（Odoo 客户发票：已付 / 未付 / 部分（x/y 张已付）/ 未开票；`in_payment` 算已付）/ 单据（已确认 / 报价单）/ 本单货齐 / SKU / 产品 / 待出库 / 已预留 / 缺口 / 在手 / Odoo可用 / 可用(按已付款) / 在途 / 出库单。产品级几列与 `产品可用` 同值。ISSUES `[B2B可用] B` |
| `待打包` | 带 `可以打包` 的单逐行：状态（货齐可打包 / 等货 / 需先确认 SO）/ SO / 别称 / 销售员 / SKU / 产品 / 需求 / 已预留 / 缺口 / 本单货齐 / 出库单 |
| `冲突` | 已付款单缺货时：同品有空闲库存没预留上（点 Check Availability）、或被未付款单预留着（人工 Unreserve 后再 Check Availability）|

## 备货汇总（每周三，`restock/restock.py` + `quote_fill.py`）

ISSUES `[备货提醒] A`（2026-11-08）。每周三固定出一张备货汇总，每条提醒自带现成方案：
**建议数量、供应商、上次采购价**。Odoo 对脚本**只读**：询价单由 Anna 在 Odoo 建好导出，
脚本补行写数，Anna 核对后手动导入——ERP 数据不干净，写权限会增加复杂度且责任难界定。

```bash
python3 restock/restock.py                          # → output/YYYYMMDD/备货汇总-YYYYMMDD.xlsx
python3 restock/quote_fill.py <空询价单.xlsx>       # → output/YYYYMMDD/<PO号>_询价单回填.xlsx
```

口径（逐条与用户对齐）：
- **销量只算 VO / GW 开头的零售单**（`=like` 前缀匹配），SW / S0 批量单不算。
- **组合装按 phantom BoM 折回基础品**（套件卖 1 件 = 组件 × BoM 数量）。2026-11-08 实测套件占零售件数 22%；
  有后缀却没 BoM 的品不按后缀猜，列进「待核」。
- 近 12 周（跨 13 个自然周）里 **≥6 周有销量**才进汇总；偶发长尾一律不进。实测 241 品占零售件数 90%。
- **建议数量 = ⌈备货基数 × 备货周数 − 在手 − 在途⌉**。扣在途（近 60 天内创建的入库），否则会重订路上的货。
  备货基数（`[备货提醒] B`，2026-11-08 首张表需补 173/241 偏高后改）：
  - 默认 **近 4 周周均 × 1.2**（最初用 12 周峰值周，峰值/周均中位 3.3×，被否）；
  - 近 7 天 < 12 周周均的 50% → **近期下降**，基数 = 近 4 周周均；**不看在手**——在手 0 ≠ 断货
    （天猫链接靠虚拟库存在线、有单 48h 内采购发出），零销多因下架；
  - 近 4 周周均 < 3 件 → **低量·有单再补**，建议 0。
  改后实测：需补 61 品 / 1,014 件（原 173 / 3,497）；低量 121、默认 91、近期下降 29。
- **备货周数按采购形态**：近 12 个月里单张 PO >100 件的大单量占采购总量 ≥50% → 大批量（直接对厂家 /
  wholesaler）**3 周**；其余 **1 周**。单张 >5000 件疑录错，不参与分档、列进「待核」。
- 供应商：主列**最近一次**供应商 + 去税净价，并列**最低净价**那家。近 12 个月只出现过一家供应商的 →
  **询价单供应商**（走 Odoo 询价单；其余产品在 A3000 比价下单，现阶段只看汇总表）。
- **询价单放宽**（`[备货提醒] D`，2026-11-12）：另算近 `--low-months`（3）个月**最低净价那家**（并列则空）。
  本周需补的品若近期最低价是某家，也进那家的询价单，**对所有供应商通用**；单价用**该家窗口内最近一次净价**，
  不用最低那笔（避开一次性低价：LaRochePosay_02205479 近 3 月最低价是 10-13 一笔异常低价）。
  首跑：Bären 询价单 1 → 13 行；能出询价单的供应商 8 → 11 家，62 个需补品覆盖 61 个。

| 产出 | 内容 |
|---|---|
| `备货汇总-YYYYMMDD.xlsx` · `备货汇总` | 常销品一行一品，需补的在前（按可撑周数升序）：档位 / SKU / 产品 / **建议数量** / 基数口径 / 在手 / 在途 / 备货基数/周 / 备货周数 / 可撑周数 / 近7天 / 近4周周均 / 12周周均 / 峰值周销量 / 趋势 / 有销周数 / 12周销量 / **询价单供应商** / 最近一次供应商·净价·日期 / 最低价供应商·净价 / 近期最低价供应商·近期最低净价·近期该家最近净价 / 供应商数 / 采购单数 / 大单量占比 / [缺货罚款EUR] / 备注 / 产品ID |
| 同上 · `询价单供应商` | 能出询价单的供应商每家一行：独家常销品数 / 本周需补品数 / 其中近期最低价 / 建议数量合计 / 需补 SKU |
| 同上 · `待核` | 疑录错大单 / 有后缀无 BoM / 常销无采购记录 |
| `<PO号>_询价单回填.xlsx` | 模板列序照抄，补该家本周需补的行（独家 + 近期最低价）：产品外部 ID / 数量 / 净价（独家品 = 上次价，近期最低价品 = 该家近期最近价）/ 7%·19% 进项税；终端核对表多一列「来源」 |

旧「库存周报」的三张附表不再出：安全库存 A/B 不一致（补货规则基本没在用）、安全库存待配清单
（Safety Stock 是静态值，没人维护就过时；动态维护另立 `[安全库存] A`）、缺货违规风险清单（改成主表
`--violations` 时才有的一列）。

## 库存周报（`odoo_api/stock_report.py`，**已搁置**，由上一节备货汇总取代）

**这条流水线的目标（2026-08-23 明确）：让库存合理化以降低天猫端违规订单，
至少不能因为库存问题挨罚。** 此前报表按销量排名、按安全库存算缺口，从未与实际罚款挂钩
——等于在猜哪里要紧。接入天猫「供应商违规数据」导出（`--violations`）后，优先级由真实罚款决定。

**需求是尖峰型的，均值口径正好在最要紧的时刻失真**（2026-08-23 实测，6 月至今 12 周，
样本 = 有销周数 ≥3 且 ≥20 件的 170 个 SKU）：峰值周/周均**中位数 2.38×**，76% 的 SKU ≥2×。
更要命的是——**86 个 SKU 按周均看「能撑 ≥2 周」，其中 30 个按峰值看连一个高峰周都接不住**，
而罚款恰恰发生在峰值那一周。故报表除周均外还算 `峰值周销量`/`峰值倍数`/`可撑峰值周数`/`峰值缺口`。
窗口默认 **12 周**：4 周是 2026-08-01 为「均值推算安全库存」定的口径（仍成立），
但峰值识别需要更长窗口，4 个数据点看不出尖峰。

处罚之后销量会塌：6 月以来被罚 SKU 罚后 4 周均销量**中位 −56.9%**，对照组 −7.5%。
**⚠ 相关非因果**——缺货本身就压销量，分不清是流量惩罚还是货没补上，只用于说明代价量级。

**归因口径最终定为 `narrow`**：「晚于应发货时间」**不算**缺货类。曾试过放宽（实际操作中它大部分
确由缺货导致），实测后否决——归因面会从 15% 扩到 **95.5%** 的单数，「是不是库存问题」这个筛子
几乎不再筛任何东西，分类退化成同义反复。**分类的价值在于能排除。** `--stock-violation-mode wide` 可对比。

**派生指标一律以在手库存为分子**（`预测库存`/`预测缺口` 已移除）：预测会掺进虚拟库存，
且天猫的处罚触发于"此刻能不能发货"。但这是双向取舍——预测 = 在手 + 在途 − 待出，
在途虚高、待出压低，实测 170 个样本里 **94 个在手 > 预测**，换口径后接不住峰值的 SKU
从 111 减到 **86**。被放过的 25 个里有真风险（`Femibion_15199958` 在手 128 但已预留 108，
实际可接新单仅 20，峰值周要 124）。故给了 `--stock-basis available`（在手−已预留）可切换。

**补货优先级看近期是否还在卖，但有个会反噬的陷阱**：近两周零销的 511 个 SKU 里 **201 个在手为 0**
——零销可能正是缺货造成的。天真地「零销即降级」等于让缺货自我强化（卖光→没销量→判定不重要
→不补货→继续缺货）。故分五档，`3-待观察`（零销且无货）**不降级**。新品用 `sale.report` 的
`date:min` 识别，**不能用 `product.product.create_date`**（实测有销量的 969 个 SKU 全部建档 >90 天）。

首次实测（8647 条处罚，7557 条能归到 SKU，2026-01 ~ 08）：**缺货类违规占 14.3% 的单数
但占 54.7% 的罚款**，单均是其它类型的 5 倍；单均最贵的两个类型都是缺货类。
**缺货类涉及 529 个 SKU，其中 449 个（86%）至今没配安全库存**，合计 2,294 EUR / 754 单
——安全库存配在哪，跟罚款实际发生在哪，是脱节的。新产出 `缺货违规风险清单.csv` 就是接上它。

上面三条回写吃的是**手工导出**的 Excel。周频跑一次，每次都要人进 ERP 点导出、
还得记住筛选条件。`odoo_api/` 把这一步换成 XML-RPC 拉数：销量（`sale.report`，
默认近 4 周）× 在手库存（`stock.quant`，内部库位汇总）× 安全库存（**两路并列**）
合成一张周报。**2026-11-08 起搁置**，launchd 改为每周三跑 `restock.py`（上一节）。详见 [odoo_api/README.md](odoo_api/README.md)。

**只读。** 本层不写 ERP——`Safety Stock` 回写继续走人工导入表，保留人工过目、出错能中断
（沿用 SPEC「第二档 Odoo API 暂不自动化」的判断，本次只放开读）。写方法在客户端就被拦下，
不指望服务端权限兜底。

**安全库存两路并列是刻意的**：A = 产品主数据上的自定义 `Safety Stock` 字段
（`sales_insight` 回写；补货预判清单 2026-11-08 起不再读它），B = `stock.warehouse.orderpoint.product_min_qty`
（Odoo 标准补货规则，须滤掉 `trigger=manual` 的临时建议——该字段 Odoo 14 就有，2026-08-23 实测 5 条里 4 条正是 manual）。**2026-08-23 首测已给出答案：A 侧 152 个、B 侧 1 个，补货规则基本没在用**，所以「不一致」只报真冲突（都有但不等 / 只有 B），「只有 A」是常态、只报计数——所以并列成两列 + 单出一张
`安全库存不一致.csv`，先看清楚再谈以谁为准。缺口暂按 A 算，A 空退回 B。

**不引入新依赖**：`xmlrpc.client` 是标准库，pandas/openpyxl 已在最小集里。
凭据走 `config.py` 的 `ODOO = {...}` 或环境变量，用 **API Key** 不用登录密码。
脚本账号只需 Sales 与 Inventory 的读权限，**不需要 Administration/Settings，不需要 Studio**。

## 环境

Python + pandas + openpyxl。

## 进度

- [x] git init + .gitignore（保护真实数据）
- [x] 确认各输入文件字段结构
- [x] 步骤4 合并/筛选（`build_excel.py`：拣货表 + 面单 + 无货勾选0/1 + 序号）
- [x] **步骤4 分流**：发货范围由完整天猫导出二段式(`履约∈{新订单,商家已接单} ∧ 面单=已完成`)推出，`classify4` 再分流 取消/无运单/已补运单/发货；拣货面单**剔除无运单+取消**。stage1/stage2 同源。GUI 输入 ERP(多选)+完整天猫导出(必选，唯一天猫输入)。
- [x] **新订单获单清单**（缺口补全）：`履约单状态=新订单` ∩ ERP → 系统履约单号，桥接「确认 order」与「天猫批量获单」两个手工步。两店同批合并一份（2026-08-29）。
- [x] **回传ERP销售上传表**（三合一）：取消/无运单/已补运单三类 Terms 写回合并**一张**（替代原 取消单/无运单清单 两文件）。两店同批也合并成一份（2026-08-29）。
- [x] 第二阶段 B/C/D（`stage2.py`）；无货入口改**直接取有货(0)**，多品全0才发、未确认报警，消除「漏返回默认全发」。
- [x] ~~缺货记录（明细按SKU合并 + SKU汇总，回连ERP增强库存/条码/货位）~~ → **已从阶段二移除**，未来单独成一个阶段（无货清单 × 库存 ERP 筛查），代码休眠保留
- [x] 步骤9 文件命名 + 打印格式
- [x] E 出库单（`stage2.build_E`）：stock picking 过滤+统一发货日期，**合并一张不分店**（2026-08-15 由拆 VO/GW 改），回传 Odoo 标记出库。
- [x] **取消出库单**（`stage2.build_cancel`，与 build_E 共享 `build_picking_writeback` 原语）：过滤取消订单 picking，Tracking Reference 写 `订单取消`、不写 Carrier/ID、合并一张 → ERP 批量取消。阶段一播种取消清单 + 人工补后到的 + 阶段二生成；可仅取消模式单独补跑。
- [x] **货代合并发货表**（`stage2.build_forwarder`）：N 份发货表去重 → `IHTCTGMBH+IH{日期}+{单数}.xlsx`，唯一跨店产出；**同时出第二份「天猫回执」**（发货单号后15位合并去重，上传天猫）。
- [x] GUI(`gui.py`) + Windows exe 打包：办公室员工双击使用；含「④ 货代合并」入口。
- [x] **先核对再发货**：采用护栏（发货集合反查完整天猫真实状态报警），替代原「昨日发货 VO Tracking 去重」方案——覆盖面更大。
- [x] **当日处理单数 + 按面单生成时间排序**（`build_excel.order_by_label_time`，ISSUES [拣货面单] N）：VOTool 阶段一 VO / GW 两个单数框（CLI `--limit-vo` / `--limit-gw`），按面单生成时间取最早的 N 单进 拣货表+面单 / 扫码清单 / LP清单，其余产出全量；面单排列改为面单生成时间从晚到早。
- [x] **面单按 SKU 聚合 + 分隔页**（`build_excel.order_by_sku` + `sort_labels.render_separators`，ISSUES [拣货面单] O）：2026-11-24 转正为默认，VOTool 阶段一固定用它（ISSUES [拣货面单] R；CLI `--face-order time` 可回到老排列），选单照旧，面单按货成组（套件归基础品、总件数多的先打包、组内多件单在前且按面单生成时间、多品订单最后，ISSUES [拣货面单] Q）；隐藏 sheet `分隔页` → 面单排序在运单 ≥3 张的 SKU 组下面插分隔页（ISSUES [拣货面单] P；要 reportlab（已进 requirements.txt 与 VOTool.exe）+ 中文字体）。
- [x] **直邮拣货表+面单 + 标签重排**（`direct_ship/pick_sheet.py` / `label_sort.py`，erp-private#9）：版式照天猫；两边共用的 PDF 重排部分在 `common/label_pdf.py`，图片标签的一维码由 `direct_ship/code128.py` 读。
- [x] **LP 清单**（`build_excel.build_lp_text` / `_write_lplist`，ISSUES [拣货面单] M）：阶段一每店多出 `…LP清单.txt`，取自 `build_scanlist`（与扫码清单同源同批），每 100 个一段（天猫一次下载上限），供操作员复制去天猫下载面单，再走面单排序。
- [ ] **入库批次扫码录入**（`lot_entry/lot_scan.py` + `lot_scan_gui.py`，ISSUES [入库批次] R11，2026-12-18）：VOTool「入库批次」页「扫码录入」→ 选供应商 → 扫 PZN 条码 → 录批次 / MHD / 数量（累加、多批次、改、删、撤销）→ 直接出 Lot_Import + Lot_Check（调 `build_import`，与走录入表同格式，单测逐格对过）；每步原子存盘 + 操作记录，重开同一份导出可续录。Mac 上无头驱动通过；**待 Windows 重打 VOTool.exe、扫码枪实扫、真导一次**。二期 DataMatrix（R15，2026-12-18）：扫处方药二维码自动填批次 / MHD、停在数量格；DS2208 扫二维码不带回车，靠停顿 0.3 秒结束；同一盒按序列号拦重复；模拟按键通过，**待仓库真枪实扫**。
- [ ] **天猫退货扫码点货**（`return_intake/return_scan*.py`，ISSUES [退货入库] C，2026-12-19）：不填点货表——扫面单 LP → 扫产品录批次 / MHD / 数量、不可售、多出产品 → 窗口里直接出差异清单 + PO 导入表，PO 确认后同一窗口出批次导入表；扫码录入界面与入库批次共用（`common/scancode.py` / `scan_session.py` / `scan_tk.py`，`lot_scan` 原名转发）；Excel 点货表留作后备（`sheet --with-sheet`）。单测 + Mac 无头驱动（窗口 + VOTool）通过；**待 Windows 重打 VOTool.exe、仓库真枪点一批、Odoo 真导一次**。
- [ ] **天猫退货入库**（`return_intake/`，ISSUES [退货入库] A / B）：sheet / po 已用 汇总138 真实数据核对（汇总表、PO 与手工版逐格一致）；12-07 改为离线 + Credit 导入表 + VOTool 标签页，Credit 导入已在 Odoo 实测通过（税率正确），新 PO 表头待实测；仓库实填点货表与 lot 一步待实测。
- [x] **套件对照表离线**（`vo_orders/export_kits.py` + `safety_dynamic.load_kits` / `build_excel.load_kit_map`，ISSUES [拣货面单] S）：程序旁有 `套件对照表.csv` 就只用它、不连 Odoo；没有才连 Odoo。
- [x] **面单排序**（`vo_orders/sort_labels.py` + VOTool「面单排序」页，ISSUES [拣货面单] L）：天猫下载的面单 PDF（每份 ≤100 页）按每页 LP 号对上拣货表+面单「面单」sheet 的 `VO Tracking No`，重排合并成一份；某页无 LP/多 LP、同单两页、同一 PDF 选两次、缺单、多单任一出现就整份不出（CLI 退出码 2，GUI 弹窗 + 日志列全）。依赖 `pypdfium2`（进主 requirements）。
- [x] **运单扫码回流**（选用，替代纸质勾选+手工转录）：阶段一 `build_excel.py` 产 `YYYY年MM月DD日{店}{n}单 扫码清单.csv`（订单级白名单，与拣货表+面单同源）；单文件 `扫码/扫码回流.html` 零安装扫 LP 校验四态（首次绿+确认音 / 重复红拒 / 名单外黄屏记录 / 非 LP 红拒），多店清单可一起载入，声音为主、红态挂到下次成功、持久化三层降级（localStorage→IndexedDB→仅内存，顶栏常驻标识）+ 白名单入库**刷新自动恢复**（红色「清空」键彻底清空白名单+存档，作载错清单的换清单逃生口）+ 30 天自动清理，导出**单个 zip**（内含 `有货清单{店}{n}单.csv` + `未知来源运单{n}单.csv`，规避 Chrome 多文件拦截，解压后投）；`stage2.load_shipped_map` 加 `_read_tables` 兼容 `.csv` 投「有货订单清单」入口。走单号集合绕开留空报警；上线须以收工计数对账替代失效护栏。
- [x] **扫码挑包裹**（`扫码/pick_out.py` + 模板 `pick_out.html`，2026-12-28）：待拣出表 + 整批发货表 → `output/YYYYMMDD/扫码挑包裹_<客户>_YYYYMMDD.html`；数据对不上不出网页（退出码 2）。单测 16 条；网页行为在内置浏览器实测。
- [x] **订货辅助工具**（`reorder_helper.py` + 全英文 `reorder_gui.py`）：需求清单 × purchase order → 一行一品订货决策表；PZN 按模式抽取（支持销售分析 `[前缀_PZN]` 嵌入 + 金额列不误判 + 无 PZN 报错护栏）；选填 product.product 主数据富化干净身份字段（PZN/Name/Barcode/Internal Reference/库存），双键索引桥接 PZN 更新错位；连接键 Product ID 优先（数字/External ID 归一互通）+ 逐行回退 PZN，绕开官方 PZN 空白/脏值。启动器 `Reorder-Windows.bat`/`Reorder-Mac.command` + 打包 `build_reorder_exe.bat`。
- [x] **重构：按流水线拆目录**（`vo_orders/` / `reorder/` / `packing_list/`）+ 抽最小 `common/`（`xlsx` 排版 / `vendor` 供应商简称 / `po` 采购画像 / `remark` Supply Remark 分段）。
- [x] **出口箱单**（`packing_list/packing_list.py`）：SO 行明细 → Packing List 半成品，机器可知的列填好、现场才知道的留空，`Quantity total` 预填 SO 订购量 + P 列 `=箱规×箱数` 对拍、J5 写 SO 号（2026-08-29）；接进 VO 拉单 GUI「箱单」标签页（同批下架了京东标签页，`jd_export.py` 2026-12-13 已删除，ISSUES [整理] B）。
  - 2026-10-16：也吃出库单 `stock.picking` 详细操作导出（按表头自动认），批次号 / 保质期（`MM.YYYY`）由 ERP 预留批次带出、一个批次一行；SO 读法产出逐格不变。
  - 2026-10-16：出库单改用「箱单」导出模板（`Stock Moves` 往下导）：数量取 `Demand`，没预留的 SO 行不再漏，预留 ≠ 订购标黄；S04097+4098 十个产品数量与仓库成品箱单逐个相等。
  - 2026-11-18：`--so` 直连 Odoo（只读）出箱单，并按箱规主数据预估箱号 / 拼托（≤160cm）/ 毛重 / 体积重，文件名带 `(预估)`；只 CLI（ISSUES [箱单] E）。单测 10。
- [x] **销售分析 + 安全库存**（`sales_insight/`）：销量排名 + 安全库存提醒 + `Safety Stock` 回写 ERP，吃按周分组导出（周数自动）；候选值表可直接导入；`--test-sku` 试水时**同时出全量**；试水报错逐级判定说清缺哪一环。~~回写的 `Safety Stock` 被阶段一「补货预判清单」读走~~——2026-11-08 起补货预判清单改用 Odoo 现拉的动态安全库存、不再读该字段（ISSUES 安全库存 A）。
- [x] **补货预判清单 动态安全库存 + 套件并入基础品**（`vo_orders/safety_dynamic.py`，2026-11-08，ISSUES 安全库存 A）：ERP 静态 `Safety Stock` 不再读；出表时 Odoo 只读现拉 12 周 VO/GW 零售周均（BoM 折算），安全库存 = 周均 × 2、周均 < 10 不设；组合装并进基础品一行（今日需求按 BoM 系数、在手取基础品、`含套件` 列注明；Barcode / Name / Picking Name / FS / Supply Remark 也取基础品自己的，当天只有套件订单也不会空，2026-12-10 ISSUES 补货预判 F）；拉不到则降级。单测 7。
- [x] **安全库存直写**（`sales_insight/safety_writeback.py`，2026-09-22）：运营的表 + 产品主数据 → `Safety Stock` 回写表，**不需要销售数据**；以安全库存表为 SKU 全集（`sales_insight` 是以销售导出为全集，表里有、导出里没有的会被丢掉）。**不写 `Supply Remark`**——源表没有备注列，列整个不出现 Odoo 就不碰该字段。四条「宁可报错也不出表」：值为 0/空/负数/小数、源表重复 SKU、产品主数据同 SKU 多行、值列命中多个口径。构造数据测试 28 项。
- [x] **FS 回写**（`vo_orders/fs_writeback.py`）：采购画像 → 供应商**代号**写回产品主数据 `FS`；`--sample N` 按覆盖面挑试水样本；人写的采购判断整行跳过；滤掉测试单与费用类 SKU；**只写 FS，不碰 `Supply Remark`**（那字段属于运营）。
- [x] **ERP 回写 GUI**（`sales_insight/erp_writeback_gui.py`）：销售分析 / 安全库存直写 / FS 回写三页，个人月频维护用。**与 VOTool 刻意分开**——同事界面里没有任何 ERP 回写入口就不会误触（2026-07-08 决定，2026-08-01 复核维持）；只在 Mac 跑源码，不打包 exe。
- [x] **前两条回写首次真正导入 ERP 并反向复核**（2026-08-02）：FS 1569/1569 一致；人写值与费用类 SKU 两道保护实证生效；`Supply Remark` 重跑替换而非堆叠、人写原文保住。产品主数据导出条件由此写死为**只勾 `can be sold`**。
- [x] **采购数量+频次**（`po_frequency/po_frequency.py`）：单一供应商 purchase.order 行式导出 → `Summary`（每产品：采购频次/总量/均·最·大 per purchase/首末采购/跨度/平均间隔）+ `Details` 两 sheet 英文表头；`--vendor` 子串过滤、`--out` 可覆盖默认落位。复用 `common/po` 归一 + `common/xlsx` 排版（Details 上万行走轻量表头样式，27s→3.3s）。纯数量+频次、不掺结论/分析列。
- [x] **SKU 归一统一**（`common/po._po_base_sku`）：口径统一为 `([xX]\d+|\*\d+|_VO|_GW)+$`，全仓一套；修掉 `x2_GW` 组合后缀旧规则脱不掉的漏匹配；三调用方（po_frequency / 补货预判 / FS 回写）对称受益。
- [x] **储位标签生成**（`labels/make_labels.py`）：储位编码 → 每码一页「QR + 人眼可读文字」标签 PDF，尺寸驱动、几何全部吸附打印头点阵（得力 DL720C 40×20mm@203dpi），QR 版本锁定 + 模块边长硬下限校验（低于扫描枪规格直接拒绝），可选退化回测 `--verify` 与 1-bit PNG `--png`。输入吃 Excel（默认 `储位编码` 列，`-c` 可改）或 txt（每行一个），去重保序；产出落 `output/labels/`（`储位标签_QR.pdf` + `储位编码.csv`）。依赖不在主 requirements 里，按需 `pip install -r requirements-labels.txt`。UTF-8 控制台兜底免去 Windows cp1252 崩溃。打印须选「实际大小 / 100%」，否则模块宽被缩放。早期 Code128 三变体版 `make_bin_labels.py` **已删除**（2026-08-15）：其 QR 变体是本脚本的劣化版（模块 0.375mm、位置不吸附点阵、无版本锁定/下限校验、文字按 7 位硬切），独有的 Code128 与 20×40 竖版现场未采用；将来若要，做成本脚本的开关复用同一套点阵吸附与校验，不再另起脚本。
- [x] **Code128 条码贴纸**（`labels/make_labels.py --code128`，2026-10-26，ISSUES [标签] L1）：照上条约定做成开关而非新脚本。位置参数可多个，**已存在的文件**照旧读（txt / Excel + `-c`），**否则当字面编码**（形如 `.txt/.csv/.xlsx` 但不存在的直接报错，防打错路径被印成条码）。reportlab 自带 Code128（自动 C/B 子集，奇数位数字自动切 B），不加依赖。模块宽 = 放得下「条码 + 两侧各 ≥10 模块静区」的最大整数 dot，低于 0.25mm（2 dot）拒绝；40mm 宽下 12 位数字 25.3mm、15 位 33.5mm，都是 2 dot。条高 11.5mm、数字 Helvetica-Bold 居中在条下，PDF 为矢量矩形且坐标吸附点阵。产出 `output/labels/条码标签_Code128.pdf`（每码一页），`--png` 另出 `png/<编码>.png`；不写 `储位编码.csv`。`--verify` 需 numpy + opencv（可选 pyzbar），不在就跳过。
- [ ] **采购对账**（`po_reconcile/`）：算法与前提校验已实现、构造数据测试通过；**等真实干净数据验证后再上线**。
- [x] **备货汇总 + 询价单回填**（`restock/restock.py` / `quote_fill.py`，2026-11-08，ISSUES [备货提醒] A）：VO/GW 前缀零售销量按 phantom BoM 折回基础品 → 常销品（≥6/13 周有销）建议数量 = ⌈备货基数 × 备货周数 − 在手 − 在途⌉（基数 = 近 4 周周均 ×1.2，近期下降用近 4 周周均，周均 <3 有单再补，[备货提醒] B），备货周数按大单量占比分 3 / 1 周；最近一次 + 最低价供应商（去税净价）；单一供应商 → 询价单供应商，`quote_fill.py` 往 Anna 导出的空询价单补行。launchd 改为周三跑它。单测 11；实跑 241 品 / 需补 173 / 询价单供应商 7 家，7 家回填均跑通（合成模板）。
- [x] **B2B 可用库存**（`b2b_stock/b2b_stock.py`，2026-11-15，ISSUES [B2B可用] A）：WH/Stock quant × 未完成出库预留按 天猫 / 已付款（标签 `可以打包`）/ 未付款 分类，两列可用 + 占用明细（别称取 SO 标签）+ 待打包 + 冲突；报价意向按 BoM 折回基础品。2026-11-16 加 `按SO` sheet 与发票付款列（ISSUES [B2B可用] B），单测 11。原单测 9；实跑 1759 品（有 B2B 占用或意向的 221 个），合计 Odoo可用 = 在手 − quant 预留 对平；发现 2 个产品 Odoo 预留账不一致，已进备注。定时放 Windows（`B2B-Stock-Windows.bat install` 注册任务计划程序，周一至周五 09:00），**待在 Windows 上安装并实测**；输出先落 `output/`。
- [x] **询价单放宽到近 3 个月最低价供应商**（2026-11-12，ISSUES [备货提醒] D）：汇总加 近期最低价供应商 / 近期最低净价 / 近期该家最近净价 三列，新 CLI `--low-months`；需补品近期最低价是哪家就进哪家的询价单（所有供应商通用，并列不算），单价取该家近期最近一次净价。单测 14 → 16；P12591（Bären）实跑 1 → 13 行。
- [x] **共享版 skill 打包**（`shared_skills/build.py`，2026-11-18，ISSUES [发票改价] C）：英文 `invoice-reprice` skill → 仓库外 `../shared-skills/` 的文件夹 + zip + 中英使用说明 + 合成样例；校验 frontmatter / 拒绝连 Odoo 与绝对路径；冒烟在仓库外用样例跑 build + verify。**待同事在 claude.ai 实测一次。**
- [x] **天猫真实业绩 vs 采购成本**（`tmall_margin/tmall_margin.py`，2026-12-12，ISSUES [天猫业绩] A）：天猫履约单导出 + Odoo 只读（credit / 销售单 / 采购单 / BoM）→ 11 sheet 业绩表（退货只扣订单在导出内的部分）。2026-01-01～12-10 两份导出实跑：成本覆盖 99.9%，与原始导出合计一致，三个 SKU 的加权均价独立复算一致。同日加 Odoo 待调价清单（[天猫业绩] B）：154 个 SKU 不一致（偏高 142 / 偏低 12）。
- [x] **草稿发票批量改价**（`invoice/invoice_reprice.py`，2026-11-17，ISSUES [发票改价] A）：发票导出 + 价格表导出 → 3 列改价导入表 + 核对表 + 改前快照，`verify` 比对改前 / 改后导出；纯文件进出不连 Odoo。单测 11；47306 真实导出实跑（001 价格表，2 行改价，取价日退到记账日期），`verify` 用模拟的改后导出验证通过 / 能抓出被改的 Label。**待第一张真实单导入后跑 verify 实测。**
- [ ] **库存周报**（`odoo_api/stock_report.py`，**2026-11-08 起搁置**，由备货汇总取代）：XML-RPC **只读**拉数替掉三份手工导出——`sale.report` 自定义窗口销量（默认近 4 周，不用周期写死 12 个月的 `sales_count`）× `stock.quant` 内部库位在手 × 安全库存两路并列（产品自定义字段 vs `orderpoint.product_min_qty`，后者已滤 `trigger=manual` 临时建议）→ `库存周报.xlsx/.csv` + `安全库存不一致.csv`；产品范围取并集（`sale_ok` ∪ 有销量 ∪ 有库存 ∪ 有规则），避免漏掉已下架但仍在卖的货；`discover.py` 环境探针先跑、`test_stock_report.py` 构造数据 21 项断言通过；`launchd` 周一 08:30。**代码就绪，待用真实凭据跑通并与手工导出逐列对拍**。
- [ ] **直营+健康 期望价决策表**（`procure/direct_health.py`，2026-12-14，ISSUES [直营+健康] A）：待发货明细表 → 期望价 / 利润率重算 / 在手在途缺口 / 供应商是否满足 / 待寻源。12-11 版实测跑通（14 品：达标 2 / 不达标 6 / 缺成本 6，待寻源 8）；1 个 PZN 命中两个基础品待用户 `--pick`。
- [ ] **采购缺口 + 报价比较**（`procure/gap_report.py`）：销售单 → 缺口（需求 − max(0, 在手 − 他单占用)，四个中间量各占一列可复核）× 采购历史（3 个月内每家的次数/最近日期/单价/数量，窗口为空回落历史最近一次并标灰）→ 汇总对账 + 每单一张备货进度 + 询价录入（长表，一行一个「产品×供应商」，**唯一录入口**，可自己加行问新供应商）+ 报价比较（3+N 列**只读派生**，SUMIFS 从长表实时取）+ 缺口明细，共 6 张 sheet；汇总对账另有 已报价家数/最低报价（从长表实时取）与 未下单/剩余 两条口径不同的差额列（一家一张的「询价-x」底稿 2026-08-30 删除）。走 `odoo_api` 只读。重跑按 `产品代码 (+供应商)` 回收上一版六类手填内容（报价/可供/保质期/交期、分给本单、已下单量），`--fresh` 关掉。**已下单量刻意不从 Odoo PO 取**——本库 PO 是到货后才建的（2026-08-27 实测近 90 天 707 张 PO，95% 已 done、86% 的行全额收货），当下单进度用滞后一个采购周期。**S04018+S04029 实测跑通（2026-08-30 复跑：23 产品 / 17 有缺口 / 询价录入 33 行 / 6 家供应商），等实际询价一轮后再校准。**
