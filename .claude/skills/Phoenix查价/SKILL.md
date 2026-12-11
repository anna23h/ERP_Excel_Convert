---
name: Phoenix查价
description: 按 PZN 批量查 Phoenix Apothekenportal（phoenix-apothekenportal.de）和 / 或 GEHE POINT（gehe-point.de）的进价、阶梯价、库存 / 可订数量和效期并出表或比价表时用。用户说「查 Phoenix 价格 / 效期」「Phoenix 查价」「查 GEHE」「Phoenix 和 GEHE 比价」「去 Phoenix / GEHE 查一下这些 PZN」，或给一张带 PZN / 商品SKU 的 Excel 要查批发商价格时触发。流程：phoenix_lookup pzns 抽 PZN → 用户在内置浏览器登录、打开数字助手 → 装载 runner.js 后台查 → 问过用户后下载结果 JSON → phoenix_lookup xlsx 出表 → 只就黄色行说明。只读，绝不下单。
---

# Phoenix 查价

价格、阶梯价、库存状态来自门户的商品搜索和详情页，效期来自右下角「PHOENIX Digitaler Assistent」聊天助手。
**查询脚本 `phoenix_lookup/runner.js` 和出表脚本 `phoenix_lookup/phoenix_lookup.py` 已按用户定的口径写好，
本流程不临场改写、不另写 scratchpad 脚本。**脚本不对就立 issue 改脚本（ISSUES `[Phoenix 查价]`）。

## 第一步：抽 PZN

```bash
python -m phoenix_lookup.phoenix_lookup pzns "<用户给的 xlsx 或 csv>"
python -m phoenix_lookup.phoenix_lookup pzns 05918470 02807988      # 用户直接给 PZN 也行
```

- 表头含「PZN」的列优先；否则自动找最像的列，从 SKU 里认独立的 8 位数（`Brand_12345678x2`、`T&D_ 12345678` 都认）。
- 打印三行：统计、原表行 JSON 路径（`output/YYYYMMDD/phoenix_src_<名>.json`）、去重后的 PZN 列表。
- 没有 8 位 PZN 的行不查，告诉用户有几行。

## 第二步：用户登录、打开助手（Claude 不代输密码）

1. 在内置浏览器打开 `https://phoenix-apothekenportal.de/#/shop`。
2. 没登录就请用户在浏览器面板里自己登录，等用户说好了再继续。
3. 点右下角聊天按钮 →「Chat starten」，让聊天窗口开着（脚本靠它查效期）。
   聊天记录上千条后助手会变慢（每个约 4 秒涨到约 16 秒）：跑大批量前，有旧对话就先关掉重开一个。

## 第三步：装载脚本，后台跑

1. 用 javascript_tool 在页面里执行 `phoenix_lookup/runner.js` 全文，返回 `PHX loaded v1`。
2. `PHX.start([...第一步打印的列表...])`。单次脚本调用有 45 秒上限，所以它在后台跑、立即返回。
3. 每 1～2 分钟查一次 `PHX.progress()`：`{done, n, total, sec, errors}`。每个 PZN 约 7～10 秒，
   143 个约 20 分钟。`errors` 不空时照常跑完，出表时会标黄。
4. 需要中途停：`PHX.bg.stop = true`（当前这个查完就停，已查的保留）。

**禁止**：不点任何「bestellen / In den Warenkorb / Direkt bestellen」，不向助手发 `cIntent:direktBestellen`
或 `cIntent:Bestellung_Nachlieferung`（脚本已拦截含 bestell 的指令，不要绕过）。

## 第四步：下载结果（先问用户）

下载要用户同意。先用一句话问：「把 N 条查询结果下载为 `phoenix_<名>_<日期>.json` 到『下载』文件夹，可以吗？」
用户同意后执行 `PHX.download("phoenix_<名>_<日期>.json")`，文件落在用户的「下载」文件夹（Windows 一般是
`C:\Users\<用户>\Downloads\`）。分几批跑的，每批下载一份，出表时一起给。

## 第五步：出表

```bash
python -m phoenix_lookup.phoenix_lookup xlsx output/YYYYMMDD/phoenix_src_<名>.json <下载的结果.json…>
```

- 产出 `output/YYYYMMDD/Phoenix查询_<名>_YYYYMMDD.xlsx`。原表每个有 PZN 的行一行，同一 PZN 的单品 / 套装行都留。
- 列：PZN / 品名 / 厂家 / AEP / 进价(1 件) / 折扣 / 阶梯价 / 库存状态 / 缺货原因 / 效期 / 入库日期(含预计) /
  税率 / 销售状态 / 查询提示，之后接原表各列。
- 打印的统计原样交给用户，给 xlsx 路径，**只就黄色（有查询提示）的行说明**，再点出效期最近的几个。

## 口径（2026-12-10 / 11 与用户定）

- **进价(1 件)** = 助手的 1 件净价；助手没给（缺货）时取详情页「ab 1」那档，再没有才用搜索结果价。
  促销品最低档不是 1 件起时留空，不把起订价当单价。**折扣** = 1 − 进价(1 件) ÷ AEP。
- **阶梯价**只在详情页有多档、或唯一一档不是 1 件起时写；没有折扣的产品没有价格表，留空是正常的。
- **入库日期**可能是未来日期，是 Phoenix 的预计到货日；缺货但给了效期的，效期多半是下一批的。
- 效期只能问助手（门户其他页面都没有效期）。

## GEHE POINT（gehe-point.de）——和 Phoenix 合成比价表

用户要查 GEHE 或要比价时走这一节（ISSUES `[Phoenix 查价] B`）。第一步抽 PZN 不变，同一份 `phoenix_src_<名>.json` 两家共用。

1. 在内置浏览器**另开一个标签**打开 `https://www.gehe-point.de/de/bestellen/info/index.jsp`，请用户本人登录。
2. 在 gehe-point.de 页面里执行 `phoenix_lookup/gehe_runner.js` 全文 → `GEHE loaded v1`；`GEHE.start([...])`
   （默认每两次请求间隔 2 秒，**不要调小**）；查 `GEHE.progress()`。144 个约 5 分钟（2026-12-11 实测 314 秒，未被拦）。
   结果随查随存进当前标签页的 sessionStorage：页面刷新后重新执行脚本即恢复，`download` 照用；开新一批前 `GEHE.clear()` 不需要，`start` 会覆盖。`errors` 里出现 `status?:` 说明页面出了新写法，
   把原文报给用户、改 `parse()`，不要猜。
3. **跑完立刻**问用户并 `GEHE.download("gehe_<名>_<日期>.json")`——结果只在页面内存里，页面一刷新就没了。
   2026-12-11 一个会话里整批跑了两轮（约 300 次请求）后，GEHE 的防火墙（Imperva/Incapsula）返回 403 拦了整个站：
   **同一批不要重复跑**；`progress().errors` 出现 `blocked by GEHE firewall` 就停下告诉用户，不重试、不想办法绕开。
4. 出表时把 Phoenix 和 GEHE 的结果文件一起给：

   ```bash
   python -m phoenix_lookup.phoenix_lookup xlsx output/YYYYMMDD/phoenix_src_<名>.json <Phoenix 结果.json…> <GEHE 结果.json…>
   ```

   有 GEHE 结果就出 `比价_<名>_YYYYMMDD.xlsx`（只给 GEHE 时出 `GEHE查询_…`）。

**GEHE 口径**：每个 PZN 只 GET 一次详情页，按 999 件问库存。
- 可订数量：「lieferbare Menge … N Stück」→ N，够 999 写 ≥999；「über Verbund」是从 GEHE 别的仓调货，库存写「有货（调货仓）」，送达日照给。
- 进价(1 件)：Sonderpreis「ab 1」档，没有 Sonderpreis 按 AEP。效期 `00.00` = GEHE 没有数据，留空。
- 换代品：GEHE 列是替代品的数据，「GEHE 替代 PZN」列写新 PZN，提示里说明。
- 库存状态：有货 / 有货（调货仓）/ 暂缺可补发 / 不可供货 / 已退市 / 查不到。
- 比价：「1 件价较低」「价差(€)」只比 1 件净价；两家 AEP 不同会提示。效期两家都写成 YYYY-MM。

**GEHE 禁止**：详情页上的 Nachliefern / Defektbestellung / 加购物车 / Bestellen 一律不碰；脚本只 GET，不提交表单。

## 查询提示怎么读

| 提示 | 意思 |
|---|---|
| 商品搜索和助手都不认识这个 PZN | PZN 可能有误或已停售，请用户核对 |
| 商品搜索查不到，但助手显示可供货 | 能订，但门户不展示，所以没有 AEP / 阶梯价 |
| 促销品：商品页最低价需达到起订量 | 看阶梯价列的起订量 |
| 有货但助手没给效期 | 附助手原话，需人工再问 |
| 1 件进价不一致 | 详情页与助手的 1 件价不同，两个都报给用户 |
| 商品搜索出错 / 聊天助手出错 | 只重查这几个：`PHX.start([...])` → 下载 → 出表时把新结果文件放在最后（后面的覆盖前面的） |
| 未查询 | 结果文件里没有这个 PZN（批次没跑完或漏给文件） |
