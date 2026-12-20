// dm.de / rossmann.de 页面内复查脚本（ISSUES: [Phoenix 查价] C）
//
// 给 Phoenix 查不到的产品（多为 dm / Rossmann 自有品牌，或原表没有 PZN）做二次复查：只取零售价和有没有货。
// 用法（由 Claude 在内置浏览器里执行，流程见 .claude/skills/Phoenix查价/SKILL.md 的「dm / Rossmann 复查」一节）：
//   1. 在 www.dm.de 或 www.rossmann.de 的任一页面执行本文件全文 → 得到 window.RTL（按域名自动认站点）。
//   2. RTL.start([{sku, ean, name, rate}, ...])  —— 清单由 `phoenix_lookup retail` 子命令从 Odoo 取好打印出来。
//      后台逐个查，每次打开页面间隔 3 秒（第二个参数可改）；RTL.progress() 看进度。结果随查随存 sessionStorage。
//   3. 跑完后 RTL.download("retail_<站>_<名>_<日期>.json")（先问用户）。dm 和 Rossmann 各跑一份。
//
// 每个产品：先按 Odoo 的 EAN 搜；结果里没有 EAN 完全相同的（EAN 过时、换包装），再按 Odoo 的德语品名搜，
// 把前几个候选原样带回，由 phoenix_lookup.py 按品名相似度挑、并标黄请人核对。本脚本不做取舍。
//
// 只读：在页面里放一个看不见的 iframe，像人一样打开网站自己的搜索页 / 商品页，读渲染出来的结果。
// 不调网站背后的接口、不加购物车、不登录、不提交任何表单；页面出现验证 / 拦截就停整批，不绕开。
//
// 页面行为（2026-12-20 实测）：
//   - dm：直接 fetch 商品搜索接口几次后被 302 到 /search/crawl（判成爬虫，CORS 失败），所以改为打开搜索页；
//     搜索卡片（data-dmid=product-tile）首行是汇总「品名; Marke: …; Preis: x,xx €; …; Verfügbarkeit: Status 绿/红 …」，
//     卡片上没有 GTIN——按 EAN 搜到时再打开第一个商品页读「GTIN: …」核对；旧 EAN 搜出 0 条（换了新 GTIN）；
//     「Nicht lieferbar」+「dm-Markt」= 线上不发货、门店有售（商品仍在 dm 上架）。
//   - Rossmann：商品链接 /p/<EAN>；按 EAN 搜查不到时**会返回不相干的模糊结果**，必须比对 EAN；
//     卡片「Nur in der Filiale」= 只在门店卖（不显示价格）；「Nur Online」= 只在线上卖；
//     有「Zum Warenkorb hinzufügen」按钮 = 线上可买；价格「Artikelpreis 0.50 €」。
window.RTL = (() => {
  const VERSION = 1;
  const SITE = /(^|\.)dm\.de$/.test(location.hostname) ? 'dm' : /(^|\.)rossmann\.de$/.test(location.hostname) ? 'rossmann' : null;
  if (!SITE) throw new Error('请在 www.dm.de 或 www.rossmann.de 的页面里执行');
  const MAXC = 6;
  // 计时走 Web Worker（同 runner.js）：页面不在前台时 setTimeout 会被压到约一分钟一次
  const sleep = (() => {
    try {
      const w = new Worker(URL.createObjectURL(new Blob(['onmessage=e=>setTimeout(()=>postMessage(e.data[0]),e.data[1])'],
        { type: 'text/javascript' })));
      let id = 0; const cbs = {};
      w.onmessage = e => { const f = cbs[e.data]; delete cbs[e.data]; if (f) f(); };
      return ms => new Promise(r => { const k = ++id; cbs[k] = r; w.postMessage([k, ms]); });
    } catch (e) { return ms => new Promise(r => setTimeout(r, ms)); }
  })();
  const KEY = 'retail_lookup_bg_' + SITE;
  const bg = { done: true, rows: [] };
  try { const saved = JSON.parse(sessionStorage.getItem(KEY) || 'null'); if (saved) Object.assign(bg, saved, { done: true }); } catch (e) {}
  const save = () => { try { sessionStorage.setItem(KEY, JSON.stringify(bg)); } catch (e) {} };
  const sq = s => (s || '').replace(/\s+/g, ' ').trim();

  // ---- 隐藏 iframe 里正常打开网站自己的搜索页，读渲染好的结果 ----
  // 2026-12-20 实测：直接 fetch dm 的商品搜索接口几次后被 302 到 /search/crawl（判成爬虫），所以不调接口，
  // 只像人一样打开搜索页 / 商品页，由网站自己的脚本加载数据；被拦、出验证码就停，不绕开。
  let frame = null;
  async function load(path, ready, timeout = 25000) {
    if (!frame) {
      frame = document.createElement('iframe');
      frame.style.cssText = 'position:fixed;left:-4000px;top:0;width:1280px;height:2400px;border:0';
      document.body.appendChild(frame);
    }
    frame.src = 'about:blank';
    await sleep(100);
    frame.src = path;
    const t0 = Date.now();
    await sleep(800);
    while (Date.now() - t0 < timeout) {
      const d = frame.contentDocument;
      if (d && d.readyState !== 'loading' && d.body && String(frame.contentWindow.location.href) !== 'about:blank') {
        const r = ready(d);
        if (r) { await sleep(600); return d; }
      }
      await sleep(400);
    }
    const t = frame.contentDocument?.body?.innerText || '';
    if (/crawl/.test(url()) || /captcha|Zugriff verweigert|Access denied|Request blocked|unusual traffic/i.test(t)) {
      throw new Error('blocked: 页面出现验证 / 拦截 ' + url());
    }
    throw new Error('timeout: ' + path);
  }
  const url = () => String(frame.contentWindow.location.href);

  // ---- dm ----
  function dmTile(el) {
    // 卡片第一行是汇总：「Venengel, 100 ml; Marke: Mivolis; Preis: 1,85 €; Grundpreis: …; Verfügbarkeit: Status rot Nicht lieferbar, …」
    const sum = sq((el.innerText || '').split('\n')[0]);
    const a = el.querySelector('a[href*="/p/d/"]');
    const href = a ? a.getAttribute('href') : '';
    const avail = (sum.match(/Verfügbarkeit:\s*(.*)$/) || [])[1] || '';
    return {
      ean: null, id: (href.match(/\/p\/d\/(\d+)/) || [])[1] || null,
      brand: (sum.match(/Marke:\s*([^;]+)/) || [])[1] || null, title: sum.split(';')[0] || null,
      price: (sum.match(/Preis:\s*([\d.,]+\s*€)/) || [])[1] || null,
      url: href ? new URL(href, location.origin).href : null,
      avail: sq(avail.replace(/Status \S+ /g, '')),
      online: /Status grün Lieferbar|(^|, )Lieferbar/.test(avail) && !/Nicht lieferbar/.test(avail),
    };
  }
  function dmDetail(d) {
    const t = d.body.innerText || '';
    const av = /Nicht lieferbar/.test(t) ? 'Nicht lieferbar' : /\bLieferbar\b/.test(t) ? 'Lieferbar' : '';
    const h = d.querySelector('h1');
    return {
      ean: (t.match(/GTIN:\s*(\d{8,14})/) || [])[1] || null, id: (url().match(/\/p\/d\/(\d+)/) || [])[1] || null,
      brand: null, title: sq(h ? h.innerText : '') || null,
      price: ((t.match(/(\d+,\d{2})\s*€/) || [])[1] || null) && (t.match(/(\d+,\d{2})\s*€/)[1] + ' €'),
      url: url().split('?')[0], avail: [av, /dm-Markt prüfen/.test(t) ? 'dm-Markt prüfen' : ''].filter(Boolean).join(' / '),
      online: av === 'Lieferbar', store: /dm-Markt prüfen/.test(t),
    };
  }
  async function dmSearch(q) {
    const d = await load('/search?query=' + encodeURIComponent(q), d => {
      const t = d.body.innerText || '';
      if (/\/p\/d\//.test(url())) return /GTIN:/.test(t);
      return /Produkte? zur Auswahl|keine Treffer/.test(t) && (/keine Treffer/.test(t) || d.querySelector('[data-dmid="product-tile"]'));
    });
    if (/\/p\/d\//.test(url())) return { total: 1, cands: [dmDetail(d)] };     // 搜索直接跳到了商品页
    const tiles = [...d.querySelectorAll('[data-dmid="product-tile"]')].slice(0, MAXC).map(dmTile);
    const total = +(((d.body.innerText || '').match(/(\d+)\s+Produkte? zur Auswahl/) || [])[1] || tiles.length);
    return { total, cands: tiles };
  }
  // 按 EAN 搜到的候选：打开第一个商品页读 GTIN，确认是同一个 EAN（搜索可能给模糊结果）
  async function dmVerify(c) {
    if (!c || !c.url) return c;
    const d = await load(c.url.replace(location.origin, ''), d => /GTIN:/.test(d.body.innerText || ''));
    return { ...c, ...Object.fromEntries(Object.entries(dmDetail(d)).filter(([, v]) => v != null && v !== '')) };
  }

  // ---- Rossmann ----
  async function rmSearch(q) {
    const d = await load('/de/search/?text=' + encodeURIComponent(q), d => {
      const t = d.body.innerText || '';
      return d.querySelector('.shadow-multi a[href*="/p/"]') || /0 Suchergebnisse|keine Suchergebnisse|leider keine/i.test(t);
    });
    const seen = new Set(), out = [];
    for (const a of d.querySelectorAll('a[href*="/p/"]')) {
      const href = a.getAttribute('href').split('#')[0];
      const m = href.match(/\/p\/(\d{8,14})/);
      if (!m || seen.has(m[1])) continue;
      const c = a.closest('.shadow-multi');
      if (!c) continue;
      seen.add(m[1]);
      const txt = sq(c.textContent);
      const price = (txt.match(/Artikelpreis\s*([\d.,]+)\s*€/) || [])[1] || null;
      const img = c.querySelector('img[alt]');
      const head = sq(img ? img.getAttribute('alt') : '') || null;
      out.push({
        ean: m[1], id: m[1], brand: head && head.includes(' - ') ? head.split(' - ')[0] : null,
        title: head && head.includes(' - ') ? head.split(' - ').slice(1).join(' - ') : head,
        price: price ? price.replace('.', ',') + ' €' : null, url: new URL(href, location.origin).href,
        online: [...c.querySelectorAll('button')].some(b => /Warenkorb/.test(b.getAttribute('aria-label') || b.textContent || '') && !b.disabled),
        store_only: /Nur in der Filiale/.test(txt), online_only: /Nur Online/.test(txt),
      });
      if (out.length >= MAXC) break;
    }
    const h1 = sq(d.querySelector('h1')?.textContent);
    return { total: +((h1.match(/^(\d+)\s+Suchergebnis/) || [])[1] ?? out.length), cands: out };
  }

  const search = SITE === 'dm' ? dmSearch : rmSearch;
  // Odoo 品名里常把 ä/ö/ü 写成 ae/oe/ue：按原样搜不到时换回变音再搜一次
  const umlaut = s => s.replace(/([A-Za-z])ae/g, '$1ä').replace(/([A-Za-z])oe/g, '$1ö').replace(/([A-Za-z])ue/g, '$1ü');

  async function one(item, gapMs) {
    const row = { ...item, site: SITE };
    try {
      // ean 可能是「a/b」几个（Odoo 条码字段里写了多个）：逐个搜，命中就停
      const eans = String(item.ean || '').match(/\d{8,14}/g) || [];
      const norm = e => String(e || '').replace(/^0+/, '');
      for (const e of eans) {
        const r = await search(e);
        if (SITE === 'dm' && r.cands.length && !r.cands[0].ean) {
          await sleep(gapMs);
          r.cands[0] = await dmVerify(r.cands[0]);
        }
        row.by_ean = row.by_ean ? { total: row.by_ean.total + r.total, cands: [...row.by_ean.cands, ...r.cands] } : r;
        row.ean_hit = r.cands.some(c => norm(c.ean) === norm(e));
        await sleep(gapMs);
        if (row.ean_hit) break;
      }
      if (!row.ean_hit && item.name) {
        row.name_query = sq(item.name);
        row.by_name = await search(row.name_query);
        if (!row.by_name.cands.length && umlaut(row.name_query) !== row.name_query) {
          await sleep(gapMs);
          row.name_query = umlaut(row.name_query);
          row.by_name = await search(row.name_query);
        }
      }
    } catch (e) { row.err = String(e); }
    return row;
  }

  function start(list, gapMs = 3000) {
    if (!bg.done) throw new Error('already running');
    Object.assign(bg, { done: false, rows: [], t0: Date.now(), total: list.length, stop: false, sec: null, gapMs });
    save();
    (async () => {
      for (const it of list) {
        if (bg.stop) break;
        const r = await one(it, gapMs);
        bg.rows.push(r);
        save();
        if (/^Error: blocked/.test(r.err || '')) { bg.stop = true; bg.blocked = r.err; break; }  // 被拦就停，不重试
        if (!bg.stop) await sleep(gapMs);
      }
      bg.done = true; bg.sec = (Date.now() - bg.t0) / 1000;
      save();
    })();
    return SITE + ' started ' + list.length + ', gap ' + gapMs + ' ms';
  }
  function progress() {
    return { site: SITE, done: bg.done, n: bg.rows.length, total: bg.total, stopped: !!bg.stop, blocked: bg.blocked || null,
      sec: bg.sec ?? (Date.now() - bg.t0) / 1000, errors: bg.rows.filter(r => r.err).map(r => [r.sku, r.err]) };
  }
  function download(filename) {
    const body = JSON.stringify({ tool: 'retail_lookup', site: SITE, version: VERSION, generated: new Date().toISOString(),
      complete: bg.done && !bg.stop && bg.rows.length === bg.total, rows: bg.rows }, null, 1);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([body], { type: 'application/json' }));
    a.download = filename || 'retail_' + SITE + '.json';
    document.body.appendChild(a); a.click(); a.remove();
    return { filename: a.download, rows: bg.rows.length, bytes: body.length };
  }
  const clear = () => { sessionStorage.removeItem(KEY); bg.rows = []; return 'cleared'; };
  return { VERSION, SITE, search, load, one, start, progress, download, clear, bg };
})();
'RTL loaded v' + window.RTL.VERSION + ' @' + window.RTL.SITE;
