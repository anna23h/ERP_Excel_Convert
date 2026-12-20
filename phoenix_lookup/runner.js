// Phoenix Apothekenportal 页面内查询脚本（ISSUES: [Phoenix 查价] A）
//
// 用法（由 Claude 在内置浏览器里执行，流程见 .claude/skills/Phoenix查价/SKILL.md）：
//   1. 用户本人登录门户，打开右下角「PHOENIX Digitaler Assistent」聊天窗口（点 Chat starten）。
//   2. 在 #/shop 页面执行本文件全文 → 得到 window.PHX。
//   3. PHX.start(["05918470", ...])  后台逐个查（单次脚本调用有 45 秒上限，所以不 await）。
//   4. 轮询 PHX.progress()，跑完后 PHX.download("phoenix_xxx.json") 把结果下载到「下载」文件夹。
//   5. python -m phoenix_lookup.phoenix_lookup xlsx … 出表。
//
// 只读：只做商品搜索、打开详情页、向聊天助手发「查效期」指令。
// 任何含 bestell 的指令（直接下单、Bestellungen/Nachlieferungen）一律在 send() 里拦截。
//
// 每个 PZN 查两处：
//   - 商品搜索 + 详情页：品名、厂家、AEP、库存状态、阶梯价（Bestellmenge / Preis / Vorteil）、销售状态。
//   - 聊天助手：bot 回复的 data.rueckgabeVerfall.result 是 SOAP，带效期（到日）、1 件净进价、税率、
//     库存类型 / 缺货原因、入库日期。助手固定按数量 1 查，所以阶梯价只能从详情页读。
//
// 已知的页面行为（2026-12-10 / 11 实测）：
//   - 新登录后回车不触发搜索，要点表单的 submit 按钮；
//   - 搜索标题「Suche nach …」有时停在上一个 PZN，只能按结果行里的 PZN 判断；
//   - 「keine Suchergebnisse」可能是上一次搜索的残留，要等够时间才算查不到；
//   - 没有折扣的产品详情页没有价格表；促销品链接是 #/product-details/PROMO/<PZN>；
//   - 价格和「€」之间是不换行空格（\u00a0），读出后统一换成普通空格；
//   - 聊天记录上千条后助手明显变慢（每个约 4 秒 → 约 16 秒）。
window.PHX = (() => {
  const VERSION = 1;
  // 计时走 Web Worker：页面不在前台 / 一阵子没人碰时，浏览器把页面里的 setTimeout 压到约一分钟一次
  // （2026-12-20 实测：每个 PZN 从 10 秒拖到 1～2 分钟、大量 timeout），Worker 里的计时不受这一档节流。
  const sleep = (() => {
    try {
      const w = new Worker(URL.createObjectURL(new Blob(['onmessage=e=>setTimeout(()=>postMessage(e.data[0]),e.data[1])'],
        { type: 'text/javascript' })));
      let id = 0; const cbs = {};
      w.onmessage = e => { const f = cbs[e.data]; delete cbs[e.data]; if (f) f(); };
      return ms => new Promise(r => { const k = ++id; cbs[k] = r; w.postMessage([k, ms]); });
    } catch (e) { return ms => new Promise(r => setTimeout(r, ms)); }
  })();
  const FORBIDDEN = /bestell/i;
  const AV = { 'phx-cta-light': 'verfügbar', 'phx-alert-light': 'nicht verfügbar', 'phx-yellow-light': 'nachlieferfähig' };
  const clean = s => (typeof s === 'string' ? s.replace(/\u00a0/g, ' ').trim() : s);
  const tag = (x, n) => (x.match(new RegExp('<' + n + '>([^<]*)</' + n + '>')) || [])[1] ?? null;
  const waitFor = async (pred, timeout = 20000) => {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) { const r = pred(); if (r) return r; await sleep(250); }
    throw new Error('timeout');
  };

  // ---- 聊天助手（效期） ----
  const props = () => {
    const root = document.querySelector('.webchat-root');
    if (!root) throw new Error('chat not open');
    let f = root[Object.keys(root).find(k => k.startsWith('__reactFiber'))];
    while (f && !(f.memoizedProps && f.memoizedProps.onSendMessage)) f = f.return;
    if (!f) throw new Error('chat props not found');
    return f.memoizedProps;
  };
  const msgs = () => props().messages;
  const send = (text, label) => {
    if (FORBIDDEN.test(text) || FORBIDDEN.test(label || '')) throw new Error('blocked: ' + text);
    props().onSendMessage(text, null, label ? { label } : undefined);
  };
  const lastQR = from => {
    const ms = msgs();
    for (let i = ms.length - 1; i >= from; i--) {
      const q = ms[i].data?._cognigy?._default?._quickReplies?.quickReplies;
      if (q) return { i, q };
    }
    return null;
  };

  async function verfall(pzn) {
    const t0 = Date.now();
    let start = msgs().length;
    const qr = lastQR(0);
    const has = p => qr && qr.q.some(x => x.payload === p);
    if (!has('cIntent:PZN')) {
      // 主菜单（cIntent:Verfall）或上一次查询结束（cIntent:weiterenVerfall）都能接着走
      const next = has('cIntent:weiterenVerfall') ? ['cIntent:weiterenVerfall', 'weiteren Verfall anfragen']
        : has('cIntent:Verfall') ? ['cIntent:Verfall', 'Verfalldatum abfragen'] : null;
      if (!next) throw new Error('unexpected chat state: ' + (qr ? qr.q.map(x => x.payload).join('|') : 'no QR'));
      send(...next);
      await waitFor(() => { const r = lastQR(start); return r && r.q.some(x => x.payload === 'cIntent:PZN'); });
      start = msgs().length;
    }
    send('cIntent:PZN', 'per PZN');
    await waitFor(() => msgs().slice(start).some(m => m.source === 'bot' && /Pharmazentralnummer/.test(m.text || '')));
    start = msgs().length;
    send(pzn);
    await waitFor(() => lastQR(start));
    const tail = msgs().slice(start);
    const soap = tail.find(m => m.data?.rueckgabeVerfall);
    const x = soap ? soap.data.rueckgabeVerfall.result : '';
    return {
      chat_name: tag(x, 'AnfrageName'), preis_netto: tag(x, 'PreisLieferschein'), mwst: tag(x, 'Steuersatz'),
      verfall: tag(x, 'Verfalldatum'), typ: tag(x, 'Typ'), grund: tag(x, 'Grund'),
      wareneingang: tag(x, 'DatumWarenEingang'),
      bot: tail.filter(m => m.source === 'bot' && m.text).map(m => m.text).join(' / ').slice(0, 200),
      chat_sec: (Date.now() - t0) / 1000,
    };
  }

  // ---- 商品搜索（价格、库存状态） ----
  async function shop(pzn) {
    const t0 = Date.now();
    if (!location.hash.startsWith('#/shop')) { location.hash = '#/shop'; await sleep(1200); }
    const inp = document.querySelector('input.mat-mdc-autocomplete-trigger');
    if (!inp) throw new Error('search input not found');
    const wasEmpty = /keine Suchergebnisse/.test(document.body.innerText);
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(inp, pzn);
    inp.dispatchEvent(new Event('input', { bubbles: true }));
    const btn = inp.closest('form')?.querySelector('button[type=submit]');
    if (btn) btn.click();
    else {
      inp.focus();
      for (const t of ['keydown', 'keypress', 'keyup']) {
        inp.dispatchEvent(new KeyboardEvent(t, { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
      }
    }
    while (Date.now() - t0 < 20000) {
      await sleep(250);
      const t = document.body.innerText;
      if (/keine Suchergebnisse/.test(t) && Date.now() - t0 > (wasEmpty ? 5000 : 3000)) return { shop: 'nicht gefunden' };
      const tr = [...document.querySelectorAll('tr')]
        .find(r => r.querySelector('.productName') && r.querySelectorAll('td')[1]?.innerText.trim() === pzn);
      if (!tr) continue;
      const td = [...tr.querySelectorAll('td')];
      const ic = tr.querySelector('.autoCompleteAvailability mat-icon');
      return {
        shop: 'ok',
        promo: !!tr.querySelector('a[href^="#/product-details/PROMO/"]'),
        shop_name: clean(tr.querySelector('.productName')?.innerText),
        hersteller: clean(tr.querySelector('small')?.innerText),
        aep: clean(td[3]?.innerText),
        preis: clean(td[4]?.innerText),
        status: ic ? (AV[(ic.className.match(/phx-[\w-]+/) || [])[0]] || '?') : null,
      };
    }
    throw new Error('shop timeout');
  }

  // ---- 详情页（阶梯价、销售状态） ----
  async function detail(pzn) {
    const t0 = Date.now();
    const s = await shop(pzn);
    if (s.shop !== 'ok') return { ...s, tiers: null, shop_sec: (Date.now() - t0) / 1000 };
    const a = [...document.querySelectorAll('a[href^="#/product-details/"][href$="/' + pzn + '"]')]
      .find(x => x.querySelector('.productName'));
    a.click();
    let tiers = null, stat = null;
    while (Date.now() - t0 < 20000) {
      await sleep(200);
      const t = document.body.innerText;
      if (!location.hash.includes(pzn) || !t.includes('PZN: ' + pzn) || !/Verkaufsstatus/.test(t)) continue;
      const seg = (t.split('Vorteil\n(auf AEP)')[1] || '').split('Darreichungsform')[0];
      tiers = [...seg.matchAll(/ab\s*(\d+)\s*\t\s*([\d.,]+)\s*€\s*\t?\s*([\d,]*\s*%?)/g)]
        .map(m => ({ ab: +m[1], preis: m[2], vorteil: clean(m[3]) }));
      stat = (t.match(/Verkaufsstatus\n(\S+)/) || [])[1] || null;
      break;
    }
    location.hash = '#/shop'; await sleep(800);
    return { ...s, tiers, verkaufsstatus: stat, shop_sec: (Date.now() - t0) / 1000 };
  }

  async function one(pzn) {
    let d = {}, v = {};
    try { d = await detail(pzn); } catch (e) { d = { shop_err: String(e) }; location.hash = '#/shop'; await sleep(1000); }
    try { v = await verfall(pzn); } catch (e) { v = { chat_err: String(e) }; }
    return { pzn, ...d, ...v };
  }

  // ---- 后台批量 + 进度 + 下载 ----
  const bg = { done: true, rows: [] };
  function start(list) {
    if (!bg.done) throw new Error('already running');
    Object.assign(bg, { done: false, rows: [], t0: Date.now(), total: list.length, stop: false, sec: null });
    (async () => {
      for (const p of list) { if (bg.stop) break; bg.rows.push(await one(String(p))); }
      bg.done = true; bg.sec = (Date.now() - bg.t0) / 1000;
    })();
    return 'started ' + list.length;
  }
  function progress() {
    const errs = bg.rows.filter(r => r.shop_err || r.chat_err).map(r => [r.pzn, r.shop_err || null, r.chat_err || null]);
    return { done: bg.done, n: bg.rows.length, total: bg.total, sec: bg.sec ?? (Date.now() - bg.t0) / 1000, errors: errs };
  }
  function download(filename) {
    const body = JSON.stringify({ tool: 'phoenix_lookup', version: VERSION, generated: new Date().toISOString(),
      complete: bg.done && !bg.stop && bg.rows.length === bg.total, rows: bg.rows }, null, 1);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([body], { type: 'application/json' }));
    a.download = filename || 'phoenix_lookup.json';
    document.body.appendChild(a); a.click(); a.remove();
    return { filename: a.download, rows: bg.rows.length, bytes: body.length };
  }
  return { VERSION, verfall, shop, detail, one, start, progress, download, bg, msgs, lastQR };
})();
'PHX loaded v' + window.PHX.VERSION;
