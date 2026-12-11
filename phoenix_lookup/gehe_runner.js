// GEHE POINT 页面内查询脚本（ISSUES: [Phoenix 查价] B）
//
// 用法（由 Claude 在内置浏览器里执行，流程见 .claude/skills/Phoenix查价/SKILL.md 的 GEHE 一节）：
//   1. 用户本人登录 https://www.gehe-point.de/ 。
//   2. 在 gehe-point.de 的任一页面执行本文件全文 → 得到 window.GEHE。
//   3. GEHE.start(["05918470", ...])  后台逐个查，每次请求间隔 2 秒（第二个参数可改）；GEHE.progress() 看进度。
//      结果随查随存进 sessionStorage，页面刷新后重新执行本文件即恢复（progress / download 照用）。
//   4. 跑完后 GEHE.download("gehe_xxx.json") 把结果下载到「下载」文件夹。
//   5. python -m phoenix_lookup.phoenix_lookup xlsx <src.json> <Phoenix 结果…> <GEHE 结果…> 出比价表。
//
// 只读：每个 PZN 只 GET 一次「Lieferauskunft」商品详情页
//   /de/bestellen/info/detail/info.jsp?p_pzn=<PZN>&p_service=ainf&p_amount=999
// 页面上的 Nachliefern / Defektbestellung / Warenkorb / Bestellen 按钮与表单一律不碰（脚本不提交任何表单、
// 不发任何 POST）。p_amount=999 只是让「Bestand prüfen」按 999 件回答可供数量（输入框上限 3 位）。
//
// 页面行为（2026-12-11 实测）：
//   - 老式 JSP 页面，windows-1252 编码，必须按字节解码；每个约 0.3 秒；
//   - 库存够 999 件写「ist lieferbar」，不够写「Die lieferbare Menge beträgt N Stück」；本仓不够、从 GEHE 别的仓
//     调货时写「Die über Verbund lieferbare Menge ist N Stück」（送达日同样给出，记 verbund）；已退市写「Außer Handel」；
//     缺货写「Fehlt zur Zeit … kann nachgeliefert werden」或「ist nicht lieferbar」，
//     有的缺货品只剩「Defektbestellung auslösen」；
//   - 「Wahrscheinliches Verfalldatum 00.00」= GEHE 没有效期数据，不是错误；
//   - 换代品先列旧品「wird ersetzt」，再列「Ersatzartikel」——价格 / 库存 / 效期都是替代品的；
//   - 查不到：「Der gewünschte Artikel konnte nicht gefunden werden」。
//   - **防火墙**：2026-12-11 一个会话里两轮共约 300 次请求后，gehe-point.de 的 Imperva/Incapsula 返回 403
//     「Request unsuccessful」，整个站都打不开。脚本见到 403 / Incapsula 就停整批、不重试；
//     **每轮跑完立刻下载结果**（结果只在页面内存里，页面一刷新就没了）；同一天不要重复整批跑。
window.GEHE = (() => {
  const VERSION = 1;
  const AMOUNT = 999;
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  // 页面文字 → 字段（纯函数，便于对照单测里的样例文字）
  function parse(text) {
    const t = text.replace(/\u00a0/g, ' ').replace(/[\t ]+/g, ' ').replace(/\s*\n\s*/g, '\n').trim();
    if (/konnte nicht gefunden werden/.test(t)) return { found: false };
    let body = t, ersatz = null;
    const ei = t.indexOf('\nErsatzartikel\n');
    if (ei >= 0 && /\bersetzt\b/.test(t.slice(0, ei))) {
      body = t.slice(ei + '\nErsatzartikel\n'.length);
      ersatz = (body.match(/PZN:? (\d{8})/) || [])[1] || null;
    }
    const L = body.split('\n');
    const after = k => { const i = L.indexOf(k); return i >= 0 && i + 1 < L.length ? L[i + 1] : null; };
    const eur = s => (s && (s.match(/^([\d.,]+) EUR$/) || [])[1]) || null;
    const pi = L.findIndex(l => /^PZN:? \d{8}$/.test(l));
    const vf = after('Wahrscheinliches Verfalldatum');
    let status = null, menge = null;
    const verbund = /über Verbund/.test(body);
    const m = body.match(/lieferbare Menge (?:beträgt|ist) (\d+) Stück/);
    if (m) { menge = +m[1]; status = menge > 0 ? 'lieferbar' : 'nicht lieferbar'; }
    else if (/\nist (?:über Verbund )?lieferbar\n/.test('\n' + body + '\n')) { menge = '>=' + AMOUNT; status = 'lieferbar'; }
    else if (/Außer Handel/.test(body)) { menge = 0; status = 'ausser Handel'; }
    else if (/Fehlt zur Zeit/.test(body)) { menge = 0; status = 'nachlieferbar'; }
    else if (/ist nicht lieferbar|Defektbestellung/.test(body)) { menge = 0; status = 'nicht lieferbar'; }
    return {
      found: true,
      ersatz_pzn: ersatz,
      name: pi > 0 ? L[pi - 1] : null,
      hersteller: (body.match(/Hersteller: (.+)/) || [])[1] || null,
      einheit: after('Einheit'),
      aep: eur(after('AEP')),
      avp: eur(after('AVP')),
      tiers: [...body.matchAll(/ab (\d+) = ([\d.,]+) EUR/g)].map(x => ({ ab: +x[1], preis: x[2] })),
      verfall: vf && /^\d{2}\.\d{4}$/.test(vf) ? vf : null,
      status, menge, verbund,
      liefertermin: (body.match(/Voraussichtlicher Liefertermin: (\S+)/) || [])[1] || null,
    };
  }

  async function one(pzn) {
    const t0 = Date.now();
    try {
      const r = await fetch('/de/bestellen/info/detail/info.jsp?p_pzn=' + encodeURIComponent(pzn)
        + '&p_service=ainf&p_amount=' + AMOUNT, { credentials: 'include' });
      const html = new TextDecoder('windows-1252').decode(await r.arrayBuffer());
      if (r.status === 403 || /Incapsula|Request unsuccessful/.test(html)) {
        bg.stop = true;                // 门户防火墙拦了：立即停整批，不重试、不绕开
        throw new Error('blocked by GEHE firewall (HTTP ' + r.status + ')');
      }
      const d = new DOMParser().parseFromString(html, 'text/html');
      if (d.querySelector('input[type=password]') && !d.querySelector('#mainContent')) throw new Error('not logged in');
      d.querySelectorAll('script,style,noscript').forEach(x => x.remove());
      const main = d.querySelector('#mainContent');
      if (!main) throw new Error('unexpected page (HTTP ' + r.status + ')');
      const text = main.innerText || main.textContent;
      const res = parse(text);
      if (res.found && !res.status) res.raw = text.replace(/\s+/g, ' ').slice(0, 300);
      return { pzn, ...res, sec: (Date.now() - t0) / 1000 };
    } catch (e) {
      return { pzn, err: String(e), sec: (Date.now() - t0) / 1000 };
    }
  }

  // 结果随查随存进 sessionStorage：页面刷新（同一标签页）后重新装载本脚本即自动恢复，不再整批丢失
  const KEY = 'gehe_lookup_bg';
  const bg = { done: true, rows: [] };
  try { const saved = JSON.parse(sessionStorage.getItem(KEY) || 'null'); if (saved) Object.assign(bg, saved, { done: true }); } catch (e) {}
  const save = () => { try { sessionStorage.setItem(KEY, JSON.stringify(bg)); } catch (e) {} };

  // gapMs：两次请求之间的固定间隔，默认 2 秒（144 个约 5～6 分钟）。2026-12-11 用 0.3 秒间隔、两轮约 300 次请求后
  // 被门户防火墙拦下，所以放慢、每次只跑一轮。被拦（403）就停，不重试。
  function start(list, gapMs = 2000) {
    if (!bg.done) throw new Error('already running');
    Object.assign(bg, { done: false, rows: [], t0: Date.now(), total: list.length, stop: false, sec: null, gapMs });
    save();
    (async () => {
      for (const p of list) {
        if (bg.stop) break;
        bg.rows.push(await one(String(p)));
        save();
        if (!bg.stop) await sleep(gapMs);
      }
      bg.done = true; bg.sec = (Date.now() - bg.t0) / 1000;
      save();
    })();
    return 'started ' + list.length + ', gap ' + gapMs + ' ms';
  }
  function progress() {
    const errs = bg.rows.filter(r => r.err || r.raw).map(r => [r.pzn, r.err || 'status?: ' + r.raw]);
    return { done: bg.done, n: bg.rows.length, total: bg.total, stopped: !!bg.stop, sec: bg.sec ?? (Date.now() - bg.t0) / 1000, errors: errs };
  }
  function download(filename) {
    const body = JSON.stringify({ tool: 'gehe_lookup', version: VERSION, amount: AMOUNT,
      generated: new Date().toISOString(), complete: bg.done && !bg.stop && bg.rows.length === bg.total,
      rows: bg.rows }, null, 1);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([body], { type: 'application/json' }));
    a.download = filename || 'gehe_lookup.json';
    document.body.appendChild(a); a.click(); a.remove();
    return { filename: a.download, rows: bg.rows.length, bytes: body.length };
  }
  const clear = () => { sessionStorage.removeItem(KEY); bg.rows = []; return 'cleared'; };
  return { VERSION, parse, one, start, progress, download, clear, bg };
})();
'GEHE loaded v' + window.GEHE.VERSION;
