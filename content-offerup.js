// Reads listings from your own OfferUp "My items" page. Read-only: it only scrolls and clicks the Active/Sold/Archived tabs.
(() => {
  const PLATFORM = 'offerup';
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const get = k => new Promise(r => chrome.storage.local.get(k, r));
  const set = o => new Promise(r => chrome.storage.local.set(o, r));
  const PRICE = /^\$\s?[\d,]+(\.\d{1,2})?$/;
  const BADGE = /^(Active|Sold|Archived|Pending|Expired)$/i;
  const ACTION = /^(Sell faster|Edit|Share|Mark sold|Relist|Delete|Insights|Promote|Boost)$/i;
  let running = false;

  function daysFrom(posted) {
    const p = (posted || '').toLowerCase();
    if (!p || p === 'today' || /(min|h|hr|hour)s?\s*ago/.test(p) && !/\d+\s*d/.test(p)) return 0;
    if (p.includes('yesterday')) return 1;
    let m;
    if ((m = p.match(/(\d+)\s*mo/))) return +m[1] * 30;
    if ((m = p.match(/(\d+)\s*y/))) return +m[1] * 365;
    if ((m = p.match(/(\d+)\s*w/))) return +m[1] * 7;
    if ((m = p.match(/(\d+)\s*d/))) return +m[1];
    return '';
  }
  function hash(s) { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return Math.abs(h).toString(36); }

  // Pure parser: turns the lines of text in one listing row into fields.
  function parseTokens(tokens) {
    const flat = tokens.join(' | ');
    let category = '', posted = '';
    const mi = tokens.findIndex(t => /·\s*Posted\s/i.test(t));
    if (mi >= 0) { const m = tokens[mi].match(/^(.*?)\s*·\s*Posted\s+(.+)$/i); if (m) { category = m[1]; posted = m[2]; } }
    else { const m = flat.match(/\|\s*([^|]*?)\s*·\s*Posted\s+([^|]+)/i); if (m) { category = m[1]; posted = m[2].trim(); } }
    const price = (tokens.find(t => PRICE.test(t)) || '').replace(/[$,\s]/g, '');
    const status = (tokens.find(t => BADGE.test(t)) || '').toLowerCase();
    let conversations = 0;
    for (const t of tokens) { const m = t.match(/^(\d+)\s+conversations?$/i); if (m) conversations = +m[1]; }
    const title = tokens.find(t => !PRICE.test(t) && !BADGE.test(t) && !ACTION.test(t) && !/·\s*Posted\s/i.test(t) &&
                                    !/^\d+\s+conversations?$/i.test(t)) || '';
    return { title, price, status, category, posted, days_listed: daysFrom(posted), conversations };
  }

  const priceLeaves = () => [...document.querySelectorAll('body *')].filter(el => el.children.length === 0 && PRICE.test((el.textContent || '').trim()));
  function rows() {
    const leaves = priceLeaves(), out = [], seen = new Set();
    leaves.forEach(l => {
      let el = l;
      for (let i = 0; i < 10 && el.parentElement; i++) {
        const p = el.parentElement;
        if (leaves.filter(x => p.contains(x)).length > 1) break;
        el = p;
      }
      if (!seen.has(el)) { seen.add(el); out.push(el); }
    });
    return out;
  }
  function collect(label) {
    const out = {}, occ = {};
    rows().forEach(row => {
      const tokens = (row.innerText || '').split('\n').map(t => t.trim()).filter(Boolean);
      const f = parseTokens(tokens);
      const a = row.querySelector('a[href*="/item/"]');
      const img = row.querySelector('img');
      const linkText = a ? (a.innerText || '').trim() : '';
      if (linkText) f.title = linkText.split('\n')[0];
      if (!f.title && img) f.title = img.alt || '';
      let id, url = '';
      if (a) { url = a.href.split('?')[0]; id = url.split('/').filter(Boolean).pop(); }
      else { const k = f.title + '|' + f.price + '|' + f.posted; occ[k] = (occ[k] || 0) + 1; id = 'ou-' + hash(k) + '-' + occ[k]; }
      out[id] = Object.assign({ platform: PLATFORM, item_id: id }, f, {
        status: f.status || (label || 'unknown'), likes: '', clicks: '', views: '', url,
        image_url: img ? (img.currentSrc || img.src) : '', details: tokens.join(' | ').slice(0, 300), scraped_at: new Date().toISOString()
      });
    });
    return out;
  }
  const setState = msg => set({ scan_state: { msg } });
  async function merge(found) {
    const d = await get('items'); const all = d.items || {};
    Object.values(found).forEach(it => { all[it.platform + ':' + it.item_id] = it; });
    await set({ items: all });
  }
  async function cancelled(since) { const d = await get('cancel_ou'); return !!(d.cancel_ou && d.cancel_ou > since); }
  async function loadAll(since, label) {
    let last = -1, same = 0;
    for (let i = 0; i < 250 && same < 4; i++) {
      if (await cancelled(since)) return false;
      const rs = rows();
      if (rs.length) rs[rs.length - 1].scrollIntoView({ block: 'end' });
      window.scrollTo(0, document.body.scrollHeight);
      await sleep(1400);
      const more = [...document.querySelectorAll('button,a')].find(b => /^(load|show|see) more$/i.test((b.innerText || '').trim()));
      if (more) { more.click(); await sleep(1400); }
      const n = rows().length;
      await setState((label || 'this tab') + ': ' + n + ' items loaded so far...');
      if (n === last) same++; else { same = 0; last = n; }
    }
    window.scrollTo(0, 0);
    return true;
  }
  function findTab(label) {
    const l = label.toLowerCase();
    const c = [...document.querySelectorAll('button,a,[role="tab"],[role="button"],li,div,span')]
      .filter(el => (el.textContent || '').trim().toLowerCase() === l && el.children.length <= 1);
    return c.find(el => /^(BUTTON|A)$/.test(el.tagName) || el.getAttribute('role')) ||
           c.find(el => getComputedStyle(el).cursor === 'pointer') || null;
  }
  async function scanCurrent() {
    if (running) return; running = true; const since = Date.now();
    try {
      if (await loadAll(since, null)) {
        const found = collect(null); await merge(found);
        await setState('Saved ' + Object.keys(found).length + ' items from this tab. Download the CSV, or scan another tab.');
      } else await setState('Stopped.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  async function scanEverything() {
    if (running) return; running = true; const since = Date.now(); const log = [];
    try {
      for (const label of ['Active', 'Sold', 'Archived']) {
        if (await cancelled(since)) { await setState('Stopped. Done so far: ' + log.join(', ')); running = false; return; }
        const tab = findTab(label);
        if (!tab) { log.push(label.toLowerCase() + ' tab not found'); continue; }
        tab.click(); await sleep(2500);
        if (!(await loadAll(since, label))) { await setState('Stopped. Done so far: ' + log.join(', ')); running = false; return; }
        const found = collect(label.toLowerCase()); await merge(found);
        log.push(label.toLowerCase() + ' ' + Object.keys(found).length);
      }
      await setState('Finished: ' + log.join(', ') + '. Download the CSV.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  function debugText() {
    const rs = rows(), first = rs[0];
    const tabs = ['Active', 'Sold', 'Archived'].map(l => l + ': ' + (findTab(l) ? 'found' : 'NOT found')).join(', ');
    const items = Object.values(collect(null));
    return 'URL: ' + location.pathname + '\nrows found: ' + rs.length + '\ntabs: ' + tabs +
      '\nfirst parsed: ' + JSON.stringify(items[0] || {}).slice(0, 500) +
      '\n\nfirst row text: ' + (first ? (first.innerText || '').replace(/\n/g, ' | ').slice(0, 300) : '') +
      '\n\nfirst row html: ' + (first ? first.outerHTML.slice(0, 1000) : '');
  }
  chrome.runtime.onMessage.addListener((msg, sender, reply) => {
    if (msg.type === 'everything') { scanEverything(); reply({ started: true }); }
    else if (msg.type === 'auto') { scanCurrent(); reply({ started: true }); }
    else if (msg.type === 'scan') { const f = collect(null); merge(f).then(() => setState('Saved ' + Object.keys(f).length + ' items currently shown.')); reply({ started: true }); }
    else if (msg.type === 'debug') reply({ text: debugText() });
  });
  if (typeof module !== 'undefined') module.exports = { parseTokens, daysFrom };
})();
