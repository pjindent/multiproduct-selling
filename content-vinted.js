// Reads listings from your own Vinted profile page (vinted.com/member/<your-id>). Read-only: it only scrolls and clicks
// the Active / Drafts / Sold filters. It never edits, bumps, hides or deletes anything.
(() => {
  const PLATFORM = 'vinted';
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const get = k => new Promise(r => chrome.storage.local.get(k, r));
  const set = o => new Promise(r => chrome.storage.local.set(o, r));
  const PRICE = /^(US)?\$\s?[\d,]+(\.\d{1,2})?$/;
  const BADGE = /^(Draft|Sold|Reserved|Hidden|Bumped|Under review)$/i;
  let running = false;

  function hash(s) { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return Math.abs(h).toString(36); }
  // Pure parser for the text lines on one tile.
  function parseTokens(tokens) {
    const prices = tokens.filter(t => PRICE.test(t)).map(t => t.replace(/[^\d.]/g, ''));
    let views = '', favorites = '';
    for (const t of tokens) {
      let m;
      if ((m = t.match(/^(\d+)\s+views?$/i))) views = m[1];
      if ((m = t.match(/^(\d+)\s+favou?rites?$/i))) favorites = m[1];
    }
    const badge = (tokens.find(t => BADGE.test(t)) || '').toLowerCase();
    return { price: prices[0] || '', views, favorites, badge };
  }
  // Vinted's photo alt text often reads "Title, brand: X, condition: Y, size: Z, $9.00". Pull fields out of it.
  function parseAlt(alt) {
    const out = { title: '', brand: '', condition: '', size: '' };
    if (!alt) return out;
    const parts = alt.split(/,\s*(?=(?:brand|condition|size|\$)[:\s\d])/i);
    out.title = (parts[0] || '').trim();
    parts.slice(1).forEach(p => {
      const m = p.match(/^(brand|condition|size):\s*(.+)$/i);
      if (m) out[m[1].toLowerCase()] = m[2].trim();
    });
    return out;
  }
  const priceLeaves = () => [...document.querySelectorAll('main *, body *')].filter(el => el.children.length === 0 && PRICE.test((el.textContent || '').trim()));
  // A tile is the biggest element around one price that holds no other price.
  function rows() {
    const leaves = [...new Set(priceLeaves())], out = [], seen = new Set();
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
      const a = row.querySelector('a[href*="/items/"]');
      const img = row.querySelector('img');
      const meta = parseAlt(img ? (img.alt || '').trim() : '');
      if (!meta.title && a) meta.title = (a.getAttribute('title') || '').split(',')[0].trim();
      let id, url = '';
      const m = a && a.href.match(/\/items\/(\d+)/);
      if (m) { id = m[1]; url = 'https://www.vinted.com/items/' + id; }
      else { const k = meta.title + '|' + f.price + '|' + (img ? img.src : ''); occ[k] = (occ[k] || 0) + 1; id = 'vt-' + hash(k) + '-' + occ[k]; }
      const status = f.badge === 'draft' ? 'draft' : f.badge === 'sold' ? 'sold' : f.badge === 'hidden' ? 'inactive' : (label || 'active');
      out[id] = {
        platform: PLATFORM, item_id: id, title: meta.title, price: f.price, status,
        brand: meta.brand, size: meta.size, condition: meta.condition,
        likes: f.favorites, clicks: '', views: f.views, url,
        image_url: img ? (img.currentSrc || img.src) : '', details: tokens.join(' | ').slice(0, 300), scraped_at: new Date().toISOString()
      };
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
    const c = [...document.querySelectorAll('button,a,[role="tab"],[role="button"],label,span')]
      .filter(el => (el.textContent || '').trim().toLowerCase() === l && el.children.length <= 1);
    return c.find(el => /^(BUTTON|A|LABEL)$/.test(el.tagName) || el.getAttribute('role')) || c[0] || null;
  }
  async function scanCurrent() {
    if (running) return; running = true; const since = Date.now();
    try {
      if (await loadAll(since, null)) {
        const found = collect(null); await merge(found);
        await setState('Saved ' + Object.keys(found).length + ' Vinted items from this view. Download the CSV.');
      } else await setState('Stopped.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  async function scanEverything() {
    if (running) return; running = true; const since = Date.now(); const log = [];
    try {
      for (const [tabName, label] of [['Active', 'active'], ['Drafts', 'draft'], ['Sold', 'sold']]) {
        if (await cancelled(since)) { await setState('Stopped. Done so far: ' + log.join(', ')); running = false; return; }
        const tab = findTab(tabName);
        if (!tab) { log.push(label + ' filter not found'); continue; }
        tab.click(); await sleep(2500);
        if (!(await loadAll(since, label))) { await setState('Stopped. Done so far: ' + log.join(', ')); running = false; return; }
        const found = collect(label); await merge(found);
        log.push(label + ' ' + Object.keys(found).length);
      }
      await setState('Finished: ' + log.join(', ') + '. Download the CSV.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  function debugText() {
    const rs = rows(), first = rs[0];
    const tabs = ['Active', 'Drafts', 'Sold'].map(l => l + ': ' + (findTab(l) ? 'found' : 'NOT found')).join(', ');
    const items = Object.values(collect(null));
    return 'URL: ' + location.pathname + '\ntiles found: ' + rs.length + '\nfilters: ' + tabs +
      '\nfirst parsed: ' + JSON.stringify(items[0] || {}).slice(0, 500) +
      '\n\nfirst tile text: ' + (first ? (first.innerText || '').replace(/\n/g, ' | ').slice(0, 300) : '') +
      '\n\nfirst tile html: ' + (first ? first.outerHTML.slice(0, 1000) : '');
  }
  if (typeof chrome !== 'undefined' && chrome.runtime && chrome.runtime.onMessage) {
    chrome.runtime.onMessage.addListener((msg, sender, reply) => {
      if (msg.type === 'everything') { scanEverything(); reply({ started: true }); }
      else if (msg.type === 'auto') { scanCurrent(); reply({ started: true }); }
      else if (msg.type === 'scan') { const f = collect(null); merge(f).then(() => setState('Saved ' + Object.keys(f).length + ' items currently shown.')); reply({ started: true }); }
      else if (msg.type === 'debug') reply({ text: debugText() });
    });
  }
  if (typeof module !== 'undefined') module.exports = { parseTokens, parseAlt };
})();
