// Reads listings from your own Depop shop page (depop.com/<your-username>/). Read-only: it only scrolls and clicks the
// Selling / Sold tabs. It never edits, boosts, marks sold or deletes anything.
(() => {
  const PLATFORM = 'depop';
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const get = k => new Promise(r => chrome.storage.local.get(k, r));
  const set = o => new Promise(r => chrome.storage.local.set(o, r));
  const PRICE = /^(US)?\$\s?[\d,]+(\.\d{1,2})?$/;
  const SIZE = /^(XXS|XS|S|M|L|XL|XXL|XXXL|\d{1,2}XL|OS|One size|\d{1,2}(\.\d)?|US \d{1,2}(\.\d)?|W\d{2}.*|\d{2}x\d{2})$/i;
  const BADGE = /^(Boosted|Sold|Reserved|Draft|Hidden)$/i;
  let running = false;

  // Only real product pages: their slug has a dash ("shotech-sanrio-bag"). Skips links like /products/create (Sell now).
  const slugOf = a => { const m = (a.href || '').match(/\/products\/([^/?#]+)/); return m && m[1].includes('-') && !/^(create|new|edit)$/i.test(m[1]) ? m[1] : null; };
  // "shotech-sanrio-hello-kitty-bag-1a2b" -> "sanrio hello kitty bag"
  function titleFromSlug(slug) {
    const user = (location.pathname.split('/').filter(Boolean)[0] || '').toLowerCase();
    let s = slug.toLowerCase();
    if (user && s.startsWith(user + '-')) s = s.slice(user.length + 1);
    return s.replace(/-[0-9a-f]{3,6}$/, '').replace(/-/g, ' ').trim();
  }
  // Pure parser for the text lines on one tile: brand, optional size, price, badges.
  function parseTokens(tokens) {
    const pi = tokens.findIndex(t => PRICE.test(t));
    const prices = tokens.filter(t => PRICE.test(t)).map(t => t.replace(/[^\d.]/g, ''));
    const before = (pi >= 0 ? tokens.slice(0, pi) : tokens).filter(t => !BADGE.test(t));
    let brand = '', size = '';
    if (before.length >= 2 && SIZE.test(before[before.length - 1])) { size = before.pop(); }
    brand = before[0] || '';
    const badges = tokens.filter(t => BADGE.test(t)).map(t => t.toLowerCase());
    return {
      brand, size,
      price: prices.length ? prices[prices.length - 1] : '',            // discounted price is shown last
      original_price: prices.length > 1 ? prices[0] : '',
      boosted: badges.includes('boosted') ? 'yes' : '',
      sold: badges.includes('sold')
    };
  }
  function tiles() {
    const byId = new Map();
    document.querySelectorAll('a[href*="/products/"]').forEach(a => { const id = slugOf(a); if (id && !byId.has(id)) byId.set(id, a); });
    return byId;
  }
  function collect(label) {
    const out = {};
    tiles().forEach((a, id) => {
      // the tile is the link itself, or its parent if the price sits beside the link
      let el = a;
      if (!PRICE.test((a.innerText || '').split('\n').map(t => t.trim()).find(t => PRICE.test(t)) || '') && a.parentElement) el = a.parentElement;
      const tokens = (el.innerText || '').split('\n').map(t => t.trim()).filter(Boolean);
      const f = parseTokens(tokens);
      const img = el.querySelector('img');
      const alt = img ? (img.alt || '').trim() : '';
      const title = alt && !/^(product|image|photo)/i.test(alt) ? alt : titleFromSlug(id);
      out[id] = {
        platform: PLATFORM, item_id: id, title, price: f.price, original_price: f.original_price,
        status: f.sold ? 'sold' : (label || 'active'), brand: f.brand, size: f.size, boosted: f.boosted,
        likes: '', clicks: '', views: '',
        url: 'https://www.depop.com/products/' + id + '/',
        image_url: img ? (img.currentSrc || img.src) : '',
        details: tokens.join(' | ').slice(0, 300), scraped_at: new Date().toISOString()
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
  // Depop loads more items as you scroll. Scroll until the count stops growing.
  async function loadAll(since, label) {
    let last = -1, same = 0;
    for (let i = 0; i < 200 && same < 4; i++) {
      if (await cancelled(since)) return false;
      window.scrollTo(0, document.body.scrollHeight);
      await sleep(1300);
      const more = [...document.querySelectorAll('button,a')].find(b => /^(load|show|see) more$/i.test((b.innerText || '').trim()));
      if (more) { more.click(); await sleep(1300); }
      const n = tiles().size;
      await setState((label || 'this tab') + ': ' + n + ' items loaded so far...');
      if (n === last) same++; else { same = 0; last = n; }
    }
    window.scrollTo(0, 0);
    return true;
  }
  function findTab(re) {
    const c = [...document.querySelectorAll('button,a,[role="tab"],[role="button"]')]
      .filter(el => re.test((el.textContent || '').trim()));
    return c[0] || null;
  }
  async function scanCurrent() {
    if (running) return; running = true; const since = Date.now();
    try {
      if (await loadAll(since, null)) {
        const found = collect(null); await merge(found);
        await setState('Saved ' + Object.keys(found).length + ' Depop items from this page. Download the CSV.');
      } else await setState('Stopped.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  async function scanEverything() {
    if (running) return; running = true; const since = Date.now(); const log = [];
    try {
      const tabs = [['active', /^(selling|active)(\s*\(\d+.*\))?$/i], ['sold', /^sold( items)?(\s*\(\d+.*\))?$/i]];
      for (const [label, re] of tabs) {
        if (await cancelled(since)) { await setState('Stopped. Done so far: ' + log.join(', ')); running = false; return; }
        const tab = findTab(re);
        if (tab) { tab.click(); await sleep(2500); }
        else if (label !== 'active') { log.push(label + ' tab not found'); continue; }
        if (!(await loadAll(since, label))) { await setState('Stopped. Done so far: ' + log.join(', ')); running = false; return; }
        const found = collect(label); await merge(found);
        log.push(label + ' ' + Object.keys(found).length);
      }
      await setState('Finished: ' + log.join(', ') + '. Download the CSV.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  function debugText() {
    const t = tiles(), first = [...t.values()][0];
    const items = Object.values(collect(null));
    const tabs = 'Selling: ' + (findTab(/^(selling|active)/i) ? 'found' : 'NOT found') + ', Sold: ' + (findTab(/^sold/i) ? 'found' : 'NOT found');
    return 'URL: ' + location.pathname + '\nproduct links: ' + t.size + '\ntabs: ' + tabs +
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
  if (typeof module !== 'undefined') module.exports = { parseTokens, titleFromSlug };
})();
