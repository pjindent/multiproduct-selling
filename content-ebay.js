// Reads listings from your own eBay Seller Hub listing pages (ebay.com/sh/lst/active, /unsold, /sold).
// Read-only: it only scrolls and clicks Next page. It never edits, revises, promotes, sends offers or ends listings.
(() => {
  const PLATFORM = 'ebay';
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const get = k => new Promise(r => chrome.storage.local.get(k, r));
  const set = o => new Promise(r => chrome.storage.local.set(o, r));
  const PRICE = /\$\s?([\d,]+\.\d{2})/;
  let running = false;
  const norm = p => p.replace(/\/+$/, '');

  function statusFromUrl() {
    const p = location.pathname.toLowerCase();
    if (p.includes('/sold')) return 'sold';
    if (p.includes('/unsold')) return 'inactive';
    if (p.includes('/scheduled')) return 'scheduled';
    if (p.includes('/drafts')) return 'draft';
    return 'active';
  }
  const idOf = a => { const m = (a.href || '').match(/\/itm\/(?:[^/]+\/)?(\d{9,})/); return m ? m[1] : null; };

  // Pure parser for the text of one table row, used when the header can't be mapped.
  function parseTokens(tokens) {
    const flat = tokens.join(' | ');
    const idm = flat.match(/(Buy It Now|Auction)[^|]*?·\s*(\d{12})/);
    const pm = flat.match(PRICE);
    const ad = flat.match(/(?:Your|Dynamic) ad rate:\s*([\d.]+)%/i);
    const promo = flat.match(/General:\s*(\w+)/i);
    return {
      item_id: idm ? idm[2] : '', format: idm ? idm[1] : '', price: pm ? pm[1].replace(/,/g, '') : '',
      best_offer: /or Best Offer/i.test(flat) ? 'yes' : '', ad_rate: ad ? ad[1] : '', promoted: promo ? promo[1] : ''
    };
  }
  // Map the table header to column positions so quantity, views and watchers land in the right fields.
  function headerMap(table) {
    const map = {};
    const ths = table ? [...table.querySelectorAll('thead th')] : [];
    ths.forEach((th, i) => {
      const t = (th.innerText || '').replace(/\s+/g, ' ').trim().toLowerCase();
      if (/custom label|sku/.test(t)) map.sku = i;
      else if (/current price|sold price|price/.test(t) && map.price == null) map.price = i;
      else if (/available quantity|quantity/.test(t) && map.qty == null) map.qty = i;
      else if (/^views/.test(t)) map.views = i;
      else if (/^watche/.test(t)) map.watchers = i;
      else if (/sold date|date sold|end date/.test(t)) map.date = i;
      else if (/^sold quantity|^sold$/.test(t)) map.sold_qty = i;
    });
    return map;
  }
  const cellText = (cells, i) => i == null || !cells[i] ? '' : (cells[i].innerText || '').replace(/\s+/g, ' ').trim();
  function collect(label) {
    const status = label || statusFromUrl();
    const out = {};
    const seen = new Set();
    document.querySelectorAll('a[href*="/itm/"]').forEach(a => {
      const id = idOf(a); if (!id || seen.has(id)) return;
      const row = a.closest('tr'); if (!row) return;
      seen.add(id);
      const cells = [...row.children];
      const hm = headerMap(row.closest('table'));
      const tokens = (row.innerText || '').split('\n').map(t => t.trim()).filter(Boolean);
      const f = parseTokens(tokens);
      const titleLink = [...row.querySelectorAll('a[href*="/itm/"]')].map(x => (x.innerText || '').trim()).sort((x, y) => y.length - x.length)[0] || '';
      const priceCell = cellText(cells, hm.price);
      const pm = priceCell.match(PRICE);
      const intOf = s => { const m = (s || '').match(/^(\d[\d,]*)/); return m ? m[1].replace(/,/g, '') : ''; };
      const img = row.querySelector('img');
      out[id] = {
        platform: PLATFORM, item_id: id, title: titleLink, price: pm ? pm[1].replace(/,/g, '') : f.price, status,
        format: f.format, best_offer: f.best_offer, quantity: intOf(cellText(cells, hm.qty)),
        sku: cellText(cells, hm.sku).replace(/^-+$/, ''), likes: intOf(cellText(cells, hm.watchers)), clicks: '',
        views: intOf(cellText(cells, hm.views)), promoted: f.promoted, ad_rate: f.ad_rate,
        sold_date: status === 'sold' ? cellText(cells, hm.date) : '',
        url: 'https://www.ebay.com/itm/' + id, image_url: img ? (img.currentSrc || img.src) : '',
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
  async function waitForItems() {
    for (let i = 0; i < 30; i++) { if (document.querySelector('a[href*="/itm/"]')) break; await sleep(500); }
    await sleep(1000);
  }
  async function lazyScroll() {
    const h = document.body.scrollHeight;
    for (let y = 0; y < h; y += 800) { window.scrollTo(0, y); await sleep(100); }
    await sleep(500); window.scrollTo(0, 0);
  }
  // Seller Hub's Next arrow is labelled things like "Go to next page" or "Next page", or has class pagination__next.
  function nextControl() {
    const els = [...document.querySelectorAll('a, button')];
    const ok = el => !el.disabled && el.getAttribute('aria-disabled') !== 'true' && !/disabled/.test(el.className || '');
    const label = el => (el.getAttribute('aria-label') || el.getAttribute('title') || (el.innerText || '').trim());
    return els.find(el => ok(el) && /pagination__next|next-page/i.test(el.className || '')) ||
           els.find(el => ok(el) && /\bnext\b/i.test(label(el)) && !/offer|step/i.test(label(el))) || null;
  }
  // "Results: 1-200 of 330" -> { to: 200, of: 330 }
  function resultsRange() {
    const m = (document.body.innerText || '').match(/Results:\s*([\d,]+)\s*[-\u2013]\s*([\d,]+)\s*of\s*([\d,]+)/i);
    return m ? { from: +m[1].replace(/,/g, ''), to: +m[2].replace(/,/g, ''), of: +m[3].replace(/,/g, '') } : null;
  }
  // Fallback when there is no Next control: Seller Hub pages with ?offset=&limit=.
  function goToOffset(offset, limit) {
    const u = new URL(location.href); u.searchParams.set('offset', offset); u.searchParams.set('limit', limit); location.href = u.href;
  }
  const idsNow = () => [...document.querySelectorAll('a[href*="/itm/"]')].map(idOf).filter(Boolean).sort().join(',');

  // Multi-page scan. State lives in storage so it survives page reloads between pages and tabs.
  async function step() {
    if (running) return;
    const { ebay_auto: auto } = await get('ebay_auto');
    if (!auto || !auto.on || norm(location.pathname) !== norm(auto.path)) return;
    running = true;
    try {
      for (;;) {
        await waitForItems(); await lazyScroll();
        const found = collect(auto.status); const ids = Object.keys(found);
        const fresh = ids.filter(i => !auto.seen.includes(i));
        await merge(found); fresh.forEach(i => auto.seen.push(i));
        auto.page = (auto.page || 1);
        await set({ ebay_auto: auto });
        await setState(auto.status + ' page ' + auto.page + ': ' + auto.seen.length + ' items so far...');
        const { cancel_ou } = await get('cancel_ou');
        if (cancel_ou && cancel_ou > (auto.started || 0)) { auto.on = false; await set({ ebay_auto: auto }); await setState('Stopped. ' + auto.seen.length + ' items saved.'); running = false; return; }
        const rr = resultsRange();
        if (!ids.length || !fresh.length || auto.page >= 50 || (rr && rr.to >= rr.of)) break;
        auto.page++; await set({ ebay_auto: auto });
        await setState(auto.status + ': ' + auto.seen.length + (rr ? ' of ' + rr.of : '') + ' items so far. Moving to page ' + auto.page + '...');
        const before = idsNow();
        await sleep(1500 + Math.random() * 1500);
        const nx = nextControl();
        if (!nx) { running = false; goToOffset(rr ? rr.to : auto.seen.length, rr ? rr.to - rr.from + 1 : 200); return; }
        nx.click();                                   // may reload the page; step() then resumes from storage
        let changed = false;
        for (let i = 0; i < 30 && !changed; i++) { await sleep(500); changed = idsNow() !== before; }
        if (!changed) { running = false; goToOffset(rr ? rr.to : auto.seen.length, rr ? rr.to - rr.from + 1 : 200); return; }
      }
      auto.log = auto.log || []; auto.log.push(auto.status + ' ' + auto.seen.length);
      if (auto.queue && auto.queue.length) {
        const next = auto.queue.shift();
        Object.assign(auto, { path: next.path, status: next.status, seen: [], page: 1 });
        await set({ ebay_auto: auto });
        await setState('Done so far: ' + auto.log.join(', ') + '. Moving to ' + next.status + '...');
        running = false;
        await sleep(2000);
        location.href = new URL(next.path, location.origin).href;
        return;
      }
      auto.on = false; await set({ ebay_auto: auto });
      await setState('Finished: ' + auto.log.join(', ') + '. Download the CSV.');
    } catch (e) { await setState('Scan error: ' + e.message); }
    running = false;
  }
  function debugText() {
    const links = [...document.querySelectorAll('a[href*="/itm/"]')];
    const row = links[0] ? links[0].closest('tr') : null;
    const items = Object.values(collect(null));
    return 'URL: ' + location.pathname + location.search + '\nitem links: ' + links.length + '\nparsed: ' + items.length +
      '\nheader map: ' + JSON.stringify(headerMap(row ? row.closest('table') : null)) +
      '\nresults: ' + JSON.stringify(resultsRange()) + '\nnext control: ' + (nextControl() ? nextControl().outerHTML.slice(0, 200) : 'none') +
      '\nfirst parsed: ' + JSON.stringify(items[0] || {}).slice(0, 500) +
      '\n\nrow text: ' + (row ? (row.innerText || '').replace(/\n/g, ' | ').slice(0, 300) : '');
  }
  if (typeof chrome !== 'undefined' && chrome.runtime && chrome.runtime.onMessage) {
    chrome.runtime.onMessage.addListener((msg, sender, reply) => {
      if (msg.type === 'everything' || msg.type === 'auto') {
        const all = [{ status: 'active', path: '/sh/lst/active' }, { status: 'inactive', path: '/sh/lst/unsold' }, { status: 'sold', path: '/sh/lst/sold' }];
        const q = msg.type === 'auto' ? [{ status: statusFromUrl(), path: location.pathname }] : all;
        const first = q.shift();
        set({ ebay_auto: { started: Date.now(), on: true, path: first.path, status: first.status, queue: q, seen: [], page: 1, log: [] } }).then(() => {
          if (norm(location.pathname) === norm(first.path)) step(); else location.href = new URL(first.path, location.origin).href;
        });
        reply({ started: true });
      } else if (msg.type === 'scan') { const f = collect(null); merge(f).then(() => setState('Saved ' + Object.keys(f).length + ' items on this page.')); reply({ started: true }); }
      else if (msg.type === 'debug') reply({ text: debugText() });
    });
    step();   // continues a scan after each page load
  }
  if (typeof module !== 'undefined') module.exports = { parseTokens };
})();
