// Reads listings from your own Mercari "My listings" pages. Read-only: it never edits, lists, deactivates or deletes.
(() => {
  const PLATFORM = 'mercari';
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const get = k => new Promise(r => chrome.storage.local.get(k, r));
  const set = o => new Promise(r => chrome.storage.local.set(o, r));
  let running = false;
  let statusOverride = null;
  const norm = p => p.replace(/\/+$/, '');

  function statusFromUrl() {
    const p = location.pathname.toLowerCase();
    if (p.includes('/complete')) return 'sold';
    if (p.includes('/inactive')) return 'inactive';
    if (p.includes('/draft')) return 'draft';
    if (p.includes('/active')) return 'active';
    return 'unknown';
  }
  // "1.5K" -> 1500, "N/A" or "-" -> ''
  const num = t => {
    const m = String(t || '').trim().match(/^([\d,.]+)\s*([KkMm]?)$/);
    if (!m) return '';
    const n = parseFloat(m[1].replace(/,/g, '')) * ({ k: 1e3, m: 1e6 }[m[2].toLowerCase()] || 1);
    return String(Math.round(n));
  };
  // Row text looks like: [SOLD | note |] title | $117.00 | likes | clicks | views | date-or-dash | buttons.
  // The listing price is the first "$" token AFTER the title, so a "$398" inside the title is ignored.
  function parseRow(tokens, title) {
    let ti = title ? tokens.findIndex(t => t === title) : -1;
    if (ti < 0 && title) ti = tokens.findIndex(t => t.startsWith(title.slice(0, 20)));
    let pi = -1;
    for (let i = ti + 1; i < tokens.length; i++) if (/^\$\s?[\d,]*(\.\d{1,2})?$/.test(tokens[i])) { pi = i; break; }
    if (pi < 0) return { price: '', likes: '', clicks: '', views: '', date: '' };
    const price = tokens[pi].replace(/[$,\s]/g, '');
    const [likes, clicks, views, date] = tokens.slice(pi + 1, pi + 5);
    return { price, likes: num(likes), clicks: num(clicks), views: num(views), date: date && date !== '-' ? date : '' };
  }
  const idOf = a => { const m = (a.href || '').match(/\/item\/(m\d+)/); return m ? m[1] : null; };
  function distinctIds(el) {
    const s = new Set();
    el.querySelectorAll('a[href*="/item/"]').forEach(a => { const i = idOf(a); if (i) s.add(i); });
    return s;
  }
  // Climb from the link to the biggest element that still holds only this one item: that is the table row.
  function rowOf(a) {
    let el = a;
    for (let i = 0; i < 12 && el.parentElement; i++) {
      if (distinctIds(el.parentElement).size > 1) break;
      el = el.parentElement;
    }
    return el;
  }
  function collect() {
    const status = statusOverride || statusFromUrl();
    const byId = {};
    document.querySelectorAll('a[href*="/item/"]').forEach(a => {
      const id = idOf(a); if (!id) return;
      (byId[id] = byId[id] || []).push(a);
    });
    const out = {};
    Object.entries(byId).forEach(([id, links]) => {
      const row = rowOf(links[0]);
      const tokens = (row.innerText || '').split('\n').map(t => t.trim()).filter(Boolean);
      let title = links.map(a => (a.innerText || '').trim()).sort((x, y) => y.length - x.length)[0] || '';
      const img = row.querySelector('img');
      if (!title && img) title = img.alt || '';
      const f = parseRow(tokens, title);
      if (!f.price) {
        for (const inp of row.querySelectorAll('input')) {
          if (inp.type === 'checkbox') continue;
          if (/^[\d,]+(\.\d+)?$/.test((inp.value || '').trim())) { f.price = inp.value.replace(/,/g, ''); break; }
        }
      }
      out[id] = {
        platform: PLATFORM, item_id: id, title, price: f.price, status, likes: f.likes, clicks: f.clicks, views: f.views,
        sold_date: /sold/.test(status) ? f.date : '', last_activity: /sold/.test(status) ? '' : f.date,
        url: 'https://www.mercari.com/us/item/' + id + '/',
        image_url: img ? (img.currentSrc || img.src) : '',
        details: tokens.join(' | ').slice(0, 300), scraped_at: new Date().toISOString()
      };
    });
    return out;
  }
  function setState(s) { return set({ scan_state: s }); }
  async function merge(found) {
    const d = await get('items'); const all = d.items || {};
    Object.values(found).forEach(it => { all[it.platform + ':' + it.item_id] = it; });
    await set({ items: all });
  }
  async function waitForItems() {
    for (let i = 0; i < 24; i++) {
      if (document.querySelector('a[href*="/item/"]')) break;
      await sleep(500);
    }
    await sleep(800);
  }
  async function lazyScroll() {
    const h = document.body.scrollHeight;
    for (let y = 0; y < h; y += 600) { window.scrollTo(0, y); await sleep(120); }
    await sleep(500); window.scrollTo(0, 0);
  }
  const curPage = () => parseInt(new URL(location.href).searchParams.get('page') || '1', 10) || 1;
  function maxPage() {
    let m = 0;
    document.querySelectorAll('a[href*="page="]').forEach(a => {
      const x = (a.href.match(/[?&]page=(\d+)/) || [])[1]; if (x) m = Math.max(m, parseInt(x, 10));
    });
    return m;
  }
  // Mercari's listing pages may page with a "Next" button instead of ?page= links. Find it if it exists.
  function nextControl() {
    const els = [...document.querySelectorAll('button, a, [role="button"]')];
    const ok = el => !el.disabled && el.getAttribute('aria-disabled') !== 'true' && el.offsetParent !== null;
    return els.find(el => ok(el) && /next/i.test(el.getAttribute('aria-label') || '')) ||
           els.find(el => ok(el) && /^(next|next page|›|»|>)$/i.test((el.innerText || '').trim())) || null;
  }
  const idsNow = () => [...distinctIds(document)].sort().join(',');
  // Click Next and wait for the list to change. Returns false if nothing changed.
  async function clickNext() {
    const btn = nextControl(); if (!btn) return false;
    const before = idsNow();
    btn.click();
    for (let i = 0; i < 30; i++) { await sleep(500); if (idsNow() && idsNow() !== before) { await sleep(800); return true; } }
    return false;
  }
  function goToPage(n) { const u = new URL(location.href); u.searchParams.set('page', n); location.href = u.href; }

  async function step() {
    if (running) return;
    const { auto } = await get('auto');
    if (!auto || !auto.on || norm(location.pathname) !== norm(auto.path)) return;
    statusOverride = auto.status || null;
    running = true;
    try {
      if (!auto.started) {            // first run: make sure we begin at page 1
        auto.started = true; await set({ auto });
        if (curPage() !== 1) { goToPage(1); return; }
      }
      await waitForItems(); await lazyScroll();
      const found = collect(); const ids = Object.keys(found);
      const fresh = ids.filter(i => !auto.seen.includes(i));
      await merge(found);
      fresh.forEach(i => auto.seen.push(i));
      const page = curPage(), mp = maxPage(), label = auto.status || statusFromUrl();
      const done = !ids.length || !fresh.length || (mp > 1 && page >= mp) || (auto.page || page) >= 80;
      if (done) {
        auto.log = auto.log || []; auto.log.push(label + ' ' + auto.seen.length);
        if (auto.queue && auto.queue.length) {
          const next = auto.queue.shift();
          auto.path = next.path; auto.status = next.label; auto.seen = []; auto.started = true; auto.page = 0;
          await set({ auto });
          await setState({ msg: 'Done so far: ' + auto.log.join(', ') + '. Moving to ' + next.label + '...' });
          await sleep(2000);
          const u = new URL(next.path, location.origin); u.searchParams.set('page', '1'); location.href = u.href;
          return;
        }
        auto.on = false; await set({ auto });
        await setState({ msg: 'Finished: ' + auto.log.join(', ') + '. Download the CSV, or scan another tab.' });
      } else {
        auto.page = (auto.page || page) + 1;
        await set({ auto });
        await setState({ msg: label + ' page ' + (auto.page - 1) + (mp ? ' of ' + mp : '') + ': ' + auto.seen.length + ' items so far. Moving on...' });
        await sleep(2000 + Math.random() * 1500);
        if (mp > 1) { goToPage(page + 1); return; }   // the page has ?page= links: follow them
        running = false;
        if (await clickNext()) return step();          // in-page Next button: stay on this page load
        goToPage(page + 1);                            // last resort: try ?page=N
        return;
      }
    } catch (e) { await setState({ msg: 'Scan error: ' + e.message }); }
    running = false;
  }
  function sidebarLink(re) {
    const a = [...document.querySelectorAll('a[href*="/mypage"]')].find(x => re.test((x.innerText || '').trim()));
    return a ? new URL(a.href).pathname : null;
  }
  async function scanOne() {
    await waitForItems(); await lazyScroll();
    const found = collect(); await merge(found);
    await setState({ msg: 'Saved ' + Object.keys(found).length + ' items from this page (' + statusFromUrl() + ').' });
  }
  function debugText() {
    const links = [...document.querySelectorAll('a[href*="/item/"]')];
    const first = links[0];
    const row = first ? rowOf(first) : null;
    const items = Object.values(collect());
    return 'URL: ' + location.pathname + location.search + '\nitem links: ' + links.length + '\nparsed: ' + items.length +
      '\nmax page: ' + maxPage() + '\nnext control: ' + (nextControl() ? (nextControl().outerHTML || '').slice(0, 200) : 'none') + '\nfirst parsed: ' + JSON.stringify(items[0] || {}).slice(0, 500) +
      '\n\nrow text: ' + (row ? (row.innerText || '').replace(/\n/g, ' | ').slice(0, 300) : '') +
      '\n\nrow html: ' + (row ? row.outerHTML.slice(0, 1000) : '');
  }
  chrome.runtime.onMessage.addListener((msg, sender, reply) => {
    if (msg.type === 'everything') {
      const q = [
        { label: 'active', path: sidebarLink(/^active\b/i) || '/mypage/listings/active/' },
        { label: 'inactive', path: sidebarLink(/^inactive\b/i) || '/mypage/listings/inactive/' },
        { label: 'sold', path: sidebarLink(/^complete\b/i) || '/mypage/listings/complete/' }
      ];
      const ip = sidebarLink(/^in progress\b/i);
      if (ip) q.push({ label: 'sold_in_progress', path: ip });
      const first = q.shift();
      set({ auto: { on: true, path: first.path, status: first.label, queue: q, seen: [], started: false, log: [] } }).then(() => {
        if (norm(location.pathname) === norm(first.path)) step();
        else { const u = new URL(first.path, location.origin); u.searchParams.set('page', '1'); location.href = u.href; }
      });
      reply({ started: true });
    } else if (msg.type === 'auto') {
      set({ auto: { on: true, path: location.pathname, seen: [], started: false } }).then(() => { step(); });
      reply({ started: true });
    } else if (msg.type === 'scan') { scanOne(); reply({ started: true }); }
    else if (msg.type === 'debug') reply({ text: debugText() });
  });
  step();   // continues an automatic scan after each page load
})();
