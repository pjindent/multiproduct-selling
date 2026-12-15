const $ = id => document.getElementById(id);
function refresh() {
  chrome.storage.local.get(['items', 'scan_state'], d => {
    const items = Object.values(d.items || {});
    const c = {};
    items.forEach(i => { const k = i.platform + ' / ' + i.status; c[k] = (c[k] || 0) + 1; });
    $('counts').textContent = items.length ? 'Saved so far: ' + items.length + '\n' +
      Object.entries(c).map(([k, v]) => k + ': ' + v).join('\n') : 'Nothing saved yet.';
    if (d.scan_state && d.scan_state.msg) $('msg').textContent = d.scan_state.msg;
  });
}
async function send(msg) {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab || !/^https:\/\/(www\.)?(mercari|offerup|depop|vinted|ebay)\.com\//.test(tab.url || '')) {
    $('msg').textContent = 'Switch to your Mercari, OfferUp, Depop, Vinted or eBay tab first.'; return null;
  }
  try { return await chrome.tabs.sendMessage(tab.id, msg); }
  catch (e) { $('msg').textContent = 'Could not reach the page. Refresh the tab and try again.'; return null; }
}
$('every').onclick = async () => { $('out').style.display = 'none'; await send({ type: 'everything' }); };
$('auto').onclick = async () => { $('out').style.display = 'none'; await send({ type: 'auto' }); };
$('stop').onclick = () => chrome.storage.local.get(['auto', 'ebay_auto'], d => {
  const o = { cancel_ou: Date.now(), scan_state: { msg: 'Stopping...' } };
  if (d.auto) { d.auto.on = false; o.auto = d.auto; }
  if (d.ebay_auto) { d.ebay_auto.on = false; o.ebay_auto = d.ebay_auto; }
  chrome.storage.local.set(o);
});
$('scan').onclick = async () => { $('out').style.display = 'none'; await send({ type: 'scan' }); };
$('dbg').onclick = async () => {
  const r = await send({ type: 'debug' });
  if (r) { $('out').style.display = 'block'; $('out').value = r.text; $('out').select(); }
};
$('clr').onclick = () => chrome.storage.local.remove(['items', 'scan_state', 'auto', 'ebay_auto', 'cancel_ou'], refresh);
$('csv').onclick = () => {
  chrome.storage.local.get('items', d => {
    const items = Object.values(d.items || {});
    if (!items.length) { $('msg').textContent = 'Nothing to download yet.'; return; }
    const cols = ['platform', 'item_id', 'title', 'price', 'original_price', 'status', 'brand', 'size', 'condition', 'boosted', 'likes', 'clicks', 'views', 'quantity', 'sku', 'format', 'best_offer', 'promoted', 'ad_rate', 'sold_date', 'last_activity', 'category', 'posted', 'days_listed', 'conversations', 'url', 'image_url', 'details', 'scraped_at'];
    const q = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
    const csv = [cols.join(',')].concat(items.map(i => cols.map(c => q(i[c])).join(','))).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob(['\ufeff' + csv], { type: 'text/csv' }));
    a.download = 'listings-export.csv';
    document.body.appendChild(a); a.click(); a.remove();
  });
};
refresh();
setInterval(refresh, 700);
