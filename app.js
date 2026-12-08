(() => {
'use strict';
/* ---------- helpers ---------- */
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const GBP = new Intl.NumberFormat('en-GB',{style:'currency',currency:'GBP'});
const GBP0 = new Intl.NumberFormat('en-GB',{style:'currency',currency:'GBP',maximumFractionDigits:0});
const money = (n, whole) => (whole ? GBP0 : GBP).format(Number(n) || 0);
const signed = (n, whole) => (n > 0 ? '+' : n < 0 ? '−' : '') + money(Math.abs(n), whole);
const pad = n => String(n).padStart(2,'0');
const isoOf = d => d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const todayISO = () => isoOf(new Date());
const mkey = iso => String(iso).slice(0,7);
const uid = () => Math.random().toString(36).slice(2,9) + Date.now().toString(36);
const clone = o => JSON.parse(JSON.stringify(o ?? null));
const sum = (arr, f = x => x) => arr.reduce((a, x) => a + (Number(f(x)) || 0), 0);
const parseISO = iso => { const [y,m,d] = String(iso).split('-').map(Number); return new Date(y, (m||1)-1, d||1); };
const daysUntil = iso => Math.round((parseISO(iso) - parseISO(todayISO())) / 864e5);
const fmtDate = (iso, opt) => iso ? parseISO(iso).toLocaleDateString('en-GB', opt || {day:'numeric', month:'short', year:'numeric'}) : '—';
const ord = n => { const s=['th','st','nd','rd'], v=n%100; return n + (s[(v-20)%10] || s[v] || s[0]); };
const addYear = iso => { const [y,m,d] = iso.split('-').map(Number); return `${y+1}-${pad(m)}-${pad(d)}`; };
const GENERIC = ['Groceries','Eating out','Shopping','Transport','Home & DIY','Health','Kids & family','Entertainment','Gifts','Income','Transfer','Other'];

/* ---------- state ---------- */
const S = {
  budget: null, account: null, insurance: null, pensions: null, paid: {months:{}}, months: {},
  mode: 'loading', loadedFin: false, loadedMonths: false,
  viewMonth: mkey(todayISO()), armedDelete: null
};
/* ---------- settings: fill in clientId after registering the page with Microsoft (see SETUP.md) ---------- */
const CONFIG = {
  clientId: 'abaf4538-33d7-4c40-97cf-5eb04b06feb0',
  authority: 'https://login.microsoftonline.com/consumers', // personal Microsoft accounts
  filePath: 'Dashboard/finances-data.json',                 // in your OneDrive
  scopes: ['Files.ReadWrite.All']                            // needed to open a file someone shared with you
};
const DOCS = ['budget', 'account', 'insurance', 'pensions', 'paid', 'home', 'layout', 'mortgages', 'savings'];
const LS_KEY = 'household-finances-cache-v1', FILE_KEY = 'household-finances-file-v1';
// which Microsoft account signed in on this device, so the page can sign it back in by itself (kept only on this device)
const HINT_KEY = 'household-finances-signin-hint', AUTO_KEY = 'household-finances-auto-signin';
const signinHint = () => { try { return localStorage.getItem(HINT_KEY) || ''; } catch { return ''; } };
const GRAPH = 'https://graph.microsoft.com/v1.0';
const G = { msal: null, account: null, driveId: null, itemId: null, etag: null, saving: null, pending: null };
// Someone the data file was shared with (it sits in another person's OneDrive) sees the Overview as view-only;
// every other tab stays editable. This only tidies the page: OneDrive itself still allows their edits.
const VIEWER_KEY = 'household-finances-viewer';
G.viewer = (() => { try { return localStorage.getItem(VIEWER_KEY) === '1'; } catch { return false; } })();
const ovLocked = () => G.viewer && route() === 'overview';
async function checkViewer() {
  if (G.viewerChecked || !G.driveId) return;
  try {
    const r = await gfetch(`${GRAPH}/me/drive?$select=id`); if (!r.ok) return;
    const j = await r.json(); if (!j.id) return;
    G.viewerChecked = true;
    const v = String(j.id).toLowerCase() !== String(G.driveId).toLowerCase();
    try { localStorage.setItem(VIEWER_KEY, v ? '1' : '0'); } catch {}
    if (v !== G.viewer) { G.viewer = v; render(); }
  } catch {}
}

/* ---------- persistence ---------- */
function snapshot() {
  const o = { kind: 'household-finances-data', version: 1, savedAt: new Date().toISOString() };
  for (const [k, v] of Object.entries(S.extra || {})) if (!(k in o)) o[k] = v;
  for (const n of DOCS) o[n] = S[n] == null ? null : S[n];
  o.months = S.months || {};
  return o;
}
function applyData(d) {
  for (const n of DOCS) if (d && d[n] != null) S[n] = d[n];
  const known = new Set([...DOCS, 'months', 'kind', 'version', 'savedAt', 'exportedAt']);
  if (d && d.kind === 'household-finances-data') S.extra = Object.fromEntries(Object.entries(d).filter(([k]) => !known.has(k)));
  S.paid = (d && d.paid) || S.paid || { months: {} };
  S.months = (d && d.months) || {};
 
}
function saveLocal() { try { localStorage.setItem(LS_KEY, JSON.stringify(snapshot())); } catch {} }
function loadLocal() { try { const v = JSON.parse(localStorage.getItem(LS_KEY) || 'null'); if (v) applyData(v); } catch {} }
// every change saves the whole file, a moment later, once (rapid changes are batched)
function writeDoc() {
  saveLocal();
  if (S.mode !== 'graph') return Promise.resolve();
  setSync('Saving…');
  if (!G.pending) G.pending = new Promise((res, rej) => setTimeout(() => { G.pending = null; flush().then(res, rej); }, 500));
  return G.pending;
}
const saveFin = () => writeDoc();
const saveMonth = () => writeDoc();

function setSync(t) { const el = $('#sync-state'); if (el) { el.textContent = t; $('#sync-sep').hidden = !t; } }
const itemUrl = () => `${GRAPH}/drives/${G.driveId}/items/${G.itemId}`;
function setFile(driveId, itemId) { G.driveId = driveId; G.itemId = itemId; try { localStorage.setItem(FILE_KEY, JSON.stringify({ driveId, itemId })); } catch {} }
async function token() {
  try { return (await G.msal.acquireTokenSilent({ scopes: CONFIG.scopes, account: G.account })).accessToken; }
  catch (e) { await G.msal.acquireTokenRedirect({ scopes: CONFIG.scopes, account: G.account }); throw e; }
}
async function gfetch(url, opts = {}) {
  const t = await token();
  return fetch(url, Object.assign({}, opts, { headers: Object.assign({ Authorization: 'Bearer ' + t }, opts.headers || {}), cache: 'no-store' }));
}
async function flush() {
  if (G.saving) await G.saving.catch(() => {});
  const body = JSON.stringify(snapshot(), null, 1);
  G.saving = (async () => {
    // If-Match: only save over the version this device last saw, so a change made elsewhere is never overwritten
    const r = await gfetch(`${itemUrl()}/content`, { method: 'PUT', headers: Object.assign({ 'Content-Type': 'application/json' }, G.etag ? { 'If-Match': G.etag } : {}), body });
    if (r.status === 412) { await loadRemote(true); toast('This was changed on another device, so the latest copy has been loaded. Please make your last change again.', true); throw { code: 'conflict' }; }
    if (!r.ok) throw { code: 'http', status: r.status };
    const j = await r.json(); G.etag = j.eTag || j['@odata.etag'] || null;
    setSync('Saved to OneDrive');
  })();
  return G.saving.catch(e => {
    if (e && e.code !== 'conflict') { setSync('Not saved'); toast('Couldn\'t save to OneDrive. Your change is kept on this device; it will save with your next change once you\'re online.', true); }
    throw e;
  });
}
async function loadRemote(quiet) {
  const m = await gfetch(itemUrl());
  if (m.status === 404) { localStorage.removeItem(FILE_KEY); G.driveId = G.itemId = null; return showSetup(); }
  if (!m.ok) throw { code: 'http', status: m.status };
  const meta = await m.json();
  const url = meta['@microsoft.graph.downloadUrl'];
  const c = url ? await fetch(url, { cache: 'no-store' }) : await gfetch(`${itemUrl()}/content`);
  if (!c.ok) throw { code: 'http', status: c.status };
  const text = await c.text();
  applyData(text.trim() ? JSON.parse(text) : {});
  G.etag = meta.eTag || null;
  saveLocal(); S.mode = 'graph'; S.loadedFin = S.loadedMonths = true;
  setSync('Saved to OneDrive');
  render();
  loadFeed(meta.parentReference);
  checkViewer();
}
/* ---------- Nationwide balance feed: balances.csv, copied into the Dashboard folder each morning ---------- */
// the file comes from Zoho Books (timestamp,account,balance,currency). Zoho's own Petty Cash and Undeposited Funds
// rows are ignored. The free plan has one bank feed, so every other account name is the Nationwide account,
// even if it's renamed in Zoho later.
const FEED_FILE = 'balances.csv', FEED_SYSTEM = ['petty cash', 'undeposited funds'];
async function loadFeed(parent) {
  try {
    const p = parent || {}; if (!p.driveId || !p.id) return;
    const get = name => gfetch(`${GRAPH}/drives/${p.driveId}/items/${p.id}:/${name}:/content`, { cache: 'no-store' }).then(r => r.ok ? r.text() : null, () => null);
    const [bal, tx, st] = await Promise.all([get(FEED_FILE), get(TX_FILE), get('feed-status.json')]);
    if (bal) S.feed = parseFeed(bal); // no feed file yet: the balance stays as set by hand
    if (tx) S.txns = parseTxns(tx);
    if (st) { try { S.feedStatus = JSON.parse(st); } catch {} } // what Zoho said about the Nationwide connection on the last run
    if (S.feed || S.txns || S.feedStatus) render();
  } catch {}
}
// transactions.csv from the cloud job: id,date,amount,payee,description,reference,account (amount: + in, − out)
const TX_FILE = 'transactions.csv';
function csvRows(text) {
  const rows = []; let row = [], cur = '', q = false;
  const t = String(text).replace(/^\uFEFF/, '');
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (q) { if (ch === '"') { if (t[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
    else if (ch === '"') q = true;
    else if (ch === ',') { row.push(cur); cur = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && t[i + 1] === '\n') i++; row.push(cur); if (row.some(x => x !== '')) rows.push(row); row = []; cur = ''; }
    else cur += ch;
  }
  row.push(cur); if (row.some(x => x !== '')) rows.push(row);
  return rows;
}
function parseTxns(text) {
  const rows = csvRows(text); if (rows.length < 2) return [];
  const hd = rows[0].map(x => x.trim().toLowerCase()), c = n => hd.indexOf(n);
  return rows.slice(1).map(r => ({ id: r[c('id')], date: (r[c('date')] || '').slice(0, 10), amt: Number(r[c('amount')]), payee: (r[c('payee')] || '').trim(), desc: (r[c('description')] || '').trim() }))
    .filter(t => t.id && /^\d{4}-\d{2}-\d{2}$/.test(t.date) && isFinite(t.amt))
    .map(t => Object.assign(t, { text: (t.payee + ' ' + t.desc).toLowerCase().replace(/\s+/g, ' ') }));
}
function feedTime(t) {
  let m = String(t).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})/);
  if (m) return new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]).getTime();
  m = String(t).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4}) (\d{1,2}):(\d{2})/); // after Excel has saved it
  if (m) return new Date(+m[3], m[2] - 1, +m[1], +m[4], +m[5]).getTime();
  return NaN;
}
function parseFeed(text) {
  const cells = line => { const out = []; let cur = '', q = false; for (const ch of line) { if (ch === '"') q = !q; else if (ch === ',' && !q) { out.push(cur); cur = ''; } else cur += ch; } out.push(cur); return out.map(x => x.trim()); };
  const lines = String(text).replace(/^\uFEFF/, '').split(/\r?\n/).filter(l => l.trim());
  if (lines.length < 2) return null;
  const hd = cells(lines[0]).map(x => x.toLowerCase()), ix = n => hd.indexOf(n);
  const [it, ia, ib] = [ix('timestamp'), ix('account'), ix('balance')]; if (it < 0 || ia < 0 || ib < 0) return null;
  let rows = lines.slice(1).map(cells).map(c => ({ t: feedTime(c[it]), name: c[ia] || '', v: Number(c[ib]) }))
    .filter(r => isFinite(r.t) && isFinite(r.v) && !FEED_SYSTEM.includes(r.name.toLowerCase()))
    .sort((a, b) => a.t - b.t);
  const first = rows.findIndex(r => r.v !== 0); if (first < 0) return null;
  rows = rows.slice(first); // readings of exactly £0 before the first real one were set-up runs
  const last = rows[rows.length - 1];
  let k = rows.length - 1; while (k > 0 && Math.abs(rows[k - 1].v - last.v) < 0.005) k--;
  return { rows, last, name: last.name, ageH: (Date.now() - last.t) / 3.6e6, sameDays: Math.floor((last.t - rows[k].t) / 864e5), sameSince: rows[k].t };
}
// Warnings about the feed. A balance that stays the same is normal, so it isn't checked.
// What counts is when Zoho last got data from Nationwide (it changes daily while the connection works).
function feedWarn() {
  const f = S.feed, st = S.feedStatus;
  if (!f && !st) return null;
  const fix = 'Reconnect it in Zoho Books: Banking → the Nationwide account → Reconnect, then approve in the Nationwide app.';
  if (st && (st.consentExpired === true || st.consentExpired === 'true'))
    return { short: 'Reconnect Nationwide', long: `Zoho says the Nationwide connection has expired. ${fix}` };
  if (st && st.reauthNeeded === true)
    return { short: 'Reconnect Nationwide', long: `Zoho says Nationwide needs you to approve the connection again. ${fix}` };
  const ref = st && /^\d{4}-\d{2}-\d{2}/.test(st.feedRefreshed || '') ? st.feedRefreshed.slice(0, 10) : null;
  const stale = ref ? -daysUntil(ref) : null;
  if (stale != null && stale >= 2)
    return { short: 'Reconnect Nationwide', long: `Zoho hasn't had new data from Nationwide since ${fmtDate(ref)}. The connection has probably expired (about every 90 days). ${fix}` };
  const ranH = st && st.ranAt ? (Date.now() - Date.parse(st.ranAt)) / 3.6e6 : f ? f.ageH : null;
  if (ranH != null && ranH > 36)
    return { short: 'Feed not updated', long: `The daily balance-feed job hasn't run since ${fmtDate(isoOf(new Date(Date.now() - ranH * 3.6e6)))}. Check it on GitHub (balance-feed → Actions); GitHub emails you when it fails.` };
  // the job tries at 06:45, 07:15, 07:45 and 08:15 and only saves a balance once Zoho's refresh has finished that day
  const okDay = st && /^\d{4}-\d{2}-\d{2}/.test(st.lastSuccess || '') ? st.lastSuccess.slice(0, 10) : null;
  const nowD = new Date();
  if (okDay && okDay < todayISO() && nowD.getHours() * 60 + nowD.getMinutes() >= 8 * 60 + 20)
    return { short: 'Not updated today', long: `Zoho hadn’t finished getting today’s figures from Nationwide by the last try at 08:15, so this is the balance from ${fmtDate(okDay)}. Use Update to enter today’s balance by hand, or run the feed again later on GitHub (balance-feed → Actions → Run workflow).` };
  const left = st && st.consentDaysLeft !== '' && st.consentDaysLeft != null ? Number(st.consentDaysLeft) : NaN;
  if (isFinite(left) && left <= 7)
    return { short: `Renew in ${left} day${left === 1 ? '' : 's'}`, long: `The Nationwide connection in Zoho runs out in ${left} day${left === 1 ? '' : 's'}. ${fix}` };
  return null;
}
// your own file lives at the fixed address; a shared file is remembered once you've opened it
async function locateOwnFile() {
  const r = await gfetch(`${GRAPH}/me/drive/root:/${CONFIG.filePath.split('/').map(encodeURIComponent).join('/')}`);
  if (r.status === 404) return false;
  if (!r.ok) throw { code: 'http', status: r.status };
  const j = await r.json(); setFile(j.parentReference.driveId, j.id); return true;
}
async function createOwnFile() {
  const r = await gfetch(`${GRAPH}/me/drive/root:/${CONFIG.filePath.split('/').map(encodeURIComponent).join('/')}:/content?@microsoft.graph.conflictBehavior=fail`,
    { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(snapshot(), null, 1) });
  if (!r.ok) throw { code: 'http', status: r.status };
  const j = await r.json(); setFile(j.parentReference.driveId, j.id); G.etag = j.eTag;
}
async function openSharedLink(link) {
  const enc = 'u!' + btoa(unescape(encodeURIComponent(link.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  const r = await gfetch(`${GRAPH}/shares/${enc}/driveItem`);
  if (!r.ok) throw { code: 'share', status: r.status };
  let it = await r.json();
  if (it.folder) { // a shared folder: find the data file inside it
    const c = await gfetch(`${GRAPH}/drives/${it.parentReference.driveId}/items/${it.id}/children?$top=200`);
    const list = c.ok ? (await c.json()).value || [] : [];
    it = list.find(x => x.name === CONFIG.filePath.split('/').pop());
    if (!it) throw { code: 'nofile' };
  }
  setFile(it.parentReference.driveId, it.id);
}
// every time the page comes back on screen (switching back to the app, unlocking the phone, returning to the tab):
// reload the bank feed (balance, transactions, status) and any changes made on another device
let lastReturn = 0;
async function refreshOnReturn() {
  if (document.visibilityState !== 'visible' || S.mode !== 'graph' || G.pending) return;
  if (Date.now() - lastReturn < 15000) return; // several of these events can fire together: once is enough
  lastReturn = Date.now();
  if (G.saving) await G.saving.catch(() => {}); // let any save in progress finish first
  try {
    const m = await gfetch(itemUrl()); if (!m.ok) return;
    const meta = await m.json();
    if (meta.eTag && meta.eTag !== G.etag) { await loadRemote(true); toast('Updated with changes from another device.'); }
    else await loadFeed(meta.parentReference); // loadRemote already reloads the feed
  } catch {}
}
document.addEventListener('visibilitychange', refreshOnReturn);
window.addEventListener('pageshow', e => { if (e.persisted) refreshOnReturn(); }); // Safari restoring the page from memory
window.addEventListener('focus', refreshOnReturn);

/* ---------- domain ---------- */
const items = () => (S.budget && S.budget.items) || [];
const allTx = () => Object.values(S.months).flatMap(m => (m && m.items) || []);

function currentBalance() {
  const f = S.feed; let a = S.account;
  if (f && (!a || !a.asOf || f.last.t > Date.parse(a.asOf))) a = { balance: f.last.v, asOf: new Date(f.last.t).toISOString(), source: 'feed' };
  if (!a) return null;
  const since = a.asOf || '';
  // payments you add after setting the balance adjust it until you next update the balance
  const adj = sum(allTx().filter(t => t.source === 'manual' && (t.createdAt || '') > since), t => t.amount);
  return { value: Number(a.balance) + adj, adj, base: Number(a.balance), asOf: a.asOf, source: a.source };
}
/* ---------- pay month: runs from payday to the day before the next one ---------- */
// With no start day set, a pay month is just the calendar month (how the dashboard always worked).
// A pay month is named after the month it mostly covers: 27 Nov – 26 Dec is "December", so this
// month's existing ticks carry straight over when you switch it on.
const dim = (y, m) => new Date(y, m + 1, 0).getDate();
const onDay = (y, m, d) => isoOf(new Date(y, m, Math.min(d, dim(y, m))));
const cycleDay = () => Math.min(28, Math.max(1, Number(S.budget && S.budget.cycleDay) || 1));
function baseCycle(iso) {
  const cd = cycleDay(), d = parseISO(iso); let y = d.getFullYear(), m = d.getMonth();
  if (d.getDate() < cd) { m--; if (m < 0) { m = 11; y--; } }
  let ny = y, nm = m + 1; if (nm > 11) { nm = 0; ny++; }
  const start = onDay(y, m, cd), mid = parseISO(start); mid.setDate(mid.getDate() + 15);
  return { key: mkey(isoOf(mid)), start, base: start, next: onDay(ny, nm, cd), y, m, ny, nm };
}
const dayBefore = iso => { const d = parseISO(iso); d.setDate(d.getDate() - 1); return isoOf(d); };
function payCycle(iso = todayISO()) {
  const ov = (S.budget && S.budget.cycleStarts) || {};
  const startOf = b => { const v = ov[b.key] || (cycleDay() > 1 ? autoEarly(b.base) : null); return v && v < b.base ? v : b.base; };
  let c = baseCycle(iso);
  const n = baseCycle(c.next);
  if (startOf(n) <= iso) c = n; // pay came early: the next pay month has already started
  const st = startOf(c);
  c = Object.assign({}, c, { start: st, early: st < c.base, auto: st < c.base && !ov[c.key] });
  const nn = baseCycle(c.next), nextStart = startOf(nn);
  c.end = dayBefore(nextStart); c.nextKey = nn.key; c.on = cycleDay() > 1;
  c.label = `${parseISO(c.key + '-01').toLocaleDateString('en-GB', { month: 'long' })}${c.on ? ' pay month' : ''} · ${fmtDate(c.start, { day: 'numeric', month: 'short' })} – ${fmtDate(c.end, { day: 'numeric', month: 'short' })}`;
  return c;
}
// when a payment or pay is expected in a pay month: days on or after the start day fall in its first month
const expDate = (c, d) => !d ? null : (d >= cycleDay() && cycleDay() > 1) ? onDay(c.y, c.m, d) : cycleDay() > 1 ? onDay(c.ny, c.nm, d) : onDay(c.y, c.m, d);
const lateDays = iso => iso ? Math.round((parseISO(todayISO()) - parseISO(iso)) / 864e5) : 0;
/* ---------- matching bank transactions to regular payments and pay ---------- */
// A line with a "Matches" word: the word is in the bank description, within 6 days of the date it's due
// (or anywhere in the pay month if it has no set day), and the amount is up to double (a split payment adds its parts).
// A line without a word: the exact amount, within 4 days of its date. Pay without a word: within 10%.
// Each transaction ticks at most one line. Your own ticks and unticks always win.
const words = m => String(m || '').toLowerCase().split(/[|,]/).map(x => x.trim().replace(/\s+/g, ' ')).filter(Boolean);
const dayDiff = (a, b) => Math.round((parseISO(a) - parseISO(b)) / 864e5);
const addDays = (iso, n) => { const d = parseISO(iso); d.setDate(d.getDate() + n); return isoOf(d); };
function matchCycle(c) {
  const tx = S.txns || []; if (!tx.length) return { byLine: {}, byTx: {} };
  const lines = [...items().map(i => ({ key: i.id, name: i.name, amount: Number(i.amount) || 0, day: i.day, match: i.match, inc: false })),
    ...((S.budget && S.budget.incomes) || []).map(i => ({ key: 'inc:' + i.id, name: i.name, amount: Number(i.monthly) || 0, day: i.day, match: i.match, inc: true }))];
  const pairs = [];
  for (const l of lines) {
    const exp = expDate(c, l.day), ws = words(l.match);
    if (!ws.length && !exp) continue; // nothing to go on
    for (const t of tx) {
      if (l.inc ? t.amt <= 0 : t.amt >= 0) continue;
      const a = Math.abs(t.amt), dd = exp ? Math.abs(dayDiff(t.date, exp)) : 0;
      if (exp ? dd > (ws.length ? 6 : 4) : (t.date < c.start || t.date > c.end)) continue;
      let by = null;
      if (ws.length && ws.some(w => t.text.includes(w))) { if (l.inc ? a >= l.amount * 0.5 : (a >= l.amount * 0.2 && a <= l.amount * 2)) by = 'word'; } // parts of a split payment can be small
      else if (!ws.length) { if (l.inc ? Math.abs(a - l.amount) <= l.amount * 0.1 : Math.abs(a - l.amount) < 0.015) by = 'amount'; }
      if (by) pairs.push({ l, t, by, score: (by === 'word' ? 0 : 1000) + dd * 10 + (l.amount ? Math.abs(a - l.amount) / l.amount * 100 : 0) });
    }
  }
  pairs.sort((a, b) => a.score - b.score);
  const byLine = {}, byTx = {};
  for (const p of pairs) if (!byLine[p.l.key] && !byTx[p.t.id]) { byLine[p.l.key] = { tx: p.t, txs: [p.t], by: p.by }; byTx[p.t.id] = p.l; }
  // one line can be paid in parts (two loans to the same lender): other payments with its word around the same date join it
  for (const p of pairs) if (p.by === 'word' && !byTx[p.t.id] && byLine[p.l.key] && byLine[p.l.key].by === 'word') {
    const m = byLine[p.l.key], tot = Math.abs(sum(m.txs, t => t.amt));
    if (tot < p.l.amount * 0.95) { m.txs.push(p.t); byTx[p.t.id] = p.l; }
  }
  for (const m of Object.values(byLine)) if (m.txs.length > 1) m.tx = { ...m.tx, amt: sum(m.txs, t => t.amt), date: m.txs.map(t => t.date).sort().pop(), payee: m.txs.map(t => t.payee || t.desc).join(' + ') };
  return { byLine, byTx };
}
// pay that lands up to 10 days before a pay month is due to start starts it early (only pay with a Matches word)
function autoEarly(base) {
  const incs = ((S.budget && S.budget.incomes) || []).filter(i => words(i.match).length);
  if (!incs.length || !(S.txns || []).length) return null;
  const from = addDays(base, -10), hits = (S.txns || []).filter(t => t.amt > 0 && t.date >= from && t.date < base && t.date <= todayISO()
    && incs.some(i => words(i.match).some(w => t.text.includes(w)) && t.amt >= (Number(i.monthly) || 0) * 0.5)).map(t => t.date).sort();
  return hits[0] || null;
}
// ticks: true = you ticked it, 'no' = you unticked it, anything else = ticked if it's been seen in the bank
function tickState(store, key, mt) {
  const v = store[key], m = mt.byLine[key];
  return { paid: v === true || (v !== 'no' && !!m), auto: v !== true && v !== 'no' && !!m, m, manual: v === true || v === 'no' };
}
// a payment counts as paid only when you tick it
function paidState(item, k) { const m = S.paid && S.paid.months && S.paid.months[k]; return { paid: !!(m && m[item.id] === true) }; }
function categories() { return [...items().map(i => i.name), ...GENERIC]; }

/* ---------- charts ---------- */
function niceMax(v) { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); const n = v / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p; }
const kfmt = v => v >= 1000 ? '£' + (v/1000).toFixed(v % 1000 ? 1 : 0).replace(/\.0$/,'') + 'k' : '£' + Math.round(v);

function lineChart(rows, series, opts = {}) {
  if (rows.length < 2) return '<div class="empty">Add at least two valuations to see the trend.</div>';
  const W = 560, H = 220, L = 52, R = 14, T = 12, B = 26;
  const xs = rows.map(r => parseISO(r.date).getTime());
  const x0 = Math.min(...xs), x1 = Math.max(...xs);
  const all = rows.flatMap(r => series.map(s => r[s.key]));
  const lo = opts.zero ? 0 : Math.floor(Math.min(...all) * 0.9 / 10000) * 10000;
  const hi = niceMax(Math.max(...all) - lo) + lo;
  const x = t => L + (W - L - R) * (t - x0) / ((x1 - x0) || 1);
  const y = v => T + (H - T - B) * (1 - (v - lo) / ((hi - lo) || 1));
  let s = `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(opts.label || 'Trend')}">`;
  for (let i = 0; i <= 4; i++) { const v = lo + (hi - lo) * i / 4, yy = y(v); s += `<line class="grid-l" x1="${L}" x2="${W-R}" y1="${yy}" y2="${yy}"/><text x="${L-6}" y="${yy+4}" text-anchor="end">${kfmt(v)}</text>`; }
  rows.forEach((r, i) => { if (i === 0 || i === rows.length - 1 || rows.length <= 6) s += `<text x="${x(xs[i])}" y="${H-8}" text-anchor="${i === 0 ? 'start' : i === rows.length - 1 ? 'end' : 'middle'}">${esc(fmtDate(r.date, opts.days ? {day:'numeric', month:'short'} : {month:'short', year:'2-digit'}))}</text>`; });
  series.forEach((se, si) => {
    const pts = rows.map((r, i) => [x(xs[i]), y(r[se.key])]);
    const d = pts.map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ' ' + p[1].toFixed(1)).join(' ');
    if (si === 0) s += `<path d="${d} L ${pts[pts.length-1][0].toFixed(1)} ${y(lo)} L ${pts[0][0].toFixed(1)} ${y(lo)} Z" fill="${se.color}" opacity=".12"/>`;
    s += `<path d="${d}" fill="none" stroke="${se.color}" stroke-width="2.4" ${se.dash ? 'stroke-dasharray="5 4"' : ''} stroke-linejoin="round"/>`;
    const last = pts[pts.length - 1];
    s += `<circle cx="${last[0]}" cy="${last[1]}" r="4.5" fill="${se.color}" stroke="var(--surface)" stroke-width="2"/>`;
  });
  return s + '</svg><div class="legend" style="margin-top:8px">' + series.map(se => `<div><i style="background:${se.color}"></i>${esc(se.name)}</div>`).join('') + '</div>';
}

function barChart(rows, opts) {
  const W = opts.W || 560, H = opts.H || 190, L = 46, R = 8, T = 10, B = 26;
  const max = niceMax(Math.max(...rows.map(r => r.v)));
  const y = v => T + (H - T - B) * (1 - v / max);
  const bw = (W - L - R) / rows.length, w = Math.min(26, bw * 0.6);
  let s = `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(opts.label)}">`;
  for (let i = 0; i <= 4; i++) { const v = max * i / 4, yy = y(v); s += `<line class="grid-l" x1="${L}" x2="${W-R}" y1="${yy}" y2="${yy}"/><text x="${L-6}" y="${yy+4}" text-anchor="end">${kfmt(v)}</text>`; }
  rows.forEach((r, i) => {
    const cx = L + bw * i + bw / 2, last = i === rows.length - 1;
    s += `<rect x="${cx - w/2}" y="${y(r.v)}" width="${w}" height="${y(0) - y(r.v)}" rx="3" fill="var(--c-bills)" opacity="${last ? 1 : .55}"><title>${esc(r.label)}: ${esc(money(r.v))}</title></rect>`;
    if (rows.length <= 12 || i % 2 === 0 || last) s += `<text x="${cx}" y="${H-8}" text-anchor="middle">${esc(r.short || r.label)}</text>`;
  });
  return s + '</svg>';
}

/* ---------- views ---------- */
const shortD = iso => fmtDate(iso, { day: 'numeric', month: 'short' });
function bankNote(t, budget, inc) {
  const a = Math.abs(t.amt), off = Math.abs(a - budget) > Math.max(1, budget * 0.1);
  const tip = `${t.payee || t.desc} · ${shortD(t.date)} · ${money(a)}${Math.abs(a - budget) > 0.005 ? ` (budget ${money(budget)})` : ''}`;
  return `<small class="bank${off && !inc ? ' late' : ''}" title="${esc(tip)}">${BANK_IC}${inc ? 'In' : 'Paid'} ${esc(shortD(t.date))}${off ? ` · ${esc(money(a))}` : ''}</small>`;
}
const BANK_IC = '<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M3 10l9-6 9 6M5 10v8M19 10v8M9 10v8M15 10v8M3 20h18"/></svg>';
function viewOverview() {
  const cyc = payCycle(), k = cyc.key;
  const its = items();
  const incomes = (S.budget && S.budget.incomes) || [];
  const incomeTotal = sum(incomes, i => i.monthly);
  const planned = sum(its, i => i.amount);
  const mt = matchCycle(cyc), store = (S.paid && S.paid.months && S.paid.months[k]) || {};
  const states = its.map(i => ({ i, st: tickState(store, i.id, mt), exp: expDate(cyc, i.day) }));
  const paidAmt = sum(states.filter(x => x.st.paid), x => x.i.amount);
  const toPay = planned - paidAmt;
  const bal = currentBalance();
  // pay counts as still to come until you tick it as in
  const pm = (S.paid && S.paid.months && S.paid.months[k]) || {};
  const incs = incomes.map(inc => { const t = tickState(pm, 'inc:' + inc.id, mt); return { inc, got: t.paid, t, exp: expDate(cyc, inc.day) }; });
  const toCome = sum(incs.filter(x => !x.got && x.exp), x => x.inc.monthly); // only pay with a usual day set counts as still to come

  // the Overview always shows the current pay month
  const net = bal ? bal.value + toCome - toPay : null;
  let h = `<section class="kpis sticky" aria-label="Key figures">
      <div class="kpi hero"><span class="lab">Balance today</span><span class="val">${bal ? esc(money(bal.value)) : '—'}</span>
        <span class="sub">${bal ? esc(balLine(bal)) + (bal.adj ? ' · ' + esc(signed(bal.adj)) + ' ad hoc' : '') : 'Not set yet'}${bal && feedWarn() ? ` <span class="chip warn" title="${esc(feedWarn().long)}">${esc(feedWarn().short)}</span>` : ''}</span><button class="tile-btn" data-act="open-sync">Update</button></div>
      <div class="kpi"><span class="lab">Still to pay ${cyc.on ? 'this pay month' : 'this month'}</span><span class="val">${esc(money(toPay, true))}</span><span class="sub">${states.filter(x => !x.st.paid).length} of ${its.length} payments still to go</span></div>
      <div class="kpi"><span class="lab">Left after bills</span><span class="val ${net == null ? '' : net >= 0 ? 'pos' : 'neg'}">${net == null ? '—' : esc(money(net, true))}</span><span class="sub">${toCome ? `Balance + ${esc(money(toCome, true))} pay to come − bills to go` : 'Balance minus what\'s still to go out'}</span></div>
      <div class="kpi"><span class="lab">Planned surplus</span><span class="val ${incomeTotal - planned >= 0 ? 'pos' : 'neg'}">${esc(money(incomeTotal - planned, true))}</span><span class="sub">${esc(money(incomeTotal, true))} in · ${esc(money(planned, true))} budgeted</span></div>
    </section>`;

  // ledger
  const groups = ['Spending', 'Savings', 'Bills'];
  const extra = [...new Set(its.map(i => i.group))].filter(g => !groups.includes(g));
  let led = `<section class="panel" aria-labelledby="led-h"><div class="panel-h"><h3 id="led-h">Regular Payments</h3><span class="right">${esc(money(paidAmt, true))} of ${esc(money(planned, true))} paid</span><button class="btn small ${S.armedClear ? 'danger' : ''}" data-act="clear-paid" title="Untick every payment for this month">${S.armedClear ? 'Tap again to clear' : 'Clear all'}</button><button class="btn small" data-act="open-add" title="Add a one-off payment in or out">+ Payment</button><button class="btn small" data-act="edit-line" data-id="">Add line</button></div>
    <div class="cyc-line"><button type="button" class="cyc-btn" data-act="cycle-open" title="Set when your pay month starts">${esc(cyc.label)}${PENCIL}</button>${cyc.early ? '<span class="chip">Pay came early</span>' : ''}${!cyc.on ? '<span class="cyc-hint">Paid at the end of the month? Set your pay month.</span>' : ''}</div>
    <div class="progress" role="progressbar" aria-valuemin="0" aria-valuemax="${planned}" aria-valuenow="${paidAmt}"><span style="width:${planned ? (paidAmt / planned * 100).toFixed(1) : 0}%"></span></div>`;
  if (incs.length) {
    const nIn = incs.length;
    led += `<div class="group group-in"><div class="group-h"><span>Coming in</span><span>${esc(money(sum(incs.filter(x => x.got), x => x.t.m && x.t.paid ? x.t.m.tx.amt : x.inc.monthly), true))} of ${esc(money(incomeTotal, true))} in</span></div>
      <div class="group-items" style="--r3:${Math.max(1, Math.ceil(nIn / 3))};--r2:${Math.max(1, Math.ceil(nIn / 2))};--r1:${nIn}">${incs.map(({ inc, got, exp, t }, n) => {
        const late = !got && exp && lateDays(exp) > 0;
        return `<div class="bill ${got ? 'done' : ''}"><span></span>
        <button class="tick ${got ? 'on' : ''}" data-act="toggle-inc" data-id="${esc(inc.id)}" aria-pressed="${got}" aria-label="${got ? 'Mark not in yet' : 'Mark as in'}: ${esc(inc.name)}"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3.2"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg></button>
        <div class="name"><span>${esc(inc.name)}</span>${t.paid && t.m ? bankNote(t.m.tx, inc.monthly, true) : late ? `<small class="late">Not in yet · expected by ${esc(fmtDate(exp, { day: 'numeric', month: 'short' }))}</small>` : exp ? `<small>${got ? 'In' : 'By'} ${esc(fmtDate(exp, { day: 'numeric', month: 'short' }))}</small>` : got ? '' : '<small>Set the day it usually arrives to count it</small>'}</div>
        <span class="amt pos">${esc(money(inc.monthly, true))}</span>
        <button class="icon-btn" data-act="inc-edit" data-n="${n}" aria-label="Edit ${esc(inc.name)}" title="Edit">${PENCIL}</button></div>`; }).join('')}</div></div>`;
  }
  if (!its.length) led += '<div class="empty">No regular payments yet. Use Add line.</div>';
  for (const g of [...groups, ...extra]) {
    const gs = states.filter(x => x.i.group === g); // kept in your order: drag the handles to change it
    if (!gs.length && !groups.includes(g)) continue;
    const n = gs.length;
    led += `<div class="group"><div class="group-h"><span>${esc(g)}</span><span>${esc(money(sum(gs, x => x.i.amount), true))}</span></div>
      <div class="group-items" data-sort-list="budget" data-group="${esc(g)}" style="--r3:${Math.max(1, Math.ceil(n / 3))};--r2:${Math.max(1, Math.ceil(n / 2))};--r1:${Math.max(1, n)}">`;
    if (!gs.length) led += '<div class="group-empty">No lines yet. Drag one here, or use Add line.</div>';
    for (const { i, st, exp } of gs) {
      const late = !st.paid && exp && lateDays(exp) > 3;
      const bn = st.paid && st.m ? bankNote(st.m.tx, i.amount) : '';
      led += `<div class="bill ${st.paid ? 'done' : ''}" data-sort-item="${esc(i.id)}">
        <button class="dh" data-drag="budget" aria-label="Move ${esc(i.name)}: drag, or use the up and down arrow keys" title="Drag to reorder">${GRIP}</button>
        <button class="tick ${st.paid ? 'on' : ''}" data-act="toggle-paid" data-id="${esc(i.id)}" aria-pressed="${st.paid}" aria-label="${st.paid ? 'Mark not paid' : 'Mark paid'}: ${esc(i.name)}"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3.2"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg></button>
        <div class="name" title="${esc(i.name)}${i.day ? ' · goes out on the ' + esc(ord(i.day)) : ''}"><span>${esc(i.name)}</span>${bn ? bn : !st.paid && st.m ? `<small title="${esc(st.m.tx.payee || st.m.tx.desc)}">Unticked by you · seen ${esc(shortD(st.m.tx.date))}</small>` : late ? `<small class="late">${S.txns ? 'Not seen in the bank' : 'Not ticked'} · due ${esc(fmtDate(exp, { day: 'numeric', month: 'short' }))}</small>` : exp ? `<small>${esc(cyc.on ? fmtDate(exp, { day: 'numeric', month: 'short' }) : ord(i.day))}</small>` : ''}${i.files && i.files.length ? (i.files.length === 1
          ? `<a class="clip-n" href="${esc(fileHref(i.files[0]))}" target="_blank" rel="noopener" title="Open ${esc(i.files[0].name)}" aria-label="Open ${esc(i.files[0].name)}">${CLIP}</a>`
          : `<button class="clip-n" data-act="edit-line" data-id="${esc(i.id)}" title="${i.files.length} files attached" aria-label="${i.files.length} files attached to ${esc(i.name)}">${CLIP}<b>${i.files.length}</b></button>`) : ''}</div>
        <span class="amt">${esc(money(i.amount, Number.isInteger(i.amount)))}</span>
        <button class="icon-btn" data-act="edit-line" data-id="${esc(i.id)}" aria-label="Edit ${esc(i.name)}" title="Edit or delete">${PENCIL}</button></div>`;
    }
    led += '</div></div>';
  }
  led += '</section>';

  // right column
  const split = ['Bills', 'Savings', 'Spending'].map(g => ({ g, v: sum(its.filter(i => i.group === g), i => i.amount) }));
  const free = Math.max(0, incomeTotal - planned);
  const colors = { Bills: 'var(--c-bills)', Savings: 'var(--c-sav)', Spending: 'var(--c-spend)' };
  const denom = Math.max(incomeTotal, planned) || 1;
  const incomes2 = (S.budget && S.budget.incomes) || [];
  const groupTiles = [...split, { g: 'Left over', v: incomeTotal - planned }];
  const splitHtml = `<section class="panel" aria-labelledby="split-h"><div class="panel-h"><h3 id="split-h">Income &amp; where it goes</h3></div>
    <div class="iw">
      <div class="inc-list">${incomes2.length ? incomes2.map((inc, n) => `<div class="inc-row"><div><b>${esc(inc.name)}</b>${inc.annual ? `<small>${esc(money(inc.annual, true))} a year</small>` : ''}</div>
        <span class="amt">${esc(money(inc.monthly, true))}<small> /mth</small></span>
        <button class="icon-btn" data-act="inc-edit" data-n="${n}" aria-label="Edit ${esc(inc.name)}" title="Edit or delete">${PENCIL}</button></div>`).join('')
        : '<div class="empty">No income yet. Press Add income.</div>'}
        <div class="inc-row inc-total"><div><b>Total in</b></div><span class="amt">${esc(money(incomeTotal, true))}<small> /mth</small></span><span></span></div></div>
      <div class="iw-split">
        <div class="split">${split.map(s => `<span style="width:${(s.v / denom * 100).toFixed(2)}%;background:${colors[s.g]}" title="${esc(s.g)}"></span>`).join('')}<span style="width:${(free / denom * 100).toFixed(2)}%;background:var(--c-free)"></span></div>
        <div class="gsplit">${groupTiles.map(t => `<div class="gtile"><span class="lab"><i style="background:${colors[t.g] || 'var(--c-free)'}"></i>${esc(t.g)}</span><span class="val ${t.g === 'Left over' ? (t.v >= 0 ? 'pos' : 'neg') : ''}">${esc(money(t.v, true))}</span><span class="sub">${incomeTotal ? Math.round(Math.max(0, t.v) / incomeTotal * 100) + '%' : ''}</span></div>`).join('')}</div>
      </div>
    </div></section>`;


  const PANELS = { budget: led, split: splitHtml };
  const withHandle = html => html.replace('<div class="panel-h">', `<div class="panel-h"><button class="dh" data-drag="ov" aria-label="Move this box: drag, or use the arrow keys" title="Drag to move this box">${GRIP}</button>`);
  h += `<div class="ov-stack" data-sort-list="ov" data-col="order">${ovLayout().filter(id => PANELS[id]).map(id => `<div class="ov-item" data-sort-item="${id}">${withHandle(PANELS[id])}</div>`).join('')}</div>`;
  return h;
}

function renewals() {
  const ins = S.insurance || {};
  const out = [];
  const hm = S.home || {};
  const bn = boilerNext(hm);
  if (bn) out.push({ rid: 'home:boiler', label: 'Boiler service', detail: (hm.boiler && hm.boiler.model) || 'Annual service', date: bn, days: daysUntil(bn), kind: 'boiler' });
  for (const it of hm.items || []) if (it.warrantyExpiry && daysUntil(it.warrantyExpiry) >= -30) out.push({ rid: 'home:item:' + it.id, label: `Warranty · ${it.name}`, detail: it.retailer || it.brand || 'Warranty ends', date: it.warrantyExpiry, days: daysUntil(it.warrantyExpiry), kind: 'warranty', itemId: it.id });
  const latest = arr => (arr || []).slice().sort((a, b) => a.start.localeCompare(b.start)).pop();
  const pol = (key, label) => {
    if (ins.ignore && ins.ignore[key]) return;
    const l = latest(ins[key]); if (!l) return;
    // the newest policy is the current one, even if it starts later; it renews a year after its start
    const date = addYear(l.start);
    out.push({ rid: 'pol:' + key, label, detail: `${l.insurer} renewal`, date, days: daysUntil(date), kind: 'renew', key, last: l });
  };
  // labels follow the tab names you've set (car tabs are named after their driver/car)
  const carName = (key, dflt) => { const v = (ins.vehicles || []).find(x => x.policyKey === key); return (v && v.owner) || dflt; };
  pol('house', `${(ins.tabNames && ins.tabNames.house) || 'House'} insurance`);
  pol('carPaul', `Car insurance · ${carName('carPaul', 'Paul')}`); pol('carSiobhan', `Car insurance · ${carName('carSiobhan', 'Siobhan')}`);
  for (const v of ins.vehicles || []) {
    if (v.taxDue) out.push({ rid: `veh:${v.id}:taxDue`, label: `Road tax · ${v.owner}`, detail: v.reg, date: v.taxDue, days: daysUntil(v.taxDue), kind: 'tax', vid: v.id, field: 'taxDue' });
    if (v.motDue) out.push({ rid: `veh:${v.id}:motDue`, label: `MOT · ${v.owner}`, detail: v.reg, date: v.motDue, days: daysUntil(v.motDue), kind: 'mot', vid: v.id, field: 'motDue' });
  }
  const morts = (S.mortgages && S.mortgages.items) || [];
  for (const m of morts) if (m.rateExpiry && daysUntil(m.rateExpiry) >= -30)
    out.push({ rid: 'mort:' + m.id, label: morts.length > 1 ? `Rate ends · ${m.name || 'Mortgage'}` : 'Mortgage rate ends', detail: m.rateName || 'Mortgage rate', date: m.rateExpiry, days: daysUntil(m.rateExpiry), kind: 'mortgage' });
  for (const n of hm.notes || []) if (n.expiry && daysUntil(n.expiry) >= -30)
    out.push({ rid: 'note:' + n.id, label: n.name || 'Other', detail: [n.company, n.account].filter(Boolean).join(' · ') || 'Expires', date: n.expiry, days: daysUntil(n.expiry), kind: 'note', noteId: n.id });
  for (const a of (S.savings && S.savings.accounts) || []) if (a.matures && daysUntil(a.matures) >= -30)
    out.push({ rid: 'sav:' + a.id, label: `${a.name || 'Savings'} matures`, detail: [a.owner, a.provider].filter(Boolean).join(' · ') || 'Savings', date: a.matures, days: daysUntil(a.matures), kind: 'savings', savId: a.id });
  const props = (S.mortgages && S.mortgages.properties) || [];
  for (const pr of props) if (pr.epcExpiry && daysUntil(pr.epcExpiry) >= -30)
    out.push({ rid: 'epc:' + pr.id, label: props.length > 1 ? `EPC · ${pr.name || 'Property'}` : 'EPC expires', detail: 'Energy certificate', date: pr.epcExpiry, days: daysUntil(pr.epcExpiry), kind: 'mortgage' });
  return out.sort((a, b) => a.days - b.days);
}
function dueAction(r) {
  if (r.kind === 'mortgage') return 'data-act="go" data-r="mortgage"';
  if (r.kind === 'note') return `data-act="go-note" data-id="${esc(r.noteId)}"`;
  if (r.kind === 'savings') return `data-act="go-sav" data-id="${esc(r.savId)}"`;
  const act = r.itemId ? 'item-edit' : r.kind === 'boiler' ? 'svc-edit' : 'renew-edit';
  const attrs = r.itemId ? `data-id="${esc(r.itemId)}"` : r.kind === 'boiler' ? 'data-id=""' : r.vid ? `data-vid="${esc(r.vid)}" data-field="${esc(r.field)}"` : `data-key="${esc(r.key)}"`;
  return `data-act="${act}" ${attrs}`;
}
function renderDue() {
  const el = $('#hdr-due'); if (!el) return;
  // a dismissed item stays hidden for good, overdue or not; it only comes back with a new date (renewed or edited)
  const hid = (S.layout && S.layout.dueHide) || {};
  const due = renewals().filter(r => r.days < 45 && hid[r.rid] !== r.date);
  el.hidden = !due.length;
  if (!due.length) { el.innerHTML = ''; return; }
  const when = d => d < 0 ? 'overdue' : d === 0 ? 'today' : d === 1 ? 'tomorrow' : d + 'd';
  const short = l => l.replace('Car insurance', 'Car ins.').replace('Warranty · ', '').replace(' · ', ' ');
  const shown = due.slice(0, 3);
  el.innerHTML = '<span class="due-lab">Due</span>' + shown.map(r => `<span class="due-item ${r.days < 0 ? 'bad' : r.days <= 14 ? 'warn' : ''}"><button class="due-pill" ${dueAction(r)} title="${esc(r.label)}: ${esc(fmtDate(r.date))}">${esc(short(r.label))}<b>${esc(when(r.days))}</b></button><button class="due-x" data-act="due-hide" data-rid="${esc(r.rid)}" data-date="${esc(r.date)}" aria-label="Dismiss ${esc(r.label)}" title="Dismiss">×</button></span>`).join('')
    + (due.length > shown.length ? `<span class="due-more" title="${esc(due.slice(3).map(r => r.label + ' ' + fmtDate(r.date)).join(', '))}">+${due.length - shown.length}</span>` : '');
}
function viewInsurance() {
  const ins = S.insurance;
  if (!ins) return '<div class="empty">Insurance records will appear here once loaded.</div>';
  const today = todayISO();
  const vehicles = ins.vehicles || [];
  // tabs: House first, then one per car (named after its driver)
  const tabs = [{ key: 'house', name: (ins.tabNames && ins.tabNames.house) || 'House' },
    ...vehicles.filter(v => v.policyKey).map(v => ({ key: v.policyKey, name: v.owner || 'Car', v }))];
  const tab = tabs.find(t => t.key === S.polTab) || tabs[0];
  const key = tab.key, v = tab.v;

  const dueChip = iso => { if (!iso) return ['No date', '']; const d = daysUntil(iso); return d < 0 ? ['Out of date', 'warn'] : d <= 30 ? [`In ${d} days`, 'warn'] : [`In ${d} days`, '']; };
  // policies newest first; same start date: the one entered later wins
  const list = (ins[key] || []).map((r, idx) => ({ r, idx })).sort((a, b) => b.r.start.localeCompare(a.r.start) || b.idx - a.idx);
  // only two cards: the newest policy is Current, the one before it is Previous
  const booked = null, cur = list[0] || null, prev = list[1] || null;
  const perMonth = key === 'carSiobhan';

  const field = (x, f, label, type, extra = '') => {
    const val = x.r[f] == null ? '' : x.r[f];
    return `<label class="pf"><span>${esc(label)}</span><input ${type === 'num' ? 'type="number" step="0.01" inputmode="decimal"' : type === 'int' ? 'type="number" min="0" max="60"' : type === 'date' ? 'type="date"' : 'type="text" maxlength="40"'} ${extra}
      data-act="pol-f" data-key="${esc(key)}" data-idx="${x.idx}" data-f="${esc(f)}" value="${esc(val)}" placeholder="—"></label>`;
  };
  const polCard = (x, label, cls) => {
    if (!x) return `<div class="pcard empty-card"><span class="ic-h">${esc(label)}</span><span class="muted">None recorded</span></div>`;
    const did = `pol:${key}:${x.idx}:${x.r.start}`, armed = S.armedDelete === did;
    return `<div class="pcard ${cls || ''}">
      <div class="pcard-h"><span class="ic-h">${esc(label)}</span>
        <button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-pol" data-key="${esc(key)}" data-idx="${x.idx}" data-did="${esc(did)}" aria-label="Delete this ${esc(x.r.insurer || '')} policy" title="Delete policy">${armed ? 'Delete?' : TRASH}</button></div>
      ${field(x, 'insurer', 'Insurer', 'text', 'class="pf-big"')}
      ${field(x, 'start', 'Start date', 'date')}
      ${field(x, 'premium', perMonth ? 'Premium £ / month' : 'Premium £', 'num')}
      ${perMonth ? field(x, 'annual', 'Annual £', 'num') : ''}
      ${field(x, 'excess', 'Excess £', 'num')}
      ${field(x, 'ncd', 'No-claims years', 'int')}
      ${field(x, 'policy', 'Policy no.', 'text', 'class="mono-in"')}
      ${filesHtml(`pol|${key}|${x.idx}`, x.r.files)}
    </div>`;
  };
  const renewDate = cur ? addYear(cur.r.start) : null;
  const rc = renewDate ? dueChip(renewDate) : null;

  let h = `<div class="monthbar"><h2>Insurance &amp; cars</h2></div>
  <section class="panel ins-main">
    <div class="seg-tabs" role="tablist" aria-label="House and cars">${tabs.map(t => `<button role="tab" aria-selected="${t.key === key}" data-act="pol-tab" data-key="${esc(t.key)}">${esc(t.name)}</button>`).join('')}</div>

    <div class="tab-head">
      ${v ? `<input class="plate" aria-label="Registration" data-act="veh" data-id="${esc(v.id)}" data-f="reg" value="${esc(v.reg || '')}" maxlength="10">` : ''}
      <label class="title-edit" title="Rename this tab"><input aria-label="Tab name" ${v ? `data-act="veh" data-id="${esc(v.id)}" data-f="owner"` : 'data-act="tab-name" data-key="house"'} value="${esc(tab.name)}" maxlength="30">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/></svg></label>
      <span class="hint-inline">Click any value to change it. It saves when you leave the box.</span>
    </div>`;

  if (v) {
    const t = dueChip(v.taxDue), m = dueChip(v.motDue);
    h += `<div class="ins-grid">
      <div class="ins-block"><span class="sec-h">Tax &amp; MOT</span>
        <div class="car-dates">
          <label class="date-f"><span>Road tax due</span><input type="date" data-act="veh" data-id="${esc(v.id)}" data-f="taxDue" value="${esc(v.taxDue || '')}"><em class="chip ${t[1]}">${esc(t[0])}</em></label>
          <label class="date-f"><span>MOT due</span><input type="date" data-act="veh" data-id="${esc(v.id)}" data-f="motDue" value="${esc(v.motDue || '')}"><em class="chip ${m[1]}">${esc(m[0])}</em></label>
        </div></div>
      <div class="ins-block"><span class="sec-h">Driving licence</span>
        <div class="car-dates">
          <label class="date-f"><span>Licence number</span><input class="mono-in" data-act="veh" data-id="${esc(v.id)}" data-f="licenceNo" value="${esc(v.licenceNo || '')}" maxlength="20" placeholder="16 characters" autocomplete="off"></label>
          <label class="date-f"><span>Held since</span><input type="date" data-act="veh" data-id="${esc(v.id)}" data-f="licenceDate" value="${esc(v.licenceDate || '')}">${v.licenceDate ? `<em class="chip">${esc(Math.floor(-daysUntil(v.licenceDate) / 365.25))} yrs</em>` : ''}</label>
        </div></div>
    </div>`;
  }

  h += `<div class="ins-block"><span class="sec-h">${v ? 'Car insurance' : 'House insurance'}
      <span class="sec-actions">${rc ? `<span class="muted" style="text-transform:none;letter-spacing:0;font-weight:500">Renews ${esc(fmtDate(renewDate))}</span><em class="chip ${rc[1]}">${esc(rc[0])}</em>` : ''}
      <button class="btn small" data-act="renew-edit" data-key="${esc(key)}" data-mode="add">New policy</button></span></span>
    <div class="pcards">${booked ? polCard(booked, `Booked · starts ${fmtDate(booked.r.start)}`, 'booked') : ''}${polCard(cur, 'Current')}${polCard(prev, 'Previous')}</div>
    ${list.length > (booked ? 3 : 2) ? `<p class="hint">${list.length - (booked ? 3 : 2)} older ${key === 'house' ? 'house' : 'car'} policies are kept on record.</p>` : ''}
  </div></section>`;

  return h;
}
const GRIP = '<svg width="12" height="16" viewBox="0 0 14 18" fill="currentColor" aria-hidden="true"><circle cx="4" cy="3" r="1.6"/><circle cx="10" cy="3" r="1.6"/><circle cx="4" cy="9" r="1.6"/><circle cx="10" cy="9" r="1.6"/><circle cx="4" cy="15" r="1.6"/><circle cx="10" cy="15" r="1.6"/></svg>';
function ovLayout() { // Overview boxes, top to bottom; drag the handles to reorder
  const ids = ['split', 'budget'];
  const l = (S.layout && S.layout.overview) || {};
  const order = (Array.isArray(l.order) ? l.order : []).filter(id => ids.includes(id));
  for (const id of ids) if (!order.includes(id)) order.push(id);
  return order;
}
const PENCIL = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/></svg>';
/* ---------- attached files (receipts, schedules, warranty cards) saved in OneDrive › Dashboard › Receipts ---------- */
const CLIP = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M21 11.5l-8.6 8.6a5.5 5.5 0 0 1-7.8-7.8l8.6-8.6a3.7 3.7 0 0 1 5.2 5.2l-8.6 8.6a1.8 1.8 0 0 1-2.6-2.6l7.9-7.9"/></svg>';
const DOCI = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M14 3H6v18h12V7z"/><path d="M14 3v4h4"/></svg>';
const MAX_FILE = 100 * 1024 * 1024;
const fileHref = f => /^https:\/\//.test(f.webUrl || '') ? f.webUrl : '#';
const fmtSize = n => n >= 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
// which record a file belongs to: pol|<tab>|<index>, item|<id>, svc|<id> or line|<id>. Returns a copy to change and save.
function fileOwner(t) {
  const [kind, a, b] = String(t).split('|');
  if (kind === 'pol') {
    const ins = clone(S.insurance) || {}; const r = (ins[a] || [])[Number(b)]; if (!r) return null;
    const v = (ins.vehicles || []).find(x => x.policyKey === a);
    const tab = v ? (v.owner || 'Car') : ((ins.tabNames && ins.tabNames.house) || 'House');
    return { obj: r, doc: 'insurance', data: ins, label: [tab, 'insurance', r.insurer, (r.start || '').slice(0, 4)].filter(Boolean).join(' ') };
  }
  if (kind === 'item' || kind === 'svc') {
    const h = clone(S.home) || {}; const r = (h[kind === 'item' ? 'items' : 'services'] || []).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'home', data: h, label: kind === 'item' ? (r.name || 'Item') : `Boiler service ${r.date || ''}`.trim() };
  }
  if (kind === 'mort') {
    const mo = mortDoc(); const r = mo.items.find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'mortgages', data: mo, label: r.name || 'Mortgage' };
  }
  if (kind === 'prop') {
    const mo = mortDoc(); const r = mo.properties.find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'mortgages', data: mo, label: r.name || 'Property' };
  }
  if (kind === 'sav') {
    const sv = savDoc(); const r = sv.accounts.find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'savings', data: sv, label: r.name || 'Savings' };
  }
  if (kind === 'note') {
    const h = clone(S.home) || {}; const r = (h.notes || []).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'home', data: h, label: r.name || 'Note' };
  }
  if (kind === 'line') {
    const bud = clone(S.budget) || {}; const r = (bud.items || []).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'budget', data: bud, label: r.name || 'Payment' };
  }
  return null;
}
function fileChips(t, files) {
  return (files || []).map(f => `<span class="file-chip"><a href="${esc(fileHref(f))}" target="_blank" rel="noopener" title="Open ${esc(f.name)}${f.size ? ' · ' + esc(fmtSize(f.size)) : ''}">${DOCI}<span>${esc(f.name)}</span></a><button type="button" class="file-x" data-act="file-detach" data-t="${esc(t)}" data-fid="${esc(f.id)}" aria-label="Remove ${esc(f.name)}" title="Remove file">×</button></span>`).join('');
}
const uploading = t => !!(S.uploading && S.uploading[t]);
function filesHtml(t, files) {
  const busy = uploading(t);
  return `<div class="files">${fileChips(t, files)}<button type="button" class="file-add" data-act="file-attach" data-t="${esc(t)}" ${busy ? 'disabled' : ''}>${CLIP}<span>${busy ? 'Uploading…' : 'Attach'}</span></button></div>`;
}
// compact version for table rows: the paperclip button sits with the edit pencil, the files under the name
const clipBtn = (t, name) => `<button class="icon-btn" data-act="file-attach" data-t="${esc(t)}" ${uploading(t) ? 'disabled' : ''} aria-label="Attach a file to ${esc(name)}" title="${uploading(t) ? 'Uploading…' : 'Attach a receipt or document'}">${uploading(t) ? '…' : CLIP}</button>`;
const rowFiles = (t, files) => files && files.length ? `<div class="files">${fileChips(t, files)}</div>` : '';
function lineFiles() {
  const box = $('#line-files'); if (!box) return;
  const it = lineCtx && lineCtx.id && items().find(i => i.id === lineCtx.id);
  box.innerHTML = it ? filesHtml('line|' + it.id, it.files) : '<span class="muted" style="font-size:13px">Save the line first, then you can attach files to it.</span>';
}
function refreshFiles() { render(); if (!$('#line-sheet').hidden) lineFiles(); }

// the Receipts folder sits next to the data file (so it also works for a shared Dashboard folder)
async function receiptsFolder() {
  if (G.receipts && G.receipts.for === G.itemId) return G.receipts;
  const m = await gfetch(itemUrl()); if (!m.ok) throw { code: 'folder', status: m.status };
  const p = (await m.json()).parentReference || {};
  if (!p.driveId || !p.id) throw { code: 'folder' };
  const base = `${GRAPH}/drives/${p.driveId}/items/${p.id}`;
  let r = await gfetch(`${base}:/Receipts`);
  if (r.status === 404) {
    r = await gfetch(`${base}/children`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name: 'Receipts', folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) });
    if (r.status === 409) r = await gfetch(`${base}:/Receipts`); // made a moment ago on another device
  }
  if (!r.ok) throw { code: 'folder', status: r.status };
  const j = await r.json();
  G.receipts = { for: G.itemId, driveId: (j.parentReference && j.parentReference.driveId) || p.driveId, id: j.id };
  return G.receipts;
}
// names files after what they belong to, e.g. "Car insurance 2026 - schedule.pdf"; phone photos get the date instead of "IMG_1234"
function receiptName(file, label) {
  const ext = ((file.name || '').match(/\.[A-Za-z0-9]{1,6}$/) || [''])[0];
  const base = (file.name || '').slice(0, (file.name || '').length - ext.length);
  const generic = !base || /^(image|img|photo|scan|document|file)[\s_-]*\d*$/i.test(base);
  return ((label + (generic ? ' ' + todayISO() : ' - ' + base)).replace(/[\\/:*?"<>|#%{}~&]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Receipt') + ext.toLowerCase();
}
async function uploadFile(file, label) {
  const f = await receiptsFolder();
  const path = `${GRAPH}/drives/${f.driveId}/items/${f.id}:/${encodeURIComponent(receiptName(file, label))}:`;
  let j = null;
  if (file.size <= 4 * 1024 * 1024) {
    const r = await gfetch(`${path}/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', headers: { 'Content-Type': file.type || 'application/octet-stream' }, body: file });
    if (!r.ok) throw { code: 'upload', status: r.status };
    j = await r.json();
  } else { // bigger files go up in pieces
    const sr = await gfetch(`${path}/createUploadSession`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }) });
    if (!sr.ok) throw { code: 'upload', status: sr.status };
    const { uploadUrl } = await sr.json();
    const CH = 320 * 1024 * 20; // 6.25 MB: OneDrive needs pieces in multiples of 320 KB
    for (let at = 0; at < file.size; at += CH) {
      const end = Math.min(at + CH, file.size);
      const r = await fetch(uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${at}-${end - 1}/${file.size}` }, body: file.slice(at, end) });
      if (!r.ok) { fetch(uploadUrl, { method: 'DELETE' }).catch(() => {}); throw { code: 'upload', status: r.status }; }
      if (r.status === 200 || r.status === 201) j = await r.json();
    }
    if (!j) throw { code: 'upload' };
  }
  return { id: j.id, driveId: (j.parentReference && j.parentReference.driveId) || f.driveId, name: j.name, webUrl: j.webUrl, size: j.size || file.size, added: todayISO() };
}
let attachTarget = null;
function startAttach(t) {
  if (S.mode !== 'graph') { toast('Sign in with Microsoft to attach files.', true); return; }
  if (uploading(t)) return;
  attachTarget = t; const inp = $('#attach-file'); inp.value = ''; inp.click();
}
$('#attach-file').addEventListener('change', async e => {
  const files = [...(e.target.files || [])]; e.target.value = '';
  const t = attachTarget; attachTarget = null;
  if (!files.length || !t || !fileOwner(t)) return;
  const big = files.find(f => f.size > MAX_FILE);
  if (big) { toast(`${big.name} is over 100 MB, which is too big to attach.`, true); return; }
  const label = fileOwner(t).label;
  S.uploading = Object.assign({}, S.uploading, { [t]: true }); refreshFiles();
  const done = []; let failed = null;
  for (const f of files) {
    setSync(`Uploading ${f.name}…`);
    try { done.push(await uploadFile(f, label)); }
    catch (err) { failed = { name: f.name, folder: err && err.code === 'folder' }; break; }
  }
  delete S.uploading[t];
  if (failed) toast(failed.folder ? 'Couldn\'t open the Receipts folder in OneDrive. If someone shared this dashboard with you, ask them to share the whole Dashboard folder with you, not just the data file.'
    : `Couldn't upload ${failed.name}. Check you're online and try again.`, true);
  const o = done.length && fileOwner(t); // add to the latest copy, in case it changed during the upload
  if (o) {
    o.obj.files = (o.obj.files || []).concat(done); S[o.doc] = o.data; refreshFiles();
    try { await saveFin(o.doc); if (!failed) toast(done.length === 1 ? `Attached ${done[0].name}.` : `Attached ${done.length} files.`); } catch {}
  } else { setSync(S.mode === 'graph' ? 'Saved to OneDrive' : ''); refreshFiles(); }
});
// remove: tap ×, then tap again within 4 seconds. The file goes to the OneDrive Recycle Bin.
async function detachFile(el) {
  if (el.dataset.armed !== '1') {
    el.dataset.armed = '1'; el.classList.add('armed'); el.textContent = 'Remove?';
    setTimeout(() => { if (el.isConnected && el.dataset.armed === '1') { el.dataset.armed = ''; el.classList.remove('armed'); el.textContent = '×'; } }, 4000);
    return;
  }
  const t = el.dataset.t, fid = el.dataset.fid;
  const own = fileOwner(t); const f = own && (own.obj.files || []).find(x => x.id === fid); if (!f) return;
  el.disabled = true; el.textContent = '…';
  try {
    const r = await gfetch(`${GRAPH}/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}`, { method: 'DELETE' });
    if (!r.ok && r.status !== 404) throw { status: r.status }; // already gone from OneDrive: just take it off here
  } catch { el.disabled = false; el.dataset.armed = ''; el.classList.remove('armed'); el.textContent = '×'; toast('Couldn\'t remove it from OneDrive. Check you\'re online and try again.', true); return; }
  const o = fileOwner(t); if (!o) return;
  o.obj.files = (o.obj.files || []).filter(x => x.id !== fid); if (!o.obj.files.length) delete o.obj.files;
  S[o.doc] = o.data; refreshFiles();
  try { await saveFin(o.doc); toast(`Removed ${f.name}. It's in your OneDrive Recycle Bin if you need it back.`); } catch {}
}

const TRASH = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/></svg>';

/* ---------- Mortgage: one card per mortgage, with estimates worked out from what you enter ---------- */
const monthsBetween = (a, b) => { const x = parseISO(a), y = parseISO(b); let m = (y.getFullYear() - x.getFullYear()) * 12 + y.getMonth() - x.getMonth(); if (y.getDate() < x.getDate()) m--; return m; };
const yrsMths = n => { n = Math.max(0, Math.round(n)); const y = Math.floor(n / 12), mo = n % 12; return [y ? `${y} yr${y === 1 ? '' : 's'}` : '', mo ? `${mo} mth${mo === 1 ? '' : 's'}` : ''].filter(Boolean).join(' ') || '0 mths'; };
// month-by-month run from the start date: interest added, monthly payment and any overpayments taken off
function mortRun(m, useOver) {
  const P = Number(m.opening) || 0, M = Number(m.monthly) || 0, i = (Number(m.rate) || 0) / 1200;
  const ov = {};
  if (useOver && m.start) for (const o of m.overpayments || []) if (o.date && o.date >= m.start) { const k = Math.max(0, monthsBetween(m.start, o.date)); ov[k] = (ov[k] || 0) + (Number(o.amount) || 0); }
  let b = Math.max(0, P - (ov[0] || 0)), cum = 0; const bal = [b], int = [0];
  for (let k = 1; b > 0.005 && k <= 720; k++) { const it = b * i; cum += it; b = Math.max(0, b + it - M - (ov[k] || 0)); bal.push(b); int.push(cum); }
  const done = b <= 0.005;
  return { done, clearK: bal.length - 1,
    at: k => (k = Math.max(0, k)) < bal.length ? bal[k] : (done ? 0 : bal[bal.length - 1]),
    intAt: k => int[Math.min(Math.max(0, k), int.length - 1)] };
}
function mortCalc(m) {
  const P = Number(m.opening) || 0, M = Number(m.monthly) || 0, n = Math.round((Number(m.term) || 0) * 12), i = (Number(m.rate) || 0) / 1200;
  const overs = (m.overpayments || []).filter(o => m.start && o.date >= m.start); // this deal's overpayments
  const r = mortRun(m, true), base = overs.length ? mortRun(m, false) : r;
  const k = m.start ? Math.max(0, monthsBetween(m.start, todayISO())) : 0;
  const now = r.at(k), interest = now * i, capital = Math.max(0, Math.min(now, M - interest));
  const atExpiry = m.rateExpiry && m.start ? r.at(monthsBetween(m.start, m.rateExpiry)) : null;
  // overpayments: what they save, and this year's allowance (years counted from the deal start)
  const saved = r !== base && r.done && base.done;
  const yr = Math.floor(k / 12), yStart = m.start ? addMonths(m.start, 12 * yr) : null, yEnd = yStart ? addMonths(yStart, 12) : null;
  const allowPct = m.allowPct == null || m.allowPct === '' ? 10 : Number(m.allowPct);
  const V = Number(m.propertyValue) || 0, ltv = V ? now / V * 100 : null;
  const band = ltv != null ? [95, 90, 85, 80, 75, 70, 65, 60].find(x => x < ltv - 1e-9) : null;
  return { P, M, now, interest, capital, ready: !!(P && M && m.start), future: !!(m.start && m.start > todayISO()),
    end: m.start && n ? addMonths(m.start, n) : null, left: n ? Math.max(0, n - k) : null,
    payoff: m.start && r.done ? addMonths(m.start, r.clearK) : null,
    intLeft: r.done ? r.intAt(r.clearK) - r.intAt(k) : null, atExpiry,
    paidPct: P ? Math.min(100, Math.max(0, (P - now) / P * 100)) : 0, short: M > 0 && now > 0 && M <= interest,
    overTotal: sum(overs, o => o.amount), savedInt: saved ? Math.max(0, base.intAt(base.clearK) - r.intAt(r.clearK)) : 0, savedMonths: saved ? Math.max(0, base.clearK - r.clearK) : 0,
    allowPct, allowance: yStart ? r.at(12 * yr) * allowPct / 100 : 0, yEnd,
    usedYear: yStart ? sum(overs.filter(o => o.date >= yStart && o.date < yEnd), o => o.amount) : 0,
    ltv, ltvEnd: V && atExpiry != null ? atExpiry / V * 100 : null, band, toBand: band ? now - V * band / 100 : 0,
    erc: Number(m.ercPct) && m.rateExpiry && daysUntil(m.rateExpiry) > 0 ? now * Number(m.ercPct) / 100 : null };
}
const mortList = () => (S.mortgages && S.mortgages.items) || [];
// properties hold one or more loans. Older data had loans only: they all go onto one property, "Home",
// which takes the property value entered on the first loan that had one. Same answer every time, so it's safe to read.
function mortDoc() {
  const mo = clone(S.mortgages) || {}; mo.items = mo.items || []; mo.properties = mo.properties || [];
  if (!mo.properties.length && mo.items.length) {
    const src = mo.items.find(x => x.propertyValue) || {};
    mo.properties.push({ id: 'home', name: 'Home', value: src.propertyValue ?? null, valuedOn: src.valuedOn ?? null });
  }
  for (const m of mo.items) if (!mo.properties.some(x => x.id === m.propertyId)) m.propertyId = mo.properties[0].id;
  return mo;
}
const loanBalAt = (m, iso) => !m.start ? 0 : monthsBetween(m.start, iso) < 0 ? (Number(m.opening) || 0) : mortRun(m, true).at(monthsBetween(m.start, iso));
const LTV_TIERS = [60, 75, 80, 85, 90, 95];
const ltvBand = ltv => ltv == null ? null : LTV_TIERS.slice().reverse().find(x => x < ltv - 1e-9); // the next tier down
function ltvTier(ltv) {
  if (ltv == null) return null;
  if (ltv <= 60) return ['Under 60% tier · best rates', 'good'];
  const up = LTV_TIERS.find(x => x >= ltv - 1e-9), down = ltvBand(ltv);
  return up ? [`${down}–${up}% tier`, 'warn'] : ['Over 95%', 'bad'];
}
const isOpen = k => !!collapsedSet()['open:' + k]; // for things that start folded
function epcChip(iso) {
  if (!iso) return null;
  const d = daysUntil(iso);
  return d < 0 ? ['Expired', 'bad'] : d <= 180 ? [`Expires in ${d} days`, 'warn'] : [`Valid for ${yrsMths(monthsBetween(todayISO(), iso))}`, 'good'];
}
function propCard(p, loans) {
  const did = 'prop:' + p.id, armed = S.armedDelete === did, V = Number(p.value) || 0, k = 'prop:' + p.id;
  const nxt = loans.filter(m => m.rateExpiry && daysUntil(m.rateExpiry) >= 0).sort((a, b) => a.rateExpiry.localeCompare(b.rateExpiry))[0];
  const ltvNext = V && nxt ? sum(loans, m => loanBalAt(m, nxt.rateExpiry)) / V * 100 : null;
  const ec = epcChip(p.epcExpiry);
  const f = (k, label, o = {}) => `<label class="pf"><span>${esc(label)}</span><input ${o.type === 'date' ? 'type="date"' : o.type === 'text' ? `type="text" maxlength="40" ${o.mono ? 'class="mono-in"' : ''}` : 'type="number" inputmode="decimal" min="0" step="1"'}
    data-act="prop-f" data-id="${esc(p.id)}" data-f="${k}" value="${esc(p[k] == null ? '' : p[k])}" placeholder="${esc(o.ph || '—')}"></label>`;
  const sel = (k, label, opts) => `<label class="pf"><span>${esc(label)}</span><select data-act="prop-f" data-id="${esc(p.id)}" data-f="${k}"><option value="">—</option>${opts.map(o => `<option${p[k] === o ? ' selected' : ''}>${o}</option>`).join('')}</select></label>`;
  return `<section class="panel home-sec prop${collCls(k)}"><div class="panel-h">${collH(k, 'Property details', p.name || '')}
      <button class="icon-btn right ${armed ? 'armed' : ''}" data-act="del-prop" data-id="${esc(p.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(p.name || 'this property')}" title="Delete property">${armed ? 'Delete?' : TRASH}</button></div>
    <div class="coll-body">
      <div class="mort-grid prop-grid">
        <div class="pcard"><span class="ic-h">Property &amp; value</span>
          ${f('name', 'Name', { type: 'text', ph: 'e.g. Home' })}
          ${f('value', 'Property value £')}
          ${f('valuedOn', 'Valued on', { type: 'date' })}
          ${ltvNext != null ? `<p class="mort-note">Loan to value when the next rate ends (${esc(fmtDate(nxt.rateExpiry))}): <b>${ltvNext.toFixed(1)}%</b></p>` : ''}
        </div>
        <div class="pcard"><span class="ic-h">EPC &amp; council tax</span>
          ${sel('epc', 'EPC rating', ['A', 'B', 'C', 'D', 'E', 'F', 'G'])}
          ${f('epcExpiry', 'EPC expires', { type: 'date' })}
          ${ec ? `<div class="mort-chip"><span class="chip ${ec[1]}">${esc(ec[0])}</span></div>` : ''}
          ${sel('councilBand', 'Council tax band', ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'])}
          ${f('councilAccount', 'Council tax account no.', { type: 'text', mono: 1 })}
        </div>
      </div>
      ${filesHtml('prop|' + p.id, p.files)}
    </div>
  </section>`;
}
function rateChip(iso) {
  if (!iso) return ['No end date', ''];
  const d = daysUntil(iso);
  if (d < 0) return ['Rate has ended', 'bad'];
  if (d <= 180) return [`Ends in ${d} days: compare new deals`, 'warn'];
  return [`Ends in ${yrsMths(monthsBetween(todayISO(), iso))}`, 'good'];
}
function mortCard(m, props = []) {
  const c = mortCalc(m), did = 'mort:' + m.id, armed = S.armedDelete === did, rc = rateChip(m.rateExpiry);
  const f = (k, label, o = {}) => `<label class="pf"><span>${esc(label)}</span><input ${o.type === 'date' ? 'type="date"' : o.type === 'text' ? `type="text" maxlength="40" ${o.mono ? 'class="mono-in"' : ''}` : `type="number" inputmode="decimal" min="0" step="${o.step || '0.01'}"`}
    data-act="mort-f" data-id="${esc(m.id)}" data-f="${k}" value="${esc(m[k] == null ? '' : m[k])}" placeholder="${esc(o.ph || '—')}"></label>`;
  const row = (a, b, cls = '') => `<div class="ms-row"><span>${esc(a)}</span><b class="${cls}">${b}</b></div>`;
  const overs = (m.overpayments || []).slice().sort((x, y) => (y.date || '').localeCompare(x.date || ''));
  const deals = (m.deals || []).slice().sort((x, y) => (y.start || '').localeCompare(x.start || ''));
  const trash = (act, key, label) => { const on = S.armedDelete === key; return `<button class="icon-btn ${on ? 'armed' : ''}" data-act="${act}" data-id="${esc(m.id)}" data-did="${esc(key)}" aria-label="${esc(label)}" title="Delete">${on ? 'Delete?' : TRASH}</button>`; };
  const allowPctUsed = c.allowance ? Math.min(100, c.usedYear / c.allowance * 100) : 0;
  return `<div class="loan mort">
    <div class="mort-h"><input class="mort-name" data-act="mort-f" data-id="${esc(m.id)}" data-f="name" value="${esc(m.name || '')}" maxlength="40" placeholder="Loan name" aria-label="Loan name">
      <button class="btn small" data-act="deal-new" data-id="${esc(m.id)}" title="Moving to a new rate: the current deal goes into the history">New deal</button>
      <button class="btn small" data-act="stmt-open" data-id="${esc(m.id)}" title="Enter the balance from a statement so the estimates match it">Correct to statement</button>
      <button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-mort" data-id="${esc(m.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(m.name || 'this mortgage')}" title="Delete mortgage">${armed ? 'Delete?' : TRASH}</button></div>
    <div class="mort-grid">
      <div class="pcard"><span class="ic-h">Mortgage</span>
        ${props.length > 1 ? `<label class="pf"><span>Property</span><select data-act="mort-f" data-id="${esc(m.id)}" data-f="propertyId">${props.map(x => `<option value="${esc(x.id)}"${x.id === m.propertyId ? ' selected' : ''}>${esc(x.name || 'Property')}</option>`).join('')}</select></label>` : ''}
        ${f('lender', 'Lender', { type: 'text', ph: 'e.g. Nationwide' })}
        ${f('accountNo', 'Account no.', { type: 'text', mono: 1 })}
        ${f('start', 'Start date', { type: 'date' })}
        ${f('opening', 'Opening balance £')}
        ${f('term', 'Term (years)', { step: '0.01' })}
        ${f('monthly', 'Monthly payment £')}
      </div>
      <div class="pcard"><span class="ic-h">Current deal</span>
        ${f('rateName', 'Rate name', { type: 'text', ph: 'e.g. 5-year fixed' })}
        ${f('rate', 'Rate %')}
        ${f('rateExpiry', 'Rate ends', { type: 'date' })}
        <div class="mort-chip"><span class="chip ${rc[1]}">${esc(rc[0])}</span></div>
        ${f('productFee', 'Product fee £')}
        ${f('ercPct', 'Early repayment charge %')}
        ${f('allowPct', 'Overpay allowance % a year', { ph: '10' })}
      </div>
    </div>
    ${c.ready ? `<div class="mort-out">
      <div class="mort-stats">
        <div><span class="ic-h">Balance today (estimate)</span><div class="ms-big">${esc(money(c.now, true))}</div></div>
        <div class="mbar" role="img" aria-label="${c.paidPct.toFixed(0)}% paid off"><i style="width:${c.paidPct.toFixed(1)}%"></i></div>
        <div class="mort-note">${c.future ? `This deal starts on ${esc(fmtDate(m.start))}; the figures start from the balance carried over then.` : `${c.paidPct.toFixed(0)}% of ${esc(money(c.P, true))} paid off since ${esc(fmtDate(m.start))}`}</div>
        ${row('Balance when the rate ends', c.atExpiry != null ? esc(money(c.atExpiry, true)) : '—')}
        ${row('Term remaining', c.end ? `${esc(yrsMths(c.left))} <span class="muted">of ${esc(yrsMths(Math.round(Number(m.term) * 12)))}</span>` : '—')}
        ${row('Mortgage ends', c.end ? esc(fmtDate(c.end)) : '—')}
        ${row('This month', `${esc(money(c.interest))} interest · ${esc(money(c.capital))} off`)}
        ${row('Interest still to pay', c.intLeft != null ? `about ${esc(money(c.intLeft, true))}` : '—')}
        ${c.erc != null ? row('Early repayment charge now', `about ${esc(money(c.erc, true))}`, 'neg') : ''}
        ${c.short ? '<p class="mort-note neg">The monthly payment doesn\'t cover the interest at this rate, so the balance is growing.</p>' : ''}
      </div>
      <div class="mort-stats">
        <span class="ic-h">Overpayments on this deal</span>
        ${row('Overpaid', esc(money(c.overTotal, true)))}
        <div class="ms-row"><span>This year's allowance</span><b>${esc(money(c.usedYear, true))} of ${esc(money(c.allowance, true))}</b></div>
        <div class="mbar ${c.usedYear > c.allowance ? 'over' : ''}" role="img" aria-label="${allowPctUsed.toFixed(0)}% of this year's allowance used"><i style="width:${allowPctUsed.toFixed(1)}%"></i></div>
        <div class="mort-note ${c.usedYear > c.allowance ? 'neg' : ''}">${c.usedYear > c.allowance ? 'Over this year\'s allowance: an early repayment charge may apply.' : `${esc(money(Math.max(0, c.allowance - c.usedYear), true))} left to overpay without a charge until ${esc(fmtDate(c.yEnd))} (${esc(String(c.allowPct))}% of the balance)`}</div>
        ${row('Interest saved', c.savedInt ? `about ${esc(money(c.savedInt, true))}` : '—', c.savedInt ? 'pos' : '')}
        ${row('Paid off by', c.payoff ? `${esc(fmtDate(c.payoff))}${c.savedMonths ? ` · ${esc(yrsMths(c.savedMonths))} sooner` : ''}` : '—')}
      </div>
    </div>` : '<p class="mort-note" style="margin-top:12px">Fill in the start date, opening balance, rate and monthly payment to see the balance today, the balance when the rate ends and the interest still to pay.</p>'}
    <div class="msub${collCls('mo:' + m.id)}">${collH('mo:' + m.id, 'Overpayments', overs.length ? `${overs.length} · ${money(sum(overs, o => o.amount), true)} in total` : '')}
      <div class="coll-body">
        ${overs.length ? `<div class="tbl-wrap"><table class="hist"><thead><tr><th>Date</th><th class="num">Amount</th><th>Note</th><th></th></tr></thead><tbody>
          ${overs.map(o => `<tr><td class="nowrap">${esc(fmtDate(o.date))}</td><td class="num nowrap">${esc(money(o.amount))}</td><td>${esc(o.note || '')}${m.start && o.date < m.start ? ' <span class="chip">Earlier deal</span>' : ''}</td>
            <td class="num">${trash('del-over', `over:${m.id}:${o.id}`, 'Delete this overpayment').replace(`data-id="${esc(m.id)}"`, `data-id="${esc(m.id)}" data-oid="${esc(o.id)}"`)}</td></tr>`).join('')}
        </tbody></table></div>` : ''}
        <form class="over-form" data-act="over-add" data-id="${esc(m.id)}" autocomplete="off">
          <input type="date" name="date" value="${esc(todayISO())}" required aria-label="Date">
          <input type="number" name="amount" step="0.01" min="0.01" inputmode="decimal" required placeholder="Amount £" aria-label="Amount">
          <input type="text" name="note" maxlength="60" placeholder="Note (optional)" aria-label="Note">
          <button type="submit" class="btn small">Add overpayment</button>
        </form>
      </div></div>
    <div class="msub${collCls('md:' + m.id)}">${collH('md:' + m.id, 'Deal history', deals.length ? `${deals.length} earlier deal${deals.length === 1 ? '' : 's'}` : '')}
      <div class="coll-body">
        ${deals.length ? `<div class="tbl-wrap"><table class="hist"><thead><tr><th>Deal</th><th class="num">Rate</th><th>From</th><th>To</th><th class="num">Monthly</th><th class="num">Fee</th><th></th></tr></thead><tbody>
          ${deals.map(d => `<tr><td>${esc(d.rateName || '—')}</td><td class="num">${d.rate != null ? esc(d.rate) + '%' : '—'}</td><td class="nowrap">${d.start ? esc(fmtDate(d.start)) : '—'}</td><td class="nowrap">${d.ended ? esc(fmtDate(d.ended)) : '—'}</td>
            <td class="num nowrap">${d.monthly != null ? esc(money(d.monthly)) : '—'}</td><td class="num nowrap">${d.productFee != null ? esc(money(d.productFee, true)) : '—'}</td>
            <td class="num">${trash('del-deal', `deal:${m.id}:${d.id}`, 'Delete this deal from the history').replace(`data-id="${esc(m.id)}"`, `data-id="${esc(m.id)}" data-oid="${esc(d.id)}"`)}</td></tr>`).join('')}
        </tbody></table></div>` : '<div class="empty">No earlier deals yet. When you move to a new rate, press <b>New deal</b> and the current one is kept here.</div>'}
      </div></div>
    ${filesHtml('mort|' + m.id, m.files)}
  </div>`;
}
const KEY_IC = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><circle cx="7.5" cy="15.5" r="4.5"/><path d="M10.7 12.3L20 3M16 7l3 3M14 9l2 2"/></svg>';
const REFRESH_IC = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M20 11a8 8 0 0 0-14.6-4.5M4 4v3h3M4 13a8 8 0 0 0 14.6 4.5M20 20v-3h-3"/></svg>';
function viewMortgage() {
  const mo = mortDoc(), list = mo.items, props = mo.properties;
  const cs = list.map(m => ({ m, c: mortCalc(m) }));
  const totNow = sum(cs, x => x.c.now), totV = sum(props, x => x.value);
  const ltv = totV && list.length ? totNow / totV * 100 : null, band = ltvBand(ltv), tier = ltvTier(ltv);
  const dates = props.map(x => x.valuedOn).filter(Boolean).sort();
  let h = '<div class="monthbar"><h2>Property &amp; mortgages</h2></div>';
  if (!props.length && !list.length) return h + '<div class="empty">Nothing recorded yet. <button class="btn small" data-act="mort-add">Add mortgage</button> and fill in its start date, opening balance, rate and monthly payment. Then add the property value to see your loan to value and equity.</div>';
  h += `<section class="kpis" aria-label="Property and mortgage summary">
    <div class="kpi"><span class="lab">Valuation</span><span class="val">${totV ? esc(money(totV, true)) : '—'}</span>
      <span class="sub kpi-line">${props.length > 1 ? `${props.length} properties` : dates.length ? `Valued ${esc(fmtDate(dates[dates.length - 1]))}` : 'Add the value and date'}
        <button class="icon-btn kpi-ic" data-act="val-edit" data-id="${esc((props[0] || {}).id || '')}" aria-label="Update the valuation" title="Update the valuation">${REFRESH_IC}</button></span></div>
    <div class="kpi"><span class="lab">Owed today (estimate)</span><span class="val">${list.length ? esc(money(totNow, true)) : '—'}</span><span class="sub">${list.length ? `${list.length > 1 ? `${list.length} loans` : '1 loan'} · ${esc(money(sum(cs, x => x.c.M), true))} a month` : 'No loans yet'}</span></div>
    <div class="kpi"><span class="lab">Equity</span><span class="val ${totV && totV - totNow >= 0 ? 'pos' : ''}">${totV ? esc(money(totV - totNow, true)) : '—'}</span><span class="sub">${totV ? `${((totV - totNow) / totV * 100).toFixed(1)}% of the value` : 'Add the property value'}</span></div>
    <div class="kpi"><span class="lab">Loan to value (LTV)</span><span class="val">${ltv != null ? ltv.toFixed(1) + '%' : '—'}</span>
      <span class="sub">${tier ? `<span class="chip ${tier[1]}">${esc(tier[0])}</span>${band ? ` <span class="kpi-hint">${esc(money(totNow - totV * band / 100, true))} to ${band}%</span>` : ''}` : (totV ? 'Add a loan' : 'Add the property value')}</span></div>
  </section>`;
  // loans: one line each, open one to see and change its details
  const ends = iso => { if (!iso) return ''; const d = parseISO(iso); return `(Ends: ${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()})`; };
  h += `<section class="panel home-sec loans-panel${collCls('loans')}"><div class="panel-h">${collH('loans', 'Loan details', `${list.length} loan${list.length === 1 ? '' : 's'}`)}
      <button class="btn small right" data-act="mort-add" data-pid="${esc((props[0] || {}).id || '')}">Add loan</button></div>
    <div class="coll-body">${list.length ? `<div class="loan-list">${cs.map(({ m, c }) => { const k = 'loan:' + m.id, open = isOpen(k); return `<div class="loan-item${open ? ' open' : ''}">
        <button type="button" class="loan-row" data-act="open-t" data-k="${esc(k)}" aria-expanded="${open}">
          <span class="loan-ic">${KEY_IC}</span>
          <span class="loan-sum"><b>${esc(m.name || 'Loan')}:</b> ${esc(money(c.now, true))}${m.rate != null ? ` @ ${esc(m.rate)}%` : ''}${m.rateName ? ' ' + esc(m.rateName) : ''} <span class="muted">${esc(ends(m.rateExpiry))}${c.end && m.start ? ` · ${esc(yrsMths(c.left))} left` : ''}</span></span>
          ${CHEV}</button>
        ${open ? `<div class="loan-body">${mortCard(m, props)}</div>` : ''}</div>`; }).join('')}</div>`
      : '<div class="empty">No loans yet. Press <b>Add loan</b>.</div>'}</div>
  </section>`;
  h += props.map(p => propCard(p, list.filter(m => m.propertyId === p.id))).join('');
  h += '<p class="hint">Estimates assume each loan\'s current rate and payment from its start date onwards. When you get a statement or move to a new deal, use <b>Correct to statement</b> or <b>New deal</b> and the estimates carry on from there.</p>';
  return h;
}

/* ---------- section tabs: drag to reorder (press and hold on a phone); the order is saved with your data ---------- */
const NAV_DEFAULT = [...document.querySelectorAll('#tabs a')].map(a => a.getAttribute('href').slice(1)); // as written in the page
function navOrder() {
  const all = NAV_DEFAULT.filter(r => ROUTES[r]), saved = ((S.layout && S.layout.nav) || []).filter(r => all.includes(r));
  return [...saved, ...all.filter(r => !saved.includes(r))];
}
function applyNav() {
  const o = navOrder();
  for (const id of ['tabs', 'bottomnav']) { const nav = $('#' + id); if (nav) o.forEach(r => { const a = nav.querySelector(`a[href="#${r}"]`); if (a) nav.appendChild(a); }); }
}
let ndrag = null, navClickBlock = 0;
function navDragStart(d) {
  d.started = true; d.a.classList.add('nav-lift'); d.nav.classList.add('nav-sorting');
  try { d.a.setPointerCapture(d.pid); } catch {}
  if (d.touch && navigator.vibrate) navigator.vibrate(10);
}
function navDragEnd(commit) {
  const d = ndrag; ndrag = null; if (!d) return;
  clearTimeout(d.timer);
  d.nav.querySelectorAll('a').forEach(a => a.classList.remove('nav-drop-before', 'nav-drop-after'));
  d.a.classList.remove('nav-lift'); d.a.style.transform = ''; d.nav.classList.remove('nav-sorting');
  if (!d.started) return;
  navClickBlock = Date.now(); // the release isn't a click on the tab
  if (!commit || d.idx == null) return;
  const order = [...d.nav.querySelectorAll('a')].map(a => a.getAttribute('href').slice(1)).filter(r => r !== d.id);
  order.splice(d.idx, 0, d.id);
  if (order.join() === navOrder().join()) return;
  S.layout = Object.assign({}, S.layout, { nav: order }); applyNav();
  saveFin('layout').then(() => toast('Tab order saved.'), () => {});
}
for (const id of ['tabs', 'bottomnav']) {
  const nav = $('#' + id); if (!nav) continue;
  nav.querySelectorAll('a').forEach(a => a.setAttribute('draggable', 'false'));
  nav.addEventListener('dragstart', e => e.preventDefault());
  nav.addEventListener('contextmenu', e => { if (ndrag) e.preventDefault(); });
  nav.addEventListener('pointerdown', e => {
    const a = e.target.closest('a'); if (!a || e.button !== 0) return;
    const d = ndrag = { a, nav, id: a.getAttribute('href').slice(1), x0: e.clientX, y0: e.clientY, pid: e.pointerId, touch: e.pointerType !== 'mouse', started: false, idx: null };
    if (d.touch) d.timer = setTimeout(() => { if (ndrag === d) navDragStart(d); }, 400); // press and hold
  });
  nav.addEventListener('pointermove', e => {
    const d = ndrag; if (!d || d.nav !== nav || e.pointerId !== d.pid) return;
    const dx = e.clientX - d.x0, dy = e.clientY - d.y0;
    if (!d.started) {
      if (d.touch) { if (Math.hypot(dx, dy) > 8) navDragEnd(false); return; }
      if (Math.abs(dx) < 6) return;
      navDragStart(d);
    }
    e.preventDefault();
    d.a.style.transform = `translateX(${dx}px)`; // the tab follows the pointer; the others stay put until you let go
    const others = [...nav.querySelectorAll('a')].filter(a => a !== d.a);
    const idx = others.filter(a => { const r = a.getBoundingClientRect(); return r.left + r.width / 2 < e.clientX; }).length;
    d.idx = idx;
    others.forEach((a, n) => { a.classList.toggle('nav-drop-before', n === idx); a.classList.toggle('nav-drop-after', idx === others.length && n === others.length - 1); });
  });
  nav.addEventListener('pointerup', () => { if (ndrag && ndrag.nav === nav) navDragEnd(true); });
  nav.addEventListener('pointercancel', () => navDragEnd(false));
  nav.addEventListener('click', e => { if (Date.now() - navClickBlock < 400) { e.preventDefault(); e.stopPropagation(); } }, true);
}
document.addEventListener('keydown', e => { if (e.key === 'Escape' && ndrag) navDragEnd(false); });

/* ---------- mortgage: new deal, correct to a statement, overpayments ---------- */
const mortEnd = m => m.start && m.term ? addMonths(m.start, Math.round(Number(m.term) * 12)) : null;
const termTo = (start, end) => Math.max(0, Math.round(monthsBetween(start, end) / 12 * 100) / 100);
const numOrNull = v => v === '' || v == null ? null : Math.max(0, Math.round(Number(v) * 100) / 100);
let dealCtx = null, stmtCtx = null;
function dealBal() {
  const m = dealCtx && mortList().find(x => x.id === dealCtx.id); const d = $('#deal-start').value;
  if (!m || dealCtx.balEdited || !d || !m.start) return;
  $('#deal-bal').value = mortRun(m, true).at(Math.max(0, monthsBetween(m.start, d))).toFixed(2);
}
function openDeal(id) {
  const m = mortList().find(x => x.id === id); if (!m) return;
  dealCtx = { id, balEdited: false };
  $('#deal-form').reset();
  $('#deal-start').value = m.rateExpiry || todayISO();
  $('#deal-monthly').value = m.monthly != null ? m.monthly : '';
  $('#deal-bal').value = m.opening != null ? m.opening : '';
  dealBal();
  $('#deal-note').textContent = `${m.rateName || 'The current deal'}${m.rate != null ? ` at ${m.rate}%` : ''} moves to the deal history. The balance is the estimate for the day the new deal starts: change it if your offer shows a different figure.`;
  openSheet('deal-sheet');
}
$('#deal-start').addEventListener('input', dealBal);
$('#deal-bal').addEventListener('input', () => { if (dealCtx) dealCtx.balEdited = true; });
$('#deal-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!dealCtx) return;
  const mo = mortDoc(); const m = (mo.items || []).find(x => x.id === dealCtx.id); if (!m) return;
  const start = $('#deal-start').value, end = mortEnd(m);
  m.deals = (m.deals || []).concat({ id: uid(), rateName: m.rateName || null, rate: m.rate ?? null, start: m.start || null, ended: start, rateExpiry: m.rateExpiry || null,
    opening: m.opening ?? null, monthly: m.monthly ?? null, productFee: m.productFee ?? null, ercPct: m.ercPct ?? null });
  Object.assign(m, { rateName: $('#deal-name').value.trim() || null, rate: numOrNull($('#deal-rate').value), start, rateExpiry: $('#deal-ends').value || null,
    opening: numOrNull($('#deal-bal').value), monthly: numOrNull($('#deal-monthly').value), productFee: numOrNull($('#deal-fee').value), ercPct: numOrNull($('#deal-erc').value) });
  if (end) m.term = termTo(start, end);
  S.mortgages = mo; dealCtx = null; closeSheets(); render();
  try { await saveFin('mortgages'); toast('New deal saved. The previous one is in the deal history.'); } catch {}
});
function openStmt(id) {
  const m = mortList().find(x => x.id === id); if (!m) return;
  stmtCtx = { id }; $('#stmt-form').reset(); $('#stmt-date').value = todayISO();
  $('#stmt-note').textContent = m.start ? `Estimate for today: ${money(mortCalc(m).now)}.` : '';
  openSheet('stmt-sheet');
}
$('#stmt-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!stmtCtx) return;
  const mo = mortDoc(); const m = (mo.items || []).find(x => x.id === stmtCtx.id); if (!m) return;
  const d = $('#stmt-date').value, end = mortEnd(m);
  m.start = d; m.opening = numOrNull($('#stmt-bal').value); if (end) m.term = termTo(d, end);
  S.mortgages = mo; stmtCtx = null; closeSheets(); render();
  try { await saveFin('mortgages'); toast(`Balance corrected. Estimates now carry on from ${fmtDate(d)}.`); } catch {}
});
document.addEventListener('submit', async e => {
  const f = e.target; if (!f.dataset || f.dataset.act !== 'over-add') return;
  e.preventDefault();
  const amt = Number(f.elements.amount.value); if (!(amt > 0)) return;
  const mo = mortDoc(); const m = (mo.items || []).find(x => x.id === f.dataset.id); if (!m) return;
  m.overpayments = (m.overpayments || []).concat({ id: uid(), date: f.elements.date.value || todayISO(), amount: Math.round(amt * 100) / 100, note: f.elements.note.value.trim() });
  S.mortgages = mo; render();
  const c = mortCalc(m);
  try { await saveFin('mortgages'); toast(c.usedYear > c.allowance ? `Overpayment added. It takes you over this year's allowance of ${money(c.allowance, true)}, so an early repayment charge may apply.` : `Overpayment of ${money(amt)} added.`, c.usedYear > c.allowance); } catch {}
});

function viewPensions() {
  const pz = S.pensions;
  if (!pz) return '<div class="empty">Pension records will appear here once loaded.</div>';
  const rows = (pz.rows || []).map((r, i) => ({ ...r, _i: i })).sort((a, b) => a.date.localeCompare(b.date));
  const last = rows[rows.length - 1], prev = rows[rows.length - 2];
  const ed = S.penEdit != null ? (pz.rows || [])[S.penEdit] : null;
  const gain = last ? last.value - last.paidIn : 0;
  let h = `<div class="monthbar"><h2>Pension · ${esc(pz.provider || '')}</h2></div>`;
  if (last) h += `<section class="kpis">
    <div class="kpi hero"><span class="lab">Value</span><span class="val">${esc(money(last.value, true))}</span><span class="sub">At ${esc(fmtDate(last.date))}</span></div>
    <div class="kpi"><span class="lab">Total paid in</span><span class="val">${esc(money(last.paidIn, true))}</span><span class="sub">${esc(money(last.monthly, true))} a month now</span></div>
    <div class="kpi"><span class="lab">Growth</span><span class="val ${gain >= 0 ? 'pos' : 'neg'}">${esc(signed(gain, true))}</span><span class="sub">${(gain / last.paidIn * 100).toFixed(1)}% on money paid in</span></div>
    <div class="kpi"><span class="lab">Since last valuation</span><span class="val ${prev && last.value - prev.value >= 0 ? 'pos' : 'neg'}">${prev ? esc(signed(last.value - prev.value, true)) : '—'}</span><span class="sub">${prev ? 'From ' + esc(fmtDate(prev.date)) : ''}</span></div>
  </section>`;
  h += `<div class="grid"><div class="col"><section class="panel"><div class="panel-h"><h3>Value against money paid in</h3></div>
    ${lineChart(rows, [{key:'value', name:'Value', color:'var(--c-bills)'}, {key:'paidIn', name:'Paid in', color:'var(--c-sav)', dash:1}], {label:'Pension value and money paid in over time'})}
    ${pz.note ? `<p class="muted" style="font-size:12px;margin:10px 0 0">${esc(pz.note)}</p>` : ''}</section>
    <section class="panel home-sec${collCls('pen-vals')}"><div class="panel-h">${collH('pen-vals', 'Valuations', `${rows.length} valuation${rows.length === 1 ? '' : 's'}`)}</div>
    <div class="coll-body"><div class="tbl-wrap"><table><thead><tr><th>Date</th><th class="num">Monthly</th><th class="num">Paid in</th><th class="num">Value</th><th class="num">Profit</th><th class="num">%</th><th></th></tr></thead><tbody>
    ${rows.slice().reverse().map(r => { const did = 'pen:' + r._i + ':' + r.date, armed = S.armedDelete === did; return `<tr${S.penEdit === r._i ? ' class="editing"' : ''}><td class="nowrap">${esc(fmtDate(r.date))}</td><td class="num">${esc(money(r.monthly, true))}</td><td class="num">${esc(money(r.paidIn, true))}</td><td class="num">${esc(money(r.value, true))}</td><td class="num">${esc(money(r.value - r.paidIn, true))}</td><td class="num">${r.paidIn ? ((r.value - r.paidIn) / r.paidIn * 100).toFixed(1) + '%' : '—'}</td>
      <td class="num nowrap"><button class="icon-btn" data-act="pen-edit" data-i="${r._i}" aria-label="Edit the ${esc(fmtDate(r.date))} valuation" title="Edit">${PENCIL}</button><button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-pen" data-i="${r._i}" data-did="${esc(did)}" aria-label="Delete the ${esc(fmtDate(r.date))} valuation" title="Delete">${armed ? 'Delete?' : TRASH}</button></td></tr>`; }).join('')}
    </tbody></table></div></div></section></div>
    <div class="col"><section class="panel"><div class="panel-h"><h3>${ed ? 'Edit valuation' : 'Add a valuation'}</h3><span class="right">${ed ? 'Change the figures, then save' : 'From your annual or online statement'}</span></div>
    <form id="pen-form" class="col" style="gap:10px" autocomplete="off">
      <div class="row2"><div class="field"><label for="pen-date">Date</label><input id="pen-date" type="date" required value="${esc(ed ? ed.date : '')}"></div>
      <div class="field"><label for="pen-monthly">Monthly payment (£)</label><input id="pen-monthly" type="number" step="0.01" value="${esc(ed ? ed.monthly : last ? last.monthly : '')}"></div></div>
      <div class="row2"><div class="field"><label for="pen-paid">Total paid in (£)</label><input id="pen-paid" type="number" step="0.01" required value="${esc(ed ? ed.paidIn : '')}"></div>
      <div class="field"><label for="pen-value">Total value (£)</label><input id="pen-value" type="number" step="0.01" required value="${esc(ed ? ed.value : '')}"></div></div>
      <div class="sheet-actions">${ed ? '<button class="btn" type="button" data-act="pen-cancel">Cancel</button>' : ''}<button class="btn primary" type="submit">${ed ? 'Save changes' : 'Add valuation'}</button></div>
    </form></section></div></div>`;
  return h;
}

/* ---------- Savings: accounts, who each one is for, rates and maturity dates ---------- */
const SAV_TYPES = ['Easy access', 'Notice', 'Fixed rate bond', 'Cash ISA', 'Stocks & shares ISA', 'Lifetime ISA', 'Junior ISA', 'Regular saver', 'Premium Bonds', 'Current account', 'Other'];
const PIGGY_IC = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M19 9.5c.9.4 1.6 1.2 2 2.2M4.5 11.5C4.5 8 7.6 5.5 11.5 5.5c1.3 0 2.5.3 3.6.8l2.4-1.3v3.2c.9.9 1.5 2 1.5 3.3 0 1.8-1 3.3-2.5 4.3V19h-3v-1.6c-.7.1-1.3.1-2 0V19h-3v-2.5c-1.9-1-3.5-2.8-3.5-5z"/><circle cx="15" cy="10.5" r=".6" fill="currentColor"/></svg>';
function savDoc() { const sv = clone(S.savings) || {}; sv.accounts = sv.accounts || []; return sv; }
const savOwners = list => [...new Set(['Paul', 'Siobhan', 'Joint', ...list.map(a => a.owner).filter(Boolean)])];
function savChip(iso) {
  if (!iso) return null;
  const d = daysUntil(iso);
  return d < 0 ? ['Matured', 'bad'] : d === 0 ? ['Matures today', 'bad'] : d < 45 ? [`Matures in ${d} day${d === 1 ? '' : 's'}`, 'warn'] : [`Fixed for ${yrsMths(monthsBetween(todayISO(), iso))}`, 'good'];
}
function savCard(a, owners) {
  const did = 'sav:' + a.id, armed = S.armedDelete === did, xc = savChip(a.matures);
  const f = (k, label, o = {}) => `<label class="pf"><span>${esc(label)}</span><input ${o.type === 'date' ? 'type="date"' : o.type === 'text' ? `type="text" maxlength="40" ${o.mono ? 'class="mono-in"' : ''} ${o.list ? `list="${o.list}"` : ''}` : `type="number" inputmode="decimal" min="0" step="0.01"`}
    data-act="sav-f" data-id="${esc(a.id)}" data-f="${k}" value="${esc(a[k] == null ? '' : a[k])}" placeholder="${esc(o.ph || '—')}" autocomplete="off"></label>`;
  const bal = Number(a.balance) || 0, rate = Number(a.rate) || 0;
  return `<div class="loan mort">
    <div class="mort-h"><input class="mort-name" data-act="sav-f" data-id="${esc(a.id)}" data-f="name" value="${esc(a.name || '')}" maxlength="40" placeholder="Account name" aria-label="Account name">
      <button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-sav" data-id="${esc(a.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(a.name || 'this account')}" title="Delete account">${armed ? 'Delete?' : TRASH}</button></div>
    <div class="mort-grid">
      <div class="pcard"><span class="ic-h">Account</span>
        ${f('owner', 'For', { type: 'text', list: 'sav-owners', ph: 'e.g. Paul, Joint' })}
        ${f('provider', 'Provider', { type: 'text', ph: 'e.g. Nationwide' })}
        <label class="pf"><span>Type</span><select data-act="sav-f" data-id="${esc(a.id)}" data-f="type"><option value="">—</option>${SAV_TYPES.map(t => `<option${a.type === t ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select></label>
        ${f('accountNo', 'Account no.', { type: 'text', mono: 1 })}
      </div>
      <div class="pcard"><span class="ic-h">Balance &amp; rate</span>
        ${f('balance', 'Balance £')}
        ${f('asOf', 'Balance on', { type: 'date' })}
        ${f('rate', 'Interest rate % (AER)')}
        ${f('matures', 'Fixed until / matures', { type: 'date' })}
        ${xc ? `<div class="mort-chip"><span class="chip ${xc[1]}">${esc(xc[0])}</span></div>` : ''}
      </div>
    </div>
    ${bal && rate ? `<p class="mort-note" style="margin-top:10px">About ${esc(money(bal * rate / 100, true))} interest a year (${esc(money(bal * rate / 1200))} a month) at ${esc(String(rate))}%, before any tax.</p>` : ''}
    ${filesHtml('sav|' + a.id, a.files)}
  </div>`;
}
function viewSavings() {
  const sv = savDoc(), all = sv.accounts, owners = savOwners(all);
  const used = [...new Set(all.map(a => a.owner || ''))];
  const flt = used.includes(S.savFor) ? S.savFor : null;
  const list = flt == null ? all : all.filter(a => (a.owner || '') === flt);
  const tot = sum(list, a => a.balance), int = sum(list, a => (Number(a.balance) || 0) * (Number(a.rate) || 0) / 100);
  const next = list.filter(a => a.matures && daysUntil(a.matures) >= 0).sort((a, b) => a.matures.localeCompare(b.matures))[0];
  const dates = list.map(a => a.asOf).filter(Boolean).sort();
  let h = `<div class="monthbar"><h2>Savings</h2></div><datalist id="sav-owners">${owners.map(o => `<option value="${esc(o)}">`).join('')}</datalist>`;
  if (!all.length) return h + '<div class="empty">No savings accounts yet. <button class="btn small" data-act="sav-add">Add account</button> and fill in who it\'s for, the provider, the balance and the rate.</div>';
  if (used.length > 1) h += `<div class="sav-filter" role="group" aria-label="Show savings for">${[['', 'Everyone', null], ...used.slice().sort((a, b) => owners.indexOf(a) - owners.indexOf(b)).map(o => [o, o || 'Not set', o])].map(([v, l, k]) => `<button class="sf${(k === null ? flt == null : flt === k) ? ' on' : ''}" data-act="sav-for" data-v="${esc(k === null ? '*' : v)}" aria-pressed="${(k === null ? flt == null : flt === k)}">${esc(l)}</button>`).join('')}</div>`;
  h += `<section class="kpis" aria-label="Savings summary">
    <div class="kpi"><span class="lab">Total saved${flt != null ? ' · ' + esc(flt || 'Not set') : ''}</span><span class="val">${esc(money(tot, true))}</span><span class="sub">${list.length} account${list.length === 1 ? '' : 's'}${dates.length ? ` · latest balance ${esc(fmtDate(dates[dates.length - 1]))}` : ''}</span></div>
    <div class="kpi"><span class="lab">Interest a year</span><span class="val pos">${esc(money(int, true))}</span><span class="sub">About ${esc(money(int / 12, true))} a month, before tax</span></div>
    <div class="kpi"><span class="lab">Average rate</span><span class="val">${tot ? (int / tot * 100).toFixed(2) + '%' : '—'}</span><span class="sub">Weighted by balance</span></div>
    <div class="kpi"><span class="lab">Next to mature</span><span class="val">${next ? esc(fmtDate(next.matures)) : '—'}</span><span class="sub">${next ? esc([next.name, next.owner].filter(Boolean).join(' · ')) : 'No fixed dates'}</span></div>
  </section>`;
  // who it's for
  if (flt == null && used.length > 1) {
    const by = used.map(o => ({ o, t: sum(all.filter(a => (a.owner || '') === o), a => a.balance) })).sort((a, b) => b.t - a.t);
    h += `<section class="panel home-sec${collCls('sav-who')}"><div class="panel-h">${collH('sav-who', 'Who it\'s for', `${by.length} people`)}</div>
      <div class="coll-body"><div class="sav-who">${by.map(x => `<div class="sav-who-r"><span>${esc(x.o || 'Not set')}</span><div class="mbar"><i style="width:${tot ? (x.t / tot * 100).toFixed(1) : 0}%"></i></div><b>${esc(money(x.t, true))}</b><small>${tot ? (x.t / tot * 100).toFixed(0) : 0}%</small></div>`).join('')}</div></div></section>`;
  }
  const ends = iso => { if (!iso) return ''; const d = parseISO(iso); return ` (Matures: ${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()})`; };
  const sorted = list.slice().sort((a, b) => (owners.indexOf(a.owner) - owners.indexOf(b.owner)) || (Number(b.balance) || 0) - (Number(a.balance) || 0));
  h += `<section class="panel home-sec loans-panel${collCls('sav-accts')}"><div class="panel-h">${collH('sav-accts', 'Accounts', `${list.length} account${list.length === 1 ? '' : 's'}`)}
      <button class="btn small right" data-act="sav-add">Add account</button></div>
    <div class="coll-body">${list.length ? `<div class="loan-list">${sorted.map(a => { const k = 'sav:' + a.id, open = isOpen(k), xc = savChip(a.matures); return `<div class="loan-item${open ? ' open' : ''}" data-sav="${esc(a.id)}">
        <button type="button" class="loan-row" data-act="open-t" data-k="${esc(k)}" aria-expanded="${open}">
          <span class="loan-ic">${PIGGY_IC}</span>
          <span class="loan-sum"><b>${esc(a.name || 'Savings')}:</b> ${esc(money(Number(a.balance) || 0, true))}${a.rate != null && a.rate !== '' ? ` @ ${esc(a.rate)}%` : ''}${a.type ? ' ' + esc(a.type) : ''} <span class="muted">${a.owner ? '· ' + esc(a.owner) : ''}${esc(ends(a.matures))}</span></span>
          ${xc && xc[1] !== 'good' ? `<span class="chip ${xc[1]}">${esc(xc[0])}</span>` : ''}
          ${CHEV}</button>
        ${open ? `<div class="loan-body">${savCard(a, owners)}</div>` : ''}</div>`; }).join('')}</div>`
      : '<div class="empty">No accounts for this person.</div>'}</div>
  </section>`;
  h += '<p class="hint">Balances are what you enter: update them from a statement or app now and then, along with the <b>Balance on</b> date. Interest figures are estimates at today\'s rate.</p>';
  return h;
}

/* ---------- render ---------- */
/* ---------- Home: big purchases, warranties and boiler services ---------- */
const HOME_CATS = ['Appliance', 'Electronics', 'Furniture', 'Heating', 'Garden', 'Tools', 'Car & bike', 'Jewellery & watches', 'Other'];
$('#home-cats').innerHTML = HOME_CATS.map(c => `<option value="${esc(c)}">`).join('');
const addMonths = (iso, n) => { if (!iso) return null; const d = parseISO(iso); const day = d.getDate(); d.setMonth(d.getMonth() + n); if (d.getDate() < day) d.setDate(0); return isoOf(d); };
function boilerNext(h) {
  const b = (h && h.boiler) || {};
  if (b.nextDue) return b.nextDue;
  const last = ((h && h.services) || []).map(s => s.date).filter(Boolean).sort().pop();
  return last ? addMonths(last, Number(b.interval) || 12) : null;
}
function warrantyChip(iso) {
  if (!iso) return ['No warranty date', ''];
  const d = daysUntil(iso);
  if (d < 0) return ['Expired', 'bad'];
  if (d <= 90) return [`Ends in ${d} days`, 'warn'];
  return ['Active', 'good'];
}
/* ---------- show / hide sections (remembered on each device; folded until opened) ---------- */
const COLL_KEY = 'household-finances-collapsed';
const CHEV = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>';
function collapsedSet() { try { return JSON.parse(localStorage.getItem(COLL_KEY) || '{}') || {}; } catch { return {}; } }
const isColl = k => collapsedSet()[k] !== 0; // sections start folded until you open them
const collCls = k => isColl(k) ? ' collapsed' : '';
function setColl(k, on) { const c = collapsedSet(); c[k] = on ? 1 : 0; try { localStorage.setItem(COLL_KEY, JSON.stringify(c)); } catch {} }
// title is already HTML; meta is plain text shown beside it
function collH(k, title, meta) {
  const c = isColl(k);
  return `<h3 class="coll-h"><button type="button" data-act="coll" data-k="${esc(k)}" aria-expanded="${!c}" title="${c ? 'Show' : 'Hide'} this section">${CHEV}<span>${title}</span>${meta ? `<small>${esc(meta)}</small>` : ''}</button></h3>`;
}
// Other: free-form sections, each with a name, notes and files
function noteExpChip(iso) {
  if (!iso) return null;
  const d = daysUntil(iso);
  return d < 0 ? ['Expired', 'bad'] : d === 0 ? ['Expires today', 'bad'] : d < 45 ? [`Expires in ${d} day${d === 1 ? '' : 's'}`, 'warn'] : [`Expires ${fmtDate(iso)}`, ''];
}
function noteCard(n) {
  const k = 'note:' + n.id, c = isColl(k), armed = S.armedDelete === k, nf = (n.files || []).length;
  const meta = c ? [n.company || '', n.text ? 'Notes' : '', nf ? `${nf} file${nf === 1 ? '' : 's'}` : ''].filter(Boolean).join(' · ') : '';
  const xc = noteExpChip(n.expiry);
  return `<div class="note-card${c ? ' collapsed' : ''}">
    <div class="note-h">
      <button type="button" class="coll-ic" data-act="coll" data-k="${esc(k)}" aria-expanded="${!c}" aria-label="${c ? 'Show' : 'Hide'} ${esc(n.name || 'this section')}" title="${c ? 'Show' : 'Hide'}">${CHEV}</button>
      <input class="note-name" data-act="note-f" data-id="${esc(n.id)}" data-f="name" value="${esc(n.name || '')}" maxlength="60" placeholder="Section name" aria-label="Section name">
      ${meta ? `<span class="note-meta">${esc(meta)}</span>` : ''}${c && xc && xc[1] ? `<span class="chip ${xc[1]}">${esc(xc[0])}</span>` : ''}
      <button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-note" data-id="${esc(n.id)}" data-did="${esc(k)}" aria-label="Delete ${esc(n.name || 'this section')}" title="Delete section">${armed ? 'Delete?' : TRASH}</button>
    </div>
    <div class="coll-body">
      <div class="note-fields">
        <label class="date-f"><span>Company</span><input data-act="note-f" data-id="${esc(n.id)}" data-f="company" value="${esc(n.company || '')}" maxlength="60" placeholder="e.g. TV Licensing" autocomplete="off"></label>
        <label class="date-f"><span>Account no.</span><input data-act="note-f" data-id="${esc(n.id)}" data-f="account" value="${esc(n.account || '')}" maxlength="60" placeholder="Optional" autocomplete="off"></label>
        <label class="date-f"><span>Expires</span><input type="date" data-act="note-f" data-id="${esc(n.id)}" data-f="expiry" value="${esc(n.expiry || '')}"></label>
        ${xc ? `<span class="chip ${xc[1]} note-xc">${esc(xc[0])}</span>` : ''}
      </div>
      <textarea class="note-text" data-act="note-f" data-id="${esc(n.id)}" data-f="text" rows="${Math.min(30, Math.max(3, (n.text || '').split('\n').length + 1))}" maxlength="20000" aria-label="Notes for ${esc(n.name || 'this section')}"
        placeholder="Anything worth keeping: phone numbers, account or customer references, meter readings, where things are kept.">${esc(n.text || '')}</textarea>
      ${filesHtml('note|' + n.id, n.files)}
    </div></div>`;
}
function viewHome() {
  const h = S.home || { items: [], services: [], boiler: {} };
  const items = h.items || [], services = (h.services || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const b = h.boiler || {};
  const next = boilerNext(h), nd = next ? daysUntil(next) : null;
  const active = items.filter(i => i.warrantyExpiry && daysUntil(i.warrantyExpiry) >= 0);
  const soon = active.filter(i => daysUntil(i.warrantyExpiry) <= 90);
  const unreg = active.filter(i => !i.registered);
  const q = (S.homeQ || '').toLowerCase();
  const shown = items.filter(i => !q || [i.name, i.brand, i.serial, i.retailer, i.category].some(x => String(x || '').toLowerCase().includes(q)))
    .sort((a, b) => (a.warrantyExpiry || '9999').localeCompare(b.warrantyExpiry || '9999') || String(a.name).localeCompare(String(b.name)));
  const bchip = nd == null ? ['Not set', ''] : nd < 0 ? ['Overdue', 'bad'] : nd <= 30 ? [`In ${nd} days`, 'warn'] : [`In ${nd} days`, ''];

  let out = `<div class="monthbar"><h2>Home &amp; purchases</h2></div>
  <section class="kpis" aria-label="Home summary">
    <div class="kpi"><span class="lab">Items recorded</span><span class="val">${items.length}</span><span class="sub">${esc(money(sum(items, i => i.price), true))} total paid</span></div>
    <div class="kpi"><span class="lab">Under warranty</span><span class="val">${active.length}</span><span class="sub">${unreg.length ? `${unreg.length} not registered yet` : 'All registered'}</span></div>
    <div class="kpi"><span class="lab">Warranties ending in 90 days</span><span class="val ${soon.length ? 'neg' : ''}">${soon.length}</span><span class="sub">${soon[0] ? esc(soon[0].name) + ' first' : 'None due'}</span></div>
    <div class="kpi"><span class="lab">Boiler service due</span><span class="val">${next ? esc(fmtDate(next, { day: 'numeric', month: 'short' })) : '—'}</span><span class="sub"><em class="chip ${bchip[1]}" style="font-style:normal">${esc(bchip[0])}</em></span></div>
  </section>

  <section class="panel home-sec${collCls('home-items')}"><div class="panel-h">${collH('home-items', 'Purchases &amp; warranties', `${items.length} item${items.length === 1 ? '' : 's'}`)}
      <input id="home-q" class="home-search" type="search" placeholder="Search items, serials, shops" value="${esc(S.homeQ || '')}" aria-label="Search purchases">
      <button class="btn small" data-act="item-edit" data-id="">Add item</button></div>
    <div class="coll-body">${shown.length ? `<div class="tbl-wrap"><table class="hist items-t"><thead><tr><th>Item</th><th>Serial no.</th><th>Retailer</th><th>Purchased</th><th class="num">Price</th><th>Warranty</th><th>Expires</th><th></th></tr></thead><tbody>
      ${shown.map(i => { const wc = warrantyChip(i.warrantyExpiry); return `<tr>
        <td><b>${esc(i.name)}</b>${i.brand || i.category ? `<small class="note-s">${esc([i.brand, i.category].filter(Boolean).join(' · '))}</small>` : ''}${rowFiles('item|' + i.id, i.files)}</td>
        <td class="mono">${esc(i.serial || '—')}</td>
        <td>${esc(i.retailer || '—')}</td>
        <td class="nowrap">${i.purchased ? esc(fmtDate(i.purchased)) : '—'}</td>
        <td class="num nowrap">${i.price != null && i.price !== '' ? esc(money(i.price)) : '—'}</td>
        <td>${i.warrantyExpiry ? (i.registered ? '<span class="chip good">Registered</span>' : '<span class="chip warn">Not registered</span>') : '<span class="muted">—</span>'}</td>
        <td class="nowrap">${i.warrantyExpiry ? `${esc(fmtDate(i.warrantyExpiry))} <span class="chip ${wc[1]}">${esc(wc[0])}</span>` : '—'}</td>
        <td class="num nowrap">${clipBtn('item|' + i.id, i.name)}<button class="icon-btn" data-act="item-edit" data-id="${esc(i.id)}" aria-label="Edit ${esc(i.name)}" title="Edit or delete">${PENCIL}</button></td></tr>`; }).join('')}
    </tbody></table></div>` : items.length ? '<div class="empty">No items match your search.</div>'
      : '<div class="empty">Nothing recorded yet. Press <b>Add item</b> for your first big purchase: the TV, washing machine, sofa or laptop. Keep the serial number and warranty date in one place.</div>'}
  </div></section>

  <section class="panel home-sec${collCls('home-boiler')}"><div class="panel-h">${collH('home-boiler', 'Boiler', next ? `Next service ${fmtDate(next)}` : '')}<button class="btn small right" data-act="svc-edit" data-id="">Log a service</button></div>
    <div class="coll-body">
    <div class="boiler-f">
      <label class="date-f"><span>Make &amp; model</span><input data-act="boiler-f" data-f="model" value="${esc(b.model || '')}" maxlength="60" placeholder="e.g. Worcester Greenstar 30i"></label>
      <label class="date-f"><span>Installed</span><input type="date" data-act="boiler-f" data-f="installed" value="${esc(b.installed || '')}"></label>
      <label class="date-f"><span>Service every (months)</span><input type="number" min="1" max="36" data-act="boiler-f" data-f="interval" value="${esc(b.interval || 12)}"></label>
      <label class="date-f"><span>Next service due</span><input type="date" data-act="boiler-f" data-f="nextDue" value="${esc(next || '')}" title="Worked out from the last service. Change it to set your own date."><em class="chip ${bchip[1]}" style="font-style:normal">${esc(bchip[0])}</em></label>
      <label class="date-f"><span>Boiler warranty ends</span><input type="date" data-act="boiler-f" data-f="warrantyExpiry" value="${esc(b.warrantyExpiry || '')}"></label>
    </div>
    <div class="hist-h" style="margin-top:16px"><span>Service history</span><span class="muted">${services.length ? `${services.length} service${services.length === 1 ? '' : 's'} · ${esc(money(sum(services, s => s.cost)))} in total` : ''}</span></div>
    ${services.length ? `<div class="tbl-wrap"><table class="hist"><thead><tr><th>Date</th><th>Company / engineer</th><th class="num">Cost</th><th>Notes</th><th></th></tr></thead><tbody>
      ${services.map(s => `<tr><td class="nowrap">${esc(fmtDate(s.date))}</td><td>${esc(s.company || '—')}</td><td class="num nowrap">${s.cost != null && s.cost !== '' ? esc(money(s.cost)) : '—'}</td><td>${esc(s.notes || '')}${rowFiles('svc|' + s.id, s.files)}</td>
        <td class="num nowrap">${clipBtn('svc|' + s.id, 'the ' + fmtDate(s.date) + ' service')}<button class="icon-btn" data-act="svc-edit" data-id="${esc(s.id)}" aria-label="Edit service on ${esc(fmtDate(s.date))}" title="Edit or delete">${PENCIL}</button></td></tr>`).join('')}
    </tbody></table></div>` : '<div class="empty">No services logged yet. Press <b>Log a service</b> after the next one, and the next due date is worked out for you.</div>'}
  </div></section>`;
  out += triHtml();
  const notes = h.notes || [];
  out += `<section class="panel home-sec${collCls('home-other')}"><div class="panel-h">${collH('home-other', 'Other', notes.length ? `${notes.length} section${notes.length === 1 ? '' : 's'}` : '')}<button class="btn small right" data-act="note-add">Add section</button></div>
    <div class="coll-body">${notes.length ? `<div class="notes">${notes.map(noteCard).join('')}</div>`
      : '<div class="empty">Keep general information here, such as utility accounts, the alarm company, or where the stopcock is. Press <b>Add section</b>, give it a name, type your notes and attach any documents.</div>'}</div>
  </section>`;
  return out;
}
// Trinity service charge (shown on the Home tab; the figures are kept with insurance)
function triHtml() {
  const ins = S.insurance || {};
  const tri = (ins.trinity || []).slice().sort((a, b) => b.year - a.year || String(a.id).localeCompare(String(b.id)));
  const triYears = [...new Set(tri.map(c => c.year))].sort();
  const triBars = triYears.map(y => ({ label: String(y), short: "'" + String(y).slice(2), v: sum(tri.filter(c => c.year === y), c => c.amount) }));
  const triLast = triBars[triBars.length - 1], triPrev = triBars[triBars.length - 2];
  return `<section class="panel home-sec${collCls('home-tri')}"><div class="panel-h">${collH('home-tri', 'Trinity service charge', '')}<span class="right">${triLast ? `${esc(triLast.label)}: <b>${esc(money(triLast.v))}</b>${triPrev && triPrev.v ? ` · ${((triLast.v - triPrev.v) / triPrev.v * 100).toFixed(1)}% on ${esc(triPrev.label)}` : ''}` : ''}</span></div>
      <div class="coll-body">${triBars.length >= 2 ? `<div class="fp-chart">${barChart(triBars, { label: 'Trinity service charge per year' })}</div>` : ''}
      ${tri.length ? `<div class="tbl-wrap"><table class="hist"><thead><tr><th>Year</th><th>Type</th><th class="num">Amount</th><th>Note</th><th></th></tr></thead><tbody>
        ${tri.map(c => { const did = 'tri:' + c.id, armed = S.armedDelete === did; return `<tr><td>${esc(c.year)}</td><td>${esc(c.kind || 'Charge')}</td><td class="num nowrap">${esc(money(c.amount))}</td><td>${esc(c.note || '')}</td>
          <td class="num"><button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-tri" data-id="${esc(c.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(c.year)} charge" title="Delete">${armed ? 'Delete?' : TRASH}</button></td></tr>`; }).join('')}
      </tbody></table></div>` : '<div class="empty">No charges yet. Add the first one below.</div>'}
      <form id="tri-form" class="tri-form" autocomplete="off">
        <label class="date-f"><span>Year</span><input id="tri-year" type="number" min="2000" max="2100" value="${new Date().getFullYear()}" required></label>
        <label class="date-f"><span>Amount (£)</span><input id="tri-amount" type="number" step="0.01" inputmode="decimal" required placeholder="0.00"></label>
        <label class="date-f"><span>Type</span><select id="tri-kind"><option>Annual charge</option><option>Ad hoc</option><option>Credit / refund</option></select></label>
        <label class="date-f tri-note"><span>Note</span><input id="tri-note" maxlength="80" placeholder="Optional"></label>
        <button class="btn primary" type="submit">Add charge</button>
      </form></div></section>`;
}
let itemCtx = null, svcCtx = null;
function openItem(id) {
  const h = S.home || {}; const it = (h.items || []).find(i => i.id === id);
  itemCtx = { id: it ? it.id : null, armed: false };
  $('#item-title').textContent = it ? 'Edit item' : 'Add an item';
  const set = (sel, v) => { $(sel).value = v == null ? '' : v; };
  set('#item-name', it && it.name); set('#item-brand', it && it.brand); set('#item-cat', it && it.category); set('#item-serial', it && it.serial);
  set('#item-retailer', it && it.retailer); set('#item-purchased', it ? it.purchased : todayISO()); set('#item-price', it && it.price);
  set('#item-expiry', it && it.warrantyExpiry); set('#item-notes', it && it.notes);
  $('#item-registered').checked = !!(it && it.registered);
  const del = $('#item-del'); del.hidden = !it; del.textContent = 'Delete item';
  openSheet('item-sheet');
}
function openSvc(id) {
  const h = S.home || {}; const s = (h.services || []).find(x => x.id === id);
  svcCtx = { id: s ? s.id : null, armed: false };
  $('#svc-title').textContent = s ? 'Edit boiler service' : 'Log a boiler service';
  $('#svc-date').value = s ? s.date : todayISO(); $('#svc-company').value = s ? (s.company || '') : '';
  $('#svc-cost').value = s && s.cost != null ? s.cost : ''; $('#svc-notes').value = s ? (s.notes || '') : '';
  const del = $('#svc-del'); del.hidden = !s; del.textContent = 'Delete service';
  openSheet('svc-sheet');
}
const saveHome = () => saveFin('home');
$('#item-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!itemCtx) return;
  const h = clone(S.home) || { items: [], services: [], boiler: {} }; h.items = h.items || [];
  const num = v => v === '' ? null : Math.round(parseFloat(v) * 100) / 100;
  const vals = { name: $('#item-name').value.trim() || 'Untitled', brand: $('#item-brand').value.trim(), category: $('#item-cat').value.trim(),
    serial: $('#item-serial').value.trim().toUpperCase(), retailer: $('#item-retailer').value.trim(), purchased: $('#item-purchased').value || null,
    price: num($('#item-price').value), warrantyExpiry: $('#item-expiry').value || null, registered: $('#item-registered').checked, notes: $('#item-notes').value.trim() };
  if (itemCtx.id) Object.assign(h.items.find(i => i.id === itemCtx.id) || {}, vals); else h.items.push(Object.assign({ id: uid() }, vals));
  const isNew = !itemCtx.id; S.home = h; itemCtx = null; closeSheets(); render();
  try { await saveHome(); toast(isNew ? 'Item added.' : 'Item saved.'); } catch {}
});
$('#svc-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!svcCtx) return;
  const h = clone(S.home) || { items: [], services: [], boiler: {} }; h.services = h.services || []; h.boiler = h.boiler || {};
  const vals = { date: $('#svc-date').value || todayISO(), company: $('#svc-company').value.trim(), cost: $('#svc-cost').value === '' ? null : Number($('#svc-cost').value), notes: $('#svc-notes').value.trim() };
  if (svcCtx.id) Object.assign(h.services.find(s => s.id === svcCtx.id) || {}, vals); else h.services.push(Object.assign({ id: uid() }, vals));
  delete h.boiler.nextDue; // a new service resets the due date to service date + interval
  const isNew = !svcCtx.id; S.home = h; svcCtx = null; closeSheets(); render();
  try { await saveHome(); toast(isNew ? `Service logged. Next due ${fmtDate(boilerNext(h))}.` : 'Service saved.'); } catch {}
});

const ROUTES = { overview: viewOverview, insurance: viewInsurance, pensions: viewPensions, home: viewHome, mortgage: viewMortgage, savings: viewSavings }; // Budget merged into Overview; Transactions tab removed
const route = () => { const r = location.hash.replace('#', ''); return ROUTES[r] ? r : 'overview'; };
// when the balance was last set, as DD/MM/YY HH:MM (local time)
function stamp(iso) {
  const d = new Date(iso); if (isNaN(d)) return '';
  return `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${String(d.getFullYear()).slice(2)} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
const balSource = b => b.source === 'feed' ? 'Nationwide feed' : b.source === 'bank' ? 'Bank sync' : 'Manual update';
const balLine = b => balSource(b) + ' ' + stamp(b.asOf);
function timeAgo(iso) {
  if (!iso) return '';
  const mins = Math.round((Date.now() - Date.parse(iso)) / 60000);
  if (mins < 2) return 'just now'; if (mins < 60) return mins + ' min ago';
  const h = Math.round(mins / 60); if (h < 24) return h + ' h ago';
  return 'on ' + new Date(iso).toLocaleDateString('en-GB', {day:'numeric', month:'short'});
}
function screen(html) { const m = $('#main'); m.dataset.view = ''; m.innerHTML = `<section class="panel gate">${html}</section>`; }
function setupMsg(t, bad) { const el = $('#setup-msg'); if (el) { el.textContent = t; el.className = 'gate-msg' + (bad ? ' bad' : ''); } }
function showSetup() {
  S.mode = 'setup';
  screen(`<h2>Connect your data file</h2>
    <p class="muted">Signed in as <b>${esc((G.account && G.account.username) || '')}</b>. No data file was found at <code>OneDrive › ${esc(CONFIG.filePath.replace(/\//g, ' › '))}</code>.</p>
    <div class="gate-opt"><h3>This is my dashboard</h3><p class="muted">Create the data file in your OneDrive. Then use <b>Restore a backup</b> at the bottom of the page to bring your figures in.</p>
      <button class="btn primary" data-act="setup-create">Create data file</button></div>
    <div class="gate-opt"><h3>Someone shared it with me</h3><p class="muted">Paste the OneDrive sharing link you were sent for <b>finances-data.json</b> (or its folder).</p>
      <div class="gate-row"><input id="setup-link" type="url" placeholder="https://1drv.ms/…" aria-label="Sharing link"><button class="btn" data-act="setup-link">Open shared file</button></div></div>
    <p id="setup-msg" class="gate-msg" role="status"></p>`);
}
function showError(e) {
  S.mode = 'error';
  screen(`<h2>Couldn't reach OneDrive</h2><p class="muted">${e && e.status === 401 ? 'Your sign-in has expired.' : 'Check your internet connection.'} Your last copy is kept on this device.</p>
    <button class="btn primary" data-act="retry">Try again</button>`);
}
function render() {
  if (sdrag) return;
  applyNav();
  if (S.mode === 'signin' || S.mode === 'setup' || S.mode === 'error' || S.mode === 'config') { renderDue && $('#hdr-due') && ($('#hdr-due').hidden = true); return; } // never redraw under a drag in progress
  const r = route();
  document.querySelectorAll('#tabs a, #bottomnav a').forEach(a => a.setAttribute('aria-current', a.getAttribute('href') === '#' + r ? 'page' : 'false'));
  renderDue();
  document.body.classList.toggle('ov-ro', ovLocked());
  const main = $('#main');
  // Keep half-edited budget inputs and focused fields intact when data arrives
  const ae = document.activeElement;
  const SEARCH_IDS = ['home-q']; // the search box redraws as you type and keeps its focus
  if (main.dataset.view === r && main.contains(ae) && ae.matches('input,select,textarea') && !SEARCH_IDS.includes(ae.id)) { S.pendingRender = true; return; }
  S.pendingRender = false;
  let banner = '';
  if (S.mode === 'loading' || (!S.loadedFin && S.mode === 'db')) {
    main.dataset.view = '';
    main.innerHTML = '<div class="empty" style="padding:60px 0">Loading your budget, balance and transactions…</div>';
    return;
  }
  const fw = r === 'overview' && S.mode === 'graph' ? feedWarn() : null; // shown on phones too, where the tile has no room
  if (fw) banner = `<div class="banner feed-banner" role="status"><b>${esc(fw.short)}.</b> ${esc(fw.long)}</div>`;
  if (r === 'overview' && G.viewer) banner += '<div class="banner ro-banner" role="note"><b>View only.</b> You can see the Overview but not change it. The other tabs can be edited as usual.</div>';
  if (S.mode === 'local') banner = '<div class="banner">Not connected to OneDrive yet (the page still needs its Microsoft client ID, see SETUP.md). Changes are kept in this browser only.</div>';
  const qid = document.activeElement && SEARCH_IDS.includes(document.activeElement.id) ? document.activeElement.id : null;
  const selStart = qid ? document.activeElement.selectionStart : 0;
  main.dataset.view = r;
  main.innerHTML = banner + ROUTES[r]();
  if (qid) { const q = document.getElementById(qid); if (q) { q.focus(); try { q.setSelectionRange(selStart, selStart); } catch {} } }
}

/* ---------- sheets & toast ---------- */
let toastTimer;
function toast(msg, bad) { const t = $('#toast'); t.textContent = msg; t.className = 'toast' + (bad ? ' bad' : ''); t.hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => t.hidden = true, 3200); }
function openSheet(id) { document.querySelectorAll('.sheet-back').forEach(s => s.hidden = s.id !== id); const f = $('#' + id).querySelector('input:not([type=file]),select'); if (f) setTimeout(() => f.focus(), 30); }
function closeSheets() { document.querySelectorAll('.sheet-back').forEach(s => s.hidden = true); }
let confirmFn = null;
function askConfirm(title, body, okLabel, fn) { $('#confirm-title').textContent = title; $('#confirm-body').textContent = body; $('#confirm-ok').textContent = okLabel; confirmFn = fn; openSheet('confirm-sheet'); }
$('#confirm-ok').addEventListener('click', () => { const f = confirmFn; confirmFn = null; closeSheets(); if (f) f(); });
document.querySelectorAll('.sheet-back').forEach(b => b.addEventListener('click', e => { if (e.target === b) closeSheets(); }));
document.addEventListener('keydown', e => { if (e.key === 'Escape') closeSheets(); });

/* ---------- add / edit payment ---------- */
let dir = -1;
function openTxSheet() {
  $('#add-form').reset();
  setDir(-1);
  $('#add-date').value = todayISO();
  openSheet('add-sheet');
}
let lineCtx = null;
function openLine(id) {
  const it = items().find(i => i.id === id);
  lineCtx = { id: it ? it.id : null, armed: false };
  $('#line-title').textContent = it ? 'Edit budget line' : 'Add budget line';
  $('#line-name').value = it ? it.name : '';
  const g = $('#line-group'); const grp = it ? it.group : ''; // new lines: you pick the section
  if (![...g.options].some(o => o.value === grp)) g.add(new Option(grp, grp));
  g.value = grp;
  $('#line-amount').value = it ? it.amount : '';
  $('#line-day').value = it && it.day ? it.day : '';
  $('#line-match').value = it && it.match ? it.match : ''; fillPayees(false);
  const del = $('#line-del'); del.hidden = !it; del.textContent = 'Delete line';
  lineFiles();
  openSheet('line-sheet');
}
// suggestions for the Matches box: payees seen in the bank (money in for pay, money out for payments)
function fillPayees(inc) {
  const seen = new Map(); for (const t of S.txns || []) if (inc ? t.amt > 0 : t.amt < 0) { const n = t.payee || t.desc; if (n) seen.set(n, (seen.get(n) || 0) + 1); }
  $('#tx-payees').innerHTML = [...seen.entries()].sort((a, b) => b[1] - a[1]).slice(0, 80).map(([n]) => `<option value="${esc(n)}">`).join('');
}
let incCtx = null;
function openInc(n) {
  const list = (S.budget && S.budget.incomes) || []; const inc = n === '' ? null : list[Number(n)];
  incCtx = { n: inc ? Number(n) : null, armed: false };
  $('#inc-title').textContent = inc ? 'Edit income' : 'Add income';
  $('#inc-name').value = inc ? inc.name : ''; $('#inc-monthly').value = inc ? inc.monthly : ''; $('#inc-annual').value = inc && inc.annual != null ? inc.annual : ''; $('#inc-day').value = inc && inc.day ? inc.day : ''; $('#inc-match').value = inc && inc.match ? inc.match : ''; fillPayees(true);
  const del = $('#inc-del'); del.hidden = !inc; del.textContent = 'Delete income';
  openSheet('inc-sheet');
}
$('#cycle-form').addEventListener('submit', async e => {
  e.preventDefault();
  const v = $('#cycle-day').value, d = v === '' ? 1 : Math.min(28, Math.max(1, parseInt(v, 10) || 1));
  const b = clone(S.budget) || { incomes: [], items: [] }; b.cycleDay = d > 1 ? d : null;
  S.budget = b; closeSheets(); render();
  try { await saveFin('budget'); toast(d > 1 ? `Pay months now start on the ${ord(d)}.` : 'Back to calendar months.'); } catch {}
});
$('#inc-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!incCtx) return;
  const b = clone(S.budget) || { incomes: [], items: [] }; b.incomes = b.incomes || [];
  const vals = { name: $('#inc-name').value.trim() || 'Income', monthly: Math.round((parseFloat($('#inc-monthly').value) || 0) * 100) / 100,
    annual: $('#inc-annual').value === '' ? null : Number($('#inc-annual').value),
    day: $('#inc-day').value ? Math.min(31, Math.max(1, parseInt($('#inc-day').value, 10))) : null, match: $('#inc-match').value.trim() || null };
  if (incCtx.n != null) Object.assign(b.incomes[incCtx.n], vals); else b.incomes.push(Object.assign({ id: uid() }, vals));
  const isNew = incCtx.n == null; S.budget = b; incCtx = null; closeSheets(); render();
  try { await saveFin('budget'); toast(isNew ? 'Income added.' : 'Income saved.'); } catch {}
});
$('#line-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!lineCtx) return;
  const b = clone(S.budget) || { incomes: [], items: [] };
  const vals = { name: $('#line-name').value.trim() || 'Untitled', group: $('#line-group').value, amount: Math.round((parseFloat($('#line-amount').value) || 0) * 100) / 100,
    day: $('#line-day').value ? Math.min(31, Math.max(1, parseInt($('#line-day').value, 10))) : null, match: $('#line-match').value.trim() || null };
  if (lineCtx.id) Object.assign(b.items.find(i => i.id === lineCtx.id) || {}, vals);
  else b.items.push(Object.assign({ id: uid() }, vals));
  S.budget = b; const isNew = !lineCtx.id; lineCtx = null; closeSheets(); render();
  try { await saveFin('budget'); toast(isNew ? 'Budget line added.' : 'Budget line saved.'); } catch {}
});
function setDir(d) { dir = d; $('#dir-out').setAttribute('aria-pressed', d < 0); $('#dir-in').setAttribute('aria-pressed', d > 0); fillCats(); }
function fillCats() {
  const sel = $('#add-cat'); const keep = sel.value;
  const opts = dir > 0 ? ['Income', 'Transfer', 'Gifts', 'Other'] : categories().filter(c => c !== 'Income');
  sel.innerHTML = opts.map(c => `<option>${esc(c)}</option>`).join('');
  if (opts.includes(keep)) sel.value = keep; else sel.value = dir > 0 ? 'Income' : 'Other';
}
$('#dir-out').addEventListener('click', () => setDir(-1));
$('#dir-in').addEventListener('click', () => setDir(1));
$('#add-form').addEventListener('submit', async e => {
  e.preventDefault();
  const amt = Math.round(parseFloat($('#add-amount').value) * 100) / 100;
  if (!(amt > 0)) { toast('Enter an amount above £0.', true); return; }
  const date = $('#add-date').value || todayISO();
  const cat = $('#add-cat').value;
  const t = { id: uid(), date, amount: dir * amt, desc: $('#add-desc').value.trim(), cat, source: 'manual', createdAt: new Date().toISOString() };
  const k = mkey(date);
  const m = clone(S.months[k]) || { items: [] };
  m.items.push(t); S.months[k] = m;
  closeSheets(); render();
  try { await saveMonth(k); toast(`Saved ${signed(t.amount)} · ${t.desc}`); } catch {}
});

/* ---------- restore a backup ---------- */
$('#import-file').addEventListener('change', async e => {
  const file = e.target.files && e.target.files[0]; e.target.value = '';
  if (!file) return;
  try {
    const data = JSON.parse(await file.text());
    if (!data || data.kind !== 'household-finances-backup') { toast('That isn\'t a dashboard backup file (finances-backup-….json).', true); return; }
    askConfirm('Restore this backup?', `This replaces everything here with the backup from ${fmtDate((data.exportedAt || '').slice(0, 10))}.`, 'Restore backup', () => restoreBackup(data));
  } catch { toast('Couldn\'t read that file. Choose a finances-backup-….json file.', true); }
});

async function restoreBackup(data) {
  applyData(data); render();
  try { await writeDoc(); toast('Backup restored.'); } catch {}
}

/* ---------- renewals: update a due date or record a renewed policy ---------- */
let renewCtx = null;
const POLICY_NAMES = { house: 'House insurance', carPaul: 'Car insurance · Paul', carSiobhan: 'Car insurance · Siobhan' };
function openRenew(ds) {
  const ins = S.insurance || {};
  const nextDate = iso => { let d = iso; while (d && daysUntil(d) < 0) d = addYear(d); return d; };
  if (ds.vid) {
    const v = (ins.vehicles || []).find(x => x.id === ds.vid); if (!v) return;
    const what = ds.field === 'motDue' ? 'MOT' : 'Road tax';
    renewCtx = { vid: v.id, field: ds.field };
    $('#renew-title').textContent = `${what} · ${v.owner} (${v.reg})`;
    $('#renew-note').textContent = `Currently ${fmtDate(v[ds.field])}. Enter when it's next due. The date suggested is a year on from the old one; check it against your ${what === 'MOT' ? 'MOT certificate' : 'DVLA reminder'}.`;
    $('#renew-date-lab').textContent = 'Next due date';
    $('#renew-date').value = nextDate(v[ds.field]) || '';
    $('#renew-pol').hidden = true;
  } else {
    const rows = (ins[ds.key] || []).slice().sort((a, b) => a.start.localeCompare(b.start));
    const last = rows[rows.length - 1] || {};
    renewCtx = { key: ds.key };
    $('#renew-title').textContent = `${ds.mode === 'add' ? 'Add policy' : 'Renewed'} · ${POLICY_NAMES[ds.key] || 'policy'}`;
    $('#renew-note').textContent = last.start ? `Last recorded: ${last.insurer || 'unknown'} from ${fmtDate(last.start)}. Add the policy you have now. Its start date sets the next renewal reminder.` : 'Add the policy you have now.';
    $('#renew-date-lab').textContent = 'Policy start date';
    $('#renew-date').value = last.start ? addYear(last.start) : '';
    $('#renew-ins').value = last.insurer || '';
    $('#renew-prem').value = '';
    $('#renew-prem-lab').textContent = ds.key === 'carSiobhan' ? 'Premium per month (£)' : 'Premium (£)';
    $('#renew-no').value = '';
    $('#renew-excess').value = last.excess != null ? last.excess : '';
    $('#renew-ncd').value = last.ncd != null ? last.ncd + 1 : '';
    $('#renew-pol').hidden = false;
  }
  openSheet('renew-sheet');
}
$('#renew-form').addEventListener('submit', async e => {
  e.preventDefault();
  if (!renewCtx) return;
  const ins = clone(S.insurance) || {};
  const date = $('#renew-date').value; if (!date) return;
  if (renewCtx.vid) {
    const v = (ins.vehicles || []).find(x => x.id === renewCtx.vid); if (!v) return;
    v[renewCtx.field] = date;
  } else {
    const prem = $('#renew-prem').value === '' ? null : Number($('#renew-prem').value);
    if (ins.ignore) delete ins.ignore[renewCtx.key];
    (ins[renewCtx.key] = ins[renewCtx.key] || []).push({ start: date, insurer: $('#renew-ins').value.trim() || 'Unknown', premium: prem,
      policy: $('#renew-no').value.trim(), ncd: $('#renew-ncd').value === '' ? null : Number($('#renew-ncd').value),
      excess: $('#renew-excess').value === '' ? null : Number($('#renew-excess').value) });
  }
  S.insurance = ins; renewCtx = null; closeSheets(); render();
  try { await saveFin('insurance'); toast('Saved. The reminder now uses the new date.'); } catch {}
});

/* ---------- drag to reorder: budget lines and Overview boxes (mouse, touch, keyboard) ---------- */
let sdrag = null;
const sortLists = group => [...document.querySelectorAll(`[data-sort-list="${group}"]`)];
const sortItems = list => [...list.querySelectorAll(':scope > [data-sort-item]')];
const orderKey = group => sortLists(group).map(l => (l.dataset.group || l.dataset.col) + ':' + sortItems(l).map(x => x.dataset.sortItem).join(',')).join('|');
document.addEventListener('pointerdown', e => {
  const hdl = e.target.closest('.dh'); if (!hdl || e.button > 0 || sdrag || ovLocked()) return;
  const item = hdl.closest('[data-sort-item]'); if (!item) return;
  e.preventDefault();
  try { hdl.setPointerCapture(e.pointerId); } catch {}
  const r = item.getBoundingClientRect();
  const ghost = item.cloneNode(true); ghost.classList.add('drag-ghost'); ghost.removeAttribute('data-sort-item');
  Object.assign(ghost.style, { width: r.width + 'px', left: r.left + 'px', top: r.top + 'px' });
  const marker = document.createElement('div'); marker.className = 'drop-marker'; marker.hidden = true;
  document.body.append(ghost, marker);
  item.classList.add('drag-src'); // stays where it is (faded) until you let go
  sdrag = { group: hdl.dataset.drag, item, ghost, marker, dx: e.clientX - r.left, dy: e.clientY - r.top, x: e.clientX, y: e.clientY, drop: null };
  document.body.classList.add('is-dragging');
  requestAnimationFrame(dragTick);
});
document.addEventListener('pointermove', e => {
  if (!sdrag) return;
  sdrag.x = e.clientX; sdrag.y = e.clientY;
  sdrag.ghost.style.left = (e.clientX - sdrag.dx) + 'px'; sdrag.ghost.style.top = (e.clientY - sdrag.dy) + 'px';
  aim(e.clientX, e.clientY);
});
function dragTick() { // scroll when the pointer is near the top or bottom of the screen
  if (!sdrag) return;
  const { x, y } = sdrag, edge = 70;
  const step = y < edge ? -Math.ceil((edge - y) / 4) : y > innerHeight - edge ? Math.ceil((y - innerHeight + edge) / 4) : 0;
  if (step) { window.scrollBy(0, step); aim(x, y); }
  requestAnimationFrame(dragTick);
}
// work out where the item would land, and draw a line there; nothing on the page moves
function aim(x, y) {
  const lists = sortLists(sdrag.group); if (!lists.length) return;
  const box = el => el.getBoundingClientRect();
  const gap = (b) => (x < b.left ? b.left - x : x > b.right ? x - b.right : 0) + (y < b.top ? b.top - y : y > b.bottom ? y - b.bottom : 0);
  const list = lists.reduce((a, l) => gap(box(l)) < gap(box(a)) ? l : a, lists[0]);
  const items = sortItems(list);
  const m = sdrag.marker;
  if (!items.length) { const b = box(list); sdrag.drop = { list, ref: null, after: false }; Object.assign(m.style, { left: b.left + 'px', top: (b.top + 2) + 'px', width: b.width + 'px' }); m.hidden = false; return; }
  const near = items.reduce((a, it) => gap(box(it)) < gap(box(a)) ? it : a, items[0]); // the line or box under (or nearest) the pointer
  const b = box(near), after = y > b.top + b.height / 2;
  sdrag.drop = { list, ref: near, after };
  Object.assign(m.style, { left: b.left + 'px', top: ((after ? b.bottom : b.top) - 2) + 'px', width: b.width + 'px' });
  m.hidden = (near === sdrag.item); // pointing at its own spot: no move
}
function endSort(cancel) {
  if (!sdrag) return;
  const d = sdrag; sdrag = null;
  d.ghost.remove(); d.marker.remove(); d.item.classList.remove('drag-src'); document.body.classList.remove('is-dragging');
  const before = orderKey(d.group);
  if (!cancel && d.drop && d.drop.ref !== d.item) {
    const { list, ref, after } = d.drop;
    if (!ref) list.appendChild(d.item); else list.insertBefore(d.item, after ? ref.nextSibling : ref);
  }
  if (orderKey(d.group) !== before) sortDrop(d.group); else render();
}
document.addEventListener('pointerup', () => endSort(false));
document.addEventListener('pointercancel', () => endSort(true));
document.addEventListener('keydown', e => { if (sdrag && e.key === 'Escape') { e.preventDefault(); endSort(true); } });
document.addEventListener('keydown', e => {
  const hdl = e.target.closest && e.target.closest('.dh'); if (!hdl || ovLocked()) return;
  if (e.key !== 'ArrowUp' && e.key !== 'ArrowDown' && e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') return;
  const item = hdl.closest('[data-sort-item]'), list = item && item.parentElement; if (!list) return;
  e.preventDefault();
  const group = hdl.dataset.drag, id = item.dataset.sortItem, up = e.key === 'ArrowUp' || e.key === 'ArrowLeft';
  const sibs = sortItems(list), i = sibs.indexOf(item), j = up ? i - 1 : i + 1;
  if ((e.key === 'ArrowUp' || e.key === 'ArrowDown') && j >= 0 && j < sibs.length) { if (up) list.insertBefore(item, sibs[j]); else list.insertBefore(sibs[j], item); }
  else { // past the end of this list: move into the next one (the next section, or the other column)
    const lists = sortLists(group), nl = lists[lists.indexOf(list) + (up ? -1 : 1)]; if (!nl) return;
    const first = sortItems(nl)[0];
    if (up && e.key === 'ArrowUp') nl.appendChild(item); else if (first) nl.insertBefore(item, first); else nl.appendChild(item);
  }
  sortDrop(group).then(() => { const h = document.querySelector(`[data-sort-item="${CSS.escape(id)}"] .dh`); if (h) h.focus(); });
});
async function sortDrop(group) {
  const lists = sortLists(group);
  if (group === 'budget') {
    const b = clone(S.budget) || { incomes: [], items: [] }; const byId = Object.fromEntries(b.items.map(i => [i.id, i]));
    const seen = new Set(), items = [];
    for (const l of lists) for (const el of sortItems(l)) { const it = byId[el.dataset.sortItem]; if (it) { it.group = l.dataset.group; items.push(it); seen.add(it.id); } }
    for (const it of b.items) if (!seen.has(it.id)) items.push(it);
    b.items = items; S.budget = b; render();
    try { await saveFin('budget'); toast('Budget order saved.'); } catch {}
  } else if (group === 'ov') {
    const lay = {}; for (const l of lists) lay[l.dataset.col] = sortItems(l).map(x => x.dataset.sortItem);
    S.layout = Object.assign({}, S.layout, { overview: lay }); render();
    try { await saveFin('layout'); toast('Layout saved.'); } catch {}
  }
}

/* ---------- colour mode: Light (default), Dark, or Auto (follows the device) ---------- */
const THEME_KEY = 'household-finances-theme';
const THEME_ICONS = {
  light: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>',
  dark: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg>',
  auto: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M12 3a9 9 0 0 0 0 18z" fill="currentColor"/></svg>'
};
function getTheme() { try { return localStorage.getItem(THEME_KEY) || 'light'; } catch { return 'light'; } }
function setTheme(t) {
  try { localStorage.setItem(THEME_KEY, t); } catch {}
  if (t === 'auto') document.documentElement.removeAttribute('data-theme'); else document.documentElement.setAttribute('data-theme', t);
  showTheme();
  toast(t === 'auto' ? 'Colour mode: Auto (follows this device).' : `Colour mode: ${t === 'light' ? 'Light' : 'Dark'}.`);
}
function showTheme() {
  const t = getTheme(), label = { light: 'Light', dark: 'Dark', auto: 'Auto' }[t];
  const b = $('#theme-btn'); b.innerHTML = THEME_ICONS[t] + `<span>${label}</span>`;
  b.title = `Colour mode: ${label}. Click to change.`;
  const dark = t === 'dark' || (t === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.querySelector('meta[name="theme-color"]').setAttribute('content', dark ? '#1F2023' : '#F2F5F3');
}
showTheme();
matchMedia('(prefers-color-scheme: dark)').addEventListener('change', showTheme);

/* ---------- clicks ---------- */
document.addEventListener('click', async e => {
  const el = e.target.closest('[data-act]'); if (!el) return;
  const act = el.dataset.act;
  if (el.tagName === 'SELECT' || el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') return;
  const OV_WRITE = ['open-sync', 'clear-paid', 'open-add', 'edit-line', 'cycle-open', 'toggle-inc', 'inc-edit', 'toggle-paid'];
  if (ovLocked() && OV_WRITE.includes(act) && el.closest('#main')) { toast('The Overview is view only for you.'); return; }
  const DELS = ['del-pol', 'del-tri', 'del-pen', 'del-note', 'del-mort', 'del-over', 'del-deal', 'del-prop'];
  if (S.armedDelete && !(DELS.includes(act) && [el.dataset.id, el.dataset.did].includes(S.armedDelete))) {
    const was = S.armedDelete; S.armedDelete = null;
    if (!DELS.includes(act) && was) render();
  }
  if (act === 'go') {
    location.hash = '#' + el.dataset.r;
  } else if (act === 'due-hide') {
    const hid = Object.assign({}, (S.layout && S.layout.dueHide) || {});
    // tidy: forget dismissals for reminders that no longer exist or whose date has moved on
    const live = new Map(renewals().map(r => [r.rid, r.date]));
    for (const k of Object.keys(hid)) if (live.get(k) !== hid[k]) delete hid[k];
    hid[el.dataset.rid] = el.dataset.date;
    S.layout = Object.assign({}, S.layout, { dueHide: hid }); renderDue();
    saveFin('layout').then(() => toast("Dismissed. It won't show again unless its date changes."), () => {});
  } else if (act === 'mort-add') {
    const mo = mortDoc();
    if (!mo.properties.length) mo.properties.push({ id: uid(), name: 'Home' });
    const pid = mo.properties.some(x => x.id === el.dataset.pid) ? el.dataset.pid : mo.properties[0].id;
    const n = mo.items.filter(x => x.propertyId === pid).length;
    const m = { id: uid(), propertyId: pid, name: n ? `Loan ${n + 1}` : 'Mortgage', start: todayISO(), term: 25 };
    setColl('open:loan:' + m.id, true); setColl('loans', false);
    mo.items.push(m); S.mortgages = mo; render();
    const nm = document.querySelector(`.mort-name[data-id="${m.id}"]`); if (nm) { nm.focus(); nm.select(); }
    try { await saveFin('mortgages'); toast('Mortgage added. Fill in its details.'); } catch {}
  } else if (act === 'sav-add') {
    const sv = savDoc(); const fl = S.savFor && S.savFor !== '*' ? S.savFor : null;
    const a = { id: uid(), name: sv.accounts.length ? `Account ${sv.accounts.length + 1}` : 'Savings', owner: fl };
    sv.accounts.push(a); setColl('open:sav:' + a.id, true); setColl('sav-accts', false); S.savings = sv; render();
    const nm = document.querySelector(`.mort-name[data-f="name"][data-id="${a.id}"]`); if (nm) { nm.focus(); nm.select(); }
    try { await saveFin('savings'); toast('Account added. Fill in its details.'); } catch {}
  } else if (act === 'del-sav') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const sv = savDoc(); const a = sv.accounts.find(x => x.id === el.dataset.id);
    sv.accounts = sv.accounts.filter(x => x.id !== el.dataset.id); S.savings = sv; render();
    try { await saveFin('savings'); toast(a && a.files && a.files.length ? 'Account deleted. Its files are still in OneDrive › Dashboard › Receipts.' : 'Account deleted.'); } catch {}
  } else if (act === 'sav-for') {
    S.savFor = el.dataset.v === '*' ? null : el.dataset.v; render();
  } else if (act === 'go-sav') {
    const id = el.dataset.id; setColl('sav-accts', false); setColl('open:sav:' + id, true); S.savFor = null;
    if (location.hash !== '#savings') location.hash = '#savings'; else render();
    setTimeout(() => { const it = document.querySelector(`.loan-item[data-sav="${id}"]`); if (it) { it.scrollIntoView({ block: 'center' }); it.classList.add('flash'); } }, 250);
  } else if (act === 'go-note') {
    const id = el.dataset.id; setColl('home-other', false); setColl('note:' + id, false);
    if (location.hash !== '#home') location.hash = '#home'; else render();
    setTimeout(() => { const nm = document.querySelector(`.note-name[data-id="${id}"]`); if (nm) { nm.closest('.note-card').scrollIntoView({ block: 'center' }); nm.closest('.note-card').classList.add('flash'); } }, 250);
  } else if (act === 'open-t') {
    setColl('open:' + el.dataset.k, el.getAttribute('aria-expanded') !== 'true'); render();
  } else if (act === 'val-edit') {
    const pid = el.dataset.id || (mortDoc().properties[0] || {}).id; if (!pid) return;
    setColl('prop:' + pid, false); render();
    const v = document.querySelector(`[data-act="prop-f"][data-id="${pid}"][data-f="value"]`);
    if (v) { v.scrollIntoView({ behavior: 'smooth', block: 'center' }); v.focus({ preventScroll: true }); }
  } else if (act === 'prop-add') {
    const mo = mortDoc(); const pr = { id: uid(), name: mo.properties.length ? `Property ${mo.properties.length + 1}` : 'Home' };
    mo.properties.push(pr); S.mortgages = mo; render();
    const nm = document.querySelector(`.mort-name[data-id="${pr.id}"]`); if (nm) { nm.focus(); nm.select(); }
    try { await saveFin('mortgages'); toast('Property added. Give it a name, then add its loans.'); } catch {}
  } else if (act === 'del-prop') {
    const mo = mortDoc();
    if (mo.items.some(x => x.propertyId === el.dataset.id)) { toast('Delete its loans first, or move them to another property.', true); return; }
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const pr = mo.properties.find(x => x.id === el.dataset.id);
    mo.properties = mo.properties.filter(x => x.id !== el.dataset.id); S.mortgages = mo; render();
    try { await saveFin('mortgages'); toast(pr && pr.files && pr.files.length ? 'Property deleted. Its files are still in OneDrive › Dashboard › Receipts.' : 'Property deleted.'); } catch {}
  } else if (act === 'deal-new') {
    openDeal(el.dataset.id);
  } else if (act === 'stmt-open') {
    openStmt(el.dataset.id);
  } else if (act === 'del-over' || act === 'del-deal') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const mo = mortDoc(); const m = (mo.items || []).find(x => x.id === el.dataset.id); if (!m) return;
    const key = act === 'del-over' ? 'overpayments' : 'deals';
    m[key] = (m[key] || []).filter(x => x.id !== el.dataset.oid); S.mortgages = mo; render();
    try { await saveFin('mortgages'); toast(act === 'del-over' ? 'Overpayment deleted.' : 'Deal removed from the history.'); } catch {}
  } else if (act === 'del-mort') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const mo = mortDoc(); const m = (mo.items || []).find(x => x.id === el.dataset.id);
    mo.items = (mo.items || []).filter(x => x.id !== el.dataset.id); S.mortgages = mo; render();
    try { await saveFin('mortgages'); toast(m && m.files && m.files.length ? 'Mortgage deleted. Its files are still in OneDrive › Dashboard › Receipts.' : 'Mortgage deleted.'); } catch {}
  } else if (act === 'coll') {
    setColl(el.dataset.k, el.getAttribute('aria-expanded') === 'true'); render();
  } else if (act === 'note-add') {
    const h = clone(S.home) || { items: [], services: [], boiler: {} }; h.notes = h.notes || [];
    const n = { id: uid(), name: '', text: '' }; h.notes.push(n);
    setColl('home-other', false); setColl('note:' + n.id, false); S.home = h; render();
    const nm = document.querySelector(`.note-name[data-id="${n.id}"]`); if (nm) nm.focus();
    try { await saveHome(); toast('Section added. Give it a name.'); } catch {}
  } else if (act === 'del-note') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const h = clone(S.home) || {}; const n = (h.notes || []).find(x => x.id === el.dataset.id);
    h.notes = (h.notes || []).filter(x => x.id !== el.dataset.id); setColl(did, false);
    S.home = h; render();
    try { await saveHome(); toast(n && n.files && n.files.length ? 'Section deleted. Its files are still in OneDrive › Dashboard › Receipts.' : 'Section deleted.'); } catch {}
  } else if (act === 'file-attach') {
    startAttach(el.dataset.t);
  } else if (act === 'file-detach') {
    detachFile(el);
  } else if (act === 'theme') {
    setTheme({ light: 'dark', dark: 'auto', auto: 'light' }[getTheme()]); // Light → Dark → Auto → Light
  } else if (act === 'item-edit') {
    openItem(el.dataset.id);
  } else if (act === 'svc-edit') {
    openSvc(el.dataset.id);
  } else if (act === 'item-yrs') {
    const from = $('#item-purchased').value || todayISO(); $('#item-expiry').value = addMonths(from, 12 * Number(el.dataset.n));
  } else if (act === 'item-del' || act === 'svc-del') {
    const ctx = act === 'item-del' ? itemCtx : svcCtx; if (!ctx || !ctx.id) return;
    if (!ctx.armed) { ctx.armed = true; el.textContent = 'Tap again to delete'; return; }
    const h = clone(S.home) || {};
    if (act === 'item-del') h.items = (h.items || []).filter(i => i.id !== ctx.id); else h.services = (h.services || []).filter(s => s.id !== ctx.id);
    S.home = h; itemCtx = svcCtx = null; closeSheets(); render();
    try { await saveHome(); toast(act === 'item-del' ? 'Item deleted.' : 'Service deleted.'); } catch {}
  } else if (act === 'open-add') {
    openTxSheet(null);
  } else if (act === 'inc-edit') {
    openInc(el.dataset.n);
  } else if (act === 'inc-del') {
    if (!incCtx || incCtx.n == null) return;
    if (!incCtx.armed) { incCtx.armed = true; el.textContent = 'Tap again to delete'; return; }
    const b = clone(S.budget); b.incomes.splice(incCtx.n, 1);
    S.budget = b; incCtx = null; closeSheets(); render();
    try { await saveFin('budget'); toast('Income deleted.'); } catch {}
  } else if (act === 'edit-line') {
    openLine(el.dataset.id);
  } else if (act === 'line-del') {
    if (!lineCtx || !lineCtx.id) return;
    if (!lineCtx.armed) { lineCtx.armed = true; el.textContent = 'Tap again to delete'; return; }
    const b = clone(S.budget); b.items = b.items.filter(i => i.id !== lineCtx.id);
    S.budget = b; lineCtx = null; closeSheets(); render();
    try { await saveFin('budget'); toast('Budget line deleted.'); } catch {}
  } else if (act === 'open-sync') {
    const a = S.account, bal = currentBalance();
    $('#sync-status').textContent = bal ? `Balance ${money(bal.value)} · ${balLine(bal)}.${bal.source === 'feed' ? ' Payments still pending at Nationwide only reach the feed once they clear (often 1–3 working days), so the app’s available balance can be lower.' : ''}${S.feed ? ' The feed updates each morning; a balance you enter here is used until the next reading after it.' : ''}` : 'No balance set yet.';
    $('#bal-amount').value = bal ? bal.value.toFixed(2) : '';
    openSheet('sync-sheet');
  } else if (act === 'renew-edit') {
    openRenew(el.dataset);
  } else if (act === 'renew-remove') {
    if (!renewCtx) return;
    const ins = clone(S.insurance) || {};
    if (renewCtx.vid) { const v = (ins.vehicles || []).find(x => x.id === renewCtx.vid); if (v) v[renewCtx.field] = null; }
    else { ins.ignore = ins.ignore || {}; ins.ignore[renewCtx.key] = true; }
    S.insurance = ins; renewCtx = null; closeSheets(); render();
    try { await saveFin('insurance'); toast('Reminder removed.'); } catch {}
  } else if (act === 'pol-tab') {
    S.polTab = el.dataset.key; render();
  } else if (act === 'pen-edit') {
    S.penEdit = Number(el.dataset.i); render();
    const f = $('#pen-form'); if (f) { f.scrollIntoView({ behavior: 'smooth', block: 'center' }); $('#pen-value').focus({ preventScroll: true }); }
  } else if (act === 'pen-cancel') {
    S.penEdit = null; render();
  } else if (act === 'del-pen') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const pz = clone(S.pensions); pz.rows.splice(Number(el.dataset.i), 1);
    S.penEdit = null; S.pensions = pz; render();
    try { await saveFin('pensions'); toast('Valuation deleted.'); } catch {}
  } else if (act === 'del-tri') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const ins = clone(S.insurance) || {};
    ins.trinity = (ins.trinity || []).filter(c => c.id !== el.dataset.id);
    S.insurance = ins; render();
    try { await saveFin('insurance'); toast('Charge deleted.'); } catch {}
  } else if (act === 'del-pol') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const ins = clone(S.insurance) || {};
    (ins[el.dataset.key] || []).splice(Number(el.dataset.idx), 1);
    S.insurance = ins; render();
    try { await saveFin('insurance'); toast('Policy deleted.'); } catch {}
  } else if (act === 'close-sheet') { closeSheets();
  } else if (act === 'toggle-paid') {
    const it = items().find(i => i.id === el.dataset.id); if (!it) return;
    const c = payCycle(), k = c.key;
    const p = clone(S.paid) || { months: {} }; p.months = p.months || {};
    p.months[k] = p.months[k] || {};
    const st = tickState(p.months[k], it.id, matchCycle(c));
    if (st.paid) { if (st.m) p.months[k][it.id] = 'no'; else delete p.months[k][it.id]; }
    else { if (st.m) delete p.months[k][it.id]; else p.months[k][it.id] = true; }
    S.paid = p; render();
    try { await saveFin('paid'); } catch {}
  } else if (act === 'toggle-inc') {
    const c = payCycle(), k = c.key, id = 'inc:' + el.dataset.id;
    const p = clone(S.paid) || { months: {} }; p.months = p.months || {}; p.months[k] = p.months[k] || {};
    const st = tickState(p.months[k], id, matchCycle(c));
    if (st.paid) { if (st.m) p.months[k][id] = 'no'; else delete p.months[k][id]; }
    else { if (st.m) delete p.months[k][id]; else p.months[k][id] = true; }
    S.paid = p; render();
    try { await saveFin('paid'); } catch {}
  } else if (act === 'cycle-open') {
    const c = payCycle();
    $('#cycle-day').value = c.on ? cycleDay() : '';
    $('#cycle-note').textContent = c.on ? `This pay month: ${fmtDate(c.start)} to ${fmtDate(c.end)}.` : 'Right now each month runs from the 1st. If you\'re paid at the end of the month, start it on the earliest day your pay usually arrives.';
    const eb = $('#cycle-early'); eb.hidden = !c.on; eb.textContent = c.early ? 'Undo early start' : 'Pay came early: start the next pay month today';
    openSheet('cycle-sheet');
  } else if (act === 'cycle-early') {
    const c = payCycle(), b = clone(S.budget) || { incomes: [], items: [] }; b.cycleStarts = Object.assign({}, b.cycleStarts);
    if (c.early) b.cycleStarts[c.key] = c.base; else b.cycleStarts[c.nextKey] = todayISO(); // undo pins the usual start, so a bank match can't move it again
    S.budget = b; closeSheets(); render();
    try { await saveFin('budget'); toast(c.early ? 'Early start undone.' : `${payCycle().label.split(' · ')[0]} has started.`); } catch {}
  } else if (act === 'clear-paid') {
    // two taps, so one stray tap can't wipe the month's ticks
    if (!S.armedClear) { S.armedClear = true; render(); setTimeout(() => { if (S.armedClear) { S.armedClear = false; render(); } }, 4000); return; }
    S.armedClear = false;
    const k = payCycle().key, p = clone(S.paid) || { months: {} }; p.months = p.months || {};
    const keepIn = Object.fromEntries(Object.entries(p.months[k] || {}).filter(([id]) => id.startsWith('inc:')));
    p.months[k] = keepIn; // payments go back to automatic: ticked only if seen in the bank
    S.paid = p; render();
    try { await saveFin('paid'); toast(S.txns ? 'Ticks cleared. Payments seen in the bank stay ticked.' : 'All payments unticked for this month.'); } catch {}
  } else if (act === 'signin') {
    const hint = signinHint(); // go straight to your account; the account picker only for a first sign-in
    G.msal.loginRedirect(hint ? { scopes: CONFIG.scopes, loginHint: hint } : { scopes: CONFIG.scopes, prompt: 'select_account' });
  } else if (act === 'signout') {
    try { localStorage.removeItem(LS_KEY); localStorage.removeItem(FILE_KEY); localStorage.removeItem(HINT_KEY); } catch {} // signing out stops the automatic sign-in too
    G.msal.logoutRedirect({ account: G.account, postLogoutRedirectUri: location.origin + location.pathname });
  } else if (act === 'setup-create') {
    el.disabled = true; setupMsg('Creating your data file in OneDrive…');
    try { await createOwnFile(); S.mode = 'graph'; S.loadedFin = S.loadedMonths = true; setSync('Saved to OneDrive'); render();
      toast('Data file created. Use Restore a backup at the bottom to bring in your data.'); }
    catch (e) { el.disabled = false; setupMsg('Couldn\'t create the file (' + (e.status || e.code) + '). Check you\'re signed in to the right account and try again.', true); }
  } else if (act === 'setup-link') {
    const link = $('#setup-link').value; if (!/^https:\/\//.test(link.trim())) { setupMsg('Paste the full sharing link, starting https://', true); return; }
    el.disabled = true; setupMsg('Opening the shared file…');
    try { await openSharedLink(link); await loadRemote(); }
    catch (e) { el.disabled = false; setupMsg(e.code === 'nofile' ? 'That shared folder has no finances-data.json in it.' : 'Couldn\'t open that link. Check it was shared with this Microsoft account, with edit access.', true); }
  } else if (act === 'retry') {
    location.reload();
  } else if (act === 'backup') {
    const data = JSON.stringify({ kind: 'household-finances-backup', exportedAt: new Date().toISOString(), budget: S.budget, account: S.account, insurance: S.insurance, pensions: S.pensions, paid: S.paid, home: S.home, layout: S.layout, mortgages: S.mortgages, savings: S.savings, months: S.months }, null, 1);
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([data], { type: 'application/json' }));
    a.download = `finances-backup-${todayISO()}.json`; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000); toast('Backup downloaded.');
  }
});

/* ---------- inputs ---------- */
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'home-q') { S.homeQ = t.value; render(); }
  else if (t.classList.contains('note-text')) t.rows = Math.min(30, Math.max(3, t.value.split('\n').length + 1)); // grows as you type
});
document.addEventListener('change', async e => {
  const t = e.target;
  if (t.dataset.act === 'pol-f') {
    const ins = clone(S.insurance) || {}; const row = (ins[t.dataset.key] || [])[Number(t.dataset.idx)]; if (!row) return;
    const f = t.dataset.f; let val = t.value.trim();
    if (f === 'start' && !val) { t.value = row.start; return; }
    if (['premium', 'annual', 'excess', 'ncd'].includes(f)) val = val === '' ? null : Number(val);
    else if (f === 'policy') val = val.toUpperCase();
    row[f] = val === '' ? null : val; if (f === 'policy' || f === 'insurer') t.value = val || '';
    S.insurance = ins; S.pendingRender = true;
    const names = { insurer: 'Insurer', start: 'Start date', premium: 'Premium', annual: 'Annual premium', excess: 'Excess', ncd: 'No-claims years', policy: 'Policy number' };
    try { await saveFin('insurance'); toast(`${names[f] || 'Policy'} saved.`); } catch {}
  } else if (t.dataset.act === 'prop-f') {
    const mo = mortDoc(); const pr = mo.properties.find(x => x.id === t.dataset.id); if (!pr) return;
    const f = t.dataset.f; let v = t.value.trim();
    if (f === 'name' && !v) { t.value = pr.name || 'Home'; return; }
    if (f === 'value') v = v === '' ? null : Math.max(0, Number(v));
    if (f === 'councilAccount') v = v.toUpperCase();
    pr[f] = v === '' ? null : v; S.mortgages = mo; S.pendingRender = true;
    const names = { name: 'Name', value: 'Property value', valuedOn: 'Valuation date', epc: 'EPC rating', epcExpiry: 'EPC expiry date', councilBand: 'Council tax band', councilAccount: 'Council tax account number' };
    try { await saveFin('mortgages'); toast(`${names[f] || 'Property'} saved.`); } catch {}
  } else if (t.dataset.act === 'mort-f') {
    const mo = mortDoc(); const m = (mo.items || []).find(x => x.id === t.dataset.id); if (!m) return;
    const f = t.dataset.f; let v = t.value.trim();
    if (f === 'name' && !v) { t.value = m.name || 'Mortgage'; return; }
    if (['opening', 'monthly', 'rate', 'term', 'productFee', 'ercPct', 'allowPct', 'propertyValue'].includes(f)) v = v === '' ? null : Math.max(0, Number(v));
    if (f === 'accountNo') v = v.toUpperCase();
    m[f] = v === '' ? null : v; S.mortgages = mo; S.pendingRender = true;
    const names = { propertyId: 'Property', name: 'Name', start: 'Start date', opening: 'Opening balance', term: 'Term', monthly: 'Monthly payment', rateName: 'Rate name', rate: 'Rate', rateExpiry: 'Rate end date', lender: 'Lender', accountNo: 'Account number', productFee: 'Product fee', ercPct: 'Early repayment charge', allowPct: 'Overpayment allowance', propertyValue: 'Property value', valuedOn: 'Valuation date' };
    try { await saveFin('mortgages'); toast(`${names[f] || 'Mortgage'} saved.`); } catch {}
  } else if (t.dataset.act === 'sav-f') {
    const sv = savDoc(); const a = sv.accounts.find(x => x.id === t.dataset.id); if (!a) return;
    const f = t.dataset.f; let v = t.value.trim();
    if (f === 'name' && !v) { t.value = a.name || 'Savings'; return; }
    if (f === 'balance' || f === 'rate') v = v === '' ? null : Math.max(0, Number(v));
    if (f === 'accountNo') v = v.toUpperCase();
    a[f] = v === '' ? null : v;
    if (f === 'balance' && !t.closest('.loan').querySelector('[data-f="asOf"]').value) a.asOf = todayISO(); // a new balance is as of today unless you say otherwise
    S.savings = sv; S.pendingRender = true;
    const names = { name: 'Name', owner: 'Who it\'s for', provider: 'Provider', type: 'Account type', accountNo: 'Account number', balance: 'Balance', asOf: 'Balance date', rate: 'Interest rate', matures: 'Maturity date' };
    try { await saveFin('savings'); toast(`${names[f] || 'Account'} saved.`); } catch {}
  } else if (t.dataset.act === 'note-f') {
    const h = clone(S.home) || { items: [], services: [], boiler: {} }; const n = (h.notes || []).find(x => x.id === t.dataset.id); if (!n) return;
    const f = t.dataset.f; n[f] = f === 'text' ? t.value.replace(/\s+$/, '') : (t.value.trim() || null);
    S.home = h; S.pendingRender = true;
    try { await saveHome(); toast({ name: 'Name saved.', company: 'Company saved.', account: 'Account number saved.', expiry: 'Expiry date saved.' }[f] || 'Notes saved.'); } catch {}
  } else if (t.dataset.act === 'boiler-f') {
    const h = clone(S.home) || { items: [], services: [], boiler: {} }; h.boiler = h.boiler || {};
    const f = t.dataset.f; let v = t.value.trim();
    if (f === 'interval') v = Math.min(36, Math.max(1, parseInt(v, 10) || 12));
    if (f === 'nextDue' && !v) delete h.boiler.nextDue; else h.boiler[f] = v || null;
    S.home = h; S.pendingRender = true;
    try { await saveHome(); toast('Boiler details saved.'); } catch {}
  } else if (t.dataset.act === 'tab-name') {
    const ins = clone(S.insurance) || {}; const val = t.value.trim();
    if (!val) { t.value = (ins.tabNames && ins.tabNames[t.dataset.key]) || 'House'; return; }
    ins.tabNames = Object.assign({}, ins.tabNames, { [t.dataset.key]: val }); S.insurance = ins; S.pendingRender = true;
    try { await saveFin('insurance'); toast('Name saved.'); } catch {}
  } else if (t.dataset.act === 'veh') {
    const ins = clone(S.insurance); const v = (ins.vehicles || []).find(x => x.id === t.dataset.id); if (!v) return;
    const f = t.dataset.f;
    let val = t.value.trim();
    if (f === 'reg') val = val.toUpperCase().replace(/\s+/g, ' ');
    if (f === 'licenceNo') val = val.toUpperCase().replace(/\s+/g, '');
    if ((f === 'reg' || f === 'owner') && !val) { t.value = v[f] || ''; return; }
    v[f] = val || null; S.insurance = ins; t.value = val;
    S.pendingRender = true; // chips and tab names refresh once you leave the boxes
    const msg = { reg: 'Registration updated.', owner: 'Driver updated.', licenceNo: 'Licence number saved.', licenceDate: 'Licence date saved.' };
    try { await saveFin('insurance'); toast(msg[f] || 'Date updated.'); } catch {}
  }
});
document.addEventListener('submit', async e => {
  const f = e.target;
  if (f.id === 'bal-form') {
    e.preventDefault();
    const v = Math.round(parseFloat($('#bal-amount').value) * 100) / 100; if (!isFinite(v)) return;
    const a = clone(S.account) || { name: 'Nationwide current', history: [] };
    a.balance = v; a.asOf = new Date().toISOString(); a.source = 'manual';
    a.history = (a.history || []).filter(h => h.d !== todayISO()).concat([{ d: todayISO(), b: v }]).slice(-400);
    S.account = a; closeSheets(); render();
    try { await saveFin('account'); toast('Balance updated to ' + money(v) + '.'); } catch {}
  } else if (f.id === 'tri-form') {
    e.preventDefault();
    const year = parseInt($('#tri-year').value, 10), kind = $('#tri-kind').value;
    let amount = Math.round(parseFloat($('#tri-amount').value) * 100) / 100;
    if (!year || !isFinite(amount)) { toast('Enter a year and an amount.', true); return; }
    if (kind.startsWith('Credit')) amount = -Math.abs(amount);
    const ins = clone(S.insurance) || {};
    (ins.trinity = ins.trinity || []).push({ id: uid(), year, amount, kind, note: $('#tri-note').value.trim() });
    S.insurance = ins; render();
    try { await saveFin('insurance'); toast(`Added ${money(amount)} for ${year}.`); } catch {}
  } else if (f.id === 'pen-form') {
    e.preventDefault();
    const pz = clone(S.pensions) || { provider: 'Pension', rows: [] };
    const row = { date: $('#pen-date').value, monthly: Number($('#pen-monthly').value) || 0, paidIn: Number($('#pen-paid').value), value: Number($('#pen-value').value) };
    const editing = S.penEdit != null && pz.rows[S.penEdit];
    if (editing) pz.rows[S.penEdit] = { ...pz.rows[S.penEdit], ...row }; else pz.rows.push(row);
    S.penEdit = null; S.pensions = pz; if (document.activeElement) document.activeElement.blur(); render();
    try { await saveFin('pensions'); toast(editing ? 'Valuation updated.' : 'Valuation added.'); } catch {}
  }
});
// catch up on any redraw skipped while a box had focus
$('#main').addEventListener('focusout', () => setTimeout(() => {
  const ae = document.activeElement;
  if (S.pendingRender && !($('#main').contains(ae) && ae.matches('input,select,textarea'))) render();
}, 0));
window.addEventListener('hashchange', () => { render(); window.scrollTo(0, 0); });

/* ---------- pinned tiles: track header height and add a shadow once stuck ---------- */
const hdr = document.querySelector('.top');
const setHdr = () => document.documentElement.style.setProperty('--hdr-h', hdr.offsetHeight + 'px');
setHdr();
try { new ResizeObserver(setHdr).observe(hdr); } catch { window.addEventListener('resize', setHdr); }
window.addEventListener('scroll', () => {
  const k = document.querySelector('.kpis.sticky'); if (!k) return;
  k.classList.toggle('stuck', k.getBoundingClientRect().top <= hdr.getBoundingClientRect().bottom + 1 && window.scrollY > 40);
}, { passive: true });

/* ---------- boot ---------- */
async function boot() {
  render();
  if (!window.msal || /PASTE-YOUR-CLIENT-ID/.test(CONFIG.clientId)) { // not set up yet: work from this browser only
    S.mode = 'local'; loadLocal(); S.loadedFin = S.loadedMonths = true; render(); return;
  }
  G.msal = new msal.PublicClientApplication({
    // Microsoft returns to this page after sign-in. To use the v5 sign-in "bridge" instead, register
    // https://paulbaker1005.github.io/dashboard/redirect.html as an SPA redirect URI in Azure, then set
    // redirectUri to: location.origin + location.pathname.replace(/[^/]*$/, '') + 'redirect.html'
    auth: { clientId: CONFIG.clientId, authority: CONFIG.authority, redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: 'localStorage' }
  });
  try { if (G.msal.initialize) await G.msal.initialize(); const res = await G.msal.handleRedirectPromise(); G.account = (res && res.account) || G.msal.getAllAccounts()[0] || null; }
  catch (e) { G.account = G.msal.getAllAccounts()[0] || null; }
  if (!G.account) {
    // The saved sign-in only lasts while the browser (or the iPhone app) stays open. If this device signed in before,
    // go to Microsoft straight away: while you're still signed in there ("Stay signed in"), it sends you back with
    // nothing to type. Tried once per session, so a cancelled or failed attempt shows the button instead of looping.
    const hint = signinHint(); let tried = false;
    try { tried = sessionStorage.getItem(AUTO_KEY) === '1'; } catch {}
    if (hint && !tried) {
      try { sessionStorage.setItem(AUTO_KEY, '1'); } catch {}
      screen('<h2>Household Finances</h2><p class="muted">Signing you back in…</p>');
      try { await G.msal.loginRedirect({ scopes: CONFIG.scopes, loginHint: hint }); return; } catch (e) { /* fall through to the button */ }
    }
    S.mode = 'signin';
    screen(`<h2>Household Finances</h2><p class="muted">Sign in with your Microsoft account to open your data file in OneDrive. Your figures stay in your OneDrive; this page stores nothing else.</p>
      <button class="btn primary" data-act="signin">Sign in with Microsoft</button>`);
    return;
  }
  try { sessionStorage.removeItem(AUTO_KEY); if (G.account.username) localStorage.setItem(HINT_KEY, G.account.username); } catch {}
  $('#signout-btn').hidden = $('#signout-sep').hidden = false;
  loadLocal(); // show the last copy straight away while OneDrive loads
  try {
    const saved = JSON.parse(localStorage.getItem(FILE_KEY) || 'null');
    if (saved) { G.driveId = saved.driveId; G.itemId = saved.itemId; }
    else if (!(await locateOwnFile())) return showSetup();
    await loadRemote();
  } catch (e) { showError(e); }
}
boot();
})();
