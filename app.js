(() => {
'use strict';
/* ---------- helpers ---------- */
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
// Names shown on screen (bank, bank-feed service, solar kit, service-charge company) come from "labels" in your
// private data file, so this public code names no people, bank or brands. These are the fallbacks.
const LBL_DEF = { bank: 'your bank', feed: 'the bank feed service', solar: 'Solar battery', roof: 'Roof', svc: 'Service charge' };
const LBL = k => { const l = S.extra && S.extra.labels; return (l && l[k]) || LBL_DEF[k]; };
const GBP = new Intl.NumberFormat('en-GB',{style:'currency',currency:'GBP'});
const GBP0 = new Intl.NumberFormat('en-GB',{style:'currency',currency:'GBP',maximumFractionDigits:0});
// Hide values (Settings / the eye button): on these pages every £ figure reads £xxx, for showing the dashboard to friends
const HIDE_KEY = 'household-finances-hide', HIDE_PAGES = ['overview', 'savings', 'mortgage', 'pensions'];
let hideVals = false; try { hideVals = localStorage.getItem(HIDE_KEY) === '1'; } catch {}
const valsHidden = () => hideVals && HIDE_PAGES.includes(location.hash.slice(1) || 'overview');
const money = (n, whole) => valsHidden() ? '£xxx' : (whole ? GBP0 : GBP).format(Number(n) || 0);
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
const DOCS = ['budget', 'account', 'insurance', 'pensions', 'paid', 'home', 'layout', 'mortgages', 'savings', 'bin', 'cal']; // cal: the family calendar's events // bin: cards deleted in the last 30 days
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
  const extra = Object.fromEntries(Object.entries(d || {}).filter(([k]) => !known.has(k)));
  if (d && d.kind === 'household-finances-data') S.extra = extra;
  else if (d && d.kind === 'household-finances-backup') S.extra = Object.assign({}, S.extra, extra); // a backup brings its on-screen names; an older one without them leaves the current names
  S.paid = (d && d.paid) || S.paid || { months: {} };
  S.months = (d && d.months) || {};
  if (d && d.kind === 'household-finances-data' && !d.bin) S.bin = [];
 
}
function saveLocal() { try { localStorage.setItem(LS_KEY, JSON.stringify(snapshot())); return true; } catch { return false; } }
function loadLocal() { try { const v = JSON.parse(localStorage.getItem(LS_KEY) || 'null'); if (v) { applyData(v); return true; } } catch {} return false; }
/* ---------- changes not in OneDrive yet ----------
   G.base is the text of the OneDrive copy this device last had. From the first unsaved change until it's saved, that text is also kept
   on the device (PEND_KEY), next to the changed copy (LS_KEY). When OneDrive turns out to hold a newer copy, the three are compared:
   what only one side changed is taken from that side, and a record changed on both waits for you to choose (CHOICE_KEY). */
const PEND_KEY = 'household-finances-unsaved-v1', CHOICE_KEY = 'household-finances-choices-v1';
const fileTag = () => G.driveId + '|' + G.itemId;
function setPend(base) {
  G.dirty = base != null;
  try { if (G.dirty) localStorage.setItem(PEND_KEY, JSON.stringify({ file: fileTag(), base })); else localStorage.removeItem(PEND_KEY); return true; } catch { return false; }
}
function loadPend() { // on opening the page: changes a closed page never managed to save
  try { const p = JSON.parse(localStorage.getItem(PEND_KEY) || 'null'); if (p && p.file === fileTag() && typeof p.base === 'string') { G.base = p.base; G.dirty = true; } } catch {}
}
const isObj = o => !!o && typeof o === 'object' && !Array.isArray(o);
function same(a, b) { // equal whatever the order of the fields; missing and null count as the same
  if (a == null || b == null) return a == null && b == null;
  if (typeof a !== 'object' || typeof b !== 'object') return a === b;
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  if (Array.isArray(a)) return a.length === b.length && a.every((x, i) => same(x, b[i]));
  return [...new Set([...Object.keys(a), ...Object.keys(b)])].every(k => same(a[k], b[k]));
}
const idList = l => Array.isArray(l) && l.every(x => isObj(x) && x.id != null) && new Set(l.map(x => x.id)).size === l.length;
// one record that must stay in one piece (a balance and its date, a tariff and its end date), not merged field by field
const WHOLE = /^(account|home\/boiler|home\/energy\/(elec|gas|exp)|home\/solar\/system\/\w+)$/;
function merge3(base, mine, theirs, path, out) {
  if (same(mine, base) || same(mine, theirs)) return theirs;
  if (same(theirs, base)) return mine;
  const record = (isObj(mine) && mine.id != null) || (isObj(theirs) && theirs.id != null) || WHOLE.test(path.join('/'));
  if (!record && isObj(mine) && isObj(theirs)) {
    const r = {}, b = isObj(base) ? base : {};
    for (const k of new Set([...Object.keys(theirs), ...Object.keys(mine)])) { const v = merge3(b[k], mine[k], theirs[k], [...path, k], out); if (v !== undefined) r[k] = v; }
    return r;
  }
  if (idList(mine) && idList(theirs) && (base == null || idList(base)) && (mine.length || theirs.length)) {
    const at = l => new Map((l || []).map(x => [x.id, x])), b = at(base), m = at(mine), t = at(theirs);
    const both = l => l.map(x => x.id).filter(id => b.has(id) && m.has(id) && t.has(id));
    const moved = !same(both(mine), both(base || [])) && same(both(theirs), both(base || [])); // only this device changed the order
    const [first, then] = moved ? [mine, theirs] : [theirs, mine];
    return [...new Set([...first, ...then].map(x => x.id))].map(id => merge3(b.get(id), m.get(id), t.get(id), [...path, { id }], out)).filter(x => x != null);
  }
  if (path[0] === 'layout') return mine; // the order of cards and tabs: the latest arrangement wins
  out.push({ path, mine: mine === undefined ? null : mine });
  return theirs;
}
const choices = () => { try { const c = JSON.parse(localStorage.getItem(CHOICE_KEY) || 'null'); return c && c.file === fileTag() && Array.isArray(c.list) ? c.list : []; } catch { return []; } };
function setChoices(list) { try { if (list.length) localStorage.setItem(CHOICE_KEY, JSON.stringify({ file: fileTag(), list })); else localStorage.removeItem(CHOICE_KEY); return true; } catch { return false; } }
// take in the copy just read from OneDrive, keeping whatever this device hasn't saved yet
function takeCopy(text, etag) {
  const theirs = text.trim() ? JSON.parse(text) : {};
  if (G.dirty) {
    let base = {}; try { base = JSON.parse(G.base || '{}'); } catch {}
    const mine = snapshot(), out = []; for (const d of [base, mine]) for (const k of ['kind', 'version', 'savedAt']) { if (theirs[k] == null) delete d[k]; else d[k] = theirs[k]; }
    const merged = merge3(base, mine, theirs, [], out);
    if (out.length && !setChoices([...choices(), ...out.map(c => Object.assign({ key: uid() }, c))])) throw { code: 'storage' }; // never drop your version if it can't be kept
    applyData(merged);
  } else applyData(theirs);
  G.base = text; G.etag = etag;
  saveLocal();
  if (G.dirty) setPend(text);
}
/* the choice itself: a banner on every page until each one is settled */
const CH_SECT = { budget: 'Budget', account: 'Balance', insurance: 'Cover', pensions: 'Pension', paid: 'Payments ticked', home: 'Home', mortgages: 'Mortgage', savings: 'Savings', bin: 'Deleted cards', cal: 'Calendar', months: 'One-off payments', labels: 'Names on screen' };
const chName = o => isObj(o) ? o.name || o.title || o.what || o.desc || o.owner || o.label || '' : '';
function chAt(doc, path) { return path.reduce((o, p) => o == null ? undefined : isObj(p) ? (Array.isArray(o) ? o.find(x => x && x.id === p.id) : undefined) : o[p], doc); }
function chPut(doc, path, v) {
  let o = doc;
  path.forEach((p, i) => {
    const last = i === path.length - 1, next = path[i + 1];
    if (isObj(p)) {
      const n = o.findIndex(x => x && x.id === p.id);
      if (last) { if (v == null) { if (n >= 0) o.splice(n, 1); } else if (n >= 0) o[n] = v; else o.push(v); }
      else { if (n < 0) o.push({ id: p.id }); o = o[n < 0 ? o.length - 1 : n]; }
    } else if (last) { if (v == null) delete o[p]; else o[p] = v; }
    else { if (o[p] == null) o[p] = isObj(next) ? [] : {}; o = o[p]; }
  });
}
const chWord = k => { const s = String(k).replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase(); return s[0].toUpperCase() + s.slice(1); };
const chVal = v => v == null || v === '' ? 'empty' : v === true ? 'Yes' : v === false || v === 'no' ? 'No' : Array.isArray(v) ? `${v.length} ${v.length === 1 ? 'entry' : 'entries'}` : isObj(v) ? 'details' : /^\d{4}-\d{2}-\d{2}$/.test(v) ? fmtDate(v) : String(v).slice(0, 80);
function chSide(v, other) {
  if (v == null) return '<p class="muted">Deleted or empty</p>';
  if (!isObj(v)) return `<p>${esc(chVal(v))}</p>`;
  const ks = [...new Set([...Object.keys(v), ...Object.keys(other || {})])].filter(k => k !== 'id' && !same(v[k], (other || {})[k])), show = ks.slice(0, 6);
  return `<dl>${show.map(k => `<div><dt>${esc(chWord(k))}</dt><dd>${esc(chVal(v[k]))}</dd></div>`).join('')}</dl>${ks.length > 6 ? `<p class="muted">and ${ks.length - 6} more</p>` : ''}`;
}
function choiceBanner() {
  const n = S.mode === 'graph' ? choices().length : 0; if (!n) return '';
  return `<div class="banner choice-banner" role="status"><span><b>${n === 1 ? 'One of your changes needs' : n + ' of your changes need'} a decision.</b> The same thing was also changed on another device. Your version is kept here until you choose.</span><button type="button" class="btn small" data-act="choice-open">Choose</button></div>`;
}
function paintChoices() {
  const l = choices(), doc = snapshot();
  $('#choice-list').innerHTML = l.map(c => {
    const now = chAt(doc, c.path), last = c.path[c.path.length - 1];
    const nm = chName(c.mine) || chName(now) || (c.path.length > 1 && !isObj(last) ? c.path[0] === 'paid' ? (items().find(i => i.id === last) || {}).name || 'A payment' : chWord(last) : '');
    return `<section class="choice"><h4>${esc([CH_SECT[c.path[0]] || chWord(c.path[0]), nm].filter(Boolean).join(' · '))}</h4><div class="choice-two">
      <div><b>Yours, from this device</b>${chSide(c.mine, now)}<button type="button" class="btn small" data-act="choice-mine" data-key="${esc(c.key)}">Use mine</button></div>
      <div><b>The other device's</b>${chSide(now, c.mine)}<button type="button" class="btn small" data-act="choice-theirs" data-key="${esc(c.key)}">Keep this one</button></div></div></section>`; }).join('');
}
async function choose(key, useMine) {
  const l = choices(), c = l.find(x => x.key === key); if (!c) return;
  if (useMine) { const doc = clone(snapshot()); chPut(doc, c.path, c.mine); applyData(doc); }
  // your version leaves the waiting list only once the changed copy is safely kept on this device
  const p = useMine ? writeDoc() : Promise.resolve();
  setChoices(l.filter(x => x !== c));
  if (l.length > 1) paintChoices(); else closeSheets();
  render();
  try { await p; toast(useMine ? 'Your version is saved.' : "Kept the other device's version."); } catch {}
}
// every change saves the whole file, a moment later, once (rapid changes are batched)
function writeDoc() {
  const kept = saveLocal();
  if (S.mode !== 'graph') return Promise.resolve();
  G.rev = (G.rev || 0) + 1;
  if (!G.dirty) G.kept = setPend(G.base || '{}') && kept; else G.kept = kept && G.kept !== false;
  setSync('Saving…');
  if (!G.pending) G.pending = new Promise((res, rej) => setTimeout(() => { G.pending = null; flush().then(res, rej); }, 500));
  return G.pending;
}
const saveFin = () => writeDoc();

function setSync(t) { const el = $('#sync-state'); if (el) el.textContent = t; }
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
function flush() { // one save at a time, in order
  G.saving = Promise.resolve(G.saving).catch(() => {}).then(async () => {
    for (let n = 0; ; n++) {
      const rev = G.rev, body = JSON.stringify(snapshot(), null, 1);
      // If-Match: only save over the version this device last saw, so a change made elsewhere is never overwritten
      const r = await gfetch(`${itemUrl()}/content`, { method: 'PUT', headers: Object.assign({ 'Content-Type': 'application/json' }, G.etag ? { 'If-Match': G.etag } : {}), body });
      if (r.status === 412 && n < 3) { const c = await fetchCopy(); if (!c) throw { code: 'http', status: 404 }; takeCopy(c.text, c.meta.eTag || null); render(); continue; } // changed on another device: put both together, then save again
      if (!r.ok) throw { code: 'http', status: r.status };
      const j = await r.json(); G.etag = j.eTag || j['@odata.etag'] || null; G.base = body;
      setPend(G.rev === rev ? null : body); // something changed while this was being saved: that part is still to go
      break;
    }
    setSync('Saved to OneDrive');
    saveDueList(); // keep the phone-alert list in step with what you just changed
    sendCal(); // and what the speaker reads out
  });
  return G.saving.catch(e => {
    setSync('Not saved');
    toast(G.kept ? "Couldn't save to OneDrive. Your change is kept on this device and will be saved when you're back online." : "Couldn't save to OneDrive, and this device has no room to keep the change. Leave this page open until it saves.", true);
    throw e;
  });
}
// try again to save what's still waiting
function saveWaiting() { if (G.dirty && !G.pending && S.mode === 'graph') writeDoc().catch(() => {}); }
window.addEventListener('online', saveWaiting);
async function fetchCopy() { // the data file as it is in OneDrive now; null if it's gone
  const m = await gfetch(itemUrl());
  if (m.status === 404) return null;
  if (!m.ok) throw { code: 'http', status: m.status };
  const meta = await m.json();
  const url = meta['@microsoft.graph.downloadUrl'];
  const c = url ? await fetch(url, { cache: 'no-store' }) : await gfetch(`${itemUrl()}/content`);
  if (!c.ok) throw { code: 'http', status: c.status };
  return { meta, text: await c.text() };
}
async function loadRemote() {
  const c = await fetchCopy();
  if (!c) { localStorage.removeItem(FILE_KEY); G.driveId = G.itemId = null; return showSetup(); }
  const meta = c.meta;
  takeCopy(c.text, meta.eTag || null);
  G.folder = meta.parentReference && meta.parentReference.driveId && meta.parentReference.id ? meta.parentReference : null;
  S.mode = 'graph'; S.loadedFin = S.loadedMonths = true;
  setSync('Saved to OneDrive');
  render();
  loadFeed(meta.parentReference);
  checkViewer();
  checkFiles();
  loadPlans();
  saveWaiting(); // changes an earlier visit couldn't save
}
/* ---------- bank balance feed: balances.csv, copied into the Dashboard folder each morning ---------- */
// the file comes from the bank feed service (timestamp,account,balance,currency). Its own Petty Cash and Undeposited Funds
// rows are ignored. The free plan has one bank feed, so every other account name is your bank account,
// even if it's renamed there later.
const FEED_FILE = 'balances.csv', FEED_SYSTEM = ['petty cash', 'undeposited funds'];
// The last bank balance is remembered on this device (amount and time only), so a refresh doesn't show an older typed-in balance
// while the feed loads. It keeps its own time, so a balance typed in later still wins. Signing out clears it.
const FEED_KEY = 'household-finances-feed-v1';
function loadFeedLocal() {
  try { const v = JSON.parse(localStorage.getItem(FEED_KEY) || 'null');
    if (v && isFinite(v.t) && isFinite(v.v) && !S.feed) { const last = { t: v.t, v: v.v, name: '' }; S.feed = { rows: [last], last, name: '', ageH: (Date.now() - v.t) / 3.6e6, sameDays: 0, sameSince: v.t }; } } catch {}
}
const feedWaiting = () => S.mode === 'graph' && !S.feedDone; // the bank files are still on their way
async function loadFeed(parent) {
  try {
    const p = parent || {}; if (!p.driveId || !p.id) return;
    G.parent = p; // the Dashboard folder, for saving the job times you ask for
    const get = name => gfetch(`${GRAPH}/drives/${p.driveId}/items/${p.id}:/${name}:/content`).then(r => r.ok ? r.text() : null, () => null);
    const [bal, tx, st, sd, ss, ev, sch, want, dl, md, ms, bn, vl] = await Promise.all([get(FEED_FILE), get(TX_FILE), get('feed-status.json'), get('solar-daily.json'), get('solar-status.json'), get('ev-status.json'), get('schedule-status.json'), get('schedule-wanted.json'), get('due-list.json'), get('meter-daily.json'), get('meter-status.json'), get('bin-status.json'), get('voice-link.json')]);
    const json = t => { try { return t ? JSON.parse(t) : null; } catch { return null; } };
    S.ev = json(ev) || S.ev; // both cars' battery, from the balance-feed EV job at 7pm
    S.solarFeed = json(sd) || S.solarFeed; // from the balance-feed GitHub job, once a day
    S.solarStatus = json(ss) || S.solarStatus;
    S.meter = json(md) || S.meter; // half-hourly smart meter readings (electricity import, gas) from Bright, saved by the morning job
    S.meterStatus = json(ms) || S.meterStatus;
    S.bins = json(bn) || S.bins; // the council's bin days, from the balance-feed Bin day job (Thursdays 18:00)
    S.sched = json(sch) || S.sched; // the real job times, read back from cron-job.org by the morning job
    S.schedWant = json(want) || S.schedWant; // the times you asked for in Settings, applied by the next morning run
    const dlj = json(dl); if (dlj && Array.isArray(dlj.items)) G.dueSaved = JSON.stringify(dlj.items);
    if (bal) { S.feed = parseFeed(bal); // no feed file yet: the balance stays as set by hand
      try { if (S.feed) localStorage.setItem(FEED_KEY, JSON.stringify({ t: S.feed.last.t, v: S.feed.last.v })); else localStorage.removeItem(FEED_KEY); } catch {} }
    if (tx) S.txns = parseTxns(tx);
    S.feedStatus = json(st) || S.feedStatus; // what the feed service said about the bank connection on the last run
    S.feedDone = true; render();
    saveDueList();
    loadVoice(json(vl)); // things added by voice
  } catch {}
  finally { if (!S.feedDone) { S.feedDone = true; render(); } }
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
  const lines = csvRows(text).map(r => r.map(x => x.trim()));
  if (lines.length < 2) return null;
  const hd = lines[0].map(x => x.toLowerCase()), ix = n => hd.indexOf(n);
  const [it, ia, ib] = [ix('timestamp'), ix('account'), ix('balance')]; if (it < 0 || ia < 0 || ib < 0) return null;
  let rows = lines.slice(1).map(c => ({ t: feedTime(c[it]), name: c[ia] || '', v: Number(c[ib]) }))
    .filter(r => isFinite(r.t) && isFinite(r.v) && !FEED_SYSTEM.includes(r.name.toLowerCase()))
    .sort((a, b) => a.t - b.t);
  const first = rows.findIndex(r => r.v !== 0); if (first < 0) return null;
  rows = rows.slice(first); // readings of exactly £0 before the first real one were set-up runs
  const last = rows[rows.length - 1];
  let k = rows.length - 1; while (k > 0 && Math.abs(rows[k - 1].v - last.v) < 0.005) k--;
  return { rows, last, name: last.name, ageH: (Date.now() - last.t) / 3.6e6, sameDays: Math.floor((last.t - rows[k].t) / 864e5), sameSince: rows[k].t };
}
// When the morning and evening jobs run. DEF_TIMES is the fallback; S.sched (schedule-status.json, written by the morning job
// from cron-job.org) holds the real times once it exists. Each entry: first = the first try, retries = the later tries.
const DEF_TIMES = { daily: { first: ['06:45'], retries: ['07:15', '07:45', '08:15', '08:45'] }, ev: { first: ['19:00'], retries: [] }, alerts: { first: ['09:00'], retries: [] } };
const hasAlertsJob = () => !!(S.sched && Array.isArray(S.sched.jobs) && S.sched.jobs.some(j => j && j.workflow === 'alerts')); // the 09:00 phone-alert job (alerts.yml) exists in cron-job.org
const TIME_RE = /^([01]\d|2[0-3]):[0-5]\d$/;
function jobTimes(w) {
  const out = { first: DEF_TIMES[w].first, retries: DEF_TIMES[w].retries }, jobs = S.sched && Array.isArray(S.sched.jobs) ? S.sched.jobs : [];
  const pick = r => jobs.filter(j => j && j.workflow === w && !!j.retries === r).flatMap(j => Array.isArray(j.times) ? j.times.filter(t => TIME_RE.test(t)) : []).sort();
  const first = pick(false), retries = pick(true);
  if (first.length) { out.first = first; out.retries = retries; } // a retries-only file would be nonsense: keep the defaults
  return out;
}
const schedNote = () => S.sched && S.sched.updatedAt && !isNaN(Date.parse(S.sched.updatedAt)) ? `Times read from cron-job.org on ${esc(fmtDate(S.sched.updatedAt.slice(0, 10)))}.` : 'Times shown are the usual ones: the real times are read from cron-job.org after the next morning run.';
// Changing the times: Settings saves schedule-wanted.json; the morning run checks it against the same limits (cron.py) and sets cron-job.org.
const SCHED_LIM = { morning: ['06:00', '10:00'], retryLatest: '11:00', gap: 15, maxRetries: 6, evening: ['15:00', '23:00'], alerts: ['07:00', '21:00'] };
const tmins = t => +t.slice(0, 2) * 60 + +t.slice(3), tfmt = m => pad(Math.floor(m / 60)) + ':' + pad(m % 60);
const normTime = t => { const m = /^(\d{1,2}):(\d{2})$/.exec(String(t || '').trim()); const x = m ? pad(+m[1]) + ':' + m[2] : ''; return TIME_RE.test(x) ? x : null; };
function checkWanted(first, retriesText, ev, alerts) {
  const f = normTime(first), e = normTime(ev), rt = String(retriesText || '').split(/[\s,;]+/).filter(Boolean).map(normTime), L = SCHED_LIM;
  if (!f || f < L.morning[0] || f > L.morning[1]) return { error: `The morning first try must be between ${L.morning[0]} and ${L.morning[1]}.` };
  if (!rt.length || rt.length > L.maxRetries || rt.includes(null) || new Set(rt).size !== rt.length) return { error: `Give 1 to ${L.maxRetries} different retry times, like 07:15, 07:45.` };
  rt.sort();
  if (rt[0] < tfmt(tmins(f) + L.gap) || rt[rt.length - 1] > L.retryLatest) return { error: `Retries must start at least ${L.gap} minutes after the first try and be no later than ${L.retryLatest}.` };
  if (new Set(rt.map(t => t.slice(0, 2))).size * new Set(rt.map(t => t.slice(3))).size !== rt.length) return { error: "Those retry times can't be set as one schedule. They need to form a grid, like 07:15, 07:45, 08:15, 08:45 (or just 07:30, 08:00, 08:30)." };
  if (!e || e < L.evening[0] || e > L.evening[1]) return { error: `The car battery check must be between ${L.evening[0]} and ${L.evening[1]}.` };
  const value = { updatedAt: new Date().toISOString(), daily: { first: f, retries: rt }, ev: { first: e } };
  if (alerts !== undefined) { // only when the phone-alert job exists
    const a = normTime(alerts);
    if (!a || a < L.alerts[0] || a > L.alerts[1]) return { error: `The phone alerts time must be between ${L.alerts[0]} and ${L.alerts[1]}.` };
    value.alerts = { first: a };
  }
  return { value };
}
async function putSibling(name, text) { // saves a file beside the data file, in the Dashboard folder
  const p = G.parent; if (!p || !p.driveId || !p.id) throw { code: 'noparent' };
  const r = await gfetch(`${GRAPH}/drives/${p.driveId}/items/${p.id}:/${name}:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: text });
  if (!r.ok) throw { code: 'http', status: r.status };
}
// The phone alerts (morning job, due_alerts.py) read due-list.json: label, date and lead time of the reminders worth an alert.
// Left out on purpose: NHBC warranty, EPC, appliance warranties and house maintenance jobs. Dates only; no amounts or numbers.
const ALERT_RIDS = /^(pol:|veh:|mort:|energy:|id:|sav:|note:|home:boiler$|hol:(pp|pay|ci):|bd:)/; // hol: holidays (passport problem, balance to pay, check-in opens); bd: birthdays with the phone alert on
// reminders set by voice go to the phone on their day only (lead 0), and up to 3 days late if one was kept late
function remindDue(hid) {
  const t = todayISO();
  return calList().filter(e => e.remind && e.morn).map(e => {
    let d = e.rep && e.rep !== 'none' ? null : e.date;
    for (let i = 0; d === null && i <= 366; i++) if (calOccurs(e, addDays(t, i))) d = addDays(t, i);
    return d && d >= addDays(t, -3) ? { rid: 'rem:' + e.id, label: e.title, date: d, lead: 0, hidden: hid['cal:' + e.id] === d } : null;
  }).filter(Boolean);
}
async function saveDueList() {
  if (S.mode !== 'graph' || G.viewer || !G.parent || !S.loadedFin) return;
  try { // never let this get in the way of saving your data
    const hid = (S.layout && S.layout.dueHide) || {};
    const items = renewals().filter(r => ALERT_RIDS.test(r.rid)).map(r => ({ rid: r.rid, label: r.label, date: r.date, lead: r.plead || r.lead, hidden: hid[r.rid] === r.date })).concat(remindDue(hid)).sort((a, b) => a.rid.localeCompare(b.rid));
    const key = JSON.stringify(items); if (key === G.dueSaved) return;
    await putSibling('due-list.json', JSON.stringify({ updatedAt: new Date().toISOString(), items }, null, 1)); G.dueSaved = key;
  } catch {}
}
const wantKey = w => w && w.daily && w.ev && Array.isArray(w.daily.retries) ? [w.daily.first, w.daily.retries.join(','), w.ev.first, (w.alerts && w.alerts.first) || (hasAlertsJob() ? jobTimes('alerts').first[0] : '')].join('|') : ''; // a saved file with no alerts time means: unchanged
const actualKey = () => { const d = jobTimes('daily'); return [d.first[0], d.retries.join(','), jobTimes('ev').first[0], hasAlertsJob() ? jobTimes('alerts').first[0] : ''].join('|'); };
function schedEditor() {
  if (S.mode !== 'graph' || G.viewer) return ''; // needs the OneDrive connection; not for someone the file was only shared with
  const pend = wantKey(S.schedWant) && wantKey(S.schedWant) !== actualKey(), w = S.schedWant && wantKey(S.schedWant) ? S.schedWant : null;
  const rej = pend && S.sched && Array.isArray(S.sched.rejected) ? S.sched.rejected.filter(x => typeof x === 'string').slice(0, 4) : [];
  const note = pend ? `<div class="sched-pend">Change waiting: first try ${esc(w.daily.first)}, retries ${esc(w.daily.retries.join(', '))}, cars ${esc(w.ev.first)}${w.alerts ? `, phone alerts ${esc(w.alerts.first)}` : ''}. It is applied by the next morning run.${rej.length ? ` <b>Not applied last time:</b> ${rej.map(esc).join(' ')}` : ''}</div>` : '';
  if (!S.schedEdit) return note + '<div class="pop-acts pop-keep"><button type="button" class="btn" data-act="sched-edit">Change times</button></div>';
  const d = jobTimes('daily'), first = w ? w.daily.first : d.first[0], rt = w ? w.daily.retries : d.retries, ev = w ? w.ev.first : jobTimes('ev').first[0], al = w && w.alerts ? w.alerts.first : jobTimes('alerts').first[0], L = SCHED_LIM;
  return note + `<div class="pop-keep sched-ed">
    <div class="field"><label for="sch-first">Morning first try</label><input id="sch-first" type="time" value="${esc(first)}"></div>
    <div class="field"><label for="sch-retries">Morning retries (1 to ${L.maxRetries}, separated by commas)</label><input id="sch-retries" type="text" inputmode="numeric" autocomplete="off" value="${esc(rt.join(', '))}"></div>
    <div class="field"><label for="sch-ev">Car batteries</label><input id="sch-ev" type="time" value="${esc(ev)}"></div>
    ${hasAlertsJob() ? `<div class="field"><label for="sch-alerts">Phone alerts (due dates and bank connection)</label><input id="sch-alerts" type="time" value="${esc(al)}"></div>` : ''}
    <small>UK time. First try ${L.morning[0]}–${L.morning[1]}; retries at least ${L.gap} min later and by ${L.retryLatest}; cars ${L.evening[0]}–${L.evening[1]}${hasAlertsJob() ? `; phone alerts ${L.alerts[0]}–${L.alerts[1]}` : ''}. Retries must form a grid, like 07:15, 07:45, 08:15, 08:45. Changes start after the next morning run.</small>
    <p class="sched-err" id="sch-err" role="alert" hidden></p>
    <div class="sched-btns"><button type="button" class="btn primary" data-act="sched-save">Save</button><button type="button" class="btn" data-act="sched-cancel">Cancel</button><button type="button" class="btn" data-act="sched-reset">Usual times</button></div>
  </div>`;
}
const lastTry = () => { const t = jobTimes('daily'), all = [...t.first, ...t.retries].sort(), text = all[all.length - 1]; return { text, min: +text.slice(0, 2) * 60 + +text.slice(3) }; };
const timesText = w => { const t = jobTimes(w); return t.first.join(', ') + (t.retries.length ? `, retries to ${t.retries[t.retries.length - 1]}` : ''); };
// Warnings about the feed. A balance that stays the same is normal, so it isn't checked.
// What counts is when the feed service last got data from the bank (it changes daily while the connection works).
function feedWarn() {
  const f = S.feed, st = S.feedStatus;
  if ((!f && !st) || feedWaiting()) return null;
  const B = LBL('bank'), Z = LBL('feed');
  const fix = `Reconnect it in ${Z}: Banking → the ${B} account → Reconnect, then approve in the ${B} app.`;
  if (st && (st.consentExpired === true || st.consentExpired === 'true'))
    return { tone: 'bad', short: `Reconnect ${B}`, long: `${Z} says the ${B} connection has expired. ${fix}` };
  if (st && st.reauthNeeded === true)
    return { tone: 'bad', short: `Reconnect ${B}`, long: `${Z} says ${B} needs you to approve the connection again. ${fix}` };
  const ref = st && /^\d{4}-\d{2}-\d{2}/.test(st.feedRefreshed || '') ? st.feedRefreshed.slice(0, 10) : null;
  const stale = ref ? -daysUntil(ref) : null;
  if (stale != null && stale >= 2)
    return { tone: 'bad', short: `Reconnect ${B}`, long: `${Z} hasn't had new data from ${B} since ${fmtDate(ref)}. The connection has probably expired (about every 90 days). ${fix}` };
  const ranH = st && st.ranAt ? (Date.now() - Date.parse(st.ranAt)) / 3.6e6 : f ? f.ageH : null;
  if (ranH != null && ranH > 36)
    return { tone: 'bad', short: 'Feed not updated', long: `The daily balance-feed job hasn't run since ${fmtDate(isoOf(new Date(Date.now() - ranH * 3.6e6)))}. Check it on GitHub (balance-feed → Actions); GitHub emails you when it fails.` };
  // the job tries at the first time, then at each retry (see jobTimes) until it works, and only saves a balance once the feed service's refresh has finished that day
  const okDay = st && /^\d{4}-\d{2}-\d{2}/.test(st.lastSuccess || '') ? st.lastSuccess.slice(0, 10) : null;
  const nowD = new Date(), lt = lastTry();
  if (okDay && okDay < todayISO() && nowD.getHours() * 60 + nowD.getMinutes() >= lt.min + 5)
    return { tone: 'warn', short: 'Not updated today', long: `${Z} hadn’t finished getting today’s figures from ${B} by the last try at ${lt.text}, so this is the balance from ${fmtDate(okDay)}. Use Update to enter today’s balance by hand, or run the feed again later on GitHub (balance-feed → Actions → Run workflow).` };
  const left = st && st.consentDaysLeft !== '' && st.consentDaysLeft != null ? Number(st.consentDaysLeft) : NaN;
  if (isFinite(left) && left <= 7)
    return { tone: 'warn', short: `Renew in ${left} day${left === 1 ? '' : 's'}`, long: `The ${B} connection in ${Z} runs out in ${left} day${left === 1 ? '' : 's'}. ${fix}` };
  return null;
}
/* ---------- data feeds: how fresh each one is, for the labels beside the figures, the Data feeds box and the dot on the cog ---------- */
const RUNS = 'https://github.com/paulbaker1005/balance-feed/actions/workflows/'; // private: only opens for its owner
const DAY_LATE = { solar: 2, meter: 4, bins: 8 }; // days behind before it counts as late (the meters are normally up to 3)
const FUELS = { elec: 'Electricity', gas: 'Gas', exp: 'Export' };
const isoDay = t => { const d = new Date(t); return isNaN(d) ? null : isoOf(d); };
const shortWhen = t => { const k = isoDay(t); if (!k) return ''; const n = -daysUntil(k), hm = new Date(t).toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }); return n === 0 ? `today ${hm}` : n === 1 ? `yesterday ${hm}` : fmtDate(k, { day: 'numeric', month: 'short' }); };
// the last day whose readings are all in. Not meter-status's "latest": the days after it are part-filled with zeros
const meterTo = k => { const m = (S.meter || {}).days || {}; return Object.keys(m).filter(d => (m[d].done || {})[k]).sort().pop() || null; };
const solarTo = () => Object.keys((S.solarFeed || {}).days || {}).sort().pop() || (S.solarStatus || {}).latestDay || null;
// days behind, allowing for a morning job that still has tries left today
function lagDays(iso, st) {
  const now = new Date(), waiting = !(st && isoDay(st.ranAt) === todayISO()) && now.getHours() * 60 + now.getMinutes() < lastTry().min + 30;
  return -daysUntil(iso) - (waiting ? 1 : 0);
}
const idleH = t => { const n = Date.parse(t || ''); return isNaN(n) ? null : (Date.now() - n) / 3.6e6; };
const runStep = (wf, how) => `Open the <a href="${RUNS}${wf}.yml" target="_blank" rel="noopener">run page on GitHub</a>, press <b>Run workflow</b>${how || ''}, then the green button. Reopen the dashboard once it has finished.`;
const secretStep = names => `If its password changed, update ${names} in the balance-feed repo's <a href="${RUNS.replace('actions/workflows/', 'settings/secrets/actions')}" target="_blank" rel="noopener">secrets on GitHub</a>.`;
function feedList() {
  if (S.mode !== 'graph') return [];
  const out = [], add = f => out.push(Object.assign({ tone: '', problem: '', fix: [], data: [] }, f));
  const notRun = st => { const h = idleH(st && st.ranAt); return h != null && h > 36; };
  if (S.feed || S.feedStatus) {
    const st = S.feedStatus || {}, w = feedWarn(), good = st.lastSuccess || (S.feed ? S.feed.last.t : null), url = LBL('feedUrl'), again = w && /^(Reconnect|Renew)/.test(w.short);
    add({ k: 'bank', name: 'Bank', wf: 'daily', ran: st.ranAt, tone: w ? w.tone : '', chip: w ? w.short : good ? shortWhen(good) : 'no reading yet',
      data: [good && `Balance from ${shortWhen(good)}`, st.latestTransaction && `newest payment ${fmtDate(String(st.latestTransaction).slice(0, 10), { day: 'numeric', month: 'short' })}`],
      problem: w ? w.long : '', fix: !w ? [] : [...(again && /^https:\/\//.test(url || '') ? [`Open <a href="${esc(url)}" target="_blank" rel="noopener">${esc(LBL('feed'))}</a> and reconnect the account.`] : []), runStep('daily', ', keep the mode as <b>run</b>')] });
  }
  if (S.solarFeed || S.solarStatus) {
    const st = S.solarStatus, to = solarTo(), late = !to || lagDays(to, st) >= DAY_LATE.solar, ek = st && st.ok === false ? String(st.error || '').replace(/^[a-z]+-/, '') : '';
    const bad = !!(st && (st.ok === false || notRun(st)));
    add({ k: 'solar', name: 'Solar', wf: 'daily', ran: st && st.ranAt, tone: bad ? 'bad' : late ? 'warn' : '', chip: `${to ? 'to ' + shortD(to) : 'no days yet'}${bad ? ' · failed' : late ? ' · late' : ''}`,
      data: [to && `Complete to ${fmtDate(to)}`],
      problem: st && st.ok === false ? (ek === 'login' ? "It couldn't sign in to the solar system." : ek === 'setup' ? "The solar sign-in isn't saved yet." : `It hit a problem: ${st.message || st.error || 'unknown'}`)
        : bad ? "The morning job hasn't run for over a day." : late ? 'Yesterday\'s figures should be here by now. Missed days fill in on the next run that works.' : '',
      fix: !bad && !late ? [] : [...(ek === 'login' || ek === 'setup' ? [secretStep('<b>the solar email and password</b>')] : []), runStep('daily', ', keep the mode as <b>run</b>')] });
  }
  if (S.meter || S.meterStatus) {
    const st = S.meterStatus, ek = st && st.ok === false ? String(st.error || '').replace(/^[a-z]+-/, '') : '', bad = !!(st && (st.ok === false || notRun(st)));
    const has = Object.keys(FUELS).filter(k => k !== 'exp' || Object.values((S.meter || {}).days || {}).some(d => d && d.exp));
    const parts = has.map(k => { const to = meterTo(k), late = !to || lagDays(to, st) >= DAY_LATE.meter; return { k, name: FUELS[k], to, late, tone: bad ? 'bad' : late ? 'warn' : '', chip: `${to ? 'to ' + shortD(to) : 'no full day yet'}${bad ? ' · failed' : late ? ' · late' : ''}` }; });
    const late = parts.filter(p => p.late);
    add({ k: 'meter', name: 'Smart meter', wf: 'daily', ran: st && st.ranAt, parts, tone: bad ? 'bad' : late.length ? 'warn' : '', chip: bad ? 'failed' : late.length ? 'late' : 'up to date',
      data: parts.map(p => `${p.name} ${p.to ? 'complete to ' + shortD(p.to) : 'has no full day yet'}`),
      problem: st && st.ok === false ? (ek === 'login' ? "Bright didn't accept the sign-in." : ek === 'setup' ? "The Bright sign-in isn't saved yet." : ek === 'meters' ? 'Bright has no meter readings for this account yet.' : `It hit a problem: ${st.message || st.error || 'unknown'}`)
        : bad ? "The morning job hasn't run for over a day." : late.length ? `${late.map(p => p.name).join(' and ')} readings are more than ${DAY_LATE.meter - 1} days behind. Check whether the Bright app has them: if it doesn't, the delay is at the meter or with Bright.` : '',
      fix: !bad && !late.length ? [] : [...(ek === 'login' || ek === 'setup' ? [secretStep('<b>BRIGHT_USERNAME</b> and <b>BRIGHT_PASSWORD</b>')] : []), runStep('daily', ', keep the mode as <b>run</b>')] });
  }
  if (S.ev) {
    const ev = S.ev, errs = (Array.isArray(ev.errors) ? ev.errors : []).map(String), cars = ((S.insurance || {}).vehicles || []).filter(v => v.ev), due = new Date(), t = jobTimes('ev').first.slice(-1)[0];
    due.setHours(+t.slice(0, 2), +t.slice(3), 0, 0); if (Date.now() < due.getTime() + 36e5) due.setDate(due.getDate() - 1); // an hour's grace
    const at = Date.parse(ev.updatedAt || ''), late = !(at >= due.getTime() - 18e5), off = cars.filter(v => errs.some(e => e.startsWith(v.ev) || e.startsWith('fetch-failed'))), bad = off.length > 0 || errs.length > 0;
    add({ k: 'ev', name: 'Car batteries', wf: 'ev', ran: ev.updatedAt, tone: bad ? 'bad' : late ? 'warn' : '', chip: `checked ${shortWhen(ev.updatedAt) || 'never'}${bad ? ' · failed' : late ? ' · late' : ''}`,
      data: cars.map(v => { const c = (ev.cars || {})[v.ev]; return c && c.reportedAt ? `${v.owner || v.name || 'Car'} last reported ${shortWhen(c.reportedAt)}` : ''; }),
      problem: bad ? `Couldn't connect to ${off.length ? off.map(v => v.owner || v.name || 'a car').join(' and ') : 'a car'}. The figures shown are from the last time it worked.` : late ? 'The last evening check is missing.' : '',
      fix: !bad && !late ? [] : [...(bad ? [secretStep('the matching car sign-in')] : []), runStep('ev') + ' This also sends the battery alert to your phone.'] });
  }
  if (S.bins) {
    const on = S.bins.checkedOn, late = !on || -daysUntil(on) >= DAY_LATE.bins, none = !(Array.isArray(S.bins.days) ? S.bins.days : []).some(d => d && d.date >= todayISO());
    add({ k: 'bins', name: 'Bins', wf: 'bins', ran: on, day: true, tone: late || none ? 'warn' : '', chip: `checked ${on ? shortD(on) : 'never'}${late ? ' · late' : none ? ' · no dates' : ''}`, data: [none ? 'No coming dates' : `Dates up to ${shortD(S.bins.days.map(d => d.date).sort().pop())}`],
      problem: late ? "Last week's check is missing. The council may have changed a date since." : none ? 'The council gave no coming dates.' : '',
      fix: late || none ? [runStep('bins', ', choose the mode <b>update</b> (no phone alert)')] : [] });
  }
  return out;
}
const TONE_N = { '': 0, warn: 1, bad: 2 }, worstTone = l => l.reduce((a, f) => TONE_N[f.tone] > TONE_N[a] ? f.tone : a, '');
// the small label beside a fed figure: source, how fresh, and a colour (with words) only when it's late or failed. ks: feed keys or meter parts
function feedChips(...ks) {
  if (feedWaiting()) return '';
  const all = feedList().flatMap(f => f.parts ? [f, ...f.parts] : [f]);
  return ks.map(k => all.find(f => f.k === k)).filter(Boolean).map(f => `<button type="button" class="src-chip ${f.tone}" data-act="feeds" title="Where this comes from and when it last updated"><i></i><span>${esc(f.name)} · ${esc(f.chip)}</span></button>`).join('');
}
const srcRow = (...ks) => { const h = feedChips(...ks); return h ? `<div class="src-row">${h}</div>` : ''; };
const feedSummary = l => { const bad = l.filter(f => f.tone === 'bad').length, late = l.filter(f => f.tone === 'warn').length; return !l.length ? 'Nothing to show yet' : !bad && !late ? 'All up to date' : [bad && `${bad} need${bad === 1 ? 's' : ''} fixing`, late && `${late} to check`].filter(Boolean).join(', '); };
function paintFeeds() {
  const el = $('#feeds-list'); if (!el) return; const l = feedList();
  $('#feeds-sum').textContent = feedWaiting() ? 'Checking the feeds…' : feedSummary(l) + '.';
  el.innerHTML = l.map(f => { const w = f.ran ? (f.day ? fmtDate(f.ran) : shortWhen(f.ran)) : 'not known', data = f.data.filter(Boolean);
    return `<section class="feed-row ${f.tone}"><div class="feed-h"><h4>${esc(f.name)}</h4><span class="chip ${f.tone || 'good'}">${f.tone === 'bad' ? 'Needs fixing' : f.tone === 'warn' ? (f.k === 'bank' ? esc(f.chip) : 'Late') : 'Up to date'}</span></div>
      <p>Last ran ${esc(w)}${f.wf === 'daily' ? ' · each morning' : f.wf === 'ev' ? ' · each evening' : ' · every Thursday'}</p>${data.length ? `<p>${esc(data.join(' · '))}</p>` : ''}
      ${f.problem ? `<p class="feed-p">${esc(f.problem)}</p>` : ''}${G.viewer ? '' : f.fix.length ? `<ol>${f.fix.map(x => `<li>${x}</li>`).join('')}</ol>` : `<a class="feed-run" href="${RUNS}${f.wf}.yml" target="_blank" rel="noopener">See its runs on GitHub</a>`}</section>`; }).join('') || '<div class="empty">No data feeds on this device yet.</div>';
}
function feedDot() { // a small dot on the cog, only when something is late or has failed
  const t = feedWaiting() || G.viewer ? '' : worstTone(feedList());
  document.querySelectorAll('[data-act="gear"]').forEach(b => { b.dataset.feed = t; const s = t ? 'Settings: a data feed needs a look' : 'Settings'; b.setAttribute('aria-label', s); b.title = s; });
  if ($('#feeds-sheet') && !$('#feeds-sheet').hidden) paintFeeds();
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
  const j = await r.json(); setFile(j.parentReference.driveId, j.id); G.etag = j.eTag; G.base = JSON.stringify(snapshot());
}
async function graphErr(r) { // Microsoft's own reason, for the error message
  try { const j = await r.json(); return (j.error && (j.error.code + ': ' + (j.error.message || ''))) || ''; } catch { return ''; }
}
const DATA_NAME = () => CONFIG.filePath.split('/').pop();
async function useSharedItem(driveId, id, isFolder) { // a shared folder: find the data file inside it
  if (!isFolder) { setFile(driveId, id); return; }
  const c = await gfetch(`${GRAPH}/drives/${driveId}/items/${id}/children?$top=200`);
  if (!c.ok) throw { code: 'share', status: c.status, why: 'folder: ' + await graphErr(c) };
  const it = ((await c.json()).value || []).find(x => x.name === DATA_NAME());
  if (!it) throw { code: 'nofile' };
  setFile(it.parentReference.driveId, it.id);
}
// fallback: look through "Shared with me" for the Dashboard folder or the data file itself
async function findInSharedWithMe() {
  const r = await gfetch(`${GRAPH}/me/drive/sharedWithMe`);
  if (!r.ok) return { why: 'sharedWithMe ' + r.status + ' ' + await graphErr(r) };
  const list = (await r.json()).value || [];
  const pick = list.find(x => x.name === DATA_NAME()) || list.find(x => (x.folder || (x.remoteItem && x.remoteItem.folder)) && /dashboard/i.test(x.name));
  if (!pick) return { why: 'not in Shared with me (' + list.length + ' items: ' + list.slice(0, 5).map(x => x.name).join(', ') + ')' };
  const ri = pick.remoteItem || pick;
  await useSharedItem(ri.parentReference.driveId, ri.id, !!(ri.folder || pick.folder));
  return { ok: true };
}
async function openSharedLink(link) {
  const m = String(link).match(/https:\/\/\S+/); const url = (m ? m[0] : link).trim();
  const enc = 'u!' + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  const r = await gfetch(`${GRAPH}/shares/${enc}/driveItem`, { headers: { Prefer: 'redeemSharingLinkIfNecessary' } });
  if (r.ok) { const it = await r.json(); return useSharedItem(it.parentReference.driveId, it.id, !!it.folder); }
  const why1 = 'link ' + r.status + ' ' + await graphErr(r);
  const f = await findInSharedWithMe();
  if (f.ok) return;
  throw { code: 'share', status: r.status, why: why1 + ' | ' + f.why };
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
    if (meta.eTag && meta.eTag !== G.etag) { await loadRemote(); toast('Updated with changes from another device.'); }
    else { saveWaiting(); await loadFeed(meta.parentReference); } // loadRemote already does both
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
function categories() { return [...items().map(i => i.name), ...GENERIC]; }

/* ---------- headline cards: a tinted icon badge in the top-right corner ---------- */
const KI_P = {
  pay: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 10h18M7 15h4"/>',
  left: '<path d="M4 8h15a1 1 0 0 1 1 1v10H5a1 1 0 0 1-1-1z"/><path d="M4 8l12-4v4M16 14h.01"/>',
  trend: '<path d="M3 17l6-6 4 4 8-8"/><path d="M15 7h6v6"/>',
  home: '<path d="M3 11l9-7 9 7"/><path d="M5 10v10h14V10"/>',
  key: '<circle cx="8" cy="15" r="4"/><path d="M10.9 12.1L20 3M16 7l3 3"/>',
  pie: '<path d="M12 3v9h9"/><circle cx="12" cy="12" r="9"/>',
  cal: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>',
  piggy: '<path d="M19 9.5c.9.4 1.6 1.2 2 2.2M4.5 11.5C4.5 8 7.6 5.5 11.5 5.5c1.3 0 2.5.3 3.6.8l2.4-1.3v3.2c.9.9 1.5 2 1.5 3.3 0 1.8-1 3.3-2.5 4.3V19h-3v-1.6c-.7.1-1.3.1-2 0V19h-3v-2.5c-1.9-1-3.5-2.8-3.5-5z"/>',
  pct: '<path d="M19 5L5 19"/><circle cx="7" cy="7" r="2.5"/><circle cx="17" cy="17" r="2.5"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  down: '<path d="M12 3v12M7 10l5 5 5-5M5 21h14"/>',
  up: '<path d="M12 21V9M7 14l5-5 5 5M5 3h14"/>',
  bolt: '<path d="M13 2L4 14h7l-1 8 9-12h-7z"/>',
  coins: '<ellipse cx="12" cy="6" rx="7" ry="3"/><path d="M5 6v6c0 1.7 3.1 3 7 3s7-1.3 7-3V6M5 12v6c0 1.7 3.1 3 7 3s7-1.3 7-3v-6"/>',
  clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
  gift: '<path d="M4 11h16v10H4zM2 7h20v4H2zM12 7v14"/><path d="M12 7C10 3 6 4 7.5 7M12 7c2-4 6-3 4.5 0"/>'
};
const KI = (k, tone) => `<span class="kpi-b ${tone || ''}" aria-hidden="true"><svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${KI_P[k]}</svg></span>`;

/* ---------- charts ---------- */
function niceMax(v) { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); const n = v / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p; }
const kfmt = v => valsHidden() ? '£xxx' : v >= 1000 ? '£' + (v/1000).toFixed(v % 1000 ? 1 : 0).replace(/\.0$/,'') + 'k' : '£' + Math.round(v);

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
    const x0 = cx - w / 2, yt = y(r.v), yb = y(0), rr = Math.min(5, w / 2, yb - yt);
    s += `<path d="M${x0},${yb}V${yt + rr}Q${x0},${yt} ${x0 + rr},${yt}H${x0 + w - rr}Q${x0 + w},${yt} ${x0 + w},${yt + rr}V${yb}Z" fill="var(--c-bills)" opacity="${last ? 1 : .5}"/>`;
    s += `<rect class="sc-hit" x="${L + bw * i}" y="${T}" width="${bw}" height="${yb - T}" data-tip="${esc(r.label)}: ${esc(money(r.v))}"/>`;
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
/* ---------- by voice: things said to the speaker wait at the voice service until you keep, delete or discard them here ---------- */
// voice-link.json (written by the balance-feed job) holds the address and a key for only this list and for sending the calendar
// (calForVoice). Nothing said by voice reaches your data until you press Keep or Delete, and then it goes through the same saving as typing it in.
const VOICE_DONE = 'household-finances-voice-done'; // ids already dealt with on this device, so one that couldn't be removed yet doesn't come back
const voiceDone = () => { try { const v = JSON.parse(localStorage.getItem(VOICE_DONE) || '[]'); return Array.isArray(v) ? v : []; } catch { return []; } };
const voiceCall = (path, method, body) => fetch(S.voiceLink.url + path, { method, body, headers: { Authorization: 'Bearer ' + S.voiceLink.key }, cache: 'no-store' });
const ISO_DAY = /^\d{4}-\d{2}-\d{2}$/;
function voiceOk(v) { // only the five kinds the page knows, with sensible values
  if (!v || !/^\d{13}-[0-9a-f]{12}$/.test(v.id || '')) return false;
  if (v.type === 'event' || v.type === 'remind') return typeof v.title === 'string' && !!v.title.trim() && ISO_DAY.test(v.date) && (v.time === '' || TIME_RE.test(v.time));
  if (v.type === 'delete') return typeof v.event === 'string' && !!v.event;
  if (v.type === 'free') return ISO_DAY.test(v.date) && TIME_RE.test(v.start) && TIME_RE.test(v.end) && v.start !== v.end;
  return v.type === 'paid' && typeof v.bill === 'string' && !!v.bill.trim();
}
async function loadVoice(link) {
  if (!link || !/^https:\/\/[a-z0-9.-]+$/.test(link.url || '') || !link.key) return;
  S.voiceLink = link; sendCal();
  if (G.viewer) return;
  try {
    const r = await voiceCall('/inbox', 'GET'); if (!r.ok) return;
    const done = voiceDone(), all = ((await r.json()).items || []).filter(voiceOk);
    for (const v of all) if (done.includes(v.id)) voiceCall('/inbox/' + v.id, 'DELETE').catch(() => {}); // removed here earlier, but the message didn't get through
    const gone = v => v.type === 'delete' && !G.dirty && !voiceEvent(v); // already deleted by hand
    for (const v of all) if (!done.includes(v.id) && gone(v)) voiceClear(v.id);
    const next = all.filter(v => !done.includes(v.id) && !gone(v));
    if (JSON.stringify(next) !== JSON.stringify(S.voice || [])) { S.voice = next; render(); }
  } catch {} // no connection: they are still there next time
}
const voiceEvent = v => calList().find(e => e.id === v.event);
// what the speaker may read out: titles, dates and times for the next 62 days, and holiday names and dates. Never notes, places or who it's for.
// The same as build() in the balance-feed job's voice.py. Sent when the page opens and after each save, so answers are up to date
function calForVoice() {
  const t = todayISO(), last = addDays(t, 61), txt = (s, n = 80) => String(s || '').replace(/[\x00-\x1f\x7f]/g, ' ').replace(/ · /g, ', ').replace(/\s+/g, ' ').trim().slice(0, n), hm = v => TIME_RE.test(v || '') ? v : '', events = [];
  const trips = holTrips().filter(x => ISO_DAY.test(x.start) && ISO_DAY.test(x.end) && txt(x.name));
  for (let i = 0; i < 62; i++) {
    const k = addDays(t, i);
    for (const e of calOn(k)) if (txt(e.title)) events.push({ date: k, time: e.allDay ? '' : hm(e.time), end: e.allDay ? '' : hm(e.end), title: txt(e.title), id: txt(e.id, 60), rep: !!e.rep && e.rep !== 'none', ...(e.remind === true ? { remind: true } : {}) });
    for (const x of trips) for (const [f, w] of [['start', 'starts'], ['end', 'ends']]) if (x[f] === k) events.push({ date: k, time: '', end: '', title: `${txt(x.name)} ${w}`, trip: true });
  }
  return { events: events.slice(0, 150), trips: trips.filter(x => x.end >= t && x.start <= last).slice(0, 20).map(x => ({ name: txt(x.name), start: x.start, end: x.end })) };
}
let calSent = '';
async function sendCal() {
  if (!S.voiceLink || S.mode !== 'graph' || G.dirty) return; // only what is really saved
  try {
    const body = JSON.stringify(calForVoice()); if (body === calSent) return;
    const was = calSent; calSent = body;
    const r = await voiceCall('/calendar', 'PUT', body).catch(() => null); if ((!r || !r.ok) && calSent === body) calSent = was; // tried again next time
  } catch {}
}
function voiceClear(id) {
  try { localStorage.setItem(VOICE_DONE, JSON.stringify([...voiceDone(), id].slice(-100))); } catch {}
  S.voice = (S.voice || []).filter(v => v.id !== id);
  voiceCall('/inbox/' + id, 'DELETE').catch(() => {});
}
// the regular payment a spoken bill name means: the only one that shares a word with it. Otherwise you choose
const voiceWords = s => String(s).toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').split(/\s+/).filter(w => w.length > 1 && !['the', 'bill', 'my', 'our', 'and', 'for'].includes(w));
const voiceHits = (v, i) => { const said = voiceWords(v.bill); return voiceWords(i.name).filter(w => said.includes(w)).length; };
function voiceBill(v) {
  const n = items().map(i => ({ i, n: voiceHits(v, i) })).filter(x => x.n), top = Math.max(0, ...n.map(x => x.n)), best = n.filter(x => x.n === top);
  return best.length === 1 ? best[0].i : null;
}
const voiceCycle = v => payCycle(isoOf(new Date(+v.id.slice(0, 13)))); // the pay month it was said in
const VOICE_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5 11a7 7 0 0 0 14 0M12 18v3"/></svg>';
const voiceBusy = new Set(), voicePick = {}; // being saved now; the payment you chose, so a redraw doesn't lose it
document.addEventListener('change', e => { const k = e.target.dataset && e.target.dataset.voiceBill; if (k) voicePick[k] = e.target.value; });
// each kind shows on the page it belongs to: events on the Calendar, free times above Free electricity, paid bills on the Overview
function voicePanel(type) {
  const l = (S.voice || []).filter(v => v.type === type || (type === 'event' && (v.type === 'remind' || (v.type === 'delete' && voiceEvent(v))))); if (!l.length || G.viewer) return '';
  const day = iso => fmtDate(iso, { weekday: 'short', day: 'numeric', month: 'short' });
  const row = v => {
    const id = esc(v.id), at = new Date(+v.id.slice(0, 13)), said = `Said ${day(isoOf(at))}, ${pad(at.getHours())}:${pad(at.getMinutes())}`;
    let title, sub, pick = '';
    if (v.type === 'event') { title = v.title; sub = `${day(v.date)}, ${v.time || 'all day'}`; }
    else if (v.type === 'remind') { title = v.title; sub = `${day(v.date)}${hasAlertsJob() ? ` · phone alert at ${jobTimes('alerts').first[0]}` : ''}`; }
    else if (v.type === 'delete') { const e = voiceEvent(v), rep = e.rep && e.rep !== 'none'; title = `Delete ${e.title}?`; sub = rep ? `${(CAL_REPS.find(x => x[0] === e.rep) || ['', 'Repeats'])[1]}, from ${day(e.date)}. Deletes every repeat` : `${day(e.date)}, ${e.allDay ? 'all day' : e.time}`; }
    else if (v.type === 'free') { title = 'Free electricity'; sub = `${day(v.date)}, ${v.start}–${v.end}${tmin(v.end) <= tmin(v.start) && tmin(v.end) > 0 ? ' next day' : ''}`; }
    else {
      const b = voiceBill(v), c = voiceCycle(v), on = voicePick[v.id] ?? (b ? b.id : '');
      title = `${b ? b.name : `“${v.bill}”`} paid`; sub = `Payments · ${c.label.split(' · ')[0]}`;
      pick = `<select data-voice-bill="${id}" aria-label="Which payment is ${esc(v.bill)}?">${b ? '' : '<option value="">Which payment?</option>'}${items().slice().sort((x, y) => voiceHits(v, y) - voiceHits(v, x)).map(i => `<option value="${esc(i.id)}"${on === i.id ? ' selected' : ''}>${esc(i.name)}</option>`).join('')}</select>`;
    }
    if (voiceBusy.has(v.id)) return `<li class="voice-row"><div class="act-main">${VOICE_I}<span><b>${esc(title)}</b><small>Saving…</small></span></div></li>`;
    if (v.type === 'delete') return `<li class="voice-row"><div class="act-main">${VOICE_I}<span><b>${esc(title)}</b><small>${esc(sub)}</small><small>${esc(said)}</small></span></div>
      <div class="voice-acts"><button type="button" class="btn small danger" data-act="voice-keep" data-id="${id}">Delete</button><button type="button" class="btn small" data-act="voice-drop" data-id="${id}">Don't delete</button></div></li>`;
    return `<li class="voice-row"><div class="act-main">${VOICE_I}<span><b>${esc(title)}</b><small>${esc(sub)}</small><small>${esc(said)}</small></span></div>${pick}
      <div class="voice-acts"><button type="button" class="btn small primary" data-act="voice-keep" data-id="${id}">Keep</button>${v.type === 'paid' ? '' : `<button type="button" class="btn small" data-act="voice-edit" data-id="${id}">Change</button>`}<button type="button" class="btn small" data-act="voice-drop" data-id="${id}">Discard</button></div></li>`;
  };
  return `<section class="panel voice-panel" aria-labelledby="voice-h"><div class="panel-h"><h3 id="voice-h">${l.some(v => v.type === 'delete') ? 'By voice' : 'Added by voice'}</h3><span class="act-n">${l.length}</span></div><ul class="act-list">${l.map(row).join('')}</ul></section>`;
}
// keeping the same one twice changes nothing: an event keeps its id, a free time joins itself, a tick is already ticked
async function voiceKeep(v, billId) {
  if (v.type === 'event' || v.type === 'remind') {
    const rm = v.type === 'remind', end = v.time ? tfmt(Math.min(tmins(v.time) + 60, 1439)) : '';
    const f = await calSave({ id: 'evv' + v.id, title: v.title.trim(), who: [], date: v.date, allDay: !v.time, time: v.time, end, rep: 'none', rem: rm ? '' : '10080', morn: true, remind: rm });
    return calDone(f, 'Added');
  }
  if (v.type === 'delete') {
    const e = voiceEvent(v); if (!e) return 'It was already deleted.';
    S.cal = Object.assign({}, S.cal, { events: calList().filter(x => x.id !== e.id) }); render(); await saveFin(); return `Deleted ${e.title}.`;
  }
  if (v.type === 'free') {
    const h = enDoc(), all = perkList([...perkList(h.energy.perks), { id: 'v' + v.id, date: v.date, start: v.start, end: v.end }]), spans = all.map(perkSpan);
    if (spans.some(([x], k) => k && x < spans[k - 1][1])) throw { voice: 'That overlaps a free time you already have. Change that one on the Energy page instead.' };
    h.energy.perks = all; S.home = h; render(); await saveHome(); return 'Free time added.';
  }
  const it = items().find(i => i.id === billId); if (!it) throw { voice: 'Choose which payment it is first.' };
  const c = voiceCycle(v), p = clone(S.paid) || { months: {} }; p.months = p.months || {}; const m = p.months[c.key] = p.months[c.key] || {};
  if (tickState(m, it.id, matchCycle(c)).paid) return `${it.name} was already ticked.`;
  m[it.id] = true; S.paid = p; render(); await saveFin('paid'); return `${it.name} ticked as paid.`;
}
/* ---------- top of the Overview: the pay month, what needs doing, and what's coming up ---------- */
function ovCycle(cyc) {
  const len = dayDiff(cyc.end, cyc.start) + 1, day = Math.min(len, Math.max(1, dayDiff(todayISO(), cyc.start) + 1)), left = len - day + 1;
  const [name, dates] = cyc.label.split(' · ');
  return `<section class="ov-cyc" aria-label="Pay month"><div class="ov-cyc-h"><button type="button" class="cyc-btn" data-act="cycle-open" title="Set when your pay month starts">${esc(name)}${PENCIL}</button><b class="cyc-name">${esc(name)}</b><span class="ov-cyc-d">${esc(dates)}</span>${cyc.early ? '<span class="chip">Pay came early</span>' : ''}<span class="ov-cyc-n">Day ${day} of ${len} · <b>${left} day${left === 1 ? '' : 's'}</b> to the next</span></div>
    <div class="progress" role="progressbar" aria-label="How far through the ${cyc.on ? 'pay month' : 'month'}" aria-valuemin="0" aria-valuemax="${len}" aria-valuenow="${day}"><span style="width:${(day / len * 100).toFixed(1)}%"></span></div>
    ${!cyc.on ? '<span class="cyc-hint">Paid at the end of the month? Set your pay month.</span>' : ''}</section>`;
}
// phones: the three things you're most likely to have opened the page to do
const ovQuick = () => `<div class="ov-quick"><button type="button" class="btn" data-act="open-sync">Update balance</button><button type="button" class="btn" data-act="open-add">+ Payment</button><button type="button" class="btn" data-act="cal-new">+ Event</button></div>`;
// needs you: overdue or due within 14 days, or a passport problem. Birthdays and calendar events are only ever for information
const needsYou = r => r.kind !== 'cal' && r.kind !== 'bd' && r.kind !== 'docs' && (!!r.tone || r.days <= 14);
const dueX = r => `<button type="button" class="due-x" data-act="due-hide" data-rid="${esc(r.rid)}" data-date="${esc(r.date)}" aria-label="Dismiss ${esc(r.label)}" title="Dismiss">×</button>`;
const ACT_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4l9 16H3z"/><path d="M12 10v4M12 17h.01"/></svg>';
function ovAction(late) {
  const row = (tone, title, sub, act, tag, x) => `<li class="act-row ${tone}">${act ? `<button type="button" class="act-main" ${act}>` : '<div class="act-main">'}${ACT_I}<span><b>${esc(title)}</b><small>${esc(sub)}</small></span>${tag ? `<em>${esc(tag)}</em>` : ''}${act ? '</button>' : '</div>'}${x || ''}</li>`;
  const fw = S.mode === 'graph' ? feedWarn() : null, rows = [];
  if (fw) rows.push(row(fw.tone, fw.short, fw.long, 'data-act="feeds"', ''));
  const due = dueList.filter(needsYou);
  for (const r of due) rows.push(row(r.tone || (r.days < 0 ? 'bad' : 'warn'), r.label, [r.detail, fmtDate(r.date)].filter(Boolean).join(' · '), dueAction(r), r.tag || (r.days >= 0 && r.days > 14 ? '' : dueWhen(r.days)), dueX(r)));
  if (late.length) rows.push(row('warn', late.length === 1 ? `${late[0]}: ${S.txns ? 'not seen in the bank' : 'not ticked'}` : `${late.length} payments ${S.txns ? 'not seen in the bank' : 'not ticked'}`, (late.length === 1 ? '' : late.slice(0, 4).join(', ') + (late.length > 4 ? ` and ${late.length - 4} more` : '') + ' · ') + 'More than 3 days late', 'data-act="ov-ledger"', ''));
  const gone = goneFiles().filter(x => !(G.viewer && x.t.startsWith('line|')));
  if (gone.length) rows.push(row('warn', gone.length === 1 ? 'A document is no longer in OneDrive' : `${gone.length} documents are no longer in OneDrive`, gone.slice(0, 3).map(x => x.f.name).join(', '), 'data-act="go" data-r="documents"', ''));
  if (!G.viewer) for (const k of oldKeys()) rows.push(row('warn', `${policyName(k)}: the new policy has started`, 'Keep or delete the old one', 'data-act="go" data-r="insurance"', ''));
  return `<section class="panel ov-act${rows.length ? '' : ' none'}" aria-labelledby="act-h"><div class="panel-h"><h3 id="act-h">Needs action</h3>${rows.length ? `<span class="act-n">${rows.length}</span>` : ''}</div>${rows.length ? `<ul class="act-list">${rows.join('')}</ul>` : `<p class="ov-clear">${feedWaiting() ? 'Checking the bank feed…' : 'Nothing needs you right now.'}</p>`}</section>`;
}
function ovFacts() { // the cars' batteries and the next bins
  const cars = ((S.insurance || {}).vehicles || []).map(v => ({ v, l: evLine(v) })).filter(x => x.l);
  const nb = S.bins && Array.isArray(S.bins.days) ? S.bins.days.map(d => d && d.date).filter(d => d >= todayISO() && binsOn(d).length).sort()[0] : null;
  const facts = cars.map(({ v, l }) => `<button type="button" class="ov-fact" data-act="go" data-r="insurance"><span class="ov-fact-n">${esc(v.owner || 'Car')}</span>${l}</button>`).join('')
    + (nb ? `<button type="button" class="ov-fact" data-act="go" data-r="calendar"><span class="ov-fact-n">Next bins</span><span class="ov-bins">${binsOn(nb).map(b => `<i class="${binCls(b)}"></i>`).join('')}<b>${esc(binText(binsOn(nb)))}</b><span class="muted">${nb === todayISO() ? 'today' : daysUntil(nb) === 1 ? 'tomorrow' : esc(calDay(nb))}</span></span></button>` : '');
  return facts ? `<section class="panel ov-facts" aria-label="Cars and bins">${facts}${srcRow(...(cars.length ? ['ev'] : []), ...(nb ? ['bins'] : []))}</section>` : '';
}
function ovSoon(soon, wk) { // for information: plain rows, no warning colours
  const later = dueList.filter(r => !needsYou(r) && !((r.kind === 'cal' || r.kind === 'bd') && r.days < 7)); // those are already in the 7 days
  return `<section class="panel ov-soon" aria-labelledby="soon-h"><div class="panel-h"><h3 id="soon-h">Coming up</h3><span class="right">Next 7 days</span></div>
    ${soon.length ? `<button type="button" class="ov-pays" data-act="ov-ledger"><span>${soon.length} payment${soon.length === 1 ? '' : 's'} due by ${esc(calDay(wk))}</span><b>${esc(money(sum(soon, x => x.i.amount), true))}</b></button>` : ''}
    ${calUpcoming(7, true)}
    ${later.length ? `<div class="ov-later"><div class="cal-up-h">Later</div>${later.map(r => `<div class="info-row"><button type="button" ${dueAction(r)}><span>${esc(r.label)}</span><small>${esc(r.kind === 'docs' ? 'review' : fmtDate(r.date))}</small></button>${dueX(r)}</div>`).join('')}</div>` : ''}</section>`;
}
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
  // until the bank files arrive: payments seen in the bank aren't ticked yet, and on a new device the balance may be an old typed-in one
  const wait = feedWaiting(), waitTx = wait && !S.txns, waitBal = wait && !S.feed, upd = '<span class="val wait">Updating…</span>';
  const nTo = states.filter(x => !x.st.paid).length;
  let h = ovCycle(cyc) + `<section class="kpis sticky" aria-label="Key figures">
      <div class="kpi hero"><span class="lab">Balance today</span>${waitBal ? upd : `<span class="val">${bal ? esc(money(bal.value)) : '—'}</span>`}
        <span class="sub">${waitBal ? '&nbsp;' : bal ? esc(balLine(bal)) + (bal.adj ? ' · ' + esc(signed(bal.adj)) + ' ad hoc' : '') : 'Not set yet'}${bal && !waitBal && feedWarn() ? ` <button type="button" class="chip act ${feedWarn().tone}" data-act="feeds" title="${esc(feedWarn().long)}">${esc(feedWarn().short)}</button>` : ''}</span><button class="tile-btn" data-act="open-sync">Update</button></div>
      <div class="kpi">${KI('left', 'good')}<span class="lab">Left after bills</span>${waitTx || waitBal ? upd : `<span class="val ${net == null ? '' : net >= 0 ? 'pos' : 'neg'}">${net == null ? '—' : esc(money(net, true))}</span>`}<span class="sub">${waitTx || waitBal ? '&nbsp;' : toCome ? `Balance + ${esc(money(toCome, true))} pay to come − bills to go` : 'Balance minus what\'s still to go out'}</span></div>
      ${waitTx ? `<div class="kpi">${KI('pay', 'blue')}<span class="lab">Still to pay ${cyc.on ? 'this pay month' : 'this month'}</span>${upd}<span class="sub">&nbsp;</span></div>`
        : `<button type="button" class="kpi kpi-go" data-act="ov-unpaid" aria-pressed="${!!S.ledTo}" title="${S.ledTo ? 'Show every payment' : 'Show only the payments still to go'}">${KI('pay', 'blue')}<span class="lab">Still to pay ${cyc.on ? 'this pay month' : 'this month'}</span><span class="val">${esc(money(toPay, true))}</span><span class="sub">${nTo} of ${its.length} payments still to go</span></button>`}
      <div class="kpi">${KI('trend', 'violet')}<span class="lab">Planned surplus</span><span class="val ${incomeTotal - planned >= 0 ? 'pos' : 'neg'}">${esc(money(incomeTotal - planned, true))}</span><span class="sub">${esc(money(incomeTotal, true))} in · ${esc(money(planned, true))} budgeted</span></div>
    </section>`;

  // ledger. "Still to pay" shows only the unpaid payments: no dragging then, as the hidden ones have no place on screen
  const only = !!S.ledTo && !waitTx;
  const groups = ['Spending', 'Savings', 'Bills'];
  const extra = [...new Set(its.map(i => i.group))].filter(g => !groups.includes(g));
  let led = `<section class="panel" aria-labelledby="led-h"><div class="panel-h"><h3 id="led-h">Regular Payments</h3><span class="right">${esc(money(paidAmt, true))} of ${esc(money(planned, true))} paid</span><button class="btn small ${S.armedClear ? 'danger' : ''}" data-act="clear-paid" title="Untick every payment for this month">${S.armedClear ? 'Tap again to clear' : 'Clear all'}</button><button class="btn small" data-act="open-add" title="Add a one-off payment in or out">+ Payment</button><button class="btn small" data-act="edit-line" data-id="">Add line</button></div>
    <div class="progress" role="progressbar" aria-valuemin="0" aria-valuemax="${planned}" aria-valuenow="${paidAmt}"><span style="width:${planned ? (paidAmt / planned * 100).toFixed(1) : 0}%"></span></div>`;
  if (only) led += `<div class="led-only" role="status"><span>${nTo ? `Showing only the ${plur(nTo, 'payment')} still to go` : 'Every payment has gone out'}</span><button type="button" class="btn small" data-act="ov-unpaid">Show all</button></div>`;
  if (incs.length && !only) {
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
    const gs = states.filter(x => x.i.group === g && !(only && x.st.paid)); // kept in your order: drag the handles to change it
    if (!gs.length && (only || !groups.includes(g))) continue;
    const n = gs.length;
    led += `<div class="group"><div class="group-h"><span>${esc(g)}</span><span>${esc(money(sum(gs, x => x.i.amount), true))}</span></div>
      <div class="group-items"${only ? '' : ` data-sort-list="budget" data-group="${esc(g)}"`} style="--r3:${Math.max(1, Math.ceil(n / 3))};--r2:${Math.max(1, Math.ceil(n / 2))};--r1:${Math.max(1, n)}">`;
    if (!gs.length) led += '<div class="group-empty">No lines yet. Drag one here, or use Add line.</div>';
    for (const { i, st, exp } of gs) {
      const late = !st.paid && exp && lateDays(exp) > 3;
      const bn = st.paid && st.m ? bankNote(st.m.tx, i.amount) : '';
      led += `<div class="bill ${st.paid ? 'done' : ''}"${only ? '' : ` data-sort-item="${esc(i.id)}"`}>
        ${only ? '<span></span>' : `<button class="dh" data-drag="budget" aria-label="Move ${esc(i.name)}: drag, or use the up and down arrow keys" title="Drag to reorder">${GRIP}</button>`}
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


  const late = waitTx ? [] : [...incs.filter(x => !x.got && lateDays(x.exp) > 3).map(x => x.inc.name), ...states.filter(x => !x.st.paid && lateDays(x.exp) > 3).map(x => x.i.name)];
  const t0 = todayISO(), wk = addDays(t0, 6), soon = waitTx ? [] : states.filter(x => !x.st.paid && x.exp && x.exp >= t0 && x.exp <= wk);
  h += ovQuick() + `<div class="ov-now"><div class="ov-left">${voicePanel('paid')}${ovAction(late)}${ovFacts()}</div>${ovSoon(soon, wk)}</div>`;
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
  for (const v of ins.vehicles || []) if (v.policyKey) pol(v.policyKey, `Car insurance · ${carName(v.policyKey, 'Car')}`);
  for (const v of ins.vehicles || []) {
    if (v.taxDue) out.push({ rid: `veh:${v.id}:taxDue`, label: `Road tax · ${v.owner}`, detail: v.reg, date: v.taxDue, days: daysUntil(v.taxDue), kind: 'tax', vid: v.id, field: 'taxDue' });
    if (v.motDue) out.push({ rid: `veh:${v.id}:motDue`, label: `MOT · ${v.owner}`, detail: v.reg, date: v.motDue, days: daysUntil(v.motDue), kind: 'mot', vid: v.id, field: 'motDue' });
  }
  const morts = (S.mortgages && S.mortgages.items) || [];
  for (const m of morts) if (m.rateExpiry && daysUntil(m.rateExpiry) >= -30)
    out.push({ rid: 'mort:' + m.id, label: morts.length > 1 ? `Rate ends · ${m.name || 'Mortgage'}` : 'Mortgage rate ends', detail: m.rateName || 'Mortgage rate', date: m.rateExpiry, days: daysUntil(m.rateExpiry), kind: 'mortgage', lead: 100 });
  for (const n of hm.notes || []) if (n.expiry && daysUntil(n.expiry) >= -30)
    out.push({ rid: 'note:' + n.id, label: n.group === 'subs' ? `${n.name || 'Subscription'} renews` : n.name || 'Other', detail: (n.group === 'subs' ? [subCost(n), n.account] : [n.company, n.account]).filter(Boolean).join(' · ') || 'Expires', date: n.expiry, days: daysUntil(n.expiry), kind: 'note', noteId: n.id });
  for (const a of (S.savings && S.savings.accounts) || []) if (a.matures && daysUntil(a.matures) >= -30)
    out.push({ rid: 'sav:' + a.id, label: `${a.name || 'Savings'} matures`, detail: [a.owner, a.provider].filter(Boolean).join(' · ') || 'Savings', date: a.matures, days: daysUntil(a.matures), kind: 'savings', savId: a.id });
  const props = (S.mortgages && S.mortgages.properties) || [];
  for (const pr of props) if (pr.epcExpiry && daysUntil(pr.epcExpiry) >= -30)
    out.push({ rid: 'epc:' + pr.id, label: props.length > 1 ? `EPC · ${pr.name || 'Property'}` : 'EPC expires', detail: 'Energy certificate', date: pr.epcExpiry, days: daysUntil(pr.epcExpiry), kind: 'mortgage' });
  const en = hm.energy || {};
  for (const k of ['elec', 'gas', 'exp']) { const r = en[k] || {};
    if (r.end && daysUntil(r.end) >= -30) out.push({ rid: 'energy:' + k, label: `${EN_KINDS[k]} tariff ends`, detail: [enSupplier(Object.assign({ elec: {}, gas: {}, exp: {} }, en), k), r.tariff].filter(Boolean).join(' · ') || 'Energy tariff', date: r.end, days: daysUntil(r.end), kind: 'energy' }); }
  // passports and driving licences: dates only, never document numbers
  for (const p of idPeople(ins)) for (const [f, l] of ID_DOCS) if (p[f] && daysUntil(p[f]) >= -30)
    out.push({ rid: `id:${p.id}:${f}`, label: `${l} · ${p.name}`, detail: 'Expires', date: p[f], days: daysUntil(p[f]), kind: 'id' });
  // the house: NHBC warranty end and maintenance jobs that are due again
  const hsx = (hm.house) || {}, hf = hsx.facts || {}, nhb = nhbcEnd(hf);
  if (nhb && daysUntil(nhb) >= -30) out.push({ rid: 'house:nhbc', label: 'NHBC warranty ends', detail: hf.name || 'The house', date: nhb, days: daysUntil(nhb), kind: 'nhbc' });
  for (const j of hsx.jobs || []) { const nx = jobNext(j); if (nx && daysUntil(nx) >= -60) out.push({ rid: 'house:job:' + j.id, label: j.what || 'House job', detail: j.who || 'Maintenance', date: nx, days: daysUntil(nx), kind: 'house' }); }
  const dd = docsDone().sort(); // documents whose keep-until date has passed: one line for all of them
  if (dd.length) { const date = dd[dd.length - 1]; out.push({ rid: 'docs', label: `${dd.length} document${dd.length === 1 ? '' : 's'} can be deleted`, detail: 'Keep-until date passed', date, days: daysUntil(date), lead: 0, kind: 'docs', tag: 'review' }); }
  try { out.push(...calDue()); } catch {} // family calendar events with an alert set
  try { out.push(...holDue()); } catch {} // holidays (holiday.js): passports, balances to pay, flight check-in
  try { out.push(...bdDue()); } catch {} // birthdays with an alert set
  out.forEach(r => { if (r.lead == null) r.lead = DUE_LEAD[r.kind] || DUE_LEAD.other; }); // a mortgage rate ending shows 100 days ahead
  return out.sort((a, b) => (b.tone === 'bad') - (a.tone === 'bad') || a.days - b.days); // a passport alert comes first, whatever its date
}
// how many days before its date a reminder starts showing (Due pills, the bell and the panel's alert)
const DUE_LEAD = { energy: 60, id: 183, nhbc: 183, other: 45 };
const ID_DOCS = [['passport', 'Passport'], ['licence', 'Driving licence']];
const idPeople = ins => {
  const saved = (ins && ins.ids) || [];
  if (!saved.length) return [{ id: 'p1', name: 'Person 1' }, { id: 'p2', name: 'Person 2' }];
  // one card per person: entries with the same name (e.g. saved by an older version of the page) are shown as one
  const out = [];
  for (const p of saved) {
    const same = out.find(o => o.name === (p.name || 'Person'));
    if (same) { for (const [k, v] of Object.entries(p)) if (k !== 'id' && k !== 'name' && v && !same[k]) same[k] = v; }
    else out.push(Object.assign({}, p, { name: p.name || 'Person' }));
  }
  return out;
};
function dueAction(r) {
  if (r.kind === 'cal') return `data-act="cal-open" data-id="${esc(r.calId)}"`;
  if (r.kind === 'hol') return `data-act="hol-open" data-id="${esc(r.tripId)}"`;
  if (r.kind === 'bd') return `data-act="bd-open" data-id="${esc(r.bdId)}"`;
  if (r.kind === 'docs') return 'data-act="docs-view" data-v="done"';
  if (r.kind === 'id') return 'data-act="go" data-r="insurance"';
  if (r.kind === 'nhbc' || r.kind === 'house') return `data-act="go-pick" data-r="property" data-p="property" data-k="${r.kind === 'nhbc' ? 'facts' : 'log'}"`;
  if (r.kind === 'energy') return 'data-act="go-pick" data-r="solar" data-p="solar" data-k="b:energy" data-c="home-energy"';
  if (r.kind === 'mortgage') return 'data-act="go" data-r="mortgage"';
  if (r.kind === 'note') return `data-act="go-note" data-id="${esc(r.noteId)}"`;
  if (r.kind === 'savings') return `data-act="go-sav" data-id="${esc(r.savId)}"`;
  const act = r.itemId ? 'item-edit' : r.kind === 'boiler' ? 'svc-edit' : 'renew-edit';
  const attrs = r.itemId ? `data-id="${esc(r.itemId)}"` : r.kind === 'boiler' ? 'data-id=""' : r.vid ? `data-vid="${esc(r.vid)}" data-field="${esc(r.field)}"` : `data-key="${esc(r.key)}"`;
  return `data-act="${act}" ${attrs}`;
}
let dueList = [];
const SEEN_KEY = 'household-finances-due-seen';
function dueSeen() { try { return JSON.parse(localStorage.getItem(SEEN_KEY) || '{}') || {}; } catch { return {}; } }
function markDueSeen() {
  const m = {}; dueList.forEach(r => { m[r.rid] = r.date; }); // only what's due now, so the list doesn't grow
  try { localStorage.setItem(SEEN_KEY, JSON.stringify(m)); } catch {}
  const bn = $('#bell-n'); if (bn) bn.hidden = true;
}
const dueWhen = d => d < 0 ? 'overdue' : d === 0 ? 'today' : d === 1 ? 'tomorrow' : d + 'd';
const dueTone = d => d < 0 ? 'bad' : d <= 14 ? 'warn' : '';
function renderDue() {
  const when = dueWhen;
  const el = $('#hdr-due'); if (!el) return;
  // a dismissed item stays hidden for good, overdue or not; it only comes back with a new date (renewed or edited)
  const hid = (S.layout && S.layout.dueHide) || {};
  const due = dueList = renewals().filter(r => r.days < r.lead && hid[r.rid] !== r.date);
  const fresh = due.filter(r => dueSeen()[r.rid] !== r.date).length; // new since you last opened Coming up
  const bn = $('#bell-n'); if (bn) { bn.hidden = !fresh; bn.textContent = fresh; }
  if (railPop === 'bell') paintPop();
  el.hidden = !due.length || route() === 'overview'; // the Overview has them in Needs action and Coming up
  if (!due.length) { el.innerHTML = ''; return; }
  const short = l => l.replace('Car insurance', 'Car ins.').replace('Warranty · ', '').replace(' · ', ' ');
  const shown = due.slice(0, 3);
  el.innerHTML = '<span class="due-lab">Due</span>' + shown.map(r => `<span class="due-item ${r.tone || (r.tag ? '' : r.days < 0 ? 'bad' : r.days <= 14 ? 'warn' : '')}"><button class="due-pill" ${dueAction(r)} title="${esc(r.label)}: ${esc(fmtDate(r.date))}">${esc(short(r.label))}<b>${esc(r.tag || when(r.days))}</b></button><button class="due-x" data-act="due-hide" data-rid="${esc(r.rid)}" data-date="${esc(r.date)}" aria-label="Dismiss ${esc(r.label)}" title="Dismiss">×</button></span>`).join('')
    + (due.length > shown.length ? `<span class="due-more" title="${esc(due.slice(3).map(r => r.label + ' ' + fmtDate(r.date)).join(', '))}">+${due.length - shown.length}</span>` : '');
}
// a car's battery from ev-status.json (the 7pm EV job): the car's "ev" field in the data file names its entry there
function evLine(v) {
  const b = v.ev || null;
  const c = b && S.ev && S.ev.cars && S.ev.cars[b]; if (!c || c.soc == null) return '';
  const pct = Math.max(0, Math.min(100, c.soc)), tone = pct < 20 ? 'bad' : pct < 40 ? 'warn' : 'good';
  const when = c.reportedAt ? new Date(c.reportedAt) : null, today = when && when.toDateString() === new Date().toDateString();
  const at = when ? (today ? when.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }) : fmtDate(c.reportedAt.slice(0, 10))) : '';
  const state = c.charging ? 'Charging' : c.plugged ? 'Plugged in' : '';
  return `<span class="ev-line" title="Battery as the car last reported it${at ? ', ' + esc(at) : ''}"><span class="ev-bar ${tone}"><i style="width:${pct}%"></i></span><b>${Math.round(pct)}%</b>${c.rangeKm != null ? `<span class="muted">${Math.round(c.rangeKm * 0.621371)} mi</span>` : ''}${state ? `<span class="chip good">${state}</span>` : ''}${at ? `<span class="muted ev-at">${esc(at)}</span>` : ''}</span>`;
}
function viewInsurance() {
  const ins = S.insurance;
  if (!ins) return '<div class="empty">Insurance records will appear here once loaded.</div>';
  const today = todayISO();
  const vehicles = ins.vehicles || [];
  // tabs: House first, then one per car (named after its driver)
  const tabs = [{ key: 'house', name: (ins.tabNames && ins.tabNames.house) || 'House' },
    ...vehicles.filter(v => v.policyKey).map(v => ({ key: v.policyKey, name: v.owner || 'Car', v }))];
  const tab = tabs.find(t => t.key === S.polTab) || null; // nothing open until you pick a card

  const dueChip = iso => { if (!iso) return ['No date', '']; const d = daysUntil(iso); return d < 0 ? ['Out of date', 'warn'] : d <= 30 ? [`In ${d} days`, 'warn'] : [`In ${d} days`, '']; };
  // one card per tab (house, then each car), with the current policy and dates; press one to open its details below
  const cards = `<div class="ins-cards">${tabs.map(t => {
    const l = (ins[t.key] || []).map((r, idx) => ({ r, idx })).sort((a, b) => b.r.start.localeCompare(a.r.start) || b.idx - a.idx)[0];
    const rd = l ? addYear(l.r.start) : null, c = rd ? dueChip(rd) : null, on = !!tab && t.key === tab.key;
    const prem = l && l.r.premium != null ? money(l.r.premium) + (t.v && t.v.premMonthly ? ' / month' : '') : '';
    const ev = t.v ? evLine(t.v) : '';
    const vc = t.v ? [['Tax', t.v.taxDue], ['MOT', t.v.motDue]].map(([n, d]) => { const x = dueChip(d); return `<span class="chip ${x[1]}">${n} ${d ? esc(x[0].toLowerCase()) : 'not set'}</span>`; }).join('') : '';
    return `<button type="button" class="ins-card${on ? ' on' : ''}" data-act="pol-tab" data-key="${esc(t.key)}" aria-expanded="${on}" title="${on ? 'Close' : 'Open'} ${esc(t.name)}">
      <span class="ins-card-h">${t.v ? CAR_I : HOUSE_I}<b>${esc(t.name)}</b>${t.v && t.v.reg ? `<span class="plate-s">${esc(t.v.reg)}</span>` : ''}<span class="ins-card-chev">${CHEV}</span></span>
      <span class="ins-card-l">${l ? esc([l.r.insurer, prem].filter(Boolean).join(' · ')) || 'Policy recorded' : 'No policy recorded'}</span>
      ${rd ? `<span class="ins-card-l muted">Renews ${esc(fmtDate(rd))} <span class="chip ${c[1]}">${esc(c[0])}</span></span>` : ''}
      ${ev}${vc ? `<span class="ins-card-chips">${vc}</span>` : ''}
    </button>`; }).join('')}</div>`;
  // passports and driving licences: expiry dates only (no numbers or scans), reminded 6 months ahead
  const idChip = iso => { if (!iso) return ['Not set', '']; const d = daysUntil(iso); return d < 0 ? ['Expired', 'bad'] : d <= DUE_LEAD.id ? [d <= 60 ? `In ${d} days` : `In ${Math.round(d / 30.4)} months`, 'warn'] : [d > 730 ? `In ${Math.floor(d / 365.25)} years` : `In ${Math.round(d / 30.4)} months`, '']; };
  const ids = `<section class="panel id-docs" aria-labelledby="id-h"><div class="panel-h"><h3 id="id-h">Passports &amp; licences</h3><span class="right">Expiry dates only · reminder 6 months before</span></div>
    <div class="id-grid">${idPeople(ins).map(p => `<div class="id-card"><b class="id-name">${esc(p.name)}</b>
      ${ID_DOCS.map(([f, l]) => { const c = idChip(p[f]); return `<label class="date-f"><span>${l} expires</span><input type="date" data-act="idoc" data-id="${esc(p.id)}" data-f="${f}" value="${esc(p[f] || '')}"><em class="chip ${c[1]}">${esc(c[0])}</em></label>`; }).join('')}</div>`).join('')}</div></section>`;
  const top = `<div class="monthbar"><h2>Cover</h2></div>${cards}${srcRow('ev')}${coverDates()}${pricesHtml()}${ids}${subsSection()}`;
  if (!tab) return top;
  const key = tab.key, v = tab.v;
  // policies newest first; same start date: the one entered later wins
  const list = (ins[key] || []).map((r, idx) => ({ r, idx })).sort((a, b) => b.r.start.localeCompare(a.r.start) || b.idx - a.idx);
  // only two cards: the newest policy is Current, the one before it is Previous
  const booked = null, cur = list[0] || null, prev = list[1] || null;
  const perMonth = !!(v && v.premMonthly);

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

  let h = `<section class="ins-main">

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

  drawerSet({ page: 'insurance', k: key, keys: tabs.map(t => t.key), title: tab.name, body: h });
  return top;
}
const GRIP = '<svg width="12" height="16" viewBox="0 0 14 18" fill="currentColor" aria-hidden="true"><circle cx="4" cy="3" r="1.6"/><circle cx="10" cy="3" r="1.6"/><circle cx="4" cy="9" r="1.6"/><circle cx="10" cy="9" r="1.6"/><circle cx="4" cy="15" r="1.6"/><circle cx="10" cy="15" r="1.6"/></svg>';
function ovLayout() { // Overview boxes, top to bottom; drag the handles to reorder
  const ids = ['split', 'budget'];
  const l = (S.layout && S.layout.overview) || {};
  const order = (Array.isArray(l.order) ? l.order : []).filter(id => ids.includes(id));
  for (const id of ids) if (!order.includes(id)) order.push(id);
  return order;
}
const HOUSE_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M3 11l9-7 9 7"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/></svg>';
const CAR_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M5 16V12l2-5h10l2 5v4"/><path d="M3 16h18v2H3z"/><circle cx="7.5" cy="18.5" r="1.5"/><circle cx="16.5" cy="18.5" r="1.5"/><path d="M5 12h14"/></svg>';
const BOX_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M3 7l9-4 9 4v10l-9 4-9-4z"/><path d="M3 7l9 4 9-4M12 11v10"/></svg>';
const FLAME_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M12 3c1 3.5 5 5.5 5 10a5 5 0 0 1-10 0c0-2.2 1-3.6 2-4.6.3 1.6 1 2.6 2 3.1C11 9 11.2 5.8 12 3z"/></svg>';
const BOLT_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M13 2L4 14h7l-1 8 9-12h-7z"/></svg>';
const BLDG_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M4 21V5l8-3v19M12 8l8 3v10M3 21h18M7 8h2M7 12h2M7 16h2M15 14h2M15 18h2"/></svg>';
const CARD_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 10h18M7 15h4"/></svg>';
const NOTE_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M5 3h10l4 4v14H5z"/><path d="M9 11h6M9 15h6M9 7h3"/></svg>';
// card grids (Home, Savings, Mortgage): one card per thing; press a card to open its details under the grid, press again to close.
// One open per tab, kept while the page is open (S.pick[tab]).
const pickOf = page => (page === 'insurance' ? S.polTab : (S.pick || {})[page]) || null;
const setPick = (page, k) => { if (page === 'insurance') { S.polTab = k || null; return; } S.pick = Object.assign({}, S.pick, { [page]: k || null }); };
const chipH = c => c ? `<span class="chip ${c[1]}">${esc(c[0])}</span>` : '';
// o: title (text), icon, tag/lines/chips (HTML), big (text), coll (its section's fold key, unfolded on open), handle + sort (drag group and id)
function pickCard(page, k, o) {
  const on = pickOf(page) === k;
  return `<div class="ins-card pick${on ? ' on' : ''}"${o.sort ? ` data-sort-item="${esc(o.sort)}"` : ''}>
    <button type="button" class="pick-main" data-act="pick" data-p="${esc(page)}" data-k="${esc(k)}"${o.coll ? ` data-c="${esc(o.coll)}"` : ''} aria-expanded="${on}" title="${on ? 'Close' : 'Open'} ${esc(o.title)}">
      <span class="ins-card-h">${o.icon || ''}<b>${esc(o.title)}</b>${o.tag || ''}<span class="ins-card-chev">${CHEV}</span></span>
      ${o.big != null ? `<span class="pick-big">${esc(o.big)}</span>` : ''}
      ${(o.lines || []).filter(Boolean).map(l => `<span class="ins-card-l muted">${l}</span>`).join('')}
      ${o.chips ? `<span class="ins-card-chips">${o.chips}</span>` : ''}
    </button>${o.handle ? `<button type="button" class="dh pick-dh" data-drag="${esc(o.handle)}" aria-label="Move ${esc(o.title)}: drag, or use the arrow keys" title="Drag to move">${GRIP}</button>` : ''}</div>`;
}
// saved card order (S.layout[key]): known ids in that order, new ones after them in their usual order
function byLayout(arr, key, idOf, saved) {
  const l = saved || (S.layout && S.layout[key]) || [], pos = new Map((Array.isArray(l) ? l : []).map((id, i) => [id, i]));
  const at = (x, i) => pos.has(idOf(x)) ? pos.get(idOf(x)) : 1e6 + i;
  return arr.map((x, i) => ({ x, p: at(x, i) })).sort((a, b) => a.p - b.p).map(o => o.x);
}
// a reorder made while only some cards show (the Savings filter): those slots take the new order, the rest stay put
function mergeOrder(full, shown) { const set = new Set(shown); let i = 0; return full.map(id => set.has(id) ? shown[i++] : id); }
const addCard = (act, label, extra = '') => `<button type="button" class="ins-card pick-add" data-act="${act}" ${extra}>+ ${esc(label)}</button>`;
const PENCIL = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/></svg>';
/* ---------- attached files (receipts, schedules, warranty cards) saved in OneDrive › Dashboard › Documents › <tab> › <section> ---------- */
const CLIP = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M21 11.5l-8.6 8.6a5.5 5.5 0 0 1-7.8-7.8l8.6-8.6a3.7 3.7 0 0 1 5.2 5.2l-8.6 8.6a1.8 1.8 0 0 1-2.6-2.6l7.9-7.9"/></svg>';
const DOCI = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" aria-hidden="true"><path d="M14 3H6v18h12V7z"/><path d="M14 3v4h4"/></svg>';
const MAX_FILE = 100 * 1024 * 1024;
const fileHref = f => /^https:\/\//.test(f.webUrl || '') ? f.webUrl : '#';
const fmtSize = n => n >= 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
// which record a file belongs to: pol|<tab>|<index>, item|<id>, svc|<id> or line|<id>. Returns a copy to change and save,
// and dir: its folder under Documents, named like the dashboard's tab and section (e.g. 'Cover/<car>', 'Home/Subscriptions')
const DOC_ROOT = 'Documents';
const safeSeg = (v, dflt) => String(v || '').replace(/[\\/:*?"<>|#%{}~&]+/g, ' ').replace(/\s+/g, ' ').replace(/^[\s.]+|[\s.]+$/g, '').slice(0, 60) || dflt;
function fileOwner(t) {
  const [kind, a, b] = String(t).split('|');
  if (kind === 'pol') {
    const ins = clone(S.insurance) || {}; const r = (ins[a] || [])[Number(b)]; if (!r) return null;
    const v = (ins.vehicles || []).find(x => x.policyKey === a);
    const tab = v ? (v.owner || 'Car') : ((ins.tabNames && ins.tabNames.house) || 'House');
    return { obj: r, doc: 'insurance', data: ins, dir: 'Cover/' + safeSeg(tab, 'Other'), label: [tab, 'insurance', r.insurer, (r.start || '').slice(0, 4)].filter(Boolean).join(' ') };
  }
  if (kind === 'item' || kind === 'svc') {
    const h = clone(S.home) || {}; const r = (h[kind === 'item' ? 'items' : 'services'] || []).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'home', data: h, dir: kind === 'item' ? 'Home/Purchases and warranties' : 'Home/Boiler', label: kind === 'item' ? (r.name || 'Item') : `Boiler service ${r.date || ''}`.trim() };
  }
  if (kind === 'mort') {
    const mo = mortDoc(); const r = mo.items.find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'mortgages', data: mo, dir: 'Mortgage/Mortgages', label: r.name || 'Mortgage' };
  }
  if (kind === 'prop') {
    const mo = mortDoc(); const r = mo.properties.find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'mortgages', data: mo, dir: 'Mortgage/Property details', label: r.name || 'Property' };
  }
  if (kind === 'sav') {
    const sv = savDoc(); const r = sv.accounts.find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'savings', data: sv, dir: 'Savings/' + safeSeg(r.name, 'Other'), label: r.name || 'Savings' };
  }
  if (kind === 'note') {
    const h = clone(S.home) || {}; const r = (h.notes || []).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'home', data: h, dir: 'Home/' + ({ home: 'Home', subs: 'Subscriptions' }[noteGroup(r)] || 'Other'), label: r.name || 'Note' };
  }
  if (kind === 'solar') { const h = solDoc(); return { obj: h.solar, doc: 'home', data: h, dir: 'Solar', label: 'Solar' }; }
  if (kind === 'energy') {
    const h = enDoc(); return { obj: h.energy, doc: 'home', data: h, dir: 'Home/Energy tariffs', label: 'Energy tariffs' };
  }
  if (kind === 'hplan' || kind === 'hroom' || kind === 'hjob') {
    const h = houseDoc(), hs = h.house;
    const r = kind === 'hplan' ? hs.plans : (hs[kind === 'hroom' ? 'rooms' : 'jobs']).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'home', data: h, dir: kind === 'hplan' ? 'Property/Floor plans' : kind === 'hroom' ? 'Property/Rooms/' + safeSeg(r.name, 'Other') : 'Property/Maintenance',
      label: kind === 'hplan' ? 'Floor plan' : kind === 'hroom' ? (r.name || 'Room') : `${r.what || 'House job'} ${r.date || ''}`.trim() };
  }
  if (kind === 'hol') {
    const cal = clone(S.cal) || {}; const r = (cal.trips || []).find(x => x && x.id === a); if (!r) return null;
    return { obj: r, doc: 'cal', data: cal, dir: 'Calendar/Holidays/' + safeSeg(holName(r), 'Holiday'), label: holName(r) };
  }
  if (kind === 'line') {
    const bud = clone(S.budget) || {}; const r = (bud.items || []).find(x => x.id === a); if (!r) return null;
    return { obj: r, doc: 'budget', data: bud, dir: 'Overview/Regular payments', label: r.name || 'Payment' };
  }
  return null;
}
function fileChips(t, files) {
  return (files || []).map(f => `<span class="file-chip${goneIds.has(f.id) ? ' gone' : ''}"><a href="${esc(fileHref(f))}" target="_blank" rel="noopener" title="Open ${esc(f.name)}${f.size ? ' · ' + esc(fmtSize(f.size)) : ''}">${DOCI}<span>${esc(f.name)}</span>${goneIds.has(f.id) ? '<em>Not in OneDrive</em>' : ''}</a><button type="button" class="file-x" data-act="file-detach" data-t="${esc(t)}" data-fid="${esc(f.id)}" aria-label="Remove ${esc(f.name)}" title="Remove file">×</button></span>`).join('');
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

// the Dashboard folder is the one holding the data file (so this also works for a shared Dashboard folder)
async function dashFolder() {
  if (G.dash && G.dash.for === G.itemId) return G.dash;
  const m = await gfetch(itemUrl()); if (!m.ok) throw { code: 'folder', status: m.status };
  const p = (await m.json()).parentReference || {};
  if (!p.driveId || !p.id) throw { code: 'folder' };
  G.dash = { for: G.itemId, driveId: p.driveId, id: p.id, dirs: {} };
  return G.dash;
}
// a folder under the Dashboard folder, e.g. 'Documents/Home/Subscriptions': each missing level is made on the way
async function docFolder(path) {
  const d = await dashFolder();
  if (d.dirs[path]) return d.dirs[path];
  let cur = { driveId: d.driveId, id: d.id };
  for (const seg of path.split('/').filter(Boolean)) {
    const base = `${GRAPH}/drives/${cur.driveId}/items/${cur.id}`;
    let r = await gfetch(`${base}:/${encodeURIComponent(seg)}`);
    if (r.status === 404) {
      r = await gfetch(`${base}/children`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name: seg, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) });
      if (r.status === 409) r = await gfetch(`${base}:/${encodeURIComponent(seg)}`); // made a moment ago on another device
    }
    if (!r.ok) throw { code: 'folder', status: r.status };
    const j = await r.json();
    cur = { driveId: (j.parentReference && j.parentReference.driveId) || cur.driveId, id: j.id };
  }
  d.dirs[path] = cur;
  return cur;
}
// names files after what they belong to, e.g. "Car insurance 2026 - schedule.pdf"; phone photos get the date instead of "IMG_1234"
function receiptName(file, label) {
  const ext = ((file.name || '').match(/\.[A-Za-z0-9]{1,6}$/) || [''])[0];
  const base = (file.name || '').slice(0, (file.name || '').length - ext.length);
  const generic = !base || /^(image|img|photo|scan|document|file)[\s_-]*\d*$/i.test(base);
  return ((label + (generic ? ' ' + todayISO() : ' - ' + base)).replace(/[\\/:*?"<>|#%{}~&]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Receipt') + ext.toLowerCase();
}
async function uploadFile(file, label, dir) {
  const f = await docFolder(`${DOC_ROOT}/${dir || 'Other'}`);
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
// once a day: check every attached file still opens. A file moved or renamed in OneDrive keeps its id, so only its link
// is refreshed; one that was deleted and put back (new id) is found again by name in the Dashboard folder.
// Files that are gone for good are listed in a notice at the top of every page until you clear them or put them back.
const FILES_CHECK_KEY = 'household-finances-files-check'; // { day, missing: [file ids] }, kept on this device
let goneIds = new Set(), filesDay = '', filesBusy = false;
try { const v = JSON.parse(localStorage.getItem(FILES_CHECK_KEY) || 'null'); if (v) { filesDay = v.day || ''; goneIds = new Set(v.missing || []); } localStorage.removeItem('household-finances-files-checked'); } catch {}
function saveFilesCheck() { try { localStorage.setItem(FILES_CHECK_KEY, JSON.stringify({ day: filesDay, missing: [...goneIds] })); } catch {} }
// every record that can hold files: [its fileOwner target, the record]
function fileRecords() {
  const ins = S.insurance || {}, h = S.home || {}, hs = h.house || {}, mo = S.mortgages || {}, out = [];
  for (const k of ['house', ...(ins.vehicles || []).map(v => v.policyKey).filter(Boolean)]) (ins[k] || []).forEach((r, i) => out.push([`pol|${k}|${i}`, r]));
  for (const [kind, arr] of [['item', h.items], ['svc', h.services], ['note', h.notes], ['hroom', hs.rooms], ['hjob', hs.jobs], ['mort', mo.items], ['prop', mo.properties], ['sav', (S.savings || {}).accounts], ['line', (S.budget || {}).items]])
    for (const r of arr || []) out.push([`${kind}|${r.id}`, r]);
  for (const r of (S.cal && S.cal.trips) || []) if (r && r.id) out.push([`hol|${r.id}`, r]);
  out.push(['energy|x', h.energy], ['solar', h.solar], ['hplan', hs.plans]);
  return out.filter(([, r]) => r && Array.isArray(r.files) && r.files.length);
}
const goneFiles = () => goneIds.size ? fileRecords().flatMap(([t, r]) => r.files.filter(f => goneIds.has(f.id)).map(f => ({ t, f }))) : [];
function goneBanner() {
  const l = goneFiles().filter(x => !(G.viewer && x.t.startsWith('line|'))); if (!l.length) return '';
  const one = l.length === 1;
  return `<section class="banner gone-banner" aria-label="Documents no longer in OneDrive"><b>${one ? 'A document is' : l.length + ' documents are'} no longer in OneDrive</b>
    <ul>${l.map(({ t, f }) => { const o = fileOwner(t); return `<li><span><b>${esc(f.name)}</b><small>${esc([...new Set([...(o ? o.dir.split('/') : []), o && o.label])].filter(Boolean).join(' › '))}${f.added ? ' · attached ' + esc(fmtDate(f.added)) : ''}</small></span><button type="button" class="btn small" data-act="gone-clear" data-t="${esc(t)}" data-fid="${esc(f.id)}" aria-label="${esc(f.name)} is no longer needed">No longer needed</button></li>`; }).join('')}</ul>
    <p>Deleted by mistake? Restore it from the <a href="https://onedrive.live.com/?v=recyclebin" target="_blank" rel="noopener">OneDrive Recycle Bin</a>, then <button type="button" class="link-btn" data-act="gone-check" ${filesBusy ? 'disabled' : ''}>${filesBusy ? 'Checking…' : 'check again'}</button>.${one ? '' : ' <button type="button" class="link-btn" data-act="gone-clear" data-all="1">None of these are needed</button>'}</p></section>`;
}
// "No longer needed": the dead link comes off its card. The card itself stays.
async function clearGone(t, fid) {
  const l = goneFiles().filter(x => t == null || (x.t === t && x.f.id === fid)); if (!l.length) return;
  for (const x of l) {
    const o = fileOwner(x.t); if (!o) continue;
    o.obj.files = o.obj.files.filter(f => f.id !== x.f.id); if (!o.obj.files.length) delete o.obj.files;
    S[o.doc] = o.data; goneIds.delete(x.f.id);
  }
  saveFilesCheck(); refreshFiles();
  try { await saveFin(); toast(l.length === 1 ? `Cleared. ${l[0].f.name} is no longer listed.` : `${l.length} documents cleared.`); } catch {}
}
async function checkFiles(now) {
  if (filesBusy || (!now && filesDay === todayISO())) return;
  filesBusy = true; if (now) render();
  const gone = new Set(); let changed = 0, unsure = 0;
  try {
    for (const [t0, r0] of fileRecords()) for (const f0 of r0.files.slice()) {
      const f = Object.assign({}, f0);
      const r = await gfetch(`${GRAPH}/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}?$select=id,name,webUrl,parentReference`);
      let j = r.ok ? await r.json() : null;
      if (!j && r.status === 404) { // look for it by name anywhere under the Dashboard folder
        const d = await dashFolder();
        const q = String(f.name).replace(/'/g, "''");
        const s = await gfetch(`${GRAPH}/drives/${d.driveId}/items/${d.id}/search(q='${encodeURIComponent(q)}')?$select=id,name,webUrl,parentReference,file`);
        if (!s.ok) { unsure++; if (goneIds.has(f.id)) gone.add(f.id); continue; } // couldn't look: don't call it gone
        j = ((await s.json()).value || []).find(x => x.file && x.name === f.name) || null;
        if (!j) { gone.add(f.id); continue; }
      } else if (!j) { unsure++; if (goneIds.has(f.id)) gone.add(f.id); continue; } // a passing error
      if (j.id !== f.id || j.webUrl !== f.webUrl || j.name !== f.name) {
        const o = fileOwner(t0), c = o && (o.obj.files || []).find(x => x.id === f.id); if (!c) continue; // the latest copy, in case it changed meanwhile
        c.id = j.id; c.webUrl = j.webUrl; c.name = j.name; if (j.parentReference && j.parentReference.driveId) c.driveId = j.parentReference.driveId;
        S[o.doc] = o.data; changed++;
      }
    }
    goneIds = gone; if (!unsure) filesDay = todayISO(); saveFilesCheck();
    filesBusy = false; render();
    if (changed) await saveFin();
    if (now) toast(unsure ? 'Some documents couldn\'t be checked. Try again in a moment.' : gone.size ? 'Still not found in OneDrive.' : 'All documents are in OneDrive.', !!(unsure || gone.size));
  } catch { if (now) toast('Couldn\'t check OneDrive. Check you\'re online and try again.', true); }
  finally { if (filesBusy) { filesBusy = false; if (now) render(); } }
}
// the list a deletable card sits in: { doc, data, list, at }. data is a copy to change and save; at is its place (-1: not there)
const REC_KEYS = { item: 'items', svc: 'services', note: 'notes', hroom: 'rooms', hjob: 'jobs', mort: 'items', prop: 'properties' };
function recList(t) {
  const [kind, a, b] = String(t).split('|'), k = REC_KEYS[kind]; let doc, data, box;
  if (kind === 'pol') { data = clone(S.insurance) || {}; const list = data[a] = data[a] || []; return { doc: 'insurance', data, list, at: list[Number(b)] ? Number(b) : -1 }; }
  if (kind === 'sav') { data = savDoc(); return { doc: 'savings', data, list: data.accounts, at: data.accounts.findIndex(x => x.id === a) }; }
  if (kind === 'line') { data = clone(S.budget) || {}; data.items = data.items || []; return { doc: 'budget', data, list: data.items, at: data.items.findIndex(x => x.id === a) }; }
  if (kind === 'item' || kind === 'svc' || kind === 'note') { doc = 'home'; box = data = clone(S.home) || {}; }
  else if (kind === 'hroom' || kind === 'hjob') { doc = 'home'; data = houseDoc(); box = data.house; }
  else if (kind === 'mort' || kind === 'prop') { doc = 'mortgages'; box = data = mortDoc(); }
  else return null;
  box[k] = box[k] || []; return { doc, data, list: box[k], at: box[k].findIndex(x => x.id === a) };
}
// Deleted cards are kept in the data file for 30 days (about as long as OneDrive's Recycle Bin), so they can be put back.
const BIN_DAYS = 30;
const binList = () => (S.bin || []).filter(b => b && b.rec && daysUntil(b.at) >= -BIN_DAYS && !(G.viewer && String(b.t).startsWith('line|')));
function toBin(t, label, gone) {
  const l = recList(t); if (!l || l.at < 0) return null;
  const e = { id: uid(), t, idx: l.at, at: todayISO(), label, rec: l.list[l.at], gone: gone.map(f => f.id) };
  S.bin = [e, ...(S.bin || []).filter(b => b && daysUntil(b.at) >= -BIN_DAYS)]; return e;
}
let puttingBack = false;
async function putBack(id) {
  const e = (S.bin || []).find(b => b.id === id); if (!e || puttingBack) return;
  puttingBack = true;
  try {
    const rec = clone(e.rec), lost = [], docs = (e.gone || []).length;
    if (docs) toast('Putting it back…');
    for (const f of rec.files || []) if ((e.gone || []).includes(f.id)) { // out of the OneDrive Recycle Bin, to the folder it was in
      let ok = false; const u = `${GRAPH}/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}`;
      try {
        const r = await gfetch(u + '/restore', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
        if (r.ok) { ok = true; const j = await r.json().catch(() => null); if (j && j.id) { f.id = j.id; if (j.webUrl) f.webUrl = j.webUrl; if (j.name) f.name = j.name; } }
        else ok = (await gfetch(u + '?$select=id')).ok; // already put back by hand
      } catch {}
      if (ok) goneIds.delete(f.id); else { goneIds.add(f.id); lost.push(f.name); }
    }
    const l = recList(e.t); if (!l) return;
    const dup = l.list.some(x => rec.id ? x.id === rec.id : JSON.stringify(x) === JSON.stringify(e.rec));
    if (!dup) l.list.splice(Math.min(e.idx, l.list.length), 0, rec);
    S[l.doc] = l.data; S.bin = (S.bin || []).filter(b => b.id !== id); S.orphans = null;
    saveFilesCheck(); render();
    await saveFin();
    toast(dup ? `${e.label} is already there.` : lost.length ? `${e.label} is back, but ${lost.length === 1 ? lost[0] : lost.length + ' documents'} couldn't be restored. Look in the OneDrive Recycle Bin.` : `${e.label} is back${docs ? ', with its document' + (docs === 1 ? '' : 's') : ''}.`, !!lost.length);
  } catch {} finally { puttingBack = false; }
}
// Deleting a card. With documents attached it asks whether they go too; without any, the bin is simply pressed twice.
// t: its fileOwner target; armed(): true once the second press has come; run(): takes the card out, saves, and returns the message.
// ask (the renewal question): { title, body, keep } always asks, and keep() runs if you choose to keep the card.
function deleteCard(t, armed, run, ask) {
  const own = fileOwner(t); if (!own) return;
  const files = (own.obj.files || []).filter(f => !goneIds.has(f.id)).map(f => Object.assign({}, f)), was = JSON.stringify(own.obj), label = own.label;
  const go = async (tail, gone) => { const e = toBin(t, label, gone || []); S.orphans = null; try { const m = await run(); if (m) toast(m + (tail || ''), false, e && { label: 'Undo', fn: () => putBack(e.id) }); } catch {} };
  if (!files.length && !ask) { if (armed()) go(); return; }
  S.armedDelete = null;
  const n = files.length, same = () => { const o = fileOwner(t); return !!o && JSON.stringify(o.obj) === was; };
  const moved = () => toast('This card changed while you were deciding, so nothing was deleted. Please try again.', true);
  askDelete(label, files, async () => { // Yes: the documents first, so a card is never lost while its documents stay behind unnoticed
    if (!same()) return moved();
    if (n) toast('Deleting…');
    for (const f of files) {
      let ok = false;
      try { const r = await gfetch(`${GRAPH}/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}`, { method: 'DELETE' }); ok = r.ok || r.status === 404; } catch {}
      if (!ok) { toast(`Couldn't delete ${f.name} from OneDrive, so the card has been kept. Check you're online and try again.`, true); render(); return; }
      goneIds.add(f.id); saveFilesCheck();
    }
    if (!same()) return moved();
    await go(n ? ` ${n === 1 ? 'Its document is' : `Its ${n} documents are`} in the OneDrive Recycle Bin.` : '', files);
  }, () => same() ? go(` ${n === 1 ? 'Its document is' : 'Its documents are'} still in OneDrive › Dashboard › Documents.`) : moved(), ask);
}
/* ---------- after a renewal: what to do with the old policy ---------- */
// A policy added over an older one carries askOld until you answer. The question waits until the new policy has started.
function oldPolicy(key) {
  const l = ((S.insurance || {})[key] || []).map((r, idx) => ({ r, idx })).sort((a, b) => b.r.start.localeCompare(a.r.start) || b.idx - a.idx);
  const i = l.findIndex(x => x.r.start <= todayISO());
  return i >= 0 && l[i].r.askOld && l[i + 1] ? l[i + 1] : null;
}
const unask = (ins, key) => (ins[key] || []).forEach(r => { delete r.askOld; });
async function keepOld(key) {
  const ins = clone(S.insurance) || {}; unask(ins, key); S.insurance = ins; render();
  try { await saveFin(); toast('Kept. You can still delete it later from its card on Cover.'); } catch {}
}
function askOldPolicy(key) {
  const o = oldPolicy(key); if (!o) return;
  const n = (o.r.files || []).filter(f => !goneIds.has(f.id)).length;
  deleteCard(`pol|${key}|${o.idx}`, () => true, async () => {
    const ins = clone(S.insurance) || {}; ins[key].splice(o.idx, 1); unask(ins, key); S.insurance = ins; render(); await saveFin(); return 'Old policy deleted.';
  }, { title: `Delete the old ${policyName(key)} policy?`, keep: () => keepOld(key),
    body: `${o.r.insurer || 'The old policy'}, started ${fmtDate(o.r.start)}.${n ? ` Do you want to delete the policy and its ${n === 1 ? 'document' : n + ' documents'}?` : ''} Keep it if you still need it to prove your no-claims years, or if a claim is open.` });
}
const oldKeys = () => ['house', ...((S.insurance || {}).vehicles || []).map(v => v.policyKey).filter(Boolean)].filter(k => oldPolicy(k));
const oldBanner = () => oldKeys().map(key => {
  const o = oldPolicy(key), n = (o.r.files || []).length;
  return `<section class="banner act-banner" aria-label="Old policy"><span><b>${esc(policyName(key))}: the new policy has started.</b> The old one (${esc([o.r.insurer, 'from ' + fmtDate(o.r.start)].filter(Boolean).join(', '))}${n ? `, with ${n} document${n === 1 ? '' : 's'}` : ''}) is still saved.</span><span class="act-btns"><button type="button" class="btn small" data-act="old-ask" data-key="${esc(key)}">Delete it…</button><button type="button" class="btn small" data-act="old-keep" data-key="${esc(key)}">Keep it</button></span></section>`; }).join('');

/* ---------- All documents (#documents): every attached file, files left behind in OneDrive, and recently deleted cards ---------- */
// How long to keep a document: f.keep is a date, 'always', or not set. A purchase's documents follow its warranty unless you say otherwise.
const autoKeep = (t, r) => t.startsWith('item|') && r.warrantyExpiry ? r.warrantyExpiry : null;
const keepDate = (t, r, f) => f.keep === 'always' ? null : f.keep || autoKeep(t, r);
const docDone = (t, r, f) => { const d = keepDate(t, r, f); return !!d && daysUntil(d) < 0 && !goneIds.has(f.id); };
const docRecords = () => fileRecords().filter(([t]) => !(G.viewer && t.startsWith('line|')));
const docsDone = () => docRecords().flatMap(([t, r]) => r.files.filter(f => docDone(t, r, f)).map(f => keepDate(t, r, f)));
// files in the Documents folder that no card links to, e.g. kept when their card was deleted
let orphansBusy = false;
async function loadOrphans() {
  if (S.mode !== 'graph' || orphansBusy || S.orphans || S.orphansErr) return;
  orphansBusy = true;
  try {
    const root = await docFolder(DOC_ROOT), found = [], todo = [[root.id, '']];
    while (todo.length) {
      const [id, path] = todo.shift();
      let url = `${GRAPH}/drives/${root.driveId}/items/${id}/children?$top=200&$select=id,name,size,webUrl,file,folder,createdDateTime`;
      while (url) {
        const r = await gfetch(url); if (!r.ok) throw { status: r.status };
        const j = await r.json(); url = j['@odata.nextLink'] || '';
        for (const x of j.value || []) {
          if (x.folder) todo.push([x.id, path ? path + '/' + x.name : x.name]);
          else if (x.file) found.push({ id: x.id, driveId: root.driveId, name: x.name, size: x.size || 0, webUrl: x.webUrl, path, added: String(x.createdDateTime || '').slice(0, 10) });
        }
      }
    }
    S.orphans = found;
  } catch { S.orphansErr = true; }
  orphansBusy = false; if (route() === 'documents') render();
}
function orphanList() {
  const ids = new Set(), names = new Set(); // matched by name too, so a file that a card still uses is never offered as left behind
  for (const [, r] of fileRecords()) for (const f of r.files) { ids.add(String(f.id).toLowerCase()); names.add(f.name); }
  const plans = Object.values(((S.home || {}).house || {}).planImgs || {}).map(p => p && p.file);
  return (S.orphans || []).filter(f => !ids.has(String(f.id).toLowerCase()) && !names.has(f.name) && !plans.includes(f.name));
}
function goCard(t) {
  const [kind, a] = t.split('|');
  const at = { pol: ['insurance'], item: ['home', 'item:' + a], note: [notePage(((S.home || {}).notes || []).find(n => n.id === a)), 'note:' + a, 'note:' + a], svc: ['property', 'b:boiler', 'home-boiler'], energy: ['solar', 'b:energy', 'home-energy'], solar: ['solar'],
    hplan: ['property', 'facts'], hroom: ['property', 'room:' + a], hjob: ['property', 'log'], hol: ['calendar', 'hol:' + a], mort: ['mortgage', 'loan:' + a], prop: ['mortgage', 'prop:' + a, 'prop:' + a], sav: ['savings', a], line: ['overview'] }[kind];
  if (!at) return;
  if (kind === 'pol') S.polTab = a;
  if (kind === 'sav') S.savFor = null;
  if (at[1]) setPick(at[0], at[1]);
  if (at[2]) setColl(at[2], false);
  location.hash = '#' + at[0];
  if (kind === 'line') setTimeout(() => openLine(a), 250);
}
// All documents: which page a file belongs to, worked out from its folder (the folders in OneDrive keep their first names)
const DOC_SECTS = ['Overview', 'Calendar', 'Money', 'Home › Energy', 'Home › House', 'Home › Contents', 'Cover', 'Other folders'];
function docSection(dir) {
  const [a, b] = String(dir || '').split('/');
  if (a === 'Home') return { Boiler: 'Home › House', 'Energy tariffs': 'Home › Energy', Subscriptions: 'Cover' }[b] || 'Home › Contents';
  return { Overview: 'Overview', Calendar: 'Calendar', Savings: 'Money', Mortgage: 'Money', Property: 'Home › House', Solar: 'Home › Energy', Cover: 'Cover' }[a] || 'Other folders';
}
const DOC_RECENT = 30; // days a document counts as recent
function viewDocs() {
  const q = (S.docsQ || '').trim().toLowerCase(), view = S.docsView || 'all', hit = (...a) => !q || a.join(' ').toLowerCase().includes(q);
  const newest = (a, b) => b.done - a.done || String(b.f.added || '').localeCompare(String(a.f.added || '')) || a.f.name.localeCompare(b.f.name);
  const cards = docRecords().flatMap(([t, r]) => { const o = fileOwner(t), where = o ? [...new Set([...o.dir.split('/'), o.label])].join(' › ') : ''; return r.files.map(f => ({ t, r, f, where, sect: docSection(o && o.dir), done: docDone(t, r, f), gone: goneIds.has(f.id) })); });
  const loose = orphanList().map(f => ({ f, loose: true, where: f.path.replace(/\//g, ' › '), sect: docSection(f.path), done: false }));
  const every = [...cards, ...loose], isNew = x => x.f.added && daysUntil(x.f.added) >= -DOC_RECENT, sects = DOC_SECTS.filter(n => every.some(x => x.sect === n)), sect = sects.includes(S.docsSect) ? S.docsSect : '';
  const VIEWS = { all: ['All', every], recent: ['Recent', every.filter(isNew)], missing: ['Missing', cards.filter(x => x.gone)], done: ['Can be deleted', cards.filter(x => x.done)], loose: ['Not on a card', loose] };
  const shown = VIEWS[view][1].filter(x => (!sect || x.sect === sect) && hit(x.f.name, x.where)).sort(newest);
  const meta = (where, f) => esc([where, f.added && fmtDate(f.added), f.size && fmtSize(f.size)].filter(Boolean).join(' · '));
  const link = f => `<a href="${esc(fileHref(f))}" target="_blank" rel="noopener">${esc(f.name)}</a>`;
  const row = x => { const { t, r, f, where, done } = x;
    if (x.loose) return `<li class="doc-row two loose"><div class="doc-main">${link(f)}<small>${meta(where, f)}</small>${view === 'recent' ? '<em class="chip">Not on a card</em>' : ''}</div><div class="doc-acts"><button type="button" class="btn small" data-act="left-add" data-fid="${esc(f.id)}" aria-label="Add ${esc(f.name)} to a card">Add to a card</button><button type="button" class="btn small danger" data-act="left-del" data-fid="${esc(f.id)}" aria-label="Delete ${esc(f.name)}">Delete</button></div></li>`;
    const d = keepDate(t, r, f), auto = !f.keep && d, ref = `data-t="${esc(t)}" data-fid="${esc(f.id)}"`;
    return `<li class="doc-row"><div class="doc-main">${link(f)}<small>${meta(where, f)}</small>${x.gone ? '<em class="chip bad">Not in OneDrive</em>' : done ? `<em class="chip warn">${auto ? 'Warranty ended' : 'Keep-until date passed'}: can be deleted</em>` : ''}</div>
      <label class="doc-keep"><span>${auto ? 'Keep until (warranty)' : f.keep === 'always' ? 'Keep until (no limit)' : 'Keep until'}</span><input type="date" data-act="doc-keep" ${ref} value="${esc(d || '')}" aria-label="Keep ${esc(f.name)} until"></label>
      <div class="doc-acts">${done ? `<button type="button" class="btn small" data-act="doc-always" ${ref}>Keep</button>` : ''}<button type="button" class="btn small" data-act="doc-go" ${ref}>Open card</button><button type="button" class="btn small danger" data-act="doc-del" ${ref} aria-label="Delete ${esc(f.name)}">Delete</button></div></li>`; };
  let n = 0; const list = l => `<ul class="doc-list">${l.map(row).join('')}</ul>`, docs = l => plur(l.length, 'document');
  const sec = (title, right, body) => `<section class="panel doc-sec" aria-labelledby="doc-h${++n}"><div class="panel-h"><h3 id="doc-h${n}">${title}</h3><span class="right">${right}</span></div>${body}</section>`;
  const none = why => `<div class="empty">${q || sect ? 'No matches.' : why}</div>`, looseIn = shown.filter(x => x.loose);
  const wait = S.mode !== 'graph' ? '<div class="empty">Sign in with Microsoft to check the folder.</div>'
    : S.orphansErr ? '<div class="empty">Couldn\'t read the Documents folder. <button type="button" class="link-btn" data-act="docs-retry">Try again</button></div>'
    : !S.orphans ? '<div class="empty">Checking the Documents folder…</div>' : '';
  const looseSec = () => sec('Not on any card', looseIn.length ? docs(looseIn) : 'Still in your Documents folder', wait || (looseIn.length ? list(looseIn) + '<p class="hint">These are in your Documents folder but no card links to them. Adding one to a card only links it: the file stays where it is.</p>' : none('None. Every file in the folder belongs to a card.')));
  let body = '';
  if (view === 'all') {
    const on = shown.filter(x => !x.loose);
    body = DOC_SECTS.map(name => { const l = on.filter(x => x.sect === name); return l.length ? sec(esc(name), docs(l), list(l)) : ''; }).join('') || (cards.length && looseIn.length ? '' : sec('On your cards', '', none('No documents attached yet.')));
    body += looseSec(); const bin = binList();
    if (!sect && !q) body += sec('Recently deleted cards', `Kept for ${BIN_DAYS} days`, bin.length ? `<ul class="doc-list">${bin.map(b => `<li class="doc-row two"><div class="doc-main"><b>${esc(b.label)}</b><small>Deleted ${esc(fmtDate(b.at))}${(b.gone || []).length ? ` with ${plur(b.gone.length, 'document')}` : ''}</small></div><div class="doc-acts"><button type="button" class="btn small" data-act="put-back" data-id="${esc(b.id)}">Put back</button></div></li>`).join('')}</ul>` : '<div class="empty">None.</div>');
  } else if (view === 'loose') body = looseSec();
  else body = sec({ recent: `Added in the last ${DOC_RECENT} days`, missing: 'Missing from OneDrive', done: 'Can be deleted' }[view], shown.length ? docs(shown) : '', shown.length ? list(shown) + (view === 'done' ? '<p class="hint">Nothing is deleted automatically.</p>' : '')
    : none({ recent: 'Nothing added recently.', missing: 'None. Every document on a card was found in OneDrive.', done: 'None. A document shows here once its keep-until date has passed.' }[view]));
  return `<div class="monthbar"><h2>All documents</h2><input id="docs-q" class="home-search" type="search" placeholder="Search documents" value="${esc(S.docsQ || '')}" aria-label="Search documents"></div>
    <div class="doc-bar"><div class="sav-filter" role="group" aria-label="Which documents to show">${Object.entries(VIEWS).map(([k, [l, x]]) => `<button type="button" class="sf${k === view ? ' on' : ''}" data-act="docs-view" data-v="${k}" aria-pressed="${k === view}">${l}${x.length ? ` <span class="doc-n">${x.length}</span>` : ''}</button>`).join('')}</div>
    <select id="docs-sect" aria-label="Section"><option value="">All sections</option>${sects.map(x => `<option${x === sect ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></div>` + body;
}
/* ---------- linking a file that's already in the Documents folder to a card: only the link is saved, the file isn't moved ---------- */
function linkTargets() { // every card that can hold files
  const ins = S.insurance || {}, h = S.home || {}, hs = h.house || {}, mo = S.mortgages || {}, out = [];
  const add = t => { const o = fileOwner(t); if (o) out.push({ t, label: o.label, dir: o.dir, sect: docSection(o.dir) }); };
  for (const k of ['house', ...(ins.vehicles || []).map(v => v.policyKey).filter(Boolean)]) (ins[k] || []).map((r, i) => ({ r, i })).sort((a, b) => b.r.start.localeCompare(a.r.start)).forEach(x => add(`pol|${k}|${x.i}`));
  for (const [kind, arr] of [['item', h.items], ['svc', h.services], ['note', h.notes], ['hroom', hs.rooms], ['hjob', hs.jobs], ['mort', mo.items], ['prop', mo.properties], ['sav', (S.savings || {}).accounts], ['hol', S.cal && S.cal.trips], ...(G.viewer ? [] : [['line', (S.budget || {}).items]])])
    for (const r of arr || []) if (r && r.id) add(`${kind}|${r.id}`);
  for (const t of ['energy|x', 'solar', 'hplan']) add(t);
  return out;
}
let linkFid = null;
function openLink(fid) {
  const f = (S.orphans || []).find(x => x.id === fid); if (!f) return;
  linkFid = fid; const all = linkTargets(), same = all.filter(x => x.dir === f.path), rest = all.filter(x => !same.includes(x));
  const opts = l => l.map(x => `<option value="${esc(x.t)}">${esc(x.label)}</option>`).join('');
  $('#link-name').textContent = f.name;
  $('#link-to').innerHTML = '<option value="">Choose a card</option>' + (same.length ? `<optgroup label="Same folder as this file">${opts(same)}</optgroup>` : '')
    + DOC_SECTS.map(n => { const l = rest.filter(x => x.sect === n); return l.length ? `<optgroup label="${esc(n)}">${opts(l)}</optgroup>` : ''; }).join('');
  $('#link-ok').disabled = true; openSheet('link-sheet');
}
$('#link-to').addEventListener('change', e => { $('#link-ok').disabled = !e.target.value; });
$('#link-ok').addEventListener('click', async () => {
  const f = (S.orphans || []).find(x => x.id === linkFid), t = $('#link-to').value, o = f && t && fileOwner(t); if (!o) return;
  linkFid = null; closeSheets();
  o.obj.files = (o.obj.files || []).filter(x => x.id !== f.id).concat({ id: f.id, driveId: f.driveId, name: f.name, webUrl: f.webUrl, size: f.size, added: f.added || todayISO() });
  S[o.doc] = o.data; render();
  const undo = async () => { const u = fileOwner(t); if (!u) return; u.obj.files = (u.obj.files || []).filter(x => x.id !== f.id); if (!u.obj.files.length) delete u.obj.files; S[u.doc] = u.data; render(); try { await saveFin(u.doc); toast('Undone. The file is still in your Documents folder.'); } catch {} };
  try { await saveFin(o.doc); toast(`Added to ${o.label}.`, false, { label: 'Undo', fn: undo }); } catch {}
});
async function setKeep(t, fid, v) {
  const o = fileOwner(t), f = o && (o.obj.files || []).find(x => x.id === fid); if (!f) return;
  if (v) f.keep = v; else if (autoKeep(t, o.obj)) f.keep = 'always'; else delete f.keep;
  S[o.doc] = o.data; render();
  try { await saveFin(); toast(v === 'always' || !v ? 'Saved. This document has no keep-until date.' : `Saved. You'll be reminded after ${fmtDate(v)}.`); } catch {}
}
function askDeleteDoc(f, t) {
  askConfirm('Delete this document?', `${f.name} goes to the OneDrive Recycle Bin.${t ? ' Its card stays.' : ''}`, 'Delete', async () => {
    let ok = false;
    try { const r = await gfetch(`${GRAPH}/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}`, { method: 'DELETE' }); ok = r.ok || r.status === 404; } catch {}
    if (!ok) { toast('Couldn\'t delete it from OneDrive. Check you\'re online and try again.', true); return; }
    if (S.orphans) S.orphans = S.orphans.filter(x => x.id !== f.id);
    const o = t && fileOwner(t);
    if (o) { o.obj.files = (o.obj.files || []).filter(x => x.id !== f.id); if (!o.obj.files.length) delete o.obj.files; S[o.doc] = o.data; }
    render();
    try { if (o) await saveFin(); toast(`Deleted ${f.name}. It's in your OneDrive Recycle Bin if you need it back.`); } catch {}
  });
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
  const { label, dir } = fileOwner(t);
  S.uploading = Object.assign({}, S.uploading, { [t]: true }); refreshFiles();
  const done = []; let failed = null;
  for (const f of files) {
    setSync(`Uploading ${f.name}…`);
    try { done.push(await uploadFile(f, label, dir)); }
    catch (err) { failed = { name: f.name, folder: err && err.code === 'folder' }; break; }
  }
  delete S.uploading[t];
  if (failed) toast(failed.folder ? 'Couldn\'t open the Documents folder in OneDrive. If someone shared this dashboard with you, ask them to share the whole Dashboard folder with you, not just the data file.'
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
          ${f('titleNo', 'Title number', { type: 'text', mono: 1, ph: 'e.g. AB123456' })}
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
        ${f('lender', 'Lender', { type: 'text', ph: 'e.g. Halifax' })}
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
  const fx = list.filter(m => m.rateExpiry && daysUntil(m.rateExpiry) >= 0).sort((a, b) => a.rateExpiry.localeCompare(b.rateExpiry))[0];
  const fxLeft = fx ? Math.max(0, monthsBetween(todayISO(), fx.rateExpiry)) : 0;
  h += `<section class="kpis kpis-4" aria-label="Property and mortgage summary">
    <div class="kpi">${KI('home', 'blue')}<span class="lab">Valuation</span><span class="val">${totV ? esc(money(totV, true)) : '—'}</span>
      <span class="sub kpi-line">${props.length > 1 ? `${props.length} properties` : dates.length ? `Valued ${esc(fmtDate(dates[dates.length - 1]))}` : 'Add the value and date'}
        <button class="icon-btn kpi-ic" data-act="val-edit" data-id="${esc((props[0] || {}).id || '')}" aria-label="Update the valuation" title="Update the valuation">${REFRESH_IC}</button></span></div>
    <div class="kpi">${KI('key', 'violet')}<span class="lab">Owed today (estimate)</span><span class="val">${list.length ? esc(money(totNow, true)) : '—'}</span><span class="sub">${list.length ? `${list.length > 1 ? `${list.length} loans` : '1 loan'} · ${esc(money(sum(cs, x => x.c.M), true))} a month` : 'No loans yet'}</span></div>
    <div class="kpi">${KI('pie', 'good')}<span class="lab">Equity &amp; loan to value</span><span class="val ${totV && totV - totNow >= 0 ? 'pos' : ''}">${totV ? esc(money(totV - totNow, true)) : '—'}</span>
      <span class="sub">${totV ? `${((totV - totNow) / totV * 100).toFixed(1)}% equity` : 'Add the property value'}${ltv != null ? ` · <b>LTV ${ltv.toFixed(1)}%</b>` : ''}</span>
      ${tier ? `<span class="sub"><span class="chip ${tier[1]}">${esc(tier[0])}</span>${band ? ` <span class="kpi-hint">${esc(money(totNow - totV * band / 100, true))} to ${band}%</span>` : ''}</span>` : (totV && !list.length ? '<span class="sub">Add a loan</span>' : '')}</div>
    <div class="kpi">${KI('cal', fx && fxLeft <= 6 ? 'warn' : 'amber')}<span class="lab">Current rate ends</span><span class="val">${fx ? esc(fmtDate(fx.rateExpiry, { month: 'short', year: 'numeric' })) : '—'}</span>
      <span class="sub">${fx ? `${esc(fx.name || 'Mortgage')}${fx.rate != null && fx.rate !== '' ? ` · ${esc(String(fx.rate))}%` : ''} · ${fxLeft ? `in ${fxLeft} month${fxLeft === 1 ? '' : 's'}` : 'this month'}` : list.length ? 'Add when the rate ends' : 'No loans yet'}</span></div>
  </section>`;
  // loans: one line each, open one to see and change its details
  const ends = iso => { if (!iso) return ''; const d = parseISO(iso); return `(Ends: ${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()})`; };
  const pk = pickOf('mortgage');
  const mcards = [...cs.map(({ m, c }) => ({ k: 'loan:' + m.id, o: { icon: KEY_IC, title: m.name || 'Loan', big: money(c.now, true),
      lines: [esc([m.rate != null ? m.rate + '%' : '', m.rateName].filter(Boolean).join(' ')), esc([m.lender, c.end && m.start ? yrsMths(c.left) + ' left' : ''].filter(Boolean).join(' · '))],
      chips: m.rateExpiry ? chipH(rateChip(m.rateExpiry)) : '' } })), ...props.map(p => ({ k: 'prop:' + p.id, o: { icon: HOUSE_I, title: p.name || 'Property', coll: 'prop:' + p.id,
      big: p.value ? money(p.value, true) : 'No value yet', lines: [p.valuedOn ? 'Valued ' + esc(fmtDate(p.valuedOn)) : '', p.councilBand ? 'Council tax band ' + esc(p.councilBand) : ''],
      chips: chipH(epcChip(p.epcExpiry)) } }))];
  const mOrder = byLayout(mcards, 'mortgage', x => x.k);
  h += `<div class="ins-cards" data-sort-list="mortgage" data-col="mortgage" data-grid>${mOrder.map(x => pickCard('mortgage', x.k, Object.assign({ handle: 'mortgage', sort: x.k }, x.o))).join('')}${addCard('mort-add', 'Add loan', `data-pid="${esc((props[0] || {}).id || '')}"`)}</div>`;
  const openL = cs.find(x => 'loan:' + x.m.id === pk), openP = props.find(p => 'prop:' + p.id === pk);
  if (openL || openP) drawerSet({ page: 'mortgage', k: pk, keys: mOrder.map(x => x.k), title: openL ? openL.m.name || 'Loan' : openP.name || 'Property',
    body: openL ? mortCard(openL.m, props) : propCard(openP, list.filter(m => m.propertyId === openP.id)) });
  h += '<p class="hint">Estimates assume each loan\'s current rate and payment from its start date onwards. When you get a statement or move to a new deal, use <b>Correct to statement</b> or <b>New deal</b> and the estimates carry on from there.</p>';
  return h;
}

/* ---------- section tabs: drag to reorder (press and hold on a phone); the order is saved with your data ---------- */
/* the menu has 5 tabs; Money and Home each hold several pages, picked with the sub-tabs at the top of the page */
const NAV_GROUPS = {
  overview: { name: 'Overview', subs: [['overview', 'Overview']] },
  calendar: { name: 'Calendar', subs: [['calendar', 'Calendar']] },
  money: { name: 'Money', subs: [['savings', 'Savings'], ['mortgage', 'Mortgage'], ['pensions', 'Pension']] },
  house: { name: 'Home', subs: [['solar', 'Energy'], ['property', 'House'], ['home', 'Contents']] },
  cover: { name: 'Cover', subs: [['insurance', 'Cover']] }
};
const GROUP_OF = {}; for (const g in NAV_GROUPS) for (const [r] of NAV_GROUPS[g].subs) GROUP_OF[r] = g;
const SUB_KEY = 'household-finances-subtab'; // the last page used in each group, kept on this device
const lastSub = g => { let m = {}; try { m = JSON.parse(localStorage.getItem(SUB_KEY) || '{}') || {}; } catch {} const r = m[g]; return NAV_GROUPS[g].subs.some(x => x[0] === r) ? r : NAV_GROUPS[g].subs[0][0]; };
const setLastSub = r => { const g = GROUP_OF[r]; if (!g || NAV_GROUPS[g].subs.length < 2) return; try { const m = JSON.parse(localStorage.getItem(SUB_KEY) || '{}') || {}; m[g] = r; localStorage.setItem(SUB_KEY, JSON.stringify(m)); } catch {} };
function subTabs(r) { // the sub-tab row at the top of a grouped page
  const g = NAV_GROUPS[GROUP_OF[r]]; if (!g || g.subs.length < 2) return '';
  return `<nav class="sav-filter subtabs" aria-label="${esc(g.name)} pages">${g.subs.map(([k, l]) => `<a class="sf${k === r ? ' on' : ''}" href="#${k}"${k === r ? ' aria-current="page"' : ''}>${esc(l)}</a>`).join('')}</nav>`;
}
const NAV_DEFAULT = [...document.querySelectorAll('#tabs a')].map(a => a.dataset.r); // as written in the page
function navOrder() { // a tab order saved before the tabs were grouped still counts: each old tab stands for its group
  const saved = [...new Set(((S.layout && S.layout.nav) || []).map(r => NAV_GROUPS[r] ? r : GROUP_OF[r]).filter(Boolean))];
  return [...saved, ...NAV_DEFAULT.filter(r => !saved.includes(r))];
}
function applyNav() {
  const o = navOrder();
  for (const id of ['tabs', 'bottomnav']) { const nav = $('#' + id); if (nav) o.forEach(r => { const a = nav.querySelector(`a[data-r="${r}"]`); if (a) nav.insertBefore(a, nav.querySelector('.rail-ind,.bn-notch')); }); }
}
/* the rail's side bar and the bottom bar's notch sit by the open tab; a new tab is scrolled to the middle of the bottom bar */
let navFirst = true;
function placeNav() {
  const ra = $('#tabs a[aria-current="page"]'), ind = $('#tabs .rail-ind');
  if (ind) { ind.hidden = !ra; if (ra) { ind.style.transform = `translateY(${ra.offsetTop + (ra.offsetHeight - 20) / 2}px)`; ind.style.setProperty('--ind-c', getComputedStyle(ra).getPropertyValue('--tab-c')); } }
  const tr = $('#bottomnav'), ba = tr && tr.querySelector('a[aria-current="page"]'); if (tr) tr.querySelector('.bn-notch').hidden = !ba; if (!tr || !ba) return;
  const n = tr.querySelector('.bn-notch'), still = navFirst || !tr.offsetWidth;
  tr.dataset.on = ba.dataset.r;
  n.classList.toggle('still', still);
  n.style.setProperty('--nx', (ba.offsetLeft + ba.offsetWidth / 2 - 48) + 'px');
  if (tr.offsetWidth) {
    const left = Math.max(0, ba.offsetLeft - (tr.clientWidth - ba.offsetWidth) / 2);
    try { tr.scrollTo({ left, behavior: still ? 'auto' : scrollHow() }); } catch { tr.scrollLeft = left; }
    navFirst = false;
  }
  navFades();
}
function navFades() {
  const tr = $('#bottomnav'); if (!tr) return;
  tr.classList.toggle('at-start', tr.scrollLeft < 4);
  tr.classList.toggle('at-end', tr.scrollLeft + tr.clientWidth >= tr.scrollWidth - 4);
}
$('#bottomnav') && $('#bottomnav').addEventListener('scroll', navFades, { passive: true });
window.addEventListener('resize', () => { const n = $('#bottomnav .bn-notch'); if (n) n.classList.add('still'); navFirst = true; placeNav(); });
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
  const order = [...d.nav.querySelectorAll('a')].map(a => a.dataset.r).filter(r => r !== d.id);
  order.splice(d.idx, 0, d.id);
  if (order.join() === navOrder().join()) return;
  S.layout = Object.assign({}, S.layout, { nav: order }); applyNav(); placeNav();
  saveFin('layout').then(() => toast('Tab order saved.'), () => {});
}
for (const id of ['tabs', 'bottomnav']) {
  const nav = $('#' + id); if (!nav) continue;
  nav.querySelectorAll('a').forEach(a => a.setAttribute('draggable', 'false'));
  nav.addEventListener('dragstart', e => e.preventDefault());
  nav.addEventListener('contextmenu', e => { if (ndrag) e.preventDefault(); });
  nav.addEventListener('pointerdown', e => {
    const a = e.target.closest('a'); if (!a || e.button !== 0) return;
    const d = ndrag = { a, nav, id: a.dataset.r, x0: e.clientX, y0: e.clientY, pid: e.pointerId, touch: e.pointerType !== 'mouse', started: false, idx: null };
    if (d.touch) d.timer = setTimeout(() => { if (ndrag === d) navDragStart(d); }, 400); // press and hold
  });
  nav.addEventListener('pointermove', e => {
    const d = ndrag; if (!d || d.nav !== nav || e.pointerId !== d.pid) return;
    const dx = e.clientX - d.x0, dy = e.clientY - d.y0, vert = nav.id === 'tabs'; // the desktop rail is a column
    if (!d.started) {
      if (d.touch) { if (Math.hypot(dx, dy) > 8) navDragEnd(false); return; }
      if (Math.abs(vert ? dy : dx) < 6) return;
      navDragStart(d);
    }
    e.preventDefault();
    d.a.style.transform = vert ? `translateY(${dy}px)` : `translateX(${dx}px)`; // the tab follows the pointer; the others stay put until you let go
    const others = [...nav.querySelectorAll('a')].filter(a => a !== d.a);
    const idx = others.filter(a => { const r = a.getBoundingClientRect(); return vert ? r.top + r.height / 2 < e.clientY : r.left + r.width / 2 < e.clientX; }).length;
    d.idx = idx;
    others.forEach((a, n) => { a.classList.toggle('nav-drop-before', n === idx); a.classList.toggle('nav-drop-after', idx === others.length && n === others.length - 1); });
  });
  nav.addEventListener('pointerup', () => { if (ndrag && ndrag.nav === nav) navDragEnd(true); });
  nav.addEventListener('pointercancel', () => navDragEnd(false));
  // the bottom bar scrolls sideways; once a tab has been held and lifted, stop the bar scrolling so it can be dragged
  nav.addEventListener('touchmove', e => { if (ndrag && ndrag.started && ndrag.nav === nav) e.preventDefault(); }, { passive: false });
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
  if (last) h += `<section class="kpis kpis-4">
    <div class="kpi hero"><span class="lab">Value</span><span class="val">${esc(money(last.value, true))}</span><span class="sub">At ${esc(fmtDate(last.date))}</span></div>
    <div class="kpi">${KI('coins', 'blue')}<span class="lab">Total paid in</span><span class="val">${esc(money(last.paidIn, true))}</span><span class="sub">${esc(money(last.monthly, true))} a month now</span></div>
    <div class="kpi">${KI('trend', 'good')}<span class="lab">Growth</span><span class="val ${gain >= 0 ? 'pos' : 'neg'}">${esc(signed(gain, true))}</span><span class="sub">${(gain / last.paidIn * 100).toFixed(1)}% on money paid in</span></div>
    <div class="kpi">${KI('clock', 'violet')}<span class="lab">Since last valuation</span><span class="val ${prev && last.value - prev.value >= 0 ? 'pos' : 'neg'}">${prev ? esc(signed(last.value - prev.value, true)) : '—'}</span><span class="sub">${prev ? 'From ' + esc(fmtDate(prev.date)) : ''}</span></div>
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
const savOwners = list => [...new Set([...idPeople(S.insurance).map(p => p.name), 'Joint', ...list.map(a => a.owner).filter(Boolean)])];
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
        ${f('owner', 'For', { type: 'text', list: 'sav-owners', ph: 'e.g. Alex, Joint' })}
        ${f('provider', 'Provider', { type: 'text', ph: 'e.g. Halifax' })}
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
// accounts in the order you've dragged them into; until then by who it's for, biggest balance first
const savSorted = (list, owners) => byLayout(list.slice().sort((a, b) => (owners.indexOf(a.owner) - owners.indexOf(b.owner)) || (Number(b.balance) || 0) - (Number(a.balance) || 0)), 'savings', a => a.id);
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
  h += `<section class="kpis kpis-4" aria-label="Savings summary">
    <div class="kpi">${KI('piggy', 'good')}<span class="lab">Total saved${flt != null ? ' · ' + esc(flt || 'Not set') : ''}</span><span class="val">${esc(money(tot, true))}</span><span class="sub">${list.length} account${list.length === 1 ? '' : 's'}${dates.length ? ` · latest balance ${esc(fmtDate(dates[dates.length - 1]))}` : ''}</span></div>
    <div class="kpi">${KI('coins', 'blue')}<span class="lab">Interest a year</span><span class="val pos">${esc(money(int, true))}</span><span class="sub">About ${esc(money(int / 12, true))} a month, before tax</span></div>
    <div class="kpi">${KI('pct', 'violet')}<span class="lab">Average rate</span><span class="val">${tot ? (int / tot * 100).toFixed(2) + '%' : '—'}</span><span class="sub">Weighted by balance</span></div>
    <div class="kpi">${KI('cal', next && daysUntil(next.matures) <= 45 ? 'warn' : 'amber')}<span class="lab">Next to mature</span><span class="val">${next ? esc(fmtDate(next.matures, { day: 'numeric', month: 'short', year: 'numeric' })) : '—'}</span><span class="sub">${next ? `${esc(next.name || 'Savings')}${next.balance != null && next.balance !== '' ? ' · ' + esc(money(next.balance, true)) : ''}` : 'No fixed-term accounts'}</span></div>
  </section>`;
  const ends = iso => { if (!iso) return ''; const d = parseISO(iso); return ` (Matures: ${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()})`; };
  const sorted = savSorted(list, owners);
  const pk = pickOf('savings'), open = sorted.find(a => a.id === pk);
  h += `<div class="ins-cards" data-sort-list="savings" data-col="savings" data-grid>${sorted.map(a => pickCard('savings', a.id, { handle: 'savings', sort: a.id, icon: PIGGY_IC, title: a.name || 'Savings', big: money(Number(a.balance) || 0, true),
      lines: [esc([a.rate != null && a.rate !== '' ? a.rate + '%' : '', a.type].filter(Boolean).join(' · ')), esc([a.owner, a.provider].filter(Boolean).join(' · '))],
      chips: a.matures ? chipH(savChip(a.matures)) + ` <span class="muted pick-s">${esc(ends(a.matures).trim().replace(/[()]/g, ''))}</span>` : '' })).join('')}${addCard('sav-add', 'Add account')}</div>`;
  if (open) drawerSet({ page: 'savings', k: open.id, keys: sorted.map(a => a.id), title: open.name || 'Savings', body: savCard(open, owners) });
  if (!list.length) h += '<div class="empty">No accounts for this person.</div>';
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
// subscriptions: a note in group 'subs' with a cost and how often it's paid; its expiry is the renewal date
const SUB_EVERY = { month: ['Monthly', 12, 'a month'], year: ['Yearly', 1, 'a year'], week: ['Weekly', 52, 'a week'], quarter: ['Quarterly', 4, 'a quarter'] };
const subEvery = n => SUB_EVERY[n.every] ? n.every : 'month';
const subYear = n => n.cost != null && n.cost !== '' ? Number(n.cost) * SUB_EVERY[subEvery(n)][1] : 0;
const subCost = n => n.cost != null && n.cost !== '' ? `${money(n.cost)} ${SUB_EVERY[subEvery(n)][2]}` : '';
function noteExpChip(iso, sub) {
  if (!iso) return null;
  const d = daysUntil(iso);
  if (sub) return d < 0 ? ['Renewal date passed', 'warn'] : d === 0 ? ['Renews today', 'warn'] : d < 31 ? [`Renews in ${d} day${d === 1 ? '' : 's'}`, 'warn'] : [`Renews ${fmtDate(iso)}`, ''];
  return d < 0 ? ['Expired', 'bad'] : d === 0 ? ['Expires today', 'bad'] : d < 45 ? [`Expires in ${d} day${d === 1 ? '' : 's'}`, 'warn'] : [`Expires ${fmtDate(iso)}`, ''];
}
function noteCard(n) {
  const k = 'note:' + n.id, c = isColl(k), armed = S.armedDelete === k, nf = (n.files || []).length;
  const meta = c ? [n.company || '', n.text ? 'Notes' : '', nf ? `${nf} file${nf === 1 ? '' : 's'}` : ''].filter(Boolean).join(' · ') : '';
  const sub = n.group === 'subs', xc = noteExpChip(n.expiry, sub), ev = subEvery(n);
  return `<div class="note-card${c ? ' collapsed' : ''}">
    <div class="note-h">
      <button type="button" class="coll-ic" data-act="coll" data-k="${esc(k)}" aria-expanded="${!c}" aria-label="${c ? 'Show' : 'Hide'} ${esc(n.name || 'this section')}" title="${c ? 'Show' : 'Hide'}">${CHEV}</button>
      <input class="note-name" data-act="note-f" data-id="${esc(n.id)}" data-f="name" value="${esc(n.name || '')}" maxlength="60" placeholder="${n.group === 'subs' ? 'e.g. Netflix' : 'Section name'}" aria-label="Name">
      ${meta ? `<span class="note-meta">${esc(meta)}</span>` : ''}${c && xc && xc[1] ? `<span class="chip ${xc[1]}">${esc(xc[0])}</span>` : ''}
      <button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-note" data-id="${esc(n.id)}" data-did="${esc(k)}" aria-label="Delete ${esc(n.name || 'this section')}" title="Delete section">${armed ? 'Delete?' : TRASH}</button>
    </div>
    <div class="coll-body">
      <div class="note-fields">
        ${sub ? `<label class="date-f"><span>Cost £</span><input type="number" step="0.01" min="0" inputmode="decimal" data-act="note-f" data-id="${esc(n.id)}" data-f="cost" value="${esc(n.cost ?? '')}" placeholder="0.00"></label>
        <label class="date-f"><span>Paid</span><select data-act="note-f" data-id="${esc(n.id)}" data-f="every">${Object.entries(SUB_EVERY).map(([k, v]) => `<option value="${k}"${k === ev ? ' selected' : ''}>${v[0]}</option>`).join('')}</select></label>`
        : `<label class="date-f"><span>Company</span><input data-act="note-f" data-id="${esc(n.id)}" data-f="company" value="${esc(n.company || '')}" maxlength="60" placeholder="e.g. TV Licensing" autocomplete="off"></label>`}
        <label class="date-f"><span>${sub ? 'Login or account' : 'Account no.'}</span><input data-act="note-f" data-id="${esc(n.id)}" data-f="account" value="${esc(n.account || '')}" maxlength="60" placeholder="Optional" autocomplete="off"></label>
        <label class="date-f"><span>${sub ? 'Renews or next payment' : 'Expires'}</span><input type="date" data-act="note-f" data-id="${esc(n.id)}" data-f="expiry" value="${esc(n.expiry || '')}"></label>
        <label class="date-f"><span>Shown under</span><select data-act="note-f" data-id="${esc(n.id)}" data-f="group">${[['other', 'Contents › Other'], ['home', 'Contents › Home'], ['subs', 'Cover › Subscriptions']].map(([v, l]) => `<option value="${v}"${noteGroup(n) === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
        ${xc ? `<span class="chip ${xc[1]} note-xc">${esc(xc[0])}</span>` : ''}
      </div>
      <textarea class="note-text" data-act="note-f" data-id="${esc(n.id)}" data-f="text" rows="${Math.min(30, Math.max(3, (n.text || '').split('\n').length + 1))}" maxlength="20000" aria-label="Notes for ${esc(n.name || 'this section')}"
        placeholder="Anything worth keeping: phone numbers, account or customer references, meter readings, where things are kept.">${esc(n.text || '')}</textarea>
      ${filesHtml('note|' + n.id, n.files)}
    </div></div>`;
}
function viewHome() { // the Contents page
  const h = S.home || { items: [], services: [], boiler: {} }, q = (S.homeQ || '').toLowerCase();
  const shown = (h.items || []).filter(i => !q || [i.name, i.brand, i.serial, i.retailer, i.category].some(x => String(x || '').toLowerCase().includes(q)));
  return `<div class="monthbar"><h2>Contents</h2></div>` + homeSections(h, shown, q);
}
// the three cards that come with the page: what each shows (info) and its details (P)
function builtinParts() {
  const h = S.home || { items: [], services: [], boiler: {} };
  const services = (h.services || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const b = h.boiler || {};
  const next = boilerNext(h), nd = next ? daysUntil(next) : null;
  const bchip = nd == null ? ['Not set', ''] : nd < 0 ? ['Overdue', 'bad'] : nd <= 30 ? [`In ${nd} days`, 'warn'] : [`In ${nd} days`, ''];
  const P = {};
  P.boiler = `<section class="panel home-sec${collCls('home-boiler')}"><div class="panel-h">${collH('home-boiler', 'Boiler', next ? `Next service ${fmtDate(next)}` : '')}<button class="btn small right" data-act="svc-edit" data-id="">Log a service</button></div>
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
  P.energy = energyHtml();
  P.tri = triHtml();
  // what each card shows
  const en = enDoc().energy, ee = en.elec, ex = en.exp;
  const enEnd = ['elec', 'gas', 'exp'].map(k => en[k].end).filter(Boolean).sort()[0];
  const enSup = [...new Set(['elec', 'gas', 'exp'].map(k => enSupplier(en, k)).filter(Boolean))].join(' · ');
  const tri = (S.insurance && S.insurance.svcCharge) || [];
  const tYears = [...new Set(tri.map(c => c.year))].sort(), tY = tYears[tYears.length - 1], tP = tYears[tYears.length - 2];
  const tTot = y => sum(tri.filter(c => c.year === y), c => c.amount);
  const info = {
    boiler: { icon: FLAME_I, title: 'Boiler', big: next ? fmtDate(next) : 'Not set', lines: [next ? 'Next service' : 'Log a service to work out the next one', b.model ? esc(b.model) : ''], chips: next ? chipH(bchip) : '' },
    energy: { icon: BOLT_I, title: 'Energy tariffs', big: enSup || 'Not set up',
      lines: [ee.peak != null || ee.offpeak != null ? `Peak ${pence(ee.peak)} · off-peak ${pence(ee.offpeak)}` : '', ex.rate != null ? `Export ${pence(ex.rate)}` : ''], chips: enEnd ? chipH(enEndChip(enEnd)) : '' },
    tri: { icon: BLDG_I, title: LBL('svc'), big: tY != null ? money(tTot(tY)) : 'None yet',
      lines: [tY != null ? `${esc(tY)}${tP != null && tTot(tP) ? ` · ${((tTot(tY) - tTot(tP)) / tTot(tP) * 100).toFixed(1)}% on ${esc(tP)}` : ''}` : ''] }
  };
  return { P, info };
}
// Contents page: sections of cards, each with its own order (layout.homeCards[section]); drag a card's handle to reorder.
//   Purchases: one card per item.  Home and Other: cards you add (Home only shows once it has one).
// Cards you add are notes (home.notes) with group 'home', 'subs' or 'other'. Subscriptions ('subs') show on the Cover page.
// Boiler, Energy tariffs and the service charge show on the House and Energy pages (BUILTIN_PAGE). Each can be removed and put
// back (layout.homeHidden); their ids and order stay in homeCards.home as 'b:<id>', so the saved data hasn't changed shape.
const HOME_BUILTIN = { boiler: 'Boiler', energy: 'Energy tariffs', get tri() { return LBL('svc'); } };
const BUILTIN_PAGE = { boiler: 'property', tri: 'property', energy: 'solar' };
const notePage = n => n && noteGroup(n) === 'subs' ? 'insurance' : 'home';
function builtinSection(page, title) {
  const hid = ((S.layout && S.layout.homeHidden) || []).filter(id => BUILTIN_PAGE[id] === page), { P, info } = builtinParts();
  const keys = homeOrder(homeKeys(S.home || {}, 'home'), 'home').filter(k => k.startsWith('b:') && BUILTIN_PAGE[k.slice(2)] === page), pk = pickOf(page);
  if (pk && keys.includes(pk)) { const id = pk.slice(2);
    drawerSet({ page, k: pk, keys, title: HOME_BUILTIN[id], body: `${P[id]}<button type="button" class="link-btn rm-card" data-act="home-hide" data-id="${esc(id)}">Remove the ${esc(HOME_BUILTIN[id])} card</button>` }); }
  const restore = hid.length ? `<span class="grp-x">${hid.map(id => `<button type="button" class="link-btn" data-act="home-show" data-id="${esc(id)}">+ ${esc(HOME_BUILTIN[id])}</button>`).join('')}</span>` : '';
  return `<section class="home-group builtin"><div class="grp-h"><h3>${esc(title)}</h3>${restore}</div>${keys.length ? `<div class="ins-cards">${keys.map(k => pickCard(page, k, Object.assign({ coll: 'home-' + k.slice(2) }, info[k.slice(2)]))).join('')}</div>` : ''}</section>`;
}
const noteGroup = n => n.group === 'home' || n.group === 'subs' ? n.group : 'other';
function homeKeys(h, sec) {
  const notes = (h.notes || []).filter(n => noteGroup(n) === sec).map(n => 'note:' + n.id);
  if (sec === 'home') { const hid = (S.layout && S.layout.homeHidden) || []; return [...Object.keys(HOME_BUILTIN).filter(k => !hid.includes(k)).map(k => 'b:' + k), ...notes]; }
  return notes;
}
const homeOrder = (keys, sec) => { const o = (S.layout && S.layout.homeCards) || {}; return byLayout(keys, '_', k => k, o[sec]); };
function noteInfo(n) {
  const nf = (n.files || []).length, first = (n.text || '').split('\n').find(l => l.trim());
  if (n.group === 'subs') return { icon: CARD_I, title: n.name || 'New subscription', big: subCost(n) || 'Add the cost',
    lines: [subEvery(n) !== 'year' && subYear(n) ? esc(money(subYear(n))) + ' a year' : '', n.account ? esc(n.account) : '', nf ? `${nf} file${nf === 1 ? '' : 's'}` : ''],
    chips: chipH(noteExpChip(n.expiry, true)) };
  return { icon: NOTE_I, title: n.name || 'Untitled', big: n.company || null,
    lines: [n.account ? esc(n.account) : '', first ? esc(first.length > 60 ? first.slice(0, 60) + '…' : first) : (n.company ? '' : 'Press to add details'), nf ? `${nf} file${nf === 1 ? '' : 's'}` : ''],
    chips: chipH(noteExpChip(n.expiry, n.group === 'subs')) };
}
function itemInfo(i) {
  const wc = i.warrantyExpiry ? warrantyChip(i.warrantyExpiry) : null, nf = (i.files || []).length;
  return { icon: BOX_I, title: i.name || 'Untitled', big: i.price != null && i.price !== '' ? money(i.price) : null,
    lines: [esc([i.brand, i.category].filter(Boolean).join(' · ')), i.purchased ? 'Bought ' + esc(fmtDate(i.purchased)) + (i.retailer ? ' · ' + esc(i.retailer) : '') : esc(i.retailer || ''), nf ? `${nf} file${nf === 1 ? '' : 's'}` : ''],
    chips: wc ? chipH(wc) + (i.registered ? '' : ' <span class="chip warn">Not registered</span>') : '' };
}
function itemOpen(i) {
  const did = 'item:' + i.id, armed = S.armedDelete === did, wc = i.warrantyExpiry ? warrantyChip(i.warrantyExpiry) : null;
  const row = (a, b) => `<div class="ms-row"><span>${esc(a)}</span><b>${b}</b></div>`;
  return `<div class="item-open"><div class="mort-h"><span class="open-t"></span>
      <button class="btn small" data-act="item-edit" data-id="${esc(i.id)}">Edit</button>
      <button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-item" data-id="${esc(i.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(i.name || 'this item')}" title="Delete item">${armed ? 'Delete?' : TRASH}</button></div>
    <div class="mort-grid prop-grid">
      <div class="pcard"><span class="ic-h">Item</span>${row('Brand', esc(i.brand || '—'))}${row('Category', esc(i.category || '—'))}${row('Serial no.', `<span class="mono">${esc(i.serial || '—')}</span>`)}${row('Retailer', esc(i.retailer || '—'))}</div>
      <div class="pcard"><span class="ic-h">Purchase &amp; warranty</span>${row('Bought', i.purchased ? esc(fmtDate(i.purchased)) : '—')}${row('Price', i.price != null && i.price !== '' ? esc(money(i.price)) : '—')}
        ${row('Warranty ends', i.warrantyExpiry ? `${esc(fmtDate(i.warrantyExpiry))} ${chipH(wc)}` : '—')}${row('Registered', i.warrantyExpiry ? (i.registered ? 'Yes' : '<span class="chip warn">Not yet</span>') : '—')}</div>
    </div>
    ${i.notes ? `<p class="mort-note" style="margin-top:10px;white-space:pre-wrap">${esc(i.notes)}</p>` : ''}
    ${filesHtml('item|' + i.id, i.files)}</div>`;
}
const cardSec = (id, title, cards, add, extra = '') => `<section class="home-group">
      <div class="grp-h"><h3>${title}</h3>${extra}</div>
      <div class="ins-cards" data-sort-list="home" data-group="${id}" data-grid>${cards}${add}</div></section>`;
const notePick = (page, n) => pickCard(page, 'note:' + n.id, Object.assign({ handle: 'home', sort: 'note:' + n.id, coll: 'note:' + n.id }, noteInfo(n)));
function noteDrawer(page, n, keys) { drawerSet({ page, k: 'note:' + n.id, keys, title: n.name || 'Untitled', body: `<div class="note-open">${noteCard(n)}</div>` }); }
function homeSections(h, shown, q) {
  const pk = pickOf('home'), notes = h.notes || [], byId = Object.fromEntries(notes.map(n => ['note:' + n.id, n])), items = h.items || [];
  const inSec = sec => homeOrder(homeKeys(h, sec), sec).filter(k => k.startsWith('note:')), homeK = inSec('home'), otherK = inSec('other');
  const allItems = items.slice().sort((a, b) => (a.warrantyExpiry || '9999').localeCompare(b.warrantyExpiry || '9999') || String(a.name).localeCompare(String(b.name)));
  const shownIds = new Set(shown.map(i => i.id));
  const itemK = homeOrder(allItems.map(i => 'item:' + i.id), 'purchases').filter(k => shownIds.has(k.slice(5)));
  const allK = [...itemK, ...homeK, ...otherK], itemOf = k => items.find(x => 'item:' + x.id === k);
  if (pk && allK.includes(pk)) {
    if (byId[pk]) noteDrawer('home', byId[pk], allK);
    else { const it = itemOf(pk); drawerSet({ page: 'home', k: pk, keys: allK, title: it.name || 'Untitled', body: itemOpen(it) }); }
  }
  const cards = keys => keys.map(k => byId[k] ? notePick('home', byId[k]) : pickCard('home', k, Object.assign({ handle: 'home', sort: k }, itemInfo(itemOf(k))))).join('');
  return cardSec('purchases', 'Purchases &amp; warranties', cards(itemK), q ? (itemK.length ? '' : '<div class="empty" style="grid-column:1/-1">No items match your search.</div>') : addCard('item-edit', 'Add item', 'data-id=""'),
      `<input id="home-q" class="home-search" type="search" placeholder="Search items, serials, shops" value="${esc(S.homeQ || '')}" aria-label="Search purchases">`)
    + (homeK.length ? cardSec('home', 'Home', cards(homeK), addCard('note-add', 'Add card', 'data-g="home"')) : '')
    + cardSec('other', 'Other', cards(otherK), addCard('note-add', 'Add card', 'data-g="other"'));
}
// subscriptions, on the Cover page (kept with the Contents cards: home.notes, group 'subs')
function subsSection() {
  const h = S.home || {}, byId = Object.fromEntries((h.notes || []).map(n => ['note:' + n.id, n])), keys = homeOrder(homeKeys(h, 'subs'), 'subs'), pk = pickOf('insurance');
  if (pk && keys.includes(pk)) noteDrawer('insurance', byId[pk], keys);
  const tot = sum(keys.map(k => byId[k]), subYear);
  return cardSec('subs', 'Subscriptions', keys.map(k => notePick('insurance', byId[k])).join(''), addCard('note-add', 'Add subscription', 'data-g="subs"'),
    tot ? `<span class="grp-x muted">${esc(money(tot / 12))} a month · ${esc(money(tot, true))} a year</span>` : '');
}
// every renewal and check with a date, soonest first. The dates and links come from renewals(), so nothing is kept twice
const COVER_KINDS = ['renew', 'tax', 'mot', 'id', 'energy', 'boiler', 'nhbc'];
function coverDates() {
  const subs = new Set(((S.home || {}).notes || []).filter(n => noteGroup(n) === 'subs').map(n => n.id));
  const list = renewals().filter(r => COVER_KINDS.includes(r.kind) || r.rid.startsWith('epc:') || (r.kind === 'note' && subs.has(r.noteId))).sort((a, b) => a.days - b.days);
  const chip = d => d < 0 ? ['Overdue', 'bad'] : d === 0 ? ['Today', 'warn'] : d <= 60 ? [`In ${d} day${d === 1 ? '' : 's'}`, d <= 30 ? 'warn' : ''] : d <= 730 ? [`In ${Math.round(d / 30.4)} months`, ''] : [`In ${Math.floor(d / 365.25)} years`, ''];
  const row = r => { const c = chip(r.days); return `<li><button type="button" class="cv-row" ${r.kind === 'id' ? `data-act="id-go" data-k="${esc(r.rid)}"` : dueAction(r)}><span class="cv-d">${esc(fmtDate(r.date))}</span><span class="cv-l"><b>${esc(r.label)}</b>${r.detail ? `<small>${esc(r.detail)}</small>` : ''}</span><em class="chip ${c[1]}">${esc(c[0])}</em></button></li>`; };
  const soon = list.filter(r => r.days <= 365), later = list.filter(r => r.days > 365);
  const byM = new Map(); for (const r of soon) { const m = r.days < 0 ? 'Overdue' : fmtDate(r.date, { month: 'long', year: 'numeric' }); byM.set(m, [...(byM.get(m) || []), r]); }
  const months = [...byM]; // a heading for each month, so the busy ones stand out
  return `<section class="panel" aria-labelledby="cv-h"><div class="panel-h"><h3 id="cv-h">Renewals &amp; checks</h3><span class="right">${soon.length ? `${soon.length} in the next 12 months` : 'None in the next 12 months'}</span></div>
    ${months.map(([m, l]) => `<div class="cv-m"><h4>${esc(m)}</h4>${l.length > 1 ? `<span class="chip">${l.length} due</span>` : ''}</div><ul class="cv-list">${l.map(row).join('')}</ul>`).join('')}
    ${later.length ? `<button type="button" class="link-btn cv-more" data-act="open-t" data-k="cv-later" aria-expanded="${(collapsedSet()['open:cv-later'] === 1)}">${(collapsedSet()['open:cv-later'] === 1) ? 'Hide' : 'Show'} ${later.length} due later</button>${(collapsedSet()['open:cv-later'] === 1) ? `<ul class="cv-list">${later.map(row).join('')}</ul>` : ''}` : ''}</section>`;
}
// ---------- price changes: what each thing cost before and after, worked out from records that are already kept (past policies, tariff and
// deal history, yearly service charges) plus item.was on a regular payment, which its edit box fills in. Never sent to phones.
const WAS_MAX = 40;
function wasAfter(was, old, now) { // a payment's earlier prices once it changes from old to now. Changing it twice in a day counts once
  const l = (was || []).slice(), t = todayISO(), last = l[l.length - 1];
  if (last && last.to === t) { if (last.amount === now) l.pop(); return l; }
  if (!(old > 0) || !(now > 0) || old === now) return l;
  return [...l, { id: uid(), amount: old, to: t }].slice(-WAS_MAX);
}
function priceChanges() {
  const out = [], ins = S.insurance || {}, add = (key, label, sub, date, a, b, act, o = {}) => { if (a == null || b == null || !(a > 0) || !(b > 0) || Math.abs(a - b) < 0.0005) return; out.push(Object.assign({ key, label, sub, date, a: +a, b: +b, act }, o)); };
  for (const key of ['house', ...(ins.vehicles || []).map(v => v.policyKey).filter(Boolean)]) {
    const l = (ins[key] || []).map((r, i) => ({ r, i })).filter(x => x.r.start).sort((x, y) => x.r.start.localeCompare(y.r.start) || x.i - y.i).map(x => x.r);
    for (let i = 1; i < l.length; i++) {
      const p = l[i - 1], q = l[i], who = p.insurer && q.insurer && p.insurer !== q.insurer ? `${p.insurer} → ${q.insurer}` : q.insurer || '';
      const x = p.premium > 0 && q.premium > 0 ? q.premium / p.premium : 1; // old records mix monthly and yearly prices: a jump that big isn't a price change
      add('pol:' + key, policyName(key), who, q.start, p.premium, q.premium, `data-act="pol-tab" data-key="${esc(key)}"`, { odd: x > 4 || x < 0.25 });
    }
  }
  const en = enDoc().energy, F = { elec: [['peak', 'peak rate'], ['offpeak', 'off-peak rate'], ['standing', 'standing charge']], gas: [['unit', 'unit rate'], ['standing', 'standing charge']], exp: [['rate', 'rate']] };
  for (const k in F) {
    const l = [...(en.history || []).filter(r => r.kind === k && r.to).sort((x, y) => x.to.localeCompare(y.to)), en[k]];
    for (let i = 1; i < l.length; i++) for (const [f, n] of F[k]) add(`en:${k}:${f}`, `${EN_KINDS[k]} ${n}`, l[i].tariff || '', l[i - 1].to, enNum(l[i - 1][f]), enNum(l[i][f]), 'data-act="go-pick" data-r="solar" data-p="solar" data-k="b:energy" data-c="home-energy"', { pence: true, up: k === 'exp' });
  }
  for (const m of mortList()) {
    const l = [...(m.deals || []).filter(d => d.ended).sort((x, y) => x.ended.localeCompare(y.ended)), m];
    for (let i = 1; i < l.length; i++) add('mort:' + m.id, `${m.name || m.lender || 'Mortgage'} payment`, l[i - 1].rate != null && l[i].rate != null ? `${l[i - 1].rate}% → ${l[i].rate}%` : '', l[i - 1].ended, l[i - 1].monthly, l[i].monthly, `data-act="go-pick" data-r="mortgage" data-p="mortgage" data-k="loan:${esc(m.id)}"`, { hide: true });
  }
  const yr = {}; for (const c of ins.svcCharge || []) if ((c.kind || 'Annual charge') === 'Annual charge') yr[c.year] = (yr[c.year] || 0) + (Number(c.amount) || 0);
  const ys = Object.keys(yr).sort();
  for (let i = 1; i < ys.length; i++) add('svc', LBL('svc'), 'Yearly charge', ys[i] + '-01-01', yr[ys[i - 1]], yr[ys[i]], 'data-act="go-pick" data-r="property" data-p="property" data-k="b:tri" data-c="home-tri"', { year: ys[i] });
  for (const i of items()) { const l = [...(i.was || []), i]; for (let n = 1; n < l.length; n++) add('line:' + i.id, i.name, 'Regular payment', l[n - 1].to, l[n - 1].amount, l[n].amount, G.viewer ? '' : `data-act="edit-line" data-id="${esc(i.id)}"`, { hide: true, plain: i.group !== 'Bills' }); }
  return out.sort((x, y) => y.date.localeCompare(x.date));
}
function pricesHtml() {
  const all = priceChanges(); if (!all.length) return '';
  const seen = new Set(), now = [], past = []; for (const c of all) { (seen.has(c.key) ? past : now).push(c); seen.add(c.key); } // the latest change to each thing, then the older ones
  const row = c => {
    const d = c.b - c.a, up = d > 0, f = v => c.pence ? pence(v) : c.hide && hideVals ? '£xxx' : money(v), tone = c.odd || c.plain || Math.abs(d / c.a) < 0.01 ? '' : up === !!c.up ? 'good' : 'warn';
    const diff = c.odd ? 'Not compared' : `${up ? '+' : '−'}${f(Math.abs(d))} · ${up ? '+' : '−'}${Math.abs(d / c.a * 100).toFixed(1)}%`;
    const body = `<span class="cv-d">${esc(c.year || fmtDate(c.date))}</span><span class="cv-l"><b>${esc(c.label)}</b><small>${esc([`${f(c.a)} → ${f(c.b)}`, c.sub].filter(Boolean).join(' · '))}</small>${c.odd ? '<small>One looks monthly and the other yearly</small>' : ''}</span><em class="chip ${tone}">${esc(diff)}</em>`;
    return `<li>${c.act ? `<button type="button" class="cv-row" ${c.act}>${body}</button>` : `<div class="cv-row still">${body}</div>`}</li>`;
  };
  const open = collapsedSet()['open:pr-past'] === 1;
  return `<section class="panel" aria-labelledby="pr-h"><div class="panel-h"><h3 id="pr-h">Price changes</h3><span class="right">Latest for each</span></div>
    <ul class="cv-list pr-list">${now.map(row).join('')}</ul>
    ${past.length ? `<button type="button" class="link-btn cv-more" data-act="open-t" data-k="pr-past" aria-expanded="${open}">${open ? 'Hide' : 'Show'} ${plur(past.length, 'earlier change')}</button>${open ? `<ul class="cv-list pr-list">${past.map(row).join('')}</ul>` : ''}` : ''}</section>`;
}
// the estate service charge (shown on the House page; the figures are kept with insurance)
function triHtml() {
  const ins = S.insurance || {};
  const tri = (ins.svcCharge || []).slice().sort((a, b) => b.year - a.year || String(a.id).localeCompare(String(b.id)));
  const triYears = [...new Set(tri.map(c => c.year))].sort();
  const triBars = triYears.map(y => ({ label: String(y), short: "'" + String(y).slice(2), v: sum(tri.filter(c => c.year === y), c => c.amount) }));
  const triLast = triBars[triBars.length - 1], triPrev = triBars[triBars.length - 2];
  return `<section class="panel home-sec${collCls('home-tri')}"><div class="panel-h">${collH('home-tri', LBL('svc'), '')}<span class="right">${triLast ? `${esc(triLast.label)}: <b>${esc(money(triLast.v))}</b>${triPrev && triPrev.v ? ` · ${((triLast.v - triPrev.v) / triPrev.v * 100).toFixed(1)}% on ${esc(triPrev.label)}` : ''}` : ''}</span></div>
      <div class="coll-body">${triBars.length >= 2 ? `<div class="fp-chart">${barChart(triBars, { label: `${LBL('svc')} per year` })}</div>` : ''}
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
// Energy tariffs (Home tab): electricity import (peak / off-peak EV tariff), gas and solar export, kept in home.energy.
// "Prices changed" copies the current rates into home.energy.history, so old tariffs stay on record.
const EN_KINDS = { elec: 'Electricity', gas: 'Gas', exp: 'Solar export' };
function enDoc() {
  const h = clone(S.home) || { items: [], services: [], boiler: {} };
  const en = Object.assign({ elec: {}, gas: {}, exp: {}, history: [] }, h.energy);
  for (const k of ['elec', 'gas', 'exp']) en[k] = Object.assign({}, en[k]);
  h.energy = en; return h;
}
const enNum = v => v == null || v === '' ? null : Number(v);
const pence = v => v == null || v === '' ? '—' : (+v).toFixed(2).replace(/\.?0+$/, '') + 'p';
const enSupplier = (en, kind) => en[kind].supplier || (kind !== 'elec' ? en.elec.supplier : '') || '';
function enEndChip(iso) {
  if (!iso) return ['No end date (variable)', ''];
  const d = daysUntil(iso);
  if (d < 0) return ['Tariff has ended', 'bad'];
  if (d <= 42) return [`Ends in ${d} day${d === 1 ? '' : 's'}: compare deals`, 'warn'];
  return [`Ends ${fmtDate(iso)}`, 'good'];
}
function enHours(a, b) {
  if (!a || !b) return null;
  const m = s => { const [h, mi] = s.split(':').map(Number); return h * 60 + mi; };
  const d = (m(b) - m(a) + 1440) % 1440 || 1440;
  return Math.round(d / 6) / 10;
}
function enRates(kind, r) {
  if (kind === 'elec') return `Peak ${pence(r.peak)} · Off-peak ${pence(r.offpeak)} · Standing ${pence(r.standing)}/day`;
  if (kind === 'gas') return `${pence(r.unit)}/kWh · Standing ${pence(r.standing)}/day`;
  return `${pence(r.rate)}/kWh`;
}
/* ---------- solar: meter readings in home.solar; costs from the tariffs in home.energy ---------- */
const SOL_M = { gen: 'Generated', impPeak: 'Import (peak)', impOff: 'Import (off-peak)', exp: 'Exported' };
const solDoc = () => { const h = clone(S.home) || { items: [], services: [], boiler: {} }; h.solar = Object.assign({ readings: [], system: {} }, h.solar); h.solar.system = Object.assign({}, h.solar.system); return h; };
const kwh = v => v == null ? '—' : `${Math.round(v).toLocaleString('en-GB')} kWh`;
// the rate in force on a date: an older one kept by "Prices changed", or today's
function rateAt(en, kind, f, iso) {
  const old = (en.history || []).filter(x => x.kind === kind && x.to && x.to > iso && (!x.start || x.start <= iso) && x[f] != null).sort((a, b) => a.to.localeCompare(b.to))[0];
  return enNum(old ? old[f] : (en[kind] || {})[f]);
}
// one row per gap between readings: how much each meter moved and what it was worth
function solPeriods(readings, en) {
  const rs = readings.slice().sort((a, b) => a.date.localeCompare(b.date)), out = [];
  for (let i = 1; i < rs.length; i++) {
    const a = rs[i - 1], b = rs[i], days = Math.max(1, Math.round((parseISO(b.date) - parseISO(a.date)) / 864e5));
    const d = {}; for (const k of Object.keys(SOL_M)) d[k] = a[k] != null && b[k] != null && b[k] >= a[k] ? b[k] - a[k] : null;
    const mid = isoOf(new Date((parseISO(a.date).getTime() + parseISO(b.date).getTime()) / 2));
    const pk = rateAt(en, 'elec', 'peak', mid), op = rateAt(en, 'elec', 'offpeak', mid), ex = rateAt(en, 'exp', 'rate', mid);
    const self = d.gen != null && d.exp != null ? Math.max(0, d.gen - d.exp) : null;
    const imp = d.impPeak != null || d.impOff != null ? (d.impPeak || 0) + (d.impOff || 0) : null;
    out.push({ id: b.id, from: a.date, to: b.date, days, ...d, self, imp, pk, op, ex,
      earned: d.exp != null && ex != null ? d.exp * ex / 100 : null,
      saved: self != null && pk != null ? self * pk / 100 : null,
      impCost: (d.impPeak != null && pk != null ? d.impPeak * pk / 100 : 0) + (d.impOff != null && op != null ? d.impOff * op / 100 : 0) });
  }
  return out;
}
function solarManual() {
  const h = solDoc(), sol = h.solar, en = enDoc().energy, rs = sol.readings.slice().sort((a, b) => b.date.localeCompare(a.date));
  const range = ['12m', 'year', 'all'].includes(S.solRange) ? S.solRange : '12m';
  const cut = range === 'all' ? '' : range === 'year' ? todayISO().slice(0, 4) + '-01-01' : addMonths(todayISO(), -12);
  const all = solPeriods(sol.readings, en), ps = all.filter(p => p.to > cut);
  const tot = k => { const v = ps.filter(p => p[k] != null); return v.length ? sum(v, p => p[k]) : null; };
  const gen = tot('gen'), exp = tot('exp'), self = tot('self'), imp = tot('imp'), earned = tot('earned'), saved = tot('saved'), impCost = tot('impCost');
  const days = sum(ps, p => p.days);
  const pk = enNum(en.elec.peak), op = enNum(en.elec.offpeak), ex = enNum(en.exp.rate);
  let o = '';
  if (pk == null || ex == null) o += `<div class="banner">Add your ${[pk == null ? 'peak rate' : '', ex == null ? 'export rate' : ''].filter(Boolean).join(' and ')} in <a href="#solar" class="link-btn" data-act="go-pick" data-r="solar" data-p="solar" data-k="b:energy" data-c="home-energy">Energy tariffs</a> to see what your solar earns and saves.</div>`;
  if (rs.length < 2) {
    o += `<div class="empty">${rs.length ? 'One reading so far. Add another in a week or a month and the figures appear here.' : 'No readings yet.'}<br><br>
      Each time, note down the running totals:<br><b>Generated</b> from your inverter or solar app, and <b>Import (peak)</b>, <b>Import (off-peak)</b> and <b>Exported</b> from your smart meter display or supplier app.
      ${rs.length ? '' : '<br><br><button class="btn small primary" data-act="sol-add">Add your first reading</button>'}</div>`;
  } else {
    o += `<div class="sav-filter" role="group" aria-label="Period">${[['12m', 'Last 12 months'], ['year', 'This year'], ['all', 'All readings']].map(([k, l]) => `<button class="sf${k === range ? ' on' : ''}" data-act="sol-range" data-v="${k}" aria-pressed="${k === range}">${l}</button>`).join('')}</div>`;
    o += `<section class="kpis kpis-4" aria-label="Solar summary">
      <div class="kpi">${KI('sun', 'amber')}<span class="lab">Generated</span><span class="val">${esc(kwh(gen))}</span><span class="sub">${gen && self != null ? `${Math.round(self / gen * 100)}% used at home · ${Math.round(exp / gen * 100)}% exported` : days ? `About ${esc(kwh(gen / days))} a day` : ''}</span></div>
      <div class="kpi">${KI('up', 'good')}<span class="lab">Earned from export</span><span class="val pos">${earned != null ? esc(money(earned)) : '—'}</span><span class="sub">${exp != null ? `${esc(kwh(exp))} exported${ex != null ? ` at ${esc(pence(ex))}` : ''}` : 'Add export readings'}</span></div>
      <div class="kpi">${KI('home', 'blue')}<span class="lab">Saved by using it at home</span><span class="val pos">${saved != null ? esc(money(saved)) : '—'}</span><span class="sub">${self != null ? `${esc(kwh(self))} you didn't buy${pk != null ? ` at ${esc(pence(pk))}` : ''}` : 'Needs generated and exported readings'}</span></div>
      <div class="kpi">${KI('gift', 'violet')}<span class="lab">Total value</span><span class="val pos">${earned != null || saved != null ? esc(money((earned || 0) + (saved || 0))) : '—'}</span><span class="sub">${(earned != null || saved != null) && days ? `About ${esc(money(((earned || 0) + (saved || 0)) / days * 365, true))} a year` : 'Export earnings plus savings'}</span></div>
    </section>`;
    const notes = [];
    if (earned != null || saved != null) notes.push(`Solar is worth <b>${esc(money((earned || 0) + (saved || 0)))}</b> to you over ${days} days, about <b>${esc(money(((earned || 0) + (saved || 0)) / days * 365, true))}</b> a year`);
    if (self != null && imp != null && self + imp > 0) notes.push(`Solar covered <b>${Math.round(self / (self + imp) * 100)}%</b> of the electricity you used`);
    if (imp != null) notes.push(`You bought <b>${esc(kwh(imp))}</b> from the grid${impCost ? ` for about <b>${esc(money(impCost))}</b> (before standing charges)` : ''}${tot('impOff') && imp ? `, ${Math.round(tot('impOff') / imp * 100)}% of it off-peak` : ''}`);
    if (gen && days) notes.push(`Average generation <b>${(gen / days).toFixed(1)} kWh</b> a day`);
    if (notes.length) o += `<ul class="en-notes sol-notes">${notes.map(n => `<li>${n}</li>`).join('')}</ul>`;
  }
  // readings, newest first, each with what changed since the one before
  if (rs.length) {
    const byTo = Object.fromEntries(all.map(p => [p.id, p])), maxDay = Math.max(1, ...all.filter(p => p.gen != null).map(p => p.gen / p.days));
    const n = v => v == null ? '<span class="muted">—</span>' : Math.round(v).toLocaleString('en-GB');
    o += `<section class="panel"><div class="panel-h"><h3>Readings</h3><span class="muted">Running totals from the meters. The figures underneath are since the reading before.</span></div>
      <div class="tbl-wrap"><table class="hist sol-t"><thead><tr><th>Date</th><th class="num">Generated</th><th class="num">Used at home</th><th class="num">Exported</th><th class="num">Imported</th><th class="num">Earned</th><th class="num">Saved</th><th></th></tr></thead><tbody>
      ${rs.map(r => { const p = byTo[r.id], did = 'sol:' + r.id, armed = S.armedDelete === did;
        return `<tr><td class="nowrap"><b>${esc(fmtDate(r.date))}</b>${p ? `<div class="muted small">${p.days} day${p.days === 1 ? '' : 's'}</div>` : '<div class="muted small">First reading</div>'}</td>
          <td class="num">${n(r.gen)}${p && p.gen != null ? `<div class="sol-d">+${n(p.gen)}<span class="sol-bar" style="width:${Math.round(p.gen / p.days / maxDay * 100)}%"></span></div>` : ''}</td>
          <td class="num">${p && p.self != null ? `<span class="sol-d">${n(p.self)}</span>` : ''}</td>
          <td class="num">${n(r.exp)}${p && p.exp != null ? `<div class="sol-d">+${n(p.exp)}</div>` : ''}</td>
          <td class="num">${r.impPeak != null || r.impOff != null ? `${n(r.impPeak)} / ${n(r.impOff)}` : n(null)}${p && p.imp != null ? `<div class="sol-d">+${n(p.imp)}</div>` : ''}</td>
          <td class="num">${p && p.earned != null ? `<span class="pos">${esc(money(p.earned))}</span>` : ''}</td>
          <td class="num">${p && p.saved != null ? `<span class="pos">${esc(money(p.saved))}</span>` : ''}</td>
          <td class="nowrap act-c"><button class="icon-btn" data-act="sol-edit" data-id="${esc(r.id)}" aria-label="Change this reading" title="Change">${PENCIL}</button><button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-sol" data-id="${esc(r.id)}" data-did="${esc(did)}" aria-label="Delete this reading" title="Delete">${armed ? 'Delete?' : TRASH}</button></td></tr>`; }).join('')}
      </tbody></table></div><p class="hint">Import shows peak / off-peak. Values are worked out with the rates in force at the time, from Energy tariffs.</p></section>`;
  }
  return o;
}
/* ---------- solar feed: solar-daily.json, written each morning by the balance-feed GitHub job (solar cloud, read-only) ---------- */
const SOL_VIEWS = { day: 'Day', week: 'Week', month: 'Month', year: 'Year' };
const solN = v => v == null || v === '' || isNaN(v) ? null : Number(v);
const kwh1 = v => v == null ? '—' : `${(v >= 100 ? Math.round(v * 10) / 10 : Math.round(v * 100) / 100).toLocaleString('en-GB', { minimumFractionDigits: v >= 100 ? 1 : 2 })} kWh`; // 2 decimals like the solar app
const tmin = t => { if (!t) return null; const [a, b] = String(t).split(':').map(Number); return a * 60 + (b || 0); };
function inOff(m, e) { // is minute m inside an off-peak window?
  const w = [[tmin(e.offStart), tmin(e.offEnd)], [tmin(e.offStart2), tmin(e.offEnd2)]].filter(x => x[0] != null && x[1] != null);
  return w.some(([a, b]) => a <= b ? m >= a && m < b : m >= a || m < b);
}
// Free electricity: one-off times when the supplier charges nothing for grid import, typed in by hand and kept in
// home.energy.perks [{id, date, start, end}]. An end at or before the start means it ran past midnight;
// 23:59 counts as midnight.
const dayMin = iso => { const [y, m, d] = iso.split('-').map(Number); return Date.UTC(y, m - 1, d) / 6e4; };
const perkSpan = p => { const a = tmin(p.start), b = tmin(p.end) === 1439 ? 1440 : tmin(p.end); return [dayMin(p.date) + a, dayMin(p.date) + b + (b <= a ? 1440 : 0)]; };
const perksOn = (ds, perks) => { const a = dayMin(ds); return (perks || []).filter(p => p && p.date && p.start && p.end).map(perkSpan).filter(([x, y]) => x < a + 1440 && y > a).map(([x, y]) => [x - a, y - a]); };
const freeShare = (m, len, spans) => Math.min(1, sum(spans, ([x, y]) => Math.max(0, Math.min(y, m + len) - Math.max(x, m))) / len); // how much of the len minutes from m was free
// the day's import as [minute, minutes long, kWh]: the smart meter's half hours, else the 20-minute power curve scaled to the day's import
function impSlots(d, mt) {
  if (mt.elec) return mt.elec.hh.map(([m, v]) => [m, 30, v]);
  const c = (d.curve || {}).grid || []; if (d.imp == null || c.length < 2) return null;
  const l = c.map(([m, w], i) => { const dt = Math.min(60, Math.max(1, ((c[i + 1] || [m + 20])[0]) - m)); return [m, dt, Math.max(0, w) * dt]; }), tot = sum(l, x => x[2]);
  return l.map(([m, dt, e]) => [m, dt, tot ? e / tot * d.imp : 0]);
}
function freeUse(slots, spans, en) { // kWh imported free, by the rate it would have been charged at
  const o = { off: 0, peak: 0 };
  for (const [m, len, v] of slots) o[inOff(m, en.elec) ? 'off' : 'peak'] += v * freeShare(m, len, spans);
  return o;
}
// one day's figures: the solar app's own daily figures (rec.app), or the meter-only ones saved before 13 Dec 2026.
// Grid import is split into peak and off-peak with the meter's 20-minute power curve; prices are the tariff in force that day.
function solDay(ds, rec, en) {
  const a = rec.app || null, n = (o, k) => solN((o || {})[k]), sumN = (...v) => v.every(x => x == null) ? null : v.reduce((s, x) => s + (x || 0), 0);
  const d = { ds, app: a, curve: rec.curve };
  if (a) {
    Object.assign(d, { gen: n(a, 'total_solar_generation'), bat: n(a, 'total_generation'), roof: n(a, 'third_party_solar'),
      imp: n(a, 'grid_imported'), gridHome: n(a, 'grid_to_home'), gridBat: n(a, 'grid_to_storage'),
      expSol: n(a, 'solar_to_grid'), expBat: n(a, 'storage_to_grid'), home: n(a, 'home_usage'),
      solHome: n(a, 'solar_to_home'), batHome: n(a, 'storage_to_home'), chg: n(a, 'storage_charged_energy'), dis: n(a, 'storage_discharged_energy') });
    d.exp = sumN(d.expSol, d.expBat);
  } else { const m = Object.values(rec).find(x => x && typeof x === 'object' && 'meter_import' in x); Object.assign(d, { gen: null, imp: n(m, 'meter_import'), exp: n(m, 'meter_export') }); }
  // peak / off-peak: from the smart meter's half hours when Bright has the whole day; otherwise the share of the day's
  // grid power (solar system's meter, every 20 minutes) that fell in the off-peak hours
  d.off = null; d.est = false; d.meter = false; const c = (rec.curve || {}).grid || [], mt = meterDay(ds, en), hours = en.elec.offStart || en.elec.offStart2;
  if (mt.elec) { d.imp = mt.elec.tot; d.off = hours ? mt.elec.off : 0; d.meter = true; }
  else if (d.imp != null && c.length > 1 && hours) {
    let tot = 0, o = 0;
    c.forEach(([m, w], i) => { if (w <= 0) return; const dt = Math.min(60, Math.max(1, ((c[i + 1] || [m + 20])[0]) - m)); tot += w * dt; if (inOff(m, en.elec)) o += w * dt; });
    d.off = tot ? d.imp * o / tot : 0;
  } else if (d.imp != null) { d.off = Math.min(d.imp, d.gridBat || 0); d.est = true; } // no curve: the battery's grid top-up counts as off-peak
  d.peak = d.imp == null ? null : Math.max(0, d.imp - (d.off || 0));
  const spans = perksOn(ds, en.perks), slots = spans.length && d.imp != null ? impSlots(d, mt) : null;
  d.free = d.imp == null ? null : 0; let fo = 0, fp = 0;
  if (slots) { const u = freeUse(slots, spans, en); fo = Math.min(d.off || 0, u.off); fp = Math.min(d.peak, u.peak); d.off -= fo; d.peak -= fp; d.free = fo + fp; }
  d.expMeter = false;
  if (mt.exp) { // the meter's own export for a complete day; the app's battery / solar split is kept, scaled to match it
    if (d.exp > 0) { const f = mt.exp.tot / d.exp; if (d.expSol != null) d.expSol *= f; if (d.expBat != null) d.expBat *= f; }
    d.exp = mt.exp.tot; d.expMeter = true;
  }
  const pk = rateAt(en, 'elec', 'peak', ds), op = rateAt(en, 'elec', 'offpeak', ds) ?? pk, ex = rateAt(en, 'exp', 'rate', ds), sc = rateAt(en, 'elec', 'standing', ds);
  d.gas = d.gasCost = d.gasStd = null; d.gasHh = null;
  if (mt.gas) { const gu = rateAt(en, 'gas', 'unit', ds), gs = rateAt(en, 'gas', 'standing', ds);
    Object.assign(d, { gas: mt.gas.tot, gasHh: mt.gas.hh, gasCost: gu != null ? mt.gas.tot * gu / 100 : null, gasStd: gs != null ? gs / 100 : null }); }
  // what the solar and battery saved: home use they covered (at the peak rate) + export - the battery's grid charge (off-peak rate)
  d.avoid = d.solHome != null && d.batHome != null && pk != null ? (d.solHome + d.batHome) * pk / 100 : null;
  // (free electricity isn't timed separately for the battery, so it gets the same share of it as the whole day's import)
  d.freeSave = pk != null && op != null ? (fo * op + fp * pk) / 100 : null;
  d.chgCost = d.gridBat != null && op != null ? d.gridBat * (d.imp > 0 ? 1 - Math.min(1, d.free / d.imp) : 1) * op / 100 : null;
  d.gain = d.avoid != null && d.chgCost != null ? d.avoid + (d.exp != null && ex != null ? d.exp * ex / 100 : 0) - d.chgCost : null;
  d.offSave = d.off != null && pk != null && op != null ? d.off * (pk - op) / 100 : null;
  return Object.assign(d, { peakCost: d.peak != null && pk != null ? d.peak * pk / 100 : null, offCost: d.off != null && op != null ? d.off * op / 100 : null,
    standing: sc != null ? sc / 100 : null, earned: d.exp != null && ex != null ? d.exp * ex / 100 : null });
}
// one day from meter-daily.json: only a meter whose readings for the whole day are in (gas often arrives a day late)
function meterDay(ds, en) {
  const r = ((S.meter || {}).days || {})[ds], o = {}; if (!r) return o;
  const hh = k => (Array.isArray(r[k]) ? r[k] : []).filter(x => Array.isArray(x) && x.length === 2 && isFinite(x[0]) && isFinite(x[1]) && x[1] >= 0);
  for (const k of ['elec', 'gas', 'exp']) { const v = hh(k); if (!v.length || !(r.done || {})[k]) continue;
    o[k] = { tot: sum(v, x => x[1]), hh: v, off: k === 'elec' ? sum(v.filter(([m]) => inOff(m, en.elec)), x => x[1]) : null }; }
  return o;
}
// Car charging, worked out from the same figures (no car sign-in needed). The battery's grid top-up is measured separately by the
// solar app, so it is never counted here. A car shows as the meter reading over CAR_W for two or more 20-minute readings (the battery
// alone peaks around 2.7 kW); its kWh is then the grid power the home used, less what the home uses on nearby days with no car.
const CAR_W = 4500, CAR_HOME = 2.5;
const carSlots = rec => (((rec || {}).curve || {}).grid || []).filter(([, w]) => w > CAR_W);
function carBase(all, days, ds) { // the home's usual grid use: the middle value of the 14 nearest days with no car charging
  const near = days.filter(d => { const r = all[d] || {}; return r.app && solN(r.app.grid_to_home) != null && ((r.curve || {}).grid || []).length > 60 && !carSlots(r).length; })
    .sort((a, b) => Math.abs(parseISO(a) - parseISO(ds)) - Math.abs(parseISO(b) - parseISO(ds))).slice(0, 14).map(d => solN(all[d].app.grid_to_home)).sort((a, b) => a - b);
  return near.length >= 3 ? near[Math.floor(near.length / 2)] : CAR_HOME;
}
function addCar(d, all, days, en) {
  d.car = d.carCost = d.carPeak = null;
  if (d.gridHome == null || !((d.curve || {}).grid || []).length) return d; // can't tell
  d.car = d.carCost = d.carPeak = 0;
  const s = carSlots(d); if (s.length < 2) return d;
  const car = Math.max(0, d.gridHome - carBase(all, days, d.ds)); if (car < 1) return d;
  const pk = rateAt(en, 'elec', 'peak', d.ds), op = rateAt(en, 'elec', 'offpeak', d.ds) ?? pk, hours = en.elec.offStart || en.elec.offStart2;
  const spans = perksOn(d.ds, en.perks), w = sum(s, x => x[1]), paid = ([m, v]) => v * (1 - freeShare(m, 20, spans)) / w;
  const cheap = hours ? sum(s.filter(([m]) => inOff(m, en.elec)), paid) : 0;
  d.car = car; d.carPeak = car * Math.max(0, sum(s, paid) - cheap);
  d.carCost = pk != null ? (car * cheap * op + d.carPeak * pk) / 100 : null;
  return d;
}
// Gas, from the smart meter via Bright: kWh and cost at the gas tariff in force each day (unit rate + standing charge)
function gasHtml(list, t, view) {
  if (!S.meter) return '';
  const known = list.filter(d => d.gas != null), when = { day: 'this day', week: 'this week', month: 'this month', year: 'this year' }[view];
  const head = r => `<section class="panel gas-sec" aria-labelledby="gas-h"><div class="panel-h"><h3 id="gas-h">Gas</h3><span class="right">${feedChips('gas') || 'Smart meter'}</span></div>${r}</section>`;
  if (!known.length) return head(`<div class="empty">No gas readings for ${when} yet. Bright usually has them a day or two later.</div>`);
  const tot = t.gasCost != null || t.gasStd != null ? (t.gasCost || 0) + (t.gasStd || 0) : null;
  let o = `<div class="car-top"><span class="val">${tot != null ? esc(money(tot)) : '—'}</span><span class="muted">${esc(kwh1(t.gas))}${t.gasCost != null ? ` · ${esc(money(t.gasCost))} used` : ''}${t.gasStd != null ? ` + ${esc(money(t.gasStd))} standing` : ''}${view !== 'day' && known.length ? ` · ${esc(kwh1(t.gas / known.length))} a day on average` : ''}</span></div>`;
  if (view === 'day') { // the day hour by hour
    const hr = Array(24).fill(0); (known[0].gasHh || []).forEach(([m, v]) => { hr[Math.min(23, Math.floor(m / 60))] += v; });
    const mx = Math.max(0.05, ...hr);
    o += `<div class="gas-bars" role="img" aria-label="Gas used each hour">${hr.map((v, h) => `<span title="${String(h).padStart(2, '0')}:00–${String(h + 1).padStart(2, '0')}:00: ${esc(kwh1(v))}"><i style="height:${(v / mx * 100).toFixed(1)}%"></i></span>`).join('')}</div>
      <div class="gas-ax"><span>00</span><span>06</span><span>12</span><span>18</span><span>24</span></div>`;
  } else {
    const each = view === 'year' ? [...new Set(known.map(d => d.ds.slice(0, 7)))].map(m => Object.assign(solTotal(known.filter(d => d.ds.startsWith(m))), { lab: fmtDate(m + '-01', { month: 'long' }), go: ['month', m + '-01'] }))
      : known.map(d => Object.assign({}, d, { lab: fmtDate(d.ds, { weekday: 'short', day: 'numeric', month: 'short' }), go: ['day', d.ds] }));
    o += `<div class="tbl-wrap"><table class="hist"><thead><tr><th>${view === 'year' ? 'Month' : 'Day'}</th><th class="num">kWh</th><th class="num">Cost</th></tr></thead><tbody>${each.slice().reverse().map(x => `<tr><td class="nowrap"><button type="button" class="link-btn" data-act="sol-open" data-w="${x.go[0]}" data-v="${esc(x.go[1])}">${esc(x.lab)}</button></td><td class="num">${esc(x.gas.toFixed(1))}</td><td class="num">${x.gasCost != null || x.gasStd != null ? esc(money((x.gasCost || 0) + (x.gasStd || 0))) : '—'}</td></tr>`).join('')}</tbody></table></div>`;
  }
  const en = enDoc().energy;
  return head(o + `<p class="hint">${en.gas.unit == null ? 'Add your gas unit rate and standing charge in Energy tariffs for the cost. ' : ''}Half-hourly readings from your gas smart meter, through Bright.${known.length < list.length ? ' Days whose gas readings aren\'t all in yet are left out.' : ''}</p>`);
}
// more than this at the peak rate in a day (averaged over the period) is flagged: a normal day here is well under 1 kWh,
// so it means something big, like the car or battery charging, ran in peak hours
const SOL_PEAK_HIGH = 2;
function homeBar(t) { // where the home's electricity came from, as one bar
  const parts = [['Grid', t.gridHome, 'hb-g'], ['Battery', t.batHome, 'hb-b'], ['Solar', t.solHome, 'hb-s']].filter(x => x[1] != null), tot = sum(parts, x => x[1]);
  if (t.home == null || !tot) return '';
  const p = v => Math.round(v / tot * 100);
  return `<section class="panel home-use" aria-labelledby="hu-h"><div class="panel-h"><h3 id="hu-h">Home used</h3><span class="right"><b>${esc(kwh1(t.home))}</b></span></div>
    <div class="hb" role="img" aria-label="${esc(parts.map(([l, v]) => `${l} ${p(v)}%`).join(', '))}">${parts.filter(x => x[1] > 0).map(([, v, c]) => `<span class="${c}" style="flex:${v.toFixed(3)} 1 0"></span>`).join('')}</div>
    <div class="hb-k">${parts.map(([l, v, c]) => `<span><i class="${c}"></i><b>${p(v)}%</b> ${l} <small>${esc(kwh1(v))}</small></span>`).join('')}</div></section>`;
}
function lastCar(all, days, before, en) { // the nearest earlier day with a car charge
  for (let i = days.length - 1; i >= 0; i--) { if (days[i] >= before || carSlots(all[days[i]]).length < 2) continue; const d = addCar(solDay(days[i], all[days[i]], en), all, days, en); if (d.car > 0) return d; }
  return null;
}
function carHtml(list, t, view, last) {
  const known = list.filter(d => d.car != null), on = known.filter(d => d.car > 0); if (!known.length) return '';
  const when = { day: 'on this day', week: 'this week', month: 'this month', year: 'this year' }[view];
  const each = view === 'year' ? [...new Set(on.map(d => d.ds.slice(0, 7)))].map(m => { const x = solTotal(on.filter(d => d.ds.startsWith(m))); return Object.assign(x, { lab: fmtDate(m + '-01', { month: 'long' }), go: ['month', m + '-01'] }); })
    : on.map(d => Object.assign({}, d, { lab: fmtDate(d.ds, { weekday: 'short', day: 'numeric', month: 'short' }), go: ['day', d.ds] }));
  const peak = x => x.carPeak > 0.05 ? `<span class="chip warn">${esc(kwh1(x.carPeak))} at peak rate</span>` : '';
  return `<section class="panel car-sec" aria-labelledby="car-h"><div class="panel-h"><h3 id="car-h">Car charging</h3><span class="right">Estimate</span></div>
    ${on.length ? `<div class="car-top"><span class="val">${t.carCost != null ? esc(money(t.carCost)) : '—'}</span><span class="muted">${esc(kwh1(t.car))}${t.carCost != null ? ` · ${(t.carCost / t.car * 100).toFixed(1)}p a kWh on average` : ''}${view === 'day' ? '' : ` · charged on ${on.length} day${on.length === 1 ? '' : 's'}`}</span>${peak(t)}</div>
      ${view === 'day' ? '' : `<div class="tbl-wrap"><table class="hist"><thead><tr><th>${view === 'year' ? 'Month' : 'Day'}</th><th class="num">kWh</th><th class="num">Cost</th><th></th></tr></thead><tbody>${each.slice().reverse().map(x => `<tr><td class="nowrap"><button type="button" class="link-btn" data-act="sol-open" data-w="${x.go[0]}" data-v="${esc(x.go[1])}">${esc(x.lab)}</button></td><td class="num">${esc(x.car.toFixed(1))}</td><td class="num">${x.carCost != null ? esc(money(x.carCost)) : '—'}</td><td>${peak(x)}</td></tr>`).join('')}</tbody></table></div>`}`
    : `<div class="empty">No car charging ${when}.${last ? `<br>Last charged <button type="button" class="link-btn" data-act="sol-open" data-w="day" data-v="${esc(last.ds)}">${esc(fmtDate(last.ds, { weekday: 'long', day: 'numeric', month: 'long' }))}</button>: ${esc(last.car.toFixed(1))} kWh${last.carCost != null ? `, ${esc(money(last.carCost))}` : ''}.` : ''}</div>`}
    <p class="hint">Grid power only, and already included in the electricity cost above. The battery's overnight charge is measured separately, so it isn't counted here. Other heavy use while the car charges would be counted as car.${known.length < list.length ? ' Some days have no 20-minute readings, so they are left out.' : ''}</p></section>`;
}
const SOL_SUM = ['gen', 'bat', 'roof', 'imp', 'exp', 'expSol', 'expBat', 'peak', 'off', 'free', 'freeSave', 'gridHome', 'gridBat', 'chg', 'dis', 'home', 'solHome', 'batHome', 'peakCost', 'offCost', 'standing', 'earned', 'avoid', 'chgCost', 'gain', 'offSave', 'car', 'carCost', 'carPeak', 'gas', 'gasCost', 'gasStd'];
function solTotal(list) {
  const t = { days: list.length, est: list.some(d => d.est), meter: list.filter(d => d.meter).length, expMeter: list.filter(d => d.expMeter).length, gainDays: list.filter(d => d.gain != null).length };
  for (const k of SOL_SUM) { const v = list.filter(d => d[k] != null); t[k] = v.length ? sum(v, d => d[k]) : null; }
  t.net = [t.peakCost, t.offCost, t.standing].some(v => v != null) ? (t.peakCost || 0) + (t.offCost || 0) + (t.standing || 0) - (t.earned || 0) : null;
  return t;
}
function solRange(view, at) { // [first day, last day, title, previous anchor, next anchor]
  const d = parseISO(at);
  if (view === 'day') return [at, at, fmtDate(at, { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }), isoOf(new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1)), isoOf(new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1))];
  if (view === 'week') { const s0 = new Date(d.getFullYear(), d.getMonth(), d.getDate() - (d.getDay() + 6) % 7), e0 = new Date(s0.getFullYear(), s0.getMonth(), s0.getDate() + 6);
    return [isoOf(s0), isoOf(e0), `${fmtDate(isoOf(s0), { day: 'numeric', month: 'short' })} – ${fmtDate(isoOf(e0), { day: 'numeric', month: 'short', year: 'numeric' })}`, isoOf(new Date(s0.getFullYear(), s0.getMonth(), s0.getDate() - 7)), isoOf(new Date(s0.getFullYear(), s0.getMonth(), s0.getDate() + 7))]; }
  if (view === 'month') { const s0 = new Date(d.getFullYear(), d.getMonth(), 1), e0 = new Date(d.getFullYear(), d.getMonth() + 1, 0);
    return [isoOf(s0), isoOf(e0), s0.toLocaleDateString('en-GB', { month: 'long', year: 'numeric' }), isoOf(new Date(d.getFullYear(), d.getMonth() - 1, 1)), isoOf(new Date(d.getFullYear(), d.getMonth() + 1, 1))]; }
  return [`${d.getFullYear()}-01-01`, `${d.getFullYear()}-12-31`, String(d.getFullYear()), `${d.getFullYear() - 1}-01-01`, `${d.getFullYear() + 1}-01-01`];
}
// the chart matches the summary: per bucket a solar bar (battery-system panels + roof panels), an import bar (off-peak + peak) and an export bar
// in the day view the car's share of each hour's import has its own colour, so peak and off-peak are drawn without it (offX, peakX)
const solBars = (car, free) => [
  ['gen', 'Solar', [['bat', `${LBL('solar')} panels`, 'sc-gen'], ['roof', LBL('roof'), 'sc-gen2']]],
  ['imp', 'Imported', [...(car ? [['off', 'Off-peak', 'sc-imp2', 'offX'], ['peak', 'Peak', 'sc-imp', 'peakX']] : [['off', 'Off-peak', 'sc-imp2'], ['peak', 'Peak', 'sc-imp']]),
    ...(free ? [['free', 'Free', 'sc-free', car ? 'freeX' : 'free']] : []), ...(car ? [['car', 'Car', 'sc-car']] : [])]],
  ['exp', 'Exported', [['exp', 'Exported', 'sc-exp']]]];
// the key's items switch their part of the bars on and off (remembered on this device)
const SOL_HIDE_KEY = 'household-finances-sol-hide';
let solHide = new Set(); try { solHide = new Set(JSON.parse(localStorage.getItem(SOL_HIDE_KEY) || '[]')); } catch {}
function solToggle(keys) {
  const all = keys.every(k => solHide.has(k)); keys.forEach(k => all ? solHide.delete(k) : solHide.add(k));
  try { localStorage.setItem(SOL_HIDE_KEY, JSON.stringify([...solHide])); } catch {}
}
// the money beside a bar's kWh in its tooltip: import costs at the peak / off-peak rates, export earns at the export rate.
// The figures come from solDay, which uses the rates in force on each day, so a tariff change is priced correctly.
const SOL_MONEY = { imp: ['peakCost', 'offCost'], peak: ['peakCost'], off: ['offCost'], exp: ['earned'] };
function solCostTip(b, k) {
  const ks = SOL_MONEY[k]; if (!ks) return '';
  const v = ks.map(x => b[x]).filter(x => x != null); if (!v.length) return '';
  const m = v.reduce((s, x) => s + x, 0);
  return k === 'exp' ? ` · earned ${money(m)}` : ` · ${money(m)}`;
}
function solChart(buckets, unitLabel, opt = {}) {
  const segs = (b, [k, , parts]) => {
    const shown = parts.filter(([p]) => !solHide.has(p)); if (!shown.length) return [];
    const v = shown.map(([p, , cls, draw]) => [b[draw || p] || 0, cls]);
    return v.some(x => x[0] > 0) || shown.length < parts.length ? v : [[b[k] || 0, parts[0][2]]];
  };
  const max = Math.max(0.1, ...buckets.flatMap(b => solBars(opt.car, opt.free).map(g => segs(b, g).reduce((s, x) => s + x[0], 0))));
  const step = [0.5, 1, 2, 5, 10, 20, 50, 100, 200, 500, 1000].find(x => max / x <= 4) || 2000, top = Math.ceil(max / step) * step;
  const W = 720, H = 220, L = 40, B = 24, T = 8, pw = W - L - 8, ph = H - B - T, bw = pw / buckets.length, gap = 2;
  const barW = Math.max(2, Math.min(14, (bw - 6) / 3 - gap)), y = v => T + ph - v / top * ph;
  const stack = (x, parts) => { // segments from the baseline up, a 2px gap between them, the top one rounded
    let base = 0, out = ''; const live = parts.filter(p => p[0] > 0);
    live.forEach(([v, cls], i) => {
      const yb = y(base) - (i ? gap : 0); base += v;
      const yt = Math.min(y(base), yb - 1); // at least 1px, so a small part still shows
      if (i < live.length - 1) { out += `<rect class="${cls}" x="${x}" y="${yt}" width="${barW}" height="${yb - yt}"/>`; return; }
      const r = Math.min(4, barW / 2, yb - yt);
      out += `<path class="${cls}" d="M${x},${yb}V${yt + r}Q${x},${yt} ${x + r},${yt}H${x + barW - r}Q${x + barW},${yt} ${x + barW},${yt + r}V${yb}Z"/>`;
    });
    return out;
  };
  let g = '';
  for (let v = 0; v <= top + 1e-9; v += step) g += `<line class="sc-grid" x1="${L}" x2="${W - 8}" y1="${y(v)}" y2="${y(v)}"/><text class="sc-ax" x="${L - 6}" y="${y(v) + 4}" text-anchor="end">${+v.toFixed(1)}</text>`;
  const every = Math.ceil(buckets.length / 12);
  buckets.forEach((b, i) => {
    const x0 = L + i * bw, gx = x0 + (bw - (3 * barW + 2 * gap)) / 2;
    solBars(opt.car, opt.free).forEach((grp, j) => { g += stack(gx + j * (barW + gap), segs(b, grp)); });
    if (i % every === 0) g += `<text class="sc-ax" x="${x0 + bw / 2}" y="${H - 6}" text-anchor="middle">${esc(b.lab)}</text>`;
    const tip = `${b.tip}\n` + solBars(false, opt.free).map(([k, l, parts]) => `${l}: ${kwh1(b[k])}${b[k] != null ? solCostTip(b, k) : ''}${parts.length > 1 && b[k] != null ? ` (${parts.map(([p, pl]) => `${pl} ${kwh1(b[p])}${solCostTip(b, p)}`).join(', ')})` : ''}`).join('\n') + (b.tip2 || '');
    g += `<rect class="sc-hit" x="${x0}" y="${T}" width="${bw}" height="${ph}" data-tip="${esc(tip)}" aria-label="${esc(tip.replace(/\n/g, ', '))}"/>`;
  });
  const na = k => opt.noGen && (k === 'bat' || k === 'roof');
  const key = (k, cls, l) => na(k) ? `<span class="sc-btn na" title="${esc(LBL('solar'))} gives solar for the whole day only, not by the hour"><i class="sc-key ${cls}"></i>${esc(l)}</span>`
    : `<button type="button" class="sc-btn${solHide.has(k) ? ' off' : ''}" data-act="sol-key" data-k="${k}" aria-pressed="${!solHide.has(k)}" title="${solHide.has(k) ? 'Show' : 'Hide'} ${esc(l)}"><i class="sc-key ${cls}"></i>${esc(l)}</button>`;
  const grp = (l, ks) => ks.every(na) ? `<b>${l}</b>` : `<button type="button" class="sc-btn sc-gl${ks.every(k => solHide.has(k)) ? ' off' : ''}" data-act="sol-key" data-k="${ks.join(',')}" title="Show or hide all ${l.toLowerCase()}"><b>${l}</b></button>`;
  return `<figure class="sol-chart"><div class="sc-legend"><span class="sc-lg">${grp('Solar', ['bat', 'roof'])}${key('bat', 'sc-gen', LBL('solar'))}${key('roof', 'sc-gen2', LBL('roof'))}</span>
      <span class="sc-lg">${grp('Imported', ['off', 'peak', ...(opt.free ? ['free'] : []), ...(opt.car ? ['car'] : [])])}${key('off', 'sc-imp2', 'Off-peak')}${key('peak', 'sc-imp', 'Peak')}${opt.free ? key('free', 'sc-free', 'Free') : ''}${opt.car ? key('car', 'sc-car', 'Car') : ''}</span>${key('exp', 'sc-exp', 'Exported')}<span class="muted">${esc(unitLabel)}</span></div>
    <svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Solar generated, grid imported and exported">${g}</svg></figure>`;
}
// all of the app's figures, a row a day, with the peak / off-peak split and the cost; folded away by default
function solRawHtml(list, cols) {
  const keys = Object.keys(cols || {});
  if (!keys.length) keys.push('home_usage', 'grid_imported', 'total_solar_generation');
  const lab = k => String((cols || {})[k] || k).replace(/\s*\(kWh\)\s*$/, '');
  const c = v => v == null ? '<span class="muted">—</span>' : (Math.round(v * 100) / 100).toLocaleString('en-GB', { minimumFractionDigits: 2 });
  const tot = k => { const v = list.filter(d => d.app && d.app[k] != null); return v.length ? sum(v, d => d.app[k]) : null; }, t = solTotal(list);
  const rows = list.slice().reverse().map(d => `<tr><td class="nowrap"><button class="link-btn" data-act="sol-open" data-v="${esc(d.ds)}" data-w="day">${esc(fmtDate(d.ds, { weekday: 'short', day: 'numeric', month: 'short', year: '2-digit' }))}</button></td>
      ${keys.map(k => `<td class="num">${c(d.app ? solN(d.app[k]) : null)}</td>`).join('')}<td class="num">${c(d.off)}</td><td class="num">${c(d.peak)}</td>${t.free > 0 ? `<td class="num">${c(d.free)}</td>` : ''}<td class="num">${d.net != null ? esc(money(d.net)) : '—'}</td></tr>`).join('');
  return `<section class="panel${collCls('sol-raw')}"><div class="panel-h">${collH('sol-raw', 'All the figures', `${list.length} day${list.length === 1 ? '' : 's'}, as in the ${LBL('solar')} app`)}</div><div class="coll-body">
    <div class="tbl-wrap"><table class="hist sol-t sol-raw"><thead><tr><th>Day</th>${keys.map(k => `<th class="num">${esc(lab(k))}</th>`).join('')}<th class="num">Off-peak import</th><th class="num">Peak import</th>${t.free > 0 ? '<th class="num">Free import</th>' : ''}<th class="num">Cost</th></tr></thead>
    <tbody>${rows}</tbody><tfoot><tr><th>Total</th>${keys.map(k => `<td class="num"><b>${c(tot(k))}</b></td>`).join('')}<td class="num"><b>${c(t.off)}</b></td><td class="num"><b>${c(t.peak)}</b></td>${t.free > 0 ? `<td class="num"><b>${c(t.free)}</b></td>` : ''}<td class="num"><b>${t.net != null ? esc(money(t.net)) : '—'}</b></td></tr></tfoot></table></div>
    <p class="hint">kWh, exactly as the ${esc(LBL('solar'))} app's Energy details export (carbon in kg). Off-peak and peak import are split using the smart meter's 20-minute readings and your off-peak hours; cost is the estimate described above.</p></div></section>`;
}
// Paid back so far, against the cost typed in "Your system". A date only once there are 12 months of readings: a part year would
// be mostly winter or mostly summer. all = every day's solDay, oldest first.
function solPayback(all, cost) {
  const l = all.filter(d => d.gain != null); if (!l.length) return null;
  const total = sum(l, d => d.gain), first = l[0].ds, last = l[l.length - 1].ds, o = { total, first, last, days: l.length, ready: addDays(first, 365) };
  if (!(cost > 0)) return o;
  o.pct = Math.max(0, total / cost * 100);
  if (total >= cost) { let s = 0; o.done = l.find(d => (s += d.gain) >= cost).ds; return o; }
  const yr = l.filter(d => d.ds > addDays(last, -365));
  if (last >= addDays(first, 364) && yr.length >= 300) { const rate = sum(yr, d => d.gain) / yr.length; o.year = rate * 365; if (rate > 0) o.date = addDays(last, Math.ceil((cost - total) / rate)); }
  return o;
}
function gainHtml(t, title, all) {
  const cost = Number(((solDoc().solar.system || {}).pay || {}).cost) || 0, p = solPayback(all, cost); if (!p) return '';
  const m = v => esc(v < 0 ? '−' + money(-v) : money(v)), line = (l, k, v, cls) => `<div class="kl ${cls || ''}"><dt>${l}</dt><dd>${k == null ? '' : esc(kwh1(k))}</dd><dd>${v}</dd></div>`;
  const pay = !cost ? `<button type="button" class="link-btn" data-act="sol-cost">Add what the system cost</button> to see how much of it is paid back.`
    : p.done ? `<b>Paid back</b> on ${esc(fmtDate(p.done))}.`
    : `<b>${p.pct.toFixed(1)}%</b> of ${esc(money(cost, true))} paid back, <b>${esc(money(Math.max(0, cost - p.total), true))}</b> to go. ${p.date ? `At the last 12 months' rate (${esc(money(p.year, true))} a year) the rest is paid back around <b>${esc(fmtDate(p.date, { month: 'long', year: 'numeric' }))}</b>.` : `A payback date appears once there are 12 months of readings (from ${esc(fmtDate(p.ready))}), so it isn't based on winter or summer alone.`}`;
  return `<section class="panel gain-sec" aria-labelledby="gain-h"><div class="panel-h"><h3 id="gain-h">Saved by solar and battery</h3><span class="right">Estimate</span></div>
    <div class="gain-g"><div><span class="muted">${esc(title)}</span><span class="val ${t.gain == null ? '' : t.gain < 0 ? 'neg' : 'pos'}">${t.gain == null ? '—' : m(t.gain)}</span>
      ${t.gain == null ? '<p class="hint">No figures for this period, or your rates are missing.</p>' : `<dl class="kls">${line('Used at home', (t.solHome || 0) + (t.batHome || 0), m(t.avoid || 0))}${line('Exported', t.exp, m(t.earned || 0))}${line('Charging the battery', t.gridBat, m(-(t.chgCost || 0)))}</dl>`}</div>
      <div><span class="muted">Since ${esc(fmtDate(p.first))}</span><span class="val ${p.total < 0 ? 'neg' : 'pos'}">${m(p.total)}</span><p class="hint">${m(p.total / p.days)} a day over ${p.days} days.</p>
      ${cost ? `<div class="progress" role="progressbar" aria-label="Paid back" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${Math.min(100, p.pct).toFixed(1)}"><span style="width:${Math.min(100, p.pct).toFixed(1)}%"></span></div>` : ''}<p class="gain-pay">${pay}</p></div></div>
    <p class="hint">Power you used at home from solar and the battery, priced at the peak rate, plus export, less the battery's grid charge at the off-peak rate. If some of that power was used in off-peak hours, the real saving is a little lower.</p></section>`;
}
function solarFeedHtml() {
  const f = S.solarFeed, en = enDoc().energy, days = Object.keys(f.days || {}).sort();
  if (!days.length) return '<div class="empty">The daily job is set up but hasn\'t saved any days yet. It runs each morning.</div>';
  const view = SOL_VIEWS[S.solView] ? S.solView : 'day';
  const at = S.solAt && S.solAt <= days[days.length - 1] ? S.solAt : days[days.length - 1];
  const [from, to, title, prev, next] = solRange(view, at);
  const list = days.filter(d => d >= from && d <= to).map(d => addCar(solDay(d, f.days[d], en), f.days, days, en)), t = solTotal(list);
  let o = `<div class="sol-bar1"><div class="sav-filter" role="group" aria-label="Period">${Object.entries(SOL_VIEWS).map(([k, l]) => `<button class="sf${k === view ? ' on' : ''}" data-act="sol-view" data-v="${k}" aria-pressed="${k === view}">${l}</button>`).join('')}</div>
    <div class="sol-nav"><button class="icon-btn" data-act="sol-at" data-v="${prev}" ${prev < days[0] ? 'disabled' : ''} aria-label="Previous" title="Previous">${DR_PREV}</button><b>${esc(title)}</b><button class="icon-btn" data-act="sol-at" data-v="${next}" ${next > days[days.length - 1] ? 'disabled' : ''} aria-label="Next" title="Next">${DR_NEXT}</button></div></div>`;
  if (!list.length) return o + '<div class="empty">No solar data for this period.</div>';
  const pc = (a, b) => a != null && b ? Math.round(a / b * 100) : null, k1 = v => esc(kwh1(v));
  // 1) the summary: cost first, then a line for each part with its figures lined up on the right
  const n2 = v => v == null ? '—' : esc(kwh1(v).replace(' kWh', '')), gbp = v => v == null ? '—' : esc(money(v));
  const row = (l, v, o2 = {}) => `<div class="kl${o2.cls ? ' ' + o2.cls : ''}"${o2.tip ? ` title="${esc(o2.tip)}"` : ''}><dt>${esc(l)}</dt><dd>${v}</dd>${o2.cost != null ? `<dd class="kl-c">${o2.cost}</dd>` : ''}</div>`;
  const rows = (...r) => `<dl class="kls">${r.join('')}</dl>`;
  const hiPeak = t.peak != null && t.peak / t.days > SOL_PEAK_HIGH;
  const hi = hiPeak ? { cls: 'hi', tip: `More than ${SOL_PEAK_HIGH} kWh a day at the peak rate, which is higher than normal here` } : {}, pkL = hiPeak ? 'Peak · high' : 'Peak';
  o += `<section class="kpis kpis-4" aria-label="Solar summary">
    <div class="kpi">${KI('bolt', 'violet')}<span class="lab" title="An estimate from your rates">Electricity cost</span><span class="val">${gbp(t.net)}</span>
      ${rows(row('Off-peak', gbp(t.offCost)), row(pkL, gbp(t.peakCost), hi), row('Standing', gbp(t.standing), { tip: 'Standing charge' }), row('Export', t.earned ? `−${gbp(t.earned)}` : gbp(t.earned), { cls: 'pos' }))}</div>
    <div class="kpi">${KI('down', 'blue')}<span class="lab">Grid imported</span><span class="val">${k1(t.imp)}</span>
      ${rows(row('Off-peak', n2(t.off), { cost: gbp(t.offCost) }), row(pkL, n2(t.peak), Object.assign({ cost: gbp(t.peakCost) }, hi)), t.free > 0 ? row('Free', n2(t.free), { cost: gbp(0), cls: 'pos', tip: 'Imported during free electricity times' }) : '')}${t.est ? '<span class="sub"><span class="chip" title="No 20-minute readings for some days: the battery\'s grid top-up is counted as off-peak, the rest as peak">estimate</span></span>' : ''}</div>
    <div class="kpi">${KI('up', 'good')}<span class="lab">Grid exported</span><span class="val">${k1(t.exp)}</span>
      ${t.expBat != null || t.expSol != null ? rows(row('From battery', n2(t.expBat)), row('From solar', n2(t.expSol))) : ''}</div>
    <div class="kpi">${KI('sun', 'amber')}<span class="lab">Solar generated</span><span class="val">${k1(t.gen)}</span>
      ${t.gen != null ? rows(row(`${LBL('solar')} panels`, n2(t.bat)), row(LBL('roof'), n2(t.roof))) : '<span class="sub">Not in the older readings</span>'}</div>
  </section>`;
  o += gainHtml(t, title, days.map(d => solDay(d, f.days[d], en)));
  // 2) the chart: hours for a day (grid only: the solar system doesn't give solar by the hour), days for a week or month, months for a year
  let buckets, unit;
  if (view === 'day') {
    const d = list[0], gc = (d.curve || {}).grid || [];
    const hr = Array.from({ length: 24 }, (_, i) => ({ lab: String(i).padStart(2, '0'), tip: `${String(i).padStart(2, '0')}:00–${String(i + 1).padStart(2, '0')}:00`, imp: 0, off: 0, peak: 0, free: 0, exp: 0, gen: null })), spans = perksOn(d.ds, en.perks);
    gc.forEach(([m, w], i) => { const dt = Math.min(60, Math.max(1, ((gc[i + 1] || [m + 20])[0]) - m)), e = w * dt / 60000, b = hr[Math.min(23, Math.floor(m / 60))];
      if (e > 0) { const fr = e * freeShare(m, dt, spans); b.imp += e; b.free += fr; b[inOff(m, en.elec) ? 'off' : 'peak'] += e - fr; } else b.exp -= e; });
    // scale the meter's readings to the app's day totals, so the hours add up to the summary
    const si = sum(hr, b => b.imp), se = sum(hr, b => b.exp), fi = si && d.imp != null ? d.imp / si : 1, fe = se && d.exp != null ? d.exp / se : 1;
    // each hour's cost at the rates in force that day (from Energy tariffs and its history)
    const pk = rateAt(en, 'elec', 'peak', d.ds), op = rateAt(en, 'elec', 'offpeak', d.ds) ?? pk, ex = rateAt(en, 'exp', 'rate', d.ds);
    hr.forEach(b => { b.imp *= fi; b.off *= fi; b.peak *= fi; b.free *= fi; b.exp *= fe;
      b.peakCost = pk != null ? b.peak * pk / 100 : null; b.offCost = op != null ? b.off * op / 100 : null; b.earned = ex != null ? b.exp * ex / 100 : null; });
    if (d.car > 0) { // share the day's car kWh over the hours it was charging, in step with the meter
      const cs = carSlots(d), tot = sum(cs, x => x[1]);
      cs.forEach(([m, w]) => { const b = hr[Math.min(23, Math.floor(m / 60))], k = inOff(m, en.elec) ? 'carOff' : 'carPk', c1 = d.car * w / tot, fr = c1 * freeShare(m, 20, spans); b[k] = (b[k] || 0) + c1 - fr; b.carFr = (b.carFr || 0) + fr; });
      hr.forEach(b => { const o1 = Math.min(b.off, b.carOff || 0), p1 = Math.min(b.peak, b.carPk || 0), f1 = Math.min(b.free, b.carFr || 0); b.car = o1 + p1 + f1; b.freeX = b.free - f1; b.offX = b.off - o1; b.peakX = b.peak - p1; if (b.car > 0.005) b.tip2 = `\nCar: about ${kwh1(b.car)} of the import`; });
    }
    buckets = gc.length ? hr : null; unit = 'kWh each hour';
  } else if (view === 'year') {
    buckets = Array.from({ length: 12 }, (_, m) => { const mm = from.slice(0, 4) + '-' + String(m + 1).padStart(2, '0'), x = solTotal(list.filter(d => d.ds.startsWith(mm)));
      return Object.assign(x, { lab: new Date(2000, m, 1).toLocaleDateString('en-GB', { month: 'short' }), tip: new Date(+from.slice(0, 4), m, 1).toLocaleDateString('en-GB', { month: 'long', year: 'numeric' }) }); });
    unit = 'kWh each month';
  } else {
    buckets = []; for (let d = parseISO(from); isoOf(d) <= to; d.setDate(d.getDate() + 1)) { const ds = isoOf(d), x = list.find(z => z.ds === ds) || {};
      buckets.push(Object.assign({}, x, { lab: view === 'week' ? d.toLocaleDateString('en-GB', { weekday: 'short' }) : String(d.getDate()), tip: fmtDate(ds, { weekday: 'short', day: 'numeric', month: 'short' }) })); }
    unit = 'kWh each day';
  }
  if (buckets) o += solChart(buckets, unit, { free: t.free > 0, noGen: view === 'day', car: view === 'day' && list[0].car > 0 });
  if (view === 'day') o += `<p class="hint">Solar isn't shown hour by hour: ${esc(LBL('solar'))} only gives it as a total for the whole day${t.gen != null ? ` (this day <b>${k1(t.gen)}</b>: ${esc(LBL('solar'))} panels ${k1(t.bat)}, ${esc(LBL('roof'))} ${k1(t.roof)})` : ''}. Pick Week or Month to see solar day by day.</p>`;
  o += gasHtml(list, t, view);
  o += carHtml(list, t, view, t.car ? null : lastCar(f.days, days, from, en));
  o += homeBar(t);
  // 3) a few plain-English points
  const notes = [];
  if (t.chg != null || t.dis != null) notes.push(`Battery charged <b>${k1(t.chg)}</b>${t.gridBat != null ? ` (${k1(t.gridBat)} of it from the grid)` : ''} and gave back <b>${k1(t.dis)}</b>${t.expBat ? ` (${k1(t.expBat)} of it exported)` : ''}`);
  if (t.offSave > 0 && t.imp) notes.push(`<b>${Math.round(t.off / t.imp * 100)}%</b> of your grid power was at the off-peak rate: <b>${esc(money(t.offSave))}</b> less than paying the peak rate for it`);
  if (t.free > 0) notes.push(`<b>${k1(t.free)}</b> of your grid power was free${t.freeSave != null ? `, saving <b>${esc(money(t.freeSave))}</b> at your normal rates` : ''}`);
  if (t.net != null && t.gas != null) notes.push(`Electricity and gas together: <b>${esc(money(t.net + (t.gasCost || 0) + (t.gasStd || 0)))}</b>${t.days > 1 ? `, <b>${esc(money((t.net + (t.gasCost || 0) + (t.gasStd || 0)) / t.days))}</b> a day` : ''}`);
  if (t.meter) notes.push(t.meter === t.days ? 'Grid import is from your electricity smart meter (half-hourly, through Bright): the same figures your supplier bills'
    : `Grid import is from your electricity smart meter for <b>${t.meter} of ${t.days} days</b>; the rest from the ${esc(LBL('solar'))} app until Bright has them`);
  if (t.expMeter) notes.push(`Export is from your smart meter${t.expMeter === t.days ? '' : ` for <b>${t.expMeter} of ${t.days} days</b>; the rest from the ${esc(LBL('solar'))} app`}`);
  if (t.days > 1 && t.net != null) notes.push(`Average <b>${esc(money(t.net / t.days))}</b> a day over ${t.days} days`);
  if (en.elec.peak == null || en.exp.rate == null) notes.push(`Add your rates in <a href="#solar" class="link-btn" data-act="go-pick" data-r="solar" data-p="solar" data-k="b:energy" data-c="home-energy">Energy tariffs</a> for the costs`);
  if (!en.elec.offStart && !en.elec.offStart2) notes.push('Add your off-peak hours in Energy tariffs to split import into peak and off-peak');
  if (notes.length) o += `<ul class="en-notes sol-notes">${notes.map(x => `<li>${x}</li>`).join('')}</ul>`;
  o += `<p class="hint">Costs are estimates from your rates in Energy tariffs, including the standing charge and less export earnings. The figures come from the ${esc(LBL('solar'))} app each morning; the battery's own app stays in control of it.</p>`;
  // 4) every figure, folded away
  return o + solRawHtml(list.map(d => Object.assign(d, { net: solTotal([d]).net })), f.columns);
}
// what one free time gave: kWh imported in it, and what that would have cost; null until every day it touches has readings
function perkGot(p, en) {
  const [a, b] = perkSpan(p), last = b > dayMin(p.date) + 1440 ? addDays(p.date, 1) : p.date, o = { kwh: 0, save: 0 };
  for (const ds of p.date === last ? [p.date] : [p.date, last]) {
    const rec = (((S.solarFeed || {}).days) || {})[ds], mt = meterDay(ds, en); if (!rec && !mt.elec) return null;
    const slots = impSlots({ imp: rec && rec.app ? solN(rec.app.grid_imported) : null, curve: (rec || {}).curve }, mt); if (!slots) return null;
    const u = freeUse(slots, perksOn(ds, [p]), en), pk = rateAt(en, 'elec', 'peak', ds), op = rateAt(en, 'elec', 'offpeak', ds) ?? pk;
    o.kwh += u.off + u.peak; o.save = o.save == null || pk == null ? null : o.save + (u.off * op + u.peak * pk) / 100;
  }
  return o;
}
// the free times, oldest first, with ones that touch or overlap joined (a night typed as two halves is one), up to 24 hours long
const perkAt = m => { const d = new Date(m * 6e4).toISOString(); return [d.slice(0, 10), d.slice(11, 16)]; };
function perkList(perks) {
  const out = [];
  for (const p of (perks || []).filter(x => x && x.date && x.start && x.end).sort((x, y) => perkSpan(x)[0] - perkSpan(y)[0])) {
    const [a, b] = perkSpan(p), last = out[out.length - 1];
    if (last && a <= last.b && Math.max(b, last.b) - last.a <= 1440) last.b = Math.max(b, last.b); else out.push({ p, a, b });
  }
  return out.map(({ p, a, b }) => { const [date, start] = perkAt(a); return Object.assign({}, p, { date, start, end: perkAt(b)[1] }); });
}
const PERK_SHOW = 6;
function perksHtml() {
  const en = enDoc().energy, all = perkList(en.perks).reverse(), sup = enSupplier(en, 'elec');
  const now = new Date(), nowM = dayMin(isoOf(now)) + now.getHours() * 60 + now.getMinutes(), got = all.map(p => perkGot(p, en)), known = got.filter(Boolean);
  const tk = sum(known, g => g.kwh), ts = known.length && known.every(g => g.save != null) ? sum(known, g => g.save) : null, n = S.perkAll ? all.length : PERK_SHOW;
  return `<section class="panel perk-sec" aria-labelledby="perk-h"><div class="panel-h"><h3 id="perk-h">Free electricity</h3><button type="button" class="btn small right" data-act="perk-add">Add free time</button></div>
    ${all.length ? `${known.length ? `<div class="car-top"><span class="val">${ts != null ? esc(money(ts)) : '—'}</span><span class="muted">saved so far · ${esc(kwh1(tk))} free</span></div>` : ''}
    <div class="tbl-wrap"><table class="hist"><thead><tr><th>When</th><th class="num">Free kWh</th><th class="num">Saved</th><th></th></tr></thead><tbody>${all.slice(0, n).map((p, i) => { const g = got[i], [a, b] = perkSpan(p);
      const wait = nowM < a ? 'Coming up' : nowM < b ? 'On now' : 'Waiting for readings';
      return `<tr><td><b class="nowrap">${esc(fmtDate(p.date, { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }))}</b><div class="muted small">${esc(p.start)}–${esc(p.end)}${tmin(p.end) <= tmin(p.start) && tmin(p.end) > 0 ? ' next day' : ''}</div></td>
        ${g ? `<td class="num">${esc(kwh1(g.kwh).replace(' kWh', ''))}</td><td class="num">${g.save != null ? `<span class="pos">${esc(money(g.save))}</span>` : '—'}</td>` : `<td class="num" colspan="2"><span class="chip">${wait}</span></td>`}
        <td class="nowrap act-c"><button type="button" class="icon-btn" data-act="perk-edit" data-id="${esc(p.id)}" aria-label="Change or delete this free time" title="Change or delete">${PENCIL}</button></td></tr>`; }).join('')}</tbody></table></div>
    ${all.length > PERK_SHOW ? `<button type="button" class="link-btn" data-act="perk-all">${S.perkAll ? 'Show fewer' : `Show all ${all.length}`}</button>` : ''}`
    : `<div class="empty">When ${esc(sup || 'your supplier')} gives you a free time, add its date and hours here. Grid power you used in it is then costed at 0p.</div>`}
    <p class="hint">Saved is what that power would have cost at your normal rates. Readings usually arrive the next morning.</p></section>`;
}
let perkCtx = null;
function openPerk(id) {
  const l = perkList(enDoc().energy.perks), p = l.find(x => x.id === id), last = l[l.length - 1] || { start: '23:00', end: '06:00' }; perkCtx = { id: p ? p.id : null, armed: false };
  $('#perk-title').textContent = p ? 'Change free electricity time' : 'Add free electricity time';
  $('#perk-date').value = p ? p.date : todayISO(); $('#perk-start').value = (p || last).start; $('#perk-end').value = (p || last).end;
  // one-tap times: overnight, then the ones used lately
  const ts = [...new Set(['23:00–06:00', ...l.slice().reverse().map(x => `${x.start}–${x.end}`)])].slice(0, 3);
  $('#perk-quick').innerHTML = ts.map(t => `<button type="button" class="chip-btn" data-act="perk-time" data-v="${esc(t)}">${esc(t)}</button>`).join('');
  perkSum();
  const del = $('#perk-del'); del.hidden = !p; del.textContent = 'Delete';
  openSheet('perk-sheet');
}
function perkSum() { // says in words what the form means, so a night that ends the next day is plain to see
  const v = { date: $('#perk-date').value, start: $('#perk-start').value.slice(0, 5), end: $('#perk-end').value.slice(0, 5) }, o = $('#perk-sum');
  document.querySelectorAll('#perk-quick .chip-btn').forEach(b => { const on = b.dataset.v === `${v.start}–${v.end}`; b.classList.toggle('on', on); b.setAttribute('aria-pressed', on); });
  if (!v.date || !v.start || !v.end) { o.textContent = 'Fill in the date, start and end.'; return; }
  const [a, b] = perkSpan(v), day = iso => fmtDate(iso, { weekday: 'short', day: 'numeric', month: 'short' }), n = b - a, h = Math.floor(n / 60), m = n % 60;
  const [d2, t2] = perkAt(b), len = [h ? `${h} hour${h === 1 ? '' : 's'}` : '', m ? `${m} min` : ''].filter(Boolean).join(' ');
  o.innerHTML = `Free from <b>${esc(day(v.date))}, ${esc(v.start)}</b> to <b>${esc(day(d2))}, ${esc(t2)}</b>${d2 !== v.date ? ' (next day)' : ''} · ${len}`;
}
$('#perk-form').addEventListener('input', perkSum);
$('#perk-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!perkCtx) return;
  const v = { date: $('#perk-date').value, start: $('#perk-start').value.slice(0, 5), end: $('#perk-end').value.slice(0, 5) };
  if (!v.date || !v.start || !v.end) { toast('Fill in the date, start and end.', true); return; }
  if (v.start === v.end && v.start !== '00:00') { toast('The start and end are the same. For a whole day, use 00:00 to 00:00.', true); return; }
  const h = enDoc(), id = perkCtx.id, l = perkList(h.energy.perks);
  const i = l.findIndex(p => p.id === id); if (i >= 0) l[i] = Object.assign({}, l[i], v); else l.push(Object.assign({ id: uid() }, v));
  const all = perkList(l), spans = all.map(perkSpan);
  if (spans.some(([x], k) => k && x < spans[k - 1][1])) { toast('That overlaps another free time and together they pass 24 hours. Change that one instead.', true); return; }
  h.energy.perks = all; S.home = h; perkCtx = null; closeSheets(); render();
  try { await saveHome(); toast(all.length < l.length ? 'Saved, and joined to the free time next to it.' : i >= 0 ? 'Free time saved.' : 'Free time added.'); } catch {}
});
function solarSystemHtml() {
  const sy = solDoc().solar.system, r = sy.roof || {}, a = sy.bat || {};
  const sf = (g, f, l, o2 = {}) => { const v = (sy[g] || {})[f];
    return `<label class="pf"><span>${esc(l)}</span><input ${o2.type === 'date' ? 'type="date"' : o2.num ? 'type="number" inputmode="decimal" min="0" step="' + (o2.step || '0.1') + '"' : `type="text" maxlength="${o2.max || 60}"`}${o2.mono ? ' class="mono-in"' : ''} data-act="sol-f" data-g="${g}" data-f="${f}" value="${esc(v ?? '')}" placeholder="${esc(o2.ph || '—')}" autocomplete="off"></label>`; };
  const wchip = iso => iso ? chipH(warrantyChip(iso)) : '';
  const meta = [r.panels, a.panels, a.capacity ? a.capacity + ' kWh battery' : ''].filter(Boolean).join(' · ');
  return `<section class="panel${collCls('sol-sys')}"><div class="panel-h">${collH('sol-sys', 'Your system', meta)}</div><div class="coll-body">
    <div class="mort-grid">
      <div class="pcard"><span class="ic-h">${esc(LBL('roof'))} panels</span>
        ${sf('roof', 'panels', 'Panels', { ph: 'e.g. 4 × 400W' })}${sf('roof', 'inverter', 'Inverter', { ph: 'e.g. 2kW inverter' })}${sf('roof', 'inverterSn', 'Inverter serial', { mono: 1 })}
        ${sf('roof', 'installer', 'Installer')}${sf('roof', 'installed', 'Installed', { type: 'date' })}
        ${sf('roof', 'mcs', 'MCS certificate no.', { mono: 1 })}${sf('roof', 'mcsDate', 'MCS certificate date', { type: 'date' })}
        ${sf('roof', 'panelWarranty', 'Panel warranty ends', { type: 'date' })}${sf('roof', 'inverterWarranty', 'Inverter warranty ends', { type: 'date' })}
        <div class="mort-chip">${wchip(r.inverterWarranty)}</div></div>
      <div class="pcard"><span class="ic-h">${esc(LBL('solar'))} panels &amp; battery</span>
        ${sf('bat', 'panels', 'Panels', { ph: 'e.g. 4 × 500W' })}${sf('bat', 'battery', 'Battery', { max: 80 })}${sf('bat', 'capacity', 'Battery kWh', { num: 1 })}
        ${sf('bat', 'batterySn', 'Battery serial', { mono: 1 })}${sf('bat', 'meter', 'Smart meter')}
        ${sf('bat', 'installed', 'Installed', { type: 'date' })}${sf('bat', 'warranty', 'Warranty ends', { type: 'date' })}
        <div class="mort-chip">${wchip(a.warranty)}</div></div>
    </div>
    <div class="pcard sol-pay"><span class="ic-h">Payback</span>${sf('pay', 'cost', 'System cost £', { num: 1, step: '0.01', ph: 'What you paid' })}<p class="hint">Everything you paid for, fitting included. It's compared with what the solar and battery have saved since the readings began.</p></div>
    ${filesHtml('solar', solDoc().solar.files)}<p class="hint">Keep the MCS certificate, warranties and installer paperwork here.</p></div></section>`;
}
function viewSolar() {
  const h = S.home;
  // first visit: start the system details in the newer layout (fill them in on the Solar tab)
  if (h && !(h.solar && h.solar.system && h.solar.system.v2)) {
    const d = solDoc(), old = d.solar.system;
    d.solar.system = { v2: 1, roof: { panels: '', inverter: '', installer: old.installer || '', installed: old.installed || '', mcs: old.mcs || '', inverterWarranty: old.warranty || '' },
      bat: { panels: '', battery: '', capacity: old.battery || '', meter: '' } };
    for (const g of ['roof', 'bat']) for (const k of Object.keys(d.solar.system[g])) if (d.solar.system[g][k] === '') delete d.solar.system[g][k];
    S.home = d; setTimeout(() => saveHome().catch(() => {}), 0);
  }
  const feed = S.solarFeed && Object.keys(S.solarFeed.days || {}).length, manual = ((S.home && S.home.solar && S.home.solar.readings) || []).length;
  let o = `<div class="monthbar"><h2>Energy</h2>${feed ? '<button class="btn small" style="margin-left:auto" data-act="perk-add">Add free time</button>' : '<button class="btn small primary" style="margin-left:auto" data-act="sol-add">Add reading</button>'}</div>`;
  o += srcRow('solar', 'elec', 'gas', 'exp');
  if (feed) {
    o += solarFeedHtml();
    if (manual) o += `<section class="panel${collCls('sol-man')}"><div class="panel-h">${collH('sol-man', 'Manual meter readings', `${manual} reading${manual === 1 ? '' : 's'}`)}</div><div class="coll-body">${solarManual()}<button class="btn small" data-act="sol-add">Add reading</button></div></section>`;
  } else {
    if (!S.solarStatus) o += '<div class="banner" role="note"><b>Daily figures from your solar system:</b> add its sign-in to the daily GitHub job (the balance-feed repo) and yesterday\'s generation, import, export and costs appear here each morning, with no PC needed. Until then you can type meter readings by hand.</div>';
    o += solarManual();
  }
  return o + voicePanel('free') + perksHtml() + builtinSection('solar', 'Tariffs') + solarSystemHtml();
}
function energyHtml() {
  const en = enDoc().energy, e = en.elec, g = en.gas, x = en.exp;
  const fld = (kind, k, label, o = {}) => {
    const v = en[kind][k];
    const type = o.type === 'date' ? 'type="date"' : o.type === 'time' ? 'type="time"'
      : o.type === 'text' ? `type="text" maxlength="${o.max || 40}"${o.mono ? ' class="mono-in"' : ''}`
      : `type="number" inputmode="decimal" min="0" step="${o.step || '0.01'}"`;
    return `<label class="pf"><span>${esc(label)}</span><input ${type} data-act="en-f" data-k="${kind}" data-f="${k}" value="${esc(v == null ? '' : v)}" placeholder="${esc(o.ph || '—')}" autocomplete="off"></label>`;
  };
  const head = (kind, title) => `<div class="pcard-h"><span class="ic-h">${title}</span><button class="btn small" data-act="en-new" data-k="${kind}" title="Keep these rates in the history, then type the new ones">Prices changed</button></div>`;
  const chip = iso => { const c = enEndChip(iso); return `<div class="mort-chip"><span class="chip ${c[1]}">${esc(c[0])}</span></div>`; };
  const same = e.supplier ? `Same as electricity (${e.supplier})` : 'e.g. Octopus';

  const pk = enNum(e.peak), op = enNum(e.offpeak), ex = enNum(x.rate), es = enNum(e.standing), gs = enNum(g.standing);
  const notes = [];
  const h1 = enHours(e.offStart, e.offEnd), h2 = enHours(e.offStart2, e.offEnd2);
  if (h1) notes.push(`Off-peak runs <b>${esc(e.offStart)}–${esc(e.offEnd)}</b>${h2 ? ` and <b>${esc(e.offStart2)}–${esc(e.offEnd2)}</b>` : ''}: <b>${h1 + (h2 || 0)} hours</b> a day`);
  if (pk && op != null) notes.push(`Off-peak is <b>${Math.round((1 - op / pk) * 100)}% cheaper</b> than peak`);
  if (es != null || gs != null) notes.push(`Standing charges come to <b>${esc(money(((es || 0) + (gs || 0)) * 365 / 100))}</b> a year${es != null && gs != null ? '' : ' so far'}, whatever you use`);
  if (ex != null && op != null) notes.push(ex > op
    ? `Export pays <b>${pence(ex - op)}</b> more per kWh than off-peak costs, so charging at night and exporting solar by day comes out ahead`
    : `Off-peak costs <b>${pence(op - ex)}</b> more per kWh than export pays, so use your solar at home when you can`);
  if (ex != null && pk) notes.push(pk > ex
    ? `Solar used at home in peak hours saves <b>${pence(pk)}</b> a kWh, <b>${pence(pk - ex)}</b> more than exporting it`
    : `Exporting solar earns more than peak power costs, by <b>${pence(ex - pk)}</b> a kWh`);

  const ek = ['elec', 'gas', 'exp'].includes(S.enKind) ? S.enKind : 'elec';
  const hist = (en.history || []).filter(r => r.kind === ek).sort((a, b) => (b.to || '').localeCompare(a.to || ''));
  const meta = [...new Set(['elec', 'gas', 'exp'].map(k => enSupplier(en, k)).filter(Boolean))].join(' · ');
  return `<section class="panel home-sec${collCls('home-energy')}"><div class="panel-h">${collH('home-energy', 'Energy tariffs', meta)}</div>
    <div class="coll-body">
      <div class="seg-tabs" role="tablist" aria-label="Tariff">${Object.entries({ elec: 'Electricity import', gas: 'Gas', exp: 'Electricity export' }).map(([k, l]) => `<button type="button" role="tab" data-act="en-kind" data-k="${k}" aria-selected="${k === ek}">${l}</button>`).join('')}</div>
      <div class="en-one">
        ${ek === 'elec' ? `<div class="pcard">${head('elec', 'Electricity import')}
          ${fld('elec', 'supplier', 'Supplier', { type: 'text', ph: 'e.g. Octopus' })}
          ${fld('elec', 'tariff', 'Tariff', { type: 'text', max: 60, ph: 'e.g. Intelligent Go' })}
          ${fld('elec', 'account', 'Account no.', { type: 'text', mono: 1 })}
          ${fld('elec', 'peak', 'Peak rate p/kWh')}
          ${fld('elec', 'offpeak', 'Off-peak rate p/kWh')}
          ${fld('elec', 'offStart', 'Off-peak starts', { type: 'time' })}
          ${fld('elec', 'offEnd', 'Off-peak ends', { type: 'time' })}
          ${e.offStart2 || e.offEnd2 || S.enSecond ? `${fld('elec', 'offStart2', '2nd off-peak starts', { type: 'time' })}${fld('elec', 'offEnd2', '2nd off-peak ends', { type: 'time' })}`
            : '<button type="button" class="link-btn en-add" data-act="en-second">+ Add a second off-peak window</button>'}
          ${fld('elec', 'standing', 'Standing charge p/day')}
          ${fld('elec', 'mpan', 'Import MPAN', { type: 'text', mono: 1, max: 21 })}
          ${fld('elec', 'serial', 'Meter serial', { type: 'text', mono: 1 })}
          ${fld('elec', 'start', 'Started', { type: 'date' })}
          ${fld('elec', 'end', 'Ends', { type: 'date' })}
          ${fld('elec', 'exitFee', 'Exit fee £', { step: '1' })}
          ${chip(e.end)}
        </div>` : ''}
        ${ek === 'gas' ? `<div class="pcard">${head('gas', 'Gas')}
          ${fld('gas', 'supplier', 'Supplier', { type: 'text', ph: same })}
          ${fld('gas', 'tariff', 'Tariff', { type: 'text', max: 60 })}
          ${fld('gas', 'account', 'Account no.', { type: 'text', mono: 1, ph: e.account ? 'Same as electricity' : '—' })}
          ${fld('gas', 'unit', 'Unit rate p/kWh')}
          ${fld('gas', 'standing', 'Standing charge p/day')}
          ${fld('gas', 'mprn', 'MPRN', { type: 'text', mono: 1, max: 12 })}
          ${fld('gas', 'serial', 'Meter serial', { type: 'text', mono: 1 })}
          ${fld('gas', 'start', 'Started', { type: 'date' })}
          ${fld('gas', 'end', 'Ends', { type: 'date' })}
          ${fld('gas', 'exitFee', 'Exit fee £', { step: '1' })}
          ${chip(g.end)}
        </div>` : ''}
        ${ek === 'exp' ? `<div class="pcard">${head('exp', 'Electricity export')}
          ${fld('exp', 'supplier', 'Supplier', { type: 'text', ph: same })}
          ${fld('exp', 'tariff', 'Tariff', { type: 'text', max: 60, ph: 'e.g. Outgoing Fixed' })}
          ${fld('exp', 'rate', 'Export rate p/kWh')}
          ${fld('exp', 'mpan', 'Export MPAN', { type: 'text', mono: 1, max: 21 })}
          ${fld('exp', 'start', 'Started', { type: 'date' })}
          ${fld('exp', 'end', 'Ends', { type: 'date' })}
          ${chip(x.end)}
        </div>` : ''}
      </div>
      ${notes.length ? `<ul class="en-notes">${notes.map(n => `<li>${n}</li>`).join('')}</ul>` : '<div class="empty">Type in your rates from your latest bill or your supplier\'s app. The yearly standing charges and peak, off-peak and export comparisons are worked out for you, and you\'ll get a reminder before a fixed tariff ends.</div>'}
      <div class="hist-h" style="margin-top:16px"><span>Tariff history</span><span class="muted">${hist.length ? `${hist.length} earlier tariff${hist.length === 1 ? '' : 's'}` : ''}</span></div>
      ${hist.length ? `<div class="tbl-wrap"><table class="hist"><thead><tr><th>Type</th><th>Supplier &amp; tariff</th><th>Dates</th><th>Rates</th><th></th></tr></thead><tbody>
        ${hist.map(r => { const did = 'ehist:' + r.id, armed = S.armedDelete === did; return `<tr><td>${esc(EN_KINDS[r.kind] || '')}</td><td>${esc([r.supplier, r.tariff].filter(Boolean).join(' · ') || '—')}</td>
          <td class="nowrap">${r.start ? esc(fmtDate(r.start)) : '—'} to ${esc(fmtDate(r.to))}</td><td>${esc(enRates(r.kind, r))}</td>
          <td class="num"><button class="icon-btn ${armed ? 'armed' : ''}" data-act="del-ehist" data-id="${esc(r.id)}" data-did="${esc(did)}" aria-label="Delete this earlier tariff" title="Delete">${armed ? 'Delete?' : TRASH}</button></td></tr>`; }).join('')}
      </tbody></table></div>` : '<div class="empty">When your prices change or you switch, press <b>Prices changed</b> on that card first. The old rates are kept here.</div>'}
      ${filesHtml('energy|x', en.files)}
    </div></section>`;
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
let solCtx = null;
function openSol(id) {
  const rs = ((S.home && S.home.solar && S.home.solar.readings) || []).slice().sort((a, b) => b.date.localeCompare(a.date));
  const r = rs.find(x => x.id === id), last = rs.find(x => x.id !== id) || {};
  solCtx = { id: r ? r.id : null, armed: false };
  $('#sol-title').textContent = r ? 'Change reading' : 'Add a solar reading';
  $('#sol-date').value = r ? r.date : todayISO();
  for (const k of Object.keys(SOL_M)) { const i = $('#sol-' + k); i.value = r && r[k] != null ? r[k] : ''; i.placeholder = last[k] != null ? `Last: ${last[k]}` : 'kWh'; }
  const del = $('#sol-del'); del.hidden = !r; del.textContent = 'Delete reading';
  openSheet('sol-sheet');
}
$('#sol-form').addEventListener('submit', async e => {
  e.preventDefault(); if (!solCtx) return;
  const h = solDoc(), vals = { date: $('#sol-date').value || todayISO() };
  for (const k of Object.keys(SOL_M)) { const v = $('#sol-' + k).value; vals[k] = v === '' ? null : Math.round(Math.max(0, parseFloat(v)) * 10) / 10; }
  if (Object.keys(SOL_M).every(k => vals[k] == null)) { toast('Type at least one meter reading.', true); return; }
  const others = h.solar.readings.filter(r => r.id !== solCtx.id);
  if (others.some(r => r.date === vals.date)) { toast('There is already a reading on that date. Change that one instead.', true); return; }
  const before = others.filter(r => r.date < vals.date).sort((a, b) => b.date.localeCompare(a.date))[0];
  const down = before ? Object.keys(SOL_M).filter(k => vals[k] != null && before[k] != null && vals[k] < before[k]) : [];
  if (solCtx.id) Object.assign(h.solar.readings.find(r => r.id === solCtx.id) || {}, vals); else h.solar.readings.push(Object.assign({ id: uid() }, vals));
  const isNew = !solCtx.id; S.home = h; solCtx = null; closeSheets(); render();
  try { await saveHome(); toast(down.length ? `Saved, but ${down.map(k => SOL_M[k]).join(' and ')} went down since ${fmtDate(before.date)}. Check the numbers: meters only go up.` : isNew ? 'Reading added.' : 'Reading saved.', !!down.length); } catch {}
});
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
  const isNew = !itemCtx.id; if (isNew) setPick('home', 'item:' + h.items[h.items.length - 1].id);
  S.home = h; itemCtx = null; closeSheets(); render();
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

/* ---------- Property: a floor plan of the house; press a room for its size, paint and notes (kept in home.house) ----------
   house.rooms[]: { id, name, floor, l, w, rect: [[x, y, w, h], …] in mm on the plan (garden side at the top), paint: { walls, walls2, ceiling, wood: { id, date } }, flooring, notes, files }
   house.paints[]: { id, brand, colour, code, finish, hex }, saved once and picked in any room */
const PLAN_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="3" y="3" width="18" height="18" rx="1"/><path d="M3 12h7v9M14 3v7h7M14 14h7"/></svg>';
const TOOL_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L3 18l3 3 6.3-6.3a4 4 0 0 0 5.4-5.4l-2.6 2.6-2.4-.6-.6-2.4z"/></svg>';
const BRUSH_I = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M4 4h13v5H4zM17 6.5h3v6h-8v3"/><path d="M11 15.5h2V21h-2z"/></svg>';
const PAINT_S = [['walls', 'Walls'], ['walls2', 'Second wall colour'], ['ceiling', 'Ceiling'], ['wood', 'Woodwork']];
const FINISHES = ['Matt', 'Soft sheen', 'Silk', 'Eggshell', 'Satin', 'Gloss', 'Other'];
const FLOORS = [['ground', 'Ground floor'], ['first', 'First floor'], ['other', 'Outside & other']];
const HEX = /^#[0-9a-f]{6}$/i;
function houseDoc() {
  const h = clone(S.home) || { items: [], services: [], boiler: {} };
  const hs = h.house = Object.assign({}, h.house);
  for (const k of ['rooms', 'jobs', 'paints']) hs[k] = hs[k] || [];
  hs.facts = hs.facts || {}; hs.plans = hs.plans || {};
  for (const r of hs.rooms) for (const [s] of PAINT_S) { const v = r.paint && r.paint[s]; // older rooms kept the paint details in the room
    if (v && !v.id && (v.brand || v.colour || v.code)) { const p = { id: uid(), brand: v.brand, colour: v.colour, code: v.code, finish: v.finish, hex: v.hex }; hs.paints.push(p); r.paint[s] = { id: p.id, date: v.date }; } }
  return h;
}
const nhbcEnd = f => f.nhbcEnds || (f.completed ? addMonths(f.completed, 120) : null);
const jobNext = j => j.nextDue || (j.date && Number(j.every) > 0 ? addMonths(j.date, Number(j.every)) : null);
const m2 = r => Number(r.w) > 0 && Number(r.l) > 0 ? Number(r.w) * Number(r.l) : null;
const dims = r => Number(r.w) > 0 && Number(r.l) > 0 ? `${Number(r.l).toFixed(2)} × ${Number(r.w).toFixed(2)} m` : null;
const ftIn = m => { const t = Math.round(m * 39.3701); return `${Math.floor(t / 12)}′${t % 12}″`; };
const paintName = p => p ? [p.brand, p.colour].filter(Boolean).join(' ') || 'Unnamed paint' : '';
const paintLine = p => p ? [paintName(p), p.code ? `(${p.code})` : '', p.finish].filter(Boolean).join(' ') : '';
const swatch = (hex, big) => `<span class="sw-dot${big ? ' big' : ''}" style="background:${HEX.test(hex || '') ? hex : 'transparent'}"${HEX.test(hex || '') ? '' : ' data-empty'} aria-hidden="true"></span>`;
const roomPaint = (hs, r, s) => { const id = r.paint && r.paint[s] && r.paint[s].id; return id ? hs.paints.find(p => p.id === id) || null : null; };
const paintUses = (hs, pid) => hs.rooms.filter(r => PAINT_S.some(([s]) => r.paint && r.paint[s] && r.paint[s].id === pid));
function dateChip(iso, soon = 45) {
  if (!iso) return null; const d = daysUntil(iso);
  return d < 0 ? ['Overdue', 'bad'] : d <= soon ? [d === 0 ? 'Today' : `In ${d} day${d === 1 ? '' : 's'}`, 'warn'] : [d < 60 ? `In ${d} days` : d < 730 ? `In ${Math.round(d / 30.4)} months` : `In ${Math.round(d / 365.25)} years`, ''];
}
// the builder's plan for each floor is an image in OneDrive › Dashboard › Documents › Property › Floor plans
// (house.planImgs[floor] = { file, dir, w, h }; dir is the folder under Dashboard, 'Receipts' for older files)
// each room's outline (rect, in the image's pixels) sits over it as a button that opens the room
const planUrls = {};
// a dark copy of a plan: white page → panel colour, floor → a slightly lighter navy, walls and lines → muted slate
const isDark = () => { const t = getTheme(); return t === 'dark' || (t === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches); };
async function darkPlan(src) {
  const im = new Image(); im.src = src; await im.decode();
  const c = document.createElement('canvas'); c.width = im.naturalWidth; c.height = im.naturalHeight;
  const x = c.getContext('2d'); x.drawImage(im, 0, 0);
  const d = x.getImageData(0, 0, c.width, c.height), p = d.data;
  const BG = [19, 25, 38], FLOOR = [30, 40, 60], WALL = [70, 92, 122], LF = 236, LW = 48;
  const mix = (a, b, t) => [0, 1, 2].map(i => a[i] + (b[i] - a[i]) * t);
  // the new colour for each level of brightness is worked out once, then looked up for every pixel
  const to = Array.from({ length: 256 }, (_, L) => L >= LF ? mix(FLOOR, BG, Math.min(1, (L - LF) / (255 - LF))) : mix(WALL, FLOOR, Math.max(0, (L - LW) / (LF - LW))));
  for (let i = 0; i < p.length; i += 4) {
    const o = to[Math.round(0.299 * p[i] + 0.587 * p[i + 1] + 0.114 * p[i + 2])];
    p[i] = o[0]; p[i + 1] = o[1]; p[i + 2] = o[2];
  }
  x.putImageData(d, 0, 0);
  return new Promise((res, rej) => c.toBlob(b => b ? res(b) : rej(), 'image/png'));
}
// The plans are fetched as soon as your data has loaded, not when you open Property, and a copy is kept on this device so they
// show at once next time. OneDrive is still checked each visit, so a changed plan replaces the copy. Signing out clears it.
const PLAN_CACHE = 'household-finances-plans-v1', planKey = (file, dir) => location.origin + location.pathname + 'plan-copy/' + encodeURIComponent(dir + '/' + file);
async function planFetch(file, dir) {
  if (S.mode !== 'graph') return fetch(dir.split('/').map(encodeURIComponent).join('/') + '/' + encodeURIComponent(file)); // local copy, when the page runs from the OneDrive folder
  const f = G.folder || await dashFolder(); // one request by its path under the Dashboard folder
  return gfetch(`${GRAPH}/drives/${f.driveId}/items/${f.id}:/${(dir + '/' + file).split('/').map(encodeURIComponent).join('/')}:/content`);
}
// the dark version is made once from the normal one, then kept too (keep saves it); the normal plan never waits for it
async function showPlan(file, blob, darkBlob, keep) {
  const url = URL.createObjectURL(blob), put = dark => { planUrls[file] = url; if (dark) planUrls[file + '|dark'] = dark; else delete planUrls[file + '|dark']; if (route() === 'property') render(); };
  if (darkBlob) return put(URL.createObjectURL(darkBlob));
  if (!isDark()) put();
  let dark = url;
  try { const b = await darkPlan(url); dark = URL.createObjectURL(b); if (keep) keep(b); } catch {}
  if (isDark()) put(dark); else planUrls[file + '|dark'] = dark;
}
async function loadPlan(file, dir = 'Receipts') {
  if (planUrls[file]) return; planUrls[file] = 'loading';
  const store = S.mode === 'graph' && window.caches ? await caches.open(PLAN_CACHE).catch(() => null) : null, key = planKey(file, dir);
  const keepDark = b => store && store.put(key + '-dark', new Response(b)).catch(() => {});
  let kept = null;
  try { const c = store && await store.match(key); if (c) { kept = await c.blob(); const d = await store.match(key + '-dark'); showPlan(file, kept, d && await d.blob(), keepDark); } } catch {}
  try {
    const r = await planFetch(file, dir); if (!r.ok) throw 0;
    const b = await r.blob();
    const same = kept && kept.size === b.size && await (async () => { const [x, y] = (await Promise.all([kept.arrayBuffer(), b.arrayBuffer()])).map(z => new Uint8Array(z)); return x.every((v, n) => v === y[n]); })();
    if (same) return;
    if (store) { await store.delete(key + '-dark').catch(() => {}); await store.put(key, new Response(b)).catch(() => {}); }
    kept = b; await showPlan(file, b, null, keepDark);
  } catch { if (!kept) { planUrls[file] = 'failed'; if (route() === 'property') render(); } }
}
function loadPlans() { for (const p of Object.values(((S.home || {}).house || {}).planImgs || {})) if (p && p.file) loadPlan(p.file, p.dir); }
function floorSvg(hs, fl, label, pk, wallTop = 0) {
  const img = (hs.planImgs || {})[fl], rs = hs.rooms.filter(r => (r.floor || 'other') === fl && Array.isArray(r.poly) && r.poly.length > 2);
  if (!img || !img.file) return '';
  const base = planUrls[img.file]; if (!base) loadPlan(img.file, img.dir);
  const ok = base && base !== 'loading' && base !== 'failed', url = ok && isDark() ? planUrls[img.file + '|dark'] || base : base;
  const pts = r => r.poly.map(q => q.join(',')).join(' ');
  const room = r => {
    const p = roomPaint(hs, r, 'walls'), hex = p && HEX.test(p.hex || '') ? p.hex : null, d = dims(r);
    return `<polygon class="pl-room${pk === 'room:' + r.id ? ' on' : ''}${hex ? ' painted' : ''}" points="${pts(r)}"${hex ? ` style="fill:${hex}"` : ''} role="button" tabindex="0" data-act="pick" data-p="property" data-k="room:${esc(r.id)}" aria-label="${esc(r.name || 'Room')}${d ? ', ' + esc(d) : ''}"><title>${esc(r.name || 'Room')}</title></polygon>`;
  };
  // one label size for every room; the size line only where it fits
  const lab = r => { if (!Array.isArray(r.lab)) return ''; const [x, y] = r.lab, d = dims(r), xs = r.poly.map(q => q[0]), wide = Math.max(...xs) - Math.min(...xs) > 200;
    return `<text x="${x}" y="${y}" class="pl-t">${esc(r.short || r.name || 'Room')}</text>${d && wide ? `<text x="${x}" y="${y + 24}" class="pl-t2">${esc(d.replace(' m', ''))} m</text>` : ''}`; };
  // planImgs[floor].top = the outer wall's top row in the image: a floor whose wall starts higher is moved down to line up
  const k = Number.isFinite(img.top) && wallTop > img.top ? ` style="--pl-k:${((wallTop - img.top) / img.w).toFixed(4)}"` : '';
  return `<figure class="pl-floor"${k}><figcaption>${label}</figcaption><div class="pl-img" style="aspect-ratio:${img.w}/${img.h}">
    ${ok ? `<img src="${esc(url)}" alt="" width="${img.w}" height="${img.h}">` : `<span class="pl-wait muted small">${base === 'failed' ? 'Couldn\'t load the plan from OneDrive.' : 'Loading the plan…'}</span>`}
    <svg viewBox="0 0 ${img.w} ${img.h}" role="group" aria-label="${label} rooms">${rs.map(room).join('')}<g class="pl-labels" aria-hidden="true">${rs.map(lab).join('')}</g></svg></div></figure>`;
}
function viewProperty() {
  const hs = houseDoc().house, f = hs.facts, rooms = hs.rooms, jobs = hs.jobs;
  const pr = ((S.mortgages && S.mortgages.properties) || [])[0] || {};
  const area = Number(f.area) || null, nh = nhbcEnd(f);
  const due = jobs.filter(jobNext).sort((a, b) => jobNext(a).localeCompare(jobNext(b)));
  const nj = due[0], beds = rooms.filter(r => /^bed/i.test(r.name || '')).length;
  const pk = pickOf('property');
  let out = `<div class="monthbar"><h2>Property${f.name ? ' · ' + esc(f.name) : ''}</h2></div>`;
  out += `<section class="kpis kpis-4" aria-label="Property summary">
    <div class="kpi hero"><span class="lab">Floor area</span><span class="val">${area ? `${esc(area.toLocaleString('en-GB'))} m²` : '—'}</span><span class="sub">${area ? `${Math.round(area * 10.764).toLocaleString('en-GB')} sq ft` : 'Add it in House details'}${beds ? ` · ${beds} bedrooms` : ''}</span></div>
    <div class="kpi">${KI('bolt', 'good')}<span class="lab">EPC</span><span class="val">${esc(pr.epc || '—')}${f.epcScore ? ` <small>${esc(f.epcScore)}</small>` : ''}</span><span class="sub">${pr.epcExpiry ? 'Valid to ' + esc(fmtDate(pr.epcExpiry)) : 'Set on the Mortgage tab'}</span></div>
    <div class="kpi">${KI('cal', 'violet')}<span class="lab">NHBC warranty ends</span><span class="val">${nh ? esc(fmtDate(nh)) : '—'}</span><span class="sub">${f.completed ? 'Completed ' + esc(fmtDate(f.completed)) : 'Add the completion date'}</span></div>
    <div class="kpi">${KI('clock', 'blue')}<span class="lab">Next maintenance</span><span class="val">${nj ? esc(fmtDate(jobNext(nj))) : '—'}</span><span class="sub">${nj ? esc(nj.what || 'Job') : 'Nothing scheduled'}</span></div>
  </section>`;
  // the plan
  const wallTop = Math.max(0, ...Object.values(hs.planImgs || {}).map(i => Number(i && i.top) || 0));
  const floors = FLOORS.map(([fl, l]) => floorSvg(hs, fl, l, pk, wallTop)).join('');
  const loose = rooms.filter(r => !(Array.isArray(r.poly) && r.poly.length > 2));
  out += `<section class="panel"><div class="panel-h"><h3>Floor plan</h3><span class="right muted small">Press a room for its size, paint and notes</span></div>
    ${floors ? `<div class="pl-wrap">${floors}</div>` : '<div class="empty">No floor plans yet.</div>'}
    <div class="pl-more">${loose.map(r => `<button type="button" class="chip-btn${pk === 'room:' + r.id ? ' on' : ''}" data-act="pick" data-p="property" data-k="room:${esc(r.id)}">${swatch((roomPaint(hs, r, 'walls') || {}).hex)}${esc(r.name || 'Room')}</button>`).join('')}
      <button type="button" class="chip-btn add" data-act="hroom-add">+ Add a room</button></div>
    <p class="muted small pl-note">Garden side at the top. A room with a wall paint is shaded in that colour.</p></section>`;
  // three small cards under the plan
  const nf = (hs.plans.files || []).length;
  const info = {
    facts: { icon: PLAN_I, title: 'House details & plans', big: f.type || 'Add details', lines: [esc([f.builder, f.plot ? 'Plot ' + f.plot : ''].filter(Boolean).join(' · ')), nf ? `${nf} plan file${nf === 1 ? '' : 's'}` : 'Attach the builder\'s plans'] },
    paints: { icon: BRUSH_I, title: 'Paints', big: `${hs.paints.length} paint${hs.paints.length === 1 ? '' : 's'}`,
      lines: [hs.paints.length ? `<span class="sw-row">${hs.paints.slice(0, 8).map(p => swatch(p.hex)).join('')}</span>` : 'Saved once, picked in any room'] },
    log: { icon: TOOL_I, title: 'Maintenance log', big: `${jobs.length} job${jobs.length === 1 ? '' : 's'}`,
      lines: [nj ? `Next: ${esc(nj.what || 'Job')} · ${esc(fmtDate(jobNext(nj)))}` : 'Gutters, smoke alarms, solar check…', sum(jobs, j => j.cost) > 0 ? `${esc(money(sum(jobs, j => j.cost)))} spent` : ''], chips: nj ? chipH(dateChip(jobNext(nj))) : '' }
  };
  out += `<div class="ins-cards hs-row">${['facts', 'paints', 'log'].map(k => pickCard('property', k, info[k])).join('')}</div>`;
  out += builtinSection('property', 'Boiler & charges');
  const allK = [...rooms.map(r => 'room:' + r.id), 'facts', 'paints', 'log'];
  if (pk && allK.includes(pk)) {
    const r = pk.startsWith('room:') && rooms.find(x => 'room:' + x.id === pk);
    drawerSet({ page: 'property', k: pk, keys: allK, title: r ? r.name || 'Room' : info[pk].title,
      body: r ? roomOpen(hs, r) : pk === 'facts' ? factsOpen(f, pr, hs.plans) : pk === 'paints' ? paintsOpen(hs) : jobsOpen(jobs) });
  }
  return out;
}
function factsOpen(f, pr, pl) {
  const fld = (k, label, o = {}) => `<label class="pf"><span>${esc(label)}</span><input ${o.type === 'date' ? 'type="date"' : o.num ? 'type="number" inputmode="decimal" min="0" step="any"' : 'type="text" maxlength="80"'} data-act="hs-f" data-f="${k}" value="${esc(f[k] == null ? '' : f[k])}" placeholder="${esc(o.ph || '—')}"></label>`;
  const nh = nhbcEnd(f), nc = dateChip(nh, 183);
  return `<div class="hs-files"><span class="ic-h">Builder's plans</span>${filesHtml('hplan', pl.files)}</div>
  <div class="pcards hs-cards">
    <div class="pcard"><span class="ic-h">The house</span>
      ${fld('name', 'Name', { ph: 'e.g. Home' })}${fld('type', 'House type', { ph: 'e.g. Detached, 4 bed' })}${fld('builder', 'Builder', { ph: 'Builder' })}${fld('plot', 'Plot', { ph: 'e.g. 123' })}
      ${fld('area', 'Floor area (m²)', { num: 1 })}${fld('heating', 'Heating', { ph: 'e.g. Gas combi boiler' })}</div>
    <div class="pcard"><span class="ic-h">Dates &amp; warranty</span>
      ${fld('completed', 'Completed', { type: 'date' })}${fld('nhbcEnds', 'NHBC warranty ends', { type: 'date' })}
      ${nc ? `<div class="mort-chip"><span class="chip ${nc[1]}">${esc(nc[0])}</span></div>` : ''}
      <p class="mort-note">10 years from completion unless you set it, reminded 6 months before. The builder fixes most defects in the first 2 years.</p></div>
    <div class="pcard"><span class="ic-h">Energy certificate</span>
      <label class="pf"><span>Rating</span><b style="text-align:right;padding:5px 7px">${esc(pr.epc || '—')}</b></label>
      ${fld('epcScore', 'Score', { num: 1 })}${fld('epcCert', 'Certificate no.', { ph: '0000-0000-…' })}
      <p class="mort-note">The rating and expiry date are kept on the <a href="#mortgage" class="link-btn">Mortgage tab</a>.</p></div>
  </div>
  <label class="hs-notes"><span class="ic-h">Notes</span><textarea data-act="hs-f" data-f="notes" rows="4" maxlength="5000" placeholder="Where the stopcock and meters are, anything useful">${esc(f.notes || '')}</textarea></label>`;
}
// a paint's details; changing them changes it in every room that uses it
function paintFields(hs, p) {
  const n = paintUses(hs, p.id).length;
  const pf = (k, label, ph) => `<label class="pf"><span>${esc(label)}</span><input type="text" maxlength="60" data-act="paint-f" data-id="${esc(p.id)}" data-f="${k}" value="${esc(p[k] || '')}" placeholder="${esc(ph)}"></label>`;
  return `${pf('brand', 'Brand', 'e.g. Dulux')}${pf('colour', 'Colour', 'e.g. Egyptian Cotton')}${pf('code', 'Code', 'e.g. 10YY 83/029')}
    <label class="pf"><span>Finish</span><select data-act="paint-f" data-id="${esc(p.id)}" data-f="finish"><option value="">—</option>${FINISHES.map(x => `<option${p.finish === x ? ' selected' : ''}>${x}</option>`).join('')}</select></label>
    <label class="pf"><span>Swatch colour</span><span class="sw-pick-row"><label class="sw-pick">${swatch(p.hex, 1)}<input type="color" data-act="paint-f" data-id="${esc(p.id)}" data-f="hex" value="${esc(HEX.test(p.hex || '') ? p.hex : '#ffffff')}" aria-label="Swatch colour"></label></span></label>
    ${n > 1 ? `<p class="mort-note">Used in ${n} places: a change here changes all of them.</p>` : ''}`;
}
function roomOpen(hs, r) {
  const did = 'hroom:' + r.id, armed = S.armedDelete === did, a = m2(r);
  const fld = (k, label, o = {}) => `<label class="pf"><span>${esc(label)}</span><input ${o.num ? 'type="number" inputmode="decimal" min="0" step="0.01"' : 'type="text" maxlength="60"'} data-act="hroom-f" data-id="${esc(r.id)}" data-f="${k}" value="${esc(r[k] == null ? '' : r[k])}" placeholder="${esc(o.ph || '—')}"></label>`;
  const opts = sel => hs.paints.slice().sort((x, y) => paintName(x).localeCompare(paintName(y))).map(p => `<option value="${esc(p.id)}"${sel === p.id ? ' selected' : ''}>${esc(paintLine(p))}</option>`).join('');
  const slot = ([s, label]) => {
    const cur = (r.paint && r.paint[s]) || {}, p = roomPaint(hs, r, s);
    return `<div class="pcard"><span class="ic-h hs-ph">${label}${p ? swatch(p.hex, 1) : ''}</span>
      <label class="pf"><span>Paint</span><select data-act="room-paint" data-id="${esc(r.id)}" data-s="${s}"><option value="">${s === 'walls2' ? 'None' : 'Not recorded'}</option>${opts(p && p.id)}<option value="__new">+ New paint…</option></select></label>
      ${p ? `${paintFields(hs, p)}<label class="pf"><span>Painted</span><input type="date" data-act="room-paint-d" data-id="${esc(r.id)}" data-s="${s}" value="${esc(cur.date || '')}"></label>` : ''}</div>`;
  };
  return `<div class="pcards hs-cards">
    <div class="pcard"><span class="ic-h">Room</span>
      ${fld('name', 'Name', { ph: 'e.g. Bedroom 1' })}
      <label class="pf"><span>Floor</span><select data-act="hroom-f" data-id="${esc(r.id)}" data-f="floor">${FLOORS.map(([k, l]) => `<option value="${k}"${(r.floor || 'other') === k ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
      ${fld('l', 'Length (m)', { num: 1 })}${fld('w', 'Width (m)', { num: 1 })}
      ${a ? `<p class="mort-note">${a.toFixed(1)} m² · ${esc(ftIn(Number(r.l)))} × ${esc(ftIn(Number(r.w)))}${r.approx ? ' · approximate' : ''}</p>` : ''}
      ${fld('flooring', 'Flooring', { ph: 'e.g. Oak laminate' })}</div>
    ${PAINT_S.filter(([s]) => s !== 'walls2' || (r.paint && r.paint.walls && r.paint.walls.id) || (r.paint && r.paint.walls2)).map(slot).join('')}
  </div>
  <label class="hs-notes"><span class="ic-h">Notes</span><textarea data-act="hroom-f" data-id="${esc(r.id)}" data-f="notes" rows="3" maxlength="5000" placeholder="Curtain or blind sizes, bulbs, furniture that fits">${esc(r.notes || '')}</textarea></label>
  <div class="hs-files"><span class="ic-h">Photos &amp; documents</span>${filesHtml('hroom|' + r.id, r.files)}</div>
  <button type="button" class="link-btn rm-card ${armed ? 'armed' : ''}" data-act="hroom-del" data-id="${esc(r.id)}" data-did="${esc(did)}">${armed ? 'Press again to delete this room' : 'Delete this room'}</button>`;
}
function paintsOpen(hs) {
  const one = p => { const did = 'hpaint:' + p.id, armed = S.armedDelete === did, used = paintUses(hs, p.id);
    return `<div class="pcard"><span class="ic-h hs-ph">${esc(paintName(p))}<button type="button" class="icon-btn ${armed ? 'armed' : ''}" data-act="hpaint-del" data-id="${esc(p.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(paintName(p))}" title="Delete">${armed ? 'Delete?' : TRASH}</button></span>
      ${paintFields(hs, p)}<p class="mort-note">${used.length ? 'Used in: ' + esc(used.map(r => r.name || 'Room').join(', ')) : 'Not used in any room yet'}</p></div>`; };
  return `<p class="muted" style="margin:0 0 12px">Paints you've saved. Pick them in any room from its <b>Paint</b> list.</p>
    <button type="button" class="btn small" data-act="hpaint-add" style="margin-bottom:12px">Add a paint</button>
    ${hs.paints.length ? `<div class="pcards hs-cards">${hs.paints.map(one).join('')}</div>` : '<div class="empty">No paints yet. Open a room and choose <b>+ New paint…</b>, or press <b>Add a paint</b>.</div>'}`;
}
// rooms on the plan are SVG groups: Enter or Space opens them like a click
document.addEventListener('keydown', e => { const g = e.target.closest && e.target.closest('.pl-room'); if (g && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); g.dispatchEvent(new MouseEvent('click', { bubbles: true })); } });
function jobsOpen(jobs) {
  const sorted = jobs.slice().sort((a, b) => (b.date || '9999').localeCompare(a.date || '9999'));
  const one = j => { const did = 'hjob:' + j.id, armed = S.armedDelete === did, nx = jobNext(j), c = dateChip(nx);
    const fld = (k, label, o = {}) => `<label class="pf"><span>${esc(label)}</span><input ${o.type === 'date' ? 'type="date"' : o.num ? `type="number" inputmode="decimal" min="0" step="${o.step || '0.01'}"` : 'type="text" maxlength="80"'} data-act="hjob-f" data-id="${esc(j.id)}" data-f="${k}" value="${esc(j[k] == null ? '' : j[k])}" placeholder="${esc(o.ph || '—')}"></label>`;
    return `<div class="pcard hs-job"><span class="ic-h hs-ph">${esc(j.what || 'New job')}<button type="button" class="icon-btn ${armed ? 'armed' : ''}" data-act="hjob-del" data-id="${esc(j.id)}" data-did="${esc(did)}" aria-label="Delete ${esc(j.what || 'this job')}" title="Delete">${armed ? 'Delete?' : TRASH}</button></span>
      ${fld('what', 'Job', { ph: 'e.g. Gutters cleared' })}${fld('date', 'Done on', { type: 'date' })}${fld('who', 'Who', { ph: 'Company or DIY' })}${fld('cost', 'Cost £', { num: 1 })}
      ${fld('every', 'Repeat every (months)', { num: 1, step: '1' })}${fld('nextDue', 'Next due', { type: 'date', ph: nx || '' })}
      ${c ? `<div class="mort-chip"><span class="chip ${c[1]}">${esc(c[0])}</span></div>` : ''}
      ${fld('notes', 'Notes', { ph: 'Optional' })}${filesHtml('hjob|' + j.id, j.files)}</div>`; };
  return `<p class="muted" style="margin:0 0 12px">Log jobs done on the house. Set <b>Repeat every</b> or a <b>Next due</b> date and it shows in Coming up 45 days before.</p>
    <button type="button" class="btn small" data-act="hjob-add" style="margin-bottom:12px">Add a job</button>
    ${sorted.length ? `<div class="hs-jobs">${sorted.map(one).join('')}</div>` : '<div class="empty">Nothing logged yet. Ideas: gutters, smoke alarm test, solar panel check, EV charger check, extractor fan filters.</div>'}`;
}
/* ---------- family calendar (#calendar): kept in the dashboard's own data file in OneDrive (S.cal.events), no Outlook.
   Alerts show in the dashboard only (no phone, push or email alerts): the Overview and Calendar pages show "Today" and
   "Coming up" alerts (1 week before, and on the day).
   Who an event is for is a list of the family's names (set on the Calendar page, saved with your data). ---------- */
const CAL_REMS = [['', 'No alert'], ['15', '15 min before'], ['60', '1 hour before'], ['eve', 'Evening before (19:00)'], ['1440', '1 day before'], ['10080', '1 week before']];
const CAL_REPS = [['none', "Doesn't repeat"], ['daily', 'Every day'], ['weekly', 'Every week'], ['fortnightly', 'Every 2 weeks'], ['monthly', 'Every month'], ['yearly', 'Every year']];
const CAL_BELL = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 8a6 6 0 1 1 12 0c0 7 3 8 3 8H3s3-1 3-8M10 20a2 2 0 0 0 4 0"/></svg>';
const CAL = { view: null, form: null, saving: false };
// England & Wales bank holidays (gov.uk, as of 12/2026); refreshed from gov.uk once a day, so new or moved ones appear by themselves
const CAL_BH_KEY = 'household-finances-bankhols';
let CAL_BH = {"2025-01-01": "New Year's Day", "2025-04-18": "Good Friday", "2025-04-21": "Easter Monday", "2025-05-05": "Early May bank holiday", "2025-05-26": "Spring bank holiday", "2025-08-25": "Summer bank holiday", "2025-12-25": "Christmas Day", "2025-12-26": "Boxing Day", "2026-01-01": "New Year's Day", "2026-04-03": "Good Friday", "2026-04-06": "Easter Monday", "2026-05-04": "Early May bank holiday", "2026-05-25": "Spring bank holiday", "2026-08-31": "Summer bank holiday", "2026-12-25": "Christmas Day", "2026-12-28": "Boxing Day", "2027-01-01": "New Year's Day", "2027-03-26": "Good Friday", "2027-03-29": "Easter Monday", "2027-05-03": "Early May bank holiday", "2027-05-31": "Spring bank holiday", "2027-08-30": "Summer bank holiday", "2027-12-27": "Christmas Day", "2027-12-28": "Boxing Day", "2028-01-03": "New Year's Day", "2028-04-14": "Good Friday", "2028-04-17": "Easter Monday", "2028-05-01": "Early May bank holiday", "2028-05-29": "Spring bank holiday", "2028-08-28": "Summer bank holiday", "2028-12-25": "Christmas Day", "2028-12-26": "Boxing Day", "2029-01-01": "New Year's Day", "2029-03-30": "Good Friday", "2029-04-02": "Easter Monday", "2029-05-07": "Early May bank holiday", "2029-05-28": "Spring bank holiday", "2029-08-27": "Summer bank holiday", "2029-12-25": "Christmas Day", "2029-12-26": "Boxing Day"};
try { const c = JSON.parse(localStorage.getItem(CAL_BH_KEY) || 'null'); if (c && c.days) CAL_BH = Object.assign({}, CAL_BH, c.days); } catch {}
const calBH = key => CAL_BH[key] || '';
const calOff = key => { const w = parseISO(key).getDay(); return w === 0 || w === 6 || !!calBH(key); };
(async () => {
  try {
    const c = JSON.parse(localStorage.getItem(CAL_BH_KEY) || 'null');
    if (c && Date.now() - c.at < 864e5) return;
    const r = await fetch('https://www.gov.uk/bank-holidays.json', { cache: 'no-store' }); if (!r.ok) return;
    const ev = (((await r.json())['england-and-wales'] || {}).events || []);
    const days = Object.fromEntries(ev.filter(e => /^\d{4}-\d{2}-\d{2}$/.test(e.date)).map(e => [e.date, String(e.title || 'Bank holiday').replace(/\u2019/g, "'")]));
    if (!Object.keys(days).length) return;
    CAL_BH = Object.assign({}, CAL_BH, days); localStorage.setItem(CAL_BH_KEY, JSON.stringify({ at: Date.now(), days }));
    if (route() === 'calendar' || route() === 'overview') render();
  } catch {}
})();
const calPeople = () => ((S.layout && S.layout.calPeople) || []).filter(Boolean);
const calList = () => ((S.cal && S.cal.events) || []).filter(e => e && e.id && e.date);
const calWk = d => d.toLocaleDateString('en-GB', { weekday: 'short' });
const calDay = iso => { const d = parseISO(iso); return `${calWk(d)} ${d.getDate()} ${d.toLocaleDateString('en-GB', { month: 'short' })}`; };
const calFull = iso => { const d = parseISO(iso); return `${calWk(d)} ${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}`; };
const calRemText = rem => { const o = CAL_REMS.find(x => x[0] === String(rem == null ? '' : rem)); return o ? o[1] : 'No alert'; };
function calColour(who) { const p = calPeople(), i = who.length === 1 ? p.indexOf(who[0]) : -1; return i < 0 ? 'cp-all' : 'cp' + (i % 5); }
function calGrid(view) { // Monday-first weeks covering the month
  const first = new Date(view[0], view[1], 1), off = (first.getDay() + 6) % 7, dim = new Date(view[0], view[1] + 1, 0).getDate();
  return { start: isoOf(new Date(view[0], view[1], 1 - off)), n: Math.ceil((off + dim) / 7) * 7 };
}
function calOccurs(e, key) { // does event e fall on the day key (repeats included)?
  if (key < e.date) return false;
  if (e.rep === 'none' || !e.rep) return key === e.date;
  const a = parseISO(e.date), b = parseISO(key), days = Math.round((b - a) / 864e5);
  if (e.rep === 'daily') return true;
  if (e.rep === 'weekly') return days % 7 === 0;
  if (e.rep === 'fortnightly') return days % 14 === 0;
  if (e.rep === 'monthly') return a.getDate() === b.getDate();
  if (e.rep === 'yearly') return a.getDate() === b.getDate() && a.getMonth() === b.getMonth();
  return false;
}
function calOn(key) { // events on a day, all-day ones first
  return calList().filter(e => calOccurs(e, key)).map(e => Object.assign({}, e, { on: key }))
    .sort((a, b) => (a.allDay ? '' : a.time || '').localeCompare(b.allDay ? '' : b.time || '') || a.title.localeCompare(b.title));
}
function calAlerts(e) { const l = []; if (e.rem) l.push(calRemText(e.rem).toLowerCase()); if (e.morn) l.push('morning of'); return l.length ? l.join(' · ') : 'No alert'; }
// calendar events in the bell and the Due pills, from when their alert starts:
// 1 week before: 7 days ahead; 1 day before or evening before: the day before; 15 min, 1 hour or morning of: on the day
function calDue() {
  const t = todayISO(), out = [], seen = new Set();
  for (let i = 0; i <= 7; i++) {
    const k = addDays(t, i);
    for (const e of calOn(k)) {
      if (seen.has(e.id) || (!e.rem && !e.morn)) continue;
      const lead = e.rem === '10080' ? 8 : e.rem === '1440' || e.rem === 'eve' ? 2 : 1; // shows while days < lead
      if (i >= lead) continue;
      seen.add(e.id);
      out.push({ rid: 'cal:' + e.id, label: e.title + (e.allDay ? '' : ' ' + e.time), detail: e.who.join(', ') || 'Everyone', date: k, days: i, lead, kind: 'cal', calId: e.id });
    }
  }
  return out;
}

/* ---------- bin days: read only, from bin-status.json (S.bins, saved by the balance-feed Bin day job each Thursday).
   Shown in the month and in a day's list only: never in Next 7 days, the bell or the Due bar. The phone alert comes from that job. ---------- */
const BIN_KINDS = { general: ['Black bin', 'General waste'], recycling: ['Green bin', 'Recycling'], food: ['Food', 'Food waste'], garden: ['Garden', 'Garden waste'], glass: ['Glass', 'Glass'] };
const binsOn = k => { const d = S.bins && Array.isArray(S.bins.days) ? S.bins.days.find(x => x && x.date === k) : null; return d && Array.isArray(d.bins) ? d.bins.filter(b => typeof b === 'string' && b) : []; };
const binCls = b => 'bn-' + (Object.hasOwn(BIN_KINDS, b) ? b : 'other');
const binName = b => Object.hasOwn(BIN_KINDS, b) ? BIN_KINDS[b][0] : b;
const binText = bs => bs.map((b, i) => i ? binName(b).toLowerCase() : binName(b)).join(', ');
const binChip = bs => bs.length ? `<span class="cal-bins ${binCls(bs[0])}" title="Bins: ${esc(binText(bs))}"><span class="cal-bins-t">${esc(binText(bs))}</span>${bs.map(b => `<i class="${binCls(b)}"></i>`).join('')}</span>` : '';
const binRows = bs => bs.map(b => `<div class="cal-up bin-up ${binCls(b)}"><i></i><span><b>${esc(binName(b))}</b><small>${esc(Object.hasOwn(BIN_KINDS, b) ? BIN_KINDS[b][1] : 'Bin')} · bin collection</small></span></div>`).join('');

/* ---------- the page ---------- */
function calEvBtn(e) {
  return `<button type="button" class="cal-ev ${calColour(e.who)}" data-act="cal-open" data-id="${esc(e.id)}" title="${esc((e.allDay ? '' : e.time + ' ') + e.title)}">${e.allDay ? '' : `<span class="cal-t">${esc(e.time)}</span> `}${esc(e.title)}</button>`;
}
function calUpcoming(days, compact) {
  const t = todayISO(); let h = '';
  for (let i = 0; i < days; i++) {
    const k = addDays(t, i), ev = calOn(k), bh = calBH(k), hi = holItemsOn(k), bd = bdOn(k); if (!ev.length && !bh && !hi.length && !bd.length) continue;
    h += `<div class="cal-up-d${calOff(k) ? ' off' : ''}"><div class="cal-up-h">${i === 0 ? 'Today' : i === 1 ? 'Tomorrow' : esc(calDay(k))}${bh ? ` <span class="cal-bh">${esc(bh)}</span>` : ''}</div>${ev.map(e => `<button type="button" class="cal-up ${calColour(e.who)}" data-act="cal-open" data-id="${esc(e.id)}">
      <i></i><span><b>${esc(e.title)}</b><small>${e.allDay ? 'All day' : esc(e.time + (e.end ? '–' + e.end : ''))} · ${esc(e.who.join(', ') || 'Everyone')}</small>${compact ? '' : `<small class="cal-al">${CAL_BELL}${esc(calAlerts(e))}</small>`}</span></button>`).join('')}${bd.map(b => bdUp(b, k)).join('')}${hi.map(holUp).join('')}</div>`;
  }
  return h || `<div class="empty">Nothing in the next ${days} days.</div>`;
}
function viewCalendar() {
  if (!CAL.view) { const t = parseISO(todayISO()); CAL.view = [t.getFullYear(), t.getMonth()]; }
  const [y, m] = CAL.view, g = calGrid(CAL.view), t = todayISO();
  let cells = '';
  for (let i = 0; i < g.n; i++) {
    const k = addDays(g.start, i), d = parseISO(k), ev = calOn(k), out = d.getMonth() !== m;
    const bh = calBH(k), hi = holItemsOn(k), bd = bdOn(k), chips = [...bd.map(b => bdChip(b, k)), ...hi.map(holChip), ...ev.map(calEvBtn)], nn = ev.length + hi.length + bd.length, bins = binsOn(k);
    cells += `<div class="cal-cell${out ? ' out' : ''}${calOff(k) ? ' off' : ''}${k === t ? ' today' : ''}${nn ? ' has' : ''}"><button type="button" class="cal-num" data-act="cal-day" data-d="${k}" aria-label="${nn ? (nn === 1 ? 'Open ' + esc(ev.length ? ev[0].title : hi.length ? hi[0].text : bdLabel(bd[0], k)) + ' on ' : 'Open the ' + nn + ' things on ') : bins.length ? 'Open ' : 'Add an event on '}${esc(calFull(k))}${bh ? ', ' + esc(bh) : ''}${bins.length ? ', bins: ' + esc(binText(bins)) : ''}">${d.getDate()}</button>
      ${bh ? `<span class="cal-bh">${esc(bh)}</span>` : ''}${holCell(k, g.start)}${binChip(bins)}${chips.slice(0, 3).join('')}${chips.length > 3 ? `<span class="cal-more">+${chips.length - 3} more</span>` : ''}</div>`;
  }
  const month = new Date(y, m, 1).toLocaleDateString('en-GB', { month: 'long', year: 'numeric' });
  holDrawer();
  return `<div class="cal-top"><h2>Family calendar</h2></div>${holAlertBanner()}${voicePanel('event')}
    <div class="cal-wrap">
      <section class="panel cal-month" aria-label="${esc(month)}">
        <div class="cal-bar"><button type="button" class="icon-btn" data-act="cal-prev" aria-label="Previous month">${DR_PREV}</button><b>${esc(month)}</b><button type="button" class="icon-btn" data-act="cal-next" aria-label="Next month">${DR_NEXT}</button>
          <button type="button" class="btn small" data-act="cal-today">Today</button><button type="button" class="btn small cal-new" data-act="hol-new">+ Add holiday</button><button type="button" class="btn primary small" data-act="cal-new">+ Add event</button></div>
        <div class="cal-grid" role="presentation">${['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map((w, i) => `<div class="cal-wd${i > 4 ? ' off' : ''}">${w}</div>`).join('')}${cells}</div>
        ${srcRow('bins')}
      </section>
      <aside class="cal-side">
        <section class="panel"><div class="panel-h"><h3>Next 7 days</h3></div>${calUpcoming(7)}</section>
        ${bdPanel()}
        ${holPanel()}
      </aside>
    </div>`;
}
function calSettingsHtml() { // in Settings (the cog): how the alerts work, and the family's names
  const p = calPeople();
  if (!S.calSetOpen) return `<div class="pop-sec">Family calendar</div><div class="pop-acts pop-keep"><button type="button" class="btn" data-act="calset-open">Calendar settings</button></div>`;
  return `<div class="pop-sec">Family calendar</div>
    <div class="pop-cal pop-keep"><ol class="pop-cal-how"><li>Events are saved in the dashboard's own data file in OneDrive.</li>
      <li>Alerts show in the <b>bell</b> and the <b>Due</b> bar: from <b>1 week before</b>, <b>the day before</b> or <b>on the day</b>, as set on each event.</li>
      <li>Events are never sent to phones. Birthdays (with <b>Send to phones too</b> ticked) and holidays also come from the 09:00 phone alerts.</li></ol>
    <form class="cal-people" id="cal-people-form" autocomplete="off"><label for="cal-people">Family members <span class="muted">(names, separated by commas)</span></label>
      <div class="cal-qa-row"><input id="cal-people" maxlength="200" value="${esc(p.join(', '))}" placeholder="e.g. Alex, Sam"><button type="submit" class="btn small">Save</button></div>
      ${p.length ? `<div class="cal-legend">${p.map(n => `<span class="cal-tag ${calColour([n])}">${esc(n)}</span>`).join('')}<span class="cal-tag cp-all">Everyone</span></div>` : ''}</form>
    <div class="pop-acts"><button type="button" class="btn" data-act="calset-close">Close</button></div></div>`;
}

/* ---------- the event sheet ---------- */
function calFormFill(f) {
  CAL.form = f;
  $('#cal-title-h').textContent = f.id ? 'Event details' : 'Add event';
  $('#cal-title').value = f.title || ''; $('#cal-date').value = f.date || todayISO();
  $('#cal-allday').checked = !!f.allDay; $('#cal-time').value = f.time || '09:00'; $('#cal-end').value = f.end || '';
  $('#cal-rep').innerHTML = CAL_REPS.map(([v, l]) => `<option value="${v}">${esc(l)}</option>`).join(''); $('#cal-rep').value = f.rep || 'none';
  $('#cal-rem').innerHTML = CAL_REMS.map(([v, l]) => `<option value="${v}">${esc(l)}</option>`).join(''); $('#cal-rem').value = f.rem || '';
  $('#cal-morn').checked = !!f.morn; $('#cal-where').value = f.where || ''; $('#cal-notes').value = f.notes || '';
  $('#cal-del').hidden = !f.id; $('#cal-err').hidden = true;
  calFormPaint();
}
function calFormPaint() {
  const f = CAL.form; if (!f) return;
  const p = calPeople();
  $('#cal-who').innerHTML = [...p, 'Everyone'].map(n => { const on = n === 'Everyone' ? !f.who.length : f.who.includes(n);
    return `<button type="button" class="cal-tag ${on ? calColour(n === 'Everyone' ? [] : [n]) + ' on' : ''}" data-act="cal-who" data-n="${esc(n)}" aria-pressed="${on}">${esc(n)}</button>`; }).join('')
    + (p.length ? '' : '<span class="muted small">Add the family\'s names in Settings (the cog) to pick who it\'s for.</span>');
  $('#cal-times').hidden = $('#cal-allday').checked;
  const rem = $('#cal-rem').value, morn = $('#cal-morn').checked;
  $('#cal-sum').textContent = !rem && !morn ? 'No alerts. The event still shows on the calendar.'
    : `Alerts: ${[rem ? calRemText(rem).toLowerCase() : '', morn ? 'morning of the day (07:00)' : ''].filter(Boolean).join(', and ')}. Shown in the bell and the Due bar${f.remind && morn ? ', and sent to your phone on the day' : ''}.`;
}
function calNewForm(pre) {
  calFormFill(Object.assign({ id: null, title: '', who: [], date: todayISO(), allDay: false, time: '09:00', end: '10:00', rep: 'none', rem: '10080', morn: true, where: '', notes: '' }, pre || {}));
  openSheet('cal-sheet');
}
function calOpenEvent(id) {
  const e = calList().find(x => x.id === id); if (!e) return;
  calFormFill(Object.assign({}, e, { who: [...(e.who || [])] }));
  openSheet('cal-sheet');
}
function calReadForm() {
  const f = Object.assign({}, CAL.form);
  f.title = $('#cal-title').value.trim(); f.date = $('#cal-date').value; f.allDay = $('#cal-allday').checked;
  f.time = f.allDay ? '' : ($('#cal-time').value || '09:00'); f.end = f.allDay ? '' : $('#cal-end').value; f.rep = $('#cal-rep').value; f.rem = $('#cal-rem').value;
  f.morn = $('#cal-morn').checked; f.where = $('#cal-where').value.trim(); f.notes = $('#cal-notes').value.trim();
  return f;
}
async function calSave(f) {
  const ev = { id: f.id || ('ev' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)), title: f.title, who: f.who || [], date: f.date, allDay: !!f.allDay,
    time: f.allDay ? '' : f.time, end: f.allDay ? '' : f.end, rep: f.rep || 'none', rem: f.rem || '', morn: !!f.morn, where: f.where || '', notes: f.notes || '' };
  if (f.remind) ev.remind = true; // set by voice: also a phone alert on the day, while "morning of" is ticked (remindDue)
  const list = calList().filter(x => x.id !== ev.id); list.push(ev);
  S.cal = Object.assign({}, S.cal, { events: list }); render();
  await saveFin();
  return ev;
}
const calDone = (f, verb) => `${verb} ${f.title} on ${calFull(f.date)}${f.allDay ? '' : ' at ' + f.time}.`;
// a day in the month: one event opens it, several give a list to pick from, none adds a new one on that date
function calDayClick(k) {
  const ev = calOn(k), hi = holItemsOn(k), bd = bdOn(k), bins = binsOn(k); // a bin day always gives the list (bins are read only)
  if (!bins.length) {
  if (!ev.length && !hi.length && !bd.length) return calNewForm({ date: k });
  if (ev.length === 1 && !hi.length && !bd.length) return calOpenEvent(ev[0].id);
  if (bd.length === 1 && !ev.length && !hi.length) return bdOpen(bd[0].id);
  if (!ev.length && !bd.length && new Set(hi.map(x => x.t.id)).size === 1 && !PHONE.matches) return holOpen(hi[0].t.id);
  }
  $('#cal-day-h').textContent = calFull(k) + (calBH(k) ? ' · ' + calBH(k) : '');
  $('#cal-day-add').dataset.d = k;
  $('#cal-day-list').innerHTML = binRows(bins) + bd.map(b => bdUp(b, k)).join('') + hi.map(holUp).join('') + ev.map(e => `<button type="button" class="cal-up ${calColour(e.who)}" data-act="cal-pick" data-id="${esc(e.id)}"><i></i><span><b>${esc(e.title)}</b><small>${e.allDay ? 'All day' : esc(e.time + (e.end ? '–' + e.end : ''))} · ${esc(e.who.join(', ') || 'Everyone')}</small></span></button>`).join('');
  openSheet('cal-day-sheet');
}
document.addEventListener('click', e => {
  const cell = e.target.closest('.cal-cell'); // a tap on the empty part of a day counts as a tap on its date
  if (cell && !e.target.closest('button')) { const n = cell.querySelector('.cal-num'); if (n) calDayClick(n.dataset.d); return; }
  const el = e.target.closest('[data-act^="cal-"]'); if (!el) return;
  const a = el.dataset.act;
  if (a === 'cal-prev' || a === 'cal-next') { const d = a === 'cal-prev' ? -1 : 1; let [y, m] = CAL.view; m += d; if (m < 0) { m = 11; y--; } if (m > 11) { m = 0; y++; } CAL.view = [y, m]; render(); }
  else if (a === 'cal-today') { CAL.view = null; render(); }
  else if (a === 'cal-new') calNewForm(el.dataset.d ? { date: el.dataset.d } : {});
  else if (a === 'cal-day') calDayClick(el.dataset.d);
  else if (a === 'cal-pick') { closeSheets(); calOpenEvent(el.dataset.id); }
  else if (a === 'cal-open') calOpenEvent(el.dataset.id);
  else if (a === 'cal-who') { const f = CAL.form, n = el.dataset.n; if (!f) return; if (n === 'Everyone') f.who = []; else f.who = f.who.includes(n) ? f.who.filter(x => x !== n) : [...f.who, n]; calFormPaint(); }
  else if (a === 'cal-del') {
    const f = CAL.form; if (!f || !f.id) return;
    askConfirm(`Delete ${f.title}?`, f.rep && f.rep !== 'none' ? 'This deletes every repeat of it from the family calendar..' : 'This deletes it from the family calendar.', 'Delete', async () => {
      S.cal = Object.assign({}, S.cal, { events: calList().filter(x => x.id !== f.id) }); closeSheets(); render();
      try { await saveFin(); toast(`Deleted ${f.title}.`); } catch {}
    });
  }
});
document.addEventListener('change', e => { if (['cal-allday', 'cal-rem', 'cal-morn'].includes(e.target.id)) calFormPaint(); });
document.addEventListener('submit', async e => {
  const f = e.target;
  if (f.id === 'cal-people-form') {
    e.preventDefault();
    const names = [...new Set($('#cal-people').value.split(',').map(x => x.trim().slice(0, 30)).filter(x => x && x.toLowerCase() !== 'everyone'))].slice(0, 10);
    S.layout = Object.assign({}, S.layout, { calPeople: names }); render(); if (railPop === 'gear') paintPop();
    try { await saveFin('layout'); toast(names.length ? 'Family members saved.' : 'Family members cleared.'); } catch {}
  }
  else if (f.id === 'cal-form') {
    e.preventDefault(); if (CAL.saving) return;
    const x = calReadForm(), err = $('#cal-err');
    if (!x.title) { err.textContent = 'Add what the event is.'; err.hidden = false; return; }
    if (!x.date) { err.textContent = 'Pick a date.'; err.hidden = false; return; }
    CAL.saving = true; const btn = $('#cal-save'); btn.disabled = true;
    try { CAL.view = [parseISO(x.date).getFullYear(), parseISO(x.date).getMonth()]; await calSave(x); closeSheets(); toast(calDone(x, x.id ? 'Saved' : 'Added')); }
    catch { err.textContent = 'Couldn\'t save it to OneDrive. Check you\'re online and try again.'; err.hidden = false; }
    finally { CAL.saving = false; btn.disabled = false; }
  }
});

/* ---------- birthdays on the family calendar (#calendar): kept with the events in the data file (S.cal.bdays).
   Each: { id, name, day, month (1-12), year (null if not known), address, group, rel, alert (days before, 0 = none), phone }.
   Shown every year on its date (29 Feb shows on 28 Feb in other years) with the age they turn when the year is known.
   Alerts: the bell and the Due bar from `alert` days before; with `phone` on, also the 09:00 phone job (rid bd:<id>,
   name, age and date only: never the address). ---------- */
const BD = { form: null, saving: false, group: 'All' };
const BD_GROUPS = ['Family', 'Friends', 'Work', 'Other'];
const BD_COL = { Family: 'hc3', Friends: 'hc2', Work: 'hc6', Other: 'hc4' };
const BD_ALERTS = [[0, 'No alert'], [1, 'On the day'], [3, '3 days before'], [7, '1 week before'], [10, '10 days before'], [14, '2 weeks before'], [21, '3 weeks before']];
const BD_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const BD_ICON = '<svg class="bd-ic" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 21v-8H4v8M2 21h20M7 13V9h10v4M12 9V6M12 3.5v.5"/></svg>';
const bdList = () => ((S.cal && S.cal.bdays) || []).filter(b => b && b.id && b.name && b.day && b.month);
const bdLeap = y => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
function bdDateIn(b, y) { // b's birthday in year y, as an ISO date (29 Feb -> 28 Feb when y isn't a leap year)
  let d = +b.day; const m = +b.month; if (m === 2 && d === 29 && !bdLeap(y)) d = 28;
  return `${y}-${pad(m)}-${pad(d)}`;
}
function bdNext(b, from) { // the next birthday on or after `from`
  const y = +from.slice(0, 4), k = bdDateIn(b, y); return k >= from ? k : bdDateIn(b, y + 1);
}
const bdAge = (b, k) => b.year ? +k.slice(0, 4) - +b.year : null;
const bdCol = b => BD_COL[b.group] || BD_COL.Other;
const bdOn = k => bdList().filter(b => bdDateIn(b, +k.slice(0, 4)) === k).sort((a, b) => a.name.localeCompare(b.name));
const bdLabel = (b, k) => { const a = bdAge(b, k); return `${b.name}'s birthday${a != null && a >= 0 ? ` (${a})` : ''}`; };
const bdChip = (b, k) => { const a = bdAge(b, k); return `<button type="button" class="cal-ev bd-ev ${bdCol(b)}" data-act="bd-open" data-id="${esc(b.id)}" title="${esc(bdLabel(b, k))}">${BD_ICON} ${esc(b.name)}${a != null && a >= 0 ? ' ' + a : ''}</button>`; };
const bdUp = (b, k) => { const a = bdAge(b, k); return `<button type="button" class="cal-up bd-up ${bdCol(b)}" data-act="bd-open" data-id="${esc(b.id)}"><i></i><span><b>${BD_ICON} ${esc(bdLabel(b, k))}</b><small>${esc([b.rel, b.group].filter(Boolean).join(' · ') || 'Birthday')}${a != null && a >= 0 ? ` · turns ${a}` : ''}</small></span></button>`; };
function bdDue() { // birthdays inside their alert time, for the bell, the Due bar and (if phone) due-list.json
  const t0 = todayISO(), out = [];
  for (const b of bdList()) {
    const n = +b.alert || 0; if (!n) continue;
    const k = bdNext(b, t0), days = daysUntil(k);
    const r = { rid: (b.phone ? 'bd:' : 'bdl:') + b.id, label: bdLabel(b, k), detail: [b.rel, b.group].filter(Boolean).join(' · ') || 'Birthday', date: k, days, lead: n + 1, kind: 'bd', bdId: b.id, tag: 'Birthday' };
    if (b.phone) r.plead = Math.max(1, n);
    out.push(r);
  }
  return out;
}
function bdPanel() {
  const t0 = todayISO(), all = bdList().map(b => ({ b, k: bdNext(b, t0) })).sort((x, y) => x.k.localeCompare(y.k) || x.b.name.localeCompare(y.b.name));
  const groups = BD_GROUPS.filter(g => all.some(x => (x.b.group || 'Other') === g));
  if (BD.group !== 'All' && !groups.includes(BD.group)) BD.group = 'All';
  const shown = all.filter(x => BD.group === 'All' || (x.b.group || 'Other') === BD.group);
  const row = ({ b, k }) => { const d = daysUntil(k), a = bdAge(b, k);
    return `<div class="bd-row ${bdCol(b)}"><button type="button" class="bd-main" data-act="bd-open" data-id="${esc(b.id)}"><i></i><span><b>${esc(b.name)}</b>
      <small>${esc(calDay(k))} · ${d === 0 ? '<b class="bd-today">today</b>' : d === 1 ? 'tomorrow' : `in ${d} days`}${a != null && a >= 0 ? ` · turns ${a}` : ''}</small>
      ${b.rel || b.group ? `<small>${esc([b.rel, b.group].filter(Boolean).join(' · '))}</small>` : ''}</span></button>
      ${b.address ? `<button type="button" class="btn small bd-copy" data-act="bd-copy" data-id="${esc(b.id)}" aria-label="Copy ${esc(b.name)}'s address">Copy address</button>` : ''}</div>`; };
  const first = shown.slice(0, 8), rest = shown.slice(8);
  return `<section class="panel home-sec${collCls('cal-bdays')}"><div class="panel-h">${collH('cal-bdays', 'Birthdays', all.length ? String(all.length) : '')}<button type="button" class="btn small" data-act="bd-new">+ Add birthday</button></div><div class="coll-body">
    ${groups.length > 1 ? `<div class="sav-filter bd-filter" role="group" aria-label="Show">${['All', ...groups].map(g => `<button type="button" class="sf${BD.group === g ? ' on' : ''}" data-act="bd-group" data-g="${esc(g)}" aria-pressed="${BD.group === g}">${esc(g)}</button>`).join('')}</div>` : ''}
    ${shown.length ? `<div class="bd-rows">${first.map(row).join('')}</div>${rest.length ? `<details class="hol-past"><summary>Show all (${shown.length})</summary><div class="bd-rows">${rest.map(row).join('')}</div></details>` : ''}`
      : '<div class="empty">No birthdays yet. Use <b>+ Add birthday</b> to add one.</div>'}</div></section>`;
}
/* ---------- the birthday sheet ---------- */
function bdFill(f) {
  BD.form = f;
  $('#bd-title-h').textContent = f.id ? 'Birthday' : 'Add birthday';
  $('#bd-name').value = f.name || '';
  $('#bd-day').innerHTML = '<option value="">Day</option>' + Array.from({ length: 31 }, (_, i) => `<option value="${i + 1}">${i + 1}</option>`).join(''); $('#bd-day').value = f.day ? String(f.day) : '';
  $('#bd-month').innerHTML = '<option value="">Month</option>' + BD_MONTHS.map((m, i) => `<option value="${i + 1}">${m}</option>`).join(''); $('#bd-month').value = f.month ? String(f.month) : '';
  $('#bd-year').value = f.year || '';
  $('#bd-group').innerHTML = BD_GROUPS.map(g => `<option>${g}</option>`).join(''); $('#bd-group').value = f.group || 'Family';
  $('#bd-rel').value = f.rel || ''; $('#bd-address').value = f.address || '';
  $('#bd-alert').innerHTML = BD_ALERTS.map(([v, l]) => `<option value="${v}">${l}</option>`).join(''); $('#bd-alert').value = String(f.alert ?? 10);
  $('#bd-phone').checked = f.phone !== false;
  $('#bd-del').hidden = !f.id; $('#bd-err').hidden = true;
  bdPaint();
}
function bdPaint() {
  const n = +$('#bd-alert').value, ph = $('#bd-phone').checked, d = +$('#bd-day').value, m = +$('#bd-month').value, y = +$('#bd-year').value;
  $('#bd-phone-row').hidden = !n;
  let s = !n ? 'No alert. The birthday still shows on the calendar every year.' : `Alert ${n === 1 ? 'on the day' : n + ' days before and on the day'} in the bell and the Due bar${ph ? ', and on phones from the 09:00 job (name, age and date only)' : ''}.`;
  if (d && m) { const t0 = todayISO(), k = bdNext({ day: d, month: m }, t0), a = y ? +k.slice(0, 4) - y : null; s = `Next: ${calFull(k)}${a != null && a >= 0 ? `, turning ${a}` : ''}. ` + s; }
  $('#bd-sum').textContent = s;
}
function bdNew() { bdFill({ id: null, name: '', day: '', month: '', year: null, address: '', group: 'Family', rel: '', alert: 10, phone: true }); openSheet('bd-sheet'); }
function bdOpen(id) { const b = bdList().find(x => x.id === id); if (!b) return; closeSheets(); setTimeout(() => { bdFill(Object.assign({}, b)); openSheet('bd-sheet'); }, 0); }
function bdRead() {
  const yv = $('#bd-year').value.trim();
  return Object.assign({}, BD.form, { name: $('#bd-name').value.trim().slice(0, 60), day: +$('#bd-day').value || 0, month: +$('#bd-month').value || 0, year: yv ? +yv : null,
    group: $('#bd-group').value, rel: $('#bd-rel').value.trim().slice(0, 40), address: $('#bd-address').value.trim().slice(0, 300), alert: +$('#bd-alert').value || 0, phone: $('#bd-phone').checked });
}
function bdCheck(x) {
  if (!x.name) return 'Add their name.';
  if (!x.day || !x.month) return 'Pick the day and month of their birthday.';
  const dim = [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][x.month - 1];
  if (x.day > dim) return `${BD_MONTHS[x.month - 1]} only has ${dim} days.`;
  const ty = +todayISO().slice(0, 4);
  if (x.year != null && (!Number.isInteger(x.year) || x.year < 1900 || x.year > ty)) return `The year must be between 1900 and ${ty}, or blank if you don't know it.`;
  if (x.year && x.month === 2 && x.day === 29 && !bdLeap(x.year)) return `${x.year} wasn't a leap year, so there was no 29 February.`;
  if (x.year && bdDateIn(x, x.year) > todayISO()) return 'That date of birth is in the future.';
  return '';
}
document.addEventListener('click', e => {
  const el = e.target.closest('[data-act^="bd-"]'); if (!el) return;
  const a = el.dataset.act;
  if (a === 'bd-new') { e.preventDefault(); bdNew(); }
  else if (a === 'bd-open') { e.preventDefault(); e.stopPropagation(); bdOpen(el.dataset.id); }
  else if (a === 'bd-group') { BD.group = el.dataset.g; render(); }
  else if (a === 'bd-copy') {
    const b = bdList().find(x => x.id === el.dataset.id); if (!b || !b.address) return;
    (navigator.clipboard ? navigator.clipboard.writeText(`${b.name}\n${b.address}`) : Promise.reject()).then(() => toast(`Copied ${b.name}'s address.`), () => toast('Couldn\'t copy. Open the birthday and copy the address from there.', true));
  }
  else if (a === 'bd-del') {
    const f = BD.form; if (!f || !f.id) return;
    askConfirm(`Delete ${f.name}'s birthday?`, 'This removes it, with the address, from the family calendar.', 'Delete', async () => {
      S.cal = Object.assign({}, S.cal, { bdays: bdList().filter(x => x.id !== f.id) }); closeSheets(); render();
      try { await saveFin(); toast(`Deleted ${f.name}'s birthday.`); } catch {}
    });
  }
});
document.addEventListener('change', e => { if (['bd-alert', 'bd-phone', 'bd-day', 'bd-month'].includes(e.target.id)) bdPaint(); });
document.addEventListener('input', e => { if (e.target.id === 'bd-year') bdPaint(); });
document.addEventListener('submit', async e => {
  if (e.target.id !== 'bd-form') return;
  e.preventDefault(); if (BD.saving) return;
  const x = bdRead(), err = $('#bd-err'), msg = bdCheck(x);
  if (msg) { err.textContent = msg; err.hidden = false; return; }
  BD.saving = true; const btn = $('#bd-save'); btn.disabled = true;
  const b = { id: x.id || ('bd' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)), name: x.name, day: x.day, month: x.month, year: x.year, address: x.address, group: x.group, rel: x.rel, alert: x.alert, phone: !!x.phone };
  try {
    S.cal = Object.assign({}, S.cal, { bdays: [...bdList().filter(y => y.id !== b.id), b] }); render();
    await saveFin(); closeSheets(); toast(`${x.id ? 'Saved' : 'Added'} ${b.name}'s birthday (${b.day} ${BD_MONTHS[b.month - 1]}).`);
  } catch { err.textContent = 'Couldn\'t save it to OneDrive. Check you\'re online and try again.'; err.hidden = false; }
  finally { BD.saving = false; btn.disabled = false; }
});

/* ---------- holidays on the family calendar (#calendar): kept with the events in the dashboard's data file (S.cal.trips).
   A holiday holds its flights, hotels, cruise sailings and stops, parking, excursions, the companies it was booked with,
   and the payments (deposit, balance) with their due dates. Each holiday has its own colour on the calendar.
   Alerts (bell, Due bar, and the 09:00 phone alerts via due-list.json):
   - passport: red if a traveller's passport has expired by the last day of the holiday, amber if under 6 months are left then
   - balances still to pay: from 30 days before (phone: 14 days before and on the day)
   - flight check-in: the day before it opens and on the day (phone the same)
   The reader (holiday-read.js, loaded only when used) fills the form from pasted email text, .eml, PDF or a photo, on the device.
   ---------- */
const HOL = { form: null, saving: false, busy: false };
const HOL_COLS = ['Teal', 'Orange', 'Sky', 'Pink', 'Lime', 'Purple', 'Gold', 'Red'];
const HOL_COVERS = ['', 'Package (flights and hotel)', 'Flights', 'Hotel', 'Cruise', 'Parking', 'Excursions', 'Car hire', 'Transfers', 'Travel insurance', 'Other'];
const HOL_BOARDS = ['', 'Room only', 'Self catering', 'Bed and breakfast', 'Half board', 'Full board', 'All inclusive'];
const HOL_PARK = ['', 'Meet and greet', 'Park and ride', 'On airport', 'Off airport', 'Valet'];
const HOL_FUEL = ['', 'Full to full', 'Full to empty', 'Same to same', 'Pre-purchase'];
const HOL_XFER = ['', 'Private', 'Shared shuttle', 'Taxi', 'Hotel shuttle', 'Coach', 'Train or bus'];
// each section of the form: [field, label, type, options]; types: text, date, time, money, num, select, check, wide (text over the full width)
const HOL_SECT = {
  bookings: { title: 'Booked with', one: 'Company', add: 'Add a company', fields: [['company', 'Company', 'text'], ['covers', 'What it covers', 'select', HOL_COVERS], ['ref', 'Booking ref', 'text'], ['price', 'Total price (£)', 'money'], ['contact', 'Phone or website', 'wide']] },
  flights: { title: 'Flights', one: 'Flight', add: 'Add a flight', fields: [['date', 'Date', 'date'], ['no', 'Flight number', 'text'], ['from', 'From (airport)', 'text'], ['to', 'To (airport)', 'text'], ['dep', 'Departs', 'time'], ['arr', 'Lands', 'time'], ['arrDate', 'Lands on (if a later day)', 'date'], ['checkin', 'Check-in opens (hours before)', 'num'], ['terminal', 'Terminal', 'text'], ['airline', 'Airline', 'text'], ['seats', 'Seats', 'text'], ['bags', 'Bags (e.g. 2 × 23kg hold)', 'text'], ['company', 'Booked with', 'text'], ['ref', 'Booking ref', 'text']] },
  hotels: { title: 'Hotels', one: 'Hotel', add: 'Add a hotel', fields: [['name', 'Hotel name', 'wide'], ['address', 'Address', 'wide'], ['inDate', 'Check in', 'date'], ['inTime', 'From', 'time'], ['outDate', 'Check out', 'date'], ['outTime', 'By', 'time'], ['board', 'Board', 'select', HOL_BOARDS], ['room', 'Room', 'text'], ['company', 'Booked with', 'text'], ['ref', 'Booking ref', 'text'], ['price', 'Price (£)', 'money']] },
  cruises: { title: 'Cruise', one: 'Cruise', add: 'Add a cruise', fields: [['line', 'Cruise line', 'text'], ['ship', 'Ship', 'text'], ['cabin', 'Cabin', 'text'], ['company', 'Booked with', 'text'], ['ref', 'Booking ref', 'text'], ['price', 'Price (£)', 'money']],
    sub: { key: 'stops', title: 'Sailing dates and stops (first = embark, last = disembark)', add: 'Add a stop', fields: [['date', 'Date', 'date'], ['port', 'Port (or At sea)', 'text'], ['arrive', 'Arrives', 'time'], ['depart', 'Departs', 'time']] } },
  parking: { title: 'Parking', one: 'Parking', add: 'Add parking', fields: [['company', 'Company', 'text'], ['airport', 'Airport or car park', 'text'], ['type', 'Type', 'select', HOL_PARK], ['inDate', 'Drop off', 'date'], ['inTime', 'At', 'time'], ['outDate', 'Pick up', 'date'], ['outTime', 'At', 'time'], ['ref', 'Booking ref', 'text'], ['price', 'Price (£)', 'money']] },
  transfers: { title: 'Transfers', one: 'Transfer', add: 'Add a transfer', fields: [['date', 'Date', 'date'], ['time', 'Pick-up time', 'time'], ['from', 'From (e.g. airport)', 'text'], ['to', 'To (e.g. hotel)', 'text'], ['type', 'Type', 'select', HOL_XFER], ['company', 'Company', 'text'], ['ref', 'Booking ref', 'text'], ['contact', 'Driver or company phone', 'text'], ['price', 'Price (£)', 'money']] },
  cars: { title: 'Car hire', one: 'Car', add: 'Add car hire', fields: [['company', 'Company', 'text'], ['car', 'Car (group or model)', 'text'], ['pickPlace', 'Pick up at', 'wide'], ['pickDate', 'Pick up', 'date'], ['pickTime', 'At', 'time'], ['dropPlace', 'Drop off at (if different)', 'wide'], ['dropDate', 'Drop off', 'date'], ['dropTime', 'At', 'time'], ['fuel', 'Fuel policy', 'select', HOL_FUEL], ['excess', 'Excess (£)', 'money'], ['ref', 'Booking ref', 'text'], ['contact', 'Phone', 'text'], ['price', 'Price (£)', 'money']] },
  excursions: { title: 'Excursions', one: 'Excursion', add: 'Add an excursion', fields: [['date', 'Date', 'date'], ['time', 'Time', 'time'], ['title', 'What', 'wide'], ['location', 'Where (meeting point)', 'wide'], ['company', 'Booked with', 'text'], ['ref', 'Booking ref', 'text'], ['price', 'Price (£)', 'money']] },
  payments: { title: 'Payments and balances', one: 'Payment', add: 'Add a payment', fields: [['what', 'What (deposit, balance…)', 'text'], ['company', 'Pay to', 'text'], ['amount', 'Amount (£)', 'money'], ['due', 'Due by', 'date'], ['paid', 'Paid', 'check']] }
};
const HOL_LISTS = Object.keys(HOL_SECT);
const HOL_ISO = /^\d{4}-\d{2}-\d{2}$/;
const holTrips = () => ((S.cal && S.cal.trips) || []).filter(t => t && t.id);
const holId = p => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const holCol = t => 'hc' + ((+t.colour || 0) % HOL_COLS.length);
const holNum = v => { const n = parseFloat(String(v == null ? '' : v).replace(/[£,\s]/g, '')); return isFinite(n) ? n : null; };
const holShort = s => String(s || '').trim();

/* ---------- dates of a holiday ---------- */
function holDates(t) { // every date the holiday touches (payments not included: they're before it)
  const d = [t.start, t.end];
  for (const f of t.flights || []) d.push(f.date, f.arrDate);
  for (const h of t.hotels || []) d.push(h.inDate, h.outDate);
  for (const c of t.cruises || []) for (const s of c.stops || []) d.push(s.date);
  for (const p of t.parking || []) d.push(p.inDate, p.outDate);
  for (const x of t.transfers || []) d.push(x.date);
  for (const x of t.cars || []) d.push(x.pickDate, x.dropDate);
  for (const x of t.excursions || []) d.push(x.date);
  return d.filter(x => HOL_ISO.test(x || '')).sort();
}
function holSpan(t) { const d = holDates(t); return d.length ? { start: t.start && HOL_ISO.test(t.start) ? t.start : d[0], end: t.end && HOL_ISO.test(t.end) ? t.end : d[d.length - 1] } : null; }
const holNights = sp => Math.max(0, Math.round((parseISO(sp.end) - parseISO(sp.start)) / 864e5));
const holName = t => holShort(t.name) || holShort(t.dest) || 'Holiday';
const holSorted = () => holTrips().map(t => ({ t, sp: holSpan(t) })).filter(x => x.sp).sort((a, b) => a.sp.start.localeCompare(b.sp.start));
const holFlightLine = f => [holShort(f.no), [holShort(f.from), holShort(f.to)].filter(Boolean).join(' → ')].filter(Boolean).join(' ');
const stopLabel = (c, i) => { const n = (c.stops || []).length; return i === 0 && n > 1 ? 'Embark' : i === n - 1 && n > 1 ? 'Disembark' : ''; };

// what happens on a day: [{t, time, text, kind}] for the calendar cells, the day list and the itinerary
function holItemsOn(k, only) {
  const out = [];
  for (const t of only ? [only] : holTrips()) {
    for (const f of t.flights || []) {
      if (f.date === k) out.push({ t, time: f.dep || '', kind: 'flight', text: 'Flight ' + holFlightLine(f) + (f.terminal ? ` · terminal ${holShort(f.terminal)}` : '') + (f.arr ? ` · lands ${f.arr}${f.arrDate && f.arrDate !== f.date ? ' next day' : ''}` : '') });
      if (f.arrDate && f.arrDate !== f.date && f.arrDate === k) out.push({ t, time: f.arr || '', kind: 'flight', text: 'Lands ' + holFlightLine(f) });
      const ci = holCheckin(f); if (ci && ci.date === k) out.push({ t, time: ci.time, kind: 'checkin', text: `Check-in opens · ${holShort(f.no) || 'flight'}` });
    }
    for (const h of t.hotels || []) {
      if (h.inDate === k) out.push({ t, time: h.inTime || '', kind: 'hotel', text: 'Check in · ' + (holShort(h.name) || 'Hotel') });
      if (h.outDate === k) out.push({ t, time: h.outTime || '', kind: 'hotel', text: 'Check out · ' + (holShort(h.name) || 'Hotel') });
    }
    for (const c of t.cruises || []) (c.stops || []).forEach((s, i) => { if (s.date !== k) return;
      const lab = stopLabel(c, i), port = holShort(s.port) || 'Port';
      out.push({ t, time: (i === 0 ? s.depart : s.arrive) || s.depart || '', kind: 'cruise', text: (lab ? lab + ' · ' : /^at sea$/i.test(port) ? '' : 'Port · ') + port + (s.arrive && s.depart && i > 0 && i < c.stops.length - 1 ? ` (${s.arrive}–${s.depart})` : '') }); });
    for (const p of t.parking || []) {
      if (p.inDate === k) out.push({ t, time: p.inTime || '', kind: 'parking', text: 'Parking drop off · ' + (holShort(p.airport) || holShort(p.company) || 'car park') });
      if (p.outDate === k) out.push({ t, time: p.outTime || '', kind: 'parking', text: 'Parking pick up · ' + (holShort(p.airport) || holShort(p.company) || 'car park') });
    }
    for (const x of t.transfers || []) if (x.date === k) out.push({ t, time: x.time || '', kind: 'transfer', text: 'Transfer · ' + ([holShort(x.from), holShort(x.to)].filter(Boolean).join(' → ') || holShort(x.company) || 'pick-up') });
    for (const x of t.cars || []) { const co = holShort(x.company) || 'car hire';
      if (x.pickDate === k) out.push({ t, time: x.pickTime || '', kind: 'car', text: `Pick up hire car · ${co}${x.pickPlace ? ', ' + holShort(x.pickPlace) : ''}` });
      if (x.dropDate === k) out.push({ t, time: x.dropTime || '', kind: 'car', text: `Return hire car · ${co}${(x.dropPlace || x.pickPlace) ? ', ' + holShort(x.dropPlace || x.pickPlace) : ''}` }); }
    for (const x of t.excursions || []) if (x.date === k) out.push({ t, time: x.time || '', kind: 'excursion', text: (holShort(x.title) || 'Excursion') + (x.location ? ' · ' + holShort(x.location) : '') });
    for (const p of t.payments || []) if (!p.paid && p.due === k) out.push({ t, time: '', kind: 'pay', text: `${holShort(p.what) || 'Payment'} due · ${holName(t)}` + (holNum(p.amount) != null ? ' · ' + money(holNum(p.amount)) : '') });
  }
  return out.sort((a, b) => (a.time || '').localeCompare(b.time || ''));
}
// when online check-in opens: the departure time less the hours set on the flight (24 if not set; 0 = no reminder)
function holCheckin(f) {
  if (!f || !HOL_ISO.test(f.date || '') || !/^\d\d:\d\d$/.test(f.dep || '')) return null;
  const h = f.checkin === '' || f.checkin == null ? 24 : holNum(f.checkin); if (!h || h <= 0) return null;
  const d = parseISO(f.date); d.setHours(+f.dep.slice(0, 2), +f.dep.slice(3), 0, 0); d.setTime(d.getTime() - h * 3.6e6);
  return { date: isoOf(d), time: pad(d.getHours()) + ':' + pad(d.getMinutes()), at: d };
}

/* ---------- money ---------- */
function holMoney(t) {
  const priced = [...(t.bookings || []).map(b => b.price)].map(holNum).filter(n => n != null);
  const parts = ['flights', 'hotels', 'cruises', 'parking', 'transfers', 'cars', 'excursions'].flatMap(k => (t[k] || []).map(x => holNum(x.price))).filter(n => n != null);
  const total = priced.length ? priced.reduce((a, b) => a + b, 0) : parts.reduce((a, b) => a + b, 0);
  const pays = (t.payments || []).map(p => ({ p, n: holNum(p.amount) })).filter(x => x.n != null);
  const owed = pays.filter(x => !x.p.paid).reduce((a, x) => a + x.n, 0), paid = pays.filter(x => x.p.paid).reduce((a, x) => a + x.n, 0);
  return { total: priced.length || parts.length ? total : null, owed, paid, hasPays: pays.length > 0 };
}

/* ---------- passports: each traveller's expiry (Cover tab, Passports & licences) against the last day of the holiday ---------- */
function holTravellers(t) {
  const ids = idPeople(S.insurance || {}).filter(p => p.name && !/^Person \d$/.test(p.name));
  const who = (t.who || []).length ? t.who : ids.map(p => p.name);
  return who.map(n => ({ name: n, p: ids.find(p => p.name.toLowerCase() === String(n).toLowerCase()) || null }));
}
function holPassport(t, sp) {
  sp = sp || holSpan(t); if (!sp) return [];
  const six = parseISO(sp.end); six.setMonth(six.getMonth() + 6); const sixISO = isoOf(six), out = [];
  for (const { name, p } of holTravellers(t)) {
    const x = p && p.passport;
    if (!x) { out.push({ level: 'none', name, pid: p ? p.id : name, text: `No passport date for ${name}. Add it on the Cover tab (Passports and licences) so it can be checked.` }); continue; }
    if (x <= sp.end) out.push({ level: 'bad', name, pid: p.id, date: x, text: `${name}'s passport ${x < todayISO() ? 'has expired' : 'expires'} on ${fmtDate(x)}, ${x < sp.start ? 'before the holiday starts' : 'before the holiday ends'} (${fmtDate(sp.start)} to ${fmtDate(sp.end)}). Renew it before you travel.` });
    else if (x < sixISO) out.push({ level: 'warn', name, pid: p.id, date: x, text: `${name}'s passport expires on ${fmtDate(x)}, less than 6 months after you come home on ${fmtDate(sp.end)}. Many countries won't let you in with under 6 months left (Europe asks for 3). Check the entry rules.` });
  }
  return out;
}

/* ---------- reminders for the bell, the Due bar and the phone alerts (due-list.json): plead is the phone's lead time ---------- */
function holDue() {
  const out = [], t0 = todayISO(), now = Date.now();
  for (const { t, sp } of holSorted()) {
    if (sp.end < t0) continue;
    const nm = holName(t);
    for (const a of holPassport(t, sp)) {
      if (a.level === 'none') { out.push({ rid: `hol:np:${t.id}:${a.pid}`, label: `No passport date · ${a.name}`, detail: `Needed to check ${nm}`, date: sp.start, days: daysUntil(sp.start), lead: 1e5, kind: 'hol', tripId: t.id, tag: 'Check' }); continue; }
      out.push({ rid: `hol:pp:${t.id}:${a.pid}:${a.level}`, label: a.level === 'bad' ? `${a.name}'s passport runs out before ${nm}` : `${a.name}'s passport: under 6 months left after ${nm}`,
        detail: `Expires ${fmtDate(a.date)}`, date: sp.start, days: daysUntil(sp.start), lead: 1e5, plead: 400, kind: 'hol', tripId: t.id, tone: a.level === 'bad' ? 'bad' : 'warn' });
    }
  }
  for (const t of holTrips()) {
    const nm = holName(t);
    for (const p of t.payments || []) if (!p.paid && HOL_ISO.test(p.due || '') && daysUntil(p.due) >= -60)
      out.push({ rid: `hol:pay:${t.id}:${p.id}`, label: `${holShort(p.what) || 'Payment'} due · ${nm}`, detail: [holNum(p.amount) != null ? money(holNum(p.amount)) : '', holShort(p.company)].filter(Boolean).join(' · ') || 'Still to pay', date: p.due, days: daysUntil(p.due), lead: 30, plead: 14, kind: 'hol', tripId: t.id });
    for (const f of t.flights || []) { const c = holCheckin(f); if (!c) continue;
      const dep = parseISO(f.date); dep.setHours(+f.dep.slice(0, 2), +f.dep.slice(3)); if (dep.getTime() < now) continue;
      out.push({ rid: `hol:ci:${t.id}:${f.id}`, label: `Check-in opens ${c.time} · ${holShort(f.no) || 'flight'}${f.to ? ' to ' + holShort(f.to) : ''}`, detail: `${nm} · flight ${fmtDate(f.date)} ${f.dep}`, date: c.date, days: daysUntil(c.date), lead: 2, plead: 1, kind: 'hol', tripId: t.id }); }
  }
  return out;
}

/* ---------- the calendar page: bars, chips, the Holidays panel ---------- */
function holCell(k, gridStart) { // the coloured bars for holidays on day k
  const d = parseISO(k), mon = d.getDay() === 1;
  return holSorted().filter(({ sp }) => k >= sp.start && k <= sp.end).map(({ t, sp }) => {
    const s = k === sp.start, e = k === sp.end, label = s || mon || k === gridStart;
    return `<button type="button" class="hol-bar ${holCol(t)}${s ? ' s' : ''}${e ? ' e' : ''}" data-act="hol-open" data-id="${esc(t.id)}" title="${esc(holName(t))}: ${esc(fmtDate(sp.start))} to ${esc(fmtDate(sp.end))}">${label ? esc(holName(t)) : '&nbsp;'}</button>`;
  }).join('');
}
const holChip = it => `<button type="button" class="cal-ev hol-ev ${holCol(it.t)}" data-act="hol-open" data-id="${esc(it.t.id)}" title="${esc((it.time ? it.time + ' ' : '') + it.text)}">${it.time ? `<span class="cal-t">${esc(it.time)}</span> ` : ''}${esc(it.text)}</button>`;
const holUp = it => `<button type="button" class="cal-up hol-up ${holCol(it.t)}" data-act="hol-open" data-id="${esc(it.t.id)}"><i></i><span><b>${esc(it.text)}</b><small>${esc([it.time, holName(it.t)].filter(Boolean).join(' · '))}</small></span></button>`;
function holAlertBanner() { // passport problems for coming holidays, at the top of the Calendar page
  const t0 = todayISO(), rows = [];
  for (const { t, sp } of holSorted()) if (sp.end >= t0) for (const a of holPassport(t, sp)) if (a.level !== 'none') rows.push({ t, a });
  return rows.map(({ t, a }) => `<button type="button" class="banner hol-alert ${a.level}" data-act="hol-open" data-id="${esc(t.id)}" role="alert"><b>${a.level === 'bad' ? 'Passport alert' : 'Passport warning'} · ${esc(holName(t))}.</b> ${esc(a.text)}</button>`).join('');
}
// before, during or after the holiday: the panel and the details change with it
const holPhase = sp => { const t0 = todayISO(); return !sp ? 'none' : t0 < sp.start ? 'before' : t0 <= sp.end ? 'during' : 'after'; };
const plur = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
const holTel = v => /^\+?[\d\s()-]{6,}$/.test(v || '') ? `<a href="tel:${esc(v.replace(/[^\d+]/g, ''))}">${esc(v)}</a>` : esc(v || '');
const holMap = x => `<a class="hol-map" href="https://www.google.com/maps/search/?api=1&query=${encodeURIComponent([x.name, x.address].filter(Boolean).join(', '))}" target="_blank" rel="noopener">${esc(x.address)}</a>`;
const holDayOf = sp => `Day ${Math.round((parseISO(todayISO()) - parseISO(sp.start)) / 864e5) + 1} of ${holNights(sp) + 1}`;

/* ---------- "Ready to go": checks worked out from what's been entered, nothing extra is saved ----------
   tone: bad (sort it out), warn (to check), info (coming up), ok (done) */
function holReady(t, sp) {
  const out = [], add = (tone, text, detail, act, label) => out.push({ tone, text, detail: detail || '', act: act || '', label: label || '' });
  const edit = `data-act="hol-edit" data-id="${esc(t.id)}"`, fix = (tone, text, detail) => add(tone, text, detail, edit, 'Edit');
  const pp = holPassport(t, sp), who = holTravellers(t).map(x => x.name);
  for (const p of pp) add(p.level === 'bad' ? 'bad' : 'warn', p.level === 'none' ? `No passport date for ${p.name}` : p.level === 'bad' ? `${p.name}'s passport runs out too soon` : `${p.name}'s passport: under 6 months left`, p.text, 'data-act="go" data-r="insurance"', 'Open');
  if (!pp.length && who.length) add('ok', 'Passports are fine', who.join(', '));
  // payments
  const pays = t.payments || [], amt = p => (holShort(p.what) || 'Payment') + (holNum(p.amount) != null ? ' · ' + money(holNum(p.amount)) : '');
  for (const p of pays.filter(p => !p.paid)) {
    if (!HOL_ISO.test(p.due || '')) { fix('warn', `${amt(p)} has no due date`, 'It isn\'t marked as paid. Add the date to be reminded about it.'); continue; }
    const d = daysUntil(p.due); add(d < 0 ? 'bad' : d <= 14 ? 'warn' : 'info', `${amt(p)} ${d < 0 ? 'was due' : 'due'} ${fmtDate(p.due)}`, holShort(p.company));
  }
  if (pays.length && pays.every(p => p.paid)) add('ok', 'Everything is paid', '');
  // flights: online check-in
  const at = (d, h) => `${d} ${h || ''}`, fl = (t.flights || []).filter(f => HOL_ISO.test(f.date || '')).sort((x, y) => at(x.date, x.dep).localeCompare(at(y.date, y.dep)));
  const ci = fl.map(f => ({ f, c: holCheckin(f) })).find(x => x.c);
  if (ci) { const open = ci.c.at.getTime() <= Date.now(); add(open ? 'warn' : 'info', open ? `Check-in is open for ${holShort(ci.f.no) || 'your flight'}` : `Check-in opens ${calDay(ci.c.date)} ${ci.c.time}`, holFlightLine(ci.f)); }
  // details that haven't been filled in
  const gaps = [], need = (list, name, fields) => { for (const x of t[list] || []) { const m = fields.filter(([k]) => !holShort(x[k])).map(f => f[1]); if (m.length) gaps.push(`${name(x)}: ${m.join(', ')}`); } };
  const route = x => [holShort(x.from), holShort(x.to)].filter(Boolean).join(' → ');
  need('flights', f => 'Flight ' + (holShort(f.no) || route(f)), [['date', 'date'], ['dep', 'departure time']]);
  need('hotels', h => holShort(h.name) || 'Hotel', [['inDate', 'check-in date'], ['outDate', 'check-out date']]);
  need('parking', () => 'Parking', [['inDate', 'drop-off date'], ['inTime', 'drop-off time'], ['outDate', 'pick-up date'], ['outTime', 'pick-up time']]);
  need('transfers', x => 'Transfer' + (route(x) ? ' ' + route(x) : ''), [['date', 'date'], ['time', 'pick-up time']]);
  need('cars', () => 'Car hire', [['pickDate', 'pick-up date'], ['pickTime', 'pick-up time'], ['dropDate', 'drop-off date'], ['dropTime', 'drop-off time']]);
  need('excursions', x => holShort(x.title) || 'Excursion', [['date', 'date'], ['time', 'time']]);
  if (gaps.length) fix('warn', gaps.length === 1 ? 'A detail is missing' : 'Some details are missing', gaps.join('\n'));
  // nights with nowhere to stay (an overnight flight or a cruise counts as somewhere)
  const hot = t.hotels || [], stops = (t.cruises || []).map(c => (c.stops || []).map(x => x.date).filter(Boolean).sort());
  if (hot.every(h => h.inDate && h.outDate)) {
    const none = []; for (let k = sp.start, n = 0; k < sp.end && n < 120; k = addDays(k, 1), n++)
      if (!hot.some(h => h.inDate <= k && k < h.outDate) && !stops.some(d => d.length && d[0] <= k && k < d[d.length - 1]) && !fl.some(f => f.date === k && f.arrDate > k)) none.push(k);
    if (none.length) fix('warn', `${plur(none.length, 'night')} with nowhere to stay`, none.length === holNights(sp) ? 'No hotel or cruise dates added yet.' : none.slice(0, 5).map(calDay).join(', ') + (none.length > 5 ? ` and ${none.length - 5} more` : ''));
  }
  // times that can't both be right
  const first = fl.find(f => f.dep), last = fl.length > 1 ? fl[fl.length - 1] : null, land = last && last.arr ? at(last.arrDate || last.date, last.arr) : '';
  for (const p of t.parking || []) {
    if (first && p.inDate && (p.inDate > first.date || (p.inDate === first.date && p.inTime && p.inTime >= first.dep))) fix('bad', 'Parking drop-off is after your flight leaves', `Drop off ${calDay(p.inDate)}${p.inTime ? ' ' + p.inTime : ''}; the flight leaves ${calDay(first.date)} ${first.dep}. Check the booking.`);
    if (land && p.outDate && (p.outDate < land.slice(0, 10) || (p.outTime && at(p.outDate, p.outTime) < land))) fix('bad', 'Parking pick-up is before you land', `Pick up ${calDay(p.outDate)}${p.outTime ? ' ' + p.outTime : ''}; the flight lands ${calDay(land.slice(0, 10))} ${land.slice(11)}. Check the booking.`);
  }
  for (const h of hot) if (h.inDate && h.outDate && h.outDate <= h.inDate) fix('bad', `${holShort(h.name) || 'Hotel'}: check-out isn't after check-in`, `${calDay(h.inDate)} to ${calDay(h.outDate)}`);
  const nf = (t.files || []).length; if (nf) add('ok', `${plur(nf, 'booking document')} attached`, ''); else add('warn', 'No booking documents attached', 'Attach them under Booking documents to have them with you.');
  const rank = { bad: 0, warn: 1, info: 2, ok: 3 };
  return out.map((x, i) => ({ x, i })).sort((p, q) => rank[p.x.tone] - rank[q.x.tone] || p.i - q.i).map(o => o.x);
}
/* your own tick list for a holiday: t.checks = [{ id, text, done }]. Until it's first changed, the starting list below is shown and nothing is saved */
const HOL_CHECKS = ['Packing done', 'Passports packed', 'Travel insurance sorted', 'Money and cards', 'House locked up'];
const holChecks = t => Array.isArray(t.checks) ? t.checks.filter(c => c && c.id && c.text) : HOL_CHECKS.map((text, i) => ({ id: 'd' + (i + 1), text, done: false }));
function holChecksHtml(t, fold) { // fold: during the holiday it's tucked away, and left out if it was never used
  if (fold && !(t.checks || []).length) return '';
  const l = holChecks(t), n = l.filter(c => c.done).length, id = esc(t.id);
  const body = `${l.length ? `<div class="progress" role="progressbar" aria-label="Ticked off" aria-valuemin="0" aria-valuemax="${l.length}" aria-valuenow="${n}"><span style="width:${(n / l.length * 100).toFixed(0)}%"></span></div>
    <ul>${l.map(c => `<li class="${c.done ? 'done' : ''}"><button type="button" class="hol-tick" data-act="hol-tick" data-id="${id}" data-c="${esc(c.id)}" aria-pressed="${!!c.done}"><b class="tick ${c.done ? 'on' : ''}" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3.2"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg></b><span>${esc(c.text)}</span></button><button type="button" class="icon-btn" data-act="hol-unlist" data-id="${id}" data-c="${esc(c.id)}" aria-label="Remove ${esc(c.text)}" title="Remove">${TRASH}</button></li>`).join('')}</ul>` : '<p class="muted">Nothing on the list.</p>'}
    <form class="hol-list-add" data-id="${id}" autocomplete="off"><input type="text" maxlength="80" aria-label="Add an item to the list" placeholder="Add item" required><button class="btn small" type="submit">Add</button></form>`;
  const head = `${n} of ${l.length}`;
  return fold ? `<details class="hol-ready hol-list"><summary>Before you go · ${head} ticked</summary>${body}</details>`
    : `<section class="hol-ready hol-list" aria-label="Your list"><div class="hol-ready-h"><h4 class="hol-h">Your list</h4>${l.length ? `<span class="chip ${n === l.length ? 'good' : ''}">${head} ticked</span>` : ''}</div>${body}</section>`;
}
async function holSetChecks(id, fn, msg) { // fn gets the current list and returns the new one
  const t = holTrips().find(x => x.id === id); if (!t) return;
  const nt = Object.assign({}, t, { checks: fn(clone(holChecks(t))) });
  S.cal = Object.assign({}, S.cal, { trips: holTrips().map(x => x.id === id ? nt : x) }); render();
  try { await saveFin(); if (msg) toast(msg); } catch {}
}
document.addEventListener('submit', e => {
  const f = e.target.closest('.hol-list-add'); if (!f) return; e.preventDefault();
  const text = f.querySelector('input').value.trim(), id = f.dataset.id; if (!text) return;
  holSetChecks(id, l => [...l, { id: holId('k'), text, done: false }]);
  const i = document.querySelector('.hol-list-add input'); if (i) i.focus({ preventScroll: true }); // ready for the next one
});
const holTodo = list => list.filter(x => x.tone === 'bad' || x.tone === 'warn').length;
function holReadyHtml(t, sp) {
  const list = holReady(t, sp), n = holTodo(list), word = { bad: 'Problem', warn: 'To check', info: 'Coming up', ok: 'Done' };
  return `<section class="hol-ready" aria-label="Ready to go"><div class="hol-ready-h"><h4 class="hol-h">Ready to go</h4><span class="chip ${n ? 'warn' : 'good'}">${n ? `${n} to check` : 'All set'}</span></div>
    <ul>${list.map(x => `<li class="${x.tone}"><i aria-hidden="true">${{ bad: '!', warn: '!', info: '›', ok: '✓' }[x.tone]}</i><span><b><span class="sr-only">${word[x.tone]}: </span>${esc(x.text)}</b>${x.detail ? `<small>${esc(x.detail)}</small>` : ''}</span>${x.act ? `<button type="button" class="btn small" ${x.act} aria-label="${esc(x.label)}: ${esc(x.text)}">${esc(x.label)}</button>` : ''}</li>`).join('')}</ul></section>`;
}

/* ---------- a holiday day by day ---------- */
function holDayItems(t, k) { // what's on, then your own plan for the day
  const it = holItemsOn(k, t).filter(x => x.kind !== 'pay'), plan = holShort((t.days || {})[k]), line = (time, text, cls = '') => `<div class="hol-it${cls}"><span class="cal-t">${esc(time)}</span><span>${esc(text)}</span></div>`;
  return { any: !!(it.length || plan), html: it.map(x => line(x.time || '', x.text)).join('') + (plan ? line('', plan, ' hol-plan') : '') };
}
function holDaysHtml(t, sp) { // every day of the holiday, plus days outside it with something on (parking the night before, check-in opening)
  const days = [], extra = new Set([...holDates(t), ...(t.flights || []).map(holCheckin).filter(Boolean).map(c => c.date)].filter(d => d < sp.start || d > sp.end));
  for (let k = sp.start, n = 0; k <= sp.end && n < 120; k = addDays(k, 1), n++) days.push(k);
  for (const d of extra) if (holDayItems(t, d).any) days.push(d);
  const t0 = todayISO();
  return `<div class="hol-days">${days.sort().map(k => { const d = holDayItems(t, k), now = k === t0;
    return `<div class="hol-day${d.any ? '' : ' free'}${now ? ' now' : ''}"${now ? ' aria-current="date"' : ''}><div class="hol-day-h">${esc(calDay(k))}${now ? '<small>Today</small>' : ''}</div><div>${d.html || '<span class="muted">Free day</span>'}</div></div>`; }).join('')}</div>`;
}
function holNowHtml(t, sp) { // during the holiday: today, tomorrow, and what you might need to show or ring
  const t0 = todayISO(), day = (k, name) => { const d = holDayItems(t, k), w = holWhere(t, k); return `<section class="hol-today"><h4 class="hol-h">${name} · ${esc(calDay(k))}</h4>${w ? `<small>${esc(w)}</small>` : ''}${d.html || '<span class="muted">Nothing planned. A free day.</span>'}</section>`; };
  const tm = addDays(t0, 1), rows = [], add = (what, x, extra = '') => { if (holShort(x.ref) || holShort(x.contact) || extra) rows.push(`<div class="hol-hand"><b>${esc(what)}</b>${extra}${holShort(x.ref) ? `<span>Ref <b class="mono">${esc(holShort(x.ref))}</b></span>` : ''}${holShort(x.contact) ? `<span>${holTel(holShort(x.contact))}</span>` : ''}</div>`); };
  const on = d => !d || d >= t0; // still to come, today, or no date given
  for (const h of t.hotels || []) if (on(h.outDate)) add(holShort(h.name) || 'Hotel', h, h.address ? holMap(h) : '');
  for (const f of t.flights || []) if (on(f.arrDate || f.date)) add('Flight ' + holFlightLine(f), f);
  for (const c of t.cruises || []) { const d = (c.stops || []).map(x => x.date).filter(Boolean).sort().pop(); if (on(d)) add(holShort(c.ship) || holShort(c.line) || 'Cruise', c, c.cabin ? `<span>Cabin ${esc(c.cabin)}</span>` : ''); }
  for (const x of t.transfers || []) if (on(x.date)) add('Transfer' + (x.date ? ' ' + calDay(x.date) : ''), x);
  for (const x of t.cars || []) if (on(x.dropDate)) add(holShort(x.company) || 'Car hire', x);
  for (const x of t.excursions || []) if (on(x.date)) add(holShort(x.title) || 'Excursion', x);
  for (const x of t.parking || []) if (on(x.outDate)) add('Parking' + (x.airport ? ' · ' + holShort(x.airport) : ''), x);
  for (const b of t.bookings || []) add(holShort(b.company) || 'Booking', b);
  return day(t0, 'Today') + (tm <= sp.end || holDayItems(t, tm).any ? day(tm, 'Tomorrow') : '') + (rows.length ? `<h4 class="hol-h">Close to hand</h4><div class="hol-hands">${rows.join('')}</div>` : '');
}
function holPanel() {
  const t0 = todayISO(), all = holSorted(), next = all.filter(x => x.sp.end >= t0), past = all.filter(x => x.sp.end < t0).reverse();
  const card = ({ t, sp }) => {
    const m = holMoney(t), pp = holPassport(t, sp), bad = pp.some(a => a.level === 'bad'), warn = pp.some(a => a.level === 'warn'), d = daysUntil(sp.start), ph = holPhase(sp), todo = ph === 'before' ? holTodo(holReady(t, sp)) : 0, left = holChecks(t).filter(c => !c.done).length;
    const nextPay = (t.payments || []).filter(p => !p.paid && p.due).sort((a, b) => a.due.localeCompare(b.due))[0];
    return `<button type="button" class="hol-card ${holCol(t)}" data-act="hol-open" data-id="${esc(t.id)}"><i></i><span>
      <b>${esc(holName(t))}</b><small>${esc(fmtDate(sp.start, { day: 'numeric', month: 'short' }))} – ${esc(fmtDate(sp.end))} · ${holNights(sp)} night${holNights(sp) === 1 ? '' : 's'}${d > 0 ? ` · in ${plur(d, 'day')}` : sp.end >= t0 ? ` · <b>${holDayOf(sp)}</b>` : ''}</small>
      ${ph === 'during' ? [['Today', t0], ['Tomorrow', addDays(t0, 1)]].map(([l, k]) => { const it = holItemsOn(k, t).filter(x => x.kind !== 'pay').map(x => [x.time, x.text].filter(Boolean).join(' ')), plan = holShort((t.days || {})[k]); return it.length || plan ? `<small>${l}: ${esc([...it, plan].filter(Boolean).slice(0, 2).join(' · '))}</small>` : ''; }).join('') : ''}
      ${m.owed ? `<small class="hol-owe">${esc(money(m.owed))} still to pay${nextPay ? ' · next ' + esc(fmtDate(nextPay.due)) : ''}</small>` : m.hasPays ? '<small class="hol-paid">All paid</small>' : ''}
      ${bad ? '<small class="hol-pp bad">Passport alert</small>' : warn ? '<small class="hol-pp warn">Passport warning</small>' : ''}
      ${ph === 'before' ? `<small class="${todo ? 'hol-owe' : left ? '' : 'hol-paid'}">${todo ? `${plur(todo, 'thing')} to check` : left ? 'Bookings are ready' : 'Ready to go'}${left ? ` · ${left} left on your list` : ''}</small>` : ''}</span></button>`;
  };
  return `<section class="panel home-sec${collCls('cal-hols')}"><div class="panel-h">${collH('cal-hols', 'Holidays', next.length ? `${next.length} booked` : '')}<button type="button" class="btn small" data-act="hol-new">+ Add holiday</button></div><div class="coll-body">
    ${next.length ? `<div class="hol-cards">${next.map(card).join('')}</div>` : '<div class="empty">No holidays booked yet. Use <b>+ Add holiday</b> to add one, or to read it from a booking email or photo.</div>'}
    ${past.length ? `<details class="hol-past"><summary>Past holidays (${past.length})</summary><div class="hol-cards">${past.map(card).join('')}</div></details>` : ''}</div></section>`;
}

/* ---------- a holiday's details (the side panel) ---------- */
function holDetail(t) {
  const sp = holSpan(t), m = holMoney(t), ph = holPhase(sp), pp = ph === 'during' ? holPassport(t, sp).filter(a => a.level === 'bad') : [];
  const alerts = pp.map(a => `<div class="hol-alert-in bad" role="alert"><b>Passport alert</b>${esc(a.text)}</div>`).join('');
  const d = sp ? daysUntil(sp.start) : 0, count = ph === 'before' ? (d === 1 ? 'Tomorrow' : `${plur(d, 'day')} to go`) : ph === 'during' ? holDayOf(sp) : '';
  const head = `<div class="hol-head ${holCol(t)}"><i></i><div><b>${esc(holName(t))}</b>${t.dest && t.dest !== t.name ? `<span>${esc(t.dest)}</span>` : ''}
    <span>${sp ? `${esc(calFull(sp.start))} to ${esc(calFull(sp.end))} · ${plur(holNights(sp), 'night')}` : 'No dates yet'}</span>
    <span>${esc(holTravellers(t).map(x => x.name).join(', ') || 'Everyone')}</span></div>${count ? `<strong class="hol-count">${count}</strong>` : ''}</div>`;
  let cash = m.total != null || m.hasPays ? `<div class="hol-money"><div><span>Total</span><b>${m.total != null ? esc(money(m.total)) : '—'}</b></div><div><span>Paid</span><b>${esc(money(m.paid))}</b></div><div class="${m.owed ? 'owe' : ''}"><span>Still to pay</span><b>${esc(money(m.owed))}</b></div></div>` : '';
  const pays = (t.payments || []).slice().sort((a, b) => (a.due || '9').localeCompare(b.due || '9'));
  if (pays.length) cash += `<h4 class="hol-h">Payments</h4><div class="hol-pays">${pays.map(p => { const d = p.due ? daysUntil(p.due) : null, tone = p.paid ? 'good' : d != null && d < 0 ? 'bad' : d != null && d <= 14 ? 'warn' : '';
    return `<div class="hol-pay ${tone}"><span><b>${esc(holShort(p.what) || 'Payment')}${holNum(p.amount) != null ? ' · ' + esc(money(holNum(p.amount))) : ''}</b><small>${esc([p.company, p.due ? (p.paid ? 'was due ' : 'due ') + fmtDate(p.due) + (!p.paid && d != null ? ` (${dueWhen(d)})` : '') : ''].filter(Boolean).join(' · '))}</small></span>
      <button type="button" class="btn small${p.paid ? '' : ' primary'}" data-act="hol-paid" data-id="${esc(t.id)}" data-p="${esc(p.id)}">${p.paid ? 'Paid ✓' : 'Mark paid'}</button></div>`; }).join('')}</div>`;
  const days = sp ? `<h4 class="hol-h">Day by day</h4>${holDaysHtml(t, sp)}` : '';
  let h = '';
  const row = (l, v) => v ? `<div class="hol-kv"><span>${esc(l)}</span><b>${esc(v)}</b></div>` : '';
  const block = (title, list, fn) => list && list.length ? `<h4 class="hol-h">${title}</h4>${list.map(x => `<div class="hol-box">${fn(x)}</div>`).join('')}` : '';
  h += block('Flights', t.flights, f => `<b>${esc(holFlightLine(f) || 'Flight')}</b>${row('Date', f.date ? calFull(f.date) : '')}${row('Departs', f.dep)}${row('Lands', [f.arr, f.arrDate && f.arrDate !== f.date ? calDay(f.arrDate) : ''].filter(Boolean).join(' '))}${row('Terminal', f.terminal)}${row('Airline', f.airline)}${row('Seats', f.seats)}${row('Bags', f.bags)}${row('Check-in opens', (c => c ? `${calDay(c.date)} ${c.time}` : '')(holCheckin(f)))}${row('Booked with', f.company)}${row('Booking ref', f.ref)}`);
  h += block('Hotels', t.hotels, x => `<b>${esc(x.name || 'Hotel')}</b>${x.address ? holMap(x) : ''}${row('Check in', [x.inDate ? calFull(x.inDate) : '', x.inTime ? 'from ' + x.inTime : ''].filter(Boolean).join(' '))}${row('Check out', [x.outDate ? calFull(x.outDate) : '', x.outTime ? 'by ' + x.outTime : ''].filter(Boolean).join(' '))}${row('Board', x.board)}${row('Room', x.room)}${row('Booked with', x.company)}${row('Booking ref', x.ref)}${row('Price', holNum(x.price) != null ? money(holNum(x.price)) : '')}`);
  h += block('Cruise', t.cruises, c => `<b>${esc([c.line, c.ship].filter(Boolean).join(' · ') || 'Cruise')}</b>${row('Cabin', c.cabin)}${row('Booked with', c.company)}${row('Booking ref', c.ref)}${row('Price', holNum(c.price) != null ? money(holNum(c.price)) : '')}
    ${(c.stops || []).length ? `<table class="hol-stops"><thead><tr><th>Date</th><th>Port</th><th>Arrives</th><th>Departs</th></tr></thead><tbody>${c.stops.map((s, i) => `<tr><td>${esc(s.date ? calDay(s.date) : '')}</td><td>${esc(s.port || '')}${stopLabel(c, i) ? ` <small class="muted">${stopLabel(c, i)}</small>` : ''}</td><td>${esc(s.arrive || '')}</td><td>${esc(s.depart || '')}</td></tr>`).join('')}</tbody></table>` : ''}`);
  h += block('Parking', t.parking, p => `<b>${esc([p.company, p.airport].filter(Boolean).join(' · ') || 'Parking')}</b>${row('Type', p.type)}${row('Drop off', [p.inDate ? calFull(p.inDate) : '', p.inTime].filter(Boolean).join(' '))}${row('Pick up', [p.outDate ? calFull(p.outDate) : '', p.outTime].filter(Boolean).join(' '))}${row('Booking ref', p.ref)}${row('Price', holNum(p.price) != null ? money(holNum(p.price)) : '')}`);
  h += block('Transfers', t.transfers, x => `<b>${esc([x.from, x.to].filter(Boolean).join(' → ') || x.company || 'Transfer')}</b>${row('Pick-up', [x.date ? calFull(x.date) : '', x.time].filter(Boolean).join(' '))}${row('Type', x.type)}${row('Company', x.company)}${row('Booking ref', x.ref)}${x.contact ? (/^\+?[\d\s()-]{6,}$/.test(x.contact) ? `<div class="hol-kv"><span>Phone</span><b><a href="tel:${esc(x.contact.replace(/[^\d+]/g, ''))}">${esc(x.contact)}</a></b></div>` : row('Contact', x.contact)) : ''}${row('Price', holNum(x.price) != null ? money(holNum(x.price)) : '')}`);
  h += block('Car hire', t.cars, x => `<b>${esc([x.company, x.car].filter(Boolean).join(' · ') || 'Car hire')}</b>${row('Pick up', [x.pickDate ? calFull(x.pickDate) : '', x.pickTime, x.pickPlace].filter(Boolean).join(' '))}${row('Drop off', [x.dropDate ? calFull(x.dropDate) : '', x.dropTime, x.dropPlace].filter(Boolean).join(' '))}${row('Fuel', x.fuel)}${row('Excess', holNum(x.excess) != null ? money(holNum(x.excess)) : '')}${row('Booking ref', x.ref)}${x.contact ? (/^\+?[\d\s()-]{6,}$/.test(x.contact) ? `<div class="hol-kv"><span>Phone</span><b><a href="tel:${esc(x.contact.replace(/[^\d+]/g, ''))}">${esc(x.contact)}</a></b></div>` : row('Contact', x.contact)) : ''}${row('Price', holNum(x.price) != null ? money(holNum(x.price)) : '')}`);
  h += block('Excursions', t.excursions, x => `<b>${esc(x.title || 'Excursion')}</b>${row('When', [x.date ? calFull(x.date) : '', x.time].filter(Boolean).join(' '))}${row('Where', x.location)}${row('Booked with', x.company)}${row('Booking ref', x.ref)}${row('Price', holNum(x.price) != null ? money(holNum(x.price)) : '')}`);
  h += block('Booked with', t.bookings, b => `<b>${esc(b.company || 'Company')}</b>${row('Covers', b.covers)}${row('Booking ref', b.ref)}${row('Price', holNum(b.price) != null ? money(holNum(b.price)) : '')}${row('Contact', b.contact)}`);
  const notes = t.notes ? `<h4 class="hol-h">Notes</h4><p class="hol-notes">${esc(t.notes)}</p>` : '';
  const docs = `<h4 class="hol-h">Booking documents</h4>${G.viewer ? rowFiles('hol|' + t.id, t.files) || '<p class="muted">None attached.</p>' : filesHtml('hol|' + t.id, t.files)}`;
  const acts = `<div class="hol-acts"><button type="button" class="btn primary" data-act="hol-edit" data-id="${esc(t.id)}">Edit holiday</button>${sp ? `<button type="button" class="btn" data-act="itin-open" data-id="${esc(t.id)}">Print itinerary</button>` : ''}<button type="button" class="btn ghost danger" data-act="hol-del" data-id="${esc(t.id)}">Delete</button></div>`;
  // before: what's left to sort out; during: today first, money last; after: the record
  const order = ph === 'before' ? [head, holReadyHtml(t, sp), holChecksHtml(t), cash, docs, days, h, notes] : ph === 'during' ? [alerts, head, holNowHtml(t, sp), docs, days, h, notes, cash, holChecksHtml(t, true)] : [head, cash, days, h, notes, docs];
  return `<div class="hol-d">${order.join('')}${acts}</div>`;
}
function holDrawer() { // called by viewCalendar: the open holiday, if any
  const k = pickOf('calendar'); if (!k || !k.startsWith('hol:')) return;
  const list = holSorted(), t = holTrips().find(x => 'hol:' + x.id === k); if (!t) return;
  const keys = list.map(x => 'hol:' + x.t.id); if (!keys.includes(k)) keys.push(k);
  drawerSet({ page: 'calendar', k, keys, title: holName(t), body: holDetail(t) });
}
function holOpen(id) {
  const t = holTrips().find(x => x.id === id); if (!t) return;
  const sp = holSpan(t); closeSheets();
  if (sp && route() !== 'calendar') { const d = parseISO(sp.start); CAL.view = [d.getFullYear(), d.getMonth()]; }
  setPick('calendar', 'hol:' + id);
  if (route() !== 'calendar') location.hash = '#calendar'; else render();
}

/* ---------- QR code (byte mode, error correction M, versions 1–10, up to 213 characters), drawn as SVG. Built here so nothing is fetched. ---------- */
const QR = (() => {
  const EC = [null, [10, [[1, 16]]], [16, [[1, 28]]], [26, [[1, 44]]], [18, [[2, 32]]], [24, [[2, 43]]], [16, [[4, 27]]], [18, [[4, 31]]], [22, [[2, 38], [2, 39]]], [22, [[3, 36], [2, 37]]], [26, [[4, 43], [1, 44]]]];
  const ALIGN = [null, [], [6, 18], [6, 22], [6, 26], [6, 30], [6, 34], [6, 22, 38], [6, 24, 42], [6, 26, 46], [6, 28, 50]];
  const mul = (x, y) => { let z = 0; for (let i = 7; i >= 0; i--) { z = (z << 1) ^ ((z >>> 7) * 0x11d); z ^= ((y >>> i) & 1) * x; } return z & 255; };
  function rsDiv(deg) { const r = new Array(deg).fill(0); r[deg - 1] = 1; let root = 1; for (let i = 0; i < deg; i++) { for (let j = 0; j < deg; j++) { r[j] = mul(r[j], root); if (j + 1 < deg) r[j] ^= r[j + 1]; } root = mul(root, 2); } return r; }
  function rsRem(data, deg) { const dv = rsDiv(deg), r = new Array(deg).fill(0); for (const b of data) { const f = b ^ r.shift(); r.push(0); for (let i = 0; i < deg; i++) r[i] ^= mul(dv[i], f); } return r; }
  function make(text) {
    const bytes = [...new TextEncoder().encode(text)];
    let ver = 0, cap = 0;
    for (let v = 1; v <= 10; v++) { cap = EC[v][1].reduce((a, [n, d]) => a + n * d, 0); if (4 + (v < 10 ? 8 : 16) + 8 * bytes.length <= cap * 8) { ver = v; break; } }
    if (!ver) return null;
    const bits = [], put = (v, n) => { for (let i = n - 1; i >= 0; i--) bits.push((v >>> i) & 1); };
    put(4, 4); put(bytes.length, ver < 10 ? 8 : 16); for (const b of bytes) put(b, 8);
    put(0, Math.min(4, cap * 8 - bits.length)); while (bits.length % 8) bits.push(0);
    const data = []; for (let i = 0; i < bits.length; i += 8) data.push(bits.slice(i, i + 8).reduce((a, b) => (a << 1) | b, 0));
    for (let p = 0; data.length < cap; p ^= 1) data.push(p ? 0x11 : 0xec);
    const [ecn, groups] = EC[ver], blocks = []; let k = 0;
    for (const [n, d] of groups) for (let i = 0; i < n; i++) { const blk = data.slice(k, k + d); k += d; blocks.push({ d: blk, e: rsRem(blk, ecn) }); }
    const cw = [], maxD = Math.max(...blocks.map(b => b.d.length));
    for (let i = 0; i < maxD; i++) for (const b of blocks) if (i < b.d.length) cw.push(b.d[i]);
    for (let i = 0; i < ecn; i++) for (const b of blocks) cw.push(b.e[i]);
    const size = ver * 4 + 17, m = [...Array(size)].map(() => new Array(size).fill(false)), fn = [...Array(size)].map(() => new Array(size).fill(false));
    const set = (x, y, v) => { m[y][x] = v; fn[y][x] = true; };
    for (let i = 0; i < size; i++) { set(6, i, i % 2 === 0); set(i, 6, i % 2 === 0); }
    for (const [cx, cy] of [[3, 3], [size - 4, 3], [3, size - 4]]) for (let dy = -4; dy <= 4; dy++) for (let dx = -4; dx <= 4; dx++) { const x = cx + dx, y = cy + dy, dist = Math.max(Math.abs(dx), Math.abs(dy)); if (x >= 0 && x < size && y >= 0 && y < size) set(x, y, dist !== 2 && dist !== 4); }
    const al = ALIGN[ver], last = al.length - 1;
    al.forEach((ax, i) => al.forEach((ay, j) => { if ((i === 0 && j === 0) || (i === 0 && j === last) || (i === last && j === 0)) return; for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) set(ax + dx, ay + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1); }));
    const fmt = mask => { const d = mask; let r = d; for (let i = 0; i < 10; i++) r = (r << 1) ^ ((r >>> 9) * 0x537); const b = ((d << 10) | r) ^ 0x5412, g = i => ((b >>> i) & 1) === 1; // level M = 00
      for (let i = 0; i <= 5; i++) set(8, i, g(i)); set(8, 7, g(6)); set(8, 8, g(7)); set(7, 8, g(8)); for (let i = 9; i < 15; i++) set(14 - i, 8, g(i));
      for (let i = 0; i < 8; i++) set(size - 1 - i, 8, g(i)); for (let i = 8; i < 15; i++) set(8, size - 15 + i, g(i)); set(8, size - 8, true); };
    fmt(0);
    if (ver >= 7) { let r = ver; for (let i = 0; i < 12; i++) r = (r << 1) ^ ((r >>> 11) * 0x1f25); const b = (ver << 12) | r; for (let i = 0; i < 18; i++) { const v = ((b >>> i) & 1) === 1, a = size - 11 + (i % 3), c = Math.floor(i / 3); set(a, c, v); set(c, a, v); } }
    let i = 0;
    for (let right = size - 1; right >= 1; right -= 2) { if (right === 6) right = 5;
      for (let vert = 0; vert < size; vert++) for (let j = 0; j < 2; j++) { const x = right - j, up = ((right + 1) & 2) === 0, y = up ? size - 1 - vert : vert;
        if (!fn[y][x] && i < cw.length * 8) { m[y][x] = ((cw[i >>> 3] >>> (7 - (i & 7))) & 1) === 1; i++; } } }
    const MASK = [(x, y) => (x + y) % 2 === 0, (x, y) => y % 2 === 0, x => x % 3 === 0, (x, y) => (x + y) % 3 === 0, (x, y) => (Math.floor(x / 3) + Math.floor(y / 2)) % 2 === 0, (x, y) => (x * y) % 2 + (x * y) % 3 === 0, (x, y) => ((x * y) % 2 + (x * y) % 3) % 2 === 0, (x, y) => ((x + y) % 2 + (x * y) % 3) % 2 === 0];
    const flip = k => { for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) if (!fn[y][x] && MASK[k](x, y)) m[y][x] = !m[y][x]; };
    const score = () => { let p = 0, dark = 0; const line = get => { let run = 1, s = 0, h = []; for (let a = 0; a < size; a++) { const v = get(a); h.push(v ? 1 : 0); if (a && v === get(a - 1)) { run++; if (run === 5) s += 3; else if (run > 5) s++; } else run = 1; }
        const str = h.join(''); for (const pat of ['10111010000', '00001011101']) { let q = str.indexOf(pat); while (q >= 0) { s += 40; q = str.indexOf(pat, q + 1); } } return s; };
      for (let a = 0; a < size; a++) { p += line(b => m[a][b]) + line(b => m[b][a]); }
      for (let y = 0; y < size - 1; y++) for (let x = 0; x < size - 1; x++) { const c = m[y][x]; if (c === m[y][x + 1] && c === m[y + 1][x] && c === m[y + 1][x + 1]) p += 3; }
      for (const r of m) for (const c of r) if (c) dark++; p += (Math.ceil(Math.abs(dark * 20 - size * size * 10) / (size * size)) - 1) * 10; return p; };
    let best = 0, low = Infinity; for (let k = 0; k < 8; k++) { flip(k); fmt(k); const s = score(); if (s < low) { low = s; best = k; } flip(k); }
    flip(best); fmt(best);
    return { size, m, ver, mask: best };
  }
  function svg(text, px) { const q = make(text); if (!q) return ''; const n = q.size + 8; let d = '';
    for (let y = 0; y < q.size; y++) for (let x = 0; x < q.size; x++) if (q.m[y][x]) d += `M${x + 4} ${y + 4}h1v1h-1z`;
    return `<svg class="qr" viewBox="0 0 ${n} ${n}" width="${px}" height="${px}" shape-rendering="crispEdges" role="img" aria-label="QR code"><rect width="${n}" height="${n}" fill="#fff"/><path d="${d}" fill="#0f2537"/></svg>`; }
  return { make, svg, _rs: rsRem };
})();

/* ---------- printable itinerary: a preview over the page with its options, printed (or saved as PDF) with the browser's Print.
   Only sections that have something in them are offered, empty columns are left out, and free days in a row
   at the same place are joined into one line. ---------- */
const ITIN = { id: null, o: null };
const ITIN_KEY = 'household-finances-itin';
const itinD = iso => { const d = parseISO(iso); return `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}`; };
const itinDay = iso => `${calWk(parseISO(iso))} ${itinD(iso)}`;
function holPlace(h) { // a town from a hotel's address (the first part after the street without numbers), else the hotel's name
  const parts = String(h.address || '').split(',').map(s => s.trim()).filter(Boolean), town = parts.length > 1 ? parts.slice(1).find(p => !/\d/.test(p)) : '';
  return (town || (parts.length === 1 && !/\d/.test(parts[0]) ? parts[0] : '') || holShort(h.name)).slice(0, 40);
}
function holWhere(t, k) { // where you are on day k, for the itinerary's Location column
  for (const c of t.cruises || []) { const st = c.stops || [], i = st.findIndex(s => s.date === k); if (i >= 0) { const lab = stopLabel(c, i), port = holShort(st[i].port); return !port || /^at sea$/i.test(port) ? 'At sea' + (c.ship ? ' · ' + holShort(c.ship) : '') : port + (lab ? ` (${lab})` : ''); } }
  const fl = (t.flights || []).filter(f => f.date === k), inn = (t.hotels || []).find(h => h.inDate === k);
  if (inn) return holPlace(inn);
  if (fl.length) { const f = fl[fl.length - 1]; return [holShort(fl[0].from), holShort(f.to)].filter(Boolean).join(' → '); }
  const land = (t.flights || []).find(f => f.arrDate === k); if (land && holShort(land.to)) return holShort(land.to);
  const stay = (t.hotels || []).find(h => h.inDate && h.outDate && h.inDate <= k && k < h.outDate); if (stay) return holPlace(stay);
  for (const c of t.cruises || []) { const st = (c.stops || []).filter(s => s.date).map(s => s.date).sort(); if (st.length && k > st[0] && k < st[st.length - 1]) return 'At sea' + (c.ship ? ' · ' + holShort(c.ship) : ''); }
  return holShort(t.dest);
}
function itinSections(t) { // [key, title] of the sections this holiday has something for
  const has = k => (t[k] || []).length, out = [];
  if (has('flights') || has('transfers')) out.push(['flights', has('flights') && has('transfers') ? 'Flights & transfers' : has('flights') ? 'Flights' : 'Transfers']);
  if (has('hotels')) out.push(['hotels', 'Accommodation']);
  if (has('cruises')) out.push(['cruises', 'Cruise']);
  if (has('cars') || has('parking')) out.push(['cars', has('cars') && has('parking') ? 'Car hire & parking' : has('cars') ? 'Car hire' : 'Parking']);
  if (has('excursions')) out.push(['excursions', 'Excursions']);
  if (holSpan(t)) out.push(['days', 'Day-by-day itinerary']);
  if (has('payments')) out.push(['payments', 'Payments']);
  if (has('bookings') || (t.transfers || []).some(x => x.contact) || (t.cars || []).some(x => x.contact)) out.push(['contacts', 'Booking refs & contacts']);
  if (holShort(t.notes)) out.push(['notes', 'Notes']);
  return out;
}
function itinOpts(t) { // payments are only ticked when something is still to pay; other choices are remembered on this device
  let saved = {}; try { saved = JSON.parse(localStorage.getItem(ITIN_KEY) || '{}') || {}; } catch {}
  const secs = {}; for (const [k] of itinSections(t)) secs[k] = k === 'payments' ? holMoney(t).owed > 0 : !(saved.off || []).includes(k);
  return { secs, prices: !!saved.prices, refs: saved.refs !== false, join: saved.join !== false, qr: saved.qr !== false };
}
function itinHtml(t) {
  const o = ITIN.o, sp = holSpan(t), m = holMoney(t), on = k => o.secs[k];
  const pr = v => o.prices && holNum(v) != null ? money(holNum(v)) : '', ref = v => o.refs && holShort(v) ? 'Ref ' + esc(holShort(v)) : '';
  const tbl = (head, rows) => rows.length ? `<table><thead><tr>${head.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map(c => `<td>${c}</td>`).join('')}</tr>`).join('')}</tbody></table>` : '';
  const lines = (...a) => a.filter(Boolean).map((x, i) => i ? `<small>${x}</small>` : `<b>${x}</b>`).join('');
  const e = v => esc(holShort(v)), byDate = (a, k) => (a || []).slice().sort((x, y) => (x[k] || '9').localeCompare(y[k] || '9'));
  const tidy = (head, rows) => { const keep = head.map((_, i) => i === 0 || rows.some(r => r[i])); return tbl(head.filter((_, i) => keep[i]), rows.map(r => r.filter((_, i) => keep[i]))); };
  const route = x => e([holShort(x.from), holShort(x.to)].filter(Boolean).join(' → '));
  const body = {
    flights: () => {
      let h = tidy(['Date', 'Flight', 'Route', 'Times', 'Details'], byDate(t.flights, 'date').map(f => { const ci = holCheckin(f);
        return [f.date ? esc(itinDay(f.date)) : '', lines(e(f.no), e(f.airline)), route(f),
          lines(esc([f.dep && 'Departs ' + f.dep, f.arr && 'lands ' + f.arr + (f.arrDate && f.arrDate !== f.date ? ' (+1 day)' : '')].filter(Boolean).join(', ')), f.terminal ? 'Terminal ' + e(f.terminal) : '', ci ? `Check-in opens ${esc(calDay(ci.date))} ${ci.time}` : ''),
          lines(ref(f.ref), f.seats ? 'Seats ' + e(f.seats) : '', f.bags ? 'Bags ' + e(f.bags) : '')]; }));
      if ((t.transfers || []).length) h += ((t.flights || []).length ? '<h3>Transfers</h3>' : '') + tidy(['Date', 'Pick-up', 'From → to', 'Company', 'Details'], byDate(t.transfers, 'date').map(x =>
        [x.date ? esc(itinDay(x.date)) : '', e(x.time), route(x), lines(e(x.company), e(x.type)), lines(ref(x.ref), e(x.contact), esc(pr(x.price)))]));
      return h;
    },
    hotels: () => tidy(['Check-in – check-out', 'Property', 'Address', 'Details'], byDate(t.hotels, 'inDate').map(x =>
      [esc([x.inDate && itinD(x.inDate), x.outDate && itinD(x.outDate)].filter(Boolean).join(' – ')) + (x.inDate && x.outDate ? `<small>${(n => n + (n === 1 ? ' night' : ' nights'))(holNights({ start: x.inDate, end: x.outDate }))}</small>` : ''),
       lines(e(x.name), e(x.board), e(x.room)), e(x.address), lines(ref(x.ref), x.inTime ? 'Check in from ' + e(x.inTime) : '', x.outTime ? 'Check out by ' + e(x.outTime) : '', esc(pr(x.price)))])),
    cruises: () => (t.cruises || []).map(c => `<div class="itin-kv">${[['Ship', [c.ship, c.line].filter(Boolean).join(' · ')], ['Cabin', c.cabin], ['Booking ref', o.refs ? c.ref : ''], ['Price', pr(c.price)]].filter(x => x[1]).map(([a, b]) => `<span><i>${esc(a)}</i>${esc(b)}</span>`).join('')}</div>`
      + tidy(['Date', 'Port', 'Arrives', 'Departs'], (c.stops || []).map((s, i) => [s.date ? esc(itinDay(s.date)) : '', e(s.port) + (stopLabel(c, i) ? ` <small>${stopLabel(c, i)}</small>` : ''), i === 0 ? '' : e(s.arrive), i === c.stops.length - 1 ? '' : e(s.depart)]))).join(''),
    cars: () => tidy(['What', 'When', 'Where', 'Details'], [
      ...byDate(t.cars, 'pickDate').map(x => [lines('Car hire', e(x.company), e(x.car)), lines(x.pickDate ? esc('Pick up ' + itinDay(x.pickDate) + (x.pickTime ? ' ' + x.pickTime : '')) : '', x.dropDate ? esc('Return ' + itinDay(x.dropDate) + (x.dropTime ? ' ' + x.dropTime : '')) : ''),
        lines(e(x.pickPlace), x.dropPlace && x.dropPlace !== x.pickPlace ? 'Return to ' + e(x.dropPlace) : ''), lines(ref(x.ref), x.fuel ? 'Fuel: ' + e(x.fuel) : '', holNum(x.excess) != null ? 'Excess ' + esc(money(holNum(x.excess))) : '', e(x.contact), esc(pr(x.price)))]),
      ...byDate(t.parking, 'inDate').map(x => [lines('Parking', e(x.company), e(x.type)), lines(x.inDate ? esc('Drop off ' + itinDay(x.inDate) + (x.inTime ? ' ' + x.inTime : '')) : '', x.outDate ? esc('Pick up ' + itinDay(x.outDate) + (x.outTime ? ' ' + x.outTime : '')) : ''), e(x.airport), lines(ref(x.ref), esc(pr(x.price)))])]),
    excursions: () => tidy(['Date', 'What', 'Meeting point', 'Details'], byDate(t.excursions, 'date').map(x => [x.date ? esc(itinDay(x.date)) + (x.time ? `<small>${e(x.time)}</small>` : '') : '', e(x.title), e(x.location), lines(e(x.company), ref(x.ref), esc(pr(x.price)))])),
    days: () => {
      const rows = [], ds = [...new Set([...(t.parking || []).flatMap(p => [p.inDate, p.outDate]), ...(t.transfers || []).map(x => x.date)].filter(d => d && (d < sp.start || d > sp.end)))];
      for (let k = sp.start, n = 0; k <= sp.end && n < 120; k = addDays(k, 1), n++) ds.push(k);
      for (const d of ds.sort()) {
        const it = holItemsOn(d, t).filter(x => x.kind !== 'pay' && x.kind !== 'checkin').map(x => ({ x, s: x.time || (/^Check in/.test(x.text) ? '23:59' : '00:00') })).sort((a, b) => a.s.localeCompare(b.s)).map(a => a.x), where = holWhere(t, d), last = rows[rows.length - 1];
        const plan = holShort((t.days || {})[d]), free = !it.length && !plan;
        if (free && o.join && last && last.free && last.where === where) { last.to = d; continue; }
        rows.push({ from: d, to: d, where, free, html: it.map(x => `<div>${x.time ? `<b>${esc(x.time)}</b> ` : ''}${esc(x.text)}</div>`).join('') + (plan ? `<div class="itin-plan">${esc(plan)}</div>` : '') });
      }
      return tbl(['Date', 'Location', 'Plan'], rows.map(r => [esc(itinDay(r.from)) + (r.to !== r.from ? `<small>to ${esc(itinDay(r.to))}</small>` : ''), esc(r.where), r.free ? `<span class="itin-free">${r.to !== r.from ? 'Free days' : 'Free day'}</span>` : r.html]));
    },
    payments: () => tidy(['Due', 'What', 'Pay to', 'Amount', 'Status'], byDate(t.payments, 'due').map(p => [p.due ? esc(itinD(p.due)) : '', e(p.what), e(p.company), holNum(p.amount) != null ? esc(money(holNum(p.amount))) : '', p.paid ? 'Paid' : '<b>To pay</b>']))
      + (m.hasPays ? `<p class="itin-sum">Paid ${esc(money(m.paid))} · still to pay <b>${esc(money(m.owed))}</b></p>` : ''),
    contacts: () => tidy(['Company', 'For', 'Booking ref', 'Phone or website'], [
      ...(t.bookings || []).map(b => [e(b.company), e(b.covers), o.refs ? e(b.ref) : '', e(b.contact)]),
      ...(t.transfers || []).filter(x => x.contact).map(x => [e(x.company || 'Transfer'), 'Transfer' + (x.date ? ' ' + esc(itinD(x.date)) : ''), o.refs ? e(x.ref) : '', e(x.contact)]),
      ...(t.cars || []).filter(x => x.contact).map(x => [e(x.company || 'Car hire'), 'Car hire', o.refs ? e(x.ref) : '', e(x.contact)])]),
    notes: () => `<p class="itin-notes">${esc(t.notes)}</p>`
  };
  const secs = itinSections(t).filter(([k]) => on(k));
  const places = [...new Set([...(t.hotels || []).map(holPlace), ...(t.cruises || []).flatMap(c => (c.stops || []).map(s => holShort(s.port)).filter(p => p && !/^at sea$/i.test(p)))].filter(Boolean))]
    .filter((p, i, a) => !a.slice(0, i).some(q => p.toLowerCase().includes(q.toLowerCase()))); // 'Philadelphia Airport' after 'Philadelphia' adds nothing
  const ship = (t.cruises || []).map(c => [c.ship, c.line].filter(Boolean).join(' · ')).filter(Boolean)[0];
  const who = holTravellers(t).map(x => x.name).join(', ');
  const tiles = [['Trip dates', sp ? `${itinD(sp.start)} – ${itinD(sp.end)}` : '', sp ? `${holNights(sp)} night${holNights(sp) === 1 ? '' : 's'}` : ''], ['Destinations', holShort(t.dest) || places.slice(0, 5).join(' • '), ''],
    ['Cruise ship', ship, ''], ['Travellers', who, '']].filter(x => x[1]);
  const qr = o.qr && ITIN.qr ? QR.svg(ITIN.qr, 84) : '';
  return `<div class="itin-page">
    <header class="itin-band"><h1>${esc(holName(t).toUpperCase())}</h1><p>${esc(['Travel itinerary', sp && `${itinD(sp.start)} – ${itinD(sp.end)}`, ship || holShort(t.dest)].filter(Boolean).join('  |  '))}</p></header>
    ${tiles.length || qr ? `<div class="itin-tiles">${tiles.map(([a, b, c]) => `<div><i>${esc(a)}</i><b>${esc(b)}</b>${c ? `<small>${esc(c)}</small>` : ''}</div>`).join('')}${qr ? `<div class="itin-qr">${qr}<span><i>Booking documents</i><small>Scan to open them in OneDrive</small></span></div>` : ''}</div>` : ''}
    ${secs.map(([k, title], i) => `<section class="itin-sec itin-${k}"><h2>${secs.length > 1 ? `<span>${i + 1}.</span> ` : ''}${esc(title)}</h2>${body[k]()}</section>`).join('')}
    <footer class="itin-foot">Printed ${esc(itinD(todayISO()))}. Check times and booking details with each company before you travel.</footer></div>`;
}
function itinPaint() {
  const t = holTrips().find(x => x.id === ITIN.id), box = $('#itin'); if (!t || !box) return;
  const o = ITIN.o;
  box.querySelector('.itin-opts').innerHTML = `<div class="itin-opt-h"><b>Print itinerary</b><span>Only sections with something in them are listed. Untick anything you don't need on paper.</span></div>
    <div class="itin-chks">${itinSections(t).map(([k, title]) => `<span class="itin-chk"><label class="check-row"><input type="checkbox" data-itin-sec="${k}"${o.secs[k] ? ' checked' : ''}> ${esc(title)}</label><button type="button" class="link-btn" data-act="itin-only" data-k="${k}" aria-label="Print only ${esc(title)}">only</button></span>`).join('')}<button type="button" class="btn small" data-act="itin-all">Tick all</button></div>
    <div class="itin-chks">${[['refs', 'Booking refs'], ['prices', 'Prices'], ['join', 'Join free days in a row'], ...(ITIN.qr ? [['qr', 'QR code to the booking documents']] : [])].map(([k, l]) => `<label class="check-row"><input type="checkbox" data-itin-o="${k}"${o[k] ? ' checked' : ''}> ${l}</label>`).join('')}</div>
    <div class="itin-btns"><button type="button" class="btn primary" data-act="itin-print">Print or save as PDF</button><button type="button" class="btn" data-act="itin-close">Close</button></div>`;
  box.querySelector('.itin-paper').innerHTML = itinHtml(t);
}
function itinOpen(id) {
  const t = holTrips().find(x => x.id === id); if (!t) return;
  ITIN.id = id; ITIN.o = itinOpts(t); ITIN.qr = null;
  holDocsUrl(t).then(u => { if (u && ITIN.id === id && QR.make(u)) { ITIN.qr = u; itinPaint(); } }, () => {});
  let box = $('#itin');
  if (!box) { box = document.createElement('div'); box.id = 'itin'; box.setAttribute('role', 'dialog'); box.setAttribute('aria-modal', 'true'); box.setAttribute('aria-label', 'Print itinerary'); box.innerHTML = '<div class="itin-opts"></div><div class="itin-paper"></div>'; document.body.appendChild(box); }
  box.hidden = false; box.scrollTop = 0; document.body.classList.add('itin-on'); itinPaint(); box.querySelector('[data-act="itin-print"]').focus();
}
// the OneDrive web address of the folder holding a holiday's booking documents (the first document's folder), for the printed QR code
async function holDocsUrl(t) {
  const f = (t.files || []).find(x => x.driveId && x.id && !goneIds.has(x.id)); if (!f || S.mode !== 'graph') return null;
  const a = await gfetch(`${GRAPH}/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}?$select=parentReference`); if (!a.ok) return null;
  const p = (await a.json()).parentReference || {}; if (!p.id) return null;
  const b = await gfetch(`${GRAPH}/drives/${encodeURIComponent(p.driveId || f.driveId)}/items/${encodeURIComponent(p.id)}?$select=webUrl`); if (!b.ok) return null;
  const u = (await b.json()).webUrl; return /^https:\/\//.test(u || '') ? u : null;
}
function itinClose() { const b = $('#itin'); if (b) b.hidden = true; document.body.classList.remove('itin-on'); ITIN.id = null; }
function itinSave() { const o = ITIN.o; if (o.one) return; try { localStorage.setItem(ITIN_KEY, JSON.stringify({ off: Object.keys(o.secs).filter(k => !o.secs[k] && k !== 'payments'), prices: o.prices, refs: o.refs, join: o.join, qr: o.qr })); } catch {} }
document.addEventListener('change', e => { const el = e.target; if (!el.closest || !el.closest('#itin') || !ITIN.o) return;
  if (el.dataset.itinSec) ITIN.o.secs[el.dataset.itinSec] = el.checked; else if (el.dataset.itinO) ITIN.o[el.dataset.itinO] = el.checked; else return;
  ITIN.o.one = false; itinSave(); const t = holTrips().find(x => x.id === ITIN.id); if (t) $('#itin .itin-paper').innerHTML = itinHtml(t); });
document.addEventListener('click', e => { const el = e.target.closest('[data-act^="itin-"]'); if (!el) return;
  if (el.dataset.act === 'itin-open') itinOpen(el.dataset.id); else if (el.dataset.act === 'itin-close') itinClose();
  else if (el.dataset.act === 'itin-only' || el.dataset.act === 'itin-all') { for (const k of Object.keys(ITIN.o.secs)) ITIN.o.secs[k] = el.dataset.act === 'itin-all' || k === el.dataset.k; ITIN.o.one = el.dataset.act === 'itin-only'; itinPaint(); }
  else if (el.dataset.act === 'itin-print') { const t = holTrips().find(x => x.id === ITIN.id), was = document.title; if (t) document.title = holName(t) + ' itinerary'; window.print(); document.title = was; } });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && document.body.classList.contains('itin-on')) { e.stopImmediatePropagation(); itinClose(); } }, true);

/* ---------- the form ---------- */
function holBlank() { return { id: null, name: '', dest: '', colour: holNextColour(), who: [], start: '', end: '', notes: '', bookings: [], flights: [], hotels: [], cruises: [], parking: [], transfers: [], cars: [], excursions: [], payments: [], days: {} }; }
function holNextColour() { const used = holTrips().map(t => +t.colour || 0); for (let i = 0; i < HOL_COLS.length; i++) if (!used.includes(i)) return i; return holTrips().length % HOL_COLS.length; }
function holCopy(t) { const f = JSON.parse(JSON.stringify(t)); for (const k of HOL_LISTS) f[k] = Array.isArray(f[k]) ? f[k] : []; f.who = Array.isArray(f.who) ? f.who : []; f.days = f.days && typeof f.days === 'object' && !Array.isArray(f.days) ? f.days : {}; return f; }
function holNewForm() { HOL.form = holBlank(); holPaintForm(true); openSheet('hol-sheet'); }
function holEditForm(id) { const t = holTrips().find(x => x.id === id); if (!t) return; HOL.form = holCopy(t); holPaintForm(false); openSheet('hol-sheet'); }
const HOL_CO = ['TUI', 'Jet2holidays', 'Jet2', 'easyJet holidays', 'easyJet', 'Ryanair', 'British Airways', 'British Airways Holidays', 'Virgin Atlantic', 'Virgin Holidays', 'loveholidays', 'On the Beach', 'lastminute.com', 'Expedia', 'Booking.com', 'Hotels.com', 'Airbnb', 'Trip.com', 'Kuoni', 'Hays Travel', 'Trailfinders', 'P&O Cruises', 'Royal Caribbean', 'MSC Cruises', 'Celebrity Cruises', 'Princess Cruises', 'Cunard', 'Norwegian Cruise Line', 'Virgin Voyages', 'Marella Cruises', 'Fred. Olsen', 'Holiday Extras', 'APH', 'Purple Parking', 'Airparks', 'Holiday Taxis', 'Hoppa', 'Suntransfers', 'Welcome Pickups', 'Hertz', 'Avis', 'Europcar', 'Enterprise', 'Sixt', 'Goldcar', 'Rentalcars.com', 'Viator', 'GetYourGuide', 'Klook'];
function holField(sec, i, j, [k, label, type, opts], row) {
  const path = j == null ? `${sec}.${i}.${k}` : `${sec}.${i}.stops.${j}.${k}`, id = 'hf-' + path.replace(/\./g, '-'), v = row[k] == null ? '' : row[k];
  if (type === 'check') return `<label class="check-row hol-chk"><input type="checkbox" id="${id}" data-f="${path}"${v ? ' checked' : ''}> ${esc(label)}</label>`;
  if (type === 'select') return `<div class="field"><label for="${id}">${esc(label)}</label><select id="${id}" data-f="${path}">${[...new Set([...opts, v])].map(o => `<option value="${esc(o)}"${o === v ? ' selected' : ''}>${esc(o || '—')}</option>`).join('')}</select></div>`;
  const it = type === 'date' ? 'date' : type === 'time' ? 'time' : 'text', im = type === 'money' ? ' inputmode="decimal"' : type === 'num' ? ' inputmode="numeric"' : '';
  const list = /company/.test(k) ? ' list="hol-cos"' : '';
  return `<div class="field${type === 'wide' ? ' wide' : ''}"><label for="${id}">${esc(label)}</label><input id="${id}" type="${it}"${im}${list} data-f="${path}" value="${esc(v)}" maxlength="200"${k === 'checkin' ? ' placeholder="24"' : ''}></div>`;
}
function holSection(sec) {
  const S_ = HOL_SECT[sec], rows = HOL.form[sec] || [];
  const body = rows.map((r, i) => `<div class="hol-row"><div class="hol-row-h"><b>${esc(S_.one)} ${rows.length > 1 ? i + 1 : ''}</b><button type="button" class="btn ghost small" data-act="hol-rm" data-s="${sec}" data-i="${i}">Remove</button></div>
    <div class="hol-grid">${S_.fields.map(f => holField(sec, i, null, f, r)).join('')}</div>
    ${S_.sub ? `<div class="hol-sub"><div class="flab">${esc(S_.sub.title)}</div>${(r.stops || []).map((s, j) => `<div class="hol-stop">${S_.sub.fields.map(f => holField(sec, i, j, f, s)).join('')}<button type="button" class="icon-btn hol-x" data-act="hol-rm-stop" data-i="${i}" data-j="${j}" aria-label="Remove this stop" title="Remove">×</button></div>`).join('')}
      <button type="button" class="btn small" data-act="hol-add-stop" data-i="${i}">+ ${esc(S_.sub.add)}</button></div>` : ''}</div>`).join('');
  return `<details class="hol-sec" data-sec="${sec}"${rows.length ? ' open' : ''}><summary>${esc(S_.title)}${rows.length ? ` <span class="chip">${rows.length}</span>` : ''}</summary>${body}<button type="button" class="btn small" data-act="hol-add" data-s="${sec}">+ ${esc(S_.add)}</button></details>`;
}
function holPaintForm(isNew) {
  const f = HOL.form, sh = $('#hol-form'), sc = sh ? sh.scrollTop : 0;
  const open = new Set([...document.querySelectorAll('#hol-body details[open]')].map(d => d.dataset.sec));
  $('#hol-title-h').textContent = f.id ? 'Edit holiday' : 'Add holiday';
  const ppl = calPeople().length ? calPeople() : idPeople(S.insurance || {}).map(p => p.name).filter(n => !/^Person \d$/.test(n));
  $('#hol-body').innerHTML = `
    <details class="hol-sec hol-read" data-sec="read"${isNew || open.has('read') ? ' open' : ''}><summary>Fill in from a booking email or photo</summary>
      <p class="note">Read on this device: nothing is sent anywhere. Check what it fills in below before saving.</p>
      <div class="field"><label for="hol-paste">Paste the booking email's text</label><textarea id="hol-paste" rows="4" placeholder="Open the confirmation email, select all, copy, and paste it here"></textarea></div>
      <div class="hol-read-acts"><button type="button" class="btn" data-act="hol-read-text">Read pasted text</button>
        <label class="btn file-btn">Upload email, PDF or photo<input type="file" id="hol-file" accept=".eml,.txt,.htm,.html,.pdf,image/*,message/rfc822" multiple hidden></label></div>
      <p class="note">On a phone: share the email as a PDF, or take a screenshot, then upload it here. Several files can go in at once.</p>
      <div class="hol-claude"><b>More accurate: ask Claude</b><p class="note">Copy the request, paste it into the free Claude app with the email or screenshot, then paste Claude's reply below.</p>
        <div class="hol-read-acts"><button type="button" class="btn" data-act="hol-copy-claude">Copy request for Claude</button></div>
        <div class="field"><label for="hol-json">Claude's reply</label><textarea id="hol-json" rows="3" placeholder='Paste the reply that starts with {'></textarea></div>
        <div class="hol-read-acts"><button type="button" class="btn" data-act="hol-read-json">Use Claude's reply</button></div></div>
      <p class="hol-read-msg" id="hol-read-msg" role="status" hidden></p>
    </details>
    <div id="hol-alerts"></div>
    <div class="hol-grid">
      <div class="field"><label for="hf-name">Holiday name</label><input id="hf-name" data-f="name" maxlength="80" value="${esc(f.name)}" placeholder="e.g. Majorca 2027"></div>
      <div class="field"><label for="hf-dest">Destination</label><input id="hf-dest" data-f="dest" maxlength="80" value="${esc(f.dest)}" placeholder="e.g. Alcudia, Majorca"></div>
      <div class="field"><label for="hf-start">First day</label><input id="hf-start" type="date" data-f="start" value="${esc(f.start)}"></div>
      <div class="field"><label for="hf-end">Last day</label><input id="hf-end" type="date" data-f="end" value="${esc(f.end)}"></div>
    </div>
    <p class="note hol-tip">Leave the days blank to use the flight, hotel and cruise dates.</p>
    <div class="field"><span class="flab">Colour on the calendar</span><div class="hol-cols" role="radiogroup" aria-label="Colour">${HOL_COLS.map((c, i) => `<button type="button" class="hol-col hc${i}${(+f.colour || 0) === i ? ' on' : ''}" data-act="hol-col" data-c="${i}" role="radio" aria-checked="${(+f.colour || 0) === i}" aria-label="${c}" title="${c}"></button>`).join('')}</div></div>
    <div class="field"><span class="flab">Who's going</span><div class="cal-who" role="group" aria-label="Who's going">${[...ppl, 'Everyone'].map(n => { const on = n === 'Everyone' ? !f.who.length : f.who.includes(n);
      return `<button type="button" class="cal-tag ${on ? (n === 'Everyone' ? 'cp-all' : calColour([n])) + ' on' : ''}" data-act="hol-who" data-n="${esc(n)}" aria-pressed="${on}">${esc(n)}</button>`; }).join('')}</div></div>
    ${HOL_LISTS.map(holSection).join('')}
    <details class="hol-sec" data-sec="days" id="hol-days"><summary>Day plans${Object.values(f.days || {}).filter(Boolean).length ? ` <span class="chip">${Object.values(f.days).filter(Boolean).length}</span>` : ''}</summary><div id="hol-days-body"></div></details>
    <div class="field"><label for="hf-notes">Notes</label><textarea id="hf-notes" data-f="notes" rows="3" maxlength="2000" placeholder="e.g. what to pack, things to remember">${esc(f.notes)}</textarea></div>
    <datalist id="hol-cos">${[...new Set([...holTrips().flatMap(t => HOL_LISTS.flatMap(k => (t[k] || []).map(x => x.company))), ...HOL_CO].filter(Boolean))].map(c => `<option value="${esc(c)}">`).join('')}</datalist>`;
  for (const d of document.querySelectorAll('#hol-body details.hol-sec')) if (open.has(d.dataset.sec)) d.open = true;
  holPaintDays(); $('#hol-days').addEventListener('toggle', holPaintDays);
  $('#hol-del').hidden = !f.id; $('#hol-del').dataset.id = f.id || ''; $('#hol-err').hidden = true;
  if (sh) sh.scrollTop = sc;
  holPaintAlerts();
}
function holPaintDays() { // one line per day of the holiday, for what you plan to do (shown in the day by day and the printed itinerary)
  const box = $('#hol-days-body'), f = HOL.form; if (!box || !f || !$('#hol-days').open) return;
  const sp = holSpan(holClean(f)); f.days = f.days || {};
  if (!sp) { box.innerHTML = '<p class="note">Add the dates, or a flight or hotel, first.</p>'; return; }
  let h = '', k = sp.start, n = 0;
  while (k <= sp.end && n++ < 120) { const id = 'hf-day-' + k, auto = holItemsOn(k, holClean(f)).filter(x => x.kind !== 'pay' && x.kind !== 'checkin').map(x => x.text).join(' · ');
    h += `<div class="field wide hol-dayplan"><label for="${id}">${esc(calDay(k))}${auto ? ` <small class="muted">${esc(auto.length > 70 ? auto.slice(0, 68) + '…' : auto)}</small>` : ''}</label><input id="${id}" data-f="days.${k}" value="${esc(f.days[k] || '')}" maxlength="300" placeholder="${auto ? 'Anything else planned?' : 'e.g. Old town walking tour, dinner at…'}"></div>`; k = addDays(k, 1); }
  box.innerHTML = '<p class="note">What you plan to do each day. Bookings above show on their own.</p>' + h;
}
function holPaintAlerts() { // the passport check, live as the dates change
  const el = $('#hol-alerts'); if (!el || !HOL.form) return;
  el.innerHTML = holPassport(HOL.form).map(a => `<div class="hol-alert-in ${a.level}" role="${a.level === 'bad' ? 'alert' : 'note'}"><b>${a.level === 'bad' ? 'Passport alert' : a.level === 'warn' ? 'Passport warning' : 'Passport'}</b>${esc(a.text)}</div>`).join('');
}
function holSet(path, v) {
  const p = path.split('.'); let o = HOL.form;
  for (let i = 0; i < p.length - 1; i++) { o = o[p[i]]; if (o == null) return; }
  o[p[p.length - 1]] = v;
}
document.addEventListener('input', e => { const el = e.target; if (!el.dataset || !el.dataset.f || !el.closest('#hol-form') || !HOL.form) return; holSet(el.dataset.f, el.type === 'checkbox' ? el.checked : el.value); if (/date|start|end|inDate|outDate|arrDate|due/i.test(el.dataset.f)) holPaintAlerts(); });
document.addEventListener('change', e => { const el = e.target; if (el.id === 'hol-file') { holReadFiles([...el.files]); el.value = ''; return; }
  if (!el.dataset || !el.dataset.f || !el.closest('#hol-form') || !HOL.form) return; holSet(el.dataset.f, el.type === 'checkbox' ? el.checked : el.value); holPaintAlerts(); });

/* ---------- tidy what was typed or read, before saving or merging ---------- */
const holTime = v => { const m = /^(\d{1,2})[:.]?(\d{2})$/.exec(String(v || '').trim()); return m && +m[1] < 24 && +m[2] < 60 ? pad(+m[1]) + ':' + m[2] : ''; };
function holClean(src) {
  const s = (v, n) => String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 200);
  const d = v => HOL_ISO.test(String(v || '').slice(0, 10)) ? String(v).slice(0, 10) : '';
  const m = v => { const n = holNum(v); return n == null || n < 0 || n > 1e6 ? '' : String(Math.round(n * 100) / 100); };
  const conv = { date: d, time: holTime, money: m, num: v => { const n = holNum(v); return n == null ? '' : String(Math.max(0, Math.min(720, Math.round(n)))); }, check: v => v === true || v === 'true', select: v => s(v, 60), text: v => s(v), wide: v => s(v, 300) };
  const row = (fields, r) => { const o = { id: s(r.id, 40) || holId('h') }; for (const [k, , type] of fields) o[k] = conv[type](r[k]); return o; };
  const out = { name: s(src.name, 80), dest: s(src.dest, 80), start: d(src.start), end: d(src.end), notes: s(src.notes, 2000), days: {} };
  if (src.days && typeof src.days === 'object') for (const [k, v] of Object.entries(src.days).slice(0, 400)) if (HOL_ISO.test(k) && s(v, 300)) out.days[k] = s(v, 300); // a plan for each day
  for (const k of HOL_LISTS) { const S_ = HOL_SECT[k];
    out[k] = (Array.isArray(src[k]) ? src[k] : []).filter(r => r && typeof r === 'object').slice(0, 40).map(r => { const o = row(S_.fields, r); if (S_.sub) o.stops = (Array.isArray(r.stops) ? r.stops : []).filter(x => x && typeof x === 'object').slice(0, 60).map(x => row(S_.sub.fields, x)); return o; }); }
  return out;
}
// adds what was read to the form: blank fields are filled, rows that are already there (same flight, hotel…) are completed, not doubled
const HOL_KEY = { bookings: r => (r.company + '|' + r.ref).toLowerCase(), flights: r => (r.no + '|' + r.date).replace(/\s/g, '').toLowerCase(), hotels: r => (r.name || '').toLowerCase().replace(/^the\s+|\W/g, ''), cruises: r => (r.ship || r.line || '').toLowerCase(),
  parking: r => (r.inDate + '|' + (r.company || '')).toLowerCase(), transfers: r => (r.date + '|' + (r.from || '') + '|' + (r.to || '')).toLowerCase(), cars: r => (r.pickDate + '|' + (r.company || '')).toLowerCase(), excursions: r => (r.date + '|' + (r.title || '')).toLowerCase(), payments: r => (r.what + '|' + r.due + '|' + r.amount).toLowerCase() };
function holMerge(src) {
  const f = HOL.form, p = holClean(src), n = {};
  for (const k of ['name', 'dest', 'start', 'end']) if (!f[k] && p[k]) f[k] = p[k];
  if (p.notes) f.notes = f.notes ? f.notes + '\n' + p.notes : p.notes;
  f.days = f.days || {}; for (const [k, v] of Object.entries(p.days)) if (!f.days[k]) f.days[k] = v;
  for (const k of HOL_LISTS) for (const r of p[k]) {
    const key = HOL_KEY[k](r), same = key.replace(/\|/g, '') && f[k].find(x => HOL_KEY[k](x) === key);
    if (same) { for (const [a, v] of Object.entries(r)) if (a !== 'id' && a !== 'stops' && v !== '' && v !== false && (same[a] === '' || same[a] == null)) same[a] = v;
      if (r.stops && r.stops.length && !(same.stops || []).length) same.stops = r.stops; }
    else { f[k].push(r); n[k] = (n[k] || 0) + 1; }
  }
  return n;
}
function holReadMsg(t, bad) { const el = $('#hol-read-msg'); if (!el) return; el.textContent = t; el.hidden = !t; el.className = 'hol-read-msg' + (bad ? ' bad' : ''); }
function holFoundText(n) {
  const names = { flights: ['flight', 'flights'], hotels: ['hotel', 'hotels'], cruises: ['cruise', 'cruises'], parking: ['parking booking', 'parking bookings'], transfers: ['transfer', 'transfers'], cars: ['car hire', 'car hires'], excursions: ['excursion', 'excursions'], payments: ['payment', 'payments'], bookings: ['company', 'companies'] };
  const l = Object.entries(n).filter(([, v]) => v).map(([k, v]) => `${v} ${names[k][v === 1 ? 0 : 1]}`);
  return l.length ? `Added ${l.join(', ')}. Check them below and fill any gaps before saving.` : 'Nothing new found to add. Fill it in below, or try Claude for a better read.';
}
function holAfterRead(n) { holPaintForm(false); holReadMsg(holFoundText(n)); for (const k of Object.keys(n)) { const d = document.querySelector(`#hol-body details[data-sec="${k}"]`); if (d) d.open = true; } }
let holReader = null;
function holLoadReader() { // holiday-read.js: the reader, only fetched the first time it's needed
  if (holReader) return holReader;
  holReader = new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'holiday-read.js?v=2026-12-21b'; s.onload = () => window.HolRead ? ok(window.HolRead) : no(new Error('reader')); s.onerror = () => { holReader = null; no(new Error('reader')); }; document.head.appendChild(s); });
  return holReader;
}
async function holReadText(text) {
  if (!text.trim()) return holReadMsg('Paste the email text first.', true);
  try { const R = await holLoadReader(); holAfterRead(holMerge(R.parse(text))); } catch { holReadMsg("Couldn't load the reader. Check you're online and try again.", true); }
}
async function holReadFiles(files) {
  if (!files.length || HOL.busy) return; HOL.busy = true;
  try {
    const R = await holLoadReader(); let text = '';
    for (const [i, f] of files.entries()) {
      holReadMsg(`Reading ${f.name}${files.length > 1 ? ` (${i + 1} of ${files.length})` : ''}…`);
      text += '\n' + await R.fileText(f, pct => holReadMsg(`Reading ${f.name}: ${pct}%…`));
    }
    if (!text.trim()) return holReadMsg("No words could be read from that. Try a clearer screenshot, or paste the email's text instead.", true);
    holAfterRead(holMerge(R.parse(text)));
  } catch (e) { holReadMsg(e && e.message === 'msg' ? "Outlook .msg files can't be read here. Forward the email to yourself and paste its text, or save it as a PDF." : "Couldn't read that file. Try a PDF or screenshot, or paste the email's text.", true); }
  finally { HOL.busy = false; }
}
const HOL_PROMPT = `Please read the holiday booking I've attached (email, PDF or screenshot) and reply with only a JSON object, no other text, in exactly this shape. Leave out anything that isn't in the booking. Dates as YYYY-MM-DD, times as HH:MM (24-hour, local time), prices as plain numbers in pounds. Don't include passenger names, passport or card numbers, or anyone's home address.
{"name":"short holiday name","dest":"destination",
"bookings":[{"company":"","covers":"Package (flights and hotel) | Flights | Hotel | Cruise | Parking | Excursions | Car hire | Transfers | Travel insurance | Other","ref":"","price":0,"contact":"phone or website"}],
"flights":[{"date":"","no":"","from":"airport","to":"airport","dep":"","arr":"","arrDate":"only if it lands on a later day","terminal":"","airline":"","seats":"","bags":"e.g. 1 x 23kg hold, cabin bag","company":"","ref":""}],
"hotels":[{"name":"","address":"","inDate":"","inTime":"","outDate":"","outTime":"","board":"Room only | Self catering | Bed and breakfast | Half board | Full board | All inclusive","room":"","company":"","ref":"","price":0}],
"cruises":[{"line":"","ship":"","cabin":"","company":"","ref":"","price":0,"stops":[{"date":"","port":"port, or At sea","arrive":"","depart":""}]}],
"parking":[{"company":"","airport":"","type":"Meet and greet | Park and ride | On airport | Off airport | Valet","inDate":"","inTime":"","outDate":"","outTime":"","ref":"","price":0}],
"transfers":[{"date":"","time":"pick-up time","from":"","to":"","type":"Private | Shared shuttle | Taxi | Hotel shuttle | Coach | Train or bus","company":"","ref":"","contact":"phone number","price":0}],
"cars":[{"company":"","car":"car group or model","pickPlace":"","pickDate":"","pickTime":"","dropPlace":"","dropDate":"","dropTime":"","fuel":"Full to full | Full to empty | Same to same | Pre-purchase","excess":0,"ref":"","contact":"phone","price":0}],
"excursions":[{"date":"","time":"","title":"","location":"meeting point","company":"","ref":"","price":0}],
"payments":[{"what":"Deposit, Balance, Instalment…","company":"","amount":0,"due":"","paid":true}]}`;
function holReadJson(text) {
  const a = text.indexOf('{'), b = text.lastIndexOf('}');
  if (a < 0 || b < a) return holReadMsg("That doesn't look like Claude's reply: it should start with {. Copy the whole reply and paste it again.", true);
  let j; try { j = JSON.parse(text.slice(a, b + 1)); } catch { return holReadMsg("Claude's reply couldn't be read. Ask Claude to send it again as JSON only, and paste it here.", true); }
  if (!j || typeof j !== 'object') return holReadMsg("Claude's reply couldn't be read.", true);
  holAfterRead(holMerge(j)); $('#hol-json').value = '';
}

/* ---------- saving ---------- */
async function holSaveForm() {
  if (HOL.saving) return; const err = $('#hol-err');
  const f = HOL.form, c = holClean(f);
  const old = f.id && holTrips().find(x => x.id === f.id);
  const t = Object.assign(c, { id: f.id || holId('hol'), colour: +f.colour || 0, who: (f.who || []).slice(0, 10) }, old && old.files && old.files.length ? { files: old.files } : {}, old && Array.isArray(old.checks) ? { checks: old.checks } : {});
  if (!t.name) t.name = t.dest || (t.flights[0] && t.flights[0].to) || (t.hotels[0] && t.hotels[0].name) || 'Holiday';
  const sp = holSpan(t);
  if (!sp) { err.textContent = 'Add the first day, or a flight, hotel or cruise date, so it can go on the calendar.'; err.hidden = false; return; }
  if (sp.end < sp.start) { err.textContent = 'The last day is before the first day.'; err.hidden = false; return; }
  HOL.saving = true; const btn = $('#hol-save'); btn.disabled = true;
  const before = S.cal;
  try {
    S.cal = Object.assign({}, S.cal, { trips: [...holTrips().filter(x => x.id !== t.id), t] });
    const d = parseISO(sp.start); CAL.view = [d.getFullYear(), d.getMonth()];
    await saveFin(); closeSheets(); HOL.form = null;
    const bad = holPassport(t, sp).filter(a => a.level === 'bad');
    setPick('calendar', 'hol:' + t.id); if (route() !== 'calendar') location.hash = '#calendar'; else render();
    if (bad.length) toast(`Passport alert: ${bad.map(a => a.name).join(' and ')}'s passport runs out before ${t.name} ends.`, true); else toast(`Saved ${t.name}.`);
  } catch { S.cal = before; render(); err.textContent = "Couldn't save it to OneDrive. Check you're online and try again."; err.hidden = false; }
  finally { HOL.saving = false; btn.disabled = false; }
}
async function holTogglePaid(id, pid) {
  const t = holTrips().find(x => x.id === id); if (!t) return; const p = (t.payments || []).find(x => x.id === pid); if (!p) return;
  const nt = holCopy(t); nt.payments.find(x => x.id === pid).paid = !p.paid;
  S.cal = Object.assign({}, S.cal, { trips: holTrips().map(x => x.id === id ? nt : x) }); render();
  try { await saveFin(); toast(!p.paid ? `${holShort(p.what) || 'Payment'} marked as paid.` : `${holShort(p.what) || 'Payment'} marked as not paid.`); } catch {}
}

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act^="hol-"]'); if (!el) return;
  const a = el.dataset.act, f = HOL.form;
  if (a === 'hol-new') { e.preventDefault(); holNewForm(); }
  else if (a === 'hol-open') { e.preventDefault(); e.stopPropagation(); holOpen(el.dataset.id); }
  else if (a === 'hol-edit') holEditForm(el.dataset.id);
  else if (a === 'hol-paid') holTogglePaid(el.dataset.id, el.dataset.p);
  else if (a === 'hol-tick') holSetChecks(el.dataset.id, l => l.map(c => c.id === el.dataset.c ? Object.assign(c, { done: !c.done }) : c));
  else if (a === 'hol-unlist') holSetChecks(el.dataset.id, l => l.filter(c => c.id !== el.dataset.c), 'Removed from the list.');
  else if (a === 'hol-del') { const t = holTrips().find(x => x.id === el.dataset.id); if (!t) return;
    askConfirm(`Delete ${holName(t)}?`, 'This deletes the holiday and everything in it (flights, hotels, payments) from the family calendar.', 'Delete', async () => {
      S.cal = Object.assign({}, S.cal, { trips: holTrips().filter(x => x.id !== t.id) }); setPick('calendar', null); render();
      try { await saveFin(); toast(`Deleted ${holName(t)}.`); } catch {} }); }
  else if (!f) return;
  else if (a === 'hol-col') { f.colour = +el.dataset.c; document.querySelectorAll('.hol-col').forEach(b => { const on = b === el; b.classList.toggle('on', on); b.setAttribute('aria-checked', on); }); }
  else if (a === 'hol-who') { const n = el.dataset.n; f.who = n === 'Everyone' ? [] : f.who.includes(n) ? f.who.filter(x => x !== n) : [...f.who, n]; holPaintForm(false); }
  else if (a === 'hol-add') { const s = el.dataset.s, r = { id: holId('h') }; if (s === 'cruises') r.stops = []; if (s === 'flights') r.checkin = '24'; f[s].push(r); holPaintForm(false); const d = document.querySelector(`#hol-body details[data-sec="${s}"]`); if (d) { d.open = true; const rows = d.querySelectorAll('.hol-row'); const last = rows[rows.length - 1]; if (last) { const i = last.querySelector('input,select'); if (i) i.focus(); } } }
  else if (a === 'hol-rm') { f[el.dataset.s].splice(+el.dataset.i, 1); holPaintForm(false); }
  else if (a === 'hol-add-stop') { const c = f.cruises[+el.dataset.i]; (c.stops = c.stops || []).push({ id: holId('s') }); holPaintForm(false); }
  else if (a === 'hol-rm-stop') { f.cruises[+el.dataset.i].stops.splice(+el.dataset.j, 1); holPaintForm(false); }
  else if (a === 'hol-read-text') holReadText($('#hol-paste').value);
  else if (a === 'hol-read-json') holReadJson($('#hol-json').value);
  else if (a === 'hol-copy-claude') { (navigator.clipboard ? navigator.clipboard.writeText(HOL_PROMPT) : Promise.reject()).then(() => holReadMsg('Copied. Paste it into Claude with the email or screenshot, then paste the reply below.'), () => { $('#hol-json').value = HOL_PROMPT; holReadMsg('Copy the request from the box below (it could not be copied automatically), then clear the box for the reply.'); }); }
});
document.addEventListener('submit', e => { if (e.target.id === 'hol-form') { e.preventDefault(); holSaveForm(); } });

const ROUTES = { overview: viewOverview, calendar: viewCalendar, property: viewProperty, solar: viewSolar, insurance: viewInsurance, pensions: viewPensions, home: viewHome, mortgage: viewMortgage, savings: viewSavings, documents: viewDocs }; // Budget merged into Overview; Transactions tab removed; Calendar added (12/2026)
const route = () => { const r = location.hash.replace('#', ''); return ROUTES[r] ? r : 'overview'; };
// when the balance was last set, as DD/MM/YY HH:MM (local time)
function stamp(iso) {
  const d = new Date(iso); if (isNaN(d)) return '';
  return `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${String(d.getFullYear()).slice(2)} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
const balSource = b => b.source === 'feed' ? `${LBL('bank')} feed` : b.source === 'bank' ? 'Bank sync' : 'Manual update';
const balLine = b => balSource(b) + ' ' + stamp(b.asOf);
function screen(html) { const m = $('#main'); m.dataset.view = ''; m.innerHTML = `<section class="panel gate">${html}</section>`; }
function setupMsg(t, bad) { const el = $('#setup-msg'); if (el) { el.textContent = t; el.className = 'gate-msg' + (bad ? ' bad' : ''); } }
function showSetup() {
  S.mode = 'setup';
  screen(`<h2>Connect your data file</h2>
    <p class="muted">Signed in as <b>${esc((G.account && G.account.username) || '')}</b>. No data file was found at <code>OneDrive › ${esc(CONFIG.filePath.replace(/\//g, ' › '))}</code>.</p>
    <div class="gate-opt"><h3>This is my dashboard</h3><p class="muted">Create the data file in your OneDrive. Then use <b>Restore a backup</b> in Settings (the cog) to bring your figures in.</p>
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
  setLastSub(r);
  document.querySelectorAll('#tabs a, #bottomnav a').forEach(a => { const g = a.dataset.r; a.setAttribute('aria-current', GROUP_OF[r] === g ? 'page' : 'false'); a.setAttribute('href', '#' + (GROUP_OF[r] === g ? r : lastSub(g))); });
  placeNav();
  document.body.classList.toggle('hide-vals', valsHidden()); showVals();
  renderDue(); feedDot();
  document.body.classList.toggle('ov-ro', ovLocked());
  const main = $('#main');
  // Keep half-edited budget inputs and focused fields intact when data arrives
  const ae = document.activeElement;
  const SEARCH_IDS = ['home-q', 'docs-q']; // the search box redraws as you type and keeps its focus
  const inDrawer = el => { const d = $('#drawer'); return !!(d && d.contains(el)); };
  if (main.dataset.view === r && (main.contains(ae) || inDrawer(ae)) && ae.matches('input,select,textarea') && !SEARCH_IDS.includes(ae.id)) { S.pendingRender = true; return; }
  S.pendingRender = false;
  let banner = '';
  if (S.mode === 'loading') {
    main.dataset.view = '';
    main.innerHTML = '<div class="empty" style="padding:60px 0">Loading your budget, balance and transactions…</div>';
    return;
  }
  if (r === 'overview' && G.viewer) banner += '<div class="banner ro-banner" role="note"><b>View only.</b> You can see the Overview but not change it. The other tabs can be edited as usual.</div>';
  if (S.mode === 'local') banner = '<div class="banner">Not connected to OneDrive yet (the page still needs its Microsoft client ID, see SETUP.md). Changes are kept in this browser only.</div>';
  banner += choiceBanner() + (r === 'overview' ? '' : goneBanner()); // the Overview lists these under Needs action
  if (r === 'insurance') banner += oldBanner();
  const qid = document.activeElement && SEARCH_IDS.includes(document.activeElement.id) ? document.activeElement.id : null;
  const selStart = qid ? document.activeElement.selectionStart : 0;
  main.dataset.view = r;
  drawerOut = null; // the view sets it if one of its cards is open
  main.innerHTML = subTabs(r) + banner + ROUTES[r]();
  if (r === 'documents') loadOrphans();
  paintDrawer();
  if (valsHidden()) { maskText(main); maskText($('#drawer')); }
  paintStrip();
  if (qid) { const q = document.getElementById(qid); if (q) { q.focus(); try { q.setSelectionRange(selStart, selStart); } catch {} } }
}

/* ---------- movement: one spring for panels, sheets, pop-ups and the toast ----------
   p runs from 0 (in place) to 1 (away). A new target starts from wherever p is now, at the speed it already has,
   so anything can be turned round half way. damping 1 settles without bounce; response is how quick it feels, in seconds. */
const CALM = matchMedia('(prefers-reduced-motion: reduce)');
const scrollHow = () => CALM.matches ? 'auto' : 'smooth';
function mover(draw, p = 1) {
  const m = { p, v: 0, raf: 0, set(x) { cancelAnimationFrame(m.raf); m.p = x; draw(x); }, to(target, o = {}) {
    cancelAnimationFrame(m.raf); if (o.v !== undefined) m.v = o.v;
    const w = 2 * Math.PI / (o.response || .34), z = o.damping || 1; let last = performance.now();
    const end = () => { m.p = target; m.v = 0; draw(target); if (o.done) o.done(); };
    if (document.hidden) { end(); return; }
    const step = now => {
      let dt = Math.min(.5, Math.max(0, (now - last) / 1000)); last = now;
      for (; dt > 0; dt -= .004) { const h = Math.min(dt, .004); m.v += (-w * w * (m.p - target) - 2 * z * w * m.v) * h; m.p += m.v * h; }
      if (Math.abs(m.p - target) < .0015 && Math.abs(m.v) < .03) { end(); return; }
      draw(m.p); m.raf = requestAnimationFrame(step);
    };
    draw(m.p); m.raf = requestAnimationFrame(step);
  } };
  return m;
}
const seen = p => String(Math.min(1, Math.max(0, 1 - p)));
// speed of a drag over its last 100 ms (px per second), and where a flick at that speed would coast to
function track() { let h = []; return { add(x) { const t = performance.now(); h.push([t, x]); h = h.filter(q => t - q[0] < 100); }, v() { const t = performance.now(); h = h.filter(q => t - q[0] < 100); if (h.length < 2) return 0; const a = h[0], b = h[h.length - 1]; return b[0] > a[0] ? (b[1] - a[1]) / (b[0] - a[0]) * 1000 : 0; } }; }
const coast = v => v / 1000 * .99 / (1 - .99);
const rubber = (x, size) => x * size * .55 / (size + .55 * Math.abs(x));
document.addEventListener('touchstart', () => {}, { passive: true }); // lets iPhone show the pressed look straight away
let lastPress = null; document.addEventListener('pointerdown', e => { lastPress = { x: e.clientX, y: e.clientY }; }, true);

/* ---------- details drawer: slides in from the right; full screen with a Back button on a phone ----------
   Views call drawerSet({ page, k, keys, title, body }) while drawing; render() then paints it here.
   Opening adds a history entry, so the browser's back (or the iPhone swipe from the left edge) closes it. */
let drawerOut = null, drawerShown = null, drawerHist = false, drawerMove = null;
const drawerSet = o => { drawerOut = o; };
const DR_BACK = '<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M15 5l-7 7 7 7"/></svg>';
const DR_PREV = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M15 6l-6 6 6 6"/></svg>';
const DR_NEXT = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>';
const DR_X = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
function drawerEl() {
  let back = $('#drawer-back'); if (back) return back;
  back = document.createElement('div'); back.id = 'drawer-back'; back.className = 'drawer-back'; back.hidden = true;
  back.innerHTML = '<div class="scrim"></div><aside class="drawer" id="drawer" role="dialog" aria-modal="true" tabindex="-1"></aside>';
  document.body.appendChild(back);
  back.addEventListener('click', e => { if (e.target === back) closeDrawer(); });
  back.addEventListener('focusout', () => setTimeout(() => { // catch up on a redraw skipped while a box had focus
    const ae = document.activeElement;
    if (S.pendingRender && !((back.contains(ae) || $('#main').contains(ae)) && ae.matches('input,select,textarea'))) render();
  }, 0));
  // added to the Home Screen there's no browser back gesture, so swipe right from the left edge to close
  const standalone = navigator.standalone || matchMedia('(display-mode: standalone)').matches;
  let sw = null; const dr = back.lastChild, scrim = back.firstChild;
  drawerMove = mover(p => { scrim.style.opacity = seen(p); if (CALM.matches) { dr.style.opacity = seen(p); dr.style.transform = ''; } else { dr.style.opacity = ''; dr.style.transform = p ? `translateX(${p * 100}%)` : ''; } });
  dr.addEventListener('touchstart', e => { const t = e.touches[0]; sw = standalone && t.clientX < 28 ? { x: t.clientX, y: t.clientY, on: false, tr: track() } : null; }, { passive: true });
  dr.addEventListener('touchmove', e => {
    if (!sw) return; const t = e.touches[0], dx = t.clientX - sw.x;
    if (!sw.on) { if (Math.abs(t.clientY - sw.y) > 10) { sw = null; return; } if (dx < 10) return; sw.on = true; sw.x = t.clientX; sw.tr.add(t.clientX); return; }
    sw.tr.add(t.clientX); drawerMove.set(Math.max(0, dx) / dr.offsetWidth);
  }, { passive: true });
  const swEnd = cancel => { if (!sw) return; const s = sw; sw = null; if (!s.on) return;
    const w = dr.offsetWidth, v = cancel ? 0 : s.tr.v(); drawerMove.v = v / w;
    if (!cancel && drawerMove.p * w + coast(v) > w / 2) closeDrawer(); else drawerMove.to(0); };
  dr.addEventListener('touchend', () => swEnd(false)); dr.addEventListener('touchcancel', () => swEnd(true));
  return back;
}
function paintDrawer() {
  const back = drawerEl(), dr = $('#drawer'), d = drawerOut;
  if (!d) {
    if (!back.hidden && !back.classList.contains('out')) { // slide away
      back.classList.add('out'); document.body.classList.remove('drawer-open');
      drawerMove.to(1, { done: () => { back.hidden = true; back.classList.remove('out'); dr.innerHTML = ''; } });
    }
    drawerShown = null; drawerHist = false; setWide(false); return;
  }
  const id = d.page + '|' + d.k, fresh = back.hidden || back.classList.contains('out'), same = drawerShown === id;
  const body = dr.querySelector('.drawer-b'), sc = same && body ? body.scrollTop : 0;
  const i = d.keys.indexOf(d.k), prev = d.keys[i - 1], next = d.keys[i + 1];
  dr.setAttribute('aria-label', d.title);
  dr.innerHTML = `<header class="drawer-h">
      <button type="button" class="drawer-bk" data-act="drawer-close">${DR_BACK}<span>Back</span></button>
      <h2>${esc(d.title)}</h2>
      <span class="drawer-nav">
        <button type="button" class="icon-btn drawer-wide" data-act="drawer-wide" aria-label="${inspWide ? 'Back to the side panel' : 'Open larger'}" title="${inspWide ? 'Back to the side panel' : 'Open larger'}">${inspWide ? DR_SHRINK : DR_GROW}</button>
        <button type="button" class="icon-btn drawer-x" data-act="drawer-close" aria-label="Close" title="Close">${DR_X}</button></span></header>
    <div class="drawer-b">${d.body}</div>`;
  dr.setAttribute('aria-modal', String(!DOCK.matches || inspWide));
  dr.querySelector('.drawer-b').scrollTop = sc;
  if (fresh) {
    back.classList.remove('out'); back.hidden = false; document.body.classList.add('drawer-open');
    drawerMove.to(0);
    dr.focus({ preventScroll: true });
    if (!drawerHist) { try { history.pushState({ drawer: 1 }, '', location.href); drawerHist = true; } catch {} }
  }
  drawerShown = id;
}
const DOCK = matchMedia('(min-width:1280px)'); // wide enough for the menu, the page and the details side by side; narrower than this the details slide over the page
let inspWide = false;
const DR_GROW = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 4h6v6M20 4l-8 8M10 20H4v-6"/></svg>';
const DR_SHRINK = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 10h-6V4M14 10l7-7M4 14h6v6M10 14l-7 7"/></svg>';
function setWide(on) { inspWide = !!on; document.body.classList.toggle('insp-wide', inspWide); }
// the most pressing reminder, pinned at the foot of the details panel
function closeDrawer(fromHistory) {
  const p = drawerShown && drawerShown.split('|')[0]; if (!p) return;
  if (drawerHist && !fromHistory) { history.back(); return; } // the popstate below does the closing
  drawerHist = false; setWide(false);
  setPick(p, null);
  render();
}
window.addEventListener('popstate', () => { if (drawerShown) { drawerHist = false; closeDrawer(true); } });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && drawerShown && ![...document.querySelectorAll('.sheet-back')].some(s => !s.hidden && !s.classList.contains('out'))) closeDrawer(); });

/* ---------- chart tooltips: any element with data-tip ---------- */
function tipEl() { let t = $('#chart-tip'); if (!t) { t = document.createElement('div'); t.id = 'chart-tip'; t.className = 'chart-tip'; t.hidden = true; document.body.appendChild(t); } return t; }
document.addEventListener('pointermove', e => {
  const el = e.target.closest && e.target.closest('[data-tip]'), t = tipEl();
  document.querySelectorAll('.sc-hit.on').forEach(x => x !== el && x.classList.remove('on'));
  if (!el) { t.hidden = true; return; }
  el.classList.add('on'); t.textContent = el.dataset.tip; t.hidden = false;
  const w = t.offsetWidth, x = Math.min(innerWidth - w - 8, Math.max(8, e.clientX + 14)), y = Math.max(8, e.clientY - t.offsetHeight - 12);
  t.style.left = x + 'px'; t.style.top = y + 'px';
});

/* ---------- sheets & toast ---------- */
let toastTimer;
const toastMove = mover(p => { const t = $('#toast'); t.style.opacity = seen(p); t.style.transform = `translate(-50%,${CALM.matches ? 0 : p * 18}px)`; });
function toast(msg, bad, btn) { const t = $('#toast'); t.textContent = msg;
  if (btn) { const b = document.createElement('button'); b.type = 'button'; b.textContent = btn.label; b.addEventListener('click', () => { b.disabled = true; btn.fn(); }); t.append(b); }
  t.className = 'toast' + (bad ? ' bad' : ''); t.hidden = false; toastMove.to(0); clearTimeout(toastTimer); toastTimer = setTimeout(() => toastMove.to(1, { done: () => { t.hidden = true; } }), btn ? 10000 : 3200); }
/* sheets rise from the bottom edge on a phone (and can be pulled back down by the handle or title); on a wider screen they grow from where you clicked */
const PHONE = matchMedia('(max-width:699px)'), sheetMoves = new Map();
function sheetMove(back) {
  let m = sheetMoves.get(back); if (m) return m;
  const sh = back.querySelector('.sheet'), scrim = document.createElement('div'), grab = document.createElement('div');
  scrim.className = 'scrim'; back.prepend(scrim); grab.className = 'grab'; grab.setAttribute('aria-hidden', 'true'); sh.prepend(grab);
  m = mover(p => {
    scrim.style.opacity = seen(p); const slide = PHONE.matches && !CALM.matches;
    sh.style.opacity = slide ? '' : seen(p);
    sh.style.transform = !p || CALM.matches ? '' : slide ? `translateY(${p * 100}%)` : `scale(${1 - .06 * p})`;
  });
  sheetMoves.set(back, m);
  let d = null;
  sh.addEventListener('input', () => { sh.dataset.typed = '1'; });
  sh.addEventListener('pointerdown', e => {
    if (!PHONE.matches || e.button > 0 || !e.target.closest('.grab,.sheet>h3')) return;
    const h = sh.offsetHeight; sh.setPointerCapture(e.pointerId); m.set(m.p); m.v = 0; // catches it even while it is still moving
    d = { id: e.pointerId, h, y: e.clientY - m.p * h, tr: track() }; d.tr.add(e.clientY);
  });
  sh.addEventListener('pointermove', e => {
    if (!d || e.pointerId !== d.id) return; d.tr.add(e.clientY); const y = e.clientY - d.y;
    m.set((y < 0 || sh.dataset.typed ? rubber(y, d.h) * (sh.dataset.typed ? .4 : 1) : y) / d.h); // with something typed it only gives a little, so nothing is lost
  });
  const up = e => {
    if (!d || e.pointerId !== d.id) return; const s = d, v = e.type === 'pointerup' ? s.tr.v() : 0; d = null;
    const typed = sh.dataset.typed, pulled = m.p * s.h + coast(v) > s.h / 2;
    m.v = typed ? 0 : v / s.h;
    if (pulled && !typed) closeSheets(); else m.to(0);
    if (typed && e.type === 'pointerup' && e.clientY - s.y > s.h / 4) toast('Save or Cancel first, so nothing you typed is lost.');
  };
  sh.addEventListener('pointerup', up); sh.addEventListener('pointercancel', up);
  return m;
}
function openSheet(id) {
  const back = $('#' + id), sh = back.querySelector('.sheet'), m = sheetMove(back);
  document.querySelectorAll('.sheet-back').forEach(s => { if (s !== back && !s.hidden) { if (sheetMoves.has(s)) sheetMoves.get(s).set(1); s.classList.remove('out'); s.hidden = true; } });
  delete sh.dataset.typed;
  if (back.hidden) { back.hidden = false; m.v = 0; m.set(1); sh.scrollTop = 0; sh.style.transformOrigin = ''; if (lastPress && !PHONE.matches) sh.style.transformOrigin = `${lastPress.x - (innerWidth - sh.offsetWidth) / 2}px ${lastPress.y - (innerHeight - sh.offsetHeight) / 2}px`; }
  back.classList.remove('out'); m.to(0);
  const f = back.querySelector('input:not([type=file]),select'); if (f) setTimeout(() => f.focus({ preventScroll: true }), 30);
}
function closeSheets() {
  document.querySelectorAll('.sheet-back').forEach(s => {
    if (s.hidden || s.classList.contains('out')) return;
    if (s.contains(document.activeElement)) document.activeElement.blur();
    s.classList.add('out'); sheetMove(s).to(1, { done: () => { s.hidden = true; s.classList.remove('out'); } });
  });
}
let confirmFn = null, delFns = null;
function askDelete(label, files, yes, no, ask) {
  const one = files.length === 1;
  $('#del-title').textContent = ask ? ask.title : `Delete ${label}?`;
  $('#del-body').textContent = ask ? ask.body : one ? 'Do you want to delete its document from OneDrive too?' : `Do you want to delete its ${files.length} documents from OneDrive too?`;
  $('#del-files').innerHTML = files.map(f => `<li>${DOCI}<span>${esc(f.name)}</span></li>`).join('');
  $('#del-yes').textContent = !files.length ? 'Yes, delete it' : one ? 'Yes, delete both' : 'Yes, delete them all';
  $('#del-no').hidden = !files.length; $('#del-no').textContent = ask ? 'Delete policy only' : 'No, delete card only';
  $('#del-cancel').textContent = ask ? 'Keep it' : 'Cancel';
  delFns = { yes, no, cancel: ask && ask.keep }; openSheet('del-sheet');
}
for (const k of ['yes', 'no', 'cancel']) $('#del-' + k).addEventListener('click', () => { const f = delFns && delFns[k]; delFns = null; closeSheets(); if (f) f(); });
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
  lineCtx = { id: it ? it.id : null, armed: false, was: it ? clone(it.was) || [] : [], amount: it ? Number(it.amount) || 0 : 0 };
  $('#line-keep').checked = true;
  $('#line-title').textContent = it ? 'Edit budget line' : 'Add budget line';
  $('#line-name').value = it ? it.name : '';
  const g = $('#line-group'); const grp = it ? it.group : ''; // new lines: you pick the section
  if (![...g.options].some(o => o.value === grp)) g.add(new Option(grp, grp));
  g.value = grp;
  $('#line-amount').value = it ? it.amount : '';
  $('#line-day').value = it && it.day ? it.day : '';
  $('#line-match').value = it && it.match ? it.match : ''; fillPayees(false);
  const del = $('#line-del'); del.hidden = !it; del.textContent = 'Delete line';
  lineFiles(); lineWas();
  openSheet('line-sheet');
}
// the earlier prices of a regular payment, and the box that keeps the old one when the amount changes. Nothing is saved until Save
function lineWas() {
  if (!lineCtx) return; const now = Math.round((parseFloat($('#line-amount').value) || 0) * 100) / 100;
  $('#line-keep-row').hidden = !(lineCtx.id && lineCtx.amount > 0 && now > 0 && now !== lineCtx.amount);
  $('#line-keep-t').textContent = `Price change: keep ${money(lineCtx.amount)} in Price changes. Untick if you're fixing a mistake.`;
  const l = lineCtx.was; $('#line-was').hidden = !l.length;
  $('#line-was').innerHTML = l.length ? `<span class="flab">Earlier prices</span><ul class="was-list">${l.slice().reverse().map(w => `<li><span><b>${esc(money(w.amount))}</b> until ${esc(fmtDate(w.to))}</span><button type="button" class="icon-btn" data-act="was-del" data-id="${esc(w.id)}" aria-label="Remove ${esc(money(w.amount))} until ${esc(fmtDate(w.to))}" title="Remove">${TRASH}</button></li>`).join('')}</ul>` : '';
}
$('#line-amount').addEventListener('input', lineWas);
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
  if (lineCtx.id) {
    const was = $('#line-keep-row').hidden || !$('#line-keep').checked ? lineCtx.was : wasAfter(lineCtx.was, lineCtx.amount, vals.amount), it = b.items.find(i => i.id === lineCtx.id) || {};
    Object.assign(it, vals); if (was.length) it.was = was; else delete it.was;
  }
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
  try { await saveFin(); toast(`Saved ${signed(t.amount)} · ${t.desc}`); } catch {}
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
const policyName = key => { if (key === 'house') return 'House insurance'; const v = ((S.insurance || {}).vehicles || []).find(x => x.policyKey === key); return v ? `Car insurance · ${v.owner || 'Car'}` : 'policy'; };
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
    $('#renew-title').textContent = `${ds.mode === 'add' ? 'Add policy' : 'Renewed'} · ${policyName(ds.key)}`;
    $('#renew-note').textContent = last.start ? `Last recorded: ${last.insurer || 'unknown'} from ${fmtDate(last.start)}. Add the policy you have now. Its start date sets the next renewal reminder.` : 'Add the policy you have now.';
    $('#renew-date-lab').textContent = 'Policy start date';
    $('#renew-date').value = last.start ? addYear(last.start) : '';
    $('#renew-ins').value = last.insurer || '';
    $('#renew-prem').value = '';
    $('#renew-prem-lab').textContent = ((ins.vehicles || []).find(x => x.policyKey === ds.key) || {}).premMonthly ? 'Premium per month (£)' : 'Premium (£)';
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
  const date = $('#renew-date').value; if (!date) return; let key = null;
  if (renewCtx.vid) {
    const v = (ins.vehicles || []).find(x => x.id === renewCtx.vid); if (!v) return;
    v[renewCtx.field] = date;
  } else {
    const prem = $('#renew-prem').value === '' ? null : Number($('#renew-prem').value);
    if (ins.ignore) delete ins.ignore[renewCtx.key];
    key = renewCtx.key; const had = (ins[key] || []).length;
    (ins[key] = ins[key] || []).push({ ...(had ? { askOld: true } : {}), start: date, insurer: $('#renew-ins').value.trim() || 'Unknown', premium: prem,
      policy: $('#renew-no').value.trim(), ncd: $('#renew-ncd').value === '' ? null : Number($('#renew-ncd').value),
      excess: $('#renew-excess').value === '' ? null : Number($('#renew-excess').value) });
  }
  S.insurance = ins; renewCtx = null; closeSheets(); render();
  try { await saveFin('insurance'); toast('Saved. The reminder now uses the new date.'); } catch {}
  if (key) askOldPolicy(key); // only asks if the new policy has started; otherwise a notice asks once it has
});

/* ---------- drag to reorder: budget lines, Overview boxes and Home sections (mouse, touch, keyboard) ---------- */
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
  sdrag = { id: item.dataset.sortItem, left: r.left, top: r.top, tx: track(), ty: track(), group: hdl.dataset.drag, item, ghost, marker, dx: e.clientX - r.left, dy: e.clientY - r.top, x: e.clientX, y: e.clientY, drop: null };
  document.body.classList.add('is-dragging');
  requestAnimationFrame(dragTick);
});
document.addEventListener('pointermove', e => {
  if (!sdrag) return;
  sdrag.x = e.clientX; sdrag.y = e.clientY;
  sdrag.tx.add(e.clientX); sdrag.ty.add(e.clientY);
  sdrag.ghost.style.translate = `${e.clientX - sdrag.dx - sdrag.left}px ${e.clientY - sdrag.dy - sdrag.top}px`;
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
  const b = box(near), grid = 'grid' in list.dataset, after = grid ? x > b.left + b.width / 2 : y > b.top + b.height / 2;
  sdrag.drop = { list, ref: near, after };
  if (grid) Object.assign(m.style, { left: ((after ? b.right : b.left) - 2) + 'px', top: b.top + 'px', width: '4px', height: b.height + 'px' }); // cards side by side: a line beside the card
  else Object.assign(m.style, { left: b.left + 'px', top: ((after ? b.bottom : b.top) - 2) + 'px', width: b.width + 'px', height: '' });
  m.hidden = (near === sdrag.item); // pointing at its own spot: no move
}
function endSort(cancel) {
  if (!sdrag) return;
  const d = sdrag; sdrag = null;
  d.marker.remove(); d.item.classList.remove('drag-src'); document.body.classList.remove('is-dragging');
  const before = orderKey(d.group);
  if (!cancel && d.drop && d.drop.ref !== d.item) {
    const { list, ref, after } = d.drop;
    if (!ref) list.appendChild(d.item); else list.insertBefore(d.item, after ? ref.nextSibling : ref);
  }
  if (orderKey(d.group) !== before) sortDrop(d.group); else render();
  settle(d, cancel);
}
// the lifted copy carries on at the speed you let go, sideways and up/down each on their own spring, and lands on the real card
function settle(d, cancel) {
  const land = document.querySelector(`[data-sort-item="${CSS.escape(d.id)}"]`), g = d.ghost;
  if (!land || CALM.matches) { g.remove(); return; }
  const to = land.getBoundingClientRect(), from = g.getBoundingClientRect(), x0 = from.left + from.width / 2 - to.left - to.width / 2, y0 = from.top - to.top;
  const bx = d.x - d.dx - d.left, by = d.y - d.dy - d.top; let x = x0, y = y0, n = 2;
  land.style.opacity = '0'; g.style.rotate = '0deg';
  const draw = () => { g.style.translate = `${bx + x - x0}px ${by + y - y0}px`; }, done = () => { if (!--n) { g.remove(); land.style.opacity = ''; } };
  const run = (from0, v, put) => { if (Math.abs(from0) < 1) { put(0); done(); return; } mover(p => { put(p * from0); draw(); }).to(0, { v: cancel ? 0 : Math.max(-30, Math.min(30, v / from0)), damping: .86, response: .3, done }); };
  run(x0, d.tx.v(), v => { x = v; }); run(y0, d.ty.v(), v => { y = v; });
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
  } else if (group === 'savings' || group === 'mortgage') {
    const shown = sortItems(lists[0]).map(x => x.dataset.sortItem);
    let full;
    if (group === 'savings') { const all = savDoc().accounts; full = savSorted(all, savOwners(all)).map(a => a.id); }
    else { const mo = mortDoc(); full = byLayout([...mo.items.map(m => 'loan:' + m.id), ...mo.properties.map(p => 'prop:' + p.id)], 'mortgage', k => k); }
    S.layout = Object.assign({}, S.layout, { [group]: mergeOrder(full, shown) }); render();
    try { await saveFin('layout'); toast('Card order saved.'); } catch {}
  } else if (group === 'home') {
    const h = clone(S.home) || {}; h.notes = h.notes || [];
    const prev = Object.assign({}, (S.layout && S.layout.homeCards) || {}), next = {}; let moved = false;
    for (const l of lists) {
      const g = l.dataset.group, keys = sortItems(l).map(x => x.dataset.sortItem);
      for (const k of keys) {
        if (k.startsWith('item:') !== (g === 'purchases')) { render(); toast(k.startsWith('item:') ? 'Purchases stay in Purchases.' : 'Cards you add can\'t go in Purchases.', true); return; }
        if (k.startsWith('note:')) { const n = h.notes.find(x => 'note:' + x.id === k); if (n && noteGroup(n) !== g) { n.group = g; moved = true; } }
      }
      next[g] = g === 'purchases' ? mergeOrder(homeOrder((h.items || []).map(i => 'item:' + i.id), 'purchases'), keys) : g === 'home' ? [...(prev.home || []).filter(k => k.startsWith('b:')), ...keys] : keys;
    }
    S.layout = Object.assign({}, S.layout, { homeCards: Object.assign(prev, next) });
    if (moved) S.home = h;
    render();
    try { await saveFin('layout'); if (moved) await saveHome(); toast(moved ? 'Card moved.' : 'Card order saved.'); } catch {}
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
  document.querySelectorAll('[data-act="theme"]').forEach(b => { b.innerHTML = THEME_ICONS[t] + `<span>${label}</span>`; b.title = `Colour mode: ${label}. Click to change.`; });
  const dark = t === 'dark' || (t === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.querySelector('meta[name="theme-color"]').setAttribute('content', dark ? '#0B0F17' : '#F6F7F9');
  if (document.querySelector('.pl-img')) render(); // the floor plans have a light and a dark copy
}
showTheme();
matchMedia('(prefers-color-scheme: dark)').addEventListener('change', showTheme);

const EYE_I = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>';
const EYE_OFF_I = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M3 3l18 18M10.6 5.1A10.6 10.6 0 0 1 12 5c6.5 0 10 7 10 7a17.6 17.6 0 0 1-3.2 4.1M6.6 6.6C3.8 8.4 2 12 2 12s3.5 7 10 7a9.7 9.7 0 0 0 5.4-1.6M9.9 9.9a3 3 0 0 0 4.2 4.2"/></svg>';
// £ amounts typed into notes and labels are masked too (on screen only; text boxes are blurred, never changed)
function maskText(root) {
  if (!root) return;
  const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, { acceptNode: n => n.parentElement.closest('textarea,script,style') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT });
  const re = /£\s?\d[\d,]*(\.\d+)?([km]\b)?/gi; let n;
  while ((n = w.nextNode())) if (re.test(n.nodeValue)) { re.lastIndex = 0; n.nodeValue = n.nodeValue.replace(re, '£xxx'); }
}
function showVals() {
  document.querySelectorAll('.vals-btn').forEach(b => { b.innerHTML = (hideVals ? EYE_OFF_I : EYE_I) + `<span>${hideVals ? 'Hidden' : 'Values'}</span>`; b.setAttribute('aria-pressed', String(hideVals)); b.title = hideVals ? 'Values are hidden. Click to show them.' : 'Hide £ values (Overview, Savings, Mortgage, Pension)'; });
}

/* ---------- rail pop-ups: Coming up (bell) and Settings (gear) ---------- */
let railPop = null;
const popMove = mover(p => { const el = $('#rail-pop'); el.style.opacity = seen(p); el.style.transform = p && !CALM.matches ? `scale(${1 - .08 * p})` : ''; });
// the daily jobs by the page they update; times come from jobTimes (change them at https://console.cron-job.org/jobs)
const JOBS = () => [
  { name: 'Overview', note: 'Bank balance', times: timesText('daily') },
  { name: 'Solar', note: 'Yesterday\'s figures from the battery system', times: timesText('daily') },
  { name: 'Cover', note: 'Car battery % and the phone alert', times: timesText('ev') },
  ...(hasAlertsJob() ? [{ name: 'Phone alerts', note: 'Coming-up dates and the bank connection', times: timesText('alerts') }] : [])
];
function paintPop() {
  const p = $('#rail-pop'); if (!p) return;
  if (railPop === 'bell') {
    p.setAttribute('aria-label', 'Coming up'); markDueSeen();
    p.innerHTML = `<div class="pop-h">Coming up</div>` + (dueList.length
      ? `<div class="pop-list">${dueList.map(r => `<div class="pop-row ${r.tone || (r.tag ? '' : dueTone(r.days))}"><button class="due-pill" ${dueAction(r)}><span>${esc(r.label)}<small>${esc(fmtDate(r.date))}</small></span><b>${esc(r.tag || dueWhen(r.days))}</b></button><button class="due-x" data-act="due-hide" data-rid="${esc(r.rid)}" data-date="${esc(r.date)}" aria-label="Dismiss ${esc(r.label)}" title="Dismiss">×</button></div>`).join('')}</div>`
      : '<div class="empty">Nothing coming up.</div>');
  } else {
    const who = G.account ? (G.account.name || G.account.username || '') : '';
    p.setAttribute('aria-label', 'Settings');
    const sync = $('#sync-state').textContent || '';
    // account first, then display, then your data; signing out sits apart at the bottom
    p.innerHTML = `<div class="pop-h">Settings</div>
      ${who || sync ? `<div class="pop-acct">${who ? `<b>${esc(who)}</b>` : ''}${sync ? `<span>${esc(sync)}</span>` : ''}</div>` : ''}
      <div class="pop-sec">Display</div>
      <button type="button" class="pop-sw pop-keep" data-act="hide-vals" role="switch" aria-checked="${hideVals}"><span>Hide values<small>£ figures on Overview, Savings, Mortgage and Pension show as £xxx</small></span><span class="sw${hideVals ? ' on' : ''}"></span></button>
      <button type="button" class="pop-sw pop-keep" data-act="theme-next"><span>Colour mode<small>Press to change: light, dark or auto (follows this device)</small></span><b>${{ light: 'Light', dark: 'Dark', auto: 'Auto' }[getTheme()]}</b></button>
      ${calSettingsHtml()}
      <div class="pop-sec">Your data</div>
      <div class="pop-acts"><button class="btn" data-act="go" data-r="documents">All documents</button><button class="btn" data-act="backup">Download backup</button><label class="btn" for="import-file">Restore a backup</label>${$('#lock-link') ? `<button class="btn" data-act="lock-link">${esc($('#lock-link').textContent)}</button>` : ''}</div>
      ${feedList().length ? `<div class="pop-sec">Data feeds</div><button type="button" class="pop-sw" data-act="feeds"><span>${esc(feedWaiting() ? 'Checking…' : feedSummary(feedList()))}<small>When each feed last ran, and how to fix it</small></span><b class="feed-open ${worstTone(feedList())}">Open</b></button>` : ''}
      <div class="pop-sec">Scheduled jobs</div>
      <div class="pop-jobs">${JOBS().map(j => `<div class="pop-job"><span>${esc(j.name)}<small>${esc(j.note)}</small></span><b>${esc(j.times)}</b></div>`).join('')}<small class="pop-jobs-n">UK time. Started by cron-job.org (https://console.cron-job.org/jobs). Use Change times below to move them. Retries (${esc(jobTimes('daily').retries.join(', '))}) stop once that day's figures are saved. ${schedNote()}</small></div>${schedEditor()}
      ${G.account ? '<div class="pop-acts pop-out"><button class="btn danger" data-act="signout">Sign out</button></div>' : ''}`;
  }
  p.hidden = false; p.classList.remove('out'); popShade(true);
  if (COG_BOX.matches) p.style.transformOrigin = '100% 0'; else { const b = $('#' + railPop + '-btn'); if (b) { const r = b.getBoundingClientRect(); p.style.transformOrigin = `-10px ${r.top + r.height / 2 - p.offsetTop}px`; } } // grows out of the button that opened it
  popMove.to(0, { response: .28 });
  ['bell', 'gear'].forEach(k => { document.querySelectorAll(`[data-act="${k}"]`).forEach(b => b.setAttribute('aria-expanded', String(railPop === k))); });
}
// on a phone the page behind is shaded, so a tap outside only closes the box and never presses what's under it
const COG_BOX = matchMedia('(max-width:1023px)');
function popShade(on) {
  let s = $('#pop-shade');
  if (on && COG_BOX.matches) { if (!s) { s = document.createElement('div'); s.id = 'pop-shade'; s.className = 'pop-shade'; s.addEventListener('click', () => closePop()); document.body.append(s); } }
  else if (s) s.remove();
}
function closePop() {
  popShade(false);
  railPop = null; const p = $('#rail-pop'); if (p && !p.hidden) { p.classList.add('out'); popMove.to(1, { response: .24, done: () => { p.hidden = true; p.classList.remove('out'); p.innerHTML = ''; } }); }
  ['bell', 'gear'].forEach(k => { document.querySelectorAll(`[data-act="${k}"]`).forEach(b => b.setAttribute('aria-expanded', 'false')); });
}
document.addEventListener('pointerdown', e => { if (railPop && !e.target.closest('#rail-pop,#pop-shade,[data-act="bell"],[data-act="gear"]')) closePop(); });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && railPop) closePop(); });
window.addEventListener('hashchange', closePop);
{ const t = $('#rail-toggle'), open = document.documentElement.classList.contains('rail-open');
  if (t) { t.setAttribute('aria-expanded', String(open)); t.setAttribute('aria-label', open ? 'Collapse the menu' : 'Expand the menu'); t.title = t.getAttribute('aria-label'); } }
/* ---------- clicks ---------- */
document.addEventListener('click', async e => {
  const el = e.target.closest('[data-act]'); if (!el) return;
  const act = el.dataset.act;
  if (el.tagName === 'SELECT' || el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') return;
  const OV_WRITE = ['open-sync', 'clear-paid', 'open-add', 'edit-line', 'cycle-open', 'toggle-inc', 'inc-edit', 'toggle-paid'];
  if (ovLocked() && OV_WRITE.includes(act) && el.closest('#main')) { toast('The Overview is view only for you.'); return; }
  const DELS = ['del-sav', 'del-pol','del-tri', 'del-pen', 'del-note', 'del-mort', 'del-over', 'del-deal', 'del-prop', 'del-ehist', 'del-item', 'del-sol', 'hroom-del', 'hjob-del', 'hpaint-del'];
  if (S.armedDelete && !(DELS.includes(act) && [el.dataset.id, el.dataset.did].includes(S.armedDelete))) {
    const was = S.armedDelete; S.armedDelete = null;
    if (!DELS.includes(act) && was) render();
  }
  if (act !== 'bell' && act !== 'gear' && railPop && !el.closest('#rail-pop .pop-keep')) closePop();
  const armedNow = () => { const did = el.dataset.did; if (S.armedDelete !== did) { S.armedDelete = did; render(); return false; } S.armedDelete = null; return true; };
  const armedIn = ctx => { if (!ctx.armed) { ctx.armed = true; el.textContent = 'Tap again to delete'; return false; } return true; };
  if (act === 'feeds') {
    paintFeeds(); openSheet('feeds-sheet');
  } else if (act === 'voice-keep' || act === 'voice-edit') {
    const v = (S.voice || []).find(x => x.id === el.dataset.id); if (!v || voiceBusy.has(v.id)) return;
    const sel = document.querySelector(`[data-voice-bill="${CSS.escape(v.id)}"]`);
    voiceBusy.add(v.id);
    try {
      const msg = await voiceKeep(v, sel && sel.value); voiceClear(v.id);
      voiceBusy.delete(v.id); render();
      if (act === 'voice-keep') toast(msg);
      else if (v.type === 'event' || v.type === 'remind') calOpenEvent('evv' + v.id);
      else { const p = perkList(enDoc().energy.perks).find(x => { const [a, b] = perkSpan(x), [c, d] = perkSpan(v); return a <= c && b >= d; }); if (p) openPerk(p.id); }
    } catch (e) { if (e && e.voice) toast(e.voice, true); } // a save that failed has said so already, and the item stays in the list
    finally { if (voiceBusy.delete(v.id)) render(); }
  } else if (act === 'voice-drop') {
    const del = (S.voice || []).some(v => v.id === el.dataset.id && v.type === 'delete');
    voiceClear(el.dataset.id); render(); toast(del ? 'Not deleted.' : 'Discarded.');
  } else if (act === 'ov-unpaid') {
    S.ledTo = !S.ledTo; render();
    if (S.ledTo) $('#led-h').closest('.panel').scrollIntoView({ behavior: scrollHow(), block: 'start' });
  } else if (act === 'ov-ledger') {
    $('#led-h').closest('.panel').scrollIntoView({ behavior: scrollHow(), block: 'start' });
  } else if (act === 'go') {
    if (el.dataset.r === 'documents') S.docsView = 'all';
    location.hash = '#' + el.dataset.r;
  } else if (act === 'en-kind') {
    S.enKind = el.dataset.k; render();
  } else if (act === 'hide-vals') {
    hideVals = !hideVals; try { localStorage.setItem(HIDE_KEY, hideVals ? '1' : ''); } catch {}
    render(); if (railPop === 'gear') paintPop();
    toast(hideVals ? 'Values hidden on Overview, Savings, Mortgage and Pension.' : 'Values shown.');
  } else if (act === 'calset-open' || act === 'calset-close') {
    S.calSetOpen = act === 'calset-open'; paintPop();
  } else if (act === 'sched-edit' || act === 'sched-cancel') {
    S.schedEdit = act === 'sched-edit'; paintPop();
  } else if (act === 'sched-reset') {
    $('#sch-first').value = DEF_TIMES.daily.first[0]; $('#sch-retries').value = DEF_TIMES.daily.retries.join(', '); $('#sch-ev').value = DEF_TIMES.ev.first[0]; if ($('#sch-alerts')) $('#sch-alerts').value = DEF_TIMES.alerts.first[0];
  } else if (act === 'sched-save') {
    const al = $('#sch-alerts'), r = checkWanted($('#sch-first').value, $('#sch-retries').value, $('#sch-ev').value, al ? al.value : undefined), er = $('#sch-err');
    if (r.error) { er.textContent = r.error; er.hidden = false; return; }
    er.hidden = true; el.disabled = true;
    try { await putSibling('schedule-wanted.json', JSON.stringify(r.value, null, 1)); S.schedWant = r.value; S.schedEdit = false; paintPop(); toast('Saved. The next morning run applies it, and the list updates after that.'); }
    catch { el.disabled = false; toast("Couldn't save the times. Check you're online and try again.", true); }
  } else if (act === 'rail') {
    const open = !document.documentElement.classList.contains('rail-open');
    document.documentElement.classList.toggle('rail-open', open);
    try { localStorage.setItem('household-finances-rail', open ? 'open' : ''); } catch {}
    el.setAttribute('aria-expanded', String(open)); el.setAttribute('aria-label', open ? 'Collapse the menu' : 'Expand the menu'); el.title = el.getAttribute('aria-label');
  } else if (act === 'bell' || act === 'gear') {
    if (railPop === act) closePop(); else { railPop = act; paintPop(); }
  } else if (act === 'drawer-wide') {
    setWide(!inspWide); paintDrawer();
  } else if (act === 'due-hide') {
    const hid = Object.assign({}, (S.layout && S.layout.dueHide) || {});
    // tidy: forget dismissals for reminders that no longer exist or whose date has moved on
    const live = new Map(renewals().map(r => [r.rid, r.date]));
    for (const k of Object.keys(hid)) if (live.get(k) !== hid[k]) delete hid[k];
    hid[el.dataset.rid] = el.dataset.date;
    S.layout = Object.assign({}, S.layout, { dueHide: hid }); if (route() === 'overview') render(); else renderDue();
    saveFin('layout').then(() => toast("Dismissed. It won't show again unless its date changes."), () => {});
  } else if (act === 'mort-add') {
    const mo = mortDoc();
    if (!mo.properties.length) mo.properties.push({ id: uid(), name: 'Home' });
    const pid = mo.properties.some(x => x.id === el.dataset.pid) ? el.dataset.pid : mo.properties[0].id;
    const n = mo.items.filter(x => x.propertyId === pid).length;
    const m = { id: uid(), propertyId: pid, name: n ? `Loan ${n + 1}` : 'Mortgage', start: todayISO(), term: 25 };
    setPick('mortgage', 'loan:' + m.id);
    mo.items.push(m); S.mortgages = mo; render();
    const nm = document.querySelector(`.mort-name[data-id="${m.id}"]`); if (nm) { nm.focus(); nm.select(); }
    try { await saveFin('mortgages'); toast('Mortgage added. Fill in its details.'); } catch {}
  } else if (act === 'sav-add') {
    const sv = savDoc(); const fl = S.savFor && S.savFor !== '*' ? S.savFor : null;
    const a = { id: uid(), name: sv.accounts.length ? `Account ${sv.accounts.length + 1}` : 'Savings', owner: fl };
    sv.accounts.push(a); setPick('savings', a.id); S.savings = sv; render();
    const nm = document.querySelector(`.mort-name[data-f="name"][data-id="${a.id}"]`); if (nm) { nm.focus(); nm.select(); }
    try { await saveFin('savings'); toast('Account added. Fill in its details.'); } catch {}
  } else if (act === 'del-sav') {
    const id = el.dataset.id;
    deleteCard('sav|' + id, armedNow, async () => { const sv = savDoc(); sv.accounts = sv.accounts.filter(x => x.id !== id); S.savings = sv; render(); await saveFin(); return 'Account deleted.'; });
  } else if (act === 'sav-for') {
    S.savFor = el.dataset.v === '*' ? null : el.dataset.v; render();
  } else if (act === 'go-sav') {
    const id = el.dataset.id; setPick('savings', id); S.savFor = null;
    if (location.hash !== '#savings') location.hash = '#savings'; else render();
  } else if (act === 'go-note') {
    const id = el.dataset.id; const pg = notePage(((S.home || {}).notes || []).find(n => n.id === id)); setColl('note:' + id, false); setPick(pg, 'note:' + id);
    if (location.hash !== '#' + pg) location.hash = '#' + pg; else render();
    setTimeout(() => { const nm = document.querySelector(`.note-name[data-id="${id}"]`); if (nm) { nm.closest('.note-card').scrollIntoView({ block: 'center' }); nm.closest('.note-card').classList.add('flash'); } }, 250);
  } else if (act === 'pick') {
    const p = el.dataset.p, k = el.dataset.k, open = pickOf(p) !== k;
    setPick(p, open ? k : null); if (open && el.dataset.c) setColl(el.dataset.c, false); render();
  } else if (act === 'drawer-close') {
    closeDrawer();
  } else if (act === 'drawer-go') {
    const p = drawerShown && drawerShown.split('|')[0], k = el.dataset.k; if (!p || !k) return;
    setPick(p, k); const c = k.startsWith('b:') ? 'home-' + k.slice(2) : /^(note|prop):/.test(k) ? k : null; if (c) setColl(c, false);
    render();
  } else if (act === 'id-go') { // from the renewals list to that person's date box
    const [, pid, f] = el.dataset.k.split(':'), box = document.querySelector(`[data-act="idoc"][data-id="${CSS.escape(pid)}"][data-f="${f}"]`);
    if (box) { box.scrollIntoView({ behavior: scrollHow(), block: 'center' }); box.focus({ preventScroll: true }); }
  } else if (act === 'go-pick') {
    setPick(el.dataset.p, el.dataset.k); if (el.dataset.c) setColl(el.dataset.c, false);
    if (location.hash !== '#' + el.dataset.r) location.hash = '#' + el.dataset.r; else render();
  } else if (act === 'open-t') {
    setColl('open:' + el.dataset.k, el.getAttribute('aria-expanded') !== 'true'); render();
  } else if (act === 'val-edit') {
    const pid = el.dataset.id || (mortDoc().properties[0] || {}).id; if (!pid) return;
    setColl('prop:' + pid, false); setPick('mortgage', 'prop:' + pid); render();
    const v = document.querySelector(`[data-act="prop-f"][data-id="${pid}"][data-f="value"]`);
    if (v) { v.scrollIntoView({ behavior: scrollHow(), block: 'center' }); v.focus({ preventScroll: true }); }
  } else if (act === 'prop-add') {
    const mo = mortDoc(); const pr = { id: uid(), name: mo.properties.length ? `Property ${mo.properties.length + 1}` : 'Home' };
    mo.properties.push(pr); S.mortgages = mo; render();
    const nm = document.querySelector(`.mort-name[data-id="${pr.id}"]`); if (nm) { nm.focus(); nm.select(); }
    try { await saveFin('mortgages'); toast('Property added. Give it a name, then add its loans.'); } catch {}
  } else if (act === 'del-prop') {
    const id = el.dataset.id;
    if (mortDoc().items.some(x => x.propertyId === id)) { toast('Delete its loans first, or move them to another property.', true); return; }
    deleteCard('prop|' + id, armedNow, async () => { const mo = mortDoc(); mo.properties = mo.properties.filter(x => x.id !== id); S.mortgages = mo; render(); await saveFin(); return 'Property deleted.'; });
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
    const id = el.dataset.id;
    deleteCard('mort|' + id, armedNow, async () => { const mo = mortDoc(); mo.items = (mo.items || []).filter(x => x.id !== id); S.mortgages = mo; render(); await saveFin(); return 'Mortgage deleted.'; });
  } else if (act === 'coll') {
    setColl(el.dataset.k, el.getAttribute('aria-expanded') === 'true'); render();
  } else if (act === 'hroom-add') {
    const h = houseDoc(); const r = { id: uid(), name: '', floor: FLOORS.some(x => x[0] === el.dataset.floor) ? el.dataset.floor : 'other' }; h.house.rooms.push(r);
    setPick('property', 'room:' + r.id); S.home = h; render();
    const nm = document.querySelector(`[data-act="hroom-f"][data-id="${r.id}"][data-f="name"]`); if (nm) nm.focus();
    try { await saveHome(); toast('Room added. Give it a name.'); } catch {}
  } else if (act === 'hroom-del' || act === 'hjob-del') {
    const id = el.dataset.id, room = act === 'hroom-del', k = room ? 'rooms' : 'jobs';
    deleteCard(`${room ? 'hroom' : 'hjob'}|${id}`, armedNow, async () => { const h = houseDoc(); h.house[k] = h.house[k].filter(x => x.id !== id); if (room) setPick('property', null); S.home = h; render(); await saveHome(); return room ? 'Room deleted.' : 'Job deleted.'; });
  } else if (act === 'hpaint-add') {
    const h = houseDoc(); h.house.paints.push({ id: uid() }); S.home = h; render();
    try { await saveHome(); toast('Paint added. Fill in its details.'); } catch {}
  } else if (act === 'hpaint-del') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null; const h = houseDoc(), id = el.dataset.id;
    h.house.paints = h.house.paints.filter(p => p.id !== id);
    for (const r of h.house.rooms) for (const [sl] of PAINT_S) if (r.paint && r.paint[sl] && r.paint[sl].id === id) delete r.paint[sl];
    S.home = h; render();
    try { await saveHome(); toast('Paint deleted.'); } catch {}
  } else if (act === 'hjob-add') {
    const h = houseDoc(); const j = { id: uid(), what: '', date: todayISO() }; h.house.jobs.push(j); S.home = h; render();
    const nm = document.querySelector(`[data-act="hjob-f"][data-id="${j.id}"][data-f="what"]`); if (nm) nm.focus();
    try { await saveHome(); toast('Job added.'); } catch {}
  } else if (act === 'note-add') {
    const h = clone(S.home) || { items: [], services: [], boiler: {} }; h.notes = h.notes || [];
    const n = { id: uid(), name: '', text: '', group: ['home', 'subs'].includes(el.dataset.g) ? el.dataset.g : 'other' }; if (n.group === 'subs') n.every = 'month'; h.notes.push(n);
    setColl('note:' + n.id, false); setPick(notePage(n), 'note:' + n.id); S.home = h; render();
    const nm = document.querySelector(`.note-name[data-id="${n.id}"]`); if (nm) nm.focus();
    try { await saveHome(); toast('Card added. Give it a name.'); } catch {}
  } else if (act === 'del-item') {
    const id = el.dataset.id;
    deleteCard('item|' + id, armedNow, async () => { const h = clone(S.home) || {}; h.items = (h.items || []).filter(x => x.id !== id); setPick('home', null); S.home = h; render(); await saveHome(); return 'Item deleted.'; });
  } else if (act === 'home-hide' || act === 'home-show') {
    const hid = new Set((S.layout && S.layout.homeHidden) || []); const id = el.dataset.id;
    if (act === 'home-hide') { hid.add(id); setPick(BUILTIN_PAGE[id], null); } else hid.delete(id);
    S.layout = Object.assign({}, S.layout, { homeHidden: [...hid] }); render();
    try { await saveFin('layout'); toast(act === 'home-hide' ? `${HOME_BUILTIN[id]} card removed. Its details are kept: put it back with + ${HOME_BUILTIN[id]} on this page.` : `${HOME_BUILTIN[id]} card is back.`); } catch {}
  } else if (act === 'en-second') {
    S.enSecond = true; render();
  } else if (act === 'sol-add' || act === 'sol-edit') {
    openSol(act === 'sol-edit' ? el.dataset.id : null);
  } else if (act === 'perk-add' || act === 'perk-edit') {
    openPerk(act === 'perk-edit' ? el.dataset.id : null);
  } else if (act === 'perk-time') {
    [$('#perk-start').value, $('#perk-end').value] = el.dataset.v.split('–'); perkSum();
  } else if (act === 'perk-all') {
    S.perkAll = !S.perkAll; render();
  } else if (act === 'perk-del') {
    const id = perkCtx && perkCtx.id; if (!id) return;
    if (!perkCtx.armed) { perkCtx.armed = true; el.textContent = 'Tap again to delete'; return; }
    const h = enDoc(); h.energy.perks = perkList(h.energy.perks).filter(p => p.id !== id); S.home = h; perkCtx = null; closeSheets(); render();
    try { await saveHome(); toast('Free time deleted.'); } catch {}
  } else if (act === 'sol-range') {
    S.solRange = el.dataset.v; render();
  } else if (act === 'sol-key') {
    solToggle(el.dataset.k.split(',')); render();
  } else if (act === 'sol-cost') {
    setColl('sol-sys', false); render(); const c = document.querySelector('[data-act="sol-f"][data-f="cost"]'); if (c) { c.scrollIntoView({ behavior: scrollHow(), block: 'center' }); c.focus({ preventScroll: true }); }
  } else if (act === 'sol-view') {
    S.solView = el.dataset.v; render();
  } else if (act === 'sol-at') {
    S.solAt = el.dataset.v; render();
  } else if (act === 'sol-open') {
    S.solView = el.dataset.w; S.solAt = el.dataset.v; render(); window.scrollTo({ top: 0, behavior: scrollHow() });
  } else if (act === 'del-sol' || act === 'sol-del') {
    const id = act === 'sol-del' ? solCtx && solCtx.id : el.dataset.id; if (!id) return;
    if (act === 'del-sol') { const did = el.dataset.did; if (S.armedDelete !== did) { S.armedDelete = did; render(); return; } S.armedDelete = null; }
    else if (!solCtx.armed) { solCtx.armed = true; el.textContent = 'Tap again to delete'; return; }
    const h = solDoc(); h.solar.readings = h.solar.readings.filter(r => r.id !== id); S.home = h; solCtx = null; closeSheets(); render();
    try { await saveHome(); toast('Reading deleted.'); } catch {}
  } else if (act === 'en-new') {
    const h = enDoc(), k = el.dataset.k, cur = h.energy[k];
    const rates = k === 'elec' ? ['peak', 'offpeak', 'standing'] : k === 'gas' ? ['unit', 'standing'] : ['rate'];
    if (!rates.some(f => cur[f] != null)) { toast('Type in the current rates first.', true); return; }
    const snap = { id: uid(), kind: k, supplier: enSupplier(h.energy, k), tariff: cur.tariff || null, start: cur.start || null, to: todayISO() };
    for (const f of rates) snap[f] = cur[f] == null ? null : cur[f];
    h.energy.history = (h.energy.history || []).concat(snap);
    cur.start = todayISO(); delete cur.end; delete cur.exitFee;
    S.home = h; render();
    try { await saveHome(); toast(`Old ${EN_KINDS[k].toLowerCase()} rates kept in the history. Now type the new ones.`); } catch {}
  } else if (act === 'del-ehist') {
    const did = el.dataset.did;
    if (S.armedDelete !== did) { S.armedDelete = did; render(); return; }
    S.armedDelete = null;
    const h = enDoc(); h.energy.history = (h.energy.history || []).filter(x => x.id !== el.dataset.id);
    S.home = h; render();
    try { await saveHome(); toast('Earlier tariff deleted.'); } catch {}
  } else if (act === 'del-note') {
    const id = el.dataset.id;
    deleteCard('note|' + id, armedNow, async () => { const h = clone(S.home) || {}; h.notes = (h.notes || []).filter(x => x.id !== id); setColl('note:' + id, false); S.home = h; render(); await saveHome(); return 'Section deleted.'; });
  } else if (act === 'file-attach') {
    startAttach(el.dataset.t);
  } else if (act === 'old-ask') {
    askOldPolicy(el.dataset.key);
  } else if (act === 'old-keep') {
    keepOld(el.dataset.key);
  } else if (act === 'put-back') {
    putBack(el.dataset.id);
  } else if (act === 'doc-go') {
    goCard(el.dataset.t);
  } else if (act === 'doc-always') {
    setKeep(el.dataset.t, el.dataset.fid, 'always');
  } else if (act === 'docs-retry') {
    S.orphansErr = false; S.orphans = null; render();
  } else if (act === 'doc-del') {
    const o = fileOwner(el.dataset.t), f = o && (o.obj.files || []).find(x => x.id === el.dataset.fid); if (f) askDeleteDoc(f, el.dataset.t);
  } else if (act === 'docs-view') {
    S.docsView = el.dataset.v; if (route() !== 'documents') { S.docsQ = S.docsSect = ''; location.hash = '#documents'; } else { render(); const b = document.querySelector(`[data-act="docs-view"][data-v="${S.docsView}"]`); if (b) b.focus({ preventScroll: true }); }
  } else if (act === 'left-add') {
    openLink(el.dataset.fid);
  } else if (act === 'left-del') {
    const f = (S.orphans || []).find(x => x.id === el.dataset.fid); if (f) askDeleteDoc(f, null);
  } else if (act === 'gone-clear') {
    clearGone(el.dataset.all ? null : el.dataset.t, el.dataset.fid);
  } else if (act === 'gone-check') {
    checkFiles(true);
  } else if (act === 'file-detach') {
    detachFile(el);
  } else if (act === 'lock-link') {
    $('#lock-link').click(); // made by lock.js
  } else if (act === 'theme' || act === 'theme-next') {
    setTheme({ light: 'dark', dark: 'auto', auto: 'light' }[getTheme()]); if (railPop === 'gear') paintPop(); // Light → Dark → Auto → Light
  } else if (act === 'item-edit') {
    openItem(el.dataset.id);
  } else if (act === 'svc-edit') {
    openSvc(el.dataset.id);
  } else if (act === 'item-yrs') {
    const from = $('#item-purchased').value || todayISO(); $('#item-expiry').value = addMonths(from, 12 * Number(el.dataset.n));
  } else if (act === 'item-del' || act === 'svc-del') {
    const item = act === 'item-del', ctx = item ? itemCtx : svcCtx; if (!ctx || !ctx.id) return;
    const id = ctx.id, k = item ? 'items' : 'services';
    deleteCard(`${item ? 'item' : 'svc'}|${id}`, () => armedIn(ctx), async () => { const h = clone(S.home) || {}; h[k] = (h[k] || []).filter(x => x.id !== id); if (item) setPick('home', null); S.home = h; itemCtx = svcCtx = null; closeSheets(); render(); await saveHome(); return item ? 'Item deleted.' : 'Service deleted.'; });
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
  } else if (act === 'was-del') {
    if (lineCtx) { lineCtx.was = lineCtx.was.filter(w => w.id !== el.dataset.id); lineWas(); }
  } else if (act === 'line-del') {
    if (!lineCtx || !lineCtx.id) return;
    const ctx = lineCtx, id = ctx.id;
    deleteCard('line|' + id, () => armedIn(ctx), async () => { const b = clone(S.budget); b.items = b.items.filter(i => i.id !== id); S.budget = b; lineCtx = null; closeSheets(); render(); await saveFin(); return 'Budget line deleted.'; });
  } else if (act === 'open-sync') {
    const a = S.account, bal = currentBalance();
    $('#sync-status').textContent = bal ? `Balance ${money(bal.value)} · ${balLine(bal)}.${bal.source === 'feed' ? ` Payments still pending at ${LBL('bank')} only reach the feed once they clear (often 1–3 working days), so the app’s available balance can be lower.` : ''}${S.feed ? ' The feed updates each morning; a balance you enter here is used until the next reading after it.' : ''}` : 'No balance set yet.';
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
    const f = $('#pen-form'); if (f) { f.scrollIntoView({ behavior: scrollHow(), block: 'center' }); $('#pen-value').focus({ preventScroll: true }); }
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
    ins.svcCharge = (ins.svcCharge || []).filter(c => c.id !== el.dataset.id);
    S.insurance = ins; render();
    try { await saveFin('insurance'); toast('Charge deleted.'); } catch {}
  } else if (act === 'del-pol') {
    const { key, idx } = el.dataset;
    deleteCard(`pol|${key}|${idx}`, armedNow, async () => { const ins = clone(S.insurance) || {}; (ins[key] || []).splice(Number(idx), 1); S.insurance = ins; render(); await saveFin(); return 'Policy deleted.'; });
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
  } else if (act === 'choice-open') {
    paintChoices(); openSheet('choice-sheet');
  } else if (act === 'choice-mine' || act === 'choice-theirs') {
    choose(el.dataset.key, act === 'choice-mine');
  } else if (act === 'signout') {
    if ((G.dirty || choices().length) && !S.outSure) { askConfirm('Sign out and lose your changes?', "Some changes on this device aren't in OneDrive yet, or are waiting for you to choose. Signing out removes them.", 'Sign out anyway', () => { S.outSure = true; $('#signout-btn').click(); }); return; }
    try { localStorage.removeItem(PEND_KEY); localStorage.removeItem(CHOICE_KEY); localStorage.removeItem(LS_KEY); localStorage.removeItem(FEED_KEY); localStorage.removeItem(FILE_KEY); localStorage.removeItem(HINT_KEY); if (window.caches) await caches.delete(PLAN_CACHE); } catch {} // signing out stops the automatic sign-in too
    G.msal.logoutRedirect({ account: G.account, postLogoutRedirectUri: location.origin + location.pathname });
  } else if (act === 'setup-create') {
    el.disabled = true; setupMsg('Creating your data file in OneDrive…');
    try { await createOwnFile(); S.mode = 'graph'; S.feedDone = true; S.loadedFin = S.loadedMonths = true; setSync('Saved to OneDrive'); render();
      toast('Data file created. Use Restore a backup in Settings (the cog) to bring in your data.'); }
    catch (e) { el.disabled = false; setupMsg('Couldn\'t create the file (' + (e.status || e.code) + '). Check you\'re signed in to the right account and try again.', true); }
  } else if (act === 'setup-link') {
    const link = $('#setup-link').value; if (!/https:\/\//.test(link)) { setupMsg('Paste the full sharing link, starting https://', true); return; }
    el.disabled = true; setupMsg('Opening the shared file…');
    let stage = 'link';
    try { await openSharedLink(link); stage = 'load'; await loadRemote(); }
    catch (e) { el.disabled = false;
      const st = (e && (e.status || e.code)) || (e && e.message) || 'unknown';
      const who = G.account ? G.account.username : 'this account';
      setupMsg(e && e.code === 'nofile' ? 'That shared folder has no finances-data.json in it.'
        : stage === 'load' ? `Found the shared file but couldn't load it (error ${st}). Signed in as ${who}.`
        : `Couldn't open that link (error ${st}). Signed in as ${who}. ` + (e && e.why ? `Microsoft said: ${e.why}. ` : '') + (e && e.status === 403 ? 'Microsoft says this account has no access: open the link once in Safari while signed in as this account, then try again.' : e && e.status === 404 ? 'Microsoft can\'t find that link: check it was copied in full.' : 'Check it was shared with this account.'), true); }
  } else if (act === 'retry') {
    location.reload();
  } else if (act === 'backup') {
    const data = JSON.stringify(Object.assign(snapshot(), { kind: 'household-finances-backup', exportedAt: new Date().toISOString() }), null, 1);
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([data], { type: 'application/json' }));
    a.download = `finances-backup-${todayISO()}.json`; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000); toast('Backup downloaded.');
  }
});

/* ---------- inputs ---------- */
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'home-q') { S.homeQ = t.value; render(); }
  else if (t.id === 'docs-q') { S.docsQ = t.value; render(); }
  else if (t.classList.contains('note-text')) t.rows = Math.min(30, Math.max(3, t.value.split('\n').length + 1)); // grows as you type
});
document.addEventListener('change', e => { if (e.target.id === 'docs-sect') { S.docsSect = e.target.value; e.target.blur(); render(); $('#docs-sect').focus({ preventScroll: true }); } });
document.addEventListener('change', async e => {
  const t = e.target;
  if (t.dataset.act === 'doc-keep') {
    setKeep(t.dataset.t, t.dataset.fid, t.value);
  } else if (t.dataset.act === 'pol-f') {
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
    if (f === 'titleNo') { v = v.toUpperCase().replace(/\s+/g, ''); t.value = v; }
    pr[f] = v === '' ? null : v; S.mortgages = mo; S.pendingRender = true;
    const names = { name: 'Name', titleNo: 'Title number', value: 'Property value', valuedOn: 'Valuation date', epc: 'EPC rating', epcExpiry: 'EPC expiry date', councilBand: 'Council tax band', councilAccount: 'Council tax account number' };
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
  } else if (t.dataset.act === 'room-paint' || t.dataset.act === 'room-paint-d') {
    const h = houseDoc(), r = h.house.rooms.find(x => x.id === t.dataset.id), sl = t.dataset.s; if (!r) return;
    r.paint = r.paint || {};
    if (t.dataset.act === 'room-paint-d') { if (r.paint[sl]) r.paint[sl].date = t.value || null; S.home = h; S.pendingRender = true; try { await saveHome(); toast('Date saved.'); } catch {} return; }
    let id = t.value;
    if (id === '__new') { const p = { id: uid() }; h.house.paints.push(p); id = p.id; }
    if (id) r.paint[sl] = { id, date: (r.paint[sl] && r.paint[sl].date) || null }; else delete r.paint[sl];
    S.home = h; t.blur(); render(); // the paint's details appear straight away
    if (t.value === '__new') { const b = document.querySelector(`[data-act="paint-f"][data-id="${id}"][data-f="brand"]`); if (b) b.focus(); }
    try { await saveHome(); toast(t.value === '__new' ? 'New paint: fill in its details. It can then be picked in any room.' : id ? 'Paint saved.' : 'Paint removed from this room.'); } catch {}
  } else if (t.dataset.act === 'paint-f') {
    const h = houseDoc(), p = h.house.paints.find(x => x.id === t.dataset.id); if (!p) return;
    p[t.dataset.f] = t.value.trim() || null; S.home = h; S.pendingRender = true;
    try { await saveHome(); toast('Paint saved.'); } catch {}
  } else if (['hs-f', 'hroom-f', 'hjob-f'].includes(t.dataset.act)) {
    const h = houseDoc(), hs = h.house, a = t.dataset.act, f = t.dataset.f;
    let o = a === 'hs-f' ? hs.facts : (hs[a === 'hroom-f' ? 'rooms' : 'jobs']).find(x => x.id === t.dataset.id); if (!o) return;
    if (t.dataset.s) { o.paint = o.paint || {}; o = o.paint[t.dataset.s] = o.paint[t.dataset.s] || {}; }
    const num = ['area', 'epcScore', 'w', 'l', 'cost', 'every'].includes(f) && !t.dataset.s;
    let v = t.tagName === 'TEXTAREA' ? t.value.replace(/\s+$/, '') : t.value.trim();
    v = v === '' ? null : num ? Math.max(0, Math.round(parseFloat(v) * 100) / 100) : v;
    if (num && !isFinite(v)) v = null;
    o[f] = v; S.home = h; S.pendingRender = true;
    try { await saveHome(); toast(f === 'hex' ? 'Colour saved.' : 'Saved.'); } catch {}
  } else if (t.dataset.act === 'note-f') {
    const h = clone(S.home) || { items: [], services: [], boiler: {} }; const n = (h.notes || []).find(x => x.id === t.dataset.id); if (!n) return;
    const f = t.dataset.f; n[f] = f === 'text' ? t.value.replace(/\s+$/, '') : f === 'cost' ? (t.value === '' ? null : Math.max(0, Math.round(parseFloat(t.value) * 100) / 100)) : (t.value.trim() || null);
    S.home = h; S.pendingRender = true; if (f === 'group') { t.blur(); render(); }
    try { await saveHome(); toast({ name: 'Name saved.', company: 'Company saved.', account: 'Account saved.', expiry: 'Date saved.', cost: 'Cost saved.', every: 'Saved.', group: 'Card moved.' }[f] || 'Notes saved.'); } catch {}
  } else if (t.dataset.act === 'sol-f') {
    const h = solDoc(), f = t.dataset.f, g = t.dataset.g; let v = t.value.trim();
    const box = g ? (h.solar.system[g] = Object.assign({}, h.solar.system[g])) : h.solar.system;
    if (['size', 'battery', 'capacity', 'cost'].includes(f) && !(g && f === 'battery')) v = v === '' ? null : Math.max(0, Number(v)); else if (['mcs', 'inverterSn', 'batterySn'].includes(f)) { v = v.toUpperCase(); t.value = v; }
    if (v === '' || v == null) delete box[f]; else box[f] = v;
    S.home = h; S.pendingRender = true;
    try { await saveHome(); toast('Saved.'); } catch {}
  } else if (t.dataset.act === 'en-f') {
    const h = enDoc(), k = t.dataset.k, f = t.dataset.f, r = h.energy[k]; if (!r) return;
    let v = t.value.trim();
    if (['peak', 'offpeak', 'standing', 'unit', 'rate', 'exitFee'].includes(f)) v = v === '' ? null : Math.max(0, Number(v));
    else if (['account', 'mpan', 'mprn', 'serial'].includes(f)) { v = v.toUpperCase().replace(/\s+/g, ''); t.value = v; }
    if (v === '' || v == null) delete r[f]; else r[f] = v;
    S.home = h; S.pendingRender = true;
    const names = { supplier: 'Supplier', tariff: 'Tariff', account: 'Account number', peak: 'Peak rate', offpeak: 'Off-peak rate', offStart: 'Off-peak start', offEnd: 'Off-peak end', offStart2: 'Second off-peak start', offEnd2: 'Second off-peak end',
      standing: 'Standing charge', unit: 'Unit rate', rate: 'Export rate', mpan: 'MPAN', mprn: 'MPRN', serial: 'Meter serial', start: 'Start date', end: 'End date', exitFee: 'Exit fee' };
    try { await saveHome(); toast(`${EN_KINDS[k]}: ${names[f] || "Detail"} saved.`); } catch {}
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
  } else if (t.dataset.act === 'idoc') {
    const ins = clone(S.insurance) || {}; ins.ids = (ins.ids || []).slice();
    let p = ins.ids.find(x => x.id === t.dataset.id);
    if (!p) { const d = idPeople(ins).find(x => x.id === t.dataset.id); if (!d) return; p = { id: d.id, name: d.name }; ins.ids.push(p); }
    p[t.dataset.f] = t.value || null; S.insurance = ins;
    S.pendingRender = true; // the chip and Due list refresh once you leave the box
    try { await saveFin('insurance'); toast(t.value ? 'Expiry date saved.' : 'Expiry date cleared.'); } catch {}
  } else if (t.dataset.act === 'veh') {
    const ins = clone(S.insurance); const v = (ins.vehicles || []).find(x => x.id === t.dataset.id); if (!v) return;
    const f = t.dataset.f;
    let val = t.value.trim();
    if (f === 'reg') val = val.toUpperCase().replace(/\s+/g, ' ');
    if ((f === 'reg' || f === 'owner') && !val) { t.value = v[f] || ''; return; }
    v[f] = val || null; S.insurance = ins; t.value = val;
    S.pendingRender = true; // chips and tab names refresh once you leave the boxes
    const msg = { reg: 'Registration updated.', owner: 'Driver updated.', licenceDate: 'Licence date saved.' };
    try { await saveFin('insurance'); toast(msg[f] || 'Date updated.'); } catch {}
  }
});
document.addEventListener('submit', async e => {
  const f = e.target;
  if (f.id === 'bal-form') {
    e.preventDefault();
    const v = Math.round(parseFloat($('#bal-amount').value) * 100) / 100; if (!isFinite(v)) return;
    const a = clone(S.account) || { name: 'Current account', history: [] };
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
    (ins.svcCharge = ins.svcCharge || []).push({ id: uid(), year, amount, kind, note: $('#tri-note').value.trim() });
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
window.addEventListener('hashchange', () => { S.ledTo = false; if (route() === 'documents') { S.orphans = null; S.orphansErr = false; }
  if (route() === 'property') for (const k in planUrls) if (planUrls[k] === 'failed') delete planUrls[k]; // a plan that didn't load gets another try
  render(); window.scrollTo(0, 0); });

/* ---------- pinned tiles: track header height and add a shadow once stuck ---------- */
const hdr = document.querySelector('.top');
const setHdr = () => document.documentElement.style.setProperty('--hdr-h', hdr.offsetHeight + 'px');
setHdr();
try { new ResizeObserver(setHdr).observe(hdr); } catch { window.addEventListener('resize', setHdr); }
// on a phone, a small copy of the Overview tiles slides out from under the header once the real ones have scrolled away
function paintStrip() {
  const s = $('#kpi-strip'), k = document.querySelector('.kpis.sticky'); if (!s) return;
  s.innerHTML = k ? [...k.querySelectorAll('.kpi')].map(t => { const v = t.querySelector('.val');
    return `<div class="ks${t.classList.contains('hero') ? ' hero' : ''}"><span>${esc(t.querySelector('.lab').textContent.trim())}</span><b class="${v.classList.contains('pos') ? 'pos' : v.classList.contains('neg') ? 'neg' : ''}">${esc(v.textContent.trim())}</b></div>`; }).join('') : '';
  onScroll();
}
function onScroll() {
  const k = document.querySelector('.kpis.sticky'), s = $('#kpi-strip'), line = hdr.getBoundingClientRect().bottom;
  s.classList.toggle('on', !!k && k.getBoundingClientRect().bottom < line);
  if (k) k.classList.toggle('stuck', window.scrollY > 8 && k.getBoundingClientRect().top <= line + 1);
}
window.addEventListener('scroll', onScroll, { passive: true });

/* ---------- boot ---------- */
async function boot() {
  render();
  if (!window.msal || /PASTE-YOUR-CLIENT-ID/.test(CONFIG.clientId)) { // not set up yet: work from this browser only
    S.mode = 'local'; loadLocal(); S.loadedFin = S.loadedMonths = true; render();
    fetch('ev-status.json', { cache: 'no-store' }).then(r => r.ok ? r.json() : null).then(j => { if (j) { S.ev = j; render(); } }, () => {}); // when run from the OneDrive folder
    return;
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
  $('#signout-btn').hidden = false;
  const cached = loadLocal(); loadFeedLocal(); // show the last copy straight away while OneDrive loads
  try {
    const saved = JSON.parse(localStorage.getItem(FILE_KEY) || 'null');
    if (saved) { G.driveId = saved.driveId; G.itemId = saved.itemId; if (cached) loadPend(); }
    else if (!(await locateOwnFile())) return showSetup();
    await loadRemote();
  } catch (e) { showError(e); }
}
boot();
})();
