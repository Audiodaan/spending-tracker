'use strict';
/* Spending tracker - one-file app. Data lives in a Google Sheet, reached through an Apps Script web app.
   Everything is cached on the device, and changes are queued so logging works offline. */

const LS = { cfg: 'st_cfg', data: 'st_data', queue: 'st_queue' };
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const C = { teal: '#0F766E', amber: '#B45309', red: '#B42318', grey: '#5B6163' };

let cfg = load(LS.cfg, { url: '', key: '' });
let data = load(LS.data, null);
let queue = load(LS.queue, []);
let syncing = false, lastSyncError = '';
let draft = null; // the entry being logged or edited
let setupDraft = {}; // what is typed on the Connect screen, kept when the screen redraws
let limitDraft = null; // the limits screen's working copy

function load(k, d) { try { const v = JSON.parse(localStorage.getItem(k)); return v == null ? d : v; } catch (e) { return d; } }
function save(k, v) { localStorage.setItem(k, JSON.stringify(v)); }
function uid() { return (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2)); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function eur(n, dec) { const v = Number(n) || 0; return '€ ' + v.toLocaleString('en-GB', { minimumFractionDigits: dec ? 2 : 0, maximumFractionDigits: dec ? 2 : 0 }); }
function pad(n) { return String(n).padStart(2, '0'); }
function today() { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
function monthOf(dateStr) { return String(dateStr).slice(0, 7); }
function curMonth() { return today().slice(0, 7); }
function niceDate(d) { d = String(d); return /^\d{4}-\d{2}-\d{2}$/.test(d) ? Number(d.slice(8)) + ' ' + MONTHS[Number(d.slice(5, 7)) - 1].slice(0, 3) + ' ' + d.slice(0, 4) : d; }
function monthName(m) { return MONTHS[Number(m.slice(5, 7)) - 1] + ' ' + m.slice(0, 4); }
function daysIn(m) { return new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)), 0).getDate(); }
function addMonths(m, n) { const d = new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)) - 1 + n, 1); return d.getFullYear() + '-' + pad(d.getMonth() + 1); }
function toast(msg) { const t = document.getElementById('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('show'), 2200); }

/* ---------- Server ---------- */
/** Reads the web app's answer and turns the common setup problems into plain explanations. */
async function readReply(r) {
  const text = await r.text();
  let j;
  try { j = JSON.parse(text); } catch (e) {
    throw new Error('the address answered with a web page instead of data. Check that it is the web app address ending in /exec, and that the deployment\'s "Who has access" is set to "Anyone"');
  }
  if (j.ok && (j.results || []).some((x) => x && x.ok === false && x.error === 'unknown op')) throw new Error('the Apps Script in your sheet is an older version and does not know this change yet. Your change is kept on this device. Update the script as described in the chat, then press Retry');
  if (!j.ok) throw new Error(j.error === 'bad key' ? 'the secret key does not match the one in Apps Script' : (j.error || 'server error'));
  return j.data;
}
async function call(url, opts) {
  const ctl = new AbortController();
  const t = setTimeout(() => ctl.abort(), 30000);
  try { return await readReply(await fetch(url, Object.assign({ redirect: 'follow', signal: ctl.signal }, opts))); }
  catch (e) {
    if (e.name === 'AbortError') throw new Error('no answer after 30 seconds');
    if (e instanceof TypeError) throw new Error('the browser could not reach the address (' + e.message + '). Check the address, and that "Who has access" is "Anyone"');
    throw e;
  } finally { clearTimeout(t); }
}
async function apiGet() { return call(cfg.url + '?key=' + encodeURIComponent(cfg.key)); }
async function apiPost(ops) {
  return call(cfg.url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ key: cfg.key, ops }) });
}
async function sync() {
  if (!cfg.url || !cfg.key || syncing) return;
  syncing = true; render();
  try {
    let fresh;
    if (queue.length) {
      const sending = queue.slice();
      fresh = await apiPost(sending);
      queue = queue.slice(sending.length); save(LS.queue, queue);
    } else fresh = await apiGet();
    data = applyQueue(fresh); save(LS.data, fresh);
    lastSyncError = '';
  } catch (e) { lastSyncError = navigator.onLine ? 'Could not reach the sheet: ' + e.message + '.' : 'Offline. Changes are saved on this device.'; }
  syncing = false; render();
}
function serverData() { return load(LS.data, null); }
/** The sheet's data plus the changes still waiting to be sent, so the screens are always up to date. */
function applyQueue(base) {
  if (!base) return base;
  const d = JSON.parse(JSON.stringify(base));
  for (const op of queue) {
    if (op.type === 'addEntry' || op.type === 'updateEntry') { d.entries = d.entries.filter((e) => e.id !== op.entry.id); d.entries.push(op.entry); }
    else if (op.type === 'deleteEntry') d.entries = d.entries.filter((e) => e.id !== op.id);
    else if (op.type === 'addChange') d.changes.push(op.change);
    else if (op.type === 'setFixed') d.fixed = applyFixedOp(d.fixed || [], op.fixed);
    else if (op.type === 'addMortgage') { d.mortgage = (d.mortgage || []).filter((x) => x.id !== op.row.id); d.mortgage.push(op.row); }
    else if (op.type === 'deleteMortgage') d.mortgage = (d.mortgage || []).filter((x) => String(x.id) !== String(op.id));
  }
  return d;
}
function queueOp(op) { op.opId = uid(); queue.push(op); save(LS.queue, queue); data = applyQueue(serverData()); sync(); }

/* ---------- Money logic ---------- */
function setting(name, dflt) { const s = (data.settings || []).find((x) => String(x.name).toLowerCase().startsWith(name)); return s ? Number(s.value) : dflt; }
function rate() { return setting('gbp to eur', 1.17); }
function cats(kind) { return (data.categories || []).filter((c) => c.kind === kind && String(c.active || 'yes').toLowerCase() !== 'no'); }
function inRange(m, from, until) { return (!from || String(from) <= m) && (!until || m <= String(until)); }
/** Latest change that covers month m wins; otherwise the category's standard limit. */
function limitFor(name, m, dflt) {
  let best = null, bestIdx = -1;
  (data.changes || []).forEach((c, i) => {
    if (c.what !== name || !inRange(m, c.from, c.until)) return;
    if (!best || String(c.from) > String(best.from) || (String(c.from) === String(best.from) && i > bestIdx)) { best = c; bestIdx = i; }
  });
  return best ? Number(best.amount) : Number(dflt) || 0;
}
function catLimit(c, m) { return limitFor(c.name, m, c.limit); }
function savingGoal(m) { return limitFor('Saving goal', m, 0); }
function toEur(amount, currency) { return currency === 'GBP' ? amount * rate() : amount; }
function fixedMonthly(m) {
  return (data.fixed || []).filter((f) => inRange(m, f.from, f.until)).reduce((s, f) => s + toEur(Number(f.amount) || 0, f.currency) / (f.often === 'yearly' ? 12 : 1), 0);
}
function entriesIn(m, type) { return (data.entries || []).filter((e) => monthOf(e.date) === m && (!type || e.type === type)); }
function entriesInYear(y, type) { return (data.entries || []).filter((e) => String(e.date).slice(0, 4) === y && (!type || e.type === type)); }
function sum(list) { return list.reduce((s, e) => s + (Number(e.eur) || 0), 0); }
function spentCat(name, m) { return sum(entriesIn(m, 'spend').filter((e) => e.category === name)); }
function spentCatYear(name, y) { return sum(entriesInYear(y, 'spend').filter((e) => e.category === name)); }
function salary() { return setting('expected monthly salary', 0); }
function pot() { return setting('irregular', 0); }
function available(m) { return salary() - fixedMonthly(m) - pot(); }
function tone(spent, limit, pace) { if (spent > limit) return C.red; if (limit > 0 && spent / limit > pace + 0.2) return C.amber; return C.teal; }
function paceOf(m) { return m === curMonth() ? new Date().getDate() / daysIn(m) : (m < curMonth() ? 1 : 0); }

/* ---------- Screens ---------- */
function bar(spent, limit, color, pace) {
  const w = limit > 0 ? Math.min(100, Math.round(spent / limit * 100)) : (spent > 0 ? 100 : 0);
  return `<div class="track"><div class="fill" style="width:${w}%;background:${color}"></div>${pace != null ? `<div class="pace" style="left:${Math.round(pace * 100)}%"></div>` : ''}</div>`;
}
function syncLine() {
  const waiting = queue.length ? `${queue.length} change${queue.length > 1 ? 's' : ''} waiting to be sent. ` : '';
  if (syncing) return `<div class="sync">Syncing with the sheet…</div>`;
  if (lastSyncError) return `<div class="sync" style="color:${C.amber}">${esc(waiting + lastSyncError)} <button class="ghost" onclick="sync()">Retry</button></div>`;
  return waiting ? `<div class="sync">${esc(waiting)}</div>` : '';
}

function viewMonth(m) {
  const pace = paceOf(m), monthly = cats('monthly');
  const limits = monthly.reduce((s, c) => s + catLimit(c, m), 0);
  const spent = monthly.reduce((s, c) => s + spentCat(c.name, m), 0);
  const left = limits - spent, dleft = daysIn(m) - (m === curMonth() ? new Date().getDate() : 0);
  const goal = savingGoal(m), saved = sum(entriesIn(m, 'saving'));
  const income = sum(entriesIn(m, 'income'));
  const paceNote = m !== curMonth() ? (m < curMonth() ? (left >= 0 ? `Finished ${eur(left)} under the limits.` : `Finished ${eur(-left)} over the limits.`) : 'This month has not started yet.')
    : left < 0 ? `You are ${eur(-left)} over your day-to-day limits.` : `About ${eur(left / Math.max(1, dleft))} a day for the next ${dleft} days keeps you on track.`;
  const rows = monthly.map((c) => {
    const l = catLimit(c, m), s = spentCat(c.name, m), t = tone(s, l, pace);
    const warn = s > l ? `Over by ${eur(s - l)}.` : (t === C.amber ? `${eur(l - s)} left for ${dleft} days` : '');
    return `<a class="cat" href="#cat/${encodeURIComponent(c.name)}/${m}"><div class="row"><span style="font-size:15px;font-weight:500">${esc(c.name)}</span><span class="nums"><b style="color:${t}">${eur(s)}</b><span class="muted"> / ${eur(l).slice(2)}</span></span></div>${bar(s, l, t, pace)}${warn ? `<span class="warn" style="color:${t}">${esc(warn)}</span>` : ''}</a>`;
  }).join('');
  const latest = (data.entries || []).filter((e) => e.type !== 'pot').slice().sort((a, b) => String(b.date + b.savedAt).localeCompare(String(a.date + a.savedAt))).slice(0, 8);
  return `
  <div class="row"><div><div class="small muted">${m === curMonth() ? `Day ${new Date().getDate()} of ${daysIn(m)}` : ''}</div><h1>${monthName(m)}</h1></div>
    <div class="row" style="gap:6px"><a class="ghost" style="display:flex;align-items:center" href="#help" aria-label="Help">?</a><a class="ghost" style="display:flex;align-items:center" href="#month/${addMonths(m, -1)}" aria-label="Previous month">‹</a><a class="ghost" style="display:flex;align-items:center" href="#month/${addMonths(m, 1)}" aria-label="Next month">›</a></div></div>
  ${syncLine()}
  <div class="grid2"><div>
  <div class="hero"><span class="lbl">Left to spend on day-to-day things</span>
    <div><span class="big" style="color:${left < 0 ? '#FFB4A8' : '#fff'}">${eur(left)}</span><span class="of">of ${eur(limits)}</span></div>
    ${bar(spent, limits, '#7FD1C4', pace)}<span class="note">${esc(paceNote)}</span></div>
  <a class="card row" href="#goals" style="margin-top:12px;color:var(--ink)"><div><div class="tiny muted">Saved this month</div><div style="font-size:16px;font-weight:600">${eur(saved)} of ${eur(goal)} goal</div></div>
    ${saved >= goal && goal > 0 ? '<span class="chip">Goal reached</span>' : `<span class="chip" style="background:#F2EFE7;color:var(--muted)">${eur(Math.max(0, goal - saved))} to go</span>`}</a>
  <div class="row tiny muted" style="margin-top:14px"><span>Categories you log</span><a href="#limits/${m}" style="font-weight:600">Edit limits</a></div>
  ${rows}
  <a class="row small" style="padding:10px 0;color:var(--muted)" href="#bills/${m}"><span>Fixed bills, counted automatically <span style="color:var(--teal-d);font-weight:600">· See and edit</span></span><span>${eur(fixedMonthly(m))} a month</span></a>
  <a class="row small" style="padding:0 0 10px;color:var(--muted)" href="#pot"><span>Into the pot this month <span style="color:var(--teal-d);font-weight:600">· See the pot</span></span><span>${eur(potMonthly(m))}</span></a>
  <div class="row small muted" style="padding:0 0 10px"><span>Income logged this month</span><span class="inc">${eur(income)}</span></div>
  </div><div>
  <h2>Latest entries</h2>${latest.length ? latest.map(entryRow).join('') : '<div class="empty">Nothing logged yet. Press + to log your first spend.</div>'}
  </div></div>`;
}
function entryRow(e) {
  const sign = e.type === 'income' ? '+ ' : e.type === 'saving' ? '→ ' : '';
  const amt = e.currency === 'GBP' ? `£ ${Number(e.amount).toFixed(2)}` : eur(e.amount, true);
  const d = new Date(e.date + 'T12:00:00');
  return `<button class="entry" onclick="editEntry('${esc(e.id)}')"><div><div class="what">${esc(e.note || e.category)}</div><div class="tiny muted">${esc(e.category)} · ${d.getDate()} ${MONTHS[d.getMonth()].slice(0, 3)} · ${esc(e.account)}</div></div><span class="amt ${e.type === 'spend' ? '' : 'inc'}">${sign}${amt}</span></button>`;
}

function viewAdd() {
  if (!draft) draft = newDraft('spend');
  const d = draft, isEdit = !!d.existing;
  const kinds = d.type === 'spend' ? [...cats('monthly'), ...cats('yearly')] : cats(d.type);
  if (!kinds.find((c) => c.name === d.category)) d.category = kinds.length ? kinds[0].name : '';
  const acc = (data.accounts || []).find((a) => a.name === d.account) || { currency: 'EUR' };
  const cur = acc.currency === 'GBP' ? 'GBP' : 'EUR';
  const v = parseFloat(d.amt || '0') || 0, ve = toEur(v, cur);
  let hint = '', hintColor = C.teal;
  const cat = kinds.find((c) => c.name === d.category);
  if (d.type === 'spend' && cat) {
    const m = monthOf(d.date), yearly = cat.kind === 'yearly';
    const lim = yearly ? catLimit(cat, m) : catLimit(cat, m);
    const already = yearly ? spentCatYear(cat.name, m.slice(0, 4)) : spentCat(cat.name, m);
    const before = isEdit && d.existing.category === cat.name ? Number(d.existing.eur) : 0;
    const after = lim - (already - before) - ve;
    hint = after >= 0 ? `${eur(after)} left in ${cat.name} ${yearly ? 'this year' : 'this month'} after this` : `This puts ${cat.name} ${eur(-after)} over its limit`;
    if (after < 0) hintColor = C.red;
  } else if (d.type === 'income') hint = `Adds ${eur(ve, true)} to this month's income`;
  else hint = `Counts towards this month's saving goal`;
  if (cur === 'GBP') hint += ` (about ${eur(ve, true)})`;
  const keys = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '.', '0', 'del'];
  return `
  <div class="row"><a href="#month" onclick="draft=null" style="min-height:44px;display:flex;align-items:center">Cancel</a>
    <div class="seg">${['spend', 'income', 'saving'].map((t) => `<button class="${d.type === t ? 'on' : ''}" onclick="setType('${t}')">${{ spend: 'Spending', income: 'Income', saving: 'Saving' }[t]}</button>`).join('')}</div>
    <span style="min-width:44px"></span></div>
  <div class="amount" style="color:${d.type === 'spend' ? 'var(--ink)' : C.teal}">${d.type === 'income' ? '+ ' : ''}${cur === 'GBP' ? '£' : '€'} ${esc(d.amt || '0')}</div>
  <div class="hint" style="color:${hintColor}">${esc(hint)}</div>
  <h2 class="tiny muted" style="font-weight:400">${d.type === 'spend' ? 'Category' : d.type === 'income' ? 'Kind of income' : 'Where to'}</h2>
  <div class="chips">${kinds.map((c) => `<button class="${c.name === d.category ? 'on' : ''}" onclick='setCat(${JSON.stringify(c.name)})'>${esc(c.name)}</button>`).join('')}</div>
  <div class="row" style="margin-top:12px;align-items:flex-end">
    <label class="field" style="flex:1">Note (optional)<input id="note" value="${esc(d.note)}" placeholder="e.g. Lidl weekly shop" oninput="draft.note=this.value"></label>
    <label class="field" style="width:130px">Account<select onchange="draft.account=this.value;render()">${(data.accounts || []).map((a) => `<option ${a.name === d.account ? 'selected' : ''}>${esc(a.name)}</option>`).join('')}</select></label></div>
  <label class="field" style="margin-top:10px">Date<input type="date" value="${esc(d.date)}" onchange="draft.date=this.value;render()"></label>
  <div class="keys">${keys.map((k) => `<button onclick="press('${k}')" aria-label="${k === 'del' ? 'Delete' : k}">${k === 'del' ? '⌫' : k}</button>`).join('')}</div>
  <button class="primary" ${v > 0 && d.category ? '' : 'disabled'} onclick="saveDraft()">${isEdit ? 'Save changes' : 'Save'}</button>
  ${isEdit ? `<button class="ghost danger" style="width:100%;margin-top:10px;min-height:48px" onclick="deleteDraft()">Delete this entry</button>` : ''}`;
}
function newDraft(type) { const accs = data.accounts || []; return { type, amt: '', category: '', note: '', account: accs.length ? accs[0].name : '', date: today() }; }
function setType(t) { draft.type = t; draft.category = ''; render(); }
function setCat(n) { draft.category = n; render(); }
function press(k) {
  let a = draft.amt || '';
  if (k === 'del') a = a.slice(0, -1);
  else if (k === '.') { if (!a.includes('.')) a = (a || '0') + '.'; }
  else if (!(a.includes('.') && a.split('.')[1].length >= 2)) a = (a === '0' ? '' : a) + k;
  draft.amt = a; render();
}
function saveDraft() {
  const d = draft, acc = (data.accounts || []).find((a) => a.name === d.account) || { currency: 'EUR' };
  const cur = acc.currency === 'GBP' ? 'GBP' : 'EUR', v = parseFloat(d.amt);
  if (!(v > 0)) return;
  const entry = { id: d.existing ? d.existing.id : uid(), date: d.date, type: d.type, category: d.category, amount: v, currency: cur, eur: Math.round(toEur(v, cur) * 100) / 100, account: d.account, note: d.note || '', savedAt: new Date().toISOString() };
  queueOp({ type: d.existing ? 'updateEntry' : 'addEntry', entry });
  draft = null; toast(d.existing ? 'Changes saved' : 'Saved. Limits updated.'); location.hash = '#month';
}
function editEntry(id) {
  const e = data.entries.find((x) => x.id === id); if (!e) return;
  draft = { type: e.type, amt: String(e.amount), category: e.category, note: e.note, account: e.account, date: e.date, existing: e };
  location.hash = '#add'; render();
}
function deleteDraft() { queueOp({ type: 'deleteEntry', id: draft.existing.id }); draft = null; toast('Entry deleted'); location.hash = '#month'; }

function viewCat(name, m) {
  const c = (data.categories || []).find((x) => x.name === name); if (!c) return '<div class="empty">Category not found.</div>';
  const y = m.slice(0, 4), yearly = c.kind === 'yearly';
  const l = catLimit(c, m), s = spentCat(name, m), sy = spentCatYear(name, y);
  const ylim = yearly ? l : Array.from({ length: 12 }, (_, i) => catLimit(c, y + '-' + pad(i + 1))).reduce((a, b) => a + b, 0);
  const hist = Array.from({ length: 6 }, (_, i) => addMonths(m, i - 5)).map((mm) => ({ mm, v: spentCat(name, mm), l: catLimit(c, mm) }));
  const max = Math.max(1, ...hist.map((h) => Math.max(h.v, h.l)));
  const list = (yearly ? entriesInYear(y, 'spend') : entriesIn(m, 'spend')).filter((e) => e.category === name).sort((a, b) => String(b.date).localeCompare(String(a.date)));
  return `
  <a href="#month/${m}" style="min-height:44px;display:flex;align-items:center">‹ ${MONTHS[Number(m.slice(5)) - 1]}</a>
  <div class="row"><div><h1>${esc(name)}</h1><div class="small muted">${esc(c.covers)}</div></div><a class="ghost" style="display:flex;align-items:center" href="#limits/${m}">Edit limit</a></div>
  <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:14px">
    ${yearly ? '' : `<div class="card"><div class="tiny muted">This month</div><div style="font-size:20px;font-weight:700;color:${tone(s, l, paceOf(m))}">${eur(s)} <span class="small muted" style="font-weight:500">/ ${eur(l).slice(2)}</span></div>${bar(s, l, tone(s, l, paceOf(m)))}</div>`}
    <div class="card"><div class="tiny muted">This year</div><div style="font-size:20px;font-weight:700;color:${tone(sy, ylim, 0.5)}">${eur(sy)} <span class="small muted" style="font-weight:500">/ ${eur(ylim).slice(2)}</span></div>${bar(sy, ylim, tone(sy, ylim, 1))}</div>
  </div>
  ${yearly ? '' : `<div class="card" style="margin-top:12px"><div class="tiny muted" style="margin-bottom:8px">Last 6 months (grey line = limit)</div>
    <div style="display:grid;grid-template-columns:repeat(6,1fr);gap:8px;align-items:end;height:90px">${hist.map((h) => `<div style="position:relative;height:90px;display:flex;align-items:flex-end"><div style="width:100%;height:${Math.round(h.v / max * 90)}px;background:${h.v > h.l ? '#D9A374' : '#7FB8AF'};border-radius:6px 6px 0 0"></div><div style="position:absolute;left:0;right:0;bottom:${Math.round(h.l / max * 90)}px;border-top:2px dashed #9AA3A5"></div></div>`).join('')}</div>
    <div style="display:grid;grid-template-columns:repeat(6,1fr);gap:8px;text-align:center" class="tiny muted">${hist.map((h) => `<span><b style="color:var(--ink)">${eur(h.v)}</b><br>${MONTHS[Number(h.mm.slice(5)) - 1].slice(0, 3)}</span>`).join('')}</div></div>`}
  <h2>${yearly ? 'Entries this year' : 'Entries this month'}</h2>
  ${list.length ? list.map(entryRow).join('') : '<div class="empty">No entries yet.</div>'}`;
}

function viewYear(y) {
  const months = Array.from({ length: 12 }, (_, i) => y + '-' + pad(i + 1));
  const goals = months.map(savingGoal), saved = months.map((m) => sum(entriesIn(m, 'saving')));
  const maxv = Math.max(1, ...goals, ...saved);
  const totalGoal = goals.reduce((a, b) => a + b, 0), totalSaved = saved.reduce((a, b) => a + b, 0);
  const m = y === curMonth().slice(0, 4) ? curMonth() : y + '-12';
  const yp = y === curMonth().slice(0, 4) ? (new Date().getMonth() + new Date().getDate() / 31) / 12 : (y < curMonth() ? 1 : 0);
  const yearlyRows = cats('yearly').map((c) => { const l = catLimit(c, m), s = spentCatYear(c.name, y), t = tone(s, l, yp); return `<a class="cat" href="#cat/${encodeURIComponent(c.name)}/${m}"><div class="row"><span style="font-size:15px;font-weight:500">${esc(c.name)}</span><span class="nums"><b style="color:${t}">${eur(s)}</b><span class="muted"> / ${eur(l).slice(2)}</span></span></div>${bar(s, l, t, yp)}</a>`; }).join('');
  const monthlyRows = cats('monthly').map((c) => { const l = months.reduce((a, mm) => a + catLimit(c, mm), 0), s = spentCatYear(c.name, y), t = tone(s, l, yp); return `<div class="cat"><div class="row"><span style="font-size:15px;font-weight:500">${esc(c.name)}</span><span class="nums"><b style="color:${t}">${eur(s)}</b><span class="muted"> / ${eur(l).slice(2)}</span></span></div>${bar(s, l, t, yp)}</div>`; }).join('');
  return `
  <div class="row"><h1>${y}</h1><div class="row" style="gap:6px"><a class="ghost" style="display:flex;align-items:center" href="#year/${Number(y) - 1}" aria-label="Previous year">‹</a><a class="ghost" style="display:flex;align-items:center" href="#year/${Number(y) + 1}" aria-label="Next year">›</a></div></div>
  ${syncLine()}
  <div class="grid2"><div>
  <div class="card" style="margin-top:12px"><div class="row"><b style="font-size:14px">Saved each month</b><span class="tiny muted">${eur(totalSaved)} of ${eur(totalGoal)}</span></div>
    <div style="display:grid;grid-template-columns:repeat(12,1fr);gap:4px;align-items:end;height:70px;margin-top:10px">${months.map((mm, i) => `<div style="position:relative;height:70px;display:flex;align-items:flex-end"><div style="width:100%;height:${Math.round(saved[i] / maxv * 66)}px;background:${C.teal};border-radius:4px 4px 0 0"></div><div style="position:absolute;left:0;right:0;bottom:0;height:${Math.round(goals[i] / maxv * 66)}px;border:1.5px dashed #9AA3A5;border-bottom:0;border-radius:4px 4px 0 0"></div></div>`).join('')}</div>
    <div style="display:grid;grid-template-columns:repeat(12,1fr);gap:4px;text-align:center;font-size:10px" class="muted">${MONTHS.map((n) => `<span>${n[0]}</span>`).join('')}</div>
    <div class="tiny muted" style="margin-top:6px">Dashed outline = saving goal. Filled = what you logged as saved.</div></div>
  <h2>Yearly budgets</h2>${yearlyRows}
  </div><div>
  <h2>Day-to-day categories this year</h2>${monthlyRows}
  </div></div>`;
}

function mortgageCard() {
  const S = mortgageState();
  return `<a class="card row" href="#mortgage" style="margin-top:10px;color:var(--ink)"><div><b style="font-size:15px">Mortgage</b><div class="tiny muted">${S ? (S.months != null ? 'Paid off around ' + monthName(addMonths(curMonth(), S.months)) : '') : 'Enter the balance to start'}</div></div><span class="row" style="gap:8px"><span class="small">${S ? eur(S.bal) + ' left' : ''}</span><span aria-hidden="true">›</span></span></a>`;
}
function viewGoals() {
  const m = curMonth(), goal = savingGoal(m), saved = sum(entriesIn(m, 'saving'));
  const next = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((i) => addMonths(m, i)).find((mm) => savingGoal(mm) !== goal);
  const goals = (data.goals || []).map((g) => { const t = Number(g.target) || 0, c = Number(g.current) || 0; return `<div class="card" style="margin-top:10px"><div class="row"><b style="font-size:15px">${esc(g.name)}</b><span class="small muted">${eur(c)} / ${eur(t).slice(2)}</span></div><div style="margin:8px 0 6px">${bar(c, t, C.teal)}</div><div class="tiny muted">${esc(g.note)}</div></div>`; }).join('');
  return `
  <div class="small muted">From your savings and retirement plan</div><h1>Saving goals</h1>
  <div class="hero"><div class="row"><span class="lbl">Monthly saving, ${MONTHS[Number(m.slice(5)) - 1]}</span><a href="#limits/${m}" style="color:#fff;font-size:13px;font-weight:600;text-decoration:underline">Change goal</a></div>
    <div><span class="big">${eur(saved)}</span><span class="of">of ${eur(goal)}</span></div>
    <span class="note">${next ? `The goal changes to ${eur(savingGoal(next))} in ${monthName(next)}.` : ''} Log a transfer to savings with the Saving switch on the + screen.</span></div>
  ${goals}
  ${potCard()}
  ${mortgageCard()}
  <div class="tiny muted" style="margin-top:10px">Targets and current amounts are kept in the Goals tab of the sheet.</div>`;
}

/* ---------- Fixed bills ---------- */
/** Same rule as the Apps Script: a bill change starts in op.from. Earlier rows of that bill end the month
 *  before, rows that would start on or after op.from are replaced. A stop just ends the bill. */
function applyFixedOp(list, op) {
  if (list.some((f) => f.id && String(f.id) === String(op.id))) return list;
  const out = [];
  for (const f of list) {
    if (f.name !== op.name) { out.push(f); continue; }
    const from = String(f.from || ''), until = String(f.until || '');
    if (from && from >= op.from) continue;
    if (!until || until >= op.from) out.push(Object.assign({}, f, { until: addMonths(op.from, -1) }));
    else out.push(f);
  }
  if (!op.stop) out.push({ name: op.name, amount: Number(op.amount), currency: op.currency, often: op.often, chargeMonth: op.chargeMonth || '', from: op.from, until: op.until || '', note: op.note || '', id: op.id });
  return out;
}
function billLabel(f) {
  const a = (f.currency === 'GBP' ? '£ ' + Number(f.amount).toLocaleString('en-GB') : eur(f.amount, Number(f.amount) % 1 !== 0));
  return a + (f.often === 'yearly' ? ' a year' : ' a month');
}
function billsActive(m) { return (data.fixed || []).filter((f) => inRange(m, f.from, f.until)); }
function viewBills(m) {
  const act = billsActive(m), later = (data.fixed || []).filter((f) => f.from && String(f.from) > m && !act.some((a) => a.name === f.name));
  const line = (f, extra) => {
    const ends = f.until ? `until ${monthName(String(f.until))}` : '';
    const per = f.often === 'yearly' || f.currency === 'GBP' ? `${eur(toEur(Number(f.amount), f.currency) / (f.often === 'yearly' ? 12 : 1))} a month` : '';
    const sub = [extra, per, f.often === 'yearly' && f.chargeMonth ? 'charged in ' + MONTHS[Number(f.chargeMonth) - 1] : '', ends].filter(Boolean).join(' · ');
    return `<a class="entry" href="#bill/${encodeURIComponent(f.name)}/${m}"><div><div class="what">${esc(f.name.replace(/^sub\s*-\s*/i, ''))}</div>${sub ? `<div class="tiny muted">${esc(sub)}</div>` : ''}</div><span class="amt">${esc(billLabel(f))}</span></a>`;
  };
  const isSub = (f) => /^sub\s*-\s*/i.test(f.name);
  const subs = act.filter(isSub), rest = act.filter((f) => !isSub(f));
  const monthly = rest.filter((f) => f.often !== 'yearly'), yearly = rest.filter((f) => f.often === 'yearly');
  const subTotal = subs.reduce((t, f) => t + toEur(Number(f.amount) || 0, f.currency) / (f.often === 'yearly' ? 12 : 1), 0);
  return `<div class="row"><div><div class="small muted">Counted automatically every month</div><h1>Fixed bills</h1></div>
    <div class="row" style="gap:6px"><a class="ghost" style="display:flex;align-items:center" href="#bills/${addMonths(m, -1)}" aria-label="Previous month">‹</a><a class="ghost" style="display:flex;align-items:center" href="#bills/${addMonths(m, 1)}" aria-label="Next month">›</a></div></div>
  ${syncLine()}
  <div class="hero"><span class="lbl">${monthName(m)}</span><div><span class="big">${eur(fixedMonthly(m))}</span><span class="of">a month</span></div>
    <span class="note">Yearly bills are spread over 12 months. Pounds are converted at ${rate()}.</span></div>
  <h2>Monthly</h2>${monthly.map((f) => line(f)).join('') || '<div class="empty">None.</div>'}
  <h2>Yearly</h2>${yearly.map((f) => line(f)).join('') || '<div class="empty">None.</div>'}
  ${subs.length ? `<div class="row" style="margin-top:18px"><h2 style="margin:0">Subscriptions</h2><span class="small muted">${eur(subTotal)} a month</span></div>${subs.map((f) => line(f)).join('')}` : ''}
  ${later.length ? `<h2>Starting later</h2>${later.map((f) => line(f, 'from ' + monthName(String(f.from)))).join('')}` : ''}
  <a class="primary" style="display:flex;align-items:center;justify-content:center" href="#bill/new/${m}">Add a bill</a>
  <div class="tiny muted" style="margin-top:10px">Tap a bill to change its amount from a chosen month, or to stop it. Earlier months keep the old amount. A bill whose name starts with "Sub - " is listed under Subscriptions.</div>`;
}
let billDraft = null;
function monthOptions(sel, start, n, blank) {
  let o = blank ? `<option value="" ${!sel ? 'selected' : ''}>${blank}</option>` : '';
  for (let i = 0; i < n; i++) { const mm = addMonths(start, i); o += `<option value="${mm}" ${mm === sel ? 'selected' : ''}>${monthName(mm)}</option>`; }
  return o;
}
function viewBill(name, m) {
  const isNew = name === 'new';
  if (!billDraft || billDraft.key !== name + '/' + m) {
    const f = isNew ? null : (billsActive(m).find((x) => x.name === name) || (data.fixed || []).filter((x) => x.name === name).slice(-1)[0]);
    billDraft = { key: name + '/' + m, isNew, name: isNew ? '' : name, amount: f ? String(f.amount) : '', currency: f ? f.currency || 'EUR' : 'EUR', often: f ? f.often || 'monthly' : 'monthly', chargeMonth: f ? String(f.chargeMonth || '') : '', from: m, until: f ? String(f.until || '') : '', note: f ? f.note || '' : '', stopFrom: addMonths(m, 1), err: '' };
  }
  const B = billDraft, start = addMonths(m, -12);
  const untilStart = B.from;
  return `<div class="row"><a href="#bills/${m}" onclick="billDraft=null" style="min-height:44px;display:flex;align-items:center">Cancel</a><b>${isNew ? 'Add a bill' : esc(B.name)}</b><span style="min-width:44px"></span></div>
  ${isNew ? `<label class="field" style="margin-top:10px">Name<input value="${esc(B.name)}" oninput="billDraft.name=this.value" placeholder="For example Gym"></label>` : ''}
  <div class="row" style="gap:10px;margin-top:10px;align-items:flex-end">
    <label class="field" style="flex:1">Amount<input inputmode="decimal" value="${esc(B.amount)}" oninput="billDraft.amount=this.value"></label>
    <label class="field" style="width:100px">Currency<select onchange="billDraft.currency=this.value">${['EUR', 'GBP'].map((c) => `<option ${c === B.currency ? 'selected' : ''}>${c}</option>`).join('')}</select></label></div>
  <div class="row" style="gap:10px;margin-top:10px;align-items:flex-end">
    <label class="field" style="flex:1">How often<select onchange="billDraft.often=this.value;render()"><option value="monthly" ${B.often !== 'yearly' ? 'selected' : ''}>Every month</option><option value="yearly" ${B.often === 'yearly' ? 'selected' : ''}>Once a year</option></select></label>
    ${B.often === 'yearly' ? `<label class="field" style="flex:1">Charged in<select onchange="billDraft.chargeMonth=this.value"><option value="">Not sure</option>${MONTHS.map((mn, i) => `<option value="${i + 1}" ${String(i + 1) === B.chargeMonth ? 'selected' : ''}>${mn}</option>`).join('')}</select></label>` : ''}</div>
  <div class="row" style="gap:10px;margin-top:10px;align-items:flex-end">
    <label class="field" style="flex:1">${isNew ? 'Starts in' : 'New amount applies from'}<select onchange="billDraft.from=this.value;render()">${monthOptions(B.from, start, 48)}</select></label>
    <label class="field" style="flex:1">Ends after<select onchange="billDraft.until=this.value">${monthOptions(B.until >= untilStart ? B.until : '', untilStart, 180, 'No end date')}</select></label></div>
  <label class="field" style="margin-top:10px">Note<input value="${esc(B.note)}" oninput="billDraft.note=this.value"></label>
  ${B.err ? `<p class="small" style="color:${C.red}">${esc(B.err)}</p>` : ''}
  <button class="primary" onclick="saveBill()">${isNew ? 'Add bill' : 'Save change'}</button>
  ${isNew ? '' : `<div class="card" style="margin-top:18px"><b>Stop this bill</b><div class="tiny muted" style="margin:4px 0 8px">For example when a loan is paid off or a subscription is cancelled. Months before keep counting it.</div>
    <div class="row" style="gap:10px;align-items:flex-end"><label class="field" style="flex:1">Last month it is paid<select onchange="billDraft.stopFrom=addMonths(this.value,1)">${monthOptions(addMonths(B.stopFrom, -1), start, 200)}</select></label>
    <button class="ghost danger" style="min-height:44px" onclick="stopBill()">Stop bill</button></div></div>`}`;
}
function saveBill() {
  const B = billDraft, amt = Number(String(B.amount).replace(',', '.'));
  const name = String(B.name).trim();
  if (!name) { B.err = 'Please give the bill a name.'; return render(); }
  if (B.isNew && (data.fixed || []).some((f) => f.name.toLowerCase() === name.toLowerCase())) { B.err = 'There is already a bill with this name. Tap it in the list to change it.'; return render(); }
  if (!(amt >= 0) || String(B.amount).trim() === '') { B.err = 'Please enter the amount as a number.'; return render(); }
  queueOp({ type: 'setFixed', fixed: { id: uid(), name, amount: amt, currency: B.currency, often: B.often, chargeMonth: B.often === 'yearly' ? B.chargeMonth : '', from: B.from, until: B.until && B.until >= B.from ? B.until : '', note: B.note || 'Set in the app' } });
  const m = B.key.split('/')[1]; billDraft = null; toast(B.isNew ? 'Bill added' : 'Bill updated'); location.hash = '#bills/' + m;
}
function stopBill() {
  const B = billDraft;
  queueOp({ type: 'setFixed', fixed: { id: uid(), name: B.name, from: B.stopFrom, stop: true } });
  const m = B.key.split('/')[1]; billDraft = null; toast('Bill stopped after ' + monthName(addMonths(B.stopFrom, -1))); location.hash = '#bills/' + m;
}

/* ---------- Mortgage ---------- */
function mortgageRate() { return setting('mortgage interest', 3) / 100; }
function payDay() { return Math.min(28, Math.max(1, setting('mortgage payment day', 1))); }
function isOverpayBill(f) { return /mortgage/i.test(f.name) && /overpay/i.test(f.name); }
/** The regular overpayment in month m: fixed bills named "Mortgage overpayment". Counted automatically, never logged by hand. */
function monthlyOverpay(m) {
  return (data.fixed || []).filter((f) => isOverpayBill(f) && f.often !== 'yearly' && inRange(m, f.from, f.until)).reduce((t, f) => t + toEur(Number(f.amount) || 0, f.currency), 0);
}
/** Months until the loan is paid off from balance bal, and the interest paid on the way. extra(m) is the overpayment in month m. */
function payoff(bal, pay, r, extra) {
  let months = 0, interest = 0;
  while (bal > 0.5 && months < 600) {
    const x = extra(addMonths(curMonth(), months + 1)), i = bal * r;
    if (pay + x <= i) return { months: null, interest };
    interest += i; bal -= Math.min(bal, pay + x - i); months++;
  }
  return { months: bal > 0.5 ? null : months, interest };
}
/** The regular payment in month m: the fixed bill whose name starts with "Mortgage", leaving out the overpayment. */
function mortgagePayment(m) {
  const bills = (data.fixed || []).filter((f) => /^mortgage/i.test(f.name) && !isOverpayBill(f) && f.often !== 'yearly');
  const f = bills.find((x) => inRange(m, x.from, x.until)) || bills.filter((x) => String(x.from || '') > m).sort((a, b) => String(a.from).localeCompare(String(b.from)))[0];
  return f ? toEur(Number(f.amount) || 0, f.currency) : 0;
}
/** Estimate: start from the latest balance from the bank, then each monthly payment pays that month's
 *  interest and the rest reduces the loan; overpayments reduce it directly. */
function mortgageState() {
  const log = (data.mortgage || []).slice().sort((a, b) => String(a.date).localeCompare(String(b.date)));
  const checks = log.filter((r) => /balance/i.test(r.what));
  if (!checks.length) return null;
  const chk = checks[checks.length - 1], r = mortgageRate() / 12, t = today();
  let bal = Number(chk.amount) || 0, interest = 0, principal = 0, over = 0;
  const events = log.filter((x) => /overpay/i.test(x.what) && String(x.date) > String(chk.date) && String(x.date) <= t).map((x) => ({ date: String(x.date), over: Number(x.amount) || 0 }));
  for (let mm = addMonths(monthOf(chk.date), 0); mm <= curMonth(); mm = addMonths(mm, 1)) {
    const d = mm + '-' + pad(payDay());
    if (d > String(chk.date) && d <= t) {
      events.push({ date: d, pay: mortgagePayment(mm) });
      if (monthlyOverpay(mm)) events.push({ date: d, over: monthlyOverpay(mm) });
    }
  }
  events.sort((a, b) => a.date.localeCompare(b.date) || (a.pay ? -1 : 1));
  for (const e of events) {
    if (e.over) { bal -= e.over; over += e.over; continue; }
    const i = bal * r, p = Math.min(bal, e.pay - i);
    interest += i; principal += p; bal -= p;
  }
  bal = Math.max(0, bal);
  // Look ahead with the current payment, with and without the regular overpayment.
  const pay = mortgagePayment(curMonth()), plan = payoff(bal, pay, r, monthlyOverpay), base = payoff(bal, pay, r, () => 0);
  const extra = monthlyOverpay(curMonth()) || monthlyOverpay(addMonths(curMonth(), 1));
  let regularOver = 0;
  for (let mm = t.slice(0, 4) + '-01'; mm <= curMonth(); mm = addMonths(mm, 1)) if (mm + '-' + pad(payDay()) <= t) regularOver += monthlyOverpay(mm);
  const yearOver = log.filter((x) => /overpay/i.test(x.what) && String(x.date).slice(0, 4) === t.slice(0, 4)).reduce((s, x) => s + (Number(x.amount) || 0), regularOver);
  return { chk, bal, interest, principal, over, pay, extra, months: plan.months, futureInterest: plan.interest, base, yearOver, log };
}
let mortDraft = null;
function viewMortgage() {
  const S = mortgageState();
  if (!mortDraft) mortDraft = { what: '', amount: '', date: today(), effect: 'Shorter term', note: '', err: '' };
  const D = mortDraft;
  const paidOff = S && S.months != null ? addMonths(curMonth(), S.months) : null;
  const form = D.what ? `<div class="card" style="margin-top:12px"><b>${D.what === 'Overpayment' ? 'Log an overpayment' : 'Enter the balance from your bank'}</b>
    <div class="row" style="gap:10px;margin-top:8px;align-items:flex-end"><label class="field" style="flex:1">${D.what === 'Overpayment' ? 'Amount paid extra (EUR)' : 'Outstanding balance (EUR)'}<input id="mamt" inputmode="decimal" value="${esc(D.amount)}" oninput="mortDraft.amount=this.value"></label>
    <label class="field" style="flex:1">Date<input type="date" value="${esc(D.date)}" onchange="mortDraft.date=this.value"></label></div>
    ${D.what === 'Overpayment' ? `<label class="field" style="margin-top:10px">What the bank does with it<select onchange="mortDraft.effect=this.value">${['Shorter term', 'Lower payment'].map((x) => `<option ${x === D.effect ? 'selected' : ''}>${x}</option>`).join('')}</select></label>
    <div class="tiny muted" style="margin-top:6px">Any fee the bank charges for paying early is not counted here; you can log it as a spend under Other.</div>` : '<div class="tiny muted" style="margin-top:6px">The estimate restarts from this figure, so it stays accurate. A good habit is to enter it once or twice a year from the bank app.</div>'}
    <label class="field" style="margin-top:10px">Note<input value="${esc(D.note)}" oninput="mortDraft.note=this.value"></label>
    ${D.err ? `<p class="small" style="color:${C.red}">${esc(D.err)}</p>` : ''}
    <div class="row" style="gap:10px"><button class="ghost" style="min-height:54px;margin-top:10px;flex:1" onclick="mortDraft=null;render()">Cancel</button><button class="primary" style="flex:2" onclick="saveMortgage()">Save</button></div></div>` :
    `<div class="row" style="gap:10px;margin-top:12px"><button class="primary" style="margin-top:0;font-size:15px" onclick="mortDraft.what='Overpayment';render()">Log overpayment</button><button class="ghost" style="min-height:54px;width:100%;font-size:15px" onclick="mortDraft.what='Balance check';render()">Enter bank balance</button></div>`;
  const list = S ? S.log.slice().reverse().map((x) => `<div class="entry" style="cursor:default"><div><div class="what">${esc(/overpay/i.test(x.what) ? 'Overpayment' : 'Balance from the bank')}</div><div class="tiny muted">${esc(niceDate(x.date))}${/overpay/i.test(x.what) && x.effect ? ' · ' + esc(x.effect) : ''}${x.note ? ' · ' + esc(x.note) : ''}</div></div>
    <div class="row" style="gap:8px"><span class="amt">${eur(x.amount)}</span>${x.id ? `<button class="ghost danger" style="min-height:36px" onclick='delMortgage(${JSON.stringify(String(x.id))})' aria-label="Delete">Delete</button>` : ''}</div></div>`).join('') : '';
  return `<div class="small muted">Sabadell mortgage</div><h1>Mortgage</h1>${syncLine()}
  ${S ? `<div class="hero"><span class="lbl">Still owed today (estimate)</span><div><span class="big">${eur(S.bal)}</span></div>
    <span class="note">${paidOff ? `At ${eur(S.pay, true)} a month${S.extra ? ` plus ${eur(S.extra)} overpayment` : ''} it is paid off around ${monthName(paidOff)}, with about ${eur(S.futureInterest)} interest still to pay.` : 'Add the monthly mortgage payment as a fixed bill to see when it is paid off.'}</span></div>
  <div class="card" style="margin-top:12px">
    <div class="row small"><span class="muted">Last balance from the bank</span><span style="text-align:right">${eur(S.chk.amount)} on ${esc(niceDate(S.chk.date))}</span></div>
    <div class="row small" style="margin-top:6px"><span class="muted">Paid off since then by regular payments</span><span>${eur(S.principal)}</span></div>
    <div class="row small" style="margin-top:6px"><span class="muted">Paid off since then by overpayments</span><span>${eur(S.over)}</span></div>
    <div class="row small" style="margin-top:6px"><span class="muted">Interest paid since then</span><span>${eur(S.interest)}</span></div>
    <div class="row small" style="margin-top:6px"><span class="muted">Overpaid in ${today().slice(0, 4)}</span><span>${eur(S.yearOver)}</span></div></div>` : '<div class="box bad">Enter the balance from your bank to start tracking.</div>'}
  ${S && S.extra && S.months != null && S.base.months != null ? `<div class="box ok"><b>Your ${eur(S.extra)} a month saves about ${eur(S.base.interest - S.futureInterest)} in interest</b><br>It also pays off the mortgage about ${((S.base.months - S.months) / 12).toFixed(1)} years sooner, if the bank uses it to shorten the term. The app counts it every month, so only log extra overpayments on top of it. To change or stop it, tap Mortgage overpayment under <a href="#bills/${curMonth()}">Fixed bills</a>.</div>` : ''}
  ${form}
  <h2>Log</h2>${list || '<div class="empty">Nothing logged yet.</div>'}
  <div class="tiny muted" style="margin-top:10px">The balance is an estimate at ${(mortgageRate() * 100).toFixed(2)}% interest, with the payment on day ${payDay()} of each month. Both can be changed in the Settings tab of the sheet. The monthly payment comes from <a href="#bill/Mortgage/${curMonth()}">the Mortgage fixed bill</a>.</div>`;
}
function saveMortgage() {
  const D = mortDraft, amt = Number(String(D.amount).replace(/[\s€]/g, '').replace(',', '.'));
  if (!(amt > 0)) { D.err = 'Please enter the amount as a number.'; return render(); }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(D.date)) { D.err = 'Please pick a date.'; return render(); }
  const isOver = D.what === 'Overpayment', effect = D.effect;
  queueOp({ type: 'addMortgage', row: { id: uid(), date: D.date, what: D.what, amount: amt, effect: isOver ? effect : '', note: D.note || '' } });
  mortDraft = null;
  if (isOver && effect === 'Lower payment') { toast('Saved. Now enter the new monthly payment from the bank.'); location.hash = '#bill/Mortgage/' + monthOf(addMonths(curMonth(), 1)); }
  else { toast('Saved'); render(); }
}
function delMortgage(id) { queueOp({ type: 'deleteMortgage', id }); toast('Deleted'); }

/* ---------- The pot ----------
   One separate account that pays for everything that does not come every month:
   the yearly bills (spread over 12 months) and the yearly budgets for travel, car and home repairs.
   Money in: one standing order a month. Money out: each yearly bill in its charge month, and each
   spend logged in a yearly category. You move that money back to your main account when it is charged. */
function settingStr(name) { const s = (data.settings || []).find((x) => String(x.name).toLowerCase().startsWith(name)); return s ? String(s.value == null ? '' : s.value).trim() : ''; }
function yearlyBills(m) { return (data.fixed || []).filter((f) => f.often === 'yearly' && inRange(m, f.from, f.until)); }
function yearlyBillsMonthly(m) { return yearlyBills(m).reduce((s, f) => s + toEur(Number(f.amount) || 0, f.currency) / 12, 0); }
/** What the standing order should be: the irregular-costs budget plus a twelfth of the yearly bills. */
function potRecommended(m) { return pot() + yearlyBillsMonthly(m); }
function potMonthly(m) { const v = Number(settingStr('pot standing order')); return v > 0 ? v : Math.ceil(potRecommended(m) / 5) * 5; }
function potStart() { const s = settingStr('pot start month'); return /^\d{4}-\d{2}/.test(s) ? s.slice(0, 7) : '2027-01'; }
function potBillsIn(m) { return yearlyBills(m).filter((f) => Number(f.chargeMonth) === Number(m.slice(5))); }
function potSpends(m) { const names = cats('yearly').map((c) => c.name); return entriesIn(m, 'spend').filter((e) => names.includes(e.category)); }
function potLog() { return (data.entries || []).filter((e) => e.type === 'pot').sort((a, b) => String(a.date).localeCompare(String(b.date))); }
/** Month by month: in = standing order, out = yearly bills charged that month + yearly-category spends. */
function potMonth(m) {
  const bills = potBillsIn(m), spends = potSpends(m), log = potLog().filter((e) => monthOf(e.date) === m);
  const extraIn = sum(log.filter((e) => e.category === 'Extra in')), takenOut = sum(log.filter((e) => e.category === 'Taken out'));
  const billsOut = bills.reduce((s, f) => s + toEur(Number(f.amount) || 0, f.currency), 0);
  return { m, in: potMonthly(m), bills, billsOut, spends, spendsOut: sum(spends), extraIn, takenOut };
}
function potState() {
  const start = potStart(), cm = curMonth();
  const checks = potLog().filter((e) => e.category === 'Balance check');
  const chk = checks.length ? checks[checks.length - 1] : null;
  // Start from the latest balance check, or from the starting balance at the start month.
  let bal = chk ? Number(chk.eur) || 0 : setting('pot starting balance', 0);
  let from = chk ? addMonths(monthOf(chk.date), 1) : start;
  const rows = [];
  if (!chk) {
    // Money put in or taken out before the pot's first month counts towards its starting balance.
    const early = potLog().filter((e) => monthOf(e.date) < start);
    bal += sum(early.filter((e) => e.category === 'Extra in')) - sum(early.filter((e) => e.category === 'Taken out'));
  }
  const startBal = bal;
  if (chk) {
    // Count what happened in the check's own month after the check date.
    const m0 = monthOf(chk.date), after = (e) => String(e.date) > String(chk.date);
    const pm = potMonth(m0);
    bal -= sum(pm.spends.filter(after)); bal += sum(potLog().filter((e) => monthOf(e.date) === m0 && after(e) && e.category === 'Extra in')); bal -= sum(potLog().filter((e) => monthOf(e.date) === m0 && after(e) && e.category === 'Taken out'));
  }
  for (let m = from; m <= cm; m = addMonths(m, 1)) { const pm = potMonth(m); bal += pm.in + pm.extraIn - pm.billsOut - pm.spendsOut - pm.takenOut; rows.push(Object.assign(pm, { after: bal })); }
  // Look ahead 12 months with only the yearly bills (the irregular budget goes in and out evenly).
  let proj = bal, low = bal, lowM = null;
  for (let i = 1; i <= 12; i++) {
    const m = addMonths(cm, i); if (m < start) continue;
    proj += potMonthly(m) - potBillsIn(m).reduce((s, f) => s + toEur(Number(f.amount) || 0, f.currency), 0) - pot();
    if (proj < low) { low = proj; lowM = m; }
  }
  const started = cm >= start;
  const noMonth = yearlyBills(cm >= start ? cm : start).filter((f) => !f.chargeMonth);
  return { bal, rows, chk, low, lowM, started, start, noMonth, startBal };
}
let potDraft = null;
function viewPot() {
  const S = potState(), cm = curMonth(), m = cm >= S.start ? cm : S.start, pm = potMonth(m);
  const rec = potRecommended(m), so = potMonthly(m), custom = Number(settingStr('pot standing order')) > 0;
  if (!potDraft) potDraft = { what: '', amount: '', date: today(), note: '', err: '' };
  const D = potDraft;
  const outRows = [...pm.bills.map((f) => ({ what: f.name, sub: 'Yearly bill', amt: toEur(Number(f.amount) || 0, f.currency) })), ...pm.spends.map((e) => ({ what: e.note || e.category, sub: e.category + ' · ' + niceDate(e.date), amt: Number(e.eur) || 0 }))];
  const form = D.what ? `<div class="card" style="margin-top:12px"><b>${{ 'Balance check': 'Enter the real pot balance', 'Extra in': 'Add extra money to the pot', 'Taken out': 'Take money out for something else' }[D.what]}</b>
    <div class="row" style="gap:10px;margin-top:8px;align-items:flex-end"><label class="field" style="flex:1">Amount (EUR)<input id="pamt" inputmode="decimal" value="${esc(D.amount)}" oninput="potDraft.amount=this.value"></label>
    <label class="field" style="flex:1">Date<input type="date" value="${esc(D.date)}" onchange="potDraft.date=this.value"></label></div>
    <label class="field" style="margin-top:10px">Note<input id="pnote" value="${esc(D.note)}" oninput="potDraft.note=this.value"></label>
    ${D.err ? `<p class="small" style="color:${C.red}">${esc(D.err)}</p>` : ''}
    <div class="row" style="gap:10px"><button class="ghost" style="min-height:54px;margin-top:10px;flex:1" onclick="potDraft=null;render()">Cancel</button><button class="primary" style="flex:2" onclick="savePot()">Save</button></div></div>`
    : `<div class="row" style="gap:8px;margin-top:12px;flex-wrap:wrap"><button class="ghost" style="flex:1" onclick="potDraft.what='Balance check';render()">Enter real balance</button><button class="ghost" style="flex:1" onclick="potDraft.what='Extra in';render()">Add extra</button><button class="ghost" style="flex:1" onclick="potDraft.what='Taken out';render()">Take out</button></div>`;
  const log = potLog().slice().reverse().map((e) => `<div class="entry" style="cursor:default"><div><div class="what">${esc({ 'Balance check': 'Real balance entered', 'Extra in': 'Extra money in', 'Taken out': 'Taken out' }[e.category] || e.category)}</div><div class="tiny muted">${esc(niceDate(e.date))}${e.note ? ' · ' + esc(e.note) : ''}</div></div>
    <div class="row" style="gap:8px"><span class="amt">${eur(e.eur)}</span><button class="ghost danger" style="min-height:36px" onclick='delPot(${JSON.stringify(String(e.id))})'>Delete</button></div></div>`).join('');
  return `<div class="row"><div><div class="small muted">Money set aside for costs that don't come every month</div><h1>The pot</h1></div><a class="ghost" style="display:flex;align-items:center" href="#help/pot">Help</a></div>${syncLine()}
  <div class="hero"><span class="lbl">${S.started ? 'Should be in the pot now' : 'Starts in ' + monthName(S.start)}</span><div><span class="big" style="color:${S.bal < 0 ? '#FFB4A8' : '#fff'}">${eur(S.bal)}</span></div>
    <span class="note">${S.chk ? `Based on the real balance you entered on ${esc(niceDate(S.chk.date))}, plus what came in and went out since.` : `${S.started ? `Counted from ${eur(S.startBal)} at the start of ${monthName(S.start)}, plus the standing order each month, minus what went out.` : `What is in the pot when it starts. From then on the standing order of ${eur(so)} goes in every month.`} Enter the real balance from your bank now and then to keep it exact.`}</span></div>
  ${S.low < 0 ? `<div class="box bad"><b>The pot would run short by ${eur(-S.low)} in ${monthName(S.lowM)}</b><br>Big yearly bills come before enough has built up. Put about ${eur(Math.ceil(-S.low / 50) * 50)} in once at the start (the Add extra button), so it never goes below zero.</div>` : ''}
  ${S.noMonth.length ? `<div class="box bad">These yearly bills have no charge month yet, so the pot can't tell when they go out: <b>${esc(S.noMonth.map((f) => f.name).join(', '))}</b>. Set the month on the <a href="#bills/${m}">Fixed bills</a> screen.</div>` : ''}
  <h2>${m > cm ? 'Coming up in ' + monthName(m) : monthName(m)}</h2>
  <div class="card">
    <div class="row small"><span>In: standing order</span><b class="inc">+ ${eur(so)}</b></div>
    ${outRows.length ? outRows.map((r) => `<div class="row small" style="margin-top:6px"><span>Out: ${esc(r.what)} <span class="muted">· ${esc(r.sub)}</span></span><b>− ${eur(r.amt)}</b></div>`).join('') : `<div class="small muted" style="margin-top:6px">${m > cm ? 'No yearly bills are due this month.' : 'Nothing has gone out this month.'}</div>`}
    ${outRows.length ? `<div class="box ok" style="margin-top:10px">${m > cm ? 'When these are charged to your main account, move' : 'These were paid from your main account, so move'} <b>${eur(outRows.reduce((s, r) => s + r.amt, 0))}</b> from the pot back to it.</div>` : ''}
  </div>
  <h2>The standing order</h2>
  <div class="card small">
    <div class="row"><span>Irregular costs (travel, car, home repairs)</span><span>${eur(pot())}</span></div>
    <div class="row" style="margin-top:6px"><span>Yearly bills, a twelfth of ${eur(yearlyBillsMonthly(m) * 12)}</span><span>${eur(yearlyBillsMonthly(m))}</span></div>
    <div class="row" style="margin-top:6px;font-weight:600"><span>Needed each month</span><span>${eur(rec)}</span></div>
    <div class="tiny muted" style="margin-top:8px">${custom ? `Your standing order is set to ${eur(so)} in the Settings tab of the sheet.` : `The app assumes a standing order of ${eur(so)} (rounded up). If yours is different, put the real amount in the Settings tab of the sheet, on the row "Pot standing order per month".`}</div>
  </div>
  ${form}
  ${log ? `<h2>Pot log</h2>${log}` : ''}`;
}
function savePot() {
  const D = potDraft, amt = Number(String(D.amount).replace(/[\s€]/g, '').replace(',', '.'));
  if (!(amt >= 0) || String(D.amount).trim() === '') { D.err = 'Please enter the amount as a number.'; return render(); }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(D.date)) { D.err = 'Please pick a date.'; return render(); }
  const accs = data.accounts || [];
  queueOp({ type: 'addEntry', entry: { id: uid(), date: D.date, type: 'pot', category: D.what, amount: amt, currency: 'EUR', eur: amt, account: accs.length ? accs[0].name : '', note: D.note || '' } });
  potDraft = null; toast('Saved'); render();
}
function delPot(id) { queueOp({ type: 'deleteEntry', id }); toast('Deleted'); }
function potCard() {
  const S = potState();
  return `<a class="card row" href="#pot" style="margin-top:10px;color:var(--ink)"><div><b style="font-size:15px">The pot</b><div class="tiny muted">For yearly bills, travel and repairs</div></div><span class="row" style="gap:8px"><span class="small">${S.started ? eur(S.bal) : 'Starts ' + monthName(S.start)}</span><span aria-hidden="true">›</span></span></a>`;
}

/* ---------- Help ---------- */
function viewHelp(section) {
  const so = potMonthly(curMonth() >= potStart() ? curMonth() : potStart());
  const S = (id, title, body) => `<div class="card" id="help-${id}" style="margin-top:12px${section === id ? ';border-color:' + C.teal : ''}"><b style="font-size:16px">${title}</b><div class="small" style="line-height:1.55;margin-top:6px">${body}</div></div>`;
  return `<div class="row"><h1>How it works</h1><a class="ghost" style="display:flex;align-items:center" href="#month">Done</a></div>
  ${S('money', 'Where your salary goes', `Every month your salary is split into five parts:
    <ol style="padding-left:18px;margin:6px 0"><li><b>Fixed bills</b>: mortgage, loans, utilities, therapy, subscriptions. They leave your account by themselves. You don't log them.</li>
    <li><b>The pot</b>: one standing order to a separate account, for costs that don't come every month (see below).</li>
    <li><b>Saving</b>: your monthly saving goal. Log the transfer with the Saving switch on the + screen.</li>
    <li><b>Day-to-day spending</b>: groceries, eating out and the other monthly categories. This is what you log.</li>
    <li><b>Spare</b>: anything left over. The Edit limits screen shows it, and you can add it to saving or a limit.</li></ol>`)}
  ${S('left', '"Left to spend on day-to-day things"', `Your monthly limits added up, minus what you logged in those categories this month. It only covers the day-to-day categories, not fixed bills, the pot or saving. The bar fills as you spend; the small mark is how far through the month you are. Amber means you are spending faster than the month is passing, red means over the limit.`)}
  ${S('pot', 'The pot', `The pot is a separate account (for example a Revolut pocket) for everything that doesn't come every month. It has two parts:
    <ul style="padding-left:18px;margin:6px 0"><li><b>Yearly bills</b>, such as home insurance, council tax, car insurance and website hosting. They are charged once a year, so you put away a twelfth of them each month.</li>
    <li><b>Irregular costs</b>: the yearly budgets for travel, car repairs and home repairs. Nobody knows when the car breaks, so you put away the same amount every month.</li></ul>
    <b>What you do:</b> set up one standing order into the pot each month (now ${eur(so)}). When one of those costs is charged to your main account, move the same amount back from the pot. Log trips and repairs as normal spends in their yearly category. Yearly bills are counted automatically.<br><br>
    <b>What the app does:</b> the Pot screen (on the Goals tab) shows what should be in the pot, what went out this month, and how much to move back. It warns you if a big bill would come before enough has built up. Enter the real balance from your bank now and then, and the app corrects itself.`)}
  ${S('bills', 'Fixed bills', `Everything that is paid automatically, listed on the Fixed bills screen (tap the Fixed bills line on the Month screen). Yearly bills count as a twelfth per month there, because the pot pays for them. To change an amount, tap the bill and choose from which month it applies; earlier months keep the old amount.`)}
  ${S('limits', 'Limits and saving goal', `Tap Edit limits on the Month screen. Change a limit for this month only or from now on. The screen checks that limits plus saving fit into what is left after fixed bills and the pot.`)}
  ${S('yearly', 'Yearly budgets', `Travel, car repairs and home repairs each have a budget per year. Spending there doesn't touch the monthly "left to spend" number. You see it on the Year screen, and it comes out of the pot.`)}
  ${S('mortgage', 'Mortgage', `On the Goals tab. It estimates what you still owe from the last balance you entered, the monthly payment and the interest rate. A fixed bill called Mortgage overpayment is counted automatically every month. Log only extra overpayments on top of that, and enter the bank's balance once or twice a year to keep it exact.`)}`;
}

function viewLimits(m) {
  const monthly = cats('monthly'), yearly = cats('yearly');
  if (!limitDraft || limitDraft.m !== m) {
    limitDraft = { m, scope: 'month', vals: {}, base: {} };
    [...monthly, ...yearly].forEach((c) => { limitDraft.vals[c.name] = limitDraft.base[c.name] = catLimit(c, m); });
    limitDraft.vals['Saving goal'] = limitDraft.base['Saving goal'] = savingGoal(m);
  }
  const L = limitDraft;
  const total = monthly.reduce((s, c) => s + L.vals[c.name], 0), sv = L.vals['Saving goal'];
  const avail = available(m), free = Math.round(avail - total - sv);
  const changed = Object.keys(L.vals).filter((k) => L.vals[k] !== L.base[k]);
  const row = (n, spentTxt, step) => `<div class="row" style="padding:6px 0;border-bottom:1px solid var(--line)"><div><div style="font-size:15px;font-weight:500">${esc(n)}</div><div class="tiny" style="color:${L.vals[n] !== L.base[n] ? C.teal : C.grey}">${esc(spentTxt)}${L.vals[n] !== L.base[n] ? ', was ' + eur(L.base[n]) : ''}</div></div>
    <div class="row" style="gap:6px"><button class="step" onclick='bump(${JSON.stringify(n)},${-step})' aria-label="Lower ${esc(n)}">−</button><span class="limval">${eur(L.vals[n])}</span><button class="step" onclick='bump(${JSON.stringify(n)},${step})' aria-label="Raise ${esc(n)}">+</button></div></div>`;
  let box;
  if (free < 0) box = `<div class="box bad"><b>${eur(-free)} more than you have</b><br>Day-to-day limits (${eur(total)}) plus saving (${eur(sv)}) are more than the ${eur(avail)} left after fixed bills and the irregular-costs pot. <br><button class="ghost" style="margin-top:8px" onclick="bump('Saving goal',${free})">Lower saving to ${eur(sv + free)}</button></div>`;
  else if (free > 0) box = `<div class="box ok"><b>${eur(free)} not assigned yet</b><br>Put it in savings, or leave it as spare room.<br><button class="ghost" style="margin-top:8px" onclick="bump('Saving goal',${free})">Add ${eur(free)} to saving</button></div>`;
  else box = `<div class="box ok"><b>Everything is assigned</b><br>Limits and saving use exactly the ${eur(avail)} left after fixed bills and the pot.</div>`;
  return `
  <div class="row"><a href="#month/${m}" onclick="limitDraft=null" style="min-height:44px;display:flex;align-items:center">Cancel</a><b>Limits and saving</b><span style="min-width:44px"></span></div>
  <div class="seg" style="display:grid;grid-template-columns:1fr 1fr;border-radius:12px;margin-top:8px"><button class="${L.scope === 'month' ? 'on' : ''}" style="border-radius:10px;justify-content:center" onclick="limitDraft.scope='month';render()">For ${MONTHS[Number(m.slice(5)) - 1]} only</button><button class="${L.scope === 'on' ? 'on' : ''}" style="border-radius:10px;justify-content:center" onclick="limitDraft.scope='on';render()">From now on</button></div>
  <div class="hero" style="padding:10px 14px"><div class="row"><div><div style="font-weight:600">Saving goal</div><div class="tiny" style="color:#B9D6D2">${eur(sv)} a month${L.vals['Saving goal'] !== L.base['Saving goal'] ? ', was ' + eur(L.base['Saving goal']) : ''}</div></div>
    <div class="row" style="gap:6px"><button class="step" style="background:#2A5552;border:0;color:#fff" onclick="bump('Saving goal',-50)" aria-label="Lower saving goal">−</button><span class="limval">${eur(sv)}</span><button class="step" style="background:#2A5552;border:0;color:#fff" onclick="bump('Saving goal',50)" aria-label="Raise saving goal">+</button></div></div></div>
  <h2>Monthly limits</h2>${monthly.map((c) => row(c.name, eur(spentCat(c.name, m)) + ' spent', 10)).join('')}
  <h2>Yearly budgets</h2>${yearly.map((c) => row(c.name, eur(spentCatYear(c.name, m.slice(0, 4))) + ' spent this year', 50)).join('')}
  ${box}
  ${L.scope === 'on' ? '<div class="tiny muted" style="margin-top:8px">Changes planned for later months, such as the saving steps from your plan, still apply from their own start month.</div>' : ''}
  <button class="primary" ${changed.length ? '' : 'disabled'} onclick="saveLimits()">Save ${changed.length ? changed.length + ' change' + (changed.length > 1 ? 's' : '') : 'limits'}</button>`;
}
function bump(n, d) { limitDraft.vals[n] = Math.max(0, Math.round(limitDraft.vals[n] + d)); render(); }
function saveLimits() {
  const L = limitDraft;
  Object.keys(L.vals).filter((k) => L.vals[k] !== L.base[k]).forEach((k) => queueOp({ type: 'addChange', change: { id: uid(), what: k, amount: L.vals[k], from: L.m, until: L.scope === 'month' ? L.m : '', note: 'Set in the app' } }));
  const m = L.m; limitDraft = null; toast('Limits saved'); location.hash = '#month/' + m;
}

function viewHistory(m) {
  const list = entriesIn(m).filter((e) => e.type !== 'pot').sort((a, b) => String(b.date + b.savedAt).localeCompare(String(a.date + a.savedAt)));
  return `<div class="row"><h1>History</h1><div class="row" style="gap:6px"><a class="ghost" style="display:flex;align-items:center" href="#history/${addMonths(m, -1)}" aria-label="Previous month">‹</a><a class="ghost" style="display:flex;align-items:center" href="#history/${addMonths(m, 1)}" aria-label="Next month">›</a></div></div>
  <div class="small muted" style="margin:4px 0 8px">${monthName(m)} · tap an entry to change or delete it</div>${syncLine()}
  ${list.length ? list.map(entryRow).join('') : '<div class="empty">Nothing logged this month.</div>'}
  <h2 style="margin-top:28px">Settings</h2><a class="ghost" style="display:inline-flex;align-items:center" href="#setup">Sheet connection</a> <a class="ghost" style="display:inline-flex;align-items:center" href="#bills/${m}">Fixed bills</a> <a class="ghost" style="display:inline-flex;align-items:center" href="#mortgage">Mortgage</a> <a class="ghost" style="display:inline-flex;align-items:center" href="#help">Help</a>`;
}

function viewSetup() {
  return `<h1>Connect to your sheet</h1>
  <p class="small muted" style="line-height:1.5">Paste the web app address from Apps Script (it ends in /exec) and your secret key. Both stay on this device only.</p>
  <label class="field">Web app address<input id="url" value="${esc(setupDraft.url != null ? setupDraft.url : cfg.url)}" oninput="setupDraft.url=this.value" placeholder="https://script.google.com/macros/s/…/exec"></label>
  <label class="field" style="margin-top:10px">Secret key<input id="key" value="${esc(setupDraft.key != null ? setupDraft.key : cfg.key)}" oninput="setupDraft.key=this.value" autocomplete="off"></label>
  <button class="primary" id="connect" onclick="saveSetup()" ${syncing ? 'disabled' : ''}>${syncing ? 'Connecting…' : 'Connect'}</button>
  ${lastSyncError ? `<p class="small" style="color:${C.red};line-height:1.5">${esc(lastSyncError)}</p>` : ''}`;
}
async function saveSetup() {
  const rawUrl = document.getElementById('url').value, key = document.getElementById('key').value.replace(/\s+/g, '');
  // Pick the web app address out of whatever was pasted (extra spaces, a trailing slash, or ?parameters are ignored).
  const m = rawUrl.replace(/\s+/g, '').match(/(?:https?:\/\/)?script\.google\.com\/([^"'<>?#]*?\/(exec|dev))(?=$|[\/?#])/);
  if (!m) {
    const shown = rawUrl.trim().slice(0, 45);
    lastSyncError = 'The web app address should start with https://script.google.com/ and end in /exec. The address box now starts with: "' + shown + (rawUrl.trim().length > 45 ? '…' : '') + '"' + (shown ? '' : ' (it is empty)') + '.';
    render(); return;
  }
  const url = 'https://script.google.com/' + m[1];
  if (m[2] === 'dev') { lastSyncError = 'This is the test address (ending in /dev). Please use the deployment address ending in /exec, from Deploy, then Manage deployments.'; render(); return; }
  if (!key) { lastSyncError = 'Please paste your secret key.'; render(); return; }
  cfg = { url, key }; save(LS.cfg, cfg);
  lastSyncError = '';
  // Stay on this screen while connecting, so any problem is shown right here.
  if (location.hash !== '#setup') { history.replaceState(null, '', '#setup'); }
  await sync();
  if (!lastSyncError && data) { toast('Connected'); location.hash = '#month'; }
}

/* ---------- Router ---------- */
function render() {
  const app = document.getElementById('app');
  const [route, a, b] = location.hash.replace(/^#/, '').split('/').map(decodeURIComponent);
  const tab = document.getElementById('tabbar');
  document.querySelectorAll('.tabbar [data-tab]').forEach((el) => el.classList.toggle('on', el.dataset.tab === (route || 'month')));
  if (!cfg.url || !cfg.key || route === 'setup') { tab.style.display = cfg.url ? '' : 'none'; app.innerHTML = viewSetup(); return; }
  if (!data) { app.innerHTML = `<div class="empty">Loading your sheet…</div>${syncLine()}`; return; }
  tab.style.display = route === 'add' || route === 'limits' || route === 'bill' ? 'none' : '';
  const ae = document.activeElement, focusId = ae && ae.tagName === 'INPUT' && ae.id ? ae.id : null;
  if (route === 'add') app.innerHTML = viewAdd();
  else if (route === 'cat') app.innerHTML = viewCat(a, b || curMonth());
  else if (route === 'year') app.innerHTML = viewYear(a || curMonth().slice(0, 4));
  else if (route === 'goals') app.innerHTML = viewGoals();
  else if (route === 'limits') app.innerHTML = viewLimits(a || curMonth());
  else if (route === 'history') app.innerHTML = viewHistory(a || curMonth());
  else if (route === 'bills') app.innerHTML = viewBills(a || curMonth());
  else if (route === 'bill') app.innerHTML = viewBill(a, b || curMonth());
  else if (route === 'mortgage') app.innerHTML = viewMortgage();
  else if (route === 'pot') app.innerHTML = viewPot();
  else if (route === 'help') { app.innerHTML = viewHelp(a); if (a) { const el = document.getElementById('help-' + a); if (el) setTimeout(() => el.scrollIntoView({ block: 'start' }), 0); } }
  else app.innerHTML = viewMonth(a || curMonth());
  if (focusId) { const n = document.getElementById(focusId); if (n) { n.focus(); try { n.setSelectionRange(n.value.length, n.value.length); } catch (e) { /* not a text box */ } } }
}
window.addEventListener('hashchange', () => { if (location.hash !== '#add') draft = draft && draft.existing ? draft : null; render(); window.scrollTo(0, 0); });
window.addEventListener('online', sync);
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') sync(); });
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
data = applyQueue(serverData());
render();
sync();
