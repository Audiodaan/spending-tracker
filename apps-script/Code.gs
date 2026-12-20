/** @OnlyCurrentDoc */
/**
 * Spending tracker - the link between the web app and this Google Sheet.
 *
 * Setup (once):
 *  1. In the sheet: Extensions > Apps Script. Replace everything in Code.gs with this file. Save.
 *  2. Choose the function "setupKey" in the toolbar and press Run. Allow access when Google asks.
 *     Then open "Execution log": it shows your secret key. Keep it private.
 *  3. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone.
 *     Press Deploy and copy the Web app URL (it ends in /exec).
 *  4. In the tracker app, enter that URL and the key on the Settings screen.
 *
 * "Anyone" only means the URL can be called without a Google login. Every request must
 * carry the secret key, otherwise the script refuses it and touches nothing.
 */

const TABS = {
  entries: 'Entries',
  categories: 'Categories',
  fixed: 'Fixed costs',
  changes: 'Limit changes',
  goals: 'Goals',
  accounts: 'Accounts',
  settings: 'Settings',
};

function setupKey() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('API_KEY', key);
  }
  Logger.log('Your secret key: ' + key);
}

function checkKey_(key) {
  const real = PropertiesService.getScriptProperties().getProperty('API_KEY');
  return real && key && key === real;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (!checkKey_(e.parameter.key)) return json_({ ok: false, error: 'bad key' });
  return json_({ ok: true, data: readAll_() });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad request' }); }
  if (!checkKey_(body.key)) return json_({ ok: false, error: 'bad key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const results = (body.ops || []).map(applyOp_);
    return json_({ ok: true, results: results, data: readAll_() });
  } finally {
    lock.releaseLock();
  }
}

/** One change from the app. Every op is safe to repeat: entries are matched by their id,
 *  and limit changes by their own id, so a retried request never adds a row twice. */
function applyOp_(op) {
  let res;
  if (op.type === 'addEntry' || op.type === 'updateEntry') res = updateEntry_(op.entry);
  else if (op.type === 'deleteEntry') res = deleteEntry_(op.id);
  else if (op.type === 'addChange') res = addChange_(op.change);
  else res = { ok: false, error: 'unknown op' };
  res.opId = op.opId;
  return res;
}

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function entryRow_(en) {
  return [en.id, en.date, en.type, en.category, Number(en.amount), en.currency, Number(en.eur),
    en.account, en.note || '', new Date().toISOString()];
}

function findEntryRow_(id) {
  const sh = sheet_(TABS.entries);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function addEntry_(en) {
  const sh = sheet_(TABS.entries);
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 2).setNumberFormat('@'); // keep the date as plain text
  sh.getRange(row, 1, 1, 10).setValues([entryRow_(en)]);
  return { ok: true };
}

function updateEntry_(en) {
  const row = findEntryRow_(en.id);
  if (row < 0) return addEntry_(en);
  sheet_(TABS.entries).getRange(row, 1, 1, 10).setValues([entryRow_(en)]);
  return { ok: true };
}

function deleteEntry_(id) {
  const row = findEntryRow_(id);
  if (row > 0) sheet_(TABS.entries).deleteRow(row);
  return { ok: true };
}

function addChange_(c) {
  const sh = sheet_(TABS.changes);
  const last = sh.getLastRow();
  if (c.id && last >= 2) {
    const ids = sh.getRange(2, 6, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(c.id)) return { ok: true, duplicate: true };
  }
  const row = last + 1;
  sh.getRange(row, 3, 1, 2).setNumberFormat('@');
  sh.getRange(row, 1, 1, 6).setValues([[c.what, Number(c.amount), c.from, c.until || '', c.note || 'Set in the app', c.id || '']]);
  return { ok: true };
}

function cell_(v, kind) {
  if (v instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return Utilities.formatDate(v, tz, kind === 'month' ? 'yyyy-MM' : 'yyyy-MM-dd');
  }
  return v;
}

function rows_(name, cols, kinds) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, cols.length).getValues();
  return values
    .filter(function (r) { return String(r[0]).trim() !== ''; })
    .map(function (r) {
      const o = {};
      cols.forEach(function (c, i) { o[c] = cell_(r[i], kinds && kinds[c]); });
      return o;
    });
}

function readAll_() {
  return {
    entries: rows_(TABS.entries, ['id', 'date', 'type', 'category', 'amount', 'currency', 'eur', 'account', 'note', 'savedAt'], { date: 'day' }),
    categories: rows_(TABS.categories, ['name', 'kind', 'limit', 'covers', 'active']),
    fixed: rows_(TABS.fixed, ['name', 'amount', 'currency', 'often', 'chargeMonth', 'from', 'until', 'note'], { from: 'month', until: 'month' }),
    changes: rows_(TABS.changes, ['what', 'amount', 'from', 'until', 'note'], { from: 'month', until: 'month' }),
    goals: rows_(TABS.goals, ['name', 'target', 'current', 'note']),
    accounts: rows_(TABS.accounts, ['name', 'currency']),
    settings: rows_(TABS.settings, ['name', 'value', 'note']),
  };
}
