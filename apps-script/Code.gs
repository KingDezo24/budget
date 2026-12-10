/**
 * Budget — Google Sheet connection for https://kingdezo24.github.io/budget/
 *
 * Your budget lives in the Google Sheet this script is attached to: one tab each for
 * Transactions, Categories, Goals and Settings. The Budget app reads and writes it through
 * this script. Every request needs the passcode you create in the app; after 10 wrong tries
 * the script refuses all requests for an hour.
 *
 * Set up (once):
 *   1. Open the Budget sheet > Extensions > Apps Script, paste this file in as Code.gs and save.
 *   2. Run setup() and approve Google's permission screen. It builds the tabs and opens a
 *      48-hour window to create the passcode in the app.
 *   3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *      Copy the web app URL into API_URL in the app's index.html.
 * To reopen the passcode window before a passcode exists, run setup() again.
 */

const TABS = {
  tx: { name: 'Transactions', head: ['Date', 'Type', 'Category', 'Goal', 'Note', 'Amount', 'ID', 'Category ID', 'Goal ID', 'Updated'], text: [7, 8, 9], money: [6], date: [1] },
  cat: { name: 'Categories', head: ['Name', 'Kind', 'Amount', 'How often', 'Due day', 'Autopay', 'ID', 'Amount by month', 'From', 'Until', 'Order', 'Every (months)', 'Cycle month'], text: [7, 8, 9, 10, 13], money: [3], date: [] },
  goal: { name: 'Goals', head: ['Name', 'Target', 'Starting balance', 'Monthly plan', 'Target date', 'ID', 'Created', 'Order'], text: [6], money: [2, 3, 4], date: [5, 7] },
  set: { name: 'Settings', head: ['Setting', 'Value'], text: [1, 2], money: [], date: [] }
};
const TYPE_OUT = { x: 'Spending', i: 'Income', s: 'Savings' };
const TYPE_IN = { Spending: 'x', Income: 'i', Savings: 's' };
const EVERY_OUT = { 1: 'Monthly', 2: 'Every 2 months', 3: 'Every 3 months', 6: 'Twice a year', 12: 'Once a year' };
const CLAIM_HOURS = 48;
const MAX_FAILS = 10;

// ---------- setup ----------
function setup() {
  const ss = book_();
  Object.keys(TABS).forEach(k => sheet_(k));
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PASS_HASH')) p.setProperty('CLAIM_UNTIL', String(Date.now() + CLAIM_HOURS * 3600 * 1000));
  return 'Budget is ready. Spreadsheet: ' + ss.getUrl();
}

function book_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (!ss) ss = SpreadsheetApp.create('Budget');
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet_(k) {
  const t = TABS[k], ss = book_();
  let sh = ss.getSheetByName(t.name);
  if (!sh) sh = ss.insertSheet(t.name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    const rows = sh.getMaxRows() - 1;
    t.text.forEach(c => sh.getRange(2, c, rows, 1).setNumberFormat('@'));
    t.money.forEach(c => sh.getRange(2, c, rows, 1).setNumberFormat('$#,##0.00'));
    t.date.forEach(c => sh.getRange(2, c, rows, 1).setNumberFormat('yyyy-mm-dd'));
  }
  return sh;
}

// ---------- web app ----------
function doGet() {
  return ContentService.createTextOutput('Budget’s Google Sheet connection is running.');
}

function doPost(e) {
  let req;
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out_({ ok: false, error: 'bad' }); }
  try {
    const op = req.op;
    if (op === 'ping') return out_({ ok: true, claimed: !!prop_('PASS_HASH'), open: claimOpen_() });
    if (op === 'claim') return out_(locked_(() => claim_(req)));
    const gate = check_(req.pass);
    if (gate) return out_(gate);
    if (op === 'load') return out_({ ok: true, data: load_() });
    if (op === 'save') return out_(locked_(() => { save_(Array.isArray(req.changes) ? req.changes : []); return { ok: true }; }));
    if (op === 'import') return out_(locked_(() => {
      if (hasData_() && !req.force) return { ok: false, error: 'has_data' };
      replaceAll_(req.data || {});
      return { ok: true };
    }));
    if (op === 'erase') return out_(locked_(() => { replaceAll_({}); return { ok: true }; }));
    if (op === 'pass') {
      if (typeof req.next !== 'string' || req.next.length < 6) return out_({ ok: false, error: 'short' });
      return out_(locked_(() => { setPass_(req.next); return { ok: true }; }));
    }
    return out_({ ok: false, error: 'bad' });
  } catch (err) {
    return out_({ ok: false, error: 'server', message: String((err && err.message) || err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }

// ---------- passcode ----------
function hash_(pass, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8));
}

function setPass_(next) {
  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ PASS_SALT: salt, PASS_HASH: hash_(next, salt) });
}

function claimOpen_() { return Date.now() < Number(prop_('CLAIM_UNTIL') || 0); }

function claim_(req) {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('PASS_HASH')) return { ok: false, error: 'claimed' };
  if (!claimOpen_()) return { ok: false, error: 'closed' };
  if (typeof req.next !== 'string' || req.next.length < 6) return { ok: false, error: 'short' };
  setPass_(req.next);
  p.deleteProperty('CLAIM_UNTIL');
  return { ok: true };
}

function check_(pass) {
  const p = PropertiesService.getScriptProperties(), h = p.getProperty('PASS_HASH');
  if (!h) return { ok: false, error: 'unclaimed' };
  const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return { ok: false, error: 'locked', wait: 60 };
  if (typeof pass !== 'string' || hash_(pass, p.getProperty('PASS_SALT') || '') !== h) {
    cache.put('fails', String(fails + 1), 3600);
    return { ok: false, error: 'auth' };
  }
  return null;
}

// ---------- reading ----------
function rows_(k) {
  const sh = sheet_(k), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, TABS[k].head.length).getValues() : [];
}

function day_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v || '').slice(0, 10);
}

function month_(v, tz) {
  if (!v) return null;
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM');
  return String(v).slice(0, 7);
}

function num_(v) { return v === '' || v === null ? 0 : Number(v) || 0; }
function json_(v) { try { return v ? JSON.parse(v) : {}; } catch (e) { return {}; } }
function str_(v) { return String(v == null ? '' : v); }

function load_() {
  const tz = Session.getScriptTimeZone();
  const tx = rows_('tx').filter(r => r[6]).map(r => ({ id: str_(r[6]), d: day_(r[0], tz), t: TYPE_IN[r[1]] || 'x', n: str_(r[4]), a: num_(r[5]), c: r[7] ? str_(r[7]) : null, gi: r[8] ? str_(r[8]) : null }));
  const cats = rows_('cat').filter(r => r[6]).map(r => ({ id: str_(r[6]), n: str_(r[0]), k: r[1] === 'Bill' ? 'bill' : 'flex', due: r[4] ? Number(r[4]) : null, auto: r[5] === true || r[5] === 'Yes', b: json_(r[7]), from: month_(r[8], tz), end: month_(r[9], tz), o: num_(r[10]), every: Number(r[11]) || 1, cyc: month_(r[12], tz) }));
  const goals = rows_('goal').filter(r => r[5]).map(r => ({ id: str_(r[5]), n: str_(r[0]), target: num_(r[1]), start: num_(r[2]), plan: num_(r[3]), date: r[4] ? day_(r[4], tz) : '', created: r[6] ? day_(r[6], tz) : null, o: num_(r[7]) }));
  const set = {};
  rows_('set').forEach(r => { if (r[0]) set[str_(r[0])] = r[1]; });
  const settings = set.setup ? { setup: day_(set.setup, tz), pay: json_(set.pay), inc: json_(set.inc) } : null;
  return { settings: settings, cats: cats, goals: goals, tx: tx };
}

function hasData_() {
  return rows_('set').some(r => r[0] === 'setup' && r[1]) || rows_('tx').some(r => r[6]);
}

// ---------- writing ----------
function txt_(s) { s = str_(s); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function latestAmount_(b) {
  const ks = Object.keys(b || {}).sort();
  return ks.length ? Number(b[ks[ks.length - 1]]) || 0 : 0;
}

function names_() {
  const r = { cats: {}, goals: {} };
  rows_('cat').forEach(row => { if (row[6]) r.cats[str_(row[6])] = str_(row[0]); });
  rows_('goal').forEach(row => { if (row[5]) r.goals[str_(row[5])] = str_(row[0]); });
  return r;
}

function toRow_(k, v, names) {
  if (k === 'tx') return [str_(v.d), TYPE_OUT[v.t] || 'Spending', v.c ? txt_(names.cats[v.c] || '') : '', v.gi ? txt_(names.goals[v.gi] || '') : '', txt_(v.n), Number(v.a) || 0, str_(v.id), v.c ? str_(v.c) : '', v.gi ? str_(v.gi) : '', new Date()];
  if (k === 'cat') { const every = v.k === 'bill' ? (Number(v.every) || 1) : 1; return [txt_(v.n), v.k === 'bill' ? 'Bill' : 'Everyday', latestAmount_(v.b), EVERY_OUT[every] || 'Monthly', v.due || '', v.k === 'bill' ? (v.auto ? 'Yes' : 'No') : '', str_(v.id), JSON.stringify(v.b || {}), v.from || '', v.end || '', Number(v.o) || 0, every, v.cyc || '']; }
  return [txt_(v.n), Number(v.target) || 0, Number(v.start) || 0, Number(v.plan) || 0, v.date || '', str_(v.id), v.created || '', Number(v.o) || 0];
}

function writeSettings_(v) {
  const sh = sheet_('set'), n = sh.getLastRow() - 1;
  const rows = [['setup', str_(v.setup)], ['pay', JSON.stringify(v.pay || {})], ['inc', JSON.stringify(v.inc || {})]];
  if (n > 0) sh.getRange(2, 1, n, 2).clearContent();
  prep_(sh, 'set', 2, rows.length);
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
}

function save_(changes) {
  const by = { tx: [], cat: [], goal: [], set: [] };
  changes.forEach(c => { if (c && by[c.k] && (c.k === 'set' || c.id)) by[c.k].push(c); });
  if (by.set.length) { const last = by.set[by.set.length - 1].v; if (last) writeSettings_(last); }
  if (by.cat.length) upsert_('cat', by.cat, null);
  if (by.goal.length) upsert_('goal', by.goal, null);
  if (by.tx.length) upsert_('tx', by.tx, names_());
  if (by.cat.length || by.goal.length) refreshNames_();
}

function upsert_(k, list, names) {
  const sh = sheet_(k), width = TABS[k].head.length, idCol = TABS[k].head.indexOf('ID') + 1, n = sh.getLastRow() - 1;
  const index = {};
  if (n > 0) sh.getRange(2, idCol, n, 1).getValues().forEach((r, i) => { if (r[0]) index[str_(r[0])] = i + 2; });
  const dels = {};
  list.forEach(c => {
    const id = str_(c.id), row = index[id];
    if (!c.v) { if (row) dels[row] = true; return; }
    const vals = toRow_(k, c.v, names);
    if (row) { sh.getRange(row, 1, 1, width).setValues([vals]); delete dels[row]; }
    else { const at = sh.getLastRow() + 1; prep_(sh, k, at, 1); sh.getRange(at, 1, 1, width).setValues([vals]); index[id] = at; }
  });
  Object.keys(dels).map(Number).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
}

function refreshNames_() {
  const sh = sheet_('tx'), n = sh.getLastRow() - 1;
  if (n <= 0) return;
  const L = names_(), ids = sh.getRange(2, 8, n, 2).getValues(), cur = sh.getRange(2, 3, n, 2).getValues();
  let changed = false;
  const next = ids.map((r, i) => {
    const a = r[0] ? txt_(L.cats[str_(r[0])] != null ? L.cats[str_(r[0])] : cur[i][0]) : '';
    const b = r[1] ? txt_(L.goals[str_(r[1])] != null ? L.goals[str_(r[1])] : cur[i][1]) : '';
    if (a !== cur[i][0] || b !== cur[i][1]) changed = true;
    return [a, b];
  });
  if (changed) sh.getRange(2, 3, n, 2).setValues(next);
}

function clear_(k) {
  const sh = sheet_(k), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, TABS[k].head.length).clearContent();
}

function block_(k, rows) {
  if (!rows.length) return;
  const sh = sheet_(k);
  prep_(sh, k, 2, rows.length);
  sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

// Make sure rows exist and carry the right formats (IDs stay text, amounts stay money, dates stay dates).
function prep_(sh, k, start, count) {
  const need = start + count - 1, max = sh.getMaxRows(), t = TABS[k];
  if (need > max) sh.insertRowsAfter(max, need - max + 200);
  t.text.forEach(c => sh.getRange(start, c, count, 1).setNumberFormat('@'));
  t.money.forEach(c => sh.getRange(start, c, count, 1).setNumberFormat('$#,##0.00'));
  t.date.forEach(c => sh.getRange(start, c, count, 1).setNumberFormat('yyyy-mm-dd'));
}

function replaceAll_(d) {
  ['tx', 'cat', 'goal', 'set'].forEach(clear_);
  if (d.settings) writeSettings_(d.settings);
  const cats = Array.isArray(d.cats) ? d.cats.filter(v => v && v.id) : [];
  const goals = Array.isArray(d.goals) ? d.goals.filter(v => v && v.id) : [];
  const tx = Array.isArray(d.tx) ? d.tx.filter(v => v && v.id) : [];
  const names = { cats: {}, goals: {} };
  cats.forEach(v => { names.cats[str_(v.id)] = str_(v.n); });
  goals.forEach(v => { names.goals[str_(v.id)] = str_(v.n); });
  block_('cat', cats.map(v => toRow_('cat', v, null)));
  block_('goal', goals.map(v => toRow_('goal', v, null)));
  block_('tx', tx.sort((a, b) => str_(a.d) < str_(b.d) ? -1 : 1).map(v => toRow_('tx', v, names)));
}
