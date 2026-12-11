/**
 * Christmas Tracker API (Google Apps Script, bound to the "Christmas Tracker 2026" sheet).
 *
 * Setup (one time):
 *   1. In the sheet: Extensions > Apps Script. Paste this file over Code.gs and save.
 *   2. Project Settings (gear) > Script properties > Add property:
 *        PASSCODE = <your family passcode>
 *   3. Deploy > New deployment > type "Web app".
 *        Execute as: Me      Who has access: Anyone
 *      Authorize when asked, then copy the Web app URL (ends in /exec).
 *
 * The page sends POST requests with a text/plain JSON body: {pass, action, ...}.
 * Actions: ping, list, update, add, delete.
 */

const ITEMS_SHEET = 'Items';
const META_SHEET = 'Meta';

// Fields the page is allowed to change. Sale and doc-sync fields are written only by the daily job.
const EDITABLE = ['status', 'boughtBy', 'actualPrice', 'box', 'buyAt', 'stores', 'notes',
  'name', 'details', 'qty', 'estPrice', 'estNote', 'estVerified', 'category', 'priority', 'link', 'girl'];
const NUMBER_FIELDS = ['qty', 'estPrice', 'actualPrice', 'salePrice', 'order'];
const STATUSES = ['Not bought', 'Bought', 'Arrived', 'Wrapped', 'Not getting'];

function doGet() {
  return json_({ ok: true, service: 'christmas-tracker' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_request' });
  }
  if (lockedOut_()) return json_({ ok: false, error: 'locked', message: 'Too many wrong passcodes. Try again in 10 minutes.' });
  if (!checkPass_(req.pass)) {
    noteFailure_();
    return json_({ ok: false, error: 'bad_passcode' });
  }
  try {
    switch (req.action) {
      case 'ping': return json_({ ok: true });
      case 'list': return json_({ ok: true, items: readItems_(), meta: readMeta_(), ts: Date.now() });
      case 'update': return json_(withLock_(() => updateItem_(req.id, req.fields || {})));
      case 'add': return json_(withLock_(() => addItem_(req.item || {})));
      case 'delete': return json_(withLock_(() => deleteItem_(req.id)));
      default: return json_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'server_error', message: String(err && err.message || err) });
  }
}

/* ---------- passcode ---------- */

function checkPass_(pass) {
  const real = PropertiesService.getScriptProperties().getProperty('PASSCODE');
  if (!real) throw new Error('PASSCODE script property is not set.');
  return typeof pass === 'string' && pass.trim().toLowerCase() === real.trim().toLowerCase();
}

function lockedOut_() {
  return CacheService.getScriptCache().get('lockout') === '1';
}

function noteFailure_() {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('fails') || 0) + 1;
  cache.put('fails', String(n), 600);
  if (n >= 30) cache.put('lockout', '1', 600);
}

/* ---------- sheet helpers ---------- */

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

function cellOut_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Etc/UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");
  return v;
}

function rowToItem_(h, row) {
  const r = {};
  h.forEach((k, i) => { r[k] = cellOut_(row[i]); });
  const num = v => (v === '' || v === null || isNaN(Number(v))) ? null : Number(v);
  const date10 = v => v ? String(v).slice(0, 10) : '';
  return {
    id: String(r.id), girl: r.girl, category: r.category, name: r.name, details: r.details,
    qty: num(r.qty) || 1, estPrice: num(r.estPrice), estNote: r.estNote,
    estVerified: r.estVerified === true || String(r.estVerified).toUpperCase() === 'TRUE',
    link: r.link, stores: String(r.stores || '').split(',').map(s => s.trim()).filter(Boolean),
    buyAt: r.buyAt, status: r.status || 'Not bought', boughtBy: r.boughtBy, actualPrice: num(r.actualPrice),
    box: r.box, notes: r.notes, priority: r.priority, listStatus: r.listStatus || 'on list', changeNote: r.changeNote,
    sale: { price: num(r.salePrice), store: r.saleStore, url: r.saleUrl, note: r.saleNote, checkedAt: date10(r.saleCheckedAt) },
    order: num(r.order) || 0, updatedAt: r.updatedAt
  };
}

function readItems_() {
  const sh = sheet_(ITEMS_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const h = headers_(sh);
  return sh.getRange(2, 1, last - 1, h.length).getValues()
    .filter(row => String(row[0]).trim() !== '')
    .map(row => rowToItem_(h, row));
}

function readMeta_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(META_SHEET);
  const meta = {};
  if (!sh || sh.getLastRow() < 2) return meta;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) meta[r[0]] = cellOut_(r[1]); });
  return meta;
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

// Stop text from being read as a formula, and keep types tidy.
function clean_(field, v) {
  if (field === 'stores') return Array.isArray(v) ? v.map(s => String(s).trim()).filter(Boolean).join(', ') : String(v || '');
  if (field === 'estVerified') return v === true || String(v).toUpperCase() === 'TRUE';
  if (NUMBER_FIELDS.indexOf(field) >= 0) return (v === '' || v === null || v === undefined || isNaN(Number(v))) ? '' : Number(v);
  if (field === 'status' && STATUSES.indexOf(v) < 0) return 'Not bought';
  let s = v === null || v === undefined ? '' : String(v).slice(0, 2000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'busy', message: 'Someone else is saving. Try again.' };
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- actions ---------- */

function updateItem_(id, fields) {
  const sh = sheet_(ITEMS_SHEET);
  const h = headers_(sh);
  const row = findRow_(sh, id);
  if (row < 0) return { ok: false, error: 'not_found' };
  const range = sh.getRange(row, 1, 1, h.length);
  const values = range.getValues()[0];
  Object.keys(fields).forEach(k => {
    if (EDITABLE.indexOf(k) < 0) return;
    const col = h.indexOf(k);
    if (col >= 0) values[col] = clean_(k, fields[k]);
  });
  const u = h.indexOf('updatedAt');
  if (u >= 0) values[u] = new Date().toISOString();
  range.setValues([values]);
  return { ok: true, item: rowToItem_(h, range.getValues()[0]) };
}

function addItem_(item) {
  const sh = sheet_(ITEMS_SHEET);
  const h = headers_(sh);
  const girl = item.girl === 'B' ? 'B' : 'A';
  const prefix = girl.toLowerCase();
  const existing = readItems_();
  let max = 0, maxOrder = 0;
  existing.forEach(it => {
    if (it.id.charAt(0) === prefix) max = Math.max(max, Number(it.id.slice(1)) || 0);
    maxOrder = Math.max(maxOrder, it.order || 0);
  });
  const id = prefix + String(max + 1).padStart(2, '0');
  const now = new Date().toISOString();
  const base = { id: id, girl: girl, status: 'Not bought', listStatus: 'on list', order: maxOrder + 10,
    createdAt: now, updatedAt: now, qty: 1, estVerified: true, estNote: item.estPrice != null && item.estPrice !== '' ? 'Entered manually' : '' };
  const row = h.map(k => {
    if (k in base && !(k in item && EDITABLE.indexOf(k) >= 0)) return base[k];
    if (EDITABLE.indexOf(k) >= 0 && k in item) return clean_(k, item[k]);
    return k in base ? base[k] : '';
  });
  sh.appendRow(row);
  return { ok: true, item: rowToItem_(h, row) };
}

function deleteItem_(id) {
  const sh = sheet_(ITEMS_SHEET);
  const row = findRow_(sh, id);
  if (row < 0) return { ok: false, error: 'not_found' };
  sh.deleteRow(row);
  return { ok: true };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
