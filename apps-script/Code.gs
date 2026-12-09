/**
 * @OnlyCurrentDoc
 *
 * Money Notes API: the only door between the phone app and this spreadsheet.
 *
 * Install (once): in this spreadsheet, Extensions > Apps Script, replace everything with this file,
 * Save, pick `setup` in the toolbar and Run (allow access when Google asks). Then Deploy > New
 * deployment > type Web app, Execute as: Me, Who has access: Anyone > Deploy. Copy the Web app URL
 * into Setup!B3, and open the link that appears in Setup!B4 on your phone.
 * Update: paste, save, run setup, then Deploy > Manage deployments > edit (pencil) > Version: New
 * version > Deploy. The URL stays the same.
 *
 * Tabs, one row per item, matched by id:
 * - Entries: everything logged (spending, income, transfers, counts). A changed date stays one row.
 * - Every month: rent, salary and other monthly items.
 * - Settings: key and value.
 * - Setup: the web app URL, the phone link and nothing else to edit.
 * Columns are found by their header, so you can reorder them or add your own; the app only writes
 * the columns it knows. Editing a cell by hand is fine; the app's next save of that item wins.
 * Text columns are plain text so Sheets never turns 2026-11 into a date.
 *
 * Every response is HTTP 200 JSON; check `ok`. The token goes in the JSON body.
 */

// Bump on every change the app depends on.
const CODE_VERSION = 1;

const PAGES_URL = 'https://metry630.github.io/money-notes/';
const ENTRIES_TAB = 'Entries';
const MONTHLY_TAB = 'Every month';
const SETTINGS_TAB = 'Settings';
const SETUP_TAB = 'Setup';
const MAX_TEXT = 40000; // a cell holds 50k chars

// [name, type]: s text, n number, b true/false, j JSON text. Readable fields first.
const ENTRY_COLS = [
  ['date', 's'], ['kind', 's'], ['amount', 'n'], ['category', 's'], ['account', 's'], ['note', 's'],
  ['from', 's'], ['until', 's'], ['to', 's'], ['pile', 'n'], ['early', 'b'], ['oneoff', 'b'],
  ['group', 's'], ['moved', 's'], ['pauses', 'j'], ['deleted', 'b'],
  ['id', 's'], ['created_at', 's'], ['updated_at', 's'],
];
const MONTHLY_COLS = [
  ['note', 's'], ['kind', 's'], ['amount', 'n'], ['category', 's'], ['account', 's'], ['day', 'n'],
  ['start', 's'], ['end', 's'], ['advance', 'b'], ['overrides', 'j'], ['deleted', 'b'],
  ['id', 's'], ['created_at', 's'], ['updated_at', 's'],
];
const SETTINGS_COLS = [['key', 's'], ['value', 's']];
const TABS = [[ENTRIES_TAB, ENTRY_COLS], [MONTHLY_TAB, MONTHLY_COLS], [SETTINGS_TAB, SETTINGS_COLS]];

const ID = /^[\w-]{4,40}$/;
const DAY = /^\d{4}-\d{2}-\d{2}$/;
const MONTH = /^\d{4}-\d{2}$/;

function doPost(e) {
  let req;
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return out_({ ok: false, error: 'bad_json' });
  }
  if (!authorized_(req.token)) return out_({ ok: false, error: 'unauthorized' });
  try {
    switch (req.action) {
      case 'ping':
        return out_({ ok: true, version: CODE_VERSION });
      case 'load':
        return out_(Object.assign({ ok: true }, load_()));
      case 'put':
        return out_(Object.assign({ ok: true }, withLock_(function () { return put_(req.item); })));
      default:
        return out_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return out_({ ok: false, error: msg_(err) });
  }
}

function doGet() {
  return out_({ ok: false, error: 'post_only' });
}

// ---- reading ----

function load_() {
  return {
    version: CODE_VERSION,
    sheetUrl: ss_().getUrl(),
    entries: readRows_(ENTRIES_TAB, ENTRY_COLS),
    monthly: readRows_(MONTHLY_TAB, MONTHLY_COLS),
    settings: readSettings_(),
  };
}

function readRows_(tab, cols) {
  const sh = tab_(tab, cols);
  const values = sh.getDataRange().getValues();
  const idx = indexOf_(values[0] || []);
  const out = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const id = idx.id == null ? '' : String(row[idx.id] == null ? '' : row[idx.id]).trim();
    if (!id) continue;
    const o = {};
    cols.forEach(function (c) {
      if (idx[c[0]] != null) o[c[0]] = decode_(row[idx[c[0]]], c[1], c[0]);
    });
    o.id = id;
    out.push(o);
  }
  return out;
}

function readSettings_() {
  const out = {};
  const sh = tab_(SETTINGS_TAB, SETTINGS_COLS);
  const values = sh.getDataRange().getValues();
  const idx = indexOf_(values[0] || []);
  if (idx.key == null || idx.value == null) return out;
  for (let r = 1; r < values.length; r++) {
    const key = String(values[r][idx.key] == null ? '' : values[r][idx.key]).trim();
    if (key) out[key] = settingValue_(values[r][idx.value]);
  }
  return out;
}

// Strings stay strings; anything else was written as JSON.
function settingValue_(v) {
  if (typeof v === 'boolean' || typeof v === 'number') return v;
  if (isDate_(v)) return isoDay_(v);
  const s = unguard_(String(v == null ? '' : v));
  if (/^[[{]/.test(s) || s === 'true' || s === 'false' || s === 'null' || /^-?\d+(\.\d+)?$/.test(s)) {
    try {
      return JSON.parse(s);
    } catch (err) {
      return s;
    }
  }
  return s;
}

function decode_(v, type, name) {
  if (type === 'n') return v === '' || v == null ? 0 : Number(v) || 0;
  if (type === 'b') return v === true || String(v).toUpperCase() === 'TRUE';
  if (isDate_(v)) v = /_at$/.test(name) ? v.toISOString() : name === 'start' || name === 'end' ? isoDay_(v).slice(0, 7) : isoDay_(v);
  const s = unguard_(v == null ? '' : String(v));
  if (type === 'j') {
    const empty = name === 'overrides' ? {} : [];
    if (!s) return empty;
    try {
      return JSON.parse(s);
    } catch (err) {
      return empty;
    }
  }
  return s;
}

// ---- writing ----

function put_(item) {
  if (!item || typeof item !== 'object') throw new Error('bad_item');
  if (item.type === 'entry') {
    const e = item.entry;
    check_(e && typeof e === 'object' && ID.test(String(e.id)) && DAY.test(String(e.date)) && typeof e.kind === 'string' && e.kind);
    upsert_(ENTRIES_TAB, ENTRY_COLS, e);
  } else if (item.type === 'recurring') {
    const r = item.def;
    check_(r && typeof r === 'object' && ID.test(String(r.id)) && MONTH.test(String(r.start)) && typeof r.kind === 'string' && r.kind);
    upsert_(MONTHLY_TAB, MONTHLY_COLS, r);
  } else if (item.type === 'settings') {
    const st = item.settings;
    check_(st && typeof st === 'object' && !Array.isArray(st));
    writeSettings_(st);
  } else {
    throw new Error('bad_item');
  }
  return {};
}

function check_(ok) {
  if (!ok) throw new Error('bad_item');
}

function upsert_(tab, cols, obj) {
  const sh = tab_(tab, cols);
  const header = header_(sh);
  const idx = indexOf_(header);
  const width = header.length;
  let r = findRow_(sh, idx.id, String(obj.id));
  const row = r > 0 ? sh.getRange(r, 1, 1, width).getValues()[0] : new Array(width).fill('');
  cols.forEach(function (c) {
    if (idx[c[0]] != null) row[idx[c[0]]] = encode_(obj[c[0]], c[1]);
  });
  if (r < 0) {
    r = sh.getLastRow() + 1;
    if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    textFormats_(sh, cols, idx, r, 1);
  }
  sh.getRange(r, 1, 1, width).setValues([row]);
}

function writeSettings_(st) {
  const sh = tab_(SETTINGS_TAB, SETTINGS_COLS);
  const idx = indexOf_(header_(sh));
  Object.keys(st).forEach(function (key) {
    if (!key || key.length > 80) return;
    const v = st[key];
    const text = typeof v === 'string' ? guard_(clip_(v)) : clip_(JSON.stringify(v == null ? null : v));
    let r = findRow_(sh, idx.key, key);
    if (r < 0) {
      r = sh.getLastRow() + 1;
      if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
      textFormats_(sh, SETTINGS_COLS, idx, r, 1);
      sh.getRange(r, idx.key + 1).setValue(key);
    }
    sh.getRange(r, idx.value + 1).setValue(text);
  });
}

function encode_(v, type) {
  if (type === 'n') return Number(v) || 0;
  if (type === 'b') return !!v;
  if (type === 'j') {
    if (v == null || (Array.isArray(v) && !v.length) || (typeof v === 'object' && !Array.isArray(v) && !Object.keys(v).length)) return '';
    return clip_(JSON.stringify(v));
  }
  return guard_(clip_(v == null ? '' : String(v)));
}

// A note starting with = would become a formula. The apostrophe makes it text; reads drop it again.
function guard_(s) {
  return /^[=+]/.test(s) ? "'" + s : s;
}
function unguard_(s) {
  return /^'[=+]/.test(s) ? s.slice(1) : s;
}
function clip_(s) {
  return s.length > MAX_TEXT ? s.slice(0, MAX_TEXT) : s;
}

function findRow_(sh, col, id) {
  const last = sh.getLastRow();
  if (col == null || last < 2) return -1;
  const ids = sh.getRange(2, col + 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === id) return i + 2;
  return -1;
}

// ---- tabs ----

// The tab, created with its header if missing, and any missing known column added at the end.
function tab_(name, cols) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols.map(function (c) { return c[0]; })]);
    sh.setFrozenRows(1);
    return sh;
  }
  const header = header_(sh);
  const missing = cols.map(function (c) { return c[0]; }).filter(function (n) { return header.indexOf(n) < 0; });
  if (missing.length) {
    const at = header.length + 1;
    if (sh.getMaxColumns() < at + missing.length - 1) sh.insertColumnsAfter(sh.getMaxColumns(), missing.length);
    sh.getRange(1, at, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function header_(sh) {
  const n = sh.getLastColumn();
  return n ? sh.getRange(1, 1, 1, n).getValues()[0].map(function (v) { return String(v).trim(); }) : [];
}

function indexOf_(header) {
  const idx = {};
  header.forEach(function (h, i) {
    const k = String(h).trim();
    if (k && idx[k] == null) idx[k] = i;
  });
  return idx;
}

// Plain-text format for the text columns of rows r..r+n-1.
function textFormats_(sh, cols, idx, r, n) {
  cols.forEach(function (c) {
    if ((c[1] === 's' || c[1] === 'j') && idx[c[0]] != null) sh.getRange(r, idx[c[0]] + 1, n, 1).setNumberFormat('@');
  });
}

// ---- setup ----

function setup() {
  TABS.forEach(function (t) {
    const sh = tab_(t[0], t[1]);
    const idx = indexOf_(header_(sh));
    // A date Sheets made out of text goes back to text before the column becomes plain text.
    const last = sh.getLastRow();
    if (last >= 2) {
      t[1].forEach(function (c) {
        if ((c[1] !== 's' && c[1] !== 'j') || idx[c[0]] == null) return;
        const range = sh.getRange(2, idx[c[0]] + 1, last - 1, 1);
        const vals = range.getValues();
        if (!vals.some(function (row) { return isDate_(row[0]); })) return;
        const fixed = vals.map(function (row) { return [isDate_(row[0]) ? decode_(row[0], c[1], c[0]) : row[0]]; });
        range.setNumberFormat('@');
        range.setValues(fixed);
      });
    }
    textFormats_(sh, t[1], idx, 2, Math.max(1, sh.getMaxRows() - 1));
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, Math.max(1, header_(sh).length)).setFontWeight('bold');
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PHONE_TOKEN')) props.setProperty('PHONE_TOKEN', token_());
  writeSetup_();
}

// If the phone link leaks: run this, then open the new link from Setup!B4 on your phone.
function rotateToken() {
  PropertiesService.getScriptProperties().setProperty('PHONE_TOKEN', token_());
  writeSetup_();
}

function token_() {
  return 'mn_' + (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

function writeSetup_() {
  const ss = ss_();
  const sh = ss.getSheetByName(SETUP_TAB) || ss.insertSheet(SETUP_TAB);
  const url = String(sh.getRange(3, 2).getValue() || '');
  sh.getRange(1, 1, 7, 2).setValues([
    ['Money Notes', 'Keep this tab to yourself: the link in B4 opens your money data.'],
    ['', ''],
    ['1. Web app URL', url],
    ['2. Phone link: open it on your phone', ''],
    ['', ''],
    ['If the link leaks', 'Extensions > Apps Script > run rotateToken, then open the new B4 link on your phone.'],
    ['Version', 'Script version ' + CODE_VERSION],
  ]);
  sh.getRange(4, 2).setFormula(
    '=IF(B3="","Paste the web app URL into B3 first","' + PAGES_URL + '#api="&ENCODEURL(B3)&"&k=' +
      PropertiesService.getScriptProperties().getProperty('PHONE_TOKEN') + '")'
  );
}

// ---- small helpers ----

function authorized_(token) {
  const want = PropertiesService.getScriptProperties().getProperty('PHONE_TOKEN');
  if (!token || typeof token !== 'string' || !want || token.length !== want.length) return false;
  let diff = 0;
  for (let i = 0; i < token.length; i++) diff |= token.charCodeAt(i) ^ want.charCodeAt(i);
  return diff === 0;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// Works for a Date from any realm (getValues, or a test's fake sheet).
function isDate_(v) {
  return Object.prototype.toString.call(v) === '[object Date]';
}

function isoDay_(d) {
  return Utilities.formatDate(d, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function msg_(err) {
  return String((err && err.message) || err);
}
