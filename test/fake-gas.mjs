// Just enough of SpreadsheetApp & co. to run apps-script/Code.gs under node:vm.
// Like real Sheets: a string that looks like a date becomes a Date unless the cell is plain text
// ('@'), a string starting with = becomes a formula, and a leading apostrophe marks text and is
// dropped. Those three are what the script has to get right.
import { readFileSync } from 'node:fs';
import { randomUUID } from 'node:crypto';
import vm from 'node:vm';

const CODE = readFileSync(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
const empty = () => ({ v: '', f: '', fmt: '', bold: false });
const DATE_LIKE = /^\d{4}-\d{2}(-\d{2})?$/;

class FakeSheet {
  constructor(name, grid = []) {
    this.name = name;
    this.cells = new Map(); // "r,c" -> { v, f, fmt }
    this.maxCols = 26;
    this.maxRows = 1000;
    this.frozen = 0;
    grid.forEach((row, i) => row.forEach((v, j) => {
      if (v !== '' && v != null) this.cell(i + 1, j + 1).v = v;
    }));
  }
  cell(r, c) {
    if (r > this.maxRows) throw new Error(`row ${r} is past the sheet's ${this.maxRows} rows`);
    const k = `${r},${c}`;
    if (!this.cells.has(k)) this.cells.set(k, empty());
    return this.cells.get(k);
  }
  peek(r, c) { return this.cells.get(`${r},${c}`) || empty(); }
  used() { return [...this.cells.entries()].filter(([, x]) => x.v !== '' || x.f).map(([k]) => k.split(',').map(Number)); }
  getName() { return this.name; }
  getLastRow() { return Math.max(0, ...this.used().map(([r]) => r)); }
  getLastColumn() { return Math.max(0, ...this.used().map(([, c]) => c)); }
  getMaxColumns() { return this.maxCols; }
  getMaxRows() { return this.maxRows; }
  insertColumnsAfter(_after, n) { this.maxCols += n; }
  insertRowsAfter(_after, n) { this.maxRows += n; }
  setFrozenRows(n) { this.frozen = n; }
  getDataRange() { return new FakeRange(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  getRange(a, b, c = 1, d = 1) {
    if (b + d - 1 > this.maxCols) throw new Error(`range past max columns (${this.maxCols})`);
    if (a + c - 1 > this.maxRows) throw new Error(`range past max rows (${this.maxRows})`);
    return new FakeRange(this, a, b, c, d);
  }
  // Test helper: the column of a header.
  col(name) {
    for (let c = 1; c <= this.maxCols; c++) if (this.peek(1, c).v === name) return c;
    return -1;
  }
}

class FakeRange {
  constructor(sheet, r, c, nr, nc) { Object.assign(this, { sheet, r, c, nr, nc }); }
  each(fn) {
    for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) fn(this.r + i, this.c + j, i, j);
  }
  grid(map) {
    const out = Array.from({ length: this.nr }, () => Array(this.nc).fill(''));
    this.each((r, c, i, j) => { out[i][j] = map(this.sheet.peek(r, c)); });
    return out;
  }
  getValues() { return this.grid((x) => x.v); }
  getValue() { return this.sheet.peek(this.r, this.c).v; }
  getFormula() { return this.sheet.peek(this.r, this.c).f; }
  getNumberFormat() { return this.sheet.peek(this.r, this.c).fmt; }
  setFormula(f) { const x = this.sheet.cell(this.r, this.c); x.f = f; x.v = ''; return this; }
  write(r, c, v) {
    const x = this.sheet.cell(r, c);
    x.f = '';
    if (typeof v === 'string' && v.startsWith("'")) x.v = v.slice(1);
    else if (typeof v === 'string' && v.startsWith('=')) { x.f = v; x.v = '#FORMULA'; }
    else if (typeof v === 'string' && x.fmt !== '@' && DATE_LIKE.test(v)) x.v = new Date(`${v.length === 7 ? `${v}-01` : v}T00:00:00+08:00`);
    else x.v = v;
  }
  setValue(v) { this.write(this.r, this.c, v); return this; }
  setValues(vals) {
    if (vals.length !== this.nr || vals.some((row) => row.length !== this.nc)) throw new Error('setValues shape mismatch');
    this.each((r, c, i, j) => this.write(r, c, vals[i][j]));
    return this;
  }
  setNumberFormat(fmt) { this.each((r, c) => { this.sheet.cell(r, c).fmt = fmt; }); return this; }
  setFontWeight(w) { this.each((r, c) => { this.sheet.cell(r, c).bold = w === 'bold'; }); return this; }
}

class FakeSpreadsheet {
  constructor(sheets) { this.sheets = sheets; }
  getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
  insertSheet(n) { const s = new FakeSheet(n); this.sheets.push(s); return s; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/fake/edit'; }
  getSpreadsheetTimeZone() { return 'Asia/Singapore'; }
}

export { FakeSheet };

export function loadCodeGs({ sheets = [] } = {}) {
  const props = new Map();
  const ss = new FakeSpreadsheet(sheets);
  const context = {
    SpreadsheetApp: { getActiveSpreadsheet: () => ss },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (props.has(k) ? props.get(k) : null),
        setProperty: (k, v) => { props.set(k, String(v)); },
      }),
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    ContentService: {
      MimeType: { JSON: 'json' },
      createTextOutput: (s) => ({ s, setMimeType() { return this; }, getContent() { return this.s; } }),
    },
    Utilities: {
      getUuid: () => randomUUID(),
      formatDate: (d, tz, fmt) => {
        if (fmt !== 'yyyy-MM-dd') throw new Error(`fake formatDate only does yyyy-MM-dd, got ${fmt}`);
        return new Intl.DateTimeFormat('en-CA', { timeZone: tz }).format(d);
      },
    },
  };
  vm.createContext(context);
  vm.runInContext(`${CODE}\n;this.__api = { doPost, doGet, setup, rotateToken };`, context);
  const api = context.__api;
  const post = (body) => JSON.parse(api.doPost({ postData: { contents: JSON.stringify(body) }, parameter: {} }).getContent());
  return { api, post, props, ss };
}
