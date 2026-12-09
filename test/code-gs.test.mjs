import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync, existsSync } from 'node:fs';
import { join } from 'node:path';
import { loadCodeGs, FakeSheet } from './fake-gas.mjs';

function ready(opts) {
  const env = loadCodeGs(opts);
  env.api.setup();
  env.token = env.props.get('PHONE_TOKEN');
  env.call = (action, extra = {}) => env.post({ ...extra, action, token: env.token });
  return env;
}

const entry = (over = {}) => ({
  id: 'emx0abc123', kind: 'expense', amount: 12.5, pile: 0, early: false, oneoff: false, group: '', moved: '',
  date: '2026-12-09', account: 'cash', to: '', category: 'eating', from: '', until: '', pauses: [],
  note: 'chicken rice', created_at: '2026-12-09T04:00:00.000Z', updated_at: '2026-12-09T04:00:00.000Z', deleted: false, ...over,
});

test('rejects a missing or wrong token', () => {
  const { post } = ready();
  assert.deepEqual(post({ action: 'ping' }), { ok: false, error: 'unauthorized' });
  assert.deepEqual(post({ action: 'ping', token: 'mn_nope' }), { ok: false, error: 'unauthorized' });
});

test('setup makes the tabs, a prefixed token and the phone link', () => {
  const { ss, token, call } = ready();
  assert.match(token, /^mn_[0-9a-f]{64}$/);
  for (const t of ['Entries', 'Every month', 'Settings', 'Setup']) assert.ok(ss.getSheetByName(t), t);
  const b4 = ss.getSheetByName('Setup').getRange(4, 2).getFormula();
  assert.ok(b4.includes('https://metry630.github.io/money-notes/#api=') && b4.includes(`&k=${token}`));
  assert.equal(call('ping').version, 1);
  assert.equal(ss.getSheetByName('Entries').getRange(2, 1).getNumberFormat(), '@', 'date column is plain text');
});

test('an entry round-trips with every field type, and dates stay text', () => {
  const { ss, call } = ready();
  const e = entry({ from: '2026-12-01', until: '2026-12-31', pauses: [{ from: '2026-12-20', until: '2026-12-27' }], early: true, pile: 30 });
  assert.equal(call('put', { item: { type: 'entry', entry: e } }).ok, true);
  const got = call('load').entries;
  assert.equal(got.length, 1);
  assert.deepEqual(got[0], e);
  const sh = ss.getSheetByName('Entries');
  assert.equal(typeof sh.getRange(2, sh.col('date')).getValue(), 'string');
  assert.equal(typeof sh.getRange(2, sh.col('amount')).getValue(), 'number');
});

test('saving the same id again updates its one row', () => {
  const { ss, call } = ready();
  call('put', { item: { type: 'entry', entry: entry() } });
  call('put', { item: { type: 'entry', entry: entry({ amount: 7, note: 'kopi', updated_at: '2026-12-09T05:00:00.000Z' }) } });
  const got = call('load').entries;
  assert.equal(got.length, 1);
  assert.equal(got[0].amount, 7);
  assert.equal(got[0].note, 'kopi');
  assert.equal(ss.getSheetByName('Entries').getLastRow(), 2);
});

test('a monthly item with overrides round-trips, and its months stay text', () => {
  const { ss, call } = ready();
  const def = { id: 'emx0rent0001', kind: 'expense', amount: 1200, category: 'rent', account: 'bank', day: 1, start: '2026-12', end: '',
    advance: true, overrides: { '2027-01': 5909.68 }, note: 'Rent', created_at: 'x', updated_at: 'y', deleted: false };
  call('put', { item: { type: 'recurring', def } });
  assert.deepEqual(call('load').monthly, [def]);
  const sh = ss.getSheetByName('Every month');
  assert.equal(sh.getRange(2, sh.col('start')).getValue(), '2026-12');
});

test('settings keep strings, booleans and objects', () => {
  const { call } = ready();
  const st = { arrival: '2026-10-23', caughtUp: true, bigThingsDone: false, guess: { cash: 'eating' }, caught_up_at: '2026-11-28T15:48:56.776Z', n: 3 };
  call('put', { item: { type: 'settings', settings: st } });
  call('put', { item: { type: 'settings', settings: { ...st, caughtUp: false } } });
  assert.deepEqual(call('load').settings, { ...st, caughtUp: false });
});

test('bad items are refused and nothing is written', () => {
  const { ss, call } = ready();
  assert.equal(call('put', { item: { type: 'entry', entry: entry({ date: '9/12/26' }) } }).error, 'bad_item');
  assert.equal(call('put', { item: { type: 'entry', entry: entry({ id: 'x' }) } }).error, 'bad_item');
  assert.equal(call('put', { item: { type: 'recurring', def: { id: 'emx0rent0001', kind: 'expense', start: 'soon' } } }).error, 'bad_item');
  assert.equal(call('put', { item: { type: 'nope' } }).error, 'bad_item');
  assert.equal(ss.getSheetByName('Entries').getLastRow(), 1);
});

test('a note starting with = stays text', () => {
  const { call } = ready();
  call('put', { item: { type: 'entry', entry: entry({ note: '=SUM(A1) is not a formula' }) } });
  assert.equal(call('load').entries[0].note, '=SUM(A1) is not a formula');
});

test('columns are found by header: reordered tabs and his own columns survive', () => {
  // Entries as if he moved note to the front and added his own "mine" column.
  const env = loadCodeGs();
  env.api.setup();
  const sh = env.ss.getSheetByName('Entries');
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const moved = ['note', ...header.filter((h) => h !== 'note'), 'mine'];
  sh.getRange(1, 1, 1, moved.length).setValues([moved]);
  const token = env.props.get('PHONE_TOKEN');
  const call = (action, extra = {}) => env.post({ ...extra, action, token });
  call('put', { item: { type: 'entry', entry: entry() } });
  sh.getRange(2, sh.col('mine')).setValue('my own words');
  call('put', { item: { type: 'entry', entry: entry({ amount: 3 }) } });
  assert.equal(sh.getRange(2, 1).getValue(), 'chicken rice');
  assert.equal(sh.getRange(2, sh.col('mine')).getValue(), 'my own words');
  assert.equal(call('load').entries[0].amount, 3);
});

test('setup turns dates Sheets made out of imported text back into text', () => {
  const imported = new FakeSheet('Entries', [
    ['date', 'kind', 'amount', 'id', 'created_at', 'updated_at'],
    [new Date('2026-11-03T00:00:00+08:00'), 'expense', 4.5, 'emx0imported1', '2026-11-03T01:00:00.000Z', '2026-11-03T01:00:00.000Z'],
  ]);
  const env = loadCodeGs({ sheets: [imported] });
  env.api.setup();
  const token = env.props.get('PHONE_TOKEN');
  const got = env.post({ action: 'load', token }).entries[0];
  assert.equal(got.date, '2026-11-03');
  assert.equal(imported.getRange(2, 1).getValue(), '2026-11-03');
  assert.equal(got.amount, 4.5);
  assert.equal(got.note, '', 'missing columns were added and read as empty');
});

test('rows past the sheet grow it instead of failing', () => {
  const { ss, call } = ready();
  const sh = ss.getSheetByName('Entries');
  sh.maxRows = 3;
  for (let i = 0; i < 4; i++) call('put', { item: { type: 'entry', entry: entry({ id: `emx0row${i}xx` }) } });
  assert.equal(call('load').entries.length, 4);
});

// His real data, from a private folder outside the repo: MN_DB_DIR=<dir with months/, recurring/, settings/>.
const DIR = process.env.MN_DB_DIR;
test('his real data round-trips exactly', { skip: !DIR || !existsSync(DIR) }, () => {
  const { call } = ready();
  const read = (sub) => readdirSync(join(DIR, sub)).map((f) => JSON.parse(readFileSync(join(DIR, sub, f), 'utf8')));
  const entries = read('months').flatMap((m) => Object.values(m.entries));
  const monthly = read('recurring');
  const settings = read('settings')[0];
  for (const e of entries) assert.equal(call('put', { item: { type: 'entry', entry: e } }).ok, true, e.id);
  for (const r of monthly) assert.equal(call('put', { item: { type: 'recurring', def: r } }).ok, true, r.id);
  call('put', { item: { type: 'settings', settings } });
  const got = call('load');
  const byId = new Map(got.entries.map((e) => [e.id, e]));
  assert.equal(got.entries.length, entries.length);
  const ENTRY_KEYS = ['id', 'kind', 'amount', 'pile', 'early', 'oneoff', 'group', 'moved', 'date', 'account', 'to', 'category', 'from', 'until', 'pauses', 'note', 'created_at', 'updated_at', 'deleted'];
  const norm = (e) => Object.fromEntries(ENTRY_KEYS.map((k) => [k, e[k] ?? (k === 'pauses' ? [] : typeof entry()[k] === 'number' ? 0 : typeof entry()[k] === 'boolean' ? false : '')]));
  for (const e of entries) assert.deepEqual(norm(byId.get(e.id)), norm(e), e.id);
  assert.equal(got.monthly.length, monthly.length);
  assert.deepEqual(got.settings, settings);
});
