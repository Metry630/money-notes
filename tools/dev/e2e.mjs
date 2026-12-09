#!/usr/bin/env node
// End to end on this Mac: the real page in headless Chrome, talking to the real Code.gs running in
// the fake Sheets from test/fake-gas.mjs. Seeds it with exported data if MN_DB_DIR is set (a
// private folder outside this repo), queues one new entry on the "phone", and checks it lands.
//
//   MN_DB_DIR=<dir with months/ recurring/ settings/> node tools/dev/e2e.mjs
import http from 'node:http';
import { readFileSync, readdirSync, existsSync, mkdtempSync } from 'node:fs';
import { join, extname } from 'node:path';
import { tmpdir } from 'node:os';
import { execFileSync } from 'node:child_process';
import { loadCodeGs } from '../../test/fake-gas.mjs';

const ROOT = new URL('../../', import.meta.url).pathname;
const CHROME = '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const env = loadCodeGs();
env.api.setup();
const token = env.props.get('PHONE_TOKEN');
const call = (action, extra = {}) => env.post({ ...extra, action, token });

const DIR = process.env.MN_DB_DIR;
let seeded = 0;
if (DIR && existsSync(DIR)) {
  const read = (sub) => readdirSync(join(DIR, sub)).map((f) => JSON.parse(readFileSync(join(DIR, sub, f), 'utf8')));
  for (const m of read('months')) for (const e of Object.values(m.entries)) { call('put', { item: { type: 'entry', entry: e } }); seeded++; }
  for (const r of read('recurring')) call('put', { item: { type: 'recurring', def: r } });
  call('put', { item: { type: 'settings', settings: read('settings')[0] } });
}

const puts = [];
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.svg': 'image/svg+xml', '.png': 'image/png', '.webmanifest': 'application/manifest+json' };
const server = http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  if (url.pathname === '/exec') {
    let body = '';
    req.on('data', (c) => { body += c; });
    req.on('end', () => {
      const parsed = JSON.parse(body || '{}');
      if (parsed.action === 'put') puts.push(parsed.item);
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify(env.post(parsed)));
    });
    return;
  }
  if (url.pathname === '/seed.html') {
    // Plays the phone: a saved link and one entry waiting to go out, then opens the app.
    const link = { api: `http://localhost:${server.address().port}/exec`, k: token };
    const pending = [{ type: 'entry', entry: { id: 'emx0e2etest01', kind: 'expense', amount: 4.2, date: new Date().toISOString().slice(0, 10), account: 'cash', category: 'eating', note: 'e2e kopi', created_at: new Date().toISOString(), updated_at: new Date().toISOString(), deleted: false } }];
    res.writeHead(200, { 'content-type': 'text/html' });
    res.end(`<script>localStorage.setItem('mn:link', ${JSON.stringify(JSON.stringify(link))});localStorage.setItem('mn:pending', ${JSON.stringify(JSON.stringify(pending))});location.replace('/');</script>`);
    return;
  }
  const file = join(ROOT, url.pathname === '/' ? 'index.html' : url.pathname.slice(1));
  if (!file.startsWith(ROOT) || !existsSync(file)) { res.writeHead(404); res.end(); return; }
  res.writeHead(200, { 'content-type': TYPES[extname(file)] || 'application/octet-stream' });
  // Headless Chrome paints no frames while dumping, so redraws queued on requestAnimationFrame
  // never run. Test only: a timer stands in.
  const raf = '<script>window.requestAnimationFrame = (f) => setTimeout(() => f(performance.now()), 16);</script>';
  res.end(file.endsWith('index.html') ? readFileSync(file, 'utf8').replace('<head>', `<head>${raf}`) : readFileSync(file));
});

server.listen(0, async () => {
  const port = server.address().port;
  const profile = mkdtempSync(join(tmpdir(), 'mn-e2e-'));
  let dom = '';
  try {
    dom = await new Promise((resolve, reject) => {
      import('node:child_process').then(({ execFile }) => execFile(CHROME, ['--headless=new', '--disable-gpu', `--user-data-dir=${profile}`, '--virtual-time-budget=15000', '--dump-dom', `http://localhost:${port}/seed.html`],
        { maxBuffer: 32 * 1024 * 1024, timeout: 60000 }, (err, out) => (err ? reject(err) : resolve(out))));
    });
  } finally {
    server.close();
  }
  const text = dom.replace(/<script[\s\S]*?<\/script>/g, '').replace(/<style[\s\S]*?<\/style>/g, '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
  const sync = /id="sync"[^>]*>([\s\S]*?)<\/div>/.exec(dom);
  const landed = call('load').entries.find((e) => e.id === 'emx0e2etest01');
  console.log(JSON.stringify({
    seededEntries: seeded,
    putsFromPage: puts.length,
    newEntryInSheet: !!landed && landed.note === 'e2e kopi',
    syncLine: sync ? sync[1].replace(/<[^>]+>/g, ' ').trim() : '(no sync element)',
    stillLoading: /Loading your entries/.test(text),
    sheetLinkShown: /id="sheetLink"[^>]*href="https:\/\/docs\.google\.com/.test(dom) && !/id="sheetLink"[^>]*hidden/.test(dom),
    sample: text.slice(0, 600),
  }, null, 1));
});
