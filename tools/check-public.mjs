#!/usr/bin/env node
// Run before every push: this repo is public, your money data is not.
// Fails if a tracked file holds a phone token, a web app URL, or a data file.
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';

const files = execFileSync('git', ['ls-files', '--cached', '--others', '--exclude-standard'], { encoding: 'utf8' }).split('\n').filter(Boolean);
const problems = [];
for (const f of files) {
  if (/\.(xlsx|csv)$/i.test(f) || (/\.json$/i.test(f) && !['package.json'].includes(f))) problems.push(`${f}: data file`);
  const text = readFileSync(f, 'latin1');
  if (/mn_[0-9a-f]{64}/.test(text)) problems.push(`${f}: phone token`);
  if (/script\.google\.com\/macros\/s\/[\w-]{20,}\/exec/.test(text)) problems.push(`${f}: web app URL`);
  if (/emx[0-9a-z]{12}/.test(text) && !f.startsWith('test/')) problems.push(`${f}: looks like a real entry id`);
}
if (problems.length) { console.error(problems.join('\n')); process.exit(1); }
console.log(`ok: ${files.length} files, nothing private`);
