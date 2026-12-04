const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'Web_App.html'), 'utf8');
const api = fs.readFileSync(path.join(root, '../portal/src/api.ts'), 'utf8');
const backend = fs.readdirSync(root).filter(name => name.endsWith('.gs'))
  .map(name => fs.readFileSync(path.join(root, name), 'utf8')).join('\n');
const block = api.match(/export const RPC_NAMES:[\s\S]*?= \[([\s\S]*?)\] as const;/);
assert.ok(block, 'RPC allowlist is missing');
const allowed = new Set([...block[1].matchAll(/'([A-Za-z][A-Za-z0-9_]*)'/g)].map(match => match[1]));
const used = new Set([...html.matchAll(/\b(?:call|dcall|dqPush)\('([A-Za-z][A-Za-z0-9_]*)'/g)].map(match => match[1]));
for (const name of used) assert.ok(allowed.has(name), `${name} is missing from the React RPC adapter`);
for (const name of allowed) assert.match(backend, new RegExp(`function ${name}\\(`), `${name} has no backend implementation`);
assert.equal(allowed.size, 28, 'Review the typed RPC contract when the backend surface changes');
console.log('React RPC contract covers every portal request');
