const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');

const root = path.resolve(__dirname, '..');
const source = fs.readFileSync(path.join(root, 'Web_App.html'), 'utf8');
const candidate = fs.readFileSync(path.join(root, 'Web_App_React.html'), 'utf8');
const injection = /<!-- START React build ([a-f0-9]{64}) -->\n<script>([\s\S]*?)<\/script>\n/;
const match = candidate.match(injection);
assert.ok(match, 'React build must be embedded in the candidate portal');
assert.equal(candidate.replace(injection, ''), source, 'React candidate is stale; run npm --prefix portal run build');
const digest = createHash('sha256').update(source).update(match[2]).digest('hex');
assert.equal(match[1], digest, 'React candidate bundle changed without a rebuild');
console.log('React portal candidate is current');
