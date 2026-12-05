const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const context = vm.createContext({ console });
for (const file of fs.readdirSync(root).filter(name => name.endsWith('.gs')).sort())
  vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), context, { filename: file });

context.webSafe_ = fn => fn();
context.webSession_ = () => ({ e: 'rr@example.com' });
context.webSheet_ = () => ({});
context.webRoles_ = () => ({ email: 'rr@example.com', name: 'RR', admin: true, suspended: true,
  member: { name: 'RR', school: 'School A' }, leads: [] });

assert.equal(context.webViewList('token').ok, false);
assert.equal(context.webViewAs('token', 'member', '').ok, false);
assert.equal(context.webDailyTest('token', 'start', { as: '__test__' }).ok, false);
assert.equal(context.webPostcards('token', 'scholar@example.com').ok, false);
assert.equal(context.webPostcardImage('token', 0, 'scholar@example.com').ok, false);

console.log('Suspended RR authorization checks passed');
