const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const html = fs.readFileSync(path.resolve(__dirname, '../Web_App.html'), 'utf8');
const slice = (from, to) => html.slice(html.indexOf(from), html.indexOf(to, html.indexOf(from)));
const ctx = vm.createContext({
  S: { tab: 'journey' },
  esc: String,
  ico: () => '',
  startLogo: () => '',
  page: (title, sub, body) => body,
  setTimeout: () => {},
  GAME_INFO: { game: ['Brain break'], checkin: ['Check-in'] },
  DAY_SAY: { today: 'Ready', done: 'Done', catchup: 'Catch up', locked: 'Locked' },
  schoolBadge: () => ''
});
vm.runInContext(slice('function journeyView(d)', 'function pcGrid(cards)'), ctx);
vm.runInContext(slice('function ranksView(d)', 'function meView(d)'), ctx);

const game = {
  xp: 0, streak: 0, dayStreak: 0, saver: { available: false, used: false },
  level: { n: 1, title: 'Bagong Agila', from: 0, to: 100, next: 'Batang Apo' },
  days: [
    { key: 'past', kind: 'game', state: 'done', label: 'Mon', date: 'Dec 1', xp: 10, stars: 2 },
    { key: 'today', kind: 'game', state: 'today', label: 'Tue', date: 'Dec 2', today: true }
  ]
};
const journey = ctx.journeyView({ member: { game } });
assert.match(journey, /data-journey-next="today"/);
assert.ok(journey.indexOf('data-journey-next') < journey.indexOf('class="quest"'));
assert.match(journey, /Browse rewards/);
assert.ok(journey.indexOf('data-day="today"') < journey.indexOf('data-day="past"'));

const ranks = ctx.ranksView({
  ranksMin: 3, ranksHidden: 12,
  ranks: [{ name: 'USeP', me: true, small: true, members: 1, answered: 0, streak: 0 }],
  member: { checkin: { open: true }, done: false }
});
assert.match(ranks, /2 more eligible members needed for USeP/);
assert.match(ranks, /data-checkin/);
assert.match(ranks, /top three schools and your school/);
assert.doesNotMatch(ranks, /Keep checking in to move your school up/);

console.log('Mobile next-action and ranks guidance checks passed');
