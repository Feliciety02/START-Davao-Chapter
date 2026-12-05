import assert from 'node:assert/strict';
import { readFile, writeFile, unlink, mkdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { randomUUID } from 'node:crypto';
import { chromium } from 'playwright-core';

const here = fileURLToPath(new URL('.', import.meta.url));
const edge = process.env.START_EDGE_PATH || 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const files = [];
const captureDir = process.env.START_CAPTURE_DIR;
if (captureDir) await mkdir(captureDir, { recursive: true });
for (const name of ['Web_App_React.html', 'Web_App.html']) {
  const source = resolve(here, `../../apps-script/${name}`);
  const target = join(tmpdir(), `start-flow-${randomUUID()}.html`);
  const html = (await readFile(source, 'utf8')).replace('"__START_BOOT__"', JSON.stringify({ region: 'XI', regionName: 'Davao', pics: {}, mark: '', place: null, appOrigin: '', version: 'flow-test' }));
  await writeFile(target, html);
  files.push(target);
}

let browser;
try {
  browser = await chromium.launch({ executablePath: edge, headless: true });
  for (const [fileIndex, label] of ['React', 'default'].entries()) {
    for (const mode of fileIndex ? ['online'] : ['online', 'offline', 'practice']) {
      const context = await browser.newContext({ viewport: { width: fileIndex ? 1280 : 390, height: 844 } });
      const page = await context.newPage();
      const errors = [];
      page.on('pageerror', error => errors.push(error.message));
      await page.addInitScript(({ mode }) => {
        localStorage.setItem('start_token', 'flow-token');
        localStorage.setItem('start_tab', 'home');
        const checkin = { open: true, late: false, due: 'Friday', opens: 'Monday', consent: 'I agree to share my answers with the START team.',
          privacy: 'Only the START team uses these answers to support members.', q: [
            { k: 'vibe', title: 'How was your week?', type: 'one', choices: ['🔥 Great', '🙂 Good', '😵 Tough', '🆘 Need support'] },
            { k: 'events', title: 'Which events did you attend?', type: 'many', choices: ['Study jam · Fri, Dec 4', 'Workshop · Sat, Dec 5', 'None'], none: 'None' },
            { k: 'help', title: 'Do you need help?', type: 'one', choices: ['👍 All good', '🙋 Some help', '🚨 Urgent'] },
            { k: 'tea', title: 'Anything else? (optional)', type: 'text' }
          ] };
        const member = { school: 'School A', checkin, done: false, streak: 1, lead: 'Campus Lead', history: [], events: [],
          game: { xp: 15, level: { n: 1, title: 'Starter', from: 0, to: 100, next: 'Explorer' }, days: [], badges: [],
            recap: { days: 0, of: 5, xp: 0, stars: 0 }, goal: { done: 0, total: 1 } } };
        const data = { ok: true, me: { email: 'mina@example.com', first: 'Mina', name: 'Mina Member' }, member,
          lead: [], ranks: [], cals: [], calendarEvents: [] };
        window.__calls = [];
        const runner = (success, failure) => new Proxy({}, { get(_target, name) {
          if (name === 'withSuccessHandler') return handler => runner(handler, failure);
          if (name === 'withFailureHandler') return handler => runner(success, handler);
          return (...args) => {
            window.__calls.push({ name, args });
            if (name === 'webSubmitCheckin' && mode === 'offline') { setTimeout(() => failure(new Error('Offline')), 0); return; }
            if (name === 'webSubmitCheckin') { member.done = true; member.streak = 2; member.checkin.open = false; }
            setTimeout(() => success(name === 'webLoad' ? data : name === 'webSubmitCheckin' ? { ok: true, member } : { ok: true }), 0);
          };
        } });
        window.google = { script: { run: runner() } };
      }, { mode });
      await page.goto(pathToFileURL(files[fileIndex]).href);
      await page.locator('#lesson').waitFor();
      if (captureDir && mode === 'online' && !fileIndex) await page.screenshot({ path: join(captureDir, 'react-checkin-mobile.png') });
      if (!fileIndex) {
        await page.waitForFunction(() => document.activeElement?.id === 'ckx');
        assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), 'Check-in fits the phone viewport');
      }
      if (mode === 'practice') {
        await page.locator('#ckx').click();
        await page.evaluate(() => { S.viewAs = { member: '__test__', memberName: 'Mina', role: 'member' }; S.later = false; startCheckin(); });
        await page.locator('#lesson').waitFor();
      }
      if (!fileIndex) assert.equal(await page.locator('#lesson[role="dialog"]').count(), 1, 'React owns check-in dialog');
      assert.equal(await page.locator('#ckgo').isDisabled(), true, 'Required question is initially unanswered');
      if (!fileIndex) {
        await page.locator('#moodr').focus();
        await page.keyboard.press('Tab');
        assert.equal(await page.locator('#ckgo').isDisabled(), true, 'Moving past the untouched mood slider does not choose a default');
        await page.locator('#moodr').focus();
        await page.keyboard.press('Home');
        assert.equal(await page.locator('#moodc').getAttribute('data-p'), '0', 'Mood slider accepts keyboard input');
        assert.equal(await page.locator('#ckgo').isEnabled(), true);
      }
      await page.locator('#ckq .choice[data-j="1"]').count() ? await page.locator('#ckq .choice[data-j="1"]').click()
        : await page.locator('#ckq .choice').nth(1).click();
      await page.locator('#ckgo').click();
      if (!fileIndex) assert.equal(await page.locator('#ckq .ticket .tdate b').first().innerText(), '4');
      await page.locator('#ckq .choice').first().click();
      await page.locator('#ckq .choice').last().click();
      await page.locator('#ckq .choice').nth(1).click();
      await page.locator('#ckgo').click();
      await page.locator('#ckq .choice').first().click();
      await page.locator('#ckgo').click();
      await page.locator('#cktea').fill('Exams this week');
      await page.locator('#ckgo').click();
      assert.equal(await page.locator('#ckgo').isDisabled(), true, 'Consent is required');
      await page.locator('#ckok').click();
      await page.locator('#ckgo').click();
      if (mode === 'offline') {
        await page.locator('#ckmsg').getByText(/saved on this phone/).waitFor();
        const saved = await page.evaluate(() => JSON.parse(localStorage.getItem('start_pending')));
        assert.equal(saved.a.tea, 'Exams this week');
        assert.deepEqual(saved.a.events, ['Workshop · Sat, Dec 5']);
        await page.locator('#ckgo').click();
        await page.locator('#lesson').waitFor({ state: 'detached' });
      } else if (mode === 'practice') {
        await page.locator('#lesson').waitFor({ state: 'detached' });
        assert.equal(await page.evaluate(() => window.__calls.filter(call => call.name === 'webSubmitCheckin').length), 0,
          'Practice check-in wrote to the server');
      } else {
        await page.locator('#ckq .win').first().waitFor();
        const sent = await page.evaluate(() => window.__calls.find(call => call.name === 'webSubmitCheckin').args[1]);
        assert.equal(sent.vibe, '🙂 Good');
        assert.deepEqual(sent.events, ['Workshop · Sat, Dec 5']);
        assert.equal(sent.consent, true);
        await page.locator('#ckgo').click();
        await page.locator('#lesson').waitFor({ state: 'detached' });
        await page.locator('#app .heroc.done').waitFor();
      }
      assert.deepEqual(errors, [], `${label} ${mode} check-in browser errors`);
      await context.close();
      console.log(`${label} ${mode} check-in flow passed`);
    }
  }
  for (const scenario of ['scramble', 'odd', 'pattern', 'memory', 'memory-retry', 'skip', 'practice', 'finish-retry', 'catchup', 'timeout']) {
    const kind = scenario === 'memory-retry' ? 'memory' : ['skip', 'practice', 'finish-retry', 'catchup', 'timeout'].includes(scenario) ? 'scramble' : scenario;
    const context = await browser.newContext({ viewport: { width: 390, height: 844 } });
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.addInitScript(({ scenario }) => {
      localStorage.setItem('start_token', 'daily-token');
      localStorage.setItem('start_tab', 'home');
      const kind = scenario === 'memory-retry' ? 'memory' : ['skip', 'practice', 'finish-retry', 'catchup', 'timeout'].includes(scenario) ? 'scramble' : scenario;
      const key = new Date(Date.now() - (scenario === 'catchup' ? 86400000 : 0)).toISOString().slice(0, 10);
      const day = { key, label: scenario === 'catchup' ? 'Yesterday' : 'Today', date: 'Dec 5', kind: 'game', game: kind,
        state: scenario === 'catchup' ? 'catchup' : 'today', today: scenario !== 'catchup', max: scenario === 'catchup' ? 4 : 10, xp: 0 };
      const member = { school: 'School A', checkin: { open: false, due: 'Friday', opens: 'Monday' }, done: true, streak: 1,
        lead: 'Campus Lead', history: [], events: [], game: { xp: 15, streak: 1, dayStreak: 0,
          level: { n: 1, title: 'Starter', from: 0, to: 100, next: 'Explorer' }, saver: { available: false, used: false },
          days: [day], badges: [], recap: { days: 0, of: 5, xp: 0, stars: 0 }, goal: { done: 1, total: 1 } } };
      const data = { ok: true, me: { email: 'mina@example.com', first: 'Mina', name: 'Mina Member' }, member,
        lead: [], ranks: [], cals: [], calendarEvents: [] };
      const game = kind === 'scramble' ? { id: 'game-1', kind, xp: scenario === 'catchup' ? 4 : 10, secs: 50,
        remainingMs: scenario === 'timeout' ? 50 : 50000, catchup: scenario === 'catchup',
        clue: 'A pet', letters: ['C', 'A', 'T'], length: 3 }
        : kind === 'memory' ? { id: 'game-1', kind, xp: 10, secs: 80, remainingMs: 82000, preview: 1, pairs: 2,
          cards: [{ cid: 0, icon: 'braces' }, { cid: 1, icon: 'cloud' }, { cid: 2, icon: 'braces' }, { cid: 3, icon: 'cloud' }] }
          : { id: 'game-1', kind, xp: 10, secs: 25, remainingMs: 25000, each: 3, perfect: 1,
            rounds: [{ title: 'Which answer?', choices: ['A', 'B', 'C'] }, null, null] };
      let finishes = 0;
      const matchReplies = new Map();
      window.__calls = [];
      const runner = (success, failure) => new Proxy({}, { get(_target, name) {
        if (name === 'withSuccessHandler') return handler => runner(handler, failure);
        if (name === 'withFailureHandler') return handler => runner(success, handler);
        return (...args) => {
          window.__calls.push({ name, args });
          const op = name === 'webDailyTest' ? args[1] : name.replace(/^webDaily/, '').toLowerCase();
          const payload = name === 'webDailyTest' ? args[2] : args[1];
          let result = { ok: true };
          if (name === 'webLoad') result = data;
          if (op === 'start') result = { ok: true, day: key, game };
          if (op === 'pick') result = { ok: true, round: payload.round, correct: payload.pick === 'CAT' || payload.pick === 0,
            correctTotal: payload.round + 1, correctIndex: 0, why: 'That is the answer.', last: kind === 'scramble' || payload.round === 2,
            score: kind === 'scramble' ? scenario === 'timeout' ? 0 : scenario === 'catchup' ? 4 : 10 : payload.round === 2 ? 10 : 0,
            timeUp: scenario === 'timeout', answer: kind === 'scramble' ? 'CAT' : '' };
          if (op === 'next') result = { ok: true, round: payload.round + 1, prompt: { title: `Round ${payload.round + 2}`, choices: ['A', 'B', 'C'] }, remainingMs: 25000 };
          if (op === 'match') {
            if (matchReplies.has(payload.nonce)) result = matchReplies.get(payload.nonce);
            else {
              const pair = [payload.a, payload.b].sort().join(',');
              const match = pair === '0,2' || pair === '1,3';
              const moves = matchReplies.size + 1;
              result = { ok: true, match, moves, found: match ? moves : 0, done: moves === 2, score: moves === 2 ? 10 : 0 };
              matchReplies.set(payload.nonce, result);
              if (scenario === 'memory-retry' && moves === 1) { setTimeout(() => failure(new Error('Reply lost')), 0); return; }
            }
          }
          if (op === 'finish') {
            finishes++;
            if (scenario === 'finish-retry' && finishes === 1) { setTimeout(() => failure(new Error('Temporary disconnect')), 0); return; }
            day.state = 'done'; day.xp = payload.skip || scenario === 'timeout' ? 0 : scenario === 'catchup' ? 4 : 10;
            result = { ok: true, xp: day.xp, member };
          }
          setTimeout(() => success(result), 0);
        };
      } });
      window.google = { script: { run: runner() } };
    }, { scenario });
    await page.goto(pathToFileURL(files[0]).href);
    if (scenario !== 'catchup') await page.locator('#app .dailycard').waitFor();
    else await page.locator('#app h1').filter({ hasText: 'Mina' }).waitFor();
    if (scenario === 'practice') await page.evaluate(() => { S.viewAs = { role: 'member', member: '__test__', memberName: 'Mina' }; });
    if (scenario === 'catchup') await page.evaluate(() => openDaily(S.data.member.game.days[0].key));
    else await page.locator('#app .dailycard').getByRole('button', { name: 'Play' }).click();
    await page.locator('#lesson[aria-label="Daily brain break"]').waitFor();
    await page.locator('#ckx:not([disabled])').waitFor();
    if (captureDir && ['scramble', 'memory'].includes(scenario)) await page.screenshot({ path: join(captureDir, `react-${scenario}-mobile.png`) });
    await page.waitForFunction(() => document.activeElement?.id === 'ckx');
    assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), 'Daily game fits the phone viewport');
    if (scenario === 'skip') {
      await page.keyboard.press('Escape');
      await page.getByRole('alertdialog', { name: 'Leave this brain break?' }).waitFor();
      await page.keyboard.press('Escape');
      await page.getByRole('alertdialog', { name: 'Leave this brain break?' }).waitFor({ state: 'detached' });
      await page.locator('#ckgo').click();
      await page.getByRole('alertdialog', { name: 'Leave this brain break?' }).getByRole('button', { name: 'Leave' }).click();
      await page.locator('#lesson').waitFor({ state: 'detached' });
      const finish = await page.evaluate(() => window.__calls.find(call => call.name === 'webDailyFinish'));
      assert.equal(finish.args[1].skip, true);
    } else if (kind === 'memory') {
      await page.locator('#mgrid .mcard[aria-label="Hidden card"]').first().waitFor();
      await page.locator('#mgrid [data-mc="0"]').click();
      await page.locator('#mgrid [data-mc="2"]').click();
      await page.locator('#mgrid .mcard.found').first().waitFor();
      await page.locator('#mgrid [data-mc="1"]').click();
      await page.locator('#mgrid [data-mc="3"]').click();
      await page.locator('#ckgo').filter({ hasText: 'Continue' }).waitFor();
      await page.locator('#ckgo').click();
    } else if (scenario === 'timeout') {
      await page.locator('#ckgo').filter({ hasText: 'Continue' }).waitFor();
      await page.locator('#ckgo').click();
    } else {
      if (kind === 'scramble') {
        for (let i = 0; i < 3; i++) await page.locator('#ckq .mgtile').nth(i).click();
      } else {
        for (let i = 0; i < 3; i++) {
          await page.locator('#ckq .mgodd').first().click();
          await page.locator('#ckq .mgnext').click();
        }
      }
      await page.locator('#ckgo').filter({ hasText: 'Continue' }).waitFor();
      await page.locator('#ckgo').click();
    }
    await page.locator('#lesson').waitFor({ state: 'detached' });
    await page.locator('#app .dmap').waitFor();
    const calls = await page.evaluate(() => window.__calls);
    if (scenario === 'practice') {
      assert.ok(calls.some(call => call.name === 'webDailyTest' && call.args[1] === 'start'));
      assert.equal(calls.filter(call => call.name === 'webDailyFinish').length, 0, 'Practice game made a real write');
    } else if (scenario === 'finish-retry') assert.equal(calls.filter(call => call.name === 'webDailyFinish').length, 2,
      'Failed finish was retried');
    else if (scenario === 'memory-retry') {
      const matches = calls.filter(call => call.name === 'webDailyMatch');
      assert.equal(matches.length, 3);
      assert.equal(matches[0].args[1].nonce, matches[1].args[1].nonce, 'Memory retry uses the same server idempotency key');
    }
    else if (scenario === 'catchup') {
      assert.equal(calls.find(call => call.name === 'webDailyStart').args[1].day,
        await page.evaluate(() => S.data.member.game.days[0].key));
      assert.equal(await page.locator('#app .dmap').count(), 1);
    } else if (scenario === 'timeout') {
      assert.equal(calls.find(call => call.name === 'webDailyPick').args[1].pick, '');
    }
    else assert.ok(calls.some(call => call.name === 'webDailyFinish'));
    if (scenario === 'scramble') {
      await page.locator('#app').getByRole('button', { name: 'How points work' }).click();
      await page.getByRole('dialog', { name: 'How points work' }).getByText('Weekly check-in').waitFor();
      await page.keyboard.press('Escape');
      await page.getByRole('dialog', { name: 'How points work' }).waitFor({ state: 'detached' });
    }
    assert.deepEqual(errors, [], `${scenario} daily browser errors`);
    await context.close();
    console.log(`React ${scenario} daily flow passed`);
  }
} finally {
  if (browser) await browser.close();
  for (const file of files) await unlink(file);
}
