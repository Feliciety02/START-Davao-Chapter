import assert from 'node:assert/strict';
import { readFile, writeFile, unlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { randomUUID } from 'node:crypto';
import { chromium } from 'playwright-core';

const here = fileURLToPath(new URL('.', import.meta.url));
const edge = process.env.START_EDGE_PATH || 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const files = [];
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
      if (mode === 'practice') {
        await page.locator('#ckx').click();
        await page.evaluate(() => { S.viewAs = { member: '__test__', memberName: 'Mina', role: 'member' }; S.later = false; startCheckin(); });
        await page.locator('#lesson').waitFor();
      }
      if (!fileIndex) assert.equal(await page.locator('#lesson[role="dialog"]').count(), 1, 'React owns check-in dialog');
      assert.equal(await page.locator('#ckgo').isDisabled(), true, 'Required question is initially unanswered');
      await page.locator('#ckq .choice[data-j="1"]').count() ? await page.locator('#ckq .choice[data-j="1"]').click()
        : await page.locator('#ckq .choice').nth(1).click();
      await page.locator('#ckgo').click();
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
} finally {
  if (browser) await browser.close();
  for (const file of files) await unlink(file);
}
