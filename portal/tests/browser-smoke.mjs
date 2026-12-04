import assert from 'node:assert/strict';
import { readFile, writeFile, unlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { randomUUID } from 'node:crypto';
import { chromium } from 'playwright-core';

const here = fileURLToPath(new URL('.', import.meta.url));
const source = resolve(here, '../../apps-script/Web_App_React.html');
const edge = process.env.START_EDGE_PATH || 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const temporary = join(tmpdir(), `start-react-smoke-${randomUUID()}.html`);
const boot = { region: 'XI', regionName: 'Davao', pics: {}, mark: '', place: null, appOrigin: '', version: 'browser-test' };
const html = (await readFile(source, 'utf8')).replace('"__START_BOOT__"', JSON.stringify(boot));
assert.ok(!html.includes('"__START_BOOT__"'), 'Apps Script boot marker was not replaced');
await writeFile(temporary, html);

let browser;
try {
  browser = await chromium.launch({ executablePath: edge, headless: true });
  for (const viewport of [{ width: 1280, height: 900 }, { width: 390, height: 844 }]) {
    const context = await browser.newContext({ viewport });
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.addInitScript(() => {
      const data = {
        ok: true,
        me: { email: 'rr@example.com', first: 'Rosa', name: 'Rosa Ramos' },
        admin: { totals: { leadsDone: 0, leads: 0, answered: 0, members: 0, help: 0 }, weekly: [], help: [], rewardPending: [] },
        lead: [], ranks: [], cals: [], calendarEvents: [], region: 'XI', version: 'browser-test'
      };
      window.__calls = [];
      const response = name => ({
        webStart: { ok: true, mode: 'password' },
        webPasswordSignIn: { ok: true, token: 'smoke-token' },
        webLoad: data,
        webLogos: { ok: true, logos: {}, v: 'test' },
        webSignOut: { ok: true }
      })[name] || { ok: true };
      const runner = (success, failure) => new Proxy({}, {
        get(_target, name) {
          if (name === 'withSuccessHandler') return handler => runner(handler, failure);
          if (name === 'withFailureHandler') return handler => runner(success, handler);
          return (...args) => {
            window.__calls.push({ name, args });
            setTimeout(() => success(response(name)), 0);
          };
        }
      });
      window.google = { script: { run: runner() } };
    });
    await page.goto(pathToFileURL(temporary).href);
    await page.locator('#app[data-renderer="react"] #em').waitFor();
    assert.equal(await page.locator('#nav .tab').count(), 0);
    await page.locator('#em').fill('invalid');
    await page.locator('#next').click();
    assert.match(await page.locator('#em-error').innerText(), /valid email address/);
    assert.equal(await page.evaluate(() => window.__calls.length), 0, 'Invalid email reached Apps Script');
    await page.locator('#em').fill('rr@example.com');
    await page.locator('#next').click();
    await page.locator('#pw:visible').waitFor();
    await page.locator('#pw').fill('test-password');
    await page.locator('#next').click();
    const overviewTab = viewport.width < 600 ? '#nav2 [data-t="admin"]' : '#nav [data-t="admin"]';
    await page.locator(overviewTab).waitFor();
    assert.equal(await page.locator(overviewTab).getAttribute('aria-current'), 'page');
    const meTab = viewport.width < 600 ? '#nav2 [data-t="me"]' : '#nav [data-t="me"]';
    await page.locator(meTab).click();
    await page.locator('#app h1').filter({ hasText: 'Me' }).waitFor();
    assert.equal(await page.locator(meTab).getAttribute('aria-current'), 'page');
    await page.locator('#app button.mrow.out').click();
    await page.locator('#em:visible').waitFor();
    assert.equal(await page.locator('#nav .tab, #nav2 .tab').count(), 0, 'React navigation clears on sign-out');
    assert.equal(await page.evaluate(() => {
      app('<div id="repeat-view">Original</div>');
      document.getElementById('repeat-view').textContent = 'Changed';
      app('<div id="repeat-view">Original</div>');
      return document.getElementById('repeat-view').textContent;
    }), 'Original', 'Repeated legacy render replaces imperatively changed DOM');
    assert.deepEqual(errors, [], `${viewport.width}px browser errors`);
    const names = await page.evaluate(() => window.__calls.map(call => call.name));
    for (const name of ['webStart', 'webPasswordSignIn', 'webLoad', 'webSignOut'])
      assert.ok(names.includes(name), `${name} did not reach the Apps Script adapter`);
    await context.close();
    console.log(`React browser smoke passed at ${viewport.width}px`);
  }
  const rankContext = await browser.newContext({ viewport: { width: 390, height: 844 } });
  const rankPage = await rankContext.newPage();
  const rankErrors = [];
  rankPage.on('pageerror', error => rankErrors.push(error.message));
  await rankPage.addInitScript(() => {
    localStorage.setItem('start_token', 'rank-token');
    localStorage.setItem('start_tab', 'ranks');
    const data = {
      ok: true, me: { email: 'member@example.com', first: 'Mina', name: 'Mina Member' },
      member: { school: 'School D', checkin: { open: false }, done: false }, lead: [],
      ranksMin: 3, ranksHidden: 1, ranks: [
        { name: 'School A', rank: 1, rate: 75, answered: 3, members: 4, streak: 2 },
        { name: 'School B', rank: 2, rate: 50, answered: 2, members: 4, streak: 1 },
        { name: 'School C', rank: 3, rate: 25, answered: 1, members: 4, streak: 0 },
        { name: 'School D', rank: 0, rate: 0, answered: 0, members: 2, streak: 0, me: true, small: true }
      ]
    };
    window.__calls = [];
    const reward = { id: '2', name: 'START notebook', cost: 10, details: 'Collect from your RR.' };
    const before = { earned: 15, available: 15, rewards: [reward], requests: [] };
    const after = { earned: 15, available: 5, rewards: [reward], requests: [
      { id: 'request-1', name: reward.name, cost: reward.cost, status: 'Pending', note: '' }
    ] };
    const runner = (success, failure) => new Proxy({}, {
      get(_target, name) {
        if (name === 'withSuccessHandler') return handler => runner(handler, failure);
        if (name === 'withFailureHandler') return handler => runner(success, handler);
        return (...args) => {
          window.__calls.push({ name, args });
          const result = name === 'webLoad' ? data : name === 'webRewards' ? { ok: true, state: before }
            : name === 'webRewardRequest' ? { ok: true, msg: 'Request sent.', state: after } : { ok: true };
          setTimeout(() => success(result), 0);
        };
      }
    });
    window.google = { script: { run: runner() } };
  });
  await rankPage.goto(pathToFileURL(temporary).href);
  await rankPage.locator('#app[data-renderer="react"] .rank-podium').waitFor();
  assert.equal(await rankPage.locator('.rank-pod').count(), 3);
  assert.match(await rankPage.locator('.rank-guidance').innerText(), /1 more eligible member needed for School D/);
  assert.match(await rankPage.locator('.rank-board-foot').innerText(), /1 other school is hidden/);
  if (process.env.START_SCREENSHOT === '1')
    await rankPage.screenshot({ path: join(tmpdir(), 'start-react-ranks-smoke.png'), fullPage: true });
  await rankPage.evaluate(() => showRewards());
  await rankPage.locator('[data-react-rewards] .reward-catalog li').waitFor();
  assert.match(await rankPage.locator('[data-react-rewards]').innerText(), /15 XP available/);
  await rankPage.locator('[data-react-rewards] .reward-catalog button').click();
  await rankPage.locator('[data-react-rewards] .reward-confirm button').filter({ hasText: 'Request' }).click();
  await rankPage.locator('[data-react-rewards]').getByText('Pending').waitFor();
  assert.match(await rankPage.locator('[data-react-rewards]').innerText(), /5 XP available/);
  const rewardCalls = await rankPage.evaluate(() => window.__calls.filter(call => call.name === 'webRewardRequest'));
  assert.deepEqual(rewardCalls[0].args, ['rank-token', '2']);
  await rankPage.locator('[data-react-rewards]').getByRole('button', { name: 'Close' }).click();
  await rankPage.locator('[data-react-rewards]').waitFor({ state: 'detached' });
  assert.deepEqual(rankErrors, [], 'Ranks browser errors');
  assert.ok(await rankPage.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), 'Ranks page overflows the phone viewport');
  await rankContext.close();
  console.log('React Ranks smoke passed at 390px');
} finally {
  if (browser) await browser.close();
  await unlink(temporary);
}
