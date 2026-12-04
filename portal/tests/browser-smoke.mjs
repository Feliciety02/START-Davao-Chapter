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
const legacyTemporary = join(tmpdir(), `start-legacy-smoke-${randomUUID()}.html`);
const boot = { region: 'XI', regionName: 'Davao', pics: {}, mark: '', place: null, appOrigin: '', version: 'browser-test' };
const html = (await readFile(source, 'utf8')).replace('"__START_BOOT__"', JSON.stringify(boot));
assert.ok(!html.includes('"__START_BOOT__"'), 'Apps Script boot marker was not replaced');
await writeFile(temporary, html);
const legacyHtml = (await readFile(resolve(here, '../../apps-script/Web_App.html'), 'utf8'))
  .replace('"__START_BOOT__"', JSON.stringify(boot));
await writeFile(legacyTemporary, legacyHtml);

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
        admin: { totals: { leadsDone: 1, leads: 2, answered: 3, members: 4, help: 1 },
          weekly: [{ label: 'Nov 23', rate: 50, answered: 2, members: 4 }, { label: 'Nov 30', rate: 75, answered: 3, members: 4, now: true }],
          help: [{ name: 'Mina', school: 'School A', when: 'Today', what: '🙂 Good' }],
          quiet: [{ name: 'School A', weeks: 2, lead: 'Campus Lead', msg: 'Please check in.' }],
          check: { when: 'Today', rows: [['❌', 'Missing tracker tab', 'Create the tab.']] },
          report: { label: 'November', url: 'https://example.org/report' }, attnDone: [],
          leadBoard: [{ school: 'School A', lead: 'Campus Lead', checkedIn: true, reminderSent: false,
            contacted: 1, help: 1, joinChecks: 0, attendance: 2, note: true }],
          rewardPending: [{ id: 'reward-request-1', name: 'Notebook', cost: 10, email: 'mina@example.com', school: 'School A', when: 'Today' }],
          scholarChoices: { schools: ['School A'], programs: ['BS Biology'], scholarships: ['RA 7687'] },
          memberCheckins: true, dataQuality: { count: 1, issues: ['Missing program for Mina'] },
          autoApprove: false, scholars: [
            { row: 2, name: 'Mina Member', email: 'mina@example.com', school: 'School A', status: 'Active',
              program: 'BS Biology', awarded: '2024', yearLevel: '2nd Year', scholarship: 'RA 7687',
              contact: 'mina@example.com', campus: 'Main', hometown: 'Davao', role: 'Member', otherEmails: '',
              checkin: 'Submitted', verified: true, needsHelp: false },
            { row: 3, name: 'Theo Scholar', email: 'theo@example.com', school: 'School A', status: 'Suspended',
              program: 'BS Biology', awarded: '2023', yearLevel: '3rd Year', scholarship: 'RA 7687',
              contact: 'theo@example.com', campus: 'Main', hometown: 'Davao', role: 'Member', otherEmails: '',
              checkin: 'Pending', verified: false, needsHelp: true }
          ], joins: [{ row: 7, name: 'Ana New', email: 'ana@example.com', school: 'School A', schoolLabel: 'School A',
            typed: false, elig: 'Eligible', program: 'BS Biology', year: '1st Year', awarded: '2026', kind: 'RA 7687',
            hometown: 'Davao', when: 'Today', campus: 'Main', why: '', old: '', note: '', status: 'Pending', rrNote: '',
            plan: 'Review the request.' }],
          joinHistory: [{ row: 6, name: 'Old Member', email: 'old@example.com', school: 'School A', schoolLabel: 'School A',
            status: 'Added', program: 'BS Biology', when: 'Yesterday' }], joinHistoryTotal: { Approved: 2, Declined: 0 } },
        lead: [], ranks: [], cals: [], calendarEvents: [], region: 'XI', version: 'browser-test'
      };
      window.__calls = [];
      const today = new Date(Date.now() + 2 * 86400000).toISOString().slice(0, 10);
      const response = (name, args) => {
        if (name === 'webAdminAction') {
          if (args[1] === 'scholar-update' && !args[2].name) return { ok: false, msg: 'Name is required.' };
          if (args[1] === 'attention-done') data.admin.attnDone.push(args[2].key);
          if (args[1] === 'reward-decide') data.admin.rewardPending = data.admin.rewardPending.filter(item => item.id !== args[2].id);
          if (args[1] === 'scholar-status') data.admin.scholars.find(item => item.row === args[2].row).status = args[2].status;
          if (args[1] === 'scholar-update') Object.assign(data.admin.scholars.find(item => item.row === args[2].row), args[2]);
          if (args[1] === 'auto-approve') data.admin.autoApprove = args[2] === 'on';
          if (['join-add', 'join-decline'].includes(args[1])) {
            const item = data.admin.joins.find(join => join.row === args[2].row);
            data.admin.joins = data.admin.joins.filter(join => join.row !== args[2].row);
            data.admin.joinHistory.unshift({ ...item, status: args[1] === 'join-add' ? 'Added' : 'Declined' });
            data.admin.joinHistoryTotal[args[1] === 'join-add' ? 'Approved' : 'Declined']++;
          }
          return { ok: true, msg: 'Saved.' };
        }
        return ({
        webStart: { ok: true, mode: 'password' },
        webPasswordSignIn: { ok: true, token: 'smoke-token' },
        webLoad: data,
        webViewAs: { ok: true, me: data.me, viewAs: { role: args[1], school: 'School A', member: '__test__', memberName: 'Mina' },
          member: { school: 'School A', checkin: { open: false, opens: 'Monday' }, done: true, streak: 1, lead: 'Campus Lead',
            history: [], events: [], game: { xp: 12, streak: 1, dayStreak: 0,
              level: { n: 1, title: 'Starter', from: 0, to: 100, next: 'Explorer' },
              saver: { available: false, used: false }, days: [], badges: [] } },
          lead: [], ranks: [], cals: [], calendarEvents: [] },
        webJoinHistory: { ok: true, rows: [{ row: 5, name: 'Earlier Member', email: 'earlier@example.com',
          school: 'School A', schoolLabel: 'School A', status: 'Added', program: 'BS Biology', when: 'Last week' }],
          total: data.admin.joinHistoryTotal.Approved },
        webAdminPage: args[1] === 'scholars' ? { ok: true, scholars: data.admin.scholars,
          joins: data.admin.joins, joinHistory: data.admin.joinHistory, joinHistoryTotal: data.admin.joinHistoryTotal,
          dataQuality: data.admin.dataQuality } :
          args[1] === 'diagnostics' ? { ok: true, diagnostics: [['⚠', 'Calendar sync', 'Check the event calendar.']] }
          : args[1] === 'outreach' ? { ok: true, outreach: [], outreachChannels: ['Email'], outreachOutcomes: ['Reached'] }
          : args[1] === 'schools' ? { ok: true, schoolInfoHeaders: ['Website'], schoolRecords: [
            { row: 2, name: 'School A', province: 'Davao del Sur', lead: 'Campus Lead', inactive: false, info: ['https://example.org'] }
          ] }
          : args[1] === 'settings' ? { ok: true, settings: [
            { key: 'portalNote', label: 'Portal note', help: 'Shown to scholars', value: 'Welcome', type: 'text', options: [], readonly: false },
            { key: 'remDay', label: 'Reminder day', help: 'Follows the deadline', value: 'Tuesday', type: 'text', options: [], readonly: true }
          ] }
          : { ok: true, eventRecords: [{ row: 2, date: today, start: '09:00', end: '10:00', title: 'Regional huddle',
          type: 'Meeting', who: 'All members', rep: 'Never', until: '', place: 'Davao', details: '', invite: false }],
          eventTypes: ['Meeting'], eventRepeats: ['Never'],
          calendarEvents: [{ date: today, when: 'Fri, Dec 4 · 9 AM', title: 'START meetup', place: 'Davao' }] },
        webLogos: { ok: true, logos: {}, v: 'test' },
        webSignOut: { ok: true },
        webSignOutAll: { ok: true }
        })[name] || { ok: true };
      };
      const runner = (success, failure) => new Proxy({}, {
        get(_target, name) {
          if (name === 'withSuccessHandler') return handler => runner(handler, failure);
          if (name === 'withFailureHandler') return handler => runner(success, handler);
          return (...args) => {
            window.__calls.push({ name, args });
            setTimeout(() => success(response(name, args)), 0);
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
    await page.getByRole('group', { name: 'Switch role' }).getByRole('button', { name: 'Member' }).click();
    await page.locator('#app h1').filter({ hasText: 'Rosa' }).waitFor();
    assert.equal(await page.getByRole('group', { name: 'Switch role' }).getByRole('button', { name: 'Member' }).getAttribute('aria-pressed'), 'true');
    await page.getByRole('group', { name: 'Switch role' }).getByRole('button', { name: 'RR' }).click();
    await page.locator(overviewTab).waitFor();
    await page.locator('#app .wkchart').waitFor();
    await page.locator('#app .wkchart').waitFor();
    assert.match(await page.locator('#app .reward-requests').innerText(), /Notebook/);
    await page.locator('#attn .todo li').first().locator('label.tdone').click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'attention-done' && call.args[2].key === 'quiet|School A|2'));
    await page.locator('#attn').getByText('School A has been quiet').waitFor({ state: 'detached' });
    await page.locator('#app .reward-requests').getByRole('button', { name: 'Approve' }).click();
    await page.getByRole('dialog', { name: 'Approved reward request?' }).getByRole('button', { name: 'Approved' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'reward-decide'
      && call.args[2].id === 'reward-request-1' && call.args[2].decision === 'Approved'));
    await page.locator('#app').getByText('No requests waiting.').waitFor();
    await page.locator('#app').getByRole('button', { name: 'Remind who has not answered' }).click();
    await page.getByRole('dialog', { name: 'Send the reminder now?' }).getByRole('button', { name: 'Send now' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'remind'));
    await page.locator('#app').getByRole('button', { name: 'Reset', exact: true }).click();
    assert.match(await page.locator('#app .qamsg').innerText(), /Type their email first/);
    await page.locator('#app').getByRole('textbox', { name: 'Password reset email' }).fill('mina@example.com');
    await page.locator('#app').getByRole('button', { name: 'Reset', exact: true }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'resetpw' && call.args[2] === 'mina@example.com'));
    const scholarsTab = viewport.width < 600 ? '#nav2 [data-t="scholars"]' : '#nav [data-t="scholars"]';
    await page.locator(scholarsTab).click();
    await page.locator('#app .rrroster').waitFor();
    assert.match(await page.locator('#app .joins').innerText(), /Ana New/);
    await page.locator('#rrsearch').fill('Theo');
    assert.equal(await page.locator('#app .rrsch').count(), 1);
    assert.match(await page.locator('#app .rrsch').innerText(), /Theo Scholar/);
    await page.locator('#rrsearch').fill('');
    await page.locator('#app .rrsch').filter({ hasText: 'Mina Member' }).getByRole('button', { name: 'Edit' }).click();
    await page.locator('#se-form').waitFor();
    await page.locator('#se-name').fill('');
    await page.locator('#se-form').getByRole('button', { name: 'Save changes' }).click();
    assert.match(await page.locator('#se-error').innerText(), /Name is required/);
    await page.locator('#se-name').fill('Mina Updated');
    await page.locator('#se-form').getByRole('button', { name: 'Save changes' }).click();
    await page.locator('#se-form').waitFor({ state: 'detached' });
    await page.locator('#app .rrroster').getByText('Mina Updated').waitFor();
    await page.locator('#app .rrsch').filter({ hasText: 'Theo Scholar' }).getByRole('button', { name: 'Reactivate' }).click();
    await page.getByRole('dialog', { name: 'Reactivate scholar?' }).getByRole('button', { name: 'Reactivate scholar' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'scholar-status' && call.args[2].status === 'Active'));
    await page.locator('#app .joinitem').getByRole('button', { name: 'Ask for details' }).click();
    await page.locator('#app .joinitem').getByRole('textbox', { name: 'Question for Ana New' }).fill('Which campus?');
    await page.locator('#app .joinitem').getByRole('button', { name: 'Send' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'join-clarify' && call.args[2].note === 'Which campus?'));
    await page.locator('#app .joinitem').getByRole('button', { name: 'Approve' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'join-add' && call.args[2].row === 7));
    await page.locator('#app .joinempty').waitFor();
    await page.locator('#app .jhistory').getByRole('button', { name: 'Show more' }).click();
    await page.locator('#app .jhistory').getByText('Earlier Member').waitFor();
    assert.ok(await page.evaluate(() => window.__calls.some(call => call.name === 'webJoinHistory' && call.args[1] === 'Approved')));
    await page.locator('#app .aaswitch').click();
    await page.getByRole('dialog', { name: 'Turn on auto-approve?' }).getByRole('button', { name: 'Confirm' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'auto-approve' && call.args[2] === 'on'));
    await page.locator('#app .aaswitch[aria-pressed="true"]').waitFor();
    const eventsTab = viewport.width < 600 ? '#nav2 [data-t="events"]' : '#nav [data-t="events"]';
    await page.locator(eventsTab).click();
    await page.locator('#app .startcal').waitFor();
    assert.match(await page.locator('#app .event-agenda').innerText(), /START meetup/);
    const monthBefore = await page.locator('#app .startcal-head h2').innerText();
    await page.locator('#app [aria-label="Next month"]').click();
    assert.notEqual(await page.locator('#app .startcal-head h2').innerText(), monthBefore);
    await page.locator('#app .startcal-controls').getByRole('button', { name: 'Today' }).click();
    assert.equal(await page.locator('#app .startcal-head h2').innerText(), monthBefore);
    await page.locator('#app').getByRole('button', { name: 'Add event' }).click();
    await page.locator('#ev-form').waitFor();
    await page.locator('#ev-save').click();
    assert.match(await page.locator('#ev-error').innerText(), /title and date/);
    await page.locator('#ev-title').fill('New meeting');
    await page.locator('#ev-date').fill('2026-12-10');
    await page.locator('#ev-save').click();
    await page.locator('#ev-form').waitFor({ state: 'detached' });
    assert.ok(await page.evaluate(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'event-save')));
    await page.locator('#app .tablebox').getByRole('button', { name: 'Edit' }).click();
    await page.locator('#ev-form').waitFor();
    await page.locator('#ev-form').getByRole('button', { name: 'Remove event' }).first().click();
    await page.locator('[aria-label="Confirm event removal"]').getByRole('button', { name: 'Remove event' }).click();
    await page.locator('#ev-form').waitFor({ state: 'detached' });
    assert.ok(await page.evaluate(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'event-delete')));
    const schoolsTab = viewport.width < 600 ? '#nav2 [data-t="schools"]' : '#nav [data-t="schools"]';
    await page.locator(schoolsTab).click();
    await page.locator('#app .tablebox').getByText('School A').waitFor();
    await page.locator('#app').getByRole('button', { name: 'Add school' }).click();
    await page.locator('#sc-form').waitFor();
    await page.locator('#sc-save').click();
    assert.match(await page.locator('#sc-error').innerText(), /short school name/);
    await page.locator('#sc-name').fill('School B');
    await page.locator('#sc-province').fill('Davao City');
    await page.locator('#sc-save').click();
    await page.locator('#sc-form').waitFor({ state: 'detached' });
    assert.ok(await page.evaluate(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'school-save' && call.args[2].name === 'School B')));
    await page.locator('#app .tablebox').getByRole('button', { name: 'Edit' }).click();
    await page.locator('#sc-name').fill('School A renamed');
    await page.locator('#sc-save').click();
    await page.locator('[aria-label="Confirm school rename"]').waitFor();
    await page.locator('[aria-label="Confirm school rename"]').getByRole('button', { name: 'Save and rename' }).click();
    await page.locator('#sc-form').waitFor({ state: 'detached' });
    assert.ok(await page.evaluate(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'school-save' && call.args[2].original === 'School A')));
    await page.locator('#app').getByRole('button', { name: 'Load region list' }).click();
    await page.getByRole('dialog', { name: 'Load region schools?' }).getByRole('button', { name: 'Load schools' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'school-import'));
    if (viewport.width < 600) {
      await page.locator('#nav2 [data-t="me"]').click();
      await page.locator('#app [data-me-action="go:outreach"]').click();
    } else await page.locator('#nav [data-t="outreach"]').click();
    await page.locator('#or-person').waitFor();
    await page.locator('#or-person').fill('Campus Lead');
    await page.locator('#or-next').fill('Follow up next week');
    await page.locator('#app').getByRole('button', { name: 'Save contact' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'outreach-save'));
    const outreachCall = await page.evaluate(() => window.__calls.find(call => call.name === 'webAdminAction' && call.args[1] === 'outreach-save'));
    assert.equal(outreachCall.args[2].school, 'School A');
    assert.equal(outreachCall.args[2].person, 'Campus Lead');
    if (viewport.width < 600) {
      await page.locator('#nav2 [data-t="me"]').click();
      await page.locator('#app [data-me-action="go:diagnostics"]').click();
    } else await page.locator('#nav [data-t="diagnostics"]').click();
    await page.locator('#app .diaglist .diag').waitFor();
    assert.match(await page.locator('#app .diaglist').innerText(), /Calendar sync/);
    const beforeRefresh = await page.evaluate(() => window.__calls.filter(call => call.name === 'webAdminPage' && call.args[1] === 'diagnostics').length);
    await page.locator('#app').getByRole('button', { name: 'Run checks again' }).click();
    await page.waitForFunction(count => window.__calls.filter(call => call.name === 'webAdminPage' && call.args[1] === 'diagnostics').length > count, beforeRefresh);
    await page.locator('#app .diaglist .diag').waitFor();
    if (viewport.width < 600) {
      await page.locator('#nav2 [data-t="me"]').click();
      await page.locator('#app [data-me-action="go:settings"]').click();
    } else await page.locator('#nav [data-t="settings"]').click();
    await page.locator('#set-portalNote').waitFor();
    assert.equal(await page.locator('#set-remDay').isDisabled(), true);
    await page.locator('#set-portalNote').fill('Updated welcome');
    await page.locator('#app .rrdb-setting').filter({ has: page.locator('#set-portalNote') }).getByRole('button', { name: 'Save' }).click();
    await page.waitForFunction(() => window.__calls.some(call => call.name === 'webAdminAction' && call.args[1] === 'setting-save'));
    const settingCall = await page.evaluate(() => window.__calls.find(call => call.name === 'webAdminAction' && call.args[1] === 'setting-save'));
    assert.equal(settingCall.args[2].previous, 'Welcome');
    assert.equal(settingCall.args[2].value, 'Updated welcome');
    const meTab = viewport.width < 600 ? '#nav2 [data-t="me"]' : '#nav [data-t="me"]';
    await page.locator(meTab).click();
    await page.locator('#app h1').filter({ hasText: 'Me' }).waitFor();
    assert.equal(await page.locator(meTab).getAttribute('aria-current'), 'page');
    const signOutRpc = viewport.width < 600 ? 'webSignOutAll' : 'webSignOut';
    await page.locator(`#app [data-me-action="${viewport.width < 600 ? 'sign-out-all' : 'sign-out'}"]`).click();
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
    for (const name of ['webStart', 'webPasswordSignIn', 'webLoad', signOutRpc])
      assert.ok(names.includes(name), `${name} did not reach the Apps Script adapter`);
    await context.close();
    console.log(`React browser smoke passed at ${viewport.width}px`);
  }
  for (const scenario of ['reset', 'join', 'setup', 'join-ambiguous']) {
    const authContext = await browser.newContext({ viewport: { width: 390, height: 844 } });
    const authPage = await authContext.newPage();
    const authErrors = [];
    authPage.on('pageerror', error => authErrors.push(error.message));
    await authPage.addInitScript(scenario => {
      window.__calls = [];
      const runner = (success, failure) => new Proxy({}, { get(_target, name) {
        if (name === 'withSuccessHandler') return handler => runner(handler, failure);
        if (name === 'withFailureHandler') return handler => runner(success, handler);
        return (...args) => {
          window.__calls.push({ name, args });
          const result = name === 'webStart' ? args[1] === 'reset' ? { ok: true, mode: 'code', purpose: 'reset', retryAfter: 1 }
            : args[1] === 'setup' ? { ok: true, mode: 'code', purpose: 'new', retryAfter: 1 }
              : { ok: true, mode: scenario.startsWith('join') ? 'join' : scenario === 'setup' ? 'setup' : 'password' }
            : name === 'webJoinSchools' ? { ok: true, schools: ['School A'], programs: ['BS Biology'], years: ['1st Year'],
              awarded: ['2026'], kinds: ['RA 7687'], places: { 'Davao del Sur': ['Davao City'] } }
              : name === 'webJoinRequest' ? { ok: true, pending: true }
                : name === 'webJoinStatus' ? { ok: true, state: 'pending' }
                  : name === 'webCheckCode' ? { ok: true, ticket: 'reset-ticket', purpose: scenario === 'reset' ? 'reset' : 'new' }
                    : name === 'webSetPassword' ? { ok: true, token: 'reset-token' } : { ok: true };
          if (scenario === 'join-ambiguous' && name === 'webJoinRequest') setTimeout(() => failure(new Error('network')), 0);
          else setTimeout(() => success(result), 0);
        };
      } });
      window.google = { script: { run: runner() } };
    }, scenario);
    await authPage.goto(pathToFileURL(temporary).href);
    await authPage.locator('#em').fill(`${scenario}@example.com`);
    await authPage.locator('#next').click();
    if (!scenario.startsWith('join')) {
      if (scenario === 'reset') { await authPage.locator('#pw').waitFor();
        await authPage.getByRole('button', { name: 'Set up or reset password' }).click(); }
      else { await authPage.getByRole('heading', { name: 'Welcome to START!' }).waitFor(); await authPage.locator('#next').click(); }
      await authPage.locator('#cd').waitFor();
      await authPage.locator('#cd').fill('123456');
      await authPage.locator('#next').click();
      await authPage.locator('#np').waitFor();
      await authPage.locator('#np').fill('longer-password-123');
      await authPage.locator('#np2').fill('longer-password-123');
      await authPage.locator('#next').click();
      await authPage.getByRole('heading', { name: 'You’re all set!' }).waitFor();
      assert.ok(await authPage.evaluate(() => window.__calls.some(call => call.name === 'webSetPassword'
        && call.args[0] === 'reset-ticket' && call.args[1] === 'longer-password-123')));
    } else {
      await authPage.locator('#jln').waitFor();
      await authPage.locator('#jln').fill('Santos');
      await authPage.locator('#jfn').fill('Ana');
      await authPage.locator('#jmi').fill('M');
      await authPage.locator('#next').click();
      await authPage.locator('#js').selectOption('School A');
      await authPage.locator('#jp').selectOption('BS Biology');
      await authPage.locator('#jy').selectOption('1st Year');
      await authPage.locator('#next').click();
      await authPage.locator('#jya').selectOption('2026');
      await authPage.locator('#jc').selectOption('RA 7687');
      await authPage.locator('#jprov').selectOption('Davao del Sur');
      await authPage.locator('#jcity').selectOption('Davao City');
      await authPage.locator('#next').click();
      await authPage.getByRole('heading', { name: 'Registration pending' }).waitFor();
      const request = await authPage.evaluate(() => window.__calls.find(call => call.name === 'webJoinRequest'));
      assert.equal(request.args[1], 'Santos, Ana M.');
      assert.equal(request.args[4].city, 'Davao City');
      if (scenario === 'join-ambiguous') assert.ok(await authPage.evaluate(() => window.__calls.some(call => call.name === 'webJoinStatus')),
        'Registration status was not checked after an ambiguous response');
    }
    assert.deepEqual(authErrors, [], `${scenario} auth browser errors`);
    await authContext.close();
    console.log(`React ${scenario} auth smoke passed`);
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
      member: { school: 'School D', checkin: { open: false, opens: 'Monday' }, done: false,
        streak: 2, lead: 'Campus Lead', events: [{ date: new Date().toISOString().slice(0, 10), when: 'Fri, Dec 4 · 9 AM', title: 'START meetup', place: 'Davao' }],
        history: [{ date: 'Fri, Dec 4', vibe: '🙂 Good' }], game: {
        xp: 45, level: { n: 2, title: 'Explorer', from: 0, to: 100, next: 'Navigator', pct: 45 },
        checkins: 2, best: 2, events: 1, dayStreak: 3, badges: [
          { name: 'First steps', desc: 'Your first check-in', tier: 'bronze', icon: 'check', got: true, need: 1, now: 1 },
          { name: 'On a roll', desc: 'Three check-ins', tier: 'silver', icon: 'flame', got: false, need: 3, now: 2 }
        ], days: [{ today: true, kind: 'game', state: 'today', max: 10 }],
        recap: { days: 2, of: 5, xp: 25, stars: 3 }, goal: { done: 1, total: 2 }
      } }, lead: [],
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
            : name === 'webChangePassword' ? { ok: true, token: 'rotated-token' }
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
  await rankPage.locator('#nav2 [data-t="home"]').click();
  await rankPage.locator('#app .ph.home').waitFor();
  assert.match(await rankPage.locator('#app .dailycard').innerText(), /brain break/);
  assert.match(await rankPage.locator('#app .goal').innerText(), /This week's goal/);
  assert.equal(await rankPage.locator('#app .facetl .ftl').count(), 1);
  assert.ok(await rankPage.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), 'Home overflows the phone viewport');
  if (process.env.START_SCREENSHOT === '1') {
    await rankPage.waitForTimeout(800);
    await rankPage.screenshot({ path: join(tmpdir(), 'start-react-home-smoke.png'), fullPage: true });
  }
  await rankPage.locator('#app').getByRole('link', { name: 'See all' }).click();
  await rankPage.locator('#app .startcal').waitFor();
  await rankPage.locator('#nav2 [data-t="ranks"]').click();
  await rankPage.locator('#app .rank-podium').waitFor();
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
  await rankPage.locator('#nav2 [data-t="me"]').click();
  await rankPage.locator('#app .me-profile-card').waitFor();
  assert.match(await rankPage.locator('#app .me-profile-card').innerText(), /Level 2 · Explorer/);
  await rankPage.locator('#app .mbadges summary').click();
  assert.equal(await rankPage.locator('#app .badge3').count(), 2);
  await rankPage.locator('#app').getByRole('button', { name: /How points work/ }).click();
  await rankPage.locator('#phok').waitFor();
  await rankPage.locator('#phok').click();
  await rankPage.locator('#app').getByRole('button', { name: /Change password/ }).click();
  await rankPage.locator('#ccancel').waitFor();
  await rankPage.locator('#ccancel').click();
  await rankPage.locator('#app').getByRole('button', { name: /Change password/ }).click();
  await rankPage.locator('#op').fill('old-secret');
  await rankPage.locator('#n1').fill('short');
  await rankPage.locator('#n2').fill('short');
  await rankPage.getByRole('dialog', { name: 'Change password' }).getByRole('button', { name: 'Save' }).click();
  assert.match(await rankPage.locator('#cerrt').innerText(), /8 or more/);
  await rankPage.locator('#n1').fill('longer-secret-123');
  await rankPage.locator('#n2').fill('longer-secret-123');
  await rankPage.getByRole('dialog', { name: 'Change password' }).getByRole('button', { name: 'Save' }).click();
  await rankPage.getByRole('dialog', { name: 'Password changed' }).waitFor();
  assert.equal(await rankPage.evaluate(() => localStorage.getItem('start_token')), 'rotated-token');
  await rankPage.getByRole('dialog', { name: 'Password changed' }).getByRole('button', { name: 'Done' }).click();
  if (process.env.START_SCREENSHOT === '1')
    await rankPage.screenshot({ path: join(tmpdir(), 'start-react-me-smoke.png'), fullPage: true });
  assert.deepEqual(rankErrors, [], 'Ranks browser errors');
  assert.ok(await rankPage.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), 'Ranks page overflows the phone viewport');
  await rankContext.close();
  console.log('React Ranks smoke passed at 390px');

  const leadContext = await browser.newContext({ viewport: { width: 390, height: 844 } });
  const leadPage = await leadContext.newPage();
  const leadErrors = [];
  leadPage.on('pageerror', error => leadErrors.push(error.message));
  await leadPage.addInitScript(() => {
    localStorage.setItem('start_token', 'lead-token');
    localStorage.setItem('start_tab', 'lead');
    const school = { school: 'School A', done: false, due: 'Friday', streak: 2, active: 2,
      answers: true, answered: 1, members: 2, link: 'https://example.org/check-in',
      todo: [{ key: 'remind', tone: 'yellow', text: 'One member has not answered.', copy: 'Please check in.' }],
      cols: ['Name', 'Check-in'], rows: [
        { cells: ['Mina Member', 'Pending'], tone: 'yellow', me: false, email: 'mina@example.com', account: 'ready', contacted: '' },
        { cells: ['Theo Scholar', 'Submitted'], tone: 'green', me: false, email: 'theo@example.com', account: 'setup', contacted: '' }
      ], joins: [{ row: 7, name: 'Ana New', program: 'BS Biology', year: '1st Year', awarded: '2026', when: 'Today' }],
      attend: [{ title: 'START meetup', when: 'Yesterday', date: '2026-12-03', present: [] }],
      note: { text: 'Welcome, team!', when: 'Yesterday' },
      weekly: [{ label: 'Nov 23', rate: 50, answered: 1, members: 2 }, { label: 'Nov 30', rate: 75, answered: 2, members: 3, now: true }] };
    const second = { ...school, school: 'School B', done: true, todo: [], rows: [], joins: [], attend: [], note: null, weekly: [] };
    const data = { ok: true, me: { email: 'lead@example.com', first: 'Lena', name: 'Lena Lead' },
      lead: [school, second], cals: [], ranks: [], region: 'XI' };
    window.__calls = [];
    const runner = (success, failure) => new Proxy({}, { get(_target, name) {
      if (name === 'withSuccessHandler') return handler => runner(handler, failure);
      if (name === 'withFailureHandler') return handler => runner(success, handler);
      return (...args) => {
        window.__calls.push({ name, args });
        let result = { ok: true };
        if (name === 'webLoad') result = data;
        if (name === 'webLeadAction') {
          const [token, action, payload] = args;
          const selected = data.lead.find(item => item.school === payload.school);
          if (action === 'todo-done') selected.todo = selected.todo.filter(item => item.key !== payload.key);
          if (action === 'contacted') selected.rows.find(row => row.email === payload.email).contacted = 'Today';
          if (action === 'join-check') selected.joins.find(item => item.row === payload.row).check = { value: payload.value, at: 'Today' };
          if (action === 'attendance') selected.attend.find(item => item.title === payload.title).present = payload.emails;
          if (action === 'note') selected.note = payload.text ? { text: payload.text, when: 'Today' } : null;
          result = { ok: true, msg: 'Saved.', lead: data.lead };
        }
        setTimeout(() => success(result), 0);
      };
    } });
    window.google = { script: { run: runner() } };
  });
  await leadPage.goto(pathToFileURL(temporary).href);
  await leadPage.locator('#app .lattend').waitFor();
  await leadPage.locator('#app .wkchart').waitFor();
  await leadPage.locator('#app .todo label.tdone').click();
  await leadPage.waitForFunction(() => window.__calls.some(call => call.name === 'webLeadAction' && call.args[1] === 'todo-done' && call.args[2].key === 'remind'));
  await leadPage.locator('#app .lcontact').click();
  await leadPage.waitForFunction(() => window.__calls.some(call => call.name === 'webLeadAction' && call.args[1] === 'contacted' && call.args[2].email === 'mina@example.com'));
  await leadPage.locator('#app .ljoins').getByRole('button', { name: 'Not from our school' }).click();
  await leadPage.getByRole('dialog', { name: 'Not from your school?' }).getByRole('button', { name: 'Send' }).click();
  await leadPage.waitForFunction(() => window.__calls.some(call => call.name === 'webLeadAction' && call.args[1] === 'join-check' && call.args[2].value === 'no'));
  await leadPage.locator('#app .lattend').getByRole('button', { name: 'Take attendance' }).click();
  await leadPage.getByRole('dialog', { name: 'Who came?' }).getByLabel('Mina Member').check();
  await leadPage.getByRole('dialog', { name: 'Who came?' }).getByRole('button', { name: 'Save attendance' }).click();
  await leadPage.waitForFunction(() => window.__calls.some(call => call.name === 'webLeadAction' && call.args[1] === 'attendance' && call.args[2].emails.includes('mina@example.com')));
  await leadPage.locator('#app .lnote').fill('Study jam Friday');
  await leadPage.locator('#app').getByRole('button', { name: 'Post note' }).click();
  await leadPage.waitForFunction(() => window.__calls.some(call => call.name === 'webLeadAction' && call.args[1] === 'note' && call.args[2].text === 'Study jam Friday'));
  await leadPage.locator('#app .pick').getByRole('button', { name: /School B/ }).click();
  await leadPage.locator('#app h1').filter({ hasText: 'School B' }).waitFor();
  const savedLeadCalls = await leadPage.evaluate(() => window.__calls.filter(call => call.name === 'webLeadAction').length);
  await leadPage.evaluate(() => { S.viewAs = { role: 'lead', school: 'School A', member: '__test__' }; S.school = 0; draw(); });
  await leadPage.locator('#app .lnote').fill('Practice note');
  await leadPage.locator('#app').getByRole('button', { name: 'Post note' }).click();
  await leadPage.getByText(/Nothing was saved for School A/).waitFor();
  assert.equal(await leadPage.evaluate(() => window.__calls.filter(call => call.name === 'webLeadAction').length), savedLeadCalls,
    'Practice Lead action wrote to Apps Script');
  assert.equal(await leadPage.locator('#app .lnote').inputValue(), 'Study jam Friday', 'Practice note was not reset');
  assert.deepEqual(leadErrors, [], 'Campus Lead browser errors');
  await leadContext.close();
  console.log('React Campus Lead smoke passed at 390px');

  for (const viewport of [{ width: 1280, height: 900 }, { width: 390, height: 844 }]) {
    const legacyContext = await browser.newContext({ viewport });
    const legacyPage = await legacyContext.newPage();
    const legacyErrors = [];
    legacyPage.on('pageerror', error => legacyErrors.push(error.message));
    await legacyPage.addInitScript(() => {
    const data = { ok: true, me: { email: 'rr@example.com', first: 'Rosa', name: 'Rosa Ramos' },
      admin: { totals: { leadsDone: 0, leads: 0, answered: 0, members: 0, help: 0 }, weekly: [], help: [], rewardPending: [] },
      lead: [], ranks: [], cals: [], calendarEvents: [] };
    const runner = (success, failure) => new Proxy({}, {
      get(_target, name) {
        if (name === 'withSuccessHandler') return handler => runner(handler, failure);
        if (name === 'withFailureHandler') return handler => runner(success, handler);
        return () => setTimeout(() => success(name === 'webStart' ? { ok: true, mode: 'password' }
          : name === 'webPasswordSignIn' ? { ok: true, token: 'legacy-token' }
            : name === 'webLoad' ? data : { ok: true }), 0);
      }
    });
    window.google = { script: { run: runner() } };
    });
    await legacyPage.goto(pathToFileURL(legacyTemporary).href);
    await legacyPage.locator('#em:visible').fill('rr@example.com');
    await legacyPage.locator('#next').click();
    await legacyPage.locator('#pw:visible').fill('test-password');
    await legacyPage.locator('#next').click();
    await legacyPage.locator('#nav [data-t="admin"]').waitFor({ state: 'attached' });
    await legacyPage.locator(viewport.width < 600 ? '#nav2 [data-t="me"]' : '#nav [data-t="me"]').click();
    await legacyPage.locator('#app h1').filter({ hasText: 'Me' }).waitFor();
    await legacyPage.locator('#app button.mrow.out').click();
    await legacyPage.locator('#em:visible').waitFor();
    assert.deepEqual(legacyErrors, [], 'Default portal browser errors');
    await legacyContext.close();
    console.log(`Default portal browser smoke passed at ${viewport.width}px`);
  }
} finally {
  if (browser) await browser.close();
  await unlink(temporary);
  await unlink(legacyTemporary);
}
