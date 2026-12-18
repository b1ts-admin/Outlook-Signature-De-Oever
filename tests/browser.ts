import assert from 'node:assert/strict';
import { existsSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { chromium, type BrowserContext, type Page } from 'playwright-core';
import { buildFixture } from './site-fixture.ts';
import { officeHost } from './office-host.ts';
import { testRedirect } from './redirect-browser.ts';

declare global {
  interface Window {
    testHost: ReturnType<typeof officeHost>;
  }
}

buildFixture();
buildFixture(true);
const binary =
  process.env.CHROME_BIN ??
  ['/usr/bin/chromium', '/usr/bin/google-chrome'].find((path) => existsSync(path));
const browser = await chromium.launch(binary ? { executablePath: binary } : { channel: 'chrome' });
const origin = 'https://example.github.io';
const errors: string[] = [];
const unexpected: string[] = [];
const output = 'build/screens';
mkdirSync(output, { recursive: true });

async function pageFor(
  width: number,
  mode:
    'normal' | 'signin' | 'shared' | 'sharedTab' | 'plain' | 'support' | 'calendar' | 'sharedCalendar',
  dark = false,
  parent?: BrowserContext,
  connected = false,
) {
  const page = parent
    ? await parent.newPage()
    : await browser.newPage({
        viewport: { width, height: 820 },
        colorScheme: dark ? 'dark' : 'light',
      });
  const frameHost = 'https://outlook.example.test';
  page.setDefaultTimeout(7500);
  page.on('pageerror', (error) => errors.push(error.name));
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text().slice(0, 120));
  });
  await page.route('**/*', async (route) => {
    const url = new URL(route.request().url());
    if (parent && url.origin === frameHost && url.pathname.startsWith('/mail/')) {
      return route.fulfill({
        contentType: 'text/html',
        body: `<!doctype html><iframe width="350" height="750" src="${origin}/taskpane.html"></iframe>`,
      });
    }
    if (url.origin === origin) {
      const file = url.pathname === '/' ? 'index.html' : url.pathname.slice(1);
      const base = connected ? 'build/test-sharepoint' : 'build/test-site';
      const path = resolve(base, file);
      assert.ok(path.startsWith(resolve(base)));
      return route.fulfill({ path });
    }
    if (
      url.href === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js' &&
      mode !== 'support'
    ) {
      return route.fulfill({
        contentType: 'text/javascript',
        body: `
        const fixture = (${officeHost.toString()})();
        window.testHost = fixture;
        window.Office = fixture.office;
        window.nestedAppAuthBridge=fixture.bridge;
        window.fetch=fixture.mockFetch;
        fixture.lists.connected=${connected};
        fixture.settings.interact=${mode === 'signin'};
        if (${mode === 'shared' || mode === 'sharedTab' || mode === 'sharedCalendar'}) {
          fixture.openShared(${mode !== 'shared'});
        }
        if (${mode === 'calendar' || mode === 'sharedCalendar'}) fixture.openCalendar();
        if (${mode === 'plain'}) fixture.settings.type='text';
      `,
      });
    }
    unexpected.push(url.origin);
    return route.abort();
  });
  await page.goto(
    parent
      ? frameHost + '/mail/' + (mode === 'sharedTab' ? 'team@deoever.be' : '')
      : origin + (mode === 'support' ? '/' : '/taskpane.html'),
  );
  await page.evaluate(() => document.fonts.ready);
  return page;
}

// Exercise two isolated Office runtimes in cross-origin frames under one browser
// profile. No data from the Outlook route is visible to the child add-in.
async function checkSeparateTabs() {
  const session = await browser.newContext();
  try {
    const personal = await pageFor(350, 'normal', false, session);
    const team = await pageFor(350, 'sharedTab', false, session);
    const mine = personal.frame({ url: origin + '/taskpane.html' });
    const shared = team.frame({ url: origin + '/taskpane.html' });
    assert.ok(mine && shared);
    await shared.locator('#signers').waitFor();
    await mine.locator('#editor').waitFor();
    assert.ok(await mine.locator('#signers').isHidden());
    await shared.locator('#insert').click();
    await shared.locator('[data-tone="success"]').waitFor();
    await personal.bringToFront();
    await mine.locator('#insert').click();
    await mine.locator('[data-tone="success"]').waitFor();
    await team.bringToFront();
    const personalText = await mine.evaluate(() => window.testHost.settings.markup);
    const sharedText = await shared.evaluate(() => window.testHost.settings.markup);
    assert.match(personalText, /Sam Voorbeeld/);
    assert.doesNotMatch(personalText, /team@deoever.be/);
    assert.match(sharedText, /team@deoever.be/);
    assert.doesNotMatch(sharedText, /Sam Voorbeeld|Leefgroep|0470/);
    assert.equal(await shared.evaluate(() => window.testHost.settings.writes), 1);
    assert.equal(await mine.evaluate(() => window.testHost.settings.writes), 1);
  } finally {
    await session.close();
  }
}

async function checkPage(page: Page, name: string) {
  await page.screenshot({ path: output + '/' + name + '.png', fullPage: true });
  assert.equal(
    await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth),
    true,
    name + ' overflows',
  );
}

async function checkPreferences() {
  const page = await pageFor(360, 'normal', false, undefined, true);
  const host = () => page.evaluate(() => window.testHost.lists);
  await page.locator('#editor').waitFor();
  assert.equal(await page.locator('#warnings').innerText(), '');
  assert.deepEqual((await host()).reads.sort(), ['campaign', 'personal']);
  const preview = page.locator('#preview');
  assert.match(await preview.innerText(), /Maandag tot donderdag/);
  assert.match(await preview.innerText(), /Fijne feestdagen/);
  await page.locator('#edit').click();
  await page.locator('#pref-hours').fill('Elke werkdag van 8 tot 16 uur');
  await page.locator('#pref-bookings').fill('https://untrusted.test/book/other');
  await page.locator('#save').click();
  await page.locator('#state[data-tone="error"]').waitFor();
  assert.match(await page.locator('#status').innerText(), /boekingspagina/);
  assert.deepEqual((await host()).writes, []);
  const booking = 'https://outlook.office.com/bookwithme/user/example?one=1&two=2';
  await page.locator('#pref-bookings').fill(booking);
  await page.locator('#pref-start').fill('2026-03-26');
  await page.locator('#pref-start-time').fill('09:30');
  await page.locator('#pref-end').fill('2026-03-20');
  await page.locator('#save').click();
  assert.match(await page.locator('#status').innerText(), /einddatum/);
  await page.locator('#pref-end').fill('2026-03-27');
  await page.locator('#pref-end-time').fill('18:30');
  await page.locator('#pref-note').fill('Een korte mededeling.');
  await page.evaluate(() => window.testHost.changed());
  await checkPage(page, 'settings');
  await page.locator('#save').click();
  await page.locator('#state[data-tone="success"]').waitFor();
  assert.deepEqual((await host()).writes, ['PATCH']);
  assert.equal((await host()).row?.AbsenceStart, '2026-03-26T09:30');
  assert.equal(await page.evaluate(() => window.testHost.settings.writes), 0);
  assert.match(await preview.innerText(), /Elke werkdag/);
  assert.equal(
    await preview.getByRole('link', { name: 'Maak een afspraak met mij' }).getAttribute('href'),
    booking,
  );
  await page.locator('#refresh').click();
  await page.locator('#edit').click();
  assert.equal(await page.locator('#pref-end-time').inputValue(), '18:30');
  await page.locator('#clear-period').click();
  assert.equal(await page.locator('#pref-end-time').inputValue(), '');
  await page.locator('#cancel').click();
  assert.deepEqual((await host()).writes, ['PATCH']);
  await page.locator('#insert').click();
  await page.locator('#state[data-tone="success"]').waitFor();
  const markup = await page.evaluate(() => window.testHost.settings.markup);
  assert.match(markup, /Elke werkdag/);
  assert.match(markup, /one=1&amp;two=2/);
  await page.evaluate(() => {
    window.testHost.settings.bcc = ['someone@outside.test'];
    window.testHost.changed();
  });
  await page.locator('#variant').filter({ hasText: 'Extern' }).waitFor();
  await page.locator('[data-choice="internal"]').click();
  assert.doesNotMatch(await preview.innerText(), /Elke werkdag|Maak een afspraak|Een korte mededeling/);
  await page.locator('#insert').click();
  await page.locator('#state[data-tone="success"]').waitFor();
  assert.doesNotMatch(
    await page.evaluate(() => window.testHost.settings.markup),
    /Elke werkdag|bookwithme/,
  );
  await page.locator('#edit').click();
  await page.evaluate(() => {
    window.testHost.lists.conflict = true;
  });
  await page.locator('#save').click();
  await page.locator('#state[data-tone="error"]').waitFor();
  assert.match(await page.locator('#status').innerText(), /intussen gewijzigd/);
  assert.deepEqual((await host()).writes, ['PATCH']);
  await page.locator('#retry').click();
  await page.locator('#editor').waitFor();
  await page.evaluate(() => {
    window.testHost.lists.row = null;
    window.testHost.lists.conflict = false;
  });
  await page.locator('#refresh').click();
  await page.locator('#edit').click();
  assert.equal(await page.locator('#pref-audience').inputValue(), 'Intern');
  assert.equal(await page.locator('#pref-hours').inputValue(), '');
  await page.locator('#pref-audience').selectOption('Beide');
  await page.locator('#pref-note').fill('Nieuwe gegevens');
  await page.locator('#save').click();
  await page.locator('#state[data-tone="success"]').waitFor();
  assert.deepEqual((await host()).writes, ['PATCH', 'POST']);
  assert.match(await preview.innerText(), /Nieuwe gegevens/);
  await page.evaluate(() => {
    window.testHost.lists.row!.BookingUrl = 'https://removed.test/book/old';
  });
  await page.locator('#refresh').click();
  await page.locator('#issues').waitFor();
  await page.locator('#edit').click();
  await page.locator('#review-settings').waitFor();
  assert.equal(await page.locator('#pref-bookings').inputValue(), '');
  assert.equal(await page.locator('#pref-note').inputValue(), 'Nieuwe gegevens');
  await page.locator('#save').click();
  await page.locator('#state[data-tone="success"]').waitFor();
  assert.ok(await page.locator('#issues').isHidden());
  assert.equal((await host()).row?.BookingUrl, '');
  await page.evaluate(() => {
    window.testHost.lists.deny = true;
  });
  await page.locator('#refresh').click();
  await page.locator('#connect').waitFor();
  assert.ok(await page.locator('#edit').isHidden());
  assert.match(await preview.innerText(), /Sam Voorbeeld/);
  assert.doesNotMatch(await preview.innerText(), /Nieuwe gegevens|feestdagen/);
  assert.equal(await page.evaluate(() => window.testHost.calls.includes('GetTokenPopup')), false);
  await page.evaluate(() => {
    window.testHost.lists.deny = false;
    window.testHost.lists.prompt = true;
  });
  await page.locator('#connect').click();
  await page.locator('#edit').waitFor();
  assert.equal(await page.evaluate(() => window.testHost.settings.consent), true);
  await page.close();

  for (const mode of ['sharedTab', 'sharedCalendar'] as const) {
    const shared = await pageFor(mode === 'sharedTab' ? 320 : 280, mode, true, undefined, true);
    await shared.locator('#signers').waitFor();
    const current = shared.locator('#preview');
    const text = await current.innerText();
    assert.match(text, /Dienst opvang/);
    assert.match(text, /Francine: 0470/);
    assert.match(text, /team@deoever.be/);
    assert.match(text, /Fijne feestdagen/);
    assert.doesNotMatch(text, /Sam Voorbeeld|Maandag tot donderdag|Teamlid/);
    await checkPage(shared, 'connected-' + mode);
    await shared.locator('#insert').click();
    await shared.locator('#state[data-tone="success"]').waitFor();
    const item = await shared.evaluate(() => window.testHost.settings);
    assert.match(mode === 'sharedTab' ? item.markup : item.body, /Team permanentie/);
    await shared.locator('[data-signer="personal"]').click();
    assert.match(await current.innerText(), /Sam Voorbeeld/);
    if (mode === 'sharedTab') assert.match(await current.innerText(), /Maandag tot donderdag/);
    await shared.locator('#edit').click();
    await checkPage(shared, 'settings-' + mode);
    await shared.locator('#cancel').click();
    await shared.locator('[data-signer="shared"]').click();
    await shared.evaluate(() => {
      window.testHost.lists.missingShared = true;
    });
    await shared.locator('#refresh').click();
    await shared.locator('#issues').waitFor();
    assert.match(await current.innerText(), /Testteam/);
    assert.doesNotMatch(await current.innerText(), /Sam Voorbeeld|Teamlid/);
    await shared.close();
  }
}

try {
  await checkPreferences();
  await checkSeparateTabs();
  for (const width of [320, 390, 820, 1440]) {
    const web = await pageFor(width, 'support');
    assert.equal(await web.title(), 'De Oever Handtekeningen · Hulp bij Outlook');
    await checkPage(web, 'support-' + width);
    await web.getByText('Disclaimer lezen').click();
    assert.ok(await web.locator('#external .doe-notice').isVisible());
    await web.getByRole('button', { name: 'Intern', exact: true }).click();
    assert.ok(await web.locator('#internal').isVisible());
    assert.ok(await web.locator('#external').isHidden());
    for (const [section, instruction] of [
      ['gedeeld-postvak', 'Een ander postvak openen'],
      ['agenda', 'zonder deelnemers'],
      ['mijn-instellingen', 'Microsoft Bookings'],
      ['campagnes', 'feestwens'],
    ] as const) {
      const help = web.locator('#' + section);
      await help.locator('summary').click();
      assert.ok((await help.innerText()).includes(instruction));
      assert.ok(await help.locator('p').first().isVisible());
      await help.locator('summary').click();
    }
    await web.getByText('Welke gegevens gebruikt de toepassing?').click();
    assert.ok(await web.locator('#privacy p').first().isVisible());
    await web.close();
  }
  for (const width of [260, 320, 420]) {
    const pane = await pageFor(width, 'normal', width === 420);
    await pane.locator('#editor').waitFor();
    assert.match(await pane.locator('#preview').innerText(), /Sam Voorbeeld/);
    await checkPage(pane, 'pane-' + width);
    await pane.locator('[data-choice="external"]').click();
    await pane.locator('#insert').click();
    await pane.locator('[data-tone="success"]').waitFor();
    assert.match(await pane.evaluate(() => window.testHost.settings.markup), /www.deoever.be/);
    await pane.evaluate(() => {
      window.testHost.settings.bcc = ['visitor@example.test'];
      window.testHost.changed();
    });
    await pane.locator('[data-choice="auto"][aria-pressed="true"]').waitFor();
    await checkPage(pane, 'external-' + width);
    await pane.evaluate(() => {
      window.testHost.attrs.jobTitle = 'Andere functie';
    });
    await pane.locator('#refresh').click();
    await pane.getByText('Andere functie', { exact: true }).waitFor();
    await pane.evaluate(() => {
      window.testHost.settings.from = 'shared@example.test';
    });
    await pane.locator('#insert').click();
    await pane.locator('#editor[hidden]').waitFor({ state: 'attached' });
    await pane.locator('#state[data-tone="error"]').waitFor();
    assert.equal(await pane.evaluate(() => window.testHost.settings.writes), 1);
    assert.ok(await pane.locator('#editor').isHidden());
    await pane.close();
  }
  const auth = await pageFor(320, 'signin');
  await auth.locator('#connect').waitFor();
  await checkPage(auth, 'signin');
  assert.equal(await auth.evaluate(() => window.testHost.calls.includes('GetTokenPopup')), false);
  await auth.locator('#connect').click();
  await auth.locator('#editor').waitFor();
  assert.equal(
    await auth.evaluate(() => window.testHost.calls.filter((c) => c === 'GetTokenPopup').length),
    1,
  );
  await auth.close();
  for (const mode of ['shared', 'sharedTab'] as const) {
    const shared = await pageFor(mode === 'shared' ? 320 : 360, mode, mode === 'sharedTab');
    await shared.locator('#signers').waitFor();
    assert.equal(await shared.evaluate(() => window.testHost.settings.writes), 0);
    assert.equal(await shared.locator('[data-signer="shared"]').getAttribute('aria-pressed'), 'true');
    assert.match(await shared.locator('#preview').innerText(), /Testteam/);
    assert.match(await shared.locator('#preview').innerText(), /team@deoever.be/);
    assert.doesNotMatch(await shared.locator('#preview').innerText(), /Sam Voorbeeld|Leefgroep|0470/);
    await checkPage(shared, mode);
    await shared.locator('#insert').click();
    await shared.locator('[data-tone="success"]').waitFor();
    const markup = await shared.evaluate(() => window.testHost.settings.markup);
    assert.match(markup, /team@deoever.be/);
    assert.doesNotMatch(markup, /Sam Voorbeeld|Leefgroep|0470/);
    await shared.getByRole('button', { name: /Mijn handtekening/ }).click();
    await shared.locator('#personal-warning').waitFor();
    assert.match(await shared.locator('#preview').innerText(), /Sam Voorbeeld/);
    await checkPage(shared, mode + '-personal');
    await shared.locator('#insert').click();
    await shared.locator('[data-tone="success"]').waitFor();
    assert.match(await shared.evaluate(() => window.testHost.settings.markup), /Sam Voorbeeld/);
    assert.equal(await shared.evaluate(() => window.testHost.settings.from), 'team@deoever.be');
    await shared.evaluate(() => {
      window.testHost.settings.from = 'another@deoever.be';
      window.testHost.settings.displayName = 'Andere dienst';
      window.testHost.settings.sharedOwner = 'another@deoever.be';
      if (window.testHost.office.context.mailbox.userProfile.emailAddress === 'team@deoever.be') {
        window.testHost.office.context.mailbox.userProfile.emailAddress = 'another@deoever.be';
      }
    });
    await shared.locator('#insert').click();
    await shared.getByText('another@deoever.be', { exact: true }).first().waitFor();
    assert.equal(await shared.evaluate(() => window.testHost.settings.writes), 2);
    assert.equal(await shared.locator('[data-signer="shared"]').getAttribute('aria-pressed'), 'true');
    await shared.close();
  }
  for (const mode of ['calendar', 'sharedCalendar'] as const) {
    const pane = await pageFor(mode === 'calendar' ? 320 : 280, mode);
    await pane.locator('#calendar-tip').waitFor();
    assert.equal(await pane.evaluate(() => window.testHost.settings.calendarWrites), 0);
    assert.equal(await pane.locator('#signers').isVisible(), mode === 'sharedCalendar');
    assert.equal(await pane.locator('#variant').innerText(), 'Extern');
    await checkPage(pane, mode);
    if (mode === 'sharedCalendar') {
      await pane.evaluate(() => {
        window.testHost.settings.required = ['employee@deoever.be'];
        window.testHost.changed();
      });
      await pane.locator('#variant').filter({ hasText: 'Intern' }).waitFor();
      await pane.evaluate(() => {
        window.testHost.settings.optional = ['other@example.test'];
        window.testHost.changed();
      });
      await pane.locator('#variant').filter({ hasText: 'Extern' }).waitFor();
    }
    await pane.evaluate(() => {
      window.testHost.settings.body = '<p>Agenda</p><p>Teams</p>';
      window.testHost.settings.cursor = '<p>Agenda</p>'.length;
      window.testHost.settings.selection = 'Teams';
    });
    await pane.locator('#insert').click();
    await pane.getByText(/geselecteerd/).waitFor();
    assert.equal(await pane.evaluate(() => window.testHost.settings.calendarWrites), 0);
    await pane.evaluate(() => {
      window.testHost.settings.selection = '';
    });
    await pane.locator('#insert').click();
    await pane.locator('[data-tone="success"]').waitFor();
    const content = await pane.evaluate(() => window.testHost.settings.body);
    assert.ok(content.startsWith('<p>Agenda</p>') && content.endsWith('<p>Teams</p>'));
    assert.match(content, mode === 'calendar' ? /Sam Voorbeeld/ : /team@deoever.be/);
    await pane.locator('#insert').click();
    await pane.getByText(/Er staat al een handtekening/).waitFor();
    assert.equal(await pane.evaluate(() => window.testHost.settings.calendarWrites), 1);
    await pane.close();
  }
  const plain = await pageFor(320, 'plain');
  await plain.locator('#preview.plain').waitFor();
  await plain.locator('#insert').click();
  await plain.locator('[data-tone="success"]').waitFor();
  assert.doesNotMatch(await plain.evaluate(() => window.testHost.settings.markup), /<[a-z]/i);
  await plain.close();
  await testRedirect(browser);
  assert.deepEqual(errors, []);
  assert.deepEqual(unexpected, []);
  console.log(
    'Browser checks passed for personal settings, list permissions, campaigns, support, email, shared-mailbox tabs, calendars, sign-in and plain text.',
  );
} finally {
  await browser.close();
}
