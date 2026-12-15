import assert from 'node:assert/strict';
import { existsSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { chromium, type Page } from 'playwright-core';
import { buildFixture } from './site-fixture.ts';
import { officeHost } from './office-host.ts';
import { testRedirect } from './redirect-browser.ts';

declare global {
  interface Window {
    testHost: ReturnType<typeof officeHost>;
  }
}

buildFixture();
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
  mode: 'normal' | 'signin' | 'shared' | 'plain' | 'support',
  dark = false,
) {
  const page = await browser.newPage({
    viewport: { width, height: 820 },
    colorScheme: dark ? 'dark' : 'light',
  });
  page.setDefaultTimeout(7500);
  page.on('pageerror', (error) => errors.push(error.name));
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text().slice(0, 120));
  });
  await page.route('**/*', async (route) => {
    const url = new URL(route.request().url());
    if (url.origin === origin) {
      const file = url.pathname === '/' ? 'index.html' : url.pathname.slice(1);
      const path = resolve('build/test-site', file);
      assert.ok(path.startsWith(resolve('build/test-site')));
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
        fixture.settings.interact=${mode === 'signin'};
        if (${mode === 'shared'}) fixture.settings.from='shared@example.test';
        if (${mode === 'plain'}) fixture.settings.type='text';
      `,
      });
    }
    unexpected.push(url.origin);
    return route.abort();
  });
  await page.goto(origin + (mode === 'support' ? '/' : '/taskpane.html'));
  await page.evaluate(() => document.fonts.ready);
  return page;
}

async function checkPage(page: Page, name: string) {
  await page.screenshot({ path: output + '/' + name + '.png', fullPage: true });
  assert.equal(
    await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth),
    true,
    name + ' overflows',
  );
}

try {
  for (const width of [320, 390, 820, 1440]) {
    const web = await pageFor(width, 'support');
    assert.equal(await web.title(), 'De Oever Handtekeningen · Hulp bij Outlook');
    await checkPage(web, 'support-' + width);
    await web.getByText('Disclaimer lezen').click();
    assert.ok(await web.locator('#external .doe-notice').isVisible());
    await web.getByRole('button', { name: 'Intern', exact: true }).click();
    assert.ok(await web.locator('#internal').isVisible());
    assert.ok(await web.locator('#external').isHidden());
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
    await pane.locator('[data-tone="error"]').waitFor();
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
  const shared = await pageFor(320, 'shared');
  await shared.locator('[data-tone="error"]').waitFor();
  assert.equal(await shared.evaluate(() => window.testHost.calls.length), 0);
  await checkPage(shared, 'shared');
  await shared.close();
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
    'Browser checks passed for the support site, pane, sign-in, recipient and sender changes, and plain text.',
  );
} finally {
  await browser.close();
}
