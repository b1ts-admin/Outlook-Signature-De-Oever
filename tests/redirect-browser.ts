import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { resolve } from 'node:path';
import type { Browser } from 'playwright-core';
import settings from './fixture-settings.json' with { type: 'json' };
import { officeHost } from './office-host.ts';

// Execute the actual MSAL redirect controller against in-process fixtures.
// Intercept every URL. No real Microsoft account or external service is contacted.
export async function testRedirect(browser: Browser): Promise<void> {
  const page = await browser.newPage();
  const app = settings.PUBLIC_BASE_URL;
  const auth = app + 'auth.html';
  const tenant = settings.ENTRA_TENANT_ID;
  const client = settings.ENTRA_CLIENT_ID;
  const login = 'https://login.microsoftonline.com';
  const authority = login + '/' + tenant;
  const profile = officeHost().attrs;
  const request = 'abcdef'.repeat(8);
  const encode = (data: unknown) => Buffer.from(JSON.stringify(data)).toString('base64url');
  const cors = {
    'Access-Control-Allow-Origin': new URL(app).origin,
    'Access-Control-Allow-Headers': '*',
    'Access-Control-Allow-Methods': 'GET,POST,OPTIONS',
  };
  let challenge = '';
  let nonce = '';
  let calls = 0;
  let received: string | undefined;
  const unexpected: string[] = [];
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.name));
  await page.exposeFunction('delivered', (message: string, options: { targetOrigin: string }) => {
    assert.equal(options.targetOrigin, new URL(app).origin);
    received = message;
  });
  await page.route('**/*', async (route) => {
    const http = route.request();
    const url = new URL(http.url());
    if (url.href === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') {
      return route.fulfill({
        contentType: 'text/javascript',
        body: 'window.Office={onReady:async()=>({}), context:{ui:{messageParent:async(...args)=>{await window.delivered(...args);window.testDone=true}}}}',
      });
    }
    if (url.origin === new URL(app).origin && ['/auth.html', '/auth.js'].includes(url.pathname)) {
      return route.fulfill({ path: resolve('build/test-site', url.pathname.slice(1)) });
    }
    if ([login, 'https://graph.microsoft.com'].includes(url.origin) && http.method() === 'OPTIONS') {
      return route.fulfill({ status: 204, headers: cors });
    }
    if (url.origin === login && url.pathname.endsWith('/.well-known/openid-configuration')) {
      return route.fulfill({
        headers: cors,
        json: {
          authorization_endpoint: authority + '/oauth2/v2.0/authorize',
          token_endpoint: authority + '/oauth2/v2.0/token',
          end_session_endpoint: authority + '/oauth2/v2.0/logout',
          issuer: authority + '/v2.0',
          jwks_uri: authority + '/discovery/v2.0/keys',
        },
      });
    }
    if (url.origin === login && url.pathname.endsWith('/authorize')) {
      const params = url.searchParams;
      assert.equal(url.pathname, '/' + tenant + '/oauth2/v2.0/authorize');
      assert.equal(params.get('client_id'), client);
      assert.equal(params.get('redirect_uri'), auth);
      assert.equal(params.get('code_challenge_method'), 'S256');
      assert.equal(params.get('response_type'), 'code');
      assert.ok(params.get('scope')?.split(' ').includes('User.Read'));
      challenge = params.get('code_challenge') ?? '';
      nonce = params.get('nonce') ?? '';
      assert.ok(challenge && nonce);
      const response = new URLSearchParams({ code: 'test-code', state: params.get('state')! });
      return route.fulfill({
        contentType: 'text/html',
        body: '<script>location.replace(' + JSON.stringify(auth + '#' + response) + ')</script>',
      });
    }
    if (url.origin === login && url.pathname.endsWith('/token')) {
      assert.equal(url.pathname, '/' + tenant + '/oauth2/v2.0/token');
      const body = new URLSearchParams(http.postData() ?? '');
      assert.equal(body.get('code'), 'test-code');
      assert.equal(body.get('redirect_uri'), auth);
      assert.equal(body.has('client_secret'), false);
      assert.equal(
        createHash('sha256').update(body.get('code_verifier')!).digest('base64url'),
        challenge,
      );
      const now = Math.floor(Date.now() / 1000);
      const id = {
        nonce,
        aud: client,
        tid: tenant,
        oid: profile.id,
        sub: profile.id,
        iss: authority + '/v2.0',
        preferred_username: profile.mail,
        iat: now,
        nbf: now,
        exp: now + 3600,
        ver: '2.0',
      };
      return route.fulfill({
        headers: cors,
        json: {
          token_type: 'Bearer',
          scope: 'User.Read',
          expires_in: 3600,
          access_token: 'test-only',
          client_info: encode({ uid: profile.id, utid: tenant }),
          id_token: encode({ typ: 'JWT', alg: 'none' }) + '.' + encode(id) + '.test',
        },
      });
    }
    if (url.origin === 'https://graph.microsoft.com' && url.pathname === '/v1.0/me') {
      assert.equal(http.headers().authorization, 'Bearer test-only');
      calls++;
      return route.fulfill({ headers: cors, json: { ...profile, unrequested: 'discarded' } });
    }
    unexpected.push(url.origin + url.pathname);
    return route.abort();
  });
  try {
    await page.goto(auth + '?request=' + request, { waitUntil: 'commit' });
    await page
      .waitForFunction(
        () =>
          document.querySelector('#status')?.textContent?.includes('Sluit dit venster') ||
          (window as unknown as { testDone?: boolean }).testDone,
        undefined,
        { timeout: 10_000 },
      )
      .catch(() => undefined);
    assert.deepEqual(unexpected, []);
    assert.deepEqual(errors, []);
    assert.ok(received, 'The Office dialog did not return a verified profile');
    const message = JSON.parse(received);
    assert.equal(calls, 1);
    assert.deepEqual(Object.keys(message).sort(), ['nonce', 'profile', 'tenant']);
    assert.equal(message.nonce, request);
    assert.equal(message.tenant, tenant);
    assert.equal(message.profile.id, profile.id);
    assert.equal(message.profile.unrequested, undefined);
    assert.equal(received.includes('test-only'), false);
  } finally {
    await page.close();
  }
}
