import { config } from '../config.ts';
import { AddinError, codeOf, messages } from '../domain/errors.ts';
import { spa } from './browser.ts';
import { fetchProfile, scopes } from './graph.ts';

async function run(): Promise<void> {
  const client = await spa(true);
  const grant = await client.handleRedirectPromise({ navigateToLoginRequestUrl: false });
  if (!grant) {
    const nonce = new URLSearchParams(location.search).get('request');
    if (!nonce || !/^[a-f0-9]{48}$/.test(nonce)) throw new AddinError('auth');
    // Top-level redirect in an Office dialog. Entra performs SSO, consent or MFA as required.
    await client.acquireTokenRedirect({ scopes, state: nonce });
    return;
  }
  const [nonce, retried] = (grant.state ?? '').split('.');
  if (!nonce || !/^[a-f0-9]{48}$/.test(nonce)) throw new AddinError('auth');
  const result = await fetchProfile(grant, config);
  if ('refresh' in result) {
    if (retried) throw new AddinError('auth');
    await client.acquireTokenRedirect({
      scopes,
      state: nonce + '.1',
      ...(result.claims ? { claims: result.claims } : {}),
    });
    return;
  }
  await client.clearCache();
  // Only projected fields are sent to the Office parent. Tokens never cross runtimes.
  Office.context.ui.messageParent(
    JSON.stringify({ nonce, tenant: config.ENTRA_TENANT_ID, profile: result.profile }),
    { targetOrigin: new URL(config.PUBLIC_BASE_URL).origin },
  );
}

void Office.onReady()
  .then(run)
  .catch((error: unknown) => {
    const status = document.getElementById('status');
    if (status)
      status.textContent = messages[codeOf(error, 'auth')] + ' Sluit dit venster en probeer opnieuw.';
  });
