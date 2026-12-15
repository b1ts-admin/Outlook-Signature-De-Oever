import { PublicClientApplication } from '@azure/msal-browser';
import { config } from '../config.ts';
import { AddinError } from '../domain/errors.ts';
import { authority } from './graph.ts';

/** Standard SPA authentication is confined to the browser-based pane and Office dialog. */
export async function spa(dialog: boolean) {
  if (!config.configured || new URL(config.PUBLIC_BASE_URL).origin !== location.origin) {
    throw new AddinError('setup');
  }
  const client = new PublicClientApplication({
    auth: {
      clientId: config.ENTRA_CLIENT_ID,
      authority: authority(config),
      clientCapabilities: ['CP1'],
      redirectUri: config.PUBLIC_BASE_URL + (dialog ? 'auth.html' : 'redirect.html'),
    },
    // Only the dialog needs MSAL-managed session state across its PKCE redirect.
    cache: { cacheLocation: dialog ? 'sessionStorage' : 'memoryStorage' },
    system: { loggerOptions: { loggerCallback: () => {}, piiLoggingEnabled: false } },
  });
  await client.initialize();
  return client;
}
