import {
  CacheLookupPolicy,
  createNestablePublicClientApplication,
  type IPublicClientApplication,
} from '@azure/msal-browser';
import { config, type Configuration } from '../config.ts';
import { AddinError } from '../domain/errors.ts';
import { verifyMailbox, type ProfileTarget } from '../domain/identity.ts';
import type { GraphProfile } from '../domain/profile.ts';
import { authority, fetchProfile, scopes, verifyGrant, type Grant } from './graph.ts';

export interface ProfileRequest {
  refresh?: boolean;
  interact?: boolean;
}

export function naaSupported(): boolean {
  try {
    return Office.context.requirements.isSetSupported('NestedAppAuth', '1.1');
  } catch {
    return false;
  }
}

let client: Promise<IPublicClientApplication> | undefined;
function broker(): Promise<IPublicClientApplication> {
  if (!config.configured) throw new AddinError('setup');
  if (!naaSupported()) throw new AddinError('unsupported');
  // Do not let MSAL select its browser-based controller in a JS-only runtime.
  client ??= createNestablePublicClientApplication(
    {
      auth: {
        clientId: config.ENTRA_CLIENT_ID,
        authority: authority(config),
        clientCapabilities: ['CP1'],
      },
      cache: { cacheLocation: 'memoryStorage' },
      system: { loggerOptions: { loggerCallback: () => {}, piiLoggingEnabled: false } },
    },
    undefined,
    undefined,
    () => {
      throw new AddinError('unsupported');
    },
  ).catch((error: unknown) => {
    client = undefined;
    throw error instanceof AddinError ? error : new AddinError('auth');
  });
  return client;
}

export interface AcquireOptions {
  forceRefresh: boolean;
  claims: string | undefined;
  interactive: boolean;
}
type Acquire = (request: AcquireOptions) => Promise<Grant>;

export async function acquire(
  options: AcquireOptions,
  requestedScopes: string[] = scopes,
): Promise<Grant> {
  const pca = await broker();
  const request = {
    authority: authority(config),
    scopes: requestedScopes,
    ...(options.claims ? { claims: options.claims } : {}),
  };
  try {
    return options.interactive
      ? await pca.acquireTokenPopup(request)
      : await pca.acquireTokenSilent({
          ...request,
          forceRefresh: options.forceRefresh,
          // Some JS-only hosts lack the URL constructor used in MSAL's browser cache.
          // Ask the native broker directly on those hosts. Normal renewal policy is unchanged.
          cacheLookupPolicy:
            typeof URL === 'function' ? CacheLookupPolicy.Default : CacheLookupPolicy.Skip,
        });
  } catch {
    throw new AddinError('auth');
  }
}

interface Cached {
  profile: GraphProfile;
  mailbox: string;
  expires: number;
}

/** One verified in-memory profile per running instance. No token or mailbox data in persistent storage. */
export function profileReader(settings: Configuration, getGrant: Acquire) {
  let cache: Cached | undefined;
  let challenge: { mailbox: string; claims: string; until: number } | undefined;

  return async function read(
    target: ProfileTarget,
    options: ProfileRequest = {},
  ): Promise<GraphProfile> {
    if (!settings.configured) throw new AddinError('setup');
    const mailbox = typeof target === 'string' ? target : 'shared:' + target.sharedMailbox;
    if (cache && (cache.mailbox !== mailbox || cache.expires <= Date.now() || options.refresh))
      cache = undefined;
    if (challenge && (challenge.mailbox !== mailbox || challenge.until <= Date.now()))
      challenge = undefined;
    let claims = challenge?.claims;
    const lookup = async (
      interactive: boolean,
      forceRefresh: boolean,
    ): Promise<GraphProfile | undefined> => {
      let grant: Grant;
      try {
        grant = await getGrant({ forceRefresh, claims, interactive });
      } catch (error) {
        throw error instanceof AddinError ? error : new AddinError('auth');
      }
      const oid = verifyGrant(grant, settings);
      if (
        !forceRefresh &&
        cache &&
        cache.mailbox === mailbox &&
        cache.expires > Date.now() &&
        cache.profile.id.toLowerCase() === oid &&
        (!grant.expiresOn || grant.expiresOn.getTime() > Date.now() + 5000)
      ) {
        verifyMailbox(cache.profile, target);
        return cache.profile;
      }

      const result = await fetchProfile(grant, settings);
      if ('refresh' in result) {
        cache = undefined;
        claims = result.claims ?? claims;
        if (claims) challenge = { mailbox, claims, until: Date.now() + 300_000 };
        return undefined;
      }
      verifyMailbox(result.profile, target);
      challenge = undefined;
      if (settings.PROFILE_CACHE_DURATION) {
        cache = {
          profile: result.profile,
          mailbox,
          expires: Date.now() + settings.PROFILE_CACHE_DURATION * 1000,
        };
      }
      return result.profile;
    };

    // A user-initiated reconnect is also useful if the broker silently chose an
    // account that failed tenant or mailbox checks. Never relax either check.
    let renewed = false;
    try {
      const current = await lookup(false, !!claims || !!options.refresh);
      if (current) return current;
      renewed = true;
      const fresh = await lookup(false, true);
      if (fresh) return fresh;
    } catch (error) {
      if (!(error instanceof AddinError) || !['auth', 'tenant', 'identity'].includes(error.code))
        throw error;
      cache = undefined;
      if (!options.interact) throw error;
    }
    if (options.interact) {
      const connected = await lookup(true, true);
      if (connected) return connected;
      if (!renewed) {
        const fresh = await lookup(false, true);
        if (fresh) return fresh;
      }
    }
    throw new AddinError('auth');
  };
}

export const getProfile = profileReader(config, acquire);
