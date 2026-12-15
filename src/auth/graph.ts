import type { AuthenticationResult } from '@azure/msal-browser';
import type { Configuration } from '../config.ts';
import { decodeBytes, unicode } from '../domain/encoding.ts';
import { AddinError } from '../domain/errors.ts';
import { readProfile } from '../domain/identity.ts';
import type { GraphProfile } from '../domain/profile.ts';

export const meUrl =
  'https://graph.microsoft.com/v1.0/me?$select=id,displayName,givenName,surname,jobTitle,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,postalCode,city';
export const scopes = ['User.Read'];

export function authority(settings: Configuration): string {
  return 'https://login.microsoftonline.com/' + settings.ENTRA_TENANT_ID;
}

export type Grant = Pick<
  AuthenticationResult,
  'accessToken' | 'expiresOn' | 'tenantId' | 'account' | 'idTokenClaims' | 'uniqueId'
>;

export function verifyGrant(grant: Grant, settings: Configuration): string {
  const tenant = settings.ENTRA_TENANT_ID.toLowerCase();
  const claims = grant.idTokenClaims as { tid?: unknown; oid?: unknown } | undefined;
  if (!settings.configured) throw new AddinError('setup');
  if (
    grant.tenantId?.toLowerCase() !== tenant ||
    grant.account?.tenantId?.toLowerCase() !== tenant ||
    (claims?.tid !== undefined &&
      (typeof claims.tid !== 'string' || claims.tid.toLowerCase() !== tenant))
  )
    throw new AddinError('tenant');
  const oid = (
    (typeof claims?.oid === 'string' && claims.oid) ||
    grant.account.localAccountId ||
    grant.uniqueId
  )?.toLowerCase();
  if (!oid || !grant.accessToken) throw new AddinError('auth');
  if (grant.account.localAccountId && grant.account.localAccountId.toLowerCase() !== oid)
    throw new AddinError('identity');
  return oid;
}

// Accept only an Entra claims request from Graph's Bearer challenge.
// The authority never comes from response headers. No DOM or browser decoder required.
export function claimsChallenge(header: string | null): string | undefined {
  if (!header || header.length > 32_768) return undefined;
  const bearer = header
    .split(/,(?=\s*[A-Za-z]+\s+[\w.-]+=)/)
    .find((s) => /^\s*Bearer\s+/i.test(s) && /\berror\s*=\s*"insufficient_claims"/i.test(s));
  const encoded = bearer?.match(/\bclaims\s*=\s*"([a-z0-9+/_-]+={0,2})"/i)?.[1];
  if (!encoded) return undefined;
  try {
    const decoded = unicode(decodeBytes(encoded.replace(/-/g, '+').replace(/_/g, '/')));
    const parsed: unknown = JSON.parse(decoded);
    if (
      parsed &&
      typeof parsed === 'object' &&
      'access_token' in parsed &&
      parsed.access_token &&
      typeof parsed.access_token === 'object' &&
      !Array.isArray(parsed.access_token)
    )
      return decoded;
  } catch {
    /* A malformed challenge must never trigger a different authentication flow. */
  }
  return undefined;
}

type Outcome = { profile: GraphProfile } | { refresh: true; claims: string | undefined };

export async function fetchProfile(grant: Grant, settings: Configuration): Promise<Outcome> {
  const oid = verifyGrant(grant, settings);
  if (grant.expiresOn && grant.expiresOn.getTime() <= Date.now() + 5000) {
    return { refresh: true, claims: undefined };
  }
  let response: Response;
  try {
    response = await fetch(meUrl, {
      method: 'GET',
      headers: { Authorization: 'Bearer ' + grant.accessToken, Accept: 'application/json' },
      credentials: 'omit',
      redirect: 'error',
      cache: 'no-store',
    });
  } catch {
    throw new AddinError('graph');
  }
  if (response.status === 401 || response.status === 403) {
    return { refresh: true, claims: claimsChallenge(response.headers.get('WWW-Authenticate')) };
  }
  if (response.status === 429 || response.status === 503) throw new AddinError('busy');
  if (!response.ok) throw new AddinError('graph');
  let profile: GraphProfile;
  try {
    profile = readProfile(await response.json());
  } catch {
    throw new AddinError('graph');
  }
  if (profile.id.toLowerCase() !== oid) throw new AddinError('identity');
  return { profile };
}
