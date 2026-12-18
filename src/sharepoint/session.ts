import type { Configuration } from '../config.ts';
import { acquire, type AcquireOptions } from '../auth/naa.ts';
import { claimsChallenge, verifyGrant, type Grant } from '../auth/graph.ts';
import { AddinError, codeOf } from '../domain/errors.ts';
import { smtp } from '../domain/identity.ts';
import type { GraphProfile } from '../domain/profile.ts';
import { within } from '../domain/time.ts';

export const listScope = 'Lists.SelectedOperations.Selected';
export type ListName = 'personal' | 'shared' | 'campaign';
export interface Employee {
  id: string;
  addresses: string[];
}
export function employee(profile: GraphProfile): Employee {
  return {
    id: profile.id.toLowerCase(),
    addresses: [smtp(profile.mail), smtp(profile.userPrincipalName)].filter(Boolean),
  };
}
export interface Access {
  interact?: boolean;
  refresh?: boolean;
  grant?: (options: AcquireOptions, scopes: string[]) => Promise<Grant>;
  active?: () => boolean;
}

export type Session = Awaited<ReturnType<typeof openLists>>;
// A session only lives for one read or save operation. MSAL manages all token caches.
export async function openLists(settings: Configuration, actor: Employee, access: Access = {}) {
  const cfg = settings.SHAREPOINT;
  if (!cfg || !settings.configured) throw new AddinError('setup');
  const getGrant = access.grant ?? acquire;
  const checkActive = () => {
    if (access.active && !access.active()) throw new AddinError('changed');
  };
  const obtain = async (interactive: boolean, forceRefresh: boolean, claims?: string) => {
    checkActive();
    let grant: Grant;
    try {
      grant = await getGrant({ interactive, forceRefresh, claims }, [listScope]);
    } catch (error) {
      if (['identity', 'tenant', 'changed'].includes(codeOf(error))) throw error;
      throw new AddinError('listAccess');
    }
    checkActive();
    if (verifyGrant(grant, settings) !== actor.id) throw new AddinError('identity');
    return grant;
  };
  let prompt: Promise<Grant> | undefined;
  const interactive = (claims?: string) => {
    if (!access.interact) throw new AddinError('listAccess');
    prompt ??= obtain(true, true, claims);
    return prompt;
  };
  const silent = async (forceRefresh: boolean, claims?: string) => {
    try {
      return await obtain(false, forceRefresh, claims);
    } catch (error) {
      if (codeOf(error) !== 'listAccess') throw error;
      return interactive(claims);
    }
  };
  const expired = (grant: Grant) => !!grant.expiresOn && grant.expiresOn.getTime() <= Date.now() + 5000;
  let initial = await silent(!!access.refresh);
  if (expired(initial)) initial = await silent(true);
  if (expired(initial)) throw new AddinError('listAccess');
  // Coalesce equivalent challenges across the parallel reads. No claims are logged or stored.
  const retries = new Map<string, Promise<Grant>>();
  const base = 'https://graph.microsoft.com/v1.0/sites/' + cfg.siteId + '/lists/';
  const items = (name: ListName) => {
    return (
      base +
      cfg[
        name === 'personal' ? 'personalListId' : name === 'campaign' ? 'campaignListId' : 'sharedListId'
      ] +
      '/items'
    );
  };
  async function request(url: string, method: 'GET' | 'POST' | 'PATCH', body?: unknown, etag?: string) {
    const send = async (grant: Grant): Promise<Response> => {
      checkActive();
      if (expired(grant)) throw new AddinError('listAccess');
      const headers: Record<string, string> = {
        Authorization: 'Bearer ' + grant.accessToken,
        Accept: 'application/json',
      };
      if (body !== undefined) headers['Content-Type'] = 'application/json';
      if (etag) headers['If-Match'] = etag;
      const controller = typeof AbortController === 'function' ? new AbortController() : undefined;
      const deadline = method === 'GET' ? 3700 : 9000;
      const timer = setTimeout(() => controller?.abort(), deadline);
      try {
        return await within(
          fetch(url, {
            method,
            headers,
            cache: 'no-store',
            credentials: 'omit',
            redirect: 'error',
            ...(controller ? { signal: controller.signal } : {}),
            ...(body === undefined ? {} : { body: JSON.stringify(body) }),
          }),
          deadline,
        );
      } catch {
        throw new AddinError(method === 'GET' ? 'listOffline' : 'listSave');
      } finally {
        clearTimeout(timer);
      }
    };
    let response = await send(initial);
    const denied = () => response.status === 401 || response.status === 403;
    if (denied()) {
      const claims = claimsChallenge(response.headers.get('WWW-Authenticate'));
      const key = claims ?? '';
      if (!retries.has(key)) retries.set(key, silent(true, claims));
      const renewed = await retries.get(key)!;
      response = await send(renewed);
      if (denied() && access.interact && !prompt && claims)
        response = await send(await interactive(claims));
    }
    if (denied()) throw new AddinError('listAccess');
    if ([409, 412].includes(response.status)) throw new AddinError('listConflict');
    if ([429, 503].includes(response.status)) throw new AddinError('busy');
    if (!response.ok) throw new AddinError(method === 'GET' ? 'listOffline' : 'listSave');
    if (method !== 'GET') return;
    try {
      return await within(response.json() as Promise<unknown>, 3000);
    } catch {
      throw new AddinError('listOffline');
    }
  }

  return {
    items,
    read: (name: ListName, query: string) => request(items(name) + '?' + query, 'GET'),
    // There is deliberately no method to write a shared mailbox or a campaign.
    create: (fields: Record<string, unknown>) => request(items('personal'), 'POST', { fields }),
    update: (id: string, fields: Record<string, unknown>, etag: string) => {
      if (!/^[1-9]\d*$/.test(id) || !etag || etag === '*' || /[\r\n]/.test(etag))
        throw new AddinError('listConflict');
      return request(items('personal') + '/' + id + '/fields', 'PATCH', fields, etag);
    },
  };
}
