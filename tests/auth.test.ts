import { afterEach, describe, expect, it, vi } from 'vitest';
import { config } from '../src/config.ts';
import {
  claimsChallenge,
  fetchProfile,
  meUrl,
  scopes,
  type Grant,
  verifyGrant,
} from '../src/auth/graph.ts';
import { profileReader } from '../src/auth/naa.ts';
import { AddinError } from '../src/domain/errors.ts';
import { officeHost } from './office-host.ts';

const raw = officeHost().attrs;
const mailbox = raw.mail;
const tenantId = config.ENTRA_TENANT_ID;
function grant(overrides: Partial<Grant> = {}): Grant {
  return {
    accessToken: 'unit-test',
    tenantId,
    uniqueId: raw.id,
    expiresOn: new Date(Date.now() + 3600_000),
    account: {
      homeAccountId: raw.id + '.' + tenantId,
      environment: 'login.microsoftonline.com',
      tenantId,
      localAccountId: raw.id,
      username: mailbox,
    },
    idTokenClaims: { tid: tenantId, oid: raw.id },
    ...overrides,
  };
}
const claims = JSON.stringify({ access_token: { acrs: { essential: true, value: 'c1' } } });
const header =
  'Bearer realm="", error="insufficient_claims", claims="' +
  Buffer.from(claims).toString('base64') +
  '"';
function mockGraph() {
  const graph = vi.fn<typeof fetch>().mockImplementation(async () => Response.json(raw));
  vi.stubGlobal('fetch', graph);
  return graph;
}
afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('single-tenant Graph', () => {
  it('only requests the selected current profile with a delegated bearer token', async () => {
    const graph = mockGraph();
    expect(scopes).toEqual(['User.Read']);
    const read = profileReader(config, async () => grant());
    expect((await read(mailbox)).mail).toBe(mailbox);
    expect(meUrl).toBe(
      'https://graph.microsoft.com/v1.0/me?$select=id,displayName,givenName,surname,jobTitle,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,postalCode,city',
    );
    expect(graph).toHaveBeenCalledExactlyOnceWith(meUrl, {
      method: 'GET',
      headers: { Authorization: 'Bearer unit-test', Accept: 'application/json' },
      cache: 'no-store',
      credentials: 'omit',
      redirect: 'error',
    });
  });
  it('rejects mismatched tenant or ID before using the profile', async () => {
    const graph = mockGraph();
    await expect(fetchProfile(grant({ tenantId: 'other' }), config)).rejects.toThrow('tenant');
    expect(() => verifyGrant(grant({ idTokenClaims: { tid: 'other' } }), config)).toThrow('tenant');
    expect(() =>
      verifyGrant(
        grant({ account: { ...grant().account, tenantId: 'other' } as Grant['account'] }),
        config,
      ),
    ).toThrow('tenant');
    expect(() => verifyGrant(grant({ accessToken: '' }), config)).toThrow('auth');
    expect(graph).not.toHaveBeenCalled();
    await expect(
      fetchProfile(grant({ idTokenClaims: { tid: tenantId, oid: 'unrelated' } }), config),
    ).rejects.toThrow('identity');
    await expect(profileReader(config, async () => grant())('other@example.test')).rejects.toThrow(
      'identity',
    );
  });
  it('does not call MSAL when configuration is pending', async () => {
    const acquire = vi.fn(async () => grant());
    await expect(profileReader({ ...config, configured: false }, acquire)(mailbox)).rejects.toThrow(
      'setup',
    );
    expect(acquire).not.toHaveBeenCalled();
  });
  it('reuses a verified profile only for its TTL and mailbox', async () => {
    vi.useFakeTimers();
    const graph = mockGraph();
    const obtain = vi.fn(async () => grant());
    const read = profileReader({ ...config, PROFILE_CACHE_DURATION: 60 }, obtain);
    await read(mailbox);
    await read(mailbox);
    expect(graph).toHaveBeenCalledTimes(1);
    expect(obtain).toHaveBeenCalledTimes(2);
    vi.advanceTimersByTime(60_000);
    await read(mailbox);
    await read(mailbox, { refresh: true });
    await expect(read('other@example.test')).rejects.toThrow('identity');
    expect(graph).toHaveBeenCalledTimes(4);
  });
  it('can disable caching', async () => {
    const graph = mockGraph();
    const read = profileReader({ ...config, PROFILE_CACHE_DURATION: 0 }, async () => grant());
    await read(mailbox);
    await read(mailbox);
    expect(graph).toHaveBeenCalledTimes(2);
  });
  it('isolates promoted mailbox profiles from each other, primary accounts and other delegates', async () => {
    const graph = mockGraph();
    let active = grant();
    const read = profileReader(config, async () => active);
    const first = { sharedMailbox: 'team@deoever.be' };
    await read(mailbox);
    await read(first);
    await read(first);
    expect(graph).toHaveBeenCalledTimes(2);
    await read({ sharedMailbox: 'service@deoever.be' });
    expect(graph).toHaveBeenCalledTimes(3);
    active = grant({
      account: { ...active.account, localAccountId: 'another' } as Grant['account'],
      idTokenClaims: { tid: tenantId, oid: 'another' },
    });
    await expect(read({ sharedMailbox: 'service@deoever.be' })).rejects.toThrow('identity');
    expect(graph).toHaveBeenCalledTimes(4);
    expect(graph.mock.calls.every(([url]) => url === meUrl)).toBe(true);
  });
  it('never sends an expired grant, forces one renewal', async () => {
    const graph = mockGraph();
    const obtain = vi.fn(async () => grant()).mockResolvedValueOnce(grant({ expiresOn: new Date(0) }));
    await profileReader(config, obtain)(mailbox);
    expect(obtain).toHaveBeenNthCalledWith(
      2,
      expect.objectContaining({ forceRefresh: true, interactive: false }),
    );
    expect(graph).toHaveBeenCalledTimes(1);
  });
  it('retries one Graph 401 with Conditional Access claims and no UI', async () => {
    const graph = mockGraph().mockResolvedValueOnce(
      new Response('', { status: 401, headers: { 'WWW-Authenticate': header } }),
    );
    const obtain = vi.fn(async () => grant());
    await profileReader(config, obtain)(mailbox);
    expect(obtain).toHaveBeenNthCalledWith(2, { forceRefresh: true, interactive: false, claims });
    expect(graph).toHaveBeenCalledTimes(2);
  });
  it('recognises only valid bounded Graph Bearer challenges', () => {
    expect(claimsChallenge(header)).toBe(claims);
    for (const input of [
      null,
      '',
      'Basic ' + header,
      header.replace('insufficient_claims', 'other'),
      header.replace('claims="', 'claims="!'),
      header + 'x'.repeat(32768),
    ]) {
      expect(claimsChallenge(input)).toBeUndefined();
    }
  });
  it('never prompts from a silent request and retains a challenge for the explicit reconnect action', async () => {
    mockGraph().mockResolvedValueOnce(
      new Response('', { status: 401, headers: { 'WWW-Authenticate': header } }),
    );
    const attempts: boolean[] = [];
    const read = profileReader(config, async (options) => {
      attempts.push(options.interactive);
      if (options.claims && !options.interactive) throw new AddinError('auth');
      if (options.interactive) expect(options.claims).toBe(claims);
      return grant();
    });
    await expect(read(mailbox)).rejects.toThrow('auth');
    expect(attempts).toEqual([false, false]);
    await read(mailbox, { interact: true });
    expect(attempts).toEqual([false, false, false, true]);
  });
  it('limits persistent authorization failures and propagates only a safe code', async () => {
    const graph = mockGraph().mockImplementation(async () => new Response('sensitive', { status: 401 }));
    await expect(profileReader(config, async () => grant())(mailbox)).rejects.toThrow(/^auth$/);
    expect(graph).toHaveBeenCalledTimes(2);
  });
  it('allows one explicit reconnect for an incorrect silent account and rechecks the new account', async () => {
    const graph = mockGraph();
    const attempts: boolean[] = [];
    const read = profileReader(config, async (options) => {
      attempts.push(options.interactive);
      return options.interactive ? grant() : grant({ tenantId: 'wrong' });
    });
    await expect(read(mailbox)).rejects.toThrow('tenant');
    expect(graph).not.toHaveBeenCalled();
    await expect(read(mailbox, { interact: true })).resolves.toMatchObject({ mail: mailbox });
    expect(attempts).toEqual([false, false, true]);
    expect(graph).toHaveBeenCalledTimes(1);
    const wrong = profileReader(config, async () => grant({ tenantId: 'wrong' }));
    await expect(wrong(mailbox, { interact: true })).rejects.toThrow('tenant');
    expect(graph).toHaveBeenCalledTimes(1);
  });
  it('rechecks the Graph object ID even when the grant is internally consistent', async () => {
    const graph = mockGraph().mockResolvedValueOnce(Response.json({ ...raw, id: 'unrelated' }));
    await expect(fetchProfile(grant(), config)).rejects.toThrow('identity');
    expect(graph).toHaveBeenCalledTimes(1);
  });
  it('forwards a repeated claims challenge only to an explicitly requested prompt', async () => {
    const graph = mockGraph();
    for (let i = 0; i < 2; ++i)
      graph.mockResolvedValueOnce(
        new Response('', { status: 403, headers: { 'WWW-Authenticate': header } }),
      );
    const obtain = vi.fn(async () => grant());
    await profileReader(config, obtain)(mailbox, { interact: true });
    expect(obtain).toHaveBeenNthCalledWith(3, { forceRefresh: true, interactive: true, claims });
    expect(graph).toHaveBeenCalledTimes(3);
  });
  it('does not reveal API errors or automatically retry throttling', async () => {
    const graph = mockGraph()
      .mockRejectedValueOnce(new Error('private data'))
      .mockResolvedValueOnce(new Response('private data', { status: 429 }));
    await expect(fetchProfile(grant(), config)).rejects.toThrow(/^graph$/);
    await expect(fetchProfile(grant(), config)).rejects.toThrow(/^busy$/);
    expect(graph).toHaveBeenCalledTimes(2);
  });
});
