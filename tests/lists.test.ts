import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Grant } from '../src/auth/graph.ts';
import type { AcquireOptions } from '../src/auth/naa.ts';
import { config } from '../src/config.ts';
import {
  preferences,
  personalColumns,
  sharedColumns,
  campaignColumns,
} from '../src/domain/customization.ts';
import { AddinError } from '../src/domain/errors.ts';
import { loadLists, readPersonal } from '../src/sharepoint/data.ts';
import { openLists, employee, listScope } from '../src/sharepoint/session.ts';
import { savePersonal } from '../src/sharepoint/save.ts';
import lists from './fixture-sharepoint.json' with { type: 'json' };
import { officeHost } from './office-host.ts';

const settings = { ...config, SHAREPOINT: lists };
const raw = officeHost().attrs;
const actor = employee(raw);
const tenantId = config.ENTRA_TENANT_ID;
const root = 'https://graph.microsoft.com/v1.0/sites/' + lists.siteId + '/lists/';
const personalPath = root + lists.personalListId + '/items';
const sharedPath = root + lists.sharedListId + '/items';
const campaignPath = root + lists.campaignListId + '/items';
const fields = { SignatureOwner: actor.id, PersonalNote: 'Enkel voor collega’s' };
const author = { id: actor.id, email: raw.mail };
const row = { id: '8', createdBy: { user: author }, eTag: '"v1"', fields };
const record = { id: row.id, etag: row.eTag, value: preferences(fields, settings) };
const empty = { id: '', etag: '', value: preferences({}, settings) };
const check = vi.fn(async () => {});
const data = (...value: unknown[]) => Response.json({ value });
const status = (code: number) => new Response(null, { status: code });
function grant(oid = actor.id, change: Partial<Grant> = {}): Grant {
  return {
    accessToken: 'unit-tests',
    tenantId,
    uniqueId: oid,
    expiresOn: new Date(Date.now() + 3600_000),
    account: {
      homeAccountId: oid + '.' + tenantId,
      environment: 'login.microsoftonline.com',
      tenantId,
      localAccountId: oid,
      username: raw.mail,
    },
    idTokenClaims: { tid: tenantId, oid },
    ...change,
  };
}
function setup() {
  const graph = vi.fn<typeof fetch>().mockImplementation(async () => data());
  vi.stubGlobal('fetch', graph);
  const acquire = vi
    .fn<(_: AcquireOptions, scopes: string[]) => Promise<Grant>>()
    .mockImplementation(async () => grant());
  return { graph, acquire, access: { grant: acquire } };
}
afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('list scope and origin boundaries', () => {
  it('uses the basic mode without acquiring a list token or issuing a request', async () => {
    const { graph, acquire, access } = setup();
    expect(await loadLists(config, actor, 'team@deoever.be', access)).toEqual({
      campaigns: [],
      issues: {},
    });
    expect(acquire).not.toHaveBeenCalled();
    expect(graph).not.toHaveBeenCalled();
  });
  it('filters only on verified keys, encodes quotes and requests the named fields', async () => {
    const { graph, acquire, access } = setup();
    const team = "o'neil+desk@deoever.be";
    graph.mockImplementation(async (url) => {
      if (String(url).startsWith(personalPath + '?')) return data(row);
      if (String(url).startsWith(sharedPath + '?'))
        return data({ id: '42', fields: { Title: 'Testteam', Enabled: true, MailboxAddress: team } });
      return data();
    });
    const result = await loadLists(settings, actor, team, access);
    expect(acquire).toHaveBeenCalledExactlyOnceWith(
      { interactive: false, forceRefresh: false, claims: undefined },
      ['Lists.SelectedOperations.Selected'],
    );
    expect(result.issues).toEqual({});
    expect(result.personal).toEqual(record);
    expect(result.shared?.sharedEmail).toBe(team);
    expect(graph).toHaveBeenCalledTimes(3);
    const urls = graph.mock.calls.map(([url, options]) => {
      expect(options).toMatchObject({
        method: 'GET',
        credentials: 'omit',
        cache: 'no-store',
        redirect: 'error',
        headers: { Authorization: 'Bearer unit-tests' },
      });
      return new URL(String(url));
    });
    function params(path: string) {
      return urls.find((url) => url.href.startsWith(path + '?'))!.searchParams;
    }
    expect(params(personalPath).get('$filter')).toBe("fields/SignatureOwner eq '" + actor.id + "'");
    expect(params(personalPath).get('$select')).toBe('id,eTag,createdBy');
    expect(params(sharedPath).get('$filter')).toBe("fields/MailboxAddress eq 'o''neil+desk@deoever.be'");
    for (const [path, columns] of [
      [personalPath, personalColumns],
      [sharedPath, sharedColumns],
      [campaignPath, campaignColumns],
    ] as const) {
      expect(params(path).get('$expand')).toEqual('fields($select=' + columns.join(',') + ')');
    }
    expect(urls.every((u) => !u.href.includes('users/') && !u.href.includes(raw.mail))).toBe(true);
  });
  it('skips the personal request when all options are off and ignores an external sender', async () => {
    const { graph, access } = setup();
    const result = await loadLists(
      { ...settings, PERSONAL_FEATURES: [] },
      actor,
      'x@example.test',
      access,
    );
    expect(result.issues).toEqual({ shared: 'sharedData' });
    expect(graph).toHaveBeenCalledTimes(1);
    expect(String(graph.mock.calls[0]![0])).toContain(campaignPath);
  });
  it('won’t read lists under a different tenant or another employee account', async () => {
    const { graph, access, acquire } = setup();
    acquire.mockResolvedValueOnce(grant('another'));
    await expect(loadLists(settings, actor, undefined, access)).rejects.toThrow('identity');
    acquire.mockResolvedValueOnce(grant(actor.id, { tenantId: 'different' }));
    await expect(loadLists(settings, actor, undefined, access)).rejects.toThrow('tenant');
    expect(graph).not.toHaveBeenCalled();
  });
  it('honours cancellation before a token or a request', async () => {
    const { graph, access, acquire } = setup();
    await expect(openLists(settings, actor, { ...access, active: () => false })).rejects.toThrow(
      'changed',
    );
    expect(acquire).not.toHaveBeenCalled();
    let live = true;
    const session = await openLists(settings, actor, { ...access, active: () => live });
    live = false;
    await expect(session.create({})).rejects.toThrow('changed');
    expect(graph).not.toHaveBeenCalled();
  });
  it('silently renews expired grants and checks the account again after a challenge', async () => {
    const { graph, access, acquire } = setup();
    acquire
      .mockResolvedValueOnce(grant(actor.id, { expiresOn: new Date(0) }))
      .mockResolvedValueOnce(grant())
      .mockResolvedValueOnce(grant('other'));
    const session = await openLists(settings, actor, access);
    expect(acquire.mock.calls[1]?.[0].forceRefresh).toBe(true);
    graph.mockResolvedValueOnce(status(401));
    await expect(session.read('personal', '')).rejects.toThrow('identity');
    expect(graph).toHaveBeenCalledTimes(1);
  });
  it('coalesces a Conditional Access challenge across reads and uses a popup only on explicit reconnect', async () => {
    const { graph, acquire, access } = setup();
    const claims = JSON.stringify({ access_token: { acrs: { essential: true, value: 'c1' } } });
    const challenge =
      'Bearer realm="", error="insufficient_claims", claims="' +
      Buffer.from(claims).toString('base64') +
      '"';
    graph.mockImplementation(async (_url, options) =>
      (options?.headers as Record<string, string>).Authorization === 'Bearer retry'
        ? data()
        : new Response(null, { status: 403, headers: { 'WWW-Authenticate': challenge } }),
    );
    acquire.mockImplementation(async (options) => {
      if (options.interactive) return grant(actor.id, { accessToken: 'retry' });
      if (options.claims) throw new AddinError('auth');
      return grant();
    });
    const silent = await loadLists(settings, actor, undefined, access);
    expect(silent.issues).toEqual({ personal: 'listAccess', campaign: 'listAccess' });
    expect(acquire.mock.calls.filter(([o]) => o.interactive)).toHaveLength(0);
    expect(acquire.mock.calls.filter(([o]) => o.claims === claims)).toHaveLength(1);
    const connected = await loadLists(settings, actor, undefined, { ...access, interact: true });
    expect(connected.issues).toEqual({});
    expect(acquire.mock.calls.filter(([o]) => o.interactive)).toEqual([
      [{ interactive: true, forceRefresh: true, claims }, [listScope]],
    ]);
  });
  it('handles throttling, missing lists and network failures with fixed problem codes', async () => {
    const { graph, access } = setup();
    graph.mockImplementation(async (url) => {
      if (String(url).includes(lists.campaignListId)) return status(429);
      if (String(url).includes(lists.sharedListId)) return status(404);
      throw new Error('confidential');
    });
    expect((await loadLists(settings, actor, 'team@deoever.be', access)).issues).toEqual({
      personal: 'personalData',
      campaign: 'busy',
      shared: 'sharedData',
    });
  });
});

describe('personal read and mutation safety', () => {
  it('lets the verified employee replace a disallowed link without losing other valid work information', async () => {
    const { graph, access } = setup();
    const stale = {
      ...row,
      fields: {
        ...fields,
        Audience: 'Beide',
        BookingUrl: 'https://disallowed.test/book/user',
        WorkHours: 'Maandag',
      },
    };
    graph.mockImplementation(async (url) =>
      String(url).startsWith(personalPath) ? data(stale) : data(),
    );
    const result = await loadLists(settings, actor, undefined, access);
    expect(result.issues).toEqual({ personal: 'listReview' });
    expect(result.personal).toMatchObject({
      id: row.id,
      etag: row.eTag,
      review: 'fields',
      value: { audience: 'Beide', hours: 'Maandag', bookings: '', note: fields.PersonalNote },
    });
    expect(JSON.stringify(result)).not.toContain('disallowed.test');
    const current = result.personal!;
    graph
      .mockResolvedValueOnce(data(stale))
      .mockResolvedValueOnce(status(200))
      .mockResolvedValueOnce(
        data({ ...stale, eTag: '"v2"', fields: { ...stale.fields, BookingUrl: null } }),
      );
    const saved = await savePersonal(settings, actor, current, current.value, check, access);
    expect(saved.review).toBeUndefined();
    expect(saved.value.hours).toBe('Maandag');
  });
  it('accepts a legacy numeric site user only when the server also returns the verified address', async () => {
    const { graph, access } = setup();
    const session = await openLists(settings, actor, access);
    graph.mockResolvedValueOnce(
      data({ ...row, createdBy: { user: { id: '3', email: raw.mail.toUpperCase() } } }),
    );
    expect(await readPersonal(session, actor, settings)).toEqual(record);
  });
  it.each([
    [{ ...row, createdBy: { user: { id: 'someone-else', email: raw.mail } } }, 'listOwner'],
    [{ ...row, createdBy: { user: { id: '4' } } }, 'listOwner'],
    [{ ...row, fields: { ...fields, SignatureOwner: 'someone-else' } }, 'listOwner'],
    [{ ...row, id: '8/fields/other' }, 'listOffline'],
    [{ ...row, eTag: '*' }, 'listConflict'],
    [{ ...row, eTag: '"v2"' }, 'listConflict'],
  ])('refuses to modify another, unverified or stale row', async (bad, code) => {
    const { graph, access } = setup();
    graph.mockResolvedValueOnce(data(bad));
    await expect(savePersonal(settings, actor, record, record.value, check, access)).rejects.toThrow(
      String(code),
    );
    expect(check).not.toHaveBeenCalled();
    expect(graph).toHaveBeenCalledTimes(1);
  });
  it('blocks writes when multiple rows match or the item context changes', async () => {
    const { graph, access } = setup();
    graph.mockResolvedValueOnce(data(row, row)).mockResolvedValueOnce(data(row));
    await expect(savePersonal(settings, actor, record, record.value, check, access)).rejects.toThrow(
      'listConflict',
    );
    await expect(
      savePersonal(
        settings,
        actor,
        record,
        record.value,
        async () => {
          throw new AddinError('changed');
        },
        access,
      ),
    ).rejects.toThrow('changed');
    expect(graph.mock.calls.every(([, options]) => options?.method === 'GET')).toBe(true);
  });
  it('creates a personal row only under the verified user, then checks the saved row', async () => {
    const { graph, access } = setup();
    graph
      .mockResolvedValueOnce(data())
      .mockResolvedValueOnce(status(201))
      .mockResolvedValueOnce(data(row));
    const updated = await savePersonal(settings, actor, empty, record.value, check, access);
    expect(updated).toEqual(record);
    expect(check).toHaveBeenCalledTimes(2);
    const [url, options] = graph.mock.calls[1]!;
    expect(url).toBe(personalPath);
    expect(options!.method).toBe('POST');
    expect(JSON.parse(String(options!.body))).toEqual({
      fields: {
        Title: 'Mijn handtekening',
        SignatureOwner: actor.id,
        PersonalNote: fields.PersonalNote,
        Audience: 'Intern',
        AbsenceStart: '',
        AbsenceEnd: '',
        AbsenceText: '',
        BookingUrl: '',
        WorkHours: '',
      },
    });
  });
  it('patches approved fields with a server ETag and surfaces a concurrent save without retry', async () => {
    const { graph, access } = setup();
    graph.mockResolvedValueOnce(data(row)).mockResolvedValueOnce(status(412));
    await expect(
      savePersonal(
        { ...settings, PERSONAL_FEATURES: ['hours'] },
        actor,
        record,
        { ...record.value, hours: 'Voormiddag' },
        check,
        access,
      ),
    ).rejects.toThrow('listConflict');
    expect(graph).toHaveBeenCalledTimes(2);
    const [url, options] = graph.mock.calls[1]!;
    expect(url).toBe(personalPath + '/8/fields');
    expect(options).toMatchObject({ method: 'PATCH', headers: { 'If-Match': '"v1"' } });
    expect(JSON.parse(String(options!.body))).toEqual({ Audience: 'Intern', WorkHours: 'Voormiddag' });
  });
  it('never retries an uncertain write after a network error or a failed confirmation', async () => {
    const { graph, access } = setup();
    graph.mockResolvedValueOnce(data(row)).mockRejectedValueOnce(new Error('private'));
    await expect(savePersonal(settings, actor, record, record.value, check, access)).rejects.toThrow(
      'listSave',
    );
    expect(graph).toHaveBeenCalledTimes(2);
    graph
      .mockResolvedValueOnce(data(row))
      .mockResolvedValueOnce(status(200))
      .mockResolvedValueOnce(data(row));
    await expect(
      savePersonal(settings, actor, record, { ...record.value, note: 'Changed' }, check, access),
    ).rejects.toThrow('listSave');
    expect(graph).toHaveBeenCalledTimes(5);
  });
});

describe('campaign reads', () => {
  const ready = {
    id: '2',
    fields: { Title: 'Week', Audience: 'Beide', Enabled: true, Greeting: 'Een fijne week.' },
  };
  const onlyCampaigns = { ...settings, PERSONAL_FEATURES: [] };
  it('preserves valid campaigns while dropping invalid rows and disabled entries', async () => {
    const { graph, access } = setup();
    graph.mockResolvedValueOnce(
      data(
        ready,
        { id: '6', fields: { Enabled: false } },
        { id: '3', fields: { ...ready.fields, LinkUrl: 'https://outside.test/' } },
      ),
    );
    const result = await loadLists(onlyCampaigns, actor, undefined, access);
    expect(result.campaigns.map((c) => c.id)).toEqual([2]);
    expect(result.issues).toEqual({ campaign: 'campaignData' });
  });
  it('continues a paged result only on the configured list and keeps the token opaque', async () => {
    const { graph, access } = setup();
    const next =
      campaignPath.replaceAll(',', '%2C') + '?%24skiptoken=Paged%3DTRUE%26p_ID%3D6&%24expand=other';
    graph
      .mockResolvedValueOnce(Response.json({ value: [], '@odata.nextLink': next }))
      .mockResolvedValueOnce(data(ready));
    const result = await loadLists(onlyCampaigns, actor, undefined, access);
    expect(result.campaigns.map((c) => c.id)).toEqual([2]);
    const url = new URL(String(graph.mock.calls[1]![0]));
    expect(url.searchParams.get('$skiptoken')).toBe('Paged=TRUE&p_ID=6');
    expect(url.searchParams.get('$expand')).not.toContain('other');
    expect(url.href.startsWith(campaignPath + '?')).toBe(true);
  });
  it.each([
    'https://outside.test/?$skiptoken=123',
    sharedPath + '?$skiptoken=abc',
    campaignPath + '?token=bad',
  ])('will not follow an unverified next page', async (next) => {
    const { graph, access } = setup();
    graph.mockResolvedValueOnce(Response.json({ value: [ready], '@odata.nextLink': next }));
    const result = await loadLists(onlyCampaigns, actor, undefined, access);
    expect(result.campaigns).toEqual([]);
    expect(result.issues).toEqual({ campaign: 'campaignData' });
    expect(graph).toHaveBeenCalledTimes(1);
  });
});
