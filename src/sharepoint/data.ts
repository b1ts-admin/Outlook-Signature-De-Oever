import type { Configuration } from '../config.ts';
import {
  campaign,
  campaignColumns,
  personalColumns,
  preferences,
  sharedColumns,
  sharedContact,
  type Campaign,
  type Fields,
  type Preferences,
} from '../domain/customization.ts';
import { AddinError, codeOf, type Problem } from '../domain/errors.ts';
import { smtp } from '../domain/identity.ts';
import type { Profile } from '../domain/profile.ts';
import { within } from '../domain/time.ts';
import { openLists, type Access, type Employee, type ListName, type Session } from './session.ts';

export interface PersonalRecord {
  id: string;
  etag: string;
  value: Preferences;
  review?: 'fields' | 'audience';
}
export interface ListData {
  personal?: PersonalRecord;
  shared?: Profile;
  campaigns: Campaign[];
  issues: Partial<Record<ListName | 'connection', Problem>>;
}
export function emptyData(): ListData {
  return { campaigns: [], issues: {} };
}
function object(value: unknown): Fields {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new AddinError('listOffline');
  return value as Fields;
}
function itemId(row: Fields): string {
  const id = row.id;
  if (typeof id !== 'string' || !/^[1-9]\d*$/.test(id)) throw new AddinError('listOffline');
  return id;
}

function query(columns: readonly string[], metadata = 'id'): string {
  return '$select=' + metadata + '&$expand=fields($select=' + columns.join(',') + ')';
}

// Filter on a single, indexed and unique key. Never search by a display name.
// Escape quotes for OData first, then encode the entire filter as one URI component.
async function one(
  session: Session,
  name: 'personal' | 'shared',
  key: string,
): Promise<Fields | undefined> {
  const personal = name === 'personal';
  const filter =
    (personal ? 'fields/SignatureOwner' : 'fields/MailboxAddress') +
    " eq '" +
    key.replace(/'/g, "''") +
    "'";
  const params =
    query(personal ? personalColumns : sharedColumns, personal ? 'id,eTag,createdBy' : 'id') +
    '&$filter=' +
    encodeURIComponent(filter).replace(/'/g, '%27');
  const data = object(await session.read(name, params));
  if (!Array.isArray(data.value) || data.value.length > 1 || data['@odata.nextLink'])
    throw new AddinError('listConflict');
  return data.value.length ? object(data.value[0]) : undefined;
}

export async function readPersonal(
  session: Session,
  actor: Employee,
  settings: Configuration,
): Promise<PersonalRecord> {
  const row = await one(session, 'personal', actor.id);
  if (!row) return { id: '', etag: '', value: preferences({}, settings) };
  const fields = object(row.fields);
  const author = object(object(row.createdBy).user);
  // CreatedBy is server-owned. A mutable list key alone never establishes ownership.
  const authorId = typeof author.id === 'string' ? author.id.toLowerCase() : '';
  const verified =
    authorId && !/^\d+$/.test(authorId)
      ? authorId === actor.id
      : !!smtp(author.email) && actor.addresses.includes(smtp(author.email));
  if (!verified || fields.SignatureOwner !== actor.id) throw new AddinError('listOwner');
  const etag = row.eTag ?? row['@odata.etag'];
  if (typeof etag !== 'string' || !etag || etag === '*' || /[\r\n]/.test(etag))
    throw new AddinError('listConflict');
  const id = itemId(row);
  try {
    return { id, etag, value: preferences(fields, settings) };
  } catch (error) {
    if (!(error instanceof AddinError)) throw error;
    // A changed host allowlist or a manual list edit may invalidate one option.
    // Never return the unsafe value, but let its verified owner repair this row.
    const accepted: Fields = {};
    let review: 'fields' | 'audience' = 'fields';
    for (const group of [
      ['Audience'],
      ['WorkHours'],
      ['BookingUrl'],
      ['PersonalNote'],
      ['AbsenceStart', 'AbsenceEnd', 'AbsenceText'],
    ]) {
      const subset = Object.fromEntries(group.map((key) => [key, fields[key]]));
      try {
        preferences(subset, settings);
        Object.assign(accepted, subset);
      } catch (invalid) {
        if (!(invalid instanceof AddinError)) throw invalid;
        if (group[0] === 'Audience') review = 'audience';
      }
    }
    return { id, etag, review, value: preferences(accepted, settings) };
  }
}

async function readShared(session: Session, address: string, settings: Configuration): Promise<Profile> {
  const sender = smtp(address);
  if (!sender || !settings.INTERNAL_EMAIL_DOMAINS.includes(sender.split('@')[1] ?? ''))
    throw new AddinError('sharedData');
  const row = await one(session, 'shared', sender);
  if (!row) throw new AddinError('sharedData');
  return sharedContact(object(row.fields), sender, settings);
}

async function readCampaigns(session: Session, settings: Configuration, result: ListData) {
  const first = query(campaignColumns);
  let page = first;
  const entries: Campaign[] = [];
  for (let n = 0; n < 10; n++) {
    const data = object(await session.read('campaign', page));
    if (!Array.isArray(data.value)) throw new AddinError('campaignData');
    for (const value of data.value) {
      try {
        const row = object(value);
        const entry = campaign(Number(itemId(row)), object(row.fields), settings);
        if (entry) entries.push(entry);
      } catch {
        result.issues.campaign = 'campaignData';
      }
    }
    const next = data['@odata.nextLink'];
    if (next === undefined || next === null) {
      result.campaigns = entries;
      return;
    }
    // Never follow a server-supplied URL with a bearer token. Rebuild the
    // request against the configured list using only the opaque skip token.
    if (
      typeof next !== 'string' ||
      !next.replace(/%2c/gi, ',').startsWith(session.items('campaign') + '?')
    )
      throw new AddinError('campaignData');
    const token = next.match(/[?&](?:\$|%24)skiptoken=([^&#]+)/i)?.[1];
    if (!token || token.length > 4096) throw new AddinError('campaignData');
    page = first + '&$skiptoken=' + encodeURIComponent(decodeURIComponent(token));
  }
  throw new AddinError('campaignData');
}

function problem(error: unknown, source: ListName | 'connection'): Problem {
  const code = codeOf(error, 'listOffline');
  if (['identity', 'tenant', 'changed'].includes(code)) throw error;
  if (['listAccess', 'auth', 'unsupported'].includes(code)) return 'listAccess';
  if (code === 'listOwner' || code === 'busy') return code;
  if (source === 'personal') return 'personalData';
  if (source === 'campaign') return 'campaignData';
  if (source === 'shared') return 'sharedData';
  return 'listOffline';
}

export async function loadLists(
  settings: Configuration,
  actor: Employee,
  sharedAddress?: string,
  access: Access = {},
): Promise<ListData> {
  const result = emptyData();
  if (!settings.SHAREPOINT) return result;
  let live = true;
  const active = () => live && (!access.active || access.active());
  const run = async () => {
    const session = await openLists(settings, actor, { ...access, active });
    const attempt = async (name: ListName, task: () => Promise<void>) => {
      try {
        await task();
      } catch (error) {
        result.issues[name] = problem(error, name);
      }
    };
    await Promise.all([
      attempt('campaign', () => readCampaigns(session, settings, result)),
      settings.PERSONAL_FEATURES.length
        ? attempt('personal', async () => {
            result.personal = await readPersonal(session, actor, settings);
            if (result.personal.review) result.issues.personal = 'listReview';
          })
        : undefined,
      sharedAddress
        ? attempt('shared', async () => {
            result.shared = await readShared(session, sharedAddress, settings);
          })
        : undefined,
    ]);
    return result;
  };
  try {
    return await within(run(), access.interact ? 180_000 : 5200);
  } catch (error) {
    return { campaigns: [], issues: { connection: problem(error, 'connection') } };
  } finally {
    live = false;
  }
}
