import type { Configuration } from '../config.ts';
import { AddinError } from './errors.ts';
import { smtp, type Variant } from './identity.ts';
import { clean, normalize, type Profile } from './profile.ts';

export type Fields = Record<string, unknown>;
export type Audience = 'Intern' | 'Extern' | 'Beide';
export interface Preferences {
  audience: Audience;
  hours: string;
  absenceStart: string;
  absenceEnd: string;
  absenceText: string;
  bookings: string;
  note: string;
}
export interface Campaign {
  id: number;
  name: string;
  priority: number;
  start: string;
  end: string;
  audience: Audience;
  greeting: string;
  banner: string;
  alt: string;
  link: string;
  label: string;
}
export interface Additions {
  lines: string[];
  bookings: string;
  campaign?: Campaign;
}

export const personalColumns = [
  'SignatureOwner',
  'Audience',
  'WorkHours',
  'AbsenceStart',
  'AbsenceEnd',
  'AbsenceText',
  'BookingUrl',
  'PersonalNote',
];
export const sharedColumns = [
  'Title',
  'Enabled',
  'MailboxAddress',
  'JobTitle',
  'OfficeLocation',
  'StreetAddress',
  'PostalCode',
  'City',
  'BusinessPhones',
  'MobilePhone',
];
export const campaignColumns = [
  'Title',
  'Enabled',
  'StartDate',
  'EndDate',
  'Priority',
  'Audience',
  'Greeting',
  'BannerUrl',
  'BannerAlt',
  'LinkUrl',
  'LinkLabel',
];

function unsafeCharacters(value: string): boolean {
  for (let i = 0; i < value.length; i++) {
    const code = value.charCodeAt(i);
    if (
      code < 32 ||
      (code >= 127 && code <= 159) ||
      (code >= 0x202a && code <= 0x202e) ||
      (code >= 0x2066 && code <= 0x2069)
    )
      return true;
  }
  return false;
}

function field(fields: Fields, key: string, max = 255): string {
  const value = fields[key];
  if (value == null) return '';
  if (
    typeof value !== 'string' ||
    value.length > max ||
    unsafeCharacters(value.replace(/[\r\n\t]/g, ''))
  )
    throw new AddinError('badText');
  return clean(value);
}

function text(fields: Fields, key: string, max: number): string {
  const value = field(fields, key, max);
  if (/[<>]|(?:https?:\/\/|www\.|mailto:|javascript:|data:)/i.test(value))
    throw new AddinError('badText');
  return value;
}

function visibility(value: unknown): Audience {
  if (value === 'Intern' || value === 'Extern' || value === 'Beide') return value;
  throw new AddinError('badSettings');
}
function includes(audience: Audience, variant: Variant): boolean {
  return audience === 'Beide' || audience === (variant === 'internal' ? 'Intern' : 'Extern');
}

// Restrict every URL even when someone edits a list directly. Event runtimes
// need no DOM or browser URL constructor for validation.
function allowedLink(
  value: unknown,
  settings: Configuration,
  kind: 'booking' | 'banner' | 'link',
): string {
  if (value == null || value === '') return '';
  const invalid = () => new AddinError(kind === 'booking' ? 'badBooking' : 'campaignData');
  if (typeof value !== 'string' || value.length > 2048) throw invalid();
  const url = value.trim();
  if (!url) return '';
  const parts = /^https:\/\/([a-z0-9.-]+)(\/[^\s<>"\\]*)?$/i.exec(url);
  if (!parts?.[1] || unsafeCharacters(url) || /%(?:0[ad]|00|5c)/i.test(url)) throw invalid();
  const host = parts[1].toLowerCase();
  const path = parts[2] ?? '';
  const pathname = path.split(/[?#]/, 1)[0] ?? '';
  if (/\/(?:\.|%2e){1,2}(?:\/|$)|%2f/i.test(pathname)) throw invalid();
  if (kind === 'booking') {
    if (!settings.BOOKING_HOSTS.includes(host) || pathname.length < 2) throw invalid();
    if (
      host.startsWith('outlook.') &&
      !/^\/(?:book(?:ings|withme)?\/[^/]+|owa\/calendar\/[^/]+\/bookings(?:\/|$))/i.test(pathname)
    )
      throw invalid();
  } else if (kind === 'banner') {
    if (
      !settings.CAMPAIGN_IMAGE_HOSTS.includes(host) &&
      !url.startsWith(settings.PUBLIC_BASE_URL + 'assets/')
    )
      throw invalid();
    if (!/\.(?:png|jpe?g)$/i.test(path) || /[?#]|\.\.|%2e|%2f/i.test(path)) throw invalid();
  } else if (!settings.CAMPAIGN_LINK_HOSTS.includes(host)) throw invalid();
  return url;
}

function civilDate(value: string): boolean {
  if (!/^20\d\d-\d\d-\d\d$/.test(value)) return false;
  const stamp = Date.parse(value + 'T00:00:00Z');
  return Number.isFinite(stamp) && new Date(stamp).toISOString().slice(0, 10) === value;
}
function civilMinute(value: string): boolean {
  return (
    civilDate(value.slice(0, 10)) &&
    (value.length === 10 || /^T(?:[01]\d|2[0-3]):[0-5]\d$/.test(value.slice(10)))
  );
}
function minute(value: string, end = false): string {
  return value.length === 10 ? value + (end ? 'T23:59' : 'T00:00') : value;
}

// Brussels civil time, independent of the employee's device time zone.
// The current EU daylight-saving rule is also used in JS-only hosts without Intl.
export function brusselsTime(now: Date): string {
  try {
    const parts = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Europe/Brussels',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      hourCycle: 'h23',
    }).formatToParts(now);
    const get = (part: string) => parts.find((p) => p.type === part)?.value ?? '';
    const result =
      get('year') + '-' + get('month') + '-' + get('day') + 'T' + get('hour') + ':' + get('minute');
    if (civilMinute(result)) return result;
  } catch {
    /* The Outlook JavaScript runtime may omit Intl. */
  }
  const lastSunday = (month: number) => {
    const last = new Date(Date.UTC(now.getUTCFullYear(), month + 1, 0, 1));
    return last.getTime() - last.getUTCDay() * 86400000;
  };
  const time = now.getTime();
  return new Date(time + (time >= lastSunday(2) && time < lastSunday(9) ? 2 : 1) * 3600000)
    .toISOString()
    .slice(0, 16);
}

export function preferences(fields: Fields, settings: Configuration): Preferences {
  const enabled = settings.PERSONAL_FEATURES;
  const absence = enabled.includes('absence');
  const start = absence ? field(fields, 'AbsenceStart', 16) : '';
  const end = absence ? field(fields, 'AbsenceEnd', 16) : '';
  const absenceText = absence ? text(fields, 'AbsenceText', 180) : '';
  if (
    (start || end || absenceText) &&
    (!civilMinute(start) || !civilMinute(end) || minute(start) > minute(end, true))
  )
    throw new AddinError('badPeriod');
  return {
    audience: visibility(fields.Audience ?? 'Intern'),
    hours: enabled.includes('hours') ? text(fields, 'WorkHours', 120) : '',
    absenceStart: start,
    absenceEnd: end,
    absenceText,
    bookings: enabled.includes('bookings') ? allowedLink(fields.BookingUrl, settings, 'booking') : '',
    note: enabled.includes('note') ? text(fields, 'PersonalNote', 180) : '',
  };
}

// A PATCH never clears options that an administrator temporarily disabled.
export function preferenceFields(value: Preferences, settings: Configuration): Fields {
  const enabled = settings.PERSONAL_FEATURES;
  return {
    Audience: value.audience,
    ...(enabled.includes('hours') ? { WorkHours: value.hours } : {}),
    ...(enabled.includes('absence')
      ? {
          AbsenceStart: value.absenceStart,
          AbsenceEnd: value.absenceEnd,
          AbsenceText: value.absenceText,
        }
      : {}),
    ...(enabled.includes('bookings') ? { BookingUrl: value.bookings } : {}),
    ...(enabled.includes('note') ? { PersonalNote: value.note } : {}),
  };
}

export function sharedContact(fields: Fields, address: string, settings: Configuration): Profile {
  if (!address || smtp(fields.MailboxAddress) !== address || fields.Enabled !== true)
    throw new AddinError('sharedData');
  const name = field(fields, 'Title') || address;
  const profile = normalize(
    {
      id: address,
      displayName: name,
      jobTitle: field(fields, 'JobTitle'),
      officeLocation: field(fields, 'OfficeLocation', 1024),
      streetAddress: field(fields, 'StreetAddress', 1024),
      postalCode: field(fields, 'PostalCode', 1024),
      city: field(fields, 'City', 1024),
      businessPhones: [field(fields, 'BusinessPhones', 1024)],
      mobilePhone: field(fields, 'MobilePhone', 1024),
    },
    settings.CONTACT_LABELS,
  );
  if (name.toLowerCase() !== address && profile.title.toLowerCase() !== address)
    profile.sharedEmail = address;
  // Team job titles and telephone numbers are optional.
  profile.warnings = profile.warnings.filter((w) => w !== 'missingDetails');
  return profile;
}

export function campaign(id: number, fields: Fields, settings: Configuration): Campaign | undefined {
  if (fields.Enabled !== true) return undefined;
  const start = field(fields, 'StartDate', 10);
  const end = field(fields, 'EndDate', 10);
  const priority = fields.Priority ?? 0;
  if (
    (start && !civilDate(start)) ||
    (end && !civilDate(end)) ||
    (start && end && start > end) ||
    typeof priority !== 'number' ||
    !Number.isInteger(priority) ||
    priority < 0 ||
    priority > 999
  )
    throw new AddinError('campaignData');
  const banner = allowedLink(fields.BannerUrl, settings, 'banner');
  const link = allowedLink(fields.LinkUrl, settings, 'link');
  const greeting = text(fields, 'Greeting', 200);
  const name = field(fields, 'Title');
  if (!name || (!banner && !greeting && !link)) throw new AddinError('campaignData');
  return {
    id,
    name,
    priority,
    start,
    end,
    audience: visibility(fields.Audience),
    greeting,
    banner,
    alt: text(fields, 'BannerAlt', 150) || 'De Oever',
    link,
    label: text(fields, 'LinkLabel', 80) || 'Meer informatie',
  };
}

function displayDate(value: string): string {
  const date = value.slice(0, 10).split('-').reverse().join('/');
  return date + (value.length > 10 ? ' om ' + value.slice(11) + ' uur' : '');
}

export function additions(
  personal: Preferences | undefined,
  campaigns: readonly Campaign[],
  variant: Variant,
  now = new Date(),
): Additions {
  const current = brusselsTime(now);
  const today = current.slice(0, 10);
  const result: Additions = { lines: [], bookings: '' };
  if (personal && includes(personal.audience, variant)) {
    if (personal.hours) result.lines.push(personal.hours);
    if (
      personal.absenceStart &&
      current >= minute(personal.absenceStart) &&
      current <= minute(personal.absenceEnd, true)
    ) {
      result.lines.push(
        personal.absenceText ||
          'Ik ben afwezig van ' +
            displayDate(personal.absenceStart) +
            ' tot en met ' +
            displayDate(personal.absenceEnd) +
            '.',
      );
    }
    if (personal.note) result.lines.push(personal.note);
    result.bookings = personal.bookings;
  }
  const selected = campaigns
    .filter(
      (c) =>
        includes(c.audience, variant) && (!c.start || c.start <= today) && (!c.end || c.end >= today),
    )
    .sort(
      (a, b) =>
        b.priority - a.priority || (a.start === b.start ? a.id - b.id : a.start > b.start ? -1 : 1),
    )[0];
  if (selected) result.campaign = selected;
  return result;
}
