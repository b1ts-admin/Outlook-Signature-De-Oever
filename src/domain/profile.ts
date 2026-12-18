import { AddinError } from './errors.ts';

type Field = string | null | undefined;
export interface GraphProfile {
  id: string;
  givenName?: Field;
  surname?: Field;
  displayName?: Field;
  jobTitle?: Field;
  mail?: Field;
  userPrincipalName?: Field;
  officeLocation?: Field;
  streetAddress?: Field;
  postalCode?: Field;
  city?: Field;
  businessPhones?: readonly Field[] | null | undefined;
  mobilePhone?: Field;
}

export type Warning = 'lengths' | 'unassigned' | 'unknownLabel' | 'conflict' | 'missingDetails';
export const warnings: Record<Warning, string> = {
  lengths:
    'Het aantal locaties, adresregels en nummers verschilt. Controleer de volgorde in het voorbeeld.',
  unassigned: 'We tonen gegevens zonder duidelijke locatie apart. Controleer de losse regels.',
  unknownLabel:
    'Een telefoonnummer heeft een onbekend label. We tonen het apart zoals het in je profiel staat.',
  conflict: 'Hetzelfde nummer staat bij verschillende locaties. We tonen het één keer, zonder locatie.',
  missingDetails: 'Sommige contactgegevens ontbreken. Kijk na of je profiel volledig is.',
};

export interface Location {
  address: string;
  telephone?: string;
  mobile?: string;
}
export interface Contact {
  label: string;
  number: string;
}
export interface Profile {
  name: string;
  title: string;
  sharedEmail?: string;
  locations: Location[];
  otherAddresses: string[];
  otherPhones: Contact[];
  namedContacts: Contact[];
  warnings: Warning[];
}

export function clean(value: Field): string {
  if (typeof value !== 'string') return '';
  const text = value.replace(/[\r\n\t]+/g, ' ').trim();
  return /^(null|undefined|NaN)$/i.test(text) ? '' : text;
}

/** Never compact a delimited field. Empty positions carry information. */
export function segments(value: Field): string[] {
  return typeof value === 'string' && value.trim() ? value.split('|').map(clean) : [];
}

function landlines(values: GraphProfile['businessPhones']): string[] {
  // A missing array element is also an intentional gap.
  const result: string[] = [];
  for (const value of values ?? []) {
    const slots = segments(value);
    result.push(...(slots.length ? slots : ['']));
  }
  return result;
}

/** Canonicalize Belgian trunk/international prefixes only for comparison. */
export function phoneKey(number: string): string {
  const compact = number.toLowerCase().replace(/[\s()./-]/g, '');
  return compact.replace(/^(?:\+|00)320?(?=\d{8,9}$)/, '0');
}

interface Candidate extends Contact {
  index: number | undefined;
  kind: 'telephone' | 'mobile' | 'named' | 'unknown';
}

function formatAddress(i: number, columns: string[][]): string {
  const [office, street, postal, city] = columns.map((c) => c[i] ?? '');
  return [office, street, [postal, city].filter(Boolean).join(' ')].filter(Boolean).join(', ');
}

export function normalize(raw: GraphProfile, labels: Readonly<Record<string, string>>): Profile {
  const name =
    [clean(raw.givenName), clean(raw.surname)].filter(Boolean).join(' ') || clean(raw.displayName);
  if (!name) throw new AddinError('missingName');

  const issues = new Set<Warning>();
  const addressFields = [raw.officeLocation, raw.streetAddress, raw.postalCode, raw.city];
  const columns = addressFields.map(segments);
  const business = landlines(raw.businessPhones);
  const mobiles = segments(raw.mobilePhone);
  const count = columns[0]?.some(Boolean)
    ? columns[0].length
    : Math.max(...columns.map((c) => c.length));
  const lengths = [...columns, business, mobiles].map((c) => c.length).filter(Boolean);
  if (new Set(lengths).size > 1) issues.add('lengths');

  // Never attach a short, unpadded column to the first of several sites.
  const aligned = columns.map((c) => (c.length === count ? c : []));
  const locations: Location[] = Array.from({ length: count }, (_, i) => ({
    address: formatAddress(i, aligned),
  }));
  const otherAddresses: string[] = [];
  for (const width of new Set(columns.map((c) => c.length))) {
    if (!width || width === count) continue;
    const unaligned = columns.map((c) => (c.length === width ? c : []));
    for (let i = 0; i < width; ++i) {
      const row = formatAddress(i, unaligned);
      if (row) otherAddresses.push(row);
    }
  }
  if (otherAddresses.length) issues.add('unassigned');

  function position(i: number, width: number): number | undefined {
    if (width < count || !locations[i]?.address) {
      if (count) issues.add('unassigned');
      return undefined;
    }
    return i;
  }

  const candidates: Candidate[] = [];
  for (const [i, number] of business.entries()) {
    if (number)
      candidates.push({ number, kind: 'telephone', label: 'T', index: position(i, business.length) });
  }
  for (const [i, text] of mobiles.entries()) {
    if (!text) continue;
    const prefix = /^([A-Za-z][A-Za-z0-9_-]*)\s*:\s*(.*)$/.exec(text);
    if (prefix?.[1]) {
      const key = prefix[1];
      const number = clean(prefix[2]);
      if (!number) continue;
      const label = Object.prototype.hasOwnProperty.call(labels, key) ? labels[key] : undefined;
      if (!label) issues.add('unknownLabel');
      candidates.push({
        label: label ?? key,
        number,
        kind: label ? 'named' : 'unknown',
        index: undefined,
      });
    } else {
      candidates.push({ number: text, kind: 'mobile', label: 'M', index: position(i, mobiles.length) });
    }
  }

  // Group before assigning. A named contact has priority over an unlabelled duplicate.
  const byNumber = new Map<string, Candidate[]>();
  for (const candidate of candidates) {
    const key = phoneKey(candidate.number);
    if (!key) continue;
    const group = byNumber.get(key) ?? [];
    group.push(candidate);
    byNumber.set(key, group);
  }
  const otherPhones: Contact[] = [];
  const namedContacts: Contact[] = [];
  for (const group of byNumber.values()) {
    const chosen =
      group.find((p) => p.kind === 'named') ?? group.find((p) => p.kind === 'unknown') ?? group[0];
    if (!chosen) continue;
    const { label, number, kind, index } = chosen;
    if (kind === 'named' || kind === 'unknown') {
      namedContacts.push({ label, number });
      continue;
    }
    const conflict = new Set(group.map((p) => p.index).filter((n) => n !== undefined)).size > 1;
    if (conflict) issues.add('conflict');
    const site = !conflict && index !== undefined ? locations[index] : undefined;
    if (site) site[kind] = number;
    else otherPhones.push({ label, number });
  }
  if (!clean(raw.jobTitle) || !columns.some((col) => col.some(Boolean)) || !byNumber.size)
    issues.add('missingDetails');
  return {
    name,
    title: clean(raw.jobTitle),
    locations: locations.filter((row) => row.address),
    otherAddresses,
    otherPhones,
    namedContacts,
    warnings: [...issues],
  };
}
