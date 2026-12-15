import { AddinError } from './errors.ts';
import { clean, type GraphProfile } from './profile.ts';

export interface Recipient {
  emailAddress?: string | null;
  recipientType?: string;
}
export type Variant = 'internal' | 'external';

export function smtp(value: unknown): string {
  if (typeof value !== 'string') return '';
  const address = value.trim().toLowerCase();
  return /^[^\s<>@,;:]+@[a-z\d-]+(?:\.[a-z\d-]+)+$/i.test(address) ? address : '';
}

export function audience(recipients: readonly Recipient[], domains: readonly string[]): Variant {
  const internal =
    recipients.length > 0 &&
    recipients.every(({ emailAddress, recipientType }) => {
      if (recipientType === 'distributionList' || recipientType === 'other') return false;
      const domain = smtp(emailAddress).split('@')[1];
      return !!domain && domains.some((d) => d.toLowerCase() === domain);
    });
  return internal ? 'internal' : 'external';
}

export function ownSender(mailbox: string, from: string): string {
  const owner = smtp(mailbox);
  const sender = smtp(from);
  if (!owner || !sender) throw new AddinError('sender');
  if (owner !== sender) throw new AddinError('shared');
  return owner;
}

export function verifyMailbox(profile: GraphProfile, mailbox: string): void {
  if (!smtp(mailbox) || ![smtp(profile.mail), smtp(profile.userPrincipalName)].includes(smtp(mailbox))) {
    throw new AddinError('identity');
  }
}

// Explicit projection also rejects malformed Graph or dialog responses and drops OData metadata.
export function readProfile(data: unknown): GraphProfile {
  if (
    !data ||
    typeof data !== 'object' ||
    !('id' in data) ||
    typeof data.id !== 'string' ||
    !clean(data.id)
  ) {
    throw new AddinError('graph');
  }
  const record = data as Record<string, unknown>;
  const result: GraphProfile = { id: clean(data.id) };
  for (const key of [
    'givenName',
    'surname',
    'displayName',
    'jobTitle',
    'mail',
    'userPrincipalName',
    'officeLocation',
    'streetAddress',
    'postalCode',
    'city',
    'mobilePhone',
  ] as const) {
    const field = record[key];
    if (field != null && typeof field !== 'string') throw new AddinError('graph');
    result[key] = clean(field);
  }
  const phones = record.businessPhones;
  if (
    phones != null &&
    (!Array.isArray(phones) || !phones.every((p) => p == null || typeof p === 'string'))
  ) {
    throw new AddinError('graph');
  }
  result.businessPhones = Array.isArray(phones) ? phones.map(clean) : [];
  return result;
}
