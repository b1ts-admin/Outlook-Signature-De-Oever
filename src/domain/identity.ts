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

// A promoted mailbox can expose the shared address as both Outlook userProfile and From.
// Only a positive Office shared-owner result may select this second case.
export type ProfileTarget = string | { readonly sharedMailbox: string };

export interface Sender {
  readonly mailbox: string;
  readonly address: string;
  readonly displayName: string;
  readonly kind: 'personal' | 'shared' | 'other';
}

export function identifySender(
  outlookAddress: string,
  from: Recipient & { displayName?: string },
  sharedOwner: string,
  domains: readonly string[],
): Sender {
  const mailbox = smtp(outlookAddress);
  const address = smtp(from?.emailAddress);
  if (!mailbox || !address) throw new AddinError('sender');
  // In the same window a shared From can be the only indication. In a separate
  // window Outlook can instead expose the shared mailbox as userProfile.
  const confirmed = smtp(sharedOwner) === address;
  const internal = audience([{ emailAddress: address }], domains) === 'internal';
  const kind = confirmed ? 'shared' : address === mailbox ? 'personal' : internal ? 'shared' : 'other';
  return { mailbox, address, displayName: clean(from?.displayName), kind };
}

export function profileTarget(sender: Sender): ProfileTarget {
  if (sender.kind === 'other') throw new AddinError('shared');
  if (sender.kind === 'shared' && sender.mailbox === sender.address) {
    return { sharedMailbox: sender.address };
  }
  return sender.mailbox;
}

export function sameSender(a: Sender, b: Sender): boolean {
  return (
    a.mailbox === b.mailbox &&
    a.address === b.address &&
    a.kind === b.kind &&
    (a.kind !== 'shared' || a.displayName === b.displayName)
  );
}

export function verifyMailbox(profile: GraphProfile, mailbox: ProfileTarget): void {
  const addresses = [smtp(profile.mail), smtp(profile.userPrincipalName)].filter(Boolean);
  if (typeof mailbox !== 'string') {
    const shared = smtp(mailbox.sharedMailbox);
    // The tenant and the authenticated employee's object ID are verified against /me
    // by the authentication layer. The shared mailbox itself must never be that employee.
    if (!shared || !addresses.length || addresses.includes(shared)) throw new AddinError('identity');
    return;
  }
  if (!smtp(mailbox) || !addresses.includes(smtp(mailbox))) {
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
