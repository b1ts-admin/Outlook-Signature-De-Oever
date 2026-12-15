import { config } from '../config.ts';
import { AddinError } from '../domain/errors.ts';
import { verifyMailbox, type Variant } from '../domain/identity.ts';
import { normalize, type GraphProfile, type Profile } from '../domain/profile.ts';
import { signature } from '../domain/signature.ts';
import type { Format } from '../domain/validation.ts';
import { format, insert, message, notify, recipients, remember, sender, stamp } from './item.ts';

export interface Prepared {
  item: Office.MessageCompose;
  mailbox: string;
  profile: Profile;
  suggested: Variant;
  format: Format;
  loaded: number;
}

export type Reader = (mailbox: string) => Promise<GraphProfile>;

export async function prepare(item: Office.MessageCompose, read: Reader): Promise<Prepared> {
  const mailbox = await sender(item);
  const raw = await read(mailbox);
  verifyMailbox(raw, mailbox);
  const profile = normalize(raw, config.CONTACT_LABELS);
  const [suggested, type] = await Promise.all([recipients(item), format(item)]);
  if ((await sender(item)) !== mailbox || message() !== item) throw new AddinError('changed');
  return { item, mailbox, profile, suggested, format: type, loaded: Date.now() };
}

export async function apply(
  prepared: Prepared,
  choice: Variant | 'auto',
  active: () => boolean,
): Promise<Variant> {
  const { item, mailbox, profile } = prepared;
  if (!active() || message() !== item) throw new AddinError('changed');
  // Re-read recipient groups after authentication, including Bcc. From is the final asynchronous check.
  const [current, type] = await Promise.all([recipients(item), format(item)]);
  const variant = choice === 'auto' ? current : choice;
  const rendered = signature(profile, variant, config);
  if ((await sender(item)) !== mailbox || message() !== item || !active())
    throw new AddinError('changed');
  await insert(item, rendered, type);
  if (active()) await Promise.all([remember(item, stamp(variant, type)), notify(item)]);
  return variant;
}
