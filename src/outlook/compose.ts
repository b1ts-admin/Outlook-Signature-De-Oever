import { config } from '../config.ts';
import { additions } from '../domain/customization.ts';
import { AddinError } from '../domain/errors.ts';
import {
  profileTarget,
  verifyMailbox,
  type ProfileTarget,
  type Sender,
  type Variant,
} from '../domain/identity.ts';
import { clean, normalize, type GraphProfile, type Profile } from '../domain/profile.ts';
import { signature } from '../domain/signature.ts';
import type { Format } from '../domain/validation.ts';
import { loadLists, type ListData } from '../sharepoint/data.ts';
import { employee, type Access, type Employee } from '../sharepoint/session.ts';
import { insertAppointment } from './calendar.ts';
import {
  composeItem,
  currentSender,
  format,
  insert,
  isAppointment,
  notify,
  recipients,
  remember,
  requireCurrent,
  stamp,
  type ComposeItem,
} from './item.ts';

export type Signer = 'personal' | 'shared';
export interface Prepared {
  item: ComposeItem;
  sender: Sender;
  employee: Employee;
  lists: ListData;
  personal: Profile | undefined;
  shared: Profile | undefined;
  suggested: Variant;
  format: Format;
  loaded: number;
}

export type Reader = (mailbox: ProfileTarget) => Promise<GraphProfile>;

// Construct an independent signature from the current Outlook sender, with
// no employee role, telephone numbers, locations or other directory attributes.
function sharedProfile(sender: Sender, raw: GraphProfile): Profile {
  const name = sender.displayName;
  const employee = [clean(raw.givenName), clean(raw.surname)].filter(Boolean).join(' ');
  // A delegate's name or email may be included in an "on behalf of" label.
  const usableName =
    name &&
    !name.includes('@') &&
    ![clean(raw.displayName), employee].some(
      (value) => value && name.toLowerCase().includes(value.toLowerCase()),
    );
  return {
    name: usableName ? name : sender.address,
    title: usableName ? sender.address : '',
    locations: [],
    otherAddresses: [],
    otherPhones: [],
    namedContacts: [],
    warnings: [],
  };
}

export async function prepare(
  item: ComposeItem,
  read: Reader,
  source: 'event' | 'pane' = 'event',
  access: Access = {},
): Promise<Prepared> {
  const sender = await currentSender(item);
  if (source === 'event' && (sender.kind !== 'personal' || isAppointment(item)))
    throw new AddinError('shared');
  const target = profileTarget(sender);
  const raw = await read(target);
  verifyMailbox(raw, target);
  const shared = sender.kind === 'shared' ? sharedProfile(sender, raw) : undefined;
  let personal: Profile | undefined;
  try {
    personal = normalize(raw, config.CONTACT_LABELS);
  } catch (error) {
    if (!shared || !(error instanceof AddinError) || error.code !== 'missingName') throw error;
  }
  const actor = employee(raw);
  if (config.SHAREPOINT) await requireCurrent(item, sender, actor.id);
  const [suggested, type, lists] = await Promise.all([
    recipients(item),
    format(item),
    loadLists(config, actor, shared ? sender.address : undefined, access),
  ]);
  await requireCurrent(item, sender, raw.id);
  return {
    item,
    sender,
    employee: actor,
    lists,
    personal,
    shared: lists.shared ?? shared,
    suggested,
    format: type,
    loaded: Date.now(),
  };
}

export function selectedProfile(prepared: Prepared, signer: Signer): Profile {
  const profile = prepared[signer];
  if (!profile) throw new AddinError(signer === 'personal' ? 'missingName' : 'changed');
  return profile;
}

export function signatureFor(
  prepared: Prepared,
  signer: Signer,
  variant: Variant,
  recipientGroup = prepared.suggested,
) {
  // Only an explicit personal selection can carry an employee's absence or booking link.
  // The layout selector cannot override the actual audience of an addition.
  const options = additions(
    signer === 'personal' && prepared.lists.personal?.review !== 'audience'
      ? prepared.lists.personal?.value
      : undefined,
    prepared.lists.campaigns,
    recipientGroup,
  );
  return signature(selectedProfile(prepared, signer), variant, config, options);
}

export async function apply(
  prepared: Prepared,
  choice: Variant | 'auto',
  active: () => boolean,
  manualSigner?: Signer,
): Promise<Variant> {
  const { item, sender } = prepared;
  if (!active() || composeItem() !== item) throw new AddinError('changed');
  if (!manualSigner && (isAppointment(item) || sender.kind !== 'personal'))
    throw new AddinError('shared');
  const [current, type] = await Promise.all([recipients(item), format(item)]);
  const variant = choice === 'auto' ? current : choice;
  const rendered = signatureFor(prepared, manualSigner ?? 'personal', variant, current);
  const beforeWrite = async () => {
    if (!active()) throw new AddinError('changed');
    await requireCurrent(item, sender, prepared.employee.id);
    if (config.SHAREPOINT && (await recipients(item)) !== current) throw new AddinError('changed');
    if (!active()) throw new AddinError('changed');
  };
  if (isAppointment(item)) {
    const names = [prepared.personal?.name, prepared.shared?.name].filter((n): n is string => !!n);
    await insertAppointment(item, rendered, type, names, beforeWrite);
  } else {
    await beforeWrite();
    await insert(item, rendered, type);
    const prefix = prepared.shared ? 'shared/' : '';
    const incomplete = Object.keys(prepared.lists.issues).length > 0;
    if (active())
      await Promise.all([
        // A manual layout override must never mask a later audience change.
        remember(item, prefix + stamp(config.SHAREPOINT ? current : variant, type)),
        notify(item, incomplete ? 'settingsCheck' : undefined),
      ]);
  }
  prepared.format = type;
  prepared.suggested = current;
  return variant;
}
