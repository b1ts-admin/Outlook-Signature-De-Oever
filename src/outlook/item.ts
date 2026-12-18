import { config } from '../config.ts';
import { AddinError, messages, type Problem } from '../domain/errors.ts';
import {
  audience,
  identifySender,
  ownSender,
  sameSender,
  smtp,
  type Sender,
  type Variant,
} from '../domain/identity.ts';
import type { Signature } from '../domain/signature.ts';
import { within } from '../domain/time.ts';
import type { Body, Format } from '../domain/validation.ts';

export const paneCommand = 'DeOever.OpenPane';
const noticeKey = 'DeOever.Signature';
const stateKey = 'DeOever.Applied';

type Callback<T> = (result: Office.AsyncResult<T>) => void;

export function call<T>(start: (callback: Callback<T>) => void, code: Problem = 'outlook'): Promise<T> {
  const request = new Promise<T>((resolve, reject) => {
    try {
      start((result) => {
        if (result?.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new AddinError(code));
      });
    } catch {
      reject(new AddinError(code));
    }
  });
  return within(request, 4000);
}

export type ComposeItem = Office.MessageCompose | Office.AppointmentCompose;

export function isAppointment(item: ComposeItem): item is Office.AppointmentCompose {
  return item.itemType === Office.MailboxEnums.ItemType.Appointment;
}

export function composeItem(): ComposeItem {
  const item = Office.context.mailbox?.item;
  if (!item) throw new AddinError('missingItem');
  if (
    item.itemType === Office.MailboxEnums.ItemType.Message &&
    typeof item.body?.setSignatureAsync === 'function' &&
    typeof item.from?.getAsync === 'function'
  )
    return item;
  if (
    item.itemType === Office.MailboxEnums.ItemType.Appointment &&
    typeof item.organizer?.getAsync === 'function' &&
    typeof item.body?.prependAsync === 'function'
  )
    return item;
  throw new AddinError('unsupported');
}

export function message(): Office.MessageCompose {
  const item = composeItem();
  if (isAppointment(item)) throw new AddinError('unsupported');
  return item;
}

async function sharedOwner(item: ComposeItem): Promise<string> {
  if (typeof item.getSharedPropertiesAsync !== 'function') return '';
  try {
    // A failed callback is normal in an ordinary draft, and for some same-window
    // shared mailboxes. Never use a token or REST endpoint from shared properties.
    const result = await call<Office.SharedProperties>((cb) => item.getSharedPropertiesAsync(cb));
    // The target may be a mailbox ID. Only accept an SMTP address, and only
    // identify a promoted mailbox when that address also matches From/organizer.
    return smtp(result?.owner) || smtp(result?.targetMailbox);
  } catch {
    return '';
  }
}

export async function currentSender(item: ComposeItem): Promise<Sender> {
  const field = isAppointment(item) ? item.organizer : item.from;
  const [from, owner] = await Promise.all([
    call<Office.EmailAddressDetails>((cb) => field.getAsync(cb), 'sender'),
    sharedOwner(item),
  ]);
  return identifySender(
    Office.context.mailbox.userProfile?.emailAddress,
    from,
    owner,
    config.INTERNAL_EMAIL_DOMAINS,
  );
}

// A separate tab can give us the shared address twice and no employee address.
// Check the employee's Office account if the host exposes it independently.
async function verifyDelegate(expected: Sender, employeeId: string): Promise<void> {
  if (expected.kind !== 'shared' || expected.mailbox !== expected.address) return;
  let account: Office.AuthContext;
  try {
    if (typeof Office.auth?.getAuthContext !== 'function') return;
    account = await within(Office.auth.getAuthContext(), 1500);
  } catch {
    // Older hosts do not implement this optional NAA context API. MSAL tenant,
    // token account and Graph /me ID checks are mandatory in either case.
    return;
  }
  if (account?.tenantId && account.tenantId.toLowerCase() !== config.ENTRA_TENANT_ID.toLowerCase())
    throw new AddinError('tenant');
  const principal = smtp(account?.userPrincipalName);
  if (
    principal &&
    principal !== expected.address &&
    account.userObjectId &&
    account.userObjectId.toLowerCase() !== employeeId.toLowerCase()
  )
    throw new AddinError('identity');
}

export async function requireCurrent(
  item: ComposeItem,
  expected: Sender,
  employeeId: string,
): Promise<void> {
  await verifyDelegate(expected, employeeId);
  if (!sameSender(expected, await currentSender(item)) || composeItem() !== item)
    throw new AddinError('changed');
}

// Automatic email operations can only use the employee's personal identity.
export async function sender(item: Office.MessageCompose): Promise<string> {
  const value = await currentSender(item);
  if (value.kind !== 'personal') throw new AddinError('shared');
  return ownSender(value.mailbox, value.address);
}

export async function recipients(item: ComposeItem): Promise<Variant> {
  const fields = isAppointment(item)
    ? [item.requiredAttendees, item.optionalAttendees]
    : [item.to, item.cc, item.bcc];
  const groups = await Promise.all(
    fields.map((field) => call<Office.EmailAddressDetails[]>((cb) => field.getAsync(cb))),
  );
  if (!groups.every(Array.isArray)) throw new AddinError('outlook');
  return audience(
    groups.reduce<Office.EmailAddressDetails[]>((all, group) => all.concat(group), []),
    config.INTERNAL_EMAIL_DOMAINS,
  );
}

export async function format(item: ComposeItem): Promise<Format> {
  const type = await call<string>((cb) => item.body.getTypeAsync(cb));
  if (type === Office.CoercionType.Html) return 'html';
  if (type === Office.CoercionType.Text) return 'text';
  throw new AddinError('unsupported');
}

export function coercion(type: Format) {
  return type === 'html' ? Office.CoercionType.Html : Office.CoercionType.Text;
}

export async function readBody(item: ComposeItem): Promise<Body> {
  const type = await format(item);
  const mode = isAppointment(item) ? undefined : Office.MailboxEnums.BodyMode?.HostConfig;
  const value = await call<string>((cb) => {
    if (mode === undefined) item.body.getAsync(coercion(type), cb);
    else item.body.getAsync(coercion(type), { bodyMode: mode }, cb);
  });
  if (typeof value !== 'string') throw new AddinError('outlook');
  return { format: type, value };
}

/** This is the only email write. Calendar editors use separate insertion APIs. */
export async function insert(
  item: Office.MessageCompose,
  rendered: Signature,
  type: Format,
): Promise<void> {
  await call<void>((cb) =>
    item.body.setSignatureAsync(
      type === 'html' ? rendered.html : rendered.text,
      { coercionType: coercion(type) },
      cb,
    ),
  );
}

// The session stamp contains version, audience (layout in basic mode), format and a shared-draft flag.
// It never proves a signature is still present.
export function stamp(variant: Variant, type: Format): string {
  return [config.SIGNATURE_TEMPLATE_VERSION, variant, type].join('/');
}

export async function previousStamp(item: Office.MessageCompose): Promise<string | undefined> {
  if (typeof item.sessionData?.getAsync !== 'function') return undefined;
  try {
    return await within(
      call<string>((cb) => item.sessionData.getAsync(stateKey, cb)),
      750,
    );
  } catch {
    return undefined;
  }
}

export async function remember(item: Office.MessageCompose, value: string): Promise<void> {
  if (typeof item.sessionData?.setAsync !== 'function') return;
  await within(
    call<void>((cb) => item.sessionData.setAsync(stateKey, value, cb)),
    750,
  ).catch(() => undefined);
}

export async function notify(item: Office.MessageCompose, code?: Problem): Promise<void> {
  const notices = item.notificationMessages;
  if (!notices) return;
  const operation =
    code === undefined
      ? call<void>((cb) => notices.removeAsync(noticeKey, cb))
      : call<void>((cb) =>
          notices.replaceAsync(
            noticeKey,
            {
              type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
              icon: 'Icon.16',
              message: messages[code].slice(0, 150),
              actions: [
                {
                  actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
                  actionText: 'Handtekeningen openen',
                  commandId: paneCommand,
                  contextData: '{}',
                },
              ],
            },
            cb,
          ),
        );
  await within(operation, 1000).catch(() => undefined);
}
