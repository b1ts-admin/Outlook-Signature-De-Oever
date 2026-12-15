import { config } from '../config.ts';
import { AddinError, messages, type Problem } from '../domain/errors.ts';
import { audience, ownSender, type Variant } from '../domain/identity.ts';
import type { Signature } from '../domain/signature.ts';
import { within } from '../domain/time.ts';
import type { Body, Format } from '../domain/validation.ts';

export const paneCommand = 'DeOever.OpenPane';
const noticeKey = 'DeOever.Signature';
const stateKey = 'DeOever.Applied';

type Callback<T> = (result: Office.AsyncResult<T>) => void;

function call<T>(start: (callback: Callback<T>) => void, code: Problem = 'outlook'): Promise<T> {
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

export function message(): Office.MessageCompose {
  const item = Office.context.mailbox?.item;
  if (
    !item ||
    item.itemType !== Office.MailboxEnums.ItemType.Message ||
    typeof item.body?.setSignatureAsync !== 'function' ||
    typeof item.from?.getAsync !== 'function'
  ) {
    throw new AddinError('unsupported');
  }
  return item;
}

export async function sender(item: Office.MessageCompose): Promise<string> {
  const from = await call<Office.EmailAddressDetails>((cb) => item.from.getAsync(cb), 'sender');
  return ownSender(Office.context.mailbox.userProfile?.emailAddress, from?.emailAddress);
}

export async function recipients(item: Office.MessageCompose): Promise<Variant> {
  const [to, cc, bcc] = await Promise.all(
    [item.to, item.cc, item.bcc].map((field) =>
      call<Office.EmailAddressDetails[]>((cb) => field.getAsync(cb)),
    ),
  );
  if (!Array.isArray(to) || !Array.isArray(cc) || !Array.isArray(bcc)) throw new AddinError('outlook');
  return audience([...to, ...cc, ...bcc], config.INTERNAL_EMAIL_DOMAINS);
}

export async function format(item: Office.MessageCompose): Promise<Format> {
  const type = await call<string>((cb) => item.body.getTypeAsync(cb));
  if (type === Office.CoercionType.Html) return 'html';
  if (type === Office.CoercionType.Text) return 'text';
  throw new AddinError('unsupported');
}

function coercion(type: Format) {
  return type === 'html' ? Office.CoercionType.Html : Office.CoercionType.Text;
}

export async function readBody(item: Office.MessageCompose): Promise<Body> {
  const type = await format(item);
  const mode = Office.MailboxEnums.BodyMode?.HostConfig;
  const value = await call<string>((cb) => {
    if (mode === undefined) item.body.getAsync(coercion(type), cb);
    else item.body.getAsync(coercion(type), { bodyMode: mode }, cb);
  });
  if (typeof value !== 'string') throw new AddinError('outlook');
  return { format: type, value };
}

/** This is the only message write. No full-body rewrites and no permanent changes to Outlook settings. */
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

// The session stamp contains only version, variant and format. It never proves a signature is still present.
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
