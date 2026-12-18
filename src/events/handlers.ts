import { getProfile, naaSupported } from '../auth/naa.ts';
import { config } from '../config.ts';
import { AddinError, codeOf, messages, type Problem } from '../domain/errors.ts';
import { validSignature } from '../domain/validation.ts';
import { apply, prepare, signatureFor } from '../outlook/compose.ts';
import {
  currentSender,
  format,
  message,
  notify,
  paneCommand,
  previousStamp,
  readBody,
  recipients,
  sender,
  stamp,
} from '../outlook/item.ts';

export type Trigger = 'new' | 'recipients' | 'from' | 'send';
type Result = Office.SmartAlertsEventCompletedOptions;
const allowed: Result = { allowEvent: true };

function alert(code: Problem): Result {
  const result: Result = { allowEvent: false, errorMessage: messages[code] };
  try {
    if (Office.context.requirements.isSetSupported('Mailbox', '1.14')) {
      result.commandId = paneCommand;
      result.cancelLabel = 'Handtekeningen';
    }
  } catch {
    /* Older clients only receive the message. */
  }
  return result;
}

async function validate(item: Office.MessageCompose): Promise<Result> {
  let mailbox: string;
  try {
    mailbox = await sender(item);
  } catch (error) {
    // A delegate's personal signature policy does not apply to a different From mailbox.
    if (codeOf(error) === 'shared') return allowed;
    throw error;
  }
  if (!naaSupported()) return alert('auth');
  const prepared = await prepare(item, getProfile);
  const [body, variant] = await Promise.all([readBody(item), recipients(item)]);
  const expected = signatureFor(prepared, 'personal', variant, variant);
  if ((await sender(item)) !== mailbox || message() !== item) throw new AddinError('changed');
  if (config.SHAREPOINT && (await recipients(item)) !== variant) throw new AddinError('changed');
  if (validSignature(body, expected)) return allowed;
  return alert(Object.keys(prepared.lists.issues).length ? 'settingsCheck' : 'validation');
}

async function autoApply(
  item: Office.MessageCompose,
  trigger: Trigger,
  active: () => boolean,
): Promise<void> {
  if (trigger === 'recipients') {
    // Recipient edits are frequent. Do not disturb a signature unnecessarily within one audience.
    await sender(item);
    const [last, variant, type] = await Promise.all([
      previousStamp(item),
      recipients(item),
      format(item),
    ]);
    if (last === stamp(variant, type)) return;
  }
  if (!active()) return;
  const prepared = await prepare(item, getProfile, 'event', { active });
  // On an audience change a previous internal-only note must not survive a
  // list outage. Render the available data and surface the incomplete check.
  await apply(prepared, 'auto', active);
}

async function sharedNotice(
  item: Office.MessageCompose,
  trigger: Trigger,
  active: () => boolean,
): Promise<void> {
  // An employee chooses the signer explicitly for each shared draft. No profile
  // request, body read or automatic replacement may follow a shared From change.
  const [context, last] = await Promise.all([currentSender(item), previousStamp(item)]);
  if (!active() || context.kind === 'personal') return;
  if (trigger === 'from' && last) {
    await notify(item, last.startsWith('shared/') ? 'reviewShared' : 'staleShared');
  } else if (context.kind === 'shared' && (trigger === 'new' || trigger === 'from')) {
    await notify(item, 'sharedChoice');
  } else if (trigger === 'recipients' && last?.startsWith('shared/')) {
    const [audience, type] = await Promise.all([recipients(item), format(item)]);
    if (active() && last !== 'shared/' + stamp(audience, type)) await notify(item, 'reviewShared');
  }
}

let generation = 0;

/** Synchronous registration, one completion per activation even on failed host callbacks. */
export function handle(event: Office.MailboxEvent, trigger: Trigger): void {
  const sending = trigger === 'send';
  const sequence = ++generation;
  let completed = false;
  const active = () => !completed && sequence === generation;
  const complete = (result?: Result) => {
    if (completed) return;
    completed = true;
    clearTimeout(watchdog);
    if (sending) event.completed(result ?? alert('outlook'));
    else event.completed();
  };
  const watchdog = setTimeout(
    () => complete(sending ? alert('timeout') : undefined),
    sending ? 8500 : 15_000,
  );
  async function run(): Promise<Result | undefined> {
    if (!config.configured) return sending ? allowed : undefined;
    if (sending) return config.SEND_VALIDATION_ENABLED ? validate(message()) : allowed;
    if (!config.AUTO_SIGNATURE_ENABLED) return undefined;
    const item = message();
    try {
      await autoApply(item, trigger, active);
    } catch (error) {
      const code = codeOf(error);
      if (code === 'shared') {
        await sharedNotice(item, trigger, active);
      } else if (active() && code !== 'changed')
        await notify(item, code === 'unsupported' ? 'auth' : code);
    }
    return undefined;
  }
  void run().then(complete, (error) => complete(sending ? alert(codeOf(error)) : undefined));
}
