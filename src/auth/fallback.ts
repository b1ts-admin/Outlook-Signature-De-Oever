import { config } from '../config.ts';
import { AddinError, codeOf } from '../domain/errors.ts';
import { readProfile, verifyMailbox, type ProfileTarget } from '../domain/identity.ts';
import type { GraphProfile } from '../domain/profile.ts';
import { spa } from './browser.ts';
import { fetchProfile, scopes } from './graph.ts';

export function dialogSupported(): boolean {
  try {
    return (
      Office.context.requirements.isSetSupported('DialogOrigin', '1.1') &&
      typeof Office.context.ui.displayDialogAsync === 'function' &&
      !!window.crypto?.subtle
    );
  } catch {
    return false;
  }
}

/** Best effort only. Opening a dialog always requires a separate employee action. */
export async function silentSpa(mailbox: ProfileTarget): Promise<GraphProfile> {
  if (!dialogSupported()) throw new AddinError('unsupported');
  try {
    const client = await spa(false);
    // Do not request a sign-in as a shared mailbox. Entra signs in the employee.
    const grant = await client.ssoSilent({
      scopes,
      ...(typeof mailbox === 'string' ? { loginHint: mailbox } : {}),
    });
    const result = await fetchProfile(grant, config);
    if (!('profile' in result)) throw new AddinError('auth');
    verifyMailbox(result.profile, mailbox);
    return result.profile;
  } catch (error) {
    throw new AddinError(codeOf(error, 'auth'));
  }
}

export function profileFromDialog(
  message: string,
  origin: string | undefined,
  nonce: string,
  mailbox: ProfileTarget,
): GraphProfile {
  if (origin !== new URL(config.PUBLIC_BASE_URL).origin || message.length > 65_536)
    throw new AddinError('auth');
  let envelope: unknown;
  try {
    envelope = JSON.parse(message);
  } catch {
    throw new AddinError('auth');
  }
  if (
    !envelope ||
    typeof envelope !== 'object' ||
    !('nonce' in envelope) ||
    envelope.nonce !== nonce ||
    !('profile' in envelope) ||
    !('tenant' in envelope) ||
    envelope.tenant !== config.ENTRA_TENANT_ID
  ) {
    throw new AddinError('auth');
  }
  const profile = readProfile(envelope.profile);
  verifyMailbox(profile, mailbox);
  return profile;
}

export function signInDialog(mailbox: ProfileTarget): Promise<GraphProfile> {
  if (!dialogSupported()) return Promise.reject(new AddinError('unsupported'));
  const nonce = Array.from(crypto.getRandomValues(new Uint8Array(24)), (n) =>
    n.toString(16).padStart(2, '0'),
  ).join('');
  return new Promise((resolve, reject) => {
    let dialog: Office.Dialog | undefined;
    let done = false;
    const finish = (result: GraphProfile | AddinError) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      try {
        dialog?.close();
      } catch {
        /* It may already be closed. */
      }
      if (result instanceof AddinError) reject(result);
      else resolve(result);
    };
    const timer = setTimeout(() => finish(new AddinError('timeout')), 180_000);
    try {
      Office.context.ui.displayDialogAsync(
        config.PUBLIC_BASE_URL + 'auth.html?request=' + nonce,
        { height: 65, width: 40, displayInIframe: false },
        (result) => {
          if (result.status !== Office.AsyncResultStatus.Succeeded)
            return finish(new AddinError('auth'));
          dialog = result.value;
          if (done) {
            dialog.close();
            return;
          }
          dialog.addEventHandler(Office.EventType.DialogEventReceived, () =>
            finish(new AddinError('cancelled')),
          );
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, (event) => {
            if (!('message' in event)) return finish(new AddinError('auth'));
            try {
              finish(profileFromDialog(event.message, event.origin, nonce, mailbox));
            } catch (error) {
              finish(new AddinError(codeOf(error, 'auth')));
            }
          });
        },
      );
    } catch {
      finish(new AddinError('unsupported'));
    }
  });
}
