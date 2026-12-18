import { getProfile, naaSupported } from '../auth/naa.ts';
import { dialogSupported, signInDialog, silentSpa } from '../auth/fallback.ts';
import { config } from '../config.ts';
import { AddinError, codeOf, messages, type Problem } from '../domain/errors.ts';
import { sameSender, type ProfileTarget, type Variant } from '../domain/identity.ts';
import { warnings } from '../domain/profile.ts';
import { signature } from '../domain/signature.ts';
import { within } from '../domain/time.ts';
import { apply, prepare, selectedProfile, type Prepared, type Signer } from '../outlook/compose.ts';
import { composeItem, currentSender, isAppointment, recipients } from '../outlook/item.ts';

const element = (id: string) => document.getElementById(id)!;
const choices = document.querySelectorAll<HTMLButtonElement>('[data-choice]');
const signers = document.querySelectorAll<HTMLButtonElement>('[data-signer]');
const buttons = document.querySelectorAll<HTMLButtonElement>('button');

let selected: Variant | 'auto' = 'auto';
let signer: Signer = 'personal';
let prepared: Prepared | undefined;
let fallback = false;
let busy = false;
let revision = 0;
const labels: Record<Variant, string> = { internal: 'Intern', external: 'Extern' };

function state(text: string, tone: 'loading' | 'success' | 'info' | 'error'): void {
  element('state').hidden = !text;
  element('state').dataset.tone = tone;
  element('status').textContent = text;
}

function lock(value: boolean): void {
  busy = value;
  for (const button of buttons) button.disabled = value;
  element('editor').setAttribute('aria-busy', String(value));
}

function reset(): void {
  prepared = undefined;
  element('preview').replaceChildren();
  element('shared-name').textContent = '';
  element('personal-name').textContent = '';
  for (const id of ['editor', 'refresh', 'connect', 'retry']) element(id).hidden = true;
}

function issue(code: Problem): void {
  reset();
  state(messages[code], 'error');
  element('connect').hidden = !['auth', 'tenant', 'identity', 'cancelled'].includes(code);
  element('retry').hidden = ['setup', 'unsupported'].includes(code);
}

function display(): void {
  if (!prepared) return;
  const { suggested, format, item, shared, personal, sender } = prepared;
  const calendar = isAppointment(item);
  const profile = selectedProfile(prepared, signer);
  element('signers').hidden = !shared;
  element('calendar-tip').hidden = !calendar;
  element('personal-warning').hidden = !shared || signer !== 'personal';
  if (shared) {
    element('shared-name').textContent = sender.address;
    element('personal-name').textContent = personal?.name ?? '';
    for (const button of signers) {
      button.hidden = button.dataset.signer === 'personal' && !personal;
      button.setAttribute('aria-pressed', String(button.dataset.signer === signer));
    }
  }
  const variant = selected === 'auto' ? suggested : selected;
  const output = signature(profile, variant, config);
  for (const button of choices)
    button.setAttribute('aria-pressed', String(selected === button.dataset.choice));
  element('advice').textContent = calendar
    ? 'De voorgestelde versie is ‘' +
      labels[suggested] +
      '’. We houden rekening met alle verplichte en optionele deelnemers.'
    : selected !== 'auto'
      ? `Je kiest zelf een versie. Outlook stelt ‘${labels[suggested]}’ voor op basis van de ontvangers.`
      : suggested === 'internal'
        ? 'Je mailt alleen naar collega’s. De korte versie volstaat.'
        : 'De volledige versie geldt voor externe of nog onbekende ontvangers en voor verzendlijsten.';
  element('variant').textContent = labels[variant] + (format === 'text' ? ' · Platte tekst' : '');
  const list = element('warnings');
  list.replaceChildren();
  for (const type of profile.warnings) {
    const row = document.createElement('li');
    row.textContent = warnings[type];
    list.append(row);
  }
  if (!personal) {
    const row = document.createElement('li');
    row.textContent = messages.missingName;
    list.append(row);
  }
  element('issues').hidden = !list.childElementCount;
  const preview = element('preview');
  preview.classList.toggle('plain', format === 'text');
  if (format === 'text') preview.textContent = output.text;
  else {
    // All employee values were HTML-escaped by the same renderer used for insertion.
    preview.innerHTML = output.html;
    for (const link of preview.querySelectorAll('a')) {
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
    }
  }
  preview.scrollTop = 0;
  element('editor').hidden = false;
  element('refresh').hidden = false;
}

async function load(interact = false, refresh = false): Promise<void> {
  if (busy) return;
  lock(true);
  const previous = prepared;
  reset();
  const ticket = ++revision;
  state(interact ? 'Meld je aan met je werkaccount…' : 'We halen je werkprofiel op…', 'loading');
  try {
    const item = composeItem();
    const read = async (mailbox: ProfileTarget) => {
      if (!fallback && naaSupported()) {
        try {
          return await getProfile(mailbox, { interact, refresh });
        } catch (error) {
          if (codeOf(error) !== 'unsupported') throw error;
          fallback = true;
        }
      }
      fallback = true;
      return interact ? signInDialog(mailbox) : silentSpa(mailbox);
    };
    const next = await within(prepare(item, read, 'pane'), interact ? 195_000 : 22_000);
    if (ticket !== revision) return;
    const same = previous && sameContext(previous, next);
    if (!same || !next[signer]) {
      signer = next.shared ? 'shared' : 'personal';
      selected = 'auto';
    }
    prepared = next;
    display();
    if (previous && !same)
      state(
        'Het postvak of de organisator is gewijzigd. Controleer je keuze voor je de handtekening invoegt.',
        'info',
      );
    else if (fallback)
      state(
        'Je profiel is geladen. Voeg je handtekening in dit venster in. Automatisch aanmelden is hier niet beschikbaar.',
        'info',
      );
    else if (refresh) state('Je werkprofiel is vernieuwd.', 'success');
    else state('', 'info');
  } catch (error) {
    if (ticket === revision) issue(codeOf(error));
  } finally {
    lock(false);
  }
}

function sameContext(a: Prepared, b: Prepared): boolean {
  return a.item === b.item && a.employeeId === b.employeeId && sameSender(a.sender, b.sender);
}

async function insertSelected(): Promise<void> {
  if (!prepared || busy) return;
  if (Date.now() - prepared.loaded >= config.PROFILE_CACHE_DURATION * 1000 && !fallback) {
    const previous = prepared;
    const requested = signer;
    await load(false, true);
    if (!prepared || busy || !sameContext(previous, prepared) || requested !== signer) return;
  }
  const ticket = ++revision;
  lock(true);
  state('We voegen je handtekening in…', 'loading');
  try {
    const applied = await within(
      apply(prepared, selected, () => ticket === revision && busy, signer),
      15_000,
    );
    display();
    state(`Je handtekening is ingevoegd (${labels[applied].toLowerCase()}).`, 'success');
  } catch (error) {
    const code = codeOf(error);
    if (code === 'calendarSelection' || code === 'calendarDuplicate') state(messages[code], 'error');
    else if (code === 'changed') {
      lock(false);
      await load();
      if (prepared)
        state(
          'Het item is gewijzigd. Controleer het voorbeeld en klik opnieuw op Handtekening invoegen.',
          'info',
        );
    } else issue(code);
  } finally {
    lock(false);
  }
}

async function updateContext(attendeesChanged = false): Promise<void> {
  if (!prepared || busy) return;
  const current = prepared;
  const ticket = ++revision;
  try {
    const [sender, variant] = await Promise.all([currentSender(current.item), recipients(current.item)]);
    if (ticket !== revision) return;
    if (composeItem() !== current.item || !sameSender(sender, current.sender)) {
      await load();
      return;
    }
    if (!attendeesChanged && current.suggested === variant) return;
    current.suggested = variant;
    selected = 'auto';
    display();
    state('', 'info');
  } catch (error) {
    if (ticket === revision) issue(codeOf(error));
  }
}

async function start(): Promise<void> {
  if (!config.configured) {
    issue('setup');
    return;
  }
  if (typeof Office === 'undefined') throw new AddinError('unsupported');
  const ready = await within(Office.onReady(), 12_000);
  if (!ready || ready.host !== Office.HostType.Outlook) {
    reset();
    state(
      'Open Handtekeningen in Outlook terwijl je een e-mail, afspraak of uitnodiging opstelt.',
      'info',
    );
    return;
  }
  if (!naaSupported() && !dialogSupported()) throw new AddinError('unsupported');
  const item = composeItem();
  if (Office.EventType.RecipientsChanged && typeof item.addHandlerAsync === 'function') {
    try {
      item.addHandlerAsync(Office.EventType.RecipientsChanged, () => {
        void updateContext(true);
      });
    } catch {
      /* Rechecked during insertion on hosts without this pane event. */
    }
  }
  // Outlook on the web has no task-pane FromChanged event. Recheck on return
  // to the pane as well as immediately before every actual insertion.
  window.addEventListener('focus', () => {
    void updateContext();
  });
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') void updateContext();
  });
  for (const button of signers)
    button.addEventListener('click', () => {
      if (!prepared?.shared || busy) return;
      signer = button.dataset.signer === 'shared' ? 'shared' : 'personal';
      try {
        display();
        state('', 'info');
      } catch (error) {
        issue(codeOf(error));
      }
    });
  for (const button of choices)
    button.addEventListener('click', () => {
      selected = button.dataset.choice as typeof selected;
      try {
        display();
        state('', 'info');
      } catch (error) {
        issue(codeOf(error));
      }
    });
  element('connect').onclick = () => {
    void load(true, true);
  };
  element('refresh').onclick = () => {
    void load(false, true);
  };
  element('retry').onclick = () => {
    void load(false, true);
  };
  element('insert').onclick = () => {
    void insertSelected();
  };
  await load();
}

void start().catch((error) => issue(codeOf(error, 'unsupported')));
