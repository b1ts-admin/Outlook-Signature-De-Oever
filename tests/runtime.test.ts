import { Script } from 'node:vm';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { officeHost } from './office-host.ts';
import { buildFixture, fixture } from './site-fixture.ts';

let runtime: Script;
let connected: Script;
beforeAll(() => {
  buildFixture();
  runtime = new Script(fixture('events.js'));
  buildFixture(true);
  connected = new Script(fixture('events.js', true));
}, 60_000);
afterEach(() => vi.useRealTimers());

function host(useLists = false) {
  const mock = officeHost();
  mock.lists.connected = useLists;
  const environment = {
    Office: mock.office,
    window: {
      crypto: { getRandomValues: crypto.getRandomValues.bind(crypto) },
      nestedAppAuthBridge: mock.bridge,
    },
    setTimeout,
    clearTimeout,
    fetch: mock.mockFetch,
  };
  (useLists ? connected : runtime).runInNewContext(environment, { timeout: 2000 });
  let completions = 0;
  const run = (name: string) =>
    new Promise<Office.SmartAlertsEventCompletedOptions | undefined>((resolve) => {
      mock.handlers[name]!({
        completed: (result) => {
          completions++;
          resolve(result);
        },
      });
    });
  return { ...mock, run, completions: () => completions };
}

describe('self-contained production event artifact and actual MSAL library with simulated host', () => {
  it('loads personal settings and the active campaign silently and rechecks on send', async () => {
    const h = host(true);
    await h.run('onNewMessage');
    expect(h.lists.reads.sort()).toEqual(['campaign', 'personal']);
    expect(h.settings.markup).toContain('Maandag tot donderdag');
    expect(h.settings.markup).toContain('Fijne feestdagen!');
    expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
    h.lists.campaign.Greeting = 'Een ander bericht';
    expect(await h.run('onMessageSend')).toMatchObject({ allowEvent: false });
    expect(h.settings.writes).toBe(1);
    h.settings.bcc = ['outside@external.test'];
    await h.run('onRecipientsChanged');
    expect(h.settings.markup).not.toContain('Maandag tot donderdag');
    expect(h.settings.markup).toContain('Een ander bericht');
    expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
    expect(h.lists.writes).toEqual([]);
    expect(h.calls).not.toContain('GetTokenPopup');
  });
  it('retains the basic personal signature if a separate list sign-in is required', async () => {
    const h = host(true);
    h.lists.prompt = true;
    await h.run('onNewMessage');
    expect(h.settings.markup).toContain('Sam Voorbeeld');
    expect(h.settings.markup).not.toContain('Maandag tot donderdag');
    expect(h.calls).not.toContain('GetTokenPopup');
    expect(h.lists.reads).toEqual([]);
    expect(h.notifications.at(-1)).toMatch(/handtekeninggegevens/);
  });
  it('never accesses mailbox list data from a shared background event', async () => {
    const h = host(true);
    h.openShared(true);
    await h.run('onNewMessage');
    await h.run('onFromChanged');
    expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
    expect(h.calls).toEqual([]);
    expect(h.lists.reads).toEqual([]);
  });
  it('omits all additions whose saved audience is invalid and retains an eligible campaign', async () => {
    const h = host(true);
    h.lists.row!.Audience = 'unexpected';
    await h.run('onNewMessage');
    expect(h.settings.markup).not.toContain('Teamlid in opleiding');
    expect(h.settings.markup).toContain('Fijne feestdagen!');
    expect(h.notifications.at(-1)).toMatch(/handtekeninggegevens/);
  });
  it('removes an internal-only note on an external recipient change even during a list outage', async () => {
    const h = host(true);
    await h.run('onNewMessage');
    expect(h.settings.markup).toContain('Teamlid in opleiding');
    h.lists.deny = true;
    h.settings.bcc = ['external@outside.test'];
    await h.run('onRecipientsChanged');
    expect(h.settings.markup).not.toContain('Teamlid in opleiding');
    expect(h.settings.markup).toContain('www.deoever.be');
    expect(h.notifications.at(-1)).toMatch(/handtekeninggegevens/);
    expect(h.calls).not.toContain('GetTokenPopup');
  });
  it('registers synchronously without a DOM, window, storage or onReady', () => {
    const mock = officeHost();
    const office = { actions: mock.office.actions };
    runtime.runInNewContext({ Office: office }, { timeout: 2000 });
    expect(Object.keys(mock.handlers).sort()).toEqual([
      'onFromChanged',
      'onMessageSend',
      'onNewMessage',
      'onRecipientsChanged',
    ]);
    expect(/\bimport\s*\(|\bconsole\.(?:log|debug|error|warn)\s*\(/.test(fixture('events.js'))).toBe(
      false,
    );
  });
  it('signs new mail, preserves body, reuses one same-audience stamp and validates without editing on send', async () => {
    const h = host();
    h.settings.body = '<p>Mijn bericht</p>';
    await h.run('onNewMessage');
    expect(h.calls).toEqual(['GetInitContext', 'GetToken', 'Graph']);
    expect(h.settings.markup).toContain('Sam Voorbeeld');
    expect(h.settings.markup).not.toContain('www.deoever.be');
    expect(h.settings.reads).toBe(0);
    await h.run('onRecipientsChanged');
    expect(h.settings.writes).toBe(1);
    expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
    expect(h.settings.body).toBe('<p>Mijn bericht</p>');
    expect(h.settings.writes).toBe(1);
    expect(h.settings.reads).toBe(1);
    expect(h.completions()).toBe(3);
    expect([...h.memory.values()]).toEqual(['1/internal/html']);
  });
  it.each(['cc', 'bcc', 'to'] as const)(
    'switches on external %s and restores the short form',
    async (field) => {
      const h = host();
      await h.run('onNewMessage');
      h.settings[field].push('customer@external.test');
      await h.run('onRecipientsChanged');
      expect(h.settings.markup).toContain('www.deoever.be');
      expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
      h.settings[field].pop();
      await h.run('onRecipientsChanged');
      expect(h.settings.markup).not.toContain('www.deoever.be');
      expect(h.settings.writes).toBe(3);
      expect(h.completions()).toBe(4);
      expect(h.calls.filter((c) => c === 'Graph')).toHaveLength(1);
    },
  );
  it('checks the actual body if a signature is deleted or modified', async () => {
    const h = host();
    h.settings.to = [];
    await h.run('onNewMessage');
    expect(h.settings.markup).toContain('www.deoever.be');
    h.settings.markup = h.settings.markup.replace('Sam Voorbeeld', 'changed');
    expect(await h.run('onMessageSend')).toMatchObject({
      allowEvent: false,
      commandId: 'DeOever.OpenPane',
    });
    h.settings.markup = '';
    expect(await h.run('onMessageSend')).toMatchObject({ allowEvent: false });
    expect(h.settings.writes).toBe(1);
  });
  it('sets a plain-text signature for a plain-text item', async () => {
    const h = host();
    h.settings.type = 'text';
    h.settings.to = [];
    await h.run('onNewMessage');
    expect(h.settings.markup).not.toContain('<');
    expect(h.settings.markup).toContain('Deze e-mail');
    expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
  });
  it('skips unrelated external senders without Graph, signature edits or body reads', async () => {
    const h = host();
    h.settings.from = 'shared@example.test';
    for (const action of ['onNewMessage', 'onFromChanged', 'onRecipientsChanged']) await h.run(action);
    expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
    expect(h.settings.writes).toBe(0);
    expect(h.settings.reads).toBe(0);
    expect(h.notifications).toEqual([]);
    expect(h.calls).toEqual([]);
  });
  it.each([false, true])(
    'offers the pane and preserves a shared draft without background Graph (separate tab %s)',
    async (separate) => {
      const h = host();
      h.openShared(separate);
      await h.run('onNewMessage');
      expect(h.notifications[0]).toContain('gedeelde postvak');
      h.settings.markup = 'Bewust gekozen handtekening';
      h.memory.set('DeOever.Applied', 'shared/1/internal/html');
      h.settings.bcc.push('external@example.test');
      await h.run('onRecipientsChanged');
      expect(h.notifications.at(-1)).toContain('Controleer je handtekening');
      expect(await h.run('onMessageSend')).toEqual({ allowEvent: true });
      expect(h.settings.markup).toBe('Bewust gekozen handtekening');
      expect(h.settings.writes).toBe(0);
      expect(h.settings.reads).toBe(0);
      expect(h.calls).toEqual([]);
      expect(h.completions()).toBe(3);
    },
  );
  it('warns on a switch away from a signed message but never clears the shared signature', async () => {
    const h = host();
    await h.run('onNewMessage');
    h.settings.from = 'shared@example.test';
    h.settings.markup = 'Bestaande handtekening van de dienst';
    await h.run('onFromChanged');
    expect(h.settings.markup).toBe('Bestaande handtekening van de dienst');
    expect(h.notifications[0]).toContain('persoonlijke handtekening');
    h.settings.from = h.attrs.mail;
    await h.run('onFromChanged');
    expect(h.notifications).toEqual([]);
    expect(h.settings.writes).toBe(2);
  });
  it('never prompts from event handlers, even when interaction is required', async () => {
    const h = host();
    h.settings.interact = true;
    await h.run('onNewMessage');
    expect(h.notifications[0]).toContain('Meld je aan');
    expect(await h.run('onMessageSend')).toMatchObject({ allowEvent: false });
    expect(h.calls).not.toContain('GetTokenPopup');
    expect(h.calls).not.toContain('Graph');
    expect(h.completions()).toBe(2);
  });
  it('never signs a message after the selected account changes during Graph retrieval', async () => {
    const h = host();
    const request = h.run('onNewMessage');
    h.settings.from = 'another@example.test';
    await request;
    expect(h.settings.writes).toBe(0);
    expect(h.completions()).toBe(1);
  });
  it('handles a failed Office write and does not stamp success', async () => {
    const h = host();
    h.settings.failWrite = true;
    await h.run('onNewMessage');
    expect(h.memory.size).toBe(0);
    expect(h.notifications).toHaveLength(1);
    expect(h.notifications[0]).not.toContain(h.attrs.mail);
    expect(h.completions()).toBe(1);
  });
  it('finishes every event exactly once if Outlook never calls back', async () => {
    vi.useFakeTimers();
    const h = host();
    h.settings.stall = true;
    const one = h.run('onNewMessage');
    await vi.advanceTimersByTimeAsync(20_000);
    await one;
    const send = h.run('onMessageSend');
    await vi.advanceTimersByTimeAsync(20_000);
    expect(await send).toMatchObject({ allowEvent: false });
    expect(h.completions()).toBe(2);
    expect(h.settings.writes).toBe(0);
  });
});
