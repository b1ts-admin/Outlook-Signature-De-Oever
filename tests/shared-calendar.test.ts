import { afterEach, describe, expect, it, vi } from 'vitest';
import { verifyMailbox, type ProfileTarget } from '../src/domain/identity.ts';
import { apply, prepare, selectedProfile } from '../src/outlook/compose.ts';
import { composeItem, message, recipients, sender } from '../src/outlook/item.ts';
import { officeHost } from './office-host.ts';

afterEach(() => vi.unstubAllGlobals());

function host() {
  const mock = officeHost();
  vi.stubGlobal('Office', mock.office);
  const read = vi.fn(async (identity: ProfileTarget) => {
    verifyMailbox(mock.attrs, identity);
    return mock.attrs;
  });
  const preview = () => prepare(composeItem(), read, 'pane');
  return { ...mock, read, preview };
}

describe('explicit choice of sender in the task pane', () => {
  it.each([false, true])(
    'keeps Graph and shared sender identities distinct (separate tab %s)',
    async (separate) => {
      const h = host();
      h.openShared(separate);
      const prepared = await h.preview();
      expect(h.read).toHaveBeenCalledWith(
        separate ? { sharedMailbox: 'team@deoever.be' } : h.attrs.mail,
      );
      expect(selectedProfile(prepared, 'shared')).toMatchObject({
        name: 'Testteam',
        title: 'team@deoever.be',
        locations: [],
        otherPhones: [],
        namedContacts: [],
      });
      expect(selectedProfile(prepared, 'personal').name).toBe('Sam Voorbeeld');
      expect(h.settings.writes).toBe(0);
      await expect(apply(prepared, 'auto', () => true)).rejects.toThrow('shared');
      await apply(prepared, 'external', () => true, 'shared');
      expect(h.settings.markup).toContain('team@deoever.be');
      expect(h.settings.markup).toContain('www.deoever.be');
      expect(h.settings.markup).not.toMatch(/Sam Voorbeeld|Leefgroep|Begeleider|0470/);
      await apply(prepared, 'internal', () => true, 'personal');
      expect(h.settings.markup).toContain('Sam Voorbeeld');
      expect(h.settings.markup).not.toMatch(/team@deoever.be|www.deoever.be/);
      expect(h.settings.from).toBe('team@deoever.be');
      expect([...h.memory.values()]).toEqual(['shared/1/internal/html']);
    },
  );
  it('accepts a separate tab that reports the delegate as userProfile and the team as owner', async () => {
    const h = host();
    h.openShared(false);
    h.settings.sharedOwner = h.settings.from;
    expect((await h.preview()).shared?.name).toBe('Testteam');
    expect(h.read).toHaveBeenCalledWith(h.attrs.mail);
  });
  it('accepts an SMTP target only when the owner is unavailable and the address matches', async () => {
    const h = host();
    h.openShared(true);
    h.settings.sharedOwner = '';
    h.settings.sharedTarget = h.settings.from.toUpperCase();
    expect((await h.preview()).shared?.name).toBe('Testteam');
    h.settings.sharedTarget = 'opaque-mailbox-id';
    await expect(h.preview()).rejects.toThrow('identity');
    h.settings.sharedTarget = h.settings.from;
    h.settings.sharedOwner = 'another@deoever.be';
    await expect(h.preview()).rejects.toThrow('identity');
  });
  it('checks a separately identified Office delegate before preview and again before writing', async () => {
    const h = host();
    h.openShared(true);
    const account = {
      tenantId: '11111111-1111-4111-8111-111111111111',
      userPrincipalName: h.attrs.userPrincipalName,
      userObjectId: h.attrs.id,
    };
    Object.assign(h.office, { auth: { getAuthContext: async () => account } });
    const ready = await h.preview();
    account.userObjectId = 'different-employee';
    await expect(apply(ready, 'auto', () => true, 'personal')).rejects.toThrow('identity');
    await expect(h.preview()).rejects.toThrow('identity');
    account.tenantId = 'other-tenant';
    await expect(h.preview()).rejects.toThrow('tenant');
    expect(h.settings.writes).toBe(0);
  });
  it('still accepts the verified employee when no independent Office principal is exposed', async () => {
    const h = host();
    h.openShared(true);
    const getAuthContext = vi
      .fn()
      .mockResolvedValueOnce({
        userPrincipalName: h.settings.from,
        userObjectId: 'shared-mailbox-object',
      })
      .mockRejectedValueOnce(new Error('Unsupported'));
    Object.assign(h.office, { auth: { getAuthContext } });
    await apply(await h.preview(), 'internal', () => true, 'shared');
    expect(h.settings.markup).toContain('team@deoever.be');
  });
  it('reports an inaccessible item when Outlook withholds the shared draft', async () => {
    const h = host();
    h.openShared(true);
    Object.assign(h.office.context.mailbox, { item: null });
    expect(() => composeItem()).toThrow('missingItem');
    expect(h.read).not.toHaveBeenCalled();
  });
  it('never promotes an ordinary mismatched primary identity into a shared account', async () => {
    const h = host();
    h.office.context.mailbox.userProfile.emailAddress = 'unexpected@deoever.be';
    h.settings.from = 'unexpected@deoever.be';
    await expect(h.preview()).rejects.toThrow('identity');
  });
  it('does not use a different user profile in a same-window shared draft', async () => {
    const h = host();
    h.openShared(false);
    h.office.context.mailbox.userProfile.emailAddress = 'wrong@example.test';
    await expect(h.preview()).rejects.toThrow('identity');
  });
  it('refuses a shared mailbox masquerading as an employee on a promoted account', async () => {
    const h = host();
    h.openShared(true);
    h.attrs.userPrincipalName = h.settings.from;
    await expect(h.preview()).rejects.toThrow('identity');
    expect(h.settings.writes).toBe(0);
  });
  it('will not send profile data to an unknown alternate address', async () => {
    const h = host();
    h.settings.from = 'outside@example.test';
    await expect(h.preview()).rejects.toThrow('shared');
    expect(h.read).not.toHaveBeenCalled();
  });
  it('leaves normal composition alone if a shared mailbox is open elsewhere', async () => {
    const h = host();
    h.settings.sharedOwner = 'other@deoever.be';
    expect(await sender(message())).toBe(h.attrs.mail);
    const prepared = await h.preview();
    expect(prepared.shared).toBeUndefined();
    await expect(apply(prepared, 'auto', () => true, 'shared')).rejects.toThrow('changed');
    expect(h.settings.writes).toBe(0);
    await apply(prepared, 'auto', () => true);
    expect(h.settings.markup).toContain('Sam Voorbeeld');
  });
  it('can sign with the team even when a personal name is missing', async () => {
    const h = host();
    h.openShared(false);
    h.attrs.givenName = h.attrs.surname = h.attrs.displayName = '';
    const prepared = await h.preview();
    expect(prepared.personal).toBeUndefined();
    await apply(prepared, 'auto', () => true, 'shared');
    expect(h.settings.markup).toContain('Testteam');
    await expect(apply(prepared, 'auto', () => true, 'personal')).rejects.toThrow('missingName');
  });
  it.each([
    '',
    'Sam Voorbeeld',
    'Sam Voorbeeld namens Testteam',
    'sample@example.test',
    'TEAM@DEOEVER.BE',
  ])('prints only one address when the mailbox name cannot be trusted (%s)', async (name) => {
    const h = host();
    h.openShared(true);
    h.settings.type = 'text';
    h.settings.displayName = name;
    const prepared = await h.preview();
    await apply(prepared, 'internal', () => true, 'shared');
    expect(h.settings.markup).toBe('Met vriendelijke groeten,\r\n\r\nteam@deoever.be');
  });
  it('escapes a shared sender name in the same way as other fields', async () => {
    const h = host();
    h.openShared(true);
    h.settings.displayName = '<img src=x onerror="test">';
    await apply(await h.preview(), 'internal', () => true, 'shared');
    expect(h.settings.markup).toContain('&lt;img src=x');
    expect(h.settings.markup).not.toContain('<img');
  });
  it('refuses to insert into a different From mailbox or a changed shared context', async () => {
    const h = host();
    h.openShared(true);
    const prepared = await h.preview();
    h.settings.sharedOwner = '';
    await expect(apply(prepared, 'auto', () => true, 'personal')).rejects.toThrow('changed');
    h.settings.from = 'another@deoever.be';
    await expect(apply(prepared, 'auto', () => true, 'shared')).rejects.toThrow('changed');
    expect(h.settings.writes).toBe(0);
  });
});

describe('manual organizer commands', () => {
  const existing = '<p>Vergadering</p><a href="https://teams.microsoft.com/test">Teams</a>';
  it('supports an appointment without attendees and prepends safely when there is no caret', async () => {
    const h = host();
    h.openCalendar();
    h.settings.body = existing;
    expect(() => message()).toThrow('unsupported');
    const prepared = await h.preview();
    expect(prepared.suggested).toBe('external');
    expect(h.settings.reads).toBe(0);
    await expect(apply(prepared, 'auto', () => true)).rejects.toThrow('shared');
    await apply(prepared, 'internal', () => true, 'personal');
    expect(h.settings.body).toContain('Sam Voorbeeld');
    expect(h.settings.body.endsWith(existing)).toBe(true);
    expect(h.settings.calendarWrites).toBe(1);
    expect(h.settings.writes).toBe(0);
    expect(h.memory.size).toBe(0);
    await expect(apply(prepared, 'auto', () => true, 'personal')).rejects.toThrow('calendarDuplicate');
    expect(h.settings.calendarWrites).toBe(1);
  });
  it.each(['required', 'optional'] as const)(
    'uses the %s attendee list and rechecks just before insertion',
    async (field) => {
      const h = host();
      h.openCalendar();
      h.settings[field] = ['staff@deoever.be'];
      const prepared = await h.preview();
      expect(prepared.suggested).toBe('internal');
      h.settings[field].push('customer@example.test');
      expect(await recipients(composeItem())).toBe('external');
      await apply(prepared, 'auto', () => true, 'personal');
      expect(h.settings.body).toContain('www.deoever.be');
    },
  );
  it.each(['personal', 'shared'] as const)(
    'places the selected %s signature in a shared plain text meeting without moving other text',
    async (signer) => {
      const h = host();
      h.openShared(true);
      h.openCalendar();
      h.settings.type = 'text';
      h.settings.body = 'Agenda\r\nDetails';
      h.settings.cursor = 6;
      const prepared = await h.preview();
      await apply(prepared, 'internal', () => true, signer);
      expect(h.settings.body.startsWith('Agenda\r\n\r\nMet vriendelijke groeten,')).toBe(true);
      expect(h.settings.body.endsWith('\r\nDetails')).toBe(true);
      expect(h.settings.body).toContain(signer === 'personal' ? 'Sam Voorbeeld' : 'team@deoever.be');
      expect(h.settings.body).not.toContain('<');
      await expect(
        apply(prepared, 'external', () => true, signer === 'shared' ? 'personal' : 'shared'),
      ).rejects.toThrow('calendarDuplicate');
      expect(h.settings.calendarWrites).toBe(1);
    },
  );
  it('preserves selected content and does not fall back to another write after a host failure', async () => {
    const h = host();
    h.openCalendar();
    h.settings.body = existing;
    const prepared = await h.preview();
    h.settings.cursor = 2;
    h.settings.selection = '<img src="diagram.png">';
    await expect(apply(prepared, 'auto', () => true, 'personal')).rejects.toThrow('calendarSelection');
    h.settings.selection = '';
    h.settings.appointmentError = true;
    await expect(apply(prepared, 'auto', () => true, 'personal')).rejects.toThrow('outlook');
    expect(h.settings.body).toBe(existing);
    expect(h.settings.calendarWrites).toBe(0);
  });
  it('stops if an organizer switches after preview', async () => {
    const h = host();
    h.openCalendar();
    const prepared = await h.preview();
    h.openShared(false);
    await expect(apply(prepared, 'auto', () => true, 'personal')).rejects.toThrow('changed');
    expect(h.settings.calendarWrites).toBe(0);
  });
  it('rechecks the organizer after Outlook resolves the insertion point', async () => {
    const h = host();
    h.openCalendar();
    const prepared = await h.preview();
    const item = h.office.context.mailbox.item;
    const select = item.getSelectedDataAsync;
    item.getSelectedDataAsync = (...args) => {
      h.openShared(false);
      select(...args);
    };
    await expect(apply(prepared, 'internal', () => true, 'personal')).rejects.toThrow('changed');
    expect(h.settings.calendarWrites).toBe(0);
  });
  it('checks the entire calendar description even after a quoted agenda', async () => {
    const h = host();
    h.openCalendar();
    h.settings.body = '<blockquote>Agenda</blockquote><p>Met vriendelijke groeten,<br>Sam Voorbeeld</p>';
    await expect(apply(await h.preview(), 'auto', () => true, 'personal')).rejects.toThrow(
      'calendarDuplicate',
    );
    expect(h.settings.calendarWrites).toBe(0);
  });
});
