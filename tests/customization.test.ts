import { afterEach, describe, expect, it, vi } from 'vitest';
import { config } from '../src/config.ts';
import {
  additions,
  brusselsTime,
  campaign,
  preferences,
  preferenceFields,
  sharedContact,
  type Fields,
} from '../src/domain/customization.ts';
import { normalize } from '../src/domain/profile.ts';
import { signature } from '../src/domain/signature.ts';
import { validSignature } from '../src/domain/validation.ts';
import { brand } from '../src/domain/brand.ts';
import { officeHost } from './office-host.ts';

const winter: Fields = {
  Title: 'Winter',
  Enabled: true,
  Audience: 'Beide',
  StartDate: '2026-12-01',
  EndDate: '2026-12-31',
  Priority: 12,
  Greeting: 'Fijne feestdagen & een gelukkig nieuwjaar!',
  BannerUrl: 'https://www.deoever.be/winter.jpg',
  BannerAlt: 'Wintergroet',
  LinkUrl: 'https://www.deoever.be/winter?x=1&y=2',
  LinkLabel: 'Meer over onze werking',
};
const banner = (id: number, overrides: Fields = {}) =>
  campaign(id, { ...winter, ...overrides }, config)!;
const booking = 'https://outlook.office.com/bookwithme/user/example?x=1&y=2';
const personal: Fields = {
  Audience: 'Beide',
  WorkHours: 'Maandag tot donderdag',
  AbsenceStart: '2026-12-03T08:30',
  AbsenceEnd: '2026-12-04T17:00',
  BookingUrl: booking,
  PersonalNote: 'Ondersteuning & advies',
};
const profile = normalize(officeHost().attrs, config.CONTACT_LABELS);
const at = (when: string) => new Date(when + 'Z');
const during = at('2026-12-03T09:00');

afterEach(() => vi.unstubAllGlobals());

describe('calendar windows in Belgium', () => {
  it.each([
    ['2026-03-29T00:59', '2026-03-29T01:59'],
    ['2026-03-29T01:00', '2026-03-29T03:00'],
    ['2026-10-25T00:59', '2026-10-25T02:59'],
    ['2026-10-25T01:00', '2026-10-25T02:00'],
    ['2026-12-31T23:00', '2027-01-01T00:00'],
  ])('uses Brussels civil time even without Intl at %s', (utc, expected) => {
    expect(brusselsTime(at(utc))).toBe(expected);
    vi.stubGlobal('Intl', undefined);
    expect(brusselsTime(at(utc))).toBe(expected);
  });
  it('uses inclusive minutes and generates a readable Dutch notice', () => {
    const result = (when: string) =>
      additions(preferences(personal, config), [], 'external', at(when)).lines;
    const notice = 'Ik ben afwezig van 03/12/2026 om 08:30 uur tot en met 04/12/2026 om 17:00 uur.';
    expect(result('2026-12-03T07:29')).not.toContain(notice);
    expect(result('2026-12-03T07:30')).toContain(notice);
    expect(result('2026-12-04T16:00:59')).toContain(notice);
    expect(result('2026-12-04T16:01')).toEqual(['Maandag tot donderdag', 'Ondersteuning & advies']);
  });
  it('expires a full-day custom notice at midnight', () => {
    const prefs = preferences(
      { AbsenceStart: '2026-07-01', AbsenceEnd: '2026-07-01', AbsenceText: 'Afwezig' },
      config,
    );
    expect(additions(prefs, [], 'internal', at('2026-06-30T22:00')).lines).toEqual(['Afwezig']);
    expect(additions(prefs, [], 'internal', at('2026-07-01T22:00')).lines).toEqual([]);
  });
  it.each([
    { AbsenceEnd: '2026-06-23' },
    { AbsenceText: 'Nog geen datums' },
    { AbsenceStart: '2026-02-29', AbsenceEnd: '2026-03-01' },
    { AbsenceStart: '2026-12-21T24:00', AbsenceEnd: '2026-12-22' },
    { AbsenceStart: '2026-12-21T12:15', AbsenceEnd: '2026-12-21T12:14' },
  ])('rejects invalid or incomplete dates', (fields) => {
    expect(() => preferences(fields, config)).toThrow('badPeriod');
  });
});

describe('employee-controlled fields', () => {
  it('defaults to internal and respects audience choices', () => {
    const data = preferences({ PersonalNote: 'Alleen intern' }, config);
    expect(additions(data, [], 'external', during)).toEqual({ lines: [], bookings: '' });
    expect(additions(data, [], 'internal', during).lines).toEqual(['Alleen intern']);
    const external = preferences({ ...personal, Audience: 'Extern' }, config);
    expect(additions(external, [], 'internal', during).bookings).toBe('');
    expect(additions(external, [], 'external', during).bookings).toBe(booking);
    expect(() => preferences({ Audience: 'Other' }, config)).toThrow('badSettings');
  });
  it('ignores centrally disabled options and excludes them from partial updates', () => {
    const partial = { ...config, PERSONAL_FEATURES: ['hours' as const] };
    const value = preferences({ ...personal, BookingUrl: 'unsafe' }, partial);
    expect(additions(value, [], 'internal', during)).toEqual({
      lines: ['Maandag tot donderdag'],
      bookings: '',
    });
    expect(preferenceFields(value, partial)).toEqual({
      Audience: 'Beide',
      WorkHours: 'Maandag tot donderdag',
    });
  });
  it.each([
    '<img src=x>',
    'https://external.test',
    'www.external.test',
    'x\u0000y',
    'x\u202ey',
    'a'.repeat(181),
  ])('refuses HTML, URLs, unsafe characters and overlong notes', (note) => {
    expect(() => preferences({ PersonalNote: note }, config)).toThrow('badText');
  });
  it.each([
    'http://outlook.office.com/book/user',
    'javascript:alert(1)',
    'https://outlook.office.com@outside.test/book/x',
    'https://outlook.office.com.external.test/book/x',
    'https://outlook.office.com/mail/user',
    'https://outlook.office.com/book/x%0D%0Ay',
    'https://outlook.office.com/book/x" onmouseover="evil',
    'https://outlook.office.com/book/../mail',
    'https://outlook.office.com/book/%2e%2e/mail',
  ])('refuses unsafe booking destinations', (url) => {
    expect(() => preferences({ BookingUrl: url }, config)).toThrow('badBooking');
  });
  it.each([
    booking,
    'https://outlook.office365.com/owa/calendar/team@example.test/bookings/',
    'https://outlook.cloud.microsoft/book/team@example.test/',
  ])('supports approved Bookings links', (url) => {
    expect(preferences({ BookingUrl: url }, config).bookings).toBe(url);
  });
});

describe('shared team records', () => {
  const address = 'team@deoever.be';
  const fields = {
    Title: 'Team & zorg',
    Enabled: true,
    MailboxAddress: address,
    JobTitle: 'Hulpverlening',
    OfficeLocation: 'Noord | Zuid',
    StreetAddress: 'Straat 1 | Straat 2',
    BusinessPhones: '011 10 | 011 20',
    MobilePhone: '0470 | 0471 | M: 0472',
  };
  it('builds a separate multi-location profile with the original contact rules', () => {
    const shared = sharedContact(fields, address, config);
    expect(shared.name).toBe('Team & zorg');
    expect(shared.sharedEmail).toBe(address);
    expect(shared.locations).toMatchObject([
      { address: 'Noord, Straat 1', telephone: '011 10', mobile: '0470' },
      { address: 'Zuid, Straat 2', telephone: '011 20', mobile: '0471' },
    ]);
    expect(shared.namedContacts).toEqual([{ number: '0472', label: 'Marianne' }]);
    expect(signature(shared, 'internal', config).html).toContain('Team &amp; zorg');
    expect(signature(shared, 'external', config).text.split(address)).toHaveLength(2);
  });
  it('rejects disabled contacts and mismatched addresses', () => {
    expect(() => sharedContact({ ...fields, Enabled: false }, address, config)).toThrow('sharedData');
    expect(() => sharedContact(fields, 'other@deoever.be', config)).toThrow('sharedData');
  });
});

describe('one central template and scheduled campaigns', () => {
  it('selects by audience and inclusive dates, then uses priority, start and ID', () => {
    const all = [
      banner(5),
      banner(3, { StartDate: '2026-12-02' }),
      banner(2, { StartDate: '2026-12-02' }),
      banner(1, { Audience: 'Extern', Priority: 13 }),
    ];
    expect(additions(undefined, all, 'internal', at('2026-11-30T22:59')).campaign).toBeUndefined();
    expect(additions(undefined, all, 'internal', at('2026-11-30T23:00')).campaign?.id).toBe(5);
    expect(additions(undefined, all, 'external', during).campaign?.id).toBe(1);
    expect(additions(undefined, all, 'internal', during).campaign?.id).toBe(2);
    expect(additions(undefined, all, 'internal', at('2026-12-31T22:59')).campaign?.id).toBe(2);
    expect(additions(undefined, all, 'external', at('2026-12-31T23:00')).campaign).toBeUndefined();
    expect(campaign(7, { Enabled: false }, config)).toBeUndefined();
  });
  it('retains the legal copy, inner links and personal choices when a banner is changed or expires', () => {
    const prefs = preferences(personal, config);
    const output = signature(
      profile,
      'external',
      config,
      additions(prefs, [banner(1)], 'external', during),
    );
    expect(output.html).toContain('Fijne feestdagen &amp; een gelukkig nieuwjaar!');
    expect(output.html).toContain('https://www.deoever.be/winter?x=1&amp;y=2');
    expect(output.html).toContain(
      'href="https://outlook.office.com/bookwithme/user/example?x=1&amp;y=2"',
    );
    expect(output.html).toContain('winter.jpg');
    expect(output.html).not.toContain('banner-algemeen.png');
    expect(output.html).toContain(brand.disclaimer);
    expect(output.text).toContain(booking);
    expect(output.text).toContain('https://www.deoever.be/winter?x=1&y=2');
    expect(validSignature({ format: 'text', value: output.text }, output)).toBe(true);
    expect(validSignature({ format: 'html', value: output.html }, output)).toBe(true);
    const tampered = output.html.replace('bookwithme/user/example', 'bookwithme/user/other');
    expect(validSignature({ format: 'html', value: tampered }, output)).toBe(false);
    const safe = 'https://eur01.safelinks.protection.outlook.com/?url=' + encodeURIComponent(booking);
    expect(
      validSignature(
        { format: 'html', value: output.html.replace(booking.replace('&', '&amp;'), safe) },
        output,
      ),
    ).toBe(true);
    const after = signature(
      profile,
      'external',
      config,
      additions(prefs, [banner(1)], 'external', at('2027-01-01T08:00')),
    );
    expect(after.html).toContain('banner-algemeen.png');
    expect(after.html).toContain('Maak een afspraak met mij');
    expect(after.html).toContain('Ondersteuning &amp; advies');
    expect(after.html).not.toContain('afwezig');
    expect(validSignature({ format: 'html', value: output.html }, after)).toBe(false);
  });
  it('rejects a stale image-only campaign, even if the visible text stayed the same', () => {
    const only = banner(1, { Greeting: '', LinkUrl: '' });
    const old = signature(profile, 'external', config, additions(undefined, [only], 'external', during));
    const current = signature(profile, 'external', config);
    expect(validSignature({ format: 'html', value: old.html }, current)).toBe(false);
    expect(validSignature({ format: 'html', value: current.html }, old)).toBe(false);
  });
  it.each([
    { StartDate: '2026-14-01' },
    { EndDate: '2026-11-30' },
    { Priority: -1 },
    { Priority: 1.5 },
    { Priority: 1000 },
    { Audience: 'Everyone' },
    { Greeting: '<script>' },
    { BannerUrl: 'https://external.test/image.jpg' },
    { BannerUrl: 'https://example.github.io/assets/../pic.png' },
    { BannerUrl: 'https://www.deoever.be/picture.svg' },
    { BannerUrl: 'https://www.deoever.be/picture.png?t=abc' },
    { LinkUrl: 'javascript:void(0)' },
    { LinkUrl: 'https://www.deoever.be@external.test/' },
    { LinkUrl: '', Greeting: '', BannerUrl: '' },
  ])('ignores unsafe campaign data at the trust boundary', (patch) => {
    expect(() => banner(7, patch)).toThrow();
  });
});
