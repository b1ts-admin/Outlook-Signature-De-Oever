import { describe, expect, it } from 'vitest';
import { audience, ownSender, readProfile, verifyMailbox } from '../src/domain/identity.ts';
import { config } from '../src/config.ts';
import { profileFromDialog } from '../src/auth/fallback.ts';

const domains = ['deoever.be', 'partner.example'];
const profile = { id: 'sample', mail: 'sample@example.test', userPrincipalName: 'upn@example.test' };

describe('sender and recipients', () => {
  it('uses exact case-insensitive domains', () => {
    expect(
      audience(
        [{ emailAddress: ' Test@DEOEVER.be ' }, { emailAddress: 'copy@partner.example' }],
        domains,
      ),
    ).toBe('internal');
    expect(
      audience([{ emailAddress: 'a@deoever.be' }, { emailAddress: 'b@external.example' }], domains),
    ).toBe('external');
  });
  it.each([
    undefined,
    null,
    '',
    'unknown',
    'user@otherdeoever.be',
    'mail@sub.deoever.be',
    'a@deoever.be.example',
    'a@a@deoever.be',
    'example <info@deoever.be>',
  ])('treats ambiguous or outside addresses as external (%s)', (emailAddress) => {
    expect(audience([{ emailAddress: emailAddress ?? null }], domains)).toBe('external');
  });
  it('defaults to external for empty sets, lists and unresolved entries', () => {
    expect(audience([], domains)).toBe('external');
    for (const recipientType of ['distributionList', 'other']) {
      expect(audience([{ emailAddress: 'info@deoever.be', recipientType }], domains)).toBe('external');
    }
  });
  it('requires an exact sender and verifies mail or UPN separately', () => {
    expect(ownSender('SAMPLE@example.test', 'sample@example.test')).toBe('sample@example.test');
    expect(() => ownSender(profile.mail, '')).toThrow('sender');
    expect(() => ownSender(profile.mail, 'team@example.test')).toThrow('shared');
    expect(() => verifyMailbox(profile, 'team@example.test')).toThrow('identity');
    expect(() => verifyMailbox(profile, '')).toThrow('identity');
    expect(() => verifyMailbox(profile, profile.userPrincipalName)).not.toThrow();
  });
  it('drops metadata and rejects malformed Graph field types', () => {
    expect(readProfile({ ...profile, debug: 'hidden' })).not.toHaveProperty('debug');
    for (const data of [
      null,
      {},
      'string',
      { ...profile, businessPhones: '01' },
      { ...profile, city: [] },
      { ...profile, businessPhones: [{}] },
    ]) {
      expect(() => readProfile(data)).toThrow('graph');
    }
  });
});

describe('dialog response validation', () => {
  const origin = 'https://example.github.io';
  const nonce = 'non-reusable';
  const result = JSON.stringify({ profile, tenant: config.ENTRA_TENANT_ID, nonce });
  it('accepts a bound, verified profile', () => {
    expect(profileFromDialog(result, origin, nonce, profile.mail).mail).toBe(profile.mail);
  });
  it('binds a promoted mailbox dialog to the employee, excluding a shared sign-in', () => {
    const target = { sharedMailbox: 'team@deoever.be' };
    expect(profileFromDialog(result, origin, nonce, target).mail).toBe(profile.mail);
    expect(() => profileFromDialog(result, origin, 'stale', target)).toThrow('auth');
    for (const address of [profile.mail, profile.userPrincipalName, '']) {
      expect(() => profileFromDialog(result, origin, nonce, { sharedMailbox: address })).toThrow(
        'identity',
      );
    }
  });
  it('rejects missing/wrong origin, unexpected mailbox, tenant and stale nonce', () => {
    for (const actual of [undefined, 'https://example.github.io.invalid', 'http://example.github.io'])
      expect(() => profileFromDialog(result, actual, nonce, profile.mail)).toThrow('auth');
    expect(() => profileFromDialog(result, origin, 'stale', profile.mail)).toThrow('auth');
    expect(() =>
      profileFromDialog(result.replace(config.ENTRA_TENANT_ID, 'other'), origin, nonce, profile.mail),
    ).toThrow('auth');
    expect(() => profileFromDialog(result, origin, nonce, 'other@example.test')).toThrow('identity');
    expect(() => profileFromDialog('[]', origin, nonce, profile.mail)).toThrow('auth');
    expect(() => profileFromDialog('{', origin, nonce, profile.mail)).toThrow('auth');
  });
});
