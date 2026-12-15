import { describe, expect, it } from 'vitest';
import { config } from '../src/config.ts';
import { normalize, phoneKey, segments, type GraphProfile } from '../src/domain/profile.ts';
import { signature } from '../src/domain/signature.ts';

const sites = {
  officeLocation: 'Location A | Location B',
  streetAddress: 'Street A 10 | Street B 20',
  postalCode: '3500 | 3600',
  city: 'Hasselt | Genk',
};
function normal(data: Partial<GraphProfile>) {
  return normalize(
    { id: 'synthetic', givenName: 'Test', jobTitle: 'Begeleider', ...data },
    config.CONTACT_LABELS,
  );
}

describe('directory field parsing', () => {
  it.each([null, undefined, '', '    '])('handles absent fields (%s)', (value) => {
    expect(segments(value)).toEqual([]);
    const profile = normal({
      officeLocation: value,
      businessPhones: [value],
      mobilePhone: value,
      city: value,
    });
    expect(profile.locations).toEqual([]);
    expect(profile.otherPhones).toEqual([]);
    expect(profile.warnings).toContain('missingDetails');
  });
  it('retains explicit leading, middle and trailing slots and trims whitespace', () => {
    expect(segments('  |  A|| B  |  ')).toEqual(['', 'A', '', 'B', '']);
    expect(segments('A|B  | C')).toEqual(['A', 'B', 'C']);
  });
  it('matches columns by index and tolerates inconsistent whitespace', () => {
    const profile = normal({
      ...sites,
      businessPhones: [' 011 10 20 30 |089 20 30 40 '],
      mobilePhone: '0470 00 00 01| 0470 00 00 02',
    });
    expect(profile.locations).toEqual([
      {
        address: 'Location A, Street A 10, 3500 Hasselt',
        telephone: '011 10 20 30',
        mobile: '0470 00 00 01',
      },
      {
        address: 'Location B, Street B 20, 3600 Genk',
        telephone: '089 20 30 40',
        mobile: '0470 00 00 02',
      },
    ]);
    expect(profile.warnings).toEqual([]);
  });
  it('keeps unsplit Graph arrays and mixed pipe arrays in order', () => {
    const profile = normal({
      officeLocation: 'A|B|C|D',
      businessPhones: ['011', '022|033', '044'],
      mobilePhone: '|002||004',
    });
    expect(profile.locations).toEqual([
      { address: 'A', telephone: '011' },
      { address: 'B', telephone: '022', mobile: '002' },
      { address: 'C', telephone: '033' },
      { address: 'D', telephone: '044', mobile: '004' },
    ]);
  });
  it('preserves empty entries in businessPhones and does not slide numbers over a blank site', () => {
    const result = normal({
      officeLocation: 'North||South',
      businessPhones: [null, '02', '03'],
      mobilePhone: '04||06',
    });
    expect(result.locations).toEqual([
      { address: 'North', mobile: '04' },
      { address: 'South', telephone: '03', mobile: '06' },
    ]);
    expect(result.otherPhones).toEqual([{ label: 'T', number: '02' }]);
  });
  it('uses addresses as anchors when site names are missing', () => {
    const result = normal({ streetAddress: 'One|Two', city: 'A|B', businessPhones: ['1', '2'] });
    expect(result.locations).toEqual([
      { address: 'One, A', telephone: '1' },
      { address: 'Two, B', telephone: '2' },
    ]);
  });
  it('never applies one ambiguous phone or address to multiple sites', () => {
    const result = normal({
      ...sites,
      streetAddress: 'Unknown 11',
      businessPhones: ['123'],
      mobilePhone: '456',
    });
    expect(result.locations).toEqual([
      { address: 'Location A, 3500 Hasselt' },
      { address: 'Location B, 3600 Genk' },
    ]);
    expect(result.otherAddresses).toEqual(['Unknown 11']);
    expect(result.otherPhones).toEqual([
      { label: 'T', number: '123' },
      { label: 'M', number: '456' },
    ]);
    expect(result.warnings).toEqual(expect.arrayContaining(['lengths', 'unassigned']));
  });
  it('shows extra phones in source order without phantom locations', () => {
    const result = normal({
      officeLocation: 'Site',
      businessPhones: ['01', '02'],
      mobilePhone: '03|04|05',
    });
    expect(result.locations).toEqual([{ address: 'Site', telephone: '01', mobile: '03' }]);
    expect(result.otherPhones.map((x) => x.number)).toEqual(['02', '04', '05']);
    expect(result.warnings).toContain('lengths');
  });
  it('can show phones without an address', () => {
    const result = normal({ businessPhones: ['01'], mobilePhone: '02 | N: 03' });
    expect(result.locations).toEqual([]);
    expect(result.otherPhones).toEqual([
      { label: 'T', number: '01' },
      { label: 'M', number: '02' },
    ]);
    expect(result.namedContacts).toEqual([{ label: 'Nikki', number: '03' }]);
  });
  it('keeps a labelled slot separate while preserving the original mobile index', () => {
    const result = normal({ ...sites, mobilePhone: 'M: 01 | 0470 00 00 02 | N:03 | F : 04' });
    expect(result.locations[0]?.mobile).toBeUndefined();
    expect(result.locations[1]?.mobile).toBe('0470 00 00 02');
    expect(result.namedContacts).toEqual([
      { label: 'Marianne', number: '01' },
      { label: 'Nikki', number: '03' },
      { label: 'Francine', number: '04' },
    ]);
  });
  it('acts only on a leading configured label and retains an unknown label', () => {
    const result = normal({ mobilePhone: '0470 F: 05 | X: 06 | M: | F: null' });
    expect(result.otherPhones).toEqual([{ label: 'M', number: '0470 F: 05' }]);
    expect(result.namedContacts).toEqual([{ label: 'X', number: '06' }]);
    expect(result.warnings).toContain('unknownLabel');
  });
  it('supports additional named contact mappings without changing employee mobile labels', () => {
    const result = normalize(
      { id: 'test', displayName: 'Sample', mobilePhone: 'X: 01|02' },
      { X: 'Extra' },
    );
    expect(result.namedContacts).toEqual([{ label: 'Extra', number: '01' }]);
    expect(result.otherPhones).toEqual([{ label: 'M', number: '02' }]);
  });
  it('omits empty fields, uses displayName and never renders sentinel values', () => {
    const result = normal({
      givenName: undefined,
      surname: null,
      displayName: 'Sample',
      jobTitle: 'NaN',
      city: 'undefined',
      mobilePhone: 'null',
    });
    const output = signature(result, 'external', config);
    expect(output.text).not.toMatch(/undefined|null|NaN|, ,/);
    expect(output.html).not.toMatch(/undefined|null|NaN/);
    expect(output.identity.trim()).toBe('Met vriendelijke groeten,\r\n\r\nSample');
  });
  it('fails safely without a name', () => {
    expect(() => normal({ givenName: null, displayName: '' })).toThrow('missingName');
  });
});

describe('phone comparison', () => {
  it.each(['+32 470 00 00 01', '0032 470 00 00 01', '0470/00.00.01', '+32 (0)470 00 00 01'])(
    'matches %s',
    (phone) => {
      expect(phoneKey(phone)).toBe('0470000001');
    },
  );
  it('keeps the original format once and prefers a named contact', () => {
    const result = normal({
      businessPhones: ['+32 (0)470 00 00 01'],
      mobilePhone: '0470000001 | N: 0470 00 00 01',
    });
    expect(result.namedContacts).toEqual([{ label: 'Nikki', number: '0470 00 00 01' }]);
    expect(result.otherPhones).toEqual([]);
  });
  it('lists an ambiguous repeated number once, without a location', () => {
    const result = normal({ ...sites, businessPhones: ['011 22 33 44', '+32 11 22 33 44'] });
    expect(result.locations.every((s) => !s.telephone)).toBe(true);
    expect(result.otherPhones).toEqual([{ label: 'T', number: '011 22 33 44' }]);
    expect(result.warnings).toContain('conflict');
  });
  it('uses the work number label for a duplicate at the same site', () => {
    const result = normal({
      officeLocation: 'A',
      businessPhones: ['011-22-33-44'],
      mobilePhone: '011 22 33 44',
    });
    expect(result.locations).toEqual([{ address: 'A', telephone: '011-22-33-44' }]);
  });
  it('keeps distinct extensions intact', () => {
    expect(phoneKey('011 22 33 44 ext. 1')).not.toBe(phoneKey('011 22 33 44 ext. 2'));
  });
});
