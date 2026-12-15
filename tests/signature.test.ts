import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import { config } from '../src/config.ts';
import { brand } from '../src/domain/brand.ts';
import { normalize } from '../src/domain/profile.ts';
import { signature } from '../src/domain/signature.ts';
import { validSignature } from '../src/domain/validation.ts';
import { officeHost } from './office-host.ts';

const raw = officeHost().attrs;
const profile = normalize(raw, config.CONTACT_LABELS);
const full = signature(profile, 'external', config);
const short = signature(profile, 'internal', config);

describe('approved signature content', () => {
  it('retains the exact disclaimer, corporate information, order and links', () => {
    expect(createHash('sha256').update(brand.disclaimer).digest('hex')).toBe(
      '03781f2e056eed88b6dbc8c6db5e166d0cfea99a7e8d68e23102a8d014b9ddf6',
    );
    let position = -1;
    for (const fragment of [
      'Met vriendelijke groeten,',
      'Sam Voorbeeld',
      'Begeleider',
      'M: 0470 00 00 01',
      'Leefgroep A, Straat 1, 3500 Hasselt, T: 011 00 00 00',
      'M: 0470 00 00 02',
      'Leefgroep B, Straat 2, 3600 Genk, T: 089 00 00 00',
      'href="https://www.deoever.be"',
      'href="https://be.linkedin.com/company/vzw-de-oever"',
      'href="https://www.instagram.com/deoevervzw/"',
      'Partner Agentschap Opgroeien - Jeugdhulp',
      '0413.895.634 | RPR Ondernemingsrechtbank Antwerpen afdeling Hasselt',
      'https://example.github.io/assets/banner-algemeen.png',
      brand.disclaimer,
    ]) {
      const current = full.html.indexOf(fragment);
      expect(current, fragment).toBeGreaterThan(position);
      position = current;
    }
    expect(full.html).toContain('#004259');
    expect(full.html).toContain('#0073a5');
    expect(full.html).toContain('500pt');
    expect(full.html).not.toMatch(/imgmsgen|@\\?\{|Beste,|ctrl\+|style=|<script|<\/?svg/i);
    expect(full.html).not.toContain(raw.mail);
    expect(full.text).toContain(brand.disclaimer);
    expect(full.text).not.toMatch(/<[^>]+>/);
    expect(short.text).toBe(full.identity);
    expect(short.html).not.toMatch(/https:|<img|Partner Agentschap|vertrouwelijk/);
  });
  it('escapes every employee value including telephone numbers', () => {
    const bad = `<img src=x onerror="x">O'Neil & <style>bad</style>`;
    const output = signature(
      normalize(
        {
          ...raw,
          givenName: bad,
          jobTitle: bad,
          streetAddress: bad,
          officeLocation: bad,
          businessPhones: [bad],
          mobilePhone: 'F:' + bad,
        },
        config.CONTACT_LABELS,
      ),
      'internal',
      config,
    );
    expect(output.html).not.toMatch(/<img|<style>bad|onerror="x"/);
    expect(output.html).toContain('&lt;img src=x onerror=&quot;x&quot;&gt;O&#39;Neil &amp;');
    expect(output.html).not.toContain(bad);
    expect(validSignature({ format: 'html', value: output.html }, output)).toBe(true);
  });
  it('aborts rather than sending more than the Office.js maximum', () => {
    expect(() => signature({ ...profile, title: 'A'.repeat(30001) }, 'external', config)).toThrow(
      'size',
    );
  });
});

describe('send checks', () => {
  it.each([short, full])('accepts current $variant signature in HTML and text', (expected) => {
    expect(
      validSignature({ format: 'html', value: '<p>Goedemiddag</p>' + expected.html }, expected),
    ).toBe(true);
    expect(validSignature({ format: 'text', value: 'Goedemiddag\r\n' + expected.text }, expected)).toBe(
      true,
    );
  });
  it('tolerates rewritten layout, wrapped numbers, link formatting and dropped attributes', () => {
    const value = full.html
      .replace(/ id="[^"]+"/g, '')
      .replace(/Sam Voorbeeld/g, 'Sam&nbsp;<b>Voorbeeld</b>')
      .replace(/ 00 /g, '<br>00 ');
    expect(validSignature({ format: 'html', value }, full)).toBe(true);
  });
  it('rejects stale versions, modified, duplicated, deleted or wrong variants', () => {
    for (const value of [
      full.html.replace('doe-signature-1-external', 'doe-signature-0-external'),
      full.html.replace(brand.disclaimer, '...'),
      full.html + full.html,
      short.html,
      '',
      full.html.replace('0470 00 00 01', '0470 00 00 99'),
      full.html.replace('Sam Voorbeeld', 'Example'),
      '<div id="doe-signature-1-external"></div>',
      '<style>' + full.html.replace(/<style>[\s\S]*?<\/style>/, '') + '</style>',
      '<div style="display: none">' + full.html + '</div>',
    ]) {
      expect(validSignature({ format: 'html', value }, full), value.slice(0, 95)).toBe(false);
    }
    expect(validSignature({ format: 'html', value: full.html }, short)).toBe(false);
    expect(validSignature({ format: 'text', value: short.text + '6' }, short)).toBe(false);
    expect(validSignature({ format: 'text', value: full.text }, short)).toBe(false);
  });
  it.each([
    '<blockquote>',
    '<div id="x_divRplyFwdMsg">',
    '<div class="gmail_quote">',
    '<div id="mail-editor-reference-message-container">',
    '<div>Van: Example</div><div>Verzonden: 17 december</div>',
  ])('ignores history starting at %s', (boundary) => {
    expect(validSignature({ format: 'html', value: '<p>Hoi!</p>' + boundary + full.html }, full)).toBe(
      false,
    );
    expect(validSignature({ format: 'html', value: short.html + boundary + full.html }, short)).toBe(
      true,
    );
  });
  it.each([
    'From: Sender\r\nSent: Today',
    'Van: Persoon\nVerzonden: Vandaag',
    '-----Oorspronkelijk bericht-----',
    '> Beste collega',
  ])('ignores quoted text starting with %s', (boundary) => {
    const history = '\r\n' + boundary + '\r\n' + full.text;
    expect(validSignature({ format: 'text', value: history }, full)).toBe(false);
    expect(validSignature({ format: 'text', value: short.text + history }, short)).toBe(true);
  });
});
