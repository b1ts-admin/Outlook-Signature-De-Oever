import { describe, it, expect } from 'vitest';
import actual from './fixture-settings.json' with { type: 'json' };
import lists from './fixture-sharepoint.json' with { type: 'json' };
import { validate, localUrl, hostedUrl } from '../scripts/settings.ts';
import { manifest, allowlist } from '../scripts/manifest.ts';
import { config } from '../src/config.ts';

const defaults = {
  ...actual,
  ENTRA_TENANT_ID: 'YOUR_ENTRA_TENANT_ID',
  ENTRA_CLIENT_ID: 'YOUR_ENTRA_CLIENT_ID',
  PUBLIC_BASE_URL: 'https://GITHUB_USERNAME.github.io/',
};
describe('public settings and manifest rendering', () => {
  it('accepts a single site and three distinct list IDs without an Outlook manifest change', () => {
    const connected = validate({ ...actual, SHAREPOINT: lists }, 'release');
    expect(connected.SHAREPOINT).toEqual(lists);
    expect(manifest(connected)).toEqual(manifest(validate(actual, 'release')));
    for (const invalid of [
      { siteId: 'example.sharepoint.com' },
      { siteId: lists.siteId.replace('example.sharepoint.com', 'example.sharepoint.com@outside.test') },
      { siteId: lists.siteId + '/items' },
      { sharedListId: lists.personalListId },
      { personalListId: '00000000-0000-0000-0000-000000000000' },
      { campaignListId: 'invalid' },
      { clientSecret: 'x' },
    ])
      expect(() => validate({ ...actual, SHAREPOINT: { ...lists, ...invalid } }, 'release')).toThrow(
        'SHAREPOINT_CONFIG',
      );
    for (const invalid of [
      { PERSONAL_FEATURES: ['arbitrary'] },
      { BOOKING_HOSTS: ['*'] },
      { CAMPAIGN_IMAGE_HOSTS: ['https://example.test'] },
      { CAMPAIGN_LINK_HOSTS: ['good.test@external.test'] },
    ])
      expect(() => validate({ ...actual, ...invalid }, 'release')).toThrow();
  });
  it('derives development and production manifests from exactly the same configuration', () => {
    const dev = validate(actual, 'development');
    const prod = validate(actual, 'release');
    expect(dev.PUBLIC_BASE_URL).toBe(localUrl);
    const xml = manifest(prod);
    expect(manifest(dev).replaceAll(localUrl, prod.PUBLIC_BASE_URL)).toBe(xml);
    expect(xml).toContain(`<Id>${defaults.ADDIN_ID}</Id>`);
    expect(xml).toContain(`<Version>${defaults.MANIFEST_VERSION}</Version>`);
    expect(xml).toContain('<DefaultLocale>nl-BE</DefaultLocale>');
    expect(xml).toContain('<Permissions>ReadWriteItem</Permissions>');
    expect(xml).toContain('xsi:type="VersionOverridesV1_1"');
    expect(xml.match(/<SupportsSharedFolders>/g)).toHaveLength(1);
    expect(xml.split('xsi:type="VersionOverridesV1_1"')[1]).toMatch(
      /<DesktopFormFactor>\s*<SupportsSharedFolders>true<\/SupportsSharedFolders>\s*<FunctionFile/,
    );
    expect(xml).toContain('<Override type="javascript" resid="Events.Js"/>');
    expect(xml).toContain('ItemType="Appointment" FormType="Edit"');
    expect(xml.match(/xsi:type="AppointmentOrganizerCommandSurface"/g)).toHaveLength(2);
    expect(xml.match(/id="DeOever.CalendarPane"/g)).toHaveLength(2);
    expect(xml.match(/xsi:type="MessageComposeCommandSurface"/g)).toHaveLength(2);
    expect(xml).not.toMatch(
      /AppointmentAttendeeCommandSurface|OnAppointment|OnNewAppointment|AppendOnSend/,
    );
    expect(xml).toContain('Type="OnMessageSend" FunctionName="onMessageSend" SendMode="PromptUser"');
    expect(xml).not.toMatch(
      /localhost|ReadWriteMailbox|WebApplicationInfo|NestedAppAuth|ItemSend|Contoso/,
    );
    expect(allowlist(dev)).toEqual({ allowed: ['https://localhost:3000/events.js'] });
    expect(allowlist(prod)).toEqual({ allowed: ['https://example.github.io/events.js'] });
    const ids = new Set(Array.from(xml.matchAll(/ id="([^"]+)"/g), (m) => m[1]));
    for (const match of xml.matchAll(/ resid="([^"]+)"/g)) expect(ids.has(match[1])).toBe(true);
  });
  it('keeps the project path in resources while the broker stays on the origin', () => {
    const project = hostedUrl('https://Example.github.io/Signature-App');
    expect(project).toBe('https://example.github.io/Signature-App/');
    const settings = validate({ ...actual, PUBLIC_BASE_URL: project }, 'release');
    expect(allowlist(settings)).toEqual({ allowed: [project + 'events.js'] });
    expect(manifest(settings)).toContain(project + 'runtime.html');
    expect(new URL(project).host).toBe('example.github.io');
  });
  it.each([
    'http://example.github.io',
    'https://github_username.github.io',
    'https://test.github.io/a/b',
    'https://other.invalid',
    'https://a.github.io/../',
    'https://x.github.io/?key=private',
    'https://x.github.io/\\u0022',
  ])('rejects invalid public base %s', (url) => {
    expect(() => hostedUrl(url)).toThrow('PUBLIC_BASE_URL');
  });
  it('gates release and rejects partial setup and unsafe values', () => {
    expect(validate({ ...defaults }, 'production').configured).toBe(false);
    expect(() => validate({ ...defaults }, 'release')).toThrow('ENTRA_CLIENT_ID');
    expect(() =>
      validate({ ...defaults, ENTRA_TENANT_ID: actual.ENTRA_TENANT_ID }, 'production'),
    ).toThrow();
    for (const invalid of [
      { HELPDESK_EMAIL: 'mail@a.be?subject=test' },
      { PROFILE_CACHE_DURATION: -1 },
      { INTERNAL_EMAIL_DOMAINS: ['*.example.test'] },
      { AUTO_SIGNATURE_ENABLED: 'true' },
      { SEND_VALIDATION_MODE: 'invalid' },
      { SIGNATURE_TEMPLATE_VERSION: '<v>' },
      { MANIFEST_VERSION: '2.0.0' },
      { CONTACT_LABELS: { F: '<bad>' } },
      { ADDIN_ID: actual.ENTRA_CLIENT_ID },
      { CLIENT_SECRET: 'never' },
    ]) {
      expect(() => validate({ ...actual, ...invalid }, 'release')).toThrow();
    }
  });
  it('normalizes domain settings and supports send mode changes', () => {
    const current = validate(
      {
        ...actual,
        INTERNAL_EMAIL_DOMAINS: ['DEOEVER.be', ' deoever.be ', 'partner.be'],
        SEND_VALIDATION_MODE: 'SoftBlock',
      },
      'release',
    );
    expect(current.INTERNAL_EMAIL_DOMAINS).toEqual(['deoever.be', 'partner.be']);
    expect(manifest(current)).toContain('SendMode="SoftBlock"');
  });
  it('removes disabled events including their launch point when all are disabled', () => {
    expect(manifest({ ...config, SEND_VALIDATION_ENABLED: false })).not.toContain('OnMessageSend');
    const manual = { ...config, AUTO_SIGNATURE_ENABLED: false };
    expect(manifest(manual)).not.toContain('OnNewMessageCompose');
    expect(manifest(manual)).toContain('DefaultMinVersion="1.12"');
    const off = { ...manual, SEND_VALIDATION_ENABLED: false };
    expect(manifest(off)).not.toMatch(/LaunchEvent|<Runtimes>/);
    expect(allowlist(off)).toEqual({ allowed: [] });
  });
});
