import { existsSync, readFileSync } from 'node:fs';
import { parseEnv } from 'node:util';
import type { Configuration, Settings, SharePointSettings } from '../src/config.ts';

export const localUrl = 'https://localhost:3000/';
const templateUrl = 'https://GITHUB_USERNAME.github.io/';
const uuid = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const domain = /^(?=.{1,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/;
export type BuildMode = 'development' | 'production' | 'example' | 'release';

function object(path: string): Record<string, unknown> {
  const value: unknown = JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, ''));
  if (!value || Array.isArray(value) || typeof value !== 'object')
    throw new Error('Expected object in ' + path);
  return value as Record<string, unknown>;
}

export function ensure(test: unknown, detail: string): asserts test {
  if (!test) throw new Error('Invalid or missing ' + detail);
}

export function hostedUrl(url: unknown): string {
  // A single project path is supported for the initial project site. The broker always uses the origin.
  ensure(
    typeof url === 'string' &&
      /^https:\/\/[a-z0-9](?:[a-z0-9-]{0,37}[a-z0-9])?\.github\.io(?:\/[a-z0-9_-][a-z0-9_.-]*)?\/?$/i.test(
        url,
      ),
    'PUBLIC_BASE_URL. Use an HTTPS GitHub Pages root or project URL.',
  );
  const parsed = new URL(url);
  return parsed.href.endsWith('/') ? parsed.href : parsed.href + '/';
}

function sharePoint(value: unknown): SharePointSettings | null {
  if (value === null) return null;
  ensure(!!value && typeof value === 'object' && !Array.isArray(value), 'SHAREPOINT_CONFIG');
  const record = value as Record<string, unknown>;
  const { siteId, personalListId, sharedListId, campaignListId } = record;
  ensure(Object.keys(record).length === 4 && typeof siteId === 'string', 'SHAREPOINT_CONFIG');
  const [host, collection, web, ...rest] = siteId.split(',');
  const guid = (id: unknown): id is string =>
    typeof id === 'string' && uuid.test(id) && !/^0[-0]+$/.test(id);
  ensure(
    host &&
      /^[a-z0-9][a-z0-9-]*\.sharepoint\.com$/i.test(host) &&
      guid(collection) &&
      guid(web) &&
      !rest.length,
    'SHAREPOINT_CONFIG siteId',
  );
  ensure(
    guid(personalListId) &&
      guid(sharedListId) &&
      guid(campaignListId) &&
      new Set([personalListId, sharedListId, campaignListId].map((v) => v.toLowerCase())).size === 3,
    'SHAREPOINT_CONFIG list IDs',
  );
  return { siteId, personalListId, sharedListId, campaignListId };
}

export function validate(data: Record<string, unknown>, mode: BuildMode): Configuration {
  const expected: Record<keyof Settings, true> = {
    ENTRA_TENANT_ID: true,
    ENTRA_CLIENT_ID: true,
    ADDIN_ID: true,
    PUBLIC_BASE_URL: true,
    INTERNAL_EMAIL_DOMAINS: true,
    SHAREPOINT: true,
    PERSONAL_FEATURES: true,
    CAMPAIGN_IMAGE_HOSTS: true,
    CAMPAIGN_LINK_HOSTS: true,
    BOOKING_HOSTS: true,
    HELPDESK_EMAIL: true,
    SEND_VALIDATION_ENABLED: true,
    SEND_VALIDATION_MODE: true,
    AUTO_SIGNATURE_ENABLED: true,
    PROFILE_CACHE_DURATION: true,
    SIGNATURE_TEMPLATE_VERSION: true,
    MANIFEST_VERSION: true,
    CONTACT_LABELS: true,
    BANNER_WIDTH_PT: true,
  };
  ensure(
    Object.keys(data).every((k) => Object.hasOwn(expected, k)),
    'configuration key',
  );
  const get = (key: keyof Settings) => {
    const value = data[key];
    ensure(typeof value === 'string' && value.trim(), key);
    return value.trim();
  };
  const id = get('ADDIN_ID').toLowerCase();
  const client = get('ENTRA_CLIENT_ID');
  const tenant = get('ENTRA_TENANT_ID');
  const example = client === 'YOUR_ENTRA_CLIENT_ID' && tenant === 'YOUR_ENTRA_TENANT_ID';
  ensure(uuid.test(id) && !/^0[-0]+$/.test(id), 'ADDIN_ID');
  if (!example || mode === 'release') {
    ensure(uuid.test(client) && !/^0[-0]+$/.test(client), 'ENTRA_CLIENT_ID');
    ensure(uuid.test(tenant) && !/^0[-0]+$/.test(tenant), 'ENTRA_TENANT_ID');
    ensure(
      new Set([client.toLowerCase(), tenant.toLowerCase(), id]).size === 3,
      'identifiers (use three distinct UUIDs)',
    );
  }
  const base = get('PUBLIC_BASE_URL');
  const url =
    mode === 'development'
      ? localUrl
      : base === templateUrl && example && mode !== 'release'
        ? templateUrl
        : hostedUrl(base);
  const domains = data.INTERNAL_EMAIL_DOMAINS;
  function hosts(key: 'CAMPAIGN_IMAGE_HOSTS' | 'CAMPAIGN_LINK_HOSTS' | 'BOOKING_HOSTS'): string[] {
    const values = data[key];
    ensure(
      Array.isArray(values) &&
        values.every((v) => typeof v === 'string' && domain.test(v.toLowerCase())),
      key,
    );
    return [...new Set<string>(values.map((v: string) => v.toLowerCase()))];
  }
  const features = data.PERSONAL_FEATURES;
  ensure(
    Array.isArray(features) &&
      features.every((f) => ['hours', 'absence', 'bookings', 'note'].includes(f)),
    'PERSONAL_FEATURES',
  );
  ensure(
    Array.isArray(domains) &&
      domains.length &&
      domains.every((d) => typeof d === 'string' && domain.test(d.trim().toLowerCase())),
    'INTERNAL_EMAIL_DOMAINS',
  );
  const email = get('HELPDESK_EMAIL');
  ensure(
    /^[a-z0-9._+-]+@[a-z0-9.-]+$/i.test(email) && domain.test(email.split('@')[1]?.toLowerCase() ?? ''),
    'HELPDESK_EMAIL',
  );
  ensure(typeof data.SEND_VALIDATION_ENABLED === 'boolean', 'SEND_VALIDATION_ENABLED');
  ensure(typeof data.AUTO_SIGNATURE_ENABLED === 'boolean', 'AUTO_SIGNATURE_ENABLED');
  const send = get('SEND_VALIDATION_MODE');
  ensure(send === 'PromptUser' || send === 'SoftBlock' || send === 'Block', 'SEND_VALIDATION_MODE');
  const ttl = data.PROFILE_CACHE_DURATION;
  ensure(
    typeof ttl === 'number' && Number.isInteger(ttl) && ttl >= 0 && ttl <= 86400,
    'PROFILE_CACHE_DURATION (seconds, 0 to 86400)',
  );
  const version = get('SIGNATURE_TEMPLATE_VERSION');
  ensure(/^[a-z0-9][a-z0-9._-]{0,30}$/i.test(version), 'SIGNATURE_TEMPLATE_VERSION');
  const manifest = get('MANIFEST_VERSION');
  ensure(
    /^\d{1,5}(\.\d{1,5}){3}$/.test(manifest) &&
      manifest.split('.').every((p) => +p < 65536) &&
      +manifest.split('.')[0]! > 0,
    'MANIFEST_VERSION',
  );
  const width = data.BANNER_WIDTH_PT;
  ensure(
    typeof width === 'number' && Number.isInteger(width) && width >= 100 && width <= 800,
    'BANNER_WIDTH_PT',
  );
  const labels = data.CONTACT_LABELS;
  ensure(labels && typeof labels === 'object' && !Array.isArray(labels), 'CONTACT_LABELS');
  const entries = Object.entries(labels);
  ensure(
    entries.every(
      ([key, label]) =>
        /^[A-Za-z][A-Za-z0-9_-]{0,15}$/.test(key) &&
        typeof label === 'string' &&
        label.trim() &&
        label.length <= 60 &&
        !/[|:\r\n<>]/.test(label),
    ),
    'CONTACT_LABELS mapping',
  );
  return {
    ENTRA_TENANT_ID: tenant,
    ENTRA_CLIENT_ID: client,
    ADDIN_ID: id,
    PUBLIC_BASE_URL: url,
    INTERNAL_EMAIL_DOMAINS: [...new Set<string>(domains.map((d: string) => d.trim().toLowerCase()))],
    SHAREPOINT: sharePoint(data.SHAREPOINT),
    PERSONAL_FEATURES: [...new Set<Settings['PERSONAL_FEATURES'][number]>(features)],
    CAMPAIGN_IMAGE_HOSTS: hosts('CAMPAIGN_IMAGE_HOSTS'),
    CAMPAIGN_LINK_HOSTS: hosts('CAMPAIGN_LINK_HOSTS'),
    BOOKING_HOSTS: hosts('BOOKING_HOSTS'),
    HELPDESK_EMAIL: email,
    SEND_VALIDATION_ENABLED: data.SEND_VALIDATION_ENABLED,
    SEND_VALIDATION_MODE: send,
    AUTO_SIGNATURE_ENABLED: data.AUTO_SIGNATURE_ENABLED,
    PROFILE_CACHE_DURATION: ttl,
    SIGNATURE_TEMPLATE_VERSION: version,
    MANIFEST_VERSION: manifest,
    CONTACT_LABELS: Object.fromEntries(entries) as Record<string, string>,
    BANNER_WIDTH_PT: width,
    configured: !example,
  };
}

export function settings(mode: BuildMode): Configuration {
  const data = object('config/settings.json');
  if (mode === 'example') {
    Object.assign(data, {
      ENTRA_TENANT_ID: 'YOUR_ENTRA_TENANT_ID',
      ENTRA_CLIENT_ID: 'YOUR_ENTRA_CLIENT_ID',
      PUBLIC_BASE_URL: 'https://example.github.io/',
    });
  } else {
    if (existsSync('config/local.json')) Object.assign(data, object('config/local.json'));
    const env = {
      ...(existsSync('.env') ? parseEnv(readFileSync('.env', 'utf8')) : {}),
      ...process.env,
    };
    for (const key of ['ENTRA_TENANT_ID', 'ENTRA_CLIENT_ID', 'PUBLIC_BASE_URL']) {
      if (env[key]) data[key] = env[key];
    }
    if (env.SHAREPOINT_CONFIG?.trim()) {
      try {
        data.SHAREPOINT = JSON.parse(env.SHAREPOINT_CONFIG);
      } catch {
        throw new Error('Invalid SHAREPOINT_CONFIG JSON');
      }
    }
  }
  return validate(data, mode);
}
