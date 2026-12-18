import type { Configuration } from '../config.ts';
import { brand } from './brand.ts';
import type { Additions, Campaign } from './customization.ts';
import { AddinError } from './errors.ts';
import type { Variant } from './identity.ts';
import type { Profile } from './profile.ts';

export interface Signature {
  variant: Variant;
  marker: string;
  html: string;
  text: string;
  /** Text common to both variants, used without a DOM by the send check. */
  identity: string;
  textIdentity: string;
  links: string[];
  campaignImage: string;
}

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function details(profile: Profile): string[] {
  const lines: string[] = [];
  if (profile.sharedEmail) lines.push(profile.sharedEmail);
  for (const { address, telephone, mobile } of profile.locations) {
    if (mobile) lines.push(`M: ${mobile}`);
    if (address) lines.push([address, telephone ? `T: ${telephone}` : ''].filter(Boolean).join(', '));
    else if (telephone) lines.push(`T: ${telephone}`);
  }
  lines.push(...profile.otherAddresses);
  for (const { label, number } of [...profile.otherPhones, ...profile.namedContacts]) {
    lines.push(`${label}: ${number}`);
  }
  return lines;
}

// Office documents internal stylesheets for setSignatureAsync. The HTML attributes
// preserve the essential hierarchy and colours even if a mail client strips the sheet.
function styles(points: number): string {
  return `<style>
.doe-signature{font-family:Montserrat,Arial,sans-serif;font-size:medium;line-height:1.35;color:#004259;overflow-wrap:anywhere}
.doe-signature p{margin:0 0 12px}
.doe-signature .doe-greeting{color:#222}
.doe-signature .doe-title,.doe-signature .doe-details{font-size:small}
.doe-signature .doe-web{font-size:small;text-decoration:none;color:#004259}
.doe-signature .doe-legal{font-size:x-small;line-height:1.35;vertical-align:middle}
.doe-signature .doe-table{margin:5px 0;max-width:${points}pt}
.doe-signature .doe-banner{display:block;width:${points}pt;max-width:100%;height:auto}
.doe-signature .doe-notice{margin:8px 0 0;font-size:xx-small;line-height:1.4;text-align:justify;color:gray;max-width:${points}pt}
</style>`;
}

function banner(settings: Configuration, campaign?: Campaign): string {
  const width = Math.round((settings.BANNER_WIDTH_PT * 4) / 3);
  const src = campaign?.banner || settings.PUBLIC_BASE_URL + 'assets/banner-algemeen.png';
  const alt = campaign?.banner ? campaign.alt : 'De Oever – Focus op de toekomst, gedreven door passie';
  const image = `<img class="doe-banner" width="${width}" border="0" alt="${escapeHtml(alt)}" src="${escapeHtml(src)}">`;
  return campaign?.banner && campaign.link
    ? `<a href="${escapeHtml(campaign.link)}">${image}</a>`
    : image;
}

function footer(settings: Configuration, campaign?: Campaign): string {
  const imageBase = escapeHtml(settings.PUBLIC_BASE_URL + 'assets/');
  const links = [
    ['LinkedIn', brand.linkedin, 'linkedin'],
    ['Instagram', brand.instagram, 'instagram'],
  ] as const;
  const social = links
    .map(
      ([name, href, icon]) =>
        `<a href="${href}"><img width="20" height="20" border="0" alt="${name}" src="${imageBase}${icon}.png"></a>`,
    )
    .join('&nbsp;');
  return (
    `<a class="doe-web" href="${brand.website}"><font size="2" color="#004259"><strong>www.deoever.be</strong></font></a>` +
    `<table class="doe-table" role="presentation" border="0" cellpadding="0" cellspacing="0"><tbody><tr>` +
    `<td width="56" valign="middle" nowrap>${social}</td>` +
    `<td class="doe-legal" valign="middle"><font size="1" color="#004259"><strong>${brand.partner}</strong></font><br>` +
    `<font size="1" color="#0073a5">${brand.registration}</font></td></tr></tbody></table>` +
    banner(settings, campaign) +
    `<p class="doe-notice"><font size="1" color="gray">${brand.disclaimer}</font></p>`
  );
}

export function signature(
  profile: Profile,
  variant: Variant,
  settings: Configuration,
  extra: Additions = { lines: [], bookings: '' },
): Signature {
  const marker = `doe-signature-${settings.SIGNATURE_TEMPLATE_VERSION}${extra.campaign?.banner ? '-campaign' : ''}-${variant}`;
  const lines = details(profile);
  const base = [brand.greeting, '', profile.name, profile.title, ...lines]
    .filter((s, i) => s || i === 1)
    .join('\r\n');
  const external = variant === 'external';
  const campaign = extra.campaign;
  const links: string[] = [];
  const visible: string[] = [];
  const plain: string[] = [];
  const custom: string[] = [];
  function row(label: string, url?: string) {
    if (!label) return;
    visible.push(label);
    plain.push(url ? label + ': ' + url : label);
    const safe = escapeHtml(label);
    if (url) links.push(url);
    custom.push(url ? `<a href="${escapeHtml(url)}"><font color="#0073a5">${safe}</font></a>` : safe);
  }
  for (const line of extra.lines) row(line);
  if (extra.bookings) row('Maak een afspraak met mij', extra.bookings);
  if (campaign?.greeting) row(campaign.greeting);
  if (campaign?.link) row(campaign.label, campaign.link);
  if (campaign?.banner && !campaign.link && !campaign.greeting) plain.push(campaign.alt);
  const identity = [base, ...visible].join('\r\n');
  const textIdentity = [base, ...plain].join('\r\n');
  const text = external
    ? [
        textIdentity,
        '',
        brand.website,
        `LinkedIn: ${brand.linkedin}`,
        `Instagram: ${brand.instagram}`,
        brand.partner,
        brand.registration,
        '',
        brand.disclaimer,
      ].join('\r\n')
    : textIdentity;
  const title = profile.title
    ? `<br><font class="doe-title" color="#0073a5" size="2">${escapeHtml(profile.title)}</font>`
    : '';
  const contacts = lines.length
    ? `<br><font class="doe-details" color="#004259" size="2">${lines.map(escapeHtml).join('<br>')}</font>`
    : '';
  const html =
    `<div class="doe-signature" id="${escapeHtml(marker)}" lang="nl-BE">${styles(settings.BANNER_WIDTH_PT)}` +
    `<p class="doe-greeting">${brand.greeting}</p>` +
    `<p><font size="3" color="#004259"><strong>${escapeHtml(profile.name)}</strong></font>${title}${contacts}</p>` +
    (custom.length ? `<p><font size="2" color="#004259">${custom.join('<br>')}</font></p>` : '') +
    (external ? footer(settings, campaign) : campaign?.banner ? banner(settings, campaign) : '') +
    '</div>';
  if (html.length > 30_000 || text.length > 30_000) throw new AddinError('size');
  return {
    html,
    text,
    identity,
    textIdentity,
    links,
    campaignImage: campaign?.banner ?? '',
    marker,
    variant,
  };
}
