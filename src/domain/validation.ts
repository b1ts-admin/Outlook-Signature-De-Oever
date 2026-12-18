import { Parser } from 'htmlparser2';
import { brand } from './brand.ts';
import type { Signature } from './signature.ts';

export type Format = 'html' | 'text';
export interface Body {
  value: string;
  format: Format;
}

interface CurrentMessage {
  text: string;
  markers: string[];
}
const boundaries =
  /(?:divRplyFwdMsg|mail-editor-reference-message-container|replyForwardHeader|gmail_quote|yahoo_quoted|moz-cite-prefix|originalMessage|OutlookMessageHeader)/i;
const oldMessage =
  /(?:^|\n)[ \t]*(?:-{2,}\s*(?:Original Message|Oorspronkelijk bericht|Message d'origine|Doorgestuurd bericht|Forwarded message)\s*-{2,}|(?:From|Van|De)\s*:[^\n]{0,800}\n\s*(?:Sent|Verzonden|Envoy[ée])\s*:|(?:On |Op ).{1,450}(?:wrote|schreef)\s*:|> )/i;
const block = /^(br|div|p|tr|li|hr|h[1-6])$/;
const hidden = /^(style|head|script|template|noscript)$/;

function visibleBody(body: Body, omitMailHistory: boolean): CurrentMessage {
  const markers: { marker: string; offset: number }[] = [];
  let length = 0;
  function append(text: string) {
    const normalized = text.replace(/\r\n?/g, '\n');
    parts.push(normalized);
    length += normalized.length;
  }
  const parts: string[] = [];
  if (body.format === 'html') {
    // Parse as inert data. No DOM, image loads, execution, or message mutation.
    let skip = 0;
    let history = false;
    const parser = new Parser(
      {
        onopentag(name, attrs) {
          if (history) return;
          if (skip) {
            skip++;
            return;
          }
          const id = attrs.id ?? '';
          if (
            omitMailHistory &&
            (name === 'blockquote' || boundaries.test(id) || boundaries.test(attrs.class ?? ''))
          ) {
            history = true;
            return;
          }
          if (
            hidden.test(name) ||
            'hidden' in attrs ||
            /(?:display\s*:\s*none|visibility\s*:\s*hidden)/i.test(attrs.style ?? '')
          ) {
            skip = 1;
            return;
          }
          const marker = /(?:^|_)doe-signature-[a-zA-Z0-9._-]+-(?:internal|external)$/.exec(id);
          if (marker) markers.push({ marker: marker[0].replace(/^_/, ''), offset: length });
          if (block.test(name)) append('\n');
        },
        onclosetag(name) {
          if (history) return;
          if (skip) skip--;
          else if (block.test(name)) append('\n');
        },
        ontext(text) {
          if (!history && !skip) append(text);
        },
      },
      { decodeEntities: true },
    );
    parser.end(body.value);
  } else {
    append(body.value);
  }
  const whole = parts.join('');
  const stop = omitMailHistory ? whole.search(oldMessage) : -1;
  return {
    text: stop < 0 ? whole : whole.slice(0, stop),
    markers: markers.filter((m) => stop < 0 || m.offset < stop).map((m) => m.marker),
  };
}

function compact(value: string): string {
  // Ignore wrapping, nonbreaking spaces and Word's zero-width formatting marks.
  return value.replace(/[\s\u00ad\u200b-\u200f\ufeff]+/g, '').toLowerCase();
}

// Calendar editors have no replace-signature API on the web or new Outlook.
// Check the local description before inserting, allowing agenda text on either side.
export function hasAppointmentSignature(body: Body, names: readonly string[]): boolean {
  const { text, markers } = visibleBody(body, false);
  const visible = compact(text);
  return (
    markers.length > 0 ||
    names.some((name) => name && visible.includes(compact(brand.greeting + name))) ||
    visible.includes(compact(brand.partner + brand.registration + brand.disclaimer))
  );
}

/** A marker alone is never evidence that the employee details are still present. */
export function validSignature(body: Body, expected: Signature): boolean {
  const { text, markers } = visibleBody(body, true);
  if (markers.length > 1 || (markers[0] && markers[0] !== expected.marker)) return false;
  const visible = compact(text);
  const identity = compact(expected.identity);
  const start = visible.indexOf(identity);
  if (start < 0 || visible.indexOf(identity, start + identity.length) >= 0) return false;
  const suffix = visible.slice(start + identity.length);
  if (expected.variant === 'internal') {
    return suffix.length === 0;
  }
  if (body.format === 'text') return visible.includes(compact(expected.text));
  // Outlook rewrites HTML and link targets. Verify the visible corporate text in order.
  return (
    suffix.startsWith('www.deoever.be') &&
    suffix.includes(compact(brand.partner + brand.registration + brand.disclaimer))
  );
}
