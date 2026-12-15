import { toByteArray } from 'base64-js';

export function decodeBytes(value: string): Uint8Array {
  const clean = value.replace(/[\t\n\r ]/g, '');
  if (!/^[a-zA-Z0-9+/]*={0,2}$/.test(clean) || clean.length % 4 === 1) throw new Error('Invalid base64');
  return toByteArray(clean.padEnd(Math.ceil(clean.length / 4) * 4, '='));
}

export function unicode(bytes: Uint8Array): string {
  let escaped = '';
  for (const byte of bytes) escaped += '%' + byte.toString(16).padStart(2, '0');
  return decodeURIComponent(escaped);
}
