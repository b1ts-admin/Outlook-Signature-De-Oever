import { fromByteArray } from 'base64-js';
import { decodeBytes, unicode } from '../domain/encoding.ts';

// esbuild injects local bindings for codecs used by bundled libraries in JS-only hosts.
// Do not modify the host's globals or provide substitutes for the authentication broker or cryptography.
const host = typeof globalThis === 'undefined' ? undefined : globalThis;
export const atob =
  host?.atob?.bind(host) ??
  ((input: string) => {
    let text = '';
    for (const byte of decodeBytes(input)) text += String.fromCharCode(byte);
    return text;
  });
export const btoa =
  host?.btoa?.bind(host) ??
  ((input: string) => {
    if (/[\u0100-\uffff]/.test(input)) throw new Error('Invalid binary string');
    return fromByteArray(Uint8Array.from(input, (c) => c.charCodeAt(0)));
  });
export const TextDecoder =
  host?.TextDecoder ??
  class {
    decode(bytes = new Uint8Array()): string {
      return unicode(bytes);
    }
  };
export const TextEncoder =
  host?.TextEncoder ??
  class {
    encode(text = ''): Uint8Array {
      const binary = encodeURIComponent(text).replace(/%([a-f\d]{2})/gi, (_, hex: string) =>
        String.fromCharCode(Number.parseInt(hex, 16)),
      );
      return Uint8Array.from(binary, (c) => c.charCodeAt(0));
    }
  };
