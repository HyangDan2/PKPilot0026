/**
 * Base64 — 계약 요청(JSON)에 바이너리(이미지 교체 등)를 싣기 위한 순수 구현.
 *
 * `atob`/`btoa`는 DOM·Node 양쪽에 있지만 standard library 타입(DOM lib)에 의존하므로
 * 공용 패키지에서는 쓰지 않는다. 여기서는 문자표만으로 인코딩/디코딩한다.
 */

import { PackageError } from './errors.js';

const ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

const LOOKUP: Readonly<Record<string, number>> = Object.fromEntries(
  [...ALPHABET].map((char, index) => [char, index]),
);

export function encodeBase64(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const b0 = bytes[i]!;
    const b1 = bytes[i + 1];
    const b2 = bytes[i + 2];
    out += ALPHABET[b0 >> 2];
    out += ALPHABET[((b0 & 0x03) << 4) | ((b1 ?? 0) >> 4)];
    out += b1 === undefined ? '=' : ALPHABET[((b1 & 0x0f) << 2) | ((b2 ?? 0) >> 6)];
    out += b2 === undefined ? '=' : ALPHABET[b2 & 0x3f];
  }
  return out;
}

export function decodeBase64(input: string): Uint8Array {
  const clean = input.replace(/[\s\r\n\t]/g, '');
  if (clean.length === 0) return new Uint8Array(0);
  if (!/^[A-Za-z0-9+/]*={0,2}$/.test(clean) || clean.length % 4 !== 0) {
    throw new PackageError('UNSUPPORTED_VALUE', 'Base64 문자열이 올바르지 않다');
  }
  const padding = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const body = padding > 0 ? clean.slice(0, -padding) : clean;
  const out = new Uint8Array((body.length * 3) >> 2);
  let index = 0;
  let buffer = 0;
  let bits = 0;
  for (const char of body) {
    const value = LOOKUP[char];
    if (value === undefined) throw new PackageError('UNSUPPORTED_VALUE', `Base64 문자 ${char}가 올바르지 않다`);
    buffer = (buffer << 6) | value;
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      out[index] = (buffer >> bits) & 0xff;
      index += 1;
    }
  }
  return out.slice(0, index);
}

/* ------------------------------------------------------------------------- */
/* 이미지 시그니처                                                             */
/* ------------------------------------------------------------------------- */

const IMAGE_SIGNATURES: ReadonlyArray<{ contentType: string; bytes: number[] }> = [
  { contentType: 'image/png', bytes: [0x89, 0x50, 0x4e, 0x47] },
  { contentType: 'image/jpeg', bytes: [0xff, 0xd8, 0xff] },
  { contentType: 'image/gif', bytes: [0x47, 0x49, 0x46, 0x38] },
  { contentType: 'image/bmp', bytes: [0x42, 0x4d] },
];

/**
 * 교체 바이트가 파트의 콘텐츠 타입과 같은 포맷인지 확인한다.
 * 알려진 시그니처가 없는 타입(EMF 등)은 검사하지 않고 통과시킨다.
 */
export function assertImageMatchesContentType(bytes: Uint8Array, contentType: string | null): void {
  if (contentType === 'image/webp') {
    if (!(bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46)) {
      throw new PackageError('UNSUPPORTED_VALUE', 'WebP 시그니처가 아니다');
    }
    return;
  }
  const expected = IMAGE_SIGNATURES.find((entry) => entry.contentType === contentType);
  if (!expected) return;
  if (bytes.length < expected.bytes.length || expected.bytes.some((value, index) => bytes[index] !== value)) {
    throw new PackageError('UNSUPPORTED_VALUE', `${contentType} 시그니처와 다른 바이트다`);
  }
}
