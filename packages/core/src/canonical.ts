/**
 * 정규 JSON · 다이제스트 — 런타임 패리티(A503)의 비교 기준.
 *
 * 같은 문서·같은 명령이면 Node·브라우저·Worker가 **같은 문자열**을 만들어야 한다.
 * `JSON.stringify`는 키 순서·`undefined`·`Uint8Array` 처리가 엔진마다/호출마다 달라질 수
 * 있으므로, 비교용 직렬화를 여기서 하나로 고정한다.
 *
 * 규칙:
 *  - 객체 키는 유니코드 코드포인트 오름차순으로 정렬한다.
 *  - `undefined`·함수·심볼 속성은 뺀다(JSON과 같다).
 *  - `Uint8Array`는 `{"$bytes":"<hex>"}`로 쓴다 — 바이트도 비교 가능하게.
 *  - `NaN`·`Infinity`는 `null`(JSON과 같다).
 *  - 배열 순서는 보존한다(엔진이 만든 순서가 계약의 일부).
 */

import { sha256Hex } from './sha256.js';

export type CanonicalValue =
  | null
  | boolean
  | number
  | string
  | CanonicalValue[]
  | { [key: string]: CanonicalValue };

function hex(bytes: Uint8Array): string {
  let out = '';
  for (const byte of bytes) out += byte.toString(16).padStart(2, '0');
  return out;
}

function canonicalize(value: unknown, seen: WeakSet<object>): CanonicalValue {
  if (value === null) return null;
  const type = typeof value;
  if (type === 'boolean' || type === 'string') return value as CanonicalValue;
  if (type === 'number') {
    const numeric = value as number;
    return Number.isFinite(numeric) ? numeric : null;
  }
  if (type === 'bigint') return (value as bigint).toString();
  if (type === 'undefined' || type === 'function' || type === 'symbol') return null;
  if (value instanceof Uint8Array) return { $bytes: hex(value) };
  if (Array.isArray(value)) {
    if (seen.has(value)) return '[circular]';
    seen.add(value);
    const list = value.map((entry) => canonicalize(entry, seen));
    seen.delete(value);
    return list;
  }
  if (value instanceof Date) return value.toISOString();
  if (type === 'object') {
    const record = value as Record<string, unknown>;
    if (seen.has(record)) return '[circular]';
    seen.add(record);
    const out: Record<string, CanonicalValue> = {};
    for (const key of Object.keys(record).sort()) {
      const entry = record[key];
      if (entry === undefined || typeof entry === 'function' || typeof entry === 'symbol') continue;
      out[key] = canonicalize(entry, seen);
    }
    seen.delete(record);
    return out;
  }
  return String(value);
}

/** 비교·해시용 정규 JSON 문자열. 같은 값이면 런타임이 달라도 같은 문자열이다. */
export function canonicalJson(value: unknown): string {
  return JSON.stringify(canonicalize(value, new WeakSet()));
}

/** UTF-8 인코딩 — `TextEncoder` 전역에 의존하지 않는다(런타임 중립). */
export function utf8Bytes(text: string): Uint8Array {
  const out: number[] = [];
  for (let i = 0; i < text.length; i += 1) {
    let code = text.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff && i + 1 < text.length) {
      const low = text.charCodeAt(i + 1);
      if (low >= 0xdc00 && low <= 0xdfff) {
        code = ((code - 0xd800) << 10) + (low - 0xdc00) + 0x10000;
        i += 1;
      }
    }
    if (code < 0x80) {
      out.push(code);
    } else if (code < 0x800) {
      out.push(0xc0 | (code >> 6), 0x80 | (code & 0x3f));
    } else if (code < 0x10000) {
      out.push(0xe0 | (code >> 12), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
    } else {
      out.push(
        0xf0 | (code >> 18),
        0x80 | ((code >> 12) & 0x3f),
        0x80 | ((code >> 6) & 0x3f),
        0x80 | (code & 0x3f),
      );
    }
  }
  return Uint8Array.from(out);
}

/**
 * 비교용 다이제스트에서 빼는 키 — 실행 계측값이다. 계약 값(문서·객체·결과)이 아니라
 * "얼마나 걸렸나"이므로 런타임 간 비교의 대상이 아니다(워크오더 Part 6: 비결정 메타데이터 분리).
 */
export const VOLATILE_DIGEST_KEYS: readonly string[] = ['durationMs', 'startedAt', 'finishedAt', 'generatedAt'];

function stripVolatile(value: unknown): unknown {
  if (Array.isArray(value)) return value.map((entry) => stripVolatile(entry));
  if (value === null || typeof value !== 'object') return value;
  if (value instanceof Uint8Array) return value;
  const record = value as Record<string, unknown>;
  const out: Record<string, unknown> = {};
  for (const [key, entry] of Object.entries(record)) {
    if (VOLATILE_DIGEST_KEYS.includes(key)) continue;
    out[key] = stripVolatile(entry);
  }
  return out;
}

/** 정규 JSON의 sha256(hex). */
export function digestJson(value: unknown): string {
  return sha256Hex(utf8Bytes(canonicalJson(value)));
}

/**
 * **비교용** 다이제스트 — 실행 시간 같은 비결정 키를 뺀 값의 sha256.
 * 같은 문서·같은 명령이면 런타임이 달라도 같은 값이어야 하는 것에만 쓴다.
 */
export function digestStable(value: unknown): string {
  return digestJson(stripVolatile(value));
}

/** 바이트의 sha256(hex). */
export function digestBytes(bytes: Uint8Array): string {
  return sha256Hex(bytes);
}

/** 정렬된 문자열 배열 — 집합 비교용. */
export function sortedStrings(values: Iterable<string>): string[] {
  return [...new Set(values)].sort();
}
