/**
 * Stable Object Reference — 객체를 문서 리비전과 무관하게 지목하는 문자열.
 *
 * 왜 필요한가: `(slideIndex, shapeId)`나 `(partName, paragraphIndex)`는 편집이 진행되면
 * 흔들린다(슬라이드 이동, 문단 삽입). Workbench·CLI·향후 MCP가 "아까 그 객체"를 다시
 * 지목하려면 **문자열 하나로 왕복**할 수 있어야 한다.
 *
 * 규칙(WO-0002A A207에서 확정, WO-0003A A307에서 수명주기 관리):
 *  - 형식: `pkref1:<format>:<kind>:<partName>?<key>=<value>&…`
 *  - 로케이터 키는 사전순으로 직렬화한다(같은 객체 → 항상 같은 문자열).
 *  - 값은 `encodeURIComponent`로 이스케이프한다(파트 이름은 OPC 규약상 `:`·`?`를 쓰지 않는다).
 *  - 참조는 **문서 안에서의 주소**다. 문서가 바뀌면 같은 문자열이 다른 객체를 가리킬 수
 *    있으므로, 호출자는 `objectId`·리비전과 함께 검증해야 한다(`ref.check`).
 *
 * 순수 TypeScript — DOM·Node.js API를 쓰지 않는다.
 */

import type { DocumentFormat } from './format.js';
import type { ObjectIdentity, ObjectKind, ObjectLocator } from './identity.js';

export const OBJECT_REF_PREFIX = 'pkref1' as const;

export interface ObjectReferenceParts {
  format: DocumentFormat;
  kind: ObjectKind;
  partName: string;
  locator: ObjectLocator;
}

/**
 * 참조 해석 결과 — 삭제·이동 뒤에도 호출자가 현재 상태를 판단할 수 있게 한다.
 *
 * WO-0003A A307: `status`가 수명주기를 말한다.
 *  - `valid`       : 같은 객체가 같은 주소에 있다.
 *  - `moved`       : 객체는 살아 있지만 주소가 바뀌었다(문단 삽입/삭제, 슬라이드 이동).
 *                    `canonicalRef`가 지금 유효한 참조다.
 *  - `invalidated` : 객체가 사라졌거나 하나로 특정할 수 없다. `reason` 참고.
 */
export type ReferenceStatus = 'valid' | 'moved' | 'invalidated';

export interface ResolvedObjectReference {
  found: boolean;
  ref: string;
  partName: string;
  kind: string;
  /** pptx 슬라이드 위치(있으면). */
  slideIndex: number | null;
  shapeId: string | null;
  text: string | null;
  /** 수명주기 판정 — `resolveReference`는 `found`만 채우고, `ref.check`가 채운다. */
  status?: ReferenceStatus;
  /** `moved`/`invalidated`의 사유(예: `index-shifted`, `ambiguous`, `not-found`). */
  reason?: string;
  /** 지금 유효한 참조(가장 안정적인 주소로 재발급). */
  canonicalRef?: string;
  /** 판정 시점의 문서 리비전. */
  revision?: string;
}

/** `ref.check`/`ref.refresh`의 반환 — 호출자가 그대로 저장·표시할 수 있는 형태. */
export interface ObjectReferenceCheck extends ResolvedObjectReference {
  status: ReferenceStatus;
  /** `true`면 호출자가 `canonicalRef`로 갱신해 저장해야 한다. */
  outdated: boolean;
  previousRef: string;
}

function encodeValue(value: string | number | boolean): string {
  return encodeURIComponent(String(value));
}

function decodeValue(value: string): string | number | boolean {
  const decoded = decodeURIComponent(value);
  if (decoded === 'true') return true;
  if (decoded === 'false') return false;
  if (decoded.length > 0 && /^-?\d+(\.\d+)?$/.test(decoded)) return Number(decoded);
  return decoded;
}

/** 객체 하나의 안정 참조 문자열. 로케이터 키 순서에 의존하지 않는다. */
export function formatObjectRef(input: ObjectReferenceParts): string {
  const keys = Object.keys(input.locator).sort();
  const query = keys
    .map((key) => `${encodeURIComponent(key)}=${encodeValue(input.locator[key]!)}`)
    .join('&');
  return `${OBJECT_REF_PREFIX}:${input.format}:${input.kind}:${input.partName}?${query}`;
}

/** `ObjectIdentity`에서 바로 참조를 만든다. */
export function objectRef(format: DocumentFormat, object: ObjectIdentity): string {
  return formatObjectRef({
    format,
    kind: object.kind,
    partName: object.partName,
    locator: object.locator,
  });
}

/** 참조 문자열을 해석한다. 형식이 아니면 `null`(예외를 던지지 않는다). */
export function parseObjectRef(ref: string): ObjectReferenceParts | null {
  if (!ref.startsWith(`${OBJECT_REF_PREFIX}:`)) return null;
  const rest = ref.slice(OBJECT_REF_PREFIX.length + 1);
  const queryAt = rest.indexOf('?');
  const head = queryAt >= 0 ? rest.slice(0, queryAt) : rest;
  const query = queryAt >= 0 ? rest.slice(queryAt + 1) : '';
  const headParts = head.split(':');
  if (headParts.length !== 3) return null;
  const [format, kind, partName] = headParts as [string, string, string];
  if (format !== 'pptx' && format !== 'docx' && format !== 'xlsx') return null;
  if (partName.length === 0) return null;
  const locator: Record<string, string | number | boolean> = {};
  if (query.length > 0) {
    for (const pair of query.split('&')) {
      if (pair.length === 0) continue;
      const eq = pair.indexOf('=');
      if (eq <= 0) return null;
      try {
        locator[decodeURIComponent(pair.slice(0, eq))] = decodeValue(pair.slice(eq + 1));
      } catch {
        return null;
      }
    }
  }
  return { format, kind: kind as ObjectKind, partName, locator };
}

/** 두 참조가 같은 객체를 가리키는가(키 순서 무관). */
export function sameObjectRef(a: string, b: string): boolean {
  return a === b;
}
