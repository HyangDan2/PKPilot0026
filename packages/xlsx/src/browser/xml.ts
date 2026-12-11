/**
 * 최소 XML 유틸 — 순수 TypeScript(브라우저·Node 공용).
 *
 * OOXML 파트는 모두 잘 정규화된 XML이라 범용 DOM이 필요 없다. 읽기는
 * `fast-xml-parser`(MIT)로 트리만 만들고, 쓰기는 문자열 빌더로 처리한다.
 * 이 파일은 `document`·DOMParser에 의존하지 않는다(purity 테스트 대상).
 */
import { XMLParser } from 'fast-xml-parser';

/** 파서가 만든 노드 — 속성은 `@이름`, 텍스트는 문자열 또는 `#text`. */
export type XmlNode = Record<string, unknown>;

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@',
  // 값 해석은 전부 직접 한다(숫자·불리언 오염 방지). 모든 텍스트는 문자열로 유지.
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: false,
  processEntities: true,
  htmlEntities: false,
  allowBooleanAttributes: true,
  ignoreDeclaration: true,
  ignorePiTags: true,
});

/**
 * XML 숫자 문자 참조(`&#48264;`, `&#xBC88;`)를 실제 문자로 푼다.
 *
 * openpyxl·일부 생성기는 비ASCII 텍스트를 `&#48264;` 형태로 쓴다(fast-xml-parser는
 * `htmlEntities:false`라 숫자 참조를 풀지 않는다). 이걸 풀지 않으면 워크벤치에
 * `&#48264;&#54840;`가 그대로 보인다(WO-0004B 실기기 확인에서 발견).
 */
export function decodeXmlCharRefs(value: string): string {
  if (!value.includes('&#')) return value;
  return value.replace(/&#(x[0-9a-fA-F]+|\d+);/g, (_match, body: string) => {
    const code = body.startsWith('x') || body.startsWith('X') ? Number.parseInt(body.slice(1), 16) : Number(body);
    if (!Number.isFinite(code) || code < 0 || code > 0x10ffff) return _match;
    try {
      return String.fromCodePoint(code);
    } catch {
      return _match;
    }
  });
}

export function parseXml(xml: string): XmlNode {
  const parsed = parser.parse(xml) as unknown;
  if (typeof parsed !== 'object' || parsed === null) return {};
  return parsed as XmlNode;
}

/** 자식 요소 하나. 없으면 `undefined`. */
export function child(node: unknown, key: string): XmlNode | undefined {
  if (typeof node !== 'object' || node === null) return undefined;
  const value = (node as XmlNode)[key];
  if (value === undefined || value === null) return undefined;
  if (Array.isArray(value)) {
    const first = value[0];
    return typeof first === 'object' && first !== null ? (first as XmlNode) : undefined;
  }
  return typeof value === 'object' ? (value as XmlNode) : undefined;
}

/** 자식 요소 목록 — 단일/배열을 모두 같은 형태로 돌려준다. */
export function children(node: unknown, key: string): XmlNode[] {
  if (typeof node !== 'object' || node === null) return [];
  const value = (node as XmlNode)[key];
  if (value === undefined || value === null) return [];
  const list = Array.isArray(value) ? value : [value];
  const out: XmlNode[] = [];
  for (const item of list) {
    if (typeof item === 'object' && item !== null) out.push(item as XmlNode);
  }
  return out;
}

/** 속성 문자열. */
export function attr(node: unknown, name: string): string | undefined {
  if (typeof node !== 'object' || node === null) return undefined;
  const value = (node as XmlNode)[`@${name}`];
  if (typeof value === 'string') return decodeXmlCharRefs(value);
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  return undefined;
}

/** 요소의 텍스트 내용(자식 런 포함, 공백 유지). */
export function text(node: unknown): string {
  if (node === undefined || node === null) return '';
  if (typeof node === 'string') return decodeXmlCharRefs(node);
  if (typeof node === 'number' || typeof node === 'boolean') return String(node);
  if (typeof node !== 'object') return '';
  const nodeText = (node as XmlNode)['#text'];
  if (typeof nodeText === 'string') return decodeXmlCharRefs(nodeText);
  if (typeof nodeText === 'number') return String(nodeText);
  return '';
}

/** 자식 요소의 텍스트(문자열 노드·`#text` 모두). 없으면 `undefined`. */
export function childText(node: unknown, key: string): string | undefined {
  if (typeof node !== 'object' || node === null) return undefined;
  const value = (node as XmlNode)[key];
  if (value === undefined || value === null) return undefined;
  const first = Array.isArray(value) ? value[0] : value;
  if (typeof first === 'string') return decodeXmlCharRefs(first);
  if (typeof first === 'number' || typeof first === 'boolean') return String(first);
  if (typeof first === 'object' && first !== null) {
    const inline = (first as XmlNode)['#text'];
    if (typeof inline === 'string') return decodeXmlCharRefs(inline);
    if (typeof inline === 'number') return String(inline);
  }
  return undefined;
}

/** `b`, `i`, `u` 같은 불리언 요소 — 존재하면 참, `val="0|false"`면 거짓. */
export function boolTag(node: unknown, key: string): boolean {
  const found = child(node, key);
  if (found === undefined) {
    // 자기 닫힘 태그는 파서 옵션에 따라 빈 문자열로 올 수 있다.
    if (typeof node === 'object' && node !== null && key in (node as XmlNode)) return true;
    return false;
  }
  const val = attr(found, 'val');
  if (val === undefined) return true;
  return val !== '0' && val.toLowerCase() !== 'false';
}

/* ── 쓰기 ──────────────────────────────────────────────────────────── */

/** XML 텍스트 이스케이프. */
export function escapeXmlText(input: string): string {
  return input.replace(/[&<>]/g, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : '&gt;'));
}

/** XML 속성 이스케이프(개행·탭은 문자 참조로). */
export function escapeXmlAttr(input: string): string {
  return input
    .replace(/[&<>"]/g, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : ch === '>' ? '&gt;' : '&quot;'))
    .replace(/\r/g, '&#13;')
    .replace(/\n/g, '&#10;')
    .replace(/\t/g, '&#9;');
}

/** 속성 문자열 빌더 — `undefined`/`null`은 생략한다. */
export function attrString(entries: ReadonlyArray<readonly [string, string | number | undefined | null]>): string {
  let out = '';
  for (const [name, value] of entries) {
    if (value === undefined || value === null) continue;
    out += ` ${name}="${escapeXmlAttr(String(value))}"`;
  }
  return out;
}

/**
 * OOXML 문자열 이스케이프 — 제어 문자는 `_xHHHH_` 형태로 보존한다.
 * (시트 이름·셀 텍스트에 개행/탭이 들어가는 경우)
 */
export function escapeOoxmlString(input: string): string {
  // 이미 `_xHHHH_` 형태인 사용자 텍스트는 `_x005F_`로 회피해야 하지만,
  // R1.0 모델은 그런 입력을 만들지 않으므로 제어 문자만 처리한다.
  return input.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, (ch) => {
    const code = ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0');
    return `_x${code}_`;
  });
}

/** `_xHHHH_` 이스케이프 해제. */
export function unescapeOoxmlString(input: string): string {
  return input.replace(/_x([0-9A-Fa-f]{4})_/g, (_match, hex: string) =>
    String.fromCharCode(Number.parseInt(hex, 16)),
  );
}

/** 텍스트 노드로 감싼다(앞뒤 공백 보존 필요 시 `xml:space="preserve"`). */
export function textNode(tag: string, value: string): string {
  const needsPreserve = /^\s|\s$/.test(value) || value.includes('\n');
  const attrs = needsPreserve ? ' xml:space="preserve"' : '';
  return `<${tag}${attrs}>${escapeXmlText(value)}</${tag}>`;
}

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
