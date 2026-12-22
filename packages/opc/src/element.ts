/**
 * XML 요소 범위 유틸리티 — WO-0002A 구조 편집의 공통 토대.
 *
 * 원칙은 그대로다: **파싱→재직렬화 금지**. 요소의 바이트 오프셋만 찾고, 바꿀 속성·내부
 * 구간만 문자열로 치환한다. 그래야 표·도형·문단을 추가/삭제해도 나머지 바이트가 남는다.
 */

import { escapeXmlAttr, iterTagsFrom, parseAttributes, type XmlTag } from './xml.js';

export interface ElementRange {
  name: string;
  /** 여는 태그 시작 오프셋. */
  start: number;
  /** 요소 전체 끝(닫는 태그 뒤 또는 self-close 뒤). */
  end: number;
  /** 내부 콘텐츠 시작. */
  innerStart: number;
  /** 내부 콘텐츠 끝. */
  innerEnd: number;
  selfClosing: boolean;
  openTag: string;
  /** 여는 태그 속성(엔티티 디코드됨). */
  attrs: Record<string, string>;
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** 여는 태그 하나에서 대응하는 닫는 태그 끝까지. 짝이 없으면 `xml.length`. */
export function elementEndFrom(xml: string, open: XmlTag): number {
  if (open.isSelfClose) return open.end;
  let depth = 1;
  for (const tag of iterTagsFrom(xml, open.end)) {
    if (tag.name !== open.name) continue;
    if (tag.isClose) {
      depth -= 1;
      if (depth === 0) return tag.end;
    } else if (!tag.isSelfClose) {
      depth += 1;
    }
  }
  return xml.length;
}

function toRange(xml: string, open: XmlTag): ElementRange {
  const end = elementEndFrom(xml, open);
  return {
    name: open.name,
    start: open.start,
    end,
    innerStart: open.end,
    innerEnd: open.isSelfClose ? open.end : Math.max(open.end, end - `</${open.name}>`.length),
    selfClosing: open.isSelfClose,
    openTag: open.raw,
    attrs: parseAttributes(open.raw),
  };
}

/**
 * 이름이 같은 요소의 `occurrence`번째(0부터)를 찾는다. 깊이 제한 없음(하위 어디든).
 * `from` 이후에서만 찾는다.
 */
export function findElement(xml: string, name: string, from = 0, occurrence = 0): ElementRange | null {
  let seen = 0;
  for (const tag of iterTagsFrom(xml, from)) {
    if (tag.isClose || tag.name !== name) continue;
    if (seen === occurrence) return toRange(xml, tag);
    seen += 1;
  }
  return null;
}

/** 부모 요소의 **직접 자식** 요소들을 문서 순서로 돌려준다. */
export function directChildren(xml: string, parent: ElementRange, names?: ReadonlySet<string>): ElementRange[] {
  const out: ElementRange[] = [];
  const iter = iterTagsFrom(xml, parent.innerStart);
  let next = iter.next();
  while (!next.done) {
    const tag = next.value;
    if (tag.start >= parent.innerEnd) break;
    next = iter.next();
    if (tag.isClose) continue;
    const end = elementEndFrom(xml, tag);
    if (end > parent.innerEnd) break;
    if (!names || names.has(tag.name)) {
      out.push({
        name: tag.name,
        start: tag.start,
        end,
        innerStart: tag.end,
        innerEnd: tag.isSelfClose ? tag.end : Math.max(tag.end, end - `</${tag.name}>`.length),
        selfClosing: tag.isSelfClose,
        openTag: tag.raw,
        attrs: tag.attrs,
      });
    }
    while (!next.done && next.value.start < end) next = iter.next();
  }
  return out;
}

/** 요소의 내부를 통째로 바꾼다. 여는/닫는 태그 바이트는 유지된다. */
export function replaceElementInner(xml: string, range: ElementRange, inner: string): string {
  if (range.selfClosing) {
    const expanded = `${range.openTag.replace(/\s*\/>\s*$/, '>')}${inner}</${range.name}>`;
    return xml.slice(0, range.start) + expanded + xml.slice(range.end);
  }
  return xml.slice(0, range.innerStart) + inner + xml.slice(range.innerEnd);
}

/** 요소를 통째로 제거한다. */
export function removeElement(xml: string, range: ElementRange): string {
  return xml.slice(0, range.start) + xml.slice(range.end);
}

/** 요소를 다른 요소 앞에 삽입한다. */
export function insertBefore(xml: string, range: ElementRange, snippet: string): string {
  return xml.slice(0, range.start) + snippet + xml.slice(range.start);
}

/** 여는 태그의 속성 일부만 바꾼다. `null`은 속성 제거. 속성 순서는 유지된다. */
export function rewriteTagAttributes(rawTag: string, updates: Readonly<Record<string, string | null>>): string {
  let tag = rawTag;
  for (const [key, value] of Object.entries(updates)) {
    const pattern = new RegExp(`\\s${escapeRegExp(key)}\\s*=\\s*("[^"]*"|'[^']*')`);
    if (value === null) {
      tag = tag.replace(pattern, '');
      continue;
    }
    if (pattern.test(tag)) {
      tag = tag.replace(pattern, (_match, _quoted: string) => ` ${key}="${escapeXmlAttr(value)}"`);
    } else {
      const close = tag.endsWith('/>') ? '/>' : '>';
      const head = tag.slice(0, tag.length - close.length).replace(/\s+$/, '');
      tag = `${head} ${key}="${escapeXmlAttr(value)}"${close}`;
    }
  }
  return tag;
}

/** 요소의 여는 태그 속성만 바꾼 요소 전체를 돌려준다. */
export function withAttributes(xml: string, range: ElementRange, updates: Readonly<Record<string, string | null>>): string {
  const nextOpen = rewriteTagAttributes(range.openTag, updates);
  if (nextOpen === range.openTag) return xml;
  return xml.slice(0, range.start) + nextOpen + xml.slice(range.start + range.openTag.length);
}

/** 요소 안에서 이름이 같은 직접 자식의 텍스트를 모두 비운다(`<x:t></x:t>`). */
export function clearTextElements(xml: string, parent: ElementRange, name: string): string {
  const children = directChildren(xml, parent, new Set([name]));
  let next = xml;
  for (const child of [...children].reverse()) {
    next = next.slice(0, child.innerStart) + next.slice(child.innerEnd);
  }
  return next;
}
