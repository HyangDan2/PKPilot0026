/**
 * 워크시트 XML 최상위 블록 분할 — `sheet-patch.ts`와 행·열 이동 계획(`structure-shift-xml.ts`)이
 * **같은 순서·같은 경계**를 보도록 한 곳에 둔다(블록 인덱스로 변환 결과를 맞춘다).
 */

export interface TopBlock {
  readonly name: string;
  readonly localName: string;
  readonly xml: string;
}

export interface SplitWorksheet {
  readonly prolog: string;
  readonly openTag: string;
  readonly closeTag: string;
  readonly blocks: readonly TopBlock[];
}

export function localNameOf(name: string): string {
  const index = name.indexOf(':');
  return index < 0 ? name : name.slice(index + 1);
}

/** 태그 시작 위치에서 인용부호를 건너뛰며 `>` 위치를 찾는다. */
export function findTagEnd(xml: string, start: number): number {
  let quote: string | null = null;
  for (let index = start; index < xml.length; index += 1) {
    const ch = xml[index];
    if (quote !== null) {
      if (ch === quote) quote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      continue;
    }
    if (ch === '>') return index;
  }
  return -1;
}

/** 루트 `<worksheet>` 안쪽을 최상위 요소 블록으로 나눈다. */
export function splitWorksheet(xml: string): SplitWorksheet | null {
  const openMatch = /<([A-Za-z_][\w.-]*:)?worksheet\b/.exec(xml);
  if (openMatch === null) return null;
  const openStart = openMatch.index;
  const openEnd = findTagEnd(xml, openStart);
  if (openEnd < 0) return null;
  const openTag = xml.slice(openStart, openEnd + 1);
  const closeStart = xml.lastIndexOf('</');
  if (closeStart < 0 || closeStart <= openEnd) return null;
  const closeEnd = findTagEnd(xml, closeStart);
  if (closeEnd < 0) return null;
  const closeTag = xml.slice(closeStart, closeEnd + 1);
  if (!/^<\/[^>]*worksheet\s*>$/.test(closeTag)) return null;
  const inner = xml.slice(openEnd + 1, closeStart);
  const blocks: TopBlock[] = [];
  let index = 0;
  while (index < inner.length) {
    const lt = inner.indexOf('<', index);
    if (lt < 0) break;
    if (inner.startsWith('<!--', lt)) {
      const end = inner.indexOf('-->', lt);
      index = end < 0 ? inner.length : end + 3;
      continue;
    }
    if (inner.startsWith('<?', lt) || inner.startsWith('<!', lt)) {
      const end = findTagEnd(inner, lt);
      index = end < 0 ? inner.length : end + 1;
      continue;
    }
    const nameMatch = /^<([A-Za-z_][\w.:-]*)/.exec(inner.slice(lt, lt + 96));
    if (nameMatch === null) {
      index = lt + 1;
      continue;
    }
    const name = nameMatch[1] as string;
    const tagEnd = findTagEnd(inner, lt);
    if (tagEnd < 0) break;
    const openText = inner.slice(lt, tagEnd + 1);
    if (openText.endsWith('/>')) {
      blocks.push({ name, localName: localNameOf(name), xml: openText });
      index = tagEnd + 1;
      continue;
    }
    const close = inner.indexOf(`</${name}>`, tagEnd);
    if (close < 0) {
      // 짝이 없는 태그는 그대로 두고 넘어간다(원본 손상 — 통째 재작성은 하지 않는다).
      blocks.push({ name, localName: localNameOf(name), xml: openText });
      index = tagEnd + 1;
      continue;
    }
    const end = close + name.length + 3;
    blocks.push({ name, localName: localNameOf(name), xml: inner.slice(lt, end) });
    index = end;
  }
  return { prolog: xml.slice(0, openStart), openTag, closeTag, blocks };
}

/**
 * 루트 요소 하나(`<xdr:wsDr>`, `<table>` 등)의 안쪽을 최상위 자식 블록으로 나눈다.
 * 워크시트가 아닌 파트(그리기 XML)의 앵커 블록을 다룰 때 쓴다.
 */
export function splitRootChildren(xml: string, rootLocalName: string): { openTag: string; closeTag: string; blocks: TopBlock[] } | null {
  const openMatch = new RegExp(`<([A-Za-z_][\\w.-]*:)?${rootLocalName}\\b`).exec(xml);
  if (openMatch === null) return null;
  const openStart = openMatch.index;
  const openEnd = findTagEnd(xml, openStart);
  if (openEnd < 0) return null;
  const openTag = xml.slice(openStart, openEnd + 1);
  const closeStart = xml.lastIndexOf('</');
  if (closeStart < 0 || closeStart <= openEnd) return null;
  const closeEnd = findTagEnd(xml, closeStart);
  if (closeEnd < 0) return null;
  const closeTag = xml.slice(closeStart, closeEnd + 1);
  if (!new RegExp(`^</[^>]*${rootLocalName}\\s*>$`).test(closeTag)) return null;
  const inner = xml.slice(openEnd + 1, closeStart);
  const blocks: TopBlock[] = [];
  let index = 0;
  while (index < inner.length) {
    const lt = inner.indexOf('<', index);
    if (lt < 0) break;
    if (inner.startsWith('<!--', lt)) {
      const end = inner.indexOf('-->', lt);
      index = end < 0 ? inner.length : end + 3;
      continue;
    }
    if (inner.startsWith('<?', lt) || inner.startsWith('<!', lt)) {
      const end = findTagEnd(inner, lt);
      index = end < 0 ? inner.length : end + 1;
      continue;
    }
    const nameMatch = /^<([A-Za-z_][\w.:-]*)/.exec(inner.slice(lt, lt + 96));
    if (nameMatch === null) {
      index = lt + 1;
      continue;
    }
    const name = nameMatch[1] as string;
    const tagEnd = findTagEnd(inner, lt);
    if (tagEnd < 0) break;
    const openText = inner.slice(lt, tagEnd + 1);
    if (openText.endsWith('/>')) {
      blocks.push({ name, localName: localNameOf(name), xml: openText });
      index = tagEnd + 1;
      continue;
    }
    const close = inner.indexOf(`</${name}>`, tagEnd);
    if (close < 0) {
      blocks.push({ name, localName: localNameOf(name), xml: openText });
      index = tagEnd + 1;
      continue;
    }
    const end = close + name.length + 3;
    blocks.push({ name, localName: localNameOf(name), xml: inner.slice(lt, end) });
    index = end;
  }
  return { openTag, closeTag, blocks };
}
