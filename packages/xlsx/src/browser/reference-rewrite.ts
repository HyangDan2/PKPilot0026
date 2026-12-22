/**
 * `xlsx.sheet.rename` 시트 참조 재작성 — R1.2 Contract v1.2.0 (§6.1).
 *
 * in-scope(워크북 내부 시트 참조만) 토큰을 치환하고 나머지 바이트는 보존한다.
 *  - worksheet `<f>`(공유 수식 master·배열 수식 텍스트), 조건부 서식·데이터 유효성 `<formula>`,
 *    내부 `<hyperlink location="…">`
 *  - `xl/workbook.xml`의 `<definedName>` 텍스트
 *  - `xl/charts/*.xml`의 `<c:f>`/`<f>`(캐시 미수정)
 *
 * out-of-scope(pivotCache·externalLinks·embeddings·tables calculatedColumnFormula·comments·customXml)는
 * 건드리지 않고 보고한다. 외부 워크북 참조 `[Book.xlsx]Sheet!`·`[1]Sheet!`는 `skippedExternal`로 센다.
 *
 * 보수 실패: 분류 불가 토큰(닫히지 않은 문자열·따옴표 불일치·3D 범위 부분 일치 모호)이 in-scope에
 * 있으면 부분 재작성하지 않고 요청 전체를 거부한다(`SheetReferenceRewriteError` → UNSUPPORTED_FEATURE).
 */
import { strFromU8, strToU8 } from 'fflate';

export class SheetReferenceRewriteError extends Error {
  readonly partName: string;
  readonly reason: string;
  constructor(partName: string, reason: string, message?: string) {
    super(message ?? `${partName}: ${reason}`);
    this.name = 'SheetReferenceRewriteError';
    this.partName = partName;
    this.reason = reason;
  }
}

class TokenAmbiguity extends Error {
  readonly reason: string;
  constructor(reason: string) {
    super(reason);
    this.reason = reason;
  }
}

export interface RewrittenReport {
  formulaCells: number;
  definedNames: number;
  charts: number;
  conditionalAndValidation: number;
  hyperlinks: number;
  total: number;
  parts: string[];
  skippedExternal: number;
  outOfScope: { total: number; parts: string[]; kinds: string[] };
}

export interface SheetReferenceRewriteResult {
  patched: Map<string, Uint8Array>;
  rewritten: RewrittenReport;
}

function escapeXmlText(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function escapeXmlAttr(value: string): string {
  return escapeXmlText(value).replace(/"/g, '&quot;');
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

const IDENT_START = /[\p{L}_]/u;
const IDENT_CHAR = /[\p{L}\p{N}_.]/u;

/** 식별자 형태로 안전한 시트 이름인가(따옴표 없이 쓸 수 있는가). */
export function isIdentifierSheetName(name: string): boolean {
  if (name.length === 0) return false;
  if (!IDENT_START.test(name[0]!)) return false;
  for (const char of name.slice(1)) if (!IDENT_CHAR.test(char)) return false;
  // 셀 주소 형태(A1, XFD1048576 등)·R1C1은 따옴표가 필요하다.
  if (/^[A-Za-z]{1,3}\d{1,7}$/.test(name)) return false;
  if (/^[Rr]\d*[Cc]\d*$/.test(name)) return false;
  return true;
}

export function quoteSheetToken(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function renderReplacement(newName: string, originalQuoted: boolean): string {
  if (!originalQuoted && isIdentifierSheetName(newName)) return newName;
  return quoteSheetToken(newName);
}

interface TokenResult {
  text: string;
  changed: boolean;
  skippedExternal: number;
}

function readBareToken(text: string, start: number): number {
  let j = start;
  while (j < text.length && IDENT_CHAR.test(text[j]!)) j += 1;
  return j;
}

/** 수식 텍스트의 시트 토큰을 치환한다. 분류 불가면 TokenAmbiguity를 던진다. */
export function rewriteFormulaText(text: string, fromName: string, toName: string): TokenResult {
  const oldLower = fromName.toLowerCase();
  const n = text.length;
  let i = 0;
  let out = '';
  let changed = false;
  let skippedExternal = 0;

  const readQuoted = (start: number): { content: string; end: number; closed: boolean } => {
    let j = start + 1;
    let content = '';
    let closed = false;
    while (j < n) {
      if (text[j] === "'") {
        if (text[j + 1] === "'") {
          content += "'";
          j += 2;
          continue;
        }
        j += 1;
        closed = true;
        break;
      }
      content += text[j]!;
      j += 1;
    }
    return { content, end: j, closed };
  };

  while (i < n) {
    const ch = text[i]!;
    if (ch === '"') {
      let j = i + 1;
      let closed = false;
      while (j < n) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') {
            j += 2;
            continue;
          }
          j += 1;
          closed = true;
          break;
        }
        j += 1;
      }
      if (!closed) throw new TokenAmbiguity('unclosedStringLiteral');
      out += text.slice(i, j);
      i = j;
      continue;
    }
    if (ch === "'") {
      const quoted = readQuoted(i);
      if (!quoted.closed) throw new TokenAmbiguity('unclosedQuotedSheetToken');
      const j = quoted.end;
      if (text[j] === '!') {
        const components = quoted.content.split(':');
        if (components.length > 1) {
          if (components.some((component) => component.toLowerCase() === oldLower)) {
            throw new TokenAmbiguity('ambiguous3DRange');
          }
          out += text.slice(i, j + 1);
          i = j + 1;
          continue;
        }
        if (quoted.content.includes(']')) {
          // '[Book.xlsx]Sheet1'! 외부 참조
          const sheetPart = quoted.content.slice(quoted.content.lastIndexOf(']') + 1);
          if (sheetPart.toLowerCase() === oldLower) skippedExternal += 1;
          out += text.slice(i, j + 1);
          i = j + 1;
          continue;
        }
        if (quoted.content.toLowerCase() === oldLower) {
          out += `${renderReplacement(toName, true)}!`;
          changed = true;
        } else {
          out += text.slice(i, j + 1);
        }
        i = j + 1;
        continue;
      }
      if (text[j] === ':') {
        // 'Sheet 1':'Sheet 3'! 같은 3D 범위
        let k = j + 1;
        let second: string | null = null;
        if (text[k] === "'") {
          const secondQuoted = readQuoted(k);
          if (!secondQuoted.closed) throw new TokenAmbiguity('unclosedQuotedSheetToken');
          second = secondQuoted.content;
          k = secondQuoted.end;
        } else {
          const end = readBareToken(text, k);
          if (end > k) {
            second = text.slice(k, end);
            k = end;
          }
        }
        if (second !== null && text[k] === '!') {
          if (quoted.content.toLowerCase() === oldLower || second.toLowerCase() === oldLower) {
            throw new TokenAmbiguity('ambiguous3DRange');
          }
          out += text.slice(i, k + 1);
          i = k + 1;
          continue;
        }
      }
      throw new TokenAmbiguity('mismatchedQuotedSheetToken');
    }
    if (ch === '[') {
      const close = text.indexOf(']', i + 1);
      if (close < 0) {
        out += ch;
        i += 1;
        continue;
      }
      let j = close + 1;
      let sheetName: string | null = null;
      if (text[j] === "'") {
        const quoted = readQuoted(j);
        if (!quoted.closed) throw new TokenAmbiguity('unclosedQuotedSheetToken');
        sheetName = quoted.content;
        j = quoted.end;
      } else {
        const end = readBareToken(text, j);
        if (end > j) {
          sheetName = text.slice(j, end);
          j = end;
        }
      }
      if (text[j] === '!' && sheetName !== null) {
        if (sheetName.toLowerCase() === oldLower) skippedExternal += 1;
        out += text.slice(i, j + 1);
        i = j + 1;
        continue;
      }
      out += text.slice(i, close + 1);
      i = close + 1;
      continue;
    }
    if (IDENT_START.test(ch)) {
      const end = readBareToken(text, i);
      const token = text.slice(i, end);
      if (text[end] === '!') {
        if (token.toLowerCase() === oldLower) {
          out += `${renderReplacement(toName, false)}!`;
          changed = true;
        } else {
          out += text.slice(i, end + 1);
        }
        i = end + 1;
        continue;
      }
      if (text[end] === ':') {
        let k = end + 1;
        let second: string | null = null;
        if (text[k] === "'") {
          const quoted = readQuoted(k);
          if (!quoted.closed) throw new TokenAmbiguity('unclosedQuotedSheetToken');
          second = quoted.content;
          k = quoted.end;
        } else {
          const secondEnd = readBareToken(text, k);
          if (secondEnd > k) {
            second = text.slice(k, secondEnd);
            k = secondEnd;
          }
        }
        if (second !== null && text[k] === '!') {
          if (token.toLowerCase() === oldLower || second.toLowerCase() === oldLower) {
            throw new TokenAmbiguity('ambiguous3DRange');
          }
          out += text.slice(i, k + 1);
          i = k + 1;
          continue;
        }
      }
      out += token;
      i = end;
      continue;
    }
    out += ch;
    i += 1;
  }
  return { text: out, changed, skippedExternal };
}

/** 단순 참조 존재 검사(out-of-scope 보고용). */
export function textMentionsSheet(text: string, sheetName: string): boolean {
  const lower = text.toLowerCase();
  const quoted = `'${sheetName.replace(/'/g, "''")}'!`.toLowerCase();
  if (lower.includes(quoted)) return true;
  const escaped = sheetName.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = new RegExp(`(^|[^\\p{L}\\p{N}_.'\\\]])${escaped}!`, 'u');
  return pattern.test(lower);
}

function transformElementText(
  xml: string,
  pattern: RegExp,
  fromName: string,
  toName: string,
  onChanged: () => void,
  onSkipped: (count: number) => void,
): string {
  return xml.replace(pattern, (whole: string) => {
    const openEnd = whole.indexOf('>') + 1;
    const closeStart = whole.lastIndexOf('</');
    if (openEnd <= 0 || closeStart < openEnd) return whole;
    const inner = whole.slice(openEnd, closeStart);
    const decoded = decodeXmlEntities(inner);
    const result = rewriteFormulaText(decoded, fromName, toName);
    onSkipped(result.skippedExternal);
    if (!result.changed) return whole;
    onChanged();
    return `${whole.slice(0, openEnd)}${escapeXmlText(result.text)}${whole.slice(closeStart)}`;
  });
}

function transformHyperlinks(
  xml: string,
  fromName: string,
  toName: string,
  onChanged: () => void,
  onSkipped: (count: number) => void,
): string {
  return xml.replace(/<hyperlink\b[^>]*>/g, (tag) => {
    const attrMatch = /\blocation="([^"]*)"/.exec(tag);
    if (!attrMatch) return tag;
    const rawInner = attrMatch[1]!;
    const decoded = decodeXmlEntities(rawInner);
    const result = rewriteFormulaText(decoded, fromName, toName);
    onSkipped(result.skippedExternal);
    if (!result.changed) return tag;
    onChanged();
    const newAttr = `location="${escapeXmlAttr(result.text)}"`;
    return tag.slice(0, attrMatch.index) + newAttr + tag.slice(attrMatch.index + attrMatch[0].length);
  });
}

const OUT_OF_SCOPE_KINDS: Array<{ kind: string; match: (partName: string) => boolean }> = [
  { kind: 'pivotCache', match: (name) => name.startsWith('xl/pivotCache/') },
  { kind: 'externalLinks', match: (name) => name.startsWith('xl/externalLinks/') },
  { kind: 'embeddings', match: (name) => name.startsWith('xl/embeddings/') },
  { kind: 'tables.calculatedColumnFormula', match: (name) => /^xl\/tables\/[^/]+\.xml$/.test(name) },
  { kind: 'comments', match: (name) => /^xl\/comments[^/]*\.xml$/.test(name) },
  { kind: 'customXml', match: (name) => name.startsWith('customXml/') },
];

/**
 * 패키지 파트에 시트 참조 재작성을 적용한다. `parts`는 수정하지 않고 새 바이트 맵을 돌려준다.
 * 분류 불가 토큰이 in-scope에 있으면 SheetReferenceRewriteError를 던진다(호출자가 UNSUPPORTED_FEATURE).
 */
export function rewriteSheetReferences(
  parts: ReadonlyMap<string, Uint8Array>,
  fromName: string,
  toName: string,
  options: { readonly mainPart?: string } = {},
): SheetReferenceRewriteResult {
  const mainPart = options.mainPart ?? 'xl/workbook.xml';
  const patched = new Map<string, Uint8Array>();
  const partsHit = new Set<string>();
  let formulaCells = 0;
  let definedNames = 0;
  let charts = 0;
  let conditionalAndValidation = 0;
  let hyperlinks = 0;
  let skippedExternal = 0;

  const addSkipped = (count: number) => {
    skippedExternal += count;
  };

  for (const partName of [...parts.keys()].sort()) {
    const bytes = parts.get(partName);
    if (!bytes) continue;
    if (/^xl\/worksheets\/[^/]+\.xml$/.test(partName)) {
      let xml = strFromU8(bytes);
      const original = xml;
      try {
        xml = transformElementText(
          xml,
          /<f\b[^>]*>([\s\S]*?)<\/f>/g,
          fromName,
          toName,
          () => {
            formulaCells += 1;
          },
          addSkipped,
        );
        xml = transformElementText(
          xml,
          /<formula\b[^>]*>([\s\S]*?)<\/formula>/g,
          fromName,
          toName,
          () => {
            conditionalAndValidation += 1;
          },
          addSkipped,
        );
        xml = transformHyperlinks(
          xml,
          fromName,
          toName,
          () => {
            hyperlinks += 1;
          },
          addSkipped,
        );
      } catch (error) {
        if (error instanceof TokenAmbiguity) throw new SheetReferenceRewriteError(partName, error.reason);
        throw error;
      }
      if (xml !== original) {
        patched.set(partName, strToU8(xml));
        partsHit.add(partName);
      }
      continue;
    }
    if (partName === mainPart) {
      const xml = strFromU8(bytes);
      const original = xml;
      let next: string;
      try {
        next = transformElementText(
          xml,
          /<definedName\b[^>]*>([\s\S]*?)<\/definedName>/g,
          fromName,
          toName,
          () => {
            definedNames += 1;
          },
          addSkipped,
        );
      } catch (error) {
        if (error instanceof TokenAmbiguity) throw new SheetReferenceRewriteError(partName, error.reason);
        throw error;
      }
      if (next !== original) {
        patched.set(partName, strToU8(next));
        partsHit.add(partName);
      }
      continue;
    }
    if (/^xl\/charts\/[^/]+\.xml$/.test(partName)) {
      const xml = strFromU8(bytes);
      const original = xml;
      let next: string;
      try {
        next = transformElementText(
          xml,
          /<(?:c:)?f\b[^>]*>([\s\S]*?)<\/(?:c:)?f>/g,
          fromName,
          toName,
          () => {
            charts += 1;
          },
          addSkipped,
        );
      } catch (error) {
        if (error instanceof TokenAmbiguity) throw new SheetReferenceRewriteError(partName, error.reason);
        throw error;
      }
      if (next !== original) {
        patched.set(partName, strToU8(next));
        partsHit.add(partName);
      }
      continue;
    }
  }

  /* out-of-scope — 건드리지 않고 참조 발견만 보고 */
  const outOfScopeParts = new Set<string>();
  const outOfScopeKinds = new Set<string>();
  let outOfScopeTotal = 0;
  for (const partName of [...parts.keys()].sort()) {
    const kindEntry = OUT_OF_SCOPE_KINDS.find((entry) => entry.match(partName));
    if (!kindEntry) continue;
    const bytes = parts.get(partName);
    if (!bytes) continue;
    const isText = /\.xml$/i.test(partName) || partName.startsWith('customXml/');
    if (!isText) continue;
    const xml = strFromU8(bytes);
    if (kindEntry.kind === 'tables.calculatedColumnFormula') {
      for (const match of xml.matchAll(/<calculatedColumnFormula\b[^>]*>([\s\S]*?)<\/calculatedColumnFormula>/g)) {
        const text = decodeXmlEntities(match[1] ?? '');
        if (textMentionsSheet(text, fromName)) {
          outOfScopeTotal += 1;
          outOfScopeParts.add(partName);
          outOfScopeKinds.add(kindEntry.kind);
        }
      }
    } else {
      // 파트 전체 텍스트에서 토큰 등장을 센다(구조 무관 보수 보고).
      const hits = countMentions(xml, fromName);
      if (hits > 0) {
        outOfScopeTotal += hits;
        outOfScopeParts.add(partName);
        outOfScopeKinds.add(kindEntry.kind);
      }
    }
  }

  const total = formulaCells + definedNames + charts + conditionalAndValidation + hyperlinks;
  return {
    patched,
    rewritten: {
      formulaCells,
      definedNames,
      charts,
      conditionalAndValidation,
      hyperlinks,
      total,
      parts: [...partsHit].sort(),
      skippedExternal,
      outOfScope: {
        total: outOfScopeTotal,
        parts: [...outOfScopeParts].sort(),
        kinds: [...outOfScopeKinds].sort(),
      },
    },
  };
}

function countMentions(xml: string, sheetName: string): number {
  const escapedName = sheetName.replace(/'/g, "''");
  let hits = 0;
  const quoted = `'${escapedName}'!`.toLowerCase();
  const lower = xml.toLowerCase();
  let from = 0;
  for (;;) {
    const at = lower.indexOf(quoted, from);
    if (at < 0) break;
    hits += 1;
    from = at + quoted.length;
  }
  if (hits > 0) return hits;
  const escaped = sheetName.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = new RegExp(`(^|[^\\p{L}\\p{N}_.'\\\]])${escaped}!`, 'gu');
  for (const _match of lower.matchAll(pattern)) {
    void _match;
    hits += 1;
  }
  return hits;
}
