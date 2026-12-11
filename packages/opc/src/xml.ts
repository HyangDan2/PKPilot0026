/**
 * XML 계층 — well-formedness 검증 + **외과적(surgical)** 텍스트 편집.
 *
 * 왜 parse → mutate → serialize를 쓰지 않는가:
 * 일반 XML 라이브러리로 재직렬화하면 네임스페이스 선언, 속성 순서, 접두사, 빈 요소 표기,
 * 공백이 다시 쓰인다. 그게 바로 워크오더가 금지한 "조용한 문서 변형"이다. 그래서 쓰기는
 * 대상 런의 **내부 텍스트 구간만** 바꾸고, 나머지 바이트는 그대로 둔다.
 * `fast-xml-parser`는 well-formedness 검증과 구조 조회에만 쓴다.
 */

import { XMLParser, XMLValidator } from 'fast-xml-parser';

import { PackageError } from './errors.js';

export interface XmlTag {
  raw: string;
  name: string;
  isClose: boolean;
  isSelfClose: boolean;
  attrs: Record<string, string>;
  start: number;
  end: number;
}

const NAME_RE = /^<\s*\/?\s*([A-Za-z_][\w.:-]*)/;

export function parseAttributes(raw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const re = /([A-Za-z_][\w.:-]*)\s*=\s*("([^"]*)"|'([^']*)')/g;
  const body = raw.replace(/^<\s*\/?\s*[A-Za-z_][\w.:-]*/, '');
  let match: RegExpExecArray | null;
  while ((match = re.exec(body))) {
    const value = match[3] ?? match[4] ?? '';
    attrs[match[1]!] = decodeEntities(value);
  }
  return attrs;
}

export function decodeEntities(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

export function escapeXmlText(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function escapeXmlAttr(value: string): string {
  return escapeXmlText(value).replace(/"/g, '&quot;');
}

/** 실제 요소 태그만 순회한다. 주석·CDATA·PI·DOCTYPE은 건너뛴다. */
export function* iterTags(xml: string): Generator<XmlTag> {
  yield* iterTagsFrom(xml, 0);
}

/** `from` 문자 위치부터 태그를 순회한다(구조 편집이 요소 범위를 찾을 때 쓴다). */
export function* iterTagsFrom(xml: string, from: number): Generator<XmlTag> {
  let i = Math.max(0, from);
  const n = xml.length;
  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) return;
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      i = end < 0 ? n : end + 2;
      continue;
    }
    if (xml.startsWith('<!', lt)) {
      const end = xml.indexOf('>', lt + 2);
      i = end < 0 ? n : end + 1;
      continue;
    }
    const gt = findTagEnd(xml, lt + 1);
    if (gt < 0) return;
    const raw = xml.slice(lt, gt + 1);
    const match = NAME_RE.exec(raw);
    if (match) {
      const isClose = /^<\s*\//.test(raw);
      const isSelfClose = /\/\s*>$/.test(raw);
      yield {
        raw,
        name: match[1]!,
        isClose,
        isSelfClose,
        attrs: isClose ? {} : parseAttributes(raw),
        start: lt,
        end: gt + 1,
      };
    }
    i = gt + 1;
  }
}

function findTagEnd(xml: string, from: number): number {
  let quote: string | null = null;
  for (let i = from; i < xml.length; i++) {
    const char = xml[i]!;
    if (quote) {
      if (char === quote) quote = null;
    } else if (char === '"' || char === "'") {
      quote = char;
    } else if (char === '>') {
      return i;
    }
  }
  return -1;
}

export interface XmlValidationResult {
  ok: boolean;
  message?: string;
}

export function xmlValidation(xml: string): XmlValidationResult {
  const result = XMLValidator.validate(xml, { allowBooleanAttributes: true });
  if (result === true) return { ok: true };
  const err = (result as { err?: { msg?: string; line?: number; col?: number } }).err;
  return {
    ok: false,
    message: `${err?.msg ?? 'invalid'} @${err?.line ?? '?'}:${err?.col ?? '?'}`,
  };
}

/* -------------------------------------------------------------------------- */
/* XML 리소스 한도 (A407) — 외부 엔티티·깊이·크기                                */
/* -------------------------------------------------------------------------- */

export interface XmlResourceLimits {
  /** 한 파트의 최대 문자 수. OOXML 파트 한도(기본 64MB)와 별개로 폭주를 막는다. */
  maxCharacters: number;
  /** 요소 중첩 깊이. 재귀 파서 스택 고갈 방지. */
  maxDepth: number;
  /** 한 파트의 최대 요소 수. */
  maxElements: number;
}

export const DEFAULT_XML_RESOURCE_LIMITS: XmlResourceLimits = {
  maxCharacters: 64 * 1024 * 1024,
  maxDepth: 256,
  maxElements: 1_000_000,
};

export interface XmlResourceViolation {
  kind: 'doctype' | 'entity' | 'size' | 'depth' | 'elements';
  message: string;
  observed?: number;
  allowed?: number;
}

/**
 * XML을 **전개하기 전에** 위험 요소를 찾는다.
 *
 *  - `<!DOCTYPE` / `<!ENTITY`: OOXML 파트는 DTD를 쓰지 않는다. 외부 엔티티(XXE)와
 *    엔티티 확장 공격(billion laughs)의 입구이므로 구조 검증에서 거부한다.
 *  - 깊이·요소 수·크기: 중첩 폭주로 파서 스택이나 메모리를 고갈시키는 입력을 막는다.
 *
 * 검증기는 쓰기가 아니라 읽기 전용 스캔이며, 위반은 호출자가 `INVALID_PACKAGE`로 돌린다.
 */
export function scanXmlResources(
  xml: string,
  limits: XmlResourceLimits = DEFAULT_XML_RESOURCE_LIMITS,
): XmlResourceViolation[] {
  const violations: XmlResourceViolation[] = [];
  if (/<!DOCTYPE/i.test(xml)) {
    violations.push({ kind: 'doctype', message: 'DOCTYPE 선언은 OOXML에서 허용하지 않는다' });
  }
  if (/<!ENTITY/i.test(xml)) {
    violations.push({ kind: 'entity', message: 'ENTITY 선언은 OOXML에서 허용하지 않는다' });
  }
  if (xml.length > limits.maxCharacters) {
    violations.push({
      kind: 'size',
      message: `XML 파트가 ${xml.length}자 > ${limits.maxCharacters}자`,
      observed: xml.length,
      allowed: limits.maxCharacters,
    });
  }

  let depth = 0;
  let maxDepth = 0;
  let elements = 0;
  for (const tag of iterTags(xml)) {
    if (tag.isClose) {
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (tag.isSelfClose) {
      elements++;
      continue;
    }
    elements++;
    depth++;
    if (depth > maxDepth) maxDepth = depth;
  }
  if (maxDepth > limits.maxDepth) {
    violations.push({
      kind: 'depth',
      message: `XML 요소 깊이 ${maxDepth} > ${limits.maxDepth}`,
      observed: maxDepth,
      allowed: limits.maxDepth,
    });
  }
  if (elements > limits.maxElements) {
    violations.push({
      kind: 'elements',
      message: `XML 요소 수 ${elements} > ${limits.maxElements}`,
      observed: elements,
      allowed: limits.maxElements,
    });
  }
  return violations;
}

const parser = new XMLParser({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  parseAttributeValue: false,
  processEntities: true,
  allowBooleanAttributes: true,
});

export type OrderedNode = Record<string, unknown>;

export function parseXmlOrdered(xml: string): OrderedNode[] {
  return parser.parse(xml) as OrderedNode[];
}

/** 파트에 등장하는 요소 이름별 개수(구조 시그니처 diff용). */
export function elementHistogram(xml: string): Record<string, number> {
  const histogram: Record<string, number> = {};
  for (const tag of iterTags(xml)) {
    if (tag.isClose || tag.isSelfClose) continue;
    histogram[tag.name] = (histogram[tag.name] ?? 0) + 1;
  }
  return histogram;
}

// ---------------------------------------------------------------------------
// 텍스트 런 스캔
// ---------------------------------------------------------------------------

export interface TableCellRef {
  table: number;
  row: number;
  col: number;
}

export interface TextRunRecord {
  ordinal: number;
  partName: string;
  tag: string;
  text: string;
  /** 내부 텍스트의 오프셋 (편집이 바꾸는 구간). */
  innerStart: number;
  innerEnd: number;
  /** `<x:t …>text</x:t>` 요소 전체. */
  elementStart: number;
  elementEnd: number;
  selfClosing: boolean;
  attrs: Record<string, string>;
  shapeId: string | null;
  shapeName: string | null;
  paragraphIndex: number;
  runIndex: number;
  cell: TableCellRef | null;
  /** 감사 추적용 조상 요소 경로(바깥 → 안). */
  path: string[];
}

interface ShapeScope {
  id: string | null;
  label: string | null;
  paragraphCount: number;
  runCount: number;
  tableCount: number;
  cell: TableCellRef | null;
}

interface TableScope {
  index: number;
  row: number;
  col: number;
}

interface DocScope {
  paragraphCount: number;
  runCount: number;
  tableCount: number;
  cell: TableCellRef | null;
}

const PPT_SHAPES = new Set(['p:sp', 'p:pic', 'p:graphicFrame', 'p:cxnSp', 'p:grpSp']);

interface RunContent {
  text: string;
  innerStart: number;
  innerEnd: number;
  elementEnd: number;
  selfClosing: boolean;
}

function readRunContent(xml: string, tag: XmlTag, tagName: string): RunContent | null {
  if (tag.isSelfClose) {
    return { text: '', innerStart: tag.end, innerEnd: tag.end, elementEnd: tag.end, selfClosing: true };
  }
  const close = `</${tagName}>`;
  const closeAt = xml.indexOf(close, tag.end);
  if (closeAt < 0) return null;
  return {
    text: decodeEntities(xml.slice(tag.end, closeAt)),
    innerStart: tag.end,
    innerEnd: closeAt,
    elementEnd: closeAt + close.length,
    selfClosing: false,
  };
}

/** PPTX 파트의 `a:t` 런을 도형/문단/런/표 셀 주소와 함께 스캔한다. */
export function scanPptxRuns(xml: string, partName: string): TextRunRecord[] {
  const out: TextRunRecord[] = [];
  const shapes: ShapeScope[] = [];
  const tables: TableScope[] = [];
  const path: string[] = [];
  for (const tag of iterTags(xml)) {
    if (tag.isClose) {
      if (tag.name === 'a:tbl') {
        tables.pop();
        const owner = shapes[shapes.length - 1];
        if (owner) owner.cell = null;
      }
      if (PPT_SHAPES.has(tag.name)) shapes.pop();
      const idx = path.lastIndexOf(tag.name);
      if (idx >= 0) path.length = idx;
      continue;
    }
    if (PPT_SHAPES.has(tag.name)) {
      shapes.push({ id: null, label: null, paragraphCount: 0, runCount: 0, tableCount: 0, cell: null });
      path.push(tag.name + (tag.attrs['p:id'] ? `#${tag.attrs['p:id']}` : ''));
    }
    const shape = shapes[shapes.length - 1];
    if (tag.name === 'p:cNvPr' && shape) {
      if (!shape.id && tag.attrs['id']) shape.id = tag.attrs['id'];
      if (!shape.label && tag.attrs['name']) shape.label = tag.attrs['name'];
    }
    if (tag.name === 'a:p' && shape) {
      shape.paragraphCount += 1;
      shape.runCount = 0;
    }
    if ((tag.name === 'a:r' || tag.name === 'a:fld') && shape) shape.runCount += 1;
    if (tag.name === 'a:tbl' && shape) {
      tables.push({ index: shape.tableCount++, row: -1, col: -1 });
    }
    const table = tables[tables.length - 1];
    if (table) {
      if (tag.name === 'a:tr') {
        table.row += 1;
        table.col = -1;
      }
      if (tag.name === 'a:tc') table.col += 1;
      if (shape) {
        shape.cell =
          table.row >= 0 && table.col >= 0 ? { table: table.index, row: table.row, col: table.col } : null;
      }
    }
    if (tag.name === 'a:t') {
      const content = readRunContent(xml, tag, 'a:t');
      if (!content) continue;
      out.push({
        ordinal: out.length,
        partName,
        tag: 'a:t',
        text: content.text,
        innerStart: content.innerStart,
        innerEnd: content.innerEnd,
        elementStart: tag.start,
        elementEnd: content.elementEnd,
        selfClosing: content.selfClosing,
        attrs: tag.attrs,
        shapeId: shape?.id ?? null,
        shapeName: shape?.label ?? null,
        paragraphIndex: shape?.paragraphCount ? shape.paragraphCount - 1 : -1,
        runIndex: shape ? Math.max(0, shape.runCount - 1) : -1,
        cell: table && shape?.cell ? { ...shape.cell } : null,
        path: [...path, 'a:p', 'a:r', 'a:t'],
      });
    }
  }
  return out;
}

/** DOCX 파트의 `w:t` 런을 스캔한다(본문·머리글·바닥글·각주 모두 같은 규칙). */
export function scanDocxRuns(xml: string, partName: string): TextRunRecord[] {
  const out: TextRunRecord[] = [];
  const scope: DocScope = { paragraphCount: 0, runCount: 0, tableCount: 0, cell: null };
  const tables: TableScope[] = [];
  const path: string[] = [];
  for (const tag of iterTags(xml)) {
    if (tag.isClose) {
      if (tag.name === 'w:tbl') tables.pop();
      const idx = path.lastIndexOf(tag.name);
      if (idx >= 0) path.length = idx;
      continue;
    }
    if (tag.name === 'w:p') {
      scope.paragraphCount += 1;
      scope.runCount = 0;
      path.push(`w:p#${scope.paragraphCount - 1}`);
    }
    if (tag.name === 'w:r') scope.runCount += 1;
    if (tag.name === 'w:tbl') tables.push({ index: scope.tableCount++, row: -1, col: -1 });
    const table = tables[tables.length - 1];
    if (table) {
      if (tag.name === 'w:tr') {
        table.row += 1;
        table.col = -1;
      }
      if (tag.name === 'w:tc') table.col += 1;
      scope.cell = table.row >= 0 && table.col >= 0 ? { table: table.index, row: table.row, col: table.col } : null;
    }
    if (tag.name === 'w:t') {
      const content = readRunContent(xml, tag, 'w:t');
      if (!content) continue;
      out.push({
        ordinal: out.length,
        partName,
        tag: 'w:t',
        text: content.text,
        innerStart: content.innerStart,
        innerEnd: content.innerEnd,
        elementStart: tag.start,
        elementEnd: content.elementEnd,
        selfClosing: content.selfClosing,
        attrs: tag.attrs,
        shapeId: null,
        shapeName: null,
        paragraphIndex: scope.paragraphCount - 1,
        runIndex: Math.max(0, scope.runCount - 1),
        cell: table && scope.cell ? { ...scope.cell } : null,
        path: [...path],
      });
    }
  }
  return out;
}

export interface TextEditResult {
  xml: string;
  before: string;
  after: string;
  /** before/after에서 달라진 단일 연속 구간. 변경이 없으면 `null`. */
  changedRange: { start: number; endA: number; endB: number } | null;
}

const INVALID_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/;

export function assertXmlSafeText(text: string): void {
  if (INVALID_XML_CHARS.test(text)) {
    throw new PackageError('UNSUPPORTED_VALUE', 'XML 1.0이 표현할 수 없는 제어 문자가 포함되어 있다');
  }
}

/**
 * 정확히 한 런의 내부 텍스트만 바꾼다. 파트의 나머지 바이트는 그대로다.
 * 새 텍스트에 앞뒤 공백이 있으면 그때만 `xml:space="preserve"`를 추가한다.
 */
export function replaceRunText(xml: string, run: TextRunRecord, newText: string): TextEditResult {
  assertXmlSafeText(newText);
  if (run.text === newText) {
    return { xml, before: run.text, after: newText, changedRange: null };
  }
  const openTag = xml.slice(run.elementStart, run.selfClosing ? run.elementEnd : run.innerStart);
  let nextOpen = openTag;
  const needsPreserve = /^\s|\s$/.test(newText);
  if (needsPreserve && !/\bxml:space\s*=/.test(openTag)) {
    nextOpen = openTag.replace(/\s*(\/?)>$/, ' xml:space="preserve"$1>');
  }
  const body = escapeXmlText(newText);
  const replacement = run.selfClosing
    ? `${nextOpen.slice(0, nextOpen.length - 2)}>${body}</${run.tag}>`
    : `${nextOpen}${body}`;
  const next = xml.slice(0, run.elementStart) + replacement + xml.slice(run.innerEnd);
  return { xml: next, before: run.text, after: newText, changedRange: diffRange(xml, next) };
}

/** 여러 런을 한 번에 바꾼다. 겹치는 편집은 거부한다(원자성은 호출자 몫). */
export function applyTextEdits(
  xml: string,
  edits: ReadonlyArray<{ run: TextRunRecord; text: string }>,
): { xml: string; results: TextEditResult[] } {
  const sorted = [...edits].sort((a, b) => b.run.innerStart - a.run.innerStart);
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i]!.run.innerEnd > sorted[i - 1]!.run.innerStart) {
      throw new PackageError('BATCH_CONFLICT', '겹치는 텍스트 편집은 허용되지 않는다');
    }
  }
  let current = xml;
  const results: TextEditResult[] = [];
  for (const edit of sorted) {
    const result = replaceRunText(current, edit.run, edit.text);
    current = result.xml;
    results.unshift(result);
  }
  return { xml: current, results };
}

/** 두 문자열이 달라지는 단일 연속 구간. */
export function diffRange(a: string, b: string): { start: number; endA: number; endB: number } | null {
  let start = 0;
  const min = Math.min(a.length, b.length);
  while (start < min && a[start] === b[start]) start++;
  if (start === a.length && a.length === b.length) return null;
  let endA = a.length;
  let endB = b.length;
  while (endA > start && endB > start && a[endA - 1] === b[endB - 1]) {
    endA--;
    endB--;
  }
  return { start, endA, endB };
}
