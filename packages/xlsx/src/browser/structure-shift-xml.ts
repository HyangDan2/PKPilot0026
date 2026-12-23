/**
 * XLSX 행·열 삽입/삭제 — 보존 블록·패키지 파트 최소 의미 보존 계획 (R1.3 FINAL 핀셋).
 *
 * 모델(`structure-shift.ts`)이 셀·수식 참조를 옮긴 뒤, 시트 XML의 보존 블록과 관계 파트를
 * **결정적으로 다시 쓸 수 있는 범위만** 안전하게 변환하고 그 밖은 문서 무변경으로 명시 거절한다.
 *
 * 지원(최소 의미 보존):
 *  - `conditionalFormatting` — sqref 재매핑 + `<formula>` 참조 이동(단순 범위형)
 *  - `dataValidations` — dataValidation@sqref·formula1/formula2 재매핑
 *  - `ignoredErrors` — ignoredError@sqref 재매핑
 *  - `sortState` — ref·sortCondition@ref 재매핑
 *  - `hyperlinks` — ref 재매핑(삭제 구간 침범은 거절), 같은 시트 location 재작성
 *  - `autoFilter` — 행 축 ref 재매핑(헤더 행 삭제 거절), 열 축은 필터 밖 삽입/삭제만 허용
 *  - `drawing` — twoCellAnchor·oneCellAnchor·absoluteAnchor 앵커 좌표 재매핑
 *  - `tableParts` — 행 축 전용(table ref·autoFilter·sortState 재매핑, 헤더/합계 행 삭제 거절)
 *  - `definedNames` — 워크북 정의된 이름의 시트 참조 재작성(기존 transformFormulaReferences)
 *
 * 거절(전체 무변경, `UNSUPPORTED_FEATURE` + reason/feature):
 *  - legacyDrawing·oleObjects·controls·extLst·sheetProtection·protectedRanges·rowBreaks/colBreaks
 *  - 미해석 앵커·표 열 이동·삭제 구간 침범(하이퍼링크·autoFilter 헤더·표 헤더/합계·그림 앵커)
 *  - 다른 시트 보존 블록·차트·피벗이 대상 시트를 **실제로 참조**(문자열/시트명 토큰 수준 판정)
 *  - 외부/3D/구조화 참조처럼 안전하게 다시 쓸 수 없는 수식 참조
 */
import { strFromU8, strToU8 } from 'fflate';

import { cellAddress, parseCellAddress } from '../address.js';

import { parseRange, rangeAddress, type CellRange } from './range.js';
import { StructureShiftError, transformFormulaReferences, type ShiftAxis, type ShiftOp } from './structure-shift.js';
import { findTagEnd, splitRootChildren, splitWorksheet, type TopBlock } from './worksheet-blocks.js';
import { escapeXmlAttr, escapeXmlText } from './xml.js';

export interface StructureShiftSpec {
  readonly axis: ShiftAxis;
  readonly op: ShiftOp;
  /** 0-기반 시작 행/열. */
  readonly at0: number;
  readonly count: number;
}

/* ── 좌표 매핑 ─────────────────────────────────────────────────────── */

function mapPoint1d(value: number, op: ShiftOp, at0: number, count: number): number | null {
  if (op === 'insert') return value >= at0 ? value + count : value;
  const end = at0 + count - 1;
  if (value < at0) return value;
  if (value > end) return value - count;
  return null;
}

function mapStart1d(value: number, op: ShiftOp, at0: number, count: number): number {
  if (op === 'insert') return value >= at0 ? value + count : value;
  const end = at0 + count - 1;
  if (value < at0) return value;
  if (value > end) return value - count;
  return at0;
}

function mapEnd1d(value: number, op: ShiftOp, at0: number, count: number): number {
  if (op === 'insert') return value >= at0 ? value + count : value;
  const end = at0 + count - 1;
  if (value < at0) return value;
  if (value > end) return value - count;
  return at0 - 1;
}

/** 범위 하나를 이동한다. 남는 영역이 없으면 null. */
export function mapShiftRange(range: CellRange, spec: StructureShiftSpec): CellRange | null {
  const fromRow = spec.axis === 'rows' ? mapStart1d(range.from.row, spec.op, spec.at0, spec.count) : range.from.row;
  const toRow = spec.axis === 'rows' ? mapEnd1d(range.to.row, spec.op, spec.at0, spec.count) : range.to.row;
  const fromCol = spec.axis === 'cols' ? mapStart1d(range.from.column, spec.op, spec.at0, spec.count) : range.from.column;
  const toCol = spec.axis === 'cols' ? mapEnd1d(range.to.column, spec.op, spec.at0, spec.count) : range.to.column;
  if (toRow < fromRow || toCol < fromCol || toRow < 0 || toCol < 0) return null;
  return {
    from: { row: Math.min(fromRow, toRow), column: Math.min(fromCol, toCol) },
    to: { row: Math.max(fromRow, toRow), column: Math.max(fromCol, toCol) },
  };
}

/** 단일 셀 좌표 이동 — 삭제 구간이면 null. */
export function mapShiftPoint(row: number, column: number, spec: StructureShiftSpec): { row: number; column: number } | null {
  const nextRow = spec.axis === 'rows' ? mapPoint1d(row, spec.op, spec.at0, spec.count) : row;
  const nextCol = spec.axis === 'cols' ? mapPoint1d(column, spec.op, spec.at0, spec.count) : column;
  if (nextRow === null || nextCol === null || nextRow < 0 || nextCol < 0) return null;
  return { row: nextRow, column: nextCol };
}

/** `A1` 주소를 이동한 새 주소 — 삭제 구간이면 null. */
export function mapShiftAddress(address: string, spec: StructureShiftSpec): string | null {
  let parsed: { row: number; column: number };
  try {
    parsed = parseCellAddress(address);
  } catch {
    return null;
  }
  const moved = mapShiftPoint(parsed.row, parsed.column, spec);
  if (moved === null) return null;
  return cellAddress(moved.row, moved.column);
}

/** 0-기반 행 인덱스 → 이동한 행 인덱스(삭제로 사라지면 null). 열 이동은 행 속성에 영향 없다. */
export function shiftRowAttributeIndex(rowIndex: number, spec: StructureShiftSpec): number | null {
  if (spec.axis !== 'rows') return rowIndex;
  return mapPoint1d(rowIndex, spec.op, spec.at0, spec.count);
}

/** 1-기반 `<col min/max>` 인덱스 → 이동한 인덱스(삭제 구간이면 null). 행 이동은 열 속성에 영향 없다. */
export function shiftColumnSpecIndex(oneBased: number, spec: StructureShiftSpec): number | null {
  if (spec.axis !== 'cols') return oneBased;
  const mapped = mapPoint1d(oneBased - 1, spec.op, spec.at0, spec.count);
  return mapped === null ? null : mapped + 1;
}

/* ── 문자열·XML 유틸 ───────────────────────────────────────────────── */

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function readAttr(tag: string, name: string): string | undefined {
  const doubleQuoted = new RegExp(`\\b${name}\\s*=\\s*"([^"]*)"`).exec(tag);
  if (doubleQuoted !== null) return decodeXmlEntities(doubleQuoted[1] ?? '');
  const singleQuoted = new RegExp(`\\b${name}\\s*=\\s*'([^']*)'`).exec(tag);
  if (singleQuoted !== null) return decodeXmlEntities(singleQuoted[1] ?? '');
  return undefined;
}

function replaceAttr(tag: string, name: string, value: string): string {
  const pattern = new RegExp(`(\\b${name}\\s*=\\s*)("[^"]*"|'[^']*')`);
  if (pattern.test(tag)) return tag.replace(pattern, `$1"${escapeXmlAttr(value)}"`);
  return tag.replace(/\s*(\/?>)$/, ` ${name}="${escapeXmlAttr(value)}"$1`);
}

function openTagOf(xml: string): { start: number; openTag: string; openEnd: number } | null {
  // XML 선언·주석·DOCTYPE을 건너뛰고 첫 요소 태그를 잡는다.
  let start = 0;
  for (;;) {
    while (start < xml.length && /\s/.test(xml[start] ?? '')) start += 1;
    if (xml.startsWith('<?', start)) {
      const end = xml.indexOf('?>', start);
      if (end < 0) return null;
      start = end + 2;
      continue;
    }
    if (xml.startsWith('<!--', start)) {
      const end = xml.indexOf('-->', start);
      if (end < 0) return null;
      start = end + 3;
      continue;
    }
    if (xml.startsWith('<!', start)) {
      const end = xml.indexOf('>', start);
      if (end < 0) return null;
      start = end + 1;
      continue;
    }
    break;
  }
  const end = findTagEnd(xml, start);
  if (end < 0) return null;
  return { start, openTag: xml.slice(start, end + 1), openEnd: end + 1 };
}

interface ElementSlice {
  readonly start: number;
  readonly end: number;
  readonly innerStart: number;
  readonly innerEnd: number;
  readonly openTag: string;
  readonly prefix: string;
}

/** 첫 번째 `localName` 요소의 위치(중첩 없는 OOXML 블록 전제). */
function findElement(xml: string, localName: string, from = 0): ElementSlice | null {
  const pattern = new RegExp(`<((?:[A-Za-z_][\\w.-]*:)?)${localName}\\b[^>]*>`, 'g');
  pattern.lastIndex = from;
  const match = pattern.exec(xml);
  if (match === null) return null;
  const start = match.index;
  const openEnd = findTagEnd(xml, start);
  if (openEnd < 0) return null;
  const openTag = xml.slice(start, openEnd + 1);
  const prefix = match[1] ?? '';
  if (openTag.endsWith('/>')) {
    return { start, end: openEnd + 1, innerStart: openEnd + 1, innerEnd: openEnd + 1, openTag, prefix };
  }
  const closeTag = `</${prefix}${localName}>`;
  const close = xml.indexOf(closeTag, openEnd + 1);
  if (close < 0) return null;
  return { start, end: close + closeTag.length, innerStart: openEnd + 1, innerEnd: close, openTag, prefix };
}

function spliceInner(xml: string, element: ElementSlice, inner: string): string {
  return `${xml.slice(0, element.innerStart)}${inner}${xml.slice(element.innerEnd)}`;
}

function reject(feature: string, reason: string, message: string): StructureShiftError {
  return new StructureShiftError('unsupported-feature', message, reason, feature);
}

function withFeature(error: unknown, feature: string): never {
  if (error instanceof StructureShiftError) {
    if (error.feature !== undefined) throw error;
    throw new StructureShiftError(error.code, error.message, error.detailReason, feature);
  }
  throw error;
}

function parseRefAttr(value: string, feature: string, spec: StructureShiftSpec): CellRange {
  try {
    const parsed = parseRange(value);
    const range: CellRange = spec.axis === 'rows'
      ? { from: { row: Math.min(parsed.from.row, parsed.to.row), column: parsed.from.column }, to: { row: Math.max(parsed.from.row, parsed.to.row), column: parsed.to.column } }
      : { from: { row: parsed.from.row, column: Math.min(parsed.from.column, parsed.to.column) }, to: { row: parsed.to.row, column: Math.max(parsed.from.column, parsed.to.column) } };
    return range;
  } catch {
    throw reject(feature, 'unsupported-range', `범위 표기를 해석할 수 없어 행·열 이동으로 다시 쓸 수 없다: ${value}`);
  }
}

function mapSqrefList(sqref: string, spec: StructureShiftSpec, feature: string): string {
  const items = sqref.trim().split(/\s+/).filter((item) => item !== '');
  const out: string[] = [];
  for (const item of items) {
    let range: CellRange;
    try {
      range = parseRange(item);
    } catch {
      throw reject(feature, 'unsupported-sqref', `sqref 항목을 해석할 수 없어 행·열 이동으로 다시 쓸 수 없다: ${item}`);
    }
    const mapped = mapShiftRange({ from: { row: Math.min(range.from.row, range.to.row), column: Math.min(range.from.column, range.to.column) }, to: { row: Math.max(range.from.row, range.to.row), column: Math.max(range.from.column, range.to.column) } }, spec);
    if (mapped === null) continue;
    out.push(rangeAddress(mapped));
  }
  return out.join(' ');
}

function rewriteFormulaText(text: string, sheetName: string, spec: StructureShiftSpec, feature: string): string {
  const decoded = decodeXmlEntities(text);
  try {
    return transformFormulaReferences(decoded, {
      targetSheet: sheetName,
      contextSheet: sheetName,
      axis: spec.axis,
      op: spec.op,
      at0: spec.at0,
      count: spec.count,
    });
  } catch (error) {
    withFeature(error, feature);
  }
}

/** `formula`·`formula1`·`formula2` 요소의 텍스트를 이동한다. */
function rewriteFormulaElements(xml: string, sheetName: string, spec: StructureShiftSpec, feature: string): string {
  return xml.replace(
    /<(?:[A-Za-z_][\w.-]*:)?(formula[12]?)\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?\1>/g,
    (whole: string, _tag: string, content: string) => {
      const openEnd = whole.indexOf('>') + 1;
      const closeStart = whole.lastIndexOf('</');
      const rewritten = rewriteFormulaText(content, sheetName, spec, feature);
      if (rewritten === decodeXmlEntities(content)) return whole;
      return `${whole.slice(0, openEnd)}${escapeXmlText(rewritten)}${whole.slice(closeStart)}`;
    },
  );
}

/* ── 보존 블록 재작성 ─────────────────────────────────────────────── */

interface BlockRewriteContext {
  readonly sheetName: string;
  readonly sheetPartName: string;
  readonly sheetOrder: readonly string[];
  readonly mainPart: string;
  readonly parts: ReadonlyMap<string, Uint8Array>;
  readonly spec: StructureShiftSpec;
  readonly patchedParts: Map<string, Uint8Array>;
  readonly summary: BlockSummary[];
  readonly sheetRels: ReadonlyArray<{ id: string; type: string; target: string }>;
}

export interface BlockSummary {
  readonly feature: string;
  readonly action: 'rewritten' | 'unchanged' | 'dropped' | 'patched-part';
  readonly detail?: string;
}

function hasExtLst(xml: string): boolean {
  return /<(?:[A-Za-z_][\w.-]*:)?extLst\b/.test(xml);
}

function rewriteConditionalFormatting(xml: string, ctx: BlockRewriteContext): string | null {
  const feature = 'conditionalFormatting';
  if (hasExtLst(xml)) throw reject('extLst', 'unsupported-sheet-feature', '조건부 서식 블록 안의 확장(extLst)은 안전하게 다시 쓸 수 없다');
  const open = openTagOf(xml);
  if (open === null) throw reject(feature, 'unsupported-sheet-feature', '조건부 서식 블록을 해석할 수 없다');
  const sqref = readAttr(open.openTag, 'sqref');
  if (sqref === undefined) throw reject(feature, 'unsupported-sheet-feature', '조건부 서식 sqref가 없다');
  const mapped = mapSqrefList(sqref, ctx.spec, feature);
  if (mapped === '') return null; // 삭제 구간이 범위를 통째로 삼켰다
  const tag = replaceAttr(open.openTag, 'sqref', mapped);
  const body = rewriteFormulaElements(xml.slice(open.openEnd), ctx.sheetName, ctx.spec, feature);
  const result = `${tag}${body}`;
  ctx.summary.push({ feature, action: result === xml ? 'unchanged' : 'rewritten', detail: `sqref ${sqref} → ${mapped}` });
  return result;
}

function rewriteDataValidations(xml: string, ctx: BlockRewriteContext): string | null {
  const feature = 'dataValidations';
  if (hasExtLst(xml)) throw reject('extLst', 'unsupported-sheet-feature', '데이터 유효성 블록 안의 확장(extLst)은 안전하게 다시 쓸 수 없다');
  const open = openTagOf(xml);
  if (open === null) throw reject(feature, 'unsupported-sheet-feature', '데이터 유효성 블록을 해석할 수 없다');
  const closeStart = xml.lastIndexOf('</');
  const inner = closeStart > open.openEnd ? xml.slice(open.openEnd, closeStart) : '';
  let remaining = 0;
  const nextInner = inner.replace(
    /<(?:[A-Za-z_][\w.-]*:)?dataValidation\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z_][\w.-]*:)?dataValidation>)/g,
    (element: string) => {
      const elementOpenEnd = findTagEnd(element, 0);
      if (elementOpenEnd < 0) throw reject(feature, 'unsupported-sheet-feature', 'dataValidation 요소를 해석할 수 없다');
      const elementOpen = element.slice(0, elementOpenEnd + 1);
      const sqref = readAttr(elementOpen, 'sqref');
      if (sqref === undefined) throw reject(feature, 'unsupported-sheet-feature', 'dataValidation sqref가 없다');
      const mapped = mapSqrefList(sqref, ctx.spec, feature);
      if (mapped === '') return '';
      remaining += 1;
      const elementBody = rewriteFormulaElements(element.slice(elementOpenEnd + 1), ctx.sheetName, ctx.spec, feature);
      return `${replaceAttr(elementOpen, 'sqref', mapped)}${elementBody}`;
    },
  );
  if (remaining === 0) return null;
  let rootOpen = open.openTag;
  if (readAttr(rootOpen, 'count') !== undefined) rootOpen = replaceAttr(rootOpen, 'count', String(remaining));
  const result = closeStart > open.openEnd ? `${rootOpen}${nextInner}${xml.slice(closeStart)}` : rootOpen;
  ctx.summary.push({ feature, action: result === xml ? 'unchanged' : 'rewritten', detail: `${remaining}개 검사` });
  return result;
}

function rewriteIgnoredErrors(xml: string, ctx: BlockRewriteContext): string | null {
  const feature = 'ignoredErrors';
  if (hasExtLst(xml)) throw reject('extLst', 'unsupported-sheet-feature', 'ignoredErrors 블록 안의 확장(extLst)은 안전하게 다시 쓸 수 없다');
  const open = openTagOf(xml);
  if (open === null) throw reject(feature, 'unsupported-sheet-feature', 'ignoredErrors 블록을 해석할 수 없다');
  const closeStart = xml.lastIndexOf('</');
  const inner = closeStart > open.openEnd ? xml.slice(open.openEnd, closeStart) : '';
  let remaining = 0;
  const nextInner = inner.replace(
    /<(?:[A-Za-z_][\w.-]*:)?ignoredError\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z_][\w.-]*:)?ignoredError>)/g,
    (element: string) => {
      const elementOpenEnd = findTagEnd(element, 0);
      if (elementOpenEnd < 0) throw reject(feature, 'unsupported-sheet-feature', 'ignoredError 요소를 해석할 수 없다');
      const elementOpen = element.slice(0, elementOpenEnd + 1);
      const sqref = readAttr(elementOpen, 'sqref');
      if (sqref === undefined) throw reject(feature, 'unsupported-sheet-feature', 'ignoredError sqref가 없다');
      const mapped = mapSqrefList(sqref, ctx.spec, feature);
      if (mapped === '') return '';
      remaining += 1;
      return `${replaceAttr(elementOpen, 'sqref', mapped)}${element.slice(elementOpenEnd + 1)}`;
    },
  );
  if (remaining === 0) return null;
  const result = closeStart > open.openEnd ? `${open.openTag}${nextInner}${xml.slice(closeStart)}` : open.openTag;
  ctx.summary.push({ feature, action: result === xml ? 'unchanged' : 'rewritten', detail: `${remaining}개` });
  return result;
}

function rewriteSortConditions(xml: string, spec: StructureShiftSpec, feature: string): { xml: string; remaining: number } {
  let remaining = 0;
  const rewritten = xml.replace(
    /<(?:[A-Za-z_][\w.-]*:)?sortCondition\b[^>]*?(?:\/>|>\s*<\/(?:[A-Za-z_][\w.-]*:)?sortCondition>)/g,
    (element: string) => {
      const elementOpenEnd = findTagEnd(element, 0);
      if (elementOpenEnd < 0) return element;
      const elementOpen = element.slice(0, elementOpenEnd + 1);
      const ref = readAttr(elementOpen, 'ref');
      if (ref === undefined) return element;
      const range = parseRefAttr(ref, feature, spec);
      const mapped = mapShiftRange(range, spec);
      if (mapped === null) return '';
      remaining += 1;
      return `${replaceAttr(elementOpen, 'ref', rangeAddress(mapped))}${element.slice(elementOpenEnd + 1)}`;
    },
  );
  return { xml: rewritten, remaining };
}

function rewriteSortState(xml: string, ctx: BlockRewriteContext): string | null {
  const feature = 'sortState';
  if (hasExtLst(xml)) throw reject('extLst', 'unsupported-sheet-feature', 'sortState 블록 안의 확장(extLst)은 안전하게 다시 쓸 수 없다');
  const open = openTagOf(xml);
  if (open === null) throw reject(feature, 'unsupported-sheet-feature', 'sortState 블록을 해석할 수 없다');
  const ref = readAttr(open.openTag, 'ref');
  if (ref === undefined) throw reject(feature, 'unsupported-sheet-feature', 'sortState ref가 없다');
  const range = parseRefAttr(ref, feature, ctx.spec);
  const mapped = mapShiftRange(range, ctx.spec);
  if (mapped === null) return null; // 정렬 범위가 통째로 삭제됐다
  const conditions = rewriteSortConditions(xml.slice(open.openEnd), ctx.spec, feature);
  const result = `${replaceAttr(open.openTag, 'ref', rangeAddress(mapped))}${conditions.xml}`;
  ctx.summary.push({ feature, action: result === xml ? 'unchanged' : 'rewritten', detail: `ref ${ref} → ${rangeAddress(mapped)}` });
  return result;
}

function rewriteHyperlinks(xml: string, ctx: BlockRewriteContext): string {
  const feature = 'hyperlinks';
  if (hasExtLst(xml)) throw reject('extLst', 'unsupported-sheet-feature', 'hyperlinks 블록 안의 확장(extLst)은 안전하게 다시 쓸 수 없다');
  let changed = false;
  const result = xml.replace(
    /<(?:[A-Za-z_][\w.-]*:)?hyperlink\b[^>]*?(?:\/>|>\s*<\/(?:[A-Za-z_][\w.-]*:)?hyperlink>)/g,
    (element: string) => {
      const elementOpenEnd = findTagEnd(element, 0);
      if (elementOpenEnd < 0) throw reject(feature, 'unsupported-sheet-feature', 'hyperlink 요소를 해석할 수 없다');
      let elementOpen = element.slice(0, elementOpenEnd + 1);
      const ref = readAttr(elementOpen, 'ref');
      if (ref === undefined) throw reject(feature, 'unsupported-sheet-feature', 'hyperlink ref가 없다');
      const range = parseRefAttr(ref, feature, ctx.spec);
      const mapped = mapShiftRange(range, ctx.spec);
      if (mapped === null) {
        throw reject(feature, 'delete-overlap', `하이퍼링크(${ref})가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다`);
      }
      elementOpen = replaceAttr(elementOpen, 'ref', rangeAddress(mapped));
      const location = readAttr(elementOpen, 'location');
      if (location !== undefined && location !== '') {
        const rewritten = rewriteFormulaText(location, ctx.sheetName, ctx.spec, feature);
        if (rewritten !== location) elementOpen = replaceAttr(elementOpen, 'location', rewritten);
      }
      if (elementOpen !== element.slice(0, elementOpenEnd + 1)) changed = true;
      return `${elementOpen}${element.slice(elementOpenEnd + 1)}`;
    },
  );
  ctx.summary.push({ feature, action: changed ? 'rewritten' : 'unchanged' });
  return result;
}

function deleteRange(spec: StructureShiftSpec): { start: number; end: number } {
  return { start: spec.at0, end: spec.at0 + spec.count - 1 };
}

function rewriteAutoFilter(xml: string, ctx: BlockRewriteContext): string {
  const feature = 'autoFilter';
  if (hasExtLst(xml)) throw reject('extLst', 'unsupported-sheet-feature', 'autoFilter 블록 안의 확장(extLst)은 안전하게 다시 쓸 수 없다');
  const open = openTagOf(xml);
  if (open === null) throw reject(feature, 'unsupported-sheet-feature', 'autoFilter 블록을 해석할 수 없다');
  const ref = readAttr(open.openTag, 'ref');
  if (ref === undefined) throw reject(feature, 'unsupported-sheet-feature', 'autoFilter ref가 없다');
  const range = parseRefAttr(ref, feature, ctx.spec);
  const { spec } = ctx;
  let mapped: CellRange | null;
  if (spec.axis === 'rows') {
    if (spec.op === 'delete') {
      const del = deleteRange(spec);
      if (del.start <= range.from.row && range.from.row <= del.end) {
        throw reject(feature, 'delete-overlap', `자동 필터(${ref})의 헤더 행이 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다`);
      }
    }
    mapped = mapShiftRange(range, spec);
  } else {
    const fromCol = range.from.column;
    const toCol = range.to.column;
    if (spec.op === 'insert') {
      if (spec.at0 <= fromCol) mapped = mapShiftRange(range, spec);
      else if (spec.at0 > toCol) mapped = range;
      else throw reject(feature, 'unsupported-autoFilter-column-insert', `자동 필터(${ref}) 범위 안으로의 열 삽입은 필터 열(colId)을 안전하게 다시 쓸 수 없다`);
    } else {
      const del = deleteRange(spec);
      if (del.end < fromCol) mapped = mapShiftRange(range, spec);
      else if (spec.at0 > toCol) mapped = range;
      else throw reject(feature, 'delete-overlap', `자동 필터(${ref}) 열 범위가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다`);
    }
  }
  if (mapped === null) {
    throw reject(feature, 'delete-overlap', `자동 필터(${ref}) 범위가 남지 않아 안전하게 다시 쓸 수 없다`);
  }
  let rootOpen = replaceAttr(open.openTag, 'ref', rangeAddress(mapped));
  let body = xml.slice(open.openEnd);
  // autoFilter 안의 sortState(필터 정렬 상태)가 있으면 같은 규칙으로 옮긴다.
  const sort = findElement(body, 'sortState');
  if (sort !== null) {
    const sortXml = body.slice(sort.start, sort.end);
    const sortOpen = openTagOf(sortXml);
    const sortRef = sortOpen === null ? undefined : readAttr(sortOpen.openTag, 'ref');
    if (sortOpen !== null && sortRef !== undefined) {
      const sortRange = parseRefAttr(sortRef, `${feature}.sortState`, spec);
      const sortMapped = mapShiftRange(sortRange, spec);
      if (sortMapped === null) {
        throw reject(feature, 'delete-overlap', `자동 필터 정렬 상태(${sortRef})가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다`);
      }
      const conditions = rewriteSortConditions(sortXml.slice(sortOpen.openEnd), spec, `${feature}.sortState`);
      const newSort = `${replaceAttr(sortOpen.openTag, 'ref', rangeAddress(sortMapped))}${conditions.xml}`;
      body = `${body.slice(0, sort.start)}${newSort}${body.slice(sort.end)}`;
    }
  }
  const result = `${rootOpen}${body}`;
  ctx.summary.push({ feature, action: result === xml ? 'unchanged' : 'rewritten', detail: `ref ${ref} → ${rangeAddress(mapped)}` });
  return result;
}

/* ── 그림 앵커 ─────────────────────────────────────────────────────── */

function readChildIndex(segmentXml: string, localName: 'col' | 'row', partName: string): number {
  const element = findElement(segmentXml, localName);
  if (element === null) throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 앵커의 ${localName} 좌표가 없다`);
  const value = Number(segmentXml.slice(element.innerStart, element.innerEnd).trim());
  if (!Number.isInteger(value) || value < 0) {
    throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 앵커 ${localName} 좌표(${value})를 해석할 수 없다`);
  }
  return value;
}

function writeChildIndex(segmentXml: string, localName: 'col' | 'row', value: number): string {
  const element = findElement(segmentXml, localName);
  if (element === null) return segmentXml;
  return spliceInner(segmentXml, element, String(value));
}

function readChildOffset(segmentXml: string, localName: 'colOff' | 'rowOff', partName: string): number {
  const element = findElement(segmentXml, localName);
  if (element === null) return 0;
  const value = Number(segmentXml.slice(element.innerStart, element.innerEnd).trim());
  if (!Number.isInteger(value) || value < 0) {
    throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 앵커 ${localName} 오프셋(${value})을 해석할 수 없다`);
  }
  return value;
}

/**
 * `twoCellAnchor editAs` 의미(ISO/IEC 29500 §20.5.2.33):
 *  - `twoCell`(기본): 셀과 함께 이동·크기 변경 — from·to를 함께 재매핑
 *  - `oneCell`: 셀과 함께 이동하되 크기 고정 — 내부(스팬 안) 삽입은 행 높이 없이 크기를 보존할 수 없어 명시 거절,
 *    앵커 전부 이전/이후 이동만 재매핑
 *  - `absolute`: 셀 이동·크기 변경에 반응하지 않음 — 앵커를 그대로 둔다
 */
function mapAnchorAxis(
  startValue: number,
  startOffset: number,
  endValue: number | null,
  endOffset: number,
  spec: StructureShiftSpec,
  partName: string,
  editAs: string,
): { start: number; end: number | null } {
  const { op, at0, count } = spec;
  if (editAs === 'absolute') {
    return { start: startValue, end: endValue };
  }
  if (op === 'insert') {
    if (editAs === 'oneCell' && endValue !== null && startValue < at0 && endValue >= at0) {
      throw reject('drawing', 'oneCell-anchor-interior-insert', `${partName}: oneCell 앵커 내부 삽입은 크기를 보존할 수 없어 다시 쓰지 않는다 — 문서는 바뀌지 않았다`);
    }
    return {
      start: startValue >= at0 ? startValue + count : startValue,
      end: endValue === null ? null : endValue >= at0 ? endValue + count : endValue,
    };
  }
  const del = deleteRange(spec);
  if (endValue === null) {
    // oneCellAnchor: from만 좌표를 갖는다(크기는 ext). 삭제 구간이 from 이후면 그대로, from 이전이면 이동.
    if (startValue > del.end) return { start: startValue - count, end: null };
    if (startValue >= del.start) {
      throw reject('drawing', 'delete-overlap', `${partName}: 그림/개체 앵커(행·열 ${startValue})가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다`);
    }
    return { start: startValue, end: null };
  }
  // 경계 정밀도: to(row|col, offset)는 앵커의 끝 **모서리**다. to.row=3,rowOff=0은 3행 윗변에서 끝나
  // 3행을 차지하지 않는다 → 3행 삭제와 겹치는 것은 toOff>0일 때뿐이다(m-2).
  const overlaps = startValue <= del.end && (endValue > del.start || (endValue === del.start && endOffset > 0));
  if (overlaps) {
    throw reject('drawing', 'delete-overlap', `${partName}: 그림/개체 앵커(행·열 ${startValue}..${endValue})가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다`);
  }
  if (startValue > del.end) {
    return { start: startValue - count, end: endValue - count };
  }
  void startOffset;
  return { start: startValue, end: endValue };
}

function rewriteDrawingXml(xml: string, partName: string, spec: StructureShiftSpec): { xml: string; changed: boolean; anchors: number } {
  const root = splitRootChildren(xml, 'wsDr');
  if (root === null) throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 그리기 XML 구조를 해석할 수 없다`);
  const openStart = xml.indexOf(root.openTag);
  const closeIndex = xml.lastIndexOf(root.closeTag);
  const body = xml.slice(openStart + root.openTag.length, closeIndex);
  let changed = false;
  let anchors = 0;
  const pieces: string[] = [];
  // 원본 블록 사이의 공백·주석은 보존한다.
  let cursor = 0;
  for (const block of root.blocks) {
    const at = body.indexOf(block.xml, cursor);
    if (at < 0) throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 그리기 블록 경계를 찾을 수 없다`);
    if (at > cursor) pieces.push(body.slice(cursor, at));
    pieces.push(rewriteAnchorBlock(block, partName, spec, (didChange) => { if (didChange) changed = true; }));
    anchors += 1;
    cursor = at + block.xml.length;
  }
  if (cursor < body.length) pieces.push(body.slice(cursor));
  const next = `${xml.slice(0, openStart + root.openTag.length)}${pieces.join('')}${xml.slice(closeIndex)}`;
  return { xml: next, changed, anchors };
}

function rewriteAnchorBlock(block: TopBlock, partName: string, spec: StructureShiftSpec, onChange: (changed: boolean) => void): string {
  if (block.localName === 'absoluteAnchor') return block.xml;
  if (block.localName !== 'twoCellAnchor' && block.localName !== 'oneCellAnchor') {
    throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 해석할 수 없는 그리기 앵커 ${block.localName}`);
  }
  const axisTag = spec.axis === 'rows' ? 'row' : 'col';
  const offsetTag = spec.axis === 'rows' ? 'rowOff' : 'colOff';
  const open = openTagOf(block.xml);
  const editAs = open === null ? undefined : readAttr(open.openTag, 'editAs');
  if (editAs !== undefined && editAs !== 'twoCell' && editAs !== 'oneCell' && editAs !== 'absolute') {
    throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: 해석할 수 없는 twoCellAnchor editAs=${editAs}`);
  }
  const fromElement = findElement(block.xml, 'from');
  if (fromElement === null) throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: ${block.localName}에 from 앵커가 없다`);
  const fromXml = block.xml.slice(fromElement.start, fromElement.end);
  const fromValue = readChildIndex(fromXml, axisTag, partName);
  const fromOffset = readChildOffset(fromXml, offsetTag, partName);
  let toElement: ElementSlice | null = null;
  let toValue: number | null = null;
  let toOffset = 0;
  if (block.localName === 'twoCellAnchor') {
    toElement = findElement(block.xml, 'to');
    if (toElement === null) throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: twoCellAnchor에 to 앵커가 없다`);
    const toXml = block.xml.slice(toElement.start, toElement.end);
    toValue = readChildIndex(toXml, axisTag, partName);
    toOffset = readChildOffset(toXml, offsetTag, partName);
  }
  let mapped: { start: number; end: number | null };
  try {
    mapped = mapAnchorAxis(fromValue, fromOffset, toValue, toOffset, spec, partName, editAs ?? 'twoCell');
  } catch (error) {
    withFeature(error, 'drawing');
  }
  if (mapped.start === fromValue && (mapped.end === null || mapped.end === toValue)) return block.xml;
  onChange(true);
  let replaced = block.xml.slice(0, fromElement.start) + writeChildIndex(fromXml, axisTag, mapped.start) + block.xml.slice(fromElement.end);
  if (toElement !== null && mapped.end !== null) {
    // fromXml 길이가 변하지 않아(숫자 길이 변동 가능) to 위치를 다시 찾는다.
    const nextTo = findElement(replaced, 'to');
    if (nextTo === null) throw reject('drawing', 'unsupported-drawing-anchor', `${partName}: twoCellAnchor의 to 앵커를 다시 찾지 못했다`);
    const toXml = replaced.slice(nextTo.start, nextTo.end);
    replaced = replaced.slice(0, nextTo.start) + writeChildIndex(toXml, axisTag, mapped.end) + replaced.slice(nextTo.end);
  }
  return replaced;
}

/* ── 표 ───────────────────────────────────────────────────────────── */

function attrNumber(attrs: string, name: string, fallback: number): number {
  const raw = readAttr(attrs, name);
  if (raw === undefined || raw.trim() === '') return fallback;
  const value = Number(raw);
  return Number.isFinite(value) ? value : fallback;
}

function rewriteTableXml(xml: string, partName: string, spec: StructureShiftSpec): { xml: string; changed: boolean } {
  if (spec.axis === 'cols') {
    throw reject('tableParts', 'unsupported-table-column-shift', `${partName}: 표 열 구조(tableColumn·colId)는 열 이동으로 안전하게 다시 쓸 수 없다`);
  }
  const open = openTagOf(xml);
  if (open === null) throw reject('tableParts', 'unsupported-sheet-feature', `${partName}: 표 XML을 해석할 수 없다`);
  const ref = readAttr(open.openTag, 'ref');
  if (ref === undefined) throw reject('tableParts', 'unsupported-sheet-feature', `${partName}: 표 ref가 없다`);
  const range = parseRefAttr(ref, 'tableParts', spec);
  const headerCount = attrNumber(open.openTag, 'headerRowCount', 1);
  const totalsCount = attrNumber(open.openTag, 'totalsRowCount', 0);
  if (spec.op === 'delete') {
    const del = deleteRange(spec);
    if (headerCount > 0) {
      const headerEnd = range.from.row + headerCount - 1;
      if (del.start <= headerEnd && del.end >= range.from.row) {
        throw reject('tableParts', 'delete-overlap', `표(${ref})의 헤더 행이 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다`);
      }
    }
    if (totalsCount > 0) {
      const totalsStart = range.to.row - totalsCount + 1;
      if (del.start <= range.to.row && del.end >= totalsStart) {
        throw reject('tableParts', 'delete-overlap', `표(${ref})의 합계 행이 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다`);
      }
    }
  }
  const mapped = mapShiftRange(range, spec);
  if (mapped === null) {
    throw reject('tableParts', 'delete-overlap', `표(${ref}) 범위가 남지 않아 안전하게 다시 쓸 수 없다`);
  }
  let next = `${xml.slice(0, open.start)}${replaceAttr(open.openTag, 'ref', rangeAddress(mapped))}${xml.slice(open.openEnd)}`;
  const filter = findElement(next, 'autoFilter');
  if (filter !== null) {
    const filterXml = next.slice(filter.start, filter.end);
    const filterOpenEnd = findTagEnd(filterXml, 0);
    if (filterOpenEnd >= 0) {
      const filterOpen = filterXml.slice(0, filterOpenEnd + 1);
      const filterRef = readAttr(filterOpen, 'ref');
      if (filterRef !== undefined) {
        const filterRange = parseRefAttr(filterRef, 'tableParts.autoFilter', spec);
        const filterMapped = mapShiftRange(filterRange, spec);
        if (filterMapped === null) throw reject('tableParts', 'delete-overlap', `표 자동 필터(${filterRef}) 범위가 남지 않는다`);
        const newFilter = `${replaceAttr(filterOpen, 'ref', rangeAddress(filterMapped))}${filterXml.slice(filterOpenEnd + 1)}`;
        next = `${next.slice(0, filter.start)}${newFilter}${next.slice(filter.end)}`;
      }
    }
  }
  const sort = findElement(next, 'sortState');
  if (sort !== null) {
    const sortXml = next.slice(sort.start, sort.end);
    const sortOpen = openTagOf(sortXml);
    const sortRef = sortOpen === null ? undefined : readAttr(sortOpen.openTag, 'ref');
    if (sortOpen !== null && sortRef !== undefined) {
      const sortRange = parseRefAttr(sortRef, 'tableParts.sortState', spec);
      const sortMapped = mapShiftRange(sortRange, spec);
      if (sortMapped === null) throw reject('tableParts', 'delete-overlap', `표 정렬 상태(${sortRef}) 범위가 남지 않는다`);
      const conditions = rewriteSortConditions(sortXml.slice(sortOpen.openEnd), spec, 'tableParts.sortState');
      const newSort = `${replaceAttr(sortOpen.openTag, 'ref', rangeAddress(sortMapped))}${conditions.xml}`;
      next = `${next.slice(0, sort.start)}${newSort}${next.slice(sort.end)}`;
    }
  }
  return { xml: next, changed: next !== xml };
}

/* ── 다른 파트의 대상 시트 참조 판정 ───────────────────────────────── */

const IDENT_START = /[\p{L}_]/u;
const IDENT_CHAR = /[\p{L}\p{N}_.]/u;

function sheetOrderIndex(sheetOrder: readonly string[], name: string): number {
  const lower = name.toLowerCase();
  return sheetOrder.findIndex((candidate) => candidate.toLowerCase() === lower);
}

/**
 * 수식/위치 텍스트가 `sheetName` 시트를 **토큰 수준**으로 참조하는지 판정한다.
 * 문자열 리터럴은 건너뛰고, 따옴표/비따옴표 시트 접두사와 3D 범위(`A:B!`)가 대상 시트를 포함하면 참이다.
 */
export function referencesSheetToken(text: string, sheetName: string, sheetOrder: readonly string[] = []): boolean {
  const targetLower = sheetName.toLowerCase();
  const nameIsTarget = (name: string) => name.toLowerCase() === targetLower;
  const rangeCoversTarget = (a: string, b: string): boolean => {
    if (nameIsTarget(a) || nameIsTarget(b)) return true;
    const indexA = sheetOrderIndex(sheetOrder, a);
    const indexB = sheetOrderIndex(sheetOrder, b);
    const indexTarget = sheetOrderIndex(sheetOrder, sheetName);
    if (indexA < 0 || indexB < 0 || indexTarget < 0) return false;
    return Math.min(indexA, indexB) <= indexTarget && indexTarget <= Math.max(indexA, indexB);
  };
  const n = text.length;
  let i = 0;
  const readQuoted = (start: number): { content: string; end: number; closed: boolean } => {
    let j = start + 1;
    let content = '';
    while (j < n) {
      if (text[j] === "'") {
        if (text[j + 1] === "'") {
          content += "'";
          j += 2;
          continue;
        }
        return { content, end: j + 1, closed: true };
      }
      content += text[j]!;
      j += 1;
    }
    return { content, end: j, closed: false };
  };
  const readBare = (start: number): number => {
    let j = start;
    while (j < n && IDENT_CHAR.test(text[j]!)) j += 1;
    return j;
  };
  while (i < n) {
    const ch = text[i]!;
    if (ch === '"') {
      i += 1;
      while (i < n) {
        if (text[i] === '"') {
          if (text[i + 1] === '"') {
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        i += 1;
      }
      continue;
    }
    if (ch === '[') {
      // 외부 통합 문서 참조 — 다른 통합 문서의 시트이므로 이 통합 문서의 이동과 무관하다.
      const close = text.indexOf(']', i + 1);
      if (close < 0) {
        i += 1;
        continue;
      }
      i = close + 1;
      if (text[i] === "'") {
        const quoted = readQuoted(i);
        i = quoted.end;
      } else {
        i = readBare(i);
      }
      if (text[i] === '!') i += 1;
      continue;
    }
    if (ch === "'") {
      const quoted = readQuoted(i);
      if (!quoted.closed) return false;
      let j = quoted.end;
      const components = quoted.content.split(':');
      if (components.length > 1) {
        // 'Sheet 1:Sheet 3'! 형태
        if (text[j] === '!' && rangeCoversTarget(components[0] ?? '', components[1] ?? '')) return true;
        i = j;
        continue;
      }
      if (componentExternal(quoted.content)) {
        i = j;
        continue;
      }
      if (text[j] === '!') {
        if (nameIsTarget(quoted.content)) return true;
        i = j + 1;
        continue;
      }
      if (text[j] === ':') {
        let k = j + 1;
        let second: string | null = null;
        if (text[k] === "'") {
          const secondQuoted = readQuoted(k);
          if (!secondQuoted.closed) return false;
          second = secondQuoted.content;
          k = secondQuoted.end;
        } else {
          const end = readBare(k);
          if (end > k) {
            second = text.slice(k, end);
            k = end;
          }
        }
        if (second !== null && text[k] === '!' && rangeCoversTarget(quoted.content, second)) return true;
        i = k + 1;
        continue;
      }
      i = j;
      continue;
    }
    if (IDENT_START.test(ch)) {
      const end = readBare(i);
      const token = text.slice(i, end);
      if (text[end] === '!') {
        if (nameIsTarget(token)) return true;
        i = end + 1;
        continue;
      }
      if (text[end] === ':') {
        let k = end + 1;
        let second: string | null = null;
        if (text[k] === "'") {
          const secondQuoted = readQuoted(k);
          if (!secondQuoted.closed) return false;
          second = secondQuoted.content;
          k = secondQuoted.end;
        } else {
          const secondEnd = readBare(k);
          if (secondEnd > k) {
            second = text.slice(k, secondEnd);
            k = secondEnd;
          }
        }
        if (second !== null && text[k] === '!' && rangeCoversTarget(token, second)) return true;
        i = k + 1;
        continue;
      }
      i = end;
      continue;
    }
    i += 1;
  }
  return false;
}

function componentExternal(content: string): boolean {
  return content.includes('[') || content.includes(']');
}

/* ── 관계 파트 해석 ───────────────────────────────────────────────── */

interface RelEntry {
  readonly id: string;
  readonly type: string;
  readonly target: string;
}

function relsPathOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  const dir = slash < 0 ? '' : partName.slice(0, slash + 1);
  const file = partName.slice(dir.length);
  return `${dir}_rels/${file}.rels`;
}

function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const stack: string[] = [];
  for (const segment of `${baseDir}${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function readPartRels(parts: ReadonlyMap<string, Uint8Array>, partName: string): RelEntry[] {
  const bytes = parts.get(relsPathOf(partName));
  if (bytes === undefined) return [];
  const xml = strFromU8(bytes);
  const out: RelEntry[] = [];
  for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const tag = match[0];
    const id = readAttr(tag, 'Id');
    const type = readAttr(tag, 'Type');
    const target = readAttr(tag, 'Target');
    const mode = readAttr(tag, 'TargetMode');
    if (id === undefined || type === undefined || target === undefined) continue;
    if (mode === 'External') continue;
    out.push({ id, type, target });
  }
  return out;
}

/* ── 계획 진입점 ───────────────────────────────────────────────────── */

export interface StructureShiftXmlInput {
  readonly sheetName: string;
  readonly sheetPartName: string;
  readonly sheetOrder: readonly string[];
  readonly mainPart: string;
  readonly parts: ReadonlyMap<string, Uint8Array>;
  readonly spec: StructureShiftSpec;
}

export interface StructureShiftXmlPlan {
  readonly transformedLocalNames: ReadonlySet<string>;
  readonly transformBlock: (blockIndex: number, localName: string, xml: string) => string | null;
  readonly patchedParts: ReadonlyMap<string, Uint8Array>;
  readonly summary: readonly BlockSummary[];
}

const HANDLED_BLOCK_NAMES = new Set([
  'conditionalFormatting',
  'dataValidations',
  'ignoredErrors',
  'sortState',
  'hyperlinks',
  'autoFilter',
  'drawing',
  'tableParts',
]);

/** 대상 시트에 남아 있으면 전체 무변경으로 거절할 보존 블록 → feature 이름. */
const BLOCKED_BLOCK_FEATURES: Readonly<Record<string, string>> = {
  legacyDrawing: 'drawing',
  legacyDrawingHF: 'drawing',
  oleObjects: 'oleObjects',
  controls: 'oleObjects',
  extLst: 'extLst',
  sheetProtection: 'sheetProtection',
  protectedRanges: 'sheetProtection',
  rowBreaks: 'pageBreaks',
  colBreaks: 'pageBreaks',
  dataConsolidate: 'dataConsolidate',
  scenarios: 'scenarios',
  customSheetViews: 'customSheetViews',
  cellWatches: 'cellWatches',
  smartTags: 'smartTags',
  webPublishItems: 'webPublishItems',
};

/** 대상 시트의 참조 없는 보존 블록 — 바이트 그대로 둔다. */
const PASSTHROUGH_BLOCK_NAMES = new Set([
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'mergeCells',
  'phoneticPr',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'picture',
]);

export function planStructureShiftXml(input: StructureShiftXmlInput): StructureShiftXmlPlan {
  const { sheetName, sheetPartName, sheetOrder, mainPart, parts, spec } = input;
  const sheetBytes = parts.get(sheetPartName);
  if (sheetBytes === undefined) {
    throw reject('sheet', 'unsupported-sheet-feature', `대상 시트 파트(${sheetPartName})가 패키지에 없다`);
  }
  const sheetXml = strFromU8(sheetBytes);
  const split = splitWorksheet(sheetXml);
  if (split === null) throw reject('sheet', 'unsupported-sheet-feature', '대상 시트 XML 구조를 해석할 수 없다');
  const sheetRels = readPartRels(parts, sheetPartName);

  const ctx: BlockRewriteContext = {
    sheetName,
    sheetPartName,
    sheetOrder,
    mainPart,
    parts,
    spec,
    patchedParts: new Map(),
    summary: [],
    sheetRels,
  };

  const results: Array<string | null | undefined> = new Array(split.blocks.length).fill(undefined);
  const handled = new Set<string>();

  split.blocks.forEach((block, index) => {
    const localName = block.localName;
    if (PASSTHROUGH_BLOCK_NAMES.has(localName)) return;
    const blockedFeature = BLOCKED_BLOCK_FEATURES[localName];
    if (blockedFeature !== undefined) {
      throw reject(blockedFeature, 'unsupported-sheet-feature', `대상 시트에 ${localName}가 있어 행·열을 안전하게 이동할 수 없다`);
    }
    if (!HANDLED_BLOCK_NAMES.has(localName)) {
      throw reject(localName, 'unsupported-sheet-block', `대상 시트의 ${localName} 블록은 안전하게 다시 쓸 수 없다`);
    }
    handled.add(localName);
    switch (localName) {
      case 'conditionalFormatting':
        results[index] = rewriteConditionalFormatting(block.xml, ctx);
        break;
      case 'dataValidations':
        results[index] = rewriteDataValidations(block.xml, ctx);
        break;
      case 'ignoredErrors':
        results[index] = rewriteIgnoredErrors(block.xml, ctx);
        break;
      case 'sortState':
        results[index] = rewriteSortState(block.xml, ctx);
        break;
      case 'hyperlinks':
        results[index] = rewriteHyperlinks(block.xml, ctx);
        break;
      case 'autoFilter':
        results[index] = rewriteAutoFilter(block.xml, ctx);
        break;
      case 'drawing':
        planDrawingBlock(block.xml, ctx);
        break;
      case 'tableParts':
        planTablePartsBlock(block.xml, ctx);
        break;
      default:
        break;
    }
  });

  planDefinedNames(ctx);
  checkCrossSheetReferences(ctx);

  const transformBlock = (blockIndex: number, localName: string, xml: string): string | null => {
    void localName;
    const planned = results[blockIndex];
    return planned === undefined ? xml : planned;
  };

  return {
    transformedLocalNames: handled,
    transformBlock,
    patchedParts: ctx.patchedParts,
    summary: ctx.summary,
  };
}

function planDrawingBlock(blockXml: string, ctx: BlockRewriteContext): void {
  const open = openTagOf(blockXml);
  if (open === null) throw reject('drawing', 'unsupported-sheet-feature', 'drawing 블록을 해석할 수 없다');
  const relId = readAttr(open.openTag, 'r:id') ?? readAttr(open.openTag, 'id');
  if (relId === undefined) throw reject('drawing', 'unsupported-sheet-feature', 'drawing 블록에 관계 id가 없다');
  const rel = ctx.sheetRels.find((entry) => entry.id === relId);
  if (rel === undefined || !rel.type.endsWith('/drawing')) {
    throw reject('drawing', 'unsupported-sheet-feature', `drawing 관계(${relId})를 찾을 수 없다`);
  }
  const baseDir = ctx.sheetPartName.slice(0, ctx.sheetPartName.lastIndexOf('/') + 1);
  const drawingPart = resolveTarget(baseDir, rel.target);
  const bytes = ctx.parts.get(drawingPart);
  if (bytes === undefined) throw reject('drawing', 'unsupported-sheet-feature', `${drawingPart} 파트가 패키지에 없다`);
  const drawingXml = strFromU8(bytes);
  const rewritten = rewriteDrawingXml(drawingXml, drawingPart, ctx.spec);
  if (rewritten.changed) {
    ctx.patchedParts.set(drawingPart, strToU8(rewritten.xml));
    ctx.summary.push({ feature: 'drawing', action: 'patched-part', detail: `${drawingPart}: 앵커 ${rewritten.anchors}개` });
  } else {
    ctx.summary.push({ feature: 'drawing', action: 'unchanged', detail: `${drawingPart}: 앵커 ${rewritten.anchors}개` });
  }
}

function planTablePartsBlock(blockXml: string, ctx: BlockRewriteContext): void {
  if (ctx.spec.axis === 'cols') {
    throw reject('tableParts', 'unsupported-table-column-shift', '표(tableParts)가 있는 시트는 열 이동으로 표 열 구조를 안전하게 다시 쓸 수 없다');
  }
  const baseDir = ctx.sheetPartName.slice(0, ctx.sheetPartName.lastIndexOf('/') + 1);
  for (const match of blockXml.matchAll(/<(?:[A-Za-z_][\w.-]*:)?tablePart\b[^>]*\/?>/g)) {
    const tag = match[0];
    const relId = readAttr(tag, 'r:id') ?? readAttr(tag, 'id');
    if (relId === undefined) throw reject('tableParts', 'unsupported-sheet-feature', 'tablePart에 관계 id가 없다');
    const rel = ctx.sheetRels.find((entry) => entry.id === relId);
    if (rel === undefined || !rel.type.endsWith('/table')) {
      throw reject('tableParts', 'unsupported-sheet-feature', `tablePart 관계(${relId})를 찾을 수 없다`);
    }
    const tablePart = resolveTarget(baseDir, rel.target);
    const bytes = ctx.parts.get(tablePart);
    if (bytes === undefined) throw reject('tableParts', 'unsupported-sheet-feature', `${tablePart} 파트가 패키지에 없다`);
    const rewritten = rewriteTableXml(strFromU8(bytes), tablePart, ctx.spec);
    if (rewritten.changed) {
      ctx.patchedParts.set(tablePart, strToU8(rewritten.xml));
      ctx.summary.push({ feature: 'tableParts', action: 'patched-part', detail: tablePart });
    } else {
      ctx.summary.push({ feature: 'tableParts', action: 'unchanged', detail: tablePart });
    }
  }
}

function planDefinedNames(ctx: BlockRewriteContext): void {
  const bytes = ctx.parts.get(ctx.mainPart);
  if (bytes === undefined) return;
  const xml = strFromU8(bytes);
  let changed = 0;
  const next = xml.replace(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g, (whole: string, attrs: string, content: string) => {
    const localMatch = /\blocalSheetId\s*=\s*"(\d+)"/.exec(attrs);
    const localIndex = localMatch === null ? null : Number(localMatch[1]);
    const contextSheet = localIndex !== null && ctx.sheetOrder[localIndex] !== undefined ? ctx.sheetOrder[localIndex]! : '\u0000no-sheet';
    const decoded = decodeXmlEntities(content);
    const contextIsTarget = contextSheet.toLowerCase() === ctx.sheetName.toLowerCase();
    const mentions = contextIsTarget || referencesSheetToken(decoded, ctx.sheetName, ctx.sheetOrder);
    if (!mentions) return whole;
    let transformed: string = decoded;
    try {
      transformed = transformFormulaReferences(decoded, {
        targetSheet: ctx.sheetName,
        contextSheet,
        axis: ctx.spec.axis,
        op: ctx.spec.op,
        at0: ctx.spec.at0,
        count: ctx.spec.count,
      });
    } catch (error) {
      withFeature(error, 'definedName');
    }
    if (transformed === decoded) return whole;
    changed += 1;
    const openEnd = whole.indexOf('>') + 1;
    const closeStart = whole.lastIndexOf('</');
    return `${whole.slice(0, openEnd)}${escapeXmlText(transformed)}${whole.slice(closeStart)}`;
  });
  if (changed > 0) {
    ctx.patchedParts.set(ctx.mainPart, strToU8(next));
    ctx.summary.push({ feature: 'definedNames', action: 'rewritten', detail: `${changed}개` });
  }
}

function checkCrossSheetReferences(ctx: BlockRewriteContext): void {
  // 1) 다른 시트의 보존 블록(CF/DV formula, hyperlink location)이 대상 시트를 실제로 참조하는가.
  for (const [partName, bytes] of ctx.parts) {
    if (partName === ctx.sheetPartName) continue;
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(partName)) continue;
    const xml = strFromU8(bytes);
    for (const match of xml.matchAll(/<(?:[A-Za-z_][\w.-]*:)?formula[12]?\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?formula[12]?>/g)) {
      const text = decodeXmlEntities(match[1] ?? '');
      if (referencesSheetToken(text, ctx.sheetName, ctx.sheetOrder)) {
        throw reject('cross-sheet-preserved-block', 'unsupported-cross-sheet-reference', `다른 시트(${partName})의 보존 블록 수식이 대상 시트(${ctx.sheetName})를 참조해 안전하게 다시 쓸 수 없다`);
      }
    }
    for (const match of xml.matchAll(/<(?:[A-Za-z_][\w.-]*:)?hyperlink\b[^>]*\blocation\s*=\s*"([^"]*)"/g)) {
      const text = decodeXmlEntities(match[1] ?? '');
      if (referencesSheetToken(text, ctx.sheetName, ctx.sheetOrder)) {
        throw reject('cross-sheet-preserved-block', 'unsupported-cross-sheet-reference', `다른 시트(${partName})의 하이퍼링크 위치가 대상 시트(${ctx.sheetName})를 참조해 안전하게 다시 쓸 수 없다`);
      }
    }
  }
  // 2) 차트 수식·피벗 원본이 대상 시트를 실제로 참조하는가.
  for (const [partName, bytes] of ctx.parts) {
    if (/^xl\/charts\/[^/]+\.xml$/.test(partName)) {
      const xml = strFromU8(bytes);
      for (const match of xml.matchAll(/<(?:[A-Za-z_][\w.-]*:)?f\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?f>/g)) {
        const text = decodeXmlEntities(match[1] ?? '');
        if (referencesSheetToken(text, ctx.sheetName, ctx.sheetOrder)) {
          throw reject('charts', 'unsupported-cross-sheet-reference', `${partName}가 대상 시트(${ctx.sheetName})를 참조해 행·열 이동으로 참조가 어긋난다`);
        }
      }
      continue;
    }
    if (/^xl\/(pivotTables|pivotCache)\/[^/]+\.xml$/.test(partName)) {
      const xml = strFromU8(bytes);
      for (const match of xml.matchAll(/\bsheet\s*=\s*"([^"]*)"/g)) {
        const sheet = decodeXmlEntities(match[1] ?? '');
        if (sheet.toLowerCase() === ctx.sheetName.toLowerCase()) {
          throw reject('pivotTable', 'unsupported-cross-sheet-reference', `${partName}가 대상 시트(${ctx.sheetName})를 참조해 행·열 이동으로 참조가 어긋난다`);
        }
      }
    }
  }
}
