/**
 * PPTX 문단 직접 편집 — R1.1 Contract v1.1.0 (`pptx.text.edit`, `pptx.paragraph.{insert,split,merge}`).
 *
 * 원칙은 기존 OPC 편집과 같다: **파싱→재직렬화 금지**. 문단(`a:p`)의 자식 요소만 오프셋으로
 * 읽고, 편집 범위 밖의 런은 원문 바이트를 그대로 다시 쓴다.
 *
 * 평문 모델(REV.01 §2):
 *  - 평문 = 그 문단 안 `a:t` 텍스트 값(디코드 후)의 문서 순서 연결. UTF-16 코드 유닛, 0-based,
 *    `[start,end)`.
 *  - 비텍스트 요소 `e`(a:br, 주석 마커 등)의 gap `g(e)` = 문단 안에서 `e`보다 문서 순서상
 *    앞에 있는 평문 코드 유닛 수.
 *  - 삽입 `[s,s)→T`: `g(e) ≤ s` 요소는 새 텍스트 **앞**, `g(e) > s`는 새 텍스트 뒤.
 *  - 치환 `[start,end)→T`: `g(e) ≤ start` 요소는 왼쪽 그대로, `start < g(e) ≤ end` 요소는
 *    삭제하지 않고 원래 순서대로 새 텍스트 **바로 뒤**, `g(e) > end`는 그대로.
 *  - 필드(`a:fld`) 구간과 교차하거나 경계·오프셋이 그 안이면 `UNSUPPORTED_FEATURE`.
 *  - 복합 런(단일 `a:rPr?`+단일 `a:t`가 아닌 `a:r`) 내부를 가르면 `UNSUPPORTED_FEATURE`.
 *  - 경계가 런 내부를 가르면 `a:rPr`를 복제해 두 런으로 나누고, 새 텍스트는 시작 쪽(경계면 왼쪽)
 *    런의 `a:rPr`를 상속한다. 편집으로 새로 생기거나 나뉜 인접 런은 `a:rPr` 구조가 같으면 병합.
 */

import { PackageError } from './errors.js';
import { directChildren, findElement, type ElementRange } from './element.js';
import type { ShapeRecord } from './shapes.js';
import { assertXmlSafeText, decodeEntities, escapeXmlText } from './xml.js';

interface TextRunCtx {
  rPrRaw: string;
  rawRun: string;
  simple: boolean;
}

type ParaItem =
  | { kind: 'prop'; role: 'pPr' | 'endParaRPr'; raw: string }
  | { kind: 'text'; text: string; absStart: number; absEnd: number; run: TextRunCtx }
  | { kind: 'nontext'; raw: string; gap: number; owner?: TextRunCtx }
  | { kind: 'field'; raw: string; absStart: number; absEnd: number };

/** 복합 런(단일 rPr+t가 아닌 a:r) 조각들이 공유하는 문맥 — 편집 범위 밖이면 원문 런을 통째로 보존하는 데 쓴다. */
function complexOwnerOf(item: ParaItem): TextRunCtx | null {
  if (item.kind === 'text') return item.run.simple ? null : item.run;
  if (item.kind === 'nontext') return item.owner ?? null;
  return null;
}

/** 복합 런 그룹 전체가 편집 시작점 왼쪽에 있는가(모든 텍스트 absEnd ≤ start, 비텍스트 gap ≤ start). */
function complexGroupBefore(group: readonly ParaItem[], start: number): boolean {
  for (const item of group) {
    if (item.kind === 'text') {
      if (item.absEnd > start) return false;
    } else if (item.kind === 'nontext') {
      if (item.gap > start) return false;
    } else {
      return false;
    }
  }
  return true;
}

/** 복합 런 그룹 전체가 편집 끝점 오른쪽에 있는가(모든 텍스트 absStart ≥ end, 비텍스트 gap > end). */
function complexGroupAfter(group: readonly ParaItem[], end: number): boolean {
  for (const item of group) {
    if (item.kind === 'text') {
      if (item.absStart < end) return false;
    } else if (item.kind === 'nontext') {
      if (item.gap <= end) return false;
    } else {
      return false;
    }
  }
  return true;
}

function within(range: ElementRange, parent: ShapeRecord | ElementRange): boolean {
  return range.start >= parent.start && range.end <= parent.end;
}

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isLowSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

/** `a:t` 안의 텍스트. self-close면 빈 문자열. */
function readAtText(xml: string, t: ElementRange): string {
  if (t.selfClosing) return '';
  return decodeEntities(xml.slice(t.innerStart, t.innerEnd));
}

/** 문단 평문 — 문단 안 모든 `a:t` 값의 문서 순서 연결. */
export function pptxParagraphText(xml: string, paragraph: ElementRange): string {
  let text = '';
  if (paragraph.selfClosing) return text;
  for (const child of descendantElements(xml, paragraph, 'a:t')) {
    text += readAtText(xml, child);
  }
  return text;
}

/** 부모의 모든 하위 요소 중 이름이 같은 것을 문서 순서로 돌려준다. */
function descendantElements(xml: string, parent: ElementRange, name: string): ElementRange[] {
  const out: ElementRange[] = [];
  const visit = (range: ElementRange): void => {
    for (const child of directChildren(xml, range)) {
      if (child.name === name) out.push(child);
      if (!child.selfClosing) visit(child);
    }
  };
  visit(parent);
  return out;
}

function renameToRPr(raw: string, tag: 'a:defRPr' | 'a:endParaRPr'): string {
  return raw
    .replace(new RegExp(`^<${tag}\\b`), '<a:rPr')
    .replace(new RegExp(`</${tag}>$`), '</a:rPr>');
}

function itemizeParagraph(xml: string, paragraph: ElementRange): ParaItem[] {
  const items: ParaItem[] = [];
  if (paragraph.selfClosing) return items;
  let pos = 0;
  for (const child of directChildren(xml, paragraph)) {
    const raw = xml.slice(child.start, child.end);
    if (child.name === 'a:pPr') {
      items.push({ kind: 'prop', role: 'pPr', raw });
      continue;
    }
    if (child.name === 'a:endParaRPr') {
      items.push({ kind: 'prop', role: 'endParaRPr', raw });
      continue;
    }
    if (child.name === 'a:br') {
      items.push({ kind: 'nontext', raw, gap: pos });
      continue;
    }
    if (child.name === 'a:fld') {
      const start = pos;
      let text = '';
      for (const t of directChildren(xml, child, new Set(['a:t']))) text += readAtText(xml, t);
      pos += text.length;
      items.push({ kind: 'field', raw, absStart: start, absEnd: pos });
      continue;
    }
    if (child.name === 'a:r') {
      const parts = directChildren(xml, child);
      const rPr = parts.find((part) => part.name === 'a:rPr');
      const tChildren = parts.filter((part) => part.name === 'a:t');
      const others = parts.filter((part) => part.name !== 'a:rPr' && part.name !== 'a:t');
      const rPrRaw = rPr ? xml.slice(rPr.start, rPr.end) : '';
      if (tChildren.length === 0 && others.length === 0) {
        // 텍스트 없는 런(속성만) — 원문 보존.
        items.push({ kind: 'nontext', raw, gap: pos });
        continue;
      }
      const simple = tChildren.length === 1 && others.length === 0;
      const run: TextRunCtx = { rPrRaw, rawRun: raw, simple };
      if (simple) {
        const t = tChildren[0]!;
        const text = readAtText(xml, t);
        const start = pos;
        pos += text.length;
        items.push({ kind: 'text', text, absStart: start, absEnd: pos, run });
        continue;
      }
      // 복합 런 분해 — 비텍스트 자식은 런 문맥을 유지해 요소째 보존한다.
      for (const part of parts) {
        if (part.name === 'a:rPr') continue;
        if (part.name === 'a:t') {
          const text = readAtText(xml, part);
          const start = pos;
          pos += text.length;
          items.push({ kind: 'text', text, absStart: start, absEnd: pos, run });
        } else {
          items.push({
            kind: 'nontext',
            raw: `<a:r>${rPrRaw}${xml.slice(part.start, part.end)}</a:r>`,
            gap: pos,
            owner: run,
          });
        }
      }
      continue;
    }
    // 알 수 없는 자식(문단 속성 밖 확장 등)은 요소째 보존.
    items.push({ kind: 'nontext', raw, gap: pos });
  }
  return items;
}

function buildRunXml(rPrRaw: string, text: string): string {
  const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';
  return `<a:r>${rPrRaw}<a:t${preserve}>${escapeXmlText(text)}</a:t></a:r>`;
}

type Piece =
  | { kind: 'raw'; xml: string }
  | { kind: 'run'; rPr: string; text: string }
  | { kind: 'rawRun'; raw: string; rPr: string; text: string };

class PieceBuilder {
  private readonly pieces: Piece[] = [];

  raw(value: string): void {
    if (value.length === 0) return;
    this.pieces.push({ kind: 'raw', xml: value });
  }

  /** 새로 만들거나 나뉜 런을 쌓는다 — 같은 rPr의 인접 런은 병합한다. */
  run(rPr: string, text: string): void {
    if (text.length === 0) return;
    const last = this.pieces[this.pieces.length - 1];
    if (last && last.kind === 'run' && last.rPr === rPr) {
      last.text += text;
      return;
    }
    if (last && last.kind === 'rawRun' && last.rPr === rPr) {
      this.pieces[this.pieces.length - 1] = { kind: 'run', rPr, text: last.text + text };
      return;
    }
    this.pieces.push({ kind: 'run', rPr, text });
  }

  /**
   * 편집 범위 밖의 온전한 런 — 기본은 원문 바이트 그대로 둔다. 단, 바로 앞이 같은 rPr로
   * 새로 생기거나 나뉜 런이면 병합 규칙에 따라 하나로 합친다.
   */
  rawRun(raw: string, rPr: string, text: string): void {
    const last = this.pieces[this.pieces.length - 1];
    if (last && last.kind === 'run' && last.rPr === rPr) {
      last.text += text;
      return;
    }
    this.pieces.push({ kind: 'rawRun', raw, rPr, text });
  }

  finish(): string {
    return this.pieces
      .map((piece) => {
        if (piece.kind === 'raw') return piece.xml;
        if (piece.kind === 'rawRun') return piece.raw;
        return buildRunXml(piece.rPr, piece.text);
      })
      .join('');
  }
}

function assertBoundary(text: string, offset: number): void {
  if (offset > 0 && offset < text.length && isLowSurrogate(text.charCodeAt(offset)) && isHighSurrogate(text.charCodeAt(offset - 1))) {
    throw new PackageError('INVALID_REQUEST', `오프셋 ${offset}이 서로수 쌍 사이를 가른다`, {
      details: { offset },
    });
  }
}

function checkFieldsAndComplexRuns(items: ParaItem[], start: number, end: number, insertion: boolean): void {
  for (const item of items) {
    if (item.kind === 'field') {
      if (insertion) {
        if (item.absStart < start && start < item.absEnd) {
          throw new PackageError('UNSUPPORTED_FEATURE', '필드(a:fld) 구간 안의 경계는 편집할 수 없다');
        }
      } else if (start < item.absEnd && end > item.absStart) {
        throw new PackageError('UNSUPPORTED_FEATURE', '필드(a:fld) 구간과 교차하는 편집은 거부한다');
      }
    }
  }
  for (const item of items) {
    if (item.kind !== 'text' || item.run.simple) continue;
    if (insertion) {
      if (item.absStart < start && start < item.absEnd) {
        throw new PackageError('UNSUPPORTED_FEATURE', '복합 런 내부를 가르는 경계는 편집할 수 없다');
      }
    } else if (start < item.absEnd && end > item.absStart) {
      const coversWhole = start <= item.absStart && end >= item.absEnd;
      if (!coversWhole) {
        throw new PackageError('UNSUPPORTED_FEATURE', '복합 런 내부를 가르는 경계는 편집할 수 없다');
      }
    }
  }
}

function pickNewTextRpr(items: ParaItem[], offset: number, insertion: boolean): string {
  // 치환: start를 포함하는 런(시작 쪽 런)의 rPr. 삽입: 경계면 왼쪽 런의 rPr을 우선한다.
  if (!insertion) {
    for (const item of items) {
      if (item.kind !== 'text') continue;
      if (item.absStart <= offset && offset < item.absEnd) return item.run.rPrRaw;
    }
  }
  let left: TextRunCtx | null = null;
  for (const item of items) {
    if (item.kind !== 'text') continue;
    if (item.absEnd <= offset) {
      left = item.run;
      continue;
    }
    if (item.absStart <= offset && offset < item.absEnd) {
      if (!left) left = item.run;
      break;
    }
    break;
  }
  if (left) return left.rPrRaw;
  for (const item of items) if (item.kind === 'text') return item.run.rPrRaw;
  for (const item of items) {
    if (item.kind !== 'prop') continue;
    if (item.role === 'endParaRPr') return renameToRPr(item.raw, 'a:endParaRPr');
    const defRPr = /<a:defRPr\b[^>]*?(\/>|>[\s\S]*?<\/a:defRPr>)/.exec(item.raw);
    if (defRPr) return renameToRPr(defRPr[0], 'a:defRPr');
  }
  return '';
}

export interface PptxParagraphEditOutcome {
  xml: string;
  changed: boolean;
  before: string;
  after: string;
}

interface ParagraphContext {
  txBody: ElementRange;
  paragraphs: ElementRange[];
  items: ParaItem[];
  paragraph: ElementRange;
  plain: string;
}

/** 도형의 `p:txBody`와 target 문단을 찾는다. 없으면 `TARGET_NOT_FOUND`. */
function paragraphContext(xml: string, record: ShapeRecord, paragraphIndex: number): ParagraphContext {
  const txBody = findElement(xml, 'p:txBody', record.start);
  if (!txBody || !within(txBody, record)) {
    throw new PackageError('TARGET_NOT_FOUND', `shapeId=${record.shapeId ?? ''}에 텍스트 본문이 없다`, {
      details: { paragraphIndex },
    });
  }
  const paragraphs = directChildren(xml, txBody, new Set(['a:p']));
  const paragraph = paragraphs[paragraphIndex];
  if (!paragraph) {
    throw new PackageError('TARGET_NOT_FOUND', `문단 ${paragraphIndex}번이 없다(총 ${paragraphs.length}개)`, {
      details: { paragraphIndex, paragraphCount: paragraphs.length },
    });
  }
  const items = itemizeParagraph(xml, paragraph);
  const plain = pptxParagraphText(xml, paragraph);
  return { txBody, paragraphs, items, paragraph, plain };
}

function assertParagraphTarget(record: ShapeRecord): void {
  if (record.elementKind !== 'shape' && record.elementKind !== 'connector' && record.elementKind !== 'group') {
    throw new PackageError('UNSUPPORTED_FEATURE', `${record.elementKind}에는 문단 텍스트 편집을 하지 않는다(그림·표·차트 프레임)`, {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  if (record.elementKind === 'group') {
    throw new PackageError('UNSUPPORTED_FEATURE', '그룹 도형의 텍스트는 이 함수의 대상이 아니다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
}

function replaceParagraphRange(xml: string, paragraph: ElementRange, inner: string): string {
  if (paragraph.selfClosing) {
    const open = paragraph.openTag.replace(/\s*\/>\s*$/, '>');
    return xml.slice(0, paragraph.start) + `${open}${inner}</a:p>` + xml.slice(paragraph.end);
  }
  return xml.slice(0, paragraph.innerStart) + inner + xml.slice(paragraph.innerEnd);
}

/**
 * `pptx.text.edit` — 문단 문자 범위 편집 + 런 분할/병합.
 */
export function editPptxParagraph(
  xml: string,
  record: ShapeRecord,
  paragraphIndex: number,
  start: number,
  end: number,
  newText: string,
  expectedText?: string,
): PptxParagraphEditOutcome {
  assertParagraphTarget(record);
  assertXmlSafeText(newText);
  const context = paragraphContext(xml, record, paragraphIndex);
  const plain = context.plain;

  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start || end > plain.length) {
    throw new PackageError('INVALID_REQUEST', `편집 범위 [${start},${end})가 문단 길이 ${plain.length}와 맞지 않는다`, {
      details: { start, end, length: plain.length },
    });
  }
  if (expectedText !== undefined && plain !== expectedText) {
    throw new PackageError('STALE_REVISION', `현재 문단 평문은 "${plain}"이고 기대값은 "${expectedText}"다`, {
      details: { expectedText, actual: plain },
    });
  }
  assertBoundary(plain, start);
  assertBoundary(plain, end);
  const insertion = start === end;
  checkFieldsAndComplexRuns(context.items, start, end, insertion);

  const before = plain;
  if (insertion && newText.length === 0) {
    return { xml, changed: false, before, after: before };
  }
  if (!insertion && plain.slice(start, end) === newText) {
    return { xml, changed: false, before, after: before };
  }

  const after = plain.slice(0, start) + newText + plain.slice(end);
  const newRunRpr = pickNewTextRpr(context.items, start, insertion);
  const crossed: string[] = [];
  for (const item of context.items) {
    if (item.kind === 'nontext' && item.gap > start && item.gap <= end && start < end) crossed.push(item.raw);
  }

  const builder = new PieceBuilder();
  let emittedNew = false;
  const flushNew = (): void => {
    if (emittedNew) return;
    emittedNew = true;
    if (newText.length > 0) builder.run(newRunRpr, newText);
    for (const raw of crossed) builder.raw(raw);
  };

  let cursor = 0;
  while (cursor < context.items.length) {
    const item = context.items[cursor]!;
    const owner = complexOwnerOf(item);
    if (owner) {
      let groupEnd = cursor + 1;
      while (groupEnd < context.items.length && complexOwnerOf(context.items[groupEnd]!) === owner) groupEnd += 1;
      const group = context.items.slice(cursor, groupEnd);
      if (complexGroupBefore(group, start) || complexGroupAfter(group, end)) {
        // 편집 범위 밖의 복합 런은 조각내지 않고 원문 바이트(런 속성 포함)를 그대로 둔다.
        builder.raw(owner.rawRun);
        cursor = groupEnd;
        continue;
      }
    }
    cursor += 1;
    if (item.kind === 'prop') {
      if (item.role === 'endParaRPr' && !emittedNew && insertion && start === plain.length) flushNew();
      builder.raw(item.raw);
      continue;
    }
    if (item.kind === 'field') {
      // 필드 구간과 교차하지 않음이 검증됐다 — 편집 범위 밖이면 원문 그대로.
      if (item.absEnd <= start) builder.raw(item.raw);
      else if (item.absStart >= end) {
        flushNew();
        builder.raw(item.raw);
      } else {
        // 필드 전체가 범위 안에 있는 경우(교차 아님) — 필드 구간과 교차·경계 안 조건에서 이미 걸러진다.
        throw new PackageError('UNSUPPORTED_FEATURE', '필드(a:fld)는 이 편집으로 바꿀 수 없다');
      }
      continue;
    }
    if (item.kind === 'nontext') {
      if (item.gap <= start) {
        builder.raw(item.raw);
      } else if (item.gap <= end && start < end) {
        // 가로지른 요소 — 새 텍스트 바로 뒤로. (crossed에 이미 담았다)
      } else {
        flushNew();
        builder.raw(item.raw);
      }
      continue;
    }
    // text
    const { absStart: a, absEnd: b, text, run } = item;
    if (b <= start) {
      if (run.simple) builder.rawRun(run.rawRun, run.rPrRaw, text);
      else builder.run(run.rPrRaw, text);
      continue;
    }
    if (a >= end) {
      flushNew();
      if (run.simple) builder.rawRun(run.rawRun, run.rPrRaw, text);
      else builder.run(run.rPrRaw, text);
      continue;
    }
    // 범위와 겹치거나 삽입 경계가 런 내부
    const leftPart = a < start ? text.slice(0, start - a) : '';
    const rightPart = b > end ? text.slice(end - a) : '';
    if (leftPart.length > 0) builder.run(run.rPrRaw, leftPart);
    flushNew();
    if (rightPart.length > 0) builder.run(run.rPrRaw, rightPart);
  }
  if (!emittedNew) flushNew();

  const inner = builder.finish();
  const next = replaceParagraphRange(xml, context.paragraph, inner);
  return { xml: next, changed: next !== xml, before, after };
}

export interface PptxParagraphSplitOutcome {
  xml: string;
  before: string;
  left: string;
  right: string;
}

/** `pptx.paragraph.split` — 문단을 offset에서 둘로 나눈다(Enter). */
export function splitPptxParagraph(
  xml: string,
  record: ShapeRecord,
  paragraphIndex: number,
  offset: number,
  expectedText?: string,
): PptxParagraphSplitOutcome {
  assertParagraphTarget(record);
  const context = paragraphContext(xml, record, paragraphIndex);
  const plain = context.plain;
  if (!Number.isInteger(offset) || offset < 0 || offset > plain.length) {
    throw new PackageError('INVALID_REQUEST', `분할 오프셋 ${offset}이 문단 길이 ${plain.length}와 맞지 않는다`, {
      details: { offset, length: plain.length },
    });
  }
  if (expectedText !== undefined && plain !== expectedText) {
    throw new PackageError('STALE_REVISION', `현재 문단 평문은 "${plain}"이고 기대값은 "${expectedText}"다`, {
      details: { expectedText, actual: plain },
    });
  }
  assertBoundary(plain, offset);
  checkFieldsAndComplexRuns(context.items, offset, offset, true);
  for (const item of context.items) {
    if (item.kind === 'field' && item.absStart < offset && offset < item.absEnd) {
      throw new PackageError('UNSUPPORTED_FEATURE', '필드(a:fld) 안을 가르는 분할은 거부한다');
    }
  }

  let pPrRaw = '';
  let endParaRaw = '';
  for (const item of context.items) {
    if (item.kind !== 'prop') continue;
    if (item.role === 'pPr') pPrRaw = item.raw;
    else endParaRaw = item.raw;
  }

  const leftBuilder = new PieceBuilder();
  const rightBuilder = new PieceBuilder();
  leftBuilder.raw(pPrRaw);
  rightBuilder.raw(pPrRaw);
  let splitCursor = 0;
  while (splitCursor < context.items.length) {
    const item = context.items[splitCursor]!;
    const owner = complexOwnerOf(item);
    if (owner) {
      let groupEnd = splitCursor + 1;
      while (groupEnd < context.items.length && complexOwnerOf(context.items[groupEnd]!) === owner) groupEnd += 1;
      const group = context.items.slice(splitCursor, groupEnd);
      if (complexGroupBefore(group, offset)) {
        leftBuilder.raw(owner.rawRun);
        splitCursor = groupEnd;
        continue;
      }
      if (complexGroupAfter(group, offset)) {
        rightBuilder.raw(owner.rawRun);
        splitCursor = groupEnd;
        continue;
      }
    }
    splitCursor += 1;
    if (item.kind === 'prop') continue;
    if (item.kind === 'field') {
      if (item.absEnd <= offset) leftBuilder.raw(item.raw);
      else rightBuilder.raw(item.raw);
      continue;
    }
    if (item.kind === 'nontext') {
      if (item.gap <= offset) leftBuilder.raw(item.raw);
      else rightBuilder.raw(item.raw);
      continue;
    }
    const { absStart: a, absEnd: b, text, run } = item;
    if (b <= offset) {
      if (run.simple) leftBuilder.rawRun(run.rawRun, run.rPrRaw, text);
      else leftBuilder.run(run.rPrRaw, text);
    } else if (a >= offset) {
      if (run.simple) rightBuilder.rawRun(run.rawRun, run.rPrRaw, text);
      else rightBuilder.run(run.rPrRaw, text);
    } else {
      const leftPart = text.slice(0, offset - a);
      const rightPart = text.slice(offset - a);
      if (leftPart.length > 0) leftBuilder.run(run.rPrRaw, leftPart);
      if (rightPart.length > 0) rightBuilder.run(run.rPrRaw, rightPart);
    }
  }
  leftBuilder.raw(endParaRaw);
  rightBuilder.raw(endParaRaw);

  const open = context.paragraph.selfClosing
    ? context.paragraph.openTag.replace(/\s*\/>\s*$/, '>')
    : context.paragraph.openTag;
  const leftXml = `${open}${leftBuilder.finish()}</a:p>`;
  const rightXml = `${open}${rightBuilder.finish()}</a:p>`;
  const next = xml.slice(0, context.paragraph.start) + leftXml + rightXml + xml.slice(context.paragraph.end);
  return {
    xml: next,
    before: plain,
    left: plain.slice(0, offset),
    right: plain.slice(offset),
  };
}

export interface PptxParagraphMergeOutcome {
  xml: string;
  beforeLeft: string;
  beforeRight: string;
  after: string;
}

/** `pptx.paragraph.merge` — paragraphIndex 문단 끝에 paragraphIndex+1 문단을 이어 붙인다. */
export function mergePptxParagraph(
  xml: string,
  record: ShapeRecord,
  paragraphIndex: number,
): PptxParagraphMergeOutcome {
  assertParagraphTarget(record);
  const left = paragraphContext(xml, record, paragraphIndex);
  const rightParagraph = left.paragraphs[paragraphIndex + 1];
  if (!rightParagraph) {
    throw new PackageError('TARGET_NOT_FOUND', `병합 대상 문단 ${paragraphIndex + 1}번이 없다(총 ${left.paragraphs.length}개)`, {
      details: { paragraphIndex, paragraphCount: left.paragraphs.length },
    });
  }
  const rightItems = itemizeParagraph(xml, rightParagraph);
  const rightPlain = pptxParagraphText(xml, rightParagraph);
  const beforeLeft = left.plain;
  const beforeRight = rightPlain;

  let pPrRaw = '';
  let endParaRaw = '';
  for (const item of left.items) {
    if (item.kind !== 'prop') continue;
    if (item.role === 'pPr') pPrRaw = item.raw;
    else endParaRaw = item.raw;
  }
  let rightEndPara = '';
  for (const item of rightItems) {
    if (item.kind === 'prop' && item.role === 'endParaRPr') rightEndPara = item.raw;
  }

  const contentOf = (items: ParaItem[]): Array<Extract<ParaItem, { kind: 'text' | 'nontext' | 'field' }>> =>
    items.filter((item): item is Extract<ParaItem, { kind: 'text' | 'nontext' | 'field' }> => item.kind !== 'prop');
  const leftContent = contentOf(left.items);
  const rightContent = contentOf(rightItems);

  const lastLeft = leftContent[leftContent.length - 1];
  const firstRight = rightContent[0];
  const canMergeRuns =
    lastLeft !== undefined &&
    firstRight !== undefined &&
    lastLeft.kind === 'text' &&
    firstRight.kind === 'text' &&
    lastLeft.run.simple &&
    firstRight.run.simple &&
    lastLeft.run.rPrRaw === firstRight.run.rPrRaw;

  const builder = new PieceBuilder();
  builder.raw(pPrRaw);
  let leftIndex = 0;
  while (leftIndex < leftContent.length) {
    const item = leftContent[leftIndex]!;
    const owner = complexOwnerOf(item);
    if (owner) {
      let groupEnd = leftIndex + 1;
      while (groupEnd < leftContent.length && complexOwnerOf(leftContent[groupEnd]!) === owner) groupEnd += 1;
      builder.raw(owner.rawRun);
      leftIndex = groupEnd;
      continue;
    }
    if (canMergeRuns && leftIndex === leftContent.length - 1 && item.kind === 'text') {
      const right = firstRight as Extract<ParaItem, { kind: 'text' }>;
      builder.run(item.run.rPrRaw, item.text + right.text);
      leftIndex += 1;
      continue;
    }
    emitContent(item, builder);
    leftIndex += 1;
  }
  let rightIndex = 0;
  while (rightIndex < rightContent.length) {
    const item = rightContent[rightIndex]!;
    if (canMergeRuns && rightIndex === 0) {
      rightIndex += 1;
      continue;
    }
    const owner = complexOwnerOf(item);
    if (owner) {
      let groupEnd = rightIndex + 1;
      while (groupEnd < rightContent.length && complexOwnerOf(rightContent[groupEnd]!) === owner) groupEnd += 1;
      builder.raw(owner.rawRun);
      rightIndex = groupEnd;
      continue;
    }
    emitContent(item, builder);
    rightIndex += 1;
  }
  builder.raw(endParaRaw || rightEndPara);

  const merged = replaceParagraphRange(xml, left.paragraph, builder.finish());
  // 오른쪽 문단 제거 — 앞선 치환 뒤 오프셋이 밀릴 수 있으므로 뒤에서부터 지운다.
  let next: string;
  if (left.paragraph.start < rightParagraph.start) {
    next = merged.slice(0, rightParagraph.start) + merged.slice(rightParagraph.end);
  } else {
    next = merged.slice(0, rightParagraph.start) + merged.slice(rightParagraph.end);
  }
  return { xml: next, beforeLeft, beforeRight, after: beforeLeft + beforeRight };
}

function emitContent(
  item: Extract<ParaItem, { kind: 'text' | 'nontext' | 'field' }>,
  builder: PieceBuilder,
): void {
  if (item.kind === 'nontext' || item.kind === 'field') {
    builder.raw(item.raw);
    return;
  }
  if (item.run.simple) builder.rawRun(item.run.rawRun, item.run.rPrRaw, item.text);
  else builder.run(item.run.rPrRaw, item.text);
}

export interface PptxParagraphInsertOutcome {
  xml: string;
  paragraphIndex: number;
  paragraphCount: number;
}

/** `pptx.paragraph.insert` — 문단을 넣는다(앞에 삽입, 없으면 끝). */
export function insertPptxParagraph(
  xml: string,
  record: ShapeRecord,
  options: { paragraphIndex?: number; text?: string; templateParagraphIndex?: number },
): PptxParagraphInsertOutcome {
  assertParagraphTarget(record);
  const text = options.text ?? '';
  assertXmlSafeText(text);
  const txBody = findElement(xml, 'p:txBody', record.start);
  const hasBody = txBody !== null && within(txBody, record);
  const paragraphs = hasBody ? directChildren(xml, txBody, new Set(['a:p'])) : [];
  const insertAt = options.paragraphIndex ?? paragraphs.length;
  if (insertAt < 0 || insertAt > paragraphs.length) {
    throw new PackageError('TARGET_NOT_FOUND', `문단 위치 ${insertAt}가 범위를 벗어났다(총 ${paragraphs.length}개)`, {
      details: { paragraphIndex: insertAt, paragraphCount: paragraphs.length },
    });
  }
  const templateIndex = options.templateParagraphIndex ?? (insertAt > 0 ? insertAt - 1 : Math.min(0, paragraphs.length - 1));
  if (paragraphs.length > 0 && (templateIndex < 0 || templateIndex >= paragraphs.length)) {
    throw new PackageError('TARGET_NOT_FOUND', `templateParagraphIndex=${templateIndex} 문단이 없다`, {
      details: { templateParagraphIndex: templateIndex },
    });
  }
  if (paragraphs.length === 0 && options.templateParagraphIndex !== undefined) {
    throw new PackageError('TARGET_NOT_FOUND', `templateParagraphIndex=${options.templateParagraphIndex} 문단이 없다`, {
      details: { templateParagraphIndex: options.templateParagraphIndex },
    });
  }

  let pPrRaw = '';
  let rPrRaw = '';
  let endParaRaw = '';
  const template = paragraphs[templateIndex];
  if (template) {
    const templateItems = itemizeParagraph(xml, template);
    for (const item of templateItems) {
      if (item.kind === 'prop') {
        if (item.role === 'pPr') pPrRaw = item.raw;
        else endParaRaw = item.raw;
      }
    }
    const firstText = templateItems.find((item) => item.kind === 'text' || item.kind === 'field');
    if (firstText && firstText.kind === 'text') rPrRaw = firstText.run.rPrRaw;
    else {
      const endProp = templateItems.find((item) => item.kind === 'prop' && item.role === 'endParaRPr');
      if (endProp && endProp.kind === 'prop') rPrRaw = renameToRPr(endProp.raw, 'a:endParaRPr');
      else {
        const def = /<a:defRPr\b[^>]*?(\/>|>[\s\S]*?<\/a:defRPr>)/.exec(pPrRaw);
        if (def) rPrRaw = renameToRPr(def[0], 'a:defRPr');
      }
    }
  }
  const runXml = text.length > 0 ? buildRunXml(rPrRaw, text) : '';
  const inner = `${pPrRaw}${runXml}${endParaRaw}`;
  const newParagraphXml = inner.length > 0 ? `<a:p>${inner}</a:p>` : '<a:p/>';

  if (!hasBody) {
    const spPr = findElement(xml, 'p:spPr', record.start);
    if (!spPr || !within(spPr, record)) {
      throw new PackageError('UNSUPPORTED_FEATURE', '텍스트 본문을 만들 수 없는 도형이다', {
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    const snippet = `<p:txBody><a:bodyPr/><a:lstStyle/>${newParagraphXml}</p:txBody>`;
    const next = xml.slice(0, spPr.end) + snippet + xml.slice(spPr.end);
    return { xml: next, paragraphIndex: 0, paragraphCount: 1 };
  }
  const body = txBody!;
  const next =
    insertAt < paragraphs.length
      ? xml.slice(0, paragraphs[insertAt]!.start) + newParagraphXml + xml.slice(paragraphs[insertAt]!.start)
      : xml.slice(0, body.innerEnd) + newParagraphXml + xml.slice(body.innerEnd);
  return { xml: next, paragraphIndex: insertAt, paragraphCount: paragraphs.length + 1 };
}
