/**
 * DOCX 문단 직접 편집 — R1.1 Contract v1.1.0 (`docx.text.edit`, `docx.paragraph.{split,merge}`).
 *
 * 원칙은 기존 OPC 편집과 같다: **파싱→재직렬화 금지**. 문단(`w:p`)의 자식 요소만 오프셋으로
 * 읽고, 편집 범위 밖의 런은 원문 바이트를 그대로 다시 쓴다.
 *
 * 평문 모델(REV.01 §2):
 *  - 평문 = 그 문단 안 `w:t` 텍스트 값(디코드 후)의 문서 순서 연결. `w:instrText`(필드 지시문)는
 *    제외. UTF-16 코드 유닛, 0-based, `[start,end)`.
 *  - 비텍스트 요소 `e`의 gap `g(e)` = 문단 안에서 `e`보다 문서 순서상 앞에 있는 평문 코드 유닛 수.
 *  - 치환 `[start,end)→T`: `g(e) ≤ start` 요소는 왼쪽 그대로, `start < g(e) ≤ end` 요소는 삭제하지
 *    않고 원래 순서대로 새 텍스트 바로 뒤, `g(e) > end`는 그대로.
 *  - 삽입 `[s,s)→T`: `g(e) ≤ s`는 새 텍스트 앞, `g(e) > s`는 뒤.
 *  - 필드(`w:fldChar`/`w:instrText`/`w:fldSimple`) 구간과 교차하거나 경계가 그 안이면
 *    `UNSUPPORTED_FEATURE`.
 *  - 복합 런(단일 `w:rPr?`+단일 `w:t`가 아닌 `w:r`) 내부를 가르면 `UNSUPPORTED_FEATURE`.
 *  - `w:hyperlink` 래퍼는 유지(빈 하이퍼링크가 되어도 요소 유지), 내부 런만 분할.
 *  - 경계가 런 내부를 가르면 `w:rPr`를 복제해 두 런으로 나누고, 새 텍스트는 시작 쪽(경계면 왼쪽)
 *    런의 `w:rPr`를 상속한다(빈 문단은 `w:pPr/w:rPr`). 편집으로 새로 생기거나 나뉜 인접 런은
 *    `w:rPr` 구조가 같으면 병합.
 *  - D-2: 대상 문단에 변경 추적(`w:ins`·`w:del`·`w:moveFrom`·`w:moveTo`)이 있으면 거부.
 *  - D-3: `docx.paragraph.merge`는 `index`와 `index+1`이 `w:body` 직계에서 실제로 인접한 `w:p`
 *    형제일 때만 허용(아니면 `UNSUPPORTED_FEATURE`, `details:{ reason:'non-adjacent-siblings' }`).
 *  - `w:sectPr`: split·merge 대상 문단에 있으면 `UNSUPPORTED_FEATURE`.
 */

import { PackageError } from './errors.js';
import { directChildren, type ElementRange } from './element.js';
import type { ParagraphRecord } from './docx-xml.js';
import { assertXmlSafeText, decodeEntities, escapeXmlText } from './xml.js';

interface DocxRunCtx {
  rPrRaw: string;
  rawRun: string;
  simple: boolean;
}

type DocxItem =
  | { kind: 'prop'; raw: string }
  | { kind: 'text'; text: string; absStart: number; absEnd: number; run: DocxRunCtx }
  | { kind: 'nontext'; raw: string; gap: number; fieldChar?: 'begin' | 'separate' | 'end'; owner?: DocxRunCtx }
  | { kind: 'wrapperOpen'; raw: string; gap: number; name: string }
  | { kind: 'wrapperClose'; raw: string; name: string }
  | { kind: 'field'; raw: string; absStart: number; absEnd: number };

/** 복합 런(단일 rPr+t가 아닌 w:r) 조각들이 공유하는 문맥 — 편집 범위 밖이면 원문 런을 통째로 보존하는 데 쓴다. */
function complexOwnerOf(item: DocxItem): DocxRunCtx | null {
  if (item.kind === 'text') return item.run.simple ? null : item.run;
  if (item.kind === 'nontext') return item.owner ?? null;
  return null;
}

/** 복합 런 그룹 전체가 편집 시작점 왼쪽에 있는가(모든 텍스트 absEnd ≤ start, 비텍스트 gap ≤ start). */
function complexGroupBefore(group: readonly DocxItem[], start: number): boolean {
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
function complexGroupAfter(group: readonly DocxItem[], end: number): boolean {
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

const TRACKED_REVISION_TAGS = /<w:(?:ins|del|moveFrom|moveTo)\b/;

/** 문단에 변경 추적 표시가 있는가(D-2). */
export function hasTrackedRevisionsMarkup(rawXml: string): boolean {
  return TRACKED_REVISION_TAGS.test(rawXml);
}

/** `word/settings.xml`에 `<w:trackRevisions/>`가 켜져 있는가(D-2). */
export function isTrackRevisionsEnabled(settingsXml: string | null | undefined): boolean {
  if (!settingsXml) return false;
  const match = /<w:trackRevisions\b([^>]*?)\/?>/.exec(settingsXml);
  if (!match) return false;
  const attrs = match[1] ?? '';
  const val = /w:val="([^"]*)"/.exec(attrs)?.[1];
  if (val === undefined) return true;
  return val !== '0' && val.toLowerCase() !== 'false' && val !== 'off';
}

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isLowSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

function readTextElement(xml: string, t: ElementRange): string {
  if (t.selfClosing) return '';
  return decodeEntities(xml.slice(t.innerStart, t.innerEnd));
}

/** 문단 평문 — 문단 안 모든 `w:t` 값의 문서 순서 연결. */
export function docxParagraphPlainText(xml: string, paragraph: ElementRange): string {
  if (paragraph.selfClosing) return '';
  let text = '';
  for (const t of descendants(xml, paragraph, 'w:t')) text += readTextElement(xml, t);
  return text;
}

function descendants(xml: string, parent: ElementRange, name: string): ElementRange[] {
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

function textOfRange(xml: string, range: ElementRange): string {
  let text = '';
  for (const t of descendants(xml, range, 'w:t')) text += readTextElement(xml, t);
  return text;
}

function itemizeDocxParagraph(xml: string, paragraph: ElementRange): DocxItem[] {
  const items: DocxItem[] = [];
  if (paragraph.selfClosing) return items;
  let pos = 0;

  const pushRun = (run: ElementRange): void => {
    const parts = directChildren(xml, run);
    const rPr = parts.find((part) => part.name === 'w:rPr');
    const tChildren = parts.filter((part) => part.name === 'w:t');
    const others = parts.filter((part) => part.name !== 'w:rPr' && part.name !== 'w:t');
    const rPrRaw = rPr ? xml.slice(rPr.start, rPr.end) : '';
    const rawRun = xml.slice(run.start, run.end);
    if (tChildren.length === 0 && others.length === 0) {
      items.push({ kind: 'nontext', raw: rawRun, gap: pos });
      return;
    }
    const simple = tChildren.length === 1 && others.length === 0;
    const ctx: DocxRunCtx = { rPrRaw, rawRun, simple };
    if (simple) {
      const t = tChildren[0]!;
      const text = readTextElement(xml, t);
      const start = pos;
      pos += text.length;
      items.push({ kind: 'text', text, absStart: start, absEnd: pos, run: ctx });
      return;
    }
    for (const part of parts) {
      if (part.name === 'w:rPr') continue;
      if (part.name === 'w:t') {
        const text = readTextElement(xml, part);
        const start = pos;
        pos += text.length;
        items.push({ kind: 'text', text, absStart: start, absEnd: pos, run: ctx });
        continue;
      }
      const rawChild = xml.slice(part.start, part.end);
      let fieldChar: 'begin' | 'separate' | 'end' | undefined;
      if (part.name === 'w:fldChar') {
        const type = /w:fldCharType="([^"]+)"/.exec(part.openTag)?.[1];
        if (type === 'begin' || type === 'separate' || type === 'end') fieldChar = type;
      }
      items.push({
        kind: 'nontext',
        raw: `<w:r>${rPrRaw}${rawChild}</w:r>`,
        gap: pos,
        owner: ctx,
        ...(fieldChar ? { fieldChar } : {}),
      });
    }
  };

  const pushContainer = (parent: ElementRange): void => {
    for (const child of directChildren(xml, parent)) {
      const raw = xml.slice(child.start, child.end);
      if (child.name === 'w:pPr') {
        items.push({ kind: 'prop', raw });
        continue;
      }
      if (child.name === 'w:r') {
        pushRun(child);
        continue;
      }
      if (child.name === 'w:hyperlink' || child.name === 'w:smartTag' || child.name === 'w:sdt') {
        if (child.selfClosing) {
          items.push({ kind: 'nontext', raw, gap: pos });
          continue;
        }
        const innerStart = child.innerStart;
        const closeTag = xml.slice(child.innerEnd, child.end);
        const openTag = xml.slice(child.start, innerStart);
        items.push({ kind: 'wrapperOpen', raw: openTag, gap: pos, name: child.name });
        pushContainer(child);
        items.push({ kind: 'wrapperClose', raw: closeTag, name: child.name });
        continue;
      }
      if (child.name === 'w:fldSimple') {
        const text = textOfRange(xml, child);
        const start = pos;
        pos += text.length;
        items.push({ kind: 'field', raw, absStart: start, absEnd: pos });
        continue;
      }
      items.push({ kind: 'nontext', raw, gap: pos });
    }
  };

  pushContainer(paragraph);
  return items;
}

interface FieldSpan {
  start: number;
  end: number;
}

function fieldSpansOf(items: DocxItem[]): FieldSpan[] {
  const spans: FieldSpan[] = [];
  const stack: number[] = [];
  for (const item of items) {
    if (item.kind === 'field') {
      spans.push({ start: item.absStart, end: item.absEnd });
    } else if (item.kind === 'nontext' && item.fieldChar) {
      if (item.fieldChar === 'begin') stack.push(item.gap);
      else if (item.fieldChar === 'end') {
        const start = stack.pop();
        if (start !== undefined) spans.push({ start, end: item.gap });
      }
    }
  }
  return spans;
}

/** `w:hyperlink` 래퍼들의 텍스트 구간 — 래퍼(open→close) 사이 평문 범위. */
function wrapperSpansOf(items: DocxItem[], names: ReadonlySet<string>): Array<{ name: string; start: number; end: number }> {
  const spans: Array<{ name: string; start: number; end: number }> = [];
  const stack: Array<{ name: string; start: number }> = [];
  let pos = 0;
  for (const item of items) {
    if (item.kind === 'text') pos = item.absEnd;
    else if (item.kind === 'field') pos = item.absEnd;
    else if (item.kind === 'wrapperOpen' && names.has(item.name)) stack.push({ name: item.name, start: pos });
    else if (item.kind === 'wrapperClose' && stack.length > 0) {
      const top = stack[stack.length - 1]!;
      if (top.name === item.name) {
        stack.pop();
        spans.push({ name: item.name, start: top.start, end: pos });
      }
    }
  }
  return spans;
}

function buildDocxRun(rPrRaw: string, text: string): string {
  const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';
  return `<w:r>${rPrRaw}<w:t${preserve}>${escapeXmlText(text)}</w:t></w:r>`;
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
        return buildDocxRun(piece.rPr, piece.text);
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

function rejectFieldOverlap(spans: readonly FieldSpan[], start: number, end: number, insertion: boolean): void {
  for (const span of spans) {
    if (insertion) {
      if (span.start < start && start < span.end) {
        throw new PackageError('UNSUPPORTED_FEATURE', '필드 구간 안의 경계는 편집할 수 없다', {
          details: { fieldStart: span.start, fieldEnd: span.end },
        });
      }
    } else if (start < span.end && end > span.start) {
      throw new PackageError('UNSUPPORTED_FEATURE', '필드 구간과 교차하는 편집은 거부한다', {
        details: { fieldStart: span.start, fieldEnd: span.end },
      });
    }
  }
}

function rejectComplexRunSplit(items: DocxItem[], start: number, end: number, insertion: boolean): void {
  for (const item of items) {
    if (item.kind !== 'text' || item.run.simple) continue;
    if (insertion) {
      if (item.absStart < start && start < item.absEnd) {
        throw new PackageError('UNSUPPORTED_FEATURE', '복합 런 내부를 가르는 경계는 편집할 수 없다');
      }
    } else if (start < item.absEnd && end > item.absStart) {
      const coversWhole = start <= item.absStart && end >= item.absEnd;
      if (!coversWhole) throw new PackageError('UNSUPPORTED_FEATURE', '복합 런 내부를 가르는 경계는 편집할 수 없다');
    }
  }
}

function pickNewTextRpr(items: DocxItem[], offset: number, insertion: boolean): string {
  // 치환: start를 포함하는 런(시작 쪽 런)의 rPr. 삽입: 경계면 왼쪽 런의 rPr을 우선한다.
  if (!insertion) {
    for (const item of items) {
      if (item.kind !== 'text') continue;
      if (item.absStart <= offset && offset < item.absEnd) return item.run.rPrRaw;
    }
  }
  let left: DocxRunCtx | null = null;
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
    const pPrRPr = /<w:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/w:rPr>)/.exec(item.raw);
    if (pPrRPr) return pPrRPr[0];
  }
  return '';
}

function replaceParagraphInner(xml: string, paragraph: ElementRange, inner: string): string {
  if (paragraph.selfClosing) {
    const open = paragraph.openTag.replace(/\s*\/>\s*$/, '>');
    return xml.slice(0, paragraph.start) + `${open}${inner}</w:p>` + xml.slice(paragraph.end);
  }
  return xml.slice(0, paragraph.innerStart) + inner + xml.slice(paragraph.innerEnd);
}

function assertEditableParagraph(xml: string, paragraph: ElementRange): void {
  if (hasTrackedRevisionsMarkup(xml.slice(paragraph.start, paragraph.end))) {
    throw new PackageError('UNSUPPORTED_FEATURE', '변경 추적(w:ins/w:del/moveFrom/moveTo)이 있는 문단은 편집할 수 없다(D-2)', {
      details: { reason: 'tracked-changes' },
    });
  }
}

export interface DocxParagraphEditOutcome {
  xml: string;
  changed: boolean;
  before: string;
  after: string;
  runIndex: number;
}

/** `docx.text.edit` — 문단 문자 범위 편집 + 런 분할/병합(혼합 서식 보존). */
export function editDocxParagraph(
  xml: string,
  paragraph: ElementRange,
  start: number,
  end: number,
  newText: string,
  expectedText?: string,
): DocxParagraphEditOutcome {
  assertXmlSafeText(newText);
  assertEditableParagraph(xml, paragraph);
  const items = itemizeDocxParagraph(xml, paragraph);
  const plain = docxParagraphPlainText(xml, paragraph);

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
  rejectFieldOverlap(fieldSpansOf(items), start, end, insertion);
  rejectComplexRunSplit(items, start, end, insertion);

  // start 위치가 속한 런의 순번(paragraph 기준 0-based).
  const runIndex = runIndexOfStart(items, start);

  const before = plain;
  if (insertion && newText.length === 0) {
    return { xml, changed: false, before, after: before, runIndex };
  }
  if (!insertion && plain.slice(start, end) === newText) {
    return { xml, changed: false, before, after: before, runIndex };
  }
  const after = plain.slice(0, start) + newText + plain.slice(end);
  const newRunRpr = pickNewTextRpr(items, start, insertion);

  const crossedItems: DocxItem[] = [];
  const crossedSet = new Set<DocxItem>();
  if (start < end) {
    const wrapperStack: Array<{ crossed: boolean }> = [];
    for (const item of items) {
      if (item.kind === 'wrapperOpen') {
        const isCrossed = item.gap > start && item.gap <= end;
        wrapperStack.push({ crossed: isCrossed });
        if (isCrossed) {
          crossedSet.add(item);
          crossedItems.push(item);
        }
      } else if (item.kind === 'wrapperClose') {
        const top = wrapperStack.pop();
        if (top?.crossed) {
          crossedSet.add(item);
          crossedItems.push(item);
        }
      } else if (item.kind === 'nontext' && item.gap > start && item.gap <= end) {
        crossedSet.add(item);
        crossedItems.push(item);
      }
    }
  }

  const builder = new PieceBuilder();
  let emittedNew = false;
  const flushNew = (): void => {
    if (emittedNew) return;
    emittedNew = true;
    if (newText.length > 0) builder.run(newRunRpr, newText);
    for (const item of crossedItems) {
      if (item.kind === 'nontext' || item.kind === 'wrapperOpen' || item.kind === 'wrapperClose') builder.raw(item.raw);
    }
  };

  let cursor = 0;
  while (cursor < items.length) {
    const item = items[cursor]!;
    const owner = complexOwnerOf(item);
    if (owner) {
      let groupEnd = cursor + 1;
      while (groupEnd < items.length && complexOwnerOf(items[groupEnd]!) === owner) groupEnd += 1;
      const group = items.slice(cursor, groupEnd);
      if (complexGroupBefore(group, start) || complexGroupAfter(group, end)) {
        // 편집 범위 밖의 복합 런은 조각내지 않고 원문 바이트(런 속성 포함)를 그대로 둔다.
        builder.raw(owner.rawRun);
        cursor = groupEnd;
        continue;
      }
    }
    cursor += 1;
    if (item.kind === 'prop') {
      builder.raw(item.raw);
      continue;
    }
    if (item.kind === 'field') {
      if (item.absEnd <= start) builder.raw(item.raw);
      else {
        flushNew();
        builder.raw(item.raw);
      }
      continue;
    }
    if (crossedSet.has(item)) continue;
    if (item.kind === 'wrapperOpen') {
      if (item.gap <= start) builder.raw(item.raw);
      else {
        flushNew();
        builder.raw(item.raw);
      }
      continue;
    }
    if (item.kind === 'wrapperClose') {
      builder.raw(item.raw);
      continue;
    }
    if (item.kind === 'nontext') {
      if (item.gap <= start) builder.raw(item.raw);
      else {
        flushNew();
        builder.raw(item.raw);
      }
      continue;
    }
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
    const leftPart = a < start ? text.slice(0, start - a) : '';
    const rightPart = b > end ? text.slice(end - a) : '';
    if (leftPart.length > 0) builder.run(run.rPrRaw, leftPart);
    flushNew();
    if (rightPart.length > 0) builder.run(run.rPrRaw, rightPart);
  }
  if (!emittedNew) flushNew();

  const inner = builder.finish();
  const next = replaceParagraphInner(xml, paragraph, inner);
  return { xml: next, changed: next !== xml, before, after, runIndex };
}

/** start 위치까지의 서로 다른 런 개수(paragraph 0-based, 첫 런이 0). */
function runIndexOfStart(items: DocxItem[], start: number): number {
  let index = 0;
  let previous: string | null = null;
  let found = 0;
  for (const item of items) {
    if (item.kind !== 'text') continue;
    if (item.run.rawRun !== previous) {
      previous = item.run.rawRun;
      index += 1;
    }
    if (item.absStart <= start) found = index - 1;
  }
  return Math.max(0, found);
}

export interface DocxParagraphSplitOutcome {
  xml: string;
  before: string;
  left: string;
  right: string;
}

/** `docx.paragraph.split` — 문단을 offset에서 둘로 나눈다(Enter). */
export function splitDocxParagraph(
  xml: string,
  paragraph: ParagraphRecord,
  offset: number,
  expectedText?: string,
): DocxParagraphSplitOutcome {
  if (paragraph.hasSectionBreak) {
    throw new PackageError('UNSUPPORTED_FEATURE', '섹션 나누기(w:sectPr)가 있는 문단은 분할할 수 없다', {
      details: { index: paragraph.index },
    });
  }
  assertEditableParagraph(xml, paragraph.range);
  const items = itemizeDocxParagraph(xml, paragraph.range);
  const plain = docxParagraphPlainText(xml, paragraph.range);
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
  for (const span of fieldSpansOf(items)) {
    if (span.start < offset && offset < span.end) {
      throw new PackageError('UNSUPPORTED_FEATURE', '필드 구간 안을 가르는 분할은 거부한다');
    }
  }
  rejectComplexRunSplit(items, offset, offset, true);
  const wrapperSpans = wrapperSpansOf(items, new Set(['w:hyperlink', 'w:smartTag', 'w:sdt']));
  for (const span of wrapperSpans) {
    if (span.start < offset && offset < span.end) {
      throw new PackageError(
        'UNSUPPORTED_FEATURE',
        span.name === 'w:hyperlink' ? '하이퍼링크 내부를 가르는 분할은 거부한다' : `${span.name} 내부를 가르는 분할은 거부한다`,
        { details: { offset } },
      );
    }
  }

  let pPrRaw = '';
  for (const item of items) if (item.kind === 'prop') pPrRaw = item.raw;

  const leftBuilder = new PieceBuilder();
  const rightBuilder = new PieceBuilder();
  leftBuilder.raw(pPrRaw);
  rightBuilder.raw(pPrRaw);
  const wrapperSides: Array<'left' | 'right'> = [];
  let splitCursor = 0;
  while (splitCursor < items.length) {
    const item = items[splitCursor]!;
    const owner = complexOwnerOf(item);
    if (owner) {
      let groupEnd = splitCursor + 1;
      while (groupEnd < items.length && complexOwnerOf(items[groupEnd]!) === owner) groupEnd += 1;
      const group = items.slice(splitCursor, groupEnd);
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
    if (item.kind === 'wrapperOpen') {
      const side: 'left' | 'right' = item.gap < offset ? 'left' : 'right';
      wrapperSides.push(side);
      if (side === 'left') leftBuilder.raw(item.raw);
      else rightBuilder.raw(item.raw);
      continue;
    }
    if (item.kind === 'wrapperClose') {
      // 래퍼는 통째로 좌 또는 우로 간다(경계가 래퍼 내부면 위에서 이미 거부).
      const side = wrapperSides.pop() ?? 'left';
      if (side === 'right') rightBuilder.raw(item.raw);
      else leftBuilder.raw(item.raw);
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

  const open = paragraph.range.selfClosing
    ? paragraph.range.openTag.replace(/\s*\/>\s*$/, '>')
    : paragraph.range.openTag;
  const leftXml = `${open}${leftBuilder.finish()}</w:p>`;
  const rightXml = `${open}${rightBuilder.finish()}</w:p>`;
  const next = xml.slice(0, paragraph.range.start) + leftXml + rightXml + xml.slice(paragraph.range.end);
  return { xml: next, before: plain, left: plain.slice(0, offset), right: plain.slice(offset) };
}

export interface DocxParagraphMergeOutcome {
  xml: string;
  beforeLeft: string;
  beforeRight: string;
  after: string;
}

/** 문단의 pPr을 뺀 내부 콘텐츠 범위와 direct children. */
function contentChildren(xml: string, paragraph: ElementRange): Array<{ range: ElementRange; raw: string }> {
  return directChildren(xml, paragraph)
    .filter((child) => child.name !== 'w:pPr')
    .map((range) => ({ range, raw: xml.slice(range.start, range.end) }));
}

function pPrRawOf(xml: string, paragraph: ElementRange): string {
  const pPr = directChildren(xml, paragraph, new Set(['w:pPr']))[0];
  return pPr ? xml.slice(pPr.start, pPr.end) : '';
}

function simpleRunParts(xml: string, run: ElementRange): { rPrRaw: string; text: string } | null {
  const parts = directChildren(xml, run);
  const rPr = parts.find((part) => part.name === 'w:rPr');
  const tChildren = parts.filter((part) => part.name === 'w:t');
  const others = parts.filter((part) => part.name !== 'w:rPr' && part.name !== 'w:t');
  if (tChildren.length !== 1 || others.length !== 0) return null;
  return {
    rPrRaw: rPr ? xml.slice(rPr.start, rPr.end) : '',
    text: readTextElement(xml, tChildren[0]!),
  };
}

/** 본문 `w:body` 직계에서 두 문단이 실제로 인접한 `w:p` 형제인가(D-3). */
export function docxParagraphsAdjacent(xml: string, body: ElementRange, left: ElementRange, right: ElementRange): boolean {
  const children = directChildren(xml, body);
  const leftIndex = children.findIndex((child) => child.start === left.start && child.end === left.end);
  if (leftIndex < 0) return false;
  const next = children[leftIndex + 1];
  return next !== undefined && next.name === 'w:p' && next.start === right.start && next.end === right.end;
}

/**
 * `docx.paragraph.merge` — index와 index+1이 w:body 직계에서 인접한 `w:p` 형제일 때만 병합한다.
 * 왼쪽 `w:pPr` 유지·오른쪽 폐기, 각 런 `w:rPr`·필드·북마크·주석 참조·하이퍼링크 요소째 보존,
 * 이어 붙인 자리의 같은 `w:rPr` 런은 병합.
 */
export function mergeDocxParagraphs(
  xml: string,
  body: ElementRange,
  paragraphs: readonly ParagraphRecord[],
  index: number,
): DocxParagraphMergeOutcome {
  const left = paragraphs[index];
  const right = paragraphs[index + 1];
  if (!left) {
    throw new PackageError('TARGET_NOT_FOUND', `문단 ${index}번이 없다`, { details: { index } });
  }
  if (!right) {
    throw new PackageError('TARGET_NOT_FOUND', `병합 대상 문단 ${index + 1}번이 없다(총 ${paragraphs.length}개)`, {
      details: { index, paragraphCount: paragraphs.length },
    });
  }
  if (!docxParagraphsAdjacent(xml, body, left.range, right.range)) {
    throw new PackageError('UNSUPPORTED_FEATURE', '두 문단이 본문 직계에서 인접한 w:p 형제가 아니다(사이에 표·sdt 등이 있다)', {
      details: { reason: 'non-adjacent-siblings' },
    });
  }
  if (left.hasSectionBreak || right.hasSectionBreak) {
    throw new PackageError('UNSUPPORTED_FEATURE', '섹션 나누기(w:sectPr)가 있는 문단은 병합할 수 없다', {
      details: { index },
    });
  }
  assertEditableParagraph(xml, left.range);
  assertEditableParagraph(xml, right.range);

  const leftPPr = pPrRawOf(xml, left.range);
  const leftChildren = contentChildren(xml, left.range);
  const rightChildren = contentChildren(xml, right.range);
  const beforeLeft = docxParagraphPlainText(xml, left.range);
  const beforeRight = docxParagraphPlainText(xml, right.range);

  // 연결부 런 병합: 왼쪽 마지막 자식과 오른쪽 첫 자식이 같은 rPr의 단순 런이면 하나로.
  let mergedJunction: string | null = null;
  const leftLastRange = leftChildren[leftChildren.length - 1]?.range;
  const rightFirstRange = rightChildren[0]?.range;
  if (leftLastRange && rightFirstRange && leftLastRange.name === 'w:r' && rightFirstRange.name === 'w:r') {
    const a = simpleRunParts(xml, leftLastRange);
    const b = simpleRunParts(xml, rightFirstRange);
    if (a && b && a.rPrRaw === b.rPrRaw) {
      mergedJunction = buildDocxRun(a.rPrRaw, a.text + b.text);
    }
  }

  const leftPieces = leftChildren.map((entry) => entry.raw);
  const rightPieces = rightChildren.map((entry) => entry.raw);
  if (mergedJunction !== null) {
    leftPieces[leftPieces.length - 1] = mergedJunction;
    rightPieces.shift();
  }

  const open = left.range.selfClosing
    ? left.range.openTag.replace(/\s*\/>\s*$/, '>')
    : left.range.openTag;
  const mergedInner = `${leftPPr}${leftPieces.join('')}${rightPieces.join('')}`;
  const mergedParagraph = `${open}${mergedInner}</w:p>`;
  const next =
    xml.slice(0, left.range.start) +
    mergedParagraph +
    xml.slice(left.range.end, right.range.start) +
    xml.slice(right.range.end);
  return { xml: next, beforeLeft, beforeRight, after: beforeLeft + beforeRight };
}
