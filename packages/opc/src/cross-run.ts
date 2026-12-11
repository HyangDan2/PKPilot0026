/**
 * 여러 런에 걸친 텍스트 편집 — WO-0003A A304.
 *
 * 기존 `pptx.text.replace`는 런 하나 안의 매치만 바꾼다(서식 보존 우선). 템플릿 문서는
 * “{{고객명}}”이 굵은 런 + 일반 런으로 쪼개져 있는 경우가 흔해 그 방식으로는 치환이 안 된다.
 *
 * 여기서는 문단 단위로 런 텍스트를 이어 붙여 매치를 찾고, **매치가 시작하는 런에 치환문**을
 * 넣는다(그 런의 서식이 결과에 적용된다). 매치에 걸친 나머지 런에서는 해당 글자만 지운다.
 * 런 요소 자체는 지우지 않으므로 문단 구조·나머지 서식은 유지된다.
 *
 * 순수 문자열 연산 — DOM·Node API를 쓰지 않는다.
 */

import type { TableCellRef, TextRunRecord } from './xml.js';
import { applyTextEdits, escapeXmlAttr, escapeXmlText } from './xml.js';

export interface CrossRunLocation {
  partName: string;
  shapeId: string | null;
  paragraphIndex: number;
  runIndex: number;
  cell: TableCellRef | null;
}

export interface CrossRunReplacement extends CrossRunLocation {
  /** 문단 전체 텍스트에서의 오프셋. */
  offset: number;
  before: string;
  after: string;
  /** 매치가 걸친 런 수(2 이상이면 cross-run). */
  runSpan: number;
}

export interface CrossRunReplaceResult {
  xml: string;
  replacements: CrossRunReplacement[];
  /** 치환하지 않은 매치(최대 개수 초과 등). */
  skipped: Array<CrossRunLocation & { text: string }>;
  changedRuns: number;
}

export interface CrossRunOptions {
  caseSensitive?: boolean;
  maxReplacements?: number;
}

function groupKey(run: TextRunRecord): string {
  const cell = run.cell ? `t${run.cell.table}r${run.cell.row}c${run.cell.col}` : 'body';
  const shape = run.shapeId ?? '*';
  return `${run.partName}|${shape}|${cell}|${run.paragraphIndex}`;
}

function indexOf(haystack: string, needle: string, from: number, caseSensitive: boolean): number {
  if (caseSensitive) return haystack.indexOf(needle, from);
  return haystack.toLowerCase().indexOf(needle.toLowerCase(), from);
}

interface Group {
  runs: TextRunRecord[];
  text: string;
  starts: number[];
}

function buildGroups(runs: readonly TextRunRecord[]): Map<string, Group> {
  const groups = new Map<string, Group>();
  for (const run of runs) {
    const key = groupKey(run);
    const group = groups.get(key);
    if (group) group.runs.push(run);
    else groups.set(key, { runs: [run], text: '', starts: [] });
  }
  for (const group of groups.values()) {
    group.runs.sort((a, b) => a.elementStart - b.elementStart);
    let cursor = 0;
    group.starts = group.runs.map((run) => {
      const start = cursor;
      cursor += run.text.length;
      return start;
    });
    group.text = group.runs.map((run) => run.text).join('');
  }
  return groups;
}

interface Match {
  start: number;
  end: number;
  runIndex: number;
}

/** 문단 그룹 안에서 매치를 찾고, 런별 새 텍스트를 계산한다. */
function planGroup(
  group: Group,
  finder: (text: string, max: number) => Array<{ start: number; end: number }>,
  replace: string,
  max: number,
): { matches: Match[]; texts: string[] } {
  const found = finder(group.text, max);
  const matches: Match[] = [];
  for (const match of found) {
    let runIndex = group.runs.findIndex((run, index) => {
      const start = group.starts[index]!;
      return match.start >= start && match.start < start + run.text.length;
    });
    if (runIndex < 0) runIndex = group.runs.length - 1;
    matches.push({ start: match.start, end: match.end, runIndex });
  }
  if (matches.length === 0) return { matches, texts: group.runs.map((run) => run.text) };

  const texts = group.runs.map((run, runIndex) => {
    const runStart = group.starts[runIndex]!;
    const runEnd = runStart + run.text.length;
    let out = '';
    for (let pos = runStart; pos < runEnd; pos += 1) {
      const match = matches.find((candidate) => pos >= candidate.start && pos < candidate.end);
      if (match) {
        if (pos === match.start) out += replace;
        continue;
      }
      out += group.text[pos] ?? '';
    }
    return out;
  });
  return { matches, texts };
}

function findLiteral(text: string, needle: string, caseSensitive: boolean, max: number) {
  const out: Array<{ start: number; end: number }> = [];
  if (needle.length === 0) return out;
  let from = 0;
  while (out.length < max) {
    const at = indexOf(text, needle, from, caseSensitive);
    if (at < 0) break;
    out.push({ start: at, end: at + needle.length });
    from = at + Math.max(1, needle.length);
  }
  return out;
}

function findPattern(text: string, pattern: RegExp, max: number) {
  const out: Array<{ start: number; end: number }> = [];
  const source = new RegExp(pattern.source, pattern.flags.includes('g') ? pattern.flags : `${pattern.flags}g`);
  let match: RegExpExecArray | null;
  while (out.length < max && (match = source.exec(text)) !== null) {
    if (match[0].length === 0) {
      source.lastIndex += 1;
      continue;
    }
    out.push({ start: match.index, end: match.index + match[0].length });
  }
  return out;
}

/**
 * 한 파트의 런들에서 `find`를 문단 단위로 치환한다. 런을 지우지 않고 텍스트만 바꾼다.
 * 매치가 문단 경계를 넘으면 치환하지 않고 `skipped`로 보고한다(문단 텍스트는 별개다).
 */
export function replaceAcrossRuns(
  xml: string,
  runs: readonly TextRunRecord[],
  find: string,
  replace: string,
  options: CrossRunOptions = {},
): CrossRunReplaceResult {
  const caseSensitive = options.caseSensitive ?? true;
  let remaining = options.maxReplacements ?? Number.MAX_SAFE_INTEGER;
  const groups = buildGroups(runs);
  const edits: Array<{ run: TextRunRecord; text: string }> = [];
  const replacements: CrossRunReplacement[] = [];
  const skipped: CrossRunReplaceResult['skipped'] = [];

  for (const group of groups.values()) {
    if (remaining <= 0) break;
    const { matches, texts } = planGroup(
      group,
      (text, max) => findLiteral(text, find, caseSensitive, max),
      replace,
      remaining,
    );
    for (const match of matches) {
      const anchor = group.runs[match.runIndex]!;
      const firstRunStart = group.starts[match.runIndex]!;
      const span = group.runs.filter((run, index) => {
        const start = group.starts[index]!;
        return match.start < start + run.text.length && match.end > start;
      }).length;
      replacements.push({
        partName: anchor.partName,
        shapeId: anchor.shapeId,
        paragraphIndex: anchor.paragraphIndex,
        runIndex: anchor.runIndex,
        cell: anchor.cell,
        offset: match.start - firstRunStart,
        before: group.text.slice(match.start, match.end),
        after: replace,
        runSpan: span,
      });
      remaining -= 1;
    }
    group.runs.forEach((run, index) => {
      const next = texts[index]!;
      if (next !== run.text) edits.push({ run, text: next });
    });
  }

  if (edits.length === 0) {
    return { xml, replacements: [], skipped, changedRuns: 0 };
  }
  const applied = applyTextEdits(xml, edits);
  return { xml: applied.xml, replacements, skipped, changedRuns: edits.length };
}

/**
 * 정규식 매치를 문단 단위로 치환한다(템플릿 토큰처럼 공백 허용 표기가 필요할 때).
 * 매치가 시작하는 런에 치환문을 넣고, 나머지 런에서는 매치 글자만 지운다.
 */
export function replaceAcrossRunsPattern(
  xml: string,
  runs: readonly TextRunRecord[],
  pattern: RegExp,
  replace: string,
  options: { maxReplacements?: number } = {},
): CrossRunReplaceResult {
  let remaining = options.maxReplacements ?? Number.MAX_SAFE_INTEGER;
  const edits: Array<{ run: TextRunRecord; text: string }> = [];
  const replacements: CrossRunReplacement[] = [];
  const skipped: CrossRunReplaceResult['skipped'] = [];

  for (const group of buildGroups(runs).values()) {
    if (remaining <= 0) break;
    const { matches, texts } = planGroup(
      group,
      (text, max) => findPattern(text, pattern, max),
      replace,
      remaining,
    );
    for (const match of matches) {
      const anchor = group.runs[match.runIndex]!;
      const firstRunStart = group.starts[match.runIndex]!;
      const span = group.runs.filter((run, index) => {
        const start = group.starts[index]!;
        return match.start < start + run.text.length && match.end > start;
      }).length;
      replacements.push({
        partName: anchor.partName,
        shapeId: anchor.shapeId,
        paragraphIndex: anchor.paragraphIndex,
        runIndex: anchor.runIndex,
        cell: anchor.cell,
        offset: match.start - firstRunStart,
        before: group.text.slice(match.start, match.end),
        after: replace,
        runSpan: span,
      });
      remaining -= 1;
    }
    group.runs.forEach((run, index) => {
      const next = texts[index]!;
      if (next !== run.text) edits.push({ run, text: next });
    });
  }

  if (edits.length === 0) return { xml, replacements: [], skipped, changedRuns: 0 };
  const applied = applyTextEdits(xml, edits);
  return { xml: applied.xml, replacements, skipped, changedRuns: edits.length };
}

/* ------------------------------------------------------------------------- */
/* 템플릿 토큰                                                                */
/* ------------------------------------------------------------------------- */

export interface TemplateTokenLocation extends CrossRunLocation {
  offset: number;
}

export interface TemplateToken {
  key: string;
  count: number;
  locations: TemplateTokenLocation[];
}

export interface TemplateScanOptions {
  open?: string;
  close?: string;
  /** 키 문자 제한(기본 `[A-Za-z0-9_.:-]{1,64}`). */
  keyPattern?: string;
}

function tokenPattern(options: TemplateScanOptions): RegExp {
  const open = (options.open ?? '{{').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const close = (options.close ?? '}}').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const key = options.keyPattern ?? '[A-Za-z0-9_.:\\-]{1,64}';
  return new RegExp(`${open}\\s*(${key})\\s*${close}`, 'g');
}

/** 런 목록에서 템플릿 토큰을 찾는다(문단 경계 안). 읽기 전용. */
export function scanTemplateTokens(
  runs: readonly TextRunRecord[],
  options: TemplateScanOptions = {},
): TemplateToken[] {
  const pattern = tokenPattern(options);
  const tokens = new Map<string, TemplateToken>();
  for (const group of buildGroups(runs).values()) {
    for (const match of group.text.matchAll(pattern)) {
      const key = match[1]!;
      const at = match.index ?? 0;
      const runIndex = group.runs.findIndex((run, index) => {
        const start = group.starts[index]!;
        return at >= start && at < start + run.text.length;
      });
      const run = group.runs[Math.max(0, runIndex)]!;
      const entry = tokens.get(key) ?? { key, count: 0, locations: [] };
      entry.count += 1;
      entry.locations.push({
        partName: run.partName,
        shapeId: run.shapeId,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        cell: run.cell,
        offset: at - group.starts[Math.max(0, runIndex)]!,
      });
      tokens.set(key, entry);
    }
  }
  return [...tokens.values()].sort((a, b) => (a.key < b.key ? -1 : a.key > b.key ? 1 : 0));
}

export interface TemplateFillOptions extends TemplateScanOptions {
  caseSensitive?: boolean;
  maxReplacements?: number;
  /** 값이 없는 키를 빈 문자열로 바꿀지(기본: 그대로 두고 missing으로 보고). */
  missing?: 'keep' | 'empty' | 'fail';
}

export interface TemplateFillResult {
  xml: string;
  filled: Array<{ key: string; value: string; count: number }>;
  missing: string[];
  replacements: CrossRunReplacement[];
  changedRuns: number;
}

/**
 * 템플릿 토큰을 값으로 치환한다. 각 토큰은 문단 안에서 여러 런에 걸쳐 있어도 된다.
 * `missing: 'fail'`이면 값을 찾지 못한 첫 키에서 예외를 던진다(호출자가 계약 오류로 바꾼다).
 */
export function fillTemplate(
  xml: string,
  runs: readonly TextRunRecord[],
  values: Readonly<Record<string, string | number | boolean | null>>,
  options: TemplateFillOptions = {},
): TemplateFillResult {
  const tokens = scanTemplateTokens(runs, options);
  const missing = tokens.map((token) => token.key).filter((key) => !(key in values));
  if (missing.length > 0 && options.missing === 'fail') {
    throw Object.assign(new Error(`템플릿 값이 없다: ${missing.join(', ')}`), {
      code: 'TARGET_NOT_FOUND',
      recoverable: true,
      details: { missing },
    });
  }

  let current = xml;
  let currentRuns = [...runs];
  const filled: TemplateFillResult['filled'] = [];
  const allReplacements: CrossRunReplacement[] = [];
  let changedRuns = 0;

  for (const token of tokens) {
    const raw = values[token.key];
    const value = raw === undefined || raw === null ? (options.missing === 'empty' ? '' : token.key) : String(raw);
    if (raw === undefined || raw === null) {
      if (options.missing !== 'empty') continue;
    }
    const open = (options.open ?? '{{').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const close = (options.close ?? '}}').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const escapedKey = token.key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const pattern = new RegExp(`${open}\\s*${escapedKey}\\s*${close}`, 'g');
    const result = replaceAcrossRunsPattern(current, currentRuns, pattern, value, {
      ...(options.maxReplacements !== undefined ? { maxReplacements: options.maxReplacements } : {}),
    });
    if (result.replacements.length === 0) continue;
    current = result.xml;
    // 오프셋이 바뀌었으므로 런 목록을 다시 만든다 — 호출자가 파트 XML에서 재스캔한 런을 넘긴다.
    currentRuns = rescanRuns(current, currentRuns);
    changedRuns += result.changedRuns;
    allReplacements.push(...result.replacements);
    filled.push({ key: token.key, value, count: result.replacements.length });
  }

  return { xml: current, filled, missing, replacements: allReplacements, changedRuns };
}

/**
 * 치환 뒤 런 오프셋을 다시 맞춘다. 런 요소의 시작 위치는 그대로이고 텍스트 길이만
 * 달라지므로, 같은 런(elements)의 새 텍스트 구간을 원본 XML에서 다시 읽는다.
 */
function rescanRuns(xml: string, previous: readonly TextRunRecord[]): TextRunRecord[] {
  const out: TextRunRecord[] = [];
  for (const run of previous) {
    const openTagEnd = xml.indexOf('>', run.elementStart);
    if (openTagEnd < 0) continue;
    const close = `</${run.tag}>`;
    const closeAt = xml.indexOf(close, openTagEnd + 1);
    if (closeAt < 0) continue;
    const text = xml
      .slice(openTagEnd + 1, closeAt)
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
      .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
      .replace(/&amp;/g, '&');
    out.push({
      ...run,
      text,
      innerStart: openTagEnd + 1,
      innerEnd: closeAt,
      elementEnd: closeAt + close.length,
      selfClosing: false,
    });
  }
  return out;
}

/** 속성 값 이스케이프를 엔진에서 쓰지 않도록 재수출한다(차트·레이아웃 스니펫 공용). */
export { escapeXmlText, escapeXmlAttr };
