/**
 * `xlsx.styles.compact` — 미사용 `cellXfs` 정리 (R1.2 Contract v1.2.0 §6.2).
 *
 * ① 모든 worksheet XML의 cellXfs 참조(`<c s="N">`, `<row s="N" customFormat="1">`, `<col style="N">`)를
 *    수집, ② `xl/styles.xml`의 `cellXfs` 중 미참조 `xf`만 제거(인덱스 오름차순 안정 유지, count 갱신),
 * ③ 참조된 `s` 값을 old→new로 재매핑한다.
 *
 * `s` 속성이 없는 `<c>`는 암묵적으로 `cellXfs[0]`을 쓰므로 **xf 0(기본 서식)은 참조 여부와
 * 관계없이 항상 유지**한다(새 인덱스 0). 그래서 `s="0"`이 없어도 xf 0은 지워지지 않는다.
 * `<row s>`는 OOXML CT_Row 규칙상 `customFormat="1"`일 때만 적용되므로 그때만 참조로 세고
 * 재매핑한다(`customFormat` 없는 `<row s="N">`은 소비자가 무시하는 잔존 속성이라 그대로 둔다).
 *
 * `fonts`·`fills`·`borders`·`numFmts`·`dxfs`·`cellStyleXfs`는 삭제하지 않는다(참조 체인 안전 범위).
 * 미참조 xf 0건이면 No-op(원문 바이트 그대로·changedParts []). dryRun이면 계산만 하고 파트를 쓰지 않는다.
 * 구조 파싱 불가·범위 밖 s 인덱스면 UNSUPPORTED_FEATURE 대상 오류를 던진다(문서 무변경).
 */
import { strFromU8, strToU8 } from 'fflate';

export class StylesCompactError extends Error {
  readonly reason: string;
  constructor(reason: string, message?: string) {
    super(message ?? reason);
    this.name = 'StylesCompactError';
    this.reason = reason;
  }
}

export interface StylesCompactValue {
  before: number;
  after: number;
  removed: number;
  kept: number;
  remappedCells: number;
  remappedParts: string[];
  changedParts: string[];
}

export interface StylesCompactResult {
  value: StylesCompactValue;
  patched: Map<string, Uint8Array>;
}

const STYLES_PART = 'xl/styles.xml';
const WORKSHEET_PATTERN = /^xl\/worksheets\/[^/]+\.xml$/;

interface CellXfsBlock {
  /** `<cellXfs …>` 여는 태그 시작/끝(문자 오프셋). */
  openStart: number;
  openEnd: number;
  /** 요소 전체 끝. */
  end: number;
  openTag: string;
  inner: string;
  innerStart: number;
  xfs: string[];
  selfClosing: boolean;
}

function parseCellXfs(xml: string): CellXfsBlock | null {
  const openMatch = /<cellXfs\b[^>]*>/.exec(xml);
  if (!openMatch) return null;
  const openStart = openMatch.index;
  const openTag = openMatch[0];
  const openEnd = openStart + openTag.length;
  if (/\/\s*>$/.test(openTag)) {
    return { openStart, openEnd, end: openEnd, openTag, inner: '', innerStart: openEnd, xfs: [], selfClosing: true };
  }
  const closeAt = xml.indexOf('</cellXfs>', openEnd);
  if (closeAt < 0) throw new StylesCompactError('stylesUnparseable', 'cellXfs 닫는 태그가 없다');
  const inner = xml.slice(openEnd, closeAt);
  const xfPattern = /<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g;
  const xfs: string[] = [];
  let leftover = '';
  let last = 0;
  for (const match of inner.matchAll(xfPattern)) {
    const at = match.index;
    if (at === undefined) continue;
    const gap = inner.slice(last, at);
    if (gap.trim() !== '') leftover += gap;
    xfs.push(match[0]);
    last = at + match[0].length;
  }
  if (inner.slice(last).trim() !== '') leftover += inner.slice(last);
  if (leftover.trim() !== '') {
    throw new StylesCompactError('stylesUnparseable', 'cellXfs 안에 xf 밖의 내용이 있다');
  }
  return { openStart, openEnd, end: closeAt + '</cellXfs>'.length, openTag, inner, innerStart: openEnd, xfs, selfClosing: false };
}

function attrNumber(tag: string, name: string): number | null {
  const match = new RegExp(`\\b${name}="(-?\\d+)"`).exec(tag);
  if (!match) return null;
  return Number(match[1]);
}

interface SheetRef {
  partName: string;
  indexes: Set<number>;
}

function collectReferences(parts: ReadonlyMap<string, Uint8Array>, xfCount: number): { refs: SheetRef[]; totalRefs: number } {
  const refs: SheetRef[] = [];
  let totalRefs = 0;
  for (const partName of [...parts.keys()].sort()) {
    if (!WORKSHEET_PATTERN.test(partName)) continue;
    const bytes = parts.get(partName);
    if (!bytes) continue;
    const xml = strFromU8(bytes);
    const indexes = new Set<number>();
    const take = (value: number | null, tag: string): void => {
      if (value === null) return;
      if (!Number.isInteger(value) || value < 0 || value >= xfCount) {
        throw new StylesCompactError('indexOutOfRange', `${partName}: ${tag}의 s=${value}가 cellXfs 범위(0..${xfCount - 1}) 밖이다`);
      }
      indexes.add(value);
      totalRefs += 1;
    };
    for (const match of xml.matchAll(/<c\b[^>]*>/g)) {
      const tag = match[0];
      const value = attrNumber(tag, 's');
      if (value !== null) take(value, 'c');
    }
    for (const match of xml.matchAll(/<row\b[^>]*>/g)) {
      const tag = match[0];
      if (!/\bcustomFormat="(?:1|true)"/.test(tag)) continue;
      const value = attrNumber(tag, 's');
      if (value !== null) take(value, 'row');
    }
    for (const match of xml.matchAll(/<col\b[^>]*>/g)) {
      const tag = match[0];
      const value = attrNumber(tag, 'style') ?? attrNumber(tag, 's');
      if (value !== null) take(value, 'col');
    }
    if (indexes.size > 0) refs.push({ partName, indexes });
  }
  return { refs, totalRefs };
}

function replaceAttr(tag: string, name: string, value: string): string {
  const pattern = new RegExp(`(\\s${name}=")(-?\\d+)(")`);
  return tag.replace(pattern, (_match, prefix: string, _old: string, suffix: string) => `${prefix}${value}${suffix}`);
}

export function compactStyles(
  parts: ReadonlyMap<string, Uint8Array>,
  options: { readonly dryRun?: boolean } = {},
): StylesCompactResult {
  const dryRun = options.dryRun === true;
  const stylesBytes = parts.get(STYLES_PART);
  if (!stylesBytes) {
    return {
      value: { before: 0, after: 0, removed: 0, kept: 0, remappedCells: 0, remappedParts: [], changedParts: [] },
      patched: new Map(),
    };
  }
  const stylesXml = strFromU8(stylesBytes);
  const block = parseCellXfs(stylesXml);
  if (!block) {
    // cellXfs가 없는 styles.xml ⇒ 참조할 cellXfs가 없다 — No-op.
    return {
      value: { before: 0, after: 0, removed: 0, kept: 0, remappedCells: 0, remappedParts: [], changedParts: [] },
      patched: new Map(),
    };
  }
  const before = block.xfs.length;
  const { refs } = collectReferences(parts, before);
  const used = new Set<number>();
  for (const ref of refs) for (const index of ref.indexes) used.add(index);
  // M-1: `s` 없는 `<c>`는 암묵적으로 cellXfs[0]을 쓴다 — 인덱스 0은 늘 "참조됨"으로 보고 항상 유지한다.
  if (before > 0) used.add(0);
  const keptOld = [...used].sort((a, b) => a - b);
  const removed = before - keptOld.length;
  if (removed === 0) {
    return {
      value: { before, after: before, removed: 0, kept: before, remappedCells: 0, remappedParts: [], changedParts: [] },
      patched: new Map(),
    };
  }
  const newIndexByOld = new Map<number, number>();
  keptOld.forEach((oldIndex, newIndex) => newIndexByOld.set(oldIndex, newIndex));
  const keptXfs = keptOld.map((oldIndex) => block.xfs[oldIndex]!);
  const newOpenTag = /\bcount="/.test(block.openTag)
    ? block.openTag.replace(/(\bcount=")\d+(")/, `$1${keptXfs.length}$2`)
    : block.openTag.replace(/\s*(\/?>)$/, ` count="${keptXfs.length}"$1`);
  const cellXfsXml = block.selfClosing
    ? `${newOpenTag.replace(/\s*\/\s*>$/, '>')}${keptXfs.join('')}</cellXfs>`
    : `${newOpenTag}${keptXfs.join('')}</cellXfs>`;
  const nextStylesXml = stylesXml.slice(0, block.openStart) + cellXfsXml + stylesXml.slice(block.end);

  const patched = new Map<string, Uint8Array>();
  const remappedParts: string[] = [];
  let remappedCells = 0;
  if (!dryRun) patched.set(STYLES_PART, strToU8(nextStylesXml));
  for (const ref of refs) {
    const bytes = parts.get(ref.partName);
    if (!bytes) continue;
    const xml = strFromU8(bytes);
    let count = 0;
    const remapValue = (raw: string): string => {
      const oldIndex = Number(raw);
      const newIndex = newIndexByOld.get(oldIndex);
      if (newIndex === undefined || newIndex === oldIndex) return raw;
      count += 1;
      return String(newIndex);
    };
    let next = xml.replace(/<c\b[^>]*>/g, (tag) => {
      const match = /\bs="(-?\d+)"/.exec(tag);
      if (!match) return tag;
      const mapped = remapValue(match[1]!);
      if (mapped === match[1]) return tag;
      return replaceAttr(tag, 's', mapped);
    });
    next = next.replace(/<row\b[^>]*>/g, (tag) => {
      if (!/\bcustomFormat="(?:1|true)"/.test(tag)) return tag;
      const match = /\bs="(-?\d+)"/.exec(tag);
      if (!match) return tag;
      const mapped = remapValue(match[1]!);
      if (mapped === match[1]) return tag;
      return replaceAttr(tag, 's', mapped);
    });
    next = next.replace(/<col\b[^>]*>/g, (tag) => {
      if (/\bstyle="(-?\d+)"/.test(tag)) {
        const match = /\bstyle="(-?\d+)"/.exec(tag)!;
        const mapped = remapValue(match[1]!);
        if (mapped === match[1]) return tag;
        return replaceAttr(tag, 'style', mapped);
      }
      const match = /\bs="(-?\d+)"/.exec(tag);
      if (!match) return tag;
      const mapped = remapValue(match[1]!);
      if (mapped === match[1]) return tag;
      return replaceAttr(tag, 's', mapped);
    });
    if (count > 0) {
      remappedCells += count;
      remappedParts.push(ref.partName);
      if (!dryRun) patched.set(ref.partName, strToU8(next));
    }
  }
  const changedParts = dryRun ? [] : [STYLES_PART, ...remappedParts].sort((a, b) => (a === STYLES_PART ? -1 : b === STYLES_PART ? 1 : a < b ? -1 : 1));
  return {
    value: {
      before,
      after: keptXfs.length,
      removed,
      kept: keptXfs.length,
      remappedCells,
      remappedParts,
      changedParts,
    },
    patched: dryRun ? new Map() : patched,
  };
}
