/**
 * `xl/styles.xml` 증분 패처 — B203.
 *
 * WO-0001B까지의 저장 경로는 styles.xml을 모델에서 **전부 다시 썼다**. 그러면 손대지 않은
 * 시트의 `s="3"` 같은 셀 서식 인덱스가 다른 서식을 가리키게 된다. 이 모듈은 기존
 * styles.xml을 그대로 두고 **새 서식만 뒤에 덧붙여** 다른 시트의 인덱스를 보존한다.
 *
 * - 기존 xf를 재사용할 때는 `borderId=0`인 xf만 후보로 삼는다(우리가 모델링하지 않는
 *   테두리·보호 서식을 잘못 입히지 않기 위해).
 * - 새로 추가한 항목이 없으면 `changed === false`이고 원본 XML을 바이트 그대로 돌려준다.
 * - styles.xml이 없는 패키지면 내부 `StyleWriter`로 새로 만든다(첫 서식 추가 시).
 * - **원본 xf 파생 패치(R1.3 Gate 2)**: 원본 셀에 이미 서식이 있으면(`sourceXfIndex` 제공)
 *   그 xf·font·fill·border·alignment XML을 원문 그대로 복제한 뒤 **패치가 대상으로 한 필드만**
 *   바꾼 새 xf를 덧붙인다. wrapText·세로 정렬·xfId·quotePrefix·theme/tint 색·개별 테두리
 *   색/대각선·protection·extLst 같은 모델 밖 서식은 조용히 사라지지 않는다. 안전하게 패치할
 *   수 없는 구조(예: 기울기 채움에 fill 패치)는 `StylePatchUnsupportedError`로 명시 거절한다.
 */
import type { BorderLineStyle, CellBorder, CellStyle, HAlign } from '../model.js';

import {
  BUILTIN_NUM_FORMATS,
  CODE_TO_BUILTIN,
  DEFAULT_FONT_NAME,
  DEFAULT_FONT_SIZE,
  StyleWriter,
  borderKeyOf,
  buildBorderElement,
  buildFontElement,
  fillColorOf,
  fontDefinitionOf,
  readBorderDefinition,
  readFontDefinition,
} from './styles.js';
import type { FontDefinition } from './styles.js';
import { attr, child, parseXml } from './xml.js';

interface Block {
  readonly tagStart: number;
  readonly tagEnd: number;
  readonly innerStart: number;
  readonly innerEnd: number;
  readonly end: number;
  readonly openTag: string;
}

function findBlock(xml: string, tag: string): Block | null {
  const selfClosing = new RegExp(`<${tag}\\b([^>]*?)/>`).exec(xml);
  const paired = new RegExp(`<${tag}\\b([^>]*)>([\\s\\S]*?)</${tag}>`).exec(xml);
  if (selfClosing !== null && (paired === null || selfClosing.index < paired.index)) {
    return {
      tagStart: selfClosing.index,
      tagEnd: selfClosing.index + selfClosing[0].length,
      innerStart: selfClosing.index + selfClosing[0].length,
      innerEnd: selfClosing.index + selfClosing[0].length,
      end: selfClosing.index + selfClosing[0].length,
      openTag: `<${tag}${selfClosing[1] ?? ''}/>`,
    };
  }
  if (paired === null) return null;
  const openEnd = paired.index + paired[0].indexOf('>') + 1;
  const closeStart = paired.index + paired[0].lastIndexOf(`</${tag}>`);
  return {
    tagStart: paired.index,
    tagEnd: openEnd,
    innerStart: openEnd,
    innerEnd: closeStart,
    end: paired.index + paired[0].length,
    openTag: paired[0].slice(0, openEnd - paired.index),
  };
}

function withCount(openTag: string, count: number): string {
  if (/\bcount="/.test(openTag)) return openTag.replace(/\bcount="[^"]*"/, `count="${count}"`);
  return openTag.replace(/\s*\/?>$/, ` count="${count}">`);
}

function splitElements(inner: string, tag: string): string[] {
  const pattern = new RegExp(`<${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</${tag}>)`, 'g');
  return inner.match(pattern) ?? [];
}

function escapeAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\n/g, '&#10;');
}

function hexToArgb(value: string): string {
  const hex = value.replace(/^#/, '').toUpperCase();
  return hex.length === 8 ? hex : `FF${hex.padStart(6, '0').slice(-6)}`;
}

function readFontElement(xml: string): FontDefinition {
  return readFontDefinition(parseXml(xml));
}

function readFillElement(xml: string): string | undefined {
  const node = parseXml(xml);
  const fill = child(node, 'fill');
  return fillColorOf(fill ?? node);
}

function buildFillElement(color: string): string {
  return `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(color)}"/><bgColor indexed="64"/></patternFill></fill>`;
}

/* ── 원문 보존 XML 편집 유틸 ───────────────────────────────────────── */

/** 원본 스타일을 안전하게 패치할 수 없을 때(명시 거절, 문서 무변경) 던진다. */
export class StylePatchUnsupportedError extends Error {
  readonly code = 'UNSUPPORTED_FEATURE';
  readonly partName = 'xl/styles.xml';
  readonly reason: string;
  readonly details: Record<string, unknown>;

  constructor(reason: string, message: string) {
    super(message);
    this.name = 'StylePatchUnsupportedError';
    this.reason = reason;
    this.details = { reason };
  }
}

/** CT_Font 자식 순서(ECMA-376). */
const FONT_CHILD_ORDER = [
  'b',
  'i',
  'strike',
  'condense',
  'extend',
  'outline',
  'shadow',
  'u',
  'vertAlign',
  'sz',
  'color',
  'name',
  'family',
  'charset',
  'scheme',
] as const;
/** CT_Border 자식 순서. */
const BORDER_CHILD_ORDER = ['start', 'end', 'left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'] as const;
/** CT_Xf 자식 순서. */
const XF_CHILD_ORDER = ['alignment', 'protection', 'extLst'] as const;

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function findTagEnd(xml: string, start: number): number {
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

interface ElementParts {
  readonly name: string;
  readonly openTag: string;
  readonly inner: string;
  readonly selfClosing: boolean;
}

function parseElement(raw: string): ElementParts | null {
  if (!raw.startsWith('<')) return null;
  const nameMatch = /^<([A-Za-z_][\w.:-]*)/.exec(raw);
  if (nameMatch === null) return null;
  const name = nameMatch[1] as string;
  const openEnd = findTagEnd(raw, 0);
  if (openEnd < 0) return null;
  const openTag = raw.slice(0, openEnd + 1);
  if (openTag.endsWith('/>')) return { name, openTag, inner: '', selfClosing: true };
  const closeTag = `</${name}>`;
  if (!raw.endsWith(closeTag)) return null;
  return { name, openTag, inner: raw.slice(openEnd + 1, raw.length - closeTag.length), selfClosing: false };
}

function attrNames(openTag: string): string[] {
  const out: string[] = [];
  const body = openTag.replace(/^<[A-Za-z_][\w.:-]*/, '').replace(/\s*\/?>$/, '');
  for (const match of body.matchAll(/([A-Za-z_][\w.:-]*)\s*=\s*"[^"]*"/g)) out.push(match[1] as string);
  return out;
}

/** 여는 태그의 속성 하나만 바꾼다(값 `null`이면 속성 제거). 나머지 속성·순서는 그대로. */
function setAttrOnOpen(openTag: string, name: string, value: string | null): string {
  const pattern = new RegExp(`(\\s)${escapeRegExp(name)}="[^"]*"`);
  if (value === null) {
    if (!pattern.test(openTag)) return openTag;
    return openTag.replace(pattern, '');
  }
  const escaped = escapeAttr(value);
  if (pattern.test(openTag)) return openTag.replace(pattern, `$1${name}="${escaped}"`);
  return openTag.replace(/\s*(\/?>)$/, ` ${name}="${escaped}"$1`);
}

interface ChildNode {
  readonly name: string;
  readonly raw: string;
}

function findCloseTagEnd(xml: string, from: number, name: string): number {
  let depth = 1;
  let index = from;
  while (index < xml.length) {
    const lt = xml.indexOf('<', index);
    if (lt < 0) return -1;
    if (xml.startsWith('</', lt)) {
      const gt = xml.indexOf('>', lt);
      if (gt < 0) return -1;
      const closeName = xml.slice(lt + 2, gt).trim();
      if (closeName === name) {
        depth -= 1;
        if (depth === 0) return gt + 1;
      }
      index = gt + 1;
      continue;
    }
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      if (end < 0) return -1;
      index = end + 3;
      continue;
    }
    const openEnd = findTagEnd(xml, lt);
    if (openEnd < 0) return -1;
    if (!xml.slice(lt, openEnd + 1).endsWith('/>')) {
      const nm = /^<([A-Za-z_][\w.:-]*)/.exec(xml.slice(lt))?.[1];
      if (nm === name) depth += 1;
    }
    index = openEnd + 1;
  }
  return -1;
}

/** 요소의 직접 자식 요소들을 원문 그대로 목록으로 나눈다. 텍스트가 섞여 있으면 `null`(안전 패치 불가). */
function splitChildNodes(inner: string): ChildNode[] | null {
  const out: ChildNode[] = [];
  let index = 0;
  while (index < inner.length) {
    while (index < inner.length && /\s/.test(inner[index] as string)) index += 1;
    if (index >= inner.length) break;
    if (inner[index] !== '<') return null;
    const start = index;
    if (inner.startsWith('<!--', index)) {
      const end = inner.indexOf('-->', index + 4);
      if (end < 0) return null;
      index = end + 3;
      out.push({ name: '#comment', raw: inner.slice(start, index) });
      continue;
    }
    const nameMatch = /^<([A-Za-z_][\w.:-]*)/.exec(inner.slice(index));
    if (nameMatch === null) return null;
    const name = nameMatch[1] as string;
    const openEnd = findTagEnd(inner, index);
    if (openEnd < 0) return null;
    if (inner.slice(index, openEnd + 1).endsWith('/>')) {
      index = openEnd + 1;
      out.push({ name, raw: inner.slice(start, index) });
      continue;
    }
    const closeEnd = findCloseTagEnd(inner, openEnd + 1, name);
    if (closeEnd < 0) return null;
    index = closeEnd;
    out.push({ name, raw: inner.slice(start, index) });
  }
  return out;
}

function rebuildElement(parts: ElementParts, children: readonly ChildNode[]): string {
  const open = parts.openTag.replace(/\s*\/>$/, '>');
  if (children.length === 0) return open.replace(/\s*>$/, '/>');
  return `${open}${children.map((node) => node.raw).join('')}</${parts.name}>`;
}

/** 여는 태그만 바꾼 요소 XML. */
function rebuildElementWithOpen(parts: ElementParts, openTag: string): string {
  if (openTag.endsWith('/>')) {
    return parts.inner.trim() === '' ? openTag : `${openTag.slice(0, -2)}>${parts.inner}</${parts.name}>`;
  }
  return `${openTag}${parts.inner}</${parts.name}>`;
}

function upsertChild(children: readonly ChildNode[], node: ChildNode, order?: readonly string[]): ChildNode[] {
  const copy = children.slice();
  const existing = copy.findIndex((item) => item.name === node.name);
  if (existing >= 0) {
    copy[existing] = node;
    return copy;
  }
  if (order !== undefined) {
    const rank = order.indexOf(node.name);
    if (rank >= 0) {
      for (let index = 0; index < copy.length; index += 1) {
        const other = order.indexOf(copy[index]!.name);
        if (other > rank) {
          copy.splice(index, 0, node);
          return copy;
        }
      }
    }
  }
  copy.push(node);
  return copy;
}

function removeChild(children: readonly ChildNode[], name: string): ChildNode[] {
  return children.filter((item) => item.name !== name);
}

function differsBool(base: boolean | undefined, next: boolean | undefined): boolean {
  return (base === true) !== (next === true);
}
function differsString(base: string | undefined, next: string | undefined): boolean {
  return (base ?? undefined) !== (next ?? undefined);
}
function differsNumber(base: number | undefined, next: number | undefined): boolean {
  return (base ?? undefined) !== (next ?? undefined);
}

/** 모델 서식의 정규화 서명 — 키 순서·미지정 필드를 같게 본다. */
function styleSignature(style: CellStyle | undefined): string {
  const s = style ?? {};
  const b = s.border;
  return JSON.stringify([
    s.bold === true,
    s.italic === true,
    s.underline === true,
    s.color ?? null,
    s.fill ?? null,
    s.numFmt ?? null,
    s.align ?? null,
    s.fontFamily ?? null,
    s.fontSizePt ?? null,
    b?.top ?? null,
    b?.right ?? null,
    b?.bottom ?? null,
    b?.left ?? null,
    b?.color ?? null,
  ]);
}

/* ── 패처 ─────────────────────────────────────────────────────────── */

interface XfRecord {
  readonly index: number;
  readonly fontId: number;
  readonly fillId: number;
  readonly numFmtId: number;
  readonly borderId: number;
  readonly align?: HAlign;
  readonly raw: string;
}

function readXfRecord(xml: string, index: number): XfRecord {
  const node = parseXml(xml);
  const xf = child(node, 'xf') ?? node;
  const fontId = Number(attr(xf, 'fontId') ?? '0');
  const fillId = Number(attr(xf, 'fillId') ?? '0');
  const numFmtId = Number(attr(xf, 'numFmtId') ?? '0');
  const borderId = Number(attr(xf, 'borderId') ?? '0');
  const horizontal = attr(child(xf, 'alignment'), 'horizontal');
  const align = horizontal === 'left' || horizontal === 'center' || horizontal === 'right' ? horizontal : undefined;
  return {
    index,
    fontId: Number.isFinite(fontId) ? fontId : 0,
    fillId: Number.isFinite(fillId) ? fillId : 0,
    numFmtId: Number.isFinite(numFmtId) ? numFmtId : 0,
    borderId: Number.isFinite(borderId) ? borderId : 0,
    ...(align === undefined ? {} : { align }),
    raw: xml,
  };
}

export interface StylePatchStats {
  readonly fonts: number;
  readonly fills: number;
  readonly numFmts: number;
  readonly xfs: number;
}

interface AddedFont {
  readonly xml: string;
  /** 레거시(모델 값 기반) 추가 글꼴의 정의 — 원본 xf 파생 추가분은 `null`(모델 키로 재사용 금지). */
  readonly definition: FontDefinition | null;
}

interface AddedBorder {
  readonly xml: string;
  /** 레거시(모델 값 기반) 추가 테두리의 정규화 키 — 파생 추가분은 `null`. */
  readonly legacyKey: string | null;
}

/**
 * 기존 styles.xml 위에 새 서식을 덧붙이는 패처. `styleIndex()`는 `StyleWriter`와 같은 계약이다.
 */
export class StylesPatcher {
  readonly #original: string | undefined;
  readonly #writer: StyleWriter | undefined;
  readonly #fontXmls: string[];
  readonly #fillXmls: string[];
  readonly #borderXmls: string[];
  readonly #fonts: FontDefinition[];
  readonly #fills: Array<string | undefined>;
  readonly #borders: Array<CellBorder | undefined>;
  readonly #numFmts: Map<number, string>;
  readonly #xfs: XfRecord[];
  readonly #hasOriginalXfs: boolean;
  readonly #xfByKey = new Map<string, number>();
  readonly #defaultFontName: string;
  readonly #defaultFontSize: number;
  #nextNumFmtId: number;
  #addedFonts: AddedFont[] = [];
  #addedFills: string[] = [];
  #addedBorders: AddedBorder[] = [];
  #addedNumFmts: Array<{ id: number; code: string }> = [];
  #addedXfs: string[] = [];

  private constructor(
    original: string | undefined,
    fontXmls: string[],
    fillXmls: string[],
    borderXmls: string[],
    numFmts: Map<number, string>,
    xfs: XfRecord[],
    hasOriginalXfs: boolean,
    writer: StyleWriter | undefined,
  ) {
    this.#original = original;
    this.#writer = writer;
    this.#fontXmls = fontXmls;
    this.#fillXmls = fillXmls;
    this.#borderXmls = borderXmls;
    this.#fonts = fontXmls.map(readFontElement);
    this.#fills = fillXmls.length === 0 ? [undefined, undefined] : fillXmls.map(readFillElement);
    this.#borders = borderXmls.map((element) => readBorderDefinition(parseXml(element)));
    this.#numFmts = numFmts;
    this.#xfs = xfs;
    this.#hasOriginalXfs = hasOriginalXfs;
    this.#defaultFontName = this.#fonts[0]?.name ?? DEFAULT_FONT_NAME;
    this.#defaultFontSize = this.#fonts[0]?.size ?? DEFAULT_FONT_SIZE;
    let maxId = 163;
    for (const id of numFmts.keys()) maxId = Math.max(maxId, id);
    this.#nextNumFmtId = maxId + 1;
    // 재사용 후보: 테두리 없는 xf만(레거시 모델 값 경로).
    for (const xf of xfs) {
      if (xf.borderId !== 0) continue;
      const key = this.#keyOf(xf.fontId, xf.fillId, xf.numFmtId, 0, xf.align);
      if (!this.#xfByKey.has(key)) this.#xfByKey.set(key, xf.index);
    }
  }

  static from(xml: string | undefined): StylesPatcher {
    if (xml === undefined || xml.trim() === '') {
      return new StylesPatcher(undefined, [], [], [], new Map(), [], false, new StyleWriter());
    }
    const fontsBlock = findBlock(xml, 'fonts');
    const fillsBlock = findBlock(xml, 'fills');
    const bordersBlock = findBlock(xml, 'borders');
    const numFmtsBlock = findBlock(xml, 'numFmts');
    const xfsBlock = findBlock(xml, 'cellXfs');

    const fontXmls = fontsBlock === null ? [] : splitElements(xml.slice(fontsBlock.innerStart, fontsBlock.innerEnd), 'font');
    const fillXmls = fillsBlock === null ? [] : splitElements(xml.slice(fillsBlock.innerStart, fillsBlock.innerEnd), 'fill');
    const borderXmls =
      bordersBlock === null ? [] : splitElements(xml.slice(bordersBlock.innerStart, bordersBlock.innerEnd), 'border');
    const numFmts = new Map<number, string>();
    if (numFmtsBlock !== null) {
      for (const element of splitElements(xml.slice(numFmtsBlock.innerStart, numFmtsBlock.innerEnd), 'numFmt')) {
        const node = parseXml(element);
        const numFmt = child(node, 'numFmt') ?? node;
        const id = Number(attr(numFmt, 'numFmtId') ?? 'NaN');
        const code = attr(numFmt, 'formatCode');
        if (Number.isFinite(id) && code !== undefined) numFmts.set(id, code);
      }
    }
    const xfs =
      xfsBlock === null
        ? [readXfRecord('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>', 0)]
        : splitElements(xml.slice(xfsBlock.innerStart, xfsBlock.innerEnd), 'xf').map((element, index) =>
            readXfRecord(element, index),
          );
    return new StylesPatcher(xml, fontXmls, fillXmls, borderXmls, numFmts, xfs, xfsBlock !== null, undefined);
  }

  #keyOf(fontId: number, fillId: number, numFmtId: number, borderId: number, align: HAlign | undefined): string {
    return `${fontId}|${fillId}|${numFmtId}|${borderId}|${align ?? ''}`;
  }

  #fontId(style: CellStyle): number {
    const target = fontDefinitionOf(style);
    const matches = (candidate: FontDefinition): boolean =>
      (candidate.bold ?? false) === (target.bold ?? false) &&
      (candidate.italic ?? false) === (target.italic ?? false) &&
      (candidate.underline ?? false) === (target.underline ?? false) &&
      (candidate.color ?? null) === (target.color ?? null) &&
      (candidate.name ?? this.#defaultFontName) === (target.name ?? this.#defaultFontName) &&
      (candidate.size ?? this.#defaultFontSize) === (target.size ?? this.#defaultFontSize);
    for (let index = 0; index < this.#fonts.length; index += 1) {
      const candidate = this.#fonts[index];
      if (candidate !== undefined && matches(candidate)) return index;
    }
    for (let index = 0; index < this.#addedFonts.length; index += 1) {
      const entry = this.#addedFonts[index];
      if (entry === undefined || entry.definition === null) continue;
      if (matches(entry.definition)) return this.#fonts.length + index;
    }
    const index = this.#fonts.length + this.#addedFonts.length;
    this.#addedFonts.push({
      xml: buildFontElement(target, this.#defaultFontName, this.#defaultFontSize),
      definition: target,
    });
    return index;
  }

  #fillId(style: CellStyle): number {
    if (style.fill === undefined) return 0;
    for (let index = 0; index < this.#fills.length; index += 1) {
      if (this.#fills[index] === style.fill) return index;
    }
    for (let index = 0; index < this.#addedFills.length; index += 1) {
      if (this.#addedFills[index] === style.fill) return this.#fills.length + index;
    }
    const index = this.#fills.length + this.#addedFills.length;
    this.#addedFills.push(style.fill);
    return index;
  }

  #borderId(style: CellStyle): number {
    const key = borderKeyOf(style.border);
    if (key === '' || style.border === undefined) return 0;
    for (let index = 0; index < this.#addedBorders.length; index += 1) {
      if (this.#addedBorders[index]?.legacyKey === key) return this.#borders.length + index;
    }
    const index = this.#borders.length + this.#addedBorders.length;
    this.#addedBorders.push({ xml: buildBorderElement(style.border), legacyKey: key });
    return index;
  }

  #numFmtId(code: string | undefined): number {
    if (code === undefined || code === 'General' || code.trim() === '') return 0;
    const builtin = CODE_TO_BUILTIN[code];
    if (builtin !== undefined) return builtin;
    for (const [id, candidate] of this.#numFmts) {
      if (candidate === code) return id;
    }
    for (let index = 0; index < this.#addedNumFmts.length; index += 1) {
      const added = this.#addedNumFmts[index];
      if (added?.code === code) return added.id;
    }
    const id = this.#nextNumFmtId;
    this.#nextNumFmtId += 1;
    this.#addedNumFmts.push({ id, code });
    return id;
  }

  /** 원본 font XML과 같으면 기존 id를, 아니면 덧붙인 font id를 돌려준다. */
  #fontIdFromXml(xml: string): number {
    const original = this.#fontXmls.indexOf(xml);
    if (original >= 0) return original;
    const addedIndex = this.#addedFonts.findIndex((entry) => entry.xml === xml);
    if (addedIndex >= 0) return this.#fonts.length + addedIndex;
    const index = this.#fonts.length + this.#addedFonts.length;
    this.#addedFonts.push({ xml, definition: null });
    return index;
  }

  /** 원본 border XML과 같으면 기존 id를, 아니면 덧붙인 border id를 돌려준다. */
  #borderIdFromXml(xml: string): number {
    const original = this.#borderXmls.indexOf(xml);
    if (original >= 0) return original;
    const addedIndex = this.#addedBorders.findIndex((entry) => entry.xml === xml);
    if (addedIndex >= 0) return this.#borders.length + addedIndex;
    const index = this.#borders.length + this.#addedBorders.length;
    this.#addedBorders.push({ xml, legacyKey: null });
    return index;
  }

  /** 원본 `cellXfs[index]`가 모델에서 읽히는 서식(=`readStylesheet().styleAt`과 같은 값). */
  #modeledStyleOfXf(index: number): CellStyle {
    const xf = this.#xfs[index];
    if (xf === undefined) return {};
    const style: {
      bold?: boolean;
      italic?: boolean;
      underline?: boolean;
      color?: string;
      fill?: string;
      numFmt?: string;
      align?: HAlign;
      fontFamily?: string;
      fontSizePt?: number;
      border?: CellBorder;
    } = {};
    const font = this.#fonts[xf.fontId];
    if (font !== undefined) {
      if (font.bold === true) style.bold = true;
      if (font.italic === true) style.italic = true;
      if (font.underline === true) style.underline = true;
      if (font.color !== undefined) style.color = font.color;
      if (font.name !== undefined && font.name !== this.#defaultFontName) style.fontFamily = font.name;
      if (font.size !== undefined && font.size !== this.#defaultFontSize) style.fontSizePt = font.size;
    }
    const fill = this.#fills[xf.fillId];
    if (fill !== undefined) style.fill = fill;
    const border = this.#borders[xf.borderId];
    if (border !== undefined) style.border = border;
    const code = this.#numFmts.get(xf.numFmtId) ?? BUILTIN_NUM_FORMATS[xf.numFmtId];
    if (code !== undefined && code !== 'General') style.numFmt = code;
    if (xf.align !== undefined) style.align = xf.align;
    return style;
  }

  /** 원본 글꼴 XML을 복제하고 패치가 바꾼 글꼴 속성만 적용한다. */
  #deriveFontXml(fontId: number, base: CellStyle, style: CellStyle): string {
    const originalXml = this.#fontXmls[fontId];
    if (originalXml === undefined) {
      throw new StylePatchUnsupportedError('missing-font', `원본 글꼴(font ${fontId})을 찾을 수 없어 비대상 글꼴 서식을 보존할 수 없습니다.`);
    }
    const parts = parseElement(originalXml);
    if (parts === null || parts.name !== 'font') {
      throw new StylePatchUnsupportedError('malformed-font', '원본 글꼴(font) XML을 해석할 수 없습니다.');
    }
    let children = splitChildNodes(parts.inner);
    if (children === null) {
      throw new StylePatchUnsupportedError('malformed-font', '원본 글꼴(font)의 자식 요소를 해석할 수 없습니다.');
    }
    if (differsBool(base.bold, style.bold)) {
      children =
        style.bold === true
          ? upsertChild(children, { name: 'b', raw: '<b/>' }, FONT_CHILD_ORDER)
          : removeChild(children, 'b');
    }
    if (differsBool(base.italic, style.italic)) {
      children =
        style.italic === true
          ? upsertChild(children, { name: 'i', raw: '<i/>' }, FONT_CHILD_ORDER)
          : removeChild(children, 'i');
    }
    if (differsBool(base.underline, style.underline)) {
      children =
        style.underline === true
          ? upsertChild(children, { name: 'u', raw: '<u/>' }, FONT_CHILD_ORDER)
          : removeChild(children, 'u');
    }
    if (differsString(base.color, style.color)) {
      children =
        style.color !== undefined
          ? upsertChild(children, { name: 'color', raw: `<color rgb="${hexToArgb(style.color)}"/>` }, FONT_CHILD_ORDER)
          : removeChild(children, 'color');
    }
    if (differsString(base.fontFamily, style.fontFamily)) {
      const name = style.fontFamily ?? this.#defaultFontName;
      children = upsertChild(children, { name: 'name', raw: `<name val="${escapeAttr(name)}"/>` }, FONT_CHILD_ORDER);
    }
    if (differsNumber(base.fontSizePt, style.fontSizePt)) {
      const size = style.fontSizePt ?? this.#defaultFontSize;
      children = upsertChild(children, { name: 'sz', raw: `<sz val="${size}"/>` }, FONT_CHILD_ORDER);
    }
    return rebuildElement(parts, children);
  }

  /** 원본 테두리 XML을 복제하고 패치가 바꾼 면·공통 색만 적용한다(나머지 면·대각선·개별 색은 원문 보존). */
  #deriveBorderXml(borderId: number, baseBorder: CellBorder | undefined, targetBorder: CellBorder): string {
    const originalXml = this.#borderXmls[borderId];
    if (originalXml === undefined) return buildBorderElement(targetBorder);
    const parts = parseElement(originalXml);
    if (parts === null || parts.name !== 'border') {
      throw new StylePatchUnsupportedError('malformed-border', '원본 테두리(border) XML을 해석할 수 없습니다.');
    }
    let children = splitChildNodes(parts.inner);
    if (children === null) {
      throw new StylePatchUnsupportedError('malformed-border', '원본 테두리(border)의 자식 요소를 해석할 수 없습니다.');
    }
    const sides: Array<'left' | 'right' | 'top' | 'bottom'> = ['left', 'right', 'top', 'bottom'];
    const sideXml = (side: 'left' | 'right' | 'top' | 'bottom', line: BorderLineStyle, color: string | undefined): string =>
      color === undefined
        ? `<${side} style="${line}"/>`
        : `<${side} style="${line}"><color rgb="${hexToArgb(color)}"/></${side}>`;
    const colorChanged = differsString(baseBorder?.color, targetBorder.color);
    for (const side of sides) {
      const before = baseBorder?.[side];
      const after = targetBorder[side];
      if (colorChanged && after !== undefined) continue; // 색 변경 루프에서 함께 다시 쓴다.
      if (after === before) continue;
      children = upsertChild(
        children,
        { name: side, raw: after === undefined ? `<${side}/>` : sideXml(side, after, targetBorder.color) },
        BORDER_CHILD_ORDER,
      );
    }
    if (colorChanged) {
      for (const side of sides) {
        const after = targetBorder[side];
        if (after === undefined) continue;
        children = upsertChild(children, { name: side, raw: sideXml(side, after, targetBorder.color) }, BORDER_CHILD_ORDER);
      }
    }
    return rebuildElement(parts, children);
  }

  /**
   * 원본 xf `sourceXfIndex`에서 파생한 새 xf를 덧붙인다(원문 보존 좁은 패치).
   * 모델에서 읽히는 값(`#modeledStyleOfXf`)과 대상 `style`의 차이가 곧 패치가 대상으로 한 필드다.
   */
  #deriveStyleIndex(style: CellStyle, sourceXfIndex: number): number {
    const xf = this.#xfs[sourceXfIndex];
    if (xf === undefined) {
      throw new StylePatchUnsupportedError(
        'missing-source-xf',
        `원본 셀 서식(xf ${sourceXfIndex})을 찾을 수 없어 비대상 서식을 보존할 수 없습니다.`,
      );
    }
    const base = this.#modeledStyleOfXf(sourceXfIndex);
    const xfParts = parseElement(xf.raw);
    if (xfParts === null || xfParts.name !== 'xf') {
      throw new StylePatchUnsupportedError('malformed-xf', '원본 셀 서식(xf) XML을 해석할 수 없습니다.');
    }
    let xfChildren = splitChildNodes(xfParts.inner);
    if (xfChildren === null) {
      throw new StylePatchUnsupportedError('malformed-xf', '원본 셀 서식(xf)의 자식 요소를 해석할 수 없습니다.');
    }
    let xfOpen = xfParts.openTag;

    const fontChanged =
      differsBool(base.bold, style.bold) ||
      differsBool(base.italic, style.italic) ||
      differsBool(base.underline, style.underline) ||
      differsString(base.color, style.color) ||
      differsString(base.fontFamily, style.fontFamily) ||
      differsNumber(base.fontSizePt, style.fontSizePt);
    if (fontChanged) {
      const fontId = this.#fontIdFromXml(this.#deriveFontXml(xf.fontId, base, style));
      xfOpen = setAttrOnOpen(xfOpen, 'fontId', String(fontId));
      xfOpen = setAttrOnOpen(xfOpen, 'applyFont', fontId === 0 ? null : '1');
    }

    if (differsString(base.fill, style.fill)) {
      if (style.fill !== undefined) {
        const originalFill = this.#fillXmls[xf.fillId];
        if (originalFill !== undefined && (/<gradientFill\b/.test(originalFill) || /<extLst\b/.test(originalFill))) {
          throw new StylePatchUnsupportedError(
            'gradient-fill-patch',
            '기울기 채움(gradientFill) 등 모델이 지원하지 않는 채움 위에 채움색 패치를 적용하면 원본 채움이 사라져 거절합니다.',
          );
        }
        const fillId = this.#fillId(style);
        xfOpen = setAttrOnOpen(xfOpen, 'fillId', String(fillId));
        xfOpen = setAttrOnOpen(xfOpen, 'applyFill', fillId === 0 ? null : '1');
      } else {
        xfOpen = setAttrOnOpen(xfOpen, 'fillId', '0');
        xfOpen = setAttrOnOpen(xfOpen, 'applyFill', null);
      }
    }

    if (differsString(base.numFmt, style.numFmt)) {
      const numFmtId = this.#numFmtId(style.numFmt);
      xfOpen = setAttrOnOpen(xfOpen, 'numFmtId', String(numFmtId));
      xfOpen = setAttrOnOpen(xfOpen, 'applyNumberFormat', numFmtId === 0 ? null : '1');
    }

    if (borderKeyOf(base.border) !== borderKeyOf(style.border)) {
      if (style.border === undefined) {
        xfOpen = setAttrOnOpen(xfOpen, 'borderId', '0');
        xfOpen = setAttrOnOpen(xfOpen, 'applyBorder', null);
      } else {
        const borderId = this.#borderIdFromXml(this.#deriveBorderXml(xf.borderId, base.border, style.border));
        xfOpen = setAttrOnOpen(xfOpen, 'borderId', String(borderId));
        xfOpen = setAttrOnOpen(xfOpen, 'applyBorder', borderId === 0 ? null : '1');
      }
    }

    if (differsString(base.align, style.align)) {
      const alignmentIndex = xfChildren.findIndex((item) => item.name === 'alignment');
      const alignmentParts = alignmentIndex >= 0 ? parseElement(xfChildren[alignmentIndex]!.raw) : null;
      if (alignmentIndex >= 0 && alignmentParts === null) {
        throw new StylePatchUnsupportedError('malformed-alignment', '원본 셀 정렬(alignment) XML을 해석할 수 없습니다.');
      }
      if (style.align !== undefined) {
        if (alignmentParts !== null) {
          const open = setAttrOnOpen(alignmentParts.openTag, 'horizontal', style.align);
          xfChildren = upsertChild(
            xfChildren,
            { name: 'alignment', raw: rebuildElementWithOpen(alignmentParts, open) },
            XF_CHILD_ORDER,
          );
        } else {
          xfChildren = upsertChild(
            xfChildren,
            { name: 'alignment', raw: `<alignment horizontal="${style.align}"/>` },
            XF_CHILD_ORDER,
          );
        }
        xfOpen = setAttrOnOpen(xfOpen, 'applyAlignment', '1');
      } else if (alignmentParts !== null) {
        // 정렬 해제 — horizontal 속성만 지우고 wrapText·vertical·rotate 등 다른 정렬 속성은 남긴다.
        const open = setAttrOnOpen(alignmentParts.openTag, 'horizontal', null);
        if (attrNames(open).length === 0 && alignmentParts.inner.trim() === '') {
          xfChildren = removeChild(xfChildren, 'alignment');
          xfOpen = setAttrOnOpen(xfOpen, 'applyAlignment', null);
        } else {
          xfChildren = upsertChild(
            xfChildren,
            { name: 'alignment', raw: rebuildElementWithOpen(alignmentParts, open) },
            XF_CHILD_ORDER,
          );
          xfOpen = setAttrOnOpen(xfOpen, 'applyAlignment', '1');
        }
      }
    }

    const derivedXf = rebuildElement({ ...xfParts, openTag: xfOpen }, xfChildren);
    if (derivedXf === xf.raw) return sourceXfIndex;
    const existingOriginal = this.#xfs.findIndex((item) => item.raw === derivedXf);
    if (existingOriginal >= 0) return existingOriginal;
    const existingAdded = this.#addedXfs.indexOf(derivedXf);
    if (existingAdded >= 0) return this.#xfs.length + existingAdded;
    const index = this.#xfs.length + this.#addedXfs.length;
    this.#addedXfs.push(derivedXf);
    return index;
  }

  /**
   * 서식 → `cellXfs` 인덱스(없으면 `undefined`).
   *
   * `sourceXfIndex`를 주면 원본 셀의 xf에서 비대상 서식을 원문 보존한 파생 xf를 만든다
   * (기존 셀 서식 패치 경로). `baseStyleJson`을 주면 원본 xf의 모델 서식과 비교해 다를 때
   * (행·열 이동 등으로 다른 셀이 들어온 주소) 파생하지 않고 기존 모델 값 기반 경로로 떨어진다.
   * 생략하면 기존 동작(새 셀·직접 호출)이다.
   */
  styleIndex(style: CellStyle | undefined, sourceXfIndex?: number, baseStyleJson?: string): number | undefined {
    if (style === undefined || Object.keys(style).length === 0) return undefined;
    if (this.#writer !== undefined) return this.#writer.styleIndex(style);
    if (sourceXfIndex !== undefined && Number.isInteger(sourceXfIndex) && sourceXfIndex >= 0 && this.#hasOriginalXfs) {
      if (baseStyleJson === undefined) return this.#deriveStyleIndex(style, sourceXfIndex);
      let expected: CellStyle | undefined;
      try {
        expected = JSON.parse(baseStyleJson) as CellStyle | undefined;
      } catch {
        expected = undefined;
      }
      const modeled = this.#modeledStyleOfXf(sourceXfIndex);
      if (styleSignature(expected) === styleSignature(modeled)) {
        return this.#deriveStyleIndex(style, sourceXfIndex);
      }
      // 원본 xf가 이 셀의 패치 전 서식과 다르다 — 잘못된 복제를 피하고 기존 경로로 처리한다.
    }
    const fontId = this.#fontId(style);
    const fillId = this.#fillId(style);
    const numFmtId = this.#numFmtId(style.numFmt);
    const borderId = this.#borderId(style);
    const key = this.#keyOf(fontId, fillId, numFmtId, borderId, style.align);
    const existing = this.#xfByKey.get(key);
    if (existing !== undefined) return existing;

    const attrs: string[] = [
      `numFmtId="${numFmtId}"`,
      `fontId="${fontId}"`,
      `fillId="${fillId}"`,
      `borderId="${borderId}"`,
      'xfId="0"',
    ];
    if (numFmtId !== 0) attrs.push('applyNumberFormat="1"');
    if (fontId !== 0) attrs.push('applyFont="1"');
    if (fillId !== 0) attrs.push('applyFill="1"');
    if (borderId !== 0) attrs.push('applyBorder="1"');
    let xf: string;
    if (style.align !== undefined) {
      attrs.push('applyAlignment="1"');
      xf = `<xf ${attrs.join(' ')}><alignment horizontal="${style.align}"/></xf>`;
    } else {
      xf = `<xf ${attrs.join(' ')}/>`;
    }
    const index = this.#xfs.length + this.#addedXfs.length;
    this.#addedXfs.push(xf);
    this.#xfByKey.set(key, index);
    return index;
  }

  get changed(): boolean {
    if (this.#writer !== undefined) return this.#writer.xfCount > 1;
    return (
      this.#addedXfs.length > 0 ||
      this.#addedFonts.length > 0 ||
      this.#addedFills.length > 0 ||
      this.#addedBorders.length > 0 ||
      this.#addedNumFmts.length > 0
    );
  }

  get stats(): StylePatchStats {
    if (this.#writer !== undefined) {
      return { fonts: 0, fills: 0, numFmts: 0, xfs: this.#writer.xfCount };
    }
    return {
      fonts: this.#addedFonts.length,
      fills: this.#addedFills.length,
      numFmts: this.#addedNumFmts.length,
      xfs: this.#addedXfs.length,
    };
  }

  /** 새로 덧붙인 xf 수(리포트용). */
  get addedXfCount(): number {
    return this.#addedXfs.length;
  }

  toXml(): string {
    if (this.#writer !== undefined) return this.#writer.toXml();
    if (!this.changed || this.#original === undefined) return this.#original ?? '';
    let xml = this.#original;

    if (this.#addedNumFmts.length > 0) {
      const block = findBlock(xml, 'numFmts');
      const previous = block === null ? '' : xml.slice(block.innerStart, block.innerEnd);
      const inner = previous + this.#addedNumFmts.map(({ id, code }) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`).join('');
      const count = (block === null ? 0 : splitElements(previous, 'numFmt').length) + this.#addedNumFmts.length;
      xml = this.#replaceBlock(xml, 'numFmts', inner, count);
    }
    if (this.#addedFonts.length > 0) {
      const block = findBlock(xml, 'fonts');
      const previous = block === null ? '' : xml.slice(block.innerStart, block.innerEnd);
      const inner = previous + this.#addedFonts.map((font) => font.xml).join('');
      const count = (block === null ? 0 : splitElements(previous, 'font').length) + this.#addedFonts.length;
      xml = this.#replaceBlock(xml, 'fonts', inner, count);
    }
    if (this.#addedFills.length > 0) {
      const block = findBlock(xml, 'fills');
      const previous = block === null ? '' : xml.slice(block.innerStart, block.innerEnd);
      const inner = previous + this.#addedFills.map(buildFillElement).join('');
      const count = (block === null ? 0 : splitElements(previous, 'fill').length) + this.#addedFills.length;
      xml = this.#replaceBlock(xml, 'fills', inner, count);
    }
    if (this.#addedBorders.length > 0) {
      const block = findBlock(xml, 'borders');
      const previous = block === null ? '' : xml.slice(block.innerStart, block.innerEnd);
      const inner = previous + this.#addedBorders.map((border) => border.xml).join('');
      const count = (block === null ? 0 : splitElements(previous, 'border').length) + this.#addedBorders.length;
      xml = this.#replaceBlock(xml, 'borders', inner, count);
    }
    if (this.#addedXfs.length > 0) {
      const block = findBlock(xml, 'cellXfs');
      const previous = block === null ? '' : xml.slice(block.innerStart, block.innerEnd);
      const inner = previous + this.#addedXfs.join('');
      const count = (block === null ? 0 : splitElements(previous, 'xf').length) + this.#addedXfs.length;
      xml = this.#replaceBlock(xml, 'cellXfs', inner, count);
    }
    return xml;
  }

  #replaceBlock(xml: string, tag: string, inner: string, count: number): string {
    const block = findBlock(xml, tag);
    if (block !== null) {
      const openTag = withCount(block.openTag.replace(/\s*\/>$/, '>'), count);
      return `${xml.slice(0, block.tagStart)}${openTag}${inner}</${tag}>${xml.slice(block.end)}`;
    }
    const open = /<styleSheet\b[^>]*>/.exec(xml);
    if (open === null) return xml;
    // CT_Stylesheet 자식 순서: numFmts · fonts · fills · borders · cellStyleXfs · cellXfs …
    const order = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs'];
    let insertAt = open.index + open[0].length;
    for (const previousTag of order.slice(0, Math.max(0, order.indexOf(tag)))) {
      const previous = findBlock(xml, previousTag);
      if (previous !== null) insertAt = Math.max(insertAt, previous.end);
    }
    return `${xml.slice(0, insertAt)}<${tag} count="${count}">${inner}</${tag}>${xml.slice(insertAt)}`;
  }
}

/** 참고: 내장 표시 형식 목록(테스트·UI 공용). */
export function builtinNumberFormats(): Readonly<Record<number, string>> {
  return BUILTIN_NUM_FORMATS;
}
