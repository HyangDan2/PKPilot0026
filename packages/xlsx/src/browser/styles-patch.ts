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
 */
import type { CellBorder, CellStyle, HAlign } from '../model.js';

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

/**
 * 기존 styles.xml 위에 새 서식을 덧붙이는 패처. `styleIndex()`는 `StyleWriter`와 같은 계약이다.
 */
export class StylesPatcher {
  readonly #original: string | undefined;
  readonly #writer: StyleWriter | undefined;
  readonly #fonts: FontDefinition[];
  readonly #fills: Array<string | undefined>;
  readonly #borders: Array<CellBorder | undefined>;
  readonly #numFmts: Map<number, string>;
  readonly #xfs: XfRecord[];
  readonly #xfByKey = new Map<string, number>();
  readonly #defaultFontName: string;
  readonly #defaultFontSize: number;
  #nextNumFmtId: number;
  #addedFonts: FontDefinition[] = [];
  #addedFills: string[] = [];
  #addedBorders: CellBorder[] = [];
  #addedNumFmts: Array<{ id: number; code: string }> = [];
  #addedXfs: string[] = [];

  private constructor(
    original: string | undefined,
    fonts: FontDefinition[],
    fills: Array<string | undefined>,
    borders: Array<CellBorder | undefined>,
    numFmts: Map<number, string>,
    xfs: XfRecord[],
    writer: StyleWriter | undefined,
  ) {
    this.#original = original;
    this.#writer = writer;
    this.#fonts = fonts;
    this.#fills = fills;
    this.#borders = borders;
    this.#numFmts = numFmts;
    this.#xfs = xfs;
    this.#defaultFontName = fonts[0]?.name ?? DEFAULT_FONT_NAME;
    this.#defaultFontSize = fonts[0]?.size ?? DEFAULT_FONT_SIZE;
    let maxId = 163;
    for (const id of numFmts.keys()) maxId = Math.max(maxId, id);
    this.#nextNumFmtId = maxId + 1;
    // 재사용 후보: 테두리 없는 xf만.
    for (const xf of xfs) {
      if (xf.borderId !== 0) continue;
      const key = this.#keyOf(xf.fontId, xf.fillId, xf.numFmtId, 0, xf.align);
      if (!this.#xfByKey.has(key)) this.#xfByKey.set(key, xf.index);
    }
  }

  static from(xml: string | undefined): StylesPatcher {
    if (xml === undefined || xml.trim() === '') {
      return new StylesPatcher(undefined, [], [undefined, undefined], [undefined], new Map(), [], new StyleWriter());
    }
    const fontsBlock = findBlock(xml, 'fonts');
    const fillsBlock = findBlock(xml, 'fills');
    const bordersBlock = findBlock(xml, 'borders');
    const numFmtsBlock = findBlock(xml, 'numFmts');
    const xfsBlock = findBlock(xml, 'cellXfs');

    const fonts = fontsBlock === null ? [] : splitElements(xml.slice(fontsBlock.innerStart, fontsBlock.innerEnd), 'font');
    const fills = fillsBlock === null ? [] : splitElements(xml.slice(fillsBlock.innerStart, fillsBlock.innerEnd), 'fill');
    const borders =
      bordersBlock === null
        ? []
        : splitElements(xml.slice(bordersBlock.innerStart, bordersBlock.innerEnd), 'border').map((element) =>
            readBorderDefinition(parseXml(element)),
          );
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
    return new StylesPatcher(
      xml,
      fonts.map(readFontElement),
      fills.length === 0 ? [undefined, undefined] : fills.map(readFillElement),
      borders,
      numFmts,
      xfs,
      undefined,
    );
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
      const candidate = this.#addedFonts[index];
      if (candidate !== undefined && matches(candidate)) return this.#fonts.length + index;
    }
    const index = this.#fonts.length + this.#addedFonts.length;
    this.#addedFonts.push(target);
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
      if (borderKeyOf(this.#addedBorders[index]) === key) return this.#borders.length + index;
    }
    const index = this.#borders.length + this.#addedBorders.length;
    this.#addedBorders.push(style.border);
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

  /** 서식 → `cellXfs` 인덱스(없으면 `undefined`). */
  styleIndex(style: CellStyle | undefined): number | undefined {
    if (style === undefined || Object.keys(style).length === 0) return undefined;
    if (this.#writer !== undefined) return this.#writer.styleIndex(style);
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
      const inner =
        previous +
        this.#addedFonts.map((font) => buildFontElement(font, this.#defaultFontName, this.#defaultFontSize)).join('');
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
      const inner = previous + this.#addedBorders.map((border) => buildBorderElement(border)).join('');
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
