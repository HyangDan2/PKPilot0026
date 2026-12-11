/**
 * `xl/styles.xml` ↔ 모델 `CellStyle` 변환.
 *
 * 모델은 OOXML styleId를 노출하지 않는다. 읽을 때는 `cellXfs` 인덱스를 풀어
 * 정규화된 `CellStyle`로 바꾸고, 쓸 때는 같은 서식을 하나의 xf로 모아
 * 폰트/채움/표시형식을 중복 없이 등록한다.
 */
import type { CellStyle, HAlign } from '../model.js';

import { attr, boolTag, child, children, parseXml } from './xml.js';
import type { XmlNode } from './xml.js';

/** ECMA-376 내장 표시 형식 코드(자주 쓰는 것만). */
export const BUILTIN_NUM_FORMATS: Readonly<Record<number, string>> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);("$"#,##0)',
  6: '"$"#,##0_);[Red]("$"#,##0)',
  7: '"$"#,##0.00_);("$"#,##0.00)',
  8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0_);(#,##0)',
  38: '#,##0_);[Red](#,##0)',
  39: '#,##0.00_);(#,##0.00)',
  40: '#,##0.00_);[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

const CODE_TO_BUILTIN: Readonly<Record<string, number>> = Object.fromEntries(
  Object.entries(BUILTIN_NUM_FORMATS).map(([id, code]) => [code, Number(id)]),
);

export { CODE_TO_BUILTIN };

const DATE_LIKE = /(?:^|[^\\])(?:yy|yyyy|mm|dd|hh|ss|am\/pm|\[h\]|\[m\])/i;

/** 표시 형식 코드가 날짜/시간 계열인지(참고용 판정). */
export function isDateFormat(code: string | undefined): boolean {
  if (code === undefined || code === 'General') return false;
  return DATE_LIKE.test(code);
}

function argbToHex(value: string | undefined): string | undefined {
  if (value === undefined) return undefined;
  const hex = value.replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{6,8}$/.test(hex)) return undefined;
  return `#${hex.length === 8 ? hex.slice(2) : hex}`;
}

function hexToArgb(value: string): string {
  const hex = value.replace(/^#/, '').toUpperCase();
  if (hex.length === 8) return hex;
  return `FF${hex.padStart(6, '0').slice(-6)}`;
}

export interface Stylesheet {
  /** `cellXfs` 인덱스 → 모델 서식. */
  styleAt(index: number | undefined): CellStyle | undefined;
  /** 표시 형식 id → 코드. */
  numFmtCode(id: number): string | undefined;
  /** 참고용 — 등록된 xf 개수. */
  readonly xfCount: number;
}

const EMPTY_STYLESHEET: Stylesheet = {
  styleAt: () => undefined,
  numFmtCode: (id) => BUILTIN_NUM_FORMATS[id],
  xfCount: 0,
};

interface FontDef {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string;
}

/** 폰트 서식의 정규화된 표현(모델 `CellStyle`의 글꼴 부분). */
export type FontDefinition = FontDef;

function readFont(node: XmlNode): FontDef {
  const font: { bold?: boolean; italic?: boolean; underline?: boolean; color?: string } = {};
  if (boolTag(node, 'b')) font.bold = true;
  if (boolTag(node, 'i')) font.italic = true;
  if (boolTag(node, 'u')) font.underline = true;
  const color = argbToHex(attr(child(node, 'color'), 'rgb'));
  if (color !== undefined) font.color = color;
  return font;
}

/** `<font>` 요소(XmlNode)를 폰트 정의로 읽는다 — 증분 스타일 패처가 쓴다. */
export function readFontDefinition(node: unknown): FontDef {
  return readFont(child(node, 'font') ?? (node as XmlNode));
}

/** 모델 서식에서 글꼴 부분만 뽑는다. */
export function fontDefinitionOf(style: CellStyle): FontDef {
  return styleToFont(style);
}

/** `<fill>` 요소(XmlNode)에서 단색 채움색을 읽는다(없으면 `undefined`). */
export function fillColorOf(node: unknown): string | undefined {
  return readFill(node as XmlNode);
}
function readFill(node: XmlNode): string | undefined {
  const pattern = child(node, 'patternFill');
  if (pattern === undefined) return undefined;
  if (attr(pattern, 'patternType') !== 'solid') return undefined;
  return argbToHex(attr(child(pattern, 'fgColor'), 'rgb'));
}

function readStylesheetXml(xml: string | undefined): Stylesheet {
  if (xml === undefined || xml.trim() === '') return EMPTY_STYLESHEET;
  const root = child(parseXml(xml), 'styleSheet');
  if (root === undefined) return EMPTY_STYLESHEET;

  const numFmts = new Map<number, string>();
  for (const numFmt of children(child(root, 'numFmts'), 'numFmt')) {
    const id = Number(attr(numFmt, 'numFmtId'));
    const code = attr(numFmt, 'formatCode');
    if (Number.isFinite(id) && code !== undefined) numFmts.set(id, code);
  }

  const fonts = children(child(root, 'fonts'), 'font').map(readFont);
  const fills = children(child(root, 'fills'), 'fill').map(readFill);

  const xfs: CellStyle[] = [];
  for (const xf of children(child(root, 'cellXfs'), 'xf')) {
    const style: {
      bold?: boolean;
      italic?: boolean;
      underline?: boolean;
      color?: string;
      fill?: string;
      numFmt?: string;
      align?: HAlign;
    } = {};
    const fontId = Number(attr(xf, 'fontId') ?? '0');
    const font = fonts[fontId];
    if (font !== undefined) {
      if (font.bold === true) style.bold = true;
      if (font.italic === true) style.italic = true;
      if (font.underline === true) style.underline = true;
      if (font.color !== undefined) style.color = font.color;
    }
    const fillId = Number(attr(xf, 'fillId') ?? '0');
    const fill = fills[fillId];
    if (fill !== undefined) style.fill = fill;

    const numFmtId = Number(attr(xf, 'numFmtId') ?? '0');
    const code = numFmts.get(numFmtId) ?? BUILTIN_NUM_FORMATS[numFmtId];
    if (code !== undefined && code !== 'General') style.numFmt = code;

    const horizontal = attr(child(xf, 'alignment'), 'horizontal');
    if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') {
      style.align = horizontal;
    }
    xfs.push(style);
  }

  const hasContent = (style: CellStyle): boolean => Object.keys(style).length > 0;

  return {
    xfCount: xfs.length,
    numFmtCode: (id) => numFmts.get(id) ?? BUILTIN_NUM_FORMATS[id],
    styleAt: (index) => {
      if (index === undefined || !Number.isFinite(index)) return undefined;
      const style = xfs[index];
      if (style === undefined || !hasContent(style)) return undefined;
      return style;
    },
  };
}

/** `xl/styles.xml`(없으면 `undefined`)을 읽는다. */
export function readStylesheet(xml: string | undefined): Stylesheet {
  return readStylesheetXml(xml);
}

/* ── 쓰기 ──────────────────────────────────────────────────────────── */

function fontKey(font: FontDef): string {
  return JSON.stringify([font.bold === true, font.italic === true, font.underline === true, font.color ?? null]);
}

function styleKey(style: CellStyle): string {
  return JSON.stringify([
    style.bold === true,
    style.italic === true,
    style.underline === true,
    style.color ?? null,
    style.fill ?? null,
    style.numFmt ?? null,
    style.align ?? null,
  ]);
}

function styleToFont(style: CellStyle): FontDef {
  const font: { bold?: boolean; italic?: boolean; underline?: boolean; color?: string } = {};
  if (style.bold === true) font.bold = true;
  if (style.italic === true) font.italic = true;
  if (style.underline === true) font.underline = true;
  if (style.color !== undefined) font.color = style.color;
  return font;
}

/**
 * 서식 표 작성기 — `styleIndex()`로 xf 인덱스를 받고, 마지막에 `toXml()`.
 * 폰트 0번/채움 0·1번은 OOXML 관례상 기본값으로 고정한다.
 */
export class StyleWriter {
  readonly #fonts: FontDef[] = [{}];
  readonly #fontIndex = new Map<string, number>([[fontKey({}), 0]]);
  readonly #fills: Array<string | undefined> = [undefined, undefined];
  readonly #fillIndex = new Map<string, number>([
    ['none', 0],
    ['gray125', 1],
  ]);
  readonly #numFmts = new Map<string, number>();
  #nextNumFmtId = 164;
  readonly #xfs: Array<{ styleKey: string; numFmt?: string; font: number; fill: number; align?: HAlign }> = [
    { styleKey: styleKey({}), font: 0, fill: 0 },
  ];
  readonly #xfIndex = new Map<string, number>([[styleKey({}), 0]]);

  #fontId(style: CellStyle): number {
    const font = styleToFont(style);
    const key = fontKey(font);
    const existing = this.#fontIndex.get(key);
    if (existing !== undefined) return existing;
    const index = this.#fonts.length;
    this.#fonts.push(font);
    this.#fontIndex.set(key, index);
    return index;
  }

  #fillId(style: CellStyle): number {
    if (style.fill === undefined) return 0;
    const key = style.fill;
    const existing = this.#fillIndex.get(key);
    if (existing !== undefined) return existing;
    const index = this.#fills.length;
    this.#fills.push(style.fill);
    this.#fillIndex.set(key, index);
    return index;
  }

  #numFmtId(code: string | undefined): number | undefined {
    if (code === undefined || code === 'General') return undefined;
    const builtin = CODE_TO_BUILTIN[code];
    if (builtin !== undefined) return builtin;
    const existing = this.#numFmts.get(code);
    if (existing !== undefined) return existing;
    const id = this.#nextNumFmtId;
    this.#nextNumFmtId += 1;
    this.#numFmts.set(code, id);
    return id;
  }

  /** 서식 → `cellXfs` 인덱스. 서식이 없으면 `undefined`(셀에 `s` 속성을 쓰지 않는다). */
  styleIndex(style: CellStyle | undefined): number | undefined {
    if (style === undefined || Object.keys(style).length === 0) return undefined;
    const key = styleKey(style);
    const existing = this.#xfIndex.get(key);
    if (existing !== undefined) return existing;
    this.#numFmtId(style.numFmt);
    const index = this.#xfs.length;
    this.#xfs.push({
      styleKey: key,
      ...(style.numFmt === undefined ? {} : { numFmt: style.numFmt }),
      font: this.#fontId(style),
      fill: this.#fillId(style),
      ...(style.align === undefined ? {} : { align: style.align }),
    });
    this.#xfIndex.set(key, index);
    return index;
  }

  /** 등록된 `cellXfs` 개수(디버깅·리포트용). */
  get xfCount(): number {
    return this.#xfs.length;
  }

  toXml(): string {
    const numFmts: string[] = [];    for (const [code, id] of this.#numFmts) {
      numFmts.push(`<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`);
    }
    const numFmtIds = new Map<string, number>();
    for (const [code, id] of this.#numFmts) numFmtIds.set(code, id);

    // CT_Font 자식 순서는 스키마가 강제한다: b·i·u 다음에 sz, color, name, family.
    // (색을 sz 앞에 두면 Open XML SDK 검증에서 Sch_UnexpectedElementContentExpectingComplex)
    const fonts = this.#fonts.map((font) => {
      const parts: string[] = [];
      if (font.bold === true) parts.push('<b/>');
      if (font.italic === true) parts.push('<i/>');
      if (font.underline === true) parts.push('<u/>');
      parts.push('<sz val="11"/>');
      if (font.color !== undefined) parts.push(`<color rgb="${hexToArgb(font.color)}"/>`);
      parts.push('<name val="Calibri"/><family val="2"/>');
      return `<font>${parts.join('')}</font>`;
    });

    const fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
      ...this.#fills.slice(2).map((color) =>
        color === undefined
          ? '<fill><patternFill patternType="none"/></fill>'
          : `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(color)}"/><bgColor indexed="64"/></patternFill></fill>`,
      ),
    ];

    const xfs = this.#xfs.map((xf) => {
      const numFmtId = xf.numFmt === undefined ? 0 : (numFmtIds.get(xf.numFmt) ?? CODE_TO_BUILTIN[xf.numFmt] ?? 0);
      const attrs: string[] = [
        `numFmtId="${numFmtId}"`,
        `fontId="${xf.font}"`,
        `fillId="${xf.fill}"`,
        'borderId="0"',
        'xfId="0"',
      ];
      if (xf.numFmt !== undefined) attrs.push('applyNumberFormat="1"');
      if (xf.font !== 0) attrs.push('applyFont="1"');
      if (xf.fill !== 0) attrs.push('applyFill="1"');
      const align = xf.align;
      if (align !== undefined) {
        attrs.push('applyAlignment="1"');
        return `<xf ${attrs.join(' ')}><alignment horizontal="${align}"/></xf>`;
      }
      return `<xf ${attrs.join(' ')}/>`;
    });

    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      numFmts.length === 0 ? '' : `<numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts>`,
      `<fonts count="${fonts.length}">${fonts.join('')}</fonts>`,
      `<fills count="${fills.length}">${fills.join('')}</fills>`,
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>',
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>`,
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
      '<dxfs count="0"/>',
      '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>',
      '</styleSheet>',
    ]
      .filter((part) => part !== '')
      .join('');
  }
}

function escapeAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\n/g, '&#10;');
}
