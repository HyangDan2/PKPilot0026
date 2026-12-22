/**
 * PPTX 기본 도형 추가 · 채우기/선 · 텍스트 서식 — R1.3 Contract v1.3.0 (WO-R13-A).
 *
 * 외과적 원칙: 대상 도형 요소의 `p:spPr`·`p:txBody` 안만 바꾼다. 같은 슬라이드의 다른
 * 도형·관계·타이밍은 건드리지 않는다. 도형 종류가 맞지 않으면 `PackageError('UNSUPPORTED_FEATURE')`.
 */
import { PackageError } from './errors.js';
import { directChildren, findElement, replaceElementInner, withAttributes, type ElementRange } from './element.js';
import { appendToSpTree, nextShapeId } from './ppt-xml.js';
import type { ShapeRecord } from './shapes.js';
import { escapeXmlAttr, escapeXmlText } from './xml.js';

export const PPTX_BASIC_SHAPE_PRESETS = [
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'diamond',
  'pentagon',
  'hexagon',
  'rightArrow',
  'line',
] as const;

export type PptxBasicShapePreset = (typeof PPTX_BASIC_SHAPE_PRESETS)[number];

export type PptxTextAlign = 'left' | 'center' | 'right' | 'justify';

export interface PptxLineOptions {
  /** `#RRGGBB` 또는 `RRGGBB`. */
  readonly color?: string;
  /** 포인트 단위 두께(1pt = 12700 EMU). */
  readonly widthPt?: number;
  /** true면 선 없음. */
  readonly none?: boolean;
}

function normalizeHex(input: string, field: string): string {
  const value = input.trim().replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(value)) {
    throw new PackageError('INVALID_REQUEST', `${field} 색상은 #RRGGBB 형식이어야 한다: ${input}`);
  }
  return value;
}

function within(range: ElementRange | null, record: ShapeRecord): range is ElementRange {
  return range !== null && range.start >= record.start && range.end <= record.end;
}

function solidFillXml(hex: string): string {
  return `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
}

function paragraphXml(text: string): string {
  return text.length === 0
    ? '<a:p/>'
    : `<a:p><a:r><a:t>${escapeXmlText(text)}</a:t></a:r></a:p>`;
}

/** 같은 슬라이드 XML에 기본 도형을 추가한다(텍스트·채우기·선 선택). */
export function appendShape(
  slideXml: string,
  options: {
    readonly prst: PptxBasicShapePreset;
    readonly x: number;
    readonly y: number;
    readonly cx: number;
    readonly cy: number;
    readonly rotation?: number;
    readonly name?: string;
    readonly paragraphs: readonly string[];
    readonly fill?: string | 'none';
    readonly line?: PptxLineOptions;
  },
): { xml: string; shapeId: string } {
  if (!(PPTX_BASIC_SHAPE_PRESETS as readonly string[]).includes(options.prst)) {
    throw new PackageError('INVALID_REQUEST', `지원하지 않는 기본 도형이다: ${String(options.prst)}`);
  }
  const shapeId = nextShapeId(slideXml);
  const rot =
    options.rotation === undefined || options.rotation === 0
      ? ''
      : ` rot="${Math.round(options.rotation * 60000)}"`;
  const fill =
    options.fill === 'none'
      ? '<a:noFill/>'
      : options.fill === undefined
        ? solidFillXml('4472C4')
        : solidFillXml(normalizeHex(options.fill, 'fill'));
  let line = '';
  if (options.line !== undefined) {
    if (options.line.none === true) {
      line = '<a:ln><a:noFill/></a:ln>';
    } else {
      const width =
        options.line.widthPt === undefined ? '' : ` w="${Math.max(0, Math.round(options.line.widthPt * 12700))}"`;
      const color = options.line.color === undefined ? '2F5597' : normalizeHex(options.line.color, 'line.color');
      line = `<a:ln${width}>${solidFillXml(color)}</a:ln>`;
    }
  }
  const isLine = options.prst === 'line';
  const body =
    `<p:nvSpPr><p:cNvPr id="${shapeId}" name="${escapeXmlAttr(options.name ?? `Shape ${shapeId}`)}"/>` +
    `<p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm${rot}><a:off x="${options.x}" y="${options.y}"/><a:ext cx="${options.cx}" cy="${options.cy}"/></a:xfrm>` +
    `<a:prstGeom prst="${options.prst}"><a:avLst/></a:prstGeom>${fill}${line}</p:spPr>` +
    `<p:txBody><a:bodyPr${isLine ? '' : ' wrap="square"'}/><a:lstStyle/>${options.paragraphs.map(paragraphXml).join('')}</p:txBody>`;
  const shape = `<p:sp>${body}</p:sp>`;
  return { xml: appendToSpTree(slideXml, shape), shapeId };
}

const FILL_ELEMENT = /<a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)\b[^>]*(?:\/>|>[\s\S]*?<\/a:\1>)/;

interface SpPrXfrm {
  readonly spPr: ElementRange;
  readonly inner: string;
}

function shapeSpPr(xml: string, record: ShapeRecord): SpPrXfrm {
  if (record.elementKind === 'picture' || record.elementKind === 'graphicFrame' || record.elementKind === 'group') {
    throw new PackageError('UNSUPPORTED_FEATURE', `${record.elementKind}에는 채우기·선 서식을 적용하지 않는다`, {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  const spPr = findElement(xml, 'p:spPr', record.start);
  if (!within(spPr, record)) {
    throw new PackageError('TARGET_NOT_FOUND', 'p:spPr가 없는 도형이다', { details: { shapeId: record.shapeId ?? '' } });
  }
  return { spPr, inner: spPr.selfClosing ? '' : xml.slice(spPr.innerStart, spPr.innerEnd) };
}

function replaceSpPrInner(xml: string, spPr: ElementRange, inner: string): string {
  if (spPr.selfClosing) {
    const expanded = `${spPr.openTag.replace(/\s*\/\s*$/, '>')}${inner}</p:spPr>`;
    return xml.slice(0, spPr.start) + expanded + xml.slice(spPr.end);
  }
  return replaceElementInner(xml, spPr, inner);
}

export interface FormatOutcome {
  readonly xml: string;
  readonly changed: boolean;
}

/** 도형 채우기 — solid 색 또는 none. 기존 채우기 요소(그라데이션 등)는 대체된다. */
export function setShapeFillInXml(
  xml: string,
  record: ShapeRecord,
  fill: { readonly kind: 'solid'; readonly color: string } | { readonly kind: 'none' },
): FormatOutcome {
  const { spPr, inner } = shapeSpPr(xml, record);
  const snippet = fill.kind === 'none' ? '<a:noFill/>' : solidFillXml(normalizeHex(fill.color, 'fill.color'));
  const match = FILL_ELEMENT.exec(inner);
  let nextInner: string;
  if (match) {
    nextInner = inner.slice(0, match.index) + snippet + inner.slice(match.index + match[0].length);
  } else {
    // a:prstGeom/custGeom 뒤에 넣는다(없으면 a:xfrm 뒤, 그것도 없으면 맨 앞).
    const geom = /<a:(?:prstGeom|custGeom)\b[^>]*(?:\/>|>[\s\S]*?<\/a:(?:prstGeom|custGeom)>)/.exec(inner);
    const xfrm = /<a:xfrm\b[^>]*(?:\/>|>[\s\S]*?<\/a:xfrm>)/.exec(inner);
    const anchor = geom ?? xfrm;
    if (anchor) {
      const at = anchor.index + anchor[0].length;
      nextInner = inner.slice(0, at) + snippet + inner.slice(at);
    } else {
      nextInner = snippet + inner;
    }
  }
  const next = replaceSpPrInner(xml, spPr, nextInner);
  return { xml: next, changed: next !== xml };
}

const LINE_ELEMENT = /<a:ln\b([^>]*)(?:\/>|>([\s\S]*?)<\/a:ln>)/;

/** 도형 선 — 색·두께·없음. 기존 a:ln의 대시·연결 등 나머지 속성은 보존한다. */
export function setShapeLineInXml(xml: string, record: ShapeRecord, line: PptxLineOptions): FormatOutcome {
  const { spPr, inner } = shapeSpPr(xml, record);
  const hex = line.color === undefined ? undefined : normalizeHex(line.color, 'line.color');
  const w = line.widthPt === undefined ? undefined : ` w="${Math.max(0, Math.round(line.widthPt * 12700))}"`;
  const match = LINE_ELEMENT.exec(inner);
  const existingW = match?.[1] !== undefined ? /\sw="[^"]*"/.exec(match[1])?.[0] ?? '' : '';
  const existingInner = match?.[2] ?? '';
  let nextLn: string;
  if (line.none === true) {
    nextLn = `<a:ln${w ?? existingW}><a:noFill/></a:ln>`;
  } else {
    let body = existingInner.replace(/<a:noFill\s*\/>/g, '');
    if (hex !== undefined) {
      const fillMatch = FILL_ELEMENT.exec(body);
      const fillSnippet = solidFillXml(hex);
      body = fillMatch
        ? body.slice(0, fillMatch.index) + fillSnippet + body.slice(fillMatch.index + fillMatch[0].length)
        : fillSnippet + body;
    } else if (!/<a:(?:solidFill|gradFill|blipFill|pattFill|noFill)\b/.test(body)) {
      body = solidFillXml('2F5597') + body;
    }
    nextLn = `<a:ln${w ?? existingW}>${body}</a:ln>`;
  }
  let nextInner: string;
  if (match) {
    nextInner = inner.slice(0, match.index) + nextLn + inner.slice(match.index + match[0].length);
  } else {
    // a:ln은 채우기 뒤·effectLst 앞이다. effectLst가 있으면 그 앞에 넣는다.
    const effect = /<a:effectLst\b/.exec(inner);
    const at = effect ? effect.index : inner.length;
    nextInner = inner.slice(0, at) + nextLn + inner.slice(at);
  }
  const next = replaceSpPrInner(xml, spPr, nextInner);
  return { xml: next, changed: next !== xml };
}

export interface PptxTextFormatOptions {
  readonly paragraphIndex?: number;
  readonly runIndex?: number;
  readonly align?: PptxTextAlign;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string;
  readonly fontFamily?: string;
}

export interface PptxTextFormatOutcome {
  readonly xml: string;
  readonly changed: boolean;
  readonly paragraphs: number;
  readonly runs: number;
}

const ALIGN_TO_OOXML: Readonly<Record<PptxTextAlign, string>> = {
  left: 'l',
  center: 'ctr',
  right: 'r',
  justify: 'just',
};

function editRunProperties(xml: string, run: ElementRange, options: PptxTextFormatOptions, hex: string | undefined): string {
  const rPr = directChildren(xml, run, new Set(['a:rPr']))[0];
  const updates: Record<string, string | null> = {};
  if (options.fontSizePt !== undefined) updates['sz'] = String(Math.round(options.fontSizePt * 100));
  if (options.bold !== undefined) updates['b'] = options.bold ? '1' : '0';
  if (options.italic !== undefined) updates['i'] = options.italic ? '1' : '0';
  if (options.underline !== undefined) updates['u'] = options.underline ? 'sng' : 'none';
  const extra: string[] = [];
  if (hex !== undefined) extra.push(solidFillXml(hex));
  if (options.fontFamily !== undefined) {
    const family = escapeXmlAttr(options.fontFamily);
    extra.push(`<a:latin typeface="${family}"/><a:ea typeface="${family}"/>`);
  }
  if (rPr) {
    let next = withAttributes(xml, rPr, updates);
    if (extra.length === 0) return next;
    // rPr 속성이 바뀌며 길이가 달라졌을 수 있으니 범위를 다시 찾는다.
    const current = directChildren(next, run, new Set(['a:rPr']))[0];
    if (!current) return next;
    if (current.selfClosing) {
      const expanded = `${current.openTag.replace(/\s*\/\s*$/, '>')}${extra.join('')}</a:rPr>`;
      return next.slice(0, current.start) + expanded + next.slice(current.end);
    }
    // 기존 solidFill은 교체, 기존 latin/ea는 교체한다.
    const toRemove: ElementRange[] = [];
    for (const range of directChildren(next, current, new Set(['a:solidFill', 'a:latin', 'a:ea']))) {
      toRemove.push(range);
    }
    for (const range of toRemove.sort((a, b) => b.start - a.start)) {
      next = next.slice(0, range.start) + next.slice(range.end);
    }
    const after = directChildren(next, run, new Set(['a:rPr']))[0]!;
    return next.slice(0, after.innerEnd) + extra.join('') + next.slice(after.innerEnd);
  }
  const attrs = Object.entries(updates)
    .map(([key, value]) => ` ${key}="${value}"`)
    .join('');
  const addition = extra.join('');
  const snippet = addition.length === 0 ? `<a:rPr${attrs}/>` : `<a:rPr${attrs}>${addition}</a:rPr>`;
  return xml.slice(0, run.innerStart) + snippet + xml.slice(run.innerStart);
}

function paragraphInnerStart(para: string): number {
  const open = para.indexOf('>');
  return open < 0 ? 0 : open + 1;
}

function paragraphInnerEnd(para: string): number {
  const close = para.lastIndexOf('</a:p>');
  return close < 0 ? para.length : close;
}

/** 도형 텍스트 서식 — 문단 정렬·런 글꼴. `runIndex`를 주면 그 문단의 해당 런만 바꾼다. */
export function formatShapeTextInXml(
  xml: string,
  record: ShapeRecord,
  options: PptxTextFormatOptions,
): PptxTextFormatOutcome {
  if (record.elementKind !== 'shape' && record.elementKind !== 'connector') {
    throw new PackageError('UNSUPPORTED_FEATURE', `${record.elementKind}에는 텍스트 서식을 적용하지 않는다`, {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  const hex = options.color === undefined ? undefined : normalizeHex(options.color, 'color');
  const txBody = findElement(xml, 'p:txBody', record.start);
  if (!within(txBody, record) || txBody.selfClosing) {
    throw new PackageError('TARGET_NOT_FOUND', '텍스트 본문(p:txBody)이 없는 도형이다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  const paragraphs = directChildren(xml, txBody, new Set(['a:p']));
  if (options.runIndex !== undefined && options.paragraphIndex === undefined) {
    throw new PackageError('INVALID_REQUEST', 'runIndex를 주면 paragraphIndex도 필요하다');
  }
  const selected = paragraphs
    .map((range, index) => ({ range, index }))
    .filter(({ index }) => options.paragraphIndex === undefined || index === options.paragraphIndex);
  if (options.paragraphIndex !== undefined && selected.length === 0) {
    throw new PackageError('TARGET_NOT_FOUND', `문단 ${options.paragraphIndex}번이 없다(총 ${paragraphs.length}개)`, {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  const replacements: Array<{ start: number; end: number; text: string }> = [];
  let formattedRuns = 0;
  const hasFontProps =
    options.fontSizePt !== undefined ||
    options.bold !== undefined ||
    options.italic !== undefined ||
    options.underline !== undefined ||
    options.color !== undefined ||
    options.fontFamily !== undefined;

  for (const { range: paragraph, index: paragraphIndex } of [...selected].sort((a, b) => b.range.start - a.range.start)) {
    let para = xml.slice(paragraph.start, paragraph.end);
    const localParagraph: ElementRange = {
      name: 'a:p',
      start: 0,
      end: para.length,
      innerStart: paragraphInnerStart(para),
      innerEnd: paragraphInnerEnd(para),
      selfClosing: para.trimEnd().endsWith('/>'),
      openTag: para.slice(0, para.indexOf('>') + 1),
      attrs: {},
    };
    const runs = localParagraph.selfClosing ? [] : directChildren(para, localParagraph, new Set(['a:r']));
    const targetRuns =
      options.runIndex === undefined ? runs : runs.filter((_run, runIndex) => runIndex === options.runIndex);
    if (options.runIndex !== undefined && targetRuns.length === 0) {
      throw new PackageError('TARGET_NOT_FOUND', `문단 ${paragraphIndex}에 런 ${options.runIndex}번이 없다(총 ${runs.length}개)`, {
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    if (hasFontProps) {
      for (const run of [...targetRuns].sort((a, b) => b.start - a.start)) {
        para = editRunProperties(para, run, options, hex);
      }
      formattedRuns += targetRuns.length;
    }
    if (options.align !== undefined) {
      if (localParagraph.selfClosing) {
        para = `<a:p><a:pPr algn="${ALIGN_TO_OOXML[options.align]}"/></a:p>`;
      } else {
        const pPr = directChildren(para, localParagraph, new Set(['a:pPr']))[0];
        if (pPr) {
          para = withAttributes(para, pPr, { algn: ALIGN_TO_OOXML[options.align] });
        } else {
          const snippet = `<a:pPr algn="${ALIGN_TO_OOXML[options.align]}"/>`;
          para = para.slice(0, localParagraph.innerStart) + snippet + para.slice(localParagraph.innerStart);
        }
      }
    }
    if (para !== xml.slice(paragraph.start, paragraph.end)) {
      replacements.push({ start: paragraph.start, end: paragraph.end, text: para });
    }
  }
  let next = xml;
  for (const replacement of replacements.sort((a, b) => b.start - a.start)) {
    next = next.slice(0, replacement.start) + replacement.text + next.slice(replacement.end);
  }
  return { xml: next, changed: next !== xml, paragraphs: selected.length, runs: formattedRuns };
}
